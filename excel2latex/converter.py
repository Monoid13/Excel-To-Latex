"""Core logic: turn Excel worksheet entries into LaTeX."""

from __future__ import annotations

import datetime as _dt
import io
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import BinaryIO, Iterable, Union

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.packaging.custom import StringProperty
from openpyxl.worksheet.worksheet import Worksheet

Source = Union[str, Path, BinaryIO, bytes]

# --------------------------------------------------------------------------- #
# Options / results
# --------------------------------------------------------------------------- #


@dataclass
class Options:
    """Settings that control the conversion."""

    sheets: list[str] | None = None  # None -> every sheet
    booktabs: bool = True  # \toprule/\midrule/\bottomrule instead of \hline
    header_rows: int = 1  # rows separated from the body by a rule (0 = none)
    float_env: bool = True  # wrap the tabular in a table environment
    caption: bool = True  # add \caption + \label (only inside a float)
    standalone: bool = False  # emit a complete, compilable document
    styles: bool = True  # keep bold / italic / underline
    align: str | None = None  # force column spec, e.g. "lcr"; None = auto


@dataclass
class TableCell:
    """One entry of the generated table (the source for both LaTeX and the preview)."""

    latex: str  # cell content, without \multicolumn / \multirow wrappers
    colspan: int = 1
    rowspan: int = 1
    align: str = "c"  # alignment of a \multicolumn
    placeholder: bool = False  # filler for a row covered by a \multirow above

    def to_latex(self) -> str:
        if self.placeholder:
            return rf"\multicolumn{{{self.colspan}}}{{c}}{{}}" if self.colspan > 1 else ""
        text = self.latex
        if self.rowspan > 1:
            text = rf"\multirow{{{self.rowspan}}}{{*}}{{{text}}}"
        if self.colspan > 1:
            text = rf"\multicolumn{{{self.colspan}}}{{{self.align}}}{{{text}}}"
        return text


@dataclass
class SheetResult:
    name: str
    latex: str
    packages: set[str] = field(default_factory=set)
    warnings: list[str] = field(default_factory=list)
    rows: list[list[TableCell]] = field(default_factory=list)
    spec: str = ""
    header_rows: int = 0
    booktabs: bool = True
    caption: str | None = None


@dataclass
class ConversionResult:
    sheets: list[SheetResult]
    latex: str

    def document(self) -> str:
        """The tables as a complete, compilable LaTeX document."""
        body = "\n".join(s.latex for s in self.sheets if s.latex)
        packages = set().union(*(s.packages for s in self.sheets))
        return wrap_document(body, packages)

    @property
    def warnings(self) -> list[str]:
        return [w for s in self.sheets for w in s.warnings]


# --------------------------------------------------------------------------- #
# Escaping and value formatting
# --------------------------------------------------------------------------- #

_LATEX_SPECIALS = {
    "\\": r"\textbackslash{}",
    "&": r"\&",
    "%": r"\%",
    "$": r"\$",
    "#": r"\#",
    "_": r"\_",
    "{": r"\{",
    "}": r"\}",
    "~": r"\textasciitilde{}",
    "^": r"\textasciicircum{}",
    "<": r"\textless{}",
    ">": r"\textgreater{}",
    "|": r"\textbar{}",
}
_ESCAPE_RE = re.compile("|".join(re.escape(c) for c in _LATEX_SPECIALS))


def escape_latex(text: str) -> str:
    """Escape every character that has a special meaning in LaTeX text mode."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = _ESCAPE_RE.sub(lambda m: _LATEX_SPECIALS[m.group(0)], text)
    # Line breaks are not allowed in an l/c/r column; collapse them.
    return re.sub(r"\s*\n\s*", " ", text)


def _sci_to_latex(s: str) -> str:
    """'1.50e-05' -> '$1.50 \\times 10^{-5}$'."""
    mantissa, exp = s.lower().split("e")
    return rf"${mantissa} \times 10^{{{int(exp)}}}$"


def _format_general(v: float) -> str:
    if isinstance(v, int) or (v.is_integer() and abs(v) < 1e15):
        return escape_latex(str(int(v)))
    s = f"{v:.10g}"
    return _sci_to_latex(s) if "e" in s else escape_latex(s)


_PLACEHOLDER = re.compile(r"[0#?]")


def _format_literal(fragment: str) -> str:
    """Text shown by the non-numeric part of an Excel number format."""
    out: list[str] = []
    i = 0
    while i < len(fragment):
        ch = fragment[i]
        if ch == '"':
            end = fragment.find('"', i + 1)
            end = len(fragment) if end == -1 else end
            out.append(fragment[i + 1 : end])
            i = end + 1
        elif ch == "\\" and i + 1 < len(fragment):
            out.append(fragment[i + 1])
            i += 2
        elif ch in "_*" and i + 1 < len(fragment):  # padding / fill
            i += 2
        elif ch == "[":
            end = fragment.find("]", i)
            end = len(fragment) if end == -1 else end
            inner = fragment[i + 1 : end]
            if inner.startswith("$"):  # [$€-407] -> €
                out.append(inner[1:].split("-")[0])
            i = end + 1
        elif ch in ",%":
            i += 1
        else:
            out.append(ch)
            i += 1
    return "".join(out)


def format_number(v: float, number_format: str | None) -> str:
    """Render a number following (the common parts of) an Excel number format."""
    section = (number_format or "General").split(";")[0]
    stripped = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.|_.|\*.', "", section)
    if stripped.strip().lower() in ("general", "", "@") or not _PLACEHOLDER.search(stripped):
        return _format_general(v)

    first = _PLACEHOLDER.search(section).start()
    last = max(m.end() for m in re.finditer(r"[0#?%.,Ee+\-]", section) if m.start() >= first)
    # Trailing '-'/'+' that are not part of an exponent are literals; keep it simple.
    prefix = _format_literal(section[:first])
    suffix = _format_literal(section[last:])
    core = section[first:last]

    m = re.search(r"\.([0#?]+)", core)
    decimals = len(m.group(1)) if m else 0

    if re.search(r"[eE][+-]", core):
        body = _sci_to_latex(f"{v:.{decimals}e}")
    else:
        percent = "%" in section
        if percent:
            v = v * 100
        thousands = bool(re.search(r"[0#?],[0#?]", core))
        body = f"{v:,.{decimals}f}" if thousands else f"{v:.{decimals}f}"
        if percent:
            body += "%"
        body = escape_latex(body)
    return escape_latex(prefix) + body + escape_latex(suffix)


def format_value(value, number_format: str | None = None) -> str:
    """Convert a raw cell value into LaTeX source."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        return format_number(value, number_format)
    if isinstance(value, _dt.datetime):
        if value.time() == _dt.time(0, 0):
            return value.date().isoformat()
        return value.strftime("%Y-%m-%d %H:%M" if value.second == 0 else "%Y-%m-%d %H:%M:%S")
    if isinstance(value, _dt.date):
        return value.isoformat()
    if isinstance(value, _dt.time):
        return value.strftime("%H:%M" if value.second == 0 else "%H:%M:%S")
    if isinstance(value, _dt.timedelta):
        total = int(value.total_seconds())
        sign = "-" if total < 0 else ""
        h, rem = divmod(abs(total), 3600)
        return f"{sign}{h}:{rem // 60:02d}:{rem % 60:02d}"
    return escape_latex(str(value))


def _is_numeric(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


# --------------------------------------------------------------------------- #
# Worksheet -> LaTeX
# --------------------------------------------------------------------------- #


class _SheetReader:
    """Reads cell values, falling back to formula text when no cached value exists."""

    def __init__(self, ws: Worksheet, formula_ws: Worksheet | None):
        self.ws = ws
        self.formula_ws = formula_ws
        self.uncached: list[str] = []

    def value(self, row: int, col: int):
        cell = self.ws.cell(row=row, column=col)
        if cell.value is None and self.formula_ws is not None:
            f = self.formula_ws.cell(row=row, column=col).value
            if isinstance(f, str) and f.startswith("="):
                return _Formula(f)
        return cell.value


class _Formula(str):
    """Marker for a formula whose result was never computed/saved."""


def _styled(text: str, cell, opts: Options) -> str:
    if text and opts.styles and cell.font is not None:
        if cell.font.u:
            text = rf"\underline{{{text}}}"
        if cell.font.i:
            text = rf"\textit{{{text}}}"
        if cell.font.b:
            text = rf"\textbf{{{text}}}"
    return text


def _text_lines(value) -> list[str] | None:
    """The lines of a text entry that contains line breaks (Alt+Enter in Excel), else None."""
    if not isinstance(value, str) or isinstance(value, _Formula):
        return None
    text = value.replace("\r\n", "\n").replace("\r", "\n").strip("\n")
    if "\n" not in text:
        return None
    return [line.strip() for line in text.split("\n")]


def _cell_align(cell) -> str:
    """Excel's horizontal alignment of a cell as l/c/r (text defaults to left)."""
    return {"center": "c", "centerContinuous": "c", "right": "r"}.get(cell.alignment.horizontal, "l")


def cell_latex(ws: Worksheet, reader: _SheetReader, row: int, col: int, opts: Options,
               align: str | None = None) -> str:
    """LaTeX for one cell. Line breaks inside the cell are kept with \\makecell,
    aligned like its column (``align``: l/c/r; default: the cell's own alignment)."""
    cell = ws.cell(row=row, column=col)
    value = reader.value(row, col)
    lines = _text_lines(value)
    if lines is not None:
        body = r" \\ ".join(_styled(escape_latex(line), cell, opts) for line in lines)
        return rf"\makecell[{align or _cell_align(cell)}]{{{body}}}"
    if isinstance(value, _Formula):
        reader.uncached.append(cell.coordinate)
        text = r"\texttt{" + escape_latex(str(value)) + "}"
    else:
        text = format_value(value, cell.number_format)
    return _styled(text, cell, opts)


def _spec_aligns(spec: str) -> list[str]:
    """One of l/c/r per column of a tabular spec; p/m/b columns count as left."""
    spec = re.sub(r"\{[^}]*\}", "", spec)
    return [ch if ch in "lcr" else "l" for ch in spec if ch in "lcrpmb"]


def _used_bounds(ws: Worksheet, reader: _SheetReader) -> tuple[int, int, int, int] | None:
    rows: list[int] = []
    cols: list[int] = []
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            v = reader.value(cell.row, cell.column)
            if v is not None and v != "":
                rows.append(cell.row)
                cols.append(cell.column)
    for rng in ws.merged_cells.ranges:
        if reader.value(rng.min_row, rng.min_col) not in (None, ""):
            rows += [rng.min_row, rng.max_row]
            cols += [rng.min_col, rng.max_col]
    if not rows:
        return None
    return min(rows), max(rows), min(cols), max(cols)


def _merge_align(ws: Worksheet, row: int, col: int) -> str:
    h = ws.cell(row=row, column=col).alignment.horizontal
    return {"left": "l", "right": "r"}.get(h, "c")


def _label(name: str) -> str:
    slug = re.sub(r"[^A-Za-z0-9]+", "-", name).strip("-").lower()
    return "tab:" + (slug or "sheet")


def sheet_to_latex(ws: Worksheet, opts: Options, formula_ws: Worksheet | None = None) -> SheetResult:
    result = SheetResult(name=ws.title, latex="")
    reader = _SheetReader(ws, formula_ws)
    bounds = _used_bounds(ws, reader)
    if bounds is None:
        result.warnings.append(f"Sheet '{ws.title}' is empty; skipped.")
        return result
    r0, r1, c0, c1 = bounds
    ncols = c1 - c0 + 1

    # Merged ranges, clipped to the used area.
    anchors: dict[tuple[int, int], tuple[int, int]] = {}  # (row,col) -> (nrows,ncols)
    covered: dict[tuple[int, int], tuple[int, int]] = {}  # (row,col) -> anchor (row,col)
    for rng in ws.merged_cells.ranges:
        mr0, mr1 = max(rng.min_row, r0), min(rng.max_row, r1)
        mc0, mc1 = max(rng.min_col, c0), min(rng.max_col, c1)
        if mr0 > mr1 or mc0 > mc1:
            continue
        anchors[(mr0, mc0)] = (mr1 - mr0 + 1, mc1 - mc0 + 1)
        for r in range(mr0, mr1 + 1):
            for c in range(mc0, mc1 + 1):
                if (r, c) != (mr0, mc0):
                    covered[(r, c)] = (mr0, mc0)

    # Column specification.
    if opts.align:
        spec = opts.align
        if len(re.sub(r"[^lcrpmb]", "", re.sub(r"\{[^}]*\}", "", spec))) != ncols:
            result.warnings.append(
                f"Sheet '{ws.title}': column spec '{spec}' does not match {ncols} columns."
            )
    else:
        body_start = r0 + max(opts.header_rows, 0)
        spec = ""
        for c in range(c0, c1 + 1):
            vals = [reader.value(r, c) for r in range(body_start, r1 + 1)]
            vals = [v for v in vals if v not in (None, "")]
            numeric = sum(_is_numeric(v) for v in vals)
            spec += "r" if vals and numeric * 2 > len(vals) else "l"

    # Body rows.
    col_aligns = _spec_aligns(spec)

    def column_align(c: int) -> str:
        return col_aligns[c - c0] if c - c0 < len(col_aligns) else "l"

    rows: list[list[TableCell]] = []
    for r in range(r0, r1 + 1):
        cells: list[TableCell] = []
        c = c0
        while c <= c1:
            if (r, c) in anchors:
                nr, nc = anchors[(r, c)]
                if nr > 1:
                    result.packages.add("multirow")
                merge_align = _merge_align(ws, r, c)
                align = merge_align if nc > 1 else column_align(c)
                cells.append(TableCell(cell_latex(ws, reader, r, c, opts, align), nc, nr, merge_align))
                c += nc
            elif (r, c) in covered:
                nc = anchors[covered[(r, c)]][1]
                cells.append(TableCell("", colspan=nc, placeholder=True))
                c += nc
            else:
                cells.append(TableCell(cell_latex(ws, reader, r, c, opts, column_align(c))))
                c += 1
        rows.append(cells)
    if reader.uncached:
        result.warnings.append(
            f"Sheet '{ws.title}': {len(reader.uncached)} formula cell(s) have no saved result "
            f"({', '.join(reader.uncached[:5])}{'...' if len(reader.uncached) > 5 else ''}); "
            "the formula text was used. Open and re-save the file in Excel to store results."
        )
    _finish_table(result, rows, spec, opts)
    return result


def _finish_table(result: SheetResult, rows: list[list[TableCell]], spec: str, opts: Options) -> None:
    """Write the tabular (in a table float, if asked) for rows of cells into ``result``."""
    if any(r"\makecell" in cell.latex for row in rows for cell in row):
        result.packages.add("makecell")
    lines = [" & ".join(cell.to_latex() for cell in row) + r" \\" for row in rows]
    result.rows, result.spec = rows, spec
    result.header_rows = opts.header_rows if opts.header_rows < len(rows) else 0
    result.booktabs = opts.booktabs

    if opts.booktabs:
        result.packages.add("booktabs")
        top, mid, bottom = r"\toprule", r"\midrule", r"\bottomrule"
    else:
        top = mid = bottom = r"\hline"

    nrows = len(lines)
    body = [top]
    for i, line in enumerate(lines):
        body.append(line)
        if opts.header_rows > 0 and i == opts.header_rows - 1 and i < nrows - 1:
            body.append(mid)
    body.append(bottom)

    indent = "    " if opts.float_env else "  "
    tab = [f"{indent[:-2]}\\begin{{tabular}}{{{spec}}}"]
    tab += [indent + b for b in body]
    tab.append(f"{indent[:-2]}\\end{{tabular}}")

    if opts.float_env:
        out = [r"\begin{table}[htbp]", r"  \centering"]
        if opts.caption:
            result.packages.add("caption")  # proper spacing for a caption above a table
            result.caption = escape_latex(result.name)
            out.append(rf"  \caption{{{result.caption}}}")
            out.append(rf"  \label{{{_label(result.name)}}}")
        out += tab
        out.append(r"\end{table}")
    else:
        out = tab

    result.latex = f"% Sheet: {result.name}\n" + "\n".join(out) + "\n"


# --------------------------------------------------------------------------- #
# Workbook level
# --------------------------------------------------------------------------- #


def _open(source: Source, data_only: bool):
    if isinstance(source, bytes):
        source = io.BytesIO(source)
    if hasattr(source, "seek"):
        source.seek(0)
    return load_workbook(source, data_only=data_only)


def _selected(wb, names: Iterable[str] | None) -> list[Worksheet]:
    if not names:
        return list(wb.worksheets)
    missing = [n for n in names if n not in wb.sheetnames]
    if missing:
        raise ValueError(
            f"Sheet(s) not found: {', '.join(missing)}. Available: {', '.join(wb.sheetnames)}"
        )
    return [wb[n] for n in names]


def wrap_document(body: str, packages: set[str]) -> str:
    pkgs = "".join(rf"\usepackage{{{p}}}" + "\n" for p in sorted(packages))
    return (
        "\\documentclass{article}\n"
        "\\usepackage[T1]{fontenc}\n"
        "\\usepackage[utf8]{inputenc}\n"
        f"{pkgs}"
        "\\begin{document}\n\n"
        f"{body}\n"
        "\\end{document}\n"
    )


_ALIGN_RE = re.compile(r"(?:[lcr|]|[pmb]\{\d+(?:\.\d+)?(?:cm|mm|in|pt|em|ex)\})+")


def validate_align(spec: str | None) -> None:
    """Only allow plain column specs, so user input can never inject LaTeX code."""
    if spec and not _ALIGN_RE.fullmatch(spec):
        raise ValueError(
            f"Invalid column spec '{spec}': use l, c, r, | or p/m/b{{width}} such as p{{3cm}}."
        )


def workbook_to_latex(source: Source, opts: Options | None = None) -> ConversionResult:
    """Convert the selected sheets of a workbook to LaTeX tables."""
    opts = opts or Options()
    validate_align(opts.align)
    data = source.read() if hasattr(source, "read") else source
    wb_values = _open(data, data_only=True)
    wb_formulas = _open(data, data_only=False)

    results = []
    for ws in _selected(wb_values, opts.sheets):
        results.append(sheet_to_latex(ws, opts, wb_formulas[ws.title]))

    body = "\n".join(r.latex for r in results if r.latex)
    packages = set().union(*(r.packages for r in results))
    if opts.standalone:
        latex = wrap_document(body, packages)
    else:
        needed = "".join(rf"% \usepackage{{{p}}}" + "\n" for p in sorted(packages))
        latex = (f"% Required packages:\n{needed}\n" if needed else "") + body
    return ConversionResult(sheets=results, latex=latex)


def convert_cells(source: Source, destination: str | Path | BinaryIO, opts: Options | None = None) -> int:
    """Write a copy of the workbook in which every entry is replaced by its LaTeX form.

    Formatting (fonts, widths, merges) of the original is kept. Returns the number
    of cells that were changed.
    """
    opts = opts or Options()
    data = source.read() if hasattr(source, "read") else source
    wb_values = _open(data, data_only=True)
    wb_out = _open(data, data_only=False)

    changed = 0
    for ws_out in _selected(wb_out, opts.sheets):
        ws_val = wb_values[ws_out.title]
        reader = _SheetReader(ws_val, ws_out)
        for row in ws_out.iter_rows():
            for cell in row:
                if isinstance(cell, MergedCell) or cell.value is None:
                    continue
                text = cell_latex(ws_val, reader, cell.row, cell.column, opts)
                cell.value = text
                cell.data_type = "s"  # never let a leading '=' turn into a formula
                cell.number_format = "@"
                changed += 1
    # Importing this file into the app again keeps the LaTeX source as it is.
    if "excel2latex" not in wb_out.custom_doc_props.names:
        wb_out.custom_doc_props.append(StringProperty(name="excel2latex", value="latex-source"))
    wb_out.save(destination)
    return changed
