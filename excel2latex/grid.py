"""Sheets of LaTeX source, as edited in the app: import from and export to Excel and .tex.

A grid sheet is what the editor holds: a rectangle of cells whose text is LaTeX
source (a line break in a cell is a line break in the table), merged ranges, and an
optional alignment per column. It is exchanged with the browser as JSON.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import BinaryIO

from openpyxl import Workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.packaging.custom import StringProperty
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from .converter import (ConversionResult, Options, SheetResult, Source, TableCell, _finish_table, _open,
                        _SheetReader, _used_bounds, cell_latex, escape_latex, format_value)

# Marks a workbook whose cells hold LaTeX source, so importing it again keeps them as they are.
MARK_NAME, MARK_VALUE = "excel2latex", "latex-source"

_NUMERIC = re.compile(r"^[-+\u2212]?(\\\$)?\d[\d,]*(\.\d+)?(\\%)?$|^\$[^$]*\\times 10\^\{[^}]*\}\$$")
_AMSMATH = re.compile(r"\\(text|dfrac|tfrac|binom|operatorname|boldsymbol|tag)\b|\\begin\{(align|cases|[pbvB]?matrix)")
_AMSSYMB = re.compile(r"\\(mathbb|mathfrak|varnothing|lesssim|gtrsim|checkmark)\b")


@dataclass
class GridSheet:
    name: str
    cells: list[list[str]]
    merges: list[tuple[int, int, int, int]] = field(default_factory=list)  # row, col, rows, cols (0-based)
    aligns: list[str] = field(default_factory=list)  # per column: "l", "c", "r" or "" (automatic)
    widths: list[float | None] = field(default_factory=list)  # per column, in pixels (None: default)

    @classmethod
    def from_json(cls, d: dict) -> "GridSheet":
        cells = [[str(v) if v is not None else "" for v in row] for row in d.get("cells") or []]
        merges = [tuple(int(x) for x in m[:4]) for m in d.get("merges") or [] if len(m) >= 4]
        aligns = [a if a in ("l", "c", "r") else "" for a in d.get("aligns") or []]
        widths = [float(w) if isinstance(w, (int, float)) and w > 0 else None for w in d.get("widths") or []]
        return cls(str(d.get("name") or "Sheet"), cells, merges, aligns, widths)

    def to_json(self) -> dict:
        return {"name": self.name, "cells": self.cells, "merges": [list(m) for m in self.merges],
                "aligns": self.aligns, "widths": self.widths}

    @property
    def ncols(self) -> int:
        return max((len(r) for r in self.cells), default=0)

    def text(self, r: int, c: int) -> str:
        if r < len(self.cells) and c < len(self.cells[r]):
            return self.cells[r][c]
        return ""

    def align(self, c: int) -> str:
        return self.aligns[c] if c < len(self.aligns) else ""


# --------------------------------------------------------------------------- #
# Excel -> grid
# --------------------------------------------------------------------------- #


def is_latex_source(wb) -> bool:
    """True for a workbook this app wrote with LaTeX source in its cells."""
    try:
        return any(p.name == MARK_NAME and p.value == MARK_VALUE for p in wb.custom_doc_props)
    except AttributeError:
        return False


def workbook_to_grid(source: Source, mode: str = "auto", opts: Options | None = None) -> tuple[list[GridSheet], str]:
    """Read every sheet of a workbook into grid sheets.

    mode "convert" turns cell values into LaTeX (escaping, number formats, styles,
    line breaks); "latex" takes the cell text as LaTeX source unchanged; "auto" picks
    "latex" for workbooks this app saved with LaTeX source, else "convert".
    Returns the sheets and the mode used.
    """
    opts = opts or Options()
    data = source.read() if hasattr(source, "read") else source
    if isinstance(data, (str, Path)):
        data = Path(data).read_bytes()
    wb_values = _open(data, data_only=True)
    wb_formulas = _open(data, data_only=False)
    if mode == "auto":
        mode = "latex" if is_latex_source(wb_formulas) else "convert"

    sheets = []
    for ws in wb_values.worksheets:
        reader = _SheetReader(ws, wb_formulas[ws.title])
        bounds = _used_bounds(ws, reader)
        nrows, ncols = (bounds[1], bounds[3]) if bounds else (0, 0)
        cells = [["" for _ in range(ncols)] for _ in range(nrows)]
        for row in ws.iter_rows(max_row=nrows, max_col=ncols):
            for cell in row:
                if isinstance(cell, MergedCell):
                    continue
                value = reader.value(cell.row, cell.column)
                if value is None or value == "":
                    continue
                if mode == "latex":
                    text = value if isinstance(value, str) else format_value(value, cell.number_format)
                    text = str(text).replace("\r\n", "\n").replace("\r", "\n")
                else:
                    text = cell_latex(ws, reader, cell.row, cell.column, opts)
                cells[cell.row - 1][cell.column - 1] = text
        merges = []
        for rng in ws.merged_cells.ranges:
            if rng.min_row <= nrows and rng.min_col <= ncols:
                merges.append((rng.min_row - 1, rng.min_col - 1,
                               min(rng.max_row, nrows) - rng.min_row + 1, min(rng.max_col, ncols) - rng.min_col + 1))
        widths: list[float | None] = []
        for c in range(1, ncols + 1):
            dim = ws.column_dimensions.get(get_column_letter(c))
            widths.append(round(dim.width * 7 + 5) if dim is not None and dim.width else None)
        sheets.append(GridSheet(ws.title, cells, merges, [""] * ncols, widths))
    return sheets, mode


# --------------------------------------------------------------------------- #
# Grid -> LaTeX
# --------------------------------------------------------------------------- #


def _cell_tex(text: str, align: str) -> str:
    """Cell source as it goes in the table: line breaks become a \\makecell."""
    text = text.strip().replace("\r\n", "\n")
    if "\n" not in text:
        return text
    body = r" \\ ".join(line.strip() for line in text.split("\n"))
    return rf"\makecell[{align}]{{{body}}}"


def _auto_align(sheet: GridSheet, c: int, body_rows: range) -> str:
    vals = [sheet.text(r, c).strip() for r in body_rows]
    vals = [v for v in vals if v]
    numeric = sum(bool(_NUMERIC.match(v)) for v in vals)
    return "r" if vals and numeric * 2 > len(vals) else "l"


def column_aligns(sheet: GridSheet, header_rows: int = 1) -> list[str]:
    """The alignment of every column: the one chosen, else automatic (numbers right)."""
    body = range(min(header_rows, len(sheet.cells)), len(sheet.cells))
    return [sheet.align(c) or _auto_align(sheet, c, body) for c in range(sheet.ncols)]


def _bounds(sheet: GridSheet) -> tuple[int, int, int, int] | None:
    used = [(r, c) for r, row in enumerate(sheet.cells) for c, v in enumerate(row) if v.strip()]
    for r, c, nr, nc in sheet.merges:
        if sheet.text(r, c).strip():
            used += [(r, c), (r + nr - 1, c + nc - 1)]
    if not used:
        return None
    rows, cols = [u[0] for u in used], [u[1] for u in used]
    return min(rows), max(rows), min(cols), max(cols)


def sheet_grid_to_latex(sheet: GridSheet, opts: Options) -> SheetResult:
    result = SheetResult(name=sheet.name, latex="")
    bounds = _bounds(sheet)
    if bounds is None:
        result.warnings.append(f"Sheet '{sheet.name}' is empty; skipped.")
        return result
    r0, r1, c0, c1 = bounds

    anchors: dict[tuple[int, int], tuple[int, int]] = {}
    covered: dict[tuple[int, int], tuple[int, int]] = {}
    for mr, mc, nr, nc in sheet.merges:
        mr0, mr1 = max(mr, r0), min(mr + nr - 1, r1)
        mc0, mc1 = max(mc, c0), min(mc + nc - 1, c1)
        if mr0 > mr1 or mc0 > mc1 or (mr1 == mr0 and mc1 == mc0):
            continue
        anchors[(mr0, mc0)] = (mr1 - mr0 + 1, mc1 - mc0 + 1)
        for r in range(mr0, mr1 + 1):
            for c in range(mc0, mc1 + 1):
                if (r, c) != (mr0, mc0):
                    covered[(r, c)] = (mr0, mc0)

    body = range(r0 + max(opts.header_rows, 0), r1 + 1)
    aligns = [sheet.align(c) or _auto_align(sheet, c, body) for c in range(c0, c1 + 1)]
    if opts.align:
        spec = opts.align
        if len(re.sub(r"[^lcrpmb]", "", re.sub(r"\{[^}]*\}", "", spec))) != len(aligns):
            result.warnings.append(f"Sheet '{sheet.name}': column spec '{spec}' does not match {len(aligns)} columns.")
    else:
        spec = "".join(aligns)

    rows: list[list[TableCell]] = []
    for r in range(r0, r1 + 1):
        cells: list[TableCell] = []
        c = c0
        while c <= c1:
            if (r, c) in anchors:
                nr, nc = anchors[(r, c)]
                if nr > 1:
                    result.packages.add("multirow")
                merge_align = sheet.align(c) or "c"
                align = merge_align if nc > 1 else aligns[c - c0]
                cells.append(TableCell(_cell_tex(sheet.text(r, c), align), nc, nr, merge_align))
                c += nc
            elif (r, c) in covered:
                nc = anchors[covered[(r, c)]][1]
                cells.append(TableCell("", colspan=nc, placeholder=True))
                c += nc
            else:
                cells.append(TableCell(_cell_tex(sheet.text(r, c), aligns[c - c0])))
                c += 1
        rows.append(cells)

    source = "\n".join(sheet.text(r, c) for r in range(r0, r1 + 1) for c in range(c0, c1 + 1))
    if _AMSMATH.search(source):
        result.packages.add("amsmath")
    if _AMSSYMB.search(source):
        result.packages.add("amssymb")
    _finish_table(result, rows, spec, opts)
    return result


def grid_to_latex(sheets: list[GridSheet], opts: Options | None = None) -> ConversionResult:
    from .converter import wrap_document

    opts = opts or Options()
    results = [sheet_grid_to_latex(s, opts) for s in sheets]
    body = "\n".join(r.latex for r in results if r.latex)
    packages = set().union(*(r.packages for r in results))
    if opts.standalone:
        latex = wrap_document(body, packages)
    else:
        needed = "".join(rf"% \usepackage{{{p}}}" + "\n" for p in sorted(packages))
        latex = (f"% Required packages:\n{needed}\n" if needed else "") + body
    return ConversionResult(sheets=results, latex=latex)


# --------------------------------------------------------------------------- #
# Grid -> Excel
# --------------------------------------------------------------------------- #

_BAD_TITLE = re.compile(r"[\[\]:*?/\\]")


def _new_workbook(sheets: list[GridSheet]) -> tuple[Workbook, list]:
    """A workbook with one worksheet per grid sheet (valid, distinct names), merges and widths."""
    wb = Workbook()
    wb.remove(wb.active)
    used: set[str] = set()
    out = []
    for sheet in sheets or [GridSheet("Sheet1", [])]:
        title = _BAD_TITLE.sub("_", sheet.name).strip("'")[:31] or "Sheet"
        base, n = title, 2
        while title.lower() in used:
            suffix = f" ({n})"
            title, n = base[:31 - len(suffix)] + suffix, n + 1
        used.add(title.lower())
        ws = wb.create_sheet(title)
        for r, c, nr, nc in sheet.merges:
            if nr > 1 or nc > 1:
                ws.merge_cells(start_row=r + 1, start_column=c + 1, end_row=r + nr, end_column=c + nc)
        for c, w in enumerate(sheet.widths):
            if w:
                ws.column_dimensions[get_column_letter(c + 1)].width = round((w - 5) / 7, 2)
        out.append(ws)
    return wb, out


def grid_to_source_xlsx(sheets: list[GridSheet], destination: str | Path | BinaryIO) -> None:
    """A workbook with each cell's LaTeX source as text; importing it again restores the grid."""
    wb, worksheets = _new_workbook(sheets)
    for sheet, ws in zip(sheets, worksheets):
        for r, row in enumerate(sheet.cells):
            for c, text in enumerate(row):
                if not text:
                    continue
                cell = ws.cell(row=r + 1, column=c + 1)
                if isinstance(cell, MergedCell):
                    continue
                cell.value = text
                cell.data_type = "s"  # never let a leading '=' turn into a formula
                if "\n" in text:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
    wb.custom_doc_props.append(StringProperty(name=MARK_NAME, value=MARK_VALUE))
    wb.save(destination)


def grid_to_rendered_xlsx(sheets: list[GridSheet], pictures: dict[int, list[tuple[int, int, bytes, int, int]]],
                          destination: str | Path | BinaryIO, header_rows: int = 1) -> int:
    """A workbook showing each cell as a picture of its typeset LaTeX.

    ``pictures`` maps a sheet's index to (row, col, png, width, height) entries, 0-based,
    drawn by the browser exactly as the editor shows them. Returns the number placed.
    """
    from .rendered import place_pictures

    wb, worksheets = _new_workbook(sheets)
    placed = 0
    for i, (sheet, ws) in enumerate(zip(sheets, worksheets)):
        aligns = column_aligns(sheet, header_rows)
        merged = {(r, c): nc for r, c, nr, nc in sheet.merges if nr > 1 or nc > 1}
        entries = []
        for r, c, png, w, h in pictures.get(i, []):
            if (r, c) in merged and merged[(r, c)] > 1:
                align = sheet.align(c) or "c"
            else:
                align = aligns[c] if c < len(aligns) else "l"
            entries.append((r + 1, c + 1, png, w, h, align))
        place_pictures(ws, entries)
        placed += len(entries)
    wb.save(destination)
    return placed
