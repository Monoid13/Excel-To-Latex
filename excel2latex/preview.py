"""Render the generated LaTeX tables as HTML, so they can be previewed without TeX.

Each cell's HTML is produced by reading back the LaTeX that was generated for it,
so the preview shows exactly what the .tex file contains.
"""

from __future__ import annotations

import html
import re

from .converter import SheetResult

# Text-mode symbols produced by escape_latex().
_SYMBOLS = {
    "textbackslash": "\\",
    "textasciitilde": "~",
    "textasciicircum": "^",
    "textless": "<",
    "textgreater": ">",
    "textbar": "|",
}
_WRAPPERS = {"textbf": "b", "textit": "i", "underline": "u", "texttt": "code"}
_CMD = re.compile(r"\\([A-Za-z]+)(\{\})?|\\(.)", re.S)


def _group(s: str, start: int) -> tuple[str, int]:
    """Return the contents of the {...} group starting at s[start] and the index after it."""
    if start >= len(s) or s[start] != "{":
        return "", start
    depth, i = 0, start
    while i < len(s):
        ch = s[i]
        if ch == "\\":
            i += 2
            continue
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                return s[start + 1 : i], i + 1
        i += 1
    return s[start + 1 :], len(s)


def _split_lines(s: str) -> list[str]:
    r"""Split on the \\ line breaks that are not inside a {...} group."""
    lines, depth, start, i = [], 0, 0, 0
    while i < len(s):
        ch = s[i]
        if ch == "\\":
            if depth == 0 and s.startswith("\\\\", i):
                lines.append(s[start:i].strip())
                i += 2
                start = i
                continue
            i += 2
            continue
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
        i += 1
    lines.append(s[start:].strip())
    return lines


def _math_to_html(m: str) -> str:
    """The only math the converter emits: '1.5 \\times 10^{-7}'."""
    out = html.escape(m.replace(r"\times", "×").strip())
    out = re.sub(r"\^\{([^}]*)\}", lambda g: f"<sup>{g.group(1).replace('-', '−')}</sup>", out)
    return re.sub(r"\s+", " ", out)


def latex_to_html(s: str) -> str:
    """Convert the LaTeX subset produced by the converter into safe HTML."""
    out: list[str] = []
    i = 0
    while i < len(s):
        ch = s[i]
        if ch == "\\":
            m = _CMD.match(s, i)
            if m.group(3) is not None:  # \& \% \$ \# \_ \{ \}
                out.append(html.escape(m.group(3)))
                i = m.end()
                continue
            name = m.group(1)
            if name in _SYMBOLS:
                out.append(html.escape(_SYMBOLS[name]))
                i = m.end()
            elif name == "makecell":  # \makecell[l]{line \\ line}: a cell with line breaks
                j = m.end()
                if s.startswith("[", j):
                    j = s.find("]", j) + 1 or len(s)
                inner, i = _group(s, j)
                out.append("<br>".join(latex_to_html(line) for line in _split_lines(inner)))
            elif name in _WRAPPERS:
                inner, i = _group(s, i + 1 + len(name))
                tag = _WRAPPERS[name]
                out.append(f"<{tag}>{latex_to_html(inner)}</{tag}>")
            else:  # unknown command: show it literally
                out.append(html.escape(m.group(0)))
                i = m.end()
        elif ch == "$":
            end = s.find("$", i + 1)
            end = len(s) if end == -1 else end
            out.append(_math_to_html(s[i + 1 : end]))
            i = end + 1
        else:
            out.append(html.escape(ch))
            i += 1
    return "".join(out)


def _column_aligns(spec: str) -> list[str]:
    spec = re.sub(r"\{[^}]*\}", "", spec)
    return [{"l": "left", "c": "center", "r": "right"}.get(ch, "left") for ch in spec if ch in "lcrpmb"]


def sheet_to_html(sheet: SheetResult, number: int | None = None) -> str:
    """HTML preview of one converted sheet, styled like a typeset LaTeX table."""
    if not sheet.rows:
        return ""
    aligns = _column_aligns(sheet.spec)
    cls = "tex-table booktabs" if sheet.booktabs else "tex-table hlines"
    parts = [f'<figure class="tex-figure"><table class="{cls}">']
    if sheet.caption is not None:
        label = f"Table {number}: " if number else ""
        parts.append(f"<caption>{label}{latex_to_html(sheet.caption)}</caption>")

    for r, row in enumerate(sheet.rows):
        row_cls = []
        if r == 0:
            row_cls.append("first")
        if r == len(sheet.rows) - 1:
            row_cls.append("last")
        if sheet.header_rows and r == sheet.header_rows - 1:
            row_cls.append("header-end")
        parts.append(f'<tr class="{" ".join(row_cls)}">')
        col = 0
        for cell in row:
            if cell.placeholder:  # covered by a cell above with rowspan
                col += cell.colspan
                continue
            if cell.colspan > 1:
                align = {"l": "left", "r": "right"}.get(cell.align, "center")
            else:
                align = aligns[col] if col < len(aligns) else "left"
            attrs = f' style="text-align:{align}"'
            if cell.colspan > 1:
                attrs += f' colspan="{cell.colspan}"'
            if cell.rowspan > 1:
                attrs += f' rowspan="{cell.rowspan}"'
            parts.append(f"<td{attrs}>{latex_to_html(cell.latex)}</td>")
            col += cell.colspan
        parts.append("</tr>")
    parts.append("</table></figure>")
    return "".join(parts)


PREVIEW_CSS = """
.tex-figure { margin: 1.5rem 0; overflow-x: auto; text-align: center; }
.tex-table { border-collapse: collapse; margin: 0 auto; font-size: 1rem;
  font-family: "Latin Modern Roman", "CMU Serif", "Computer Modern Serif", "Times New Roman", serif; }
.tex-table caption { caption-side: top; padding-bottom: .6em; white-space: nowrap; }
.tex-table td { padding: .15em .6em; height: 1.25em; vertical-align: middle; white-space: nowrap; }
.tex-table code { font-family: "Latin Modern Mono", "CMU Typewriter Text", monospace; }
/* top/bottom rules on the table itself, so they also run under merged cells */
.tex-table.booktabs { border-top: 1.6px solid #000; border-bottom: 1.6px solid #000; }
.tex-table.booktabs tr.first td { padding-top: .35em; }
.tex-table.booktabs tr.last td { padding-bottom: .35em; }
.tex-table.booktabs tr.header-end td { border-bottom: 1px solid #000; padding-bottom: .3em; }
.tex-table.booktabs tr.header-end + tr td { padding-top: .3em; }
.tex-table.hlines { border-top: 1px solid #000; border-bottom: 1px solid #000; }
.tex-table.hlines tr.header-end td { border-bottom: 1px solid #000; }
"""
