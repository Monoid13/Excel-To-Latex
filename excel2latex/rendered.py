"""Typeset each cell's LaTeX as a picture and build a workbook that shows the pictures.

No TeX installation is needed: the LaTeX subset the converter produces (escapes,
bold/italic/underline/typewriter, line breaks, scientific notation) is drawn with
Pillow in Latin Modern, LaTeX's default typeface. Characters Latin Modern lacks
(Chinese, Greek, ...) are drawn with a system font, as a browser would.
"""

from __future__ import annotations

import copy
import io
import os
import re
from dataclasses import dataclass, replace
from functools import lru_cache
from pathlib import Path
from typing import BinaryIO

from openpyxl.cell.cell import MergedCell
from openpyxl.drawing.image import Image as XlImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.worksheet.dimensions import ColumnDimension
from PIL import Image, ImageDraw, ImageFont

from .converter import Options, Source, _open, _selected, _SheetReader, _is_numeric, cell_latex
from .preview import _CMD, _SYMBOLS, _group, _split_lines

FONT_SIZE_PT = 11  # Excel's default size, so the pictures sit naturally in the cells
SCALE = 2  # drawn at twice the displayed size, so they stay sharp when zoomed or on high-DPI screens
PAD = 4  # space between a picture and its cell border, in screen pixels

_FONT_DIR = Path(__file__).with_name("fonts")
_LM = {
    (False, False, False): "lmroman10-regular.otf",
    (True, False, False): "lmroman10-bold.otf",
    (False, True, False): "lmroman10-italic.otf",
    (True, True, False): "lmroman10-bolditalic.otf",
}
_LM_MONO = "lmmono10-regular.otf"

_WIN = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
_MAC = Path("/System/Library/Fonts")
_LINUX = Path("/usr/share/fonts")
# System fonts for characters Latin Modern does not have, by (bold, italic): first one
# that has the character wins. Times for Greek/Cyrillic, Song/Hei for Chinese (as ctex does).
_FALLBACKS = {
    (False, False): [_WIN / "times.ttf", _WIN / "simsun.ttc", _WIN / "msyh.ttc",
                     _MAC / "Supplemental/Times New Roman.ttf", _MAC / "Supplemental/Songti.ttc",
                     _MAC / "PingFang.ttc", _LINUX / "truetype/dejavu/DejaVuSerif.ttf",
                     _LINUX / "opentype/noto/NotoSerifCJK-Regular.ttc",
                     _LINUX / "opentype/noto/NotoSansCJK-Regular.ttc",
                     _LINUX / "truetype/wqy/wqy-zenhei.ttc", _WIN / "seguisym.ttf"],
    (True, False): [_WIN / "timesbd.ttf", _WIN / "simhei.ttf", _WIN / "msyhbd.ttc",
                    _MAC / "Supplemental/Times New Roman Bold.ttf", _MAC / "STHeiti Medium.ttc",
                    _LINUX / "truetype/dejavu/DejaVuSerif-Bold.ttf",
                    _LINUX / "opentype/noto/NotoSerifCJK-Bold.ttc"],
    (False, True): [_WIN / "timesi.ttf", _MAC / "Supplemental/Times New Roman Italic.ttf",
                    _LINUX / "truetype/dejavu/DejaVuSerif-Italic.ttf"],
    (True, True): [_WIN / "timesbi.ttf", _MAC / "Supplemental/Times New Roman Bold Italic.ttf",
                   _LINUX / "truetype/dejavu/DejaVuSerif-BoldItalic.ttf"],
}


@dataclass(frozen=True)
class Run:
    """A piece of text drawn in one style."""

    text: str
    bold: bool = False
    italic: bool = False
    underline: bool = False
    mono: bool = False
    sup: bool = False


# --------------------------------------------------------------------------- #
# LaTeX -> lines of styled runs
# --------------------------------------------------------------------------- #

_STYLE_CMDS = {"textbf": "bold", "textit": "italic", "underline": "underline", "texttt": "mono"}


def _math_runs(m: str, style: Run) -> list[Run]:
    """The only math the converter emits: '1.5 \\times 10^{-7}'."""
    runs: list[Run] = []
    for part in re.split(r"(\^\{[^}]*\})", m):
        if part.startswith("^{"):
            runs.append(replace(style, text=part[2:-1].replace("-", "\u2212"), sup=True))
        elif part.strip():
            text = re.sub(r"\s+", " ", part.replace(r"\times", " \u00d7 ")).strip()
            runs.append(replace(style, text=text + (" " if part.endswith(" ") else "")))
    return runs


def _parse(s: str, style: Run) -> list[list[Run]]:
    """Parse LaTeX into lines of runs (several lines only for \\makecell)."""
    lines: list[list[Run]] = [[]]
    i = 0
    while i < len(s):
        ch = s[i]
        if ch == "\\":
            m = _CMD.match(s, i)
            if m.group(3) is not None:  # \& \% \$ \# \_ \{ \}
                lines[-1].append(replace(style, text=m.group(3)))
                i = m.end()
                continue
            name = m.group(1)
            if name in _SYMBOLS:
                lines[-1].append(replace(style, text=_SYMBOLS[name]))
                i = m.end()
            elif name == "makecell":
                j = m.end()
                if s.startswith("[", j):
                    j = s.find("]", j) + 1 or len(s)
                inner, i = _group(s, j)
                for n, line in enumerate(_split_lines(inner)):
                    if n:
                        lines.append([])
                    lines[-1].extend(run for sub in _parse(line, style) for run in sub)
            elif name in _STYLE_CMDS:
                inner, i = _group(s, i + 1 + len(name))
                inner_lines = _parse(inner, replace(style, **{_STYLE_CMDS[name]: True}))
                lines[-1].extend(inner_lines[0])
                lines.extend(inner_lines[1:])
            else:  # anything else: show it literally
                lines[-1].append(replace(style, text=m.group(0)))
                i = m.end()
        elif ch == "$":
            end = s.find("$", i + 1)
            end = len(s) if end == -1 else end
            lines[-1].extend(_math_runs(s[i + 1:end], style))
            i = end + 1
        else:
            j = i
            while j < len(s) and s[j] not in "\\$":
                j += 1
            lines[-1].append(replace(style, text=s[i:j]))
            i = j
    return lines


def latex_lines(latex: str) -> list[list[Run]]:
    return _parse(latex, Run(""))


# --------------------------------------------------------------------------- #
# Drawing
# --------------------------------------------------------------------------- #


@lru_cache(maxsize=None)
def _font(path: str, size: int) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(path, size)


@lru_cache(maxsize=None)
def _ink(path: str, ch: str) -> bytes:
    im = Image.new("L", (48, 48))
    ImageDraw.Draw(im).text((8, 4), ch, font=_font(path, 32), fill=255)
    return im.tobytes()


def _has_glyph(path: str, ch: str) -> bool:
    if ch.isspace():
        return True
    return _ink(path, ch) != _ink(path, "\U0010fffd")  # private-use: drawn as the "missing" box


def _primary(run: Run) -> str:
    name = _LM_MONO if run.mono else _LM[(run.bold, run.italic, False)]
    return str(_FONT_DIR / name)


@lru_cache(maxsize=None)
def _font_for(primary: str, bold: bool, italic: bool, ch: str) -> str:
    if _has_glyph(primary, ch):
        return primary
    for style in ((bold, italic), (bold, False), (False, False)):
        for path in _FALLBACKS[style]:
            if path.is_file() and _has_glyph(str(path), ch):
                return str(path)
    return primary


def _segments(run: Run) -> list[tuple[str, str]]:
    """Split a run into (font path, text) pieces, switching font where a glyph is missing."""
    primary = _primary(run)
    out: list[tuple[str, str]] = []
    for ch in run.text:
        path = _font_for(primary, run.bold, run.italic, ch)
        if out and out[-1][0] == path:
            out[-1] = (path, out[-1][1] + ch)
        else:
            out.append((path, ch))
    return out


def render_png(latex: str, align: str = "l") -> tuple[bytes, int, int]:
    """Draw a cell's LaTeX. Returns PNG bytes and the size to display it at, in pixels."""
    size = round(FONT_SIZE_PT * 96 / 72 * SCALE)
    sup_size = round(size * 0.7)
    lines = latex_lines(latex)
    ascent, descent = _font(_primary(Run("")), size).getmetrics()
    line_h = round(size * 1.2)

    # Measure.
    laid_out: list[tuple[float, list[tuple[Run, str, str, int, float]]]] = []
    for line in lines:
        x, pieces = 0.0, []
        for run in line:
            fsize = sup_size if run.sup else size
            for path, text in _segments(run):
                w = _font(path, fsize).getlength(text)
                pieces.append((run, path, text, fsize, x))
                x += w
        laid_out.append((x, pieces))
    width = max(1, round(max(w for w, _ in laid_out)) + 2)
    height = max(1, line_h * (len(lines) - 1) + ascent + descent)

    im = Image.new("RGBA", (width, height), (255, 255, 255, 0))
    draw = ImageDraw.Draw(im)
    for n, (line_w, pieces) in enumerate(laid_out):
        dx = {"c": (width - line_w) / 2, "r": width - line_w - 1}.get(align, 1)
        baseline = ascent + n * line_h
        for run, path, text, fsize, x in pieces:
            font = _font(path, fsize)
            y = baseline - (round(size * 0.38) if run.sup else 0)
            draw.text((dx + x, y), text, font=font, fill=(0, 0, 0, 255), anchor="ls")
            if run.underline:
                uy = baseline + max(2, round(size * 0.1))
                draw.line([(dx + x, uy), (dx + x + font.getlength(text), uy)],
                          fill=(0, 0, 0, 255), width=max(1, round(size / 18)))
    buf = io.BytesIO()
    im.save(buf, "PNG", optimize=True)
    return buf.getvalue(), -(-width // SCALE), -(-height // SCALE)


# --------------------------------------------------------------------------- #
# Workbook with pictures
# --------------------------------------------------------------------------- #

_DEFAULT_COL_CHARS = 8.43  # Excel's default column width (64 px)
_DEFAULT_ROW_PT = 15.0  # Excel's default row height (20 px)


def _split_column_ranges(ws, upto: int) -> None:
    """Give every column up to ``upto`` its own width entry.

    Excel stores one entry for a run of equal columns (<col min=2 max=6>); widening a
    single column inside it would otherwise write overlapping entries, which Excel rejects.
    """
    for dim in list(ws.column_dimensions.values()):
        if not dim.min or not dim.max or dim.max == dim.min or dim.min > upto:
            continue
        for c in range(dim.min, min(dim.max, upto) + 1):
            single = copy.copy(dim)
            single.index, single.min, single.max = get_column_letter(c), c, c
            ws.column_dimensions[single.index] = single
        if dim.max > upto:
            rest = copy.copy(dim)
            rest.index, rest.min = get_column_letter(upto + 1), upto + 1
            ws.column_dimensions[rest.index] = rest


def _col_px(ws, col: int) -> int:
    dim = ws.column_dimensions.get(get_column_letter(col))
    chars = (dim.width if dim is not None and dim.width
             else ws.sheet_format.defaultColWidth or _DEFAULT_COL_CHARS)
    return round(chars * 7 + 5)


def _row_px(ws, row: int) -> int:
    dim = ws.row_dimensions.get(row)
    pt = dim.height if dim is not None and dim.height else (ws.sheet_format.defaultRowHeight or _DEFAULT_ROW_PT)
    return round(pt * 96 / 72)


def _anchor(ws, row: int, col: int, x: int, y: int, w: int, h: int) -> OneCellAnchor:
    """Anchor at (x, y) pixels from the top-left of the cell, moving to later cells if needed."""
    while x >= _col_px(ws, col):
        x -= _col_px(ws, col)
        col += 1
    while y >= _row_px(ws, row):
        y -= _row_px(ws, row)
        row += 1
    marker = AnchorMarker(col=col - 1, colOff=pixels_to_EMU(x), row=row - 1, rowOff=pixels_to_EMU(y))
    return OneCellAnchor(_from=marker, ext=XDRPositiveSize2D(pixels_to_EMU(w), pixels_to_EMU(h)))


def _align(cell, value) -> str:
    h = cell.alignment.horizontal
    if h in ("center", "centerContinuous"):
        return "c"
    if h == "right" or (h in (None, "general") and _is_numeric(value)):
        return "r"
    return "l"


def convert_rendered(source: Source, destination: str | Path | BinaryIO, opts: Options | None = None) -> int:
    """Write a copy of the workbook in which every entry is shown as its typeset LaTeX.

    Each cell's value is replaced by a picture of the rendered LaTeX, placed in the
    cell with the cell's alignment; columns and rows grow where a picture needs the
    room. Returns the number of cells drawn.
    """
    opts = opts or Options()
    data = source.read() if hasattr(source, "read") else source
    wb_values = _open(data, data_only=True)
    wb_out = _open(data, data_only=False)

    drawn = 0
    for ws in _selected(wb_out, opts.sheets):
        ws_val = wb_values[ws.title]
        reader = _SheetReader(ws_val, ws)
        pictures = []  # (row, col, png, w, h, align)
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell, MergedCell) or cell.value is None:
                    continue
                value = reader.value(cell.row, cell.column)
                align = _align(cell, value)
                latex = cell_latex(ws_val, reader, cell.row, cell.column, opts, align)
                cell.value = None
                if not latex:
                    continue
                png, w, h = render_png(latex, align)
                pictures.append((cell.row, cell.column, png, w, h, align))

        place_pictures(ws, pictures)
        drawn += len(pictures)
    wb_out.save(destination)
    return drawn


def place_pictures(ws, pictures: list[tuple[int, int, bytes, int, int, str]]) -> None:
    """Put pictures in cells: (row, col, png, width, height, align l/c/r), 1-based.

    Columns and rows grow where a picture needs the room; a merged cell's picture
    uses the whole merged area, growing it through its last column / row.
    """
    merged = {(r.min_row, r.min_col): r for r in ws.merged_cells.ranges}
    _split_column_ranges(ws, ws.max_column)
    for r, c, _, w, h, _ in sorted(pictures, key=lambda p: (p[0], p[1]) in merged):
        rng = merged.get((r, c))
        r1, c1 = (rng.max_row, rng.max_col) if rng else (r, c)
        # A merged area grows through its last column / row only.
        extra_w = w + 2 * PAD - sum(_col_px(ws, cc) for cc in range(c, c1 + 1))
        if extra_w > 0:
            letter = get_column_letter(c1)
            new_px = _col_px(ws, c1) + extra_w  # measured before a new entry gets openpyxl's width 13
            if letter not in ws.column_dimensions:
                ws.column_dimensions[letter] = ColumnDimension(ws, index=letter)
            ws.column_dimensions[letter].width = round((new_px - 5) / 7 + 0.5, 2)
        extra_h = h + 2 * PAD - sum(_row_px(ws, rr) for rr in range(r, r1 + 1))
        if extra_h > 0:
            ws.row_dimensions[r1].height = round((_row_px(ws, r1) + extra_h) * 72 / 96, 2)

    for r, c, png, w, h, align in pictures:
        rng = merged.get((r, c))
        r1, c1 = (rng.max_row, rng.max_col) if rng else (r, c)
        area_w = sum(_col_px(ws, cc) for cc in range(c, c1 + 1))
        area_h = sum(_row_px(ws, rr) for rr in range(r, r1 + 1))
        x = {"c": (area_w - w) // 2, "r": area_w - w - PAD}.get(align, PAD)
        y = (area_h - h) // 2
        img = XlImage(io.BytesIO(png))
        img.anchor = _anchor(ws, r, c, max(0, x), max(0, y), w, h)
        ws.add_image(img)
