import io

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from excel2latex import Options, convert_cells
from excel2latex.grid import (GridSheet, column_aligns, grid_to_latex, grid_to_rendered_xlsx, grid_to_source_xlsx,
                              is_latex_source, workbook_to_grid)
from excel2latex.rendered import render_png


def _xlsx(wb: Workbook) -> bytes:
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _sample() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Item", "Price & tax"])
    ws.append(["Apple", 1.5])
    ws.append(["Pear\n(organic)", 12])
    ws.append(["Total across", None])
    ws.merge_cells("A4:B4")
    ws["A1"].font = Font(bold=True)
    ws["B2"].number_format = "0.00"
    ws.column_dimensions["A"].width = 20
    return _xlsx(wb)


def test_import_converts_values_to_latex():
    sheets, mode = workbook_to_grid(_sample())
    assert mode == "convert"
    s = sheets[0]
    assert s.name == "Data"
    assert s.cells == [
        [r"\textbf{Item}", r"Price \& tax"],
        ["Apple", "1.50"],
        [r"\makecell[l]{Pear \\ (organic)}", "12"],
        ["Total across", ""],
    ]
    assert s.merges == [(3, 0, 1, 2)]
    assert s.widths[0] == 145 and s.widths[1] is None


def test_source_xlsx_round_trip_keeps_latex(tmp_path):
    sheets = [GridSheet("My: sheet", [[r"$\frac{a}{b}$", "=not a formula"], ["two\nlines", r"50\%"]],
                        merges=[(1, 0, 1, 2)], aligns=["c", ""], widths=[120, None])]
    out = tmp_path / "src.xlsx"
    grid_to_source_xlsx(sheets, out)
    wb = load_workbook(out)
    assert is_latex_source(wb)
    assert wb.active.title == "My_ sheet"
    assert wb.active["B1"].value == "=not a formula" and wb.active["B1"].data_type == "s"
    back, mode = workbook_to_grid(out.read_bytes())
    assert mode == "latex"
    assert back[0].cells == [[r"$\frac{a}{b}$", "=not a formula"], ["two\nlines", ""]]
    assert back[0].merges == [(1, 0, 1, 2)]


def test_convert_cells_output_is_imported_as_latex(tmp_path):
    out = tmp_path / "cells.xlsx"
    convert_cells(_sample(), out)
    sheets, mode = workbook_to_grid(out.read_bytes())
    assert mode == "latex"
    assert sheets[0].cells[0][1] == r"Price \& tax"  # not escaped twice


def test_grid_to_latex_table():
    sheet = GridSheet("Results", [
        ["", "", ""],
        ["", r"\textbf{Name}", r"\textbf{Value}"],
        ["", r"$\alpha$", "1.5"],
        ["", "two\nlines", r"25\%"],
        ["", r"\text{merged}", ""],
    ], merges=[(4, 1, 1, 2)])
    res = grid_to_latex([sheet], Options())
    tex = res.latex
    assert r"\begin{tabular}{lr}" in tex  # empty border trimmed, numbers right-aligned
    assert r"$\alpha$ & 1.5 \\" in tex
    assert r"\makecell[l]{two \\ lines} & 25\% \\" in tex
    assert r"\multicolumn{2}{c}{\text{merged}} \\" in tex
    assert r"% \usepackage{amsmath}" in tex and r"% \usepackage{makecell}" in tex
    assert res.sheets[0].caption == "Results"

    sheet.aligns = ["", "c", "c"]
    assert r"\begin{tabular}{cc}" in grid_to_latex([sheet], Options()).latex
    assert column_aligns(sheet, 1) == ["l", "c", "c"]

    empty = grid_to_latex([GridSheet("Empty", [["", " "]])], Options())
    assert empty.sheets[0].warnings and "tabular" not in empty.latex


def test_rendered_xlsx_from_pictures(tmp_path):
    sheet = GridSheet("S", [["Name", "Value"], ["x", "2"], ["merged", ""]], merges=[(2, 0, 1, 2)])
    png, w, h = render_png("Name")
    pictures = {0: [(0, 0, png, w, h), (1, 1, png, w, h), (2, 0, png, w, h)]}
    out = tmp_path / "r.xlsx"
    assert grid_to_rendered_xlsx([sheet], pictures, out) == 3
    ws = load_workbook(out).active
    assert len(ws._images) == 3
    assert [str(r) for r in ws.merged_cells.ranges] == ["A3:B3"]
