import io

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from PIL import Image

from excel2latex.cli import main as cli_main
from excel2latex.rendered import Run, convert_rendered, latex_lines, render_png


def _xlsx(wb: Workbook) -> bytes:
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_latex_is_parsed_into_styled_lines():
    lines = latex_lines(r"\makecell[l]{\textbf{A \& B} \\ \textit{x}\textless{}y}")
    assert lines == [
        [Run("A ", bold=True), Run("&", bold=True), Run(" B", bold=True)],
        [Run("x", italic=True), Run("<"), Run("y")],
    ]
    sci = latex_lines(r"$1.5 \times 10^{-7}$")[0]
    assert "".join(r.text for r in sci if not r.sup).strip() == "1.5 × 10"
    assert [r.text for r in sci if r.sup] == ["−7"]


def test_render_png_size_grows_with_lines():
    one, w1, h1 = render_png("Hello")
    two, w2, h2 = render_png(r"\makecell[l]{Hello \\ World}")
    assert one.startswith(b"\x89PNG") and two.startswith(b"\x89PNG")
    assert h2 > h1 > 10 and w1 > 10
    im = Image.open(io.BytesIO(one))
    assert im.mode == "RGBA" and im.getextrema()[3][1] == 255  # something was drawn


def test_rendered_workbook_shows_pictures_in_place(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.append(["Name", "Value"])
    ws.append(["A long piece of text\non two lines", 0.25])
    ws.append(["Merged across", None])
    ws.merge_cells("A3:B3")
    ws["A1"].font = Font(bold=True)
    ws["B2"].number_format = "0%"
    # A width stored for a run of columns, as Excel saves it.
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["B"].min, ws.column_dimensions["B"].max = 2, 5

    out = tmp_path / "rendered.xlsx"
    assert convert_rendered(_xlsx(wb), out) == 5
    res = load_workbook(out).active
    assert len(res._images) == 5
    assert all(c.value is None for row in res.iter_rows() for c in row)
    assert ("A3:B3" in [str(r) for r in res.merged_cells.ranges])
    # Column A grew to fit the long text; the two-line row grew taller.
    assert res.column_dimensions["A"].width > 8.43
    assert res.row_dimensions[2].height > 15
    # The column range was split, never left overlapping a single-column entry.
    spans = sorted((d.min, d.max) for d in res.column_dimensions.values())
    assert all(a[1] < b[0] for a, b in zip(spans, spans[1:]))


def test_cli_rendered(tmp_path, capsys):
    wb = Workbook()
    wb.active.append(["x", 1])
    src = tmp_path / "in.xlsx"
    wb.save(src)
    assert cli_main([str(src), "--rendered", "-o", str(tmp_path / "out.xlsx")]) == 0
    assert "2 cells drawn" in capsys.readouterr().err
    assert cli_main([str(src), "--rendered"]) == 2


def test_merged_area_grows_only_its_last_column(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "ab"
    ws["A2"] = "A much longer heading that spans two columns"
    ws.merge_cells("A2:B2")
    out = tmp_path / "rendered.xlsx"
    convert_rendered(_xlsx(wb), out)
    dims = load_workbook(out).active.column_dimensions
    assert "A" not in dims or not dims["A"].width  # "ab" fits the default width
    assert dims["B"].width > 8.43
