import io

import pytest
from openpyxl import Workbook
from openpyxl.styles import Font

from excel2latex import Options, escape_latex, format_value, workbook_to_latex
from excel2latex.pdf import compile_pdf, pdflatex_available
from excel2latex.preview import latex_to_html, sheet_to_html


@pytest.mark.parametrize("raw", [
    "a & b", "50% of $5 #1", "x_y {z}", "~^", r"C:\dir\file", "<b>not bold</b> | pipe", "plain",
])
def test_escaped_text_reads_back_exactly(raw):
    import html
    assert html.unescape(latex_to_html(escape_latex(raw))) == raw


def test_styles_and_math():
    assert latex_to_html(r"\textbf{\textit{\underline{A \& B}}}") == "<b><i><u>A &amp; B</u></i></b>"
    assert latex_to_html(r"\texttt{=SUM(A1:A2)}") == "<code>=SUM(A1:A2)</code>"
    assert latex_to_html(format_value(1.5e-7)) == "1.5 × 10<sup>−7</sup>"
    assert latex_to_html(r"\textbf{\{nested\}}") == "<b>{nested}</b>"


def _merged_sheet():
    wb = Workbook()
    ws = wb.active
    ws.title = "T"
    ws["A1"] = "Group"
    ws.merge_cells("A1:B1")
    ws["C1"] = "Tall"
    ws.merge_cells("C1:C2")
    ws["A2"], ws["B2"] = "a", "b"
    ws["A3"], ws["B3"], ws["C3"] = 1, 2, 3
    ws["A1"].font = Font(bold=True)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_sheet_preview_structure():
    sheet = workbook_to_latex(_merged_sheet()).sheets[0]
    out = sheet_to_html(sheet, 1)
    assert "<caption>Table 1: T</caption>" in out
    assert '<td style="text-align:center" colspan="2"><b>Group</b></td>' in out
    assert '<td style="text-align:right" rowspan="2">Tall</td>' in out
    # the cell covered by the rowspan is not emitted again
    second_row = out.split("<tr")[2]
    assert second_row.count("<td") == 2
    assert out.count('class="first') == 1 and out.count("header-end") == 1


def test_hline_preview_and_no_caption():
    sheet = workbook_to_latex(_merged_sheet(), Options(booktabs=False, caption=False, header_rows=0)).sheets[0]
    out = sheet_to_html(sheet)
    assert "hlines" in out and "<caption>" not in out and "header-end" not in out


def test_align_spec_is_validated():
    with pytest.raises(ValueError, match="Invalid column spec"):
        workbook_to_latex(_merged_sheet(), Options(align=r"l}\input{/etc/passwd"))
    tex = workbook_to_latex(_merged_sheet(), Options(align="l|cp{2cm}")).latex
    assert r"\begin{tabular}{l|cp{2cm}}" in tex


@pytest.mark.skipif(not pdflatex_available(), reason="pdflatex not installed")
def test_pdf_compiles():
    assert compile_pdf(workbook_to_latex(_merged_sheet()).document()).startswith(b"%PDF")


def test_line_breaks_render_as_separate_lines():
    assert latex_to_html(r"\makecell[l]{One \\ Two \& three}") == "One<br>Two &amp; three"
    assert latex_to_html(r"\makecell[r]{\textbf{A} \\  \\ \textbf{B}}") == "<b>A</b><br><br><b>B</b>"
    # A backslash typed in a cell is \textbackslash{}, never mistaken for a line break.
    assert latex_to_html(r"\makecell[l]{C:\textbackslash{} \\ D}") == "C:\\<br>D"
    wb = Workbook()
    wb.active.append(["Head"])
    wb.active.append(["line 1\nline 2"])
    buf = io.BytesIO()
    wb.save(buf)
    html_out = sheet_to_html(workbook_to_latex(buf.getvalue()).sheets[0])
    assert "<td" in html_out and ">line 1<br>line 2</td>" in html_out
