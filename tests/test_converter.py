import datetime as dt
import io

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font

from excel2latex import Options, convert_cells, escape_latex, format_value, workbook_to_latex
from excel2latex.cli import main as cli_main


def _xlsx(wb: Workbook) -> bytes:
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@pytest.fixture
def sample() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Results & Data"
    ws.append(["Name", "Score", "Share"])
    ws.append(["A_1 & co", 12, 0.25])
    ws.append(["50% off $5 #1", 3.5, 0.125])
    for c in ws[1]:
        c.font = Font(bold=True)
    ws["C2"].number_format = "0%"
    ws["C3"].number_format = "0.0%"
    return _xlsx(wb)


# --- escaping / values ------------------------------------------------------ #

@pytest.mark.parametrize("raw, expected", [
    ("a&b", r"a\&b"),
    ("100%", r"100\%"),
    ("$x_1$", r"\$x\_1\$"),
    ("#{}", r"\#\{\}"),
    ("~^", r"\textasciitilde{}\textasciicircum{}"),
    ("C:\\path", r"C:\textbackslash{}path"),
    ("a<b>c|d", r"a\textless{}b\textgreater{}c\textbar{}d"),
    ("two\nlines", "two lines"),
    ("plain text", "plain text"),
])
def test_escape(raw, expected):
    assert escape_latex(raw) == expected


def test_escape_backslash_not_double_escaped():
    # the braces produced for \textbackslash{} must not be escaped again
    assert escape_latex("\\{") == r"\textbackslash{}\{"


@pytest.mark.parametrize("value, fmt, expected", [
    (None, None, ""),
    (True, None, "TRUE"),
    (42, "General", "42"),
    (3.0, "General", "3"),
    (0.1 + 0.2, "General", "0.3"),
    (1.5e-7, "General", r"$1.5 \times 10^{-7}$"),
    (3.14159, "0.00", "3.14"),
    (1234567.891, "#,##0.00", "1,234,567.89"),
    (0.256, "0.0%", r"25.6\%"),
    (0.5, "0%", r"50\%"),
    (12345, "0.00E+00", r"$1.23 \times 10^{4}$"),
    (9.5, '"$"#,##0.00', r"\$9.50"),
    (9.5, '#,##0.00 "kg"', "9.50 kg"),
    (7, "[$€-407]#,##0", "€7"),
    (dt.datetime(2024, 3, 1), None, "2024-03-01"),
    (dt.datetime(2024, 3, 1, 14, 5), None, "2024-03-01 14:05"),
    (dt.date(2024, 3, 1), None, "2024-03-01"),
    (dt.time(9, 30), None, "09:30"),
    (dt.timedelta(hours=26, minutes=3), None, "26:03:00"),
    ("R&D", None, r"R\&D"),
])
def test_format_value(value, fmt, expected):
    assert format_value(value, fmt) == expected


# --- tables ----------------------------------------------------------------- #

def test_basic_table(sample):
    res = workbook_to_latex(sample)
    tex = res.latex
    assert r"\begin{table}[htbp]" in tex
    assert r"\caption{Results \& Data}" in tex
    assert r"\label{tab:results-data}" in tex
    assert r"\begin{tabular}{lrr}" in tex
    assert r"\textbf{Name} & \textbf{Score} & \textbf{Share} \\" in tex
    assert r"A\_1 \& co & 12 & 25\% \\" in tex
    assert r"50\% off \$5 \#1 & 3.5 & 12.5\% \\" in tex
    lines = tex.splitlines()
    assert lines.index(r"    \midrule") == lines.index(r"    \textbf{Name} & \textbf{Score} & \textbf{Share} \\") + 1
    assert "% \\usepackage{booktabs}" in tex
    assert res.warnings == []


def test_options_hline_nofloat_nostyles(sample):
    opts = Options(booktabs=False, float_env=False, styles=False, header_rows=0)
    tex = workbook_to_latex(sample, opts).latex
    assert r"\begin{table}" not in tex and r"\caption" not in tex
    assert tex.count(r"\hline") == 2  # top and bottom only (no header rule)
    assert r"\textbf" not in tex
    assert "booktabs" not in tex
    assert tex.splitlines()[1] == r"\begin{tabular}{lrr}"


def test_standalone_document(sample):
    tex = workbook_to_latex(sample, Options(standalone=True)).latex
    assert tex.startswith(r"\documentclass{article}")
    assert r"\usepackage{booktabs}" in tex
    assert tex.rstrip().endswith(r"\end{document}")


def test_trims_empty_border_and_keeps_inner_gaps():
    wb = Workbook()
    ws = wb.active
    ws["C3"] = "x"
    ws["E4"] = 1
    tex = workbook_to_latex(_xlsx(wb), Options(float_env=False, header_rows=0)).latex
    assert r"\begin{tabular}{llr}" in tex
    assert r"x &  &  \\" in tex
    assert r" &  & 1 \\" in tex


def test_merged_cells():
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "Group"
    ws.merge_cells("A1:B1")
    ws["C1"] = "Tall"
    ws.merge_cells("C1:C2")
    ws["A2"], ws["B2"] = "a", "b"
    ws["A3"], ws["B3"], ws["C3"] = 1, 2, 3
    ws["A4"] = "Block"
    ws.merge_cells("A4:B5")
    ws["A4"].alignment = Alignment(horizontal="left")
    ws["C4"], ws["C5"] = 4, 5
    res = workbook_to_latex(_xlsx(wb), Options(float_env=False))
    tex = res.latex
    assert r"\multicolumn{2}{c}{Group} & \multirow{2}{*}{Tall} \\" in tex
    assert r"a & b &  \\" in tex
    assert r"\multicolumn{2}{l}{\multirow{2}{*}{Block}} & 4 \\" in tex
    assert r"\multicolumn{2}{c}{} & 5 \\" in tex
    assert "% \\usepackage{multirow}" in tex
    # each row must have exactly 3 columns' worth of cells
    for line in tex.splitlines():
        if line.endswith(r"\\"):
            spans = sum(int(n) - 1 for n in __import__("re").findall(r"\\multicolumn\{(\d+)\}", line))
            assert line.count(" & ") + 1 + spans == 3, line


def test_sheet_selection_and_errors():
    wb = Workbook()
    wb.active.title = "One"
    wb.active["A1"] = 1
    two = wb.create_sheet("Two")
    two["A1"] = 2
    wb.create_sheet("Empty")
    data = _xlsx(wb)

    res = workbook_to_latex(data)
    assert [s.name for s in res.sheets] == ["One", "Two", "Empty"]
    assert any("Empty" in w for w in res.warnings)

    tex = workbook_to_latex(data, Options(sheets=["Two"])).latex
    assert "Sheet: Two" in tex and "Sheet: One" not in tex

    with pytest.raises(ValueError, match="Nope"):
        workbook_to_latex(data, Options(sheets=["Nope"]))


def test_formula_without_cached_value_falls_back_to_formula_text():
    wb = Workbook()
    ws = wb.active
    ws["A1"], ws["A2"] = 1, 2
    ws["A3"] = "=SUM(A1:A2)"
    res = workbook_to_latex(_xlsx(wb), Options(header_rows=0))
    assert r"\texttt{=SUM(A1:A2)}" in res.latex
    assert any("A3" in w for w in res.warnings)


def test_align_override_and_mismatch_warning(sample):
    res = workbook_to_latex(sample, Options(align="ccc"))
    assert r"\begin{tabular}{ccc}" in res.latex and not res.warnings
    res = workbook_to_latex(sample, Options(align="cc"))
    assert any("does not match" in w for w in res.warnings)


# --- cell mode -------------------------------------------------------------- #

def test_convert_cells(sample, tmp_path):
    out = tmp_path / "out.xlsx"
    n = convert_cells(sample, out)
    assert n == 9
    ws = load_workbook(out).active
    assert ws["A1"].value == r"\textbf{Name}"
    assert ws["A2"].value == r"A\_1 \& co"
    assert ws["C2"].value == r"25\%"
    assert ws["B3"].value == "3.5"
    assert ws["A1"].font.b  # original formatting kept


def test_convert_cells_text_starting_with_equals(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "=1+1"  # formula with no cached value
    out = tmp_path / "o.xlsx"
    convert_cells(_xlsx(wb), out)
    cell = load_workbook(out).active["A1"]
    assert cell.data_type == "s"
    assert cell.value == r"\texttt{=1+1}"


# --- CLI -------------------------------------------------------------------- #

def test_cli(sample, tmp_path, capsys):
    src = tmp_path / "in.xlsx"
    src.write_bytes(sample)
    assert cli_main([str(src)]) == 0
    assert r"\begin{tabular}{lrr}" in capsys.readouterr().out

    out = tmp_path / "out.tex"
    assert cli_main([str(src), "-o", str(out), "--standalone", "--no-booktabs"]) == 0
    assert r"\hline" in out.read_text()

    assert cli_main([str(src), "--cells", "-o", str(tmp_path / "c.xlsx")]) == 0
    assert cli_main([str(src), "--cells"]) == 2
    assert cli_main([str(src), "-s", "missing"]) == 2
    assert cli_main([str(tmp_path / "nope.xlsx")]) == 2

    bad = tmp_path / "bad.xlsx"
    bad.write_text("not a workbook")
    assert cli_main([str(bad)]) == 1


# --- line breaks inside cells (Alt+Enter) ----------------------------------- #

def test_line_breaks_are_kept_with_makecell(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.append(["Name", "Total"])
    ws.append(["First line\nSecond & last", 5])
    ws.append(["Bold\nheader","Notes\n\nafter a blank line"])
    ws.append(["x", 7])
    ws["A3"].font = Font(bold=True)
    ws["B3"].alignment = Alignment(horizontal="center")
    result = workbook_to_latex(_xlsx(wb))
    tex = result.latex
    assert r"\makecell[l]{First line \\ Second \& last}" in tex
    # Each line is styled on its own, so \\ never sits inside \textbf{...}.
    assert r"\makecell[l]{\textbf{Bold} \\ \textbf{header}}" in tex
    # Inside a table the column's alignment wins ("Total" is numeric -> r).
    assert r"\makecell[r]{Notes \\  \\ after a blank line}" in tex
    assert r"% \usepackage{makecell}" in tex
    assert "makecell" in workbook_to_latex(_xlsx(wb), Options(standalone=True)).latex

    # In the LaTeX spreadsheet each cell follows its own Excel alignment.
    out = tmp_path / "cells.xlsx"
    convert_cells(_xlsx(wb), out)
    cells = load_workbook(out).active
    assert cells["A2"].value == r"\makecell[l]{First line \\ Second \& last}"
    assert cells["B3"].value == r"\makecell[c]{Notes \\  \\ after a blank line}"


def test_trailing_newline_alone_is_not_a_line_break():
    wb = Workbook()
    wb.active.append(["trailing newline\n", "plain"])
    tex = workbook_to_latex(_xlsx(wb), Options(header_rows=0)).latex
    assert "makecell" not in tex
    assert "trailing newline" in tex
