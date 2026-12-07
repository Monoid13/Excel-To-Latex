# Excel to LaTeX

Convert the entries of an Excel spreadsheet (`.xlsx` / `.xlsm`) to LaTeX:
either as ready-to-paste LaTeX tables, or as a copy of the workbook in which
every cell has been replaced by its LaTeX code.

## What it handles

- **Escaping** of every LaTeX special character: `& % $ # _ { } ~ ^ \ < > |`
- **Number formats** taken from Excel: decimals (`0.00`), thousands separators
  (`#,##0`), percentages (`0.0%`), scientific (`0.00E+00`), currency and unit
  text (`"$"#,##0.00`, `0.0 "kg"`, `[$€-407]`)
- **Dates, times, durations and booleans**
- **Formulas**: the result Excel saved is used; if there is none, the formula
  text is shown and a warning is printed
- **Line breaks inside a cell** (Alt+Enter in Excel) are kept: the cell becomes
  `\makecell[l]{first line \\ second line}`, aligned like its column, and the
  rendered preview shows the same lines
- **Formatting**: bold, italic and underline become `\textbf`, `\textit`, `\underline`
- **Merged cells** become `\multicolumn` / `\multirow`
- **Layout**: empty outer rows and columns are trimmed, numeric columns are
  right-aligned, the header is separated by a rule, each sheet gets its own table
  with a caption and label

## Download (no install)

Get the file for your system from the
[latest release](https://github.com/Monoid13/Excel-To-Latex/releases/latest):

| System | File |
| --- | --- |
| Windows | `excel2latex-windows.zip` |
| macOS (Apple silicon) | `excel2latex-macos` |
| Linux | `excel2latex-linux` |

**Windows**: extract the zip (right-click, *Extract All*), open the folder and
double-click `Excel to LaTeX.bat`. The app opens in your browser; close the black
window to quit. Keep the files together: the `python` folder holds the app and the
official Python from python.org it runs on, so nothing is installed. From a command
prompt it is also the command-line tool: `"Excel to LaTeX.bat" data.xlsx -o table.tex`.

**macOS / Linux**: run `chmod +x` on the file once, then run it; with no arguments
the app opens in your browser, with arguments it is the command-line tool
(`./excel2latex-linux data.xlsx -o table.tex`). The files are not code-signed, so on
macOS right-click the file, choose *Open*, and confirm the first time.

## Install with Python

```bash
pip install .
```

The dependencies are `openpyxl` and `Pillow`.

## Command line

```bash
excel2latex data.xlsx                       # print LaTeX for all sheets
excel2latex data.xlsx -o table.tex          # write to a file
excel2latex data.xlsx -s Sheet1 --standalone -o doc.tex   # compilable document
excel2latex data.xlsx --cells -o data-latex.xlsx          # every cell -> LaTeX, kept as a spreadsheet
excel2latex data.xlsx --rendered -o data-rendered.xlsx    # every cell shown as typeset LaTeX
excel2latex data.xlsx -o table.tex --pdf table.pdf        # also compile a PDF (needs pdflatex)
```

Options:

| Option | Effect |
| --- | --- |
| `-s NAME` | sheet to convert (repeatable, default: all) |
| `--standalone` | full document with `\documentclass` and the needed packages |
| `--no-booktabs` | use `\hline` instead of `\toprule`/`\midrule`/`\bottomrule` |
| `--header-rows N` | rows above the header rule (default 1, `0` = none) |
| `--no-float` | only the `tabular`, without a `table` environment |
| `--no-caption` | omit `\caption` and `\label` |
| `--no-styles` | ignore bold/italic/underline |
| `--align SPEC` | force the column spec: `l`, `c`, `r`, `|`, `p{3cm}` |
| `--cells` | write an `.xlsx` with every entry converted to LaTeX |
| `--rendered` | write an `.xlsx` with every entry shown as a picture of its typeset LaTeX |
| `--pdf FILE` | also compile the tables to a PDF (needs `pdflatex`) |

Without `--standalone`, the packages the table needs (`booktabs`, `multirow`, `makecell`,
`caption`) are listed in a comment at the top of the output.

## The app

```bash
excel2latex-web --open      # starts the app and opens http://127.0.0.1:8000/
```

Drop an `.xlsx` file on the page (or choose one). You get:

- **Rendered**: each sheet shown as a typeset LaTeX table, right in the browser.
  No TeX installation is needed for this.
- **PDF**: the tables compiled with `pdflatex` (only if a TeX distribution such as
  TeX Live, MiKTeX or MacTeX is installed).
- **LaTeX source**: the generated code, with a copy button.
- **Downloads**: the `.tex` file, the spreadsheet with every cell converted to
  LaTeX (`-latex.xlsx`), the rendered spreadsheet (`-rendered.xlsx`), and the PDF.

In the **rendered spreadsheet**, each cell shows its typeset LaTeX as a picture,
in the same place and with the same alignment; columns and rows grow where a
picture needs the room. It is drawn in Latin Modern (LaTeX's typeface, included)
without a TeX installation. Characters Latin Modern lacks, such as Chinese or
Greek, use a system font (SimSun/SimHei or Times New Roman on Windows).

Options (sheets, header rows, column spec, booktabs, table environment,
caption, styles) are under *Options*. The app runs locally; files are
not stored.

## Python

```python
from excel2latex import Options, workbook_to_latex, convert_cells

result = workbook_to_latex("data.xlsx", Options(booktabs=True, standalone=False))
print(result.latex)
print(result.warnings)

convert_cells("data.xlsx", "data-latex.xlsx")
```

## Tests

```bash
pip install -e ".[test]"
pytest
```

## Fonts

The Latin Modern fonts in `excel2latex/fonts` are by the GUST e-foundry and are
distributed unchanged under the GUST Font License (`excel2latex/fonts/GUST-FONT-LICENSE.txt`).
