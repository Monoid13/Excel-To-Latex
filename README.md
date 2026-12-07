# Excel to LaTeX

An app with a built-in spreadsheet editor in which every cell is LaTeX, typeset as
you type. Import an Excel workbook (`.xlsx` / `.xlsm`) and it is rendered straight
away; export the LaTeX table, a spreadsheet showing the typeset cells, or a
spreadsheet of LaTeX code. A command-line tool and a Python library do the same
conversions without the app.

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
double-click `Excel to LaTeX.bat`. The app opens in its own window and quits when
you close it. Keep the files together: the `python` folder holds the app and the
official Python from python.org it runs on, so nothing is installed. From a command
prompt it is also the command-line tool: `"Excel to LaTeX.bat" data.xlsx -o table.tex`.

**macOS / Linux**: run `chmod +x` on the file once, then run it; with no arguments
the app opens in its own window, with arguments it is the command-line tool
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
excel2latex-web --open      # or double-click the downloaded app
```

The app is a spreadsheet editor that opens in its own window (Edge or Chrome
in app mode, else your default browser). It runs on your computer; nothing is
uploaded.

- **Type LaTeX in any cell** and see it typeset as you type: `\textbf{Total}`,
  `$\frac{a}{b}$`, `$\alpha_i^2$`, `12\%`. Math is typeset by KaTeX, so most LaTeX
  math works. A cell with a mistake shows its source in red, and pointing at it
  says why (for example, that `%` needs a backslash).
- **Alt+Enter** starts a new line in a cell; in the table it becomes a `\makecell`.
- Works like a spreadsheet: arrows, Enter and Tab, typing replaces the cell
  (F2 or double-click keeps it), drag to select, Delete, copy and paste with
  Excel (Ctrl+Shift+V pastes plain text with special characters escaped), undo and
  redo, several sheets.
- Toolbar: bold, italic, underline and math; column alignment in the table
  (automatic, left, centre, right); merge and unmerge; insert and delete rows and
  columns; table options (header rows, booktabs, table environment, caption,
  complete document).
- **Import .xlsx** (or drop a file on the window): values are converted to LaTeX
  as by the command line, and the sheet is rendered at once. A spreadsheet this
  app saved with LaTeX code is opened unchanged.
- **LaTeX code** shows the generated table as you edit, with a copy button.
- **Export**: the LaTeX table (`.tex`); a **rendered spreadsheet**, in which each
  cell is a picture of its typeset LaTeX, exactly as the editor shows it; a
  **spreadsheet with LaTeX code**, which you can import again to keep editing; and
  a PDF if a TeX distribution (MiKTeX, TeX Live, MacTeX) is installed.
- Your work is saved automatically and comes back the next time you open the app.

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

`tests/test_editor_browser.py` drives the editor in Edge or Chrome; it runs when
Playwright is installed (`pip install playwright`) and is skipped otherwise.

## Third-party files

KaTeX (`excel2latex/static/katex`) is by Khan Academy and contributors, under the
MIT License (`excel2latex/static/katex/LICENSE.txt`).

The Latin Modern fonts in `excel2latex/fonts` are by the GUST e-foundry and are
distributed unchanged under the GUST Font License (`excel2latex/fonts/GUST-FONT-LICENSE.txt`).
