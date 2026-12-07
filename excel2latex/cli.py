"""Command-line interface: ``excel2latex input.xlsx [-o out.tex]``."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .converter import Options, convert_cells, workbook_to_latex
from .pdf import PdfError, compile_pdf


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="excel2latex",
        description="Convert the entries of an Excel spreadsheet (.xlsx/.xlsm) to LaTeX.",
    )
    p.add_argument("input", type=Path, help="Excel workbook to convert")
    p.add_argument("-o", "--output", type=Path, help="output file (default: print to stdout)")
    p.add_argument("-s", "--sheet", action="append", dest="sheets", metavar="NAME",
                   help="sheet to convert (repeatable; default: all sheets)")
    p.add_argument("--cells", action="store_true",
                   help="instead of a .tex table, write a copy of the workbook in which "
                        "every cell is replaced by its LaTeX code (needs -o out.xlsx)")
    p.add_argument("--rendered", action="store_true",
                   help="instead of a .tex table, write a copy of the workbook in which "
                        "every cell shows its typeset LaTeX as a picture (needs -o out.xlsx)")
    p.add_argument("--pdf", type=Path, metavar="FILE",
                   help="also compile the tables to a PDF (needs pdflatex)")
    p.add_argument("--standalone", action="store_true",
                   help="produce a complete, compilable LaTeX document")
    p.add_argument("--no-booktabs", dest="booktabs", action="store_false",
                   help=r"use \hline instead of booktabs rules")
    p.add_argument("--header-rows", type=int, default=1, metavar="N",
                   help="number of header rows to separate with a rule (default 1, 0 = none)")
    p.add_argument("--no-float", dest="float_env", action="store_false",
                   help="emit only the tabular, without a table environment")
    p.add_argument("--no-caption", dest="caption", action="store_false",
                   help="omit caption and label")
    p.add_argument("--no-styles", dest="styles", action="store_false",
                   help="ignore bold/italic/underline formatting")
    p.add_argument("--align", metavar="SPEC",
                   help='column specification to use, e.g. "lcr" (default: automatic)')
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if not args.input.is_file():
        print(f"error: file not found: {args.input}", file=sys.stderr)
        return 2
    if args.header_rows < 0:
        print("error: --header-rows must be 0 or more", file=sys.stderr)
        return 2

    opts = Options(
        sheets=args.sheets, booktabs=args.booktabs, header_rows=args.header_rows,
        float_env=args.float_env, caption=args.caption, standalone=args.standalone,
        styles=args.styles, align=args.align,
    )
    data = args.input.read_bytes()

    try:
        if args.cells or args.rendered:
            flag = "--rendered" if args.rendered else "--cells"
            if not args.output or args.output.suffix.lower() not in (".xlsx", ".xlsm"):
                print(f"error: {flag} needs -o pointing to an .xlsx file", file=sys.stderr)
                return 2
            if args.rendered:
                from .rendered import convert_rendered

                n = convert_rendered(data, args.output, opts)
                print(f"Wrote {args.output} ({n} cells drawn as typeset LaTeX)", file=sys.stderr)
            else:
                n = convert_cells(data, args.output, opts)
                print(f"Wrote {args.output} ({n} cells converted to LaTeX)", file=sys.stderr)
            return 0

        result = workbook_to_latex(data, opts)
    except ValueError as exc:  # unknown sheet name
        print(f"error: {exc}", file=sys.stderr)
        return 2
    except Exception as exc:  # unreadable / not an xlsx file
        print(f"error: could not read {args.input}: {exc}", file=sys.stderr)
        return 1

    for w in result.warnings:
        print(f"warning: {w}", file=sys.stderr)
    if args.pdf:
        try:
            args.pdf.write_bytes(compile_pdf(result.document()))
            print(f"Wrote {args.pdf}", file=sys.stderr)
        except PdfError as exc:
            print(f"error: {exc}", file=sys.stderr)
            return 1
    if args.output:
        args.output.write_text(result.latex, encoding="utf-8")
        print(f"Wrote {args.output}", file=sys.stderr)
    else:
        sys.stdout.write(result.latex)
    return 0


if __name__ == "__main__":
    sys.exit(main())
