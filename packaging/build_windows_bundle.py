"""Build the Windows download: a folder (and .zip) that runs without installing anything.

It holds the official embeddable Python from python.org (its python.exe is signed by
the Python Software Foundation), excel2latex with its dependencies, and a launcher.
Unlike a single-file PyInstaller .exe, nothing in it is an unsigned program, which
antivirus heuristics tend to flag.

Run it with the Windows Python whose version the bundle should use:
    python packaging/build_windows_bundle.py [--out dist/excel2latex-windows]
"""

from __future__ import annotations

import argparse
import io
import platform
import shutil
import struct
import subprocess
import sys
import urllib.request
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

LAUNCHER = r"""@echo off
rem Double-click to open Excel to LaTeX in its own window (it quits when the window closes).
rem From a command prompt it also works as the command-line tool:
rem   "Excel to LaTeX.bat" data.xlsx -o table.tex
if "%~1"=="" (
  start "" "%~dp0python\pythonw.exe" -m excel2latex.app
  exit /b 0
)
setlocal
"%~dp0python\python.exe" -m excel2latex.app %*
exit /b %errorlevel%
"""

README = """Excel to LaTeX
==============

Double-click "Excel to LaTeX.bat". The app opens in its own window: a
spreadsheet whose cells are LaTeX, typeset as you type. Import an .xlsx to
see it rendered; export a .tex table, a rendered spreadsheet, or a
spreadsheet of LaTeX code. It quits when you close its window, and your
work is saved automatically.

Keep the files together: the "python" folder holds the app and the Python
it runs on (the official build from python.org). Nothing is installed.
If the window does not appear, see %APPDATA%\\excel2latex\\app.log.

Command line (from a command prompt in this folder):
  "Excel to LaTeX.bat" data.xlsx -o table.tex
  "Excel to LaTeX.bat" data.xlsx --rendered -o data-rendered.xlsx
  "Excel to LaTeX.bat" --help
"""


def main() -> None:
    p = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    p.add_argument("--out", type=Path, default=ROOT / "dist" / "excel2latex-windows")
    args = p.parse_args()
    if sys.platform != "win32":
        sys.exit("Build the Windows bundle on Windows (the dependencies are Windows builds).")

    out = args.out.resolve()
    if out.exists():
        shutil.rmtree(out)
    py = out / "python"

    version = platform.python_version()
    arch = "amd64" if struct.calcsize("P") == 8 else "win32"
    url = f"https://www.python.org/ftp/python/{version}/python-{version}-embed-{arch}.zip"
    print(f"Downloading {url}")
    with urllib.request.urlopen(url) as resp:
        zipfile.ZipFile(io.BytesIO(resp.read())).extractall(py)

    site = py / "site-packages"
    subprocess.run([sys.executable, "-m", "pip", "install", "--quiet", "--target", str(site), str(ROOT)],
                   check=True)
    # The embeddable Python only searches the paths in its ._pth file.
    pth = next(py.glob("python*._pth"))
    pth.write_text(pth.read_text() + "site-packages\n")
    # pip's console-script shims are small unsigned .exe files: not needed, and exactly
    # what this bundle avoids shipping.
    shutil.rmtree(site / "bin", ignore_errors=True)

    for name, text in (("Excel to LaTeX.bat", LAUNCHER), ("README.txt", README)):
        with open(out / name, "w", encoding="ascii", newline="\r\n") as f:  # Windows line ends, once
            f.write(text)

    archive = shutil.make_archive(str(out), "zip", out.parent, out.name)
    print(f"Built {out} and {archive}")


if __name__ == "__main__":
    main()
