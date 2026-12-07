"""Compile generated LaTeX to PDF with pdflatex, when a TeX distribution is installed."""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path


class PdfError(RuntimeError):
    """pdflatex is missing or the document did not compile."""


def pdflatex_available() -> bool:
    return shutil.which("pdflatex") is not None


def compile_pdf(document: str, timeout: int = 60) -> bytes:
    """Compile a complete LaTeX document and return the PDF bytes."""
    exe = shutil.which("pdflatex")
    if exe is None:
        raise PdfError("pdflatex was not found. Install a TeX distribution (TeX Live, MiKTeX or MacTeX).")
    with tempfile.TemporaryDirectory(prefix="excel2latex-") as tmp:
        tex = Path(tmp) / "table.tex"
        tex.write_text(document, encoding="utf-8")
        cmd = [exe, "-interaction=nonstopmode", "-halt-on-error", "-no-shell-escape", tex.name]
        try:
            proc = subprocess.run(cmd, cwd=tmp, capture_output=True, timeout=timeout)
        except subprocess.TimeoutExpired as exc:
            raise PdfError("pdflatex timed out.") from exc
        pdf = Path(tmp) / "table.pdf"
        if proc.returncode != 0 or not pdf.exists():
            log = Path(tmp) / "table.log"
            text = log.read_text(errors="replace") if log.exists() else proc.stdout.decode(errors="replace")
            errors = [ln for ln in text.splitlines() if ln.startswith("!")]
            raise PdfError("pdflatex failed: " + ("; ".join(errors[:3]) or "see log"))
        return pdf.read_bytes()
