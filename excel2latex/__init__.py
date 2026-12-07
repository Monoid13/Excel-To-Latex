"""Convert Excel spreadsheet entries to LaTeX."""

from .converter import (
    ConversionResult,
    Options,
    SheetResult,
    convert_cells,
    escape_latex,
    format_value,
    workbook_to_latex,
)

__all__ = [
    "ConversionResult",
    "Options",
    "SheetResult",
    "convert_cells",
    "escape_latex",
    "format_value",
    "workbook_to_latex",
]
__version__ = "1.0.0"
