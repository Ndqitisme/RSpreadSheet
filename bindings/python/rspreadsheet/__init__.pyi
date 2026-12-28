import ctypes
import os
from typing import Optional

from .workbook import (
    CellError as CellError,
    CellValue as CellValue,
    SpreadsheetError as SpreadsheetError,
    StyleDict as StyleDict,
    Workbook as Workbook,
    Worksheet as Worksheet,
)

__version__: str

def load_native_library(path: Optional[str | os.PathLike[str]] = None) -> ctypes.CDLL: ...

__all__ = [
    "CellError",
    "CellValue",
    "SpreadsheetError",
    "StyleDict",
    "Workbook",
    "Worksheet",
    "__version__",
    "load_native_library",
]
