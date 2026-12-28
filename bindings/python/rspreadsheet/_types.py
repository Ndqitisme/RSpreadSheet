"""Shared cell value, error, style, and A1 qualification helpers for `rspreadsheet`."""

from __future__ import annotations

import json
import re
from dataclasses import dataclass
from typing import TypedDict, Union

_SIMPLE_SHEET_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")
_A1_LIKE_RE = re.compile(r"^[A-Za-z]{1,3}[1-9][0-9]*$")


class SpreadsheetError(RuntimeError):
    """Error raised when an RSpreadsheet native engine operation fails."""


@dataclass(frozen=True)
class CellError:
    """Excel formula or cell evaluation error value (e.g. `#DIV/0!`, `#REF!`)."""

    code: str

    def __str__(self) -> str:
        return self.code


CellValue = Union[None, float, str, bool, CellError]


class StyleDict(TypedDict, total=False):
    """JSON-compatible style patch accepted by `set_range_style`."""

    fontFamily: str
    fontSizePt: float
    bold: bool
    italic: bool
    underline: bool
    strike: bool
    fgColor: str
    bgColor: str
    hAlign: str
    vAlign: str
    wrapText: bool
    indent: int
    numberFormat: str
    numberFormatPreset: str
    checkbox: bool


def quote_sheet_name(name: str) -> str:
    """Quotes a worksheet name per Excel A1 syntax when required."""
    upper = name.upper()
    needs_quotes = (
        not _SIMPLE_SHEET_RE.match(name)
        or upper in ("TRUE", "FALSE")
        or bool(_A1_LIKE_RE.match(name))
    )
    if not needs_quotes:
        return name
    escaped = name.replace("'", "''")
    return f"'{escaped}'"


def qualify_address(sheet_name: str, target: str) -> str:
    """Prepends a quoted sheet prefix when `target` is unqualified."""
    if "!" in target:
        return target
    return f"{quote_sheet_name(sheet_name)}!{target}"


def encode_utf8(text: str) -> bytes:
    """Encodes a Python string to UTF-8 bytes for C-ABI calls, rejecting embedded NUL bytes."""
    if "\x00" in text:
        raise ValueError("Embedded NUL byte is not allowed in spreadsheet text arguments")
    return text.encode("utf-8")


def decode_cell_json(payload: str) -> CellValue:
    """Decodes the JSON payload returned by `rs_workbook_get_value_json` into a Python value."""
    parsed = json.loads(payload)
    kind = parsed.get("type")
    if kind == "Empty":
        return None
    if kind == "Number":
        return float(parsed["value"])
    if kind == "Text":
        return str(parsed["value"])
    if kind == "Bool":
        return bool(parsed["value"])
    if kind == "Error":
        return CellError(str(parsed["value"]))
    raise SpreadsheetError(f"Unexpected cell JSON type: {kind!r}")
