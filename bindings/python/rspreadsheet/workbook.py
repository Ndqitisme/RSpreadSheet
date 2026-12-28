"""High-level Pythonic headless spreadsheet API backed by `rspreadsheet_ffi`."""

from __future__ import annotations

import ctypes
import json
import os
from contextlib import contextmanager
from typing import Any, Iterator, Mapping, Optional, Union

from ._ffi import (
    last_error_message,
    load_native_library,
    take_owned_bytes,
    take_owned_string,
)
from ._types import (
    CellError,
    CellValue,
    SpreadsheetError,
    StyleDict,
    decode_cell_json,
    encode_utf8,
    qualify_address,
)

__all__ = [
    "CellError",
    "CellValue",
    "SpreadsheetError",
    "StyleDict",
    "Workbook",
    "Worksheet",
]


class Worksheet:
    """Sheet-scoped proxy returned by `workbook[\"Sheet1\"]` supporting `ws[\"A1\"]` indexing."""

    def __init__(self, workbook: Workbook, name: str) -> None:
        self._wb = workbook
        self._name = name

    @property
    def name(self) -> str:
        return self._name

    def __getitem__(self, address: str) -> CellValue:
        return self._wb.get_value(qualify_address(self._name, address))

    def __setitem__(self, address: str, value: Union[None, int, float, bool, str]) -> None:
        qualified = qualify_address(self._name, address)
        if value is None:
            self._wb.clear_cell(qualified)
        elif isinstance(value, bool):
            self._wb.set_bool(qualified, value)
        elif isinstance(value, (int, float)):
            self._wb.set_number(qualified, float(value))
        elif isinstance(value, str):
            if value.startswith("="):
                self._wb.set_formula(qualified, value)
            else:
                self._wb.set_text(qualified, value)
        else:
            raise TypeError(f"Unsupported cell value type: {type(value).__name__}")

    def formatted(self, address: str) -> str:
        return self._wb.get_formatted(qualify_address(self._name, address))

    def formula(self, address: str) -> Optional[str]:
        return self._wb.get_formula(qualify_address(self._name, address))

    def set_input(self, address: str, raw_input: str) -> None:
        self._wb.set_value(qualify_address(self._name, address), raw_input)

    def set_formula(self, address: str, formula: str) -> None:
        self._wb.set_formula(qualify_address(self._name, address), formula)

    def set_style(self, range_address: str, style: Mapping[str, Any]) -> None:
        self._wb.set_range_style(qualify_address(self._name, range_address), style)

    def set_border(
        self,
        range_address: str,
        area: str = "all",
        line_style: str = "thin",
        color: Optional[str] = None,
    ) -> None:
        self._wb.set_range_border(
            qualify_address(self._name, range_address),
            area=area,
            line_style=line_style,
            color=color,
        )


class Workbook:
    """Headless RSpreadsheet workbook session with deterministic native cleanup."""

    def __init__(
        self,
        locale: str = "vi-VN",
        *,
        _handle: Optional[int] = None,
        _lib: Optional[ctypes.CDLL] = None,
    ) -> None:
        self._lib: ctypes.CDLL = _lib if _lib is not None else load_native_library()
        if _handle is not None:
            self._handle: Optional[int] = _handle
            return
        locale_bytes = encode_utf8(locale) if locale else None
        handle = self._lib.rs_workbook_new(locale_bytes)
        if not handle:
            raise SpreadsheetError(last_error_message(self._lib, None))
        self._handle = int(handle)

    @classmethod
    def open(
        cls,
        path: Union[str, os.PathLike[str]],
        *,
        locale: str = "vi-VN",
        recalculate: bool = False,
    ) -> Workbook:
        """Opens an `.xlsx`, `.xls`, or `.csv` workbook directly from disk."""
        lib = load_native_library()
        path_bytes = encode_utf8(os.fspath(path))
        locale_bytes = encode_utf8(locale) if locale else None
        handle = lib.rs_workbook_open_file(path_bytes, locale_bytes, int(recalculate))
        if not handle:
            raise SpreadsheetError(last_error_message(lib, None))
        return cls(locale=locale, _handle=int(handle), _lib=lib)

    @classmethod
    def from_xlsx_bytes(
        cls,
        data: bytes,
        *,
        locale: str = "vi-VN",
        recalculate: bool = False,
    ) -> Workbook:
        """Opens a strict OpenXML `.xlsx` / `.xlsm` payload from memory (rejects non-ZIP data)."""
        return cls._open_memory_bytes(data, locale=locale, recalculate=recalculate, strict_xlsx=True)

    @classmethod
    def from_bytes(
        cls,
        data: bytes,
        *,
        locale: str = "vi-VN",
        recalculate: bool = False,
    ) -> Workbook:
        """Auto-detects format (`.xlsx`, `.xls`, or `.csv`) and opens a workbook from memory."""
        return cls._open_memory_bytes(data, locale=locale, recalculate=recalculate, strict_xlsx=False)

    @classmethod
    def _open_memory_bytes(
        cls,
        data: bytes,
        *,
        locale: str,
        recalculate: bool,
        strict_xlsx: bool,
    ) -> Workbook:
        if not isinstance(data, (bytes, bytearray, memoryview)):
            raise TypeError("data must be bytes-like")
        raw = bytes(data)
        if not raw:
            raise SpreadsheetError("input byte buffer is empty")
        lib = load_native_library()
        buf = (ctypes.c_uint8 * len(raw)).from_buffer_copy(raw)
        locale_bytes = encode_utf8(locale) if locale else None
        opener = lib.rs_workbook_open_xlsx if strict_xlsx else lib.rs_workbook_open_bytes
        handle = opener(buf, len(raw), locale_bytes, int(recalculate))
        if not handle:
            raise SpreadsheetError(last_error_message(lib, None))
        return cls(locale=locale, _handle=int(handle), _lib=lib)

    def _require_handle(self) -> int:
        if not self._handle:
            raise SpreadsheetError("Workbook handle has been closed")
        return self._handle

    def _call_rc(self, rc: int, handle: int) -> int:
        if rc < 0:
            raise SpreadsheetError(last_error_message(self._lib, handle))
        return rc

    def _read_json(self, ptr: Optional[int], handle: int) -> Any:
        raw = take_owned_string(self._lib, ptr)
        if raw is None:
            raise SpreadsheetError(last_error_message(self._lib, handle))
        return json.loads(raw)

    def close(self) -> None:
        """Releases the underlying native Rust workbook handle (safe to call multiple times)."""
        handle = self._handle
        if handle:
            self._handle = None
            self._lib.rs_workbook_free(handle)

    def __enter__(self) -> Workbook:
        self._require_handle()
        return self

    def __exit__(self, exc_type: object, exc: object, tb: object) -> None:
        self.close()

    def __del__(self) -> None:
        handle = getattr(self, "_handle", None)
        lib = getattr(self, "_lib", None)
        if handle and lib is not None:
            self._handle = None
            lib.rs_workbook_free(handle)

    def __getitem__(self, sheet: Union[str, int]) -> Worksheet:
        if isinstance(sheet, bool) or not isinstance(sheet, (int, str)):
            raise TypeError(f"Worksheet key must be str or int, got {type(sheet).__name__}")
        names = self.sheet_names
        if isinstance(sheet, int):
            if sheet < 0 or sheet >= len(names):
                raise IndexError(f"Worksheet index {sheet} out of range")
            return Worksheet(self, names[sheet])
        lowered = sheet.casefold()
        for existing in names:
            if existing.casefold() == lowered:
                return Worksheet(self, existing)
        raise KeyError(f"Worksheet not found: {sheet!r}")

    @property
    def sheet_names(self) -> list[str]:
        handle = self._require_handle()
        return list(self._read_json(self._lib.rs_workbook_sheet_names_json(handle), handle))

    def add_sheet(self, name: str) -> int:
        handle = self._require_handle()
        return self._call_rc(int(self._lib.rs_workbook_add_sheet(handle, encode_utf8(name))), handle)

    def rename_sheet(self, sheet_index: int, new_name: str) -> None:
        handle = self._require_handle()
        self._call_rc(
            int(self._lib.rs_workbook_rename_sheet(handle, sheet_index, encode_utf8(new_name))),
            handle,
        )

    def delete_sheet(self, sheet_index: int) -> None:
        handle = self._require_handle()
        self._call_rc(int(self._lib.rs_workbook_delete_sheet(handle, sheet_index)), handle)

    def set_locale(self, locale: str) -> None:
        handle = self._require_handle()
        self._call_rc(int(self._lib.rs_workbook_set_locale(handle, encode_utf8(locale))), handle)

    def set_value(self, address: str, value: str) -> None:
        """Applies locale-aware user input text (numbers, percents, dates, formulas, or text)."""
        handle = self._require_handle()
        self._call_rc(
            int(self._lib.rs_workbook_set_value(handle, encode_utf8(address), encode_utf8(value))),
            handle,
        )

    def set_number(self, address: str, value: float) -> None:
        handle = self._require_handle()
        self._call_rc(
            int(self._lib.rs_workbook_set_number(handle, encode_utf8(address), float(value))),
            handle,
        )

    def set_text(self, address: str, text: str) -> None:
        handle = self._require_handle()
        self._call_rc(
            int(self._lib.rs_workbook_set_text(handle, encode_utf8(address), encode_utf8(text))),
            handle,
        )

    def set_bool(self, address: str, value: bool) -> None:
        handle = self._require_handle()
        self._call_rc(
            int(self._lib.rs_workbook_set_bool(handle, encode_utf8(address), int(bool(value)))),
            handle,
        )

    def clear_cell(self, address: str) -> None:
        handle = self._require_handle()
        self._call_rc(int(self._lib.rs_workbook_clear_cell(handle, encode_utf8(address))), handle)

    def set_formula(self, address: str, formula: str) -> None:
        handle = self._require_handle()
        self._call_rc(
            int(
                self._lib.rs_workbook_set_formula(
                    handle, encode_utf8(address), encode_utf8(formula)
                )
            ),
            handle,
        )

    def get_value(self, address: str) -> CellValue:
        handle = self._require_handle()
        raw = take_owned_string(
            self._lib, self._lib.rs_workbook_get_value_json(handle, encode_utf8(address))
        )
        if raw is None:
            raise SpreadsheetError(last_error_message(self._lib, handle))
        return decode_cell_json(raw)

    def get_formatted(self, address: str) -> str:
        handle = self._require_handle()
        raw = take_owned_string(
            self._lib, self._lib.rs_workbook_get_formatted(handle, encode_utf8(address))
        )
        if raw is None:
            raise SpreadsheetError(last_error_message(self._lib, handle))
        return raw

    def get_formula(self, address: str) -> Optional[str]:
        handle = self._require_handle()
        raw = take_owned_string(
            self._lib, self._lib.rs_workbook_get_formula(handle, encode_utf8(address))
        )
        if raw is None:
            err = self._lib.rs_workbook_last_error(handle)
            if err:
                raise SpreadsheetError(err.decode("utf-8", errors="replace"))
        return raw

    def evaluate(self) -> int:
        """Recalculates all formulas in the workbook and returns the evaluated formula count."""
        handle = self._require_handle()
        return self._call_rc(int(self._lib.rs_workbook_recalculate(handle)), handle)

    def recalculate(self) -> int:
        """Alias for `evaluate()`."""
        return self.evaluate()

    def pause_recalc(self) -> None:
        handle = self._require_handle()
        self._call_rc(int(self._lib.rs_workbook_set_pause_recalc(handle, 1)), handle)

    def resume_recalc(self) -> int:
        handle = self._require_handle()
        return self._call_rc(int(self._lib.rs_workbook_set_pause_recalc(handle, 0)), handle)

    @contextmanager
    def paused_recalc(self) -> Iterator[Workbook]:
        """Context manager pausing recalculation on entry and resuming once on exit."""
        self.pause_recalc()
        try:
            yield self
        finally:
            if self._handle:
                self.resume_recalc()

    def set_range_style(self, range_address: str, style: Mapping[str, Any]) -> None:
        handle = self._require_handle()
        payload = json.dumps(dict(style), ensure_ascii=False)
        self._call_rc(
            int(
                self._lib.rs_workbook_set_range_style_json(
                    handle, encode_utf8(range_address), encode_utf8(payload)
                )
            ),
            handle,
        )

    def set_range_border(
        self,
        range_address: str,
        area: str = "all",
        line_style: str = "thin",
        color: Optional[str] = None,
    ) -> None:
        handle = self._require_handle()
        color_bytes = encode_utf8(color) if color else None
        self._call_rc(
            int(
                self._lib.rs_workbook_set_range_border(
                    handle,
                    encode_utf8(range_address),
                    encode_utf8(area),
                    encode_utf8(line_style),
                    color_bytes,
                )
            ),
            handle,
        )

    def to_xlsx_bytes(self) -> bytes:
        handle = self._require_handle()
        out_ptr = ctypes.POINTER(ctypes.c_uint8)()
        out_len = ctypes.c_size_t(0)
        self._call_rc(
            int(
                self._lib.rs_workbook_save_xlsx(
                    handle, ctypes.byref(out_ptr), ctypes.byref(out_len)
                )
            ),
            handle,
        )
        return take_owned_bytes(self._lib, out_ptr, int(out_len.value))

    def save_xlsx(self, path: Union[str, os.PathLike[str]]) -> None:
        handle = self._require_handle()
        self._call_rc(
            int(self._lib.rs_workbook_save_xlsx_file(handle, encode_utf8(os.fspath(path)))),
            handle,
        )

    def to_csv_bytes(
        self,
        sheet_index: int = 0,
        *,
        delimiter: str = ",",
        utf8_bom: bool = False,
    ) -> bytes:
        if len(delimiter) != 1 or ord(delimiter) > 127:
            raise ValueError("delimiter must be a single ASCII character")
        handle = self._require_handle()
        out_ptr = ctypes.POINTER(ctypes.c_uint8)()
        out_len = ctypes.c_size_t(0)
        self._call_rc(
            int(
                self._lib.rs_workbook_save_csv(
                    handle,
                    sheet_index,
                    ord(delimiter),
                    int(utf8_bom),
                    ctypes.byref(out_ptr),
                    ctypes.byref(out_len),
                )
            ),
            handle,
        )
        return take_owned_bytes(self._lib, out_ptr, int(out_len.value))

    def find_errors(self) -> list[dict[str, Any]]:
        handle = self._require_handle()
        return list(self._read_json(self._lib.rs_workbook_errors_json(handle), handle))

    def save_warnings(self) -> dict[str, Any]:
        handle = self._require_handle()
        return dict(self._read_json(self._lib.rs_workbook_save_warnings_json(handle), handle))

    def summary(self) -> dict[str, Any]:
        handle = self._require_handle()
        return dict(self._read_json(self._lib.rs_workbook_summary_json(handle), handle))
