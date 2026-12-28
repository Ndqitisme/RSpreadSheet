"""Zero-dependency ctypes bindings to the native `rspreadsheet_ffi` C-ABI library."""

from __future__ import annotations

import ctypes
import os
import sys
from pathlib import Path
from typing import Any, Optional

_CACHED_LIB: Optional[ctypes.CDLL] = None

_VOID_P = ctypes.c_void_p
_CHAR_P = ctypes.c_char_p
_INT32 = ctypes.c_int32
_SIZE_T = ctypes.c_size_t
_DOUBLE = ctypes.c_double
_UINT8 = ctypes.c_uint8
_UINT8_P = ctypes.POINTER(_UINT8)

# Owned strings use c_void_p so the raw pointer survives for rs_string_free;
# only borrowed const char* (rs_workbook_last_error) uses c_char_p.
_SIGNATURES: tuple[tuple[str, list[Any], Any], ...] = (
    ("rs_workbook_new", [_CHAR_P], _VOID_P),
    ("rs_workbook_open_xlsx", [_VOID_P, _SIZE_T, _CHAR_P, _INT32], _VOID_P),
    ("rs_workbook_open_bytes", [_VOID_P, _SIZE_T, _CHAR_P, _INT32], _VOID_P),
    ("rs_workbook_open_file", [_CHAR_P, _CHAR_P, _INT32], _VOID_P),
    ("rs_workbook_save_xlsx", [_VOID_P, ctypes.POINTER(_UINT8_P), ctypes.POINTER(_SIZE_T)], _INT32),
    ("rs_workbook_save_xlsx_file", [_VOID_P, _CHAR_P], _INT32),
    (
        "rs_workbook_save_csv",
        [_VOID_P, _SIZE_T, _UINT8, _INT32, ctypes.POINTER(_UINT8_P), ctypes.POINTER(_SIZE_T)],
        _INT32,
    ),
    ("rs_workbook_set_value", [_VOID_P, _CHAR_P, _CHAR_P], _INT32),
    ("rs_workbook_set_number", [_VOID_P, _CHAR_P, _DOUBLE], _INT32),
    ("rs_workbook_set_text", [_VOID_P, _CHAR_P, _CHAR_P], _INT32),
    ("rs_workbook_set_bool", [_VOID_P, _CHAR_P, _INT32], _INT32),
    ("rs_workbook_clear_cell", [_VOID_P, _CHAR_P], _INT32),
    ("rs_workbook_set_formula", [_VOID_P, _CHAR_P, _CHAR_P], _INT32),
    ("rs_workbook_get_formatted", [_VOID_P, _CHAR_P], _VOID_P),
    ("rs_workbook_get_value_json", [_VOID_P, _CHAR_P], _VOID_P),
    ("rs_workbook_get_formula", [_VOID_P, _CHAR_P], _VOID_P),
    ("rs_workbook_recalculate", [_VOID_P], _INT32),
    ("rs_workbook_set_pause_recalc", [_VOID_P, _INT32], _INT32),
    ("rs_workbook_set_locale", [_VOID_P, _CHAR_P], _INT32),
    ("rs_workbook_sheet_names_json", [_VOID_P], _VOID_P),
    ("rs_workbook_add_sheet", [_VOID_P, _CHAR_P], _INT32),
    ("rs_workbook_rename_sheet", [_VOID_P, _SIZE_T, _CHAR_P], _INT32),
    ("rs_workbook_delete_sheet", [_VOID_P, _SIZE_T], _INT32),
    ("rs_workbook_set_range_style_json", [_VOID_P, _CHAR_P, _CHAR_P], _INT32),
    ("rs_workbook_set_range_border", [_VOID_P, _CHAR_P, _CHAR_P, _CHAR_P, _CHAR_P], _INT32),
    ("rs_workbook_errors_json", [_VOID_P], _VOID_P),
    ("rs_workbook_save_warnings_json", [_VOID_P], _VOID_P),
    ("rs_workbook_summary_json", [_VOID_P], _VOID_P),
    ("rs_workbook_last_error", [_VOID_P], _CHAR_P),
    ("rs_string_free", [_VOID_P], None),
    ("rs_bytes_free", [_UINT8_P, _SIZE_T], None),
    ("rs_workbook_free", [_VOID_P], None),
)


def _platform_lib_names() -> tuple[str, ...]:
    if sys.platform == "win32":
        return ("rspreadsheet_ffi.dll",)
    if sys.platform == "darwin":
        return ("librspreadsheet_ffi.dylib",)
    return ("librspreadsheet_ffi.so",)


def _candidate_library_paths() -> list[Path]:
    names = _platform_lib_names()
    candidates: list[Path] = []

    env_path = os.environ.get("RSPREADSHEET_FFI_PATH", "").strip()
    if env_path:
        candidates.append(Path(env_path))

    pkg_dir = Path(__file__).resolve().parent
    for name in names:
        candidates.append(pkg_dir / name)

    bindings_dir = pkg_dir.parent.parent
    ffi_target = bindings_dir / "ffi" / "target"
    for profile in ("release", "debug"):
        for name in names:
            candidates.append(ffi_target / profile / name)

    return candidates


def _configure_signatures(lib: ctypes.CDLL) -> None:
    for symbol, argtypes, restype in _SIGNATURES:
        fn = getattr(lib, symbol)
        fn.argtypes = argtypes
        fn.restype = restype


def load_native_library(path: Optional[str | os.PathLike[str]] = None) -> ctypes.CDLL:
    """Loads and caches the `rspreadsheet_ffi` shared library."""
    global _CACHED_LIB
    if path is not None:
        lib = ctypes.CDLL(str(path))
        _configure_signatures(lib)
        return lib

    if _CACHED_LIB is not None:
        return _CACHED_LIB

    searched: list[str] = []
    for candidate in _candidate_library_paths():
        searched.append(str(candidate))
        if candidate.is_file():
            lib = ctypes.CDLL(str(candidate))
            _configure_signatures(lib)
            _CACHED_LIB = lib
            return lib

    searched_text = ", ".join(searched)
    raise OSError(
        "Unable to locate native rspreadsheet_ffi shared library. "
        "Build it with `cargo build --release --manifest-path bindings/ffi/Cargo.toml` "
        f"or set RSPREADSHEET_FFI_PATH. Searched: {searched_text}"
    )


def last_error_message(lib: ctypes.CDLL, handle: Optional[int]) -> str:
    """Reads the latest borrowed UTF-8 error message from the native library."""
    raw = lib.rs_workbook_last_error(handle)
    if not raw:
        return "native rspreadsheet_ffi call failed"
    return raw.decode("utf-8", errors="replace")


def take_owned_string(lib: ctypes.CDLL, ptr: Optional[int]) -> Optional[str]:
    """Copies an owned native UTF-8 string and immediately releases it via `rs_string_free`."""
    if not ptr:
        return None
    try:
        return ctypes.string_at(ptr).decode("utf-8")
    finally:
        lib.rs_string_free(ptr)


def take_owned_bytes(
    lib: ctypes.CDLL,
    ptr: ctypes.POINTER(ctypes.c_uint8),
    length: int,
) -> bytes:
    """Copies an owned native byte buffer and immediately releases it via `rs_bytes_free`."""
    if not ptr or length == 0:
        return b""
    try:
        return ctypes.string_at(ptr, length)
    finally:
        lib.rs_bytes_free(ptr, length)
