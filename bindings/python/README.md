# rspreadsheet (Python Headless SDK)

Zero-dependency Python binding for RSpreadsheet built on the standard library `ctypes` module and the native `rspreadsheet_ffi` C-ABI library (`.dll` / `.so` / `.dylib`).

## Build the Native Shared Library

```bash
cargo build --release --manifest-path bindings/ffi/Cargo.toml
```

The Python package automatically discovers `rspreadsheet_ffi` from:

1. `RSPREADSHEET_FFI_PATH` environment variable (explicit path to shared library)
2. A shared library placed directly alongside `rspreadsheet/_ffi.py`
3. Repository build output under `bindings/ffi/target/release/` or `bindings/ffi/target/debug/`

## Quick Start

```python
from rspreadsheet import Workbook

with Workbook(locale="vi-VN") as wb:
    ws = wb["Sheet1"]
    ws["A1"] = 1_500_000
    ws["A2"] = 2_250_000
    ws["A3"] = "=SUM(A1:A2)"

    wb.set_range_style("Sheet1!A1:A3", {"numberFormatPreset": "currency", "bold": True})
    wb.set_range_border("Sheet1!A1:A3", area="outer", line_style="thin", color="#1F4E79")

    assert ws["A3"] == 3_750_000.0
    assert ws.formatted("A3") == "3.750.000 ₫"
    wb.save_xlsx("report.xlsx")
```

## Run Tests

```bash
python -m unittest discover -s bindings/python/tests -v
```
