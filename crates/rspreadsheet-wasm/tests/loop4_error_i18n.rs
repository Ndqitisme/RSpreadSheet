//! RED-FIRST regression test for Loop 4 `L4-7` (`crates/rspreadsheet-wasm/src/error.rs`):
//! Vietnamese error diagnostics must use `"dòng"` instead of `"hàng"`.

#![forbid(unsafe_code)]

use rspreadsheet_model::EXCEL_MAX_ROWS;
use rspreadsheet_wasm::WorkbookEngine;

#[test]
fn l4_7_wasm_error_messages_use_dong_never_hang() {
    let mut eng = WorkbookEngine::new("vi-VN");

    let oob_err = eng
        .set_cell_input_native(0, EXCEL_MAX_ROWS, 0, "1", 1000.0)
        .expect_err("row == EXCEL_MAX_ROWS must fail");
    let oob_msg = oob_err.to_string();
    assert!(
        oob_msg.contains("WASM_CELL_OUT_OF_BOUNDS") && oob_msg.contains("dòng"),
        "expected 'dòng' in WASM_CELL_OUT_OF_BOUNDS, got: {oob_msg}"
    );
    assert!(
        !oob_msg.contains("hàng"),
        "forbidden 'hàng' found in WASM_CELL_OUT_OF_BOUNDS: {oob_msg}"
    );

    let paste_err = eng
        .paste_cells_native(
            0,
            &[EXCEL_MAX_ROWS - 1, 0, EXCEL_MAX_ROWS - 1, 0],
            &[0, 0],
            "1\n2",
            None,
            "",
            &[],
            "all",
            "none",
            false,
            false,
            2000.0,
        )
        .expect_err("2-row paste at last row must fail with PasteDoesNotFit");
    let paste_msg = paste_err.to_string();
    assert!(
        paste_msg.contains("WASM_PASTE_DOES_NOT_FIT") && paste_msg.contains("dòng"),
        "expected 'dòng' in WASM_PASTE_DOES_NOT_FIT, got: {paste_msg}"
    );
    assert!(
        !paste_msg.contains("hàng"),
        "forbidden 'hàng' found in WASM_PASTE_DOES_NOT_FIT: {paste_msg}"
    );
}
