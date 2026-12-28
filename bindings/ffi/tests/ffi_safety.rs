use std::ffi::{CStr, CString};
use std::ptr;

use rspreadsheet_ffi::{
    rs_bytes_free, rs_string_free, rs_workbook_add_sheet, rs_workbook_delete_sheet,
    rs_workbook_errors_json, rs_workbook_free, rs_workbook_get_formatted, rs_workbook_get_formula,
    rs_workbook_get_value_json, rs_workbook_last_error, rs_workbook_new, rs_workbook_open_bytes,
    rs_workbook_open_xlsx, rs_workbook_recalculate, rs_workbook_rename_sheet,
    rs_workbook_save_warnings_json, rs_workbook_save_xlsx, rs_workbook_set_bool,
    rs_workbook_set_formula, rs_workbook_set_number, rs_workbook_set_pause_recalc,
    rs_workbook_set_range_border, rs_workbook_set_range_style_json, rs_workbook_set_text,
    rs_workbook_set_value, rs_workbook_sheet_names_json, rs_workbook_summary_json,
};

fn cstr(s: &str) -> CString {
    CString::new(s).expect("test string has no NUL")
}

unsafe fn take_owned_string(ptr: *mut std::ffi::c_char) -> String {
    assert!(!ptr.is_null(), "expected non-null owned string");
    let text = unsafe { CStr::from_ptr(ptr) }
        .to_str()
        .expect("valid UTF-8")
        .to_string();
    unsafe { rs_string_free(ptr) };
    text
}

#[test]
fn null_pointers_and_invalid_inputs_are_safe() {
    unsafe {
        rs_workbook_free(ptr::null_mut());
        rs_string_free(ptr::null_mut());
        rs_bytes_free(ptr::null_mut(), 0);

        let bad_locale = cstr("xx-INVALID");
        let bad_wb = rs_workbook_new(bad_locale.as_ptr());
        assert!(bad_wb.is_null());
        let err_ptr = rs_workbook_last_error(ptr::null());
        assert!(!err_ptr.is_null());

        let addr = cstr("Sheet1!A1");
        let val = cstr("123");
        assert_eq!(rs_workbook_set_value(ptr::null_mut(), addr.as_ptr(), val.as_ptr()), -1);
        assert_eq!(rs_workbook_set_formula(ptr::null_mut(), addr.as_ptr(), val.as_ptr()), -1);
        assert!(rs_workbook_get_formatted(ptr::null(), addr.as_ptr()).is_null());
        assert!(rs_workbook_get_value_json(ptr::null(), addr.as_ptr()).is_null());
        assert_eq!(rs_workbook_recalculate(ptr::null_mut()), -1);
        assert_eq!(rs_workbook_set_pause_recalc(ptr::null_mut(), 1), -1);
        assert!(rs_workbook_sheet_names_json(ptr::null()).is_null());
        assert_eq!(rs_workbook_add_sheet(ptr::null_mut(), val.as_ptr()), -1);
        assert_eq!(rs_workbook_set_range_style_json(ptr::null_mut(), addr.as_ptr(), val.as_ptr()), -1);

        let wb = rs_workbook_new(ptr::null());
        assert!(!wb.is_null());
        assert_eq!(rs_workbook_save_xlsx(wb, ptr::null_mut(), ptr::null_mut()), -1);
        assert_eq!(rs_workbook_set_value(wb, ptr::null(), val.as_ptr()), -1);
        assert!(!rs_workbook_last_error(wb).is_null());

        let bad_json = cstr("{not valid json");
        assert_eq!(rs_workbook_set_range_style_json(wb, addr.as_ptr(), bad_json.as_ptr()), -1);
        assert!(!rs_workbook_last_error(wb).is_null());

        assert!(rs_workbook_open_xlsx(ptr::null(), 0, ptr::null(), 0).is_null());

        // Oversized length (> isize::MAX) must fail cleanly without creating a slice.
        let dummy_byte: u8 = 0x50;
        assert!(rs_workbook_open_xlsx(&dummy_byte, usize::MAX, ptr::null(), 0).is_null());
        assert!(!rs_workbook_last_error(ptr::null()).is_null());
        assert!(rs_workbook_open_bytes(&dummy_byte, usize::MAX, ptr::null(), 0).is_null());
        let mut dummy_mut: u8 = 0;
        rs_bytes_free(&mut dummy_mut, usize::MAX);

        // Strict open_xlsx rejects plain ASCII / HTML / JSON; open_bytes auto-detects CSV.
        let not_xlsx = b"this is not an xlsx file";
        assert!(
            rs_workbook_open_xlsx(not_xlsx.as_ptr(), not_xlsx.len(), ptr::null(), 0).is_null()
        );
        let csv_wb = rs_workbook_open_bytes(not_xlsx.as_ptr(), not_xlsx.len(), ptr::null(), 0);
        assert!(!csv_wb.is_null());
        rs_workbook_free(csv_wb);

        // Stale write error must be cleared by subsequent read calls (get_formula & get_value_json).
        assert_eq!(rs_workbook_delete_sheet(wb, 0), -1);
        assert!(!rs_workbook_last_error(wb).is_null());
        assert!(rs_workbook_get_formula(wb, addr.as_ptr()).is_null());
        assert!(
            rs_workbook_last_error(wb).is_null(),
            "successful get_formula returning NULL must clear stale handle error"
        );
        let bad_addr = cstr("Sheet1!NOT_A_CELL");
        assert!(rs_workbook_get_value_json(wb, bad_addr.as_ptr()).is_null());
        let latest_err = CStr::from_ptr(rs_workbook_last_error(wb))
            .to_str()
            .expect("utf-8 error");
        assert!(
            latest_err.contains("invalid A1 address"),
            "expected fresh A1 error, got {latest_err:?}"
        );

        rs_workbook_free(wb);
    }
}

#[test]
fn full_c_abi_lifecycle_styles_recalc_and_xlsx_roundtrip() {
    unsafe {
        let en_us = cstr("en-US");
        let wb = rs_workbook_new(en_us.as_ptr());
        assert!(!wb.is_null());

        assert_eq!(rs_workbook_set_pause_recalc(wb, 1), 0);

        let a1 = cstr("Sheet1!A1");
        let a2 = cstr("Sheet1!A2");
        let a3 = cstr("Sheet1!A3");
        let b1 = cstr("Sheet1!B1");
        let b2 = cstr("Sheet1!B2");

        assert_eq!(rs_workbook_set_number(wb, a1.as_ptr(), 15.5), 0);
        assert_eq!(rs_workbook_set_value(wb, a2.as_ptr(), cstr("24.5").as_ptr()), 0);
        assert_eq!(rs_workbook_set_formula(wb, a3.as_ptr(), cstr("=SUM(A1:A2)").as_ptr()), 0);
        assert_eq!(rs_workbook_set_text(wb, b1.as_ptr(), cstr("Tổng hợp").as_ptr()), 0);
        assert_eq!(rs_workbook_set_bool(wb, b2.as_ptr(), 1), 0);

        let eval_count = rs_workbook_set_pause_recalc(wb, 0);
        assert!(eval_count >= 1);

        let formatted = take_owned_string(rs_workbook_get_formatted(wb, a3.as_ptr()));
        assert_eq!(formatted, "40");

        let val_json = take_owned_string(rs_workbook_get_value_json(wb, a3.as_ptr()));
        assert!(val_json.contains("\"Number\""));
        assert!(val_json.contains("40"));

        let formula_str = take_owned_string(rs_workbook_get_formula(wb, a3.as_ptr()));
        assert_eq!(formula_str, "=SUM(A1:A2)");

        let style_json = cstr(
            r##"{"bold":true,"bgColor":"#1F4E79","fgColor":"#FFFFFF","numberFormat":"#,##0.00"}"##,
        );
        assert_eq!(
            rs_workbook_set_range_style_json(wb, cstr("Sheet1!A1:A3").as_ptr(), style_json.as_ptr()),
            0
        );
        assert_eq!(
            rs_workbook_set_range_border(
                wb,
                cstr("Sheet1!A1:B3").as_ptr(),
                cstr("outer").as_ptr(),
                cstr("medium").as_ptr(),
                cstr("#1F4E79").as_ptr(),
            ),
            0
        );
        let formatted_styled = take_owned_string(rs_workbook_get_formatted(wb, a3.as_ptr()));
        assert_eq!(formatted_styled, "40.00");

        let new_idx = rs_workbook_add_sheet(wb, cstr("Doanh thu").as_ptr());
        assert_eq!(new_idx, 1);
        assert_eq!(rs_workbook_rename_sheet(wb, 1, cstr("Báo cáo").as_ptr()), 0);
        let names_json = take_owned_string(rs_workbook_sheet_names_json(wb));
        assert_eq!(names_json, r#"["Sheet1","Báo cáo"]"#);

        let errs_json = take_owned_string(rs_workbook_errors_json(wb));
        assert_eq!(errs_json, "[]");
        let warn_json = take_owned_string(rs_workbook_save_warnings_json(wb));
        assert!(warn_json.contains("\"control_count\":0"));
        let sum_json = take_owned_string(rs_workbook_summary_json(wb));
        assert!(sum_json.contains("\"sheet_count\":2"));

        let mut out_ptr: *mut u8 = ptr::null_mut();
        let mut out_len: usize = 0;
        assert_eq!(rs_workbook_save_xlsx(wb, &mut out_ptr, &mut out_len), 0);
        assert!(!out_ptr.is_null());
        assert!(out_len > 100);

        let wb2 = rs_workbook_open_xlsx(out_ptr, out_len, en_us.as_ptr(), 1);
        rs_bytes_free(out_ptr, out_len);
        assert!(!wb2.is_null());

        let reloaded_fmt = take_owned_string(rs_workbook_get_formatted(wb2, a3.as_ptr()));
        assert_eq!(reloaded_fmt, "40.00");
        assert!(rs_workbook_recalculate(wb2) >= 1);

        assert_eq!(rs_workbook_delete_sheet(wb2, 1), 0);
        let names_after = take_owned_string(rs_workbook_sheet_names_json(wb2));
        assert_eq!(names_after, r#"["Sheet1"]"#);

        rs_workbook_free(wb2);
        rs_workbook_free(wb);
    }
}

#[test]
fn repeated_alloc_free_stress_no_corruption() {
    unsafe {
        let a1 = cstr("Sheet1!A1");
        let a2 = cstr("Sheet1!A2");
        let formula = cstr("=A1*3");
        for i in 0..200 {
            let wb = rs_workbook_new(ptr::null());
            assert!(!wb.is_null());
            assert_eq!(rs_workbook_set_number(wb, a1.as_ptr(), f64::from(i)), 0);
            assert_eq!(rs_workbook_set_formula(wb, a2.as_ptr(), formula.as_ptr()), 0);
            let s = take_owned_string(rs_workbook_get_formatted(wb, a2.as_ptr()));
            assert_eq!(s, (i * 3).to_string());

            let mut ptr_out: *mut u8 = ptr::null_mut();
            let mut len_out: usize = 0;
            assert_eq!(rs_workbook_save_xlsx(wb, &mut ptr_out, &mut len_out), 0);
            rs_bytes_free(ptr_out, len_out);
            rs_workbook_free(wb);
        }
    }
}
