//! `rspreadsheet-ffi` — Panic-safe, leak-free C-ABI shared library wrapping `rspreadsheet`.
//!
//! Every `extern "C"` function validates all incoming pointers and UTF-8 strings, wraps Rust
//! execution in [`std::panic::catch_unwind`], never uses `Box::leak`, and returns owned strings
//! and byte buffers paired with explicit [`rs_string_free`] and [`rs_bytes_free`] destructors.

#![deny(clippy::unwrap_used, clippy::expect_used)]

mod style;

use std::cell::RefCell;
use std::ffi::{CStr, CString, c_char};
use std::panic::{AssertUnwindSafe, catch_unwind};
use std::ptr;
use std::slice;

use rspreadsheet::{CellData, LocaleId, OpenOptions, Spreadsheet};

use crate::style::{parse_border_area, parse_border_edge, parse_style_patch_json};

/// Opaque handle representing a live headless spreadsheet session across the C-ABI boundary.
pub struct RsWorkbook {
    inner: Spreadsheet,
    last_error: RefCell<Option<CString>>,
}

thread_local! {
    static THREAD_LAST_ERROR: RefCell<Option<CString>> = const { RefCell::new(None) };
}

fn sanitize_cstring(msg: &str) -> CString {
    if !msg.as_bytes().contains(&0) {
        if let Ok(cs) = CString::new(msg) {
            return cs;
        }
    }
    let cleaned: Vec<u8> = msg
        .bytes()
        .map(|b| if b == 0 { b' ' } else { b })
        .collect();
    CString::new(cleaned).unwrap_or_default()
}

fn set_thread_error(msg: &str) {
    let cs = sanitize_cstring(msg);
    let _ = THREAD_LAST_ERROR.try_with(|slot| {
        if let Ok(mut guard) = slot.try_borrow_mut() {
            *guard = Some(cs);
        }
    });
}

fn clear_thread_error() {
    let _ = THREAD_LAST_ERROR.try_with(|slot| {
        if let Ok(mut guard) = slot.try_borrow_mut() {
            *guard = None;
        }
    });
}

impl RsWorkbook {
    fn new(inner: Spreadsheet) -> Self {
        Self {
            inner,
            last_error: RefCell::new(None),
        }
    }

    fn set_error(&self, msg: &str) {
        let cs = sanitize_cstring(msg);
        if let Ok(mut guard) = self.last_error.try_borrow_mut() {
            *guard = Some(cs.clone());
        }
        let _ = THREAD_LAST_ERROR.try_with(|slot| {
            if let Ok(mut guard) = slot.try_borrow_mut() {
                *guard = Some(cs);
            }
        });
    }

    fn clear_error(&self) {
        if let Ok(mut guard) = self.last_error.try_borrow_mut() {
            *guard = None;
        }
        clear_thread_error();
    }
}

/// Converts a required C string pointer into a validated UTF-8 `&str`.
fn read_required_cstr<'a>(ptr: *const c_char, label: &str) -> Result<&'a str, String> {
    if ptr.is_null() {
        return Err(format!("null pointer passed for {label}"));
    }
    // SAFETY: Caller passed a non-null NUL-terminated C string valid for the duration of this FFI call.
    let cstr = unsafe { CStr::from_ptr(ptr) };
    cstr.to_str()
        .map_err(|err| format!("invalid UTF-8 in {label}: {err}"))
}

/// Converts an optional C string pointer (`NULL` -> `None`) into a validated UTF-8 `Option<&str>`.
fn read_optional_cstr<'a>(ptr: *const c_char, label: &str) -> Result<Option<&'a str>, String> {
    if ptr.is_null() {
        return Ok(None);
    }
    read_required_cstr(ptr, label).map(Some)
}

fn parse_locale_opt(ptr: *const c_char) -> Result<LocaleId, String> {
    match read_optional_cstr(ptr, "locale")? {
        None => Ok(LocaleId::ViVn),
        Some(tag) => {
            let trimmed = tag.trim();
            if trimmed.is_empty() {
                Ok(LocaleId::ViVn)
            } else {
                LocaleId::from_locale_tag(trimmed)
                    .ok_or_else(|| format!("unsupported locale {trimmed:?}; expected vi-VN, en-US, or zh-CN"))
            }
        }
    }
}

fn into_owned_c_string(s: &str) -> *mut c_char {
    sanitize_cstring(s).into_raw()
}

fn write_owned_bytes(
    bytes: Vec<u8>,
    out_ptr: *mut *mut u8,
    out_len: *mut usize,
) -> Result<(), String> {
    if out_ptr.is_null() || out_len.is_null() {
        return Err("null output buffer pointer passed".to_string());
    }
    let boxed: Box<[u8]> = bytes.into_boxed_slice();
    let len = boxed.len();
    let raw_ptr = if len == 0 {
        ptr::null_mut()
    } else {
        Box::into_raw(boxed) as *mut u8
    };
    // SAFETY: Both `out_ptr` and `out_len` were checked non-null above and point to writable caller slots.
    unsafe {
        *out_ptr = raw_ptr;
        *out_len = len;
    }
    Ok(())
}

/// Helper executing a mutable workbook operation safely inside `catch_unwind`.
fn with_wb_mut_i32<F>(wb: *mut RsWorkbook, f: F) -> i32
where
    F: FnOnce(&mut RsWorkbook) -> Result<i32, String>,
{
    if wb.is_null() {
        set_thread_error("null RsWorkbook handle");
        return -1;
    }
    // SAFETY: `wb` was checked non-null and originates from `rs_workbook_new` / `rs_workbook_open_*`
    // with exclusive caller access during this FFI call.
    let handle = unsafe { &mut *wb };
    handle.clear_error();
    match catch_unwind(AssertUnwindSafe(|| f(handle))) {
        Ok(Ok(code)) => code,
        Ok(Err(msg)) => {
            handle.set_error(&msg);
            -1
        }
        Err(_) => {
            handle.set_error("internal panic caught at FFI boundary");
            -1
        }
    }
}

/// Helper executing a read-only workbook operation returning an owned `*mut c_char`.
fn with_wb_str<F>(wb: *const RsWorkbook, f: F) -> *mut c_char
where
    F: FnOnce(&RsWorkbook) -> Result<Option<String>, String>,
{
    if wb.is_null() {
        set_thread_error("null RsWorkbook handle");
        return ptr::null_mut();
    }
    // SAFETY: `wb` was checked non-null and points to a valid live `RsWorkbook` handle.
    let handle = unsafe { &*wb };
    handle.clear_error();
    match catch_unwind(AssertUnwindSafe(|| f(handle))) {
        Ok(Ok(Some(text))) => into_owned_c_string(&text),
        Ok(Ok(None)) => ptr::null_mut(),
        Ok(Err(msg)) => {
            handle.set_error(&msg);
            ptr::null_mut()
        }
        Err(_) => {
            handle.set_error("internal panic caught at FFI boundary");
            ptr::null_mut()
        }
    }
}

/// Helper executing a read-only workbook operation returning an `i32` status code (`0` / `-1`).
fn with_wb_ref_i32<F>(wb: *const RsWorkbook, f: F) -> i32
where
    F: FnOnce(&RsWorkbook) -> Result<i32, String>,
{
    if wb.is_null() {
        set_thread_error("null RsWorkbook handle");
        return -1;
    }
    // SAFETY: `wb` was checked non-null and points to a valid live `RsWorkbook` handle.
    let handle = unsafe { &*wb };
    handle.clear_error();
    match catch_unwind(AssertUnwindSafe(|| f(handle))) {
        Ok(Ok(code)) => code,
        Ok(Err(msg)) => {
            handle.set_error(&msg);
            -1
        }
        Err(_) => {
            handle.set_error("internal panic caught at FFI boundary");
            -1
        }
    }
}

// =============================================================================
// Lifecycle & I/O
// =============================================================================

/// Creates a new blank workbook for `locale` (`NULL` or `""` defaults to `"vi-VN"`).
/// Returns `NULL` on invalid locale; inspect `rs_workbook_last_error(NULL)`.
///
/// # Safety
/// `locale`, when non-null, must point to a valid NUL-terminated UTF-8 C string.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_new(locale: *const c_char) -> *mut RsWorkbook {
    clear_thread_error();
    match catch_unwind(AssertUnwindSafe(|| {
        let loc = parse_locale_opt(locale)?;
        Ok::<RsWorkbook, String>(RsWorkbook::new(Spreadsheet::with_locale(loc)))
    })) {
        Ok(Ok(wb)) => Box::into_raw(Box::new(wb)),
        Ok(Err(msg)) => {
            set_thread_error(&msg);
            ptr::null_mut()
        }
        Err(_) => {
            set_thread_error("internal panic caught in rs_workbook_new");
            ptr::null_mut()
        }
    }
}

/// Opens a strict OpenXML `.xlsx` / `.xlsm` byte buffer in memory (rejects non-ZIP / CSV payloads).
///
/// Pass `locale = NULL` for default `"vi-VN"` and `recalculate = 0` to keep Excel cached values
/// (`!= 0` recalculates all formulas on load). Returns `NULL` on failure.
///
/// # Safety
/// `bytes` must be valid for `len` readable bytes when non-null; `locale`, when non-null, must
/// point to a valid NUL-terminated UTF-8 C string.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_open_xlsx(
    bytes: *const u8,
    len: usize,
    locale: *const c_char,
    recalculate: i32,
) -> *mut RsWorkbook {
    clear_thread_error();
    match catch_unwind(AssertUnwindSafe(|| {
        if bytes.is_null() || len == 0 {
            return Err("empty or null byte buffer".to_string());
        }
        if len > (isize::MAX as usize) {
            return Err(format!("byte buffer length {len} exceeds isize::MAX"));
        }
        let loc = parse_locale_opt(locale)?;
        // SAFETY: `bytes` is non-null, `0 < len <= isize::MAX`, and caller guarantees `len` readable bytes.
        let data = unsafe { slice::from_raw_parts(bytes, len) };
        let opts = OpenOptions::with_locale(loc).with_recalculate_on_load(recalculate != 0);
        let sheet = Spreadsheet::from_xlsx_bytes_with_options(data, &opts)
            .map_err(|err| err.to_string())?;
        Ok::<RsWorkbook, String>(RsWorkbook::new(sheet))
    })) {
        Ok(Ok(wb)) => Box::into_raw(Box::new(wb)),
        Ok(Err(msg)) => {
            set_thread_error(&msg);
            ptr::null_mut()
        }
        Err(_) => {
            set_thread_error("internal panic caught in rs_workbook_open_xlsx");
            ptr::null_mut()
        }
    }
}

/// Auto-detects format (`.xlsx`, `.xls`, or `.csv`) by magic bytes and opens a buffer in memory.
///
/// # Safety
/// `bytes` must be valid for `len` readable bytes when non-null; `locale`, when non-null, must
/// point to a valid NUL-terminated UTF-8 C string.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_open_bytes(
    bytes: *const u8,
    len: usize,
    locale: *const c_char,
    recalculate: i32,
) -> *mut RsWorkbook {
    clear_thread_error();
    match catch_unwind(AssertUnwindSafe(|| {
        if bytes.is_null() || len == 0 {
            return Err("empty or null byte buffer".to_string());
        }
        if len > (isize::MAX as usize) {
            return Err(format!("byte buffer length {len} exceeds isize::MAX"));
        }
        let loc = parse_locale_opt(locale)?;
        // SAFETY: `bytes` is non-null, `0 < len <= isize::MAX`, and caller guarantees `len` readable bytes.
        let data = unsafe { slice::from_raw_parts(bytes, len) };
        let opts = OpenOptions::with_locale(loc).with_recalculate_on_load(recalculate != 0);
        let sheet = Spreadsheet::open_bytes(data, &opts).map_err(|err| err.to_string())?;
        Ok::<RsWorkbook, String>(RsWorkbook::new(sheet))
    })) {
        Ok(Ok(wb)) => Box::into_raw(Box::new(wb)),
        Ok(Err(msg)) => {
            set_thread_error(&msg);
            ptr::null_mut()
        }
        Err(_) => {
            set_thread_error("internal panic caught in rs_workbook_open_bytes");
            ptr::null_mut()
        }
    }
}

/// Opens a workbook file (`.xlsx`, `.xls`, or `.csv`) directly from UTF-8 file `path`.
///
/// # Safety
/// `path` and optional `locale` must be valid NUL-terminated UTF-8 C strings when non-null.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_open_file(
    path: *const c_char,
    locale: *const c_char,
    recalculate: i32,
) -> *mut RsWorkbook {
    clear_thread_error();
    match catch_unwind(AssertUnwindSafe(|| {
        let path_str = read_required_cstr(path, "path")?;
        let loc = parse_locale_opt(locale)?;
        let opts = OpenOptions::with_locale(loc).with_recalculate_on_load(recalculate != 0);
        let sheet = Spreadsheet::open_file_with_options(path_str, &opts)
            .map_err(|err| err.to_string())?;
        Ok::<RsWorkbook, String>(RsWorkbook::new(sheet))
    })) {
        Ok(Ok(wb)) => Box::into_raw(Box::new(wb)),
        Ok(Err(msg)) => {
            set_thread_error(&msg);
            ptr::null_mut()
        }
        Err(_) => {
            set_thread_error("internal panic caught in rs_workbook_open_file");
            ptr::null_mut()
        }
    }
}

/// Serializes the workbook to `.xlsx` bytes, storing the owned buffer in `*out_ptr` / `*out_len`.
///
/// Returns `0` on success, `-1` on error. Caller MUST free `*out_ptr` with `rs_bytes_free(*out_ptr, *out_len)`.
///
/// # Safety
/// `wb` must be a live handle returned by `rs_workbook_new` / `rs_workbook_open_*`, and `out_ptr`
/// / `out_len` must point to writable caller storage when non-null.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_save_xlsx(
    wb: *const RsWorkbook,
    out_ptr: *mut *mut u8,
    out_len: *mut usize,
) -> i32 {
    with_wb_ref_i32(wb, |handle| {
        let bytes = handle.inner.to_xlsx_bytes().map_err(|err| err.to_string())?;
        write_owned_bytes(bytes, out_ptr, out_len)?;
        Ok(0)
    })
}

/// Saves the workbook directly to an `.xlsx` file at UTF-8 `path`. Returns `0` on success, `-1` on error.
///
/// # Safety
/// `wb` must be a live workbook handle and `path` a valid NUL-terminated UTF-8 C string when non-null.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_save_xlsx_file(wb: *const RsWorkbook, path: *const c_char) -> i32 {
    with_wb_ref_i32(wb, |handle| {
        let path_str = read_required_cstr(path, "path")?;
        handle
            .inner
            .save_xlsx(path_str)
            .map_err(|err| err.to_string())?;
        Ok(0)
    })
}

/// Exports worksheet `sheet_index` to RFC 4180 CSV/TSV bytes.
/// Caller MUST free `*out_ptr` with `rs_bytes_free(*out_ptr, *out_len)`.
///
/// # Safety
/// `wb` must be a live workbook handle and `out_ptr` / `out_len` must point to writable storage when non-null.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_save_csv(
    wb: *const RsWorkbook,
    sheet_index: usize,
    delimiter: u8,
    utf8_bom: i32,
    out_ptr: *mut *mut u8,
    out_len: *mut usize,
) -> i32 {
    with_wb_ref_i32(wb, |handle| {
        let bytes = handle
            .inner
            .to_csv_bytes(sheet_index, delimiter, utf8_bom != 0)
            .map_err(|err| err.to_string())?;
        write_owned_bytes(bytes, out_ptr, out_len)?;
        Ok(0)
    })
}

// =============================================================================
// Cell Mutation & Reading
// =============================================================================

/// Sets a cell at A1 `address` using locale-aware user input classification (numbers, percents,
/// dates, booleans, formulas starting with `'='`, or text). Returns `0` on success, `-1` on error.
///
/// # Safety
/// `wb` must be a live, exclusively accessed workbook handle; non-null C strings must be valid NUL-terminated UTF-8.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_set_value(
    wb: *mut RsWorkbook,
    address: *const c_char,
    value: *const c_char,
) -> i32 {
    with_wb_mut_i32(wb, |handle| {
        let addr = read_required_cstr(address, "address")?;
        let val = read_required_cstr(value, "value")?;
        handle
            .inner
            .set_input_a1(addr, val)
            .map_err(|err| err.to_string())?;
        Ok(0)
    })
}

/// Sets an explicit numeric IEEE 754 `f64` value at A1 `address`.
///
/// # Safety
/// `wb` must be a live, exclusively accessed workbook handle; non-null C strings must be valid NUL-terminated UTF-8.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_set_number(
    wb: *mut RsWorkbook,
    address: *const c_char,
    value: f64,
) -> i32 {
    with_wb_mut_i32(wb, |handle| {
        let addr = read_required_cstr(address, "address")?;
        handle
            .inner
            .set_value_a1(addr, value)
            .map_err(|err| err.to_string())?;
        Ok(0)
    })
}

/// Sets an explicit UTF-8 text string at A1 `address` (never parsed as a formula or number).
///
/// # Safety
/// `wb` must be a live, exclusively accessed workbook handle; non-null C strings must be valid NUL-terminated UTF-8.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_set_text(
    wb: *mut RsWorkbook,
    address: *const c_char,
    text: *const c_char,
) -> i32 {
    with_wb_mut_i32(wb, |handle| {
        let addr = read_required_cstr(address, "address")?;
        let raw = read_required_cstr(text, "text")?;
        handle
            .inner
            .set_value_a1(addr, CellData::Text(raw.to_string()))
            .map_err(|err| err.to_string())?;
        Ok(0)
    })
}

/// Sets an explicit boolean (`value != 0`) at A1 `address`.
///
/// # Safety
/// `wb` must be a live, exclusively accessed workbook handle; non-null C strings must be valid NUL-terminated UTF-8.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_set_bool(
    wb: *mut RsWorkbook,
    address: *const c_char,
    value: i32,
) -> i32 {
    with_wb_mut_i32(wb, |handle| {
        let addr = read_required_cstr(address, "address")?;
        handle
            .inner
            .set_value_a1(addr, value != 0)
            .map_err(|err| err.to_string())?;
        Ok(0)
    })
}

/// Clears the value and formula of the cell at A1 `address` while keeping its style.
///
/// # Safety
/// `wb` must be a live, exclusively accessed workbook handle; non-null C strings must be valid NUL-terminated UTF-8.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_clear_cell(wb: *mut RsWorkbook, address: *const c_char) -> i32 {
    with_wb_mut_i32(wb, |handle| {
        let addr = read_required_cstr(address, "address")?;
        handle
            .inner
            .clear_a1(addr)
            .map_err(|err| err.to_string())?;
        Ok(0)
    })
}

/// Installs and evaluates a formula at A1 `address` (leading `'='` is optional).
///
/// # Safety
/// `wb` must be a live, exclusively accessed workbook handle; non-null C strings must be valid NUL-terminated UTF-8.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_set_formula(
    wb: *mut RsWorkbook,
    address: *const c_char,
    formula: *const c_char,
) -> i32 {
    with_wb_mut_i32(wb, |handle| {
        let addr = read_required_cstr(address, "address")?;
        let f_str = read_required_cstr(formula, "formula")?;
        handle
            .inner
            .set_formula_a1(addr, f_str)
            .map_err(|err| err.to_string())?;
        Ok(0)
    })
}

/// Returns the locale-formatted display text at A1 `address` as an owned UTF-8 C string,
/// or `NULL` on error. Caller MUST free the result with `rs_string_free`.
///
/// # Safety
/// `wb` must be a live workbook handle; non-null C strings must be valid NUL-terminated UTF-8.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_get_formatted(
    wb: *const RsWorkbook,
    address: *const c_char,
) -> *mut c_char {
    with_wb_str(wb, |handle| {
        let addr = read_required_cstr(address, "address")?;
        let text = handle
            .inner
            .get_formatted_a1(addr)
            .map_err(|err| err.to_string())?;
        Ok(Some(text))
    })
}

/// Returns the typed cell value at A1 `address` encoded as JSON:
/// `{"type":"Empty"}`, `{"type":"Number","value":42.5}`, `{"type":"Text","value":"..."}`,
/// `{"type":"Bool","value":true}`, or `{"type":"Error","value":"#DIV/0!"}`.
/// Caller MUST free the result with `rs_string_free`.
///
/// # Safety
/// `wb` must be a live workbook handle; non-null C strings must be valid NUL-terminated UTF-8.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_get_value_json(
    wb: *const RsWorkbook,
    address: *const c_char,
) -> *mut c_char {
    with_wb_str(wb, |handle| {
        let addr = read_required_cstr(address, "address")?;
        let data = handle
            .inner
            .get_value_a1(addr)
            .map_err(|err| err.to_string())?;
        let json = serde_json::to_string(&data).map_err(|err| err.to_string())?;
        Ok(Some(json))
    })
}

/// Returns the formula text (with leading `'='`) at A1 `address`, or `NULL` if the cell has no
/// formula (or on error; check `rs_workbook_last_error`). Caller MUST free non-null results with `rs_string_free`.
///
/// # Safety
/// `wb` must be a live workbook handle; non-null C strings must be valid NUL-terminated UTF-8.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_get_formula(
    wb: *const RsWorkbook,
    address: *const c_char,
) -> *mut c_char {
    with_wb_str(wb, |handle| {
        let addr = read_required_cstr(address, "address")?;
        handle
            .inner
            .get_formula_a1(addr)
            .map_err(|err| err.to_string())
    })
}

// =============================================================================
// Recalculation, Locale, Sheets, Styling & Diagnostics
// =============================================================================

/// Recalculates all formulas in the workbook. Returns evaluated formula count (`>= 0`) or `-1` on error.
///
/// # Safety
/// `wb` must be a live, exclusively accessed workbook handle when non-null.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_recalculate(wb: *mut RsWorkbook) -> i32 {
    with_wb_mut_i32(wb, |handle| {
        let report = handle.inner.recalculate();
        Ok(i32::try_from(report.evaluated_count).unwrap_or(i32::MAX))
    })
}

/// Pauses (`paused != 0`) or resumes (`paused == 0`, evaluating pending dirty formulas) automatic
/// recalculation. Returns evaluated formula count (`>= 0`) on resume, `0` on pause, or `-1` on error.
///
/// # Safety
/// `wb` must be a live, exclusively accessed workbook handle when non-null.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_set_pause_recalc(wb: *mut RsWorkbook, paused: i32) -> i32 {
    with_wb_mut_i32(wb, |handle| {
        if paused != 0 {
            handle.inner.pause_recalc();
            Ok(0)
        } else {
            let report = handle.inner.resume_recalc();
            Ok(i32::try_from(report.evaluated_count).unwrap_or(i32::MAX))
        }
    })
}

/// Switches the active workbook locale (`"vi-VN"`, `"en-US"`, or `"zh-CN"`).
///
/// # Safety
/// `wb` must be a live, exclusively accessed workbook handle; non-null C strings must be valid NUL-terminated UTF-8.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_set_locale(wb: *mut RsWorkbook, locale: *const c_char) -> i32 {
    with_wb_mut_i32(wb, |handle| {
        let loc = parse_locale_opt(locale)?;
        handle.inner.set_locale(loc);
        Ok(0)
    })
}

/// Returns worksheet names in tab order as a JSON string array (`["Sheet1",...]`).
/// Caller MUST free the result with `rs_string_free`.
///
/// # Safety
/// `wb` must be a live workbook handle when non-null.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_sheet_names_json(wb: *const RsWorkbook) -> *mut c_char {
    with_wb_str(wb, |handle| {
        let names = handle.inner.sheet_names();
        let json = serde_json::to_string(&names).map_err(|err| err.to_string())?;
        Ok(Some(json))
    })
}

/// Adds a new worksheet named `name`. Returns its 0-based tab index (`>= 0`) or `-1` on error.
///
/// # Safety
/// `wb` must be a live, exclusively accessed workbook handle; non-null C strings must be valid NUL-terminated UTF-8.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_add_sheet(wb: *mut RsWorkbook, name: *const c_char) -> i32 {
    with_wb_mut_i32(wb, |handle| {
        let sheet_name = read_required_cstr(name, "name")?;
        let idx = handle
            .inner
            .add_sheet(sheet_name)
            .map_err(|err| err.to_string())?;
        Ok(i32::try_from(idx).unwrap_or(i32::MAX))
    })
}

/// Renames worksheet at 0-based `sheet_index` to `new_name`. Returns `0` on success, `-1` on error.
///
/// # Safety
/// `wb` must be a live, exclusively accessed workbook handle; non-null C strings must be valid NUL-terminated UTF-8.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_rename_sheet(
    wb: *mut RsWorkbook,
    sheet_index: usize,
    new_name: *const c_char,
) -> i32 {
    with_wb_mut_i32(wb, |handle| {
        let name = read_required_cstr(new_name, "new_name")?;
        handle
            .inner
            .rename_sheet(sheet_index, name)
            .map_err(|err| err.to_string())?;
        Ok(0)
    })
}

/// Deletes worksheet at 0-based `sheet_index`. Returns `0` on success, `-1` on error.
///
/// # Safety
/// `wb` must be a live, exclusively accessed workbook handle when non-null.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_delete_sheet(wb: *mut RsWorkbook, sheet_index: usize) -> i32 {
    with_wb_mut_i32(wb, |handle| {
        handle
            .inner
            .delete_sheet(sheet_index)
            .map_err(|err| err.to_string())?;
        Ok(0)
    })
}

/// Applies a JSON style patch across A1 `range` (`"Sheet1!A1:D1"`). Returns `0` on success, `-1` on error.
///
/// # Safety
/// `wb` must be a live, exclusively accessed workbook handle; non-null C strings must be valid NUL-terminated UTF-8.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_set_range_style_json(
    wb: *mut RsWorkbook,
    range: *const c_char,
    style_json: *const c_char,
) -> i32 {
    with_wb_mut_i32(wb, |handle| {
        let range_str = read_required_cstr(range, "range")?;
        let json_str = read_required_cstr(style_json, "style_json")?;
        let patch = parse_style_patch_json(json_str, handle.inner.locale())?;
        handle
            .inner
            .set_range_style_a1(range_str, &patch)
            .map_err(|err| err.to_string())?;
        Ok(0)
    })
}

/// Applies a 10-mode border placement (`"all"`, `"outer"`, `"inner"`, `"top"`, `"right"`, `"bottom"`,
/// `"left"`, `"centerH"`, `"centerV"`, `"none"`) across A1 `range`. `color_hex` may be `NULL`.
///
/// # Safety
/// `wb` must be a live, exclusively accessed workbook handle; non-null C strings must be valid NUL-terminated UTF-8.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_set_range_border(
    wb: *mut RsWorkbook,
    range: *const c_char,
    area: *const c_char,
    line_style: *const c_char,
    color_hex: *const c_char,
) -> i32 {
    with_wb_mut_i32(wb, |handle| {
        let range_str = read_required_cstr(range, "range")?;
        let area_str = read_required_cstr(area, "area")?;
        let style_str = read_optional_cstr(line_style, "line_style")?.unwrap_or("thin");
        let color_opt = read_optional_cstr(color_hex, "color_hex")?;

        let border_area = parse_border_area(area_str)?;
        let edge = parse_border_edge(style_str, color_opt)?;
        handle
            .inner
            .set_range_border_a1(range_str, border_area, edge)
            .map_err(|err| err.to_string())?;
        Ok(0)
    })
}

/// Returns all formula/value error cells in the workbook as a JSON array.
/// Caller MUST free the result with `rs_string_free`.
///
/// # Safety
/// `wb` must be a live workbook handle when non-null.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_errors_json(wb: *const RsWorkbook) -> *mut c_char {
    with_wb_str(wb, |handle| {
        let errs = handle.inner.find_errors();
        let json = serde_json::to_string(&errs).map_err(|err| err.to_string())?;
        Ok(Some(json))
    })
}

/// Returns workbook save warnings as JSON. Caller MUST free the result with `rs_string_free`.
///
/// # Safety
/// `wb` must be a live workbook handle when non-null.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_save_warnings_json(wb: *const RsWorkbook) -> *mut c_char {
    with_wb_str(wb, |handle| {
        let warnings = handle.inner.save_warnings();
        let json = serde_json::to_string(&warnings).map_err(|err| err.to_string())?;
        Ok(Some(json))
    })
}

/// Returns workbook summary diagnostics as JSON. Caller MUST free the result with `rs_string_free`.
///
/// # Safety
/// `wb` must be a live workbook handle when non-null.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_summary_json(wb: *const RsWorkbook) -> *mut c_char {
    with_wb_str(wb, |handle| {
        let summary = handle.inner.summary();
        let json = serde_json::to_string(&summary).map_err(|err| err.to_string())?;
        Ok(Some(json))
    })
}

// =============================================================================
// Error Inspection & Destructors
// =============================================================================

/// Returns a borrowed UTF-8 error message from the last failed call on `wb` (or on the current
/// thread when `wb` is `NULL`), or `NULL` if the most recent call succeeded.
///
/// The returned pointer is borrowed and remains valid until the next FFI call on `wb` or the
/// current thread; do NOT pass it to `rs_string_free`.
///
/// # Safety
/// `wb`, when non-null, must point to a valid live `RsWorkbook` handle.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_last_error(wb: *const RsWorkbook) -> *const c_char {
    catch_unwind(AssertUnwindSafe(|| {
        if !wb.is_null() {
            // SAFETY: `wb` was checked non-null and points to a valid live `RsWorkbook` handle.
            let handle = unsafe { &*wb };
            return handle
                .last_error
                .try_borrow()
                .ok()
                .and_then(|guard| guard.as_ref().map(|cs| cs.as_ptr()))
                .unwrap_or(ptr::null());
        }
        THREAD_LAST_ERROR
            .try_with(|slot| {
                slot.try_borrow()
                    .ok()
                    .and_then(|guard| guard.as_ref().map(|cs| cs.as_ptr()))
                    .unwrap_or(ptr::null())
            })
            .unwrap_or(ptr::null())
    }))
    .unwrap_or(ptr::null())
}

/// Frees an owned string previously returned by `rs_workbook_*`. Passing `NULL` is a safe no-op.
///
/// # Safety
/// `ptr`, when non-null, must have been returned by an owned-string function of this library and
/// must not be freed more than once.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_string_free(ptr: *mut c_char) {
    if ptr.is_null() {
        return;
    }
    let _ = catch_unwind(AssertUnwindSafe(|| {
        // SAFETY: `ptr` was created via `CString::into_raw` by this library and is freed at most once.
        unsafe {
            drop(CString::from_raw(ptr));
        }
    }));
}

/// Frees an owned byte buffer previously returned by `rs_workbook_save_xlsx` or `rs_workbook_save_csv`.
/// Passing `NULL`, `len == 0`, or `len > isize::MAX` is a safe no-op.
///
/// # Safety
/// `(ptr, len)`, when `ptr` is non-null and `0 < len <= isize::MAX`, must have been returned by
/// `rs_workbook_save_xlsx` or `rs_workbook_save_csv` and must not be freed more than once.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_bytes_free(ptr: *mut u8, len: usize) {
    if ptr.is_null() || len == 0 || len > (isize::MAX as usize) {
        return;
    }
    let _ = catch_unwind(AssertUnwindSafe(|| {
        // SAFETY: `ptr` and `len` originate from `Box<[u8]>::into_raw` in `write_owned_bytes` (so
        // allocation capacity equals `len <= isize::MAX`) and are freed at most once.
        unsafe {
            let slice_ptr = ptr::slice_from_raw_parts_mut(ptr, len);
            drop(Box::from_raw(slice_ptr));
        }
    }));
}

/// Destroys a workbook handle created by `rs_workbook_new` or `rs_workbook_open_*`.
/// Passing `NULL` is a safe no-op.
///
/// # Safety
/// `wb`, when non-null, must have been returned by `rs_workbook_new` or `rs_workbook_open_*` and
/// must not be freed more than once.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn rs_workbook_free(wb: *mut RsWorkbook) {
    if wb.is_null() {
        return;
    }
    let _ = catch_unwind(AssertUnwindSafe(|| {
        // SAFETY: `wb` was allocated with `Box::into_raw(Box::new(RsWorkbook))` and is freed at most once.
        unsafe {
            drop(Box::from_raw(wb));
        }
    }));
}
