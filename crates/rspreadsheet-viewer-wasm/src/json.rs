//! Zero-dependency compact JSON serialization helpers for `rspreadsheet-viewer-wasm`.

use std::fmt::Write as _;

/// Appends a properly escaped JSON string literal including surrounding quotes.
pub(crate) fn push_json_str(out: &mut String, s: &str) {
    out.push('"');
    for ch in s.chars() {
        match ch {
            '"' => out.push_str("\\\""),
            '\\' => out.push_str("\\\\"),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            c if (c as u32) < 0x20 => {
                let _ = write!(out, "\\u{:04x}", c as u32);
            }
            c => out.push(c),
        }
    }
    out.push('"');
}

/// Appends an `#RRGGBB` CSS color string literal from `0xAARRGGBB`.
pub(crate) fn push_css_hex(out: &mut String, argb: u32) {
    let _ = write!(out, "\"#{:06X}\"", argb & 0x00FF_FFFF);
}

/// Appends a finite JSON number (`0` for non-finite values so output is always valid JSON).
pub(crate) fn push_json_f64(out: &mut String, val: f64) {
    if val.is_finite() {
        let _ = write!(out, "{val}");
    } else {
        out.push('0');
    }
}
