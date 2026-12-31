//! `rspreadsheet-locale` — Pure-`std` Excel IEEE 754 15-digit float semantics, 1900/1904 serial
//! date conversion (preserving Lotus 1-2-3 `1900-02-29 == 60`), 100% port of ReoGrid's pinned
//! `vi-VN` `NumberCulture`, and compact SSF number/currency/percent/date/section formatting.

#![forbid(unsafe_code)]

pub mod culture;
pub mod date;
pub mod math;
mod number_text;
pub mod ssf;
mod ssf_number;

pub use culture::{
    CellFormatKind, LocaleId, NumberCulture, has_significant_leading_zero, try_read_strict,
};
pub use date::{
    civil_from_days, days_from_civil, gregorian_days_in_month, is_gregorian_leap_year, parse_date_input, parse_date_text, parse_seconds,
    parse_time_text, serial_to_ymdhms, ymd_to_serial, ymdhms_to_serial,
};
pub use math::{
    excel_float_cmp, excel_float_eq, excel_snap_add, excel_snap_sub, round_15_significant,
};
pub use number_text::parse_number_text;
pub use ssf::{
    FormattedText, MAX_SSF_OUTPUT_CHARS, STANDARD_INDEXED_COLORS, builtin_num_fmt_code,
    builtin_num_fmt_code_for_locale, format_excel_text, format_excel_value,
    format_excel_value_for_locale, format_general, format_number_as_text, is_date_num_fmt,
    try_format_excel_text, try_format_excel_value,
};
