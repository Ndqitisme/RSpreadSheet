//! High-speed SIMD-accelerated RFC 4180 CSV/TSV reader and writer powered by `memchr`.
//!
//! Features:
//! - Automatic delimiter detection (`,`, `;`, `\t`) scanning outside double-quoted regions.
//! - UTF-8 BOM (`EF BB BF`) and UTF-16LE/BE BOM (`FF FE` / `FE FF`) decoding; explicit byte-offset
//!   [`IoError::InvalidEncoding`] diagnostics on legacy non-UTF-8 bytes so the UI can prompt for
//!   `Windows-1258` / `Windows-1252` instead of corrupting Vietnamese diacritics silently.
//! - Full RFC 4180 state machine for `"..."` fields, escaped `""` quotes, and embedded `\r\n` / `\n`
//!   newlines inside cells.
//! - Leading-zero text preservation (`"0518431563"`, `00123`) preventing phone/tax-ID corruption.
//! - Zero-overhead `DenseNumericRow` fast-path (`append_numeric_row` / `bulk_load_row_optional_numbers`)
//!   for pure numeric rows, saving 3–4x RAM on large datasets.

use std::borrow::Cow;

use memchr::{memchr, memchr2, memchr3};
use rspreadsheet_locale::round_15_significant;
use rspreadsheet_model::{
    CellError, CellValue, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, SheetId, SheetStore, Workbook,
};

use crate::{IoError, LoadOptions};

const UTF8_BOM: [u8; 3] = [0xEF, 0xBB, 0xBF];
const UTF16LE_BOM: [u8; 2] = [0xFF, 0xFE];
const UTF16BE_BOM: [u8; 2] = [0xFE, 0xFF];

/// Auto-detects the most consistent delimiter among `,`, `;`, and `\t` over the first `8 KiB`
/// (up to `16` non-empty logical records), ignoring delimiters inside `"..."` quotes and decoding
/// `UTF-8`, `UTF-16LE`, and `UTF-16BE` BOM-prefixed buffers automatically.
pub fn detect_csv_delimiter(bytes: &[u8]) -> u8 {
    if let Some(rest) = bytes.strip_prefix(&UTF16LE_BOM) {
        let decoded = decode_utf16_sample(rest, true);
        return detect_csv_delimiter_utf8(decoded.as_bytes());
    }
    if let Some(rest) = bytes.strip_prefix(&UTF16BE_BOM) {
        let decoded = decode_utf16_sample(rest, false);
        return detect_csv_delimiter_utf8(decoded.as_bytes());
    }
    let body = bytes.strip_prefix(&UTF8_BOM).unwrap_or(bytes);
    detect_csv_delimiter_utf8(body)
}

fn decode_utf16_sample(rest: &[u8], little_endian: bool) -> String {
    let byte_cap = rest.len().min(16 * 1024) & !1;
    let slice = &rest[..byte_cap];
    let iter = slice.as_chunks::<2>().0.iter().map(|&pair| {
        if little_endian {
            u16::from_le_bytes(pair)
        } else {
            u16::from_be_bytes(pair)
        }
    });
    let mut out = String::with_capacity(byte_cap / 2);
    for res in char::decode_utf16(iter) {
        match res {
            Ok(ch) => out.push(ch),
            Err(_) => out.push('\u{FFFD}'),
        }
    }
    out
}

fn detect_csv_delimiter_utf8(body: &[u8]) -> u8 {
    let sample_limit = body.len().min(8 * 1024);
    let sample = &body[..sample_limit];

    let candidates = *b",;\t";
    let mut best_delim = b',';
    let mut best_score: i64 = -1;

    for &cand in &candidates {
        let mut row_counts: Vec<usize> = Vec::with_capacity(16);
        let mut in_quotes = false;
        let mut cur_count = 0usize;
        let mut row_has_content = false;
        let mut i = 0usize;

        while i < sample.len() && row_counts.len() < 16 {
            let b = sample[i];
            if in_quotes {
                if b == b'"' {
                    if i + 1 < sample.len() && sample[i + 1] == b'"' {
                        i += 2;
                        continue;
                    }
                    in_quotes = false;
                }
                i += 1;
                continue;
            }

            match b {
                b'"' => {
                    in_quotes = true;
                    row_has_content = true;
                    i += 1;
                }
                c if c == cand => {
                    cur_count += 1;
                    row_has_content = true;
                    i += 1;
                }
                b'\r' | b'\n' => {
                    if row_has_content {
                        row_counts.push(cur_count);
                    }
                    cur_count = 0;
                    row_has_content = false;
                    if b == b'\r' && i + 1 < sample.len() && sample[i + 1] == b'\n' {
                        i += 2;
                    } else {
                        i += 1;
                    }
                }
                _ => {
                    if !b.is_ascii_whitespace() {
                        row_has_content = true;
                    }
                    i += 1;
                }
            }
        }
        if row_has_content && !in_quotes && row_counts.len() < 16 {
            row_counts.push(cur_count);
        }

        let Some(&first_non_zero) = row_counts.iter().find(|&&c| c > 0) else {
            continue;
        };

        let mut consistent_rows = 0i64;
        let mut total_seps = 0i64;
        for &c in &row_counts {
            total_seps += c as i64;
            if c == first_non_zero {
                consistent_rows += 1;
            }
        }
        // Favor consistent multi-column rows strongly, breaking ties by total separator frequency.
        let score = consistent_rows * 1_000 + total_seps;
        if score > best_score {
            best_score = score;
            best_delim = cand;
        }
    }

    best_delim
}

fn decode_csv_text(bytes: &[u8]) -> Result<Cow<'_, str>, IoError> {
    if let Some(rest) = bytes.strip_prefix(&UTF8_BOM) {
        return match std::str::from_utf8(rest) {
            Ok(s) => Ok(Cow::Borrowed(s)),
            Err(e) => Err(IoError::InvalidEncoding {
                byte_offset: 3 + e.valid_up_to(),
                detail: "invalid UTF-8 byte sequence after UTF-8 BOM".to_string(),
            }),
        };
    }

    if let Some(rest) = bytes.strip_prefix(&UTF16LE_BOM) {
        if rest.len() % 2 != 0 {
            return Err(IoError::InvalidEncoding {
                byte_offset: bytes.len() - 1,
                detail: "odd trailing byte in UTF-16LE CSV input".to_string(),
            });
        }
        let units: Vec<u16> = rest
            .as_chunks::<2>()
            .0
            .iter()
            .map(|&pair| u16::from_le_bytes(pair))
            .collect();
        let decoded = String::from_utf16(&units).map_err(|_| IoError::InvalidEncoding {
            byte_offset: 2,
            detail: "unpaired surrogate in UTF-16LE CSV input".to_string(),
        })?;
        return Ok(Cow::Owned(decoded));
    }

    if let Some(rest) = bytes.strip_prefix(&UTF16BE_BOM) {
        if rest.len() % 2 != 0 {
            return Err(IoError::InvalidEncoding {
                byte_offset: bytes.len() - 1,
                detail: "odd trailing byte in UTF-16BE CSV input".to_string(),
            });
        }
        let units: Vec<u16> = rest
            .as_chunks::<2>()
            .0
            .iter()
            .map(|&pair| u16::from_be_bytes(pair))
            .collect();
        let decoded = String::from_utf16(&units).map_err(|_| IoError::InvalidEncoding {
            byte_offset: 2,
            detail: "unpaired surrogate in UTF-16BE CSV input".to_string(),
        })?;
        return Ok(Cow::Owned(decoded));
    }

    match std::str::from_utf8(bytes) {
        Ok(s) => Ok(Cow::Borrowed(s)),
        Err(e) => Err(IoError::InvalidEncoding {
            byte_offset: e.valid_up_to(),
            detail: "CSV contains non-UTF-8 bytes (e.g. legacy Windows-1258/1252); please convert or select encoding".to_string(),
        }),
    }
}

/// Returns `true` when `s` starts with a leading `'0'` followed immediately by another ASCII digit
/// (e.g. `"0518431563"`, `"00123"`, `"+012"`, `"-007"`), whereas `"0"`, `"0.5"`, `"-0.25"`, `"0e3"`
/// return `false`.
#[inline]
pub(crate) fn has_significant_leading_zero(s: &str) -> bool {
    let b = s.as_bytes();
    let digits = match b.first() {
        Some(b'+' | b'-') => &b[1..],
        _ => b,
    };
    digits.len() >= 2 && digits[0] == b'0' && digits[1].is_ascii_digit()
}

#[derive(Clone, Debug)]
enum ParsedCsvField<'a> {
    Empty,
    Number(f64),
    Bool(bool),
    Error(CellError),
    Text(Cow<'a, str>),
}

#[inline]
fn classify_csv_field<'a>(
    field: Cow<'a, str>,
    was_quoted: bool,
    preserve_leading_zeros: bool,
    decimal_comma: bool,
) -> ParsedCsvField<'a> {
    if field.is_empty() {
        return if was_quoted {
            // An explicit `""` empty string in CSV is still empty/blank cell in spreadsheet terms,
            // unless needed; treating `""` as Empty matches Excel CSV open behavior.
            ParsedCsvField::Empty
        } else {
            ParsedCsvField::Empty
        };
    }

    let trimmed = field.trim();
    if !trimmed.is_empty() && preserve_leading_zeros && has_significant_leading_zero(trimmed) {
        return ParsedCsvField::Text(field);
    }

    // Quoted strings with leading zeros (or explicit quotes around leading-zero numbers) stay Text.
    if was_quoted && has_significant_leading_zero(&field) {
        return ParsedCsvField::Text(field);
    }

    if !was_quoted {
        if trimmed.eq_ignore_ascii_case("TRUE") {
            return ParsedCsvField::Bool(true);
        }
        if trimmed.eq_ignore_ascii_case("FALSE") {
            return ParsedCsvField::Bool(false);
        }
        if trimmed.starts_with('#') {
            if let Some(err) = CellError::parse(trimmed) {
                return ParsedCsvField::Error(err);
            }
        }
    } else if field.len() != trimmed.len() || trimmed.starts_with('+') {
        // Preserve explicitly quoted whitespace-padded fields (`" 123 "`) and `+`-prefixed
        // phone/ID strings (`"+84908123456"`) as exact Text.
        return ParsedCsvField::Text(field);
    }

    // Fast invariant ASCII float check: avoid calling float parser on general text, and NEVER
    // coerce identifiers/account numbers exceeding IEEE-754 / Excel's 15-significant-digit precision
    // (such as `"12345678901234567890"` or `1234567890123456`) into lossy `f64`!
    if !trimmed.is_empty()
        && !(was_quoted && preserve_leading_zeros && field.starts_with('0') && field.len() > 1)
        && !(decimal_comma && trimmed.contains('.'))
        && looks_like_ascii_float(trimmed.as_bytes())
        && !exceeds_f64_15_digit_precision(trimmed.as_bytes())
    {
        if let Ok(val) = trimmed.parse::<f64>() {
            if val.is_finite() {
                return ParsedCsvField::Number(if val == 0.0 { 0.0 } else { val });
            }
        }
    }

    if let Some(plain) = plain_number(trimmed.as_bytes(), decimal_comma) {
        if !exceeds_f64_15_digit_precision(plain.as_bytes()) {
            if let Ok(val) = plain.parse::<f64>() {
                return ParsedCsvField::Number(val);
            }
        }
    }

    ParsedCsvField::Text(field)
}

/// Rewrites a number that has group separators or a decimal comma (`1,234.5`, `1.234,5`, `12,5`)
/// as `1234.5`. Returns `None` for anything else, including digits grouped irregularly.
fn plain_number(field: &[u8], decimal_comma: bool) -> Option<String> {
    let (group, decimal) = if decimal_comma { (b'.', b',') } else { (b',', b'.') };
    let (sign, digits) = match field.split_first() {
        Some((b'-', rest)) => ("-", rest),
        Some((b'+', rest)) => ("", rest),
        _ => ("", field),
    };
    let (whole, fraction) = match digits.iter().position(|&c| c == decimal) {
        Some(at) => (&digits[..at], Some(&digits[at + 1..])),
        None => (digits, None),
    };
    let all_digits = |part: &[u8]| !part.is_empty() && part.iter().all(u8::is_ascii_digit);
    let groups: Vec<&[u8]> = whole.split(|&c| c == group).collect();
    let grouped = groups.len() == 1
        || (groups[0].len() <= 3 && groups[1..].iter().all(|part| part.len() == 3));
    if !grouped || !groups.iter().all(|part| all_digits(part)) || !fraction.is_none_or(all_digits) {
        return None;
    }
    let mut out = String::from(sign);
    out.extend(groups.concat().iter().map(|&c| c as char));
    if let Some(fraction) = fraction {
        out.push('.');
        out.extend(fraction.iter().map(|&c| c as char));
    }
    Some(out)
}

/// Whether numbers in the file use a decimal comma. Programs that write one separate the fields with
/// semicolons or tabs, and a single such number settles how the whole file writes `1.234`.
fn uses_decimal_comma(raw: &[u8], delimiter: u8) -> bool {
    if delimiter == b',' {
        return false;
    }
    let ends_field = |c: &u8| *c == delimiter || matches!(c, b'\n' | b'\r' | b'"');
    memchr::memchr_iter(b',', raw).any(|at| {
        // No number is longer than this; the bound keeps long prose cheap.
        let from = at.saturating_sub(40);
        let to = raw.len().min(at + 40);
        let start = raw[from..at].iter().rposition(ends_field).map_or(from, |i| from + i + 1);
        let end = raw[at..to].iter().position(ends_field).map_or(to, |i| at + i);
        let field = raw[start..end].trim_ascii();
        plain_number(field, true).is_some()
            && (delimiter == b';' || plain_number(field, false).is_none())
    })
}

/// Returns `true` when the decimal mantissa (before any `e`/`E` exponent) contains more than `15`
/// digits starting from the first non-zero digit `'1'..='9'`, preventing silent rounding/truncation
/// of 16+ digit bank accounts, card numbers, tax codes, and Snowflake IDs.
#[inline]
fn exceeds_f64_15_digit_precision(b: &[u8]) -> bool {
    let unsigned = match b.first() {
        Some(b'+' | b'-') => &b[1..],
        _ => b,
    };
    let mantissa_end = unsigned
        .iter()
        .position(|&c| matches!(c, b'e' | b'E'))
        .unwrap_or(unsigned.len());
    let mantissa = &unsigned[..mantissa_end];

    let mut seen_nonzero = false;
    let mut sig_digits = 0usize;
    for &c in mantissa {
        if c.is_ascii_digit() {
            if c != b'0' {
                seen_nonzero = true;
            }
            if seen_nonzero {
                sig_digits += 1;
                if sig_digits > 15 {
                    return true;
                }
            }
        }
    }
    false
}

#[inline]
fn looks_like_ascii_float(b: &[u8]) -> bool {
    let first = match b.first() {
        Some(b'+' | b'-') => match b.get(1) {
            Some(&c) => c,
            None => return false,
        },
        Some(&c) => c,
        None => return false,
    };
    if !first.is_ascii_digit() && first != b'.' {
        return false;
    }
    b.iter()
        .all(|&c| c.is_ascii_digit() || matches!(c, b'.' | b'-' | b'+' | b'e' | b'E'))
}

fn commit_parsed_row(
    wb: &mut Workbook,
    sheet_id: SheetId,
    fields: &[ParsedCsvField<'_>],
    dense_scratch: &mut Vec<f64>,
    opt_dense_scratch: &mut Vec<Option<f64>>,
) -> Result<(), IoError> {
    if fields.len() > EXCEL_MAX_COLS as usize {
        return Err(IoError::Model(format!(
            "CSV row column count {} exceeds Excel limit {}",
            fields.len(),
            EXCEL_MAX_COLS
        )));
    }

    // Trim trailing empty cells so trailing commas (`1,2,,,`) don't bloat axes needlessly.
    let mut active_len = fields.len();
    while active_len > 0 && matches!(fields[active_len - 1], ParsedCsvField::Empty) {
        active_len -= 1;
    }

    if active_len == 0 {
        let sheet = wb
            .sheet_mut(sheet_id)
            .ok_or_else(|| IoError::Model("active CSV sheet missing".to_string()))?;
        let idx = sheet.rows.len();
        sheet
            .insert_rows_at(idx, 1, 0)
            .map_err(|e| IoError::Model(e.to_string()))?;
        return Ok(());
    }

    let active = &fields[..active_len];
    let mut all_numbers_contiguous = true;
    let mut only_numbers_and_blanks = true;
    let mut has_any_number = false;

    for f in active {
        match f {
            ParsedCsvField::Number(_) => {
                has_any_number = true;
            }
            ParsedCsvField::Empty => {
                all_numbers_contiguous = false;
            }
            _ => {
                all_numbers_contiguous = false;
                only_numbers_and_blanks = false;
                break;
            }
        }
    }

    if all_numbers_contiguous && has_any_number {
        dense_scratch.clear();
        dense_scratch.reserve(active.len());
        for f in active {
            if let ParsedCsvField::Number(n) = *f {
                dense_scratch.push(n);
            }
        }
        let sheet = wb
            .sheet_mut(sheet_id)
            .ok_or_else(|| IoError::Model("active CSV sheet missing".to_string()))?;
        sheet
            .append_numeric_row(0, dense_scratch)
            .map_err(|e| IoError::Model(e.to_string()))?;
        return Ok(());
    }

    if only_numbers_and_blanks && has_any_number {
        let first_num_col = active
            .iter()
            .position(|f| matches!(f, ParsedCsvField::Number(_)))
            .unwrap_or(0);
        opt_dense_scratch.clear();
        opt_dense_scratch.reserve(active.len() - first_num_col);
        for f in &active[first_num_col..] {
            match *f {
                ParsedCsvField::Number(n) => opt_dense_scratch.push(Some(n)),
                _ => opt_dense_scratch.push(None),
            }
        }
        let sheet = wb
            .sheet_mut(sheet_id)
            .ok_or_else(|| IoError::Model("active CSV sheet missing".to_string()))?;
        let idx = sheet.rows.len();
        let rid = sheet
            .insert_rows_at(idx, 1, 0)
            .map_err(|e| IoError::Model(e.to_string()))?[0];
        sheet
            .try_bulk_load_row_optional_numbers(rid, first_num_col as u32, opt_dense_scratch)
            .map_err(|e| IoError::Model(e.to_string()))?;
        return Ok(());
    }

    // General mixed-type row: intern strings first, then write row cells.
    let mut resolved: Vec<(u32, CellValue)> = Vec::with_capacity(active.len());
    for (col_idx, f) in active.iter().enumerate() {
        let cv = match f {
            ParsedCsvField::Empty => continue,
            ParsedCsvField::Number(n) => CellValue::from_f64(*n),
            ParsedCsvField::Bool(b) => CellValue::Bool(*b),
            ParsedCsvField::Error(e) => CellValue::Error(*e),
            ParsedCsvField::Text(s) => {
                let sid = wb
                    .strings
                    .try_intern(s)
                    .map_err(|e| IoError::Model(e.to_string()))?;
                CellValue::Text(sid)
            }
        };
        resolved.push((col_idx as u32, cv));
    }

    let sheet = wb
        .sheet_mut(sheet_id)
        .ok_or_else(|| IoError::Model("active CSV sheet missing".to_string()))?;
    let row_idx = sheet.rows.len();
    let rid = sheet
        .insert_rows_at(row_idx, 1, 0)
        .map_err(|e| IoError::Model(e.to_string()))?[0];
    sheet
        .cols
        .try_ensure_len(active_len as u32)
        .map_err(|e| IoError::Model(e.to_string()))?;
    for (col_idx, cv) in resolved {
        if let Some(cid) = sheet.cols.id_at(col_idx) {
            sheet.set_value(rid, cid, cv);
        }
    }
    Ok(())
}

/// High-speed streaming RFC 4180 CSV/TSV reader using `memchr` SIMD scanning and `DenseNumericRow`.
pub fn read_csv_streaming(bytes: &[u8], opts: &LoadOptions) -> Result<Workbook, IoError> {
    let text_cow = decode_csv_text(bytes)?;
    let text: &str = text_cow.as_ref();
    let raw = text.as_bytes();

    let mut wb = Workbook::empty();
    let sheet_id = wb
        .add_sheet("Sheet1")
        .map_err(|e| IoError::Model(e.to_string()))?;

    if raw.is_empty() {
        return Ok(wb);
    }

    let delimiter = opts
        .csv_delimiter_override
        .unwrap_or_else(|| detect_csv_delimiter_utf8(raw));
    let decimal_comma = uses_decimal_comma(raw, delimiter);

    let mut pos = 0usize;
    let mut fields: Vec<ParsedCsvField<'_>> = Vec::with_capacity(32);
    let mut dense_scratch: Vec<f64> = Vec::with_capacity(32);
    let mut opt_dense_scratch: Vec<Option<f64>> = Vec::with_capacity(32);

    while pos < raw.len() {
        let cur_rows = wb.sheet(sheet_id).map_or(0, |s| s.rows.len());
        if cur_rows >= EXCEL_MAX_ROWS {
            return Err(IoError::Model(format!(
                "CSV row count exceeds Excel limit of {EXCEL_MAX_ROWS} rows"
            )));
        }

        // SIMD Fast-path: scan to next `\n` or `\r` and check if the line contains `"`.
        let nl_rel = memchr2(b'\n', b'\r', &raw[pos..]);
        let line_end = nl_rel.map_or(raw.len(), |off| pos + off);
        let line_slice = &raw[pos..line_end];

        if memchr(b'"', line_slice).is_none() {
            // 100% quote-free line -> zero-allocation SIMD split by `delimiter`!
            fields.clear();
            let mut f_start = pos;
            while f_start <= line_end {
                let next_sep = memchr(delimiter, &raw[f_start..line_end]);
                let f_end = next_sep.map_or(line_end, |off| f_start + off);
                let field_str = &text[f_start..f_end];
                fields.push(classify_csv_field(
                    Cow::Borrowed(field_str),
                    false,
                    opts.preserve_leading_zeros_in_csv,
                    decimal_comma,
                ));
                if next_sep.is_some() {
                    f_start = f_end + 1;
                } else {
                    break;
                }
            }

            commit_parsed_row(
                &mut wb,
                sheet_id,
                &fields,
                &mut dense_scratch,
                &mut opt_dense_scratch,
            )?;

            pos = if line_end < raw.len() {
                if raw[line_end] == b'\r' && line_end + 1 < raw.len() && raw[line_end + 1] == b'\n'
                {
                    line_end + 2
                } else {
                    line_end + 1
                }
            } else {
                raw.len()
            };
            continue;
        }

        // Full RFC 4180 record parser supporting `"..."`, escaped `""`, and multiline cells.
        fields.clear();
        loop {
            if pos < raw.len() && raw[pos] == b'"' {
                // Quoted field
                pos += 1;
                let quote_content_start = pos;
                let mut unescaped: Option<String> = None;
                let mut seg_start = pos;

                loop {
                    match memchr(b'"', &raw[pos..]) {
                        Some(q_rel) => {
                            let q_pos = pos + q_rel;
                            if q_pos + 1 < raw.len() && raw[q_pos + 1] == b'"' {
                                // Escaped `""` -> single `"`
                                let buf = unescaped.get_or_insert_with(|| {
                                    String::with_capacity((q_pos - quote_content_start) + 16)
                                });
                                buf.push_str(&text[seg_start..q_pos]);
                                buf.push('"');
                                pos = q_pos + 2;
                                seg_start = pos;
                            } else {
                                // Closing `"`
                                let field_cow = if let Some(mut buf) = unescaped {
                                    buf.push_str(&text[seg_start..q_pos]);
                                    Cow::Owned(buf)
                                } else {
                                    Cow::Borrowed(&text[quote_content_start..q_pos])
                                };
                                pos = q_pos + 1;

                                // Consume any trailing characters before delimiter/newline leniently
                                // (in case of imperfect real-world CSV like `"abc" ,def`).
                                let mut tail: Option<String> = None;
                                while pos < raw.len()
                                    && raw[pos] != delimiter
                                    && raw[pos] != b'\r'
                                    && raw[pos] != b'\n'
                                {
                                    if !raw[pos].is_ascii_whitespace() {
                                        let Some(ch) = text[pos..].chars().next() else {
                                            break;
                                        };
                                        let t = tail
                                            .get_or_insert_with(|| field_cow.clone().into_owned());
                                        t.push(ch);
                                        pos += ch.len_utf8();
                                    } else {
                                        pos += 1;
                                    }
                                }
                                let final_cow = tail.map_or(field_cow, Cow::Owned);
                                fields.push(classify_csv_field(
                                    final_cow,
                                    true,
                                    opts.preserve_leading_zeros_in_csv,
                                    decimal_comma,
                                ));
                                break;
                            }
                        }
                        None => {
                            // Unclosed quote at EOF: salvage remaining content without panicking.
                            let field_cow = if let Some(mut buf) = unescaped {
                                buf.push_str(&text[seg_start..]);
                                Cow::Owned(buf)
                            } else {
                                Cow::Borrowed(&text[quote_content_start..])
                            };
                            pos = raw.len();
                            fields.push(classify_csv_field(
                                field_cow,
                                true,
                                opts.preserve_leading_zeros_in_csv,
                                decimal_comma,
                            ));
                            break;
                        }
                    }
                }
            } else {
                // Unquoted field inside a record that contains quotes on another column.
                let next_stop = memchr3(delimiter, b'\n', b'\r', &raw[pos..]);
                let f_end = next_stop.map_or(raw.len(), |off| pos + off);
                let field_str = &text[pos..f_end];
                fields.push(classify_csv_field(
                    Cow::Borrowed(field_str),
                    false,
                    opts.preserve_leading_zeros_in_csv,
                    decimal_comma,
                ));
                pos = f_end;
            }

            if pos >= raw.len() {
                break;
            }
            if raw[pos] == delimiter {
                pos += 1;
                if pos == raw.len() {
                    // Trailing delimiter at very end of file with no newline -> empty last column.
                    fields.push(ParsedCsvField::Empty);
                    break;
                }
                continue;
            }
            if raw[pos] == b'\r' {
                pos += 1;
                if pos < raw.len() && raw[pos] == b'\n' {
                    pos += 1;
                }
                break;
            }
            if raw[pos] == b'\n' {
                pos += 1;
                break;
            }
        }

        commit_parsed_row(
            &mut wb,
            sheet_id,
            &fields,
            &mut dense_scratch,
            &mut opt_dense_scratch,
        )?;
    }

    Ok(wb)
}

/// Serializes `sheet` of `wb` into an RFC 4180 CSV/TSV byte buffer (`\r\n` line endings),
/// optionally prepending a UTF-8 BOM (`EF BB BF`) so Excel on Windows opens Vietnamese text
/// with zero mojibake.
pub fn write_csv_bytes(
    wb: &Workbook,
    sheet_id: SheetId,
    delimiter: u8,
    utf8_bom: bool,
) -> Vec<u8> {
    let mut out = Vec::new();
    if utf8_bom {
        out.extend_from_slice(&UTF8_BOM);
    }

    let Some(sheet) = wb.sheet(sheet_id) else {
        return out;
    };
    let Some(bounds) = sheet.used_visual_bounds() else {
        return out;
    };

    let max_row = bounds.bottom_row;
    let max_col = bounds.right_col;
    out.reserve(((max_row + 1) as usize).saturating_mul(((max_col + 1) as usize) * 8));

    for v_row in 0..=max_row {
        for v_col in 0..=max_col {
            if v_col > 0 {
                out.push(delimiter);
            }
            write_csv_cell(wb, sheet, v_row, v_col, delimiter, &mut out);
        }
        out.extend_from_slice(b"\r\n");
    }

    out
}

fn write_csv_cell(
    wb: &Workbook,
    sheet: &SheetStore,
    v_row: u32,
    v_col: u32,
    delimiter: u8,
    out: &mut Vec<u8>,
) {
    match sheet.get_value_at(v_row, v_col) {
        CellValue::Empty => {}
        CellValue::Number(n) => {
            if !n.is_finite() {
                out.extend_from_slice(CellError::Num.as_str().as_bytes());
            } else {
                let clean = round_15_significant(n);
                let val_str = if clean == 0.0 {
                    "0".to_string()
                } else {
                    clean.to_string()
                };
                write_escaped_csv_str(&val_str, delimiter, out);
            }
        }
        CellValue::Bool(b) => {
            out.extend_from_slice(if b { b"TRUE" } else { b"FALSE" });
        }
        CellValue::Error(err) => {
            out.extend_from_slice(err.as_str().as_bytes());
        }
        CellValue::Text(sid) => {
            let s = wb.strings.get(sid);
            write_escaped_csv_str(s, delimiter, out);
        }
    }
}

fn write_escaped_csv_str(s: &str, delimiter: u8, out: &mut Vec<u8>) {
    let raw = s.as_bytes();
    let needs_quotes = raw
        .iter()
        .any(|&b| b == delimiter || b == b'"' || b == b'\n' || b == b'\r');

    if !needs_quotes {
        out.extend_from_slice(raw);
        return;
    }

    out.push(b'"');
    let mut pos = 0usize;
    while let Some(q_rel) = memchr(b'"', &raw[pos..]) {
        let q_pos = pos + q_rel;
        out.extend_from_slice(&raw[pos..=q_pos]);
        out.push(b'"'); // double `"` -> `""`
        pos = q_pos + 1;
    }
    out.extend_from_slice(&raw[pos..]);
    out.push(b'"');
}
