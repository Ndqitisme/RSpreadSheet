//! Shared formula coordinate translator (`<f t="shared" si="...">`).
//!
//! Safely shifts relative A1 cell, `TRIMRANGE` (`A1.:.B10`, `A1:.B10`, `A1.:B10`), whole-column
//! (`A:C`, `A.:.C`), and whole-row (`1:5`, `1.:.5`) references from `master_pos` to `target_pos`
//! while leaving:
//! - String literals (`"A1"`)
//! - Quoted sheet names (`'Sheet A1'!B2` -> only `B2` shifts!)
//! - Unquoted sheet names (`Sheet1!B2`, `Bảng1:Bảng3!B2`)
//! - Function names (`LOG10(...)`, `SUM(...)`)
//! - Structured table references (`Table1[Col1]`, `Q1[Amount]`, `FY26[Revenue]`)
//! - Absolute coordinates (`$A$1`, `$A1`, `A$1`)
//!
//! Leaves all of the above completely intact, and converts out-of-bounds shifted coordinates into `#REF!`.

use rspreadsheet_model::{
    EXCEL_MAX_COLS, EXCEL_MAX_ROWS, col_index_to_letters, col_letters_to_index, format_a1,
    parse_a1_cell,
};

use crate::xlsx::prefix::skip_structured_ref_brackets;

#[inline]
fn match_range_colon_op(s: &str) -> Option<&'static str> {
    if s.starts_with(".:.") {
        Some(".:.")
    } else if s.starts_with(".:") {
        Some(".:")
    } else if s.starts_with(":.") {
        Some(":.")
    } else if s.starts_with(':') {
        Some(":")
    } else {
        None
    }
}

/// Translates a shared formula template from `master_pos = (row_0based, col_0based)` to
/// `target_pos = (row_0based, col_0based)`.
pub fn translate_shared_formula(
    master_formula: &str,
    master_pos: (u32, u32),
    target_pos: (u32, u32),
) -> String {
    if master_pos == target_pos || master_formula.is_empty() {
        return master_formula.to_string();
    }

    let dr = (target_pos.0 as i64) - (master_pos.0 as i64);
    let dc = (target_pos.1 as i64) - (master_pos.1 as i64);

    let bytes = master_formula.as_bytes();
    let mut out = String::with_capacity(master_formula.len() + 8);
    let mut i = 0usize;
    let mut prev_char: Option<char> = None;

    while i < bytes.len() {
        let Some(ch) = master_formula[i..].chars().next() else {
            break;
        };

        // 1. String literal `"..."`
        if ch == '"' {
            let start = i;
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'"' {
                    i += 1;
                    if i < bytes.len() && bytes[i] == b'"' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += master_formula[i..].chars().next().map_or(1, char::len_utf8);
            }
            out.push_str(&master_formula[start..i]);
            prev_char = Some('"');
            continue;
        }

        // 2. Quoted sheet prefix `'Kho hàng'!`
        if ch == '\'' {
            let start = i;
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'\'' {
                    i += 1;
                    if i < bytes.len() && bytes[i] == b'\'' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += master_formula[i..].chars().next().map_or(1, char::len_utf8);
            }
            out.push_str(&master_formula[start..i]);
            if i < bytes.len() && bytes[i] == b'!' {
                out.push('!');
                i += 1;
                prev_char = Some('!');
            } else {
                prev_char = Some('\'');
            }
            continue;
        }

        // 3. Structured reference `[...]`
        if ch == '[' {
            let end = skip_structured_ref_brackets(master_formula, i);
            out.push_str(&master_formula[i..end]);
            i = end;
            prev_char = Some(']');
            continue;
        }

        // 4. Error literals `#REF!`, `#N/A`, `#DIV/0!`, `#SPILL!`
        if ch == '#' && i + 1 < bytes.len() && bytes[i + 1].is_ascii_alphabetic() {
            let start = i;
            i += 1;
            while i < bytes.len()
                && (bytes[i].is_ascii_alphanumeric() || matches!(bytes[i], b'/' | b'!' | b'?'))
            {
                let b = bytes[i];
                i += 1;
                if matches!(b, b'!' | b'?') {
                    break;
                }
            }
            out.push_str(&master_formula[start..i]);
            prev_char = master_formula[start..i].chars().last();
            continue;
        }

        // 4.5. `TRIMRANGE` colon operators (`.:.`, `.:`, `:.`, `:`) -> emit as range operator so
        // trailing `.` in `.:.` or `:.` never blocks shifting of the RHS coordinate `B10`!
        if let Some(op) = match_range_colon_op(&master_formula[i..]) {
            out.push_str(op);
            i += op.len();
            prev_char = Some(':');
            continue;
        }

        // 5. Check for whole-row range `$1:$5`, `1:5`, `1.:.5` (must not be preceded by identifier char or `.`).
        let prev_is_token_char = prev_char.is_some_and(|p| {
            p.is_alphanumeric() || matches!(p, '_' | '.' | '$' | '\\')
        });
        if !prev_is_token_char {
            if let Some((consumed, shifted_rows)) =
                try_shift_whole_row_range(&master_formula[i..], dr)
            {
                prev_char = shifted_rows.chars().last();
                out.push_str(&shifted_rows);
                i += consumed;
                continue;
            }
        }

        // 6. Identifier / A1 reference / whole-column range (`$A$1`, `B2`, `Sheet1!A1`, `GiáA1`, `$A:$C`, `Q1[Amount]`, `SUM(`).
        // Scanning full Unicode identifiers guarantees Vietnamese names like `GiáA1` or `Bảng1:Bảng3!A1`
        // are never split mid-identifier, while stopping before `.:` / `.:.` `TRIMRANGE` operators!
        if !prev_is_token_char && (ch == '$' || ch.is_alphabetic() || ch == '_' || ch == '\\') {
            let start = i;
            i += ch.len_utf8();
            while i < bytes.len() {
                let Some(c2) = master_formula[i..].chars().next() else {
                    break;
                };
                if c2 == '.' && bytes.get(i + 1) == Some(&b':') {
                    break;
                }
                if c2.is_alphanumeric() || matches!(c2, '$' | '_' | '.' | '\\') {
                    i += c2.len_utf8();
                } else {
                    break;
                }
            }
            let token = &master_formula[start..i];
            let next_byte = bytes.get(i).copied();

            // Sheet prefix (`Sheet1!`, `BảngGiá!`), function call (`LOG10(`), or structured table
            // name (`Q1[Amount]`, `FY26[Revenue]`) -> never shift!
            if matches!(next_byte, Some(b'!' | b'(' | b'[')) {
                out.push_str(token);
                prev_char = token.chars().last();
                continue;
            }

            if let Some(op) = match_range_colon_op(&master_formula[i..]) {
                let after_op_idx = i + op.len();
                if let Some((after_second, second_tok)) =
                    scan_simple_ref_token(&master_formula[after_op_idx..])
                {
                    let trailing = master_formula
                        .as_bytes()
                        .get(after_op_idx + after_second)
                        .copied();
                    if op == ":" && trailing == Some(b'!') {
                        // 3D sheet reference `Sheet1:Sheet3!` -> emit both sheet names verbatim!
                        out.push_str(token);
                        out.push(':');
                        out.push_str(second_tok);
                        out.push('!');
                        i = after_op_idx + after_second + 1;
                        prev_char = Some('!');
                        continue;
                    }

                    // Check whole-column range `A:C`, `$A:$C`, `A.:.C`.
                    if let Some((col1, abs1)) = parse_col_only_token(token) {
                        if !matches!(trailing, Some(b'(' | b'!' | b'[')) {
                            if let Some((col2, abs2)) = parse_col_only_token(second_tok) {
                                match (shift_col(col1, abs1, dc), shift_col(col2, abs2, dc)) {
                                    (Some(nc1), Some(nc2)) => {
                                        if abs1 {
                                            out.push('$');
                                        }
                                        out.push_str(&col_index_to_letters(nc1));
                                        out.push_str(op);
                                        if abs2 {
                                            out.push('$');
                                        }
                                        let c2_str = col_index_to_letters(nc2);
                                        prev_char = c2_str.chars().last();
                                        out.push_str(&c2_str);
                                    }
                                    _ => {
                                        out.push_str("#REF!");
                                        prev_char = Some('!');
                                    }
                                }
                                i = after_op_idx + after_second;
                                continue;
                            }
                        }
                    }
                }
            }

            // Standard A1 cell reference (`A1`, `$B2`, `C$3`, `$D$4`).
            if let Some((row, col, abs_row, abs_col)) = parse_a1_cell(token) {
                match (shift_row(row, abs_row, dr), shift_col(col, abs_col, dc)) {
                    (Some(nr), Some(nc)) => {
                        let a1 = format_a1(nr, nc, abs_row, abs_col);
                        prev_char = a1.chars().last();
                        out.push_str(&a1);
                    }
                    _ => {
                        out.push_str("#REF!");
                        prev_char = Some('!');
                    }
                }
                continue;
            }

            out.push_str(token);
            prev_char = token.chars().last();
            continue;
        }

        out.push(ch);
        prev_char = Some(ch);
        i += ch.len_utf8();
    }

    out
}

fn scan_simple_ref_token(s: &str) -> Option<(usize, &str)> {
    let bytes = s.as_bytes();
    let mut j = 0usize;
    while j < s.len() {
        let Some(c) = s[j..].chars().next() else {
            break;
        };
        if c == '.' && bytes.get(j + 1) == Some(&b':') {
            break;
        }
        if c.is_alphanumeric() || matches!(c, '$' | '_' | '.' | '\\') {
            j += c.len_utf8();
        } else {
            break;
        }
    }
    if j == 0 {
        None
    } else {
        Some((j, &s[..j]))
    }
}

fn parse_col_only_token(token: &str) -> Option<(u32, bool)> {
    let (abs_col, letters) = match token.strip_prefix('$') {
        Some(rest) => (true, rest),
        None => (false, token),
    };
    if letters.is_empty() || !letters.bytes().all(|b| b.is_ascii_alphabetic()) {
        return None;
    }
    let col = col_letters_to_index(letters)?;
    if col >= EXCEL_MAX_COLS {
        return None;
    }
    Some((col, abs_col))
}

fn try_shift_whole_row_range(s: &str, dr: i64) -> Option<(usize, String)> {
    let bytes = s.as_bytes();
    let mut idx = 0usize;
    let abs1 = if bytes.get(idx) == Some(&b'$') {
        idx += 1;
        true
    } else {
        false
    };
    let r1_start = idx;
    if bytes
        .get(r1_start)
        .is_none_or(|b| !b.is_ascii_digit() || *b == b'0')
    {
        return None;
    }
    while idx < bytes.len() && bytes[idx].is_ascii_digit() {
        idx += 1;
    }
    let op = match_range_colon_op(&s[idx..])?;
    let r1_1based: u32 = s[r1_start..idx].parse().ok()?;
    idx += op.len();

    let abs2 = if bytes.get(idx) == Some(&b'$') {
        idx += 1;
        true
    } else {
        false
    };
    let r2_start = idx;
    if bytes
        .get(r2_start)
        .is_none_or(|b| !b.is_ascii_digit() || *b == b'0')
    {
        return None;
    }
    while idx < bytes.len() && bytes[idx].is_ascii_digit() {
        idx += 1;
    }
    // Must not be followed by identifier/dot/bang/bracket characters (`1:2.5` or `1:2A`).
    if bytes
        .get(idx)
        .is_some_and(|b| b.is_ascii_alphanumeric() || matches!(*b, b'.' | b'_' | b'$' | b'!' | b'['))
    {
        return None;
    }
    let r2_1based: u32 = s[r2_start..idx].parse().ok()?;
    let row1 = r1_1based.checked_sub(1)?;
    let row2 = r2_1based.checked_sub(1)?;
    if row1 >= EXCEL_MAX_ROWS || row2 >= EXCEL_MAX_ROWS {
        return None;
    }

    let rendered = match (shift_row(row1, abs1, dr), shift_row(row2, abs2, dr)) {
        (Some(nr1), Some(nr2)) => {
            let p1 = if abs1 { "$" } else { "" };
            let p2 = if abs2 { "$" } else { "" };
            format!("{p1}{}{op}{p2}{}", nr1 + 1, nr2 + 1)
        }
        _ => "#REF!".to_string(),
    };
    Some((idx, rendered))
}

#[inline]
fn shift_row(row: u32, abs: bool, dr: i64) -> Option<u32> {
    if abs {
        return Some(row);
    }
    let shifted = (row as i64).checked_add(dr)?;
    if shifted < 0 || shifted >= EXCEL_MAX_ROWS as i64 {
        None
    } else {
        Some(shifted as u32)
    }
}

#[inline]
fn shift_col(col: u32, abs: bool, dc: i64) -> Option<u32> {
    if abs {
        return Some(col);
    }
    let shifted = (col as i64).checked_add(dc)?;
    if shifted < 0 || shifted >= EXCEL_MAX_COLS as i64 {
        None
    } else {
        Some(shifted as u32)
    }
}
