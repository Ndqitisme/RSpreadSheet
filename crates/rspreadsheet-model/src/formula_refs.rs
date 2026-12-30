//! Finds the A1 references inside a formula text.
//!
//! String literals (`"A1"`), sheet names (`'Sheet A1'!B2`, `Bảng1:Bảng3!B2`), function names
//! (`LOG10(...)`), structured references (`Q1[Amount]`) and error literals are never taken for
//! references. `TRIMRANGE` operators (`A1.:.B10`, `A.:.C`) are recognized.

use crate::ids::{
    col_index_to_letters, col_letters_to_index, format_a1, parse_a1_cell, EXCEL_MAX_COLS,
    EXCEL_MAX_ROWS,
};

/// Zero-based row or column index, and whether `$` pins it.
pub type AxisRef = (u32, bool);

/// One stretch of a formula text.
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum FormulaPiece<'a> {
    Text(&'a str),
    /// Sheet name with its quotes and the `!`, right before the reference it belongs to.
    Sheet(&'a str),
    Cell {
        row: AxisRef,
        col: AxisRef,
    },
    Rows {
        from: AxisRef,
        op: &'a str,
        to: AxisRef,
    },
    Cols {
        from: AxisRef,
        op: &'a str,
        to: AxisRef,
    },
}

impl std::fmt::Display for FormulaPiece<'_> {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let pin = |abs: bool| if abs { "$" } else { "" };
        match *self {
            Self::Text(text) | Self::Sheet(text) => f.write_str(text),
            Self::Cell { row, col } => f.write_str(&format_a1(row.0, col.0, row.1, col.1)),
            Self::Rows { from, op, to } => {
                write!(
                    f,
                    "{}{}{op}{}{}",
                    pin(from.1),
                    from.0 + 1,
                    pin(to.1),
                    to.0 + 1
                )
            }
            Self::Cols { from, op, to } => write!(
                f,
                "{}{}{op}{}{}",
                pin(from.1),
                col_index_to_letters(from.0),
                pin(to.1),
                col_index_to_letters(to.0)
            ),
        }
    }
}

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

/// Splits `formula` into its references and the text between them. Writing the pieces one after the
/// other gives the formula back.
pub fn split_formula_refs(formula: &str) -> Vec<FormulaPiece<'_>> {
    let bytes = formula.as_bytes();
    let mut out = Vec::new();
    // Start of the text not written to `out` yet.
    let mut text_start = 0usize;
    let mut i = 0usize;
    let mut prev_char: Option<char> = None;
    let mut push = |text_start: &mut usize, start: usize, end: usize, piece| {
        if start > *text_start {
            out.push(FormulaPiece::Text(&formula[*text_start..start]));
        }
        out.push(piece);
        *text_start = end;
    };

    while let Some(ch) = formula[i..].chars().next() {
        let start = i;
        match ch {
            '"' | '\'' => {
                i = skip_quoted(formula, i, ch as u8);
                prev_char = Some(ch);
                if ch == '\'' && bytes.get(i) == Some(&b'!') {
                    i += 1;
                    prev_char = Some('!');
                    push(
                        &mut text_start,
                        start,
                        i,
                        FormulaPiece::Sheet(&formula[start..i]),
                    );
                }
                continue;
            }
            '[' => {
                let prev_is_token = prev_char.is_some_and(|p| {
                    p.is_alphanumeric() || matches!(p, '_' | '.' | '$' | '\\')
                });
                let end_bracket = skip_structured_ref_brackets(formula, i);
                if !prev_is_token {
                    if bytes.get(end_bracket) == Some(&b'!') {
                        i = end_bracket + 1;
                        prev_char = Some('!');
                        push(
                            &mut text_start,
                            start,
                            i,
                            FormulaPiece::Sheet(&formula[start..i]),
                        );
                        continue;
                    }
                    if let Some((tok_len, _)) = scan_simple_ref_token(&formula[end_bracket..]) {
                        let after_tok = end_bracket + tok_len;
                        if bytes.get(after_tok) == Some(&b'!') {
                            i = after_tok + 1;
                            prev_char = Some('!');
                            push(
                                &mut text_start,
                                start,
                                i,
                                FormulaPiece::Sheet(&formula[start..i]),
                            );
                            continue;
                        }
                        if bytes.get(after_tok) == Some(&b':') {
                            let second_start = after_tok + 1;
                            if let Some((second_len, _)) =
                                scan_simple_ref_token(&formula[second_start..])
                            {
                                let end_3d = second_start + second_len;
                                if bytes.get(end_3d) == Some(&b'!') {
                                    i = end_3d + 1;
                                    prev_char = Some('!');
                                    push(
                                        &mut text_start,
                                        start,
                                        i,
                                        FormulaPiece::Sheet(&formula[start..i]),
                                    );
                                    continue;
                                }
                            }
                        }
                    }
                }
                i = end_bracket;
                prev_char = Some(']');
                continue;
            }
            // Error literals `#REF!`, `#N/A`, `#DIV/0!`, `#SPILL!`
            '#' if bytes.get(i + 1).is_some_and(u8::is_ascii_alphabetic) => {
                i += 1;
                while i < bytes.len()
                    && (bytes[i].is_ascii_alphanumeric() || matches!(bytes[i], b'/' | b'!' | b'?'))
                {
                    i += 1;
                    if matches!(bytes[i - 1], b'!' | b'?') {
                        break;
                    }
                }
                prev_char = Some(bytes[i - 1] as char);
                continue;
            }
            _ => {}
        }

        // Skipping the whole operator keeps its trailing `.` from hiding the reference after it.
        if let Some(op) = match_range_colon_op(&formula[i..]) {
            i += op.len();
            prev_char = Some(':');
            continue;
        }

        let prev_is_token_char =
            prev_char.is_some_and(|p| p.is_alphanumeric() || matches!(p, '_' | '.' | '$' | '\\'));
        if !prev_is_token_char {
            if let Some((consumed, piece)) = whole_row_range(&formula[i..]) {
                i += consumed;
                prev_char = Some('0');
                push(&mut text_start, start, i, piece);
                continue;
            }
        }

        // Scanning full Unicode identifiers keeps names like `GiáA1` or `Bảng1:Bảng3!A1` whole.
        if prev_is_token_char || !(ch == '$' || ch.is_alphabetic() || ch == '_' || ch == '\\') {
            i += ch.len_utf8();
            prev_char = Some(ch);
            continue;
        }
        let Some((token_len, token)) = scan_simple_ref_token(&formula[i..]) else {
            i += ch.len_utf8();
            prev_char = Some(ch);
            continue;
        };
        i += token_len;
        prev_char = token.chars().last();
        match bytes.get(i) {
            Some(b'!') => {
                i += 1;
                prev_char = Some('!');
                push(
                    &mut text_start,
                    start,
                    i,
                    FormulaPiece::Sheet(&formula[start..i]),
                );
                continue;
            }
            // Function call or table name.
            Some(b'(' | b'[') => continue,
            _ => {}
        }

        if let Some(op) = match_range_colon_op(&formula[i..]) {
            let second_start = i + op.len();
            if let Some((second_len, second)) = scan_simple_ref_token(&formula[second_start..]) {
                let end = second_start + second_len;
                let trailing = bytes.get(end);
                if op == ":" && trailing == Some(&b'!') {
                    // 3D sheet reference `Sheet1:Sheet3!`
                    i = end + 1;
                    prev_char = Some('!');
                    push(
                        &mut text_start,
                        start,
                        i,
                        FormulaPiece::Sheet(&formula[start..i]),
                    );
                    continue;
                }
                if !matches!(trailing, Some(b'(' | b'!' | b'[')) {
                    if let (Some(from), Some(to)) =
                        (parse_col_only_token(token), parse_col_only_token(second))
                    {
                        i = end;
                        prev_char = second.chars().last();
                        push(
                            &mut text_start,
                            start,
                            i,
                            FormulaPiece::Cols { from, op, to },
                        );
                        continue;
                    }
                }
            }
        }

        if let Some((row, col, abs_row, abs_col)) = parse_a1_cell(token) {
            let piece = FormulaPiece::Cell {
                row: (row, abs_row),
                col: (col, abs_col),
            };
            push(&mut text_start, start, i, piece);
        }
    }
    if text_start < formula.len() {
        out.push(FormulaPiece::Text(&formula[text_start..]));
    }
    out
}

/// End of the quoted text starting at `open`, where a doubled quote stands for itself.
fn skip_quoted(formula: &str, open: usize, quote: u8) -> usize {
    let bytes = formula.as_bytes();
    let mut i = open + 1;
    while i < bytes.len() {
        if bytes[i] == quote {
            i += 1;
            if bytes.get(i) != Some(&quote) {
                break;
            }
        }
        i += formula[i..].chars().next().map_or(1, char::len_utf8);
    }
    i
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

fn whole_row_range(s: &str) -> Option<(usize, FormulaPiece<'_>)> {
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
        .map_or(true, |b| !b.is_ascii_digit() || *b == b'0')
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
        .map_or(true, |b| !b.is_ascii_digit() || *b == b'0')
    {
        return None;
    }
    while idx < bytes.len() && bytes[idx].is_ascii_digit() {
        idx += 1;
    }
    // Must not be followed by identifier/dot/bang/bracket characters (`1:2.5` or `1:2A`).
    if bytes.get(idx).is_some_and(|b| {
        b.is_ascii_alphanumeric() || matches!(*b, b'.' | b'_' | b'$' | b'!' | b'[')
    }) {
        return None;
    }
    let r2_1based: u32 = s[r2_start..idx].parse().ok()?;
    let row1 = r1_1based.checked_sub(1)?;
    let row2 = r2_1based.checked_sub(1)?;
    if row1 >= EXCEL_MAX_ROWS || row2 >= EXCEL_MAX_ROWS {
        return None;
    }

    Some((
        idx,
        FormulaPiece::Rows {
            from: (row1, abs1),
            op,
            to: (row2, abs2),
        },
    ))
}

/// Advances past a structured reference `[...]` starting at `open_idx` (`bytes[open_idx] == b'['`),
/// respecting nested brackets `[[#Data],[Col]]` and Excel single-quote escapes (`']`, `'[`, `')`, `''`).
pub fn skip_structured_ref_brackets(src: &str, open_idx: usize) -> usize {
    let bytes = src.as_bytes();
    let mut i = open_idx + 1;
    let mut depth = 1usize;
    while i < bytes.len() && depth > 0 {
        if bytes[i] == b'\'' && i + 1 < bytes.len() {
            i += 1;
            i += src[i..].chars().next().map_or(1, char::len_utf8);
            continue;
        }
        match bytes[i] {
            b'[' => {
                depth += 1;
                i += 1;
            }
            b']' => {
                depth -= 1;
                i += 1;
            }
            _ => {
                i += src[i..].chars().next().map_or(1, char::len_utf8);
            }
        }
    }
    i
}

/// Returns `true` when a [`FormulaPiece::Sheet`] slice (e.g. `"[1]Sheet1!"`, `"'[1]My Sheet'!"`,
/// `"[1]!"`, or `"'C:\\Data\\[Book.xlsx]Sheet1'!"`) refers to an external workbook rather than a
/// local worksheet.
#[must_use]
pub fn is_external_sheet_piece(sheet_piece: &str) -> bool {
    let body = sheet_piece.strip_suffix('!').unwrap_or(sheet_piece);
    match crate::unquote_sheet_name(body) {
        Some(unquoted) => unquoted.starts_with('[') || unquoted.contains('['),
        None => body.starts_with('[') || body.contains('['),
    }
}

/// `formula` with every reference pinned by `$`. A chart has no cell of its own to count from, so
/// `Sheet1!A1` in one means `Sheet1!$A$1`.
#[must_use]
pub fn pin_formula_refs(formula: &str) -> String {
    split_formula_refs(formula)
        .into_iter()
        .map(|mut piece| {
            match &mut piece {
                FormulaPiece::Cell { row: a, col: b }
                | FormulaPiece::Rows { from: a, to: b, .. }
                | FormulaPiece::Cols { from: a, to: b, .. } => (a.1, b.1) = (true, true),
                FormulaPiece::Text(_) | FormulaPiece::Sheet(_) => {}
            }
            piece.to_string()
        })
        .collect()
}

/// Wire-compatible CRDT formula prefix carrying OpenXML multi-cell / dynamic-array metadata
/// (`is_dynamic_array` + optional `VisualRect` `<f t="array" ref="...">`) for unparseable verbatim
/// formulas and cached external array formulas without changing `RSOP v1` or `RSSN v2` binary tags.
pub const VERBATIM_ARRAY_CRDT_PREFIX: &str = "\x1fRSV1:";

/// Encodes `(formula_with_eq, is_dynamic_array, array_ref)` into a CRDT formula string.
/// Plain scalar formulas (`!is_dynamic_array && array_ref.is_none()`) are returned unchanged.
#[must_use]
pub fn encode_crdt_array_formula_meta(
    formula_with_eq: &str,
    is_dynamic_array: bool,
    array_ref: Option<crate::VisualRect>,
) -> String {
    if !is_dynamic_array && array_ref.is_none() {
        return formula_with_eq.to_string();
    }
    let da = u8::from(is_dynamic_array);
    match array_ref {
        Some(r) => format!(
            "{VERBATIM_ARRAY_CRDT_PREFIX}{da},{},{},{},{}:{formula_with_eq}",
            r.top_row, r.left_col, r.bottom_row, r.right_col
        ),
        None => format!("{VERBATIM_ARRAY_CRDT_PREFIX}{da},-:{formula_with_eq}"),
    }
}

/// Decodes any [`VERBATIM_ARRAY_CRDT_PREFIX`] envelope from `stored`, returning
/// `(inner_formula, is_dynamic_array, array_ref)`.
#[must_use]
pub fn decode_crdt_array_formula_meta(stored: &str) -> (&str, bool, Option<crate::VisualRect>) {
    let Some(rest) = stored.strip_prefix(VERBATIM_ARRAY_CRDT_PREFIX) else {
        return (stored, false, None);
    };
    let Some((header, inner)) = rest.split_once(':') else {
        return (stored, false, None);
    };
    let Some((da_str, rect_str)) = header.split_once(',') else {
        return (stored, false, None);
    };
    let is_da = da_str == "1";
    let array_ref = if rect_str == "-" {
        None
    } else {
        let mut nums = rect_str.split(',').filter_map(|s| s.parse::<u32>().ok());
        match (nums.next(), nums.next(), nums.next(), nums.next()) {
            (Some(r1), Some(c1), Some(r2), Some(c2)) => {
                Some(crate::VisualRect::normalized(r1, c1, r2, c2))
            }
            _ => None,
        }
    };
    (inner, is_da, array_ref)
}
