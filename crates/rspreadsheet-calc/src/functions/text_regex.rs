//! Module 4: Text & PCRE-compatible Regex Functions (`TEXTSPLIT`, `TEXTJOIN`, `TEXTBEFORE`,
//! `TEXTAFTER`, `CONCAT`, `CONCATENATE`, `SPLIT`, `JOIN`, `LEFT`, `LEFTB`, `RIGHT`, `RIGHTB`,
//! `MID`, `MIDB`, `LEN`, `LENB`, `TRIM`, `CLEAN`, `SUBSTITUTE`, `REPLACE`, `REPLACEB`, `FIND`,
//! `FINDB`, `SEARCH`, `SEARCHB`, `UPPER`, `LOWER`, `PROPER`, `EXACT`, `REPT`, `TEXT`, `VALUE`,
//! `NUMBERVALUE`, `CHAR`, `CODE`, `UNICHAR`, `UNICODE`, `ASC`, `ENCODEURL`, `FIXED`, `DOLLAR`,
//! `T`, `N`, `VALUETOTEXT`, `ARRAYTOTEXT`, `REGEXTEST`, `REGEXMATCH`, `REGEXEXTRACT`, `REGEXREPLACE`).

use std::fmt::Write as _;

use regex_lite::RegexBuilder;
use rspreadsheet_locale::{
    LocaleId, NumberCulture, format_excel_value, format_number_as_text, parse_number_text,
    round_15_significant, try_format_excel_text, try_format_excel_value,
};
use rspreadsheet_model::CellError;
use rspreadsheet_model::utf8::starts_with_ascii_ignore_case;

use crate::MAX_EXCEL_TEXT_CHARS;
use crate::criteria::WildcardMatcher;
use crate::eval::{EvalSession, MAX_ARRAY_CELLS};
use crate::value::{Array2D, EvalScalar, EvalValue, parse_scalar_text_to_number};

pub fn try_eval_eager(
    session: &mut EvalSession<'_>,
    upper_name: &str,
    args: &[EvalValue],
) -> Option<EvalValue> {
    match upper_name {
        "TEXTSPLIT" => Some(fn_textsplit(session, args)),
        "TEXTJOIN" => Some(fn_textjoin(session, args)),
        "SPLIT" => Some(fn_split(session, args)),
        "JOIN" => Some(fn_join(session, args)),
        "TEXTBEFORE" => Some(fn_text_before_or_after(session, args, true)),
        "TEXTAFTER" => Some(fn_text_before_or_after(session, args, false)),
        "CONCAT" => Some(fn_concat(session, args, true)),
        "CONCATENATE" => Some(fn_concat(session, args, false)),
        "LEFT" | "LEFTB" => Some(fn_left_or_right(session, args, true, upper_name == "LEFTB")),
        "RIGHT" | "RIGHTB" => Some(fn_left_or_right(session, args, false, upper_name == "RIGHTB")),
        "MID" | "MIDB" => Some(fn_mid(session, args, upper_name == "MIDB")),
        "LEN" | "LENB" => Some(fn_len(session, args, upper_name == "LENB")),
        "TRIM" => Some(fn_trim(session, args)),
        "CLEAN" => Some(fn_clean(session, args)),
        "SUBSTITUTE" => Some(fn_substitute(session, args)),
        "REPLACE" => Some(fn_replace(session, args, false)),
        "REPLACEB" => Some(fn_replace(session, args, true)),
        "FIND" => Some(fn_find_or_search(session, args, true, false)),
        "FINDB" => Some(fn_find_or_search(session, args, true, true)),
        "SEARCH" => Some(fn_find_or_search(session, args, false, false)),
        "SEARCHB" => Some(fn_find_or_search(session, args, false, true)),
        "ASC" => Some(fn_asc(session, args)),
        "ENCODEURL" => Some(fn_encodeurl(session, args)),
        "UPPER" => Some(fn_case(session, args, CaseMode::Upper)),
        "LOWER" => Some(fn_case(session, args, CaseMode::Lower)),
        "PROPER" => Some(fn_case(session, args, CaseMode::Proper)),
        "EXACT" => Some(fn_exact(session, args)),
        "REPT" => Some(fn_rept(session, args)),
        "TEXT" => Some(fn_text(session, args)),
        "VALUE" => Some(fn_value(session, args)),
        "NUMBERVALUE" => Some(fn_numbervalue(session, args)),
        "CHAR" | "UNICHAR" => Some(fn_char(session, args, upper_name == "UNICHAR")),
        "CODE" | "UNICODE" => Some(fn_code(session, args, upper_name == "UNICODE")),
        "FIXED" => Some(fn_fixed(session, args)),
        "DOLLAR" => Some(fn_dollar(session, args)),
        "T" => Some(fn_t(session, args)),
        "N" => Some(fn_n(session, args)),
        "VALUETOTEXT" => Some(fn_valuetotext(session, args)),
        "ARRAYTOTEXT" => Some(fn_arraytotext(session, args)),
        "REGEXTEST" => Some(fn_regextest(session, args)),
        "REGEXMATCH" => Some(fn_regexmatch(session, args)),
        "REGEXEXTRACT" => Some(fn_regexextract(session, args)),
        "REGEXREPLACE" => Some(fn_regexreplace(session, args)),
        _ => None,
    }
}

/// Calls `f` once for scalar arguments and once per element, with broadcasting, for arrays and ranges.
fn lift_args(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    f: &mut dyn FnMut(&[EvalScalar]) -> EvalScalar,
) -> EvalValue {
    let mut scalars: Vec<EvalScalar> = Vec::with_capacity(args.len());
    for arg in args {
        match session.try_as_legacy_or_fast_scalar(arg) {
            Some(sc) => scalars.push(sc),
            None => break,
        }
    }
    if scalars.len() == args.len() {
        return EvalValue::Scalar(f(&scalars));
    }
    let mut arrays = Vec::with_capacity(args.len());
    let (mut rows, mut cols) = (1usize, 1usize);
    for arg in args {
        let arr = match session.try_as_legacy_or_fast_scalar(arg) {
            Some(sc) => Array2D::single(sc),
            None => match session.to_array(arg) {
                Ok(arr) => arr,
                Err(e) => return EvalValue::error(e),
            },
        };
        rows = rows.max(arr.rows);
        cols = cols.max(arr.cols);
        arrays.push(arr);
    }
    let Some(total) = rows.checked_mul(cols).filter(|&t| t <= MAX_ARRAY_CELLS) else {
        return EvalValue::error(CellError::Num);
    };
    let mut values = Vec::with_capacity(total);
    for r in 0..rows {
        for c in 0..cols {
            scalars.clear();
            scalars.extend(arrays.iter().map(|a| a.get_broadcast(r, c)));
            values.push(f(&scalars));
        }
    }
    EvalValue::Array(Array2D::new(rows, cols, values))
}

fn collect_delimiter_list(
    session: &mut EvalSession<'_>,
    arg: Option<&EvalValue>,
) -> Result<Option<Vec<String>>, CellError> {
    let Some(v) = arg else {
        return Ok(None);
    };
    if v.is_omitted() {
        return Ok(None);
    }
    let arr = session.to_array(v)?;
    let mut delims = Vec::with_capacity(arr.values.len());
    for sc in &arr.values {
        let s = sc.to_text(session.culture)?;
        delims.push(s);
    }
    Ok(Some(delims))
}

fn split_by_delimiters(text: &str, delims: &[String], case_insensitive: bool) -> Vec<String> {
    let mut parts = Vec::new();
    let mut cur_byte = 0usize;
    let mut seg_start = 0usize;

    while cur_byte <= text.len() {
        let rem = &text[cur_byte..];
        // Match longest matching delimiter at `cur_byte`
        let mut best_len: Option<usize> = None;
        for d in delims {
            if d.is_empty() {
                continue;
            }
            if matches_prefix(rem, d, case_insensitive) {
                let matched_bytes = matched_prefix_byte_len(rem, d, case_insensitive);
                if best_len.map_or(true, |prev| matched_bytes > prev) {
                    best_len = Some(matched_bytes);
                }
            }
        }
        if let Some(d_len) = best_len {
            parts.push(text[seg_start..cur_byte].to_string());
            cur_byte += d_len;
            seg_start = cur_byte;
            if cur_byte == text.len() {
                parts.push(String::new());
                break;
            }
        } else if cur_byte < text.len() {
            let ch = rem.chars().next().unwrap();
            cur_byte += ch.len_utf8();
        } else {
            parts.push(text[seg_start..].to_string());
            break;
        }
    }
    parts
}

fn matches_prefix(hay: &str, needle: &str, case_insensitive: bool) -> bool {
    if !case_insensitive {
        return hay.starts_with(needle);
    }
    if hay.is_ascii() && needle.is_ascii() {
        return starts_with_ascii_ignore_case(hay, needle);
    }
    let mut h_folded = hay.chars().flat_map(char::to_lowercase);
    for nc in needle.chars().flat_map(char::to_lowercase) {
        if h_folded.next() != Some(nc) {
            return false;
        }
    }
    true
}

fn matched_prefix_byte_len(hay: &str, needle: &str, case_insensitive: bool) -> usize {
    if !case_insensitive || (hay.is_ascii() && needle.is_ascii()) {
        return needle.len();
    }
    let target_folded_count = needle.chars().flat_map(char::to_lowercase).count();
    let mut folded_seen = 0usize;
    let mut byte_end = 0usize;
    for ch in hay.chars() {
        if folded_seen >= target_folded_count {
            break;
        }
        folded_seen += ch.to_lowercase().count();
        byte_end += ch.len_utf8();
    }
    byte_end
}

fn fn_textsplit(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 6 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let text = match session.to_scalar(&args[0]).to_text(session.culture) {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };
    let col_delims = match collect_delimiter_list(session, args.get(1)) {
        Ok(d) => d,
        Err(e) => return EvalValue::error(e),
    };
    let row_delims = match collect_delimiter_list(session, args.get(2)) {
        Ok(d) => d,
        Err(e) => return EvalValue::error(e),
    };
    // At least one kind of delimiter is needed, and none may be an empty text.
    let given = || col_delims.iter().chain(&row_delims).flatten();
    if given().next().is_none() || given().any(String::is_empty) {
        return EvalValue::error(CellError::Value);
    }

    let ignore_empty = match args.get(3) {
        None | Some(EvalValue::Omitted) => false,
        Some(v) => match session.to_scalar(v).to_bool() {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };
    let match_mode = match args.get(4) {
        None | Some(EvalValue::Omitted) => 0i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(m) if m == 0 || m == 1 => m,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };
    let pad_with = match args.get(5) {
        None | Some(EvalValue::Omitted) => EvalScalar::Error(CellError::NA),
        Some(v) => session.to_scalar(v),
    };

    let ci = match_mode == 1;
    let raw_rows: Vec<String> = match &row_delims {
        Some(rds) => {
            let mut v = split_by_delimiters(&text, rds, ci);
            if ignore_empty {
                v.retain(|s| !s.is_empty());
            }
            v
        }
        None => vec![text],
    };

    if raw_rows.is_empty() {
        return EvalValue::error(CellError::Calc);
    }

    let mut grid: Vec<Vec<String>> = Vec::with_capacity(raw_rows.len());
    let mut max_cols = 0usize;
    for r_str in raw_rows {
        let cols_vec = match &col_delims {
            Some(cds) => {
                let mut c = split_by_delimiters(&r_str, cds, ci);
                if ignore_empty {
                    c.retain(|s| !s.is_empty());
                }
                c
            }
            None => vec![r_str],
        };
        if !cols_vec.is_empty() || !ignore_empty {
            max_cols = max_cols.max(cols_vec.len());
            grid.push(cols_vec);
        }
    }

    if grid.is_empty() || max_cols == 0 {
        return EvalValue::error(CellError::Calc);
    }

    let out_rows = grid.len();
    let mut values = Vec::with_capacity(out_rows * max_cols);
    for row in grid {
        for c in 0..max_cols {
            if let Some(s) = row.get(c) {
                values.push(EvalScalar::text(s.as_str()));
            } else {
                values.push(pad_with.clone());
            }
        }
    }
    EvalValue::Array(Array2D::new(out_rows, max_cols, values))
}

/// Appends `chunk` to `out` while enforcing Excel's `32,767`-character string ceiling BEFORE
/// growing the buffer. Returns `Err(CellError::Value)` if the combined length exceeds the limit.
#[inline]
fn push_bounded_text(
    out: &mut String,
    char_count: &mut usize,
    chunk: &str,
) -> Result<(), CellError> {
    let added = chunk.chars().count();
    let next = char_count.saturating_add(added);
    if next > crate::value::MAX_EXCEL_TEXT_CHARS {
        return Err(CellError::Value);
    }
    out.push_str(chunk);
    *char_count = next;
    Ok(())
}

#[inline]
fn push_bounded_char(
    out: &mut String,
    char_count: &mut usize,
    ch: char,
) -> Result<(), CellError> {
    let next = char_count.saturating_add(1);
    if next > crate::value::MAX_EXCEL_TEXT_CHARS {
        return Err(CellError::Value);
    }
    out.push(ch);
    *char_count = next;
    Ok(())
}

fn fn_textjoin(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 {
        return EvalValue::error(CellError::Value);
    }
    let delim_arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let mut delims = Vec::with_capacity(delim_arr.values.len());
    for sc in &delim_arr.values {
        match sc.to_text(session.culture) {
            Ok(s) => delims.push(s),
            Err(e) => return EvalValue::error(e),
        }
    }
    let ignore_empty = match &args[1] {
        EvalValue::Omitted => true,
        v => match session.to_scalar(v).to_bool() {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };
    // Unlike `CONCAT`, Excel returns `#CALC!` when the joined text gets too long.
    let too_long = || EvalValue::error(CellError::Calc);

    let mut out = String::new();
    let mut out_chars = 0usize;
    let mut emitted_count = 0usize;
    let mut append_piece = |piece: &str| -> Result<(), CellError> {
        if emitted_count > 0 && !delims.is_empty() {
            push_bounded_text(
                &mut out,
                &mut out_chars,
                &delims[(emitted_count - 1) % delims.len()],
            )?;
        }
        push_bounded_text(&mut out, &mut out_chars, piece)?;
        emitted_count += 1;
        Ok(())
    };

    for arg in &args[2..] {
        if arg.is_omitted() {
            if !ignore_empty && append_piece("").is_err() {
                return too_long();
            }
            continue;
        }
        let arr = match session.to_array(arg) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        };
        for sc in &arr.values {
            let s = match sc.to_text(session.culture) {
                Ok(t) => t,
                Err(e) => return EvalValue::error(e),
            };
            if ignore_empty && s.is_empty() {
                continue;
            }
            if append_piece(&s).is_err() {
                return too_long();
            }
        }
    }

    EvalValue::text(out)
}

/// Google Sheets `SPLIT(text, delimiter, [split_by_each], [remove_empty_text])`:
/// Horizontal dynamic-array split. `split_by_each` defaults to `TRUE` (split by any char in `delimiter`),
/// `FALSE` splits by the whole `delimiter` string; `remove_empty_text` defaults to `TRUE`.
/// Returns `#VALUE!` when `delimiter` is empty and `#CALC!` if all parts are empty and removed.
fn fn_split(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 4 {
        return EvalValue::error(CellError::Value);
    }
    let text = match session.to_scalar(&args[0]).to_text(session.culture) {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };
    let delim = match session.to_scalar(&args[1]).to_text(session.culture) {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };
    if delim.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let split_by_each = match args.get(2) {
        None | Some(EvalValue::Omitted) => true,
        Some(v) => match session.to_scalar(v).to_bool() {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };
    let remove_empty = match args.get(3) {
        None | Some(EvalValue::Omitted) => true,
        Some(v) => match session.to_scalar(v).to_bool() {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };

    // Google Sheets reads a part as if it were typed into a cell, so `"007"` becomes 7.
    let culture = *session.culture;
    let cell_value = |part: &str| match parse_number_text(part, &culture) {
        Some(n) => EvalScalar::from_f64(n),
        None => EvalScalar::text(part),
    };
    let parts: Vec<EvalScalar> = if split_by_each {
        let delim_chars: Vec<char> = delim.chars().collect();
        text.split(|c| delim_chars.contains(&c))
            .filter(|s| !remove_empty || !s.is_empty())
            .map(cell_value)
            .collect()
    } else {
        text.split(&delim)
            .filter(|s| !remove_empty || !s.is_empty())
            .map(cell_value)
            .collect()
    };

    if parts.is_empty() {
        return EvalValue::error(CellError::Calc);
    }
    if parts.len() > MAX_ARRAY_CELLS {
        return EvalValue::error(CellError::Num);
    }
    let cols = parts.len();
    EvalValue::Array(Array2D::new(1, cols, parts))
}

/// Google Sheets `JOIN(delimiter, value_or_array1, ...)`:
/// Joins scalars and 2D ranges/arrays in row-major order, including empty cells as `""`
/// and propagating errors cleanly.
fn fn_join(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 {
        return EvalValue::error(CellError::Value);
    }
    let culture = *session.culture;
    let delim = match session.to_scalar(&args[0]).to_text(&culture) {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };

    let mut out = String::new();
    let mut out_chars = 0usize;
    let mut first = true;
    let mut push_piece = |piece: &str| -> Result<(), CellError> {
        if !first {
            push_bounded_text(&mut out, &mut out_chars, &delim)?;
        }
        first = false;
        push_bounded_text(&mut out, &mut out_chars, piece)
    };

    for arg in &args[1..] {
        match arg {
            EvalValue::Omitted => {
                if let Err(e) = push_piece("") {
                    return EvalValue::error(e);
                }
            }
            EvalValue::Callable(_) => return EvalValue::error(CellError::Calc),
            EvalValue::Scalar(sc) => match sc.to_text(&culture) {
                Ok(s) => {
                    if let Err(e) = push_piece(&s) {
                        return EvalValue::error(e);
                    }
                }
                Err(e) => return EvalValue::error(e),
            },
            EvalValue::Array(arr) => {
                for sc in &arr.values {
                    match sc.to_text(&culture) {
                        Ok(s) => {
                            if let Err(e) = push_piece(&s) {
                                return EvalValue::error(e);
                            }
                        }
                        Err(e) => return EvalValue::error(e),
                    }
                }
            }
            EvalValue::Reference(rref) => {
                for area in &rref.areas {
                    let arr = match session.materialize_area(area) {
                        Ok(a) => a,
                        Err(e) => return EvalValue::error(e),
                    };
                    for sc in &arr.values {
                        match sc.to_text(&culture) {
                            Ok(s) => {
                                if let Err(e) = push_piece(&s) {
                                    return EvalValue::error(e);
                                }
                            }
                            Err(e) => return EvalValue::error(e),
                        }
                    }
                }
            }
        }
    }
    EvalValue::text(out)
}

#[allow(clippy::too_many_arguments)]
fn eval_text_before_or_after_scalar(
    sc_text: &EvalScalar,
    delims: &[String],
    instance: Option<i64>,
    match_mode: i64,
    match_end: i64,
    fallback: Option<&EvalScalar>,
    is_before: bool,
    culture: &NumberCulture,
) -> EvalScalar {
    let text = match sc_text.to_text(culture) {
        Ok(s) => s,
        Err(e) => return EvalScalar::Error(e),
    };
    let instance_num = instance.unwrap_or(1);
    if delims.iter().any(|d| d.is_empty()) {
        return if (is_before && instance_num > 0) || (!is_before && instance_num < 0) {
            EvalScalar::text("")
        } else {
            EvalScalar::text(text)
        };
    }

    // With an instance number given, Excel rejects a text that has no room for it.
    if let Some(n) = instance {
        let text_len = text.chars().count();
        let shortest = delims.iter().map(|d| d.chars().count()).min().unwrap_or(0);
        if shortest > text_len || n.unsigned_abs() > text_len as u64 {
            return EvalScalar::Error(CellError::Value);
        }
    }

    let ci = match_mode == 1;
    let mut matches: Vec<(usize, usize)> = Vec::new();
    let mut pos = 0usize;
    while pos < text.len() {
        let rem = &text[pos..];
        let mut best_len: Option<usize> = None;
        for d in delims {
            if !d.is_empty() && matches_prefix(rem, d, ci) {
                let b_len = matched_prefix_byte_len(rem, d, ci);
                if best_len.map_or(true, |p| b_len > p) {
                    best_len = Some(b_len);
                }
            }
        }
        if let Some(bl) = best_len {
            matches.push((pos, pos + bl));
            pos += bl;
        } else {
            pos += rem.chars().next().unwrap().len_utf8();
        }
    }

    let target_match = if instance_num > 0 {
        let idx_opt = usize::try_from(instance_num).ok().map(|u| u - 1);
        match idx_opt {
            Some(idx) if idx < matches.len() => Some(matches[idx]),
            Some(idx) if idx == matches.len() && match_end == 1 => Some((text.len(), text.len())),
            _ => None,
        }
    } else {
        let rev_opt = usize::try_from(instance_num.unsigned_abs())
            .ok()
            .map(|u| u - 1);
        match rev_opt {
            Some(rev_idx) if rev_idx < matches.len() => Some(matches[matches.len() - 1 - rev_idx]),
            Some(rev_idx) if rev_idx == matches.len() && match_end == 1 => Some((0, 0)),
            _ => None,
        }
    };

    match target_match {
        Some((s_byte, e_byte)) => {
            if is_before {
                EvalScalar::text(&text[..s_byte])
            } else {
                EvalScalar::text(&text[e_byte..])
            }
        }
        None => match fallback {
            None => EvalScalar::Error(CellError::NA),
            Some(EvalScalar::Empty) => EvalScalar::text(""),
            Some(fb) => fb.clone(),
        },
    }
}

fn fn_text_before_or_after(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    is_before: bool,
) -> EvalValue {
    if args.len() < 2 || args.len() > 6 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let culture = *session.culture;
    let Some(delims) = (match collect_delimiter_list(session, args.get(1)) {
        Ok(d) => d,
        Err(e) => return EvalValue::error(e),
    }) else {
        return EvalValue::error(CellError::Value);
    };

    let instance = match args.get(2) {
        None | Some(EvalValue::Omitted) => None,
        // `-1.2` is the second instance from the end.
        Some(v) => match session.to_scalar(v).to_number(date1904).map(f64::floor) {
            Ok(n) if n != 0.0 && n.abs() < i64::MAX as f64 => Some(n as i64),
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };
    let match_mode = match args.get(3) {
        None | Some(EvalValue::Omitted) => 0i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(m) if m == 0 || m == 1 => m,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };
    let match_end = match args.get(4) {
        None | Some(EvalValue::Omitted) => 0i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(m) if m == 0 || m == 1 => m,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };

    let fallback_scalar = match args.get(5) {
        None | Some(EvalValue::Omitted) => None,
        Some(fb) => Some(session.to_scalar(fb)),
    };

    session.lift_unary(&args[0], |sc_text| {
        eval_text_before_or_after_scalar(
            sc_text,
            &delims,
            instance,
            match_mode,
            match_end,
            fallback_scalar.as_ref(),
            is_before,
            &culture,
        )
    })
}

fn fn_concat(session: &mut EvalSession<'_>, args: &[EvalValue], flatten_ranges: bool) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let culture = *session.culture;
    let join = |out: &mut String, out_chars: &mut usize, scalars: &[EvalScalar]| {
        scalars.iter().try_for_each(|sc| {
            sc.to_text(&culture)
                .and_then(|s| push_bounded_text(out, out_chars, &s))
        })
    };
    if !flatten_ranges {
        // `CONCATENATE` joins the arguments cell by cell instead of the cells of a range.
        return lift_args(session, args, &mut |scalars| {
            let (mut out, mut out_chars) = (String::new(), 0usize);
            match join(&mut out, &mut out_chars, scalars) {
                Ok(()) => EvalScalar::text(out),
                Err(e) => EvalScalar::Error(e),
            }
        });
    }
    let (mut out, mut out_chars) = (String::new(), 0usize);
    for arg in args {
        let joined = session
            .to_array(arg)
            .and_then(|arr| join(&mut out, &mut out_chars, &arr.values));
        if let Err(e) = joined {
            return EvalValue::error(e);
        }
    }
    EvalValue::text(out)
}

/// Returns `true` when the active workbook locale uses DBCS 2-byte character widths
/// (`zh-CN` / CJK editing language). Under `en-US` and `vi-VN`, Excel's `*B` functions
/// (`LENB`/`LEFTB`/`RIGHTB`/`MIDB`/`FINDB`/`SEARCHB`/`REPLACEB`) count 1 byte per character.
#[inline]
fn is_dbcs_culture(culture: &NumberCulture) -> bool {
    matches!(culture.locale, rspreadsheet_locale::LocaleId::ZhCn)
}

/// Excel DBCS (CP936/CP932/CP949/CP950) byte width: `2` for full-width/CJK/East-Asian wide
/// characters, `1` for ASCII, Latin, Vietnamese diacritics, and half-width characters.
#[inline]
fn dbcs_char_width(ch: char) -> usize {
    let cp = ch as u32;
    if (0x1100..=0x115F).contains(&cp)
        || (0x2E80..=0xA4CF).contains(&cp)
        || (0xAC00..=0xD7A3).contains(&cp)
        || (0xF900..=0xFAFF).contains(&cp)
        || (0xFE10..=0xFE19).contains(&cp)
        || (0xFE30..=0xFE6F).contains(&cp)
        || (0xFF00..=0xFF60).contains(&cp)
        || (0xFFE0..=0xFFE6).contains(&cp)
        || (0x20000..=0x3FFFD).contains(&cp)
    {
        2
    } else {
        1
    }
}

#[inline]
fn dbcs_byte_len(s: &str) -> usize {
    s.chars().map(dbcs_char_width).sum()
}

fn dbcs_left(s: &str, max_bytes: usize) -> String {
    let mut out = String::new();
    let mut used = 0usize;
    for ch in s.chars() {
        let w = dbcs_char_width(ch);
        if used + w > max_bytes {
            // Half of a 2-byte DBCS char straddling the cut boundary becomes a single space.
            if used < max_bytes {
                out.push(' ');
            }
            break;
        }
        out.push(ch);
        used += w;
    }
    out
}

fn dbcs_right(s: &str, max_bytes: usize) -> String {
    let chars: Vec<char> = s.chars().collect();
    let mut used = 0usize;
    let mut start = chars.len();
    let mut pad_leading_space = false;
    for (idx, &ch) in chars.iter().enumerate().rev() {
        let w = dbcs_char_width(ch);
        if used + w > max_bytes {
            // Half of a 2-byte DBCS char straddling the cut boundary becomes a single space.
            pad_leading_space = used < max_bytes;
            break;
        }
        used += w;
        start = idx;
    }
    let mut out = String::new();
    if pad_leading_space {
        out.push(' ');
    }
    out.extend(chars[start..].iter());
    out
}

fn dbcs_mid(s: &str, start_1: usize, num_bytes: usize) -> String {
    if num_bytes == 0 {
        return String::new();
    }
    let start_0 = start_1 - 1;
    let end_0 = start_0.saturating_add(num_bytes);
    let mut out = String::new();
    let mut cur = 0usize;
    for ch in s.chars() {
        let w = dbcs_char_width(ch);
        let next = cur + w;
        if next <= start_0 {
            cur = next;
            continue;
        }
        if cur >= end_0 {
            break;
        }
        if cur >= start_0 && next <= end_0 {
            out.push(ch);
        } else {
            // Half of a 2-byte DBCS char straddling start or end boundary becomes a single space.
            out.push(' ');
        }
        cur = next;
    }
    out
}

fn fn_left_or_right(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    is_left: bool,
    byte_mode: bool,
) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let culture = *session.culture;
    let dbcs_mode = byte_mode && is_dbcs_culture(&culture);
    // `LEFT(text,)` takes no characters: only leaving out the comma too means 1.
    let count_val = args.get(1).cloned().unwrap_or(EvalValue::number(1.0));

    session.lift_binary(&args[0], &count_val, |sc_text, sc_n| {
        let s = match sc_text.to_text(&culture) {
            Ok(t) => t,
            Err(e) => return EvalScalar::Error(e),
        };
        let n = match sc_n.to_i64_trunc(date1904) {
            Ok(k) if k >= 0 => usize::try_from(k).unwrap_or(usize::MAX),
            Ok(_) => return EvalScalar::Error(CellError::Value),
            Err(e) => return EvalScalar::Error(e),
        };
        if !dbcs_mode {
            let chars: Vec<char> = s.chars().collect();
            let take = n.min(chars.len());
            let slice = if is_left {
                &chars[..take]
            } else {
                &chars[chars.len() - take..]
            };
            EvalScalar::text(slice.iter().collect::<String>())
        } else if is_left {
            EvalScalar::text(dbcs_left(&s, n))
        } else {
            EvalScalar::text(dbcs_right(&s, n))
        }
    })
}

fn eval_mid_scalar(
    sc_text: &EvalScalar,
    sc_start: &EvalScalar,
    sc_len: &EvalScalar,
    byte_mode: bool,
    culture: &NumberCulture,
    date1904: bool,
) -> EvalScalar {
    let s = match sc_text.to_text(culture) {
        Ok(t) => t,
        Err(e) => return EvalScalar::Error(e),
    };
    let start_1 = match sc_start.to_i64_trunc(date1904) {
        Ok(st) if st >= 1 => usize::try_from(st).unwrap_or(usize::MAX),
        Ok(_) => return EvalScalar::Error(CellError::Value),
        Err(e) => return EvalScalar::Error(e),
    };
    let num_chars = match sc_len.to_i64_trunc(date1904) {
        Ok(nc) if nc >= 0 => usize::try_from(nc).unwrap_or(usize::MAX),
        Ok(_) => return EvalScalar::Error(CellError::Value),
        Err(e) => return EvalScalar::Error(e),
    };

    if !(byte_mode && is_dbcs_culture(culture)) {
        let chars: Vec<char> = s.chars().collect();
        let st = start_1 - 1;
        if st >= chars.len() || num_chars == 0 {
            return EvalScalar::text("");
        }
        let end = st.saturating_add(num_chars).min(chars.len());
        EvalScalar::text(chars[st..end].iter().collect::<String>())
    } else {
        EvalScalar::text(dbcs_mid(&s, start_1, num_chars))
    }
}

fn fn_mid(session: &mut EvalSession<'_>, args: &[EvalValue], byte_mode: bool) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let culture = *session.culture;
    if let (Some(s0), Some(s1), Some(s2)) = (
        session.try_as_fast_scalar(&args[0]),
        session.try_as_fast_scalar(&args[1]),
        session.try_as_fast_scalar(&args[2]),
    ) {
        return EvalValue::Scalar(eval_mid_scalar(&s0, &s1, &s2, byte_mode, &culture, date1904));
    }
    let a0 = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let a1 = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let a2 = match session.to_array(&args[2]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let rows = a0.rows.max(a1.rows).max(a2.rows);
    let cols = a0.cols.max(a1.cols).max(a2.cols);
    let Some(total) = rows.checked_mul(cols).filter(|&t| t <= MAX_ARRAY_CELLS) else {
        return EvalValue::error(CellError::Num);
    };
    let mut values = Vec::with_capacity(total);
    for r in 0..rows {
        for c in 0..cols {
            values.push(eval_mid_scalar(
                &a0.get_broadcast(r, c),
                &a1.get_broadcast(r, c),
                &a2.get_broadcast(r, c),
                byte_mode,
                &culture,
                date1904,
            ));
        }
    }
    if rows == 1 && cols == 1 {
        EvalValue::Scalar(values.pop().unwrap())
    } else {
        EvalValue::Array(Array2D::new(rows, cols, values))
    }
}

fn fn_len(session: &mut EvalSession<'_>, args: &[EvalValue], byte_mode: bool) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let culture = *session.culture;
    let dbcs_mode = byte_mode && is_dbcs_culture(&culture);
    session.lift_unary(&args[0], |sc| match sc.to_text(&culture) {
        Ok(s) => {
            let n = if dbcs_mode {
                dbcs_byte_len(&s)
            } else {
                s.chars().count()
            };
            EvalScalar::Number(n as f64)
        }
        Err(e) => EvalScalar::Error(e),
    })
}

/// Excel `TRIM`: strips leading/trailing ASCII space `' '` (0x20) AND collapses multiple consecutive
/// internal ASCII spaces `' '` into a single `' '` (leaving tabs/newlines/NBSP intact, matching Excel!).
fn fn_trim(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let culture = *session.culture;
    session.lift_unary(&args[0], |sc| match sc.to_text(&culture) {
        Ok(s) => {
            let mut out = String::with_capacity(s.len());
            let mut prev_space = true;
            for ch in s.chars() {
                if ch == ' ' {
                    if !prev_space {
                        out.push(' ');
                        prev_space = true;
                    }
                } else {
                    out.push(ch);
                    prev_space = false;
                }
            }
            if out.ends_with(' ') {
                out.pop();
            }
            EvalScalar::text(out)
        }
        Err(e) => EvalScalar::Error(e),
    })
}

/// Excel `CLEAN`: removes ASCII non-printable control characters `0x00..=0x1F`.
fn fn_clean(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let culture = *session.culture;
    session.lift_unary(&args[0], |sc| match sc.to_text(&culture) {
        Ok(s) => {
            let cleaned: String = s.chars().filter(|&c| (c as u32) >= 32).collect();
            EvalScalar::text(cleaned)
        }
        Err(e) => EvalScalar::Error(e),
    })
}

fn eval_substitute_scalar(
    sc_text: &EvalScalar,
    sc_old: &EvalScalar,
    sc_new: &EvalScalar,
    sc_inst: Option<&EvalScalar>,
    culture: &NumberCulture,
    date1904: bool,
) -> EvalScalar {
    let text = match sc_text.to_text(culture) {
        Ok(s) => s,
        Err(e) => return EvalScalar::Error(e),
    };
    let old_text = match sc_old.to_text(culture) {
        Ok(s) => s,
        Err(e) => return EvalScalar::Error(e),
    };
    let new_text = match sc_new.to_text(culture) {
        Ok(s) => s,
        Err(e) => return EvalScalar::Error(e),
    };
    let inst_opt = match sc_inst {
        None => None,
        Some(EvalScalar::Bool(_)) => return EvalScalar::Error(CellError::Value),
        Some(v) => match v.to_i64_trunc(date1904) {
            Ok(i) if i >= 1 => Some(usize::try_from(i).unwrap_or(usize::MAX)),
            Ok(_) => return EvalScalar::Error(CellError::Value),
            Err(e) => return EvalScalar::Error(e),
        },
    };

    if old_text.is_empty() {
        return EvalScalar::text(text);
    }

    match inst_opt {
        None => {
            let mut out = String::with_capacity(text.len().min(crate::value::MAX_EXCEL_TEXT_CHARS));
            let mut out_chars = 0usize;
            let mut last_end = 0usize;
            for (pos, _) in text.match_indices(&old_text) {
                if let Err(e) = push_bounded_text(&mut out, &mut out_chars, &text[last_end..pos]) {
                    return EvalScalar::Error(e);
                }
                if let Err(e) = push_bounded_text(&mut out, &mut out_chars, &new_text) {
                    return EvalScalar::Error(e);
                }
                last_end = pos + old_text.len();
            }
            if let Err(e) = push_bounded_text(&mut out, &mut out_chars, &text[last_end..]) {
                return EvalScalar::Error(e);
            }
            EvalScalar::text(out)
        }
        Some(target_inst) => {
            let mut rest = text.as_str();
            let mut seen = 0usize;
            let mut match_byte_pos: Option<usize> = None;
            let mut offset = 0usize;
            while let Some(pos) = rest.find(&old_text) {
                seen += 1;
                if seen == target_inst {
                    match_byte_pos = Some(offset + pos);
                    break;
                }
                let adv = pos + old_text.len();
                offset += adv;
                rest = &rest[adv..];
            }
            let Some(pos) = match_byte_pos else {
                return EvalScalar::text(text);
            };
            let result_chars = text
                .chars()
                .count()
                .saturating_sub(old_text.chars().count())
                .saturating_add(new_text.chars().count());
            if result_chars > crate::value::MAX_EXCEL_TEXT_CHARS {
                return EvalScalar::Error(CellError::Value);
            }
            let mut out = String::with_capacity(
                text.len()
                    .saturating_sub(old_text.len())
                    .saturating_add(new_text.len()),
            );
            out.push_str(&text[..pos]);
            out.push_str(&new_text);
            out.push_str(&text[pos + old_text.len()..]);
            EvalScalar::text(out)
        }
    }
}

fn fn_substitute(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 || args.len() > 4 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let culture = *session.culture;
    let inst_arg = args.get(3);
    if let (Some(s0), Some(s1), Some(s2)) = (
        session.try_as_fast_scalar(&args[0]),
        session.try_as_fast_scalar(&args[1]),
        session.try_as_fast_scalar(&args[2]),
    ) {
        match inst_arg {
            None => {
                return EvalValue::Scalar(eval_substitute_scalar(
                    &s0, &s1, &s2, None, &culture, date1904,
                ));
            }
            Some(v) => {
                if let Some(s3) = session.try_as_fast_scalar(v) {
                    return EvalValue::Scalar(eval_substitute_scalar(
                        &s0,
                        &s1,
                        &s2,
                        Some(&s3),
                        &culture,
                        date1904,
                    ));
                }
            }
        }
    }

    let a0 = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let a1 = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let a2 = match session.to_array(&args[2]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let a3 = match inst_arg {
        None => None,
        Some(v) => match session.to_array(v) {
            Ok(a) => Some(a),
            Err(e) => return EvalValue::error(e),
        },
    };
    let rows = a0
        .rows
        .max(a1.rows)
        .max(a2.rows)
        .max(a3.as_ref().map_or(1, |a| a.rows));
    let cols = a0
        .cols
        .max(a1.cols)
        .max(a2.cols)
        .max(a3.as_ref().map_or(1, |a| a.cols));
    let Some(total) = rows.checked_mul(cols).filter(|&t| t <= MAX_ARRAY_CELLS) else {
        return EvalValue::error(CellError::Num);
    };
    let mut values = Vec::with_capacity(total);
    for r in 0..rows {
        for c in 0..cols {
            let inst_sc = a3.as_ref().map(|a| a.get_broadcast(r, c));
            values.push(eval_substitute_scalar(
                &a0.get_broadcast(r, c),
                &a1.get_broadcast(r, c),
                &a2.get_broadcast(r, c),
                inst_sc.as_ref(),
                &culture,
                date1904,
            ));
        }
    }
    if rows == 1 && cols == 1 {
        EvalValue::Scalar(values.pop().unwrap())
    } else {
        EvalValue::Array(Array2D::new(rows, cols, values))
    }
}

fn eval_replace_scalar(
    sc_old: &EvalScalar,
    sc_start: &EvalScalar,
    sc_num: &EvalScalar,
    sc_new: &EvalScalar,
    byte_mode: bool,
    culture: &NumberCulture,
    date1904: bool,
) -> EvalScalar {
    let old_text = match sc_old.to_text(culture) {
        Ok(s) => s,
        Err(e) => return EvalScalar::Error(e),
    };
    let start_1 = match sc_start.to_i64_trunc(date1904) {
        Ok(st) if st >= 1 => usize::try_from(st).unwrap_or(usize::MAX),
        Ok(_) => return EvalScalar::Error(CellError::Value),
        Err(e) => return EvalScalar::Error(e),
    };
    let num_units = match sc_num.to_i64_trunc(date1904) {
        Ok(nc) if nc >= 0 => usize::try_from(nc).unwrap_or(usize::MAX),
        Ok(_) => return EvalScalar::Error(CellError::Value),
        Err(e) => return EvalScalar::Error(e),
    };
    let new_text = match sc_new.to_text(culture) {
        Ok(s) => s,
        Err(e) => return EvalScalar::Error(e),
    };

    if !(byte_mode && is_dbcs_culture(culture)) {
        let chars: Vec<char> = old_text.chars().collect();
        let st = (start_1 - 1).min(chars.len());
        let end = st.saturating_add(num_units).min(chars.len());
        let result_chars = st
            .saturating_add(chars.len() - end)
            .saturating_add(new_text.chars().count());
        if result_chars > crate::value::MAX_EXCEL_TEXT_CHARS {
            return EvalScalar::Error(CellError::Value);
        }
        let mut out = String::with_capacity(old_text.len().saturating_add(new_text.len()));
        out.extend(&chars[..st]);
        out.push_str(&new_text);
        out.extend(&chars[end..]);
        EvalScalar::text(out)
    } else {
        let start_0 = start_1 - 1;
        let end_0 = start_0.saturating_add(num_units);
        let mut prefix = String::new();
        let mut suffix = String::new();
        let mut cur = 0usize;
        for ch in old_text.chars() {
            let w = dbcs_char_width(ch);
            let next = cur + w;
            if next <= start_0 {
                prefix.push(ch);
            } else if cur >= end_0 {
                suffix.push(ch);
            } else if cur < start_0 && next > start_0 {
                prefix.push(' ');
                if next > end_0 {
                    suffix.push(' ');
                }
            } else if cur < end_0 && next > end_0 {
                suffix.push(' ');
            }
            cur = next;
        }
        let result_chars = prefix
            .chars()
            .count()
            .saturating_add(new_text.chars().count())
            .saturating_add(suffix.chars().count());
        if result_chars > crate::value::MAX_EXCEL_TEXT_CHARS {
            return EvalScalar::Error(CellError::Value);
        }
        let mut out = String::with_capacity(prefix.len() + new_text.len() + suffix.len());
        out.push_str(&prefix);
        out.push_str(&new_text);
        out.push_str(&suffix);
        EvalScalar::text(out)
    }
}

fn fn_replace(session: &mut EvalSession<'_>, args: &[EvalValue], byte_mode: bool) -> EvalValue {
    if args.len() != 4 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let culture = *session.culture;
    if let (Some(s0), Some(s1), Some(s2), Some(s3)) = (
        session.try_as_fast_scalar(&args[0]),
        session.try_as_fast_scalar(&args[1]),
        session.try_as_fast_scalar(&args[2]),
        session.try_as_fast_scalar(&args[3]),
    ) {
        return EvalValue::Scalar(eval_replace_scalar(
            &s0, &s1, &s2, &s3, byte_mode, &culture, date1904,
        ));
    }
    let a0 = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let a1 = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let a2 = match session.to_array(&args[2]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let a3 = match session.to_array(&args[3]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let rows = a0.rows.max(a1.rows).max(a2.rows).max(a3.rows);
    let cols = a0.cols.max(a1.cols).max(a2.cols).max(a3.cols);
    let Some(total) = rows.checked_mul(cols).filter(|&t| t <= MAX_ARRAY_CELLS) else {
        return EvalValue::error(CellError::Num);
    };
    let mut values = Vec::with_capacity(total);
    for r in 0..rows {
        for c in 0..cols {
            values.push(eval_replace_scalar(
                &a0.get_broadcast(r, c),
                &a1.get_broadcast(r, c),
                &a2.get_broadcast(r, c),
                &a3.get_broadcast(r, c),
                byte_mode,
                &culture,
                date1904,
            ));
        }
    }
    if rows == 1 && cols == 1 {
        match values.pop() {
            Some(v) => EvalValue::Scalar(v),
            None => EvalValue::error(CellError::Value),
        }
    } else {
        EvalValue::Array(Array2D::new(rows, cols, values))
    }
}

/// A `~` that escapes nothing, at the very end of a `SEARCH` pattern, matches the empty text.
fn compile_search_pattern(pattern: &str) -> WildcardMatcher {
    let trailing_tildes = pattern.bytes().rev().take_while(|&b| b == b'~').count();
    let end = pattern.len() - trailing_tildes % 2;
    WildcardMatcher::compile(&pattern[..end], false)
}

#[derive(Clone, Copy)]
struct FindSearchOpts<'a> {
    case_sensitive_no_wildcards: bool,
    byte_mode: bool,
    precompiled_search: Option<&'a WildcardMatcher>,
    culture: &'a NumberCulture,
    date1904: bool,
}

fn eval_find_or_search_scalar(
    sc_needle: &EvalScalar,
    sc_haystack: &EvalScalar,
    sc_start: Option<&EvalScalar>,
    opts: FindSearchOpts<'_>,
) -> EvalScalar {
    let FindSearchOpts {
        case_sensitive_no_wildcards,
        byte_mode,
        precompiled_search,
        culture,
        date1904,
    } = opts;
    let needle = match sc_needle.to_text(culture) {
        Ok(s) => s,
        Err(e) => return EvalScalar::Error(e),
    };
    let haystack = match sc_haystack.to_text(culture) {
        Ok(s) => s,
        Err(e) => return EvalScalar::Error(e),
    };
    let start_1 = match sc_start {
        None => 1usize,
        Some(v) => match v.to_i64_trunc(date1904) {
            Ok(st) if st >= 1 => match usize::try_from(st) {
                Ok(u) => u,
                Err(_) => return EvalScalar::Error(CellError::Value),
            },
            Ok(_) => return EvalScalar::Error(CellError::Value),
            Err(e) => return EvalScalar::Error(e),
        },
    };
    let start_0 = start_1 - 1;

    if byte_mode && is_dbcs_culture(culture) {
        let total_dbcs = dbcs_byte_len(&haystack);
        if start_0 > total_dbcs
            || (start_0 == total_dbcs && !(needle.is_empty() && case_sensitive_no_wildcards))
        {
            return EvalScalar::Error(CellError::Value);
        }
        if needle.is_empty() {
            return EvalScalar::Number(start_1 as f64);
        }
        let hay_chars: Vec<char> = haystack.chars().collect();
        let mut dbcs_prefix: Vec<usize> = Vec::with_capacity(hay_chars.len() + 1);
        let mut acc = 0usize;
        dbcs_prefix.push(0);
        for &ch in &hay_chars {
            acc += dbcs_char_width(ch);
            dbcs_prefix.push(acc);
        }
        let start_char_idx = dbcs_prefix.partition_point(|&b| b < start_0);
        if case_sensitive_no_wildcards {
            let needle_chars: Vec<char> = needle.chars().collect();
            if needle_chars.len() + start_char_idx <= hay_chars.len() {
                for pos in start_char_idx..=(hay_chars.len() - needle_chars.len()) {
                    if hay_chars[pos..pos + needle_chars.len()] == needle_chars[..] {
                        return EvalScalar::Number((dbcs_prefix[pos] + 1) as f64);
                    }
                }
            }
            return EvalScalar::Error(CellError::Value);
        }
        let found_char = match precompiled_search {
            Some(matcher) => matcher.find_substring_char_pos(&haystack, start_char_idx, false),
            None => compile_search_pattern(&needle)
                .find_substring_char_pos(&haystack, start_char_idx, false),
        };
        return match found_char {
            Some(ci) => EvalScalar::Number((dbcs_prefix[ci] + 1) as f64),
            None => EvalScalar::Error(CellError::Value),
        };
    }

    let hay_chars: Vec<char> = haystack.chars().collect();
    // Only `FIND` finds an empty text after the last character.
    if start_0 > hay_chars.len()
        || (start_0 == hay_chars.len() && !(needle.is_empty() && case_sensitive_no_wildcards))
    {
        return EvalScalar::Error(CellError::Value);
    }

    if case_sensitive_no_wildcards {
        // `FIND`: exact case-sensitive substring search returning 1-based Unicode char index!
        if needle.is_empty() {
            return EvalScalar::Number(start_1 as f64);
        }
        let needle_chars: Vec<char> = needle.chars().collect();
        if needle_chars.len() + start_0 <= hay_chars.len() {
            for pos in start_0..=(hay_chars.len() - needle_chars.len()) {
                if hay_chars[pos..pos + needle_chars.len()] == needle_chars[..] {
                    return EvalScalar::Number((pos + 1) as f64);
                }
            }
        }
        EvalScalar::Error(CellError::Value)
    } else if let Some(matcher) = precompiled_search {
        match matcher.find_substring_char_pos(&haystack, start_0, false) {
            Some(pos) => EvalScalar::Number((pos + 1) as f64),
            None => EvalScalar::Error(CellError::Value),
        }
    } else {
        // `SEARCH`: case-insensitive WITH Excel wildcards (`*`, `?`, `~*`, `~?`, `~~`)!
        let matcher = compile_search_pattern(&needle);
        match matcher.find_substring_char_pos(&haystack, start_0, false) {
            Some(pos) => EvalScalar::Number((pos + 1) as f64),
            None => EvalScalar::Error(CellError::Value),
        }
    }
}

fn fn_find_or_search(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    case_sensitive_no_wildcards: bool,
    byte_mode: bool,
) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let culture = *session.culture;
    let start_arg = args.get(2);
    let base_opts = FindSearchOpts {
        case_sensitive_no_wildcards,
        byte_mode,
        precompiled_search: None,
        culture: &culture,
        date1904,
    };
    if let (Some(s0), Some(s1)) = (
        session.try_as_fast_scalar(&args[0]),
        session.try_as_fast_scalar(&args[1]),
    ) {
        match start_arg {
            None => {
                return EvalValue::Scalar(eval_find_or_search_scalar(&s0, &s1, None, base_opts));
            }
            Some(v) => {
                if let Some(s2) = session.try_as_fast_scalar(v) {
                    return EvalValue::Scalar(eval_find_or_search_scalar(
                        &s0,
                        &s1,
                        Some(&s2),
                        base_opts,
                    ));
                }
            }
        }
    }

    let a0 = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let a1 = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let a2 = match start_arg {
        None => None,
        Some(v) => match session.to_array(v) {
            Ok(a) => Some(a),
            Err(e) => return EvalValue::error(e),
        },
    };
    let precompiled = if !case_sensitive_no_wildcards && a0.is_single() {
        a0.values[0]
            .to_text(&culture)
            .ok()
            .map(|pat| compile_search_pattern(&pat))
    } else {
        None
    };
    let rows = a0
        .rows
        .max(a1.rows)
        .max(a2.as_ref().map_or(1, |a| a.rows));
    let cols = a0
        .cols
        .max(a1.cols)
        .max(a2.as_ref().map_or(1, |a| a.cols));
    let Some(total) = rows.checked_mul(cols).filter(|&t| t <= MAX_ARRAY_CELLS) else {
        return EvalValue::error(CellError::Num);
    };
    let mut values = Vec::with_capacity(total);
    let array_opts = FindSearchOpts {
        precompiled_search: precompiled.as_ref(),
        ..base_opts
    };
    for r in 0..rows {
        for c in 0..cols {
            let st_sc = a2.as_ref().map(|a| a.get_broadcast(r, c));
            values.push(eval_find_or_search_scalar(
                &a0.get_broadcast(r, c),
                &a1.get_broadcast(r, c),
                st_sc.as_ref(),
                array_opts,
            ));
        }
    }
    if rows == 1 && cols == 1 {
        match values.pop() {
            Some(v) => EvalValue::Scalar(v),
            None => EvalValue::error(CellError::Value),
        }
    } else {
        EvalValue::Array(Array2D::new(rows, cols, values))
    }
}

/// Full-width characters in the order of their half-width forms `U+FF61..=U+FF9F`.
const HALF_WIDTH_ORDER: &str = "。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン゛゜";

fn half_width_kana(ch: char) -> Option<char> {
    let index = HALF_WIDTH_ORDER.chars().position(|c| c == ch)?;
    char::from_u32(0xFF61 + index as u32)
}

/// Full-width punctuation outside the `U+FF01..=U+FF5E` block.
fn half_width_symbol(ch: char) -> Option<char> {
    Some(match ch {
        '”' => '"',
        '’' => '\'',
        '‘' => '`',
        '￥' => '\\',
        '―' => 'ｰ',
        _ => return None,
    })
}

fn push_half_width(out: &mut String, ch: char) {
    const VOICED: char = '\u{FF9E}';
    const SEMI_VOICED: char = '\u{FF9F}';
    let cp = ch as u32;
    if cp == 0x3000 {
        out.push(' ');
    } else if (0xFF01..=0xFF5E).contains(&cp) {
        out.push(char::from_u32(cp - 0xFEE0).unwrap_or(ch));
    } else if let Some(half) = half_width_kana(ch) {
        out.push(half);
    } else if let Some(half) = half_width_symbol(ch) {
        out.push(half);
    } else if let Some(at) = "ヴヷヺ".chars().position(|c| c == ch) {
        out.extend([['ｳ', 'ﾜ', 'ｦ'][at], VOICED]);
    } else if (0x30AB..=0x30DD).contains(&cp) {
        // A voiced kana follows its plain one, and a semi-voiced one follows that.
        let plain = |back: u32| char::from_u32(cp - back).and_then(half_width_kana);
        match (plain(1), plain(2)) {
            (Some(half), _) => out.extend([half, VOICED]),
            (None, Some(half)) => out.extend([half, SEMI_VOICED]),
            (None, None) => out.push(ch),
        }
    } else {
        out.push(ch);
    }
}

/// Excel `ASC(text)`: changes full-width ASCII, the ideographic space and katakana to half-width forms.
fn fn_asc(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let culture = *session.culture;
    session.lift_unary(&args[0], |sc| match sc.to_text(&culture) {
        Ok(s) => {
            let mut out = String::with_capacity(s.len());
            for ch in s.chars() {
                push_half_width(&mut out, ch);
            }
            EvalScalar::text(out)
        }
        Err(e) => EvalScalar::Error(e),
    })
}

/// Excel `ENCODEURL(text)`: RFC 3986 percent-encoding of UTF-8 bytes with uppercase `%XX`.
fn fn_encodeurl(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    const MAX_ENCODED_LEN: usize = 32_766;
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let culture = *session.culture;
    session.lift_unary(&args[0], |sc| match sc.to_text(&culture) {
        Ok(s) => {
            let mut out = String::with_capacity(s.len());
            for &byte in s.as_bytes() {
                match byte {
                    b'A'..=b'Z' | b'a'..=b'z' | b'0'..=b'9' | b'-' | b'.' | b'_' | b'~' => {
                        out.push(byte as char);
                    }
                    _ => {
                        let _ = write!(out, "%{byte:02X}");
                    }
                }
                if out.len() > MAX_ENCODED_LEN {
                    return EvalScalar::Error(CellError::Value);
                }
            }
            EvalScalar::text(out)
        }
        Err(e) => EvalScalar::Error(e),
    })
}

#[derive(Clone, Copy)]
enum CaseMode {
    Upper,
    Lower,
    Proper,
}

/// One-to-one case mapping, as Excel does it: `ß` and `ﬁ` have no single capital and stay as they are.
fn upper_char(ch: char) -> char {
    let mut mapped = ch.to_uppercase();
    match (mapped.next(), mapped.next()) {
        (Some(upper), None) => upper,
        _ => ch,
    }
}

fn lower_char(ch: char) -> char {
    ch.to_lowercase().next().unwrap_or(ch)
}

/// Lowercases `chars[at]`, with `ς` for a capital sigma at the end of a word.
fn lower_char_at(chars: &[char], at: usize) -> char {
    let is_letter = |i: usize| chars.get(i).is_some_and(|c| c.is_alphabetic());
    if chars[at] == 'Σ' && at > 0 && is_letter(at - 1) && !is_letter(at + 1) {
        'ς'
    } else {
        lower_char(chars[at])
    }
}

fn is_combining_mark(ch: char) -> bool {
    matches!(ch, '\u{0300}'..='\u{036F}')
}

fn fn_case(session: &mut EvalSession<'_>, args: &[EvalValue], mode: CaseMode) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let culture = *session.culture;
    session.lift_unary(&args[0], |sc| match sc.to_text(&culture) {
        Ok(s) => {
            let mapped: String = match mode {
                CaseMode::Upper => s.chars().map(upper_char).collect(),
                CaseMode::Lower | CaseMode::Proper => {
                    let chars: Vec<char> = s.chars().collect();
                    // `PROPER` capitalizes a letter after anything that is not a letter. The marks of a
                    // decomposed letter (`ê` written as `e` and a circumflex) belong to the letter.
                    let mut starts_word = matches!(mode, CaseMode::Proper);
                    let mut out = String::with_capacity(s.len());
                    for (at, &ch) in chars.iter().enumerate() {
                        out.push(if starts_word { upper_char(ch) } else { lower_char_at(&chars, at) });
                        if matches!(mode, CaseMode::Proper) && !is_combining_mark(ch) {
                            starts_word = !ch.is_alphabetic();
                        }
                    }
                    out
                }
            };
            EvalScalar::text(mapped)
        }
        Err(e) => EvalScalar::Error(e),
    })
}

fn fn_exact(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let culture = *session.culture;
    session.lift_binary(&args[0], &args[1], |a, b| {
        if let (EvalScalar::Number(x), EvalScalar::Number(y)) = (a, b) {
            return EvalScalar::Bool(rspreadsheet_locale::excel_float_eq(*x, *y));
        }
        match (a.to_text(&culture), b.to_text(&culture)) {
            (Ok(sa), Ok(sb)) => EvalScalar::Bool(sa == sb),
            (Err(e), _) | (_, Err(e)) => EvalScalar::Error(e),
        }
    })
}

fn fn_rept(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let culture = *session.culture;
    session.lift_binary(&args[0], &args[1], |sc_t, sc_n| {
        let s = match sc_t.to_text(&culture) {
            Ok(t) => t,
            Err(e) => return EvalScalar::Error(e),
        };
        let n = match sc_n.to_i64_trunc(date1904) {
            Ok(k) if k >= 0 => usize::try_from(k).unwrap_or(usize::MAX),
            Ok(_) => return EvalScalar::Error(CellError::Value),
            Err(e) => return EvalScalar::Error(e),
        };
        // Excel maximum cell string length is 32,767 characters (`#VALUE!` if exceeded)
        let char_len = s.chars().count();
        if char_len == 0 || n == 0 {
            return EvalScalar::text("");
        }
        if char_len.saturating_mul(n) > crate::value::MAX_EXCEL_TEXT_CHARS {
            return EvalScalar::Error(CellError::Value);
        }
        EvalScalar::text(s.repeat(n))
    })
}

fn fn_text(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let culture = *session.culture;
    session.lift_binary(&args[0], &args[1], |val_sc, fmt_sc| {
        if let Some(e) = val_sc.as_error() {
            return EvalScalar::Error(e);
        }
        let fmt_code = match fmt_sc.to_text(&culture) {
            Ok(f) => f,
            Err(e) => return EvalScalar::Error(e),
        };
        if fmt_code.is_empty() {
            return EvalScalar::text("");
        }
        let number = |n| {
            try_format_excel_value(n, &fmt_code, &culture, date1904, MAX_EXCEL_TEXT_CHARS)
        };
        let text = |s: &str| try_format_excel_text(s, &fmt_code, MAX_EXCEL_TEXT_CHARS);
        let formatted = match val_sc {
            EvalScalar::Number(n) => number(*n),
            EvalScalar::Empty => number(0.0),
            EvalScalar::Bool(b) => text(if *b { "TRUE" } else { "FALSE" }),
            EvalScalar::Text(s) => match text_to_number(s, &culture, date1904) {
                Some(n) => number(n),
                None => text(s),
            },
            EvalScalar::Error(e) => return EvalScalar::Error(*e),
        };
        match formatted {
            Some(formatted) => EvalScalar::text(formatted.text),
            None => EvalScalar::Error(CellError::Value),
        }
    })
}

/// Reads `text` as a number, a time or a date, with the separators of `culture` for numbers.
fn text_to_number(text: &str, culture: &NumberCulture, date1904: bool) -> Option<f64> {
    if let Some(n) = parse_number_text(text, culture) {
        return Some(n);
    }
    // What is left is a time or a date, unless it is a number of another culture.
    if text.contains(['/', '-', ':', ' ', '年']) || text.contains(char::is_alphabetic) {
        return parse_scalar_text_to_number(text, date1904);
    }
    None
}

fn fn_value(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let culture = *session.culture;
    session.lift_unary(&args[0], |sc| match sc {
        EvalScalar::Error(e) => EvalScalar::Error(*e),
        EvalScalar::Empty => EvalScalar::Number(0.0),
        EvalScalar::Number(n) => EvalScalar::from_f64(*n),
        EvalScalar::Bool(_) => EvalScalar::Error(CellError::Value),
        EvalScalar::Text(s) => match text_to_number(s, &culture, date1904) {
            Some(n) => EvalScalar::from_f64(n),
            None => EvalScalar::Error(CellError::Value),
        },
    })
}

fn eval_numbervalue(
    text: &EvalScalar,
    decimal_arg: Option<&EvalScalar>,
    group_arg: Option<&EvalScalar>,
    culture: &NumberCulture,
) -> Result<f64, CellError> {
    // A number is read in its written form too, so `NUMBERVALUE(0.5,",",".")` is 5.
    if let (EvalScalar::Number(n), None, None) = (text, decimal_arg, group_arg) {
        return Ok(*n);
    }
    let text = text.to_text(culture)?;
    // Excel uses the first character of a separator and rejects an empty one.
    let separator = |arg: Option<&EvalScalar>, default: char| match arg {
        None => Ok(default),
        Some(sc) => sc.to_text(culture)?.chars().next().ok_or(CellError::Value),
    };
    let decimal_sep = separator(decimal_arg, culture.decimal_sep)?;
    let default_group = if decimal_sep == ',' { '.' } else { ',' };
    let group_sep = separator(group_arg, default_group)?;
    if decimal_sep == group_sep {
        return Err(CellError::Value);
    }

    let mut rest: String = text.chars().filter(|c| !c.is_ascii_whitespace()).collect();
    let percent_signs = rest.len() - rest.trim_end_matches('%').len();
    rest.truncate(rest.len() - percent_signs);
    if rest.is_empty() {
        return Ok(0.0);
    }
    if let Some((_, decimals)) = rest.split_once(decimal_sep) {
        if decimals.contains([decimal_sep, group_sep]) {
            return Err(CellError::Value);
        }
    }
    let mut normalized = String::with_capacity(rest.len());
    for ch in rest.chars() {
        if ch == decimal_sep {
            normalized.push('.');
        } else if ch != group_sep {
            if !matches!(ch, '0'..='9' | '+' | '-' | 'e' | 'E') {
                return Err(CellError::Value);
            }
            normalized.push(ch);
        }
    }
    let mut value: f64 = normalized.parse().map_err(|_| CellError::Value)?;
    for _ in 0..percent_signs {
        value /= 100.0;
    }
    Ok(round_15_significant(value))
}

fn fn_numbervalue(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let culture = *session.culture;
    let given = |i: usize| args.get(i).is_some_and(|a| !a.is_omitted());
    let (has_decimal, has_group) = (given(1), given(2));
    lift_args(session, args, &mut |a| {
        let decimal = a.get(1).filter(|_| has_decimal);
        let group = a.get(2).filter(|_| has_group);
        match eval_numbervalue(&a[0], decimal, group, &culture) {
            Ok(n) => EvalScalar::from_f64(n),
            Err(e) => EvalScalar::Error(e),
        }
    })
}

/// Windows-1252 codepoints for `0x80..=0x9F` (`128..=159`), matching Excel on Windows.
///
/// The five undefined CP1252 slots (`129, 141, 143, 144, 157`) retain their Unicode C1
/// codepoints per Microsoft's CP1252 mapping so `CODE(CHAR(n)) == n` holds for all `1..=255`.
const WIN1252_128_159: [char; 32] = [
    '\u{20AC}', // 128 €
    '\u{0081}', // 129
    '\u{201A}', // 130 ‚
    '\u{0192}', // 131 ƒ
    '\u{201E}', // 132 „
    '\u{2026}', // 133 …
    '\u{2020}', // 134 †
    '\u{2021}', // 135 ‡
    '\u{02C6}', // 136 ˆ
    '\u{2030}', // 137 ‰
    '\u{0160}', // 138 Š
    '\u{2039}', // 139 ‹
    '\u{0152}', // 140 Œ
    '\u{008D}', // 141
    '\u{017D}', // 142 Ž
    '\u{008F}', // 143
    '\u{0090}', // 144
    '\u{2018}', // 145 ‘
    '\u{2019}', // 146 ’
    '\u{201C}', // 147 “
    '\u{201D}', // 148 ”
    '\u{2022}', // 149 •
    '\u{2013}', // 150 –
    '\u{2014}', // 151 —
    '\u{02DC}', // 152 ˜
    '\u{2122}', // 153 ™
    '\u{0161}', // 154 š
    '\u{203A}', // 155 ›
    '\u{0153}', // 156 œ
    '\u{009D}', // 157
    '\u{017E}', // 158 ž
    '\u{0178}', // 159 Ÿ
];

fn win1252_to_char(code: u32) -> Option<char> {
    match code {
        1..=127 | 160..=255 => char::from_u32(code),
        128..=159 => Some(WIN1252_128_159[(code - 128) as usize]),
        _ => None,
    }
}

fn char_to_win1252(ch: char) -> Option<u32> {
    let cp = ch as u32;
    match cp {
        1..=127 | 160..=255 => Some(cp),
        _ => WIN1252_128_159
            .iter()
            .position(|&wc| wc == ch)
            .map(|idx| 128 + idx as u32),
    }
}

fn fn_char(session: &mut EvalSession<'_>, args: &[EvalValue], full_unicode: bool) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_unary(&args[0], |sc| {
        let code = match sc.to_number(date1904) {
            // Every code out of range is the same error, however large it is.
            Ok(n) => n.trunc().clamp(-1.0, f64::from(u32::MAX)) as i64,
            Err(e) => return EvalScalar::Error(e),
        };
        if !full_unicode {
            if !(1..=255).contains(&code) {
                return EvalScalar::Error(CellError::Value);
            }
            return match win1252_to_char(code as u32) {
                Some(ch) => EvalScalar::text(ch.to_string()),
                None => EvalScalar::Error(CellError::Value),
            };
        }
        if !(1..=0x10_FFFF).contains(&code) {
            return EvalScalar::Error(CellError::Value);
        }
        if (0xD800..=0xDFFF).contains(&code) {
            return EvalScalar::Error(CellError::NA);
        }
        match char::from_u32(code as u32) {
            Some(ch) => EvalScalar::text(ch.to_string()),
            None => EvalScalar::Error(CellError::Value),
        }
    })
}

fn fn_code(session: &mut EvalSession<'_>, args: &[EvalValue], full_unicode: bool) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let culture = *session.culture;
    session.lift_unary(&args[0], |sc| match sc.to_text(&culture) {
        Ok(s) => match s.chars().next() {
            Some(ch) if full_unicode => EvalScalar::Number((ch as u32) as f64),
            Some(ch) => match char_to_win1252(ch) {
                Some(code) => EvalScalar::Number(code as f64),
                // Excel sees a character outside the Windows character set as `?`.
                None => EvalScalar::Number(63.0),
            },
            None => EvalScalar::Error(CellError::Value),
        },
        Err(e) => EvalScalar::Error(e),
    })
}

/// `FIXED` and `DOLLAR` share everything but the format around the rounded number.
fn fixed_decimals(sc: Option<&EvalScalar>, date1904: bool) -> Result<i32, CellError> {
    match sc {
        None => Ok(2),
        Some(sc) => {
            let decimals = sc.to_number(date1904)?.trunc();
            if decimals > 127.0 {
                return Err(CellError::Value);
            }
            Ok(decimals.max(-300.0) as i32)
        }
    }
}

fn decimal_pattern(integer: &str, decimals: i32) -> String {
    match usize::try_from(decimals) {
        Ok(places) if places > 0 => format!("{integer}.{}", "0".repeat(places)),
        _ => integer.to_string(),
    }
}

fn fn_fixed(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let culture = *session.culture;
    let has_decimals = args.get(1).is_some_and(|a| !a.is_omitted());
    lift_args(session, args, &mut |a| {
        let fixed = || -> Result<String, CellError> {
            let number = a[0].to_number(date1904)?;
            let decimals = fixed_decimals(a.get(1).filter(|_| has_decimals), date1904)?;
            let no_commas = a.get(2).map_or(Ok(false), EvalScalar::to_bool)?;
            let format = decimal_pattern(if no_commas { "0" } else { "#,##0" }, decimals);
            let rounded = round_half_away_from_zero(number, decimals);
            Ok(format_excel_value(rounded, &format, &culture, date1904).text)
        };
        match fixed() {
            Ok(text) => EvalScalar::text(text),
            Err(e) => EvalScalar::Error(e),
        }
    })
}

fn fn_dollar(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let culture = *session.culture;
    lift_args(session, args, &mut |a| {
        let dollar = || -> Result<String, CellError> {
            let number = a[0].to_number(date1904)?;
            let decimals = fixed_decimals(a.get(1), date1904)?;
            let amount = decimal_pattern("#,##0", decimals);
            let format = match culture.locale {
                LocaleId::EnUs => format!("${amount};(${amount})"),
                LocaleId::ViVn => format!("{amount} \"₫\";-{amount} \"₫\""),
                LocaleId::ZhCn => format!("¥{amount};¥-{amount}"),
                other => {
                    let sym = other.currency_symbol();
                    format!("\"{sym}\"{amount};-\"{sym}\"{amount}")
                }
            };
            let rounded = round_half_away_from_zero(number, decimals);
            Ok(format_excel_value(rounded, &format, &culture, date1904).text)
        };
        match dollar() {
            Ok(text) => EvalScalar::text(text),
            Err(e) => EvalScalar::Error(e),
        }
    })
}

fn round_half_away_from_zero(val: f64, digits: i32) -> f64 {
    if !val.is_finite() || val == 0.0 {
        return val;
    }
    let factor = 10f64.powi(digits);
    if !factor.is_finite() || factor == 0.0 {
        return val;
    }
    let scaled = round_15_significant(val * factor);
    let r = if scaled >= 0.0 {
        (scaled + 0.5).floor()
    } else {
        -(((-scaled) + 0.5).floor())
    };
    r / factor
}

/// The value `T` and `N` look at: the top left cell of a range, unlike most functions.
fn first_value(session: &mut EvalSession<'_>, arg: &EvalValue) -> EvalScalar {
    if let EvalValue::Reference(rref) = arg {
        if let Some(area) = rref.first_area() {
            return session.read_cell_at(&area.target, area.rect.top_row, area.rect.left_col);
        }
    }
    session.to_scalar(arg)
}

fn fn_t(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    match first_value(session, &args[0]) {
        EvalScalar::Error(e) => EvalValue::error(e),
        EvalScalar::Text(s) => EvalValue::Scalar(EvalScalar::Text(s)),
        _ => EvalValue::text(""),
    }
}

fn fn_n(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    match first_value(session, &args[0]) {
        EvalScalar::Error(e) => EvalValue::error(e),
        EvalScalar::Number(n) => EvalValue::Scalar(EvalScalar::from_f64(n)),
        EvalScalar::Bool(b) => EvalValue::number(if b { 1.0 } else { 0.0 }),
        EvalScalar::Text(_) | EvalScalar::Empty => EvalValue::number(0.0),
    }
}

fn fn_valuetotext(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let format_mode = match args.get(1) {
        None | Some(EvalValue::Omitted) => 0i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(m) if m == 0 || m == 1 => m,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };
    let culture = *session.culture;
    session.lift_unary(&args[0], |sc| {
        match try_scalar_to_repr(sc, format_mode == 1, &culture, MAX_EXCEL_TEXT_CHARS) {
            Some(repr) => EvalScalar::text(repr),
            None => EvalScalar::Error(CellError::Value),
        }
    })
}

fn fn_arraytotext(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let strict = match args.get(1) {
        None | Some(EvalValue::Omitted) => false,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(0) => false,
            Ok(1) => true,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };

    if !strict {
        let sep = if session.culture.list_sep == ';' {
            "; "
        } else {
            ", "
        };
        let sep_chars = sep.chars().count();
        let mut out = String::new();
        let mut total_chars: usize = 0;
        for (idx, sc) in arr.values.iter().enumerate() {
            if idx > 0 {
                let Some(next) = total_chars.checked_add(sep_chars) else {
                    return EvalValue::error(CellError::Value);
                };
                if next > MAX_EXCEL_TEXT_CHARS {
                    return EvalValue::error(CellError::Value);
                }
                total_chars = next;
                out.push_str(sep);
            }
            let remaining = MAX_EXCEL_TEXT_CHARS - total_chars;
            let Some(piece) = try_scalar_to_repr(sc, false, session.culture, remaining) else {
                return EvalValue::error(CellError::Value);
            };
            total_chars += piece.chars().count();
            out.push_str(&piece);
        }
        EvalValue::text(out)
    } else {
        let col_sep = if session.culture.decimal_sep == ',' {
            '\\'
        } else {
            ','
        };
        let mut out = String::from("{");
        let mut total_chars: usize = 2;
        if total_chars > MAX_EXCEL_TEXT_CHARS {
            return EvalValue::error(CellError::Value);
        }
        for r in 0..arr.rows {
            if r > 0 {
                total_chars += 1;
                if total_chars > MAX_EXCEL_TEXT_CHARS {
                    return EvalValue::error(CellError::Value);
                }
                out.push(';');
            }
            for c in 0..arr.cols {
                if c > 0 {
                    total_chars += 1;
                    if total_chars > MAX_EXCEL_TEXT_CHARS {
                        return EvalValue::error(CellError::Value);
                    }
                    out.push(col_sep);
                }
                let remaining = MAX_EXCEL_TEXT_CHARS - total_chars;
                let Some(piece) =
                    try_scalar_to_repr(arr.get(r, c), true, session.culture, remaining)
                else {
                    return EvalValue::error(CellError::Value);
                };
                total_chars += piece.chars().count();
                out.push_str(&piece);
            }
        }
        out.push('}');
        EvalValue::text(out)
    }
}

fn try_scalar_to_repr(
    sc: &EvalScalar,
    strict: bool,
    culture: &NumberCulture,
    max_chars: usize,
) -> Option<String> {
    let repr = match sc {
        EvalScalar::Empty => String::new(),
        EvalScalar::Number(n) => format_number_as_text(*n, culture),
        EvalScalar::Bool(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
        EvalScalar::Error(e) => e.as_str().to_string(),
        EvalScalar::Text(s) => {
            if strict {
                let mut needed: usize = 2;
                for ch in s.chars() {
                    needed = needed.checked_add(if ch == '"' { 2 } else { 1 })?;
                    if needed > max_chars {
                        return None;
                    }
                }
                let mut escaped = String::with_capacity(s.len().saturating_add(2));
                escaped.push('"');
                for ch in s.chars() {
                    if ch == '"' {
                        escaped.push('"');
                    }
                    escaped.push(ch);
                }
                escaped.push('"');
                return Some(escaped);
            } else {
                if s.chars().count() > max_chars {
                    return None;
                }
                return Some(s.to_string());
            }
        }
    };
    if repr.chars().count() > max_chars {
        None
    } else {
        Some(repr)
    }
}

const REGEX_LRU_CAPACITY: usize = 128;

struct RegexLruCache {
    tick: u64,
    entries: std::collections::HashMap<(String, bool), (u64, std::sync::Arc<regex_lite::Regex>)>,
}

impl RegexLruCache {
    fn new() -> Self {
        Self {
            tick: 0,
            entries: std::collections::HashMap::with_capacity(32),
        }
    }

    fn get_or_compile(
        &mut self,
        pattern: &str,
        case_insensitive: bool,
    ) -> Result<std::sync::Arc<regex_lite::Regex>, CellError> {
        self.tick = self.tick.wrapping_add(1);
        let now = self.tick;
        if let Some((last_used, re)) = self
            .entries
            .get_mut(&(pattern.to_owned(), case_insensitive))
        {
            *last_used = now;
            return Ok(std::sync::Arc::clone(re));
        }
        let compiled = RegexBuilder::new(pattern)
            .case_insensitive(case_insensitive)
            .build()
            .map_err(|_| CellError::Value)?;
        let arc = std::sync::Arc::new(compiled);
        if self.entries.len() >= REGEX_LRU_CAPACITY {
            if let Some(evict_key) = self
                .entries
                .iter()
                .min_by_key(|(_, (t, _))| *t)
                .map(|(k, _)| k.clone())
            {
                self.entries.remove(&evict_key);
            }
        }
        self.entries
            .insert((pattern.to_owned(), case_insensitive), (now, std::sync::Arc::clone(&arc)));
        Ok(arc)
    }
}

thread_local! {
    static REGEX_CACHE: std::cell::RefCell<RegexLruCache> =
        std::cell::RefCell::new(RegexLruCache::new());
}

pub(crate) fn compile_cached_regex(
    pattern: &str,
    case_insensitive: bool,
) -> Result<std::sync::Arc<regex_lite::Regex>, CellError> {
    REGEX_CACHE.with(|cache| cache.borrow_mut().get_or_compile(pattern, case_insensitive))
}

fn build_excel_regex(
    pattern: &str,
    case_sensitivity: i64,
) -> Result<std::sync::Arc<regex_lite::Regex>, CellError> {
    if case_sensitivity != 0 && case_sensitivity != 1 {
        return Err(CellError::Value);
    }
    compile_cached_regex(pattern, case_sensitivity == 1)
}

/// Google Sheets `REGEXMATCH(text, regular_expression)`:
/// Boolean regex match reusing the cached `Regex` LRU, array-lifted cleanly across scalar/array
/// inputs, propagating cell errors per-element consistently with array patterns and returning
/// `#VALUE!` on invalid regex.
fn fn_regexmatch(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let culture = *session.culture;
    if let Some(sc_pat) = session.try_as_fast_scalar(&args[1]) {
        let compiled = sc_pat
            .to_text(&culture)
            .and_then(|pat| compile_cached_regex(&pat, false));
        return session.lift_unary(&args[0], |sc| match sc.to_text(&culture) {
            Ok(s) => match &compiled {
                Ok(re) => EvalScalar::Bool(re.is_match(&s)),
                Err(e) => EvalScalar::Error(*e),
            },
            Err(e) => EvalScalar::Error(e),
        });
    }

    session.lift_binary(&args[0], &args[1], |sc_text, sc_pat| {
        let text = match sc_text.to_text(&culture) {
            Ok(s) => s,
            Err(e) => return EvalScalar::Error(e),
        };
        let pat = match sc_pat.to_text(&culture) {
            Ok(p) => p,
            Err(e) => return EvalScalar::Error(e),
        };
        match compile_cached_regex(&pat, false) {
            Ok(re) => EvalScalar::Bool(re.is_match(&text)),
            Err(e) => EvalScalar::Error(e),
        }
    })
}

/// Excel 365 `REGEXTEST(text, pattern, [case_sensitivity])` (`0` = case-sensitive default, `1` = case-insensitive).
fn fn_regextest(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let culture = *session.culture;
    lift_args(session, args, &mut |a| {
        let run = || -> Result<bool, CellError> {
            let text = a[0].to_text(&culture)?;
            let re = regex_from_args(a, 2, &culture, date1904)?;
            Ok(re.is_match(&text))
        };
        run().map_or_else(EvalScalar::Error, EvalScalar::Bool)
    })
}

/// Compiles the pattern in `args[1]` with the optional case switch in `args[case_at]`.
fn regex_from_args(
    args: &[EvalScalar],
    case_at: usize,
    culture: &NumberCulture,
    date1904: bool,
) -> Result<std::sync::Arc<regex_lite::Regex>, CellError> {
    let pattern = args[1].to_text(culture)?;
    let case_sensitivity = args.get(case_at).map_or(Ok(0), |v| v.to_i64_trunc(date1904))?;
    build_excel_regex(&pattern, case_sensitivity)
}

/// Excel 365 `REGEXEXTRACT(text, pattern, [return_mode], [case_sensitivity])`:
/// - `return_mode = 0` (default): first match string
/// - `return_mode = 1`: all matches spilled as a `1 x K` row array
/// - `return_mode = 2`: capturing groups `1..=G` from the first match as a `1 x G` row array
/// - No match returns `#N/A`; invalid regex returns `#VALUE!`.
fn fn_regexextract(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 4 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let return_mode = match args.get(2) {
        None | Some(EvalValue::Omitted) => 0i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(m) if (0..=2).contains(&m) => m,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };
    if return_mode == 0 {
        let culture = *session.culture;
        return lift_args(session, args, &mut |a| {
            let run = || -> Result<EvalScalar, CellError> {
                let text = a[0].to_text(&culture)?;
                let re = regex_from_args(a, 3, &culture, date1904)?;
                re.find(&text)
                    .map(|m| EvalScalar::text(m.as_str()))
                    .ok_or(CellError::NA)
            };
            run().unwrap_or_else(EvalScalar::Error)
        });
    }
    let text = match session.to_scalar(&args[0]).to_text(session.culture) {
        Ok(t) => t,
        Err(e) => return EvalValue::error(e),
    };
    let pat = match session.to_scalar(&args[1]).to_text(session.culture) {
        Ok(p) => p,
        Err(e) => return EvalValue::error(e),
    };
    let cs = match args.get(3) {
        None | Some(EvalValue::Omitted) => 0i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(c) => c,
            Err(e) => return EvalValue::error(e),
        },
    };

    let re = match build_excel_regex(&pat, cs) {
        Ok(r) => r,
        Err(e) => return EvalValue::error(e),
    };

    if return_mode == 1 {
        let hits: Vec<EvalScalar> = re
            .find_iter(&text)
            .map(|m| EvalScalar::text(m.as_str()))
            .collect();
        if hits.is_empty() {
            return EvalValue::error(CellError::NA);
        }
        let len = hits.len();
        return EvalValue::Array(Array2D::new(1, len, hits));
    }

    let Some(caps) = re.captures(&text) else {
        return EvalValue::error(CellError::NA);
    };
    if caps.len() <= 1 {
        // Pattern has zero capturing groups -> Excel returns `#VALUE!` for return_mode = 2!
        return EvalValue::error(CellError::Value);
    }
    let groups: Vec<EvalScalar> = (1..caps.len())
        .map(|gi| {
            caps.get(gi).map_or(EvalScalar::Error(CellError::NA), |m| {
                EvalScalar::text(m.as_str())
            })
        })
        .collect();
    let len = groups.len();
    EvalValue::Array(Array2D::new(1, len, groups))
}

/// Excel 365 `REGEXREPLACE(text, pattern, replacement, [occurrence], [case_sensitivity])`:
/// - `occurrence = 0` (default): replace all matches
/// - `occurrence > 0`: replace only the `occurrence`-th match from the beginning
/// - `occurrence < 0`: replace only the `|occurrence|`-th match from the end!
///
/// Uses PCRE2-compatible `$` replacement expansion (`$1_VN` expands group `1` + `"_VN"`,
/// rather than treating `1_VN` as a non-existent group name).
fn fn_regexreplace(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 || args.len() > 5 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let culture = *session.culture;
    lift_args(session, args, &mut |a| {
        let run = || -> Result<String, CellError> {
            let text = a[0].to_text(&culture)?;
            let re = regex_from_args(a, 4, &culture, date1904)?;
            let repl = a[2].to_text(&culture)?;
            let occurrence = a.get(3).map_or(Ok(0), |v| v.to_i64_trunc(date1904))?;
            if occurrence == 0 {
                replace_all_pcre2(&re, &text, &repl)
            } else {
                replace_nth_pcre2(&re, &text, &repl, occurrence)
            }
        };
        run().map_or_else(EvalScalar::Error, EvalScalar::text)
    })
}

/// Expands PCRE2 / Excel `REGEXREPLACE` replacement tokens against `caps`:
/// - `$$` -> literal `'$'`
/// - `$&` or `$0` -> whole match (`caps.get(0)`)
/// - `$1`..`$99` -> numbered capture group (digits ONLY — never swallows trailing `_` or letters like `$1_VN`!)
/// - `${12}` or `${name}` -> braced numbered or named capture group
/// - `$<name>` -> angle-bracketed named capture group (kept verbatim if unclosed `'>'` or invalid/unknown group name)
/// - `$name` (starting with `[A-Za-z_]`) -> named capture group
fn is_valid_pcre2_group_name(s: &str) -> bool {
    let mut bytes = s.bytes();
    let Some(first) = bytes.next() else {
        return false;
    };
    (first.is_ascii_alphabetic() || first == b'_')
        && bytes.all(|b| b.is_ascii_alphanumeric() || b == b'_')
}

fn expand_pcre2_replacement(
    re: &regex_lite::Regex,
    caps: &regex_lite::Captures<'_>,
    repl: &str,
    out: &mut String,
    out_chars: &mut usize,
) -> Result<(), CellError> {
    let bytes = repl.as_bytes();
    let mut i = 0usize;
    while i < bytes.len() {
        if bytes[i] != b'$' {
            let next_dollar = repl[i..]
                .find('$')
                .map_or(bytes.len(), |off| i + off);
            push_bounded_text(out, out_chars, &repl[i..next_dollar])?;
            i = next_dollar;
            continue;
        }
        if i + 1 >= bytes.len() {
            push_bounded_char(out, out_chars, '$')?;
            break;
        }
        let next = bytes[i + 1];
        if next == b'$' {
            push_bounded_char(out, out_chars, '$')?;
            i += 2;
        } else if next == b'&' {
            if let Some(m) = caps.get(0) {
                push_bounded_text(out, out_chars, m.as_str())?;
            }
            i += 2;
        } else if next == b'{' {
            if let Some(rel_close) = repl[i + 2..].find('}') {
                let inner = &repl[i + 2..i + 2 + rel_close];
                if !inner.is_empty() && inner.bytes().all(|b| b.is_ascii_digit()) {
                    if let Ok(idx) = inner.parse::<usize>() {
                        if let Some(m) = caps.get(idx) {
                            push_bounded_text(out, out_chars, m.as_str())?;
                        }
                    }
                } else if !inner.is_empty() {
                    if let Some(m) = caps.name(inner) {
                        push_bounded_text(out, out_chars, m.as_str())?;
                    }
                }
                i += 3 + rel_close;
            } else {
                push_bounded_char(out, out_chars, '$')?;
                i += 1;
            }
        } else if next == b'<' {
            if let Some(rel_close) = repl[i + 2..].find('>') {
                let inner = &repl[i + 2..i + 2 + rel_close];
                if is_valid_pcre2_group_name(inner)
                    && re.capture_names().flatten().any(|n| n == inner)
                {
                    if let Some(m) = caps.name(inner) {
                        push_bounded_text(out, out_chars, m.as_str())?;
                    }
                    i += 3 + rel_close;
                } else {
                    push_bounded_char(out, out_chars, '$')?;
                    i += 1;
                }
            } else {
                push_bounded_char(out, out_chars, '$')?;
                i += 1;
            }
        } else if next.is_ascii_digit() {
            // PCRE2 numbered group: at most 2 digits `$dd` if group `dd` exists in `caps`,
            // otherwise 1 digit `$d`, NEVER consuming `_` or alphabetic characters!
            let d1 = (next - b'0') as usize;
            if i + 2 < bytes.len() && bytes[i + 2].is_ascii_digit() {
                let d2 = d1 * 10 + ((bytes[i + 2] - b'0') as usize);
                if d2 < caps.len() {
                    if let Some(m) = caps.get(d2) {
                        push_bounded_text(out, out_chars, m.as_str())?;
                    }
                    i += 3;
                    continue;
                }
            }
            if d1 < caps.len() {
                if let Some(m) = caps.get(d1) {
                    push_bounded_text(out, out_chars, m.as_str())?;
                }
            }
            i += 2;
        } else if next.is_ascii_alphabetic() || next == b'_' {
            let mut end = i + 2;
            while end < bytes.len()
                && (bytes[end].is_ascii_alphanumeric() || bytes[end] == b'_')
            {
                end += 1;
            }
            let name = &repl[i + 1..end];
            if let Some(m) = caps.name(name) {
                push_bounded_text(out, out_chars, m.as_str())?;
            }
            i = end;
        } else {
            push_bounded_char(out, out_chars, '$')?;
            i += 1;
        }
    }
    Ok(())
}

fn replace_all_pcre2(
    re: &regex_lite::Regex,
    text: &str,
    repl: &str,
) -> Result<String, CellError> {
    let mut out = String::with_capacity(text.len().min(crate::value::MAX_EXCEL_TEXT_CHARS));
    let mut out_chars = 0usize;
    let mut last_end = 0usize;
    let mut matched_any = false;
    for caps in re.captures_iter(text) {
        let Some(m0) = caps.get(0) else {
            continue;
        };
        matched_any = true;
        push_bounded_text(&mut out, &mut out_chars, &text[last_end..m0.start()])?;
        expand_pcre2_replacement(re, &caps, repl, &mut out, &mut out_chars)?;
        last_end = m0.end();
    }
    if !matched_any {
        return Ok(text.to_string());
    }
    push_bounded_text(&mut out, &mut out_chars, &text[last_end..])?;
    Ok(out)
}

fn replace_nth_pcre2(
    re: &regex_lite::Regex,
    text: &str,
    repl: &str,
    occurrence: i64,
) -> Result<String, CellError> {
    let total = re.find_iter(text).count();
    if total == 0 {
        return Ok(text.to_string());
    }
    let target_idx_opt = if occurrence > 0 {
        usize::try_from(occurrence)
            .ok()
            .map(|u| u - 1)
            .filter(|&idx| idx < total)
    } else {
        usize::try_from(occurrence.unsigned_abs())
            .ok()
            .map(|u| u - 1)
            .filter(|&rev| rev < total)
            .map(|rev| total - 1 - rev)
    };
    let Some(target_idx) = target_idx_opt else {
        return Ok(text.to_string());
    };
    let Some(caps) = re.captures_iter(text).nth(target_idx) else {
        return Ok(text.to_string());
    };
    let Some(m0) = caps.get(0) else {
        return Ok(text.to_string());
    };
    let mut out = String::with_capacity(
        text.len()
            .saturating_add(repl.len())
            .min(crate::value::MAX_EXCEL_TEXT_CHARS),
    );
    let mut out_chars = 0usize;
    push_bounded_text(&mut out, &mut out_chars, &text[..m0.start()])?;
    expand_pcre2_replacement(re, &caps, repl, &mut out, &mut out_chars)?;
    push_bounded_text(&mut out, &mut out_chars, &text[m0.end()..])?;
    Ok(out)
}
