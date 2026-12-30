//! Module 1: Lookup & Reference Functions (`XLOOKUP`, `XMATCH`, `VLOOKUP`, `HLOOKUP`, `LOOKUP`,
//! `INDEX`, `MATCH`, `OFFSET`, `INDIRECT`, `CHOOSE`, `ROW`, `COLUMN`, `ROWS`, `COLUMNS`,
//! `ADDRESS`, `TRANSPOSE`, `AREAS`, `FORMULATEXT`, `SHEET`, `SHEETS`, `HYPERLINK`, `ANCHORARRAY`).

use std::cmp::Ordering;

use rspreadsheet_locale::{NumberCulture, format_number_as_text};
use rspreadsheet_model::{
    CellCoord, CellError, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, SheetId, VisualRect,
    col_index_to_letters, excel_names_eq_ignore_case, format_a1, quote_sheet_name,
};

use crate::ast::{ExprAst, FormulaDialect};
use crate::criteria::WildcardMatcher;
use crate::eval::{DynamicDep, EvalSession};
use crate::functions::text_regex::compile_cached_regex;
use crate::parser::parse_formula;
use crate::value::{
    Array2D, EvalScalar, EvalValue, ResolvedArea, ResolvedRef, SheetTarget, excel_scalar_cmp,
    excel_scalar_eq,
};

#[inline(never)]
pub fn try_eval_eager(
    session: &mut EvalSession<'_>,
    owner_sheet: SheetId,
    upper_name: &str,
    args: &[EvalValue],
) -> Option<EvalValue> {
    match upper_name {
        "XLOOKUP" => Some(fn_xlookup(session, args)),
        "XMATCH" => Some(fn_xmatch(session, args)),
        "VLOOKUP" => Some(fn_vlookup_or_hlookup(session, args, true)),
        "HLOOKUP" => Some(fn_vlookup_or_hlookup(session, args, false)),
        "LOOKUP" => Some(fn_lookup(session, args)),
        "INDEX" => Some(fn_index(session, args)),
        "MATCH" => Some(fn_match(session, args)),
        "OFFSET" => Some(fn_offset(session, args)),
        "INDIRECT" => Some(fn_indirect(session, owner_sheet, args)),
        "CHOOSE" => Some(fn_choose_eager(session, args)),
        "FORMULATEXT" => Some(fn_formulatext_eager(session, args)),
        "ROW" => Some(fn_row_or_col(session, args, true)),
        "COLUMN" => Some(fn_row_or_col(session, args, false)),
        "ROWS" => Some(fn_rows_or_cols(session, args, true)),
        "COLUMNS" => Some(fn_rows_or_cols(session, args, false)),
        "ADDRESS" => Some(fn_address(session, args)),
        "TRANSPOSE" => Some(fn_transpose(session, args)),
        "AREAS" => Some(fn_areas(args)),
        "SHEET" => Some(fn_sheet(session, owner_sheet, args)),
        "SHEETS" => Some(fn_sheets(session, args)),
        "HYPERLINK" => Some(fn_hyperlink(session, args)),
        "ANCHORARRAY" => Some(fn_anchorarray(session, args)),
        "SINGLE" => Some(fn_single(session, args)),
        _ => None,
    }
}

fn fn_formulatext_eager(session: &EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let EvalValue::Reference(ref rref) = args[0] else {
        return EvalValue::error(CellError::NA);
    };
    let Some(area) = rref.first_area() else {
        return EvalValue::error(CellError::NA);
    };
    let Some(fid) =
        session.formula_id_at_visual(&area.target, area.rect.top_row, area.rect.left_col)
    else {
        return EvalValue::error(CellError::NA);
    };
    let text = session
        .graph
        .format_formula(session.wb, fid, FormulaDialect::DisplayLocale);
    if text.is_empty() {
        EvalValue::error(CellError::NA)
    } else {
        EvalValue::text(text)
    }
}

fn fn_choose_eager(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let is_multi = match &args[0] {
        EvalValue::Array(arr) => !arr.is_single(),
        EvalValue::Reference(rref) => {
            rref.areas.len() == 1 && !rref.areas[0].rect.is_single_cell()
        }
        _ => false,
    };
    if !is_multi {
        let idx = match session.to_scalar(&args[0]).to_i64_trunc(date1904) {
            Ok(i) => i,
            Err(e) => return EvalValue::error(e),
        };
        let Ok(slot) = usize::try_from(idx) else {
            return EvalValue::error(CellError::Value);
        };
        if slot < 1 || slot >= args.len() {
            return EvalValue::error(CellError::Value);
        }
        let chosen = args[slot].clone();
        if chosen.is_omitted() {
            EvalValue::number(0.0)
        } else {
            chosen
        }
    } else {
        let idx_arr = match session.to_array(&args[0]) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        };
        let mut max_r = idx_arr.rows;
        let mut max_c = idx_arr.cols;
        let mut cached: Vec<Option<Array2D>> = vec![None; args.len()];
        for sc in &idx_arr.values {
            let idx = match sc.to_i64_trunc(date1904) {
                Ok(i) => i,
                Err(e) => return EvalValue::error(e),
            };
            let Ok(slot) = usize::try_from(idx) else {
                return EvalValue::error(CellError::Value);
            };
            if slot < 1 || slot >= args.len() {
                return EvalValue::error(CellError::Value);
            }
            if cached[slot].is_none() {
                let raw = if args[slot].is_omitted() {
                    EvalValue::number(0.0)
                } else {
                    args[slot].clone()
                };
                match session.to_array(&raw) {
                    Ok(arr) => {
                        max_r = max_r.max(arr.rows);
                        max_c = max_c.max(arr.cols);
                        cached[slot] = Some(arr);
                    }
                    Err(e) => return EvalValue::error(e),
                }
            }
        }
        let mut out = Vec::with_capacity(max_r * max_c);
        for r in 0..max_r {
            for c in 0..max_c {
                match idx_arr.get_broadcast(r, c).to_i64_trunc(date1904) {
                    Ok(i) => match usize::try_from(i) {
                        Ok(slot) if slot >= 1 && slot < args.len() => {
                            out.push(cached[slot].as_ref().unwrap().get_broadcast(r, c));
                        }
                        _ => out.push(EvalScalar::Error(CellError::Value)),
                    },
                    Err(e) => out.push(EvalScalar::Error(e)),
                }
            }
        }
        EvalValue::Array(Array2D::new(max_r, max_c, out))
    }
}

/// Core 1D vector search used by `XLOOKUP`, `XMATCH`, `MATCH`, `VLOOKUP`, `HLOOKUP`, and `LOOKUP`.
///
/// - `match_mode`:
///   - `0`: exact match
///   - `-1`: exact match or next smaller item
///   - `1`: exact match or next larger item
///   - `2`: wildcard match (`*`, `?`, `~`)
///   - `3`: Excel 365 regular expression match (case-sensitive by default; inline `(?i)` supported)
/// - `search_mode`:
///   - `1`: linear first-to-last
///   - `-1`: linear last-to-first
///   - `2`: binary search ascending
///   - `-2`: binary search descending
pub(crate) fn search_vector_1d(
    needle: &EvalScalar,
    vec: &[EvalScalar],
    match_mode: i64,
    search_mode: i64,
    culture: &NumberCulture,
) -> Result<Option<usize>, CellError> {
    if let Some(e) = needle.as_error() {
        return Err(e);
    }
    if !matches!(match_mode, -1..=3) || !matches!(search_mode, -2 | -1 | 1 | 2) {
        return Err(CellError::Value);
    }
    if matches!(match_mode, 2 | 3) && matches!(search_mode, -2 | 2) {
        // Excel forbids binary search combined with wildcard (`2`) or regex (`3`) match mode (`#VALUE!`).
        return Err(CellError::Value);
    }

    // Regex match (`match_mode == 3`, Excel 365) — compile regex BEFORE empty check so invalid
    // regex patterns always report `#VALUE!`.
    if match_mode == 3 {
        let pat = needle.to_text(culture)?;
        let re = compile_cached_regex(&pat, false)?;
        if vec.is_empty() {
            return Ok(None);
        }
        let item_matches = |item: &EvalScalar| -> bool {
            match item {
                EvalScalar::Text(s) => re.is_match(s),
                EvalScalar::Number(n) => re.is_match(&format_number_as_text(*n, culture)),
                EvalScalar::Bool(b) => re.is_match(if *b { "TRUE" } else { "FALSE" }),
                EvalScalar::Empty | EvalScalar::Error(_) => false,
            }
        };
        if search_mode == 1 {
            for (i, item) in vec.iter().enumerate() {
                if item_matches(item) {
                    return Ok(Some(i));
                }
            }
        } else {
            for (i, item) in vec.iter().enumerate().rev() {
                if item_matches(item) {
                    return Ok(Some(i));
                }
            }
        }
        return Ok(None);
    }

    if vec.is_empty() {
        return Ok(None);
    }

    // Wildcard match (`match_mode == 2`)
    if match_mode == 2 {
        if let EvalScalar::Text(pat) = needle {
            let matcher = WildcardMatcher::compile(pat, false);
            if search_mode == 1 {
                for (i, item) in vec.iter().enumerate() {
                    if let EvalScalar::Text(cand) = item {
                        if matcher.matches_full(cand, false) {
                            return Ok(Some(i));
                        }
                    }
                }
            } else {
                for (i, item) in vec.iter().enumerate().rev() {
                    if let EvalScalar::Text(cand) = item {
                        if matcher.matches_full(cand, false) {
                            return Ok(Some(i));
                        }
                    }
                }
            }
            return Ok(None);
        }
        // Non-text needle with match_mode=2 falls back to exact match
    }

    // Binary search (`search_mode == 2` ascending, `search_mode == -2` descending).
    // Trims trailing empty slots (`filled_len`) and probes past interior blanks/errors/type-mismatches
    // inside `[lo, hi)` without falling back to `O(N)` linear scan; resolves exact first (`2`) or
    // last (`-2`) index when duplicate keys exist.
    if matches!(search_mode, 2 | -2) {
        let ascending = search_mode == 2;
        let filled_len = vec.iter().rposition(|x| !x.is_empty()).map_or(0, |p| p + 1);
        let slice = &vec[..filled_len];
        let mut lo = 0usize;
        let mut hi = slice.len();
        let mut exact_hit: Option<usize> = None;
        let mut floor_candidate: Option<usize> = None; // largest <= needle
        let mut ceil_candidate: Option<usize> = None; // smallest >= needle

        let is_comparable = |item: &EvalScalar| -> bool {
            item.as_error().is_none() && !item.is_empty() && same_comparable_category(needle, item)
        };

        while lo < hi {
            let mid = lo + (hi - lo) / 2;
            let valid_opt = if is_comparable(&slice[mid]) {
                Some(mid)
            } else {
                // Probe outward inside `[lo, hi)` for the nearest comparable element.
                let mut l = mid;
                let mut r = mid + 1;
                let mut found = None;
                while l > lo || r < hi {
                    if l > lo {
                        l -= 1;
                        if is_comparable(&slice[l]) {
                            found = Some(l);
                            break;
                        }
                    }
                    if r < hi {
                        if is_comparable(&slice[r]) {
                            found = Some(r);
                            break;
                        }
                        r += 1;
                    }
                }
                found
            };
            let Some(pos) = valid_opt else {
                break;
            };
            let ord = excel_scalar_cmp(&slice[pos], needle).unwrap_or(Ordering::Greater);
            match ord {
                Ordering::Equal => {
                    exact_hit = Some(pos);
                    // Narrow toward first duplicate (`ascending`) or last duplicate (`descending`).
                    if ascending {
                        hi = pos;
                    } else {
                        lo = pos + 1;
                    }
                }
                Ordering::Less => {
                    floor_candidate = match floor_candidate {
                        None => Some(pos),
                        Some(prev) => {
                            if excel_scalar_cmp(&slice[pos], &slice[prev]) == Ok(Ordering::Greater)
                                || (excel_scalar_cmp(&slice[pos], &slice[prev]) == Ok(Ordering::Equal)
                                    && ((ascending && pos < prev) || (!ascending && pos > prev)))
                            {
                                Some(pos)
                            } else {
                                Some(prev)
                            }
                        }
                    };
                    if ascending {
                        lo = pos.max(mid) + 1;
                    } else {
                        hi = pos.min(mid);
                    }
                }
                Ordering::Greater => {
                    ceil_candidate = match ceil_candidate {
                        None => Some(pos),
                        Some(prev) => {
                            if excel_scalar_cmp(&slice[pos], &slice[prev]) == Ok(Ordering::Less)
                                || (excel_scalar_cmp(&slice[pos], &slice[prev]) == Ok(Ordering::Equal)
                                    && ((ascending && pos < prev) || (!ascending && pos > prev)))
                            {
                                Some(pos)
                            } else {
                                Some(prev)
                            }
                        }
                    };
                    if ascending {
                        hi = pos.min(mid);
                    } else {
                        lo = pos.max(mid) + 1;
                    }
                }
            }
        }
        if let Some(hit) = exact_hit {
            return Ok(Some(hit));
        }
        return Ok(match match_mode {
            0 | 2 => None,
            -1 => floor_candidate,
            1 => ceil_candidate,
            _ => None,
        });
    }

    linear_search_1d(needle, vec, match_mode, search_mode)
}

fn linear_search_1d(
    needle: &EvalScalar,
    vec: &[EvalScalar],
    match_mode: i64,
    search_mode: i64,
) -> Result<Option<usize>, CellError> {
    let mut best_idx: Option<usize> = None;
    let mut best_val: Option<&EvalScalar> = None;

    let mut visit = |idx: usize| -> Option<usize> {
        let item = &vec[idx];
        if item.as_error().is_some() {
            return None;
        }
        // Note: in XLOOKUP / MATCH, an exact search for Empty/0 can match Empty if needle is Empty,
        // otherwise different categories don't match!
        if same_comparable_category(needle, item) {
            if excel_scalar_eq(needle, item).unwrap_or(false) {
                return Some(idx);
            }
            if match_mode == -1 && !item.is_empty() {
                // Largest item < needle
                if excel_scalar_cmp(item, needle) == Ok(Ordering::Less) {
                    let better = match best_val {
                        None => true,
                        Some(prev) => excel_scalar_cmp(item, prev) == Ok(Ordering::Greater),
                    };
                    if better {
                        best_idx = Some(idx);
                        best_val = Some(item);
                    }
                }
            } else if match_mode == 1 && !item.is_empty() {
                // Smallest item > needle
                if excel_scalar_cmp(item, needle) == Ok(Ordering::Greater) {
                    let better = match best_val {
                        None => true,
                        Some(prev) => excel_scalar_cmp(item, prev) == Ok(Ordering::Less),
                    };
                    if better {
                        best_idx = Some(idx);
                        best_val = Some(item);
                    }
                }
            }
        }
        None
    };

    if search_mode == -1 {
        for idx in (0..vec.len()).rev() {
            if let Some(hit) = visit(idx) {
                return Ok(Some(hit));
            }
        }
    } else {
        for idx in 0..vec.len() {
            if let Some(hit) = visit(idx) {
                return Ok(Some(hit));
            }
        }
    }

    Ok(best_idx)
}

fn same_comparable_category(needle: &EvalScalar, candidate: &EvalScalar) -> bool {
    matches!(
        (needle, candidate),
        (EvalScalar::Number(_), EvalScalar::Number(_))
            | (EvalScalar::Text(_), EvalScalar::Text(_))
            | (EvalScalar::Bool(_), EvalScalar::Bool(_))
            | (EvalScalar::Empty, EvalScalar::Empty)
    )
}

fn extract_1d_vector(arr: &Array2D) -> Result<(Vec<EvalScalar>, bool /* is_vertical */), CellError> {
    if arr.cols == 1 {
        Ok((arr.values.clone(), true))
    } else if arr.rows == 1 {
        Ok((arr.values.clone(), false))
    } else {
        Err(CellError::Value)
    }
}

#[inline]
fn has_wildcard_chars(needle: &EvalScalar) -> bool {
    matches!(needle, EvalScalar::Text(s) if s.contains(['*', '?', '~']))
}

/// Resolves a single-needle lookup against a 1D `ResolvedArea` (`key_rect`), using the `O(1)`
/// per-recalc-pass hash index when `match_mode == 0 && matches!(search_mode, 1 | -1)`, or lazily
/// materializing ONLY the 1D key vector otherwise.
#[allow(clippy::too_many_arguments)]
fn search_1d_area(
    session: &mut EvalSession<'_>,
    target: &SheetTarget,
    key_rect: VisualRect,
    is_vertical: bool,
    needle: &EvalScalar,
    match_mode: i64,
    search_mode: i64,
    lazy_vec: &mut Option<Vec<EvalScalar>>,
) -> Result<Option<usize>, CellError> {
    if let Some(e) = needle.as_error() {
        return Err(e);
    }
    if !matches!(match_mode, -1..=3) || !matches!(search_mode, -2 | -1 | 1 | 2) {
        return Err(CellError::Value);
    }
    if matches!(match_mode, 2 | 3) && matches!(search_mode, -2 | 2) {
        return Err(CellError::Value);
    }
    if match_mode == 0 && matches!(search_mode, 1 | -1) {
        if let SheetTarget::Local(sid) = *target {
            if let Some(res) =
                session.lookup_exact_in_local_1d(sid, key_rect, is_vertical, needle, search_mode == -1)
            {
                return res;
            }
        }
    }
    let vec = match lazy_vec {
        Some(v) => v,
        None => {
            let key_area = ResolvedArea {
                target: target.clone(),
                rect: key_rect,
                whole_row_span: false,
                whole_col_span: false,
            };
            let arr = session.materialize_area(&key_area)?;
            *lazy_vec = Some(arr.values);
            lazy_vec.as_ref().unwrap()
        }
    };
    search_vector_1d(needle, vec, match_mode, search_mode, session.culture)
}

fn fn_xmatch(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 4 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();

    // Direct 1D Reference fast-path (zero array materialization + per-pass exact hash index!).
    if let EvalValue::Reference(rref) = &args[1] {
        if rref.areas.len() == 1 {
            let area = &rref.areas[0];
            let Some(rect) = session.effective_materialized_rect(area) else {
                return EvalValue::error(CellError::Ref);
            };
            let is_vertical = if rect.col_span() == 1 {
                true
            } else if rect.row_span() == 1 {
                false
            } else {
                return EvalValue::error(CellError::Value);
            };
            if session.record_active_cycles_in_area(&area.target, rect) {
                return EvalValue::error(CellError::Calc);
            }
            let match_mode = match args.get(2) {
                None | Some(EvalValue::Omitted) => 0,
                Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
                    Ok(m) => m,
                    Err(e) => return EvalValue::error(e),
                },
            };
            let search_mode = match args.get(3) {
                None | Some(EvalValue::Omitted) => 1,
                Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
                    Ok(s) => s,
                    Err(e) => return EvalValue::error(e),
                },
            };
            let mut lazy_vec: Option<Vec<EvalScalar>> = None;
            if let Some(needle) = session.try_as_fast_scalar(&args[0]) {
                return EvalValue::Scalar(
                    match search_1d_area(
                        session,
                        &area.target,
                        rect,
                        is_vertical,
                        &needle,
                        match_mode,
                        search_mode,
                        &mut lazy_vec,
                    ) {
                        Ok(Some(idx)) => EvalScalar::Number((idx + 1) as f64),
                        Ok(None) => EvalScalar::Error(CellError::NA),
                        Err(e) => EvalScalar::Error(e),
                    },
                );
            }
            let needle_arr = match session.to_array(&args[0]) {
                Ok(a) => a,
                Err(e) => return EvalValue::error(e),
            };
            let mut out = Vec::with_capacity(needle_arr.values.len());
            for needle in &needle_arr.values {
                out.push(
                    match search_1d_area(
                        session,
                        &area.target,
                        rect,
                        is_vertical,
                        needle,
                        match_mode,
                        search_mode,
                        &mut lazy_vec,
                    ) {
                        Ok(Some(idx)) => EvalScalar::Number((idx + 1) as f64),
                        Ok(None) => EvalScalar::Error(CellError::NA),
                        Err(e) => EvalScalar::Error(e),
                    },
                );
            }
            return if needle_arr.is_single() {
                EvalValue::Scalar(out.into_iter().next().unwrap())
            } else {
                EvalValue::Array(Array2D::new(needle_arr.rows, needle_arr.cols, out))
            };
        }
    }

    let lookup_arr = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let (vec1d, _) = match extract_1d_vector(&lookup_arr) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let match_mode = match args.get(2) {
        None | Some(EvalValue::Omitted) => 0,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(m) => m,
            Err(e) => return EvalValue::error(e),
        },
    };
    let search_mode = match args.get(3) {
        None | Some(EvalValue::Omitted) => 1,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(s) => s,
            Err(e) => return EvalValue::error(e),
        },
    };

    let culture = *session.culture;
    session.lift_unary(&args[0], |needle| {
        match search_vector_1d(needle, &vec1d, match_mode, search_mode, &culture) {
            Ok(Some(idx)) => EvalScalar::Number((idx + 1) as f64),
            Ok(None) => EvalScalar::Error(CellError::NA),
            Err(e) => EvalScalar::Error(e),
        }
    })
}

fn fn_xlookup(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 || args.len() > 6 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();

    // Direct Reference fast-path: avoids materializing `lookup_array` (using per-pass hash index)
    // AND avoids materializing `return_array` when both are single-area `Reference`s!
    if let (EvalValue::Reference(look_ref), EvalValue::Reference(ret_ref)) = (&args[1], &args[2]) {
        if look_ref.areas.len() == 1 && ret_ref.areas.len() == 1 {
            let look_area = &look_ref.areas[0];
            let ret_area = &ret_ref.areas[0];
            let Some(look_rect) = session.effective_materialized_rect(look_area) else {
                return EvalValue::error(CellError::Ref);
            };
            let is_vertical = if look_rect.col_span() == 1 {
                true
            } else if look_rect.row_span() == 1 {
                false
            } else {
                return EvalValue::error(CellError::Value);
            };
            let Some(ret_rect) = session.effective_materialized_rect(ret_area) else {
                return EvalValue::error(CellError::Ref);
            };
            let len = if is_vertical {
                look_rect.row_span()
            } else {
                look_rect.col_span()
            };
            if is_vertical && ret_rect.row_span() != len {
                return EvalValue::error(CellError::Value);
            }
            if !is_vertical && ret_rect.col_span() != len {
                return EvalValue::error(CellError::Value);
            }
            let c1 = session.record_active_cycles_in_area(&look_area.target, look_rect);
            let c2 = session.record_active_cycles_in_area(&ret_area.target, ret_rect);
            if c1 || c2 {
                return EvalValue::error(CellError::Calc);
            }

            let match_mode = match args.get(4) {
                None | Some(EvalValue::Omitted) => 0,
                Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
                    Ok(m) => m,
                    Err(e) => return EvalValue::error(e),
                },
            };
            let search_mode = match args.get(5) {
                None | Some(EvalValue::Omitted) => 1,
                Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
                    Ok(s) => s,
                    Err(e) => return EvalValue::error(e),
                },
            };
            let mut lazy_vec: Option<Vec<EvalScalar>> = None;

            if let Some(needle) = session.try_as_fast_scalar(&args[0]) {
                return match search_1d_area(
                    session,
                    &look_area.target,
                    look_rect,
                    is_vertical,
                    &needle,
                    match_mode,
                    search_mode,
                    &mut lazy_vec,
                ) {
                    Ok(Some(idx)) => {
                        let slice_rect = if is_vertical {
                            let row = ret_rect.top_row + idx as u32;
                            VisualRect {
                                top_row: row,
                                left_col: ret_rect.left_col,
                                bottom_row: row,
                                right_col: ret_rect.right_col,
                            }
                        } else {
                            let col = ret_rect.left_col + idx as u32;
                            VisualRect {
                                top_row: ret_rect.top_row,
                                left_col: col,
                                bottom_row: ret_rect.bottom_row,
                                right_col: col,
                            }
                        };
                        EvalValue::Reference(ResolvedRef::single(
                            ret_area.target.clone(),
                            slice_rect,
                            false,
                            false,
                        ))
                    }
                    Ok(None) => match args.get(3) {
                        None | Some(EvalValue::Omitted) => EvalValue::error(CellError::NA),
                        Some(fallback) => fallback.clone(),
                    },
                    Err(e) => EvalValue::error(e),
                };
            }

            let needle_arr = match session.to_array(&args[0]) {
                Ok(a) => a,
                Err(e) => return EvalValue::error(e),
            };
            if needle_arr.is_single() {
                let needle = needle_arr.get(0, 0);
                return match search_1d_area(
                    session,
                    &look_area.target,
                    look_rect,
                    is_vertical,
                    needle,
                    match_mode,
                    search_mode,
                    &mut lazy_vec,
                ) {
                    Ok(Some(idx)) => {
                        let slice_rect = if is_vertical {
                            let row = ret_rect.top_row + idx as u32;
                            VisualRect {
                                top_row: row,
                                left_col: ret_rect.left_col,
                                bottom_row: row,
                                right_col: ret_rect.right_col,
                            }
                        } else {
                            let col = ret_rect.left_col + idx as u32;
                            VisualRect {
                                top_row: ret_rect.top_row,
                                left_col: col,
                                bottom_row: ret_rect.bottom_row,
                                right_col: col,
                            }
                        };
                        EvalValue::Reference(ResolvedRef::single(
                            ret_area.target.clone(),
                            slice_rect,
                            false,
                            false,
                        ))
                    }
                    Ok(None) => match args.get(3) {
                        None | Some(EvalValue::Omitted) => EvalValue::error(CellError::NA),
                        Some(fallback) => fallback.clone(),
                    },
                    Err(e) => EvalValue::error(e),
                };
            }

            // Multi-needle direct reference path (reads only matched return cells!).
            let ret_cols = ret_rect.col_span() as usize;
            let ret_rows = ret_rect.row_span() as usize;
            let ret_is_1d = (is_vertical && ret_cols == 1) || (!is_vertical && ret_rows == 1);
            if ret_is_1d {
                let nf_scalar = match args.get(3) {
                    None | Some(EvalValue::Omitted) => EvalScalar::Error(CellError::NA),
                    Some(v) => session.to_scalar(v),
                };
                let mut out = Vec::with_capacity(needle_arr.values.len());
                for needle in &needle_arr.values {
                    match search_1d_area(
                        session,
                        &look_area.target,
                        look_rect,
                        is_vertical,
                        needle,
                        match_mode,
                        search_mode,
                        &mut lazy_vec,
                    ) {
                        Ok(Some(idx)) => {
                            let (r, c) = if is_vertical {
                                (ret_rect.top_row + idx as u32, ret_rect.left_col)
                            } else {
                                (ret_rect.top_row, ret_rect.left_col + idx as u32)
                            };
                            let v = session.read_cell_at(&ret_area.target, r, c);
                            out.push(if v.is_empty() {
                                EvalScalar::Number(0.0)
                            } else {
                                v
                            });
                        }
                        Ok(None) => out.push(nf_scalar.clone()),
                        Err(e) => out.push(EvalScalar::Error(e)),
                    }
                }
                return EvalValue::Array(Array2D::new(needle_arr.rows, needle_arr.cols, out));
            }
            if needle_arr.rows > 1 && needle_arr.cols > 1 {
                return EvalValue::error(CellError::Value);
            }
            let nf_arr = match args.get(3) {
                None | Some(EvalValue::Omitted) => Array2D::single(EvalScalar::Error(CellError::NA)),
                Some(v) => match session.to_array(v) {
                    Ok(a) => a,
                    Err(e) => return EvalValue::error(e),
                },
            };
            let key_count = needle_arr.values.len();
            if is_vertical {
                let Some(total) = key_count.checked_mul(ret_cols) else {
                    return EvalValue::error(CellError::Num);
                };
                if total > 4_194_304 {
                    return EvalValue::error(CellError::Num);
                }
                let mut out = Vec::with_capacity(total);
                for needle in &needle_arr.values {
                    match search_1d_area(
                        session,
                        &look_area.target,
                        look_rect,
                        true,
                        needle,
                        match_mode,
                        search_mode,
                        &mut lazy_vec,
                    ) {
                        Ok(Some(idx)) => {
                            let r = ret_rect.top_row + idx as u32;
                            for c in 0..ret_cols {
                                let v = session.read_cell_at(
                                    &ret_area.target,
                                    r,
                                    ret_rect.left_col + c as u32,
                                );
                                out.push(if v.is_empty() {
                                    EvalScalar::Number(0.0)
                                } else {
                                    v
                                });
                            }
                        }
                        Ok(None) => {
                            for c in 0..ret_cols {
                                out.push(nf_arr.get_broadcast(0, c));
                            }
                        }
                        Err(e) => {
                            for _ in 0..ret_cols {
                                out.push(EvalScalar::Error(e));
                            }
                        }
                    }
                }
                return EvalValue::Array(Array2D::new(key_count, ret_cols, out));
            } else {
                let Some(total) = ret_rows.checked_mul(key_count) else {
                    return EvalValue::error(CellError::Num);
                };
                if total > 4_194_304 {
                    return EvalValue::error(CellError::Num);
                }
                let mut out = vec![EvalScalar::Empty; total];
                for (k_idx, needle) in needle_arr.values.iter().enumerate() {
                    match search_1d_area(
                        session,
                        &look_area.target,
                        look_rect,
                        false,
                        needle,
                        match_mode,
                        search_mode,
                        &mut lazy_vec,
                    ) {
                        Ok(Some(idx)) => {
                            let c = ret_rect.left_col + idx as u32;
                            for r in 0..ret_rows {
                                let v = session.read_cell_at(
                                    &ret_area.target,
                                    ret_rect.top_row + r as u32,
                                    c,
                                );
                                out[r * key_count + k_idx] = if v.is_empty() {
                                    EvalScalar::Number(0.0)
                                } else {
                                    v
                                };
                            }
                        }
                        Ok(None) => {
                            for r in 0..ret_rows {
                                out[r * key_count + k_idx] = nf_arr.get_broadcast(r, 0);
                            }
                        }
                        Err(e) => {
                            for r in 0..ret_rows {
                                out[r * key_count + k_idx] = EvalScalar::Error(e);
                            }
                        }
                    }
                }
                return EvalValue::Array(Array2D::new(ret_rows, key_count, out));
            }
        }
    }

    let lookup_arr = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let (vec1d, is_vertical) = match extract_1d_vector(&lookup_arr) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let ret_arr = match session.to_array(&args[2]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };

    let len = vec1d.len();
    if is_vertical && ret_arr.rows != len {
        return EvalValue::error(CellError::Value);
    }
    if !is_vertical && ret_arr.cols != len {
        return EvalValue::error(CellError::Value);
    }

    let match_mode = match args.get(4) {
        None | Some(EvalValue::Omitted) => 0,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(m) => m,
            Err(e) => return EvalValue::error(e),
        },
    };
    let search_mode = match args.get(5) {
        None | Some(EvalValue::Omitted) => 1,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(s) => s,
            Err(e) => return EvalValue::error(e),
        },
    };

    let needle_arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };

    // Multi-needle vectorization when `lookup_value` has > 1 element:
    // - 1D `return_array`: preserves `needle_arr` shape (`R x C`).
    // - Multi-column vertical `return_array` (`N x C_ret`, `C_ret > 1`) with 1D `needle_arr` (`K` keys): produces `K x C_ret` 2D array!
    // - Multi-row horizontal `return_array` (`R_ret x N`, `R_ret > 1`) with 1D `needle_arr` (`K` keys): produces `R_ret x K` 2D array!
    // - 2D `needle_arr` (`rows > 1 && cols > 1`) against multi-col/multi-row `return_array`: returns `#VALUE!` (never silently drops keys).
    let ret_is_1d = (is_vertical && ret_arr.cols == 1) || (!is_vertical && ret_arr.rows == 1);
    let culture = *session.culture;
    if !needle_arr.is_single() {
        if ret_is_1d {
            let nf_scalar = match args.get(3) {
                None | Some(EvalValue::Omitted) => EvalScalar::Error(CellError::NA),
                Some(v) => session.to_scalar(v),
            };
            let mut out = Vec::with_capacity(needle_arr.values.len());
            for needle in &needle_arr.values {
                match search_vector_1d(needle, &vec1d, match_mode, search_mode, &culture) {
                    Ok(Some(idx)) => {
                        let v = if is_vertical {
                            ret_arr.get(idx, 0).clone()
                        } else {
                            ret_arr.get(0, idx).clone()
                        };
                        out.push(if v.is_empty() {
                            EvalScalar::Number(0.0)
                        } else {
                            v
                        });
                    }
                    Ok(None) => out.push(nf_scalar.clone()),
                    Err(e) => out.push(EvalScalar::Error(e)),
                }
            }
            return EvalValue::Array(Array2D::new(needle_arr.rows, needle_arr.cols, out));
        }

        if needle_arr.rows > 1 && needle_arr.cols > 1 {
            return EvalValue::error(CellError::Value);
        }

        let nf_arr = match args.get(3) {
            None | Some(EvalValue::Omitted) => Array2D::single(EvalScalar::Error(CellError::NA)),
            Some(v) => match session.to_array(v) {
                Ok(a) => a,
                Err(e) => return EvalValue::error(e),
            },
        };
        let key_count = needle_arr.values.len();

        if is_vertical {
            let out_cols = ret_arr.cols;
            let mut out = Vec::with_capacity(key_count * out_cols);
            for needle in &needle_arr.values {
                match search_vector_1d(needle, &vec1d, match_mode, search_mode, &culture) {
                    Ok(Some(idx)) => {
                        for c in 0..out_cols {
                            let v = ret_arr.get(idx, c).clone();
                            out.push(if v.is_empty() {
                                EvalScalar::Number(0.0)
                            } else {
                                v
                            });
                        }
                    }
                    Ok(None) => {
                        for c in 0..out_cols {
                            out.push(nf_arr.get_broadcast(0, c));
                        }
                    }
                    Err(e) => {
                        for _ in 0..out_cols {
                            out.push(EvalScalar::Error(e));
                        }
                    }
                }
            }
            return EvalValue::Array(Array2D::new(key_count, out_cols, out));
        } else {
            let out_rows = ret_arr.rows;
            let mut out = vec![EvalScalar::Empty; out_rows * key_count];
            for (k_idx, needle) in needle_arr.values.iter().enumerate() {
                match search_vector_1d(needle, &vec1d, match_mode, search_mode, &culture) {
                    Ok(Some(idx)) => {
                        for r in 0..out_rows {
                            let v = ret_arr.get(r, idx).clone();
                            out[r * key_count + k_idx] = if v.is_empty() {
                                EvalScalar::Number(0.0)
                            } else {
                                v
                            };
                        }
                    }
                    Ok(None) => {
                        for r in 0..out_rows {
                            out[r * key_count + k_idx] = nf_arr.get_broadcast(r, 0);
                        }
                    }
                    Err(e) => {
                        for r in 0..out_rows {
                            out[r * key_count + k_idx] = EvalScalar::Error(e);
                        }
                    }
                }
            }
            return EvalValue::Array(Array2D::new(out_rows, key_count, out));
        }
    }

    let needle = needle_arr.get(0, 0);
    match search_vector_1d(needle, &vec1d, match_mode, search_mode, &culture) {
        Ok(Some(idx)) => {
            // If `return_array` was a single-area `Reference`, return the sliced `Reference`
            // so `SUM(XLOOKUP(...):XLOOKUP(...))` works identically to Excel 365!
            if let EvalValue::Reference(rref) = &args[2] {
                if rref.areas.len() == 1 {
                    let area = &rref.areas[0];
                    if let Some(eff_rect) = session.effective_materialized_rect(area) {
                        let slice_rect = if is_vertical {
                            let row = eff_rect.top_row + idx as u32;
                            VisualRect {
                                top_row: row,
                                left_col: eff_rect.left_col,
                                bottom_row: row,
                                right_col: eff_rect.right_col,
                            }
                        } else {
                            let col = eff_rect.left_col + idx as u32;
                            VisualRect {
                                top_row: eff_rect.top_row,
                                left_col: col,
                                bottom_row: eff_rect.bottom_row,
                                right_col: col,
                            }
                        };
                        return EvalValue::Reference(ResolvedRef::single(
                            area.target.clone(),
                            slice_rect,
                            false,
                            false,
                        ));
                    }
                }
            }

            if is_vertical {
                if ret_arr.cols == 1 {
                    let v = ret_arr.get(idx, 0).clone();
                    EvalValue::Scalar(if v.is_empty() {
                        EvalScalar::Number(0.0)
                    } else {
                        v
                    })
                } else {
                    let row_vals: Vec<EvalScalar> = (0..ret_arr.cols)
                        .map(|c| {
                            let v = ret_arr.get(idx, c).clone();
                            if v.is_empty() {
                                EvalScalar::Number(0.0)
                            } else {
                                v
                            }
                        })
                        .collect();
                    EvalValue::Array(Array2D::new(1, ret_arr.cols, row_vals))
                }
            } else if ret_arr.rows == 1 {
                let v = ret_arr.get(0, idx).clone();
                EvalValue::Scalar(if v.is_empty() {
                    EvalScalar::Number(0.0)
                } else {
                    v
                })
            } else {
                let col_vals: Vec<EvalScalar> = (0..ret_arr.rows)
                    .map(|r| {
                        let v = ret_arr.get(r, idx).clone();
                        if v.is_empty() {
                            EvalScalar::Number(0.0)
                        } else {
                            v
                        }
                    })
                    .collect();
                EvalValue::Array(Array2D::new(ret_arr.rows, 1, col_vals))
            }
        }
        Ok(None) => match args.get(3) {
            None | Some(EvalValue::Omitted) => EvalValue::error(CellError::NA),
            Some(fallback) => fallback.clone(),
        },
        Err(e) => EvalValue::error(e),
    }
}

fn fn_match(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();

    // Direct 1D Reference fast-path (per-pass hash index for exact match; lazy key materialization otherwise).
    if let EvalValue::Reference(rref) = &args[1] {
        if rref.areas.len() == 1 {
            let area = &rref.areas[0];
            let Some(rect) = session.effective_materialized_rect(area) else {
                return EvalValue::error(CellError::Ref);
            };
            let is_vertical = if rect.col_span() == 1 {
                true
            } else if rect.row_span() == 1 {
                false
            } else {
                return EvalValue::error(CellError::NA);
            };
            if session.record_active_cycles_in_area(&area.target, rect) {
                return EvalValue::error(CellError::Calc);
            }
            let match_type = match args.get(2) {
                None | Some(EvalValue::Omitted) => 1,
                Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
                    Ok(m) => m,
                    Err(e) => return EvalValue::error(e),
                },
            };
            let mut lazy_vec: Option<Vec<EvalScalar>> = None;
            let mut eval_one = |sess: &mut EvalSession<'_>, raw_needle: &EvalScalar| -> EvalScalar {
                if let Some(e) = raw_needle.as_error() {
                    return EvalScalar::Error(e);
                }
                // Classic MATCH coerces Empty lookup_value -> 0.0 (unlike XMATCH/XLOOKUP).
                let coerced_zero = EvalScalar::Number(0.0);
                let needle = if raw_needle.is_empty() {
                    &coerced_zero
                } else {
                    raw_needle
                };
                if match_type == 0 {
                    let mode = if has_wildcard_chars(needle) { 2 } else { 0 };
                    match search_1d_area(
                        sess,
                        &area.target,
                        rect,
                        is_vertical,
                        needle,
                        mode,
                        1,
                        &mut lazy_vec,
                    ) {
                        Ok(Some(idx)) => EvalScalar::Number((idx + 1) as f64),
                        Ok(None) => EvalScalar::Error(CellError::NA),
                        Err(e) => EvalScalar::Error(e),
                    }
                } else {
                    let vec = match &lazy_vec {
                        Some(v) => v,
                        None => {
                            let key_area = ResolvedArea {
                                target: area.target.clone(),
                                rect,
                                whole_row_span: false,
                                whole_col_span: false,
                            };
                            match sess.materialize_area(&key_area) {
                                Ok(arr) => {
                                    lazy_vec = Some(arr.values);
                                    lazy_vec.as_ref().unwrap()
                                }
                                Err(e) => return EvalScalar::Error(e),
                            }
                        }
                    };
                    match classic_approx_match(needle, vec, match_type > 0) {
                        Some(idx) => EvalScalar::Number((idx + 1) as f64),
                        None => EvalScalar::Error(CellError::NA),
                    }
                }
            };
            if let Some(needle) = session.try_as_fast_scalar(&args[0]) {
                return EvalValue::Scalar(eval_one(session, &needle));
            }
            let needle_arr = match session.to_array(&args[0]) {
                Ok(a) => a,
                Err(e) => return EvalValue::error(e),
            };
            let mut out = Vec::with_capacity(needle_arr.values.len());
            for needle in &needle_arr.values {
                out.push(eval_one(session, needle));
            }
            return if needle_arr.is_single() {
                EvalValue::Scalar(out.into_iter().next().unwrap())
            } else {
                EvalValue::Array(Array2D::new(needle_arr.rows, needle_arr.cols, out))
            };
        }
    }

    let lookup_arr = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let (vec1d, _) = match extract_1d_vector(&lookup_arr) {
        Ok(v) => v,
        Err(_) => return EvalValue::error(CellError::NA),
    };
    let match_type = match args.get(2) {
        None | Some(EvalValue::Omitted) => 1,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(m) => m,
            Err(e) => return EvalValue::error(e),
        },
    };

    let culture = *session.culture;
    session.lift_unary(&args[0], |raw_needle| {
        if let Some(e) = raw_needle.as_error() {
            return EvalScalar::Error(e);
        }
        let coerced_zero = EvalScalar::Number(0.0);
        let needle = if raw_needle.is_empty() {
            &coerced_zero
        } else {
            raw_needle
        };
        if match_type == 0 {
            // Classic `MATCH(..., 0)` supports `*` / `?` wildcards automatically on text needles!
            let mode = if has_wildcard_chars(needle) { 2 } else { 0 };
            match search_vector_1d(needle, &vec1d, mode, 1, &culture) {
                Ok(Some(idx)) => EvalScalar::Number((idx + 1) as f64),
                Ok(None) => EvalScalar::Error(CellError::NA),
                Err(e) => EvalScalar::Error(e),
            }
        } else if match_type > 0 {
            // Largest value <= needle (assumes ascending; return last matching index on ties like Excel!)
            match classic_approx_match(needle, &vec1d, true) {
                Some(idx) => EvalScalar::Number((idx + 1) as f64),
                None => EvalScalar::Error(CellError::NA),
            }
        } else {
            // Smallest value >= needle (assumes descending)
            match classic_approx_match(needle, &vec1d, false) {
                Some(idx) => EvalScalar::Number((idx + 1) as f64),
                None => EvalScalar::Error(CellError::NA),
            }
        }
    })
}

fn classic_approx_match(needle: &EvalScalar, vec: &[EvalScalar], ascending: bool) -> Option<usize> {
    // Trim trailing blanks first (`filled_len`) so full-column ranges (`A:A`, `A:B`) skip empty tails.
    let filled_len = vec.iter().rposition(|x| !x.is_empty()).map_or(0, |p| p + 1);
    let slice = &vec[..filled_len];
    if slice.is_empty() {
        return None;
    }

    // `O(log N)` binary search that skips interior blanks, errors, and non-comparable types
    // (e.g. a text header at row 0 when looking up numbers).
    // - `ascending == true` (`MATCH(..., 1)` / `VLOOKUP(..., TRUE)`): returns the rightmost index
    //   satisfying `<= needle` (last duplicate on exact ties).
    // - `ascending == false` (`MATCH(..., -1)`): returns the FIRST (leftmost) index on exact ties
    //   (matching Excel 2013/365 `MATCH(50, {100,80,50,50,30}, -1) == 3`), or the rightmost index
    //   strictly `> needle` (smallest value `>= needle`) when no exact match exists.
    let is_comparable = |item: &EvalScalar| -> bool {
        !item.is_empty() && item.as_error().is_none() && same_comparable_category(needle, item)
    };
    let mut lo = 0usize;
    let mut hi = slice.len();
    let mut best: Option<usize> = None;
    let mut desc_exact: Option<usize> = None;

    while lo < hi {
        let mid = lo + (hi - lo) / 2;
        let valid_opt = if is_comparable(&slice[mid]) {
            Some(mid)
        } else {
            let mut l = mid;
            let mut r = mid + 1;
            let mut found = None;
            while l > lo || r < hi {
                if r < hi {
                    if is_comparable(&slice[r]) {
                        found = Some(r);
                        break;
                    }
                    r += 1;
                }
                if l > lo {
                    l -= 1;
                    if is_comparable(&slice[l]) {
                        found = Some(l);
                        break;
                    }
                }
            }
            found
        };
        let Some(pos) = valid_opt else {
            break;
        };
        let Ok(ord) = excel_scalar_cmp(&slice[pos], needle) else {
            break;
        };
        if ascending {
            if ord != Ordering::Greater {
                best = Some(best.map_or(pos, |prev| prev.max(pos)));
                lo = pos.max(mid) + 1;
            } else {
                hi = pos.min(mid);
            }
        } else {
            match ord {
                Ordering::Equal => {
                    desc_exact = Some(desc_exact.map_or(pos, |prev| prev.min(pos)));
                    hi = pos.min(mid);
                }
                Ordering::Greater => {
                    best = Some(best.map_or(pos, |prev| prev.max(pos)));
                    lo = pos.max(mid) + 1;
                }
                Ordering::Less => {
                    hi = pos.min(mid);
                }
            }
        }
    }
    if ascending {
        best
    } else {
        desc_exact.or(best)
    }
}

fn fn_vlookup_or_hlookup(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    is_vlookup: bool,
) -> EvalValue {
    if args.len() < 3 || args.len() > 4 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();

    // Direct Reference fast-path: NEVER materializes the full 2D table! Uses per-pass `O(1)`
    // hash index for exact matches and reads ONLY the single matched return cell.
    if let EvalValue::Reference(rref) = &args[1] {
        if rref.areas.len() == 1 {
            let area = &rref.areas[0];
            let Some(rect) = session.effective_materialized_rect(area) else {
                return EvalValue::error(CellError::Ref);
            };
            if session.record_active_cycles_in_area(&area.target, rect) {
                return EvalValue::error(CellError::Calc);
            }
            let index_num = match session.to_scalar(&args[2]).to_i64_trunc(date1904) {
                Ok(i) => i,
                Err(e) => return EvalValue::error(e),
            };
            if index_num < 1 {
                return EvalValue::error(CellError::Value);
            }
            let max_dim = if is_vlookup {
                rect.col_span()
            } else {
                rect.row_span()
            };
            let Ok(index_u32) = u32::try_from(index_num) else {
                return EvalValue::error(CellError::Ref);
            };
            if index_u32 > max_dim {
                return EvalValue::error(CellError::Ref);
            }
            let range_lookup = match args.get(3) {
                None | Some(EvalValue::Omitted) => true,
                Some(v) => match session.to_scalar(v).to_bool() {
                    Ok(b) => b,
                    Err(e) => return EvalValue::error(e),
                },
            };

            let target_off = index_u32 - 1;
            let key_rect = if is_vlookup {
                VisualRect {
                    top_row: rect.top_row,
                    left_col: rect.left_col,
                    bottom_row: rect.bottom_row,
                    right_col: rect.left_col,
                }
            } else {
                VisualRect {
                    top_row: rect.top_row,
                    left_col: rect.left_col,
                    bottom_row: rect.top_row,
                    right_col: rect.right_col,
                }
            };

            let mut lazy_keys: Option<Vec<EvalScalar>> = None;
            let mut eval_one = |sess: &mut EvalSession<'_>, raw_needle: &EvalScalar| -> EvalScalar {
                if let Some(e) = raw_needle.as_error() {
                    return EvalScalar::Error(e);
                }
                // Classic VLOOKUP/HLOOKUP coerces Empty lookup_value -> 0.0 (unlike XLOOKUP).
                let coerced_zero = EvalScalar::Number(0.0);
                let needle = if raw_needle.is_empty() {
                    &coerced_zero
                } else {
                    raw_needle
                };
                let hit = if !range_lookup {
                    let mode = if has_wildcard_chars(needle) { 2 } else { 0 };
                    match search_1d_area(
                        sess,
                        &area.target,
                        key_rect,
                        is_vlookup,
                        needle,
                        mode,
                        1,
                        &mut lazy_keys,
                    ) {
                        Ok(idx_opt) => idx_opt,
                        Err(e) => return EvalScalar::Error(e),
                    }
                } else {
                    let vec = match &lazy_keys {
                        Some(v) => v,
                        None => {
                            let key_area = ResolvedArea {
                                target: area.target.clone(),
                                rect: key_rect,
                                whole_row_span: false,
                                whole_col_span: false,
                            };
                            match sess.materialize_area(&key_area) {
                                Ok(arr) => {
                                    lazy_keys = Some(arr.values);
                                    lazy_keys.as_ref().unwrap()
                                }
                                Err(e) => return EvalScalar::Error(e),
                            }
                        }
                    };
                    classic_approx_match(needle, vec, true)
                };
                match hit {
                    Some(pos) => {
                        let (ret_r, ret_c) = if is_vlookup {
                            (rect.top_row + pos as u32, rect.left_col + target_off)
                        } else {
                            (rect.top_row + target_off, rect.left_col + pos as u32)
                        };
                        let raw = sess.read_cell_at(&area.target, ret_r, ret_c);
                        if raw.is_empty() {
                            EvalScalar::Number(0.0)
                        } else {
                            raw
                        }
                    }
                    None => EvalScalar::Error(CellError::NA),
                }
            };

            if let Some(needle) = session.try_as_fast_scalar(&args[0]) {
                return EvalValue::Scalar(eval_one(session, &needle));
            }
            let needle_arr = match session.to_array(&args[0]) {
                Ok(a) => a,
                Err(e) => return EvalValue::error(e),
            };
            let mut out = Vec::with_capacity(needle_arr.values.len());
            for needle in &needle_arr.values {
                out.push(eval_one(session, needle));
            }
            return if needle_arr.is_single() {
                EvalValue::Scalar(out.into_iter().next().unwrap())
            } else {
                EvalValue::Array(Array2D::new(needle_arr.rows, needle_arr.cols, out))
            };
        }
    }

    let table = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let index_num = match session.to_scalar(&args[2]).to_i64_trunc(date1904) {
        Ok(i) => i,
        Err(e) => return EvalValue::error(e),
    };
    if index_num < 1 {
        return EvalValue::error(CellError::Value);
    }
    let max_dim = if is_vlookup { table.cols } else { table.rows };
    let Ok(index_usize) = usize::try_from(index_num) else {
        return EvalValue::error(CellError::Ref);
    };
    if index_usize > max_dim {
        return EvalValue::error(CellError::Ref);
    }

    let range_lookup = match args.get(3) {
        None | Some(EvalValue::Omitted) => true,
        Some(v) => match session.to_scalar(v).to_bool() {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };

    let key_vec: Vec<EvalScalar> = if is_vlookup {
        (0..table.rows).map(|r| table.get(r, 0).clone()).collect()
    } else {
        (0..table.cols).map(|c| table.get(0, c).clone()).collect()
    };

    let target_off = index_usize - 1;
    let culture = *session.culture;
    session.lift_unary(&args[0], |raw_needle| {
        if let Some(e) = raw_needle.as_error() {
            return EvalScalar::Error(e);
        }
        let coerced_zero = EvalScalar::Number(0.0);
        let needle = if raw_needle.is_empty() {
            &coerced_zero
        } else {
            raw_needle
        };
        let hit = if !range_lookup {
            let mode = if has_wildcard_chars(needle) { 2 } else { 0 };
            match search_vector_1d(needle, &key_vec, mode, 1, &culture) {
                Ok(idx_opt) => idx_opt,
                Err(e) => return EvalScalar::Error(e),
            }
        } else {
            classic_approx_match(needle, &key_vec, true)
        };
        match hit {
            Some(pos) => {
                let raw = if is_vlookup {
                    table.get(pos, target_off).clone()
                } else {
                    table.get(target_off, pos).clone()
                };
                if raw.is_empty() {
                    EvalScalar::Number(0.0)
                } else {
                    raw
                }
            }
            None => EvalScalar::Error(CellError::NA),
        }
    })
}

fn fn_lookup(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 && args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let needle = session.to_scalar(&args[0]);
    if let Some(e) = needle.as_error() {
        return EvalValue::error(e);
    }

    if args.len() == 3 {
        // Vector form: `LOOKUP(lookup_value, lookup_vector, result_vector)`
        let look_arr = match session.to_array(&args[1]) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        };
        let (look_vec, _) = match extract_1d_vector(&look_arr) {
            Ok(v) => v,
            Err(e) => return EvalValue::error(e),
        };
        if let EvalValue::Reference(res_ref) = &args[2] {
            if res_ref.areas.len() == 1 {
                let res_area = &res_ref.areas[0];
                let Some(res_rect) = session.effective_materialized_rect(res_area) else {
                    return EvalValue::error(CellError::Ref);
                };
                if session.record_active_cycles_in_area(&res_area.target, res_rect) {
                    return EvalValue::error(CellError::Calc);
                }
                let (res_len, res_vertical) = if res_rect.col_span() == 1 {
                    (res_rect.row_span() as usize, true)
                } else if res_rect.row_span() == 1 {
                    (res_rect.col_span() as usize, false)
                } else {
                    return EvalValue::error(CellError::Value);
                };
                let Some(idx) = classic_approx_match(&needle, &look_vec, true) else {
                    return EvalValue::error(CellError::NA);
                };
                if idx >= res_len {
                    return EvalValue::error(CellError::NA);
                }
                let (r, c) = if res_vertical {
                    (res_rect.top_row + idx as u32, res_rect.left_col)
                } else {
                    (res_rect.top_row, res_rect.left_col + idx as u32)
                };
                let val = session.read_cell_at(&res_area.target, r, c);
                return EvalValue::Scalar(if val.is_empty() {
                    EvalScalar::Number(0.0)
                } else {
                    val
                });
            }
        }
        let res_arr = match session.to_array(&args[2]) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        };
        let (res_vec, _) = match extract_1d_vector(&res_arr) {
            Ok(v) => v,
            Err(e) => return EvalValue::error(e),
        };
        let Some(idx) = classic_approx_match(&needle, &look_vec, true) else {
            return EvalValue::error(CellError::NA);
        };
        let Some(val) = res_vec.get(idx) else {
            return EvalValue::error(CellError::NA);
        };
        EvalValue::Scalar(if val.is_empty() {
            EvalScalar::Number(0.0)
        } else {
            val.clone()
        })
    } else {
        // Array form: `LOOKUP(lookup_value, array)`
        if let EvalValue::Reference(rref) = &args[1] {
            if rref.areas.len() == 1 {
                let area = &rref.areas[0];
                let Some(rect) = session.effective_materialized_rect(area) else {
                    return EvalValue::error(CellError::Ref);
                };
                if session.record_active_cycles_in_area(&area.target, rect) {
                    return EvalValue::error(CellError::Calc);
                }
                let rows = rect.row_span();
                let cols = rect.col_span();
                let is_vert = rows >= cols;
                let key_rect = if is_vert {
                    VisualRect {
                        top_row: rect.top_row,
                        left_col: rect.left_col,
                        bottom_row: rect.bottom_row,
                        right_col: rect.left_col,
                    }
                } else {
                    VisualRect {
                        top_row: rect.top_row,
                        left_col: rect.left_col,
                        bottom_row: rect.top_row,
                        right_col: rect.right_col,
                    }
                };
                let key_area = ResolvedArea {
                    target: area.target.clone(),
                    rect: key_rect,
                    whole_row_span: false,
                    whole_col_span: false,
                };
                let key_arr = match session.materialize_area(&key_area) {
                    Ok(a) => a,
                    Err(e) => return EvalValue::error(e),
                };
                let Some(idx) = classic_approx_match(&needle, &key_arr.values, true) else {
                    return EvalValue::error(CellError::NA);
                };
                let (r, c) = if is_vert {
                    (rect.top_row + idx as u32, rect.right_col)
                } else {
                    (rect.bottom_row, rect.left_col + idx as u32)
                };
                let v = session.read_cell_at(&area.target, r, c);
                return EvalValue::Scalar(if v.is_empty() {
                    EvalScalar::Number(0.0)
                } else {
                    v
                });
            }
        }
        let arr = match session.to_array(&args[1]) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        };
        if arr.rows >= arr.cols {
            let key_vec: Vec<EvalScalar> = (0..arr.rows).map(|r| arr.get(r, 0).clone()).collect();
            let Some(idx) = classic_approx_match(&needle, &key_vec, true) else {
                return EvalValue::error(CellError::NA);
            };
            let v = arr.get(idx, arr.cols - 1).clone();
            EvalValue::Scalar(if v.is_empty() {
                EvalScalar::Number(0.0)
            } else {
                v
            })
        } else {
            let key_vec: Vec<EvalScalar> = (0..arr.cols).map(|c| arr.get(0, c).clone()).collect();
            let Some(idx) = classic_approx_match(&needle, &key_vec, true) else {
                return EvalValue::error(CellError::NA);
            };
            let v = arr.get(arr.rows - 1, idx).clone();
            EvalValue::Scalar(if v.is_empty() {
                EvalScalar::Number(0.0)
            } else {
                v
            })
        }
    }
}

fn fn_index(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 4 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();

    let area_num = match args.get(3) {
        None | Some(EvalValue::Omitted) => 1usize,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(a) if a >= 1 => match usize::try_from(a) {
                Ok(n) => n,
                Err(_) => return EvalValue::error(CellError::Ref),
            },
            Ok(_) => return EvalValue::error(CellError::Ref),
            Err(e) => return EvalValue::error(e),
        },
    };

    let row_num = match args.get(1) {
        None | Some(EvalValue::Omitted) => 0i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(r) => r,
            Err(e) => return EvalValue::error(e),
        },
    };
    let col_opt = match args.get(2) {
        None => None,
        Some(EvalValue::Omitted) => Some(0i64),
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(c) => Some(c),
            Err(e) => return EvalValue::error(e),
        },
    };

    if row_num < 0 || col_opt.is_some_and(|c| c < 0) {
        return EvalValue::error(CellError::Value);
    }

    // Reference form: returns a `EvalValue::Reference` so `SUM(A1:INDEX(A1:A10, 5))` works!
    if let EvalValue::Reference(rref) = &args[0] {
        let Some(area) = rref.areas.get(area_num - 1) else {
            return EvalValue::error(CellError::Ref);
        };
        let Some(rect) = session.effective_materialized_rect(area) else {
            return EvalValue::error(CellError::Ref);
        };
        let r_span = rect.row_span();
        let c_span = rect.col_span();

        let (eff_r_i64, eff_c_i64) = if args.len() == 2 && r_span == 1 && c_span > 1 {
            // 1D horizontal range `INDEX(A1:E1, 3)` selects the 3rd column!
            (1i64, row_num)
        } else {
            (row_num, col_opt.unwrap_or(1))
        };

        let (Ok(eff_r), Ok(eff_c)) = (u32::try_from(eff_r_i64), u32::try_from(eff_c_i64)) else {
            return EvalValue::error(CellError::Ref);
        };
        if eff_r > r_span || eff_c > c_span {
            return EvalValue::error(CellError::Ref);
        }

        let top_r = if eff_r == 0 {
            rect.top_row
        } else {
            rect.top_row + (eff_r - 1)
        };
        let bot_r = if eff_r == 0 { rect.bottom_row } else { top_r };
        let left_c = if eff_c == 0 {
            rect.left_col
        } else {
            rect.left_col + (eff_c - 1)
        };
        let right_c = if eff_c == 0 { rect.right_col } else { left_c };

        return EvalValue::Reference(ResolvedRef::single(
            area.target.clone(),
            VisualRect {
                top_row: top_r,
                left_col: left_c,
                bottom_row: bot_r,
                right_col: right_c,
            },
            false,
            false,
        ));
    }

    if area_num != 1 {
        return EvalValue::error(CellError::Ref);
    }
    let arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };

    let (eff_r_i64, eff_c_i64) = if args.len() == 2 && arr.rows == 1 && arr.cols > 1 {
        (1i64, row_num)
    } else {
        (row_num, col_opt.unwrap_or(1))
    };
    let (Ok(eff_r), Ok(eff_c)) = (usize::try_from(eff_r_i64), usize::try_from(eff_c_i64)) else {
        return EvalValue::error(CellError::Ref);
    };

    if eff_r > arr.rows || eff_c > arr.cols {
        return EvalValue::error(CellError::Ref);
    }

    match (eff_r, eff_c) {
        (0, 0) => EvalValue::Array(arr),
        (r, 0) => {
            let row_vals: Vec<EvalScalar> =
                (0..arr.cols).map(|c| arr.get(r - 1, c).clone()).collect();
            if arr.cols == 1 {
                EvalValue::Scalar(row_vals.into_iter().next().unwrap())
            } else {
                EvalValue::Array(Array2D::new(1, arr.cols, row_vals))
            }
        }
        (0, c) => {
            let col_vals: Vec<EvalScalar> =
                (0..arr.rows).map(|r| arr.get(r, c - 1).clone()).collect();
            if arr.rows == 1 {
                EvalValue::Scalar(col_vals.into_iter().next().unwrap())
            } else {
                EvalValue::Array(Array2D::new(arr.rows, 1, col_vals))
            }
        }
        (r, c) => EvalValue::Scalar(arr.get(r - 1, c - 1).clone()),
    }
}

fn fn_offset(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 || args.len() > 5 {
        return EvalValue::error(CellError::Value);
    }
    let EvalValue::Reference(rref) = &args[0] else {
        return EvalValue::error(CellError::Value);
    };
    if rref.areas.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let area = &rref.areas[0];
    let date1904 = session.date1904();

    let d_rows = match session.to_scalar(&args[1]).to_i64_trunc(date1904) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let d_cols = match session.to_scalar(&args[2]).to_i64_trunc(date1904) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let height = match args.get(3) {
        None | Some(EvalValue::Omitted) => area.rect.row_span() as i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(h) => h,
            Err(e) => return EvalValue::error(e),
        },
    };
    let width = match args.get(4) {
        None | Some(EvalValue::Omitted) => area.rect.col_span() as i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(w) => w,
            Err(e) => return EvalValue::error(e),
        },
    };

    if height <= 0 || width <= 0 {
        return EvalValue::error(CellError::Ref);
    }
    let new_top = (area.rect.top_row as i64) + d_rows;
    let new_left = (area.rect.left_col as i64) + d_cols;
    let new_bot = new_top + height - 1;
    let new_right = new_left + width - 1;

    if new_top < 0
        || new_left < 0
        || new_bot >= EXCEL_MAX_ROWS as i64
        || new_right >= EXCEL_MAX_COLS as i64
    {
        return EvalValue::error(CellError::Ref);
    }

    let rect = VisualRect {
        top_row: new_top as u32,
        left_col: new_left as u32,
        bottom_row: new_bot as u32,
        right_col: new_right as u32,
    };

    if let SheetTarget::Local(sid) = area.target {
        session.dynamic_deps.push(DynamicDep { sheet: sid, rect });
    }

    EvalValue::Reference(ResolvedRef::single(area.target.clone(), rect, false, false))
}

fn fn_indirect(
    session: &mut EvalSession<'_>,
    owner_sheet: SheetId,
    args: &[EvalValue],
) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::error(CellError::Value);
    }
    let ref_text = match session.to_scalar(&args[0]).to_text(session.culture) {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };
    let a1_style = match args.get(1) {
        None | Some(EvalValue::Omitted) => true,
        Some(v) => match session.to_scalar(v).to_bool() {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };

    let trimmed = ref_text.trim();
    if trimmed.is_empty() {
        return EvalValue::error(CellError::Ref);
    }

    if !a1_style {
        return eval_indirect_r1c1(session, owner_sheet, trimmed);
    }

    // Parse as an A1 reference or DefinedName expression!
    let Ok(parsed) = parse_formula(session.wb, owner_sheet, trimmed) else {
        return EvalValue::error(CellError::Ref);
    };
    // Only allow reference-producing ASTs in `INDIRECT` (not arbitrary arithmetic like `"1+2"`)!
    if !matches!(
        parsed,
        ExprAst::CellRef(_) | ExprAst::RangeRef(_) | ExprAst::NameRef(_)
    ) {
        return EvalValue::error(CellError::Ref);
    }

    let empty_env = std::sync::Arc::clone(&session.empty_env);
    let val = session.eval_expr(owner_sheet, &parsed, &empty_env);
    match val {
        EvalValue::Reference(rref) => {
            for area in &rref.areas {
                if let SheetTarget::Local(sid) = area.target {
                    session.dynamic_deps.push(DynamicDep {
                        sheet: sid,
                        rect: area.rect,
                    });
                }
            }
            EvalValue::Reference(rref)
        }
        EvalValue::Scalar(EvalScalar::Error(CellError::Spill)) => {
            EvalValue::error(CellError::Spill)
        }
        EvalValue::Scalar(EvalScalar::Error(_)) => EvalValue::error(CellError::Ref),
        other => other,
    }
}

fn eval_indirect_r1c1(
    session: &mut EvalSession<'_>,
    owner_sheet: SheetId,
    raw: &str,
) -> EvalValue {
    let (target, coord_part) = if let Some(bang_idx) = raw.rfind('!') {
        let sh_part = &raw[..bang_idx];
        let rest = &raw[bang_idx + 1..];
        let Some(unquoted) = rspreadsheet_model::unquote_sheet_name(sh_part) else {
            return EvalValue::error(CellError::Ref);
        };
        let bound = if let Some(sid) = session.wb.sheet_id_by_name(&unquoted) {
            crate::ast::BoundSheet::Local(sid)
        } else {
            crate::ast::BoundSheet::Named(unquoted.into_boxed_str())
        };
        let Some(tgt) = session.resolve_bound_sheet(owner_sheet, &bound) else {
            return EvalValue::error(CellError::Ref);
        };
        (tgt, rest)
    } else {
        (SheetTarget::Local(owner_sheet), raw)
    };

    let caller_pos = session.wb.sheet(session.caller.sheet).and_then(|s| {
        Some((
            s.rows.index_of(session.caller.row)?,
            s.cols.index_of(session.caller.col)?,
        ))
    });

    let rect = if let Some((lhs, rhs)) = coord_part.split_once(':') {
        let Some((r1, c1)) = parse_single_r1c1(lhs, caller_pos) else {
            return EvalValue::error(CellError::Ref);
        };
        let Some((r2, c2)) = parse_single_r1c1(rhs, caller_pos) else {
            return EvalValue::error(CellError::Ref);
        };
        VisualRect::normalized(r1, c1, r2, c2)
    } else {
        let Some((r, c)) = parse_single_r1c1(coord_part, caller_pos) else {
            return EvalValue::error(CellError::Ref);
        };
        VisualRect {
            top_row: r,
            left_col: c,
            bottom_row: r,
            right_col: c,
        }
    };

    if let SheetTarget::Local(sid) = target {
        session.dynamic_deps.push(DynamicDep { sheet: sid, rect });
    }
    EvalValue::Reference(ResolvedRef::single(target, rect, false, false))
}

fn parse_single_r1c1(token: &str, caller: Option<(u32, u32)>) -> Option<(u32, u32)> {
    let t = token.trim();
    let bytes = t.as_bytes();
    if bytes.is_empty() || !matches!(bytes[0], b'R' | b'r') {
        return None;
    }
    // Locate 'C'/'c' outside `[...]`
    let mut in_br = false;
    let mut c_pos = None;
    for (i, &b) in bytes.iter().enumerate().skip(1) {
        if b == b'[' {
            in_br = true;
        } else if b == b']' {
            in_br = false;
        } else if !in_br && matches!(b, b'C' | b'c') {
            c_pos = Some(i);
            break;
        }
    }
    let cp = c_pos?;
    let r_spec = &t[1..cp];
    let c_spec = &t[cp + 1..];
    let r = resolve_r1c1_axis(r_spec, caller.map(|p| p.0), EXCEL_MAX_ROWS)?;
    let c = resolve_r1c1_axis(c_spec, caller.map(|p| p.1), EXCEL_MAX_COLS)?;
    Some((r, c))
}

fn resolve_r1c1_axis(spec: &str, caller_idx: Option<u32>, max_limit: u32) -> Option<u32> {
    if spec.is_empty() {
        return caller_idx;
    }
    if let Some(rel) = spec.strip_prefix('[').and_then(|s| s.strip_suffix(']')) {
        let delta: i64 = rel.parse().ok()?;
        let base = caller_idx? as i64;
        let res = base + delta;
        if res >= 0 && res < max_limit as i64 {
            Some(res as u32)
        } else {
            None
        }
    } else {
        let one_based: u32 = spec.parse().ok()?;
        let idx = one_based.checked_sub(1)?;
        if idx < max_limit {
            Some(idx)
        } else {
            None
        }
    }
}

fn fn_row_or_col(session: &mut EvalSession<'_>, args: &[EvalValue], is_row: bool) -> EvalValue {
    if args.len() > 1 {
        return EvalValue::error(CellError::Value);
    }
    if args.is_empty() || args[0].is_omitted() {
        let Some(sheet) = session.wb.sheet(session.caller.sheet) else {
            return EvalValue::error(CellError::Ref);
        };
        let idx_opt = if is_row {
            sheet.rows.index_of(session.caller.row)
        } else {
            sheet.cols.index_of(session.caller.col)
        };
        return match idx_opt {
            Some(i) => EvalValue::number((i + 1) as f64),
            None => EvalValue::error(CellError::Ref),
        };
    }

    if let EvalValue::Scalar(EvalScalar::Error(e)) = args[0] {
        return EvalValue::error(e);
    }
    let EvalValue::Reference(rref) = &args[0] else {
        return EvalValue::error(CellError::Value);
    };
    if rref.areas.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let area = &rref.areas[0];
    let rect = area.rect;
    if is_row {
        let span = rect.row_span() as usize;
        if span == 1 {
            EvalValue::number((rect.top_row + 1) as f64)
        } else {
            if span > 1_048_576 {
                return EvalValue::error(CellError::Num);
            }
            let vals: Vec<EvalScalar> = (rect.top_row..=rect.bottom_row)
                .map(|r| EvalScalar::Number((r + 1) as f64))
                .collect();
            EvalValue::Array(Array2D::new(span, 1, vals))
        }
    } else {
        let span = rect.col_span() as usize;
        if span == 1 {
            EvalValue::number((rect.left_col + 1) as f64)
        } else {
            let vals: Vec<EvalScalar> = (rect.left_col..=rect.right_col)
                .map(|c| EvalScalar::Number((c + 1) as f64))
                .collect();
            EvalValue::Array(Array2D::new(1, span, vals))
        }
    }
}

fn fn_rows_or_cols(_session: &mut EvalSession<'_>, args: &[EvalValue], is_rows: bool) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    match &args[0] {
        EvalValue::Scalar(EvalScalar::Error(e)) => EvalValue::error(*e),
        EvalValue::Scalar(_) | EvalValue::Omitted => EvalValue::number(1.0),
        EvalValue::Array(arr) => {
            EvalValue::number(if is_rows { arr.rows } else { arr.cols } as f64)
        }
        EvalValue::Reference(rref) => {
            if rref.areas.len() != 1 {
                return EvalValue::error(CellError::Ref);
            }
            let rect = rref.areas[0].rect;
            let count = if is_rows {
                rect.row_span()
            } else {
                rect.col_span()
            };
            EvalValue::number(count as f64)
        }
        EvalValue::Callable(_) => EvalValue::error(CellError::Calc),
    }
}

fn fn_address(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 5 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let row_1 = match session.to_scalar(&args[0]).to_i64_trunc(date1904) {
        Ok(r) => r,
        Err(e) => return EvalValue::error(e),
    };
    let col_1 = match session.to_scalar(&args[1]).to_i64_trunc(date1904) {
        Ok(c) => c,
        Err(e) => return EvalValue::error(e),
    };
    if row_1 < 1
        || row_1 > EXCEL_MAX_ROWS as i64
        || col_1 < 1
        || col_1 > EXCEL_MAX_COLS as i64
    {
        return EvalValue::error(CellError::Value);
    }
    let abs_num = match args.get(2) {
        None | Some(EvalValue::Omitted) => 1,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(a) if (1..=4).contains(&a) => a,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };
    let a1_style = match args.get(3) {
        None | Some(EvalValue::Omitted) => true,
        Some(v) => match session.to_scalar(v).to_bool() {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };
    let sheet_text = match args.get(4) {
        None | Some(EvalValue::Omitted) => None,
        Some(v) => match session.to_scalar(v).to_text(session.culture) {
            Ok(s) if !s.is_empty() => Some(s),
            Ok(_) => None,
            Err(e) => return EvalValue::error(e),
        },
    };

    let (abs_row, abs_col) = match abs_num {
        1 => (true, true),
        2 => (true, false),
        3 => (false, true),
        4 => (false, false),
        _ => unreachable!(),
    };

    let coord_str = if a1_style {
        format_a1((row_1 - 1) as u32, (col_1 - 1) as u32, abs_row, abs_col)
    } else {
        let r_part = if abs_row {
            format!("R{row_1}")
        } else {
            format!("R[{row_1}]")
        };
        let c_part = if abs_col {
            format!("C{col_1}")
        } else {
            format!("C[{col_1}]")
        };
        let _ = col_index_to_letters;
        format!("{r_part}{c_part}")
    };

    let full = match sheet_text {
        Some(sh) => format!("{}!{coord_str}", quote_sheet_name(&sh)),
        None => coord_str,
    };
    EvalValue::text(full)
}

fn fn_transpose(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let mut out = Vec::with_capacity(arr.rows * arr.cols);
    for c in 0..arr.cols {
        for r in 0..arr.rows {
            let v = arr.get(r, c).clone();
            out.push(if v.is_empty() {
                EvalScalar::Number(0.0)
            } else {
                v
            });
        }
    }
    EvalValue::Array(Array2D::new(arr.cols, arr.rows, out))
}

fn fn_areas(args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    match &args[0] {
        EvalValue::Scalar(EvalScalar::Error(e)) => EvalValue::error(*e),
        EvalValue::Reference(rref) => EvalValue::number(rref.area_count() as f64),
        _ => EvalValue::error(CellError::Value),
    }
}

fn fn_sheet(session: &mut EvalSession<'_>, owner_sheet: SheetId, args: &[EvalValue]) -> EvalValue {
    if args.len() > 1 {
        return EvalValue::error(CellError::Value);
    }
    if args.is_empty() || args[0].is_omitted() {
        return match session.wb.sheets.iter().position(|s| s.id == owner_sheet) {
            Some(pos) => EvalValue::number((pos + 1) as f64),
            None => EvalValue::error(CellError::NA),
        };
    }
    if let EvalValue::Reference(rref) = &args[0] {
        if let Some(ResolvedArea {
            target: SheetTarget::Local(sid),
            ..
        }) = rref.first_area()
        {
            if let Some(pos) = session.wb.sheets.iter().position(|s| s.id == *sid) {
                return EvalValue::number((pos + 1) as f64);
            }
        }
        return EvalValue::error(CellError::NA);
    }
    let sc = session.to_scalar(&args[0]);
    match sc.to_text(session.culture) {
        Ok(name) => match session
            .wb
            .sheets
            .iter()
            .position(|s| excel_names_eq_ignore_case(&s.name, &name))
        {
            Some(pos) => EvalValue::number((pos + 1) as f64),
            None => EvalValue::error(CellError::NA),
        },
        Err(e) => EvalValue::error(e),
    }
}

fn fn_sheets(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() > 1 {
        return EvalValue::error(CellError::Value);
    }
    if args.is_empty() || args[0].is_omitted() {
        EvalValue::number(session.wb.sheets.len() as f64)
    } else if matches!(args[0], EvalValue::Reference(_)) {
        EvalValue::number(1.0)
    } else {
        EvalValue::error(CellError::Value)
    }
}

fn fn_hyperlink(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::error(CellError::Value);
    }
    let target = if args.len() == 2 && !args[1].is_omitted() {
        &args[1]
    } else {
        &args[0]
    };
    EvalValue::Scalar(session.to_scalar(target))
}

fn fn_anchorarray(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    if let EvalValue::Scalar(EvalScalar::Error(e)) = &args[0] {
        return EvalValue::error(*e);
    }
    let EvalValue::Reference(rref) = &args[0] else {
        return EvalValue::error(CellError::Ref);
    };
    let Some(area) = rref.first_area() else {
        return EvalValue::error(CellError::Ref);
    };
    let SheetTarget::Local(sid) = area.target else {
        return EvalValue::error(CellError::Ref);
    };
    let Some(sheet) = session.wb.sheet(sid) else {
        return EvalValue::error(CellError::Ref);
    };
    let Some((rid, cid)) = sheet.cell_ids_at(area.rect.top_row, area.rect.left_col) else {
        return EvalValue::error(CellError::Ref);
    };
    let anchor = CellCoord::new(sid, rid, cid);
    session.spill_deps.push(anchor);
    if session.active_cells.contains(&anchor) {
        session.record_cycle_hit(anchor);
        return EvalValue::error(CellError::Calc);
    }
    if let Some(rect) = session.graph.active_spill_rect_for_eval(session.wb, anchor) {
        return EvalValue::Reference(ResolvedRef::single(
            SheetTarget::Local(sid),
            rect,
            false,
            false,
        ));
    }
    let anchor_val = session.read_cell_at(
        &SheetTarget::Local(sid),
        area.rect.top_row,
        area.rect.left_col,
    );
    if anchor_val == EvalScalar::Error(CellError::Spill) {
        return EvalValue::error(CellError::Spill);
    }
    EvalValue::error(CellError::Ref)
}

fn fn_single(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    match &args[0] {
        EvalValue::Omitted => EvalValue::Scalar(EvalScalar::Empty),
        EvalValue::Scalar(s) => EvalValue::Scalar(s.clone()),
        EvalValue::Callable(_) => EvalValue::error(CellError::Calc),
        EvalValue::Array(arr) => EvalValue::Scalar(arr.get(0, 0).clone()),
        EvalValue::Reference(rref) => {
            if rref.areas.len() != 1 {
                EvalValue::error(CellError::Value)
            } else {
                EvalValue::Scalar(session.implicit_intersect_area(&rref.areas[0]))
            }
        }
    }
}
