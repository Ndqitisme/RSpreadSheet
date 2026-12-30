//! Module 1: Lookup & Reference Functions (`XLOOKUP`, `XMATCH`, `VLOOKUP`, `HLOOKUP`, `LOOKUP`,
//! `INDEX`, `MATCH`, `OFFSET`, `INDIRECT`, `CHOOSE`, `ROW`, `COLUMN`, `ROWS`, `COLUMNS`,
//! `ADDRESS`, `TRANSPOSE`, `AREAS`, `FORMULATEXT`, `SHEET`, `SHEETS`, `HYPERLINK`, `ANCHORARRAY`).

use std::cmp::Ordering;

use rspreadsheet_locale::{NumberCulture, format_number_as_text};
use rspreadsheet_model::{
    CellCoord, CellError, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, SheetId, VisualRect,
    excel_names_eq_ignore_case, format_a1, quote_sheet_name,
};

use crate::ast::{BuiltinOrLambda, ExprAst, FormulaDialect};
use crate::criteria::WildcardMatcher;
use crate::eval::{DynamicDep, EvalSession, MAX_ARRAY_CELLS};
use crate::functions::text_regex::compile_cached_regex;
use crate::parser::parse_formula;
use crate::value::{
    Array2D, EvalScalar, EvalValue, ResolvedArea, ResolvedRef, SheetTarget, excel_scalar_cmp,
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

/// `#VALUE!` for unknown modes, and for a binary search combined with wildcards or a regular expression.
fn check_search_modes(match_mode: i64, search_mode: i64) -> Result<(), CellError> {
    let known = matches!(match_mode, -1..=3) && matches!(search_mode, -2 | -1 | 1 | 2);
    if known && !(match_mode >= 2 && search_mode.abs() == 2) {
        Ok(())
    } else {
        Err(CellError::Value)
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
    check_search_modes(match_mode, search_mode)?;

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

    // Binary search (`search_mode == 2` ascending, `search_mode == -2` descending) over the total
    // order of [`lookup_cmp`]. Of equal keys Excel answers the first in ascending data and the last in
    // descending data, whether they equal the needle or are its next smaller / larger neighbour.
    if search_mode == 2 {
        let at = partition_index(vec.len(), |i| lookup_cmp(&vec[i], needle) == Ordering::Less);
        if at < vec.len() && lookup_cmp(&vec[at], needle) == Ordering::Equal {
            return Ok(Some(at));
        }
        return Ok(match match_mode {
            -1 => at.checked_sub(1),
            1 => Some(at).filter(|&i| i < vec.len()),
            _ => None,
        });
    }
    if search_mode == -2 {
        let after = partition_index(vec.len(), |i| lookup_cmp(&vec[i], needle) != Ordering::Less);
        let last = after.checked_sub(1);
        if last.is_some_and(|i| lookup_cmp(&vec[i], needle) == Ordering::Equal) {
            return Ok(last);
        }
        return Ok(match match_mode {
            -1 => Some(after).filter(|&i| i < vec.len()),
            1 => last,
            _ => None,
        });
    }

    Ok(linear_search_1d(needle, vec, match_mode, search_mode == -1))
}

/// First index in `0..len` for which `goes_right` is false.
fn partition_index(len: usize, goes_right: impl Fn(usize) -> bool) -> usize {
    let (mut lo, mut hi) = (0usize, len);
    while lo < hi {
        let mid = lo + (hi - lo) / 2;
        if goes_right(mid) {
            lo = mid + 1;
        } else {
            hi = mid;
        }
    }
    lo
}

/// Order in which `XLOOKUP` / `XMATCH` rank a key against the needle: number < text < boolean < error
/// < blank. "Next larger" and "next smaller" cross types, so `XMATCH("z", {1,2}, -1)` answers `2`.
fn lookup_cmp(item: &EvalScalar, needle: &EvalScalar) -> Ordering {
    fn rank(v: &EvalScalar) -> u8 {
        match v {
            EvalScalar::Number(_) => 0,
            EvalScalar::Text(_) => 1,
            EvalScalar::Bool(_) => 2,
            EvalScalar::Error(_) => 3,
            EvalScalar::Empty => 4,
        }
    }
    rank(item)
        .cmp(&rank(needle))
        .then_with(|| excel_scalar_cmp(item, needle).unwrap_or(Ordering::Equal))
}

fn linear_search_1d(
    needle: &EvalScalar,
    vec: &[EvalScalar],
    match_mode: i64,
    from_end: bool,
) -> Option<usize> {
    let wanted = match match_mode {
        -1 => Some(Ordering::Less),
        1 => Some(Ordering::Greater),
        _ => None,
    };
    let mut best: Option<usize> = None;
    for step in 0..vec.len() {
        let idx = if from_end { vec.len() - 1 - step } else { step };
        let ord = lookup_cmp(&vec[idx], needle);
        if ord == Ordering::Equal {
            return Some(idx);
        }
        // Keep the closest neighbour; on ties the one met first in search direction.
        if wanted == Some(ord)
            && best.map_or(true, |b| lookup_cmp(&vec[idx], &vec[b]) == ord.reverse())
        {
            best = Some(idx);
        }
    }
    best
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

/// The row or column of keys a lookup function searches.
///
/// Keys on the sheet are read only when a search needs them: exact searches go through the
/// per-pass hash index of [`EvalSession::lookup_exact_in_local_1d`].
struct LookupKeys {
    area: Option<(SheetTarget, VisualRect)>,
    values: Option<Vec<EvalScalar>>,
    is_vertical: bool,
    /// Number of keys including the cells of `A:A` / `1:1` past the used area, which are not read.
    len: usize,
    /// Number of keys up to the used area.
    read_len: usize,
}

impl LookupKeys {
    fn on_sheet(target: &SheetTarget, used: VisualRect, full: VisualRect, is_vertical: bool) -> Self {
        let span = |r: VisualRect| if is_vertical { r.row_span() } else { r.col_span() } as usize;
        Self {
            area: Some((target.clone(), used)),
            values: None,
            is_vertical,
            len: span(full),
            read_len: span(used),
        }
    }

    fn in_memory(values: Vec<EvalScalar>, is_vertical: bool) -> Self {
        Self {
            area: None,
            is_vertical,
            len: values.len(),
            read_len: values.len(),
            values: Some(values),
        }
    }

    /// `lookup_array` argument; `not_a_vector` is the function's error for a 2D one.
    fn from_arg(
        session: &mut EvalSession<'_>,
        arg: &EvalValue,
        not_a_vector: CellError,
    ) -> Result<Self, CellError> {
        match LookupTable::from_arg(session, arg)? {
            LookupTable::Sheet { target, used, full } => {
                let is_vertical = if full.col_span() == 1 {
                    true
                } else if full.row_span() == 1 {
                    false
                } else {
                    return Err(not_a_vector);
                };
                Ok(Self::on_sheet(&target, used, full, is_vertical))
            }
            LookupTable::Memory(arr) => {
                let (values, is_vertical) = extract_1d_vector(&arr).map_err(|_| not_a_vector)?;
                Ok(Self::in_memory(values, is_vertical))
            }
        }
    }

    fn values(&mut self, session: &mut EvalSession<'_>) -> Result<&[EvalScalar], CellError> {
        if self.values.is_none() {
            let mut read = match &self.area {
                Some((target, rect)) => {
                    let area = ResolvedArea {
                        target: target.clone(),
                        rect: *rect,
                        whole_row_span: false,
                        whole_col_span: false,
                    };
                    session.materialize_area(&area)?.values
                }
                None => Vec::new(),
            };
            if self.len > self.read_len {
                // One blank stands for all the cells below the used area of the sheet.
                read.push(EvalScalar::Empty);
            }
            self.values = Some(read);
        }
        Ok(self.values.as_deref().unwrap_or(&[]))
    }

    /// `XLOOKUP` / `XMATCH` search (see [`search_vector_1d`]).
    fn find(
        &mut self,
        session: &mut EvalSession<'_>,
        needle: &EvalScalar,
        match_mode: i64,
        search_mode: i64,
    ) -> Result<Option<usize>, CellError> {
        let runs_past_used_area = self.len > self.read_len;
        if match_mode == 0
            && matches!(search_mode, 1 | -1)
            && !(runs_past_used_area && needle.is_empty())
        {
            if let Some((SheetTarget::Local(sid), rect)) = self.area {
                if let Some(res) = session.lookup_exact_in_local_1d(
                    sid,
                    rect,
                    self.is_vertical,
                    needle,
                    search_mode == -1,
                ) {
                    return res;
                }
            }
        }
        let culture = *session.culture;
        let hit = search_vector_1d(needle, self.values(session)?, match_mode, search_mode, &culture)?;
        if runs_past_used_area && search_mode < 0 && hit == Some(self.read_len) {
            return Ok(Some(self.len - 1));
        }
        Ok(hit)
    }

    /// `MATCH` / `VLOOKUP` / `HLOOKUP` / `LOOKUP` search: `match_type` as in `MATCH`. A blank lookup
    /// value counts as `0` here, and an exact search for text honors `*` and `?`.
    fn find_classic(
        &mut self,
        session: &mut EvalSession<'_>,
        needle: &EvalScalar,
        match_type: i64,
    ) -> Result<Option<usize>, CellError> {
        let zero = EvalScalar::Number(0.0);
        let needle = if needle.is_empty() { &zero } else { needle };
        if let Some(e) = needle.as_error() {
            return Err(e);
        }
        if match_type == 0 {
            let mode = if has_wildcard_chars(needle) { 2 } else { 0 };
            return self.find(session, needle, mode, 1);
        }
        let keys = self.values(session)?;
        Ok(classic_approx_match(needle, keys, match_type > 0))
    }
}

/// A 2D lookup or return argument. Results are read cell by cell, so a table on the sheet is never
/// copied as a whole.
enum LookupTable {
    Sheet {
        target: SheetTarget,
        /// `full` without the rows / columns of `A:C` / `1:3` past the used area.
        used: VisualRect,
        full: VisualRect,
    },
    Memory(Array2D),
}

impl LookupTable {
    fn from_arg(session: &mut EvalSession<'_>, arg: &EvalValue) -> Result<Self, CellError> {
        match arg {
            EvalValue::Reference(rref) if rref.areas.len() == 1 => {
                let area = &rref.areas[0];
                let used = session
                    .effective_materialized_rect(area)
                    .ok_or(CellError::Ref)?;
                if session.record_active_cycles_in_area(&area.target, used) {
                    return Err(CellError::Calc);
                }
                Ok(Self::Sheet {
                    target: area.target.clone(),
                    used,
                    full: area.rect,
                })
            }
            EvalValue::Scalar(EvalScalar::Error(e)) => Err(*e),
            other => Ok(Self::Memory(session.to_array(other)?)),
        }
    }

    fn rows(&self) -> usize {
        match self {
            Self::Sheet { full, .. } => full.row_span() as usize,
            Self::Memory(arr) => arr.rows,
        }
    }

    fn cols(&self) -> usize {
        match self {
            Self::Sheet { full, .. } => full.col_span() as usize,
            Self::Memory(arr) => arr.cols,
        }
    }

    /// Whether the table has one row (`by_row`) or column per key. Two whole columns pair up even when
    /// one of them already lost the cells past the used area in a calculation (`A:A&B:B`).
    fn pairs_with(&self, keys: &LookupKeys) -> bool {
        let (full, used) = match (self, keys.is_vertical) {
            (Self::Sheet { full, used, .. }, true) => (full.row_span(), used.row_span()),
            (Self::Sheet { full, used, .. }, false) => (full.col_span(), used.col_span()),
            (Self::Memory(arr), true) => (arr.rows as u32, arr.rows as u32),
            (Self::Memory(arr), false) => (arr.cols as u32, arr.cols as u32),
        };
        full as usize == keys.len || used as usize == keys.read_len
    }

    fn cell(&self, session: &mut EvalSession<'_>, r: usize, c: usize) -> EvalScalar {
        match self {
            Self::Sheet { target, full, .. } => {
                session.read_cell_at(target, full.top_row + r as u32, full.left_col + c as u32)
            }
            Self::Memory(arr) => arr.get(r, c).clone(),
        }
    }

    /// Row `idx` (`by_row`) or column `idx`; on the sheet a reference, so that
    /// `XLOOKUP(...):XLOOKUP(...)` spans a range.
    fn line(&self, idx: usize, by_row: bool) -> EvalValue {
        match self {
            Self::Sheet { target, used, full } => {
                let mut rect = *used;
                if by_row {
                    rect.top_row = full.top_row + idx as u32;
                    rect.bottom_row = rect.top_row;
                } else {
                    rect.left_col = full.left_col + idx as u32;
                    rect.right_col = rect.left_col;
                }
                EvalValue::Reference(ResolvedRef::single(target.clone(), rect, false, false))
            }
            Self::Memory(arr) => {
                let (rows, cols) = if by_row { (1, arr.cols) } else { (arr.rows, 1) };
                let line: Vec<EvalScalar> = (0..rows * cols)
                    .map(|k| if by_row { arr.get(idx, k) } else { arr.get(k, idx) }.clone())
                    .collect();
                one_cell_or_array(rows, cols, line)
            }
        }
    }

    /// Cells of one result line: the columns of a row (`by_row`) or the rows of a column.
    fn line_len(&self, by_row: bool) -> usize {
        match (self, by_row) {
            (Self::Sheet { used, .. }, true) => used.col_span() as usize,
            (Self::Sheet { used, .. }, false) => used.row_span() as usize,
            (Self::Memory(arr), true) => arr.cols,
            (Self::Memory(arr), false) => arr.rows,
        }
    }

    /// First column (`is_vertical`) or first row as search keys.
    fn edge_keys(&self, is_vertical: bool) -> LookupKeys {
        match self {
            Self::Sheet { target, used, full } => {
                let edge = |mut r: VisualRect| {
                    if is_vertical {
                        r.right_col = r.left_col;
                    } else {
                        r.bottom_row = r.top_row;
                    }
                    r
                };
                LookupKeys::on_sheet(target, edge(*used), edge(*full), is_vertical)
            }
            Self::Memory(arr) => {
                let keys = if is_vertical {
                    (0..arr.rows).map(|r| arr.get(r, 0).clone()).collect()
                } else {
                    (0..arr.cols).map(|c| arr.get(0, c).clone()).collect()
                };
                LookupKeys::in_memory(keys, is_vertical)
            }
        }
    }
}

fn one_cell_or_array(rows: usize, cols: usize, mut values: Vec<EvalScalar>) -> EvalValue {
    if rows == 1 && cols == 1 {
        EvalValue::Scalar(values.pop().unwrap_or_default())
    } else {
        EvalValue::Array(Array2D::new(rows, cols, values))
    }
}

/// Calls `f` once per pair of scalars from two scalar arguments, spilling when either is an array.
fn lift_args<F>(session: &mut EvalSession<'_>, a: &EvalValue, b: &EvalValue, mut f: F) -> EvalValue
where
    F: FnMut(&mut EvalSession<'_>, &EvalScalar, &EvalScalar) -> EvalScalar,
{
    let one_a = session.try_as_legacy_or_fast_scalar(a);
    let one_b = session.try_as_legacy_or_fast_scalar(b);
    if let (Some(a), Some(b)) = (&one_a, &one_b) {
        return EvalValue::Scalar(f(session, a, b));
    }
    let mut operand = |one: Option<EvalScalar>, v: &EvalValue| match one {
        Some(sc) => Ok(Array2D::single(sc)),
        None => session.to_array(v),
    };
    let (a, b) = match (operand(one_a, a), operand(one_b, b)) {
        (Ok(a), Ok(b)) => (a, b),
        (Err(e), _) | (_, Err(e)) => return EvalValue::error(e),
    };
    let (rows, cols) = (a.rows.max(b.rows), a.cols.max(b.cols));
    if rows.saturating_mul(cols) > MAX_ARRAY_CELLS {
        return EvalValue::error(CellError::Num);
    }
    let mut out = Vec::with_capacity(rows * cols);
    for r in 0..rows {
        for c in 0..cols {
            out.push(f(session, &a.get_broadcast(r, c), &b.get_broadcast(r, c)));
        }
    }
    one_cell_or_array(rows, cols, out)
}

/// Whole-number option of a lookup function; `default` when the argument is left out or blank.
fn int_option(
    session: &mut EvalSession<'_>,
    arg: Option<&EvalValue>,
    default: i64,
) -> Result<i64, CellError> {
    match arg {
        None | Some(EvalValue::Omitted) => Ok(default),
        Some(v) => session.to_scalar(v).to_i64_trunc(session.date1904()),
    }
}

/// Position (1-based) or `#N/A` as a cell value.
fn position_scalar(hit: Result<Option<usize>, CellError>) -> EvalScalar {
    match hit {
        Ok(Some(idx)) => EvalScalar::Number((idx + 1) as f64),
        Ok(None) => EvalScalar::Error(CellError::NA),
        Err(e) => EvalScalar::Error(e),
    }
}

fn fn_xmatch(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 4 {
        return EvalValue::error(CellError::Value);
    }
    let mut keys = match LookupKeys::from_arg(session, &args[1], CellError::Value) {
        Ok(k) => k,
        Err(e) => return EvalValue::error(e),
    };
    let match_mode = match int_option(session, args.get(2), 0) {
        Ok(m) => m,
        Err(e) => return EvalValue::error(e),
    };
    let search_mode = match int_option(session, args.get(3), 1) {
        Ok(m) => m,
        Err(e) => return EvalValue::error(e),
    };
    if let Err(e) = check_search_modes(match_mode, search_mode) {
        return EvalValue::error(e);
    }
    lift_args(session, &args[0], &EvalValue::Omitted, |sess, needle, _| {
        position_scalar(keys.find(sess, needle, match_mode, search_mode))
    })
}

fn fn_xlookup(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    match xlookup(session, args) {
        Ok(v) => v,
        Err(e) => EvalValue::error(e),
    }
}

fn xlookup(session: &mut EvalSession<'_>, args: &[EvalValue]) -> Result<EvalValue, CellError> {
    if args.len() < 3 || args.len() > 6 {
        return Err(CellError::Value);
    }
    if let EvalValue::Scalar(EvalScalar::Error(e)) = args[0] {
        return Err(e);
    }
    let mut keys = LookupKeys::from_arg(session, &args[1], CellError::Value)?;
    let returns = LookupTable::from_arg(session, &args[2])?;
    if !returns.pairs_with(&keys) {
        return Err(CellError::Value);
    }
    let match_mode = int_option(session, args.get(4), 0)?;
    let search_mode = int_option(session, args.get(5), 1)?;
    check_search_modes(match_mode, search_mode)?;
    let not_found = match args.get(3) {
        None | Some(EvalValue::Omitted) => EvalValue::error(CellError::NA),
        Some(v) => v.clone(),
    };
    let by_row = keys.is_vertical;

    let needles = match session.try_as_legacy_or_fast_scalar(&args[0]) {
        Some(needle) => Array2D::single(needle),
        None => session.to_array(&args[0])?,
    };
    if needles.is_single() {
        let hit = keys.find(session, needles.get(0, 0), match_mode, search_mode)?;
        return Ok(hit.map_or(not_found, |idx| returns.line(idx, by_row)));
    }

    let line_len = returns.line_len(by_row);
    if line_len == 1 {
        // One result per lookup value, in the shape of the lookup values.
        let not_found = session.to_scalar(&not_found);
        let mut out = Vec::with_capacity(needles.values.len());
        for needle in &needles.values {
            out.push(match keys.find(session, needle, match_mode, search_mode) {
                Ok(Some(idx)) if by_row => returns.cell(session, idx, 0),
                Ok(Some(idx)) => returns.cell(session, 0, idx),
                Ok(None) => not_found.clone(),
                Err(e) => EvalScalar::Error(e),
            });
        }
        return Ok(EvalValue::Array(Array2D::new(needles.rows, needles.cols, out)));
    }

    // One line of results per lookup value, which works out for a list of lookup values only.
    if needles.rows > 1 && needles.cols > 1 {
        return Err(CellError::Value);
    }
    let not_found = session.to_array(&not_found)?;
    let count = needles.values.len();
    let (rows, cols) = if by_row { (count, line_len) } else { (line_len, count) };
    if rows.saturating_mul(cols) > MAX_ARRAY_CELLS {
        return Err(CellError::Num);
    }
    let mut out = Array2D::filled(rows, cols, EvalScalar::Empty);
    for (n, needle) in needles.values.iter().enumerate() {
        let hit = keys.find(session, needle, match_mode, search_mode);
        for k in 0..line_len {
            let val = match hit {
                Ok(Some(idx)) if by_row => returns.cell(session, idx, k),
                Ok(Some(idx)) => returns.cell(session, k, idx),
                Ok(None) if by_row => not_found.get_broadcast(0, k),
                Ok(None) => not_found.get_broadcast(k, 0),
                Err(e) => EvalScalar::Error(e),
            };
            if by_row {
                out.set(n, k, val);
            } else {
                out.set(k, n, val);
            }
        }
    }
    Ok(EvalValue::Array(out))
}

fn fn_match(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let mut keys = match LookupKeys::from_arg(session, &args[1], CellError::NA) {
        Ok(k) => k,
        Err(e) => return EvalValue::error(e),
    };
    // `MATCH(x, r)` searches sorted data; the empty slot of `MATCH(x, r, )` is the number 0.
    let default_type = EvalValue::number(1.0);
    let match_type = args.get(2).unwrap_or(&default_type);
    lift_args(session, &args[0], match_type, |sess, needle, match_type| {
        if let Some(e) = needle.as_error() {
            return EvalScalar::Error(e);
        }
        match match_type.to_i64_trunc(sess.date1904()) {
            Ok(m) => position_scalar(keys.find_classic(sess, needle, m)),
            Err(e) => EvalScalar::Error(e),
        }
    })
}

/// The sorted search behind `MATCH(..., 1)`, `MATCH(..., -1)`, `VLOOKUP`, `HLOOKUP` and `LOOKUP`.
///
/// Reproduces Excel's probe order, because its answer on unsorted data (`LOOKUP(2, 1/(...), ...)`)
/// depends on it: the middle rounds down, and a middle cell that is blank or of another type than the
/// needle is passed over to the right. Of a run of equal keys the last
/// (`ascending`) or the first (descending) is the answer.
fn classic_approx_match(needle: &EvalScalar, vec: &[EvalScalar], ascending: bool) -> Option<usize> {
    let filled_len = vec.iter().rposition(|x| !x.is_empty()).map_or(0, |p| p + 1);
    let too_small = if ascending { Ordering::Less } else { Ordering::Greater };
    let probe = |idx: usize| -> Option<Ordering> {
        if same_comparable_category(needle, &vec[idx]) {
            excel_scalar_cmp(&vec[idx], needle).ok()
        } else {
            None
        }
    };

    // Everything before `lo` belongs left of the needle; everything from `hi` on right of it.
    let mut best: Option<usize> = None;
    let (mut lo, mut hi) = (0usize, vec.len());
    while lo < hi {
        let mid = lo + (hi - lo - 1) / 2;
        if mid >= filled_len {
            hi = mid;
            continue;
        }
        let Some((at, ord)) = (mid..hi).find_map(|i| probe(i).map(|ord| (i, ord))) else {
            hi = mid;
            continue;
        };
        if ord == Ordering::Equal {
            return Some(end_of_equal_run(at, lo, hi, ascending, probe));
        }
        if ord == too_small {
            best = Some(at);
            lo = at + 1;
        } else {
            hi = mid;
        }
    }
    best
}

/// Walks from `at` to the end (`forward`) or start of the run of equal keys around it, over keys of
/// another type in between. Past 64 steps the data is taken as sorted and the edge is found by
/// bisection, so one long run stays `O(log N)`.
fn end_of_equal_run(
    at: usize,
    lo: usize,
    hi: usize,
    forward: bool,
    probe: impl Fn(usize) -> Option<Ordering>,
) -> usize {
    let room = if forward { hi - 1 - at } else { at - lo };
    let nth = |k: usize| if forward { at + k } else { at - k };
    let in_run = |k: usize| matches!(probe(nth(k)), None | Some(Ordering::Equal));
    let mut len = (1..=room.min(64)).take_while(|&k| in_run(k)).count();
    if len == 64 {
        len += partition_index(room - 64, |k| in_run(65 + k));
    }
    while len > 0 && probe(nth(len)).is_none() {
        len -= 1;
    }
    nth(len)
}

fn fn_vlookup_or_hlookup(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    is_vlookup: bool,
) -> EvalValue {
    if args.len() < 3 || args.len() > 4 {
        return EvalValue::error(CellError::Value);
    }
    if let EvalValue::Scalar(EvalScalar::Error(e)) = args[0] {
        return EvalValue::error(e);
    }
    let table = match LookupTable::from_arg(session, &args[1]) {
        Ok(LookupTable::Memory(arr))
            if arr.is_single() && matches!(arr.get(0, 0), EvalScalar::Text(_)) =>
        {
            return EvalValue::error(CellError::Value);
        }
        Ok(t) => t,
        Err(e) => return EvalValue::error(e),
    };
    let mut keys = table.edge_keys(is_vlookup);
    let lines = if is_vlookup { table.cols() } else { table.rows() };
    // Omitted means sorted data; the empty slot of `VLOOKUP(x, t, 2, )` is FALSE.
    let range_lookup = match args.get(3) {
        None => EvalScalar::Bool(true),
        Some(v) => session.to_scalar(v),
    };
    lift_args(session, &args[0], &args[2], |sess, needle, line| {
        for arg in [needle, line, &range_lookup] {
            if let Some(e) = arg.as_error() {
                return EvalScalar::Error(e);
            }
        }
        let line = match line.to_i64_trunc(sess.date1904()) {
            Ok(i) => i,
            Err(e) => return EvalScalar::Error(e),
        };
        let sorted = match range_lookup.to_bool() {
            Ok(b) => b,
            Err(e) => return EvalScalar::Error(e),
        };
        let line = match usize::try_from(line) {
            Ok(0) | Err(_) if line < 1 => return EvalScalar::Error(CellError::Value),
            Ok(i) if i <= lines => i - 1,
            _ => return EvalScalar::Error(CellError::Ref),
        };
        match keys.find_classic(sess, needle, i64::from(sorted)) {
            Ok(Some(pos)) if is_vlookup => table.cell(sess, pos, line),
            Ok(Some(pos)) => table.cell(sess, line, pos),
            Ok(None) => EvalScalar::Error(CellError::NA),
            Err(e) => EvalScalar::Error(e),
        }
    })
}

fn fn_lookup(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 && args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    if let EvalValue::Scalar(EvalScalar::Error(e)) = args[0] {
        return EvalValue::error(e);
    }

    // Vector form `LOOKUP(lookup_value, lookup_vector, result_vector)`, or array form
    // `LOOKUP(lookup_value, array)`: searches the longer edge and answers from the opposite one.
    let found = if args.len() == 3 {
        LookupKeys::from_arg(session, &args[1], CellError::Value).and_then(|keys| {
            let results = LookupTable::from_arg(session, &args[2])?;
            let by_row = results.cols() == 1;
            if !by_row && results.rows() != 1 {
                return Err(CellError::Value);
            }
            Ok((keys, results, by_row))
        })
    } else {
        LookupTable::from_arg(session, &args[1]).map(|table| {
            let by_row = table.rows() >= table.cols();
            (table.edge_keys(by_row), table, by_row)
        })
    };
    let (mut keys, results, by_row) = match found {
        Ok(f) => f,
        Err(e) => return EvalValue::error(e),
    };
    lift_args(session, &args[0], &EvalValue::Omitted, |sess, needle, _| {
        match keys.find_classic(sess, needle, 1) {
            Ok(Some(idx)) if by_row && idx < results.rows() => {
                results.cell(sess, idx, results.cols() - 1)
            }
            Ok(Some(idx)) if !by_row && idx < results.cols() => {
                results.cell(sess, results.rows() - 1, idx)
            }
            Ok(_) => EvalScalar::Error(CellError::NA),
            Err(e) => EvalScalar::Error(e),
        }
    })
}

fn fn_index(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    match index(session, args) {
        Ok(v) => v,
        Err(e) => EvalValue::error(e),
    }
}

fn index(session: &mut EvalSession<'_>, args: &[EvalValue]) -> Result<EvalValue, CellError> {
    if args.len() < 2 || args.len() > 4 {
        return Err(CellError::Value);
    }
    if let EvalValue::Scalar(EvalScalar::Error(e)) = args[0] {
        return Err(e);
    }
    let row_arg = &args[1];
    let col_arg = args.get(2);
    let is_list = |v: &EvalValue| match v {
        EvalValue::Array(arr) => !arr.is_single(),
        EvalValue::Reference(rref) => {
            !session.legacy_implicit_intersection
                && rref.areas.len() == 1
                && !rref.areas[0].rect.is_single_cell()
        }
        _ => false,
    };
    if is_list(row_arg) || col_arg.is_some_and(is_list) {
        // `INDEX(t, {1;3}, {1,2})`: one cell per pair of numbers.
        let area = match args.get(3) {
            None => EvalValue::Omitted,
            Some(v) => EvalValue::Scalar(session.to_scalar(v)),
        };
        let has_col = col_arg.is_some();
        let one_cell = |sess: &mut EvalSession<'_>, row: &EvalScalar, col: &EvalScalar| {
            let mut one = vec![args[0].clone(), EvalValue::Scalar(row.clone())];
            if has_col {
                one.push(EvalValue::Scalar(col.clone()));
                one.push(area.clone());
            }
            let cell = fn_index(sess, &one);
            sess.to_scalar(&cell)
        };
        let col_arg = col_arg.unwrap_or(&EvalValue::Omitted);
        return Ok(lift_args(session, row_arg, col_arg, one_cell));
    }

    let row = int_option(session, Some(row_arg), 0)?;
    let col = match col_arg {
        None => None,
        Some(_) => Some(int_option(session, col_arg, 0)?),
    };
    let area_num = int_option(session, args.get(3), 1)?;
    if row < 0 || col.is_some_and(|c| c < 0) {
        return Err(CellError::Value);
    }
    let area_idx = usize::try_from(area_num - 1).map_err(|_| CellError::Ref)?;

    // A lone number counts along a single row; otherwise it is a row number.
    let resolve = |rows: usize, cols: usize| -> Result<(usize, usize), CellError> {
        let (r, c) = match col {
            Some(c) => (row, c),
            None if rows == 1 && cols > 1 => (0, row),
            None => (row, 0),
        };
        let r = usize::try_from(r).map_err(|_| CellError::Ref)?;
        let c = usize::try_from(c).map_err(|_| CellError::Ref)?;
        if r > rows || c > cols {
            return Err(CellError::Ref);
        }
        Ok((r, c))
    };

    // The reference form answers a reference, so that `SUM(A1:INDEX(A1:A10, 5))` works.
    if let EvalValue::Reference(rref) = &args[0] {
        let area = rref.areas.get(area_idx).ok_or(CellError::Ref)?;
        let full = area.rect;
        if col.is_none() && full.row_span() > 1 && full.col_span() > 1 {
            // Unlike an array, a block of cells needs both numbers.
            return Err(CellError::Ref);
        }
        let (r, c) = resolve(full.row_span() as usize, full.col_span() as usize)?;
        let mut rect = full;
        if r > 0 {
            rect.top_row += r as u32 - 1;
            rect.bottom_row = rect.top_row;
        }
        if c > 0 {
            rect.left_col += c as u32 - 1;
            rect.right_col = rect.left_col;
        }
        return Ok(EvalValue::Reference(ResolvedRef::single(
            area.target.clone(),
            rect,
            r == 0 && area.whole_row_span,
            c == 0 && area.whole_col_span,
        )));
    }

    if area_idx != 0 {
        return Err(CellError::Ref);
    }
    let arr = session.to_array(&args[0])?;
    let (r, c) = resolve(arr.rows, arr.cols)?;
    let row_range = if r == 0 { 0..arr.rows } else { r - 1..r };
    let col_range = if c == 0 { 0..arr.cols } else { c - 1..c };
    let (rows, cols) = (row_range.len(), col_range.len());
    let mut out = Vec::with_capacity(rows * cols);
    for r in row_range {
        for c in col_range.clone() {
            out.push(arr.get(r, c).clone());
        }
    }
    Ok(one_cell_or_array(rows, cols, out))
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
    // Excel counts part of a row or column as a whole one, and a negative size backwards from the
    // offset cell.
    let mut size = |arg: Option<&EvalValue>, unchanged: u32| -> Result<i64, CellError> {
        match arg {
            None | Some(EvalValue::Omitted) => Ok(i64::from(unchanged)),
            Some(v) => {
                let n = session.to_scalar(v).to_number(date1904)?;
                if n == 0.0 || n.abs() > EXCEL_MAX_ROWS as f64 {
                    Err(CellError::Ref)
                } else if n.abs() < 1.0 {
                    Ok(n.signum() as i64)
                } else {
                    Ok(n.trunc() as i64)
                }
            }
        }
    };
    let height = match size(args.get(3), area.rect.row_span()) {
        Ok(h) => h,
        Err(e) => return EvalValue::error(e),
    };
    let width = match size(args.get(4), area.rect.col_span()) {
        Ok(w) => w,
        Err(e) => return EvalValue::error(e),
    };

    let extent = |start: u32, delta: i64, size: i64| -> (i64, i64) {
        let at = i64::from(start).saturating_add(delta);
        if size > 0 {
            (at, at.saturating_add(size - 1))
        } else {
            (at.saturating_add(size + 1), at)
        }
    };
    let (new_top, new_bot) = extent(area.rect.top_row, d_rows, height);
    let (new_left, new_right) = extent(area.rect.left_col, d_cols, width);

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
        None => true,
        // The empty slot of `INDIRECT("R1C1", )` is FALSE.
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

    let mut result = EvalValue::error(CellError::Ref);
    // `A01` and `05:05` are not references in a formula, but they are to `INDIRECT`.
    for text in [Some(trimmed.to_string()), strip_row_zeros(trimmed)].into_iter().flatten() {
        if let Ok(ast) = parse_formula(session.wb, owner_sheet, &text) {
            if is_reference_text(&ast) {
                result = eval_indirect_ast(session, owner_sheet, &ast);
            }
        }
        if matches!(result, EvalValue::Reference(_)) {
            break;
        }
    }
    result
}

/// Whether the text given to `INDIRECT` is a reference rather than a calculation like `"1+2"`.
fn is_reference_text(ast: &ExprAst) -> bool {
    match ast {
        ExprAst::CellRef(_)
        | ExprAst::RangeRef(_)
        | ExprAst::NameRef(_)
        | ExprAst::StructuredRef(_) => true,
        ExprAst::FuncCall {
            func: BuiltinOrLambda::Named(name),
            ..
        } => name.as_ref() == "ANCHORARRAY",
        _ => false,
    }
}

/// `A01:B$002` as `A1:B$2`; `None` when no row number starts with a zero.
fn strip_row_zeros(text: &str) -> Option<String> {
    let (sheet, cells) = match text.rfind('!') {
        Some(bang) => text.split_at(bang + 1),
        None => ("", text),
    };
    let mut out = String::from(sheet);
    let mut prev = ':';
    let mut chars = cells.chars().peekable();
    while let Some(ch) = chars.next() {
        let starts_number = !prev.is_ascii_digit();
        if ch == '0' && starts_number && chars.peek().is_some_and(char::is_ascii_digit) {
            continue;
        }
        out.push(ch);
        prev = ch;
    }
    (out.len() != text.len()).then_some(out)
}

fn eval_indirect_ast(
    session: &mut EvalSession<'_>,
    owner_sheet: SheetId,
    ast: &ExprAst,
) -> EvalValue {
    let empty_env = std::sync::Arc::clone(&session.empty_env);
    match session.eval_expr(owner_sheet, ast, &empty_env) {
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
        _ => EvalValue::error(CellError::Ref),
    }
}

fn eval_indirect_r1c1(
    session: &mut EvalSession<'_>,
    owner_sheet: SheetId,
    raw: &str,
) -> EvalValue {
    let (sheet_part, coord_part) = match raw.rfind('!') {
        Some(bang) => (Some(&raw[..bang]), &raw[bang + 1..]),
        None => (None, raw),
    };
    let caller_pos = session.wb.sheet(session.caller.sheet).and_then(|s| {
        Some((
            s.rows.index_of(session.caller.row)?,
            s.cols.index_of(session.caller.col)?,
        ))
    });
    let Some((rect, whole_rows, whole_cols)) = parse_r1c1_reference(coord_part, caller_pos) else {
        // Names are valid in both reference styles.
        return match parse_formula(session.wb, owner_sheet, raw) {
            Ok(ast @ ExprAst::NameRef(_)) => eval_indirect_ast(session, owner_sheet, &ast),
            _ => EvalValue::error(CellError::Ref),
        };
    };

    let target = match sheet_part {
        None => SheetTarget::Local(owner_sheet),
        Some(name) => {
            let Some(unquoted) = rspreadsheet_model::unquote_sheet_name(name) else {
                return EvalValue::error(CellError::Ref);
            };
            let bound = match session.wb.sheet_id_by_name(&unquoted) {
                Some(sid) => crate::ast::BoundSheet::Local(sid),
                None => crate::ast::BoundSheet::Named(unquoted.into_boxed_str()),
            };
            let Some(target) = session.resolve_bound_sheet(owner_sheet, &bound) else {
                return EvalValue::error(CellError::Ref);
            };
            target
        }
    };
    if let SheetTarget::Local(sid) = target {
        session.dynamic_deps.push(DynamicDep { sheet: sid, rect });
    }
    EvalValue::Reference(ResolvedRef::single(target, rect, whole_cols, whole_rows))
}

/// `R1C1`, `R[-1]C`, `R2` (a whole row), `C[1]` (a whole column) or two of a kind joined by `:`.
/// Answers the range and whether it consists of whole rows / whole columns.
fn parse_r1c1_reference(
    text: &str,
    caller: Option<(u32, u32)>,
) -> Option<(VisualRect, bool, bool)> {
    let (lhs, rhs) = text.split_once(':').unwrap_or((text, text));
    let (r1, c1) = parse_single_r1c1(lhs, caller)?;
    let (r2, c2) = parse_single_r1c1(rhs, caller)?;
    let (whole_rows, whole_cols) = (c1.is_none(), r1.is_none());
    if whole_rows != c2.is_none() || whole_cols != r2.is_none() {
        return None;
    }
    let rect = VisualRect::normalized(
        r1.unwrap_or(0),
        c1.unwrap_or(0),
        r2.unwrap_or(EXCEL_MAX_ROWS - 1),
        c2.unwrap_or(EXCEL_MAX_COLS - 1),
    );
    Some((rect, whole_rows, whole_cols))
}

/// Row and column of one corner; `None` for the axis that a whole row or column leaves out.
fn parse_single_r1c1(
    token: &str,
    caller: Option<(u32, u32)>,
) -> Option<(Option<u32>, Option<u32>)> {
    let t = token.trim();
    let col_start = t.find(['C', 'c']);
    let (row_part, col_part) = t.split_at(col_start.unwrap_or(t.len()));
    let row = match row_part.strip_prefix(['R', 'r']) {
        Some(spec) => Some(resolve_r1c1_axis(spec, caller.map(|p| p.0), EXCEL_MAX_ROWS)?),
        None if row_part.is_empty() && col_start.is_some() => None,
        None => return None,
    };
    let col = match col_part.get(1..) {
        Some(spec) => Some(resolve_r1c1_axis(spec, caller.map(|p| p.1), EXCEL_MAX_COLS)?),
        None => None,
    };
    Some((row, col))
}

fn resolve_r1c1_axis(spec: &str, caller_idx: Option<u32>, limit: u32) -> Option<u32> {
    if spec.is_empty() {
        return caller_idx;
    }
    if let Some(rel) = spec.strip_prefix('[').and_then(|s| s.strip_suffix(']')) {
        let delta: i64 = rel.parse().ok()?;
        let limit = i64::from(limit);
        if delta.abs() >= limit {
            return None;
        }
        // Excel wraps around the edges of the sheet: `R[-1]C` in row 1 is the last row.
        u32::try_from((i64::from(caller_idx?) + delta).rem_euclid(limit)).ok()
    } else {
        let one_based: u32 = spec.parse().ok()?;
        one_based.checked_sub(1).filter(|&idx| idx < limit)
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
    let options = int_option(session, args.get(2), 1).and_then(|abs_num| {
        let a1_style = match args.get(3) {
            None | Some(EvalValue::Omitted) => true,
            Some(v) => session.to_scalar(v).to_bool()?,
        };
        let sheet = match args.get(4) {
            None | Some(EvalValue::Omitted) => String::new(),
            Some(v) => session.to_scalar(v).to_text(session.culture)?,
        };
        Ok((abs_num, a1_style, sheet))
    });
    lift_args(session, &args[0], &args[1], |sess, row, col| {
        let date1904 = sess.date1904();
        let text = row.to_i64_trunc(date1904).and_then(|row| {
            let col = col.to_i64_trunc(date1904)?;
            let (abs_num, a1_style, sheet) = options.as_ref().map_err(|e| *e)?;
            address_text(row, col, *abs_num, *a1_style, sheet)
        });
        text.map_or_else(EvalScalar::Error, EvalScalar::text)
    })
}

fn address_text(
    row: i64,
    col: i64,
    abs_num: i64,
    a1_style: bool,
    sheet: &str,
) -> Result<String, CellError> {
    let in_sheet =
        (1..=i64::from(EXCEL_MAX_ROWS)).contains(&row) && (1..=i64::from(EXCEL_MAX_COLS)).contains(&col);
    if !in_sheet || !(1..=4).contains(&abs_num) {
        return Err(CellError::Value);
    }
    let abs_row = abs_num <= 2;
    let abs_col = abs_num % 2 == 1;
    let coord = if a1_style {
        format_a1((row - 1) as u32, (col - 1) as u32, abs_row, abs_col)
    } else {
        let axis = |letter: char, n: i64, abs: bool| {
            if abs {
                format!("{letter}{n}")
            } else {
                format!("{letter}[{n}]")
            }
        };
        format!("{}{}", axis('R', row, abs_row), axis('C', col, abs_col))
    };
    Ok(match sheet {
        "" => coord,
        name => format!("{}!{coord}", quote_book_and_sheet(name)),
    })
}

/// `[Book1]Sheet1` needs no quotes in Excel unless one of its two names does.
fn quote_book_and_sheet(name: &str) -> String {
    let names = name.strip_prefix('[').and_then(|n| n.split_once(']'));
    match names {
        Some((book, sheet)) if quote_sheet_name(book) == book && quote_sheet_name(sheet) == sheet => {
            name.to_string()
        }
        _ => quote_sheet_name(name),
    }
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
            out.push(v);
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
    let label = match args {
        [link] | [link, EvalValue::Omitted] => link,
        [_, label] => label,
        _ => return EvalValue::error(CellError::Value),
    };
    lift_args(session, &args[0], label, |_, link, label| match link {
        EvalScalar::Error(_) => link.clone(),
        _ => label.clone(),
    })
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
