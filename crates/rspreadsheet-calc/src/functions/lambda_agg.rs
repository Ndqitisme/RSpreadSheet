//! Module 3: Functional & Relational Aggregation Functions (`LET`, `LAMBDA`, `ISOMITTED`,
//! `MAP`, `REDUCE`, `SCAN`, `MAKEARRAY`, `BYROW`, `BYCOL`, `PERCENTOF`, `GROUPBY`, `PIVOTBY`).

use std::cmp::Ordering;
use std::collections::HashMap;
use std::sync::Arc;

use rspreadsheet_locale::{NumberCulture, excel_float_eq};
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{CellError, SheetId, VisualRect};

use crate::ast::ExprAst;
use crate::eval::{EvalSession, MAX_ARRAY_CELLS};
use crate::value::{
    Array2D, EvalScalar, EvalValue, LambdaCallable, LexicalEnv, ResolvedRef, ScalarKey, SheetTarget,
    excel_sort_cmp,
};

#[inline(never)]
pub fn try_eval_eager(
    session: &mut EvalSession<'_>,
    upper_name: &str,
    args: &[EvalValue],
) -> Option<EvalValue> {
    match upper_name {
        "ISOMITTED" => Some(fn_isomitted(args)),
        "MAP" => Some(fn_map(session, args)),
        "REDUCE" => Some(fn_reduce_or_scan(session, args, false)),
        "SCAN" => Some(fn_reduce_or_scan(session, args, true)),
        "MAKEARRAY" => Some(fn_makearray(session, args)),
        "BYROW" => Some(fn_byrow_or_bycol(session, args, true)),
        "BYCOL" => Some(fn_byrow_or_bycol(session, args, false)),
        "PERCENTOF" => Some(fn_percentof(session, args)),
        "GROUPBY" => Some(fn_groupby(session, args)),
        "PIVOTBY" => Some(fn_pivotby(session, args)),
        _ => None,
    }
}

pub(crate) fn eval_lambda_closure(
    owner_sheet: SheetId,
    args: &[ExprAst],
    env: &LexicalEnv,
) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let param_count = args.len() - 1;
    let mut params = Vec::with_capacity(param_count);
    for arg in &args[..param_count] {
        let ExprAst::NameRef(ref p_name) = arg else {
            return EvalValue::error(CellError::Value);
        };
        params.push(p_name.to_string());
    }
    let body = Arc::new(args[param_count].clone());
    EvalValue::Callable(LambdaCallable::Closure {
        params,
        body,
        env: Arc::clone(env),
        owner_sheet,
    })
}

fn fn_isomitted(args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    EvalValue::boolean(args[0].is_omitted())
}

pub(crate) fn extract_callable(val: &EvalValue) -> Result<&LambdaCallable, CellError> {
    match val {
        EvalValue::Callable(c) => Ok(c),
        EvalValue::Scalar(EvalScalar::Error(e)) => Err(*e),
        _ => Err(CellError::Value),
    }
}

/// The function argument of `MAP`, `REDUCE`, … that is about to be called with `count` arguments.
pub(crate) fn callable_for(val: &EvalValue, count: usize) -> Result<LambdaCallable, CellError> {
    extract_callable(val)
        .and_then(|c| if c.accepts(count) { Ok(c.clone()) } else { Err(CellError::Value) })
}

/// What `MAP`, `BYROW`, … walk over. Cells of the sheet reach the function as references, so that
/// `SUBTOTAL`, `AGGREGATE` or `ROW` work on them.
pub(crate) enum LambdaSource {
    Cells { target: SheetTarget, rect: VisualRect },
    Values(Array2D),
}

impl LambdaSource {
    pub(crate) fn from_arg(session: &mut EvalSession<'_>, arg: &EvalValue) -> Result<Self, CellError> {
        if let EvalValue::Reference(rref) = arg {
            if let [area] = rref.areas.as_slice() {
                let rect = session.effective_materialized_rect(area).ok_or(CellError::Ref)?;
                let cells = (rect.row_span() as usize).saturating_mul(rect.col_span() as usize);
                if cells <= MAX_ARRAY_CELLS {
                    return Ok(Self::Cells { target: area.target.clone(), rect });
                }
            }
        }
        session.to_array(arg).map(Self::Values)
    }

    pub(crate) fn rows(&self) -> usize {
        match self {
            Self::Cells { rect, .. } => rect.row_span() as usize,
            Self::Values(arr) => arr.rows,
        }
    }

    pub(crate) fn cols(&self) -> usize {
        match self {
            Self::Cells { rect, .. } => rect.col_span() as usize,
            Self::Values(arr) => arr.cols,
        }
    }

    pub(crate) fn cell(&self, r: usize, c: usize) -> EvalValue {
        self.block(r, c, 1, 1)
    }

    pub(crate) fn block(&self, top: usize, left: usize, rows: usize, cols: usize) -> EvalValue {
        match self {
            Self::Cells { target, rect } => {
                let top_row = rect.top_row + top as u32;
                let left_col = rect.left_col + left as u32;
                let block = VisualRect {
                    top_row,
                    left_col,
                    bottom_row: top_row + rows as u32 - 1,
                    right_col: left_col + cols as u32 - 1,
                };
                EvalValue::Reference(ResolvedRef::single(target.clone(), block, false, false))
            }
            Self::Values(arr) if rows == 1 && cols == 1 => {
                EvalValue::Scalar(arr.get(top, left).clone())
            }
            Self::Values(arr) => {
                let values = (top..top + rows)
                    .flat_map(|r| (left..left + cols).map(move |c| arr.get(r, c).clone()))
                    .collect();
                EvalValue::Array(Array2D::new(rows, cols, values))
            }
        }
    }
}

/// Whether a function that should give one cell gave a whole array instead.
pub(crate) fn is_nested_array(res: &EvalValue) -> bool {
    match res {
        EvalValue::Array(arr) => !arr.is_single(),
        EvalValue::Reference(rref) => {
            rref.first_area().is_some_and(|a| a.rect.row_span() > 1 || a.rect.col_span() > 1)
        }
        _ => false,
    }
}

/// One cell of the result: `#CALC!` when the function returned a whole array.
pub(crate) fn single_result(session: &mut EvalSession<'_>, res: &EvalValue) -> EvalScalar {
    if is_nested_array(res) {
        EvalScalar::Error(CellError::Calc)
    } else {
        session.to_scalar(res)
    }
}

fn fn_map(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let Some((function, arrays)) = args.split_last().filter(|(_, arrays)| !arrays.is_empty()) else {
        return EvalValue::error(CellError::Value);
    };
    let callable = match callable_for(function, arrays.len()) {
        Ok(c) => c,
        Err(e) => return EvalValue::error(e),
    };
    let mut sources = Vec::with_capacity(arrays.len());
    for arg in arrays {
        match LambdaSource::from_arg(session, arg) {
            Ok(source) => sources.push(source),
            Err(e) => return EvalValue::error(e),
        }
    }
    let (rows, cols) = (sources[0].rows(), sources[0].cols());
    if sources.iter().any(|s| s.rows() != rows || s.cols() != cols) {
        return EvalValue::error(CellError::Value);
    }

    let mut out = Vec::with_capacity(rows * cols);
    let mut call_args = Vec::with_capacity(sources.len());
    for r in 0..rows {
        for c in 0..cols {
            call_args.clear();
            call_args.extend(sources.iter().map(|s| s.cell(r, c)));
            let res = session.invoke_callable(&callable, &call_args);
            out.push(single_result(session, &res));
        }
    }
    if rows == 1 && cols == 1 {
        EvalValue::Scalar(out.pop().unwrap_or(EvalScalar::Empty))
    } else {
        EvalValue::Array(Array2D::new(rows, cols, out))
    }
}

fn fn_reduce_or_scan(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    is_scan: bool,
) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let source = match LambdaSource::from_arg(session, &args[1]) {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };
    let callable = match callable_for(&args[2], 2) {
        Ok(c) => c,
        Err(e) => return EvalValue::error(e),
    };

    let (rows, cols) = (source.rows(), source.cols());
    // Without an initial value the first item is the start and is not passed to the function.
    let has_init = !args[0].is_omitted();
    let mut acc = args[0].clone();
    let mut out = Vec::with_capacity(if is_scan { rows * cols } else { 0 });
    for r in 0..rows {
        for c in 0..cols {
            let item = source.cell(r, c);
            acc = if r == 0 && c == 0 && !has_init {
                item
            } else {
                session.invoke_callable(&callable, &[acc, item])
            };
            if is_scan {
                out.push(single_result(session, &acc));
            }
        }
    }
    if is_scan {
        EvalValue::Array(Array2D::new(rows, cols, out))
    } else {
        acc
    }
}

fn fn_makearray(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let rows = match session.to_scalar(&args[0]).to_i64_trunc(date1904) {
        Ok(r) if r < 1 => return EvalValue::error(CellError::Value),
        Ok(r) => match usize::try_from(r) {
            Ok(u) => u,
            Err(_) => return EvalValue::error(CellError::Num),
        },
        Err(e) => return EvalValue::error(e),
    };
    let cols = match session.to_scalar(&args[1]).to_i64_trunc(date1904) {
        Ok(c) if c < 1 => return EvalValue::error(CellError::Value),
        Ok(c) => match usize::try_from(c) {
            Ok(u) => u,
            Err(_) => return EvalValue::error(CellError::Num),
        },
        Err(e) => return EvalValue::error(e),
    };
    let Some(total) = rows.checked_mul(cols).filter(|&t| t <= 4_194_304) else {
        return EvalValue::error(CellError::Num);
    };
    let callable = match callable_for(&args[2], 2) {
        Ok(c) => c,
        Err(e) => return EvalValue::error(e),
    };

    let mut out = Vec::with_capacity(total);
    for r in 1..=rows {
        for c in 1..=cols {
            let res = session.invoke_callable(
                &callable,
                &[EvalValue::number(r as f64), EvalValue::number(c as f64)],
            );
            out.push(single_result(session, &res));
        }
    }
    EvalValue::Array(Array2D::new(rows, cols, out))
}

fn fn_byrow_or_bycol(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    by_row: bool,
) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::error(CellError::Value);
    }
    if args.len() == 1 || args[1].is_omitted() {
        return match session.to_array(&args[0]) {
            Ok(arr) => EvalValue::Array(arr),
            Err(e) => EvalValue::error(e),
        };
    }
    let source = match LambdaSource::from_arg(session, &args[0]) {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };
    let callable = match callable_for(&args[1], 1) {
        Ok(c) => c,
        Err(e) => return EvalValue::error(e),
    };

    let (rows, cols) = (source.rows(), source.cols());
    let count = if by_row { rows } else { cols };
    let mut out = Vec::with_capacity(count);
    for i in 0..count {
        let line = if by_row { source.block(i, 0, 1, cols) } else { source.block(0, i, rows, 1) };
        let res = session.invoke_callable(&callable, &[line]);
        if is_nested_array(&res) {
            return EvalValue::error(CellError::Calc);
        }
        out.push(session.to_scalar(&res));
    }
    if by_row {
        EvalValue::Array(Array2D::new(rows, 1, out))
    } else {
        EvalValue::Array(Array2D::new(1, cols, out))
    }
}

/// Excel 365 `PERCENTOF(data_subset, data_all)` -> `SUM(data_subset) / SUM(data_all)`.
fn fn_percentof(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let num_val = crate::functions::eval_eager_builtin(
        session,
        session.caller.sheet,
        "SUM",
        &args[0..1],
    );
    let den_val = crate::functions::eval_eager_builtin(
        session,
        session.caller.sheet,
        "SUM",
        &args[1..2],
    );
    let date1904 = session.date1904();
    let num = match session.to_scalar(&num_val).to_number(date1904) {
        Ok(n) => n,
        Err(e) => return EvalValue::error(e),
    };
    let den = match session.to_scalar(&den_val).to_number(date1904) {
        Ok(d) => d,
        Err(e) => return EvalValue::error(e),
    };
    if excel_float_eq(den, 0.0) {
        EvalValue::error(CellError::Div0)
    } else {
        EvalValue::Scalar(EvalScalar::from_f64(num / den))
    }
}

/// Aggregates a 1D slice of `EvalScalar` using `callable` (supporting 1-arg lambdas/builtins like `SUM`
/// AND 2-arg relative lambdas like `PERCENTOF(subset, total)`).
fn aggregate_values(
    session: &mut EvalSession<'_>,
    callable: &LambdaCallable,
    subset: &[EvalScalar],
    all_col_values: &[EvalScalar],
) -> EvalScalar {
    if subset.is_empty() {
        return EvalScalar::text("");
    }
    let subset_arr = EvalValue::Array(Array2D::new(subset.len(), 1, subset.to_vec()));
    let needs_two_args = match callable {
        LambdaCallable::EtaBuiltin(name) => name == "PERCENTOF",
        LambdaCallable::Closure { params, .. } => params.len() >= 2,
        LambdaCallable::Row(_) => false,
    };
    let res = if needs_two_args {
        let total_arr = EvalValue::Array(Array2D::new(
            all_col_values.len().max(1),
            1,
            if all_col_values.is_empty() {
                vec![EvalScalar::Empty]
            } else {
                all_col_values.to_vec()
            },
        ));
        session.invoke_callable(callable, &[subset_arr, total_arr])
    } else {
        session.invoke_callable(callable, &[subset_arr])
    };
    let sc = session.to_scalar(&res);
    if sc.is_empty() {
        EvalScalar::Number(0.0)
    } else {
        sc
    }
}

/// The value columns of `GROUPBY` / `PIVOTBY`, one per value column and function applied to it.
struct ValueColumns {
    values: Array2D,
    functions: Vec<LambdaCallable>,
    /// Names of the functions, shown above the results when the caller passed several of them.
    labels: Option<Vec<EvalScalar>>,
}

/// Spreads a row of functions (`HSTACK(SUM, AVERAGE)`) over the value columns: one function to each when
/// there are as many of both, otherwise every function on every column.
fn value_columns(values: Array2D, function: &EvalValue) -> Result<ValueColumns, CellError> {
    let functions = match extract_callable(function)? {
        LambdaCallable::Row(functions) => functions,
        single => {
            return Ok(ValueColumns {
                functions: vec![single.clone(); values.cols],
                values,
                labels: None,
            });
        }
    };
    let picks: Vec<(usize, usize)> = if functions.len() == values.cols {
        (0..values.cols).map(|i| (i, i)).collect()
    } else {
        (0..values.cols)
            .flat_map(|col| (0..functions.len()).map(move |f| (col, f)))
            .collect()
    };
    let spread = (0..values.rows)
        .flat_map(|r| picks.iter().map(move |&(col, _)| (r, col)))
        .map(|(r, col)| values.get(r, col).clone())
        .collect();
    Ok(ValueColumns {
        values: Array2D::new(values.rows, picks.len(), spread),
        functions: picks.iter().map(|&(_, f)| functions[f].1.clone()).collect(),
        labels: Some(
            picks
                .iter()
                .map(|&(_, f)| EvalScalar::text(functions[f].0.as_ref()))
                .collect(),
        ),
    })
}

/// `HSTACK(SUM, AVERAGE, …)`: a row of functions, or `None` when an argument is not a function.
pub(crate) fn stack_functions(args: &[EvalValue]) -> Option<LambdaCallable> {
    let mut row = Vec::with_capacity(args.len());
    for arg in args {
        let EvalValue::Callable(callable) = arg else {
            return None;
        };
        match callable {
            LambdaCallable::Row(functions) => row.extend(functions.iter().cloned()),
            LambdaCallable::EtaBuiltin(name) => {
                row.push((Arc::from(name.as_str()), callable.clone()));
            }
            LambdaCallable::Closure { .. } => row.push((Arc::from("CUSTOM"), callable.clone())),
        }
    }
    (!row.is_empty()).then_some(LambdaCallable::Row(row))
}

/// `VSTACK(HSTACK(COUNT, SUM), {"Orders", "Sales"})`: the same functions under labels of the caller's own.
pub(crate) fn label_functions(
    session: &mut EvalSession<'_>,
    functions: &EvalValue,
    labels: &EvalValue,
) -> Result<LambdaCallable, CellError> {
    let Some(LambdaCallable::Row(mut row)) = stack_functions(std::slice::from_ref(functions)) else {
        return Err(CellError::Value);
    };
    let labels = session.to_array(labels)?;
    if labels.rows != 1 || labels.cols != row.len() {
        return Err(CellError::Value);
    }
    let culture = session.culture;
    for ((label, _), text) in row.iter_mut().zip(&labels.values) {
        *label = Arc::from(text.to_text(culture)?.as_ref());
    }
    Ok(LambdaCallable::Row(row))
}

/// Header cell taken from the source; a blank one stays blank instead of turning into `0`.
fn header_cell(source: &EvalScalar) -> EvalScalar {
    if source.is_empty() {
        EvalScalar::text("")
    } else {
        source.clone()
    }
}

#[inline]
fn render_group_key_scalar(k: &EvalScalar) -> EvalScalar {
    if k.is_empty() {
        EvalScalar::Number(0.0)
    } else {
        k.clone()
    }
}

fn materialize_body_row_keys(mut row: Vec<EvalScalar>, key_cols: usize) -> Vec<EvalScalar> {
    for item in row.iter_mut().take(key_cols) {
        if item.is_empty() {
            *item = EvalScalar::Number(0.0);
        }
    }
    row
}

fn auto_detect_has_header(values: &Array2D) -> bool {
    if values.rows < 2 {
        return false;
    }
    let first_has_text = (0..values.cols).all(|c| matches!(values.get(0, c), EvalScalar::Text(_)));
    let second_has_num =
        (0..values.cols).any(|c| matches!(values.get(1, c), EvalScalar::Number(_)));
    first_has_text && second_has_num
}

fn parse_field_headers_mode(
    session: &mut EvalSession<'_>,
    arg: Option<&EvalValue>,
    values: &Array2D,
    several_levels: bool,
) -> Result<(bool /* input_has_headers */, bool /* show_headers */), CellError> {
    let date1904 = session.date1904();
    let mode = match arg {
        None | Some(EvalValue::Omitted) => {
            // Detected headers only show when there is more than one level to tell apart.
            match (auto_detect_has_header(values), several_levels) {
                (true, true) => 3,
                (true, false) => 1,
                (false, _) => 0,
            }
        }
        Some(v) => session.to_scalar(v).to_i64_trunc(date1904)?,
    };
    match mode {
        0 => Ok((false, false)),
        1 => Ok((true, false)),
        2 => Ok((false, true)),
        3 => Ok((true, true)),
        _ => Err(CellError::Value),
    }
}

fn parse_sort_specs(
    session: &mut EvalSession<'_>,
    arg: Option<&EvalValue>,
    max_col_1based: usize,
) -> Result<Vec<(usize /* 0-based col */, bool /* ascending */)>, CellError> {
    let Some(v) = arg else {
        return Ok(Vec::new());
    };
    if v.is_omitted() {
        return Ok(Vec::new());
    }
    let date1904 = session.date1904();
    let arr = session.to_array(v)?;
    let mut specs = Vec::with_capacity(arr.values.len());
    for sc in &arr.values {
        let k = sc.to_i64_trunc(date1904)?;
        if k == 0 {
            return Err(CellError::Value);
        }
        let Ok(abs_k) = usize::try_from(k.unsigned_abs()) else {
            return Err(CellError::Value);
        };
        if abs_k > max_col_1based {
            return Err(CellError::Value);
        }
        let col_idx = abs_k - 1;
        specs.push((col_idx, k > 0));
    }
    Ok(specs)
}

fn intersect_sorted_indices(a: &[usize], b: &[usize]) -> Vec<usize> {
    if a.is_empty() || b.is_empty() {
        return Vec::new();
    }
    // Galloping binary search when one slice is much smaller than the other, else two-pointer merge.
    let (small, large) = if a.len() <= b.len() { (a, b) } else { (b, a) };
    if small.len().saturating_mul(8) < large.len() {
        let mut out = Vec::new();
        let mut lo = 0usize;
        for &x in small {
            match large[lo..].binary_search(&x) {
                Ok(off) => {
                    out.push(x);
                    lo += off + 1;
                }
                Err(off) => {
                    lo += off;
                }
            }
            if lo >= large.len() {
                break;
            }
        }
        return out;
    }
    let mut out = Vec::new();
    let (mut i, mut j) = (0usize, 0usize);
    while i < a.len() && j < b.len() {
        match a[i].cmp(&b[j]) {
            Ordering::Less => i += 1,
            Ordering::Greater => j += 1,
            Ordering::Equal => {
                out.push(a[i]);
                i += 1;
                j += 1;
            }
        }
    }
    out
}

struct AxisTreeNode {
    key: EvalScalar,
    record_indices: Vec<usize>,
    agg_vals: Vec<EvalScalar>,
    children: Vec<AxisTreeNode>,
}

fn collect_col_values(
    records: &[Vec<EvalScalar>],
    indices: &[usize],
    vc: usize,
) -> Vec<EvalScalar> {
    let mut out = Vec::with_capacity(indices.len());
    for &idx in indices {
        out.push(records[idx][vc].clone());
    }
    out
}

#[allow(clippy::too_many_arguments)]
fn build_axis_tree(
    session: &mut EvalSession<'_>,
    functions: &[LambdaCallable],
    keys: &[Vec<EvalScalar>],
    records: &[Vec<EvalScalar>],
    grand_vals: &[Vec<EvalScalar>],
    indices: &[usize],
    level: usize,
    key_cols: usize,
    value_cols: usize,
    sort_specs: &[(usize, bool)],
) -> Vec<AxisTreeNode> {
    let mut groups: Vec<(EvalScalar, Vec<usize>)> = Vec::new();
    let mut key_map: HashMap<ScalarKey, usize> = HashMap::new();
    for &rec_idx in indices {
        let k = &keys[rec_idx][level];
        let sk = ScalarKey::from_scalar(k);
        if let Some(&gi) = key_map.get(&sk) {
            groups[gi].1.push(rec_idx);
        } else {
            let gi = groups.len();
            key_map.insert(sk, gi);
            groups.push((k.clone(), vec![rec_idx]));
        }
    }

    let mut nodes: Vec<AxisTreeNode> = Vec::with_capacity(groups.len());
    for (key, rec_idxs) in groups {
        let mut agg_vals = Vec::with_capacity(value_cols);
        for (vc, gcol) in grand_vals.iter().enumerate().take(value_cols) {
            let subset = collect_col_values(records, &rec_idxs, vc);
            agg_vals.push(aggregate_values(session, &functions[vc], &subset, gcol));
        }
        let children = if level + 1 < key_cols {
            build_axis_tree(
                session,
                functions,
                keys,
                records,
                grand_vals,
                &rec_idxs,
                level + 1,
                key_cols,
                value_cols,
                sort_specs,
            )
        } else {
            Vec::new()
        };
        nodes.push(AxisTreeNode {
            key,
            record_indices: rec_idxs,
            agg_vals,
            children,
        });
    }

    nodes.compact_sort_by(|a, b| {
        for &(col_idx, asc) in sort_specs {
            let ord = if col_idx == level {
                excel_sort_cmp(&a.key, &b.key, asc)
            } else if col_idx >= key_cols {
                let vc = col_idx - key_cols;
                excel_sort_cmp(&a.agg_vals[vc], &b.agg_vals[vc], asc)
            } else {
                Ordering::Equal
            };
            if ord != Ordering::Equal {
                return ord;
            }
        }
        excel_sort_cmp(&a.key, &b.key, true)
    });

    nodes
}

#[allow(clippy::too_many_arguments)]
fn emit_groupby_tree_rows(
    nodes: &[AxisTreeNode],
    prefix: &mut Vec<EvalScalar>,
    key_cols: usize,
    out_cols: usize,
    want_subtotals: bool,
    totals_on_top: bool,
    rendered_rows: &mut Vec<Vec<EvalScalar>>,
) {
    let level = prefix.len();
    for node in nodes {
        prefix.push(node.key.clone());
        if level + 1 == key_cols {
            let mut row = Vec::with_capacity(out_cols);
            for k in prefix.iter() {
                row.push(render_group_key_scalar(k));
            }
            row.extend(node.agg_vals.iter().cloned());
            rendered_rows.push(row);
        } else {
            let build_subtotal = |pref: &[EvalScalar]| {
                let mut sub = vec![EvalScalar::text(""); out_cols];
                for (i, k) in pref.iter().enumerate() {
                    sub[i] = render_group_key_scalar(k);
                }
                for (vc, val) in node.agg_vals.iter().enumerate() {
                    sub[key_cols + vc] = val.clone();
                }
                sub
            };
            if want_subtotals && totals_on_top {
                rendered_rows.push(build_subtotal(prefix));
            }
            emit_groupby_tree_rows(
                &node.children,
                prefix,
                key_cols,
                out_cols,
                want_subtotals,
                totals_on_top,
                rendered_rows,
            );
            if want_subtotals && !totals_on_top {
                rendered_rows.push(build_subtotal(prefix));
            }
        }
        prefix.pop();
    }
}

enum PivotAxisSlot {
    GrandTotal,
    Subtotal {
        prefix: Vec<EvalScalar>,
        records: Vec<usize>,
        parent_records: Option<Vec<usize>>,
    },
    Leaf {
        prefix: Vec<EvalScalar>,
        records: Vec<usize>,
        parent_records: Option<Vec<usize>>,
    },
}

impl PivotAxisSlot {
    fn records<'a>(&'a self, all: &'a [usize]) -> &'a [usize] {
        match self {
            Self::GrandTotal => all,
            Self::Subtotal { records, .. } | Self::Leaf { records, .. } => records,
        }
    }

    fn parent_records<'a>(&'a self, all: &'a [usize]) -> &'a [usize] {
        match self {
            Self::GrandTotal => all,
            Self::Subtotal { parent_records, .. } | Self::Leaf { parent_records, .. } => {
                parent_records.as_deref().unwrap_or(all)
            }
        }
    }
}

fn flatten_pivot_axis(
    nodes: &[AxisTreeNode],
    prefix: &mut Vec<EvalScalar>,
    parent_records: Option<&[usize]>,
    key_cols: usize,
    want_subtotals: bool,
    totals_first: bool,
    out: &mut Vec<PivotAxisSlot>,
) {
    let level = prefix.len();
    for node in nodes {
        prefix.push(node.key.clone());
        if level + 1 == key_cols {
            out.push(PivotAxisSlot::Leaf {
                prefix: prefix.clone(),
                records: node.record_indices.clone(),
                parent_records: parent_records.map(ToOwned::to_owned),
            });
        } else {
            let make_sub = |pref: &[EvalScalar]| PivotAxisSlot::Subtotal {
                prefix: pref.to_vec(),
                records: node.record_indices.clone(),
                parent_records: parent_records.map(ToOwned::to_owned),
            };
            if want_subtotals && totals_first {
                out.push(make_sub(prefix));
            }
            flatten_pivot_axis(
                &node.children,
                prefix,
                Some(&node.record_indices),
                key_cols,
                want_subtotals,
                totals_first,
                out,
            );
            if want_subtotals && !totals_first {
                out.push(make_sub(prefix));
            }
        }
        prefix.pop();
    }
}

/// Excel 365 `GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array], [field_relationship])`.
fn fn_groupby(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 || args.len() > 8 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let row_fields = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let values = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    if row_fields.rows != values.rows {
        return EvalValue::error(CellError::Value);
    }
    let ValueColumns { values, functions, labels } = match value_columns(values, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };

    let (input_has_headers, show_headers) =
        match parse_field_headers_mode(session, args.get(3), &values, row_fields.cols > 1) {
            Ok(p) => p,
            Err(e) => return EvalValue::error(e),
        };

    let total_depth = match args.get(4) {
        None | Some(EvalValue::Omitted) => 1i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(d) if (-2..=2).contains(&d) => d,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };

    let out_cols = row_fields.cols + values.cols;
    let sort_specs = match parse_sort_specs(session, args.get(5), out_cols) {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };

    let data_start_row = usize::from(input_has_headers);
    let filter_mask: Option<Vec<bool>> = match args.get(6) {
        None | Some(EvalValue::Omitted) => None,
        Some(v) => {
            let farr = match session.to_array(v) {
                Ok(a) => a,
                Err(e) => return EvalValue::error(e),
            };
            if farr.cols != 1 || farr.rows != row_fields.rows {
                return EvalValue::error(CellError::Value);
            }
            let mut mask = vec![false; farr.rows];
            for (r, sc) in farr.values.iter().enumerate().skip(data_start_row) {
                match sc.to_bool() {
                    Ok(b) => mask[r] = b,
                    Err(e) => return EvalValue::error(e),
                }
            }
            Some(mask)
        }
    };

    let field_relationship = match args.get(7) {
        None | Some(EvalValue::Omitted) => 0i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(r) if r == 0 || r == 1 => r,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };

    if field_relationship == 1 && total_depth.abs() == 2 {
        return EvalValue::error(CellError::Value);
    }
    if total_depth.abs() == 2 && row_fields.cols < 2 {
        return EvalValue::error(CellError::Value);
    }

    if data_start_row >= row_fields.rows {
        return EvalValue::error(CellError::Calc);
    }

    let mut row_key_records: Vec<Vec<EvalScalar>> = Vec::new();
    let mut val_records: Vec<Vec<EvalScalar>> = Vec::new();
    let mut grand_val_cols: Vec<Vec<EvalScalar>> = vec![Vec::new(); values.cols];

    for r in data_start_row..row_fields.rows {
        if let Some(ref mask) = filter_mask {
            if !mask[r] {
                continue;
            }
        }
        let key: Vec<EvalScalar> = (0..row_fields.cols)
            .map(|c| row_fields.get(r, c).clone())
            .collect();
        let mut vals = Vec::with_capacity(values.cols);
        for (vc, gcol) in grand_val_cols.iter_mut().enumerate().take(values.cols) {
            let sc = values.get(r, vc).clone();
            gcol.push(sc.clone());
            vals.push(sc);
        }
        row_key_records.push(key);
        val_records.push(vals);
    }

    if row_key_records.is_empty() {
        return EvalValue::error(CellError::Calc);
    }

    let want_subtotals = total_depth.abs() == 2 && row_fields.cols >= 2;
    let totals_on_top = total_depth < 0;
    let total_lbl = total_label(session, want_subtotals);

    let mut rendered_rows: Vec<Vec<EvalScalar>> = Vec::new();
    if let Some(labels) = labels {
        let mut row = vec![EvalScalar::text(""); row_fields.cols];
        row.extend(labels);
        rendered_rows.push(row);
    }
    if show_headers {
        let mut hdr = Vec::with_capacity(out_cols);
        for c in 0..row_fields.cols {
            if input_has_headers {
                hdr.push(header_cell(row_fields.get(0, c)));
            } else {
                hdr.push(EvalScalar::text(format!("Row Field {}", c + 1)));
            }
        }
        for c in 0..values.cols {
            if input_has_headers {
                hdr.push(header_cell(values.get(0, c)));
            } else {
                hdr.push(EvalScalar::text(format!("Value {}", c + 1)));
            }
        }
        rendered_rows.push(hdr);
    }

    let grand_row_opt: Option<Vec<EvalScalar>> = if total_depth != 0 {
        let mut gr = vec![EvalScalar::text(""); out_cols];
        gr[0] = EvalScalar::text(total_lbl);
        for vc in 0..values.cols {
            gr[row_fields.cols + vc] =
                aggregate_values(session, &functions[vc], &grand_val_cols[vc], &grand_val_cols[vc]);
        }
        Some(gr)
    } else {
        None
    };

    if totals_on_top {
        if let Some(ref gr) = grand_row_opt {
            rendered_rows.push(gr.clone());
        }
    }

    if field_relationship == 1 {
        // Table layout: group unique full key tuples and sort flat across all rows.
        struct GroupBucket {
            key: Vec<EvalScalar>,
            val_cols: Vec<Vec<EvalScalar>>,
        }
        let mut groups: Vec<GroupBucket> = Vec::new();
        let mut key_map: HashMap<Vec<ScalarKey>, usize> = HashMap::new();
        let mut key_buf: Vec<ScalarKey> = Vec::with_capacity(row_fields.cols);
        for (key, vals) in row_key_records.iter().zip(&val_records) {
            key_buf.clear();
            for k in key {
                key_buf.push(ScalarKey::from_scalar(k));
            }
            let gi = if let Some(&idx) = key_map.get(&key_buf) {
                idx
            } else {
                let idx = groups.len();
                key_map.insert(key_buf.clone(), idx);
                groups.push(GroupBucket {
                    key: key.clone(),
                    val_cols: vec![Vec::new(); values.cols],
                });
                idx
            };
            let bucket = &mut groups[gi];
            for (vc, bcol) in bucket.val_cols.iter_mut().enumerate().take(values.cols) {
                bcol.push(vals[vc].clone());
            }
        }
        let mut body_rows: Vec<Vec<EvalScalar>> = Vec::with_capacity(groups.len());
        for g in &groups {
            let mut row = Vec::with_capacity(out_cols);
            row.extend(g.key.iter().cloned());
            for vc in 0..values.cols {
                row.push(aggregate_values(
                    session,
                    &functions[vc],
                    &g.val_cols[vc],
                    &grand_val_cols[vc],
                ));
            }
            body_rows.push(row);
        }
        let effective_sorts: Vec<(usize, bool)> = if sort_specs.is_empty() {
            (0..row_fields.cols).map(|c| (c, true)).collect()
        } else {
            sort_specs
        };
        body_rows.compact_sort_by(|ra, rb| {
            for &(col_idx, asc) in &effective_sorts {
                let ord = excel_sort_cmp(&ra[col_idx], &rb[col_idx], asc);
                if ord != Ordering::Equal {
                    return ord;
                }
            }
            Ordering::Equal
        });
        for r in body_rows {
            rendered_rows.push(materialize_body_row_keys(r, row_fields.cols));
        }
    } else {
        let all_indices: Vec<usize> = (0..row_key_records.len()).collect();
        let tree = build_axis_tree(
            session,
            &functions,
            &row_key_records,
            &val_records,
            &grand_val_cols,
            &all_indices,
            0,
            row_fields.cols,
            values.cols,
            &sort_specs,
        );
        let mut prefix = Vec::with_capacity(row_fields.cols);
        emit_groupby_tree_rows(
            &tree,
            &mut prefix,
            row_fields.cols,
            out_cols,
            want_subtotals,
            totals_on_top,
            &mut rendered_rows,
        );
    }

    if !totals_on_top {
        if let Some(gr) = grand_row_opt {
            rendered_rows.push(gr);
        }
    }

    let final_r = rendered_rows.len();
    let mut flat = Vec::with_capacity(final_r * out_cols);
    for r in rendered_rows {
        for cell in r {
            flat.push(cell);
        }
    }
    EvalValue::Array(Array2D::new(final_r, out_cols, flat))
}

/// Label of the row or column over everything, in the language Excel runs in. With subtotals on the same
/// axis it becomes the grand total; the subtotals themselves only repeat the key they belong to.
fn total_label(session: &EvalSession<'_>, has_subtotals: bool) -> &'static str {
    let vietnamese = *session.culture == NumberCulture::VI_VN_PINNED;
    match (vietnamese, has_subtotals) {
        (true, true) => "Tổng Cuối",
        (true, false) => "Tổng",
        (false, true) => "Grand Total",
        (false, false) => "Total",
    }
}

/// Excel 365 `PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order], [col_total_depth], [col_sort_order], [filter_array], [relative_to])`.
fn fn_pivotby(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 4 || args.len() > 11 {
        return EvalValue::error(CellError::Value);
    }
    if args[1].is_omitted() {
        // Without column fields only the row side of the table is left.
        let mut row_side = vec![args[0].clone(), args[2].clone(), args[3].clone()];
        for idx in [4, 5, 6, 9] {
            row_side.push(args.get(idx).cloned().unwrap_or(EvalValue::Omitted));
        }
        return fn_groupby(session, &row_side);
    }
    let date1904 = session.date1904();
    let row_fields = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let col_fields = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let values = match session.to_array(&args[2]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    if row_fields.rows != values.rows || col_fields.rows != values.rows {
        return EvalValue::error(CellError::Value);
    }
    let ValueColumns { values, functions, labels } = match value_columns(values, &args[3]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };

    let several_levels = row_fields.cols > 1 || col_fields.cols > 1;
    let (input_has_headers, show_headers) =
        match parse_field_headers_mode(session, args.get(4), &values, several_levels) {
            Ok(p) => p,
            Err(e) => return EvalValue::error(e),
        };

    let row_total_depth = match args.get(5) {
        None | Some(EvalValue::Omitted) => 1i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(d) if (-2..=2).contains(&d) => d,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };
    let row_sort_specs = match parse_sort_specs(session, args.get(6), row_fields.cols + values.cols)
    {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };
    let col_total_depth = match args.get(7) {
        None | Some(EvalValue::Omitted) => 1i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(d) if (-2..=2).contains(&d) => d,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };
    let col_sort_specs = match parse_sort_specs(session, args.get(8), col_fields.cols + values.cols)
    {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };

    if (row_total_depth.abs() == 2 && row_fields.cols < 2)
        || (col_total_depth.abs() == 2 && col_fields.cols < 2)
    {
        return EvalValue::error(CellError::Value);
    }

    let data_start_row = usize::from(input_has_headers);
    let filter_mask: Option<Vec<bool>> = match args.get(9) {
        None | Some(EvalValue::Omitted) => None,
        Some(v) => {
            let farr = match session.to_array(v) {
                Ok(a) => a,
                Err(e) => return EvalValue::error(e),
            };
            if farr.cols != 1 || farr.rows != values.rows {
                return EvalValue::error(CellError::Value);
            }
            let mut mask = vec![false; farr.rows];
            for (r, sc) in farr.values.iter().enumerate().skip(data_start_row) {
                match sc.to_bool() {
                    Ok(b) => mask[r] = b,
                    Err(e) => return EvalValue::error(e),
                }
            }
            Some(mask)
        }
    };

    let relative_to = match args.get(10) {
        None | Some(EvalValue::Omitted) => 0i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(r) if (0..=4).contains(&r) => r,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };

    if data_start_row >= values.rows {
        return EvalValue::error(CellError::Calc);
    }

    let mut row_key_records: Vec<Vec<EvalScalar>> = Vec::new();
    let mut col_key_records: Vec<Vec<EvalScalar>> = Vec::new();
    let mut val_records: Vec<Vec<EvalScalar>> = Vec::new();
    let mut grand_vals: Vec<Vec<EvalScalar>> = vec![Vec::new(); values.cols];

    for r in data_start_row..values.rows {
        if let Some(ref mask) = filter_mask {
            if !mask[r] {
                continue;
            }
        }
        let rk: Vec<EvalScalar> = (0..row_fields.cols)
            .map(|c| row_fields.get(r, c).clone())
            .collect();
        let ck: Vec<EvalScalar> = (0..col_fields.cols)
            .map(|c| col_fields.get(r, c).clone())
            .collect();
        let mut rec_vals = Vec::with_capacity(values.cols);
        for (vc, gcol) in grand_vals.iter_mut().enumerate().take(values.cols) {
            let sc = values.get(r, vc).clone();
            gcol.push(sc.clone());
            rec_vals.push(sc);
        }
        row_key_records.push(rk);
        col_key_records.push(ck);
        val_records.push(rec_vals);
    }

    if val_records.is_empty() {
        return EvalValue::error(CellError::Calc);
    }

    let all_indices: Vec<usize> = (0..val_records.len()).collect();
    let row_tree = build_axis_tree(
        session,
        &functions,
        &row_key_records,
        &val_records,
        &grand_vals,
        &all_indices,
        0,
        row_fields.cols,
        values.cols,
        &row_sort_specs,
    );
    let col_tree = build_axis_tree(
        session,
        &functions,
        &col_key_records,
        &val_records,
        &grand_vals,
        &all_indices,
        0,
        col_fields.cols,
        values.cols,
        &col_sort_specs,
    );

    let has_row_grand = row_total_depth != 0;
    let row_grand_top = row_total_depth < 0;
    let want_row_subtotals = row_total_depth.abs() == 2 && row_fields.cols >= 2;

    let has_col_grand = col_total_depth != 0;
    let col_grand_left = col_total_depth < 0;
    let want_col_subtotals = col_total_depth.abs() == 2 && col_fields.cols >= 2;

    let mut row_slots: Vec<PivotAxisSlot> = Vec::new();
    if has_row_grand && row_grand_top {
        row_slots.push(PivotAxisSlot::GrandTotal);
    }
    let mut r_prefix = Vec::with_capacity(row_fields.cols);
    flatten_pivot_axis(
        &row_tree,
        &mut r_prefix,
        None,
        row_fields.cols,
        want_row_subtotals,
        row_grand_top,
        &mut row_slots,
    );
    if has_row_grand && !row_grand_top {
        row_slots.push(PivotAxisSlot::GrandTotal);
    }

    let mut col_slots: Vec<PivotAxisSlot> = Vec::new();
    if has_col_grand && col_grand_left {
        col_slots.push(PivotAxisSlot::GrandTotal);
    }
    let mut c_prefix = Vec::with_capacity(col_fields.cols);
    flatten_pivot_axis(
        &col_tree,
        &mut c_prefix,
        None,
        col_fields.cols,
        want_col_subtotals,
        col_grand_left,
        &mut col_slots,
    );
    if has_col_grand && !col_grand_left {
        col_slots.push(PivotAxisSlot::GrandTotal);
    }

    let row_total_lbl = total_label(session, want_row_subtotals);
    let col_total_lbl = total_label(session, want_col_subtotals);
    let data_col_groups = col_slots.len();
    let total_out_cols = row_fields.cols + data_col_groups * values.cols;
    let mut out_matrix: Vec<Vec<EvalScalar>> = Vec::new();

    // 1. Top column-group header rows (`col_fields.cols` rows).
    for lvl in 0..col_fields.cols {
        let mut hrow = vec![EvalScalar::text(""); total_out_cols];
        if lvl == col_fields.cols - 1 && show_headers {
            for (rc, slot) in hrow.iter_mut().enumerate().take(row_fields.cols) {
                *slot = if input_has_headers {
                    header_cell(row_fields.get(0, rc))
                } else {
                    EvalScalar::text(format!("Row Field {}", rc + 1))
                };
            }
        }

        let mut write_col_slot = row_fields.cols;
        for cslot in &col_slots {
            match cslot {
                PivotAxisSlot::GrandTotal => {
                    if lvl == 0 {
                        hrow[write_col_slot] = EvalScalar::text(col_total_lbl);
                    }
                }
                PivotAxisSlot::Subtotal { prefix, .. } | PivotAxisSlot::Leaf { prefix, .. } => {
                    if let Some(val) = prefix.get(lvl) {
                        hrow[write_col_slot] = render_group_key_scalar(val);
                    }
                }
            }
            write_col_slot += values.cols;
        }
        out_matrix.push(hrow);
    }

    if let Some(labels) = labels {
        let mut row = vec![EvalScalar::text(""); row_fields.cols];
        for _ in 0..data_col_groups {
            row.extend(labels.iter().cloned());
        }
        out_matrix.push(row);
    }

    if values.cols > 1 && show_headers {
        let mut vhdr = vec![EvalScalar::text(""); total_out_cols];
        for dg in 0..data_col_groups {
            for vc in 0..values.cols {
                vhdr[row_fields.cols + dg * values.cols + vc] = if input_has_headers {
                    header_cell(values.get(0, vc))
                } else {
                    EvalScalar::text(format!("Value {}", vc + 1))
                };
            }
        }
        out_matrix.push(vhdr);
    }

    // Pre-index leaf-to-leaf `(row_slot_idx, col_slot_idx) -> Vec<rec_idx>` in O(N) instead of
    // running `intersect_sorted_indices` across O(R * C * N) cells!
    let mut rec_to_row_leaf: Vec<Option<usize>> = vec![None; val_records.len()];
    for (r_idx, rslot) in row_slots.iter().enumerate() {
        if let PivotAxisSlot::Leaf { records, .. } = rslot {
            for &rec in records {
                rec_to_row_leaf[rec] = Some(r_idx);
            }
        }
    }
    let mut leaf_cell_records: HashMap<(usize, usize), Vec<usize>> = HashMap::new();
    for (c_idx, cslot) in col_slots.iter().enumerate() {
        if let PivotAxisSlot::Leaf { records, .. } = cslot {
            for &rec in records {
                if let Some(r_idx) = rec_to_row_leaf[rec] {
                    leaf_cell_records.entry((r_idx, c_idx)).or_default().push(rec);
                }
            }
        }
    }

    // 2. Build each row (grand total, row subtotals, and row leaves).
    for (r_idx, rslot) in row_slots.iter().enumerate() {
        let mut prow = vec![EvalScalar::text(""); total_out_cols];
        match rslot {
            PivotAxisSlot::GrandTotal => {
                prow[0] = EvalScalar::text(row_total_lbl);
            }
            PivotAxisSlot::Subtotal { prefix, .. } | PivotAxisSlot::Leaf { prefix, .. } => {
                for (c, k) in prefix.iter().enumerate() {
                    prow[c] = render_group_key_scalar(k);
                }
            }
        }

        let r_recs = rslot.records(&all_indices);
        let r_parent = rslot.parent_records(&all_indices);

        let mut write_slot = row_fields.cols;
        for (c_idx, cslot) in col_slots.iter().enumerate() {
            let c_recs = cslot.records(&all_indices);
            let cell_idxs_owned: Vec<usize>;
            let cell_idxs: &[usize] = match (rslot, cslot) {
                (PivotAxisSlot::GrandTotal, PivotAxisSlot::GrandTotal) => &all_indices,
                (PivotAxisSlot::GrandTotal, _) => c_recs,
                (_, PivotAxisSlot::GrandTotal) => r_recs,
                (PivotAxisSlot::Leaf { .. }, PivotAxisSlot::Leaf { .. }) => leaf_cell_records
                    .get(&(r_idx, c_idx))
                    .map_or(&[], Vec::as_slice),
                _ => {
                    cell_idxs_owned = intersect_sorted_indices(r_recs, c_recs);
                    &cell_idxs_owned
                }
            };
            if !cell_idxs.is_empty() {
                let c_parent = cslot.parent_records(&all_indices);
                let denom_idxs_owned: Option<Vec<usize>> = match relative_to {
                    0..=2 => None,
                    3 => Some(match (rslot, cslot) {
                        (PivotAxisSlot::GrandTotal, _) => c_parent.to_vec(),
                        (_, PivotAxisSlot::GrandTotal) => r_recs.to_vec(),
                        _ => intersect_sorted_indices(r_recs, c_parent),
                    }),
                    4 => Some(match (rslot, cslot) {
                        (_, PivotAxisSlot::GrandTotal) => r_parent.to_vec(),
                        (PivotAxisSlot::GrandTotal, _) => c_recs.to_vec(),
                        _ => intersect_sorted_indices(r_parent, c_recs),
                    }),
                    _ => None,
                };
                let denom_slice: &[usize] = match relative_to {
                    0 => c_recs,
                    1 => r_recs,
                    2 => &all_indices,
                    _ => denom_idxs_owned.as_deref().unwrap_or(&all_indices),
                };
                for vc in 0..values.cols {
                    let subset = collect_col_values(&val_records, cell_idxs, vc);
                    let denom_owned;
                    let denom = if relative_to == 2
                        || (relative_to == 0 && matches!(cslot, PivotAxisSlot::GrandTotal))
                        || (relative_to == 1 && matches!(rslot, PivotAxisSlot::GrandTotal))
                    {
                        &grand_vals[vc]
                    } else {
                        denom_owned = collect_col_values(&val_records, denom_slice, vc);
                        &denom_owned
                    };
                    prow[write_slot + vc] = aggregate_values(session, &functions[vc], &subset, denom);
                }
            }
            write_slot += values.cols;
        }
        out_matrix.push(prow);
    }

    let final_rows = out_matrix.len();
    let mut flat = Vec::with_capacity(final_rows * total_out_cols);
    for row in out_matrix {
        for cell in row {
            flat.push(cell);
        }
    }
    EvalValue::Array(Array2D::new(final_rows, total_out_cols, flat))
}
