//! Module 3: Functional & Relational Aggregation Functions (`LET`, `LAMBDA`, `ISOMITTED`,
//! `MAP`, `REDUCE`, `SCAN`, `MAKEARRAY`, `BYROW`, `BYCOL`, `PERCENTOF`, `GROUPBY`, `PIVOTBY`).

use std::cmp::Ordering;
use std::sync::Arc;

use rspreadsheet_locale::{NumberCulture, excel_float_eq};
use rspreadsheet_model::{CellError, SheetId};

use crate::ast::ExprAst;
use crate::eval::EvalSession;
use crate::value::{
    Array2D, EvalScalar, EvalValue, LambdaCallable, LexicalEnv, excel_scalar_eq, excel_sort_cmp,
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

fn fn_map(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 {
        return EvalValue::error(CellError::Value);
    }
    let callable = match extract_callable(&args[args.len() - 1]) {
        Ok(c) => c.clone(),
        Err(e) => return EvalValue::error(e),
    };
    let mut input_arrays = Vec::with_capacity(args.len() - 1);
    let mut rows = 1usize;
    let mut cols = 1usize;
    for (idx, arg) in args[..args.len() - 1].iter().enumerate() {
        let arr = match session.to_array(arg) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        };
        if idx == 0 {
            rows = arr.rows;
            cols = arr.cols;
        } else if arr.rows != rows || arr.cols != cols {
            return EvalValue::error(CellError::Value);
        }
        input_arrays.push(arr);
    }

    let mut out = Vec::with_capacity(rows * cols);
    let mut call_args = vec![EvalValue::Omitted; input_arrays.len()];
    for r in 0..rows {
        for c in 0..cols {
            for (k, arr) in input_arrays.iter().enumerate() {
                call_args[k] = EvalValue::Scalar(arr.get(r, c).clone());
            }
            let res = session.invoke_callable(&callable, &call_args);
            // Nested multi-cell array inside MAP returns `#CALC!` in Excel 365!
            if matches!(&res, EvalValue::Array(a) if !a.is_single()) {
                out.push(EvalScalar::Error(CellError::Calc));
            } else {
                out.push(session.to_scalar(&res));
            }
        }
    }
    if rows == 1 && cols == 1 {
        EvalValue::Scalar(out.pop().unwrap())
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
    let arr = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let callable = match extract_callable(&args[2]) {
        Ok(c) => c.clone(),
        Err(e) => return EvalValue::error(e),
    };

    let has_init = !args[0].is_omitted();
    let mut acc: EvalValue = if has_init {
        args[0].clone()
    } else {
        EvalValue::Scalar(arr.values[0].clone())
    };

    if !is_scan {
        let start_idx = if has_init { 0 } else { 1 };
        for item in &arr.values[start_idx..] {
            acc = session.invoke_callable(&callable, &[acc, EvalValue::Scalar(item.clone())]);
        }
        acc
    } else {
        let mut out = Vec::with_capacity(arr.values.len());
        for (idx, item) in arr.values.iter().enumerate() {
            if idx == 0 && !has_init {
                acc = EvalValue::Scalar(item.clone());
            } else {
                acc = session.invoke_callable(&callable, &[acc, EvalValue::Scalar(item.clone())]);
            }
            if matches!(&acc, EvalValue::Array(a) if !a.is_single()) {
                out.push(EvalScalar::Error(CellError::Calc));
            } else {
                out.push(session.to_scalar(&acc));
            }
        }
        EvalValue::Array(Array2D::new(arr.rows, arr.cols, out))
    }
}

fn fn_makearray(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let rows = match session.to_scalar(&args[0]).to_i64_trunc(date1904) {
        Ok(r) if r >= 1 => r as usize,
        Ok(_) => return EvalValue::error(CellError::Value),
        Err(e) => return EvalValue::error(e),
    };
    let cols = match session.to_scalar(&args[1]).to_i64_trunc(date1904) {
        Ok(c) if c >= 1 => c as usize,
        Ok(_) => return EvalValue::error(CellError::Value),
        Err(e) => return EvalValue::error(e),
    };
    if rows.saturating_mul(cols) > 4_194_304 {
        return EvalValue::error(CellError::Num);
    }
    let callable = match extract_callable(&args[2]) {
        Ok(c) => c.clone(),
        Err(e) => return EvalValue::error(e),
    };

    let mut out = Vec::with_capacity(rows * cols);
    for r in 1..=rows {
        for c in 1..=cols {
            let res = session.invoke_callable(
                &callable,
                &[EvalValue::number(r as f64), EvalValue::number(c as f64)],
            );
            if matches!(&res, EvalValue::Array(a) if !a.is_single()) {
                out.push(EvalScalar::Error(CellError::Calc));
            } else {
                out.push(session.to_scalar(&res));
            }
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
    let arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    if args.len() == 1 || args[1].is_omitted() {
        return EvalValue::Array(arr);
    }
    let callable = match extract_callable(&args[1]) {
        Ok(c) => c.clone(),
        Err(e) => return EvalValue::error(e),
    };

    if by_row {
        let mut out = Vec::with_capacity(arr.rows);
        for r in 0..arr.rows {
            let slice: Vec<EvalScalar> = (0..arr.cols).map(|c| arr.get(r, c).clone()).collect();
            let row_arr = EvalValue::Array(Array2D::new(1, arr.cols, slice));
            let res = session.invoke_callable(&callable, &[row_arr]);
            if matches!(&res, EvalValue::Array(a) if !a.is_single()) {
                return EvalValue::error(CellError::Calc);
            }
            out.push(session.to_scalar(&res));
        }
        EvalValue::Array(Array2D::new(arr.rows, 1, out))
    } else {
        let mut out = Vec::with_capacity(arr.cols);
        for c in 0..arr.cols {
            let slice: Vec<EvalScalar> = (0..arr.rows).map(|r| arr.get(r, c).clone()).collect();
            let col_arr = EvalValue::Array(Array2D::new(arr.rows, 1, slice));
            let res = session.invoke_callable(&callable, &[col_arr]);
            if matches!(&res, EvalValue::Array(a) if !a.is_single()) {
                return EvalValue::error(CellError::Calc);
            }
            out.push(session.to_scalar(&res));
        }
        EvalValue::Array(Array2D::new(1, arr.cols, out))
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
) -> Result<(bool /* input_has_headers */, bool /* show_headers */), CellError> {
    let date1904 = session.date1904();
    let mode = match arg {
        None | Some(EvalValue::Omitted) => {
            if auto_detect_has_header(values) {
                1
            } else {
                0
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
        if k == 0 || (k.unsigned_abs() as usize) > max_col_1based {
            return Err(CellError::Value);
        }
        let col_idx = (k.unsigned_abs() as usize) - 1;
        specs.push((col_idx, k > 0));
    }
    Ok(specs)
}

fn group_key_scalar_eq(a: &EvalScalar, b: &EvalScalar) -> bool {
    match (a, b) {
        (EvalScalar::Empty, EvalScalar::Empty) => true,
        (EvalScalar::Empty, _) | (_, EvalScalar::Empty) => false,
        (EvalScalar::Error(e1), EvalScalar::Error(e2)) => e1 == e2,
        _ => excel_scalar_eq(a, b).unwrap_or(false),
    }
}

fn key_tuple_eq(a: &[EvalScalar], b: &[EvalScalar]) -> bool {
    a.len() == b.len()
        && a.iter()
            .zip(b.iter())
            .all(|(x, y)| group_key_scalar_eq(x, y))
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
    let callable = match extract_callable(&args[2]) {
        Ok(c) => c.clone(),
        Err(e) => return EvalValue::error(e),
    };

    let (input_has_headers, show_headers) =
        match parse_field_headers_mode(session, args.get(3), &values) {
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
            let mut mask = Vec::with_capacity(farr.rows);
            for sc in &farr.values {
                match sc.to_bool() {
                    Ok(b) => mask.push(b),
                    Err(e) => return EvalValue::error(e),
                }
            }
            Some(mask)
        }
    };

    let data_start_row = usize::from(input_has_headers);
    if data_start_row >= row_fields.rows {
        return EvalValue::error(CellError::Calc);
    }

    // Group active data rows by `row_fields` tuple, preserving `EvalScalar::Empty` both in keys
    // (for sort-last & distinct subtotaling) and in value vectors (so `AVERAGE` over blank groups returns `#DIV/0!` and `LAMBDA` runs!).
    struct GroupBucket {
        key: Vec<EvalScalar>,
        val_cols: Vec<Vec<EvalScalar>>,
    }
    let mut groups: Vec<GroupBucket> = Vec::new();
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

        for (vc, gcol) in grand_val_cols.iter_mut().enumerate().take(values.cols) {
            gcol.push(values.get(r, vc).clone());
        }

        let pos = groups.iter().position(|g| key_tuple_eq(&g.key, &key));
        let bucket = match pos {
            Some(idx) => &mut groups[idx],
            None => {
                groups.push(GroupBucket {
                    key,
                    val_cols: vec![Vec::new(); values.cols],
                });
                groups.last_mut().unwrap()
            }
        };
        for (vc, bcol) in bucket.val_cols.iter_mut().enumerate().take(values.cols) {
            bcol.push(values.get(r, vc).clone());
        }
    }

    if groups.is_empty() {
        return EvalValue::error(CellError::Calc);
    }

    // Keep raw `g.key` (including `EvalScalar::Empty`) in `body_rows` until sorting & subtotal grouping complete!
    let mut body_rows: Vec<Vec<EvalScalar>> = Vec::with_capacity(groups.len());
    for g in &groups {
        let mut row = Vec::with_capacity(out_cols);
        row.extend(g.key.iter().cloned());
        for vc in 0..values.cols {
            let agg = aggregate_values(session, &callable, &g.val_cols[vc], &grand_val_cols[vc]);
            row.push(agg);
        }
        body_rows.push(row);
    }

    let effective_sorts: Vec<(usize, bool)> = if sort_specs.is_empty() {
        (0..row_fields.cols).map(|c| (c, true)).collect()
    } else {
        sort_specs
    };
    body_rows.sort_by(|ra, rb| {
        for &(col_idx, asc) in &effective_sorts {
            let ord = excel_sort_cmp(&ra[col_idx], &rb[col_idx], asc);
            if ord != Ordering::Equal {
                return ord;
            }
        }
        Ordering::Equal
    });

    let want_subtotals = total_depth.abs() == 2 && row_fields.cols >= 2;
    let totals_on_top = total_depth < 0;

    let mut rendered_rows: Vec<Vec<EvalScalar>> = Vec::new();
    if show_headers {
        let mut hdr = Vec::with_capacity(out_cols);
        for c in 0..row_fields.cols {
            if input_has_headers {
                let h = row_fields.get(0, c);
                hdr.push(if h.is_empty() {
                    EvalScalar::text("")
                } else {
                    h.clone()
                });
            } else {
                hdr.push(EvalScalar::text(format!("Row Field {}", c + 1)));
            }
        }
        for c in 0..values.cols {
            if input_has_headers {
                let h = values.get(0, c);
                hdr.push(if h.is_empty() {
                    EvalScalar::text("")
                } else {
                    h.clone()
                });
            } else {
                hdr.push(EvalScalar::text(format!("Value {}", c + 1)));
            }
        }
        rendered_rows.push(hdr);
    }

    let grand_row_opt: Option<Vec<EvalScalar>> = if total_depth != 0 {
        // Secondary label columns on `Total` row use `""` (not `EvalScalar::Empty` which spills as `0`)!
        let mut gr = vec![EvalScalar::text(""); out_cols];
        gr[0] = EvalScalar::text(total_label(session));
        for vc in 0..values.cols {
            gr[row_fields.cols + vc] =
                aggregate_values(session, &callable, &grand_val_cols[vc], &grand_val_cols[vc]);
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

    if !want_subtotals {
        for r in body_rows {
            rendered_rows.push(materialize_body_row_keys(r, row_fields.cols));
        }
    } else {
        let mut start = 0usize;
        while start < body_rows.len() {
            let outer_key = body_rows[start][0].clone();
            let mut end = start + 1;
            while end < body_rows.len() && group_key_scalar_eq(&body_rows[end][0], &outer_key) {
                end += 1;
            }
            let mut sub_cols: Vec<Vec<EvalScalar>> = vec![Vec::new(); values.cols];
            for g in &groups {
                if group_key_scalar_eq(&g.key[0], &outer_key) {
                    for vc in 0..values.cols {
                        sub_cols[vc].extend(g.val_cols[vc].iter().cloned());
                    }
                }
            }
            let mut sub_row = vec![EvalScalar::text(""); out_cols];
            sub_row[0] = render_group_key_scalar(&outer_key);
            sub_row[1] = EvalScalar::text(total_label(session));
            for vc in 0..values.cols {
                sub_row[row_fields.cols + vc] =
                    aggregate_values(session, &callable, &sub_cols[vc], &grand_val_cols[vc]);
            }

            if totals_on_top {
                rendered_rows.push(sub_row);
                for r in &body_rows[start..end] {
                    rendered_rows.push(materialize_body_row_keys(r.clone(), row_fields.cols));
                }
            } else {
                for r in &body_rows[start..end] {
                    rendered_rows.push(materialize_body_row_keys(r.clone(), row_fields.cols));
                }
                rendered_rows.push(sub_row);
            }
            start = end;
        }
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

/// Excel labels the totals in the language it runs in.
fn total_label(session: &EvalSession<'_>) -> &'static str {
    if *session.culture == NumberCulture::VI_VN_PINNED {
        "Tổng"
    } else {
        "Total"
    }
}

/// Excel 365 `PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order], [col_total_depth], [col_sort_order], [filter_array], [relative_to])`.
fn fn_pivotby(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 4 || args.len() > 11 {
        return EvalValue::error(CellError::Value);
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
    let callable = match extract_callable(&args[3]) {
        Ok(c) => c.clone(),
        Err(e) => return EvalValue::error(e),
    };

    let (input_has_headers, show_headers) =
        match parse_field_headers_mode(session, args.get(4), &values) {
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
    let row_sort_order = match args.get(6) {
        None | Some(EvalValue::Omitted) => None,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(0) => return EvalValue::error(CellError::Value),
            Ok(s) => Some(s),
            Err(e) => return EvalValue::error(e),
        },
    };
    let col_total_depth = match args.get(7) {
        None | Some(EvalValue::Omitted) => 1i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(d) if (-2..=2).contains(&d) => d,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };
    let col_sort_order = match args.get(8) {
        None | Some(EvalValue::Omitted) => None,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(0) => return EvalValue::error(CellError::Value),
            Ok(s) => Some(s),
            Err(e) => return EvalValue::error(e),
        },
    };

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
            let mut mask = Vec::with_capacity(farr.rows);
            for sc in &farr.values {
                match sc.to_bool() {
                    Ok(b) => mask.push(b),
                    Err(e) => return EvalValue::error(e),
                }
            }
            Some(mask)
        }
    };

    let data_start_row = usize::from(input_has_headers);
    if data_start_row >= values.rows {
        return EvalValue::error(CellError::Calc);
    }

    let mut row_keys: Vec<Vec<EvalScalar>> = Vec::new();
    let mut col_keys: Vec<Vec<EvalScalar>> = Vec::new();
    let mut active_records: Vec<(usize, usize, Vec<EvalScalar>)> = Vec::new();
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

        let ri = match row_keys.iter().position(|k| key_tuple_eq(k, &rk)) {
            Some(i) => i,
            None => {
                row_keys.push(rk);
                row_keys.len() - 1
            }
        };
        let ci = match col_keys.iter().position(|k| key_tuple_eq(k, &ck)) {
            Some(i) => i,
            None => {
                col_keys.push(ck);
                col_keys.len() - 1
            }
        };

        let mut rec_vals = Vec::with_capacity(values.cols);
        for (vc, gcol) in grand_vals.iter_mut().enumerate().take(values.cols) {
            let sc = values.get(r, vc).clone();
            gcol.push(sc.clone());
            rec_vals.push(sc);
        }
        active_records.push((ri, ci, rec_vals));
    }

    if row_keys.is_empty() || col_keys.is_empty() {
        return EvalValue::error(CellError::Calc);
    }

    let mut row_order: Vec<usize> = (0..row_keys.len()).collect();
    let row_asc = row_sort_order.map_or(true, |s| s > 0);
    let row_sort_col = row_sort_order
        .map(|s| (s.unsigned_abs() as usize).saturating_sub(1))
        .unwrap_or(0)
        .min(row_fields.cols.saturating_sub(1));
    row_order.sort_by(|&a, &b| {
        let ord = excel_sort_cmp(&row_keys[a][row_sort_col], &row_keys[b][row_sort_col], row_asc);
        if ord != Ordering::Equal {
            return ord;
        }
        for c in 0..row_fields.cols {
            let o = excel_sort_cmp(&row_keys[a][c], &row_keys[b][c], row_asc);
            if o != Ordering::Equal {
                return o;
            }
        }
        Ordering::Equal
    });

    let mut col_order: Vec<usize> = (0..col_keys.len()).collect();
    let col_asc = col_sort_order.map_or(true, |s| s > 0);
    let col_sort_lvl = col_sort_order
        .map(|s| (s.unsigned_abs() as usize).saturating_sub(1))
        .unwrap_or(0)
        .min(col_fields.cols.saturating_sub(1));
    col_order.sort_by(|&a, &b| {
        let ord = excel_sort_cmp(&col_keys[a][col_sort_lvl], &col_keys[b][col_sort_lvl], col_asc);
        if ord != Ordering::Equal {
            return ord;
        }
        for c in 0..col_fields.cols {
            let o = excel_sort_cmp(&col_keys[a][c], &col_keys[b][c], col_asc);
            if o != Ordering::Equal {
                return o;
            }
        }
        Ordering::Equal
    });

    let num_r_groups = row_order.len();
    let num_c_groups = col_order.len();
    let has_col_grand = col_total_depth != 0;
    let col_grand_left = col_total_depth < 0;
    let has_row_grand = row_total_depth != 0;
    let row_grand_top = row_total_depth < 0;

    let data_col_groups = num_c_groups + usize::from(has_col_grand);
    let total_out_cols = row_fields.cols + data_col_groups * values.cols;

    let mut out_matrix: Vec<Vec<EvalScalar>> = Vec::new();

    // 1. Build top column-group header rows (`col_fields.cols` rows) with `""` in structural corner/padding cells!
    for lvl in 0..col_fields.cols {
        let mut hrow = vec![EvalScalar::text(""); total_out_cols];
        if lvl == col_fields.cols - 1 && show_headers {
            for (rc, slot) in hrow.iter_mut().enumerate().take(row_fields.cols) {
                *slot = if input_has_headers {
                    let h = row_fields.get(0, rc);
                    if h.is_empty() {
                        EvalScalar::text("")
                    } else {
                        h.clone()
                    }
                } else {
                    EvalScalar::text(format!("Row Field {}", rc + 1))
                };
            }
        }

        let mut write_col_slot = row_fields.cols;
        if has_col_grand && col_grand_left {
            if lvl == 0 {
                hrow[write_col_slot] = EvalScalar::text(total_label(session));
            }
            write_col_slot += values.cols;
        }
        for &cg in &col_order {
            if let Some(val) = col_keys[cg].get(lvl) {
                hrow[write_col_slot] = render_group_key_scalar(val);
            }
            write_col_slot += values.cols;
        }
        if has_col_grand && !col_grand_left && lvl == 0 {
            hrow[write_col_slot] = EvalScalar::text(total_label(session));
        }
        out_matrix.push(hrow);
    }

    if values.cols > 1 && show_headers {
        let mut vhdr = vec![EvalScalar::text(""); total_out_cols];
        for dg in 0..data_col_groups {
            for vc in 0..values.cols {
                vhdr[row_fields.cols + dg * values.cols + vc] = if input_has_headers {
                    let h = values.get(0, vc);
                    if h.is_empty() {
                        EvalScalar::text("")
                    } else {
                        h.clone()
                    }
                } else {
                    EvalScalar::text(format!("Value {}", vc + 1))
                };
            }
        }
        out_matrix.push(vhdr);
    }

    let build_grand_row = |sess: &mut EvalSession<'_>| -> Vec<EvalScalar> {
        let mut grow = vec![EvalScalar::text(""); total_out_cols];
        grow[0] = EvalScalar::text(total_label(sess));

        let mut write_slot = row_fields.cols;
        if has_col_grand && col_grand_left {
            for vc in 0..values.cols {
                grow[write_slot + vc] =
                    aggregate_values(sess, &callable, &grand_vals[vc], &grand_vals[vc]);
            }
            write_slot += values.cols;
        }
        for &cg in &col_order {
            for vc in 0..values.cols {
                let subset: Vec<EvalScalar> = active_records
                    .iter()
                    .filter(|&&(_, ci, _)| ci == cg)
                    .map(|(_, _, rv)| rv[vc].clone())
                    .collect();
                if !subset.is_empty() {
                    grow[write_slot + vc] =
                        aggregate_values(sess, &callable, &subset, &grand_vals[vc]);
                }
            }
            write_slot += values.cols;
        }
        if has_col_grand && !col_grand_left {
            for vc in 0..values.cols {
                grow[write_slot + vc] =
                    aggregate_values(sess, &callable, &grand_vals[vc], &grand_vals[vc]);
            }
        }
        grow
    };

    if has_row_grand && row_grand_top {
        out_matrix.push(build_grand_row(session));
    }

    // 2. Build each row-group row (`""` for empty pivot intersections with 0 matching records!)
    for &rg in row_order.iter().take(num_r_groups) {
        let mut prow = vec![EvalScalar::text(""); total_out_cols];
        for c in 0..row_fields.cols {
            prow[c] = render_group_key_scalar(&row_keys[rg][c]);
        }

        let mut write_slot = row_fields.cols;
        if has_col_grand && col_grand_left {
            for vc in 0..values.cols {
                let row_all: Vec<EvalScalar> = active_records
                    .iter()
                    .filter(|&&(ri, _, _)| ri == rg)
                    .map(|(_, _, rv)| rv[vc].clone())
                    .collect();
                if !row_all.is_empty() {
                    prow[write_slot + vc] =
                        aggregate_values(session, &callable, &row_all, &grand_vals[vc]);
                }
            }
            write_slot += values.cols;
        }

        for &cg in &col_order {
            for vc in 0..values.cols {
                let cell_subset: Vec<EvalScalar> = active_records
                    .iter()
                    .filter(|&&(ri, ci, _)| ri == rg && ci == cg)
                    .map(|(_, _, rv)| rv[vc].clone())
                    .collect();
                if !cell_subset.is_empty() {
                    prow[write_slot + vc] =
                        aggregate_values(session, &callable, &cell_subset, &grand_vals[vc]);
                }
            }
            write_slot += values.cols;
        }

        if has_col_grand && !col_grand_left {
            for vc in 0..values.cols {
                let row_all: Vec<EvalScalar> = active_records
                    .iter()
                    .filter(|&&(ri, _, _)| ri == rg)
                    .map(|(_, _, rv)| rv[vc].clone())
                    .collect();
                if !row_all.is_empty() {
                    prow[write_slot + vc] =
                        aggregate_values(session, &callable, &row_all, &grand_vals[vc]);
                }
            }
        }
        out_matrix.push(prow);
    }

    if has_row_grand && !row_grand_top {
        out_matrix.push(build_grand_row(session));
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
