//! Module 2: Dynamic Array Functions (`FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`,
//! `RANDARRAY`, `VSTACK`, `HSTACK`, `TOCOL`, `TOROW`, `WRAPROWS`, `WRAPCOLS`, `TAKE`, `DROP`,
//! `CHOOSEROWS`, `CHOOSECOLS`, `EXPAND`, `TRIMRANGE`).

use std::cmp::Ordering;

use rspreadsheet_model::{CellError, VisualRect};

use crate::eval::EvalSession;
use crate::value::{
    Array2D, EvalScalar, EvalValue, ResolvedRef, excel_scalar_eq, excel_sort_cmp,
};

pub fn try_eval_eager(
    session: &mut EvalSession<'_>,
    upper_name: &str,
    args: &[EvalValue],
) -> Option<EvalValue> {
    match upper_name {
        "FILTER" => Some(fn_filter(session, args)),
        "SORT" => Some(fn_sort(session, args)),
        "SORTBY" => Some(fn_sortby(session, args)),
        "UNIQUE" => Some(fn_unique(session, args)),
        "SEQUENCE" => Some(fn_sequence(session, args)),
        "RANDARRAY" => Some(fn_randarray(session, args)),
        "VSTACK" => Some(fn_vstack(session, args)),
        "HSTACK" => Some(fn_hstack(session, args)),
        "TOCOL" => Some(fn_tocol_or_torow(session, args, true)),
        "TOROW" => Some(fn_tocol_or_torow(session, args, false)),
        "WRAPROWS" => Some(fn_wrap(session, args, true)),
        "WRAPCOLS" => Some(fn_wrap(session, args, false)),
        "TAKE" => Some(fn_take_or_drop(session, args, true)),
        "DROP" => Some(fn_take_or_drop(session, args, false)),
        "CHOOSEROWS" => Some(fn_choose_rows_or_cols(session, args, true)),
        "CHOOSECOLS" => Some(fn_choose_rows_or_cols(session, args, false)),
        "EXPAND" => Some(fn_expand(session, args)),
        "TRIMRANGE" => Some(fn_trimrange(session, args)),
        _ => None,
    }
}

#[inline]
fn empty_to_zero(sc: EvalScalar) -> EvalScalar {
    if sc.is_empty() {
        EvalScalar::Number(0.0)
    } else {
        sc
    }
}

fn fn_filter(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let inc = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };

    // Propagate any error inside `include` first (Excel rule)
    for sc in &inc.values {
        if let Some(e) = sc.as_error() {
            return EvalValue::error(e);
        }
    }

    if inc.cols == 1 && inc.rows == arr.rows {
        // Filter rows
        let mut kept_rows = Vec::new();
        for r in 0..arr.rows {
            match inc.get(r, 0).to_bool() {
                Ok(true) => kept_rows.push(r),
                Ok(false) => {}
                Err(e) => return EvalValue::error(e),
            }
        }
        if kept_rows.is_empty() {
            return match args.get(2) {
                None | Some(EvalValue::Omitted) => EvalValue::error(CellError::Calc),
                Some(fallback) => fallback.clone(),
            };
        }
        let mut out = Vec::with_capacity(kept_rows.len() * arr.cols);
        for &r in &kept_rows {
            for c in 0..arr.cols {
                out.push(empty_to_zero(arr.get(r, c).clone()));
            }
        }
        EvalValue::Array(Array2D::new(kept_rows.len(), arr.cols, out))
    } else if inc.rows == 1 && inc.cols == arr.cols {
        // Filter columns
        let mut kept_cols = Vec::new();
        for c in 0..arr.cols {
            match inc.get(0, c).to_bool() {
                Ok(true) => kept_cols.push(c),
                Ok(false) => {}
                Err(e) => return EvalValue::error(e),
            }
        }
        if kept_cols.is_empty() {
            return match args.get(2) {
                None | Some(EvalValue::Omitted) => EvalValue::error(CellError::Calc),
                Some(fallback) => fallback.clone(),
            };
        }
        let mut out = Vec::with_capacity(arr.rows * kept_cols.len());
        for r in 0..arr.rows {
            for &c in &kept_cols {
                out.push(empty_to_zero(arr.get(r, c).clone()));
            }
        }
        EvalValue::Array(Array2D::new(arr.rows, kept_cols.len(), out))
    } else {
        EvalValue::error(CellError::Value)
    }
}

fn fn_sort(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 4 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let by_col = match args.get(3) {
        None | Some(EvalValue::Omitted) => false,
        Some(v) => match session.to_scalar(v).to_bool() {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };

    let key_limit = if by_col { arr.rows } else { arr.cols };

    // `sort_index` can be a single integer or a 1D array `{1, 2}`
    let sort_indices: Vec<usize> = match args.get(1) {
        None | Some(EvalValue::Omitted) => vec![0],
        Some(v) => {
            let idx_arr = match session.to_array(v) {
                Ok(a) => a,
                Err(e) => return EvalValue::error(e),
            };
            if idx_arr.rows > 1 && idx_arr.cols > 1 {
                return EvalValue::error(CellError::Value);
            }
            let mut out = Vec::with_capacity(idx_arr.values.len());
            for sc in &idx_arr.values {
                let k = match sc.to_i64_trunc(date1904) {
                    Ok(i) => i,
                    Err(e) => return EvalValue::error(e),
                };
                if k < 1 || (k as usize) > key_limit {
                    return EvalValue::error(CellError::Value);
                }
                out.push((k as usize) - 1);
            }
            out
        }
    };

    // `sort_order` (`1` ascending, `-1` descending) can be scalar or matching 1D array
    let sort_orders: Vec<bool> = match args.get(2) {
        None | Some(EvalValue::Omitted) => vec![true; sort_indices.len()],
        Some(v) => {
            let ord_arr = match session.to_array(v) {
                Ok(a) => a,
                Err(e) => return EvalValue::error(e),
            };
            if ord_arr.rows > 1 && ord_arr.cols > 1 {
                return EvalValue::error(CellError::Value);
            }
            let mut out = Vec::with_capacity(ord_arr.values.len());
            for sc in &ord_arr.values {
                match sc.to_i64_trunc(date1904) {
                    Ok(1) => out.push(true),
                    Ok(-1) => out.push(false),
                    Ok(_) => return EvalValue::error(CellError::Value),
                    Err(e) => return EvalValue::error(e),
                }
            }
            out
        }
    };

    if !by_col {
        let mut perm: Vec<usize> = (0..arr.rows).collect();
        perm.sort_by(|&ra, &rb| {
            for (i, &col_idx) in sort_indices.iter().enumerate() {
                let asc = sort_orders.get(i).copied().unwrap_or_else(|| *sort_orders.last().unwrap_or(&true));
                let ord = excel_sort_cmp(arr.get(ra, col_idx), arr.get(rb, col_idx), asc);
                if ord != Ordering::Equal {
                    return ord;
                }
            }
            Ordering::Equal
        });
        let mut out = Vec::with_capacity(arr.rows * arr.cols);
        for r in perm {
            for c in 0..arr.cols {
                out.push(empty_to_zero(arr.get(r, c).clone()));
            }
        }
        EvalValue::Array(Array2D::new(arr.rows, arr.cols, out))
    } else {
        let mut perm: Vec<usize> = (0..arr.cols).collect();
        perm.sort_by(|&ca, &cb| {
            for (i, &row_idx) in sort_indices.iter().enumerate() {
                let asc = sort_orders.get(i).copied().unwrap_or_else(|| *sort_orders.last().unwrap_or(&true));
                let ord = excel_sort_cmp(arr.get(row_idx, ca), arr.get(row_idx, cb), asc);
                if ord != Ordering::Equal {
                    return ord;
                }
            }
            Ordering::Equal
        });
        let mut out = Vec::with_capacity(arr.rows * arr.cols);
        for r in 0..arr.rows {
            for &c in &perm {
                out.push(empty_to_zero(arr.get(r, c).clone()));
            }
        }
        EvalValue::Array(Array2D::new(arr.rows, arr.cols, out))
    }
}

fn fn_sortby(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };

    let first_by = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };

    // Determine orientation from `by_array1`
    let by_rows = if first_by.cols == 1 && first_by.rows == arr.rows {
        true
    } else if first_by.rows == 1 && first_by.cols == arr.cols {
        false
    } else {
        return EvalValue::error(CellError::Value);
    };

    let target_len = if by_rows { arr.rows } else { arr.cols };
    let mut keys: Vec<(Vec<EvalScalar>, bool)> = Vec::new();
    let mut i = 1usize;
    while i < args.len() {
        let by_arr = match session.to_array(&args[i]) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        };
        let valid_shape = if by_rows {
            by_arr.cols == 1 && by_arr.rows == target_len
        } else {
            by_arr.rows == 1 && by_arr.cols == target_len
        };
        if !valid_shape {
            return EvalValue::error(CellError::Value);
        }

        let asc = if i + 1 < args.len() {
            match &args[i + 1] {
                EvalValue::Omitted => {
                    i += 2;
                    true
                }
                other => {
                    let ord = match session.to_scalar(other).to_i64_trunc(date1904) {
                        Ok(1) => true,
                        Ok(-1) => false,
                        Ok(_) => return EvalValue::error(CellError::Value),
                        Err(e) => return EvalValue::error(e),
                    };
                    i += 2;
                    ord
                }
            }
        } else {
            i += 1;
            true
        };
        keys.push((by_arr.values, asc));
    }

    let mut perm: Vec<usize> = (0..target_len).collect();
    perm.sort_by(|&a, &b| {
        for (kvec, asc) in &keys {
            let ord = excel_sort_cmp(&kvec[a], &kvec[b], *asc);
            if ord != Ordering::Equal {
                return ord;
            }
        }
        Ordering::Equal
    });

    if by_rows {
        let mut out = Vec::with_capacity(arr.rows * arr.cols);
        for r in perm {
            for c in 0..arr.cols {
                out.push(empty_to_zero(arr.get(r, c).clone()));
            }
        }
        EvalValue::Array(Array2D::new(arr.rows, arr.cols, out))
    } else {
        let mut out = Vec::with_capacity(arr.rows * arr.cols);
        for r in 0..arr.rows {
            for &c in &perm {
                out.push(empty_to_zero(arr.get(r, c).clone()));
            }
        }
        EvalValue::Array(Array2D::new(arr.rows, arr.cols, out))
    }
}

fn fn_unique(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let by_col = match args.get(1) {
        None | Some(EvalValue::Omitted) => false,
        Some(v) => match session.to_scalar(v).to_bool() {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };
    let exactly_once = match args.get(2) {
        None | Some(EvalValue::Omitted) => false,
        Some(v) => match session.to_scalar(v).to_bool() {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };

    if !by_col {
        let mut groups: Vec<(usize /* first_row */, usize /* count */)> = Vec::new();
        for r in 0..arr.rows {
            let mut matched = None;
            for (g_idx, &(first_r, _)) in groups.iter().enumerate() {
                if slices_excel_eq_row(&arr, r, first_r) {
                    matched = Some(g_idx);
                    break;
                }
            }
            if let Some(gi) = matched {
                groups[gi].1 += 1;
            } else {
                groups.push((r, 1));
            }
        }

        let chosen: Vec<usize> = groups
            .into_iter()
            .filter_map(|(r, cnt)| {
                if !exactly_once || cnt == 1 {
                    Some(r)
                } else {
                    None
                }
            })
            .collect();

        if chosen.is_empty() {
            return EvalValue::error(CellError::Calc);
        }
        let mut out = Vec::with_capacity(chosen.len() * arr.cols);
        for r in chosen.iter().copied() {
            for c in 0..arr.cols {
                out.push(empty_to_zero(arr.get(r, c).clone()));
            }
        }
        EvalValue::Array(Array2D::new(chosen.len(), arr.cols, out))
    } else {
        let mut groups: Vec<(usize /* first_col */, usize /* count */)> = Vec::new();
        for c in 0..arr.cols {
            let mut matched = None;
            for (g_idx, &(first_c, _)) in groups.iter().enumerate() {
                if slices_excel_eq_col(&arr, c, first_c) {
                    matched = Some(g_idx);
                    break;
                }
            }
            if let Some(gi) = matched {
                groups[gi].1 += 1;
            } else {
                groups.push((c, 1));
            }
        }

        let chosen: Vec<usize> = groups
            .into_iter()
            .filter_map(|(c, cnt)| {
                if !exactly_once || cnt == 1 {
                    Some(c)
                } else {
                    None
                }
            })
            .collect();

        if chosen.is_empty() {
            return EvalValue::error(CellError::Calc);
        }
        let mut out = Vec::with_capacity(arr.rows * chosen.len());
        for r in 0..arr.rows {
            for &c in &chosen {
                out.push(empty_to_zero(arr.get(r, c).clone()));
            }
        }
        EvalValue::Array(Array2D::new(arr.rows, chosen.len(), out))
    }
}

fn slices_excel_eq_row(arr: &Array2D, r1: usize, r2: usize) -> bool {
    for c in 0..arr.cols {
        if !scalars_same_for_unique(arr.get(r1, c), arr.get(r2, c)) {
            return false;
        }
    }
    true
}

fn slices_excel_eq_col(arr: &Array2D, c1: usize, c2: usize) -> bool {
    for r in 0..arr.rows {
        if !scalars_same_for_unique(arr.get(r, c1), arr.get(r, c2)) {
            return false;
        }
    }
    true
}

fn scalars_same_for_unique(a: &EvalScalar, b: &EvalScalar) -> bool {
    match (a, b) {
        (EvalScalar::Error(e1), EvalScalar::Error(e2)) => e1 == e2,
        (EvalScalar::Empty, EvalScalar::Empty) => true,
        // Note: in `UNIQUE`, `Empty` and `0` are DISTINCT (`Empty != 0`)!
        (EvalScalar::Empty, _) | (_, EvalScalar::Empty) => false,
        _ => excel_scalar_eq(a, b).unwrap_or(false),
    }
}

fn fn_sequence(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 4 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let rows = match &args[0] {
        EvalValue::Omitted => 1i64,
        v => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(r) => r,
            Err(e) => return EvalValue::error(e),
        },
    };
    let cols = match args.get(1) {
        None | Some(EvalValue::Omitted) => 1i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(c) => c,
            Err(e) => return EvalValue::error(e),
        },
    };
    if rows < 0 || cols < 0 {
        return EvalValue::error(CellError::Value);
    }
    if rows == 0 || cols == 0 {
        return EvalValue::error(CellError::Calc);
    }
    let total = (rows as usize).saturating_mul(cols as usize);
    if total > 4_194_304 {
        return EvalValue::error(CellError::Num);
    }

    let start = match args.get(2) {
        None | Some(EvalValue::Omitted) => 1.0,
        Some(v) => match session.to_scalar(v).to_number(date1904) {
            Ok(s) => s,
            Err(e) => return EvalValue::error(e),
        },
    };
    let step = match args.get(3) {
        None | Some(EvalValue::Omitted) => 1.0,
        Some(v) => match session.to_scalar(v).to_number(date1904) {
            Ok(s) => s,
            Err(e) => return EvalValue::error(e),
        },
    };

    let mut out = Vec::with_capacity(total);
    for i in 0..total {
        out.push(EvalScalar::from_f64(start + (i as f64) * step));
    }
    EvalValue::Array(Array2D::new(rows as usize, cols as usize, out))
}

fn fn_randarray(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() > 5 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let rows = match args.first() {
        None | Some(EvalValue::Omitted) => 1i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(r) => r,
            Err(e) => return EvalValue::error(e),
        },
    };
    let cols = match args.get(1) {
        None | Some(EvalValue::Omitted) => 1i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(c) => c,
            Err(e) => return EvalValue::error(e),
        },
    };
    if rows < 0 || cols < 0 {
        return EvalValue::error(CellError::Value);
    }
    if rows == 0 || cols == 0 {
        return EvalValue::error(CellError::Calc);
    }

    let min_v = match args.get(2) {
        None | Some(EvalValue::Omitted) => 0.0,
        Some(v) => match session.to_scalar(v).to_number(date1904) {
            Ok(m) => m,
            Err(e) => return EvalValue::error(e),
        },
    };
    let max_v = match args.get(3) {
        None | Some(EvalValue::Omitted) => 1.0,
        Some(v) => match session.to_scalar(v).to_number(date1904) {
            Ok(m) => m,
            Err(e) => return EvalValue::error(e),
        },
    };
    if min_v > max_v {
        return EvalValue::error(CellError::Value);
    }

    let whole = match args.get(4) {
        None | Some(EvalValue::Omitted) => false,
        Some(v) => match session.to_scalar(v).to_bool() {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };

    if whole && (min_v.fract() != 0.0 || max_v.fract() != 0.0) {
        return EvalValue::error(CellError::Value);
    }

    let total = (rows as usize).saturating_mul(cols as usize);
    if total > 4_194_304 {
        return EvalValue::error(CellError::Num);
    }

    let mut out = Vec::with_capacity(total);
    for _ in 0..total {
        let u = session.next_rand_f64();
        let val = if whole {
            let span = (max_v - min_v + 1.0).max(1.0);
            (min_v + (u * span).floor()).min(max_v)
        } else {
            min_v + u * (max_v - min_v)
        };
        out.push(EvalScalar::from_f64(val));
    }
    EvalValue::Array(Array2D::new(rows as usize, cols as usize, out))
}

fn fn_vstack(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let mut blocks = Vec::with_capacity(args.len());
    let mut total_rows = 0usize;
    let mut max_cols = 1usize;

    for arg in args {
        if arg.is_omitted() {
            continue;
        }
        let arr = match session.to_array(arg) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        };
        total_rows += arr.rows;
        max_cols = max_cols.max(arr.cols);
        blocks.push(arr);
    }
    if blocks.is_empty() {
        return EvalValue::error(CellError::Value);
    }

    let mut out = Vec::with_capacity(total_rows * max_cols);
    for b in blocks {
        for r in 0..b.rows {
            for c in 0..max_cols {
                if c < b.cols {
                    out.push(empty_to_zero(b.get(r, c).clone()));
                } else {
                    out.push(EvalScalar::Error(CellError::NA));
                }
            }
        }
    }
    EvalValue::Array(Array2D::new(total_rows, max_cols, out))
}

fn fn_hstack(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let mut blocks = Vec::with_capacity(args.len());
    let mut max_rows = 1usize;
    let mut total_cols = 0usize;

    for arg in args {
        if arg.is_omitted() {
            continue;
        }
        let arr = match session.to_array(arg) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        };
        max_rows = max_rows.max(arr.rows);
        total_cols += arr.cols;
        blocks.push(arr);
    }
    if blocks.is_empty() {
        return EvalValue::error(CellError::Value);
    }

    let mut out = Vec::with_capacity(max_rows * total_cols);
    for r in 0..max_rows {
        for b in &blocks {
            for c in 0..b.cols {
                if r < b.rows {
                    out.push(empty_to_zero(b.get(r, c).clone()));
                } else {
                    out.push(EvalScalar::Error(CellError::NA));
                }
            }
        }
    }
    EvalValue::Array(Array2D::new(max_rows, total_cols, out))
}

fn fn_tocol_or_torow(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    to_col: bool,
) -> EvalValue {
    if args.is_empty() || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let ignore = match args.get(1) {
        None | Some(EvalValue::Omitted) => 0i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(i) if (0..=3).contains(&i) => i,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };
    let scan_by_col = match args.get(2) {
        None | Some(EvalValue::Omitted) => false,
        Some(v) => match session.to_scalar(v).to_bool() {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };

    let ignore_blanks = ignore == 1 || ignore == 3;
    let ignore_errors = ignore == 2 || ignore == 3;

    let mut out = Vec::with_capacity(arr.values.len());
    let mut push_item = |sc: &EvalScalar| {
        if ignore_blanks && sc.is_empty() {
            return;
        }
        if ignore_errors && sc.as_error().is_some() {
            return;
        }
        out.push(empty_to_zero(sc.clone()));
    };

    if !scan_by_col {
        for r in 0..arr.rows {
            for c in 0..arr.cols {
                push_item(arr.get(r, c));
            }
        }
    } else {
        for c in 0..arr.cols {
            for r in 0..arr.rows {
                push_item(arr.get(r, c));
            }
        }
    }

    if out.is_empty() {
        return EvalValue::error(CellError::Calc);
    }
    let len = out.len();
    if to_col {
        EvalValue::Array(Array2D::new(len, 1, out))
    } else {
        EvalValue::Array(Array2D::new(1, len, out))
    }
}

fn fn_wrap(session: &mut EvalSession<'_>, args: &[EvalValue], wrap_rows: bool) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    if arr.rows > 1 && arr.cols > 1 {
        return EvalValue::error(CellError::Value);
    }
    let wrap_count = match session.to_scalar(&args[1]).to_i64_trunc(date1904) {
        Ok(w) if w >= 1 => w as usize,
        Ok(_) => return EvalValue::error(CellError::Num),
        Err(e) => return EvalValue::error(e),
    };
    let pad = match args.get(2) {
        None | Some(EvalValue::Omitted) => EvalScalar::Error(CellError::NA),
        Some(v) => session.to_scalar(v),
    };

    let n = arr.values.len();
    let chunks = n.div_ceil(wrap_count).max(1);

    if wrap_rows {
        // Each row has `wrap_count` items, `chunks` rows
        let rows = chunks;
        let cols = wrap_count;
        let mut out = Vec::with_capacity(rows * cols);
        for i in 0..(rows * cols) {
            if let Some(item) = arr.values.get(i) {
                out.push(empty_to_zero(item.clone()));
            } else {
                out.push(pad.clone());
            }
        }
        EvalValue::Array(Array2D::new(rows, cols, out))
    } else {
        // Each column has `wrap_count` items (`rows = wrap_count`, `cols = chunks`), filled column-by-column
        let rows = wrap_count;
        let cols = chunks;
        let mut out = vec![pad.clone(); rows * cols];
        for (i, item) in arr.values.iter().enumerate() {
            let c = i / wrap_count;
            let r = i % wrap_count;
            out[r * cols + c] = empty_to_zero(item.clone());
        }
        EvalValue::Array(Array2D::new(rows, cols, out))
    }
}

fn fn_take_or_drop(session: &mut EvalSession<'_>, args: &[EvalValue], is_take: bool) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let r_arg = match args.get(1) {
        None | Some(EvalValue::Omitted) => None,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(n) => Some(n),
            Err(e) => return EvalValue::error(e),
        },
    };
    let c_arg = match args.get(2) {
        None | Some(EvalValue::Omitted) => None,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(n) => Some(n),
            Err(e) => return EvalValue::error(e),
        },
    };
    if r_arg.is_none() && c_arg.is_none() {
        return EvalValue::error(CellError::Value);
    }

    let (r_start, r_end) = match slice_axis_bounds(arr.rows, r_arg, is_take) {
        Some(pair) => pair,
        None => return EvalValue::error(CellError::Calc),
    };
    let (c_start, c_end) = match slice_axis_bounds(arr.cols, c_arg, is_take) {
        Some(pair) => pair,
        None => return EvalValue::error(CellError::Calc),
    };

    let out_rows = r_end - r_start;
    let out_cols = c_end - c_start;
    let mut out = Vec::with_capacity(out_rows * out_cols);
    for r in r_start..r_end {
        for c in c_start..c_end {
            out.push(empty_to_zero(arr.get(r, c).clone()));
        }
    }
    EvalValue::Array(Array2D::new(out_rows, out_cols, out))
}

fn slice_axis_bounds(len: usize, spec: Option<i64>, is_take: bool) -> Option<(usize, usize)> {
    let Some(n) = spec else {
        return Some((0, len));
    };
    if n == 0 {
        return if is_take { None } else { Some((0, len)) };
    }
    let k = (n.unsigned_abs() as usize).min(len);
    let (s, e) = if is_take {
        if n > 0 {
            (0, k)
        } else {
            (len - k, len)
        }
    } else if n > 0 {
        (k, len)
    } else {
        (0, len - k)
    };
    if s >= e {
        None
    } else {
        Some((s, e))
    }
}

fn fn_choose_rows_or_cols(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    choose_rows: bool,
) -> EvalValue {
    if args.len() < 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let axis_len = if choose_rows { arr.rows } else { arr.cols } as i64;
    let mut picked: Vec<usize> = Vec::new();

    for arg in &args[1..] {
        if arg.is_omitted() {
            return EvalValue::error(CellError::Value);
        }
        let idx_arr = match session.to_array(arg) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        };
        for sc in &idx_arr.values {
            let k = match sc.to_i64_trunc(date1904) {
                Ok(i) => i,
                Err(e) => return EvalValue::error(e),
            };
            if k == 0 || k.abs() > axis_len {
                return EvalValue::error(CellError::Value);
            }
            let zero_idx = if k > 0 {
                (k - 1) as usize
            } else {
                (axis_len + k) as usize
            };
            picked.push(zero_idx);
        }
    }

    if picked.is_empty() {
        return EvalValue::error(CellError::Value);
    }

    if choose_rows {
        let mut out = Vec::with_capacity(picked.len() * arr.cols);
        for &r in &picked {
            for c in 0..arr.cols {
                out.push(empty_to_zero(arr.get(r, c).clone()));
            }
        }
        EvalValue::Array(Array2D::new(picked.len(), arr.cols, out))
    } else {
        let mut out = Vec::with_capacity(arr.rows * picked.len());
        for r in 0..arr.rows {
            for &c in &picked {
                out.push(empty_to_zero(arr.get(r, c).clone()));
            }
        }
        EvalValue::Array(Array2D::new(arr.rows, picked.len(), out))
    }
}

fn fn_expand(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 4 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let target_rows = match &args[1] {
        EvalValue::Omitted => arr.rows,
        v => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(r) if r >= arr.rows as i64 => r as usize,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };
    let target_cols = match args.get(2) {
        None | Some(EvalValue::Omitted) => arr.cols,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(c) if c >= arr.cols as i64 => c as usize,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };
    let pad = match args.get(3) {
        None | Some(EvalValue::Omitted) => EvalScalar::Error(CellError::NA),
        Some(v) => session.to_scalar(v),
    };

    if target_rows.saturating_mul(target_cols) > 4_194_304 {
        return EvalValue::error(CellError::Num);
    }
    let mut out = Vec::with_capacity(target_rows * target_cols);
    for r in 0..target_rows {
        for c in 0..target_cols {
            if r < arr.rows && c < arr.cols {
                out.push(empty_to_zero(arr.get(r, c).clone()));
            } else {
                out.push(pad.clone());
            }
        }
    }
    EvalValue::Array(Array2D::new(target_rows, target_cols, out))
}

/// Excel 365 `TRIMRANGE(range, [trim_rows], [trim_cols])`:
/// - `0`: None
/// - `1`: Trim leading blank rows/cols
/// - `2`: Trim trailing blank rows/cols
/// - `3`: Trim both leading and trailing blank rows/cols (default)
/// - Cells holding formulas that return `""` are NOT considered blank (verified against Microsoft Excel 365 docs).
/// - If every cell inside `range` is blank, returns `#REF!`.
fn fn_trimrange(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let trim_rows = match args.get(1) {
        None | Some(EvalValue::Omitted) => 3i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(m) if (0..=3).contains(&m) => m,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };
    let trim_cols = match args.get(2) {
        None | Some(EvalValue::Omitted) => 3i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(m) if (0..=3).contains(&m) => m,
            Ok(_) => return EvalValue::error(CellError::Value),
            Err(e) => return EvalValue::error(e),
        },
    };

    // Fast sparse path on `EvalValue::Reference` (preserves reference identity AND handles `A:C` cleanly!)
    if let EvalValue::Reference(rref) = &args[0] {
        if rref.areas.len() != 1 {
            return EvalValue::error(CellError::Value);
        }
        let area = &rref.areas[0];
        let Some((sheet, _)) = session.resolve_target_sheet(&area.target) else {
            return EvalValue::error(CellError::Ref);
        };

        let mut min_populated_r = u32::MAX;
        let mut max_populated_r = 0u32;
        let mut min_populated_c = u32::MAX;
        let mut max_populated_c = 0u32;
        let mut saw_non_blank = false;

        let flags = session.area_scan_flags(&area.target, sheet, area.rect);
        let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;
        session.for_each_sheet_cell_in_rect(sheet, area.rect, |vr, vc, rid, cid, view| {
            let is_blank = if let Some(sid) = flags.local_sheet {
                let coord = rspreadsheet_model::CellCoord::new(sid, rid, cid);
                if flags.check_active && session.active_cells.contains(&coord) {
                    if cycle_hit.is_none() {
                        cycle_hit = Some(coord);
                    }
                    false
                } else if flags.check_overlay {
                    if let Some(ov) = session.overlay_values.get(&coord) {
                        ov.is_empty()
                            && view.formula.is_none()
                            && session.graph.formula_id_at((sid, rid, cid)).is_none()
                    } else {
                        view.value.is_empty()
                            && view.formula.is_none()
                            && session.graph.formula_id_at((sid, rid, cid)).is_none()
                    }
                } else {
                    view.value.is_empty()
                        && view.formula.is_none()
                        && session.graph.formula_id_at((sid, rid, cid)).is_none()
                }
            } else {
                view.value.is_empty() && view.formula.is_none()
            };
            if !is_blank {
                saw_non_blank = true;
                min_populated_r = min_populated_r.min(vr);
                max_populated_r = max_populated_r.max(vr);
                min_populated_c = min_populated_c.min(vc);
                max_populated_c = max_populated_c.max(vc);
            }
        });
        if let Some(ch) = cycle_hit {
            session.record_cycle_hit(ch);
        }

        // Also check `overlay_values` for cells populated earlier in the same recalculation pass
        if let crate::value::SheetTarget::Local(sid) = area.target {
            for (&coord, ov) in session.overlay_values {
                if coord.sheet == sid && !ov.is_empty() {
                    if let (Some(vr), Some(vc)) =
                        (sheet.rows.index_of(coord.row), sheet.cols.index_of(coord.col))
                    {
                        if area.rect.contains(vr, vc) {
                            saw_non_blank = true;
                            min_populated_r = min_populated_r.min(vr);
                            max_populated_r = max_populated_r.max(vr);
                            min_populated_c = min_populated_c.min(vc);
                            max_populated_c = max_populated_c.max(vc);
                        }
                    }
                }
            }
        }

        if !saw_non_blank {
            return if trim_rows == 0 && trim_cols == 0 {
                EvalValue::Reference(rref.clone())
            } else {
                EvalValue::error(CellError::Ref)
            };
        }

        let top_row = if trim_rows == 1 || trim_rows == 3 {
            min_populated_r
        } else {
            area.rect.top_row
        };
        let bottom_row = if trim_rows == 2 || trim_rows == 3 {
            max_populated_r
        } else {
            area.rect.bottom_row
        };
        let left_col = if trim_cols == 1 || trim_cols == 3 {
            min_populated_c
        } else {
            area.rect.left_col
        };
        let right_col = if trim_cols == 2 || trim_cols == 3 {
            max_populated_c
        } else {
            area.rect.right_col
        };

        return EvalValue::Reference(ResolvedRef::single(
            area.target.clone(),
            VisualRect {
                top_row,
                left_col,
                bottom_row,
                right_col,
            },
            false,
            false,
        ));
    }

    // In-memory `Array2D` path
    let arr = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };

    let mut r_start = 0usize;
    let mut r_end = arr.rows;
    if trim_rows == 1 || trim_rows == 3 {
        while r_start < r_end && (0..arr.cols).all(|c| arr.get(r_start, c).is_empty()) {
            r_start += 1;
        }
    }
    if trim_rows == 2 || trim_rows == 3 {
        while r_end > r_start && (0..arr.cols).all(|c| arr.get(r_end - 1, c).is_empty()) {
            r_end -= 1;
        }
    }
    if r_start >= r_end {
        return EvalValue::error(CellError::Ref);
    }

    let mut c_start = 0usize;
    let mut c_end = arr.cols;
    if trim_cols == 1 || trim_cols == 3 {
        while c_start < c_end && (r_start..r_end).all(|r| arr.get(r, c_start).is_empty()) {
            c_start += 1;
        }
    }
    if trim_cols == 2 || trim_cols == 3 {
        while c_end > c_start && (r_start..r_end).all(|r| arr.get(r, c_end - 1).is_empty()) {
            c_end -= 1;
        }
    }
    if c_start >= c_end {
        return EvalValue::error(CellError::Ref);
    }

    let out_rows = r_end - r_start;
    let out_cols = c_end - c_start;
    let mut out = Vec::with_capacity(out_rows * out_cols);
    for r in r_start..r_end {
        for c in c_start..c_end {
            out.push(empty_to_zero(arr.get(r, c).clone()));
        }
    }
    EvalValue::Array(Array2D::new(out_rows, out_cols, out))
}
