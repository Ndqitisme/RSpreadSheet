//! Module 5: Logical & Information Functions (`IF`, `IFS`, `SWITCH`, `AND`, `OR`, `XOR`, `NOT`,
//! `TRUE`, `FALSE`, `NA`, `IFERROR`, `IFNA`, `ISBLANK`, `ISNUMBER`, `ISTEXT`, `ISNONTEXT`,
//! `ISLOGICAL`, `ISERROR`, `ISERR`, `ISNA`, `ISFORMULA`, `ISREF`, `ISEVEN`, `ISODD`, `ERROR.TYPE`,
//! `TYPE`, `CELL`, `INFO`).

use rspreadsheet_locale::builtin_num_fmt_code;
use rspreadsheet_model::{
    CellError, CellStyle, HorizontalAlign, col_index_to_letters, quote_sheet_name,
};

use crate::eval::EvalSession;
use crate::value::{Array2D, EvalScalar, EvalValue, SheetTarget, excel_scalar_eq};

#[inline(never)]
pub fn try_eval_eager(
    session: &mut EvalSession<'_>,
    upper_name: &str,
    args: &[EvalValue],
) -> Option<EvalValue> {
    match upper_name {
        "IF" => Some(fn_if_eager(session, args)),
        "IFERROR" => Some(fn_iferror_eager(session, args, false)),
        "IFNA" => Some(fn_iferror_eager(session, args, true)),
        "IFS" => Some(fn_ifs_eager(session, args)),
        "SWITCH" => Some(fn_switch_eager(session, args)),
        "AND" => Some(fn_and_or_xor(session, args, LogicFold::And)),
        "OR" => Some(fn_and_or_xor(session, args, LogicFold::Or)),
        "XOR" => Some(fn_and_or_xor(session, args, LogicFold::Xor)),
        "NOT" => Some(fn_not(session, args)),
        "TRUE" => Some(if args.is_empty() {
            EvalValue::boolean(true)
        } else {
            EvalValue::error(CellError::Value)
        }),
        "FALSE" => Some(if args.is_empty() {
            EvalValue::boolean(false)
        } else {
            EvalValue::error(CellError::Value)
        }),
        "NA" => Some(if args.is_empty() {
            EvalValue::error(CellError::NA)
        } else {
            EvalValue::error(CellError::Value)
        }),
        "ISBLANK" => Some(fn_isblank(session, args)),
        "ISFORMULA" => Some(fn_isformula_eager(session, args)),
        "ISNUMBER" => Some(fn_is_scalar_pred(session, args, |sc| {
            matches!(sc, EvalScalar::Number(_))
        })),
        "ISTEXT" => Some(fn_is_scalar_pred(session, args, |sc| {
            matches!(sc, EvalScalar::Text(_))
        })),
        "ISNONTEXT" => Some(fn_is_scalar_pred(session, args, |sc| {
            !matches!(sc, EvalScalar::Text(_))
        })),
        "ISLOGICAL" => Some(fn_is_scalar_pred(session, args, |sc| {
            matches!(sc, EvalScalar::Bool(_))
        })),
        "ISERROR" => Some(fn_is_scalar_pred(session, args, |sc| {
            matches!(sc, EvalScalar::Error(_))
        })),
        "ISERR" => Some(fn_is_scalar_pred(session, args, |sc| {
            matches!(sc, EvalScalar::Error(e) if *e != CellError::NA)
        })),
        "ISNA" => Some(fn_is_scalar_pred(session, args, |sc| {
            matches!(sc, EvalScalar::Error(CellError::NA))
        })),
        "ISREF" => Some(if args.len() != 1 {
            EvalValue::error(CellError::Value)
        } else {
            EvalValue::boolean(matches!(args[0], EvalValue::Reference(_)))
        }),
        "ISEVEN" => Some(fn_iseven_or_isodd(session, args, true)),
        "ISODD" => Some(fn_iseven_or_isodd(session, args, false)),
        "ERROR.TYPE" => Some(fn_error_type(session, args)),
        "TYPE" => Some(fn_type(session, args)),
        "CELL" => Some(fn_cell(session, args)),
        "INFO" => Some(fn_info(session, args)),
        _ => None,
    }
}

fn coerce_omitted_zero(v: EvalValue) -> EvalValue {
    if v.is_omitted() {
        EvalValue::number(0.0)
    } else {
        v
    }
}

fn fn_if_eager(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let is_multi = match &args[0] {
        EvalValue::Array(arr) => !arr.is_single(),
        EvalValue::Reference(rref) => {
            rref.areas.len() == 1 && !rref.areas[0].rect.is_single_cell()
        }
        _ => false,
    };
    if !is_multi {
        match session.to_scalar(&args[0]).to_bool() {
            Err(e) => EvalValue::error(e),
            Ok(true) => coerce_omitted_zero(args[1].clone()),
            Ok(false) => {
                if args.len() == 3 {
                    coerce_omitted_zero(args[2].clone())
                } else {
                    EvalValue::boolean(false)
                }
            }
        }
    } else {
        let cond_arr = match session.to_array(&args[0]) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        };
        let t_val = coerce_omitted_zero(args[1].clone());
        let f_val = if args.len() == 3 {
            coerce_omitted_zero(args[2].clone())
        } else {
            EvalValue::boolean(false)
        };
        let t_arr = match session.to_array(&t_val) {
            Ok(a) => a,
            Err(e) => Array2D::single(EvalScalar::Error(e)),
        };
        let f_arr = match session.to_array(&f_val) {
            Ok(a) => a,
            Err(e) => Array2D::single(EvalScalar::Error(e)),
        };
        let rows = cond_arr.rows.max(t_arr.rows).max(f_arr.rows);
        let cols = cond_arr.cols.max(t_arr.cols).max(f_arr.cols);
        let mut out = Vec::with_capacity(rows * cols);
        for r in 0..rows {
            for c in 0..cols {
                match cond_arr.get_broadcast(r, c).to_bool() {
                    Ok(true) => out.push(t_arr.get_broadcast(r, c)),
                    Ok(false) => out.push(f_arr.get_broadcast(r, c)),
                    Err(e) => out.push(EvalScalar::Error(e)),
                }
            }
        }
        EvalValue::Array(Array2D::new(rows, cols, out))
    }
}

fn fn_iferror_eager(session: &mut EvalSession<'_>, args: &[EvalValue], na_only: bool) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let should_catch = |sc: &EvalScalar| -> bool {
        match sc {
            EvalScalar::Error(CellError::NA) => true,
            EvalScalar::Error(_) => !na_only,
            _ => false,
        }
    };
    let is_multi = match &args[0] {
        EvalValue::Array(arr) => !arr.is_single(),
        EvalValue::Reference(rref) => {
            rref.areas.len() == 1 && !rref.areas[0].rect.is_single_cell()
        }
        _ => false,
    };
    if !is_multi {
        let sc = session.to_scalar(&args[0]);
        if should_catch(&sc) {
            coerce_omitted_zero(args[1].clone())
        } else {
            args[0].clone()
        }
    } else {
        let arr = match session.to_array(&args[0]) {
            Ok(a) => a,
            Err(e) => {
                return if !na_only || e == CellError::NA {
                    coerce_omitted_zero(args[1].clone())
                } else {
                    EvalValue::error(e)
                };
            }
        };
        if !arr.values.iter().any(&should_catch) {
            return EvalValue::Array(arr);
        }
        let fb_val = coerce_omitted_zero(args[1].clone());
        let fb_arr = match session.to_array(&fb_val) {
            Ok(a) => a,
            Err(e) => Array2D::single(EvalScalar::Error(e)),
        };
        let rows = arr.rows.max(fb_arr.rows);
        let cols = arr.cols.max(fb_arr.cols);
        let mut out = Vec::with_capacity(rows * cols);
        for r in 0..rows {
            for c in 0..cols {
                let p = arr.get_broadcast(r, c);
                if should_catch(&p) {
                    out.push(fb_arr.get_broadcast(r, c));
                } else {
                    out.push(p);
                }
            }
        }
        EvalValue::Array(Array2D::new(rows, cols, out))
    }
}

fn is_multi_eval_value(v: &EvalValue) -> bool {
    match v {
        EvalValue::Array(arr) => !arr.is_single(),
        EvalValue::Reference(rref) => {
            rref.areas.len() == 1 && !rref.areas[0].rect.is_single_cell()
        }
        _ => false,
    }
}

fn fn_ifs_eager(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() % 2 != 0 {
        return EvalValue::error(CellError::Value);
    }
    let mut i = 0usize;
    while i < args.len() {
        if is_multi_eval_value(&args[i]) {
            let first_cond = match session.to_array(&args[i]) {
                Ok(a) => a,
                Err(e) => return EvalValue::error(e),
            };
            let tail: Vec<EvalValue> = args[i + 1..]
                .iter()
                .enumerate()
                .map(|(offset, v)| {
                    if offset % 2 == 0 {
                        coerce_omitted_zero(v.clone())
                    } else {
                        v.clone()
                    }
                })
                .collect();
            return session.combine_multi_ifs(first_cond, &tail);
        }
        match session.to_scalar(&args[i]).to_bool() {
            Ok(true) => return coerce_omitted_zero(args[i + 1].clone()),
            Ok(false) => i += 2,
            Err(e) => return EvalValue::error(e),
        }
    }
    EvalValue::error(CellError::NA)
}

fn fn_switch_eager(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 {
        return EvalValue::error(CellError::Value);
    }
    let has_default = (args.len() - 1) % 2 == 1;
    let pairs_end = if has_default {
        args.len() - 1
    } else {
        args.len()
    };
    if is_multi_eval_value(&args[0]) {
        let target_arr = match session.to_array(&args[0]) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        };
        let tail: Vec<EvalValue> = args[1..]
            .iter()
            .enumerate()
            .map(|(offset, v)| {
                let abs_idx = offset + 1;
                let is_result_slot =
                    (abs_idx < pairs_end && abs_idx % 2 == 0) || (has_default && abs_idx == pairs_end);
                if is_result_slot {
                    coerce_omitted_zero(v.clone())
                } else {
                    v.clone()
                }
            })
            .collect();
        return session.combine_multi_switch(target_arr, None, &tail);
    }

    let target_sc = session.to_scalar(&args[0]);
    if let Some(e) = target_sc.as_error() {
        return EvalValue::error(e);
    }
    let mut idx = 1usize;
    while idx < pairs_end {
        if is_multi_eval_value(&args[idx]) {
            let case_arr = match session.to_array(&args[idx]) {
                Ok(a) => a,
                Err(e) => return EvalValue::error(e),
            };
            let tail: Vec<EvalValue> = args[idx + 1..]
                .iter()
                .enumerate()
                .map(|(offset, v)| {
                    let abs_idx = idx + 1 + offset;
                    let is_result_slot = (abs_idx < pairs_end && abs_idx % 2 == 0)
                        || (has_default && abs_idx == pairs_end);
                    if is_result_slot {
                        coerce_omitted_zero(v.clone())
                    } else {
                        v.clone()
                    }
                })
                .collect();
            return session.combine_multi_switch(Array2D::single(target_sc), Some(case_arr), &tail);
        }
        let case_sc = session.to_scalar(&args[idx]);
        match excel_scalar_eq(&target_sc, &case_sc) {
            Ok(true) => return coerce_omitted_zero(args[idx + 1].clone()),
            Ok(false) => idx += 2,
            Err(e) => return EvalValue::error(e),
        }
    }
    if has_default {
        coerce_omitted_zero(args[args.len() - 1].clone())
    } else {
        EvalValue::error(CellError::NA)
    }
}

fn fn_isformula_eager(session: &EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let EvalValue::Reference(ref rref) = args[0] else {
        return EvalValue::error(CellError::Value);
    };
    let Some(area) = rref.first_area() else {
        return EvalValue::boolean(false);
    };
    if area.rect.is_single_cell() {
        let has = session
            .formula_id_at_visual(&area.target, area.rect.top_row, area.rect.left_col)
            .is_some();
        EvalValue::boolean(has)
    } else {
        let Some(rect) = session.effective_materialized_rect(area) else {
            return EvalValue::error(CellError::Ref);
        };
        let rows = rect.row_span() as usize;
        let cols = rect.col_span() as usize;
        const MAX_ARRAY_CELLS: usize = 4_194_304;
        let Some(total) = rows.checked_mul(cols).filter(|&t| t <= MAX_ARRAY_CELLS) else {
            return EvalValue::error(CellError::Num);
        };
        let mut out = Vec::with_capacity(total);
        for r in 0..rows {
            for c in 0..cols {
                let has = session
                    .formula_id_at_visual(
                        &area.target,
                        rect.top_row + r as u32,
                        rect.left_col + c as u32,
                    )
                    .is_some();
                out.push(EvalScalar::Bool(has));
            }
        }
        EvalValue::Array(Array2D::new(rows, cols, out))
    }
}

#[derive(Clone, Copy)]
enum LogicFold {
    And,
    Or,
    Xor,
}

fn fn_and_or_xor(session: &mut EvalSession<'_>, args: &[EvalValue], mode: LogicFold) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let mut saw_any = false;
    let mut acc = match mode {
        LogicFold::And => true,
        LogicFold::Or | LogicFold::Xor => false,
    };

    for arg in args {
        match arg {
            // `AND(,TRUE)` is FALSE: an argument left out counts as FALSE.
            EvalValue::Omitted => {
                saw_any = true;
                apply_logic_step(&mut acc, false, mode);
            }
            EvalValue::Callable(_) => return EvalValue::error(CellError::Calc),
            EvalValue::Scalar(sc) => match (sc, sc.to_bool()) {
                (EvalScalar::Empty, _) => {}
                (_, Ok(b)) => {
                    saw_any = true;
                    apply_logic_step(&mut acc, b, mode);
                }
                // Text that is not TRUE or FALSE is ignored, as in a range.
                (EvalScalar::Text(_), Err(_)) => {}
                (_, Err(e)) => return EvalValue::error(e),
            },
            EvalValue::Array(arr) => {
                for sc in &arr.values {
                    if let Some(e) = sc.as_error() {
                        return EvalValue::error(e);
                    }
                    match sc {
                        EvalScalar::Bool(b) => {
                            saw_any = true;
                            apply_logic_step(&mut acc, *b, mode);
                        }
                        EvalScalar::Number(n) => {
                            saw_any = true;
                            apply_logic_step(
                                &mut acc,
                                !rspreadsheet_locale::excel_float_eq(*n, 0.0),
                                mode,
                            );
                        }
                        EvalScalar::Empty | EvalScalar::Text(_) => {}
                        EvalScalar::Error(_) => unreachable!(),
                    }
                }
            }
            EvalValue::Reference(rref) => {
                for area in &rref.areas {
                    let Some((sheet, strings)) = session.resolve_target_sheet(&area.target) else {
                        return EvalValue::error(CellError::Ref);
                    };
                    let flags = session.area_scan_flags(&area.target, sheet, area.rect);
                    let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;
                    let mut err_hit: Option<CellError> = None;
                    session.for_each_sheet_cell_in_rect(sheet, area.rect, |_, _, rid, cid, view| {
                        if err_hit.is_some() {
                            return;
                        }
                        let sc = session.resolve_visited_value(
                            flags,
                            rid,
                            cid,
                            &view.value,
                            strings,
                            &mut cycle_hit,
                        );
                        match sc {
                            EvalScalar::Error(e) => err_hit = Some(e),
                            EvalScalar::Bool(b) => {
                                saw_any = true;
                                apply_logic_step(&mut acc, b, mode);
                            }
                            EvalScalar::Number(n) => {
                                saw_any = true;
                                apply_logic_step(
                                    &mut acc,
                                    !rspreadsheet_locale::excel_float_eq(n, 0.0),
                                    mode,
                                );
                            }
                            EvalScalar::Empty | EvalScalar::Text(_) => {}
                        }
                    });
                    if flags.check_active {
                        if let Some(sid) = flags.local_sheet {
                            for &ac in session.active_cells {
                                if ac.sheet == sid {
                                    if let (Some(vr), Some(vc)) = (
                                        sheet.rows.index_of(ac.row),
                                        sheet.cols.index_of(ac.col),
                                    ) {
                                        if area.rect.contains(vr, vc) {
                                            cycle_hit = Some(ac);
                                            err_hit = Some(CellError::Calc);
                                            break;
                                        }
                                    }
                                }
                            }
                        }
                    }
                    if let Some(ch) = cycle_hit {
                        session.record_cycle_hit(ch);
                    }
                    if let Some(e) = err_hit {
                        return EvalValue::error(e);
                    }
                    if flags.check_overlay {
                        if let Some(sid) = flags.local_sheet {
                            let mut ov_err: Option<CellError> = None;
                            session.for_each_overlay_in_rect(
                                sid,
                                sheet,
                                area.rect,
                                |coord, _vr, _vc, ov| {
                                    if ov_err.is_some() {
                                        return;
                                    }
                                    let underlying = sheet.get_cell(coord.row, coord.col);
                                    if underlying.value.is_empty()
                                        && underlying.formula.is_none()
                                        && !underlying.has_extra
                                    {
                                        match ov {
                                            EvalScalar::Error(e) => {
                                                ov_err = Some(*e);
                                            }
                                            EvalScalar::Bool(b) => {
                                                saw_any = true;
                                                apply_logic_step(&mut acc, *b, mode);
                                            }
                                            EvalScalar::Number(n) => {
                                                saw_any = true;
                                                apply_logic_step(
                                                    &mut acc,
                                                    !rspreadsheet_locale::excel_float_eq(*n, 0.0),
                                                    mode,
                                                );
                                            }
                                            EvalScalar::Empty | EvalScalar::Text(_) => {}
                                        }
                                    }
                                },
                            );
                            if let Some(e) = ov_err {
                                return EvalValue::error(e);
                            }
                        }
                    }
                }
            }
        }
    }

    if !saw_any {
        EvalValue::error(CellError::Value)
    } else {
        EvalValue::boolean(acc)
    }
}

#[inline]
fn apply_logic_step(acc: &mut bool, val: bool, mode: LogicFold) {
    match mode {
        LogicFold::And => *acc = *acc && val,
        LogicFold::Or => *acc = *acc || val,
        LogicFold::Xor => *acc ^= val,
    }
}

fn fn_not(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    session.lift_unary(&args[0], |sc| match sc.to_bool() {
        Ok(b) => EvalScalar::Bool(!b),
        Err(e) => EvalScalar::Error(e),
    })
}

fn fn_isblank(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    match &args[0] {
        EvalValue::Omitted => EvalValue::boolean(true),
        EvalValue::Scalar(sc) => EvalValue::boolean(sc.is_empty()),
        EvalValue::Callable(_) => EvalValue::boolean(false),
        EvalValue::Array(arr) => {
            let vals: Vec<EvalScalar> = arr
                .values
                .iter()
                .map(|s| EvalScalar::Bool(s.is_empty()))
                .collect();
            if arr.is_single() {
                EvalValue::Scalar(vals.into_iter().next().unwrap())
            } else {
                EvalValue::Array(Array2D::new(arr.rows, arr.cols, vals))
            }
        }
        EvalValue::Reference(rref) => {
            let Some(area) = rref.first_area() else {
                return EvalValue::boolean(false);
            };
            if area.rect.is_single_cell() {
                let b = session.read_cell_at(&area.target, area.rect.top_row, area.rect.left_col).is_empty();
                EvalValue::boolean(b)
            } else {
                match session.to_array(&args[0]) {
                    Ok(arr) => {
                        let vals = arr
                            .values
                            .iter()
                            .map(|s| EvalScalar::Bool(s.is_empty()))
                            .collect();
                        EvalValue::Array(Array2D::new(arr.rows, arr.cols, vals))
                    }
                    Err(e) => EvalValue::error(e),
                }
            }
        }
    }
}

fn fn_is_scalar_pred<F>(session: &mut EvalSession<'_>, args: &[EvalValue], mut pred: F) -> EvalValue
where
    F: FnMut(&EvalScalar) -> bool,
{
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    session.lift_unary(&args[0], |sc| EvalScalar::Bool(pred(sc)))
}

fn fn_iseven_or_isodd(session: &mut EvalSession<'_>, args: &[EvalValue], check_even: bool) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    // Note: in Excel, ISEVEN(TRUE) and ISODD(FALSE) return `#VALUE!` (booleans are rejected by ISEVEN/ISODD!)
    session.lift_unary(&args[0], |sc| {
        if matches!(sc, EvalScalar::Bool(_)) {
            return EvalScalar::Error(CellError::Value);
        }
        match sc.to_number(date1904) {
            Ok(n) => {
                let truncated = n.trunc().abs();
                let is_even = (truncated % 2.0) == 0.0;
                EvalScalar::Bool(if check_even { is_even } else { !is_even })
            }
            Err(e) => EvalScalar::Error(e),
        }
    })
}

fn fn_error_type(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    session.lift_unary(&args[0], |sc| match sc {
        EvalScalar::Error(err) => {
            let code = match err {
                CellError::Null => 1.0,
                CellError::Div0 => 2.0,
                CellError::Value => 3.0,
                CellError::Ref => 4.0,
                CellError::Name => 5.0,
                CellError::Num => 6.0,
                CellError::NA => 7.0,
                CellError::Spill => 9.0,
                CellError::Calc => 14.0,
            };
            EvalScalar::Number(code)
        }
        _ => EvalScalar::Error(CellError::NA),
    })
}

fn fn_type(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    match &args[0] {
        EvalValue::Array(arr) if !arr.is_single() => EvalValue::number(64.0),
        EvalValue::Reference(rref)
            if rref.areas.len() > 1 || rref.first_area().is_some_and(|a| !a.rect.is_single_cell()) =>
        {
            EvalValue::number(64.0)
        }
        other => {
            let sc = session.to_scalar(other);
            let code = match sc {
                EvalScalar::Empty | EvalScalar::Number(_) => 1.0,
                EvalScalar::Text(_) => 2.0,
                EvalScalar::Bool(_) => 4.0,
                EvalScalar::Error(_) => 16.0,
            };
            EvalValue::number(code)
        }
    }
}

fn fn_cell(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::error(CellError::Value);
    }
    let info_type = match session.to_scalar(&args[0]).to_text(session.culture) {
        Ok(s) => s.trim().to_ascii_uppercase(),
        Err(e) => return EvalValue::error(e),
    };

    let (target, vr, vc) = match args.get(1) {
        None | Some(EvalValue::Omitted) => {
            let Some(sheet) = session.wb.sheet(session.caller.sheet) else {
                return EvalValue::error(CellError::Ref);
            };
            let (Some(vr), Some(vc)) = (
                sheet.rows.index_of(session.caller.row),
                sheet.cols.index_of(session.caller.col),
            ) else {
                return EvalValue::error(CellError::Ref);
            };
            (SheetTarget::Local(session.caller.sheet), vr, vc)
        }
        Some(EvalValue::Reference(rref)) => {
            let Some(area) = rref.first_area() else {
                return EvalValue::error(CellError::Ref);
            };
            (area.target.clone(), area.rect.top_row, area.rect.left_col)
        }
        Some(other) => {
            let sc = session.to_scalar(other);
            return match sc.as_error() {
                Some(e) => EvalValue::error(e),
                None => EvalValue::error(CellError::Value),
            };
        }
    };

    match info_type.as_str() {
        "ADDRESS" => {
            let col_str = col_index_to_letters(vc);
            let local_addr = format!("${col_str}${}", vr + 1);
            match &target {
                SheetTarget::Local(sid) if *sid == session.caller.sheet => {
                    EvalValue::text(local_addr)
                }
                SheetTarget::Local(sid) => {
                    let Some(sheet) = session.wb.sheet(*sid) else {
                        return EvalValue::error(CellError::Ref);
                    };
                    EvalValue::text(format!("{}!{local_addr}", quote_sheet_name(&sheet.name)))
                }
                SheetTarget::External(raw) => {
                    EvalValue::text(format!("{}!{local_addr}", quote_sheet_name(raw)))
                }
            }
        }
        "COL" => EvalValue::number((vc + 1) as f64),
        "ROW" => EvalValue::number((vr + 1) as f64),
        "CONTENTS" => EvalValue::Scalar(session.read_cell_at(&target, vr, vc)),
        "TYPE" => {
            let sc = session.read_cell_at(&target, vr, vc);
            let code = match sc {
                EvalScalar::Empty => "b",
                EvalScalar::Text(_) => "l",
                EvalScalar::Number(_) | EvalScalar::Bool(_) | EvalScalar::Error(_) => "v",
            };
            EvalValue::text(code)
        }
        "PREFIX" => {
            let sc = session.read_cell_at(&target, vr, vc);
            if !matches!(sc, EvalScalar::Text(_)) {
                return EvalValue::text("");
            }
            let h_align = cell_style_at(session, &target, vr, vc)
                .map_or(HorizontalAlign::General, |s| s.h_align);
            let prefix = match h_align {
                HorizontalAlign::General | HorizontalAlign::Left => "'",
                HorizontalAlign::Right => "\"",
                HorizontalAlign::Center | HorizontalAlign::CenterContinuous => "^",
                HorizontalAlign::Fill => "\\",
                HorizontalAlign::Justify | HorizontalAlign::Distributed => "'",
            };
            EvalValue::text(prefix)
        }
        "PROTECT" => {
            let locked = cell_style_at(session, &target, vr, vc)
                .and_then(|s| s.protection)
                .map_or(true, |p| p.locked);
            EvalValue::number(if locked { 1.0 } else { 0.0 })
        }
        "COLOR" => {
            let code = effective_num_fmt_code(session, &target, vr, vc);
            EvalValue::number(if has_negative_color_code(code) {
                1.0
            } else {
                0.0
            })
        }
        "PARENTHESES" => {
            let code = effective_num_fmt_code(session, &target, vr, vc);
            EvalValue::number(if shows_parentheses(code) { 1.0 } else { 0.0 })
        }
        "FORMAT" => {
            let code = effective_num_fmt_code(session, &target, vr, vc);
            EvalValue::text(classify_cell_format_code(code))
        }
        "WIDTH" => {
            // The width in characters, and whether the column has the default width.
            let (px, is_default) = match &target {
                SheetTarget::Local(sid) => session.wb.sheet(*sid).map_or((64, true), |sheet| {
                    match sheet.cols.id_at(vc).map(|cid| sheet.cols.metric_of(cid)) {
                        Some(m) => (m.effective_size_px(), !m.explicitly_sized && !m.hidden),
                        None => (sheet.cols.default_size_px(), true),
                    }
                }),
                SheetTarget::External(_) => (64, true),
            };
            // A column has 5 pixels of padding around digits that are 7 pixels wide.
            let chars = ((f64::from(px) - 5.0) / 7.0).max(0.0).round();
            let values = vec![EvalScalar::Number(chars), EvalScalar::Bool(is_default)];
            EvalValue::Array(Array2D::new(1, 2, values))
        }
        "FILENAME" => EvalValue::text(""),
        _ => EvalValue::error(CellError::Value),
    }
}

fn cell_style_at<'a>(
    session: &'a EvalSession<'_>,
    target: &SheetTarget,
    vr: u32,
    vc: u32,
) -> Option<&'a CellStyle> {
    let SheetTarget::Local(sid) = *target else {
        return None;
    };
    let sheet = session.wb.sheet(sid)?;
    let (rid, cid) = sheet.cell_ids_at(vr, vc)?;
    let view = sheet.get_cell(rid, cid);
    Some(session.wb.styles.get(view.style))
}

fn effective_num_fmt_code<'a>(
    session: &'a EvalSession<'_>,
    target: &SheetTarget,
    vr: u32,
    vc: u32,
) -> &'a str {
    let Some(style) = cell_style_at(session, target, vr, vc) else {
        return "General";
    };
    if let Some(ref custom) = style.num_fmt_code {
        return custom.as_str();
    }
    builtin_num_fmt_code(style.num_fmt_id).unwrap_or("General")
}

fn has_negative_color_code(fmt: &str) -> bool {
    let Some((_, neg_section)) = fmt.split_once(';') else {
        return false;
    };
    let neg_only = neg_section.split(';').next().unwrap_or(neg_section);
    let lower = neg_only.to_ascii_lowercase();
    lower.contains("[red]")
        || lower.contains("[blue]")
        || lower.contains("[green]")
        || lower.contains("[cyan]")
        || lower.contains("[magenta]")
        || lower.contains("[yellow]")
        || lower.contains("[white]")
        || lower.contains("[black]")
        || lower.contains("[color")
}

/// The section for positive numbers without what only decorates it: quoted and escaped text, `_x`
/// spacing, `*x` fill and brackets, except that `[$...]` leaves its currency symbol.
fn bare_positive_section(code: &str) -> String {
    let mut out = String::with_capacity(code.len());
    let mut chars = code.chars();
    while let Some(ch) = chars.next() {
        match ch {
            ';' => break,
            '"' => {
                let quoted: String = chars.by_ref().take_while(|&c| c != '"').collect();
                out.extend(quoted.chars().filter(|&c| is_currency(c)));
            }
            '\\' | '_' | '*' => {
                chars.next();
            }
            '[' => {
                let inner: String = chars.by_ref().take_while(|&c| c != ']').collect();
                if inner.starts_with('$') && !inner.starts_with("$-") {
                    out.push('$');
                } else if !inner.starts_with('$')
                    && inner.starts_with(['h', 'H', 'm', 'M', 's', 'S'])
                    && !inner.eq_ignore_ascii_case("magenta")
                {
                    out.push_str(&inner);
                }
            }
            _ => out.push(ch),
        }
    }
    out
}

fn is_currency(ch: char) -> bool {
    matches!(ch, '$' | '€' | '£' | '¥' | '₫')
}

/// Whether positive numbers show in parentheses. The `(` of an escaped `\(` counts too.
fn shows_parentheses(code: &str) -> bool {
    let positive = code.split(';').next().unwrap_or(code);
    positive.replace("_(", "").contains('(')
}

/// The code of `CELL("format")`, from the table on Microsoft's page for `CELL`.
fn classify_cell_format_code(code: &str) -> String {
    let section = bare_positive_section(code).to_ascii_lowercase();
    let mut out = if section.trim() == "general" || section.contains('@') {
        "G".to_string()
    } else if let Some(date) = classify_date_format(&section) {
        return date.to_string();
    } else {
        let decimals = section.split_once('.').map_or(0, |(_, after)| {
            after.chars().take_while(|c| matches!(c, '0' | '#' | '?')).count()
        });
        let kind = if !section.contains(['0', '#', '?']) || section.contains('/') {
            None
        } else if section.contains('%') {
            Some('P')
        } else if section.contains("e+") || section.contains("e-") {
            Some('S')
        } else if section.contains(is_currency) {
            Some('C')
        } else if section.contains(',') {
            Some(',')
        } else {
            Some('F')
        };
        kind.map_or_else(|| "G".to_string(), |k| format!("{k}{decimals}"))
    };
    if has_negative_color_code(code) {
        out.push('-');
    }
    if shows_parentheses(code) {
        out.push_str("()");
    }
    out
}

fn classify_date_format(section: &str) -> Option<&'static str> {
    if section.contains(['0', '#', '?']) && !section.contains("s.0") {
        return None;
    }
    let half_day = section.contains("am/pm") || section.contains("a/p");
    let parts = section.replace("am/pm", "").replace("a/p", "");
    let has = |ch: char| parts.contains(ch);
    let clock = match (has('h') || has('s'), has('s'), half_day) {
        (false, ..) => None,
        (_, true, true) => Some("D6"),
        (_, false, true) => Some("D7"),
        (_, true, false) => Some("D8"),
        (_, false, false) => Some("D9"),
    };
    let named_month = parts.contains("mmm");
    match (has('d'), has('y')) {
        (true, true) if named_month => Some("D1"),
        (true, false) if named_month => Some("D2"),
        (false, true) if named_month => Some("D3"),
        (_, true) => Some("D4"),
        (true, false) => Some("D5"),
        (false, false) => clock,
    }
}

fn fn_info(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let type_text = match session.to_scalar(&args[0]).to_text(session.culture) {
        Ok(s) => s.trim().to_ascii_uppercase(),
        Err(e) => return EvalValue::error(e),
    };
    match type_text.as_str() {
        "NUMFILE" => EvalValue::number(session.wb.sheets.len() as f64),
        "RECALC" => EvalValue::text("Automatic"),
        "RELEASE" => EvalValue::text(env!("CARGO_PKG_VERSION")),
        "SYSTEM" => {
            if cfg!(target_os = "macos") {
                EvalValue::text("mac")
            } else {
                EvalValue::text("pcdos")
            }
        }
        "OSVERSION" => EvalValue::text(format!("{} {}", std::env::consts::OS, std::env::consts::ARCH)),
        "ORIGIN" => EvalValue::text("$A:$A$1"),
        // Lotus 1-2-3 memory figures that Excel no longer reports.
        "MEMAVAIL" | "MEMUSED" | "TOTMEM" => EvalValue::error(CellError::NA),
        "DIRECTORY" => EvalValue::text(""),
        _ => EvalValue::error(CellError::Value),
    }
}
