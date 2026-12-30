//! Zero-overhead error diagnostic side-map (`ErrorDiagnostic` / `ErrorDiagnosticMap`).
//!
//! Stores structured error provenance (`origin` cell, propagation `trace`, and human-readable
//! `message`) strictly outside [`rspreadsheet_model::CompactCell`] and [`CellValue`], keeping
//! the hot cell grid completely free of diagnostic allocations and runtime overhead during normal
//! recalculation.

use std::borrow::Cow;
use std::collections::HashMap;
use std::sync::Arc;

use rspreadsheet_model::{
    CellCoord, CellError, CellValue, CoordHashMap, CoordHashSet, EXCEL_MAX_COLS, EXCEL_MAX_ROWS,
    SheetId, VisualRect, Workbook, format_a1,
};

use crate::ast::{
    BinaryOp, BoundSheet, BuiltinOrLambda, ExprAst, FormulaDialect, resolve_range_axis_pair,
    resolve_structured_ref_rect,
};
use crate::functions::is_known_builtin;
use crate::graph::CalcGraph;
use crate::parser::parse_formula_with_culture;
use crate::value::EvalValue;

/// Structured provenance and explanation for a cell displaying a spreadsheet [`CellError`].
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct ErrorDiagnostic {
    /// Coordinate of the inspected cell.
    pub cell: CellCoord,
    /// Root-cause cell where the error originated (equals `cell` when generated locally,
    /// or points to the upstream error source when propagated across formulas/ranges/spills).
    pub origin: CellCoord,
    /// Surfaced Excel error code (`#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#N/A`,
    /// `#NULL!`, `#SPILL!`, `#CALC!`).
    pub error: CellError,
    /// Ordered propagation path from `origin` (first element) to `cell` (last element).
    pub trace: Vec<CellCoord>,
    /// Concise human-readable explanation of why the error occurred.
    pub message: Cow<'static, str>,
}

/// External side-map of [`ErrorDiagnostic`] entries keyed by [`CellCoord`].
#[derive(Clone, Default, PartialEq, Eq, Debug)]
pub struct ErrorDiagnosticMap {
    entries: CoordHashMap<CellCoord, ErrorDiagnostic>,
}

impl ErrorDiagnosticMap {
    /// Creates an empty diagnostic side-map.
    #[inline]
    pub fn new() -> Self {
        Self::default()
    }

    /// Number of recorded error diagnostics.
    #[inline]
    pub fn len(&self) -> usize {
        self.entries.len()
    }

    /// Returns `true` if no error diagnostics are recorded.
    #[inline]
    pub fn is_empty(&self) -> bool {
        self.entries.is_empty()
    }

    /// Looks up the diagnostic for `coord`.
    #[inline]
    pub fn get(&self, coord: CellCoord) -> Option<&ErrorDiagnostic> {
        self.entries.get(&coord)
    }

    /// Inserts or replaces the diagnostic for `diag.cell`.
    #[inline]
    pub fn insert(&mut self, diag: ErrorDiagnostic) {
        self.entries.insert(diag.cell, diag);
    }

    /// Removes the diagnostic for `coord`, returning it if present.
    #[inline]
    pub fn remove(&mut self, coord: CellCoord) -> Option<ErrorDiagnostic> {
        self.entries.remove(&coord)
    }

    /// Clears all recorded diagnostics.
    #[inline]
    pub fn clear(&mut self) {
        self.entries.clear();
    }

    /// Iterates over all `(CellCoord, &ErrorDiagnostic)` pairs in the side-map.
    #[inline]
    pub fn iter(&self) -> impl Iterator<Item = (&CellCoord, &ErrorDiagnostic)> {
        self.entries.iter()
    }

    /// Scans all populated cells on `sheet_id` and collects diagnostics for every cell whose
    /// current value is a [`CellValue::Error`].
    pub fn collect_sheet(wb: &Workbook, graph: &CalcGraph, sheet_id: SheetId) -> Self {
        let mut map = Self::new();
        let Some(sheet) = wb.sheet(sheet_id) else {
            return map;
        };
        for (_vr, _vc, rid, cid, view) in sheet.iter_populated_cells() {
            if matches!(view.value, CellValue::Error(_)) {
                let coord = CellCoord::new(sheet_id, rid, cid);
                if let Some(diag) = diagnose_cell_error(wb, graph, coord) {
                    map.insert(diag);
                }
            }
        }
        map
    }

    /// Scans all worksheets in `wb` and collects diagnostics for every error cell.
    pub fn collect_workbook(wb: &Workbook, graph: &CalcGraph) -> Self {
        let mut map = Self::new();
        for sheet in &wb.sheets {
            let per_sheet = Self::collect_sheet(wb, graph, sheet.id);
            for (_, diag) in per_sheet.entries {
                map.insert(diag);
            }
        }
        map
    }
}

/// Diagnoses the error stored in `coord`, tracing upstream references and spill owners back to
/// the root-cause `origin` cell. Returns `None` if `coord` does not currently hold a [`CellError`].
pub fn diagnose_cell_error(
    wb: &Workbook,
    graph: &CalcGraph,
    coord: CellCoord,
) -> Option<ErrorDiagnostic> {
    let sheet = wb.sheet(coord.sheet)?;
    let cell = sheet.get_cell(coord.row, coord.col);
    let CellValue::Error(top_err) = cell.value else {
        return None;
    };

    // Walk upstream from `coord` to root `origin` while guarding against circular references.
    let mut rev_trace = vec![coord];
    let mut visited = CoordHashSet::default();
    visited.insert(coord);

    let mut cur = coord;
    let mut cur_err = top_err;

    while rev_trace.len() < 128 {
        // 1. If `cur` is a ghost spill cell, attribute upstream to its owning anchor.
        if let Some(anchor) = graph.effective_spill_owner_coord(wb, cur) {
            if anchor != cur && visited.insert(anchor) {
                rev_trace.push(anchor);
                cur = anchor;
                if let Some(CellValue::Error(e)) = read_cell_value(wb, anchor) {
                    cur_err = e;
                }
                continue;
            }
        }

        // 2. If `cur` is in an active circular reference producing `#CALC!`, stop here as root.
        if cur_err == CellError::Calc && graph.is_active_circular_coord(cur) {
            break;
        }

        // 3. Parse `cur`'s formula (if any) and look for an unmasked upstream error precedent.
        let Some(ast) = parse_cell_ast(wb, graph, cur) else {
            break;
        };
        if let Some((pred_coord, pred_err)) =
            find_upstream_error_precedent(wb, graph, cur, cur_err, &ast, &visited)
        {
            visited.insert(pred_coord);
            rev_trace.push(pred_coord);
            cur = pred_coord;
            cur_err = pred_err;
        } else {
            break;
        }
    }

    rev_trace.reverse();
    let origin = rev_trace[0];
    let message = explain_origin_error(wb, graph, origin, cur_err);

    Some(ErrorDiagnostic {
        cell: coord,
        origin,
        error: top_err,
        trace: rev_trace,
        message,
    })
}

fn read_cell_value(wb: &Workbook, coord: CellCoord) -> Option<CellValue> {
    let sheet = wb.sheet(coord.sheet)?;
    Some(sheet.get_cell(coord.row, coord.col).value)
}

fn parse_cell_ast(wb: &Workbook, graph: &CalcGraph, coord: CellCoord) -> Option<ExprAst> {
    let sheet = wb.sheet(coord.sheet)?;
    let fid = sheet.get_cell(coord.row, coord.col).formula?;
    let raw = graph.format_formula(wb, fid, FormulaDialect::DisplayLocale);
    if raw.is_empty() {
        return None;
    }
    parse_formula_with_culture(wb, coord.sheet, &raw, graph.culture()).ok()
}

/// Resolves a [`BoundSheet`] to a local [`SheetId`] if present in `wb`.
fn resolve_local_sheet(wb: &Workbook, owner_sheet: SheetId, sheet: &BoundSheet) -> Option<SheetId> {
    match sheet {
        BoundSheet::Current => Some(owner_sheet),
        BoundSheet::Local(sid) => wb.sheet(*sid).map(|_| *sid),
        BoundSheet::Named(name) => wb.sheet_id_by_name(name),
        BoundSheet::External(_) => None,
    }
}

/// Walks `ast` (skipping error-swallowing branches of `IFERROR` / `IFNA` and error predicates
/// `ISERROR` / `ISERR` / `ISNA` / `ERROR.TYPE`) to find the first unmasked upstream error cell
/// that propagates into `cur_err`.
fn find_upstream_error_precedent(
    wb: &Workbook,
    graph: &CalcGraph,
    cur: CellCoord,
    cur_err: CellError,
    ast: &ExprAst,
    visited: &CoordHashSet<CellCoord>,
) -> Option<(CellCoord, CellError)> {
    let mut seen_names: std::collections::HashSet<(Option<SheetId>, String)> =
        std::collections::HashSet::new();
    find_upstream_error_precedent_inner(wb, graph, cur, cur_err, ast, visited, &mut seen_names, 0)
}

#[allow(clippy::too_many_arguments)]
fn find_upstream_error_precedent_inner(
    wb: &Workbook,
    graph: &CalcGraph,
    cur: CellCoord,
    cur_err: CellError,
    ast: &ExprAst,
    visited: &CoordHashSet<CellCoord>,
    seen_names: &mut std::collections::HashSet<(Option<SheetId>, String)>,
    name_depth: usize,
) -> Option<(CellCoord, CellError)> {
    const MAX_NAME_EXPANSION_DEPTH: usize = 32;
    let mut matching: Option<(CellCoord, CellError)> = None;
    let mut fallback: Option<(CellCoord, CellError)> = None;

    let mut stack: Vec<(SheetId, &ExprAst)> = vec![(cur.sheet, ast)];
    let mut expanded_names: Vec<(SheetId, ExprAst)> = Vec::new();

    // Note: expanded defined-name ASTs are inspected in a second phase to keep borrows clean.
    while let Some((ctx_sheet, node)) = stack.pop() {
        match node {
            ExprAst::CellRef(cr) => {
                let Some(target_sid) = resolve_local_sheet(wb, ctx_sheet, &cr.sheet) else {
                    continue;
                };
                let Some(sh) = wb.sheet(target_sid) else {
                    continue;
                };
                let (Some((vr, _)), Some((vc, _))) = (
                    cr.row.resolve_index(Some(&sh.rows), EXCEL_MAX_ROWS),
                    cr.col.resolve_index(Some(&sh.cols), EXCEL_MAX_COLS),
                ) else {
                    continue;
                };
                let Some((rid, cid)) = sh.cell_ids_at(vr, vc) else {
                    continue;
                };
                let anchor = CellCoord::new(target_sid, rid, cid);
                if cr.spill_range {
                    if let Some(rect) = graph.active_spill_rect_for_eval(wb, anchor) {
                        scan_rect_for_error(
                            wb,
                            target_sid,
                            rect,
                            cur_err,
                            visited,
                            &mut matching,
                            &mut fallback,
                        );
                        if matching.is_some() {
                            return matching;
                        }
                    }
                }
                if !visited.contains(&anchor) {
                    if let CellValue::Error(e) = sh.get_cell(rid, cid).value {
                        if e == cur_err {
                            return Some((anchor, e));
                        }
                        if fallback.is_none() {
                            fallback = Some((anchor, e));
                        }
                    }
                }
            }
            ExprAst::RangeRef(rr) => {
                let Some(target_sid) = resolve_local_sheet(wb, ctx_sheet, &rr.sheet) else {
                    continue;
                };
                let Some(sh) = wb.sheet(target_sid) else {
                    continue;
                };
                let whole_cols = rr.r1.is_whole_axis() && rr.r2.is_whole_axis();
                let whole_rows = rr.c1.is_whole_axis() && rr.c2.is_whole_axis();
                let vr_pair = if whole_cols {
                    Some(((0, false), (sh.rows.len().saturating_sub(1), false)))
                } else {
                    resolve_range_axis_pair(
                        &rr.r1,
                        &rr.r2,
                        &rr.row_witness,
                        Some(&sh.rows),
                        EXCEL_MAX_ROWS,
                    )
                };
                let vc_pair = if whole_rows {
                    Some(((0, false), (sh.cols.len().saturating_sub(1), false)))
                } else {
                    resolve_range_axis_pair(
                        &rr.c1,
                        &rr.c2,
                        &rr.col_witness,
                        Some(&sh.cols),
                        EXCEL_MAX_COLS,
                    )
                };
                if let (Some(((vr1, _), (vr2, _))), Some(((vc1, _), (vc2, _)))) =
                    (vr_pair, vc_pair)
                {
                    let rect = VisualRect::normalized(vr1, vc1, vr2, vc2);
                    scan_rect_for_error(
                        wb,
                        target_sid,
                        rect,
                        cur_err,
                        visited,
                        &mut matching,
                        &mut fallback,
                    );
                    if matching.is_some() {
                        return matching;
                    }
                }
            }
            ExprAst::NameRef(name) => {
                if name_depth < MAX_NAME_EXPANSION_DEPTH {
                    if let Some(def) = wb.defined_name(name, Some(ctx_sheet)) {
                        let key = (def.scope, def.name.to_lowercase());
                        if seen_names.insert(key) {
                            let scope_sheet = def.scope.unwrap_or(ctx_sheet);
                            if let Ok(def_ast) = parse_formula_with_culture(
                                wb,
                                scope_sheet,
                                &def.formula,
                                graph.culture(),
                            ) {
                                expanded_names.push((scope_sheet, def_ast));
                            }
                        }
                    }
                }
            }
            ExprAst::UnaryOp { expr, .. } => {
                stack.push((ctx_sheet, expr));
            }
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                // Push rhs first so lhs is inspected first (LIFO).
                stack.push((ctx_sheet, rhs));
                stack.push((ctx_sheet, lhs));
            }
            ExprAst::FuncCall { func, args } => {
                if let BuiltinOrLambda::Named(raw) = func {
                    let upper = raw.to_ascii_uppercase();
                    match upper.as_str() {
                        // Error-handling functions swallow errors from arg 0; only fallback arg 1 propagates.
                        "IFERROR" | "IFNA" => {
                            if let Some(fb_arg) = args.get(1) {
                                stack.push((ctx_sheet, fb_arg));
                            }
                            continue;
                        }
                        // Error-inspecting predicates never propagate errors from their argument.
                        "ISERROR" | "ISERR" | "ISNA" | "ERROR.TYPE" => {
                            continue;
                        }
                        _ => {}
                    }
                }
                for arg in args.iter().rev() {
                    stack.push((ctx_sheet, arg));
                }
                if let BuiltinOrLambda::Callee(callee) = func {
                    stack.push((ctx_sheet, callee));
                }
            }
            ExprAst::StructuredRef(sr) => {
                let owner = CellCoord::new(ctx_sheet, cur.row, cur.col);
                if let Ok((target_sid, rect)) = resolve_structured_ref_rect(
                    wb,
                    owner,
                    &sr.table_name,
                    sr.table_sheet,
                    sr.table_id,
                    sr.item_spec,
                    sr.col_start_name.as_deref(),
                    sr.col_start_id,
                    sr.col_end_name.as_deref(),
                    sr.col_end_id,
                ) {
                    scan_rect_for_error(
                        wb,
                        target_sid,
                        rect,
                        cur_err,
                        visited,
                        &mut matching,
                        &mut fallback,
                    );
                    if matching.is_some() {
                        return matching;
                    }
                }
            }
            ExprAst::Literal(_)
            | ExprAst::TextLiteral(_)
            | ExprAst::OmittedArg
            | ExprAst::ArrayLiteral(_)
            | ExprAst::ExternalName { .. } => {}
        }
    }

    for (scope_sheet, def_ast) in &expanded_names {
        let name_ctx = CellCoord::new(*scope_sheet, cur.row, cur.col);
        if let Some(hit) = find_upstream_error_precedent_inner(
            wb,
            graph,
            name_ctx,
            cur_err,
            def_ast,
            visited,
            seen_names,
            name_depth + 1,
        ) {
            if hit.1 == cur_err {
                return Some(hit);
            }
            if fallback.is_none() {
                fallback = Some(hit);
            }
        }
    }

    matching.or(fallback)
}

fn scan_rect_for_error(
    wb: &Workbook,
    sheet_id: SheetId,
    rect: VisualRect,
    cur_err: CellError,
    visited: &CoordHashSet<CellCoord>,
    matching: &mut Option<(CellCoord, CellError)>,
    fallback: &mut Option<(CellCoord, CellError)>,
) {
    let Some(sh) = wb.sheet(sheet_id) else {
        return;
    };
    let max_r = sh.rows.len().saturating_sub(1);
    let max_c = sh.cols.len().saturating_sub(1);
    if rect.top_row > max_r || rect.left_col > max_c {
        return;
    }
    let bot = rect.bottom_row.min(max_r);
    let right = rect.right_col.min(max_c);

    // Bounded scan over populated cells inside `rect`, skipping DenseNumeric rows (error-free).
    for vr in rect.top_row..=bot {
        let Some(rid) = sh.rows.id_at(vr) else {
            continue;
        };
        if sh.is_row_dense_numeric(rid) {
            continue;
        }
        let row_view = sh.row_view(rid);
        for vc in rect.left_col..=right {
            let Some(cid) = sh.cols.id_at(vc) else {
                continue;
            };
            if let CellValue::Error(e) = row_view.get_value(cid) {
                let coord = CellCoord::new(sheet_id, rid, cid);
                if visited.contains(&coord) {
                    continue;
                }
                if e == cur_err {
                    *matching = Some((coord, e));
                    return;
                }
                if fallback.is_none() {
                    *fallback = Some((coord, e));
                }
            }
        }
    }
}

/// Produces a concise human-readable diagnostic message for the root `origin` cell.
fn explain_origin_error(
    wb: &Workbook,
    graph: &CalcGraph,
    origin: CellCoord,
    err: CellError,
) -> Cow<'static, str> {
    let Some(sheet) = wb.sheet(origin.sheet) else {
        return Cow::Borrowed("Worksheet not found");
    };
    let cell = sheet.get_cell(origin.row, origin.col);
    if cell.formula.is_none() {
        return Cow::Borrowed("Literal error value entered in cell");
    }

    if err == CellError::Calc && graph.is_active_circular_coord(origin) {
        return Cow::Borrowed("Circular reference detected in formula dependency chain");
    }

    let ast = parse_cell_ast(wb, graph, origin);

    match err {
        CellError::Div0 => {
            if let Some(ref tree) = ast {
                if let Some(fn_name) = first_call_name(tree) {
                    if !has_division_op(tree) {
                        return Cow::Owned(format!("Division by zero in {fn_name}"));
                    }
                }
            }
            Cow::Borrowed("Division by zero")
        }
        CellError::Name => {
            if let Some(ref tree) = ast {
                if let Some(unknown) = find_unknown_identifier(wb, graph, origin.sheet, tree) {
                    return Cow::Owned(format!("Unknown function or undefined name: {unknown}"));
                }
            }
            Cow::Borrowed("Unknown function or undefined name")
        }
        CellError::Ref => {
            if let Some(ref tree) = ast {
                if let Some(missing) = find_missing_sheet_name(wb, tree) {
                    return Cow::Owned(format!("Referenced worksheet not found: {missing}"));
                }
            }
            Cow::Borrowed("Invalid or deleted cell/sheet reference")
        }
        CellError::Spill => {
            if let Some(ref tree) = ast {
                if let Some(msg) = diagnose_spill_obstruction(wb, graph, origin, tree) {
                    return msg;
                }
            }
            Cow::Borrowed("Dynamic array spill range is obstructed or exceeds grid bounds")
        }
        CellError::NA => {
            if let Some(ref tree) = ast {
                if let Some(fn_name) = first_call_name(tree) {
                    if fn_name == "NA" {
                        return Cow::Borrowed("Explicit #N/A value produced by NA()");
                    }
                    return Cow::Owned(format!("Value not available in {fn_name}"));
                }
            }
            Cow::Borrowed("Value not available (#N/A)")
        }
        CellError::Num => {
            if let Some(ref tree) = ast {
                if let Some(fn_name) = first_call_name(tree) {
                    return Cow::Owned(format!(
                        "Numeric domain, range, or convergence error in {fn_name}"
                    ));
                }
            }
            Cow::Borrowed("Numeric domain, range, or convergence error")
        }
        CellError::Value => {
            if let Some(ref tree) = ast {
                if let Some(fn_name) = first_call_name(tree) {
                    return Cow::Owned(format!("Incompatible argument or value type in {fn_name}"));
                }
            }
            Cow::Borrowed("Incompatible argument or value type")
        }
        CellError::Null => Cow::Borrowed("Empty range intersection (#NULL!)"),
        CellError::Calc => {
            if let Some(ref tree) = ast {
                if let Some(fn_name) = first_call_name(tree) {
                    return Cow::Owned(format!("Calculation error in {fn_name}"));
                }
            }
            Cow::Borrowed("Calculation error (empty array, uncalled LAMBDA, or recursion limit)")
        }
    }
}

fn first_call_name(ast: &ExprAst) -> Option<String> {
    let mut stack = vec![ast];
    while let Some(node) = stack.pop() {
        match node {
            ExprAst::FuncCall {
                func: BuiltinOrLambda::Named(name),
                ..
            } => return Some(name.to_ascii_uppercase()),
            ExprAst::FuncCall {
                func: BuiltinOrLambda::Callee(c),
                args,
            } => {
                for a in args.iter().rev() {
                    stack.push(a);
                }
                stack.push(c);
            }
            ExprAst::UnaryOp { expr, .. } => stack.push(expr),
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                stack.push(rhs);
                stack.push(lhs);
            }
            _ => {}
        }
    }
    None
}

fn has_division_op(ast: &ExprAst) -> bool {
    let mut stack = vec![ast];
    while let Some(node) = stack.pop() {
        match node {
            ExprAst::BinaryOp {
                op: BinaryOp::Div, ..
            } => return true,
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                stack.push(rhs);
                stack.push(lhs);
            }
            ExprAst::UnaryOp { expr, .. } => stack.push(expr),
            ExprAst::FuncCall { func, args } => {
                if let BuiltinOrLambda::Callee(c) = func {
                    stack.push(c);
                }
                for a in args {
                    stack.push(a);
                }
            }
            _ => {}
        }
    }
    false
}

fn find_unknown_identifier(
    wb: &Workbook,
    graph: &CalcGraph,
    owner_sheet: SheetId,
    ast: &ExprAst,
) -> Option<String> {
    let mut stack = vec![ast];
    while let Some(node) = stack.pop() {
        match node {
            ExprAst::FuncCall { func, args } => {
                if let BuiltinOrLambda::Named(raw) = func {
                    let upper = raw.to_ascii_uppercase();
                    if !is_known_builtin(&upper)
                        && !graph.has_custom_function(&upper)
                        && wb.defined_name(raw, Some(owner_sheet)).is_none()
                    {
                        return Some(raw.to_string());
                    }
                    // Skip LET/LAMBDA parameter-binding names in simple diagnostic scan.
                    if upper == "LET" || upper == "LAMBDA" {
                        continue;
                    }
                } else if let BuiltinOrLambda::Callee(c) = func {
                    stack.push(c);
                }
                for a in args.iter().rev() {
                    stack.push(a);
                }
            }
            ExprAst::NameRef(raw) => {
                let upper = raw.to_ascii_uppercase();
                if wb.defined_name(raw, Some(owner_sheet)).is_none()
                    && !is_known_builtin(&upper)
                    && !graph.has_custom_function(&upper)
                {
                    return Some(raw.to_string());
                }
            }
            ExprAst::UnaryOp { expr, .. } => stack.push(expr),
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                stack.push(rhs);
                stack.push(lhs);
            }
            _ => {}
        }
    }
    None
}

fn find_missing_sheet_name(wb: &Workbook, ast: &ExprAst) -> Option<String> {
    let mut stack = vec![ast];
    while let Some(node) = stack.pop() {
        match node {
            ExprAst::CellRef(cr) => {
                if let BoundSheet::Named(ref name) = cr.sheet {
                    if wb.sheet_id_by_name(name).is_none() {
                        return Some(name.to_string());
                    }
                }
            }
            ExprAst::RangeRef(rr) => {
                if let BoundSheet::Named(ref name) = rr.sheet {
                    if wb.sheet_id_by_name(name).is_none() {
                        return Some(name.to_string());
                    }
                }
            }
            ExprAst::UnaryOp { expr, .. } => stack.push(expr),
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                stack.push(rhs);
                stack.push(lhs);
            }
            ExprAst::FuncCall { func, args } => {
                if let BuiltinOrLambda::Callee(c) = func {
                    stack.push(c);
                }
                for a in args.iter().rev() {
                    stack.push(a);
                }
            }
            _ => {}
        }
    }
    None
}

/// Re-evaluates a `#SPILL!` formula read-only to report the exact blocking A1 coordinate or
/// worksheet-boundary overflow.
fn diagnose_spill_obstruction(
    wb: &Workbook,
    graph: &CalcGraph,
    origin: CellCoord,
    ast: &ExprAst,
) -> Option<Cow<'static, str>> {
    let sheet = wb.sheet(origin.sheet)?;
    let top_r = sheet.rows.index_of(origin.row)?;
    let left_c = sheet.cols.index_of(origin.col)?;

    let empty_overlay = rspreadsheet_model::CoordHashMap::default();
    let empty_env = Arc::new(HashMap::new());
    let mut session = graph.session_at(wb, origin, &empty_overlay);
    let val = session.eval_expr(origin.sheet, ast, &empty_env);
    let (rows, cols) = match val {
        EvalValue::Array(arr) => (arr.rows as u32, arr.cols as u32),
        EvalValue::Reference(rref) if rref.areas.len() == 1 => {
            let area = &rref.areas[0];
            (
                area.rect.bottom_row.saturating_sub(area.rect.top_row) + 1,
                area.rect.right_col.saturating_sub(area.rect.left_col) + 1,
            )
        }
        _ => return None,
    };
    if rows == 0 || cols == 0 {
        return None;
    }
    let end_r = top_r.saturating_add(rows.saturating_sub(1));
    let end_c = left_c.saturating_add(cols.saturating_sub(1));
    if end_r >= EXCEL_MAX_ROWS || end_c >= EXCEL_MAX_COLS {
        return Some(Cow::Borrowed("Spill range extends beyond worksheet bounds"));
    }

    for vr in top_r..=end_r {
        for vc in left_c..=end_c {
            if vr == top_r && vc == left_c {
                continue;
            }
            if let Some((rid, cid)) = sheet.cell_ids_at(vr, vc) {
                let view = sheet.get_cell(rid, cid);
                let occupied = view.formula.is_some()
                    || !matches!(view.value, CellValue::Empty)
                    || graph
                        .effective_spill_owner_coord(wb, CellCoord::new(origin.sheet, rid, cid))
                        .is_some_and(|owner| owner != origin);
                if occupied {
                    let a1 = format_a1(vr, vc, false, false);
                    return Some(Cow::Owned(format!("Spill range obstructed at {a1}")));
                }
            }
        }
    }
    None
}
