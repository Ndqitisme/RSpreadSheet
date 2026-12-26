//! Formula AST evaluator supporting dynamic arrays, 2D broadcasting, lazy references,
//! short-circuit control flow, lexical `LET`/`LAMBDA` closures, dynamic dependency tracking
//! (`INDIRECT`/`OFFSET`/`SUMIF`/`AVERAGEIF`), zero-redundant-lookup range scanning, and bounded
//! recursion depth (`#CALC!` cycle safety).

use std::cell::RefCell;
use std::collections::{HashMap, HashSet};
use std::sync::Arc;

use rspreadsheet_locale::{
    NumberCulture, excel_float_cmp, excel_float_eq, excel_snap_add, excel_snap_sub,
    round_15_significant, ymdhms_to_serial,
};
use rspreadsheet_model::{
    CellCoord, CellError, CellValue, CellView, ColId, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, FormulaId,
    RowId, SheetId, SheetStore, StringInterner, StyleId, VisualRect, Workbook,
};

use crate::ast::{
    ArrayLiteralItem, AxisSpanWitness, BinaryOp, BoundAxis, BoundSheet, BuiltinOrLambda, ExprAst,
    SheetReferenceResolver, UnaryOp, resolve_range_axis_pair,
};
use crate::functions;
use crate::graph::CalcGraph;
use crate::value::{
    Array2D, CustomEvalContext, EvalScalar, EvalValue, LambdaCallable, LexicalEnv, ResolvedArea,
    ResolvedRef, SheetTarget, excel_scalar_cmp, excel_scalar_eq,
};

/// Maximum nested formula / recursive `LAMBDA` call depth before returning `#CALC!` safely.
pub const MAX_EVAL_DEPTH: usize = 256;

/// Dynamic precedent recorded at runtime by `INDIRECT`, `OFFSET`, or implicitly resized `SUMIF`/`AVERAGEIF`.
#[derive(Clone, PartialEq, Eq, Hash, Debug)]
pub struct DynamicDep {
    pub sheet: SheetId,
    pub rect: VisualRect,
}

/// Precomputed flags for scanning a [`VisualRect`] on a target sheet without per-cell `HashMap` probes
/// when neither `active_cells` nor `overlay_values` intersects the scanned area.
#[derive(Clone, Copy, Debug)]
pub struct AreaScanFlags {
    pub local_sheet: Option<SheetId>,
    pub check_active: bool,
    pub check_overlay: bool,
}

struct DeferredAstCall {
    sheet: SheetId,
    ast: Arc<ExprAst>,
    env: LexicalEnv,
}

struct DeferredEagerCall {
    sheet: SheetId,
    upper: String,
    eval_args: Vec<EvalValue>,
}

enum VmStep {
    Done,
    EvalDeferred(Box<DeferredAstCall>),
    RunEager(Box<DeferredEagerCall>),
}

struct LetBindState<'b> {
    sheet: SheetId,
    args: &'b [ExprAst],
    pair_idx: usize,
    total_pairs: usize,
    local_map: HashMap<String, EvalValue>,
    ident: String,
}

struct SwitchCaseState<'b> {
    sheet: SheetId,
    args: &'b [ExprAst],
    env: LexicalEnv,
    target_sc: EvalScalar,
    case_idx: usize,
    pairs_end: usize,
    has_default: bool,
}

struct ChooseMultiState<'b> {
    sheet: SheetId,
    args: &'b [ExprAst],
    env: LexicalEnv,
    idx_arr: Array2D,
    cached: Vec<Option<Array2D>>,
    scan_pos: usize,
    pending_slot: usize,
    max_r: usize,
    max_c: usize,
}

struct MapVmState {
    callable: LambdaCallable,
    input_arrays: Vec<Array2D>,
    rows: usize,
    cols: usize,
    next_idx: usize,
    total: usize,
    out: Vec<EvalScalar>,
    call_args: Vec<EvalValue>,
}

struct ReduceScanVmState {
    callable: LambdaCallable,
    arr: Array2D,
    acc: EvalValue,
    next_idx: usize,
    is_scan: bool,
    out: Vec<EvalScalar>,
}

struct MakeArrayVmState {
    callable: LambdaCallable,
    rows: usize,
    cols: usize,
    next_idx: usize,
    total: usize,
    out: Vec<EvalScalar>,
}

struct ByAxisVmState {
    callable: LambdaCallable,
    arr: Array2D,
    by_row: bool,
    next_idx: usize,
    total: usize,
    out: Vec<EvalScalar>,
}

enum VmTask<'b> {
    Eval {
        sheet: SheetId,
        ast: &'b ExprAst,
        env: LexicalEnv,
    },
    PopDepth,
    CoerceOmittedToZero,
    ApplyUnary(UnaryOp),
    ApplyBinary(BinaryOp),
    FinishEagerNamed {
        sheet: SheetId,
        upper: String,
        arity: usize,
    },
    AfterCallee {
        sheet: SheetId,
        args: &'b [ExprAst],
        env: LexicalEnv,
    },
    InvokeBoundCallable {
        bound: EvalValue,
        arity: usize,
    },
    AfterDefinedNameCallee {
        sheet: SheetId,
        raw_name: &'b str,
        args: &'b [ExprAst],
        env: LexicalEnv,
    },
    IfDecide {
        sheet: SheetId,
        args: &'b [ExprAst],
        env: LexicalEnv,
    },
    IfMultiCombine {
        cond_arr: Array2D,
        has_else: bool,
    },
    IfErrorDecide {
        sheet: SheetId,
        fallback: &'b ExprAst,
        env: LexicalEnv,
        na_only: bool,
    },
    IfErrorMultiCombine {
        arr: Array2D,
        na_only: bool,
    },
    IfsDecide {
        sheet: SheetId,
        args: &'b [ExprAst],
        env: LexicalEnv,
        pair_offset: usize,
    },
    SwitchAfterTarget {
        sheet: SheetId,
        args: &'b [ExprAst],
        env: LexicalEnv,
    },
    SwitchAfterCase(Box<SwitchCaseState<'b>>),
    ChooseAfterIndex {
        sheet: SheetId,
        args: &'b [ExprAst],
        env: LexicalEnv,
    },
    ChooseMultiAfterSlot(Box<ChooseMultiState<'b>>),
    LetBind(Box<LetBindState<'b>>),
    ContinueMap(Box<MapVmState>),
    ContinueReduceScan(Box<ReduceScanVmState>),
    ContinueMakeArray(Box<MakeArrayVmState>),
    ContinueByAxis(Box<ByAxisVmState>),
}

struct EvalVm<'b> {
    tasks: Vec<VmTask<'b>>,
    vals: Vec<EvalValue>,
}

impl<'b> EvalVm<'b> {
    fn new(sheet: SheetId, ast: &'b ExprAst, env: &LexicalEnv) -> Self {
        Self {
            tasks: vec![VmTask::Eval {
                sheet,
                ast,
                env: Arc::clone(env),
            }],
            vals: Vec::new(),
        }
    }
}

#[derive(Default)]
pub(crate) struct ReadFormulaTracker {
    pub(crate) vec: Vec<CellCoord>,
    set: HashSet<CellCoord>,
}

impl ReadFormulaTracker {
    #[inline]
    fn record(&mut self, coord: CellCoord) {
        if self.vec.len() < 16 {
            if !self.vec.contains(&coord) {
                self.vec.push(coord);
                if self.vec.len() == 16 {
                    self.set.extend(self.vec.iter().copied());
                }
            }
        } else if self.set.insert(coord) {
            self.vec.push(coord);
        }
    }
}

/// Active evaluation context for a single formula cell (and any on-demand dirty precedents).
pub struct EvalSession<'a> {
    pub wb: &'a Workbook,
    pub graph: &'a CalcGraph,
    pub caller: CellCoord,
    pub culture: &'a NumberCulture,
    pub resolver: Option<&'a dyn SheetReferenceResolver>,
    pub depth: usize,
    pub rng_state: u64,
    pub now_unix_ms: Option<f64>,
    pub tz_offset_minutes: i32,
    /// Dynamic dependencies touched via `INDIRECT` / `OFFSET` / `SUMIF` / `AVERAGEIF` during evaluation.
    pub dynamic_deps: Vec<DynamicDep>,
    /// Spill anchors (`A1#`) touched during this cell's evaluation.
    pub spill_deps: Vec<CellCoord>,
    /// Active call-stack coordinates actually read during this evaluation (cannot be masked by `IFERROR`!).
    pub cycle_targets: RefCell<Vec<CellCoord>>,
    /// Freshly evaluated cell values computed earlier in the current recalculation pass.
    pub overlay_values: &'a HashMap<CellCoord, EvalScalar>,
    /// Optional overlay spill rects computed during read-only hypothetical evaluation
    /// (e.g. Custom Data Validation); `Some(rect)` overrides the spill bounds of `anchor`,
    /// `None` indicates `anchor` no longer spills in the overlay (`#SPILL!` or scalar).
    pub(crate) overlay_spills: Option<&'a HashMap<CellCoord, Option<VisualRect>>>,
    /// Active evaluation call stack for cycle detection when evaluating nested dirty precedents.
    pub active_cells: &'a [CellCoord],
    pub(crate) active_set: Option<&'a HashSet<CellCoord>>,
    pub(crate) evaluated_cells: Option<&'a HashSet<CellCoord>>,
    pub(crate) include_evaluated_reads: bool,
    pub(crate) read_formulas: RefCell<ReadFormulaTracker>,
}

impl<'a> EvalSession<'a> {
    #[inline]
    pub fn date1904(&self) -> bool {
        self.wb.date_system_1904
    }

    #[inline]
    pub(crate) fn is_active_cell(&self, coord: CellCoord) -> bool {
        match self.active_set {
            Some(set) => set.contains(&coord),
            None => self.active_cells.contains(&coord),
        }
    }

    /// If `coord` itself is on `active_cells` OR `coord` is a ghost spill cell (active or circular)
    /// whose owning anchor is on `active_cells`, returns `Some(active_owner_coord)`.
    #[inline]
    pub(crate) fn active_cycle_owner_of(&self, coord: CellCoord) -> Option<CellCoord> {
        if self.is_active_cell(coord) {
            return Some(coord);
        }
        if let Some(owner) = self.graph.effective_spill_owner_coord(self.wb, coord) {
            if self.is_active_cell(owner) {
                return Some(owner);
            }
        }
        None
    }

    #[inline]
    pub(crate) fn record_unevaluated_formula_read(&self, coord: CellCoord) {
        if coord == self.caller || self.is_active_cell(coord) {
            return;
        }
        if !self.include_evaluated_reads
            && !self.graph.is_active_circular_coord(coord)
            && self.evaluated_cells.is_some_and(|ev| ev.contains(&coord))
        {
            return;
        }
        self.read_formulas.borrow_mut().record(coord);
    }

    #[inline]
    pub fn record_cycle_hit(&self, coord: CellCoord) {
        let mut targets = self.cycle_targets.borrow_mut();
        if !targets.contains(&coord) {
            targets.push(coord);
        }
    }

    /// Precomputes whether `self.active_cells` or `self.overlay_values` intersects `(target, rect)`
    /// once per range scan instead of probing `HashMap`s on every visited cell.
    pub fn area_scan_flags(
        &self,
        target: &SheetTarget,
        sheet: &SheetStore,
        rect: VisualRect,
    ) -> AreaScanFlags {
        let SheetTarget::Local(sid) = *target else {
            return AreaScanFlags {
                local_sheet: None,
                check_active: false,
                check_overlay: false,
            };
        };
        let mut check_active = false;
        for &ac in self.active_cells {
            if ac.sheet == sid {
                if let (Some(vr), Some(vc)) =
                    (sheet.rows.index_of(ac.row), sheet.cols.index_of(ac.col))
                {
                    if rect.contains(vr, vc) {
                        check_active = true;
                        break;
                    }
                }
                if self.graph.active_cell_spills_into_rect(sheet, ac, rect) {
                    check_active = true;
                    break;
                }
            }
        }
        let cells = (rect.row_span() as usize).saturating_mul(rect.col_span() as usize);
        let check_overlay = if cells < self.overlay_values.len() {
            (rect.top_row..=rect.bottom_row).any(|vr| {
                (rect.left_col..=rect.right_col).any(|vc| {
                    sheet.cell_ids_at(vr, vc).is_some_and(|(row, col)| {
                        self.overlay_values.contains_key(&CellCoord::new(sid, row, col))
                    })
                })
            })
        } else {
            self.overlay_values.keys().any(|coord| {
                coord.sheet == sid
                    && sheet
                        .rows
                        .index_of(coord.row)
                        .zip(sheet.cols.index_of(coord.col))
                        .is_some_and(|(vr, vc)| rect.contains(vr, vc))
            })
        };
        AreaScanFlags {
            local_sheet: Some(sid),
            check_active,
            check_overlay,
        }
    }

    /// Visits populated cells in `rect` on `sheet`, using adaptive strip-mining on sparse mega-ranges
    /// (`1,048,576` rows with `65..4,096` populated rows) and a single-lookup `DenseNumericRow` fast-path
    /// on dense numeric columns so `=SUM(A:A)` stays fast without redundant lookups.
    pub fn for_each_sheet_cell_in_rect<F>(&self, sheet: &SheetStore, rect: VisualRect, mut f: F)
    where
        F: FnMut(u32, u32, RowId, ColId, CellView),
    {
        if sheet.rows.is_empty() || sheet.cols.is_empty() {
            return;
        }
        if rect.top_row > rect.bottom_row || rect.left_col > rect.right_col {
            return;
        }
        if rect.top_row >= sheet.rows.len() || rect.left_col >= sheet.cols.len() {
            return;
        }

        let is_local_sheet = self
            .wb
            .sheet(sheet.id)
            .is_some_and(|s| std::ptr::eq(s, sheet));
        if is_local_sheet {
            for &ac in self.active_cells {
                if ac.sheet == sheet.id {
                    let direct_in_rect = sheet
                        .rows
                        .index_of(ac.row)
                        .zip(sheet.cols.index_of(ac.col))
                        .is_some_and(|(vr, vc)| rect.contains(vr, vc));
                    if direct_in_rect || self.graph.active_cell_spills_into_rect(sheet, ac, rect) {
                        self.record_cycle_hit(ac);
                    }
                }
            }
            self.graph
                .for_each_circular_spill_in_rect(sheet, rect, |_gc, owner| {
                    if self.is_active_cell(owner) {
                        self.record_cycle_hit(owner);
                    } else {
                        self.record_unevaluated_formula_read(owner);
                    }
                });
        }
        let mut observe_and_call = |vr: u32, vc: u32, rid: RowId, cid: ColId, view: CellView| {
            if is_local_sheet {
                let coord = CellCoord::new(sheet.id, rid, cid);
                if let Some(hit) = self.active_cycle_owner_of(coord) {
                    self.record_cycle_hit(hit);
                } else if view.formula.is_some() || self.graph.has_formula_coord(coord) {
                    self.record_unevaluated_formula_read(coord);
                } else if let Some(owner) = self.graph.effective_spill_owner_coord(self.wb, coord) {
                    self.record_unevaluated_formula_read(owner);
                }
            }
            f(vr, vc, rid, cid, view);
        };

        let r_start = rect.top_row;
        let r_end = rect.bottom_row.min(sheet.rows.len() - 1);
        let c_start = rect.left_col;
        let c_end = rect.right_col.min(sheet.cols.len() - 1);
        let row_span = (r_end - r_start + 1) as usize;

        if row_span >= 16_384 {
            let chunks = sheet.allocated_chunk_count();
            if (2..=128).contains(&chunks) && is_local_sheet {
                let pop = sheet.populated_row_count();
                if pop == 0 {
                    return;
                }
                if pop > 64 && pop <= 8_192 && row_span > pop.saturating_mul(8) {
                    self.graph
                        .visit_verified_sparse_rows(sheet, pop, rect, observe_and_call);
                    return;
                }
            }

            let row_slice = sheet.rows.as_slice();
            // O(1) 16-point density sample across `[r_start..=r_end]` (using `allocated_chunk_count`
            // and `dense_numeric_row` / `get_value` so we never probe the 24 MB `rows.pos_of` table).
            let target_cid = sheet.cols.as_slice()[c_start as usize];
            let mut sample_dense = 0u32;
            let step = (row_span / 16).max(1);
            for i in 0..16usize {
                let idx = (r_start as usize + i * step).min(r_end as usize);
                let rid = row_slice[idx];
                if sheet.is_row_dense_numeric(rid) {
                    sample_dense += 1;
                }
            }

            // Fast-path A: Single-column dense numeric scan (`=SUM(A:A)` on `DenseNumericRow` table).
            // Reuses the shared `Arc<[ColId]>` pointer across consecutive rows in `O(1)`,
            // performing 1 lookup per row instead of 2+.
            if c_start == c_end && sample_dense >= 8 {
                let mut cached_ptr: *const ColId = std::ptr::null();
                let mut cached_len: usize = 0;
                let mut cached_off: Option<usize> = None;

                for (offset, &rid) in row_slice[r_start as usize..=r_end as usize]
                    .iter()
                    .enumerate()
                {
                    let v_row = r_start + offset as u32;
                    if let Some(dense) = sheet.dense_numeric_row(rid) {
                        let cids = dense.col_ids();
                        if cids.as_ptr() != cached_ptr || cids.len() != cached_len {
                            cached_ptr = cids.as_ptr();
                            cached_len = cids.len();
                            cached_off = cids.iter().position(|&c| c == target_cid);
                        }
                        if let Some(off) = cached_off {
                            if dense.is_valid_at(off) {
                                observe_and_call(
                                    v_row,
                                    c_start,
                                    rid,
                                    target_cid,
                                    CellView {
                                        value: CellValue::Number(dense.values()[off]),
                                        formula: None,
                                        style: StyleId::DEFAULT,
                                        has_extra: false,
                                    },
                                );
                            }
                        }
                    } else {
                        let val = sheet.get_value(rid, target_cid);
                        let fid = sheet.get_formula(rid, target_cid);
                        if !val.is_empty() || fid.is_some() {
                            observe_and_call(
                                v_row,
                                c_start,
                                rid,
                                target_cid,
                                CellView {
                                    value: val,
                                    formula: fid,
                                    style: StyleId::DEFAULT,
                                    has_extra: false,
                                },
                            );
                        }
                    }
                }
                return;
            }
        }

        sheet.for_each_cell_in_visual_rect(rect, observe_and_call);
    }

    /// Generates a uniform pseudo-random `f64` in `[0.0, 1.0)` using SplitMix64 (100% `wasm32`-safe).
    pub fn next_rand_f64(&mut self) -> f64 {
        self.rng_state = self.rng_state.wrapping_add(0x9E37_79B9_7F4A_7C15);
        let mut z = self.rng_state;
        z = (z ^ (z >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
        z = (z ^ (z >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
        z ^= z >> 31;
        ((z >> 11) as f64) * (1.0 / ((1u64 << 53) as f64))
    }

    /// Returns the current Excel serial timestamp for `NOW()` / `TODAY()` (`wasm32`-safe).
    pub fn current_now_serial(&self) -> f64 {
        let unix_ms = match self.now_unix_ms {
            Some(ms) => ms,
            None => default_platform_unix_ms(),
        };
        let local_ms = unix_ms + (self.tz_offset_minutes as f64) * 60_000.0;
        let total_secs = (local_ms / 1000.0).floor() as i64;
        let days_since_1970 = total_secs.div_euclid(86_400);
        let sec_of_day = total_secs.rem_euclid(86_400) as u32;
        let (y, m, d) = civil_from_unix_days(days_since_1970);
        let h = sec_of_day / 3600;
        let min = (sec_of_day % 3600) / 60;
        let s = sec_of_day % 60;
        ymdhms_to_serial(y, m, d, h, min, s, self.date1904()).unwrap_or(1.0)
    }

    /// Resolves a [`SheetTarget`] to `(&SheetStore, &StringInterner)`.
    pub fn resolve_target_sheet(
        &self,
        target: &SheetTarget,
    ) -> Option<(&'a SheetStore, &'a StringInterner)> {
        match target {
            SheetTarget::Local(sid) => Some((self.wb.sheet(*sid)?, &self.wb.strings)),
            SheetTarget::External(name) => {
                if let Some(st) = self.wb.sheet_by_name(name) {
                    return Some((st, &self.wb.strings));
                }
                self.resolver?.resolve_sheet(name)
            }
        }
    }

    /// Resolves an AST [`BoundSheet`] relative to `owner_sheet`.
    pub fn resolve_bound_sheet(
        &self,
        owner_sheet: SheetId,
        bound: &BoundSheet,
    ) -> Option<SheetTarget> {
        match bound {
            BoundSheet::Current => {
                self.wb.sheet(owner_sheet)?;
                Some(SheetTarget::Local(owner_sheet))
            }
            BoundSheet::Local(sid) => {
                self.wb.sheet(*sid)?;
                Some(SheetTarget::Local(*sid))
            }
            BoundSheet::Named(name) => {
                if let Some(sid) = self.wb.sheet_id_by_name(name) {
                    Some(SheetTarget::Local(sid))
                } else if let Some(res) = self.resolver {
                    if res.resolve_sheet(name).is_some() {
                        Some(SheetTarget::External(name.clone()))
                    } else {
                        None
                    }
                } else {
                    None
                }
            }
        }
    }

    /// Reads a single cell value at `(visual_row, visual_col)` on `target`, checking `active_cells`
    /// and `overlay_values` first (recording any circular hit on `self.cycle_targets`).
    pub fn read_cell_at(
        &mut self,
        target: &SheetTarget,
        visual_row: u32,
        visual_col: u32,
    ) -> EvalScalar {
        let Some((sheet, strings)) = self.resolve_target_sheet(target) else {
            return EvalScalar::Error(CellError::Ref);
        };
        if let SheetTarget::Local(sid) = *target {
            if let Some((rid, cid)) = sheet.cell_ids_at(visual_row, visual_col) {
                let coord = CellCoord::new(sid, rid, cid);
                if let Some(hit) = self.active_cycle_owner_of(coord) {
                    self.record_cycle_hit(hit);
                    return EvalScalar::Error(CellError::Calc);
                }
                if sheet.get_formula(rid, cid).is_some() || self.graph.has_formula_coord(coord) {
                    self.record_unevaluated_formula_read(coord);
                } else if let Some(owner) = self.graph.effective_spill_owner_coord(self.wb, coord) {
                    self.record_unevaluated_formula_read(owner);
                }
                if !self.overlay_values.is_empty() {
                    if let Some(ov) = self.overlay_values.get(&coord) {
                        return ov.clone();
                    }
                }
            }
        }
        EvalScalar::from_cell_value(&sheet.get_value_at(visual_row, visual_col), strings)
    }

    /// Immutable cell read variant used inside read-only closures that have already checked `active_cells`
    /// (or report cycle hits separately).
    pub fn peek_cell_at(
        &self,
        target: &SheetTarget,
        visual_row: u32,
        visual_col: u32,
    ) -> (EvalScalar, Option<CellCoord>) {
        let Some((sheet, strings)) = self.resolve_target_sheet(target) else {
            return (EvalScalar::Error(CellError::Ref), None);
        };
        if let SheetTarget::Local(sid) = *target {
            if let Some((rid, cid)) = sheet.cell_ids_at(visual_row, visual_col) {
                let coord = CellCoord::new(sid, rid, cid);
                if let Some(hit) = self.active_cycle_owner_of(coord) {
                    self.record_cycle_hit(hit);
                    return (EvalScalar::Error(CellError::Calc), Some(hit));
                }
                if sheet.get_formula(rid, cid).is_some() || self.graph.has_formula_coord(coord) {
                    self.record_unevaluated_formula_read(coord);
                } else if let Some(owner) = self.graph.effective_spill_owner_coord(self.wb, coord) {
                    self.record_unevaluated_formula_read(owner);
                }
                if !self.overlay_values.is_empty() {
                    if let Some(ov) = self.overlay_values.get(&coord) {
                        return (ov.clone(), None);
                    }
                }
            }
        }
        (
            EvalScalar::from_cell_value(&sheet.get_value_at(visual_row, visual_col), strings),
            None,
        )
    }

    /// Resolves an already-fetched `(rid, cid, &CellValue)` from `for_each_cell_in_visual_rect`
    /// using precomputed [`AreaScanFlags`] (`0` `HashMap` lookups in the common path!).
    #[inline]
    pub fn resolve_visited_value(
        &self,
        flags: AreaScanFlags,
        rid: RowId,
        cid: ColId,
        raw_value: &CellValue,
        strings: &StringInterner,
        cycle_hit_out: &mut Option<CellCoord>,
    ) -> EvalScalar {
        if let Some(sid) = flags.local_sheet {
            if flags.check_active || flags.check_overlay {
                let coord = CellCoord::new(sid, rid, cid);
                if flags.check_active {
                    if let Some(hit) = self.active_cycle_owner_of(coord) {
                        self.record_cycle_hit(hit);
                        if cycle_hit_out.is_none() {
                            *cycle_hit_out = Some(hit);
                        }
                        return EvalScalar::Error(CellError::Calc);
                    }
                }
                if flags.check_overlay {
                    if let Some(ov) = self.overlay_values.get(&coord) {
                        return ov.clone();
                    }
                }
            }
        }
        EvalScalar::from_cell_value(raw_value, strings)
    }

    /// Returns `true` if the cell at `(visual_row, visual_col)` on `target` is genuinely empty
    /// (no value AND no formula — used by `ISBLANK` and `TRIMRANGE`).
    pub fn is_cell_truly_blank(
        &mut self,
        target: &SheetTarget,
        visual_row: u32,
        visual_col: u32,
    ) -> bool {
        let Some((sheet, _)) = self.resolve_target_sheet(target) else {
            return false;
        };
        let Some((rid, cid)) = sheet.cell_ids_at(visual_row, visual_col) else {
            return true;
        };
        if let SheetTarget::Local(sid) = *target {
            let coord = CellCoord::new(sid, rid, cid);
            if let Some(hit) = self.active_cycle_owner_of(coord) {
                self.record_cycle_hit(hit);
                return false;
            }
            if sheet.get_formula(rid, cid).is_some() || self.graph.has_formula_coord(coord) {
                self.record_unevaluated_formula_read(coord);
            } else if let Some(owner) = self.graph.effective_spill_owner_coord(self.wb, coord) {
                self.record_unevaluated_formula_read(owner);
            }
            if !self.overlay_values.is_empty() {
                if let Some(ov) = self.overlay_values.get(&coord) {
                    return ov.is_empty()
                        && sheet.get_formula(rid, cid).is_none()
                        && self.graph.formula_id_at((sid, rid, cid)).is_none();
                }
            }
            let view = sheet.get_cell(rid, cid);
            return view.value.is_empty()
                && view.formula.is_none()
                && self.graph.formula_id_at((sid, rid, cid)).is_none();
        }
        let view = sheet.get_cell(rid, cid);
        view.value.is_empty() && view.formula.is_none()
    }

    /// Looks up the [`FormulaId`] attached to `(visual_row, visual_col)` on a local worksheet.
    pub fn formula_id_at_visual(
        &self,
        target: &SheetTarget,
        visual_row: u32,
        visual_col: u32,
    ) -> Option<FormulaId> {
        let SheetTarget::Local(sid) = *target else {
            return None;
        };
        let sheet = self.wb.sheet(sid)?;
        let (rid, cid) = sheet.cell_ids_at(visual_row, visual_col)?;
        self.graph
            .formula_id_at((sid, rid, cid))
            .or_else(|| sheet.get_formula(rid, cid))
    }

    /// Clamps a [`ResolvedArea`] that spans a whole column (`D:D`) or whole row (`5:5`) to the
    /// target worksheet's `used_visual_bounds()`.
    pub fn effective_materialized_rect(&self, area: &ResolvedArea) -> Option<VisualRect> {
        let (sheet, _) = self.resolve_target_sheet(&area.target)?;
        let mut rect = area.rect;
        if area.whole_row_span || area.whole_col_span {
            let used = sheet.used_visual_bounds();
            if area.whole_row_span {
                let max_r = used.map_or(0, |b| b.bottom_row);
                rect.bottom_row = max_r.max(rect.top_row);
            }
            if area.whole_col_span {
                let max_c = used.map_or(0, |b| b.right_col);
                rect.right_col = max_c.max(rect.left_col);
            }
        }
        Some(rect)
    }

    /// Materializes a [`ResolvedArea`] into a dense [`Array2D`].
    pub fn materialize_area(&mut self, area: &ResolvedArea) -> Result<Array2D, CellError> {
        let Some((sheet, strings)) = self.resolve_target_sheet(&area.target) else {
            return Err(CellError::Ref);
        };
        let rect = self.effective_materialized_rect(area).ok_or(CellError::Ref)?;
        let rows = (rect.row_span() as usize).max(1);
        let cols = (rect.col_span() as usize).max(1);
        if rows.saturating_mul(cols) > 4_194_304 {
            return Err(CellError::Num);
        }
        let flags = self.area_scan_flags(&area.target, sheet, rect);
        let mut cycle_hit: Option<CellCoord> = None;
        let mut arr = Array2D::filled(rows, cols, EvalScalar::Empty);
        self.for_each_sheet_cell_in_rect(sheet, rect, |vr, vc, rid, cid, view| {
            let r = (vr - rect.top_row) as usize;
            let c = (vc - rect.left_col) as usize;
            if r < rows && c < cols {
                let val =
                    self.resolve_visited_value(flags, rid, cid, &view.value, strings, &mut cycle_hit);
                arr.set(r, c, val);
            }
        });
        if flags.check_active {
            if let Some(sid) = flags.local_sheet {
                for &ac in self.active_cells {
                    if ac.sheet == sid {
                        if let (Some(vr), Some(vc)) =
                            (sheet.rows.index_of(ac.row), sheet.cols.index_of(ac.col))
                        {
                            if rect.contains(vr, vc) {
                                if cycle_hit.is_none() {
                                    cycle_hit = Some(ac);
                                }
                                arr.set(
                                    (vr - rect.top_row) as usize,
                                    (vc - rect.left_col) as usize,
                                    EvalScalar::Error(CellError::Calc),
                                );
                            }
                        }
                        self.graph.for_each_spill_ghost_of_anchor_in_rect(
                            sheet,
                            ac,
                            rect,
                            |vr, vc| {
                                if cycle_hit.is_none() {
                                    cycle_hit = Some(ac);
                                }
                                arr.set(
                                    (vr - rect.top_row) as usize,
                                    (vc - rect.left_col) as usize,
                                    EvalScalar::Error(CellError::Calc),
                                );
                            },
                        );
                    }
                }
            }
        }
        if let Some(ch) = cycle_hit {
            self.record_cycle_hit(ch);
        }
        if flags.check_overlay {
            if let Some(sid) = flags.local_sheet {
                for (&coord, ov) in self.overlay_values {
                    if coord.sheet == sid && self.active_cycle_owner_of(coord).is_none() {
                        if let (Some(vr), Some(vc)) =
                            (sheet.rows.index_of(coord.row), sheet.cols.index_of(coord.col))
                        {
                            if rect.contains(vr, vc) {
                                arr.set(
                                    (vr - rect.top_row) as usize,
                                    (vc - rect.left_col) as usize,
                                    ov.clone(),
                                );
                            }
                        }
                    }
                }
            }
        }
        Ok(arr)
    }

    /// Resolves a top-level [`EvalValue`] (including single-cell and multi-cell [`EvalValue::Reference`]s)
    /// while keeping `active_cells` cycle detection and `overlay_values` live!
    pub fn finalize_top_level(&mut self, val: EvalValue) -> EvalValue {
        match val {
            EvalValue::Reference(rref) => {
                if rref.areas.len() != 1 {
                    return EvalValue::error(CellError::Value);
                }
                let area = &rref.areas[0];
                if area.rect.is_single_cell() && !area.whole_row_span && !area.whole_col_span {
                    let sc = self.read_cell_at(&area.target, area.rect.top_row, area.rect.left_col);
                    if sc.is_empty() {
                        EvalValue::number(0.0)
                    } else {
                        EvalValue::Scalar(sc)
                    }
                } else {
                    match self.materialize_area(area) {
                        Ok(arr) => EvalValue::Array(arr),
                        Err(e) => EvalValue::error(e),
                    }
                }
            }
            other => other,
        }
    }

    /// Coerces any [`EvalValue`] into an [`Array2D`] (scalars become `1x1`, references materialize their first area).
    pub fn to_array(&mut self, val: &EvalValue) -> Result<Array2D, CellError> {
        match val {
            EvalValue::Omitted => Ok(Array2D::single(EvalScalar::Empty)),
            EvalValue::Scalar(s) => Ok(Array2D::single(s.clone())),
            EvalValue::Array(arr) => Ok(arr.clone()),
            EvalValue::Callable(_) => Err(CellError::Calc),
            EvalValue::Reference(rref) => {
                if rref.areas.len() != 1 {
                    return Err(CellError::Value);
                }
                self.materialize_area(&rref.areas[0])
            }
        }
    }

    /// Coerces any [`EvalValue`] into a single [`EvalScalar`].
    pub fn to_scalar(&mut self, val: &EvalValue) -> EvalScalar {
        match val {
            EvalValue::Omitted => EvalScalar::Empty,
            EvalValue::Scalar(s) => s.clone(),
            EvalValue::Callable(_) => EvalScalar::Error(CellError::Calc),
            EvalValue::Array(arr) => arr.get(0, 0).clone(),
            EvalValue::Reference(rref) => {
                let Some(area) = rref.first_area() else {
                    return EvalScalar::Error(CellError::Ref);
                };
                if area.rect.is_single_cell() {
                    return self.read_cell_at(&area.target, area.rect.top_row, area.rect.left_col);
                }
                self.implicit_intersect_area(area)
            }
        }
    }

    /// Performs Excel `@` implicit intersection on a worksheet [`ResolvedArea`].
    pub fn implicit_intersect_area(&mut self, area: &ResolvedArea) -> EvalScalar {
        if area.rect.is_single_cell() {
            return self.read_cell_at(&area.target, area.rect.top_row, area.rect.left_col);
        }
        if let SheetTarget::Local(sid) = area.target {
            if sid == self.caller.sheet {
                if let Some(sheet) = self.wb.sheet(sid) {
                    let caller_vr = sheet.rows.index_of(self.caller.row);
                    let caller_vc = sheet.cols.index_of(self.caller.col);
                    if area.rect.left_col == area.rect.right_col {
                        if let Some(vr) = caller_vr {
                            if vr >= area.rect.top_row && vr <= area.rect.bottom_row {
                                return self.read_cell_at(&area.target, vr, area.rect.left_col);
                            }
                        }
                    } else if area.rect.top_row == area.rect.bottom_row {
                        if let Some(vc) = caller_vc {
                            if vc >= area.rect.left_col && vc <= area.rect.right_col {
                                return self.read_cell_at(&area.target, area.rect.top_row, vc);
                            }
                        }
                    }
                }
            }
        }
        EvalScalar::Error(CellError::Value)
    }

    /// Evaluates `ast` anchored on `owner_sheet` with lexical `env` using an explicit heap-stack VM
    /// (`O(1)` call-stack frames for arbitrarily deep `UnaryOp`, `BinaryOp`, `IF`, `IFS`, `SWITCH`,
    /// `CHOOSE`, `IFERROR`, `IFNA`, `LET`, and eager `FuncCall` trees, and tiny `< 160 B` frames for
    /// recursive `LAMBDA` closures and higher-order `MAP`/`REDUCE`/`SCAN`/`BYROW`/`BYCOL`/`MAKEARRAY`).
    pub fn eval_expr(&mut self, owner_sheet: SheetId, ast: &ExprAst, env: &LexicalEnv) -> EvalValue {
        if self.depth >= MAX_EVAL_DEPTH {
            return EvalValue::error(CellError::Calc);
        }
        let mut vm = Box::new(EvalVm::new(owner_sheet, ast, env));
        loop {
            match self.drive_vm(&mut vm) {
                VmStep::Done => break,
                VmStep::EvalDeferred(deferred) => {
                    // `drive_vm` has already returned and popped its stack frame before this recursive call!
                    let sub_val = self.eval_expr(deferred.sheet, &deferred.ast, &deferred.env);
                    vm.vals.push(sub_val);
                }
                VmStep::RunEager(eager) => {
                    let res = functions::eval_eager_builtin(
                        self,
                        eager.sheet,
                        &eager.upper,
                        &eager.eval_args,
                    );
                    vm.vals.push(res);
                }
            }
        }
        vm.vals
            .pop()
            .unwrap_or_else(|| EvalValue::error(CellError::Calc))
    }

    #[inline(never)]
    fn drive_vm<'b>(&mut self, vm: &mut EvalVm<'b>) -> VmStep {
        while let Some(task) = vm.tasks.pop() {
            match task {
                VmTask::PopDepth => {
                    self.depth = self.depth.saturating_sub(1);
                }
                VmTask::CoerceOmittedToZero => {
                    if let Some(top) = vm.vals.last_mut() {
                        if top.is_omitted() {
                            *top = EvalValue::number(0.0);
                        }
                    }
                }
                VmTask::ApplyUnary(op) => {
                    let v = vm.vals.pop().expect("vm unary operand");
                    let res = self.apply_single_unary_op(op, v);
                    vm.vals.push(res);
                }
                VmTask::ApplyBinary(op) => {
                    let rhs = vm.vals.pop().expect("vm binary rhs");
                    let lhs = vm.vals.pop().expect("vm binary lhs");
                    let res = self.apply_single_binary_op(op, lhs, rhs);
                    vm.vals.push(res);
                }
                VmTask::FinishEagerNamed {
                    sheet,
                    upper,
                    arity,
                } => {
                    let eval_args = vm.vals.split_off(vm.vals.len() - arity);
                    if let Some(handler) = self.graph.custom_function(&upper) {
                        let ctx = CustomEvalContext {
                            workbook: self.wb,
                            caller: self.caller,
                            culture: self.culture,
                        };
                        let res = handler.call(&eval_args, &ctx);
                        vm.vals.push(res);
                        continue;
                    }
                    match upper.as_str() {
                        "MAP" => {
                            if let Some(step) = self.init_map_vm(&eval_args, vm) {
                                return step;
                            }
                        }
                        "REDUCE" => {
                            if let Some(step) = self.init_reduce_scan_vm(&eval_args, false, vm) {
                                return step;
                            }
                        }
                        "SCAN" => {
                            if let Some(step) = self.init_reduce_scan_vm(&eval_args, true, vm) {
                                return step;
                            }
                        }
                        "MAKEARRAY" => {
                            if let Some(step) = self.init_makearray_vm(&eval_args, vm) {
                                return step;
                            }
                        }
                        "BYROW" => {
                            if let Some(step) = self.init_by_axis_vm(&eval_args, true, vm) {
                                return step;
                            }
                        }
                        "BYCOL" => {
                            if let Some(step) = self.init_by_axis_vm(&eval_args, false, vm) {
                                return step;
                            }
                        }
                        "GROUPBY" | "PIVOTBY" | "INDIRECT" => {
                            return VmStep::RunEager(Box::new(DeferredEagerCall {
                                sheet,
                                upper,
                                eval_args,
                            }));
                        }
                        _ => {
                            let res =
                                functions::eval_eager_builtin(self, sheet, &upper, &eval_args);
                            vm.vals.push(res);
                        }
                    }
                }
                VmTask::ContinueMap(state) => {
                    let incoming = vm.vals.pop().expect("MAP closure result");
                    if let Some(step) = self.step_map_vm(state, Some(incoming), vm) {
                        return step;
                    }
                }
                VmTask::ContinueReduceScan(state) => {
                    let incoming = vm.vals.pop().expect("REDUCE/SCAN closure result");
                    if let Some(step) = self.step_reduce_scan_vm(state, Some(incoming), vm) {
                        return step;
                    }
                }
                VmTask::ContinueMakeArray(state) => {
                    let incoming = vm.vals.pop().expect("MAKEARRAY closure result");
                    if let Some(step) = self.step_makearray_vm(state, Some(incoming), vm) {
                        return step;
                    }
                }
                VmTask::ContinueByAxis(state) => {
                    let incoming = vm.vals.pop().expect("BYROW/BYCOL closure result");
                    if let Some(step) = self.step_by_axis_vm(state, Some(incoming), vm) {
                        return step;
                    }
                }
                VmTask::AfterCallee { sheet, args, env } => {
                    let callee_val = vm.vals.pop().expect("vm callee");
                    match callee_val {
                        EvalValue::Callable(LambdaCallable::EtaBuiltin(eta_upper)) => {
                            self.schedule_named_builtin_or_custom_upper(
                                sheet, eta_upper, args, env, vm,
                            );
                        }
                        other => {
                            vm.tasks.push(VmTask::InvokeBoundCallable {
                                bound: other,
                                arity: args.len(),
                            });
                            for arg in args.iter().rev() {
                                vm.tasks.push(VmTask::Eval {
                                    sheet,
                                    ast: arg,
                                    env: Arc::clone(&env),
                                });
                            }
                        }
                    }
                }
                VmTask::InvokeBoundCallable { bound, arity } => {
                    let eval_args = vm.vals.split_off(vm.vals.len() - arity);
                    match bound {
                        EvalValue::Callable(callable) => {
                            if let Some(step) =
                                self.prepare_callable_for_vm(&callable, &eval_args, vm)
                            {
                                return step;
                            }
                        }
                        EvalValue::Scalar(EvalScalar::Error(e)) => {
                            vm.vals.push(EvalValue::error(e));
                        }
                        _ => vm.vals.push(EvalValue::error(CellError::Calc)),
                    }
                }
                VmTask::AfterDefinedNameCallee {
                    sheet,
                    raw_name,
                    args,
                    env,
                } => {
                    let def_val = vm.vals.pop().expect("defined name callee value");
                    match def_val {
                        EvalValue::Callable(LambdaCallable::EtaBuiltin(eta_upper)) => {
                            self.schedule_named_builtin_or_custom_upper(
                                sheet, eta_upper, args, env, vm,
                            );
                        }
                        EvalValue::Callable(callable) => {
                            vm.tasks.push(VmTask::InvokeBoundCallable {
                                bound: EvalValue::Callable(callable),
                                arity: args.len(),
                            });
                            for arg in args.iter().rev() {
                                vm.tasks.push(VmTask::Eval {
                                    sheet,
                                    ast: arg,
                                    env: Arc::clone(&env),
                                });
                            }
                        }
                        EvalValue::Scalar(EvalScalar::Error(e)) => {
                            vm.vals.push(EvalValue::error(e));
                        }
                        _ => {
                            let upper = raw_name.to_ascii_uppercase();
                            if functions::is_known_builtin(&upper)
                                || self.graph.has_custom_function(&upper)
                            {
                                self.schedule_named_builtin_or_custom_upper(
                                    sheet, upper, args, env, vm,
                                );
                            } else {
                                vm.vals.push(EvalValue::error(CellError::Calc));
                            }
                        }
                    }
                }
                VmTask::IfDecide { sheet, args, env } => {
                    let cond_val = vm.vals.pop().expect("IF condition");
                    let is_multi = match &cond_val {
                        EvalValue::Array(arr) => !arr.is_single(),
                        EvalValue::Reference(rref) => {
                            rref.areas.len() == 1 && !rref.areas[0].rect.is_single_cell()
                        }
                        _ => false,
                    };
                    if !is_multi {
                        let sc = self.to_scalar(&cond_val);
                        match sc.to_bool() {
                            Err(e) => vm.vals.push(EvalValue::error(e)),
                            Ok(true) => {
                                vm.tasks.push(VmTask::CoerceOmittedToZero);
                                vm.tasks.push(VmTask::Eval {
                                    sheet,
                                    ast: &args[1],
                                    env,
                                });
                            }
                            Ok(false) => {
                                if args.len() == 3 {
                                    vm.tasks.push(VmTask::CoerceOmittedToZero);
                                    vm.tasks.push(VmTask::Eval {
                                        sheet,
                                        ast: &args[2],
                                        env,
                                    });
                                } else {
                                    vm.vals.push(EvalValue::boolean(false));
                                }
                            }
                        }
                    } else {
                        match self.to_array(&cond_val) {
                            Err(e) => vm.vals.push(EvalValue::error(e)),
                            Ok(cond_arr) => {
                                let has_else = args.len() == 3;
                                vm.tasks.push(VmTask::IfMultiCombine { cond_arr, has_else });
                                if has_else {
                                    vm.tasks.push(VmTask::CoerceOmittedToZero);
                                    vm.tasks.push(VmTask::Eval {
                                        sheet,
                                        ast: &args[2],
                                        env: Arc::clone(&env),
                                    });
                                }
                                vm.tasks.push(VmTask::CoerceOmittedToZero);
                                vm.tasks.push(VmTask::Eval {
                                    sheet,
                                    ast: &args[1],
                                    env,
                                });
                            }
                        }
                    }
                }
                VmTask::IfMultiCombine { cond_arr, has_else } => {
                    let f_val = if has_else {
                        vm.vals.pop().expect("IF false array")
                    } else {
                        EvalValue::boolean(false)
                    };
                    let t_val = vm.vals.pop().expect("IF true array");
                    let res = self.combine_multi_if(cond_arr, &t_val, &f_val);
                    vm.vals.push(res);
                }
                VmTask::IfErrorDecide {
                    sheet,
                    fallback,
                    env,
                    na_only,
                } => {
                    let primary = vm.vals.pop().expect("IFERROR primary");
                    let should_catch = |sc: &EvalScalar| -> bool {
                        match sc {
                            EvalScalar::Error(CellError::NA) => true,
                            EvalScalar::Error(_) => !na_only,
                            _ => false,
                        }
                    };
                    let is_multi = match &primary {
                        EvalValue::Array(arr) => !arr.is_single(),
                        EvalValue::Reference(rref) => {
                            rref.areas.len() == 1 && !rref.areas[0].rect.is_single_cell()
                        }
                        _ => false,
                    };
                    if !is_multi {
                        let sc = self.to_scalar(&primary);
                        if should_catch(&sc) {
                            vm.tasks.push(VmTask::CoerceOmittedToZero);
                            vm.tasks.push(VmTask::Eval {
                                sheet,
                                ast: fallback,
                                env,
                            });
                        } else {
                            vm.vals.push(primary);
                        }
                    } else {
                        match self.to_array(&primary) {
                            Err(e) => {
                                if !na_only || e == CellError::NA {
                                    vm.tasks.push(VmTask::Eval {
                                        sheet,
                                        ast: fallback,
                                        env,
                                    });
                                } else {
                                    vm.vals.push(EvalValue::error(e));
                                }
                            }
                            Ok(arr) => {
                                if !arr.values.iter().any(&should_catch) {
                                    vm.vals.push(EvalValue::Array(arr));
                                } else {
                                    vm.tasks.push(VmTask::IfErrorMultiCombine { arr, na_only });
                                    vm.tasks.push(VmTask::CoerceOmittedToZero);
                                    vm.tasks.push(VmTask::Eval {
                                        sheet,
                                        ast: fallback,
                                        env,
                                    });
                                }
                            }
                        }
                    }
                }
                VmTask::IfErrorMultiCombine { arr, na_only } => {
                    let fb_val = vm.vals.pop().expect("IFERROR fallback");
                    let res = self.combine_multi_iferror(arr, &fb_val, na_only);
                    vm.vals.push(res);
                }
                VmTask::IfsDecide {
                    sheet,
                    args,
                    env,
                    pair_offset,
                } => {
                    let cond_val = vm.vals.pop().expect("IFS condition");
                    let sc = self.to_scalar(&cond_val);
                    match sc.to_bool() {
                        Ok(true) => {
                            vm.tasks.push(VmTask::CoerceOmittedToZero);
                            vm.tasks.push(VmTask::Eval {
                                sheet,
                                ast: &args[pair_offset + 1],
                                env,
                            });
                        }
                        Ok(false) => {
                            let next_offset = pair_offset + 2;
                            if next_offset < args.len() {
                                vm.tasks.push(VmTask::IfsDecide {
                                    sheet,
                                    args,
                                    env: Arc::clone(&env),
                                    pair_offset: next_offset,
                                });
                                vm.tasks.push(VmTask::Eval {
                                    sheet,
                                    ast: &args[next_offset],
                                    env,
                                });
                            } else {
                                vm.vals.push(EvalValue::error(CellError::NA));
                            }
                        }
                        Err(e) => vm.vals.push(EvalValue::error(e)),
                    }
                }
                VmTask::SwitchAfterTarget { sheet, args, env } => {
                    let target_val = vm.vals.pop().expect("SWITCH target");
                    let target_sc = self.to_scalar(&target_val);
                    if let Some(e) = target_sc.as_error() {
                        vm.vals.push(EvalValue::error(e));
                        continue;
                    }
                    let has_default = (args.len() - 1) % 2 == 1;
                    let pairs_end = if has_default {
                        args.len() - 1
                    } else {
                        args.len()
                    };
                    let state = Box::new(SwitchCaseState {
                        sheet,
                        args,
                        env: Arc::clone(&env),
                        target_sc,
                        case_idx: 1,
                        pairs_end,
                        has_default,
                    });
                    vm.tasks.push(VmTask::SwitchAfterCase(state));
                    vm.tasks.push(VmTask::Eval {
                        sheet,
                        ast: &args[1],
                        env,
                    });
                }
                VmTask::SwitchAfterCase(mut state) => {
                    let case_val = vm.vals.pop().expect("SWITCH case");
                    let case_sc = self.to_scalar(&case_val);
                    match excel_scalar_eq(&state.target_sc, &case_sc) {
                        Ok(true) => {
                            vm.tasks.push(VmTask::CoerceOmittedToZero);
                            vm.tasks.push(VmTask::Eval {
                                sheet: state.sheet,
                                ast: &state.args[state.case_idx + 1],
                                env: state.env,
                            });
                        }
                        Ok(false) => {
                            let next_idx = state.case_idx + 2;
                            if next_idx < state.pairs_end {
                                let sheet = state.sheet;
                                let ast = &state.args[next_idx];
                                let env = Arc::clone(&state.env);
                                state.case_idx = next_idx;
                                vm.tasks.push(VmTask::SwitchAfterCase(state));
                                vm.tasks.push(VmTask::Eval { sheet, ast, env });
                            } else if state.has_default {
                                vm.tasks.push(VmTask::CoerceOmittedToZero);
                                vm.tasks.push(VmTask::Eval {
                                    sheet: state.sheet,
                                    ast: &state.args[state.args.len() - 1],
                                    env: state.env,
                                });
                            } else {
                                vm.vals.push(EvalValue::error(CellError::NA));
                            }
                        }
                        Err(e) => vm.vals.push(EvalValue::error(e)),
                    }
                }
                VmTask::ChooseAfterIndex { sheet, args, env } => {
                    let idx_val = vm.vals.pop().expect("CHOOSE index");
                    self.handle_choose_index(sheet, args, env, idx_val, vm);
                }
                VmTask::ChooseMultiAfterSlot(mut state) => {
                    let slot_ev = vm.vals.pop().expect("CHOOSE slot value");
                    match self.to_array(&slot_ev) {
                        Err(e) => vm.vals.push(EvalValue::error(e)),
                        Ok(arr) => {
                            state.max_r = state.max_r.max(arr.rows);
                            state.max_c = state.max_c.max(arr.cols);
                            state.cached[state.pending_slot] = Some(arr);
                            self.advance_choose_multi(state, vm);
                        }
                    }
                }
                VmTask::LetBind(mut state) => {
                    let bound_val = vm.vals.pop().expect("LET bound value");
                    let prev_ident = std::mem::take(&mut state.ident);
                    state.local_map.insert(prev_ident, bound_val);
                    let next_pair = state.pair_idx + 1;
                    if next_pair < state.total_pairs {
                        let ExprAst::NameRef(ref next_id) = state.args[next_pair * 2] else {
                            vm.vals.push(EvalValue::error(CellError::Value));
                            continue;
                        };
                        let sheet = state.sheet;
                        let val_ast = &state.args[next_pair * 2 + 1];
                        let cur_env = Arc::new(state.local_map.clone());
                        state.pair_idx = next_pair;
                        state.ident = next_id.to_lowercase();
                        vm.tasks.push(VmTask::LetBind(state));
                        vm.tasks.push(VmTask::Eval {
                            sheet,
                            ast: val_ast,
                            env: cur_env,
                        });
                    } else {
                        let sheet = state.sheet;
                        let body_ast = &state.args[state.args.len() - 1];
                        let final_env = Arc::new(state.local_map);
                        vm.tasks.push(VmTask::Eval {
                            sheet,
                            ast: body_ast,
                            env: final_env,
                        });
                    }
                }
                VmTask::Eval { sheet, ast, env } => match ast {
                    ExprAst::OmittedArg => vm.vals.push(EvalValue::Omitted),
                    ExprAst::Literal(cv) => vm
                        .vals
                        .push(EvalValue::Scalar(EvalScalar::from_cell_value(cv, &self.wb.strings))),
                    ExprAst::TextLiteral(s) => vm
                        .vals
                        .push(EvalValue::Scalar(EvalScalar::Text(Arc::from(s.as_ref())))),
                    ExprAst::ArrayLiteral(rows) => vm.vals.push(eval_array_literal(rows)),
                    ExprAst::CellRef {
                        sheet: bs,
                        row,
                        col,
                        spill_range,
                    } => {
                        let v = self.eval_cell_ref(sheet, bs, row, col, *spill_range);
                        vm.vals.push(v);
                    }
                    ExprAst::RangeRef {
                        sheet: bs,
                        r1,
                        c1,
                        r2,
                        c2,
                        row_witness,
                        col_witness,
                    } => {
                        let v = self.eval_range_ref(
                            sheet,
                            bs,
                            r1,
                            c1,
                            r2,
                            c2,
                            row_witness,
                            col_witness,
                        );
                        vm.vals.push(v);
                    }
                    ExprAst::NameRef(name) => {
                        let lower = name.to_lowercase();
                        if let Some(bound) = env.get(&lower) {
                            vm.vals.push(bound.clone());
                            continue;
                        }
                        if let Some(def) = self.wb.defined_name(name, Some(sheet)) {
                            let scope_sheet = def.scope.unwrap_or(sheet);
                            let formula_str = def.formula.clone();
                            if let Ok(parsed) =
                                crate::parser::parse_formula(self.wb, scope_sheet, &formula_str)
                            {
                                if self.depth >= MAX_EVAL_DEPTH {
                                    vm.vals.push(EvalValue::error(CellError::Calc));
                                    continue;
                                }
                                self.depth += 1;
                                vm.tasks.push(VmTask::PopDepth);
                                return VmStep::EvalDeferred(Box::new(DeferredAstCall {
                                    sheet: scope_sheet,
                                    ast: Arc::new(parsed),
                                    env: Arc::new(HashMap::new()),
                                }));
                            }
                            vm.vals.push(EvalValue::error(CellError::Name));
                            continue;
                        }
                        let upper = name.to_ascii_uppercase();
                        if functions::is_known_builtin(&upper)
                            || self.graph.has_custom_function(&upper)
                        {
                            vm.vals
                                .push(EvalValue::Callable(LambdaCallable::EtaBuiltin(upper)));
                        } else {
                            vm.vals.push(EvalValue::error(CellError::Name));
                        }
                    }
                    ExprAst::UnaryOp { op, expr } => {
                        vm.tasks.push(VmTask::ApplyUnary(*op));
                        vm.tasks.push(VmTask::Eval {
                            sheet,
                            ast: expr,
                            env,
                        });
                    }
                    ExprAst::BinaryOp { op, lhs, rhs } => {
                        vm.tasks.push(VmTask::ApplyBinary(*op));
                        vm.tasks.push(VmTask::Eval {
                            sheet,
                            ast: rhs,
                            env: Arc::clone(&env),
                        });
                        vm.tasks.push(VmTask::Eval {
                            sheet,
                            ast: lhs,
                            env,
                        });
                    }
                    ExprAst::FuncCall { func, args } => {
                        if self.depth >= MAX_EVAL_DEPTH {
                            vm.vals.push(EvalValue::error(CellError::Calc));
                            continue;
                        }
                        self.depth += 1;
                        vm.tasks.push(VmTask::PopDepth);

                        match func {
                            BuiltinOrLambda::Callee(callee_ast) => {
                                vm.tasks.push(VmTask::AfterCallee {
                                    sheet,
                                    args,
                                    env: Arc::clone(&env),
                                });
                                vm.tasks.push(VmTask::Eval {
                                    sheet,
                                    ast: callee_ast,
                                    env,
                                });
                            }
                            BuiltinOrLambda::Named(raw_name) => {
                                let lower = raw_name.to_lowercase();
                                if let Some(bound) = env.get(&lower) {
                                    if let EvalValue::Callable(LambdaCallable::EtaBuiltin(
                                        ref eta_upper,
                                    )) = bound
                                    {
                                        self.schedule_named_builtin_or_custom_upper(
                                            sheet,
                                            eta_upper.clone(),
                                            args,
                                            env,
                                            vm,
                                        );
                                        continue;
                                    }
                                    let bound_cloned = bound.clone();
                                    vm.tasks.push(VmTask::InvokeBoundCallable {
                                        bound: bound_cloned,
                                        arity: args.len(),
                                    });
                                    for arg in args.iter().rev() {
                                        vm.tasks.push(VmTask::Eval {
                                            sheet,
                                            ast: arg,
                                            env: Arc::clone(&env),
                                        });
                                    }
                                    continue;
                                }
                                if let Some(def) = self.wb.defined_name(raw_name, Some(sheet)) {
                                    let scope_sheet = def.scope.unwrap_or(sheet);
                                    let formula_str = def.formula.clone();
                                    if let Ok(parsed) = crate::parser::parse_formula(
                                        self.wb,
                                        scope_sheet,
                                        &formula_str,
                                    ) {
                                        vm.tasks.push(VmTask::AfterDefinedNameCallee {
                                            sheet,
                                            raw_name: raw_name.as_ref(),
                                            args,
                                            env,
                                        });
                                        return VmStep::EvalDeferred(Box::new(DeferredAstCall {
                                            sheet: scope_sheet,
                                            ast: Arc::new(parsed),
                                            env: Arc::new(HashMap::new()),
                                        }));
                                    }
                                }
                                self.schedule_named_builtin_or_custom(
                                    sheet,
                                    raw_name.as_ref(),
                                    args,
                                    env,
                                    vm,
                                );
                            }
                        }
                    }
                },
            }
        }
        VmStep::Done
    }

    #[inline(never)]
    fn schedule_named_builtin_or_custom<'b>(
        &mut self,
        sheet: SheetId,
        raw_name: &'b str,
        args: &'b [ExprAst],
        env: LexicalEnv,
        vm: &mut EvalVm<'b>,
    ) {
        self.schedule_named_builtin_or_custom_upper(
            sheet,
            raw_name.to_ascii_uppercase(),
            args,
            env,
            vm,
        );
    }

    #[inline(never)]
    fn schedule_named_builtin_or_custom_upper<'b>(
        &mut self,
        sheet: SheetId,
        upper: String,
        args: &'b [ExprAst],
        env: LexicalEnv,
        vm: &mut EvalVm<'b>,
    ) {
        if self.graph.has_custom_function(&upper) {
            vm.tasks.push(VmTask::FinishEagerNamed {
                sheet,
                upper,
                arity: args.len(),
            });
            for arg in args.iter().rev() {
                vm.tasks.push(VmTask::Eval {
                    sheet,
                    ast: arg,
                    env: Arc::clone(&env),
                });
            }
            return;
        }
        match upper.as_str() {
            "IF" => {
                if args.len() < 2 || args.len() > 3 {
                    vm.vals.push(EvalValue::error(CellError::Value));
                } else {
                    vm.tasks.push(VmTask::IfDecide {
                        sheet,
                        args,
                        env: Arc::clone(&env),
                    });
                    vm.tasks.push(VmTask::Eval {
                        sheet,
                        ast: &args[0],
                        env,
                    });
                }
                return;
            }
            "IFERROR" | "IFNA" => {
                if args.len() != 2 {
                    vm.vals.push(EvalValue::error(CellError::Value));
                } else {
                    vm.tasks.push(VmTask::IfErrorDecide {
                        sheet,
                        fallback: &args[1],
                        env: Arc::clone(&env),
                        na_only: upper == "IFNA",
                    });
                    vm.tasks.push(VmTask::Eval {
                        sheet,
                        ast: &args[0],
                        env,
                    });
                }
                return;
            }
            "IFS" => {
                if args.len() < 2 || args.len() % 2 != 0 {
                    vm.vals.push(EvalValue::error(CellError::Value));
                } else {
                    vm.tasks.push(VmTask::IfsDecide {
                        sheet,
                        args,
                        env: Arc::clone(&env),
                        pair_offset: 0,
                    });
                    vm.tasks.push(VmTask::Eval {
                        sheet,
                        ast: &args[0],
                        env,
                    });
                }
                return;
            }
            "SWITCH" => {
                if args.len() < 3 {
                    vm.vals.push(EvalValue::error(CellError::Value));
                } else {
                    vm.tasks.push(VmTask::SwitchAfterTarget {
                        sheet,
                        args,
                        env: Arc::clone(&env),
                    });
                    vm.tasks.push(VmTask::Eval {
                        sheet,
                        ast: &args[0],
                        env,
                    });
                }
                return;
            }
            "CHOOSE" => {
                if args.len() < 2 {
                    vm.vals.push(EvalValue::error(CellError::Value));
                } else {
                    vm.tasks.push(VmTask::ChooseAfterIndex {
                        sheet,
                        args,
                        env: Arc::clone(&env),
                    });
                    vm.tasks.push(VmTask::Eval {
                        sheet,
                        ast: &args[0],
                        env,
                    });
                }
                return;
            }
            "LET" => {
                if args.len() < 3 || args.len() % 2 == 0 {
                    vm.vals.push(EvalValue::error(CellError::Value));
                } else if let ExprAst::NameRef(ref ident) = args[0] {
                    let local_map = (*env).clone();
                    vm.tasks.push(VmTask::LetBind(Box::new(LetBindState {
                        sheet,
                        args,
                        pair_idx: 0,
                        total_pairs: (args.len() - 1) / 2,
                        local_map,
                        ident: ident.to_lowercase(),
                    })));
                    vm.tasks.push(VmTask::Eval {
                        sheet,
                        ast: &args[1],
                        env,
                    });
                } else {
                    vm.vals.push(EvalValue::error(CellError::Value));
                }
                return;
            }
            "LAMBDA" => {
                let closure = functions::lambda_agg::eval_lambda_closure(sheet, args, &env);
                vm.vals.push(closure);
                return;
            }
            _ => {}
        }

        vm.tasks.push(VmTask::FinishEagerNamed {
            sheet,
            upper,
            arity: args.len(),
        });
        for arg in args.iter().rev() {
            vm.tasks.push(VmTask::Eval {
                sheet,
                ast: arg,
                env: Arc::clone(&env),
            });
        }
    }

    #[inline(never)]
    fn handle_choose_index<'b>(
        &mut self,
        sheet: SheetId,
        args: &'b [ExprAst],
        env: LexicalEnv,
        idx_val: EvalValue,
        vm: &mut EvalVm<'b>,
    ) {
        let date1904 = self.date1904();
        let is_multi_idx = match &idx_val {
            EvalValue::Array(arr) => !arr.is_single(),
            EvalValue::Reference(rref) => {
                rref.areas.len() == 1 && !rref.areas[0].rect.is_single_cell()
            }
            _ => false,
        };
        if !is_multi_idx {
            let sc = self.to_scalar(&idx_val);
            let idx = match sc.to_i64_trunc(date1904) {
                Ok(i) => i,
                Err(e) => {
                    vm.vals.push(EvalValue::error(e));
                    return;
                }
            };
            if idx < 1 || (idx as usize) >= args.len() {
                vm.vals.push(EvalValue::error(CellError::Value));
                return;
            }
            vm.tasks.push(VmTask::CoerceOmittedToZero);
            vm.tasks.push(VmTask::Eval {
                sheet,
                ast: &args[idx as usize],
                env,
            });
        } else {
            let idx_arr = match self.to_array(&idx_val) {
                Ok(a) => a,
                Err(e) => {
                    vm.vals.push(EvalValue::error(e));
                    return;
                }
            };
            let max_r = idx_arr.rows;
            let max_c = idx_arr.cols;
            let state = Box::new(ChooseMultiState {
                sheet,
                args,
                env,
                idx_arr,
                cached: vec![None; args.len()],
                scan_pos: 0,
                pending_slot: 0,
                max_r,
                max_c,
            });
            self.advance_choose_multi(state, vm);
        }
    }

    #[inline(never)]
    fn advance_choose_multi<'b>(&mut self, mut state: Box<ChooseMultiState<'b>>, vm: &mut EvalVm<'b>) {
        let date1904 = self.date1904();
        while state.scan_pos < state.idx_arr.values.len() {
            let sc = &state.idx_arr.values[state.scan_pos];
            let idx = match sc.to_i64_trunc(date1904) {
                Ok(i) => i,
                Err(e) => {
                    vm.vals.push(EvalValue::error(e));
                    return;
                }
            };
            if idx < 1 || (idx as usize) >= state.args.len() {
                vm.vals.push(EvalValue::error(CellError::Value));
                return;
            }
            let slot = idx as usize;
            state.scan_pos += 1;
            if state.cached[slot].is_none() {
                let sheet = state.sheet;
                let slot_ast = &state.args[slot];
                let env = Arc::clone(&state.env);
                state.pending_slot = slot;
                vm.tasks.push(VmTask::ChooseMultiAfterSlot(state));
                vm.tasks.push(VmTask::Eval {
                    sheet,
                    ast: slot_ast,
                    env,
                });
                return;
            }
        }

        let mut out = Vec::with_capacity(state.max_r * state.max_c);
        for r in 0..state.max_r {
            for c in 0..state.max_c {
                let idx_sc = state.idx_arr.get_broadcast(r, c);
                match idx_sc.to_i64_trunc(date1904) {
                    Ok(i) if i >= 1 && (i as usize) < state.args.len() => {
                        let opt_arr = state.cached[i as usize].as_ref().unwrap();
                        out.push(opt_arr.get_broadcast(r, c));
                    }
                    Ok(_) => out.push(EvalScalar::Error(CellError::Value)),
                    Err(e) => out.push(EvalScalar::Error(e)),
                }
            }
        }
        vm.vals
            .push(EvalValue::Array(Array2D::new(state.max_r, state.max_c, out)));
    }

    #[inline(never)]
    fn init_map_vm<'b>(
        &mut self,
        eval_args: &[EvalValue],
        vm: &mut EvalVm<'b>,
    ) -> Option<VmStep> {
        if eval_args.len() < 2 {
            vm.vals.push(EvalValue::error(CellError::Value));
            return None;
        }
        let callable = match functions::lambda_agg::extract_callable(&eval_args[eval_args.len() - 1]) {
            Ok(c) => c.clone(),
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        let mut input_arrays = Vec::with_capacity(eval_args.len() - 1);
        let mut rows = 1usize;
        let mut cols = 1usize;
        for (idx, arg) in eval_args[..eval_args.len() - 1].iter().enumerate() {
            let arr = match self.to_array(arg) {
                Ok(a) => a,
                Err(e) => {
                    vm.vals.push(EvalValue::error(e));
                    return None;
                }
            };
            if idx == 0 {
                rows = arr.rows;
                cols = arr.cols;
            } else if arr.rows != rows || arr.cols != cols {
                vm.vals.push(EvalValue::error(CellError::Value));
                return None;
            }
            input_arrays.push(arr);
        }
        let total = rows * cols;
        let call_args = vec![EvalValue::Omitted; input_arrays.len()];
        let state = Box::new(MapVmState {
            callable,
            input_arrays,
            rows,
            cols,
            next_idx: 0,
            total,
            out: Vec::with_capacity(total),
            call_args,
        });
        self.step_map_vm(state, None, vm)
    }

    #[inline(never)]
    fn step_map_vm<'b>(
        &mut self,
        mut state: Box<MapVmState>,
        incoming: Option<EvalValue>,
        vm: &mut EvalVm<'b>,
    ) -> Option<VmStep> {
        if let Some(res) = incoming {
            if matches!(&res, EvalValue::Array(a) if !a.is_single()) {
                state.out.push(EvalScalar::Error(CellError::Calc));
            } else {
                state.out.push(self.to_scalar(&res));
            }
        }
        while state.next_idx < state.total {
            let idx = state.next_idx;
            state.next_idx += 1;
            let r = idx / state.cols;
            let c = idx % state.cols;
            for (k, arr) in state.input_arrays.iter().enumerate() {
                state.call_args[k] = EvalValue::Scalar(arr.get(r, c).clone());
            }
            let task_mark = vm.tasks.len();
            if let Some(step) = self.prepare_callable_for_vm(&state.callable, &state.call_args, vm)
            {
                vm.tasks.insert(task_mark, VmTask::ContinueMap(state));
                return Some(step);
            }
            let res = vm.vals.pop().expect("immediate MAP callable result");
            if matches!(&res, EvalValue::Array(a) if !a.is_single()) {
                state.out.push(EvalScalar::Error(CellError::Calc));
            } else {
                state.out.push(self.to_scalar(&res));
            }
        }
        if state.rows == 1 && state.cols == 1 {
            vm.vals.push(EvalValue::Scalar(state.out.pop().unwrap()));
        } else {
            vm.vals
                .push(EvalValue::Array(Array2D::new(state.rows, state.cols, state.out)));
        }
        None
    }

    #[inline(never)]
    fn init_reduce_scan_vm<'b>(
        &mut self,
        eval_args: &[EvalValue],
        is_scan: bool,
        vm: &mut EvalVm<'b>,
    ) -> Option<VmStep> {
        if eval_args.len() != 3 {
            vm.vals.push(EvalValue::error(CellError::Value));
            return None;
        }
        let arr = match self.to_array(&eval_args[1]) {
            Ok(a) => a,
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        if arr.values.is_empty() {
            vm.vals.push(EvalValue::error(CellError::Calc));
            return None;
        }
        let callable = match functions::lambda_agg::extract_callable(&eval_args[2]) {
            Ok(c) => c.clone(),
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        let has_init = !eval_args[0].is_omitted();
        let mut out = if is_scan {
            Vec::with_capacity(arr.values.len())
        } else {
            Vec::new()
        };
        let (acc, next_idx) = if has_init {
            (eval_args[0].clone(), 0usize)
        } else {
            let first = EvalValue::Scalar(arr.values[0].clone());
            if is_scan {
                out.push(self.to_scalar(&first));
            }
            (first, 1usize)
        };
        let state = Box::new(ReduceScanVmState {
            callable,
            arr,
            acc,
            next_idx,
            is_scan,
            out,
        });
        self.step_reduce_scan_vm(state, None, vm)
    }

    #[inline(never)]
    fn step_reduce_scan_vm<'b>(
        &mut self,
        mut state: Box<ReduceScanVmState>,
        incoming: Option<EvalValue>,
        vm: &mut EvalVm<'b>,
    ) -> Option<VmStep> {
        if let Some(res) = incoming {
            state.acc = res;
            if state.is_scan {
                if matches!(&state.acc, EvalValue::Array(a) if !a.is_single()) {
                    state.out.push(EvalScalar::Error(CellError::Calc));
                } else {
                    state.out.push(self.to_scalar(&state.acc));
                }
            }
        }
        while state.next_idx < state.arr.values.len() {
            let item = state.arr.values[state.next_idx].clone();
            state.next_idx += 1;
            let call_pair = [state.acc.clone(), EvalValue::Scalar(item)];
            let task_mark = vm.tasks.len();
            if let Some(step) = self.prepare_callable_for_vm(&state.callable, &call_pair, vm) {
                vm.tasks
                    .insert(task_mark, VmTask::ContinueReduceScan(state));
                return Some(step);
            }
            let res = vm.vals.pop().expect("immediate REDUCE/SCAN callable result");
            state.acc = res;
            if state.is_scan {
                if matches!(&state.acc, EvalValue::Array(a) if !a.is_single()) {
                    state.out.push(EvalScalar::Error(CellError::Calc));
                } else {
                    state.out.push(self.to_scalar(&state.acc));
                }
            }
        }
        if state.is_scan {
            vm.vals.push(EvalValue::Array(Array2D::new(
                state.arr.rows,
                state.arr.cols,
                state.out,
            )));
        } else {
            vm.vals.push(state.acc);
        }
        None
    }

    #[inline(never)]
    fn init_makearray_vm<'b>(
        &mut self,
        eval_args: &[EvalValue],
        vm: &mut EvalVm<'b>,
    ) -> Option<VmStep> {
        if eval_args.len() != 3 {
            vm.vals.push(EvalValue::error(CellError::Value));
            return None;
        }
        let date1904 = self.date1904();
        let rows = match self.to_scalar(&eval_args[0]).to_i64_trunc(date1904) {
            Ok(r) if r >= 1 => r as usize,
            Ok(_) => {
                vm.vals.push(EvalValue::error(CellError::Value));
                return None;
            }
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        let cols = match self.to_scalar(&eval_args[1]).to_i64_trunc(date1904) {
            Ok(c) if c >= 1 => c as usize,
            Ok(_) => {
                vm.vals.push(EvalValue::error(CellError::Value));
                return None;
            }
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        if rows.saturating_mul(cols) > 4_194_304 {
            vm.vals.push(EvalValue::error(CellError::Num));
            return None;
        }
        let callable = match functions::lambda_agg::extract_callable(&eval_args[2]) {
            Ok(c) => c.clone(),
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        let total = rows * cols;
        let state = Box::new(MakeArrayVmState {
            callable,
            rows,
            cols,
            next_idx: 0,
            total,
            out: Vec::with_capacity(total),
        });
        self.step_makearray_vm(state, None, vm)
    }

    #[inline(never)]
    fn step_makearray_vm<'b>(
        &mut self,
        mut state: Box<MakeArrayVmState>,
        incoming: Option<EvalValue>,
        vm: &mut EvalVm<'b>,
    ) -> Option<VmStep> {
        if let Some(res) = incoming {
            if matches!(&res, EvalValue::Array(a) if !a.is_single()) {
                state.out.push(EvalScalar::Error(CellError::Calc));
            } else {
                state.out.push(self.to_scalar(&res));
            }
        }
        while state.next_idx < state.total {
            let idx = state.next_idx;
            state.next_idx += 1;
            let r = (idx / state.cols) + 1;
            let c = (idx % state.cols) + 1;
            let pair = [EvalValue::number(r as f64), EvalValue::number(c as f64)];
            let task_mark = vm.tasks.len();
            if let Some(step) = self.prepare_callable_for_vm(&state.callable, &pair, vm) {
                vm.tasks
                    .insert(task_mark, VmTask::ContinueMakeArray(state));
                return Some(step);
            }
            let res = vm.vals.pop().expect("immediate MAKEARRAY callable result");
            if matches!(&res, EvalValue::Array(a) if !a.is_single()) {
                state.out.push(EvalScalar::Error(CellError::Calc));
            } else {
                state.out.push(self.to_scalar(&res));
            }
        }
        vm.vals
            .push(EvalValue::Array(Array2D::new(state.rows, state.cols, state.out)));
        None
    }

    #[inline(never)]
    fn init_by_axis_vm<'b>(
        &mut self,
        eval_args: &[EvalValue],
        by_row: bool,
        vm: &mut EvalVm<'b>,
    ) -> Option<VmStep> {
        if eval_args.is_empty() || eval_args.len() > 2 {
            vm.vals.push(EvalValue::error(CellError::Value));
            return None;
        }
        let arr = match self.to_array(&eval_args[0]) {
            Ok(a) => a,
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        if eval_args.len() == 1 || eval_args[1].is_omitted() {
            vm.vals.push(EvalValue::Array(arr));
            return None;
        }
        let callable = match functions::lambda_agg::extract_callable(&eval_args[1]) {
            Ok(c) => c.clone(),
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        let total = if by_row { arr.rows } else { arr.cols };
        let state = Box::new(ByAxisVmState {
            callable,
            arr,
            by_row,
            next_idx: 0,
            total,
            out: Vec::with_capacity(total),
        });
        self.step_by_axis_vm(state, None, vm)
    }

    #[inline(never)]
    fn step_by_axis_vm<'b>(
        &mut self,
        mut state: Box<ByAxisVmState>,
        incoming: Option<EvalValue>,
        vm: &mut EvalVm<'b>,
    ) -> Option<VmStep> {
        if let Some(res) = incoming {
            if matches!(&res, EvalValue::Array(a) if !a.is_single()) {
                vm.vals.push(EvalValue::error(CellError::Calc));
                return None;
            }
            state.out.push(self.to_scalar(&res));
        }
        while state.next_idx < state.total {
            let idx = state.next_idx;
            state.next_idx += 1;
            let slice_val = if state.by_row {
                let slice: Vec<EvalScalar> = (0..state.arr.cols)
                    .map(|c| state.arr.get(idx, c).clone())
                    .collect();
                EvalValue::Array(Array2D::new(1, state.arr.cols, slice))
            } else {
                let slice: Vec<EvalScalar> = (0..state.arr.rows)
                    .map(|r| state.arr.get(r, idx).clone())
                    .collect();
                EvalValue::Array(Array2D::new(state.arr.rows, 1, slice))
            };
            let single_arg = [slice_val];
            let task_mark = vm.tasks.len();
            if let Some(step) = self.prepare_callable_for_vm(&state.callable, &single_arg, vm) {
                vm.tasks.insert(task_mark, VmTask::ContinueByAxis(state));
                return Some(step);
            }
            let res = vm.vals.pop().expect("immediate BYROW/BYCOL callable result");
            if matches!(&res, EvalValue::Array(a) if !a.is_single()) {
                vm.vals.push(EvalValue::error(CellError::Calc));
                return None;
            }
            state.out.push(self.to_scalar(&res));
        }
        if state.by_row {
            vm.vals
                .push(EvalValue::Array(Array2D::new(state.arr.rows, 1, state.out)));
        } else {
            vm.vals
                .push(EvalValue::Array(Array2D::new(1, state.arr.cols, state.out)));
        }
        None
    }

    fn prepare_callable_for_vm<'b>(
        &mut self,
        callable: &LambdaCallable,
        eval_args: &[EvalValue],
        vm: &mut EvalVm<'b>,
    ) -> Option<VmStep> {
        if self.depth >= MAX_EVAL_DEPTH {
            vm.vals.push(EvalValue::error(CellError::Calc));
            return None;
        }
        match callable {
            LambdaCallable::EtaBuiltin(name) => {
                if let Some(handler) = self.graph.custom_function(name) {
                    let ctx = CustomEvalContext {
                        workbook: self.wb,
                        caller: self.caller,
                        culture: self.culture,
                    };
                    let res = handler.call(eval_args, &ctx);
                    vm.vals.push(res);
                    return None;
                }
                match name.as_str() {
                    "MAP" => self.init_map_vm(eval_args, vm),
                    "REDUCE" => self.init_reduce_scan_vm(eval_args, false, vm),
                    "SCAN" => self.init_reduce_scan_vm(eval_args, true, vm),
                    "MAKEARRAY" => self.init_makearray_vm(eval_args, vm),
                    "BYROW" => self.init_by_axis_vm(eval_args, true, vm),
                    "BYCOL" => self.init_by_axis_vm(eval_args, false, vm),
                    "GROUPBY" | "PIVOTBY" | "INDIRECT" => {
                        Some(VmStep::RunEager(Box::new(DeferredEagerCall {
                            sheet: self.caller.sheet,
                            upper: name.clone(),
                            eval_args: eval_args.to_vec(),
                        })))
                    }
                    _ => {
                        let res =
                            functions::eval_eager_builtin(self, self.caller.sheet, name, eval_args);
                        vm.vals.push(res);
                        None
                    }
                }
            }
            LambdaCallable::Closure {
                params,
                body,
                env,
                owner_sheet,
            } => {
                if eval_args.len() > params.len() {
                    vm.vals.push(EvalValue::error(CellError::Value));
                    return None;
                }
                let mut child_map = (**env).clone();
                for (idx, param_name) in params.iter().enumerate() {
                    let val = eval_args.get(idx).cloned().unwrap_or(EvalValue::Omitted);
                    child_map.insert(param_name.to_lowercase(), val);
                }
                Some(VmStep::EvalDeferred(Box::new(DeferredAstCall {
                    sheet: *owner_sheet,
                    ast: Arc::clone(body),
                    env: Arc::new(child_map),
                })))
            }
        }
    }

    #[inline(never)]
    fn combine_multi_iferror(
        &mut self,
        arr: Array2D,
        fb_val: &EvalValue,
        na_only: bool,
    ) -> EvalValue {
        let fb_arr = match self.to_array(fb_val) {
            Ok(a) => a,
            Err(e) => Array2D::single(EvalScalar::Error(e)),
        };
        let rows = arr.rows.max(fb_arr.rows);
        let cols = arr.cols.max(fb_arr.cols);
        let mut out = Vec::with_capacity(rows * cols);
        for r in 0..rows {
            for c in 0..cols {
                let p = arr.get_broadcast(r, c);
                let catch = match p {
                    EvalScalar::Error(CellError::NA) => true,
                    EvalScalar::Error(_) => !na_only,
                    _ => false,
                };
                if catch {
                    out.push(fb_arr.get_broadcast(r, c));
                } else {
                    out.push(p);
                }
            }
        }
        EvalValue::Array(Array2D::new(rows, cols, out))
    }

    #[inline(never)]
    fn combine_multi_if(
        &mut self,
        cond_arr: Array2D,
        t_val: &EvalValue,
        f_val: &EvalValue,
    ) -> EvalValue {
        let t_arr = match self.to_array(t_val) {
            Ok(a) => a,
            Err(e) => Array2D::single(EvalScalar::Error(e)),
        };
        let f_arr = match self.to_array(f_val) {
            Ok(a) => a,
            Err(e) => Array2D::single(EvalScalar::Error(e)),
        };
        let rows = cond_arr.rows.max(t_arr.rows).max(f_arr.rows);
        let cols = cond_arr.cols.max(t_arr.cols).max(f_arr.cols);
        let mut out = Vec::with_capacity(rows * cols);
        for r in 0..rows {
            for c in 0..cols {
                let c_sc = cond_arr.get_broadcast(r, c);
                match c_sc.to_bool() {
                    Ok(true) => out.push(t_arr.get_broadcast(r, c)),
                    Ok(false) => out.push(f_arr.get_broadcast(r, c)),
                    Err(e) => out.push(EvalScalar::Error(e)),
                }
            }
        }
        EvalValue::Array(Array2D::new(rows, cols, out))
    }

    #[inline(never)]
    fn eval_cell_ref(
        &mut self,
        owner_sheet: SheetId,
        sheet: &BoundSheet,
        row: &BoundAxis<RowId>,
        col: &BoundAxis<ColId>,
        spill_range: bool,
    ) -> EvalValue {
        if row.is_deleted() || col.is_deleted() {
            return EvalValue::error(CellError::Ref);
        }
        let Some(target) = self.resolve_bound_sheet(owner_sheet, sheet) else {
            return EvalValue::error(CellError::Ref);
        };
        let Some((st, _)) = self.resolve_target_sheet(&target) else {
            return EvalValue::error(CellError::Ref);
        };
        let Some((vr, _)) = row.resolve_index(Some(&st.rows), EXCEL_MAX_ROWS) else {
            return EvalValue::error(CellError::Ref);
        };
        let Some((vc, _)) = col.resolve_index(Some(&st.cols), EXCEL_MAX_COLS) else {
            return EvalValue::error(CellError::Ref);
        };

        if spill_range {
            if let SheetTarget::Local(sid) = target {
                if let Some((rid, cid)) = st.cell_ids_at(vr, vc) {
                    let anchor = CellCoord::new(sid, rid, cid);
                    self.spill_deps.push(anchor);
                    if self.is_active_cell(anchor) {
                        self.record_cycle_hit(anchor);
                        return EvalValue::error(CellError::Calc);
                    }
                    if let Some(ov_rect) = self.overlay_spills.and_then(|m| m.get(&anchor)) {
                        if let Some(rect) = *ov_rect {
                            return EvalValue::Reference(ResolvedRef::single(
                                SheetTarget::Local(sid),
                                rect,
                                false,
                                false,
                            ));
                        }
                        let anchor_val = self.read_cell_at(&SheetTarget::Local(sid), vr, vc);
                        if anchor_val == EvalScalar::Error(CellError::Spill) {
                            return EvalValue::error(CellError::Spill);
                        }
                        return EvalValue::error(CellError::Ref);
                    }
                    if let Some(rect) = self.graph.active_spill_rect_for_eval(self.wb, anchor) {
                        return EvalValue::Reference(ResolvedRef::single(
                            SheetTarget::Local(sid),
                            rect,
                            false,
                            false,
                        ));
                    }
                    let anchor_val = self.read_cell_at(&SheetTarget::Local(sid), vr, vc);
                    if anchor_val == EvalScalar::Error(CellError::Spill) {
                        return EvalValue::error(CellError::Spill);
                    }
                }
            }
            return EvalValue::error(CellError::Ref);
        }

        let rect = VisualRect {
            top_row: vr,
            left_col: vc,
            bottom_row: vr,
            right_col: vc,
        };
        EvalValue::Reference(ResolvedRef::single(target, rect, false, false))
    }

    #[inline(never)]
    #[allow(clippy::too_many_arguments)]
    fn eval_range_ref(
        &self,
        owner_sheet: SheetId,
        sheet: &BoundSheet,
        r1: &BoundAxis<RowId>,
        c1: &BoundAxis<ColId>,
        r2: &BoundAxis<RowId>,
        c2: &BoundAxis<ColId>,
        row_witness: &AxisSpanWitness<RowId>,
        col_witness: &AxisSpanWitness<ColId>,
    ) -> EvalValue {
        if r1.is_deleted() || c1.is_deleted() || r2.is_deleted() || c2.is_deleted() {
            return EvalValue::error(CellError::Ref);
        }
        let Some(target) = self.resolve_bound_sheet(owner_sheet, sheet) else {
            return EvalValue::error(CellError::Ref);
        };
        let Some((st, _)) = self.resolve_target_sheet(&target) else {
            return EvalValue::error(CellError::Ref);
        };

        if r1.is_whole_axis() && r2.is_whole_axis() {
            let Some(((vc1, _), (vc2, _))) =
                resolve_range_axis_pair(c1, c2, col_witness, Some(&st.cols), EXCEL_MAX_COLS)
            else {
                return EvalValue::error(CellError::Ref);
            };
            let rect = VisualRect::normalized(0, vc1, EXCEL_MAX_ROWS - 1, vc2);
            return EvalValue::Reference(ResolvedRef::single(target, rect, true, false));
        }

        if c1.is_whole_axis() && c2.is_whole_axis() {
            let Some(((vr1, _), (vr2, _))) =
                resolve_range_axis_pair(r1, r2, row_witness, Some(&st.rows), EXCEL_MAX_ROWS)
            else {
                return EvalValue::error(CellError::Ref);
            };
            let rect = VisualRect::normalized(vr1, 0, vr2, EXCEL_MAX_COLS - 1);
            return EvalValue::Reference(ResolvedRef::single(target, rect, false, true));
        }

        let (Some(((vr1, _), (vr2, _))), Some(((vc1, _), (vc2, _)))) = (
            resolve_range_axis_pair(r1, r2, row_witness, Some(&st.rows), EXCEL_MAX_ROWS),
            resolve_range_axis_pair(c1, c2, col_witness, Some(&st.cols), EXCEL_MAX_COLS),
        ) else {
            return EvalValue::error(CellError::Ref);
        };
        let rect = VisualRect::normalized(vr1, vc1, vr2, vc2);
        EvalValue::Reference(ResolvedRef::single(target, rect, false, false))
    }

    fn apply_single_unary_op(&mut self, op: UnaryOp, val: EvalValue) -> EvalValue {
        match op {
            UnaryOp::ImplicitIntersection => match val {
                EvalValue::Omitted => EvalValue::Scalar(EvalScalar::Empty),
                EvalValue::Scalar(s) => EvalValue::Scalar(s),
                EvalValue::Callable(_) => EvalValue::error(CellError::Calc),
                EvalValue::Array(arr) => EvalValue::Scalar(arr.get(0, 0).clone()),
                EvalValue::Reference(rref) => {
                    if rref.areas.len() != 1 {
                        EvalValue::error(CellError::Value)
                    } else {
                        EvalValue::Scalar(self.implicit_intersect_area(&rref.areas[0]))
                    }
                }
            },
            UnaryOp::Plus => self.map_unary_value(val, |sc, _date1904| sc),
            UnaryOp::Minus => {
                self.map_unary_value(val, |sc, date1904| match sc.to_number(date1904) {
                    Ok(n) => EvalScalar::from_f64(-n),
                    Err(e) => EvalScalar::Error(e),
                })
            }
            UnaryOp::Percent => {
                self.map_unary_value(val, |sc, date1904| match sc.to_number(date1904) {
                    Ok(n) => EvalScalar::from_f64(round_15_significant(n / 100.0)),
                    Err(e) => EvalScalar::Error(e),
                })
            }
        }
    }

    fn map_unary_value<F>(&mut self, val: EvalValue, mut f: F) -> EvalValue
    where
        F: FnMut(EvalScalar, bool) -> EvalScalar,
    {
        let date1904 = self.date1904();
        match val {
            EvalValue::Omitted => EvalValue::Scalar(f(EvalScalar::Empty, date1904)),
            EvalValue::Scalar(s) => EvalValue::Scalar(f(s, date1904)),
            EvalValue::Callable(_) => EvalValue::error(CellError::Calc),
            EvalValue::Reference(rref) => {
                if rref.areas.len() == 1 && rref.areas[0].rect.is_single_cell() {
                    let s = self.read_cell_at(
                        &rref.areas[0].target,
                        rref.areas[0].rect.top_row,
                        rref.areas[0].rect.left_col,
                    );
                    EvalValue::Scalar(f(s, date1904))
                } else {
                    match self.to_array(&EvalValue::Reference(rref)) {
                        Ok(mut arr) => {
                            for item in &mut arr.values {
                                let prev = std::mem::take(item);
                                *item = f(prev, date1904);
                            }
                            EvalValue::Array(arr)
                        }
                        Err(e) => EvalValue::error(e),
                    }
                }
            }
            EvalValue::Array(mut arr) => {
                for item in &mut arr.values {
                    let prev = std::mem::take(item);
                    *item = f(prev, date1904);
                }
                EvalValue::Array(arr)
            }
        }
    }

    fn apply_single_binary_op(&mut self, op: BinaryOp, lhs: EvalValue, rhs: EvalValue) -> EvalValue {
        match op {
            BinaryOp::Range => return self.eval_ref_range_hull(lhs, rhs),
            BinaryOp::Intersect => return self.eval_ref_intersection(lhs, rhs),
            BinaryOp::Union => return self.eval_ref_union(lhs, rhs),
            _ => {}
        }

        let lhs_single = self.try_as_fast_scalar(&lhs);
        let rhs_single = self.try_as_fast_scalar(&rhs);
        if let (Some(a), Some(b)) = (lhs_single, rhs_single) {
            return EvalValue::Scalar(eval_scalar_binary_op(
                op,
                &a,
                &b,
                self.date1904(),
                self.culture,
            ));
        }

        let arr_a = match self.to_array(&lhs) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        };
        let arr_b = match self.to_array(&rhs) {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        };
        let out_rows = arr_a.rows.max(arr_b.rows);
        let out_cols = arr_a.cols.max(arr_b.cols);
        let date1904 = self.date1904();
        let culture = *self.culture;
        let mut values = Vec::with_capacity(out_rows * out_cols);
        for r in 0..out_rows {
            for c in 0..out_cols {
                let va = arr_a.get_broadcast(r, c);
                let vb = arr_b.get_broadcast(r, c);
                values.push(eval_scalar_binary_op(op, &va, &vb, date1904, &culture));
            }
        }
        if out_rows == 1 && out_cols == 1 {
            EvalValue::Scalar(values.pop().unwrap())
        } else {
            EvalValue::Array(Array2D::new(out_rows, out_cols, values))
        }
    }

    pub fn try_as_fast_scalar(&mut self, val: &EvalValue) -> Option<EvalScalar> {
        match val {
            EvalValue::Omitted => Some(EvalScalar::Empty),
            EvalValue::Scalar(s) => Some(s.clone()),
            EvalValue::Reference(rref)
                if rref.areas.len() == 1 && rref.areas[0].rect.is_single_cell() =>
            {
                Some(self.read_cell_at(
                    &rref.areas[0].target,
                    rref.areas[0].rect.top_row,
                    rref.areas[0].rect.left_col,
                ))
            }
            _ => None,
        }
    }

    fn eval_ref_range_hull(&self, lhs: EvalValue, rhs: EvalValue) -> EvalValue {
        if let EvalValue::Scalar(EvalScalar::Error(e)) = lhs {
            return EvalValue::error(e);
        }
        if let EvalValue::Scalar(EvalScalar::Error(e)) = rhs {
            return EvalValue::error(e);
        }
        let (EvalValue::Reference(r1), EvalValue::Reference(r2)) = (lhs, rhs) else {
            return EvalValue::error(CellError::Value);
        };
        let (Some(a1), Some(a2)) = (r1.first_area(), r2.first_area()) else {
            return EvalValue::error(CellError::Ref);
        };
        if a1.target != a2.target {
            return EvalValue::error(CellError::Value);
        }
        let rect = VisualRect {
            top_row: a1.rect.top_row.min(a2.rect.top_row),
            left_col: a1.rect.left_col.min(a2.rect.left_col),
            bottom_row: a1.rect.bottom_row.max(a2.rect.bottom_row),
            right_col: a1.rect.right_col.max(a2.rect.right_col),
        };
        EvalValue::Reference(ResolvedRef::single(
            a1.target.clone(),
            rect,
            a1.whole_row_span || a2.whole_row_span,
            a1.whole_col_span || a2.whole_col_span,
        ))
    }

    fn eval_ref_intersection(&self, lhs: EvalValue, rhs: EvalValue) -> EvalValue {
        if let EvalValue::Scalar(EvalScalar::Error(e)) = lhs {
            return EvalValue::error(e);
        }
        if let EvalValue::Scalar(EvalScalar::Error(e)) = rhs {
            return EvalValue::error(e);
        }
        let (EvalValue::Reference(r1), EvalValue::Reference(r2)) = (lhs, rhs) else {
            return EvalValue::error(CellError::Value);
        };
        let (Some(a1), Some(a2)) = (r1.first_area(), r2.first_area()) else {
            return EvalValue::error(CellError::Ref);
        };
        if a1.target != a2.target || !a1.rect.intersects(a2.rect) {
            return EvalValue::error(CellError::Null);
        }
        let rect = VisualRect {
            top_row: a1.rect.top_row.max(a2.rect.top_row),
            left_col: a1.rect.left_col.max(a2.rect.left_col),
            bottom_row: a1.rect.bottom_row.min(a2.rect.bottom_row),
            right_col: a1.rect.right_col.min(a2.rect.right_col),
        };
        EvalValue::Reference(ResolvedRef::single(a1.target.clone(), rect, false, false))
    }

    fn eval_ref_union(&self, lhs: EvalValue, rhs: EvalValue) -> EvalValue {
        if let EvalValue::Scalar(EvalScalar::Error(e)) = lhs {
            return EvalValue::error(e);
        }
        if let EvalValue::Scalar(EvalScalar::Error(e)) = rhs {
            return EvalValue::error(e);
        }
        let (EvalValue::Reference(mut r1), EvalValue::Reference(r2)) = (lhs, rhs) else {
            return EvalValue::error(CellError::Value);
        };
        r1.areas.extend(r2.areas);
        EvalValue::Reference(r1)
    }

    /// Invokes a [`LambdaCallable`] (`LAMBDA` closure or Eta-reduced builtin) with evaluated `args`.
    pub fn invoke_callable(&mut self, callable: &LambdaCallable, args: &[EvalValue]) -> EvalValue {
        if self.depth >= MAX_EVAL_DEPTH {
            return EvalValue::error(CellError::Calc);
        }
        match callable {
            LambdaCallable::EtaBuiltin(name) => {
                if let Some(handler) = self.graph.custom_function(name) {
                    let ctx = CustomEvalContext {
                        workbook: self.wb,
                        caller: self.caller,
                        culture: self.culture,
                    };
                    return handler.call(args, &ctx);
                }
                functions::eval_eager_builtin(self, self.caller.sheet, name, args)
            }
            LambdaCallable::Closure {
                params,
                body,
                env,
                owner_sheet,
            } => {
                if args.len() > params.len() {
                    return EvalValue::error(CellError::Value);
                }
                let mut child_map = (**env).clone();
                for (idx, param_name) in params.iter().enumerate() {
                    let val = args.get(idx).cloned().unwrap_or(EvalValue::Omitted);
                    child_map.insert(param_name.to_lowercase(), val);
                }
                let child_env = Arc::new(child_map);
                self.eval_expr(*owner_sheet, body, &child_env)
            }
        }
    }

    /// Lifts a unary scalar function automatically over 2D array/range inputs (Excel 365 Dynamic Array lifting).
    pub fn lift_unary<F>(&mut self, arg: &EvalValue, mut f: F) -> EvalValue
    where
        F: FnMut(&EvalScalar) -> EvalScalar,
    {
        if let Some(sc) = self.try_as_fast_scalar(arg) {
            return EvalValue::Scalar(f(&sc));
        }
        match self.to_array(arg) {
            Ok(arr) => {
                let values: Vec<EvalScalar> = arr.values.iter().map(&mut f).collect();
                if arr.is_single() {
                    EvalValue::Scalar(values.into_iter().next().unwrap())
                } else {
                    EvalValue::Array(Array2D::new(arr.rows, arr.cols, values))
                }
            }
            Err(e) => EvalValue::error(e),
        }
    }

    /// Lifts a binary scalar function automatically over 2D broadcasted array/range inputs.
    pub fn lift_binary<F>(&mut self, a: &EvalValue, b: &EvalValue, mut f: F) -> EvalValue
    where
        F: FnMut(&EvalScalar, &EvalScalar) -> EvalScalar,
    {
        if let (Some(sa), Some(sb)) = (self.try_as_fast_scalar(a), self.try_as_fast_scalar(b)) {
            return EvalValue::Scalar(f(&sa, &sb));
        }
        let arr_a = match self.to_array(a) {
            Ok(v) => v,
            Err(e) => return EvalValue::error(e),
        };
        let arr_b = match self.to_array(b) {
            Ok(v) => v,
            Err(e) => return EvalValue::error(e),
        };
        let rows = arr_a.rows.max(arr_b.rows);
        let cols = arr_a.cols.max(arr_b.cols);
        let mut values = Vec::with_capacity(rows * cols);
        for r in 0..rows {
            for c in 0..cols {
                values.push(f(&arr_a.get_broadcast(r, c), &arr_b.get_broadcast(r, c)));
            }
        }
        if rows == 1 && cols == 1 {
            EvalValue::Scalar(values.pop().unwrap())
        } else {
            EvalValue::Array(Array2D::new(rows, cols, values))
        }
    }
}

#[inline(never)]
fn eval_array_literal(rows: &[Vec<ArrayLiteralItem>]) -> EvalValue {
    let r_cnt = rows.len().max(1);
    let c_cnt = rows.first().map_or(1, Vec::len).max(1);
    let mut values = Vec::with_capacity(r_cnt * c_cnt);
    for row in rows {
        for item in row {
            let sc = match item {
                ArrayLiteralItem::Empty => EvalScalar::Empty,
                ArrayLiteralItem::Number(n) => EvalScalar::from_f64(*n),
                ArrayLiteralItem::Bool(b) => EvalScalar::Bool(*b),
                ArrayLiteralItem::Text(s) => EvalScalar::Text(Arc::from(s.as_ref())),
                ArrayLiteralItem::Error(e) => EvalScalar::Error(*e),
            };
            values.push(sc);
        }
    }
    EvalValue::Array(Array2D::new(r_cnt, c_cnt, values))
}

fn eval_scalar_binary_op(
    op: BinaryOp,
    a: &EvalScalar,
    b: &EvalScalar,
    date1904: bool,
    culture: &NumberCulture,
) -> EvalScalar {
    if let Some(e) = a.as_error() {
        return EvalScalar::Error(e);
    }
    if let Some(e) = b.as_error() {
        return EvalScalar::Error(e);
    }

    match op {
        BinaryOp::Add => match (a.to_number(date1904), b.to_number(date1904)) {
            (Ok(x), Ok(y)) => EvalScalar::from_f64(excel_snap_add(x, y)),
            (Err(e), _) | (_, Err(e)) => EvalScalar::Error(e),
        },
        BinaryOp::Sub => match (a.to_number(date1904), b.to_number(date1904)) {
            (Ok(x), Ok(y)) => EvalScalar::from_f64(excel_snap_sub(x, y)),
            (Err(e), _) | (_, Err(e)) => EvalScalar::Error(e),
        },
        BinaryOp::Mul => match (a.to_number(date1904), b.to_number(date1904)) {
            (Ok(x), Ok(y)) => EvalScalar::from_f64(x * y),
            (Err(e), _) | (_, Err(e)) => EvalScalar::Error(e),
        },
        BinaryOp::Div => match (a.to_number(date1904), b.to_number(date1904)) {
            (Ok(x), Ok(y)) => {
                if excel_float_eq(y, 0.0) {
                    EvalScalar::Error(CellError::Div0)
                } else {
                    EvalScalar::from_f64(x / y)
                }
            }
            (Err(e), _) | (_, Err(e)) => EvalScalar::Error(e),
        },
        BinaryOp::Pow => match (a.to_number(date1904), b.to_number(date1904)) {
            (Ok(x), Ok(y)) => {
                if excel_float_eq(x, 0.0) && excel_float_eq(y, 0.0) {
                    EvalScalar::Error(CellError::Num)
                } else if excel_float_eq(x, 0.0) && y < 0.0 {
                    EvalScalar::Error(CellError::Div0)
                } else {
                    EvalScalar::from_f64(x.powf(y))
                }
            }
            (Err(e), _) | (_, Err(e)) => EvalScalar::Error(e),
        },
        BinaryOp::Concat => match (a.to_text(culture), b.to_text(culture)) {
            (Ok(mut sa), Ok(sb)) => {
                sa.push_str(&sb);
                EvalScalar::Text(Arc::from(sa))
            }
            (Err(e), _) | (_, Err(e)) => EvalScalar::Error(e),
        },
        BinaryOp::Eq => match excel_scalar_eq(a, b) {
            Ok(v) => EvalScalar::Bool(v),
            Err(e) => EvalScalar::Error(e),
        },
        BinaryOp::Ne => match excel_scalar_eq(a, b) {
            Ok(v) => EvalScalar::Bool(!v),
            Err(e) => EvalScalar::Error(e),
        },
        BinaryOp::Lt => match excel_scalar_cmp(a, b) {
            Ok(ord) => EvalScalar::Bool(ord == std::cmp::Ordering::Less),
            Err(e) => EvalScalar::Error(e),
        },
        BinaryOp::Le => match excel_scalar_cmp(a, b) {
            Ok(ord) => EvalScalar::Bool(ord != std::cmp::Ordering::Greater),
            Err(e) => EvalScalar::Error(e),
        },
        BinaryOp::Gt => match excel_scalar_cmp(a, b) {
            Ok(ord) => EvalScalar::Bool(ord == std::cmp::Ordering::Greater),
            Err(e) => EvalScalar::Error(e),
        },
        BinaryOp::Ge => match excel_scalar_cmp(a, b) {
            Ok(ord) => EvalScalar::Bool(ord != std::cmp::Ordering::Less),
            Err(e) => EvalScalar::Error(e),
        },
        BinaryOp::Range | BinaryOp::Intersect | BinaryOp::Union => {
            let _ = excel_float_cmp;
            EvalScalar::Error(CellError::Value)
        }
    }
}

#[cfg(not(target_arch = "wasm32"))]
fn default_platform_unix_ms() -> f64 {
    std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_secs_f64() * 1000.0)
        .unwrap_or(1_798_156_800_000.0)
}

#[cfg(target_arch = "wasm32")]
fn default_platform_unix_ms() -> f64 {
    1_798_156_800_000.0
}

const fn civil_from_unix_days(days_since_unix: i64) -> (i32, u32, u32) {
    let z = days_since_unix + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = (z - era * 146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146_096) / 365;
    let y = yoe as i64 + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let year = y + if m <= 2 { 1 } else { 0 };
    (year as i32, m as u32, d as u32)
}
