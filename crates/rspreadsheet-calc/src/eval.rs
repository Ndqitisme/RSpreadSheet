//! Formula AST evaluator supporting dynamic arrays, 2D broadcasting, lazy references,
//! short-circuit control flow, lexical `LET`/`LAMBDA` closures, dynamic dependency tracking
//! (`INDIRECT`/`OFFSET`/`SUMIF`/`AVERAGEIF`), zero-redundant-lookup range scanning, and bounded
//! recursion depth (`#CALC!` cycle safety).

use std::borrow::Cow;
use std::cell::RefCell;
use std::collections::HashMap;
use std::sync::Arc;

use rspreadsheet_locale::{
    NumberCulture, excel_float_cmp, excel_float_eq, excel_snap_add, excel_snap_sub,
    round_15_significant, ymdhms_to_serial,
};
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{
    CellCoord, CellError, CellValue, CellView, ColId, CoordHashMap, CoordHashSet, EXCEL_MAX_COLS,
    EXCEL_MAX_ROWS, FormulaId, RowId, SheetId, SheetStore, StringInterner, StyleId, VisualRect,
    Workbook,
};

use crate::ast::{
    ArrayLiteralItem, AxisSpanWitness, BinaryOp, BoundAxis, BoundSheet, BuiltinOrLambda, ExprAst,
    SheetReferenceResolver, UnaryOp, resolve_range_axis_pair,
};
use crate::column_index::{ColumnCaches, MatchedRows};
use crate::criteria::{CmpOp, CompiledCriteria};
use crate::functions;
use crate::functions::lambda_agg::{LambdaSource, callable_for, is_nested_array, single_result};
use crate::graph::{CalcGraph, QueuedSpatialIndex};
use crate::value::{
    Array2D, CustomEvalContext, EvalScalar, EvalValue, LambdaCallable, LexicalEnv, ResolvedArea,
    ResolvedRef, ScalarKey, SheetTarget, TextInputLocaleScope, excel_scalar_cmp, excel_scalar_eq,
    fold_unicode_lowercase, parse_scalar_text_to_number,
};

/// Most areas an intersection of unions may produce.
const MAX_INTERSECTION_AREAS: usize = 4096;

/// Maximum nested formula / recursive `LAMBDA` call depth before returning `#CALC!` safely.
pub const MAX_EVAL_DEPTH: usize = 256;

/// Maximum number of cells permitted in a single materialized or spilled dynamic array (`4 Mi`).
pub const MAX_ARRAY_CELLS: usize = 4_194_304;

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

/// Grows `bounds` so that it holds the cell at `vr`, `vc`.
#[inline(never)]
pub(crate) fn extend_bounds(bounds: &mut Option<VisualRect>, vr: u32, vc: u32) {
    let b = bounds.get_or_insert(VisualRect { top_row: vr, left_col: vc, bottom_row: vr, right_col: vc });
    b.top_row = b.top_row.min(vr);
    b.left_col = b.left_col.min(vc);
    b.bottom_row = b.bottom_row.max(vr);
    b.right_col = b.right_col.max(vc);
}

/// What one pass wrote to a column.
#[derive(Default)]
pub(crate) struct ColumnWrites {
    /// Number of the latest write.
    gen_id: u64,
    /// Rows written so far, in order and with repeats.
    log: Vec<u32>,
    /// The cells written, each once.
    pub(crate) cells: Vec<(u32, CellCoord)>,
}

#[derive(Default)]
pub(crate) struct SheetOverlayBucket {
    pub(crate) bbox: Option<VisualRect>,
    pub(crate) by_col: CoordHashMap<u32, ColumnWrites>,
}

/// Per-recalc-pass spatial index of `overlay_values` + per-column/per-row write generations so
/// `area_scan_flags`, overlay iteration, and lookup/criteria caches run in `O(1)` when untouched.
#[derive(Default)]
pub(crate) struct OverlaySheetIndex {
    pub(crate) sheets: CoordHashMap<SheetId, SheetOverlayBucket>,
    row_gen: CoordHashMap<(SheetId, u32), u64>,
    next_gen: u64,
    /// Counts calculated formulas that went back into the queue.
    pub(crate) reopened: u64,
}

impl OverlaySheetIndex {
    pub(crate) fn record_write(&mut self, wb: &Workbook, coord: CellCoord, is_new: bool) {
        let Some(sheet) = wb.sheet(coord.sheet) else {
            return;
        };
        let (Some(vr), Some(vc)) = (sheet.rows.index_of(coord.row), sheet.cols.index_of(coord.col))
        else {
            return;
        };
        self.next_gen += 1;
        self.row_gen.insert((coord.sheet, vr), self.next_gen);
        let bucket = self.sheets.entry(coord.sheet).or_default();
        extend_bounds(&mut bucket.bbox, vr, vc);
        let column = bucket.by_col.entry(vc).or_default();
        column.gen_id = self.next_gen;
        column.log.push(vr);
        if is_new {
            column.cells.push((vr, coord));
        }
    }

    fn writes(&self, sheet: SheetId, col: u32) -> Option<&ColumnWrites> {
        self.sheets.get(&sheet)?.by_col.get(&col)
    }

    pub(crate) fn write_log(&self, sheet: SheetId, col: u32) -> &[u32] {
        self.writes(sheet, col).map_or(&[], |writes| &writes.log)
    }

    #[inline]
    pub(crate) fn axis_write_gen(&self, sheet: SheetId, rect: VisualRect, is_vertical: bool) -> u64 {
        if is_vertical {
            self.writes(sheet, rect.left_col).map_or(0, |writes| writes.gen_id)
        } else {
            self.row_gen.get(&(sheet, rect.top_row)).copied().unwrap_or(0)
        }
    }
}

pub(crate) struct CachedLookupIndex {
    pub(crate) write_gen: u64,
    pub(crate) first_idx: CoordHashMap<ScalarKey, usize>,
    pub(crate) last_idx: CoordHashMap<ScalarKey, usize>,
    pub(crate) first_empty: Option<usize>,
    pub(crate) last_empty: Option<usize>,
    pub(crate) has_formula_or_spill: bool,
}

pub(crate) struct CachedCriteriaIndex {
    pub(crate) write_gen: u64,
    pub(crate) text_offsets: CoordHashMap<String, Arc<Vec<u32>>>,
    pub(crate) num_offsets: CoordHashMap<u64, Arc<Vec<u32>>>,
    pub(crate) bool_offsets: [Arc<Vec<u32>>; 2],
    pub(crate) err_offsets: CoordHashMap<CellError, Arc<Vec<u32>>>,
    pub(crate) has_formula_or_spill: bool,
}

/// Per-recalc-pass sorted numeric column cache for `O(log N)` `RANK`/`PERCENTILE`/`QUARTILE`/
/// `LARGE`/`SMALL` and single-column inequality `COUNTIF(S)` (`<, <=, >, >=`).
pub(crate) struct CachedSortedColumn {
    pub(crate) write_gen: u64,
    pub(crate) sorted_vals: Arc<Vec<f64>>,
    pub(crate) has_formula_or_spill: bool,
}

/// Per-recalc-pass sorted `(criteria_key -> target_value)` prefix/suffix aggregate cache enabling
const AGG_PAIR_BLOCK_SIZE: usize = 64;

/// `O(log N)` range-inequality `SUMIFS`/`AVERAGEIFS`/`MINIFS`/`MAXIFS` (`<, <=, >, >=` and
/// bounded `[lo, hi]` windows on the same criteria range) without ever subtracting excluded
/// elements outside `[lo, hi)` (preventing `1e16 - 1e16` cancellation and `Inf - Inf = NaN`).
pub(crate) struct CachedSortedAggPair {
    pub(crate) crit_write_gen: u64,
    pub(crate) target_write_gen: u64,
    pub(crate) keys: Vec<f64>,
    pub(crate) values: Vec<f64>,
    pub(crate) prefix_sum: Vec<f64>,
    pub(crate) suffix_sum: Vec<f64>,
    pub(crate) block_sums: Vec<f64>,
    pub(crate) prefix_min: Vec<f64>,
    pub(crate) suffix_min: Vec<f64>,
    pub(crate) prefix_max: Vec<f64>,
    pub(crate) suffix_max: Vec<f64>,
    pub(crate) has_formula_or_spill: bool,
}

/// Ephemeral caches scoped to a single `CalcGraph::recalculate_dirty()` pass (automatically
/// dropped when the pass ends, and per-axis invalidated if any formula writes into a cached axis).
#[derive(Default)]
pub(crate) struct RecalcPassCaches {
    pub(crate) lookup_exact: CoordHashMap<(SheetId, VisualRect, bool), CachedLookupIndex>,
    pub(crate) criteria_exact: CoordHashMap<(SheetId, VisualRect, bool), CachedCriteriaIndex>,
    pub(crate) sorted_numeric: CoordHashMap<(SheetId, VisualRect), CachedSortedColumn>,
    pub(crate) sorted_agg_pair:
        CoordHashMap<(SheetId, VisualRect, SheetId, VisualRect), CachedSortedAggPair>,
    pub(crate) columns: ColumnCaches,
    /// The cells of the ranges most recently searched one by one.
    pub(crate) searched: Vec<SearchedRange>,
}

/// The values of a one-row or one-column range, as of `write_gen`.
pub(crate) struct SearchedRange {
    sheet: SheetId,
    rect: VisualRect,
    blank_after: bool,
    write_gen: u64,
    values: Arc<Vec<EvalScalar>>,
}

/// Approximate and wildcard lookups usually share one table; keep a few.
const MAX_SEARCHED_RANGES: usize = 16;

#[inline]
pub(crate) fn canonical_numeric_bits_15(n: f64) -> u64 {
    let r = round_15_significant(n);
    if r == 0.0 {
        0.0f64.to_bits()
    } else {
        r.to_bits()
    }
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
    sources: Vec<LambdaSource>,
    rows: usize,
    cols: usize,
    next_idx: usize,
    total: usize,
    out: Vec<EvalScalar>,
    call_args: Vec<EvalValue>,
}

struct ReduceScanVmState {
    callable: LambdaCallable,
    source: LambdaSource,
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
    source: LambdaSource,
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
    SetLegacyImplicit(bool),
    CoerceOmittedToZero,
    ApplyUnary(UnaryOp),
    ApplyBinary(BinaryOp),
    FinishEagerNamed {
        sheet: SheetId,
        upper: Cow<'b, str>,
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
    IfsMultiCombine {
        first_cond: Array2D,
        remaining_count: usize,
    },
    SwitchAfterTarget {
        sheet: SheetId,
        args: &'b [ExprAst],
        env: LexicalEnv,
    },
    SwitchAfterCase(Box<SwitchCaseState<'b>>),
    SwitchMultiCombine {
        target_arr: Array2D,
        first_case: Option<Array2D>,
        remaining_count: usize,
    },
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

/// Everyday functions that treat a number or a text the same whether a cell or the formula holds it.
fn reads_plain_values(name: &str) -> bool {
    matches!(
        name,
        "ROUND" | "ROUNDUP" | "ROUNDDOWN" | "INT" | "ABS" | "MOD" | "SQRT" | "LEFT" | "RIGHT" | "MID"
            | "LEN" | "TRIM" | "UPPER" | "LOWER" | "SUBSTITUTE" | "FIND" | "SEARCH" | "TEXT" | "VALUE"
            | "DATE" | "YEAR" | "MONTH" | "DAY"
    )
}

/// How deeply [`EvalSession::eval_simple`] recurses.
const MAX_SIMPLE_DEPTH: u32 = 64;

struct EvalVm<'b> {
    tasks: Vec<VmTask<'b>>,
    vals: Vec<EvalValue>,
}

impl<'b> EvalVm<'b> {
    fn with_vals(
        sheet: SheetId,
        ast: &'b ExprAst,
        env: &LexicalEnv,
        vals: Vec<EvalValue>,
    ) -> Self {
        let mut tasks = Vec::with_capacity(16);
        tasks.push(VmTask::Eval {
            sheet,
            ast,
            env: Arc::clone(env),
        });
        Self { tasks, vals }
    }
}

/// Cells in the order they were first seen, each once.
#[derive(Default)]
pub(crate) struct ReadFormulaTracker {
    pub(crate) vec: Vec<CellCoord>,
    set: CoordHashSet<CellCoord>,
}

impl ReadFormulaTracker {
    #[inline]
    pub(crate) fn record(&mut self, coord: CellCoord) {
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
    pub overlay_values: &'a CoordHashMap<CellCoord, EvalScalar>,
    /// Optional spatial index over `overlay_values` (populated during `recalculate_dirty`).
    pub(crate) overlay_index: Option<&'a OverlaySheetIndex>,
    /// Optional per-pass lookup/criteria/defined-name caches (populated during `recalculate_dirty`).
    pub(crate) pass_caches: Option<&'a RefCell<RecalcPassCaches>>,
    /// Optional overlay spill rects computed during read-only hypothetical evaluation
    /// (e.g. Custom Data Validation); `Some(rect)` overrides the spill bounds of `anchor`,
    /// `None` indicates `anchor` no longer spills in the overlay (`#SPILL!` or scalar).
    pub(crate) overlay_spills: Option<&'a CoordHashMap<CellCoord, Option<VisualRect>>>,
    /// Active evaluation call stack for cycle detection when evaluating nested dirty precedents.
    pub active_cells: &'a [CellCoord],
    pub(crate) active_set: Option<&'a CoordHashSet<CellCoord>>,
    pub(crate) evaluated_cells: Option<&'a CoordHashSet<CellCoord>>,
    /// Populated when evaluating a formula with lazy conditional branches (`IF`/`IFS`/`SWITCH`/
    /// `CHOOSE`/`IFERROR`/`IFNA`) so dirty branch precedents skipped by `ForcePrecs` are evaluated
    /// on-demand via `AfterLateDirty` only when their branch is actually taken.
    pub(crate) queued_cells: Option<&'a CoordHashSet<CellCoord>>,
    /// The same cells by position.
    pub(crate) queued_index: Option<&'a RefCell<QueuedSpatialIndex>>,
    pub(crate) include_evaluated_reads: bool,
    /// True only when at least one cell on `active_cells` has downstream dependents (so clean
    /// formula reads by leaf formulas skip `read_formulas` tracking and forward BFS completely).
    pub(crate) track_uneval_reads: bool,
    pub(crate) empty_env: LexicalEnv,
    pub(crate) read_formulas: RefCell<ReadFormulaTracker>,
    /// Long ranges read here that hold formulas this pass has not calculated.
    pub(crate) settled_reads: RefCell<Vec<(SheetId, VisualRect)>>,
    /// Set to `true` whenever evaluating this cell hits a missing external workbook sheet,
    /// uncached external cell/range, or unresolved external defined name.
    pub(crate) external_cache_miss: std::cell::Cell<bool>,
    /// Set to `true` whenever evaluating this cell encounters a local `<definedName>` whose
    /// `refersTo` formula is unparseable (e.g. `Bang1[Gia]`), so pre-existing cached `<v>` is preserved.
    pub(crate) unparseable_dep_miss: std::cell::Cell<bool>,
    /// True when evaluating a legacy pre-`XLDAPR` Excel formula without explicit CSE `t="array"`,
    /// where multi-cell range references in scalar/operator positions use Excel implicit intersection
    /// rather than Dynamic Array spilling (except inside array-argument functions like `SUMPRODUCT`).
    pub(crate) legacy_implicit_intersection: bool,
    /// Reusable value stacks for nested `eval_expr` invocations (avoids per-eval `Vec` churn).
    pub(crate) vm_vals_pool: Vec<Vec<EvalValue>>,
    pub(crate) _text_input_locale: TextInputLocaleScope,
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
        if self.queued_cells.is_some_and(|q| q.contains(&coord))
            && !self.evaluated_cells.is_some_and(|ev| ev.contains(&coord))
        {
            self.read_formulas.borrow_mut().record(coord);
            return;
        }
        if !self.track_uneval_reads {
            return;
        }
        if !self.include_evaluated_reads
            && !self.graph.is_active_circular_coord(coord)
            && self.evaluated_cells.is_some_and(|ev| ev.contains(&coord))
        {
            return;
        }
        if !self.graph.formula_can_depend_on_other_formula(coord) {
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

    /// Records any active call-stack cells (or circular spill owners) intersecting `(target, rect)`
    /// in `O(|active_cells|)` time so indexed/direct-reference fast paths (`*IF`, `*IFS`,
    /// `VLOOKUP`, `HLOOKUP`, `XLOOKUP`, `MATCH`, `XMATCH`, `LOOKUP`) can never bypass circular
    /// references even when 0 rows match or an error short-circuits.
    pub fn record_active_cycles_in_area(&self, target: &SheetTarget, rect: VisualRect) -> bool {
        let SheetTarget::Local(sid) = *target else {
            return false;
        };
        let Some(sheet) = self.wb.sheet(sid) else {
            return false;
        };
        let mut hit = false;
        for &ac in self.active_cells {
            if ac.sheet == sid {
                let direct_in_rect = sheet
                    .rows
                    .index_of(ac.row)
                    .zip(sheet.cols.index_of(ac.col))
                    .is_some_and(|(vr, vc)| rect.contains(vr, vc));
                if direct_in_rect || self.graph.active_cell_spills_into_rect(sheet, ac, rect) {
                    self.record_cycle_hit(ac);
                    hit = true;
                }
            }
        }
        if self.graph.has_any_circular_spills() {
            self.graph
                .for_each_circular_spill_in_rect(sheet, rect, |_gc, owner| {
                    if self.is_active_cell(owner) {
                        self.record_cycle_hit(owner);
                        hit = true;
                    } else if self.track_uneval_reads || self.queued_cells.is_some() {
                        self.record_unevaluated_formula_read(owner);
                    }
                });
        }
        if !hit && self.queued_cells.is_some() {
            self.record_formula_reads_in_rect(sheet, rect);
        }
        hit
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
        let check_overlay = if self.overlay_values.is_empty() {
            false
        } else if let Some(idx) = self.overlay_index {
            idx.sheets
                .get(&sid)
                .is_some_and(|b| b.bbox.is_some_and(|bb| bb.intersects(rect)))
        } else {
            let cells = (rect.row_span() as usize).saturating_mul(rect.col_span() as usize);
            if cells < self.overlay_values.len() {
                (rect.top_row..=rect.bottom_row).any(|vr| {
                    (rect.left_col..=rect.right_col).any(|vc| {
                        sheet.cell_ids_at(vr, vc).is_some_and(|(row, col)| {
                            self.overlay_values
                                .contains_key(&CellCoord::new(sid, row, col))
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
            }
        };
        AreaScanFlags {
            local_sheet: Some(sid),
            check_active,
            check_overlay,
        }
    }

    /// Visits every `(coord, vr, vc, &EvalScalar)` in `self.overlay_values` that lies on `sid`
    /// inside `rect`, using the `O(1)` per-sheet/per-col spatial index when available.
    pub(crate) fn for_each_overlay_in_rect<F>(
        &self,
        sid: SheetId,
        sheet: &SheetStore,
        rect: VisualRect,
        mut f: F,
    ) where
        F: FnMut(CellCoord, u32, u32, &EvalScalar),
    {
        if self.overlay_values.is_empty() {
            return;
        }
        if let Some(idx) = self.overlay_index {
            let Some(bucket) = idx.sheets.get(&sid) else {
                return;
            };
            if !bucket.bbox.is_some_and(|bb| bb.intersects(rect)) {
                return;
            }
            let mut visit = |vc: u32, writes: &ColumnWrites| {
                for &(vr, coord) in &writes.cells {
                    if vr >= rect.top_row && vr <= rect.bottom_row {
                        if let Some(ov) = self.overlay_values.get(&coord) {
                            f(coord, vr, vc, ov);
                        }
                    }
                }
            };
            if (rect.col_span() as usize) <= bucket.by_col.len() {
                for vc in rect.left_col..=rect.right_col {
                    if let Some(writes) = bucket.by_col.get(&vc) {
                        visit(vc, writes);
                    }
                }
            } else {
                for (&vc, writes) in &bucket.by_col {
                    if vc >= rect.left_col && vc <= rect.right_col {
                        visit(vc, writes);
                    }
                }
            }
            return;
        }

        for (&coord, ov) in self.overlay_values {
            if coord.sheet == sid {
                if let (Some(vr), Some(vc)) =
                    (sheet.rows.index_of(coord.row), sheet.cols.index_of(coord.col))
                {
                    if rect.contains(vr, vc) {
                        f(coord, vr, vc, ov);
                    }
                }
            }
        }
    }

    /// Attempts an `O(1)` per-recalc-pass exact-match lookup on a 1D local reference `key_rect`
    /// (`is_vertical == true` requires `left_col == right_col`; `false` requires `top_row == bottom_row`).
    /// Returns `None` if caching is unavailable or unsafe (external sheet, active cycle in range,
    /// or `track_uneval_reads` with formulas inside `key_rect`).
    pub(crate) fn lookup_exact_in_local_1d(
        &self,
        sid: SheetId,
        key_rect: VisualRect,
        is_vertical: bool,
        needle: &EvalScalar,
        reverse: bool,
    ) -> Option<Result<Option<usize>, CellError>> {
        if let Some(e) = needle.as_error() {
            return Some(Err(e));
        }
        if is_vertical {
            if let Some(hit) = self.find_in_column(sid, key_rect, needle, reverse) {
                return Some(Ok(hit));
            }
        }
        let caches_cell = self.pass_caches?;
        let sheet = self.wb.sheet(sid)?;
        let flags = self.area_scan_flags(&SheetTarget::Local(sid), sheet, key_rect);
        if flags.check_active {
            return None;
        }
        let write_gen = self
            .overlay_index
            .map_or(0, |idx| idx.axis_write_gen(sid, key_rect, is_vertical));
        let cache_key = (sid, key_rect, is_vertical);

        {
            let caches = caches_cell.borrow();
            if let Some(entry) = caches.lookup_exact.get(&cache_key) {
                if entry.write_gen == write_gen {
                    if self.track_uneval_reads && entry.has_formula_or_spill {
                        return None;
                    }
                    let hit = match needle {
                        EvalScalar::Empty => {
                            if reverse {
                                entry.last_empty
                            } else {
                                entry.first_empty
                            }
                        }
                        _ => {
                            let sk = ScalarKey::from_scalar(needle);
                            if reverse {
                                entry.last_idx.get(&sk).copied()
                            } else {
                                entry.first_idx.get(&sk).copied()
                            }
                        }
                    };
                    return Some(Ok(hit));
                }
            }
        }

        // Build index once for this `(sid, key_rect, is_vertical, write_gen)`.
        let len = if is_vertical {
            key_rect.row_span() as usize
        } else {
            key_rect.col_span() as usize
        };
        let strings = &self.wb.strings;
        let has_unattached = self.graph.has_unattached_formulas();
        let has_spills = self.graph.has_any_spills();

        let mut first_idx: CoordHashMap<ScalarKey, usize> = CoordHashMap::default();
        let mut last_idx: CoordHashMap<ScalarKey, usize> = CoordHashMap::default();
        let mut has_formula_or_spill = false;
        if self.graph.has_any_circular_spills() {
            self.graph
                .for_each_circular_spill_in_rect(sheet, key_rect, |_gc, _owner| {
                    has_formula_or_spill = true;
                });
        }
        let mut first_empty: Option<usize> = None;
        let mut last_empty: Option<usize> = None;
        let mut expected_next: usize = 0;

        if !flags.check_overlay {
            let mut cycle_hit = None;
            self.for_each_sheet_cell_in_rect(sheet, key_rect, |vr, vc, rid, cid, view| {
                if !has_formula_or_spill {
                    let coord = CellCoord::new(sid, rid, cid);
                    if view.formula.is_some()
                        || (has_unattached && self.graph.has_formula_coord(coord))
                        || (has_spills && self.graph.effective_spill_owner_coord(self.wb, coord).is_some())
                    {
                        has_formula_or_spill = true;
                    }
                }
                let idx = if is_vertical {
                    (vr - key_rect.top_row) as usize
                } else {
                    (vc - key_rect.left_col) as usize
                };
                if idx > expected_next {
                    if first_empty.is_none() {
                        first_empty = Some(expected_next);
                    }
                    last_empty = Some(idx - 1);
                }
                expected_next = idx + 1;

                let sc =
                    self.resolve_visited_value(flags, rid, cid, &view.value, strings, &mut cycle_hit);
                match sc {
                    EvalScalar::Error(_) => {}
                    EvalScalar::Empty => {
                        if first_empty.is_none() {
                            first_empty = Some(idx);
                        }
                        last_empty = Some(idx);
                    }
                    _ => {
                        let sk = ScalarKey::from_scalar(&sc);
                        first_idx.entry(sk.clone()).or_insert(idx);
                        last_idx.insert(sk, idx);
                    }
                }
            });
            if expected_next < len {
                if first_empty.is_none() {
                    first_empty = Some(expected_next);
                }
                last_empty = Some(len - 1);
            }
        } else {
            // Overlay intersects `key_rect`: collect `(idx, EvalScalar)` overrides cleanly so empty
            // tracking and duplicate ordering stay 100% exact.
            let mut overrides: CoordHashMap<usize, EvalScalar> = CoordHashMap::default();
            self.for_each_overlay_in_rect(sid, sheet, key_rect, |_coord, vr, vc, ov| {
                let idx = if is_vertical {
                    (vr - key_rect.top_row) as usize
                } else {
                    (vc - key_rect.left_col) as usize
                };
                overrides.insert(idx, ov.clone());
            });
            if !overrides.is_empty() {
                has_formula_or_spill = true;
            }
            let mut visited: Vec<(usize, EvalScalar)> = Vec::new();
            let mut seen_idx: CoordHashSet<usize> = CoordHashSet::default();
            let mut cycle_hit = None;
            self.for_each_sheet_cell_in_rect(sheet, key_rect, |vr, vc, rid, cid, view| {
                if !has_formula_or_spill {
                    let coord = CellCoord::new(sid, rid, cid);
                    if view.formula.is_some()
                        || (has_unattached && self.graph.has_formula_coord(coord))
                        || (has_spills && self.graph.effective_spill_owner_coord(self.wb, coord).is_some())
                    {
                        has_formula_or_spill = true;
                    }
                }
                let idx = if is_vertical {
                    (vr - key_rect.top_row) as usize
                } else {
                    (vc - key_rect.left_col) as usize
                };
                seen_idx.insert(idx);
                let sc = if let Some(ov) = overrides.get(&idx) {
                    ov.clone()
                } else {
                    self.resolve_visited_value(
                        AreaScanFlags {
                            check_overlay: false,
                            ..flags
                        },
                        rid,
                        cid,
                        &view.value,
                        strings,
                        &mut cycle_hit,
                    )
                };
                visited.push((idx, sc));
            });
            for (idx, ov) in overrides {
                if seen_idx.insert(idx) {
                    visited.push((idx, ov));
                }
            }
            visited.compact_sort_by_key(|&(i, _)| i);
            for (idx, sc) in visited {
                if idx > expected_next {
                    if first_empty.is_none() {
                        first_empty = Some(expected_next);
                    }
                    last_empty = Some(idx - 1);
                }
                expected_next = idx + 1;
                match sc {
                    EvalScalar::Error(_) => {}
                    EvalScalar::Empty => {
                        if first_empty.is_none() {
                            first_empty = Some(idx);
                        }
                        last_empty = Some(idx);
                    }
                    _ => {
                        let sk = ScalarKey::from_scalar(&sc);
                        first_idx.entry(sk.clone()).or_insert(idx);
                        last_idx.insert(sk, idx);
                    }
                }
            }
            if expected_next < len {
                if first_empty.is_none() {
                    first_empty = Some(expected_next);
                }
                last_empty = Some(len - 1);
            }
        }

        let hit = match needle {
            EvalScalar::Empty => {
                if reverse {
                    last_empty
                } else {
                    first_empty
                }
            }
            _ => {
                let sk = ScalarKey::from_scalar(needle);
                if reverse {
                    last_idx.get(&sk).copied()
                } else {
                    first_idx.get(&sk).copied()
                }
            }
        };

        let mut caches = caches_cell.borrow_mut();
        caches.lookup_exact.insert(
            cache_key,
            CachedLookupIndex {
                write_gen,
                first_idx,
                last_idx,
                first_empty,
                last_empty,
                has_formula_or_spill,
            },
        );
        Some(Ok(hit))
    }

    /// Attempts an `O(1)` per-recalc-pass exact criteria posting-list lookup on a 1D local reference
    /// (`left_col == right_col` or `top_row == bottom_row`) for exact equality predicates
    /// (`Text { Eq, !wildcards }`, `Numeric { Eq }`, `Boolean { Eq }`, `Error { Eq }`).
    /// Returns sorted ascending 0-based offsets along the 1D span wrapped in `Arc<Vec<u32>>`.
    pub(crate) fn criteria_exact_offsets_in_local_1d(
        &self,
        sid: SheetId,
        rect: VisualRect,
        crit: &CompiledCriteria,
        date1904: bool,
    ) -> Option<MatchedRows> {
        let is_vertical = if rect.left_col == rect.right_col {
            true
        } else if rect.top_row == rect.bottom_row {
            false
        } else {
            return None;
        };
        let query_kind = match crit {
            CompiledCriteria::Text {
                op: CmpOp::Eq,
                raw: _,
                matcher,
            } if !matcher.has_wildcards() => 0u8,
            CompiledCriteria::Numeric {
                op: CmpOp::Eq,
                target: _,
            } => 1u8,
            CompiledCriteria::Boolean {
                op: CmpOp::Eq,
                target: _,
            } => 2u8,
            CompiledCriteria::Error {
                op: CmpOp::Eq,
                target: _,
            } => 3u8,
            _ => {
                let _ = date1904;
                return None;
            }
        };
        if is_vertical {
            let key = match crit {
                CompiledCriteria::Text { raw, .. } => {
                    ScalarKey::Text(fold_unicode_lowercase(raw))
                }
                CompiledCriteria::Numeric { target, .. } => {
                    ScalarKey::Number(canonical_numeric_bits_15(*target))
                }
                CompiledCriteria::Boolean { target, .. } => ScalarKey::Bool(*target),
                CompiledCriteria::Error { target, .. } => ScalarKey::Error(*target),
                _ => return None,
            };
            if let Some(matched) = self.matching_rows_in_column(sid, rect, &key) {
                return Some(matched);
            }
        }
        let caches_cell = self.pass_caches?;
        let sheet = self.wb.sheet(sid)?;
        let flags = self.area_scan_flags(&SheetTarget::Local(sid), sheet, rect);
        if flags.check_active {
            return None;
        }
        let write_gen = self
            .overlay_index
            .map_or(0, |idx| idx.axis_write_gen(sid, rect, is_vertical));
        let cache_key = (sid, rect, date1904);

        let empty_arc = || Arc::new(Vec::new());
        let lookup_from = |entry: &CachedCriteriaIndex| -> Arc<Vec<u32>> {
            match (query_kind, crit) {
                (0, CompiledCriteria::Text { raw, .. }) => {
                    let folded = fold_unicode_lowercase(raw);
                    entry
                        .text_offsets
                        .get(&folded)
                        .map_or_else(empty_arc, Arc::clone)
                }
                (1, CompiledCriteria::Numeric { target, .. }) => {
                    let key = canonical_numeric_bits_15(*target);
                    entry
                        .num_offsets
                        .get(&key)
                        .map_or_else(empty_arc, Arc::clone)
                }
                (2, CompiledCriteria::Boolean { target, .. }) => {
                    Arc::clone(&entry.bool_offsets[usize::from(*target)])
                }
                (3, CompiledCriteria::Error { target, .. }) => entry
                    .err_offsets
                    .get(target)
                    .map_or_else(empty_arc, Arc::clone),
                _ => empty_arc(),
            }
        };

        {
            let caches = caches_cell.borrow();
            if let Some(entry) = caches.criteria_exact.get(&cache_key) {
                if entry.write_gen == write_gen {
                    if self.track_uneval_reads && entry.has_formula_or_spill {
                        return None;
                    }
                    return Some(MatchedRows::all(lookup_from(entry)));
                }
            }
        }

        let strings = &self.wb.strings;
        let has_unattached = self.graph.has_unattached_formulas();
        let has_spills = self.graph.has_any_spills();

        let mut text_map: CoordHashMap<String, Vec<u32>> = CoordHashMap::default();
        let mut num_map: CoordHashMap<u64, Vec<u32>> = CoordHashMap::default();
        let mut bool_vecs: [Vec<u32>; 2] = [Vec::new(), Vec::new()];
        let mut err_map: CoordHashMap<CellError, Vec<u32>> = CoordHashMap::default();
        let mut has_formula_or_spill = false;
        if self.graph.has_any_circular_spills() {
            self.graph
                .for_each_circular_spill_in_rect(sheet, rect, |_gc, _owner| {
                    has_formula_or_spill = true;
                });
        }

        let mut push_cell = |off: u32, sc: EvalScalar| match sc {
            EvalScalar::Empty => {}
            EvalScalar::Number(n) => {
                num_map
                    .entry(canonical_numeric_bits_15(n))
                    .or_default()
                    .push(off);
            }
            EvalScalar::Bool(b) => {
                bool_vecs[usize::from(b)].push(off);
            }
            EvalScalar::Error(e) => {
                err_map.entry(e).or_default().push(off);
            }
            EvalScalar::Text(s) => {
                let folded = fold_unicode_lowercase(&s);
                text_map.entry(folded).or_default().push(off);
                if let Some(parsed_n) = parse_scalar_text_to_number(&s, date1904) {
                    num_map
                        .entry(canonical_numeric_bits_15(parsed_n))
                        .or_default()
                        .push(off);
                }
            }
        };

        if !flags.check_overlay {
            let mut cycle_hit = None;
            self.for_each_sheet_cell_in_rect(sheet, rect, |vr, vc, rid, cid, view| {
                if !has_formula_or_spill {
                    let coord = CellCoord::new(sid, rid, cid);
                    if view.formula.is_some()
                        || (has_unattached && self.graph.has_formula_coord(coord))
                        || (has_spills && self.graph.effective_spill_owner_coord(self.wb, coord).is_some())
                    {
                        has_formula_or_spill = true;
                    }
                }
                let off = if is_vertical {
                    vr - rect.top_row
                } else {
                    vc - rect.left_col
                };
                let sc =
                    self.resolve_visited_value(flags, rid, cid, &view.value, strings, &mut cycle_hit);
                push_cell(off, sc);
            });
        } else {
            let mut overrides: CoordHashMap<u32, EvalScalar> = CoordHashMap::default();
            self.for_each_overlay_in_rect(sid, sheet, rect, |_coord, vr, vc, ov| {
                let off = if is_vertical {
                    vr - rect.top_row
                } else {
                    vc - rect.left_col
                };
                overrides.insert(off, ov.clone());
            });
            if !overrides.is_empty() {
                has_formula_or_spill = true;
            }
            let mut items: Vec<(u32, EvalScalar)> = Vec::new();
            let mut seen: CoordHashSet<u32> = CoordHashSet::default();
            let mut cycle_hit = None;
            self.for_each_sheet_cell_in_rect(sheet, rect, |vr, vc, rid, cid, view| {
                if !has_formula_or_spill {
                    let coord = CellCoord::new(sid, rid, cid);
                    if view.formula.is_some()
                        || (has_unattached && self.graph.has_formula_coord(coord))
                        || (has_spills && self.graph.effective_spill_owner_coord(self.wb, coord).is_some())
                    {
                        has_formula_or_spill = true;
                    }
                }
                let off = if is_vertical {
                    vr - rect.top_row
                } else {
                    vc - rect.left_col
                };
                seen.insert(off);
                let sc = if let Some(ov) = overrides.get(&off) {
                    ov.clone()
                } else {
                    self.resolve_visited_value(
                        AreaScanFlags {
                            check_overlay: false,
                            ..flags
                        },
                        rid,
                        cid,
                        &view.value,
                        strings,
                        &mut cycle_hit,
                    )
                };
                items.push((off, sc));
            });
            for (off, ov) in overrides {
                if seen.insert(off) {
                    items.push((off, ov));
                }
            }
            items.compact_sort_by_key(|&(o, _)| o);
            for (off, sc) in items {
                push_cell(off, sc);
            }
        }

        let built = CachedCriteriaIndex {
            write_gen,
            text_offsets: text_map.into_iter().map(|(k, v)| (k, Arc::new(v))).collect(),
            num_offsets: num_map.into_iter().map(|(k, v)| (k, Arc::new(v))).collect(),
            bool_offsets: [Arc::new(bool_vecs[0].clone()), Arc::new(bool_vecs[1].clone())],
            err_offsets: err_map.into_iter().map(|(k, v)| (k, Arc::new(v))).collect(),
            has_formula_or_spill,
        };
        let res = lookup_from(&built);
        caches_cell
            .borrow_mut()
            .criteria_exact
            .insert(cache_key, built);
        Some(MatchedRows::all(res))
    }

    /// Returns a per-recalc-pass cached ascending `Arc<Vec<f64>>` of all finite numeric cells in a
    /// local 1D or 2D range (`None` when active cycles, errors, or track-uneval-reads with
    /// formulas prevent safe caching, so callers fall back to exact uncached collection).
    pub(crate) fn cached_sorted_numbers_in_local_area(
        &self,
        sid: SheetId,
        rect: VisualRect,
    ) -> Option<Result<Arc<Vec<f64>>, CellError>> {
        let caches_cell = self.pass_caches?;
        let sheet = self.wb.sheet(sid)?;
        let flags = self.area_scan_flags(&SheetTarget::Local(sid), sheet, rect);
        if flags.check_active {
            return None;
        }
        let is_1d_v = rect.left_col == rect.right_col;
        let is_1d_h = rect.top_row == rect.bottom_row;
        let write_gen = if is_1d_v {
            self.overlay_index
                .map_or(0, |idx| idx.axis_write_gen(sid, rect, true))
        } else if is_1d_h {
            self.overlay_index
                .map_or(0, |idx| idx.axis_write_gen(sid, rect, false))
        } else if flags.check_overlay {
            // 2D area with live overlays in pass: skip cache to stay exact on writes.
            return None;
        } else {
            0
        };
        let cache_key = (sid, rect);

        {
            let caches = caches_cell.borrow();
            if let Some(entry) = caches.sorted_numeric.get(&cache_key) {
                if entry.write_gen == write_gen {
                    if self.track_uneval_reads && entry.has_formula_or_spill {
                        return None;
                    }
                    return Some(Ok(Arc::clone(&entry.sorted_vals)));
                }
            }
        }

        let strings = &self.wb.strings;
        let has_unattached = self.graph.has_unattached_formulas();
        let has_spills = self.graph.has_any_spills();
        let mut has_formula_or_spill = false;
        if self.graph.has_any_circular_spills() {
            self.graph
                .for_each_circular_spill_in_rect(sheet, rect, |_gc, _owner| {
                    has_formula_or_spill = true;
                });
        }
        let mut nums: Vec<f64> = Vec::new();
        let mut first_err: Option<CellError> = None;

        if !flags.check_overlay {
            let mut cycle_hit = None;
            self.for_each_sheet_cell_in_rect(sheet, rect, |_vr, _vc, rid, cid, view| {
                if first_err.is_some() {
                    return;
                }
                if !has_formula_or_spill {
                    let coord = CellCoord::new(sid, rid, cid);
                    if view.formula.is_some()
                        || (has_unattached && self.graph.has_formula_coord(coord))
                        || (has_spills
                            && self.graph.effective_spill_owner_coord(self.wb, coord).is_some())
                    {
                        has_formula_or_spill = true;
                    }
                }
                match self.resolve_visited_value(flags, rid, cid, &view.value, strings, &mut cycle_hit)
                {
                    EvalScalar::Number(n) => nums.push(if n == 0.0 { 0.0 } else { n }),
                    EvalScalar::Error(e) => first_err = Some(e),
                    _ => {}
                }
            });
            if let Some(ch) = cycle_hit {
                self.record_cycle_hit(ch);
            }
        } else {
            let mut overrides: CoordHashMap<(u32, u32), EvalScalar> = CoordHashMap::default();
            self.for_each_overlay_in_rect(sid, sheet, rect, |_coord, vr, vc, ov| {
                overrides.insert((vr, vc), ov.clone());
            });
            if !overrides.is_empty() {
                has_formula_or_spill = true;
            }
            let mut seen: CoordHashSet<(u32, u32)> = CoordHashSet::default();
            let mut cycle_hit = None;
            self.for_each_sheet_cell_in_rect(sheet, rect, |vr, vc, rid, cid, view| {
                if first_err.is_some() {
                    return;
                }
                if !has_formula_or_spill {
                    let coord = CellCoord::new(sid, rid, cid);
                    if view.formula.is_some()
                        || (has_unattached && self.graph.has_formula_coord(coord))
                        || (has_spills
                            && self.graph.effective_spill_owner_coord(self.wb, coord).is_some())
                    {
                        has_formula_or_spill = true;
                    }
                }
                seen.insert((vr, vc));
                let sc = if let Some(ov) = overrides.get(&(vr, vc)) {
                    ov.clone()
                } else {
                    self.resolve_visited_value(
                        AreaScanFlags {
                            check_overlay: false,
                            ..flags
                        },
                        rid,
                        cid,
                        &view.value,
                        strings,
                        &mut cycle_hit,
                    )
                };
                match sc {
                    EvalScalar::Number(n) => nums.push(if n == 0.0 { 0.0 } else { n }),
                    EvalScalar::Error(e) => first_err = Some(e),
                    _ => {}
                }
            });
            if let Some(ch) = cycle_hit {
                self.record_cycle_hit(ch);
            }
            if first_err.is_none() {
                for ((vr, vc), ov) in overrides {
                    if seen.insert((vr, vc)) {
                        match ov {
                            EvalScalar::Number(n) => nums.push(if n == 0.0 { 0.0 } else { n }),
                            EvalScalar::Error(e) => {
                                first_err = Some(e);
                                break;
                            }
                            _ => {}
                        }
                    }
                }
            }
        }

        if let Some(e) = first_err {
            return Some(Err(e));
        }
        sort_numbers(&mut nums);
        let arc = Arc::new(nums);
        if !(self.track_uneval_reads && has_formula_or_spill) {
            caches_cell.borrow_mut().sorted_numeric.insert(
                cache_key,
                CachedSortedColumn {
                    write_gen,
                    sorted_vals: Arc::clone(&arc),
                    has_formula_or_spill,
                },
            );
        }
        Some(Ok(arc))
    }

    /// Queries a per-recalc-pass sorted prefix/suffix aggregate cache for a local 1D
    /// `(criteria_rect, target_rect)` pair, enabling `O(log N)` numeric range-inequality
    /// `SUMIFS`/`AVERAGEIFS`/`MINIFS`/`MAXIFS` (`<`, `<=`, `>`, `>=`, or bounded `[lo, hi]`).
    ///
    /// Returns `Some((sum, count, min_opt, max_opt))` over all rows whose numeric criteria value
    /// satisfies `(low_bound, high_bound)` and whose corresponding target cell is numeric.
    #[allow(clippy::type_complexity, clippy::too_many_arguments)]
    pub(crate) fn query_sorted_agg_pair_local_1d(
        &self,
        crit_sid: SheetId,
        crit_rect: VisualRect,
        target_sid: SheetId,
        target_rect: VisualRect,
        low_bound: Option<(f64, bool /* inclusive */)>,
        high_bound: Option<(f64, bool /* inclusive */)>,
    ) -> Option<(f64, u64, Option<f64>, Option<f64>)> {
        let caches_cell = self.pass_caches?;
        let is_vertical = if crit_rect.left_col == crit_rect.right_col
            && target_rect.left_col == target_rect.right_col
            && crit_rect.row_span() == target_rect.row_span()
        {
            true
        } else if crit_rect.top_row == crit_rect.bottom_row
            && target_rect.top_row == target_rect.bottom_row
            && crit_rect.col_span() == target_rect.col_span()
        {
            false
        } else {
            return None;
        };
        let crit_sheet = self.wb.sheet(crit_sid)?;
        let target_sheet = self.wb.sheet(target_sid)?;
        let c_flags = self.area_scan_flags(&SheetTarget::Local(crit_sid), crit_sheet, crit_rect);
        let t_flags =
            self.area_scan_flags(&SheetTarget::Local(target_sid), target_sheet, target_rect);
        if c_flags.check_active || t_flags.check_active {
            return None;
        }
        let crit_write_gen = self
            .overlay_index
            .map_or(0, |idx| idx.axis_write_gen(crit_sid, crit_rect, is_vertical));
        let target_write_gen = self
            .overlay_index
            .map_or(0, |idx| idx.axis_write_gen(target_sid, target_rect, is_vertical));
        let cache_key = (crit_sid, crit_rect, target_sid, target_rect);

        let eval_entry = |entry: &CachedSortedAggPair| -> (f64, u64, Option<f64>, Option<f64>) {
            let n = entry.keys.len();
            let lo = match low_bound {
                None => 0,
                Some((v, true)) => entry
                    .keys
                    .partition_point(|&k| excel_float_cmp(k, v) == std::cmp::Ordering::Less),
                Some((v, false)) => entry
                    .keys
                    .partition_point(|&k| excel_float_cmp(k, v) != std::cmp::Ordering::Greater),
            };
            let hi = match high_bound {
                None => n,
                Some((v, true)) => entry
                    .keys
                    .partition_point(|&k| excel_float_cmp(k, v) != std::cmp::Ordering::Greater),
                Some((v, false)) => entry
                    .keys
                    .partition_point(|&k| excel_float_cmp(k, v) == std::cmp::Ordering::Less),
            };
            if lo >= hi {
                return (0.0, 0, None, None);
            }
            let count = (hi - lo) as u64;
            let sum = if lo == 0 {
                entry.prefix_sum[hi]
            } else if hi == n {
                entry.suffix_sum[lo]
            } else {
                // Sum strictly inside `[lo, hi)` via 64-element blocks + edge tails so excluded
                // values outside `[lo, hi)` never cause catastrophic cancellation or `Inf - Inf`.
                let mut acc = 0.0f64;
                let first_block = lo.div_ceil(AGG_PAIR_BLOCK_SIZE);
                let last_block = hi / AGG_PAIR_BLOCK_SIZE;
                if first_block >= last_block {
                    for &v in &entry.values[lo..hi] {
                        acc = excel_snap_add(acc, v);
                    }
                } else {
                    let head_end = first_block * AGG_PAIR_BLOCK_SIZE;
                    for &v in &entry.values[lo..head_end] {
                        acc = excel_snap_add(acc, v);
                    }
                    for &bs in &entry.block_sums[first_block..last_block] {
                        acc = excel_snap_add(acc, bs);
                    }
                    let tail_start = last_block * AGG_PAIR_BLOCK_SIZE;
                    for &v in &entry.values[tail_start..hi] {
                        acc = excel_snap_add(acc, v);
                    }
                }
                acc
            };
            let (min_opt, max_opt) = if lo == 0 {
                (Some(entry.prefix_min[hi - 1]), Some(entry.prefix_max[hi - 1]))
            } else if hi == n {
                (Some(entry.suffix_min[lo]), Some(entry.suffix_max[lo]))
            } else {
                // Bounded two-sided queries leave min/max as None so MINIFS/MAXIFS fall back to direct scan.
                (None, None)
            };
            (sum, count, min_opt, max_opt)
        };

        {
            let caches = caches_cell.borrow();
            if let Some(entry) = caches.sorted_agg_pair.get(&cache_key) {
                if entry.crit_write_gen == crit_write_gen
                    && entry.target_write_gen == target_write_gen
                {
                    if self.track_uneval_reads && entry.has_formula_or_spill {
                        return None;
                    }
                    return Some(eval_entry(entry));
                }
            }
        }

        // Build once for this `(crit_rect, target_rect)` pair.
        let strings = &self.wb.strings;
        let has_unattached = self.graph.has_unattached_formulas();
        let has_spills = self.graph.has_any_spills();
        let mut has_formula_or_spill = false;
        if self.graph.has_any_circular_spills() {
            self.graph
                .for_each_circular_spill_in_rect(crit_sheet, crit_rect, |_, _| {
                    has_formula_or_spill = true;
                });
            self.graph
                .for_each_circular_spill_in_rect(target_sheet, target_rect, |_, _| {
                    has_formula_or_spill = true;
                });
        }

        let collect_num_map = |sid: SheetId,
                               sheet: &rspreadsheet_model::SheetStore,
                               rect: VisualRect,
                               flags: AreaScanFlags,
                               has_fs: &mut bool,
                               has_err: &mut bool|
         -> CoordHashMap<u32, f64> {
            let mut map: CoordHashMap<u32, f64> = CoordHashMap::default();
            let mut cycle_hit = None;
            if !flags.check_overlay {
                self.for_each_sheet_cell_in_rect(sheet, rect, |vr, vc, rid, cid, view| {
                    if !*has_fs {
                        let coord = CellCoord::new(sid, rid, cid);
                        if view.formula.is_some()
                            || (has_unattached && self.graph.has_formula_coord(coord))
                            || (has_spills
                                && self.graph.effective_spill_owner_coord(self.wb, coord).is_some())
                        {
                            *has_fs = true;
                        }
                    }
                    match self.resolve_visited_value(
                        flags,
                        rid,
                        cid,
                        &view.value,
                        strings,
                        &mut cycle_hit,
                    ) {
                        EvalScalar::Number(n) => {
                            let off = if is_vertical {
                                vr - rect.top_row
                            } else {
                                vc - rect.left_col
                            };
                            map.insert(off, if n == 0.0 { 0.0 } else { n });
                        }
                        EvalScalar::Error(_) => *has_err = true,
                        _ => {}
                    }
                });
            } else {
                let mut overrides: CoordHashMap<u32, EvalScalar> = CoordHashMap::default();
                self.for_each_overlay_in_rect(sid, sheet, rect, |_coord, vr, vc, ov| {
                    let off = if is_vertical {
                        vr - rect.top_row
                    } else {
                        vc - rect.left_col
                    };
                    overrides.insert(off, ov.clone());
                });
                if !overrides.is_empty() {
                    *has_fs = true;
                }
                let mut seen: CoordHashSet<u32> = CoordHashSet::default();
                self.for_each_sheet_cell_in_rect(sheet, rect, |vr, vc, rid, cid, view| {
                    if !*has_fs {
                        let coord = CellCoord::new(sid, rid, cid);
                        if view.formula.is_some()
                            || (has_unattached && self.graph.has_formula_coord(coord))
                            || (has_spills
                                && self.graph.effective_spill_owner_coord(self.wb, coord).is_some())
                        {
                            *has_fs = true;
                        }
                    }
                    let off = if is_vertical {
                        vr - rect.top_row
                    } else {
                        vc - rect.left_col
                    };
                    seen.insert(off);
                    let sc = if let Some(ov) = overrides.get(&off) {
                        ov.clone()
                    } else {
                        self.resolve_visited_value(
                            AreaScanFlags {
                                check_overlay: false,
                                ..flags
                            },
                            rid,
                            cid,
                            &view.value,
                            strings,
                            &mut cycle_hit,
                        )
                    };
                    match sc {
                        EvalScalar::Number(n) => {
                            map.insert(off, if n == 0.0 { 0.0 } else { n });
                        }
                        EvalScalar::Error(_) => *has_err = true,
                        _ => {}
                    }
                });
                for (off, ov) in overrides {
                    if seen.insert(off) {
                        match ov {
                            EvalScalar::Number(n) => {
                                map.insert(off, if n == 0.0 { 0.0 } else { n });
                            }
                            EvalScalar::Error(_) => *has_err = true,
                            _ => {}
                        }
                    }
                }
            }
            if let Some(ch) = cycle_hit {
                self.record_cycle_hit(ch);
            }
            map
        };

        let mut crit_has_err = false;
        let mut target_has_err = false;
        let crit_nums = collect_num_map(
            crit_sid,
            crit_sheet,
            crit_rect,
            c_flags,
            &mut has_formula_or_spill,
            &mut crit_has_err,
        );
        let target_nums = collect_num_map(
            target_sid,
            target_sheet,
            target_rect,
            t_flags,
            &mut has_formula_or_spill,
            &mut target_has_err,
        );
        let _ = crit_has_err;
        if target_has_err {
            return None;
        }

        let mut pairs: Vec<(f64, f64)> = Vec::with_capacity(crit_nums.len().min(target_nums.len()));
        for (off, k) in crit_nums {
            if let Some(&v) = target_nums.get(&off) {
                pairs.push((k, v));
            }
        }
        pairs.sort_by(|a, b| excel_float_cmp(a.0, b.0));

        let n = pairs.len();
        let mut keys = Vec::with_capacity(n);
        let mut values = Vec::with_capacity(n);
        let mut prefix_sum = Vec::with_capacity(n + 1);
        let mut prefix_min = Vec::with_capacity(n);
        let mut prefix_max = Vec::with_capacity(n);
        prefix_sum.push(0.0);
        let mut acc_sum = 0.0f64;
        let mut cur_min = f64::INFINITY;
        let mut cur_max = f64::NEG_INFINITY;
        for &(k, v) in &pairs {
            keys.push(k);
            values.push(v);
            acc_sum = excel_snap_add(acc_sum, v);
            prefix_sum.push(acc_sum);
            if v < cur_min {
                cur_min = v;
            }
            if v > cur_max {
                cur_max = v;
            }
            prefix_min.push(cur_min);
            prefix_max.push(cur_max);
        }
        let mut suffix_sum = vec![0.0; n + 1];
        let mut suffix_min = vec![0.0; n];
        let mut suffix_max = vec![0.0; n];
        let mut s_sum = 0.0f64;
        let mut s_min = f64::INFINITY;
        let mut s_max = f64::NEG_INFINITY;
        for i in (0..n).rev() {
            let v = values[i];
            s_sum = excel_snap_add(s_sum, v);
            suffix_sum[i] = s_sum;
            if v < s_min {
                s_min = v;
            }
            if v > s_max {
                s_max = v;
            }
            suffix_min[i] = s_min;
            suffix_max[i] = s_max;
        }
        let mut block_sums = Vec::with_capacity(n.div_ceil(AGG_PAIR_BLOCK_SIZE));
        for chunk in values.chunks(AGG_PAIR_BLOCK_SIZE) {
            let mut bsum = 0.0f64;
            for &v in chunk {
                bsum = excel_snap_add(bsum, v);
            }
            block_sums.push(bsum);
        }

        let built = CachedSortedAggPair {
            crit_write_gen,
            target_write_gen,
            keys,
            values,
            prefix_sum,
            suffix_sum,
            block_sums,
            prefix_min,
            suffix_min,
            prefix_max,
            suffix_max,
            has_formula_or_spill,
        };
        let res = eval_entry(&built);
        if !(self.track_uneval_reads && has_formula_or_spill) {
            caches_cell
                .borrow_mut()
                .sorted_agg_pair
                .insert(cache_key, built);
        }
        Some(res)
    }

    pub(crate) fn cached_defined_name_ast(
        &self,
        scope_sheet: SheetId,
        canonical_name: &str,
        formula_str: &str,
    ) -> Option<Arc<ExprAst>> {
        self.graph
            .cached_defined_name_ast(self.wb, scope_sheet, canonical_name, formula_str)
    }

    /// Visits populated cells in `rect` on `sheet`, using adaptive strip-mining on sparse mega-ranges
    /// (`1,048,576` rows with `65..4,096` populated rows) and a single-lookup `DenseNumericRow` fast-path
    /// on dense numeric columns so `=SUM(A:A)` stays fast without redundant lookups.
    #[inline]
    pub fn for_each_sheet_cell_in_rect<F>(&self, sheet: &SheetStore, rect: VisualRect, mut f: F)
    where
        F: FnMut(u32, u32, RowId, ColId, CellView),
    {
        self.for_each_sheet_cell_in_rect_dyn(sheet, rect, &mut f);
    }

    #[inline(never)]
    fn for_each_sheet_cell_in_rect_dyn(
        &self,
        sheet: &SheetStore,
        rect: VisualRect,
        f: &mut dyn FnMut(u32, u32, RowId, ColId, CellView),
    ) {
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
        let mut active_in_rect = false;
        if is_local_sheet {
            for &ac in self.active_cells {
                if ac.sheet == sheet.id {
                    let direct_in_rect = sheet
                        .rows
                        .index_of(ac.row)
                        .zip(sheet.cols.index_of(ac.col))
                        .is_some_and(|(vr, vc)| rect.contains(vr, vc));
                    if direct_in_rect || self.graph.active_cell_spills_into_rect(sheet, ac, rect) {
                        active_in_rect = true;
                        self.record_cycle_hit(ac);
                    }
                }
            }
            if self.graph.has_any_circular_spills() {
                self.graph
                    .for_each_circular_spill_in_rect(sheet, rect, |_gc, owner| {
                        if self.is_active_cell(owner) {
                            active_in_rect = true;
                            self.record_cycle_hit(owner);
                        } else {
                            self.record_unevaluated_formula_read(owner);
                        }
                    });
            }
        }
        let observe_reads = self.track_uneval_reads || self.queued_cells.is_some();
        let need_observe = is_local_sheet && (active_in_rect || observe_reads);
        let has_unattached = need_observe && self.graph.has_unattached_formulas();
        let has_spills = need_observe && self.graph.has_any_spills();
        let mut observe_and_call = |vr: u32, vc: u32, rid: RowId, cid: ColId, view: CellView| {
            if need_observe {
                let coord = CellCoord::new(sheet.id, rid, cid);
                if active_in_rect {
                    if let Some(hit) = self.active_cycle_owner_of(coord) {
                        self.record_cycle_hit(hit);
                        f(vr, vc, rid, cid, view);
                        return;
                    }
                }
                if observe_reads {
                    if view.formula.is_some()
                        || (has_unattached && self.graph.has_formula_coord(coord))
                    {
                        self.record_unevaluated_formula_read(coord);
                    } else if has_spills {
                        if let Some(owner) = self.graph.effective_spill_owner_coord(self.wb, coord)
                        {
                            self.record_unevaluated_formula_read(owner);
                        }
                    }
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
                        let off = if let Some(base) = dense.contiguous_base() {
                            target_cid
                                .0
                                .checked_sub(base)
                                .and_then(|d| usize::try_from(d).ok())
                                .filter(|&rel| rel < dense.len())
                        } else {
                            let cids = dense.col_ids();
                            if cids.as_ptr() != cached_ptr || cids.len() != cached_len {
                                cached_ptr = cids.as_ptr();
                                cached_len = cids.len();
                                cached_off = cids.iter().position(|&c| c == target_cid);
                            }
                            cached_off
                        };
                        if let Some(off) = off {
                            if dense.is_valid_at(off) {
                                observe_and_call(
                                    v_row,
                                    c_start,
                                    rid,
                                    target_cid,
                                    CellView {
                                        value: CellValue::Number(dense.values()[off]),
                                        formula: None,
                                        style: dense.style_at(off),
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
            BoundSheet::External(name) => {
                if let Some(res) = self.resolver {
                    if res.resolve_sheet(name).is_some() {
                        Some(SheetTarget::External(name.clone()))
                    } else {
                        self.external_cache_miss.set(true);
                        None
                    }
                } else {
                    self.external_cache_miss.set(true);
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
                return self.read_live_cell(sheet, CellCoord::new(sid, rid, cid));
            }
            return EvalScalar::Empty;
        }
        EvalScalar::from_cell_value(&sheet.get_value_at(visual_row, visual_col), strings)
    }

    /// Reads a cell of a local sheet, noting that this formula did.
    fn read_live_cell(&self, sheet: &SheetStore, coord: CellCoord) -> EvalScalar {
        if !self.active_cells.is_empty() {
            if let Some(hit) = self.active_cycle_owner_of(coord) {
                self.record_cycle_hit(hit);
                return EvalScalar::Error(CellError::Calc);
            }
        }
        let observe_reads = self.track_uneval_reads || self.queued_cells.is_some();
        let cell_view = if !self.overlay_values.is_empty() {
            if let Some(ov) = self.overlay_values.get(&coord) {
                if observe_reads {
                    if sheet.get_formula(coord.row, coord.col).is_some()
                        || (self.graph.has_unattached_formulas()
                            && self.graph.has_formula_coord(coord))
                    {
                        self.record_unevaluated_formula_read(coord);
                    } else if self.graph.has_any_spills() {
                        if let Some(owner) =
                            self.graph.effective_spill_owner_coord(self.wb, coord)
                        {
                            self.record_unevaluated_formula_read(owner);
                        }
                    }
                }
                return ov.clone();
            }
            sheet.get_cell(coord.row, coord.col)
        } else {
            sheet.get_cell(coord.row, coord.col)
        };
        if observe_reads {
            if cell_view.formula.is_some()
                || (self.graph.has_unattached_formulas()
                    && self.graph.has_formula_coord(coord))
            {
                self.record_unevaluated_formula_read(coord);
            } else if self.graph.has_any_spills() {
                if let Some(owner) = self.graph.effective_spill_owner_coord(self.wb, coord)
                {
                    self.record_unevaluated_formula_read(owner);
                }
            }
        }
        EvalScalar::from_cell_value(&cell_view.value, &self.wb.strings)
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
                if !self.active_cells.is_empty() {
                    if let Some(hit) = self.active_cycle_owner_of(coord) {
                        self.record_cycle_hit(hit);
                        return (EvalScalar::Error(CellError::Calc), Some(hit));
                    }
                }
                let observe_reads = self.track_uneval_reads || self.queued_cells.is_some();
                if !self.overlay_values.is_empty() {
                    if let Some(ov) = self.overlay_values.get(&coord) {
                        if observe_reads {
                            if sheet.get_formula(rid, cid).is_some()
                                || (self.graph.has_unattached_formulas()
                                    && self.graph.has_formula_coord(coord))
                            {
                                self.record_unevaluated_formula_read(coord);
                            } else if self.graph.has_any_spills() {
                                if let Some(owner) =
                                    self.graph.effective_spill_owner_coord(self.wb, coord)
                                {
                                    self.record_unevaluated_formula_read(owner);
                                }
                            }
                        }
                        return (ov.clone(), None);
                    }
                }
                let cell_view = sheet.get_cell(rid, cid);
                if observe_reads {
                    if cell_view.formula.is_some()
                        || (self.graph.has_unattached_formulas()
                            && self.graph.has_formula_coord(coord))
                    {
                        self.record_unevaluated_formula_read(coord);
                    } else if self.graph.has_any_spills() {
                        if let Some(owner) = self.graph.effective_spill_owner_coord(self.wb, coord)
                        {
                            self.record_unevaluated_formula_read(owner);
                        }
                    }
                }
                return (EvalScalar::from_cell_value(&cell_view.value, strings), None);
            }
            return (EvalScalar::Empty, None);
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

    /// The values of a one-row or one-column range that a lookup searches one by one, shared by the
    /// formulas of a pass. `blank_after` adds one blank that stands for the cells below the used area.
    pub(crate) fn searched_values(
        &mut self,
        target: &SheetTarget,
        rect: VisualRect,
        blank_after: bool,
    ) -> Result<Arc<Vec<EvalScalar>>, CellError> {
        let is_vertical = rect.left_col == rect.right_col;
        let mut shared = None;
        if let (SheetTarget::Local(sid), Some(caches), Some(overlay)) =
            (target, self.pass_caches, self.overlay_index)
        {
            if let Some(sheet) = self.wb.sheet(*sid) {
                let flags = self.area_scan_flags(target, sheet, rect);
                if !flags.check_active
                    && !self.graph.has_any_spills()
                    && !self.graph.has_any_circular_spills()
                {
                    self.record_formula_reads_in_rect(sheet, rect);
                    let write_gen = overlay.axis_write_gen(*sid, rect, is_vertical);
                    let known = caches.borrow().searched.iter().find_map(|s| {
                        (s.sheet == *sid && s.rect == rect && s.blank_after == blank_after && s.write_gen == write_gen)
                            .then(|| Arc::clone(&s.values))
                    });
                    if let Some(values) = known {
                        return Ok(values);
                    }
                    shared = Some((*sid, caches, write_gen));
                }
            }
        }
        let area = ResolvedArea {
            target: target.clone(),
            rect,
            whole_row_span: false,
            whole_col_span: false,
        };
        let mut values = self.materialize_area(&area)?.values;
        if blank_after {
            values.push(EvalScalar::Empty);
        }
        let values = Arc::new(values);
        if let Some((sheet, caches, write_gen)) = shared {
            let searched = &mut caches.borrow_mut().searched;
            searched.retain(|s| s.sheet != sheet || s.rect != rect || s.blank_after != blank_after);
            if searched.len() >= MAX_SEARCHED_RANGES {
                searched.remove(0);
            }
            searched.push(SearchedRange {
                sheet,
                rect,
                blank_after,
                write_gen,
                values: Arc::clone(&values),
            });
        }
        Ok(values)
    }

    /// Materializes a [`ResolvedArea`] into a dense [`Array2D`].
    pub fn materialize_area(&mut self, area: &ResolvedArea) -> Result<Array2D, CellError> {
        let Some((sheet, strings)) = self.resolve_target_sheet(&area.target) else {
            return Err(CellError::Ref);
        };
        let rect = self.effective_materialized_rect(area).ok_or(CellError::Ref)?;
        let rows = (rect.row_span() as usize).max(1);
        let cols = (rect.col_span() as usize).max(1);
        if rows.saturating_mul(cols) > MAX_ARRAY_CELLS {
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
                self.for_each_overlay_in_rect(sid, sheet, rect, |coord, vr, vc, ov| {
                    if self.active_cycle_owner_of(coord).is_none() {
                        arr.set(
                            (vr - rect.top_row) as usize,
                            (vc - rect.left_col) as usize,
                            ov.clone(),
                        );
                    }
                });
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
                } else if self.legacy_implicit_intersection {
                    let sc = self.implicit_intersect_area(area);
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
            // A formula without dynamic-array metadata shows the first value of an array.
            EvalValue::Array(arr) if self.legacy_implicit_intersection && !arr.is_single() => {
                EvalValue::Scalar(arr.get(0, 0).clone())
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

    /// Performs Excel `@` implicit intersection on a worksheet [`ResolvedArea`] (same-sheet and
    /// cross-sheet, e.g. `=@Sheet2!D1:D5` on `Sheet1!C3` resolves to `Sheet2!D3`).
    pub fn implicit_intersect_area(&mut self, area: &ResolvedArea) -> EvalScalar {
        match self.implicit_intersection_of(area) {
            Some((vr, vc)) => self.read_cell_at(&area.target, vr, vc),
            None => EvalScalar::Error(CellError::Value),
        }
    }

    /// `@reference`, still a reference, so that `OFFSET(@A:A,1,0)` and `FORMULATEXT(@A:A)` work.
    pub(crate) fn implicit_intersection(&self, reference: &ResolvedRef) -> EvalValue {
        let [area] = reference.areas.as_slice() else {
            return EvalValue::error(CellError::Value);
        };
        let Some((vr, vc)) = self.implicit_intersection_of(area) else {
            return EvalValue::error(CellError::Value);
        };
        let cell = VisualRect::normalized(vr, vc, vr, vc);
        EvalValue::Reference(ResolvedRef::single(area.target.clone(), cell, false, false))
    }

    /// Row and column of the one cell `@area` stands for.
    fn implicit_intersection_of(&self, area: &ResolvedArea) -> Option<(u32, u32)> {
        let rect = area.rect;
        if rect.is_single_cell() {
            return Some((rect.top_row, rect.left_col));
        }
        let sheet = self.wb.sheet(self.caller.sheet)?;
        if rect.left_col == rect.right_col {
            let vr = sheet.rows.index_of(self.caller.row)?;
            (rect.top_row..=rect.bottom_row).contains(&vr).then_some((vr, rect.left_col))
        } else if rect.top_row == rect.bottom_row {
            let vc = sheet.cols.index_of(self.caller.col)?;
            (rect.left_col..=rect.right_col).contains(&vc).then_some((rect.top_row, vc))
        } else {
            None
        }
    }

    /// Calculates an expression of single cells, constants, operators and everyday
    /// functions directly. Anything
    /// else, or any value that needs care, gives `None`, and [`Self::eval_expr`] starts over.
    pub(crate) fn eval_simple(
        &mut self,
        owner_sheet: SheetId,
        ast: &ExprAst,
        depth: u32,
    ) -> Option<EvalScalar> {
        if depth > MAX_SIMPLE_DEPTH {
            return None;
        }
        match ast {
            ExprAst::Literal(value) if !value.is_empty() => {
                Some(EvalScalar::from_cell_value(value, &self.wb.strings))
            }
            ExprAst::TextLiteral(text) => Some(EvalScalar::Text(Arc::from(text.as_ref()))),
            ExprAst::CellRef(cell) if !cell.spill_range => {
                let sheet_id = match cell.sheet {
                    BoundSheet::Current => owner_sheet,
                    BoundSheet::Local(id) => id,
                    _ => return None,
                };
                let (BoundAxis::Live { id: row, .. }, BoundAxis::Live { id: col, .. }) =
                    (&cell.row, &cell.col)
                else {
                    return None;
                };
                let wb = self.wb;
                let sheet = wb.sheet(sheet_id)?;
                if !sheet.rows.contains(*row) || !sheet.cols.contains(*col) {
                    return None;
                }
                Some(self.read_live_cell(sheet, CellCoord::new(sheet_id, *row, *col)))
            }
            ExprAst::UnaryOp { op: UnaryOp::Minus, expr } => {
                match self.eval_simple(owner_sheet, expr, depth + 1)? {
                    EvalScalar::Number(n) => Some(EvalScalar::from_f64(-n)),
                    _ => None,
                }
            }
            ExprAst::BinaryOp { op, lhs, rhs } => {
                if matches!(op, BinaryOp::Range | BinaryOp::Intersect | BinaryOp::Union) {
                    return None;
                }
                let a = self.eval_simple(owner_sheet, lhs, depth + 1)?;
                let b = self.eval_simple(owner_sheet, rhs, depth + 1)?;
                Some(eval_scalar_binary_op(*op, &a, &b, self.wb.date_system_1904, self.culture))
            }
            ExprAst::FuncCall { func: BuiltinOrLambda::Named(name), args } => {
                let logical = matches!(name.as_ref(), "IF" | "AND" | "OR");
                if !(logical || reads_plain_values(name)) || self.graph.has_custom_function(name) {
                    return None;
                }
                if name.as_ref() == "IF" {
                    let (true, Some(cond)) = (matches!(args.len(), 2 | 3), args.first()) else {
                        return None;
                    };
                    let branch = match self.eval_simple(owner_sheet, cond, depth + 1)? {
                        EvalScalar::Bool(is_true) => args.get(if is_true { 1 } else { 2 }),
                        _ => return None,
                    };
                    let Some(branch) = branch else {
                        return Some(EvalScalar::Bool(false));
                    };
                    return self.eval_simple(owner_sheet, branch, depth + 1);
                }
                let mut values = Vec::with_capacity(args.len());
                for arg in args {
                    let value = self.eval_simple(owner_sheet, arg, depth + 1)?;
                    let plain = match value {
                        EvalScalar::Bool(_) => logical,
                        EvalScalar::Number(_) | EvalScalar::Text(_) => !logical,
                        _ => false,
                    };
                    if !plain {
                        return None;
                    }
                    values.push(EvalValue::Scalar(value));
                }
                match functions::eval_eager_builtin(self, owner_sheet, name, &values) {
                    EvalValue::Scalar(result) => Some(result),
                    _ => None,
                }
            }
            _ => None,
        }
    }

    /// Evaluates `ast` anchored on `owner_sheet` with lexical `env` using an explicit heap-stack VM
    /// (`O(1)` call-stack frames for arbitrarily deep `UnaryOp`, `BinaryOp`, `IF`, `IFS`, `SWITCH`,
    /// `CHOOSE`, `IFERROR`, `IFNA`, `LET`, and eager `FuncCall` trees, and tiny `< 160 B` frames for
    /// recursive `LAMBDA` closures and higher-order `MAP`/`REDUCE`/`SCAN`/`BYROW`/`BYCOL`/`MAKEARRAY`).
    pub fn eval_expr(&mut self, owner_sheet: SheetId, ast: &ExprAst, env: &LexicalEnv) -> EvalValue {
        if self.depth >= MAX_EVAL_DEPTH {
            return EvalValue::error(CellError::Calc);
        }
        // Zero-allocation fast path for leaf ASTs (common in simple cell links and range-typed Defined Names).
        match ast {
            ExprAst::OmittedArg => return EvalValue::Omitted,
            ExprAst::Literal(cv) => {
                return EvalValue::Scalar(EvalScalar::from_cell_value(cv, &self.wb.strings));
            }
            ExprAst::TextLiteral(s) => {
                return EvalValue::Scalar(EvalScalar::Text(Arc::from(s.as_ref())));
            }
            ExprAst::CellRef(cr) => {
                return self.eval_cell_ref(owner_sheet, &cr.sheet, &cr.row, &cr.col, cr.spill_range);
            }
            ExprAst::RangeRef(rr) => {
                return self.eval_range_ref(
                    owner_sheet,
                    &rr.sheet,
                    &rr.r1,
                    &rr.c1,
                    &rr.r2,
                    &rr.c2,
                    &rr.row_witness,
                    &rr.col_witness,
                );
            }
            ExprAst::StructuredRef(sr) => {
                return match crate::ast::resolve_structured_ref_rect(
                    self.wb,
                    self.caller,
                    &sr.table_name,
                    sr.table_sheet,
                    sr.table_id,
                    sr.item_spec,
                    sr.col_start_name.as_deref(),
                    sr.col_start_id,
                    sr.col_end_name.as_deref(),
                    sr.col_end_id,
                ) {
                    Ok((sid, rect)) => EvalValue::Reference(ResolvedRef::single(
                        SheetTarget::Local(sid),
                        rect,
                        false,
                        false,
                    )),
                    Err(err) => EvalValue::error(err),
                };
            }
            _ => {}
        }

        let mut vals = self.vm_vals_pool.pop().unwrap_or_else(|| Vec::with_capacity(8));
        vals.clear();
        let mut vm = EvalVm::with_vals(owner_sheet, ast, env, vals);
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
        let result = vm
            .vals
            .pop()
            .unwrap_or_else(|| EvalValue::error(CellError::Calc));
        vm.vals.clear();
        if self.vm_vals_pool.len() < 16 {
            self.vm_vals_pool.push(vm.vals);
        }
        result
    }

    #[inline(never)]
    fn drive_vm<'b>(&mut self, vm: &mut EvalVm<'b>) -> VmStep {
        while let Some(task) = vm.tasks.pop() {
            match task {
                VmTask::PopDepth => {
                    self.depth = self.depth.saturating_sub(1);
                }
                VmTask::SetLegacyImplicit(val) => {
                    self.legacy_implicit_intersection = val;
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
                    match upper.as_ref() {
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
                                upper: upper.into_owned(),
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
                                sheet,
                                Cow::Owned(eta_upper),
                                args,
                                env,
                                vm,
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
                                sheet,
                                Cow::Owned(eta_upper),
                                args,
                                env,
                                vm,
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
                            let upper = ascii_upper_cow(raw_name);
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
                            !self.legacy_implicit_intersection
                                && rref.areas.len() == 1
                                && !rref.areas[0].rect.is_single_cell()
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
                            !self.legacy_implicit_intersection
                                && rref.areas.len() == 1
                                && !rref.areas[0].rect.is_single_cell()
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
                    let is_multi = match &cond_val {
                        EvalValue::Array(arr) => !arr.is_single(),
                        EvalValue::Reference(rref) => {
                            !self.legacy_implicit_intersection
                                && rref.areas.len() == 1
                                && !rref.areas[0].rect.is_single_cell()
                        }
                        _ => false,
                    };
                    if is_multi {
                        match self.to_array(&cond_val) {
                            Err(e) => vm.vals.push(EvalValue::error(e)),
                            Ok(first_cond) => {
                                let remaining_count = args.len() - (pair_offset + 1);
                                vm.tasks.push(VmTask::IfsMultiCombine {
                                    first_cond,
                                    remaining_count,
                                });
                                for idx in (pair_offset + 1..args.len()).rev() {
                                    if idx % 2 == 1 {
                                        vm.tasks.push(VmTask::CoerceOmittedToZero);
                                    }
                                    vm.tasks.push(VmTask::Eval {
                                        sheet,
                                        ast: &args[idx],
                                        env: Arc::clone(&env),
                                    });
                                }
                            }
                        }
                        continue;
                    }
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
                VmTask::IfsMultiCombine {
                    first_cond,
                    remaining_count,
                } => {
                    let split_at = vm.vals.len() - remaining_count;
                    let tail = vm.vals.split_off(split_at);
                    let res = self.combine_multi_ifs(first_cond, &tail);
                    vm.vals.push(res);
                }
                VmTask::SwitchAfterTarget { sheet, args, env } => {
                    let target_val = vm.vals.pop().expect("SWITCH target");
                    let has_default = (args.len() - 1) % 2 == 1;
                    let pairs_end = if has_default {
                        args.len() - 1
                    } else {
                        args.len()
                    };
                    let is_multi = match &target_val {
                        EvalValue::Array(arr) => !arr.is_single(),
                        EvalValue::Reference(rref) => {
                            !self.legacy_implicit_intersection
                                && rref.areas.len() == 1
                                && !rref.areas[0].rect.is_single_cell()
                        }
                        _ => false,
                    };
                    if is_multi {
                        match self.to_array(&target_val) {
                            Err(e) => vm.vals.push(EvalValue::error(e)),
                            Ok(target_arr) => {
                                let remaining_count = args.len() - 1;
                                vm.tasks.push(VmTask::SwitchMultiCombine {
                                    target_arr,
                                    first_case: None,
                                    remaining_count,
                                });
                                for idx in (1..args.len()).rev() {
                                    let is_result_slot = (idx < pairs_end && idx % 2 == 0)
                                        || (has_default && idx == pairs_end);
                                    if is_result_slot {
                                        vm.tasks.push(VmTask::CoerceOmittedToZero);
                                    }
                                    vm.tasks.push(VmTask::Eval {
                                        sheet,
                                        ast: &args[idx],
                                        env: Arc::clone(&env),
                                    });
                                }
                            }
                        }
                        continue;
                    }
                    let target_sc = self.to_scalar(&target_val);
                    if let Some(e) = target_sc.as_error() {
                        vm.vals.push(EvalValue::error(e));
                        continue;
                    }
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
                    let is_multi = match &case_val {
                        EvalValue::Array(arr) => !arr.is_single(),
                        EvalValue::Reference(rref) => {
                            !self.legacy_implicit_intersection
                                && rref.areas.len() == 1
                                && !rref.areas[0].rect.is_single_cell()
                        }
                        _ => false,
                    };
                    if is_multi {
                        match self.to_array(&case_val) {
                            Err(e) => vm.vals.push(EvalValue::error(e)),
                            Ok(case_arr) => {
                                let start_idx = state.case_idx + 1;
                                let remaining_count = state.args.len() - start_idx;
                                vm.tasks.push(VmTask::SwitchMultiCombine {
                                    target_arr: Array2D::single(state.target_sc),
                                    first_case: Some(case_arr),
                                    remaining_count,
                                });
                                for idx in (start_idx..state.args.len()).rev() {
                                    let is_result_slot = (idx < state.pairs_end && idx % 2 == 0)
                                        || (state.has_default && idx == state.pairs_end);
                                    if is_result_slot {
                                        vm.tasks.push(VmTask::CoerceOmittedToZero);
                                    }
                                    vm.tasks.push(VmTask::Eval {
                                        sheet: state.sheet,
                                        ast: &state.args[idx],
                                        env: Arc::clone(&state.env),
                                    });
                                }
                            }
                        }
                        continue;
                    }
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
                VmTask::SwitchMultiCombine {
                    target_arr,
                    first_case,
                    remaining_count,
                } => {
                    let split_at = vm.vals.len() - remaining_count;
                    let tail = vm.vals.split_off(split_at);
                    let res = self.combine_multi_switch(target_arr, first_case, &tail);
                    vm.vals.push(res);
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
                    ExprAst::CellRef(cr) => {
                        let v = self.eval_cell_ref(sheet, &cr.sheet, &cr.row, &cr.col, cr.spill_range);
                        vm.vals.push(v);
                    }
                    ExprAst::RangeRef(rr) => {
                        let v = self.eval_range_ref(
                            sheet,
                            &rr.sheet,
                            &rr.r1,
                            &rr.c1,
                            &rr.r2,
                            &rr.c2,
                            &rr.row_witness,
                            &rr.col_witness,
                        );
                        vm.vals.push(v);
                    }
                    ExprAst::StructuredRef(sr) => {
                        let v = match crate::ast::resolve_structured_ref_rect(
                            self.wb,
                            self.caller,
                            &sr.table_name,
                            sr.table_sheet,
                            sr.table_id,
                            sr.item_spec,
                            sr.col_start_name.as_deref(),
                            sr.col_start_id,
                            sr.col_end_name.as_deref(),
                            sr.col_end_id,
                        ) {
                            Ok((sid, rect)) => EvalValue::Reference(ResolvedRef::single(
                                SheetTarget::Local(sid),
                                rect,
                                false,
                                false,
                            )),
                            Err(err) => EvalValue::error(err),
                        };
                        vm.vals.push(v);
                    }
                    ExprAst::ExternalName {
                        sheet: ext_sheet,
                        name,
                    } => {
                        let resolved = match (ext_sheet, self.resolver) {
                            (BoundSheet::External(raw), Some(res)) => {
                                res.resolve_external_defined_name(raw, name).map(|f| (raw, f))
                            }
                            _ => None,
                        };
                        if let Some((raw, refers_to)) = resolved {
                            let cache_key = format!("\x1fEXT:{raw}!{name}");
                            if let Some(parsed) =
                                self.cached_defined_name_ast(sheet, &cache_key, &refers_to)
                            {
                                if self.depth >= MAX_EVAL_DEPTH {
                                    vm.vals.push(EvalValue::error(CellError::Calc));
                                    continue;
                                }
                                self.depth += 1;
                                vm.tasks.push(VmTask::PopDepth);
                                return VmStep::EvalDeferred(Box::new(DeferredAstCall {
                                    sheet,
                                    ast: parsed,
                                    env: Arc::clone(&self.empty_env),
                                }));
                            }
                        }
                        self.external_cache_miss.set(true);
                        vm.vals.push(EvalValue::error(CellError::Ref));
                    }
                    ExprAst::NameRef(name) => {
                        if !env.is_empty() {
                            let lower = name.to_lowercase();
                            if let Some(bound) = env.get(&lower) {
                                vm.vals.push(bound.clone());
                                continue;
                            }
                        }
                        if !self.wb.defined_names.is_empty() {
                            if let Some(def) = self.wb.defined_name(name, Some(sheet)) {
                                let scope_sheet = def.scope.unwrap_or(sheet);
                                if let Some(parsed) =
                                    self.cached_defined_name_ast(scope_sheet, &def.name, &def.formula)
                                {
                                    if self.depth >= MAX_EVAL_DEPTH {
                                        vm.vals.push(EvalValue::error(CellError::Calc));
                                        continue;
                                    }
                                    self.depth += 1;
                                    vm.tasks.push(VmTask::PopDepth);
                                    return VmStep::EvalDeferred(Box::new(DeferredAstCall {
                                        sheet: scope_sheet,
                                        ast: parsed,
                                        env: Arc::clone(&self.empty_env),
                                    }));
                                }
                                self.unparseable_dep_miss.set(true);
                                vm.vals.push(EvalValue::error(CellError::Name));
                                continue;
                            }
                        }
                        let upper = ascii_upper_cow(name);
                        if functions::is_known_builtin(&upper)
                            || self.graph.has_custom_function(&upper)
                        {
                            vm.vals.push(EvalValue::Callable(LambdaCallable::EtaBuiltin(
                                upper.into_owned(),
                            )));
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
                                if !env.is_empty() {
                                    let lower = raw_name.to_lowercase();
                                    // A variable that holds no function leaves the built-in of the same name
                                    // callable: `LET(sum, 5, SUM(sum, 1))`.
                                    let bound = env.get(&lower).filter(|b| {
                                        matches!(b, EvalValue::Callable(_))
                                            || !functions::is_known_builtin(&ascii_upper_cow(raw_name))
                                    });
                                    if let Some(bound) = bound {
                                        if let EvalValue::Callable(LambdaCallable::EtaBuiltin(
                                            ref eta_upper,
                                        )) = bound
                                        {
                                            self.schedule_named_builtin_or_custom_upper(
                                                sheet,
                                                Cow::Owned(eta_upper.clone()),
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
                                }
                                if !self.wb.defined_names.is_empty() {
                                    if let Some(def) = self.wb.defined_name(raw_name, Some(sheet)) {
                                        let scope_sheet = def.scope.unwrap_or(sheet);
                                        if let Some(parsed) = self.cached_defined_name_ast(
                                            scope_sheet,
                                            &def.name,
                                            &def.formula,
                                        ) {
                                            vm.tasks.push(VmTask::AfterDefinedNameCallee {
                                                sheet,
                                                raw_name: raw_name.as_ref(),
                                                args,
                                                env,
                                            });
                                            return VmStep::EvalDeferred(Box::new(
                                                DeferredAstCall {
                                                    sheet: scope_sheet,
                                                    ast: parsed,
                                                    env: Arc::clone(&self.empty_env),
                                                },
                                            ));
                                        }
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
            ascii_upper_cow(raw_name),
            args,
            env,
            vm,
        );
    }

    #[inline(never)]
    fn schedule_named_builtin_or_custom_upper<'b>(
        &mut self,
        sheet: SheetId,
        upper: Cow<'b, str>,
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
        match upper.as_ref() {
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

        let in_legacy = self.legacy_implicit_intersection;
        let upper_ref = upper.as_ref();
        let any_array_arg = in_legacy
            && (0..args.len()).any(|i| builtin_arg_forces_array_context(upper_ref, i));
        vm.tasks.push(VmTask::FinishEagerNamed {
            sheet,
            upper: upper.clone(),
            arity: args.len(),
        });
        for (idx, arg) in args.iter().enumerate().rev() {
            let relax_legacy = any_array_arg && builtin_arg_forces_array_context(&upper, idx);
            if relax_legacy {
                vm.tasks.push(VmTask::SetLegacyImplicit(true));
            }
            vm.tasks.push(VmTask::Eval {
                sheet,
                ast: arg,
                env: Arc::clone(&env),
            });
            if relax_legacy {
                vm.tasks.push(VmTask::SetLegacyImplicit(false));
            }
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
                !self.legacy_implicit_intersection
                    && rref.areas.len() == 1
                    && !rref.areas[0].rect.is_single_cell()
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
            let Some(slot) = usize::try_from(idx).ok().filter(|&u| u >= 1 && u < args.len()) else {
                vm.vals.push(EvalValue::error(CellError::Value));
                return;
            };
            vm.tasks.push(VmTask::CoerceOmittedToZero);
            vm.tasks.push(VmTask::Eval {
                sheet,
                ast: &args[slot],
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
            state.scan_pos += 1;
            // An index that picks nothing is an error in its own cell of the result only.
            let Some(slot) = sc
                .to_i64_trunc(date1904)
                .ok()
                .and_then(|i| usize::try_from(i).ok())
                .filter(|&u| u >= 1 && u < state.args.len())
            else {
                continue;
            };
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
                    Ok(i) => {
                        if let Some(slot) = usize::try_from(i)
                            .ok()
                            .filter(|&u| u >= 1 && u < state.args.len())
                        {
                            let opt_arr = state.cached[slot].as_ref().unwrap();
                            out.push(opt_arr.get_broadcast(r, c));
                        } else {
                            out.push(EvalScalar::Error(CellError::Value));
                        }
                    }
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
        let array_count = eval_args.len() - 1;
        let callable = match callable_for(&eval_args[array_count], array_count) {
            Ok(c) => c,
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        let mut sources = Vec::with_capacity(array_count);
        for arg in &eval_args[..array_count] {
            match LambdaSource::from_arg(self, arg) {
                Ok(source) => sources.push(source),
                Err(e) => {
                    vm.vals.push(EvalValue::error(e));
                    return None;
                }
            }
        }
        let (rows, cols) = (sources[0].rows(), sources[0].cols());
        if sources.iter().any(|s| s.rows() != rows || s.cols() != cols) {
            vm.vals.push(EvalValue::error(CellError::Value));
            return None;
        }
        let total = rows * cols;
        let call_args = vec![EvalValue::Omitted; sources.len()];
        let state = Box::new(MapVmState {
            callable,
            sources,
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
            state.out.push(single_result(self, &res));
        }
        while state.next_idx < state.total {
            let idx = state.next_idx;
            state.next_idx += 1;
            let r = idx / state.cols;
            let c = idx % state.cols;
            for (k, source) in state.sources.iter().enumerate() {
                state.call_args[k] = source.cell(r, c);
            }
            let task_mark = vm.tasks.len();
            if let Some(step) = self.prepare_callable_for_vm(&state.callable, &state.call_args, vm)
            {
                vm.tasks.insert(task_mark, VmTask::ContinueMap(state));
                return Some(step);
            }
            let res = vm.vals.pop().expect("immediate MAP callable result");
            state.out.push(single_result(self, &res));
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
        let source = match LambdaSource::from_arg(self, &eval_args[1]) {
            Ok(source) => source,
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        let callable = match callable_for(&eval_args[2], 2) {
            Ok(c) => c,
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        let has_init = !eval_args[0].is_omitted();
        let mut out = if is_scan {
            Vec::with_capacity(source.rows() * source.cols())
        } else {
            Vec::new()
        };
        let (acc, next_idx) = if has_init {
            (eval_args[0].clone(), 0usize)
        } else {
            let first = source.cell(0, 0);
            if is_scan {
                out.push(self.to_scalar(&first));
            }
            (first, 1usize)
        };
        let state = Box::new(ReduceScanVmState {
            callable,
            source,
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
                state.out.push(single_result(self, &state.acc));
            }
        }
        let cols = state.source.cols();
        while state.next_idx < state.source.rows() * cols {
            let item = state.source.cell(state.next_idx / cols, state.next_idx % cols);
            state.next_idx += 1;
            let call_pair = [state.acc.clone(), item];
            let task_mark = vm.tasks.len();
            if let Some(step) = self.prepare_callable_for_vm(&state.callable, &call_pair, vm) {
                vm.tasks
                    .insert(task_mark, VmTask::ContinueReduceScan(state));
                return Some(step);
            }
            let res = vm.vals.pop().expect("immediate REDUCE/SCAN callable result");
            state.acc = res;
            if state.is_scan {
                state.out.push(single_result(self, &state.acc));
            }
        }
        if state.is_scan {
            vm.vals.push(EvalValue::Array(Array2D::new(
                state.source.rows(),
                state.source.cols(),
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
            Ok(r) if r < 1 => {
                vm.vals.push(EvalValue::error(CellError::Value));
                return None;
            }
            Ok(r) => match usize::try_from(r) {
                Ok(u) => u,
                Err(_) => {
                    vm.vals.push(EvalValue::error(CellError::Num));
                    return None;
                }
            },
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        let cols = match self.to_scalar(&eval_args[1]).to_i64_trunc(date1904) {
            Ok(c) if c < 1 => {
                vm.vals.push(EvalValue::error(CellError::Value));
                return None;
            }
            Ok(c) => match usize::try_from(c) {
                Ok(u) => u,
                Err(_) => {
                    vm.vals.push(EvalValue::error(CellError::Num));
                    return None;
                }
            },
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        let Some(total) = rows.checked_mul(cols).filter(|&t| t <= 4_194_304) else {
            vm.vals.push(EvalValue::error(CellError::Num));
            return None;
        };
        let callable = match callable_for(&eval_args[2], 2) {
            Ok(c) => c,
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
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
            state.out.push(single_result(self, &res));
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
            state.out.push(single_result(self, &res));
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
        if eval_args.len() == 1 || eval_args[1].is_omitted() {
            let rows = self.to_array(&eval_args[0]);
            vm.vals.push(rows.map_or_else(EvalValue::error, EvalValue::Array));
            return None;
        }
        let source = match LambdaSource::from_arg(self, &eval_args[0]) {
            Ok(source) => source,
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        let callable = match callable_for(&eval_args[1], 1) {
            Ok(c) => c,
            Err(e) => {
                vm.vals.push(EvalValue::error(e));
                return None;
            }
        };
        let total = if by_row { source.rows() } else { source.cols() };
        let state = Box::new(ByAxisVmState {
            callable,
            source,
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
            if is_nested_array(&res) {
                vm.vals.push(EvalValue::error(CellError::Calc));
                return None;
            }
            state.out.push(self.to_scalar(&res));
        }
        let (rows, cols) = (state.source.rows(), state.source.cols());
        while state.next_idx < state.total {
            let idx = state.next_idx;
            state.next_idx += 1;
            let single_arg = [if state.by_row {
                state.source.block(idx, 0, 1, cols)
            } else {
                state.source.block(0, idx, rows, 1)
            }];
            let task_mark = vm.tasks.len();
            if let Some(step) = self.prepare_callable_for_vm(&state.callable, &single_arg, vm) {
                vm.tasks.insert(task_mark, VmTask::ContinueByAxis(state));
                return Some(step);
            }
            let res = vm.vals.pop().expect("immediate BYROW/BYCOL callable result");
            if is_nested_array(&res) {
                vm.vals.push(EvalValue::error(CellError::Calc));
                return None;
            }
            state.out.push(self.to_scalar(&res));
        }
        if state.by_row {
            vm.vals
                .push(EvalValue::Array(Array2D::new(rows, 1, state.out)));
        } else {
            vm.vals
                .push(EvalValue::Array(Array2D::new(1, cols, state.out)));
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
                match LambdaCallable::bind_args(params, eval_args, env) {
                    Ok(scope) => Some(VmStep::EvalDeferred(Box::new(DeferredAstCall {
                        sheet: *owner_sheet,
                        ast: Arc::clone(body),
                        env: scope,
                    }))),
                    Err(e) => {
                        vm.vals.push(EvalValue::error(e));
                        None
                    }
                }
            }
            LambdaCallable::Row(_) => {
                vm.vals.push(EvalValue::error(CellError::Value));
                None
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
        let (rows, cols) = Array2D::broadcast_shape(&[&cond_arr, &t_arr, &f_arr]);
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
    pub(crate) fn combine_multi_ifs(
        &mut self,
        first_cond: Array2D,
        tail: &[EvalValue],
    ) -> EvalValue {
        if tail.is_empty() || tail.len() % 2 != 1 {
            return EvalValue::error(CellError::Value);
        }
        let mut to_arr_or_err = |v: &EvalValue| match self.to_array(v) {
            Ok(a) => a,
            Err(e) => Array2D::single(EvalScalar::Error(e)),
        };
        let mut pairs: Vec<(Array2D, Array2D)> = Vec::with_capacity(1 + tail.len() / 2);
        let mut rows = first_cond.rows;
        let mut cols = first_cond.cols;
        let first_val = to_arr_or_err(&tail[0]);
        rows = rows.max(first_val.rows);
        cols = cols.max(first_val.cols);
        pairs.push((first_cond, first_val));
        for chunk in tail[1..].chunks_exact(2) {
            let c_arr = to_arr_or_err(&chunk[0]);
            let v_arr = to_arr_or_err(&chunk[1]);
            rows = rows.max(c_arr.rows).max(v_arr.rows);
            cols = cols.max(c_arr.cols).max(v_arr.cols);
            pairs.push((c_arr, v_arr));
        }
        let Some(total) = rows.checked_mul(cols).filter(|&t| t <= MAX_ARRAY_CELLS) else {
            return EvalValue::error(CellError::Num);
        };
        let mut out = Vec::with_capacity(total);
        for r in 0..rows {
            for c in 0..cols {
                let mut picked = EvalScalar::Error(CellError::NA);
                for (c_arr, v_arr) in &pairs {
                    match c_arr.get_broadcast(r, c).to_bool() {
                        Ok(true) => {
                            picked = v_arr.get_broadcast(r, c);
                            break;
                        }
                        Ok(false) => {}
                        Err(e) => {
                            picked = EvalScalar::Error(e);
                            break;
                        }
                    }
                }
                out.push(picked);
            }
        }
        if rows == 1 && cols == 1 {
            EvalValue::Scalar(out.pop().unwrap())
        } else {
            EvalValue::Array(Array2D::new(rows, cols, out))
        }
    }

    #[inline(never)]
    pub(crate) fn combine_multi_switch(
        &mut self,
        target_arr: Array2D,
        first_case: Option<Array2D>,
        tail: &[EvalValue],
    ) -> EvalValue {
        let mut to_arr_or_err = |v: &EvalValue| match self.to_array(v) {
            Ok(a) => a,
            Err(e) => Array2D::single(EvalScalar::Error(e)),
        };
        let mut rows = target_arr.rows;
        let mut cols = target_arr.cols;
        let mut pairs: Vec<(Array2D, Array2D)> = Vec::new();
        let rest = if let Some(fc) = first_case {
            if tail.is_empty() {
                return EvalValue::error(CellError::Value);
            }
            let fr = to_arr_or_err(&tail[0]);
            rows = rows.max(fc.rows).max(fr.rows);
            cols = cols.max(fc.cols).max(fr.cols);
            pairs.push((fc, fr));
            &tail[1..]
        } else {
            tail
        };
        let has_default = rest.len() % 2 == 1;
        let pairs_slice = if has_default {
            &rest[..rest.len() - 1]
        } else {
            rest
        };
        for chunk in pairs_slice.chunks_exact(2) {
            let c_arr = to_arr_or_err(&chunk[0]);
            let r_arr = to_arr_or_err(&chunk[1]);
            rows = rows.max(c_arr.rows).max(r_arr.rows);
            cols = cols.max(c_arr.cols).max(r_arr.cols);
            pairs.push((c_arr, r_arr));
        }
        let default_arr = if has_default {
            let d = to_arr_or_err(&rest[rest.len() - 1]);
            rows = rows.max(d.rows);
            cols = cols.max(d.cols);
            Some(d)
        } else {
            None
        };
        let Some(total) = rows.checked_mul(cols).filter(|&t| t <= MAX_ARRAY_CELLS) else {
            return EvalValue::error(CellError::Num);
        };
        let mut out = Vec::with_capacity(total);
        for r in 0..rows {
            for c in 0..cols {
                let t = target_arr.get_broadcast(r, c);
                if let Some(e) = t.as_error() {
                    out.push(EvalScalar::Error(e));
                    continue;
                }
                let mut picked = None;
                for (c_arr, r_arr) in &pairs {
                    let c_sc = c_arr.get_broadcast(r, c);
                    match excel_scalar_eq(&t, &c_sc) {
                        Ok(true) => {
                            picked = Some(r_arr.get_broadcast(r, c));
                            break;
                        }
                        Ok(false) => {}
                        Err(e) => {
                            picked = Some(EvalScalar::Error(e));
                            break;
                        }
                    }
                }
                out.push(picked.unwrap_or_else(|| {
                    default_arr.as_ref().map_or(
                        EvalScalar::Error(CellError::NA),
                        |d| d.get_broadcast(r, c),
                    )
                }));
            }
        }
        if rows == 1 && cols == 1 {
            EvalValue::Scalar(out.pop().unwrap())
        } else {
            EvalValue::Array(Array2D::new(rows, cols, out))
        }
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

        if matches!(sheet, BoundSheet::External(_)) {
            if let (SheetTarget::External(ref ext_name), Some(res)) = (&target, self.resolver) {
                if !res.has_cached_cell(ext_name, vr, vc) {
                    self.external_cache_miss.set(true);
                    return EvalValue::error(CellError::Ref);
                }
            }
        }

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
            if matches!(sheet, BoundSheet::External(_)) {
                if let (SheetTarget::External(ref ext_name), Some(res)) = (&target, self.resolver) {
                    if !res.has_cached_range(ext_name, rect, true, false) {
                        self.external_cache_miss.set(true);
                        return EvalValue::error(CellError::Ref);
                    }
                }
            }
            return EvalValue::Reference(ResolvedRef::single(target, rect, true, false));
        }

        if c1.is_whole_axis() && c2.is_whole_axis() {
            let Some(((vr1, _), (vr2, _))) =
                resolve_range_axis_pair(r1, r2, row_witness, Some(&st.rows), EXCEL_MAX_ROWS)
            else {
                return EvalValue::error(CellError::Ref);
            };
            let rect = VisualRect::normalized(vr1, 0, vr2, EXCEL_MAX_COLS - 1);
            if matches!(sheet, BoundSheet::External(_)) {
                if let (SheetTarget::External(ref ext_name), Some(res)) = (&target, self.resolver) {
                    if !res.has_cached_range(ext_name, rect, false, true) {
                        self.external_cache_miss.set(true);
                        return EvalValue::error(CellError::Ref);
                    }
                }
            }
            return EvalValue::Reference(ResolvedRef::single(target, rect, false, true));
        }

        let (Some(((vr1, _), (vr2, _))), Some(((vc1, _), (vc2, _)))) = (
            resolve_range_axis_pair(r1, r2, row_witness, Some(&st.rows), EXCEL_MAX_ROWS),
            resolve_range_axis_pair(c1, c2, col_witness, Some(&st.cols), EXCEL_MAX_COLS),
        ) else {
            return EvalValue::error(CellError::Ref);
        };
        let rect = VisualRect::normalized(vr1, vc1, vr2, vc2);
        if matches!(sheet, BoundSheet::External(_)) {
            if let (SheetTarget::External(ref ext_name), Some(res)) = (&target, self.resolver) {
                if !res.has_cached_range(ext_name, rect, false, false) {
                    self.external_cache_miss.set(true);
                    return EvalValue::error(CellError::Ref);
                }
            }
        }
        EvalValue::Reference(ResolvedRef::single(target, rect, false, false))
    }

    fn apply_single_unary_op(&mut self, op: UnaryOp, val: EvalValue) -> EvalValue {
        match op {
            UnaryOp::ImplicitIntersection => match val {
                EvalValue::Omitted => EvalValue::Scalar(EvalScalar::Empty),
                EvalValue::Scalar(s) => EvalValue::Scalar(s),
                EvalValue::Callable(_) => EvalValue::error(CellError::Calc),
                EvalValue::Array(arr) => EvalValue::Scalar(arr.get(0, 0).clone()),
                EvalValue::Reference(rref) => self.implicit_intersection(&rref),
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
                } else if self.legacy_implicit_intersection {
                    let s = if rref.areas.len() == 1 {
                        self.implicit_intersect_area(&rref.areas[0])
                    } else {
                        EvalScalar::Error(CellError::Value)
                    };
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

        let lhs_single = self.try_as_legacy_or_fast_scalar(&lhs);
        let rhs_single = self.try_as_legacy_or_fast_scalar(&rhs);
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
        let (out_rows, out_cols) = Array2D::broadcast_shape(&[&arr_a, &arr_b]);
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

    #[inline]
    pub fn try_as_legacy_or_fast_scalar(&mut self, val: &EvalValue) -> Option<EvalScalar> {
        if let Some(sc) = self.try_as_fast_scalar(val) {
            return Some(sc);
        }
        if self.legacy_implicit_intersection {
            if let EvalValue::Reference(rref) = val {
                return Some(if rref.areas.len() == 1 {
                    self.implicit_intersect_area(&rref.areas[0])
                } else {
                    EvalScalar::Error(CellError::Value)
                });
            }
        }
        None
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
        // Every area of a union takes part: `(A1:A9,C1:C9) A3:F3` is `(A3,C3)`.
        let mut areas = Vec::new();
        for a1 in &r1.areas {
            for a2 in &r2.areas {
                if a1.target != a2.target {
                    return EvalValue::error(CellError::Value);
                }
                if a1.rect.intersects(a2.rect) {
                    if areas.len() >= MAX_INTERSECTION_AREAS {
                        return EvalValue::error(CellError::Value);
                    }
                    areas.push(ResolvedArea {
                        target: a1.target.clone(),
                        rect: VisualRect {
                            top_row: a1.rect.top_row.max(a2.rect.top_row),
                            left_col: a1.rect.left_col.max(a2.rect.left_col),
                            bottom_row: a1.rect.bottom_row.min(a2.rect.bottom_row),
                            right_col: a1.rect.right_col.min(a2.rect.right_col),
                        },
                        whole_row_span: false,
                        whole_col_span: false,
                    });
                }
            }
        }
        if areas.is_empty() {
            return EvalValue::error(CellError::Null);
        }
        EvalValue::Reference(ResolvedRef { areas })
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
        if let (Some(a1), Some(a2)) = (r1.areas.first(), r2.areas.first()) {
            if a1.target != a2.target {
                return EvalValue::error(CellError::Value);
            }
        }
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
                match LambdaCallable::bind_args(params, args, env) {
                    Ok(scope) => self.eval_expr(*owner_sheet, body, &scope),
                    Err(e) => EvalValue::error(e),
                }
            }
            LambdaCallable::Row(_) => EvalValue::error(CellError::Value),
        }
    }

    /// Lifts a unary scalar function automatically over 2D array/range inputs (Excel 365 Dynamic Array lifting).
    pub fn lift_unary<F>(&mut self, arg: &EvalValue, mut f: F) -> EvalValue
    where
        F: FnMut(&EvalScalar) -> EvalScalar,
    {
        self.lift_unary_dyn(arg, &mut f)
    }

    // Compiled once instead of once per spreadsheet function: the editor's download has a size limit.
    fn lift_unary_dyn(
        &mut self,
        arg: &EvalValue,
        f: &mut dyn FnMut(&EvalScalar) -> EvalScalar,
    ) -> EvalValue {
        if let Some(sc) = self.try_as_legacy_or_fast_scalar(arg) {
            return EvalValue::Scalar(f(&sc));
        }
        match self.to_array(arg) {
            Ok(arr) => {
                let values: Vec<EvalScalar> = arr.values.iter().map(f).collect();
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
        self.lift_binary_dyn(a, b, &mut f)
    }

    fn lift_binary_dyn(
        &mut self,
        a: &EvalValue,
        b: &EvalValue,
        f: &mut dyn FnMut(&EvalScalar, &EvalScalar) -> EvalScalar,
    ) -> EvalValue {
        if let (Some(sa), Some(sb)) = (
            self.try_as_legacy_or_fast_scalar(a),
            self.try_as_legacy_or_fast_scalar(b),
        ) {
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
        let (rows, cols) = Array2D::broadcast_shape(&[&arr_a, &arr_b]);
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

/// Returns `true` when argument `arg_idx` of Excel builtin `upper` natively accepts an array
/// expression even inside a legacy (non-CSE, pre-`XLDAPR`) Excel formula — e.g.
/// `SUMPRODUCT((B2:B13="X")*(C2:C13))`, `LOOKUP(2, 1/(A2:A10="X"), B2:B10)`, `INDEX(A1:A10*2, 3)`.
#[inline]
fn builtin_arg_forces_array_context(upper: &str, arg_idx: usize) -> bool {
    match upper {
        "INDEX"
        | "LARGE"
        | "SMALL"
        | "PERCENTILE"
        | "PERCENTILE.INC"
        | "PERCENTILE.EXC"
        | "QUARTILE"
        | "QUARTILE.INC"
        | "QUARTILE.EXC"
        | "PERCENTRANK"
        | "PERCENTRANK.INC"
        | "PERCENTRANK.EXC"
        | "Z.TEST"
        | "ZTEST"
        | "TRIMMEAN"
        | "ARRAYTOTEXT"
        | "IRR"
        | "MIRR" => arg_idx == 0,
        "MATCH" | "RANK" | "RANK.EQ" | "RANK.AVG" | "VLOOKUP" | "HLOOKUP" => arg_idx == 1,
        "XIRR" => arg_idx <= 1,
        "LOOKUP" | "NPV" | "XNPV" | "FORECAST" | "FORECAST.LINEAR" => arg_idx >= 1,
        "TEXTJOIN" | "AGGREGATE" => arg_idx >= 2,
        "SERIESSUM" => arg_idx == 3,
        "SUM"
        | "SUMSQ"
        | "PRODUCT"
        | "AVERAGE"
        | "AVERAGEA"
        | "MIN"
        | "MINA"
        | "MAX"
        | "MAXA"
        | "MEDIAN"
        | "COUNT"
        | "COUNTA"
        | "STDEV"
        | "STDEV.S"
        | "STDEVP"
        | "STDEV.P"
        | "STDEVA"
        | "STDEVPA"
        | "VAR"
        | "VAR.S"
        | "VARP"
        | "VAR.P"
        | "VARA"
        | "VARPA"
        | "AVEDEV"
        | "DEVSQ"
        | "GEOMEAN"
        | "HARMEAN"
        | "KURT"
        | "SKEW"
        | "SKEW.P"
        | "MODE"
        | "MODE.SNGL"
        | "MODE.MULT"
        | "AND"
        | "OR"
        | "XOR"
        | "CONCAT"
        | "SUMPRODUCT"
        | "FREQUENCY"
        | "MMULT"
        | "MDETERM"
        | "MINVERSE"
        | "TRANSPOSE"
        | "LINEST"
        | "LOGEST"
        | "TREND"
        | "GROWTH"
        | "SUMX2MY2"
        | "SUMX2PY2"
        | "SUMXMY2"
        | "CORREL"
        | "COVAR"
        | "COVARIANCE.P"
        | "COVARIANCE.S"
        | "PEARSON"
        | "RSQ"
        | "SLOPE"
        | "INTERCEPT"
        | "STEYX"
        | "CHISQ.TEST"
        | "CHITEST"
        | "F.TEST"
        | "FTEST"
        | "T.TEST"
        | "TTEST"
        | "PROB"
        | "FILTER"
        | "SORT"
        | "SORTBY"
        | "UNIQUE"
        | "XLOOKUP"
        | "XMATCH"
        | "VSTACK"
        | "HSTACK"
        | "TOCOL"
        | "TOROW"
        | "WRAPROWS"
        | "WRAPCOLS"
        | "TAKE"
        | "DROP"
        | "CHOOSECOLS"
        | "CHOOSEROWS"
        | "EXPAND"
        | "MAP"
        | "REDUCE"
        | "SCAN"
        | "BYROW"
        | "BYCOL"
        | "GROUPBY"
        | "PIVOTBY" => true,
        _ => false,
    }
}

#[inline]
fn ascii_upper_cow(s: &str) -> Cow<'_, str> {
    if s.bytes().all(|b| !b.is_ascii_lowercase()) {
        Cow::Borrowed(s)
    } else {
        Cow::Owned(s.to_ascii_uppercase())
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
        // Arithmetic reads its operands from left to right: text on the left is `#VALUE!` before the
        // error on the right counts.
        let arithmetic = matches!(
            op,
            BinaryOp::Add | BinaryOp::Sub | BinaryOp::Mul | BinaryOp::Div | BinaryOp::Pow
        );
        if arithmetic {
            if let Err(left) = a.to_number(date1904) {
                return EvalScalar::Error(left);
            }
        }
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
            (Ok(x), Ok(y)) => eval_excel_pow(x, y),
            (Err(e), _) | (_, Err(e)) => EvalScalar::Error(e),
        },
        BinaryOp::Concat => match (a.to_text(culture), b.to_text(culture)) {
            (Ok(mut sa), Ok(sb)) => {
                if sa
                    .chars()
                    .count()
                    .saturating_add(sb.chars().count())
                    > crate::value::MAX_EXCEL_TEXT_CHARS
                {
                    EvalScalar::Error(CellError::Value)
                } else {
                    sa.push_str(&sb);
                    EvalScalar::Text(Arc::from(sa))
                }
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

/// Evaluates Excel power `x ^ y`:
/// - `0 ^ 0` -> `#NUM!`
/// - `0 ^ (y < 0)` -> `#DIV/0!`
/// - `(x < 0) ^ (1 / q)` for odd `q` (e.g. `(-8)^(1/3) = -2`); any other fraction is `#NUM!`, even
///   where a real root exists (`(-2)^0.8`)
/// - Overflow with `y < 0` (e.g. `0.5^-2000`) -> `#DIV/0!`, otherwise `#NUM!`
pub(crate) fn eval_excel_pow(x: f64, y: f64) -> EvalScalar {
    if excel_float_eq(x, 0.0) {
        if excel_float_eq(y, 0.0) {
            return EvalScalar::Error(CellError::Num);
        }
        if y < 0.0 {
            return EvalScalar::Error(CellError::Div0);
        }
        return EvalScalar::Number(0.0);
    }
    let res = if x < 0.0 && y.fract() != 0.0 {
        if let Some((1 | -1, _)) = approx_odd_denom_rational(y) {
            -(-x).powf(y)
        } else {
            return EvalScalar::Error(CellError::Num);
        }
    } else {
        x.powf(y)
    };
    if !res.is_finite() {
        if y < 0.0 {
            return EvalScalar::Error(CellError::Div0);
        }
        return EvalScalar::Error(CellError::Num);
    }
    EvalScalar::from_f64(res)
}

/// Detects whether `y` is within IEEE-754 rounding tolerance of a reduced fraction `p / q` with
/// odd denominator `q` (`1 <= q <= 10_000`), using continued-fraction convergents.
fn approx_odd_denom_rational(y: f64) -> Option<(i64, i64)> {
    if !y.is_finite() || y.abs() > 1e9 {
        return None;
    }
    let sign = if y < 0.0 { -1i64 } else { 1i64 };
    let target = y.abs();
    let tol = 1e-12 * target.max(1.0);
    let mut a = target;
    let (mut p_prev, mut p_curr) = (1i64, a.floor() as i64);
    let (mut q_prev, mut q_curr) = (0i64, 1i64);
    for _ in 0..32 {
        if q_curr > 0 && q_curr <= 10_000 {
            let approx = (p_curr as f64) / (q_curr as f64);
            if (approx - target).abs() <= tol {
                return if q_curr % 2 != 0 {
                    Some((sign * p_curr, q_curr))
                } else {
                    None
                };
            }
        }
        let frac = a - a.floor();
        if frac < 1e-14 {
            break;
        }
        a = 1.0 / frac;
        let k = a.floor();
        if !k.is_finite() || k > 1e9 {
            break;
        }
        let ki = k as i64;
        let Some(p_next) = ki.checked_mul(p_curr).and_then(|v| v.checked_add(p_prev)) else {
            break;
        };
        let Some(q_next) = ki.checked_mul(q_curr).and_then(|v| v.checked_add(q_prev)) else {
            break;
        };
        if q_next > 10_000 {
            break;
        }
        p_prev = p_curr;
        p_curr = p_next;
        q_prev = q_curr;
        q_curr = q_next;
    }
    None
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

/// Year on the user's wall clock, for dates written without one.
pub(crate) fn local_calendar_year(now_unix_ms: Option<f64>, tz_offset_minutes: i32) -> i32 {
    let unix_ms = now_unix_ms.unwrap_or_else(default_platform_unix_ms);
    let local_ms = unix_ms + f64::from(tz_offset_minutes) * 60_000.0;
    civil_from_unix_days((local_ms / 86_400_000.0).floor() as i64).0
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

/// Ascending. One function, so the sort is compiled once instead of at every caller.
pub(crate) fn sort_numbers(nums: &mut [f64]) {
    nums.sort_by(|a, b| excel_float_cmp(*a, *b));
}
