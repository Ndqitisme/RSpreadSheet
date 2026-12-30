//! Incremental Dirty-Subgraph DAG, Volatile Set, Dynamic Dependency Tracker (`INDIRECT`/`OFFSET`/`SUMIF`/`AVERAGEIF`),
//! Multi-Pass Dynamic Cycle Detection (`#CALC!`), Value-Equality Propagation Pruning, Boundary-Shrinking Range Hooks,
//! and Dynamic Array Spill Manager.

use std::cell::RefCell;
use std::collections::{HashMap, HashSet, VecDeque};
use std::hash::{Hash, Hasher};
use std::sync::Arc;

use rspreadsheet_locale::NumberCulture;
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{
    format_a1, surviving_span, CellCoord, CellError, CellValue, ColId, CoordHashMap, CoordHashSet,
    FormulaId, IndexRun, RowId, SheetId, VisualRect, Workbook, EXCEL_MAX_COLS, EXCEL_MAX_ROWS,
};

use crate::ast::{
    AxisSpanWitness, BoundAxis, BoundSheet, BuiltinOrLambda, ExprAst, FormulaDialect,
    FormulaExport, SheetReferenceResolver, find_table_column_by_name, find_table_for_structured_ref,
    format_expr_ast, resolve_range_axis_pair, resolve_structured_ref_rect, walk_from,
};
use crate::eval::{
    DynamicDep, EvalSession, OverlaySheetIndex, ReadFormulaTracker, RecalcPassCaches,
};
use crate::functions::math_stat::ast_calls_subtotal_or_aggregate;
use crate::parser::{ParseError, parse_formula, parse_formula_with_culture};
use crate::value::{
    Array2D, CustomFunction, EvalScalar, EvalValue, LexicalEnv, TextInputLocaleScope,
};
use crate::watchers::WatcherList;

/// Bound range watched by a formula cell so insertions/edits anywhere inside the live rectangle
/// mark the dependent formula dirty in `O(watchers_on_sheet)` without expanding `1,048,576` point edges.
#[derive(Clone, PartialEq, Eq, Debug)]
struct WatchedBoundRange {
    r1: BoundAxis<RowId>,
    c1: BoundAxis<ColId>,
    r2: BoundAxis<RowId>,
    c2: BoundAxis<ColId>,
    row_witness: AxisSpanWitness<RowId>,
    col_witness: AxisSpanWitness<ColId>,
}

impl WatchedBoundRange {
    /// Resolves this watched range on `sheet` into `Some(VisualRect)` if any cells survive,
    /// or `None` if the entire span was deleted (`#REF!`).
    fn resolve(&self, sheet: &rspreadsheet_model::SheetStore) -> Option<VisualRect> {
        if self.r1.is_deleted()
            || self.c1.is_deleted()
            || self.r2.is_deleted()
            || self.c2.is_deleted()
        {
            return None;
        }
        if self.r1.is_whole_axis() && self.r2.is_whole_axis() {
            let ((vc1, _), (vc2, _)) = resolve_range_axis_pair(
                &self.c1,
                &self.c2,
                &self.col_witness,
                Some(&sheet.cols),
                EXCEL_MAX_COLS,
            )?;
            return Some(VisualRect::normalized(0, vc1, EXCEL_MAX_ROWS - 1, vc2));
        }
        if self.c1.is_whole_axis() && self.c2.is_whole_axis() {
            let ((vr1, _), (vr2, _)) = resolve_range_axis_pair(
                &self.r1,
                &self.r2,
                &self.row_witness,
                Some(&sheet.rows),
                EXCEL_MAX_ROWS,
            )?;
            return Some(VisualRect::normalized(vr1, 0, vr2, EXCEL_MAX_COLS - 1));
        }
        let ((vr1, _), (vr2, _)) = resolve_range_axis_pair(
            &self.r1,
            &self.r2,
            &self.row_witness,
            Some(&sheet.rows),
            EXCEL_MAX_ROWS,
        )?;
        let ((vc1, _), (vc2, _)) = resolve_range_axis_pair(
            &self.c1,
            &self.c2,
            &self.col_witness,
            Some(&sheet.cols),
            EXCEL_MAX_COLS,
        )?;
        Some(VisualRect::normalized(vr1, vc1, vr2, vc2))
    }
}

/// Out-of-line cold dependency vectors for formulas that reference ranges, spill refs (`A1#`),
/// or dynamic/volatile ranges (`INDIRECT`/`OFFSET`/`SUMIF`). Over 95% of spreadsheet formulas
/// only reference static point cells, so keeping this behind `Option<Box<_>>` shrinks
/// `FormulaEntry` from 144 B to 48 B inline (saving ~12 MiB per 120k formulas).
#[derive(Clone, Debug, Default)]
struct FormulaRareDeps {
    static_range_precedents: Vec<(SheetId, WatchedBoundRange)>,
    static_spill_precedents: Vec<CellCoord>,
    uncond_ranges_len: usize,
    uncond_spills_len: usize,
    dynamic_precedents: Vec<DynamicDep>,
    dynamic_spill_precedents: Vec<CellCoord>,
}

impl FormulaRareDeps {
    #[inline]
    fn is_empty(&self) -> bool {
        self.static_range_precedents.is_empty()
            && self.static_spill_precedents.is_empty()
            && self.dynamic_precedents.is_empty()
            && self.dynamic_spill_precedents.is_empty()
    }
}

#[derive(Clone, Debug)]
struct FormulaEntry {
    owner: CellCoord,
    ast: Arc<ExprAst>,
    static_point_precedents: Box<[CellCoord]>,
    rare: Option<Box<FormulaRareDeps>>,
    uncond_points_len: u16,
    has_conditional_branch: bool,
    is_layout_sensitive: bool,
    needs_initial_eval: bool,
    last_was_dynamic_array: bool,
    legacy_implicit_intersection: bool,
}

impl FormulaEntry {
    #[inline]
    fn uncond_point_precedents(&self) -> &[CellCoord] {
        let len = if self.uncond_points_len == u16::MAX {
            self.static_point_precedents.len()
        } else {
            usize::from(self.uncond_points_len).min(self.static_point_precedents.len())
        };
        &self.static_point_precedents[..len]
    }

    #[inline]
    fn uncond_static_ranges(&self) -> &[(SheetId, WatchedBoundRange)] {
        self.rare.as_deref().map_or(&[], |r| {
            let len = r.uncond_ranges_len.min(r.static_range_precedents.len());
            &r.static_range_precedents[..len]
        })
    }

    #[inline]
    fn uncond_static_spills(&self) -> &[CellCoord] {
        self.rare.as_deref().map_or(&[], |r| {
            let len = r.uncond_spills_len.min(r.static_spill_precedents.len());
            &r.static_spill_precedents[..len]
        })
    }

    #[inline]
    fn static_ranges(&self) -> &[(SheetId, WatchedBoundRange)] {
        self.rare
            .as_deref()
            .map_or(&[], |r| r.static_range_precedents.as_slice())
    }

    #[inline]
    fn static_spills(&self) -> &[CellCoord] {
        self.rare
            .as_deref()
            .map_or(&[], |r| r.static_spill_precedents.as_slice())
    }

    #[inline]
    fn dynamic_deps(&self) -> &[DynamicDep] {
        self.rare
            .as_deref()
            .map_or(&[], |r| r.dynamic_precedents.as_slice())
    }

    #[inline]
    fn dynamic_spills(&self) -> &[CellCoord] {
        self.rare
            .as_deref()
            .map_or(&[], |r| r.dynamic_spill_precedents.as_slice())
    }

    #[inline]
    fn has_any_rare_deps(&self) -> bool {
        self.rare.as_deref().is_some_and(|r| !r.is_empty())
    }

    fn set_static_rare(
        &mut self,
        static_ranges: Vec<(SheetId, WatchedBoundRange)>,
        uncond_ranges_len: usize,
        static_spills: Vec<CellCoord>,
        uncond_spills_len: usize,
    ) {
        if static_ranges.is_empty() && static_spills.is_empty() {
            if let Some(rare) = self.rare.as_deref_mut() {
                rare.static_range_precedents.clear();
                rare.static_spill_precedents.clear();
                rare.uncond_ranges_len = 0;
                rare.uncond_spills_len = 0;
                if rare.is_empty() {
                    self.rare = None;
                }
            }
        } else {
            let rare = self
                .rare
                .get_or_insert_with(|| Box::new(FormulaRareDeps::default()));
            rare.static_range_precedents = static_ranges;
            rare.uncond_ranges_len = uncond_ranges_len;
            rare.static_spill_precedents = static_spills;
            rare.uncond_spills_len = uncond_spills_len;
        }
    }

    fn set_dynamic_rare(
        &mut self,
        dynamic_precedents: Vec<DynamicDep>,
        dynamic_spill_precedents: Vec<CellCoord>,
    ) {
        if dynamic_precedents.is_empty() && dynamic_spill_precedents.is_empty() {
            if let Some(rare) = self.rare.as_deref_mut() {
                rare.dynamic_precedents.clear();
                rare.dynamic_spill_precedents.clear();
                if rare.is_empty() {
                    self.rare = None;
                }
            }
        } else {
            let rare = self
                .rare
                .get_or_insert_with(|| Box::new(FormulaRareDeps::default()));
            rare.dynamic_precedents = dynamic_precedents;
            rare.dynamic_spill_precedents = dynamic_spill_precedents;
        }
    }
}

/// Active dynamic-array spill state for an anchor formula cell.
#[derive(Clone, Debug, Default)]
struct SpillEntry {
    attempted_rect: Option<VisualRect>,
    spill_dims: Option<(u32, u32)>,
    ghost_cells: Vec<(CellCoord, CellValue)>,
    blocked_cells: Vec<CellCoord>,
    is_dynamic_result: bool,
}

impl SpillEntry {
    /// Whether the entry concerns cells other than its anchor. Every `XLOOKUP` or `FILTER` that returns
    /// one value has an entry that does not.
    fn is_spread(&self) -> bool {
        self.attempted_rect.is_some() || !self.ghost_cells.is_empty() || !self.blocked_cells.is_empty()
    }
}

/// Spill state by anchor, with the few anchors that can touch other cells kept apart, so that questions
/// about a range do not go through every single-value entry.
#[derive(Default)]
struct SpillTable {
    entries: CoordHashMap<CellCoord, SpillEntry>,
    spread: CoordHashSet<CellCoord>,
}

impl SpillTable {
    fn insert(&mut self, anchor: CellCoord, entry: SpillEntry) {
        if entry.is_spread() {
            self.spread.insert(anchor);
        } else {
            self.spread.remove(&anchor);
        }
        self.entries.insert(anchor, entry);
    }

    fn remove(&mut self, anchor: &CellCoord) {
        self.spread.remove(anchor);
        self.entries.remove(anchor);
    }

    #[inline]
    fn get(&self, anchor: &CellCoord) -> Option<&SpillEntry> {
        self.entries.get(anchor)
    }

    fn get_mut(&mut self, anchor: &CellCoord) -> Option<&mut SpillEntry> {
        self.entries.get_mut(anchor)
    }

    fn contains_key(&self, anchor: &CellCoord) -> bool {
        self.entries.contains_key(anchor)
    }

    fn keys(&self) -> impl Iterator<Item = &CellCoord> + '_ {
        self.entries.keys()
    }

    fn iter(&self) -> impl Iterator<Item = (&CellCoord, &SpillEntry)> + '_ {
        self.entries.iter()
    }

    #[inline]
    fn has_spread(&self) -> bool {
        !self.spread.is_empty()
    }
}

/// Ghost spill cell slot retained for an anchor locked in `#CALC!`, tracking its relative
/// visual offset `(dr, dc)` from `anchor` so intervening `insert_rows_at` / `insert_cols_at`
/// never trap cells pushed outside the spill footprint in a stale circular reference.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
struct CircularGhostSlot {
    coord: CellCoord,
    dr: u32,
    dc: u32,
}

/// Summary report returned after an incremental or full calculation pass.
#[derive(Clone, PartialEq, Eq, Debug, Default)]
pub struct RecalcReport {
    /// Number of formula cells actually evaluated during this pass.
    pub evaluated_count: usize,
    /// Coordinates of all cells (formula anchors and ghost spill cells) whose value changed.
    pub changed_cells: Vec<CellCoord>,
    /// Formula cells currently participating in a circular reference (assigned `#CALC!`).
    pub circular_cells: Vec<CellCoord>,
    /// Anchor cells blocked by `#SPILL!` paired with the obstructing cell coordinates.
    pub spill_conflicts: Vec<(CellCoord, Vec<CellCoord>)>,
}

#[derive(Clone, Debug)]
enum EvaluatedOutcome {
    Scalar(EvalScalar),
    PreserveCached(EvalScalar),
    DynamicArray(Array2D),
    Circular,
}

struct SingleEvalResult {
    val: EvalValue,
    dyn_deps: Vec<DynamicDep>,
    sp_deps: Vec<CellCoord>,
    uneval_formula_reads: Vec<CellCoord>,
    /// Ranges holding settled formulas that the search for a runtime cycle looks through.
    settled_reads: Vec<(SheetId, VisualRect)>,
    cycle_targets: Vec<CellCoord>,
    external_cache_miss: bool,
    unparseable_dep_miss: bool,
    next_rng: u64,
}

enum EvalCellStage {
    ForcePrecs {
        precs: Vec<CellCoord>,
        idx: usize,
    },
    AfterLateDirty {
        ast: Arc<ExprAst>,
        res1_dyn_deps: Vec<DynamicDep>,
        res1_sp_deps: Vec<CellCoord>,
        late_dirty: Vec<CellCoord>,
        idx: usize,
    },
}

struct EvalCellFrame {
    cell: CellCoord,
    fid: FormulaId,
    stage: EvalCellStage,
}

const MAX_REQUEUES_PER_CELL_PER_PASS: u8 = 8;

/// Incremental Dirty-Subgraph Formula Calculation Graph & Dynamic Array Spill Engine.
#[derive(Clone, Debug, Default)]
struct CachedPopulatedRows {
    rows_epoch: u64,
    /// Strictly ascending `(visual_row, RowId)` for all live rows on the sheet where `has_row_data` is true.
    rows: Vec<(u32, RowId)>,
}

/// Row-block shift for bucketing short range watchers (`64` rows per block).
const WATCHER_ROW_BLOCK_SHIFT: u32 = 6;
/// Max column span indexed per-column (wider ranges go into `wide`).
const WATCHER_MAX_COL_BUCKET_SPAN: u32 = 16;
/// Max row-block span indexed into `(col, row_block)` (`16 * 64 = 1024` rows); taller ranges go into `tall_by_col`.
const WATCHER_MAX_ROW_BLOCKS: u32 = 16;

type WatchedRowInterval = (u32, u32, CellCoord);
type WatchedColBlockMap = HashMap<(u32, u32), Vec<WatchedRowInterval>>;

/// Spatial bucket index over resolved watched ranges on a single sheet, built lazily and reused
/// across incremental edits until static edges or sheet axes change.
#[derive(Debug)]
struct WatchedRects {
    /// Layout epoch and length of the rows and the columns the ranges were resolved on.
    axes: [(u64, u32); 2],
    invalid: Vec<CellCoord>,
    wide: Vec<(CellCoord, VisualRect)>,
    tall_by_col: HashMap<u32, Vec<WatchedRowInterval>>,
    blocks_by_col: WatchedColBlockMap,
}

impl WatchedRects {
    fn build(
        axes: [(u64, u32); 2],
        sheet: &rspreadsheet_model::SheetStore,
        watchers: &[(CellCoord, WatchedBoundRange)],
    ) -> Self {
        let mut invalid = Vec::new();
        let mut wide = Vec::new();
        let mut tall_by_col: HashMap<u32, Vec<WatchedRowInterval>> = HashMap::new();
        let mut blocks_by_col: WatchedColBlockMap = HashMap::new();

        for (dep, wr) in watchers {
            match wr.resolve(sheet) {
                None => invalid.push(*dep),
                Some(rect) => {
                    if rect.col_span() > WATCHER_MAX_COL_BUCKET_SPAN {
                        wide.push((*dep, rect));
                    } else {
                        let b_start = rect.top_row >> WATCHER_ROW_BLOCK_SHIFT;
                        let b_end = rect.bottom_row >> WATCHER_ROW_BLOCK_SHIFT;
                        if b_end.saturating_sub(b_start) < WATCHER_MAX_ROW_BLOCKS {
                            for vc in rect.left_col..=rect.right_col {
                                for blk in b_start..=b_end {
                                    blocks_by_col.entry((vc, blk)).or_default().push((
                                        rect.top_row,
                                        rect.bottom_row,
                                        *dep,
                                    ));
                                }
                            }
                        } else {
                            for vc in rect.left_col..=rect.right_col {
                                tall_by_col.entry(vc).or_default().push((
                                    rect.top_row,
                                    rect.bottom_row,
                                    *dep,
                                ));
                            }
                        }
                    }
                }
            }
        }
        Self {
            axes,
            invalid,
            wide,
            tall_by_col,
            blocks_by_col,
        }
    }

    #[inline]
    fn for_each_at<F: FnMut(CellCoord)>(&self, vr: u32, vc: u32, mut f: F) {
        for &dep in &self.invalid {
            f(dep);
        }
        for &(dep, rect) in &self.wide {
            if rect.contains(vr, vc) {
                f(dep);
            }
        }
        if let Some(tall) = self.tall_by_col.get(&vc) {
            for &(top, bot, dep) in tall {
                if vr >= top && vr <= bot {
                    f(dep);
                }
            }
        }
        let blk = vr >> WATCHER_ROW_BLOCK_SHIFT;
        if let Some(bucket) = self.blocks_by_col.get(&(vc, blk)) {
            for &(top, bot, dep) in bucket {
                if vr >= top && vr <= bot {
                    f(dep);
                }
            }
        }
    }

    #[inline]
    fn has_any_at(&self, vr: u32, vc: u32) -> bool {
        if !self.invalid.is_empty() {
            return true;
        }
        if self.wide.iter().any(|&(_, rect)| rect.contains(vr, vc)) {
            return true;
        }
        if let Some(tall) = self.tall_by_col.get(&vc) {
            if tall.iter().any(|&(top, bot, _)| vr >= top && vr <= bot) {
                return true;
            }
        }
        let blk = vr >> WATCHER_ROW_BLOCK_SHIFT;
        if let Some(bucket) = self.blocks_by_col.get(&(vc, blk)) {
            if bucket.iter().any(|&(top, bot, _)| vr >= top && vr <= bot) {
                return true;
            }
        }
        false
    }

    fn for_each_intersecting<F: FnMut(CellCoord)>(&self, query: VisualRect, mut f: F) {
        for &dep in &self.invalid {
            f(dep);
        }
        for &(dep, rect) in &self.wide {
            if rect.intersects(query) {
                f(dep);
            }
        }
        let q_b_start = query.top_row >> WATCHER_ROW_BLOCK_SHIFT;
        let q_b_end = query.bottom_row >> WATCHER_ROW_BLOCK_SHIFT;
        let col_span = query.col_span() as usize;
        if col_span <= self.tall_by_col.len() {
            for vc in query.left_col..=query.right_col {
                if let Some(tall) = self.tall_by_col.get(&vc) {
                    for &(top, bot, dep) in tall {
                        if top <= query.bottom_row && bot >= query.top_row {
                            f(dep);
                        }
                    }
                }
            }
        } else {
            for (&vc, tall) in &self.tall_by_col {
                if vc >= query.left_col && vc <= query.right_col {
                    for &(top, bot, dep) in tall {
                        if top <= query.bottom_row && bot >= query.top_row {
                            f(dep);
                        }
                    }
                }
            }
        }
        let block_probes = col_span.saturating_mul((q_b_end - q_b_start + 1) as usize);
        if block_probes <= self.blocks_by_col.len() {
            for vc in query.left_col..=query.right_col {
                for blk in q_b_start..=q_b_end {
                    if let Some(bucket) = self.blocks_by_col.get(&(vc, blk)) {
                        for &(top, bot, dep) in bucket {
                            if top <= query.bottom_row && bot >= query.top_row {
                                f(dep);
                            }
                        }
                    }
                }
            }
        } else {
            for (&(vc, blk), bucket) in &self.blocks_by_col {
                if vc >= query.left_col
                    && vc <= query.right_col
                    && blk >= q_b_start
                    && blk <= q_b_end
                {
                    for &(top, bot, dep) in bucket {
                        if top <= query.bottom_row && bot >= query.top_row {
                            f(dep);
                        }
                    }
                }
            }
        }
    }
}

/// Per-sheet column-sorted spatial index of queued-but-not-yet-evaluated formulas inside a single
/// `recalculate_dirty()` pass so `queued_precedents_of` runs in `O(1)` when disjoint and
/// `O(log Q + hits)` when overlapping (eliminating `O(F²)` on wide-range formulas).
#[derive(Default)]
struct SheetQueuedIndex {
    bbox: Option<VisualRect>,
    live_total: usize,
    by_col: HashMap<u32, (usize, Vec<(u32, CellCoord)>)>,
    col_sorted: HashMap<u32, bool>,
}

#[derive(Default)]
pub(crate) struct QueuedSpatialIndex {
    sheets: CoordHashMap<SheetId, SheetQueuedIndex>,
    positions: CoordHashMap<CellCoord, (u32, u32)>,
    live_flags: CoordHashMap<CellCoord, bool>,
}

impl QueuedSpatialIndex {
    fn record_queued(&mut self, wb: &Workbook, coord: CellCoord) {
        if let Some(live) = self.live_flags.get_mut(&coord) {
            if !*live {
                *live = true;
                if let Some(&(vr, vc)) = self.positions.get(&coord) {
                    let _ = vr;
                    if let Some(sh) = self.sheets.get_mut(&coord.sheet) {
                        sh.live_total += 1;
                        if let Some((cnt, _)) = sh.by_col.get_mut(&vc) {
                            *cnt += 1;
                        }
                    }
                }
            }
            return;
        }
        let Some(sheet) = wb.sheet(coord.sheet) else {
            return;
        };
        let (Some(vr), Some(vc)) = (sheet.rows.index_of(coord.row), sheet.cols.index_of(coord.col))
        else {
            return;
        };
        self.positions.insert(coord, (vr, vc));
        self.live_flags.insert(coord, true);
        let sh = self.sheets.entry(coord.sheet).or_default();
        sh.live_total += 1;
        sh.bbox = Some(match sh.bbox {
            None => VisualRect {
                top_row: vr,
                left_col: vc,
                bottom_row: vr,
                right_col: vc,
            },
            Some(b) => VisualRect {
                top_row: b.top_row.min(vr),
                left_col: b.left_col.min(vc),
                bottom_row: b.bottom_row.max(vr),
                right_col: b.right_col.max(vc),
            },
        });
        let entry = sh.by_col.entry(vc).or_insert_with(|| (0, Vec::new()));
        entry.0 += 1;
        let is_in_order = entry.1.last().map_or(true, |&(last_vr, _)| last_vr <= vr);
        entry.1.push((vr, coord));
        if !is_in_order {
            sh.col_sorted.insert(vc, false);
        } else {
            sh.col_sorted.entry(vc).or_insert(true);
        }
    }

    fn mark_evaluated(&mut self, coord: CellCoord) {
        if let Some(live) = self.live_flags.get_mut(&coord) {
            if *live {
                *live = false;
                if let Some(&(_vr, vc)) = self.positions.get(&coord) {
                    if let Some(sh) = self.sheets.get_mut(&coord.sheet) {
                        sh.live_total = sh.live_total.saturating_sub(1);
                        if let Some((cnt, _)) = sh.by_col.get_mut(&vc) {
                            *cnt = cnt.saturating_sub(1);
                        }
                    }
                }
            }
        }
    }

    pub(crate) fn for_each_live_in_rect<F: FnMut(CellCoord)>(
        &mut self,
        sid: SheetId,
        rect: VisualRect,
        evaluated: &CoordHashSet<CellCoord>,
        mut f: F,
    ) {
        let Some(sh) = self.sheets.get_mut(&sid) else {
            return;
        };
        if sh.live_total == 0 {
            return;
        }
        if !sh.bbox.is_some_and(|b| b.intersects(rect)) {
            return;
        }
        let col_span = rect.col_span() as usize;
        if col_span <= sh.by_col.len() {
            for vc in rect.left_col..=rect.right_col {
                if let Some((live_cnt, vec)) = sh.by_col.get_mut(&vc) {
                    if *live_cnt == 0 {
                        continue;
                    }
                    if !sh.col_sorted.get(&vc).copied().unwrap_or(true) {
                        vec.compact_sort_by_key(|&(vr, _)| vr);
                        sh.col_sorted.insert(vc, true);
                    }
                    let lo = vec.partition_point(|&(vr, _)| vr < rect.top_row);
                    for &(vr, coord) in &vec[lo..] {
                        if vr > rect.bottom_row {
                            break;
                        }
                        if !evaluated.contains(&coord) {
                            f(coord);
                        }
                    }
                }
            }
        } else {
            let matching_cols: Vec<u32> = sh
                .by_col
                .iter()
                .filter_map(|(&vc, &(live_cnt, _))| {
                    if live_cnt > 0 && vc >= rect.left_col && vc <= rect.right_col {
                        Some(vc)
                    } else {
                        None
                    }
                })
                .collect();
            for vc in matching_cols {
                if let Some((_, vec)) = sh.by_col.get_mut(&vc) {
                    if !sh.col_sorted.get(&vc).copied().unwrap_or(true) {
                        vec.compact_sort_by_key(|&(vr, _)| vr);
                        sh.col_sorted.insert(vc, true);
                    }
                    let lo = vec.partition_point(|&(vr, _)| vr < rect.top_row);
                    for &(vr, coord) in &vec[lo..] {
                        if vr > rect.bottom_row {
                            break;
                        }
                        if !evaluated.contains(&coord) {
                            f(coord);
                        }
                    }
                }
            }
        }
    }
}

type DefinedNameSheetStamp = (SheetId, u64, u64, u32, u32, String);
type DefinedNameAstSlot = (String, Option<Arc<ExprAst>>);

/// Persistent cache of parsed `DefinedName` ASTs on [`CalcGraph`], automatically invalidated
/// whenever sheet identities, names, axis layout epochs, axis lengths, or a name's formula string
/// change (works both inside `recalculate_dirty` and standalone conditional-formatting evaluation).
#[derive(Default)]
struct DefinedNameAstCache {
    sheet_stamps: Vec<DefinedNameSheetStamp>,
    entries: CoordHashMap<SheetId, HashMap<String, DefinedNameAstSlot>>,
}

/// Compact inline reverse-dependency set for `point_dependents` and `spill_dependents`.
///
/// Over 95% of referenced cells in real spreadsheets have a single dependent formula; keeping
/// `One(CellCoord)` inline eliminates hundreds of thousands of heap `HashSet` allocations while
/// promoting cleanly to `Small(Vec)` (2..=16) and `Large(Box<CoordHashSet>)` (>16) for high-fanout
/// cells such as a global tax rate.
#[derive(Clone, Debug, Default)]
enum SmallDepSet {
    #[default]
    Empty,
    One(CellCoord),
    Small(Vec<CellCoord>),
    Large(Box<CoordHashSet<CellCoord>>),
}

impl SmallDepSet {
    const PROMOTE_THRESHOLD: usize = 16;

    #[inline]
    fn is_empty(&self) -> bool {
        matches!(self, Self::Empty)
    }

    #[inline]
    fn insert(&mut self, coord: CellCoord) {
        match self {
            Self::Empty => *self = Self::One(coord),
            Self::One(existing) => {
                if *existing != coord {
                    let prev = *existing;
                    *self = Self::Small(vec![prev, coord]);
                }
            }
            Self::Small(vec) => {
                if vec.contains(&coord) {
                    return;
                }
                if vec.len() >= Self::PROMOTE_THRESHOLD {
                    let mut set =
                        CoordHashSet::with_capacity_and_hasher(vec.len() + 4, Default::default());
                    for &c in vec.iter() {
                        set.insert(c);
                    }
                    set.insert(coord);
                    *self = Self::Large(Box::new(set));
                } else {
                    vec.push(coord);
                }
            }
            Self::Large(set) => {
                set.insert(coord);
            }
        }
    }

    #[inline]
    fn remove(&mut self, coord: &CellCoord) {
        match self {
            Self::Empty => {}
            Self::One(existing) => {
                if existing == coord {
                    *self = Self::Empty;
                }
            }
            Self::Small(vec) => {
                if let Some(idx) = vec.iter().position(|c| c == coord) {
                    vec.swap_remove(idx);
                    if vec.is_empty() {
                        *self = Self::Empty;
                    } else if vec.len() == 1 {
                        *self = Self::One(vec[0]);
                    }
                }
            }
            Self::Large(set) => {
                set.remove(coord);
                if set.is_empty() {
                    *self = Self::Empty;
                }
            }
        }
    }

    #[inline]
    fn for_each<F: FnMut(CellCoord)>(&self, mut f: F) {
        match self {
            Self::Empty => {}
            Self::One(c) => f(*c),
            Self::Small(vec) => {
                for &c in vec {
                    f(c);
                }
            }
            Self::Large(set) => {
                for &c in set.iter() {
                    f(c);
                }
            }
        }
    }

    fn to_vec(&self) -> Vec<CellCoord> {
        match self {
            Self::Empty => Vec::new(),
            Self::One(c) => vec![*c],
            Self::Small(vec) => vec.clone(),
            Self::Large(set) => set.iter().copied().collect(),
        }
    }
}

pub struct CalcGraph {
    formulas: CoordHashMap<FormulaId, FormulaEntry>,
    cell_to_fid: CoordHashMap<CellCoord, FormulaId>,
    next_fid: u32,
    /// FormulaIds whose AST currently contains a `PendingTail` axis or `BoundSheet::Named` ref.
    pending_tail_fids: CoordHashSet<FormulaId>,
    /// Formula coordinates that still require initial evaluation (eliminates scanning `self.formulas` on edits).
    needs_initial_eval_coords: CoordHashSet<CellCoord>,

    /// Reverse point-dependency edges: `precedent -> {dependent_formulas}`.
    point_dependents: CoordHashMap<CellCoord, SmallDepSet>,
    /// Per-sheet static range watchers: `sheet_id -> [(dependent_formula, watched_range)]`.
    range_watchers: CoordHashMap<SheetId, WatcherList<WatchedBoundRange>>,
    /// Per-sheet runtime dynamic range watchers (`INDIRECT` / `OFFSET` / `SUMIF` / `AVERAGEIF`): `sheet_id -> [(dependent, rect)]`.
    dynamic_watchers: CoordHashMap<SheetId, WatcherList<VisualRect>>,
    /// Spill-reference watchers (`A1#`): `spill_anchor -> {dependent_formulas}`.
    spill_dependents: CoordHashMap<CellCoord, SmallDepSet>,
    /// Formulas invoking volatile functions (`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `INDIRECT`, `OFFSET`).
    volatiles: CoordHashSet<CellCoord>,
    /// Cells whose result depends on which rows are hidden.
    hidden_row_readers: CoordHashSet<CellCoord>,
    /// Hidden rows of each sheet, as a checksum, when those cells were last calculated.
    last_hidden_rows: CoordHashMap<SheetId, u64>,
    /// Formula cells currently locked in an unresolved circular reference (`#CALC!`).
    active_circulars: CoordHashSet<CellCoord>,

    /// Spill state keyed by anchor cell coordinate.
    spills: SpillTable,
    /// Reverse lookup from non-anchor ghost cell -> owning spill anchor.
    spill_owners: CoordHashMap<CellCoord, CellCoord>,
    /// Historical ghost spill footprint retained for anchors currently locked in `active_circulars`
    /// so cycles passing through ghost spill cells (`B2` of `B1 = =VSTACK(...)`) never lose their
    /// dependency link when `clear_spill_of_anchor` clears `B2` to `CellValue::Empty`.
    circular_spill_ghosts: CoordHashMap<CellCoord, Vec<CircularGhostSlot>>,
    /// Reverse lookup from cleared circular ghost cell -> `(circular_spill_anchor, dr, dc)`.
    circular_spill_owners: CoordHashMap<CellCoord, (CellCoord, u32, u32)>,
    /// Former ghost cells whose spill or circular anchor was replaced/removed prior to `recalculate_dirty`.
    pending_wake_coords: CoordHashSet<CellCoord>,

    /// Observed `(rows.layout_epoch(), cols.layout_epoch())` per sheet to detect raw row/col insertions, deletions, or moves.
    last_sheet_epochs: CoordHashMap<SheetId, (u64, u64)>,
    /// Observed `SheetStore::formula_clear_epoch()` per sheet to skip `O(ALL_FORMULAS)` overwrite scans.
    last_sheet_formula_clear_epochs: CoordHashMap<SheetId, u64>,
    /// Verified sparse populated-row index per local sheet (`O(populated_rows)` full-column scans).
    sheet_row_caches: std::sync::RwLock<CoordHashMap<SheetId, CachedPopulatedRows>>,
    /// Spatial bucket index over watched ranges per sheet, invalidated on static edge or axis changes.
    watched_rects: std::sync::RwLock<CoordHashMap<SheetId, Arc<WatchedRects>>>,
    /// Persistent parsed AST cache for `DefinedName` (`NameRef`) lookups.
    defined_name_asts: std::sync::RwLock<DefinedNameAstCache>,
    /// Formula coordinates whose latest evaluation encountered a missing external workbook cache entry.
    stale_external_cells: CoordHashSet<CellCoord>,
    /// Verbatim/unparseable formula cells tracked outside `CalcGraph` whose cached `<v>` cannot be recalculated.
    opaque_cached_cells: CoordHashSet<CellCoord>,
    /// Formula coordinates whose latest evaluation encountered an unparseable local `DefinedName`.
    stale_unparseable_dep_cells: CoordHashSet<CellCoord>,
    /// Bound formula coordinates transitively downstream of any stale external, opaque, or unparseable cell.
    stale_downstream_cells: CoordHashSet<CellCoord>,
    /// Bound formula coordinates transitively downstream of a missing external workbook cache cell.
    stale_external_downstream_cells: CoordHashSet<CellCoord>,

    custom_fns: HashMap<String, Box<dyn CustomFunction>>,
    resolver: Option<Arc<dyn SheetReferenceResolver>>,
    empty_env: LexicalEnv,
    culture: NumberCulture,
    rng_state: u64,
    now_unix_ms: Option<f64>,
    tz_offset_minutes: i32,
}

impl Default for CalcGraph {
    fn default() -> Self {
        Self::new()
    }
}

impl CalcGraph {
    /// Creates a new calculation engine using `NumberCulture::EN_US` display separators by default.
    pub fn new() -> Self {
        Self::with_culture(NumberCulture::EN_US)
    }

    /// Creates a new calculation engine configured with `culture` for `FormulaDialect::DisplayLocale`.
    pub fn with_culture(culture: NumberCulture) -> Self {
        Self {
            formulas: CoordHashMap::default(),
            cell_to_fid: CoordHashMap::default(),
            next_fid: 1,
            pending_tail_fids: CoordHashSet::default(),
            needs_initial_eval_coords: CoordHashSet::default(),
            point_dependents: CoordHashMap::default(),
            range_watchers: CoordHashMap::default(),
            dynamic_watchers: CoordHashMap::default(),
            spill_dependents: CoordHashMap::default(),
            volatiles: CoordHashSet::default(),
            hidden_row_readers: CoordHashSet::default(),
            last_hidden_rows: CoordHashMap::default(),
            active_circulars: CoordHashSet::default(),
            spills: SpillTable::default(),
            spill_owners: CoordHashMap::default(),
            circular_spill_ghosts: CoordHashMap::default(),
            circular_spill_owners: CoordHashMap::default(),
            pending_wake_coords: CoordHashSet::default(),
            last_sheet_epochs: CoordHashMap::default(),
            last_sheet_formula_clear_epochs: CoordHashMap::default(),
            sheet_row_caches: std::sync::RwLock::new(CoordHashMap::default()),
            watched_rects: std::sync::RwLock::new(CoordHashMap::default()),
            defined_name_asts: std::sync::RwLock::new(DefinedNameAstCache::default()),
            stale_external_cells: CoordHashSet::default(),
            opaque_cached_cells: CoordHashSet::default(),
            stale_unparseable_dep_cells: CoordHashSet::default(),
            stale_downstream_cells: CoordHashSet::default(),
            stale_external_downstream_cells: CoordHashSet::default(),
            custom_fns: HashMap::new(),
            resolver: None,
            empty_env: Arc::new(HashMap::new()),
            culture,
            rng_state: 0x853C_49E6_748F_EA9B,
            now_unix_ms: None,
            tz_offset_minutes: 0,
        }
    }

    #[inline]
    pub fn culture(&self) -> &NumberCulture {
        &self.culture
    }

    #[inline]
    pub fn set_culture(&mut self, culture: NumberCulture) {
        self.culture = culture;
    }

    /// Configures an external [`SheetReferenceResolver`] for cross-workbook sheet references.
    pub fn set_sheet_resolver(&mut self, resolver: Option<Arc<dyn SheetReferenceResolver>>) {
        self.resolver = resolver;
    }

    /// Sets the Unix epoch clock in milliseconds for `NOW()` and `TODAY()`.
    #[inline]
    pub fn set_clock_unix_ms(&mut self, unix_ms: f64) {
        self.now_unix_ms = Some(unix_ms);
    }

    /// Returns the active Unix epoch clock in milliseconds (`None` when using the platform default).
    #[inline]
    pub fn clock_unix_ms(&self) -> Option<f64> {
        self.now_unix_ms
    }

    /// Sets the local timezone offset in minutes relative to UTC (e.g. `+420` for `UTC+7` Vietnam).
    #[inline]
    pub fn set_timezone_offset_minutes(&mut self, offset_minutes: i32) {
        self.tz_offset_minutes = offset_minutes;
    }

    /// Returns the active local timezone offset in minutes relative to UTC.
    #[inline]
    pub fn timezone_offset_minutes(&self) -> i32 {
        self.tz_offset_minutes
    }

    /// Returns `true` if any bound formula calls a volatile function (`NOW`, `TODAY`, `RAND`, etc.).
    #[inline]
    pub fn has_volatile_formulas(&self) -> bool {
        !self.volatiles.is_empty()
    }

    /// Returns `true` if any bound volatile formula cell is not in `excluded`.
    #[inline]
    pub fn has_volatile_formulas_excluding(&self, excluded: &HashSet<CellCoord>) -> bool {
        if excluded.is_empty() {
            return !self.volatiles.is_empty();
        }
        self.volatiles
            .iter()
            .any(|vc| !excluded.contains(vc) && self.cell_to_fid.contains_key(vc))
    }

    /// Marks a loaded formula cell that already carries a file-cached `<v>` result as evaluated
    /// so partial recalculation of other uncached cells on load preserves its cached `<v>`.
    pub fn mark_loaded_formula_cached(&mut self, coord: CellCoord) {
        self.needs_initial_eval_coords.remove(&coord);
        if let Some(&fid) = self.cell_to_fid.get(&coord) {
            if let Some(entry) = self.formulas.get_mut(&fid) {
                entry.needs_initial_eval = false;
            }
        }
    }

    /// Marks every currently bound formula as already carrying a valid file-cached `<v>` result
    /// and snapshots sheet layout/formula-clear epochs so the first user edit evaluates ONLY
    /// true dependents of the edited cell in `O(|affected|)` instead of evaluating the whole sheet.
    pub fn mark_all_loaded_formulas_cached(&mut self, wb: &Workbook) {
        for &coord in &self.needs_initial_eval_coords {
            if let Some(&fid) = self.cell_to_fid.get(&coord) {
                if let Some(entry) = self.formulas.get_mut(&fid) {
                    entry.needs_initial_eval = false;
                }
            }
        }
        self.needs_initial_eval_coords.clear();
        self.sync_sheet_epochs(wb);
    }

    /// Records the current row/col layout epochs and `formula_clear_epoch` of every sheet on `wb`
    /// so subsequent `recalculate_dirty` calls skip full-sheet overwrite scans when nothing changed.
    pub fn sync_sheet_epochs(&mut self, wb: &Workbook) {
        self.last_sheet_epochs.clear();
        self.last_sheet_formula_clear_epochs.clear();
        for sheet in &wb.sheets {
            self.last_sheet_epochs.insert(
                sheet.id,
                (sheet.rows.layout_epoch(), sheet.cols.layout_epoch()),
            );
            self.last_sheet_formula_clear_epochs
                .insert(sheet.id, sheet.formula_clear_epoch());
        }
    }

    /// Re-queues a previously cached loaded formula cell for initial evaluation when its cached
    /// dynamic-array spill ghosts are flushed right before a recalculation pass.
    pub fn mark_loaded_formula_needs_eval(&mut self, coord: CellCoord) {
        if let Some(&fid) = self.cell_to_fid.get(&coord) {
            if let Some(entry) = self.formulas.get_mut(&fid) {
                entry.needs_initial_eval = true;
                self.needs_initial_eval_coords.insert(coord);
            }
        }
    }

    /// Returns all bound formula coordinates transitively reachable from non-excluded volatile formulas.
    pub fn cells_reachable_from_non_excluded_volatiles(
        &self,
        wb: &Workbook,
        excluded: &HashSet<CellCoord>,
    ) -> CoordHashSet<CellCoord> {
        let mut visited = CoordHashSet::default();
        let mut q = VecDeque::new();
        for &vc in &self.volatiles {
            if !excluded.contains(&vc)
                && self.cell_to_fid.contains_key(&vc)
                && visited.insert(vc)
            {
                q.push_back(vc);
            }
        }
        while let Some(cur) = q.pop_front() {
            self.collect_formula_output_dependents(wb, cur, &mut q, &mut visited);
        }
        visited
    }

    /// Returns `true` when `coord` preserved its cached `<v>` due to a missing external workbook cache entry.
    #[inline]
    pub fn is_stale_external_cell(&self, coord: CellCoord) -> bool {
        self.stale_external_cells.contains(&coord)
    }

    /// Registers or clears an opaque/verbatim formula cell whose cached `<v>` is preserved outside `CalcGraph`.
    #[inline]
    pub fn set_opaque_cached_cell(&mut self, coord: CellCoord, opaque: bool) {
        if opaque {
            self.opaque_cached_cells.insert(coord);
        } else {
            self.opaque_cached_cells.remove(&coord);
        }
    }

    /// Recomputes `stale_downstream_cells` and `stale_external_downstream_cells` by walking
    /// direct and spill dependents from every stale external, opaque/verbatim, and unparseable cell.
    pub fn refresh_stale_downstream_cells(&mut self, wb: &Workbook) {
        self.stale_downstream_cells.clear();
        self.stale_external_downstream_cells.clear();
        if !self.stale_external_cells.is_empty() {
            let mut ext_visited: CoordHashSet<CellCoord> = CoordHashSet::default();
            let mut ext_q: VecDeque<CellCoord> = VecDeque::new();
            for &c in &self.stale_external_cells {
                if ext_visited.insert(c) {
                    ext_q.push_back(c);
                }
            }
            while let Some(cur) = ext_q.pop_front() {
                self.collect_formula_output_dependents(wb, cur, &mut ext_q, &mut ext_visited);
            }
            for c in ext_visited {
                if !self.stale_external_cells.contains(&c) {
                    self.stale_external_downstream_cells.insert(c);
                }
            }
        }
        if self.stale_external_cells.is_empty()
            && self.opaque_cached_cells.is_empty()
            && self.stale_unparseable_dep_cells.is_empty()
        {
            return;
        }
        let mut visited: CoordHashSet<CellCoord> = CoordHashSet::default();
        let mut q: VecDeque<CellCoord> = VecDeque::new();
        for &c in self
            .stale_external_cells
            .iter()
            .chain(self.opaque_cached_cells.iter())
            .chain(self.stale_unparseable_dep_cells.iter())
        {
            if visited.insert(c) {
                q.push_back(c);
            }
        }
        while let Some(cur) = q.pop_front() {
            self.collect_formula_output_dependents(wb, cur, &mut q, &mut visited);
        }
        for c in visited {
            if !self.stale_external_cells.contains(&c)
                && !self.opaque_cached_cells.contains(&c)
                && !self.stale_unparseable_dep_cells.contains(&c)
            {
                self.stale_downstream_cells.insert(c);
            }
        }
    }

    /// Returns `true` when `coord` is stale specifically due to a missing external workbook cache
    /// entry (either directly or transitively downstream of one).
    #[inline]
    pub fn is_stale_from_external(&self, coord: CellCoord) -> bool {
        self.stale_external_cells.contains(&coord)
            || self.stale_external_downstream_cells.contains(&coord)
    }

    /// Returns `true` when `coord` displays a cached value that could not be recalculated
    /// (missing external cache, verbatim/unparseable formula, unparseable defined name, or
    /// any formula transitively depending on one).
    #[inline]
    pub fn is_stale_cached_cell(&self, coord: CellCoord) -> bool {
        self.stale_external_cells.contains(&coord)
            || self.opaque_cached_cells.contains(&coord)
            || self.stale_unparseable_dep_cells.contains(&coord)
            || self.stale_downstream_cells.contains(&coord)
    }

    /// Returns the total count of distinct cells currently flagged as stale/outdated cached values.
    #[inline]
    pub fn stale_cached_cell_count(&self) -> usize {
        if self.opaque_cached_cells.is_empty()
            && self.stale_unparseable_dep_cells.is_empty()
            && self.stale_downstream_cells.is_empty()
        {
            return self.stale_external_cells.len();
        }
        let mut total = self.stale_external_cells.len();
        for c in &self.opaque_cached_cells {
            if !self.stale_external_cells.contains(c) {
                total += 1;
            }
        }
        for c in &self.stale_unparseable_dep_cells {
            if !self.stale_external_cells.contains(c) && !self.opaque_cached_cells.contains(c) {
                total += 1;
            }
        }
        for c in &self.stale_downstream_cells {
            if !self.stale_external_cells.contains(c)
                && !self.opaque_cached_cells.contains(c)
                && !self.stale_unparseable_dep_cells.contains(c)
            {
                total += 1;
            }
        }
        total
    }

    /// Returns `true` if `ast` directly references an external workbook OR transitively invokes a
    /// `DefinedName` (with cycle protection) that references an external workbook.
    pub fn ast_references_external_workbook(
        &self,
        wb: &Workbook,
        owner_sheet: SheetId,
        ast: &ExprAst,
    ) -> bool {
        if ast.contains_external_workbook_ref() {
            return true;
        }
        if wb.defined_names.is_empty() {
            return false;
        }
        let mut visited: HashSet<(Option<SheetId>, String)> = HashSet::new();
        let mut pending_names: Vec<(SheetId, String)> = Vec::new();
        collect_ast_name_refs(ast, owner_sheet, &mut pending_names);
        while let Some((cur_sheet, name)) = pending_names.pop() {
            let Some(def) = wb.defined_name(&name, Some(cur_sheet)) else {
                continue;
            };
            let key = (def.scope, def.name.to_lowercase());
            if !visited.insert(key) {
                continue;
            }
            let scope_sheet = def.scope.unwrap_or(cur_sheet);
            match parse_formula(wb, scope_sheet, &def.formula) {
                Ok(def_ast) => {
                    if def_ast.contains_external_workbook_ref() {
                        return true;
                    }
                    collect_ast_name_refs(&def_ast, scope_sheet, &mut pending_names);
                }
                Err(_) => {
                    if !crate::ast::scan_raw_external_workbook_indices(&def.formula).is_empty() {
                        return true;
                    }
                }
            }
        }
        false
    }

    /// Returns `true` if `ast` (or any transitively referenced `DefinedName` / `ExternalName`)
    /// depends on an uncached external workbook cell/range/name OR an unparseable local
    /// `DefinedName`.
    pub fn ast_has_uncached_or_unparseable_dep(
        &self,
        wb: &Workbook,
        owner_sheet: SheetId,
        ast: &ExprAst,
    ) -> bool {
        let mut visited_local: HashSet<(Option<SheetId>, String)> = HashSet::new();
        let mut visited_ext: HashSet<(String, String)> = HashSet::new();
        let mut pending: Vec<(SheetId, ExprAst)> = vec![(owner_sheet, ast.clone())];
        while let Some((cur_sheet, cur_ast)) = pending.pop() {
            let mut stack: Vec<&ExprAst> = vec![&cur_ast];
            while let Some(node) = stack.pop() {
                match node {
                    ExprAst::CellRef(cr) => {
                        let BoundSheet::External(ref ext) = cr.sheet else {
                            continue;
                        };
                        let Some(res) = self.resolver.as_ref() else {
                            return true;
                        };
                        let Some((st, _)) = res.resolve_sheet(ext) else {
                            return true;
                        };
                        let (Some((vr, _)), Some((vc, _))) = (
                            cr.row.resolve_index(Some(&st.rows), EXCEL_MAX_ROWS),
                            cr.col.resolve_index(Some(&st.cols), EXCEL_MAX_COLS),
                        ) else {
                            return true;
                        };
                        if !res.has_cached_cell(ext, vr, vc) {
                            return true;
                        }
                    }
                    ExprAst::RangeRef(rr) => {
                        let BoundSheet::External(ref ext) = rr.sheet else {
                            continue;
                        };
                        let Some(res) = self.resolver.as_ref() else {
                            return true;
                        };
                        let Some((st, _)) = res.resolve_sheet(ext) else {
                            return true;
                        };
                        let whole_cols = rr.r1.is_whole_axis() && rr.r2.is_whole_axis();
                        let whole_rows = rr.c1.is_whole_axis() && rr.c2.is_whole_axis();
                        let vr_pair = if whole_cols {
                            Some(((0, false), (EXCEL_MAX_ROWS - 1, false)))
                        } else {
                            crate::ast::resolve_range_axis_pair(
                                &rr.r1,
                                &rr.r2,
                                &rr.row_witness,
                                Some(&st.rows),
                                EXCEL_MAX_ROWS,
                            )
                        };
                        let vc_pair = if whole_rows {
                            Some(((0, false), (EXCEL_MAX_COLS - 1, false)))
                        } else {
                            crate::ast::resolve_range_axis_pair(
                                &rr.c1,
                                &rr.c2,
                                &rr.col_witness,
                                Some(&st.cols),
                                EXCEL_MAX_COLS,
                            )
                        };
                        let (Some(((vr1, _), (vr2, _))), Some(((vc1, _), (vc2, _)))) =
                            (vr_pair, vc_pair)
                        else {
                            return true;
                        };
                        let rect = VisualRect::normalized(vr1, vc1, vr2, vc2);
                        if !res.has_cached_range(ext, rect, whole_cols, whole_rows) {
                            return true;
                        }
                    }
                    ExprAst::ExternalName { sheet, name } => {
                        let BoundSheet::External(raw) = sheet else {
                            return true;
                        };
                        let Some(res) = self.resolver.as_ref() else {
                            return true;
                        };
                        let key = (raw.to_lowercase(), name.to_lowercase());
                        if visited_ext.insert(key) {
                            let Some(refers_to) = res.resolve_external_defined_name(raw, name)
                            else {
                                return true;
                            };
                            match parse_formula(wb, cur_sheet, &refers_to) {
                                Ok(ext_ast) => pending.push((cur_sheet, ext_ast)),
                                Err(_) => return true,
                            }
                        }
                    }
                    ExprAst::NameRef(name) => {
                        if let Some(def) = wb.defined_name(name, Some(cur_sheet)) {
                            let key = (def.scope, def.name.to_lowercase());
                            if visited_local.insert(key) {
                                let scope_sheet = def.scope.unwrap_or(cur_sheet);
                                match parse_formula(wb, scope_sheet, &def.formula) {
                                    Ok(def_ast) => pending.push((scope_sheet, def_ast)),
                                    Err(_) => return true,
                                }
                            }
                        }
                    }
                    ExprAst::UnaryOp { expr, .. } => stack.push(expr),
                    ExprAst::BinaryOp { lhs, rhs, .. } => {
                        stack.push(lhs);
                        stack.push(rhs);
                    }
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
        }
        false
    }

    /// Seeds the deterministic SplitMix64 PRNG backing `RAND`, `RANDBETWEEN`, and `RANDARRAY`.
    #[inline]
    pub fn set_random_seed(&mut self, seed: u64) {
        self.rng_state = seed ^ 0x9E37_79B9_7F4A_7C15;
    }

    /// Registers a custom function plugin (`name` is matched case-insensitively).
    pub fn register_custom_function(&mut self, name: &str, handler: Box<dyn CustomFunction>) {
        let clean = crate::xlfn::strip_openxml_prefix(name.trim()).0;
        self.custom_fns.insert(clean.to_ascii_uppercase(), handler);
    }

    #[inline]
    pub(crate) fn custom_function(&self, upper_name: &str) -> Option<&dyn CustomFunction> {
        self.custom_fns.get(upper_name).map(|b| &**b)
    }

    #[inline]
    pub(crate) fn has_custom_function(&self, upper_name: &str) -> bool {
        self.custom_fns.contains_key(upper_name)
    }

    #[inline]
    fn defined_name_stamps_match(
        wb: &Workbook,
        stamps: &[(SheetId, u64, u64, u32, u32, String)],
    ) -> bool {
        wb.sheets.len() == stamps.len()
            && wb
                .sheets
                .iter()
                .zip(stamps.iter())
                .all(|(s, (id, re, ce, rl, cl, name))| {
                    s.id == *id
                        && s.rows.layout_epoch() == *re
                        && s.cols.layout_epoch() == *ce
                        && s.rows.len() == *rl
                        && s.cols.len() == *cl
                        && s.name == *name
                })
    }

    pub(crate) fn cached_defined_name_ast(
        &self,
        wb: &Workbook,
        scope_sheet: SheetId,
        canonical_name: &str,
        formula_str: &str,
    ) -> Option<Arc<ExprAst>> {
        if let Ok(cache) = self.defined_name_asts.read() {
            if Self::defined_name_stamps_match(wb, &cache.sheet_stamps) {
                if let Some((cached_formula, cached_ast)) = cache
                    .entries
                    .get(&scope_sheet)
                    .and_then(|m| m.get(canonical_name))
                {
                    if cached_formula == formula_str {
                        return cached_ast.clone();
                    }
                }
            }
        }

        let parsed = parse_formula(wb, scope_sheet, formula_str).ok().map(Arc::new);
        if let Ok(mut cache) = self.defined_name_asts.write() {
            if !Self::defined_name_stamps_match(wb, &cache.sheet_stamps) {
                cache.entries.clear();
                cache.sheet_stamps = wb
                    .sheets
                    .iter()
                    .map(|s| {
                        (
                            s.id,
                            s.rows.layout_epoch(),
                            s.cols.layout_epoch(),
                            s.rows.len(),
                            s.cols.len(),
                            s.name.clone(),
                        )
                    })
                    .collect();
            }
            cache
                .entries
                .entry(scope_sheet)
                .or_default()
                .insert(
                    canonical_name.to_string(),
                    (formula_str.to_string(), parsed.clone()),
                );
        }
        parsed
    }

    /// Looks up the [`FormulaId`] bound to `cell`, if any.
    #[inline]
    pub fn formula_id_at(&self, cell: (SheetId, RowId, ColId)) -> Option<FormulaId> {
        let coord = CellCoord::new(cell.0, cell.1, cell.2);
        self.cell_to_fid.get(&coord).copied()
    }

    #[inline]
    pub(crate) fn has_formula_coord(&self, coord: CellCoord) -> bool {
        self.cell_to_fid.contains_key(&coord)
    }

    #[inline]
    pub(crate) fn has_unattached_formulas(&self) -> bool {
        !self.needs_initial_eval_coords.is_empty()
    }

    #[inline]
    pub(crate) fn has_any_spills(&self) -> bool {
        self.spills.has_spread() || !self.circular_spill_ghosts.is_empty()
    }

    #[inline]
    pub(crate) fn has_any_active_circular(&self) -> bool {
        !self.active_circulars.is_empty()
    }

    /// Formulas in the visual column `col` that can depend on another formula, by row.
    pub(crate) fn dependent_formulas_in_column(
        &self,
        sheet: &rspreadsheet_model::SheetStore,
        col: u32,
    ) -> Vec<(u32, CellCoord)> {
        let Some(cid) = sheet.cols.id_at(col) else {
            return Vec::new();
        };
        if self.needs_initial_eval_coords.is_empty() {
            let column = VisualRect {
                top_row: 0,
                left_col: col,
                bottom_row: sheet.rows.len().saturating_sub(1),
                right_col: col,
            };
            let mut out = Vec::new();
            sheet.for_each_cell_in_visual_rect(column, |row, _, rid, cid, view| {
                let c = CellCoord::new(sheet.id, rid, cid);
                if view.formula.is_some() && self.formula_can_depend_on_other_formula(c) {
                    out.push((row, c));
                }
            });
            return out;
        }
        let mut out: Vec<(u32, CellCoord)> = self
            .cell_to_fid
            .keys()
            .filter(|c| c.sheet == sheet.id && c.col == cid)
            .filter(|&&c| self.formula_can_depend_on_other_formula(c))
            .filter_map(|&c| Some((sheet.rows.index_of(c.row)?, c)))
            .collect();
        out.compact_sort_by_key(|&(row, _)| row);
        out
    }

    #[inline]
    pub(crate) fn has_any_circular_spills(&self) -> bool {
        !self.circular_spill_owners.is_empty()
    }

    /// Returns `false` if `coord` is a depth-1 formula whose inputs are exclusively non-formula,
    /// non-spill static point cells (so it can never lie on a directed cycle from `active_stack`).
    #[inline]
    pub(crate) fn formula_can_depend_on_other_formula(&self, coord: CellCoord) -> bool {
        if self.volatiles.contains(&coord) || self.active_circulars.contains(&coord) {
            return true;
        }
        let Some(&fid) = self.cell_to_fid.get(&coord) else {
            return false;
        };
        let Some(entry) = self.formulas.get(&fid) else {
            return false;
        };
        if entry.has_any_rare_deps() {
            return true;
        }
        entry.static_point_precedents.iter().any(|pt| {
            self.cell_to_fid.contains_key(pt)
                || self.spill_owners.contains_key(pt)
                || self.circular_spill_owners.contains_key(pt)
        })
    }

    /// Iterates over active or blocked dynamic-array spill anchor coordinates on `sheet` in
    /// `O(spills)` instead of `O(all_formulas)`.
    pub fn spill_anchors_on_sheet(&self, sheet: SheetId) -> impl Iterator<Item = CellCoord> + '_ {
        self.spills
            .keys()
            .copied()
            .filter(move |c| c.sheet == sheet)
    }

    #[inline]
    pub(crate) fn effective_spill_owner_coord(
        &self,
        wb: &Workbook,
        coord: CellCoord,
    ) -> Option<CellCoord> {
        if !self.spill_owners.is_empty() {
            if let Some(&owner) = self.spill_owners.get(&coord) {
                return Some(owner);
            }
        }
        if !self.circular_spill_owners.is_empty() {
            if let Some(&(owner, dr, dc)) = self.circular_spill_owners.get(&coord) {
                let sheet = wb.sheet(coord.sheet)?;
                let avr = sheet.rows.index_of(owner.row)?;
                let avc = sheet.cols.index_of(owner.col)?;
                let vr = sheet.rows.index_of(coord.row)?;
                let vc = sheet.cols.index_of(coord.col)?;
                if avr.checked_add(dr) == Some(vr) && avc.checked_add(dc) == Some(vc) {
                    return Some(owner);
                }
            }
        }
        None
    }

    #[inline]
    pub(crate) fn is_active_circular_coord(&self, coord: CellCoord) -> bool {
        !self.active_circulars.is_empty() && self.active_circulars.contains(&coord)
    }

    /// Returns `true` if `coord` is currently bound to a volatile formula (`TODAY`, `NOW`, `RAND`, ...).
    #[inline]
    pub fn is_volatile_coord(&self, coord: CellCoord) -> bool {
        !self.volatiles.is_empty() && self.volatiles.contains(&coord)
    }

    pub(crate) fn active_cell_spills_into_rect(
        &self,
        sheet: &rspreadsheet_model::SheetStore,
        anchor: CellCoord,
        rect: VisualRect,
    ) -> bool {
        if anchor.sheet != sheet.id {
            return false;
        }
        if let Some(sp) = self.spills.get(&anchor) {
            for &(gc, _) in &sp.ghost_cells {
                if let (Some(vr), Some(vc)) =
                    (sheet.rows.index_of(gc.row), sheet.cols.index_of(gc.col))
                {
                    if rect.contains(vr, vc) {
                        return true;
                    }
                }
            }
        }
        if let Some(ghosts) = self.circular_spill_ghosts.get(&anchor) {
            if let (Some(avr), Some(avc)) = (
                sheet.rows.index_of(anchor.row),
                sheet.cols.index_of(anchor.col),
            ) {
                for slot in ghosts {
                    if let (Some(vr), Some(vc)) = (
                        sheet.rows.index_of(slot.coord.row),
                        sheet.cols.index_of(slot.coord.col),
                    ) {
                        if avr.checked_add(slot.dr) == Some(vr)
                            && avc.checked_add(slot.dc) == Some(vc)
                            && rect.contains(vr, vc)
                        {
                            return true;
                        }
                    }
                }
            }
        }
        false
    }

    pub(crate) fn for_each_spill_ghost_of_anchor_in_rect<F>(
        &self,
        sheet: &rspreadsheet_model::SheetStore,
        anchor: CellCoord,
        rect: VisualRect,
        mut f: F,
    ) where
        F: FnMut(u32, u32),
    {
        if anchor.sheet != sheet.id {
            return;
        }
        if let Some(sp) = self.spills.get(&anchor) {
            for &(gc, _) in &sp.ghost_cells {
                if let (Some(vr), Some(vc)) =
                    (sheet.rows.index_of(gc.row), sheet.cols.index_of(gc.col))
                {
                    if rect.contains(vr, vc) {
                        f(vr, vc);
                    }
                }
            }
        }
        if let Some(ghosts) = self.circular_spill_ghosts.get(&anchor) {
            if let (Some(avr), Some(avc)) = (
                sheet.rows.index_of(anchor.row),
                sheet.cols.index_of(anchor.col),
            ) {
                for slot in ghosts {
                    if let (Some(vr), Some(vc)) = (
                        sheet.rows.index_of(slot.coord.row),
                        sheet.cols.index_of(slot.coord.col),
                    ) {
                        if avr.checked_add(slot.dr) == Some(vr)
                            && avc.checked_add(slot.dc) == Some(vc)
                            && rect.contains(vr, vc)
                        {
                            f(vr, vc);
                        }
                    }
                }
            }
        }
    }

    pub(crate) fn for_each_circular_spill_in_rect<F>(
        &self,
        sheet: &rspreadsheet_model::SheetStore,
        rect: VisualRect,
        mut f: F,
    ) where
        F: FnMut(CellCoord, CellCoord),
    {
        if self.circular_spill_owners.is_empty() {
            return;
        }
        for (&gc, &(owner, dr, dc)) in &self.circular_spill_owners {
            if gc.sheet == sheet.id {
                if let (Some(avr), Some(avc), Some(vr), Some(vc)) = (
                    sheet.rows.index_of(owner.row),
                    sheet.cols.index_of(owner.col),
                    sheet.rows.index_of(gc.row),
                    sheet.cols.index_of(gc.col),
                ) {
                    if avr.checked_add(dr) == Some(vr)
                        && avc.checked_add(dc) == Some(vc)
                        && rect.contains(vr, vc)
                    {
                        f(gc, owner);
                    }
                }
            }
        }
    }

    fn clear_circular_spill_of_anchor(&mut self, anchor: CellCoord) -> Vec<CellCoord> {
        let Some(ghosts) = self.circular_spill_ghosts.remove(&anchor) else {
            return Vec::new();
        };
        let mut out = Vec::with_capacity(ghosts.len());
        for slot in ghosts {
            if self
                .circular_spill_owners
                .get(&slot.coord)
                .is_some_and(|&(ow, _, _)| ow == anchor)
            {
                self.circular_spill_owners.remove(&slot.coord);
            }
            out.push(slot.coord);
        }
        out
    }

    /// Inspects the parsed [`ExprAst`] of `fid`.
    #[inline]
    pub fn ast_of(&self, fid: FormulaId) -> Option<&ExprAst> {
        self.formulas.get(&fid).map(|e| e.ast.as_ref())
    }

    /// Pre-removal hook shrinking any bound range endpoints intersecting `[start_visual_row .. start_visual_row + count)`
    /// on `target_sheet` (matching Excel's rule: deleting top/bottom rows of `A2:A5` shrinks to `A2:A4`,
    /// while deleting the entire `A2:A5` span marks it `#REF!`).
    ///
    /// Note: Even when callers mutate `SheetStore::remove_row_at` directly without calling this hook,
    /// [`AxisSpanWitness`] shrinks boundary deletions automatically; calling this hook additionally
    /// handles bulk deletions larger than `AxisSpanWitness::CAP` (`64` rows) at once.
    pub fn on_before_remove_rows(
        &mut self,
        wb: &Workbook,
        target_sheet: SheetId,
        start_visual_row: u32,
        count: u32,
    ) {
        let run = (start_visual_row, start_visual_row.saturating_add(count));
        let _ = self.on_before_remove_rows_capturing(wb, target_sheet, &[run]);
    }

    /// Like [`Self::on_before_remove_rows`], returning `(owner_coord, pre_shrink_ast)` ONLY for
    /// formulas whose AST was modified so lightweight single-user Undo can restore exact ranges in
    /// `O(|affected_formulas|)` without cloning the workbook or bootstrapping CRDT.
    pub fn on_before_remove_rows_capturing(
        &mut self,
        wb: &Workbook,
        target_sheet: SheetId,
        runs: &[IndexRun],
    ) -> Vec<(CellCoord, Arc<ExprAst>)> {
        let mut captured = Vec::new();
        if runs.iter().all(|(start, end)| start >= end) {
            return captured;
        }
        let Some(sheet) = wb.sheet(target_sheet) else {
            return captured;
        };
        let fids: Vec<FormulaId> = self.formulas.keys().copied().collect();
        for fid in fids {
            let owner = self.formulas[&fid].owner;
            let orig_arc = Arc::clone(&self.formulas[&fid].ast);
            if !removal_may_change_ast(wb, owner.sheet, target_sheet, sheet, true, runs, &orig_arc) {
                continue;
            }
            let mut ast_clone = (*orig_arc).clone();
            let mut changed = false;
            upgrade_ast_pending_tails_on_sheet(
                wb,
                owner.sheet,
                target_sheet,
                sheet,
                true,
                &mut ast_clone,
                &mut changed,
            );
            shrink_ast_ranges_before_row_removal(
                wb,
                owner.sheet,
                target_sheet,
                sheet,
                runs,
                &mut ast_clone,
                &mut changed,
            );
            if changed {
                captured.push((owner, orig_arc));
                self.replace_entry_ast_and_static_edges(wb, fid, Arc::new(ast_clone));
            }
        }
        captured
    }

    /// Pre-removal hook shrinking any bound range endpoints intersecting `[start_visual_col .. start_visual_col + count)`
    /// on `target_sheet` (matching Excel's rule: deleting left/right columns of `B1:E1` shrinks to `B1:D1`,
    /// while deleting the entire `B1:E1` span marks it `#REF!`).
    pub fn on_before_remove_cols(
        &mut self,
        wb: &Workbook,
        target_sheet: SheetId,
        start_visual_col: u32,
        count: u32,
    ) {
        let run = (start_visual_col, start_visual_col.saturating_add(count));
        let _ = self.on_before_remove_cols_capturing(wb, target_sheet, &[run]);
    }

    /// Like [`Self::on_before_remove_cols`], returning `(owner_coord, pre_shrink_ast)` ONLY for
    /// formulas whose AST was modified.
    pub fn on_before_remove_cols_capturing(
        &mut self,
        wb: &Workbook,
        target_sheet: SheetId,
        runs: &[IndexRun],
    ) -> Vec<(CellCoord, Arc<ExprAst>)> {
        let mut captured = Vec::new();
        if runs.iter().all(|(start, end)| start >= end) {
            return captured;
        }
        let Some(sheet) = wb.sheet(target_sheet) else {
            return captured;
        };
        let fids: Vec<FormulaId> = self.formulas.keys().copied().collect();
        for fid in fids {
            let owner = self.formulas[&fid].owner;
            let orig_arc = Arc::clone(&self.formulas[&fid].ast);
            if !removal_may_change_ast(wb, owner.sheet, target_sheet, sheet, false, runs, &orig_arc) {
                continue;
            }
            let mut ast_clone = (*orig_arc).clone();
            let mut changed = false;
            upgrade_ast_pending_tails_on_sheet(
                wb,
                owner.sheet,
                target_sheet,
                sheet,
                false,
                &mut ast_clone,
                &mut changed,
            );
            shrink_ast_ranges_before_col_removal(
                wb,
                owner.sheet,
                target_sheet,
                sheet,
                runs,
                &mut ast_clone,
                &mut changed,
            );
            if changed {
                captured.push((owner, orig_arc));
                self.replace_entry_ast_and_static_edges(wb, fid, Arc::new(ast_clone));
            }
        }
        captured
    }

    /// Restores pre-shrink [`ExprAst`]s captured by [`Self::on_before_remove_rows_capturing`] or
    /// [`Self::on_before_remove_cols_capturing`], returning the previous ASTs for Redo.
    pub fn swap_captured_formula_asts(
        &mut self,
        wb: &Workbook,
        saved: Vec<(CellCoord, Arc<ExprAst>)>,
    ) -> Vec<(CellCoord, Arc<ExprAst>)> {
        let mut inverse = Vec::with_capacity(saved.len());
        for (coord, target_ast) in saved {
            if let Some(&fid) = self.cell_to_fid.get(&coord) {
                if let Some(entry) = self.formulas.get(&fid) {
                    inverse.push((coord, Arc::clone(&entry.ast)));
                }
                self.replace_entry_ast_and_static_edges(wb, fid, target_ast);
            }
        }
        inverse
    }

    /// Convenience helper invoking [`Self::on_before_remove_rows`] and removing `count` rows at `start_visual_row` on `wb`.
    pub fn remove_rows_at(
        &mut self,
        wb: &mut Workbook,
        target_sheet: SheetId,
        start_visual_row: u32,
        count: u32,
    ) -> Vec<RowId> {
        self.on_before_remove_rows(wb, target_sheet, start_visual_row, count);
        let mut removed = Vec::with_capacity(count as usize);
        if let Some(sheet) = wb.sheet_mut(target_sheet) {
            for _ in 0..count {
                if let Some(rid) = sheet.remove_row_at(start_visual_row) {
                    removed.push(rid);
                } else {
                    break;
                }
            }
        }
        removed
    }

    /// Convenience helper invoking [`Self::on_before_remove_cols`] and removing `count` columns at `start_visual_col` on `wb`.
    pub fn remove_cols_at(
        &mut self,
        wb: &mut Workbook,
        target_sheet: SheetId,
        start_visual_col: u32,
        count: u32,
    ) -> Vec<ColId> {
        self.on_before_remove_cols(wb, target_sheet, start_visual_col, count);
        let mut removed = Vec::with_capacity(count as usize);
        if let Some(sheet) = wb.sheet_mut(target_sheet) {
            for _ in 0..count {
                if let Some(cid) = sheet.remove_col_at(start_visual_col) {
                    removed.push(cid);
                } else {
                    break;
                }
            }
        }
        removed
    }

    fn replace_entry_ast_and_static_edges(
        &mut self,
        wb: &Workbook,
        fid: FormulaId,
        new_ast: Arc<ExprAst>,
    ) {
        // Out of the table while its edges change, so that neither the entry nor its AST is copied.
        let Some(mut entry) = self.formulas.remove(&fid) else {
            return;
        };
        self.detach_static_edges(&entry);
        let mut pts = Vec::new();
        let mut rngs = Vec::new();
        let mut sps = Vec::new();
        let split =
            collect_static_precedents(wb, entry.owner, &new_ast, &mut pts, &mut rngs, &mut sps);
        if ast_has_pending_tail_or_named_sheet(&new_ast) {
            self.pending_tail_fids.insert(fid);
        } else {
            self.pending_tail_fids.remove(&fid);
        }
        entry.ast = new_ast;
        entry.uncond_points_len = split.uncond_points_u16(pts.len());
        entry.has_conditional_branch = split.has_conditional_branch;
        entry.static_point_precedents = pts.into_boxed_slice();
        entry.set_static_rare(rngs, split.uncond_ranges_len, sps, split.uncond_spills_len);
        self.attach_static_edges(&entry);
        self.formulas.insert(fid, entry);
    }

    /// Returns the active [`VisualRect`] of a spilled dynamic-array anchor cell (if currently spilled without `#SPILL!`).
    pub fn spill_rect_of(
        &self,
        wb: &Workbook,
        anchor: (SheetId, RowId, ColId),
    ) -> Option<VisualRect> {
        let coord = CellCoord::new(anchor.0, anchor.1, anchor.2);
        self.active_spill_rect_for_eval(wb, coord)
    }

    pub(crate) fn active_spill_rect_for_eval(
        &self,
        wb: &Workbook,
        anchor: CellCoord,
    ) -> Option<VisualRect> {
        let sp = self.spills.get(&anchor)?;
        if !sp.is_dynamic_result || !sp.blocked_cells.is_empty() {
            return None;
        }
        let sheet = wb.sheet(anchor.sheet)?;
        let vr = sheet.rows.index_of(anchor.row)?;
        let vc = sheet.cols.index_of(anchor.col)?;
        if sp.ghost_cells.is_empty() {
            return Some(VisualRect {
                top_row: vr,
                left_col: vc,
                bottom_row: vr,
                right_col: vc,
            });
        }
        let mut min_r = vr;
        let mut max_r = vr;
        let mut min_c = vc;
        let mut max_c = vc;
        for &(g, _) in &sp.ghost_cells {
            if let (Some(gr), Some(gc)) = (sheet.rows.index_of(g.row), sheet.cols.index_of(g.col)) {
                min_r = min_r.min(gr);
                max_r = max_r.max(gr);
                min_c = min_c.min(gc);
                max_c = max_c.max(gc);
            }
        }
        Some(VisualRect {
            top_row: min_r,
            left_col: min_c,
            bottom_row: max_r,
            right_col: max_c,
        })
    }

    /// Returns the list of obstructing cells currently blocking `anchor` with `#SPILL!`, if any.
    pub fn spill_blockers_of(&self, anchor: (SheetId, RowId, ColId)) -> Option<&[CellCoord]> {
        let coord = CellCoord::new(anchor.0, anchor.1, anchor.2);
        let sp = self.spills.get(&coord)?;
        if sp.blocked_cells.is_empty() {
            None
        } else {
            Some(&sp.blocked_cells)
        }
    }

    /// If `cell` is currently a non-anchor ghost cell written by a spilled dynamic array,
    /// returns `Some(anchor_coord)`.
    #[inline]
    pub fn is_spill_ghost(&self, cell: (SheetId, RowId, ColId)) -> Option<CellCoord> {
        let coord = CellCoord::new(cell.0, cell.1, cell.2);
        self.spill_owners.get(&coord).copied()
    }

    /// Parses an invariant / OpenXML formula string, strips `_xlfn.`/`_xlws.`/`_xlpm.`, binds coordinates
    /// to stable `RowId`/`ColId`/`SheetId` on `wb`, and updates the dependency DAG.
    pub fn parse_and_bind(
        &mut self,
        wb: &Workbook,
        cell: (SheetId, RowId, ColId),
        formula_src: &str,
    ) -> Result<FormulaId, ParseError> {
        let ast = parse_formula(wb, cell.0, formula_src)?;
        Ok(self.install_bound_ast(wb, CellCoord::new(cell.0, cell.1, cell.2), ast))
    }

    /// Parses a formula string typed in the specified localized [`NumberCulture`].
    pub fn parse_and_bind_localized(
        &mut self,
        wb: &Workbook,
        cell: (SheetId, RowId, ColId),
        formula_src: &str,
        culture: &NumberCulture,
    ) -> Result<FormulaId, ParseError> {
        let ast = parse_formula_with_culture(wb, cell.0, formula_src, culture)?;
        Ok(self.install_bound_ast(wb, CellCoord::new(cell.0, cell.1, cell.2), ast))
    }

    /// Convenience helper that parses & binds `formula_src` AND immediately attaches `Some(fid)` onto `wb`.
    pub fn set_cell_formula(
        &mut self,
        wb: &mut Workbook,
        cell: (SheetId, RowId, ColId),
        formula_src: &str,
    ) -> Result<FormulaId, ParseError> {
        let fid = self.parse_and_bind(wb, cell, formula_src)?;
        if let Some(sheet) = wb.sheet_mut(cell.0) {
            sheet.set_formula(cell.1, cell.2, Some(fid));
        }
        Ok(fid)
    }

    /// Removes any formula bound to `cell`, clearing its DAG edges and any ghost spill cells it owned on `wb`.
    pub fn remove_formula(&mut self, wb: &mut Workbook, cell: (SheetId, RowId, ColId)) {
        let coord = CellCoord::new(cell.0, cell.1, cell.2);
        let cleared = self.clear_spill_of_anchor(wb, coord, &CoordHashSet::default());
        self.pending_wake_coords
            .extend(cleared.into_iter().map(|(g, _)| g));
        let former_circ = self.clear_circular_spill_of_anchor(coord);
        self.pending_wake_coords.extend(former_circ);
        self.spills.remove(&coord);
        self.active_circulars.remove(&coord);
        self.needs_initial_eval_coords.remove(&coord);
        if let Some(fid) = self.cell_to_fid.remove(&coord) {
            self.pending_tail_fids.remove(&fid);
            if let Some(entry) = self.formulas.remove(&fid) {
                self.detach_static_edges(&entry);
                self.detach_dynamic_edges(&entry);
            }
        }
        self.volatiles.remove(&coord);
        self.hidden_row_readers.remove(&coord);
        self.stale_external_cells.remove(&coord);
        self.stale_unparseable_dep_cells.remove(&coord);
        self.stale_downstream_cells.remove(&coord);
        self.stale_external_downstream_cells.remove(&coord);
        if let Some(sheet) = wb.sheet_mut(cell.0) {
            if sheet.get_formula(cell.1, cell.2).is_some() {
                sheet.set_formula(cell.1, cell.2, None);
            }
        }
    }

    /// Pre-reserves hash table capacity before bulk-binding `additional` formulas (e.g. `.xlsx`
    /// hydration), avoiding repeated reallocations and rehashes on large workbooks.
    pub fn reserve_formulas(&mut self, additional: usize) {
        self.formulas.reserve(additional);
        self.cell_to_fid.reserve(additional);
        self.needs_initial_eval_coords.reserve(additional);
        self.point_dependents.reserve(additional);
    }

    /// Marks `fid` as a legacy pre-`XLDAPR` Excel formula (plain `<f>` without `t="array"` or
    /// `XLDAPR` metadata) so multi-cell references in scalar/operator positions evaluate via
    /// Excel implicit intersection instead of Dynamic Array spilling, and never export as
    /// `<f t="array" ref="...">`. Formulas that call a function introduced with dynamic arrays
    /// (`UNIQUE`, `FILTER`, `SEQUENCE`, `XLOOKUP`, etc.) always remain dynamic arrays regardless of `legacy`,
    /// because files from other programs often leave the metadata out.
    pub fn set_legacy_implicit_intersection(&mut self, fid: FormulaId, legacy: bool) {
        if let Some(entry) = self.formulas.get_mut(&fid) {
            let effective = legacy && !entry.ast.calls_dynamic_array_era_function();
            entry.legacy_implicit_intersection = effective;
            if effective {
                entry.last_was_dynamic_array = false;
            }
        }
    }

    /// Returns `true` if `fid` is currently evaluated with legacy Excel implicit intersection.
    #[inline]
    pub fn is_legacy_implicit_intersection(&self, fid: FormulaId) -> bool {
        self.formulas
            .get(&fid)
            .is_some_and(|e| e.legacy_implicit_intersection)
    }

    /// Binds an already parsed formula to `owner`; [`Self::parse_and_bind`] does both.
    pub fn install_bound_ast(&mut self, wb: &Workbook, owner: CellCoord, mut ast: ExprAst) -> FormulaId {
        refine_unqualified_structured_refs(wb, owner, &mut ast);
        let fid = if let Some(&existing_fid) = self.cell_to_fid.get(&owner) {
            if let Some(old_entry) = self.formulas.remove(&existing_fid) {
                self.detach_static_edges(&old_entry);
                self.detach_dynamic_edges(&old_entry);
            }
            existing_fid
        } else {
            let id = FormulaId(self.next_fid);
            self.next_fid = self
                .next_fid
                .checked_add(1)
                .expect("FormulaId space exhausted");
            self.cell_to_fid.insert(owner, id);
            id
        };

        self.active_circulars.remove(&owner);
        let former_circ = self.clear_circular_spill_of_anchor(owner);
        self.pending_wake_coords.extend(former_circ);
        let is_volatile = ast.contains_volatile();
        let reads_hidden_rows = ast_calls_subtotal_or_aggregate(&ast);
        let is_layout_sensitive = ast.is_layout_sensitive();
        let last_was_dynamic_array = ast.is_static_dynamic_array();
        if ast_has_pending_tail_or_named_sheet(&ast) {
            self.pending_tail_fids.insert(fid);
        } else {
            self.pending_tail_fids.remove(&fid);
        }

        let mut static_points = Vec::new();
        let mut static_ranges = Vec::new();
        let mut static_spills = Vec::new();
        let split = collect_static_precedents(
            wb,
            owner,
            &ast,
            &mut static_points,
            &mut static_ranges,
            &mut static_spills,
        );

        let rare = if static_ranges.is_empty() && static_spills.is_empty() {
            None
        } else {
            Some(Box::new(FormulaRareDeps {
                static_range_precedents: static_ranges,
                static_spill_precedents: static_spills,
                uncond_ranges_len: split.uncond_ranges_len,
                uncond_spills_len: split.uncond_spills_len,
                dynamic_precedents: Vec::new(),
                dynamic_spill_precedents: Vec::new(),
            }))
        };

        let uncond_points_len = split.uncond_points_u16(static_points.len());
        let entry = FormulaEntry {
            owner,
            ast: Arc::new(ast),
            static_point_precedents: static_points.into_boxed_slice(),
            rare,
            uncond_points_len,
            has_conditional_branch: split.has_conditional_branch,
            is_layout_sensitive,
            needs_initial_eval: true,
            last_was_dynamic_array,
            legacy_implicit_intersection: false,
        };

        self.attach_static_edges(&entry);
        self.needs_initial_eval_coords.insert(owner);
        if is_volatile {
            self.volatiles.insert(owner);
        } else {
            self.volatiles.remove(&owner);
        }
        if reads_hidden_rows {
            self.hidden_row_readers.insert(owner);
        } else {
            self.hidden_row_readers.remove(&owner);
        }
        self.formulas.insert(fid, entry);
        fid
    }

    /// Whether binding the same AST to `owner` again would change nothing: the formula neither
    /// spills nor takes part in a cycle, and its last calculation added no ranges of its own.
    pub fn is_settled_binding(&self, owner: CellCoord, fid: FormulaId) -> bool {
        self.cell_to_fid.get(&owner) == Some(&fid)
            && !self.active_circulars.contains(&owner)
            && !self.spills.contains_key(&owner)
            && !self.circular_spill_ghosts.contains_key(&owner)
            && self.formulas.get(&fid).is_some_and(|entry| {
                entry.dynamic_deps().is_empty()
                    && entry.dynamic_spills().is_empty()
                    && !entry.last_was_dynamic_array
                    && !entry.ast.is_static_dynamic_array()
            })
    }

    /// Cells to calculate again because rows were hidden or shown since the last call.
    pub fn take_hidden_row_readers(&mut self, wb: &Workbook) -> Vec<(SheetId, RowId, ColId)> {
        if self.hidden_row_readers.is_empty() {
            return Vec::new();
        }
        let now: CoordHashMap<SheetId, u64> = wb
            .sheets
            .iter()
            .map(|sheet| {
                let sum = sheet.rows.hidden().fold(0u64, |sum, (row, metric)| {
                    let mut hasher = std::collections::hash_map::DefaultHasher::new();
                    (row, metric.hidden_by_hand, metric.hidden_by_filter, sheet.is_filtering())
                        .hash(&mut hasher);
                    sum.wrapping_add(hasher.finish())
                });
                (sheet.id, sum)
            })
            .collect();
        if now == self.last_hidden_rows {
            return Vec::new();
        }
        self.last_hidden_rows = now;
        self.hidden_row_readers.iter().map(|c| (c.sheet, c.row, c.col)).collect()
    }

    fn forget_watched_rects(&mut self) {
        self.watched_rects
            .get_mut()
            .unwrap_or_else(std::sync::PoisonError::into_inner)
            .clear();
    }

    fn watched_rects_on(&self, sheet: &rspreadsheet_model::SheetStore) -> Arc<WatchedRects> {
        let axes = [
            (sheet.rows.layout_epoch(), sheet.rows.len()),
            (sheet.cols.layout_epoch(), sheet.cols.len()),
        ];
        let known = self.watched_rects.read().ok().and_then(|all| all.get(&sheet.id).cloned());
        if let Some(known) = known.filter(|k| k.axes == axes) {
            return known;
        }
        let watchers = self.range_watchers.get(&sheet.id).map_or(&[][..], |list| &list[..]);
        let resolved = Arc::new(WatchedRects::build(axes, sheet, watchers));
        if let Ok(mut all) = self.watched_rects.write() {
            all.insert(sheet.id, Arc::clone(&resolved));
        }
        resolved
    }

    fn attach_static_edges(&mut self, entry: &FormulaEntry) {
        self.forget_watched_rects();
        for &pt in &entry.static_point_precedents {
            self.point_dependents
                .entry(pt)
                .or_default()
                .insert(entry.owner);
        }
        for (sid, rng) in entry.static_ranges() {
            self.range_watchers
                .entry(*sid)
                .or_default()
                .push((entry.owner, rng.clone()));
        }
        for &sp in entry.static_spills() {
            self.spill_dependents
                .entry(sp)
                .or_default()
                .insert(entry.owner);
        }
    }

    fn detach_static_edges(&mut self, entry: &FormulaEntry) {
        self.forget_watched_rects();
        for pt in &entry.static_point_precedents {
            if let Some(set) = self.point_dependents.get_mut(pt) {
                set.remove(&entry.owner);
                if set.is_empty() {
                    self.point_dependents.remove(pt);
                }
            }
        }
        for (sid, _) in entry.static_ranges() {
            if let Some(vec) = self.range_watchers.get_mut(sid) {
                vec.remove_owner(&entry.owner);
            }
        }
        for sp in entry.static_spills() {
            if let Some(set) = self.spill_dependents.get_mut(sp) {
                set.remove(&entry.owner);
                if set.is_empty() {
                    self.spill_dependents.remove(sp);
                }
            }
        }
    }

    fn detach_dynamic_edges(&mut self, entry: &FormulaEntry) {
        for dep in entry.dynamic_deps() {
            if let Some(vec) = self.dynamic_watchers.get_mut(&dep.sheet) {
                vec.remove_owner(&entry.owner);
            }
        }
        for sp in entry.dynamic_spills() {
            if let Some(set) = self.spill_dependents.get_mut(sp) {
                set.remove(&entry.owner);
                if set.is_empty() {
                    self.spill_dependents.remove(sp);
                }
            }
        }
    }

    fn update_dynamic_edges(
        &mut self,
        fid: FormulaId,
        new_dyn: Vec<DynamicDep>,
        new_spills: Vec<CellCoord>,
    ) {
        let Some(entry) = self.formulas.get(&fid) else {
            return;
        };
        if entry.dynamic_deps() == new_dyn.as_slice()
            && entry.dynamic_spills() == new_spills.as_slice()
        {
            return;
        }
        let owner = entry.owner;
        let old_dyn: Vec<DynamicDep> = entry.dynamic_deps().to_vec();
        let old_spills: Vec<CellCoord> = entry.dynamic_spills().to_vec();
        for dep in &old_dyn {
            if let Some(vec) = self.dynamic_watchers.get_mut(&dep.sheet) {
                vec.remove_owner(&owner);
            }
        }
        for sp in &old_spills {
            if let Some(set) = self.spill_dependents.get_mut(sp) {
                set.remove(&owner);
                if set.is_empty() {
                    self.spill_dependents.remove(sp);
                }
            }
        }
        for dep in &new_dyn {
            self.dynamic_watchers
                .entry(dep.sheet)
                .or_default()
                .push((owner, dep.rect));
        }
        for &sp in &new_spills {
            self.spill_dependents
                .entry(sp)
                .or_default()
                .insert(owner);
        }
        if let Some(entry_mut) = self.formulas.get_mut(&fid) {
            entry_mut.set_dynamic_rare(new_dyn, new_spills);
        }
    }

    /// Formats `fid` in either `FormulaDialect::DisplayLocale` (`=XLOOKUP(...)`) or
    /// `FormulaDialect::OpenXmlXlfn` (`_xlfn.XLOOKUP(...)` without leading `'='`).
    pub fn format_formula(&self, wb: &Workbook, fid: FormulaId, mode: FormulaDialect) -> String {
        let Some(entry) = self.formulas.get(&fid) else {
            return String::new();
        };
        format_expr_ast(wb, entry.owner.sheet, &entry.ast, mode, &self.culture)
    }

    /// Exports OpenXML `<f>` metadata (`xml_formula`, `is_dynamic_array`, `spill_ref`).
    pub fn formula_export(&self, wb: &Workbook, fid: FormulaId) -> Option<FormulaExport> {
        let entry = self.formulas.get(&fid)?;
        let xml_formula = self.format_formula(wb, fid, FormulaDialect::OpenXmlXlfn);
        if entry.legacy_implicit_intersection {
            return Some(FormulaExport {
                xml_formula,
                is_dynamic_array: false,
                spill_ref: None,
            });
        }
        let active_spill = self.active_spill_rect_for_eval(wb, entry.owner);
        let has_multi_cell_spill = active_spill.is_some_and(|r| !r.is_single_cell());
        let is_dynamic_array = entry.ast.is_static_dynamic_array()
            || (entry.last_was_dynamic_array && has_multi_cell_spill);

        let spill_ref = if is_dynamic_array {
            if let Some(rect) = active_spill {
                if rect.is_single_cell() {
                    Some(format_a1(rect.top_row, rect.left_col, false, false))
                } else {
                    Some(format!(
                        "{}:{}",
                        format_a1(rect.top_row, rect.left_col, false, false),
                        format_a1(rect.bottom_row, rect.right_col, false, false)
                    ))
                }
            } else if let Some(sheet) = wb.sheet(entry.owner.sheet) {
                if let (Some(vr), Some(vc)) = (
                    sheet.rows.index_of(entry.owner.row),
                    sheet.cols.index_of(entry.owner.col),
                ) {
                    Some(format_a1(vr, vc, false, false))
                } else {
                    None
                }
            } else {
                None
            }
        } else {
            None
        };

        Some(FormulaExport {
            xml_formula,
            is_dynamic_array,
            spill_ref,
        })
    }

    /// Recalculates every registered formula in the workbook.
    pub fn recalculate_all(&mut self, wb: &mut Workbook) -> RecalcReport {
        if let Ok(mut caches) = self.sheet_row_caches.write() {
            caches.clear();
        }
        let mut all_coords: Vec<CellCoord> = self.cell_to_fid.keys().copied().collect();
        sort_coords_deterministic(wb, &mut all_coords);
        let all_owners: Vec<(SheetId, RowId, ColId)> = all_coords
            .into_iter()
            .map(|c| (c.sheet, c.row, c.col))
            .collect();
        self.needs_initial_eval_coords.clear();
        for entry in self.formulas.values_mut() {
            entry.needs_initial_eval = true;
            self.needs_initial_eval_coords.insert(entry.owner);
        }
        self.recalculate_dirty(wb, &all_owners)
    }

    /// Incrementally recalculates only the dirty subgraph reachable from `dirty_seeds` plus
    /// `volatile` formulas, pruning downstream propagation whenever `old_value == new_value`,
    /// safely catching static & dynamic circular references (`#CALC!`), and managing dynamic-array spills.
    pub fn recalculate_dirty(
        &mut self,
        wb: &mut Workbook,
        dirty_seeds: &[(SheetId, RowId, ColId)],
    ) -> RecalcReport {
        self.recalculate_dirty_inner(wb, dirty_seeds, None)
    }

    /// Incrementally recalculates `dirty_seeds` and any non-excluded volatile formulas, keeping
    /// file-cached volatile cells in `excluded_volatiles` untouched unless explicitly seeded.
    pub fn recalculate_dirty_excluding_volatiles(
        &mut self,
        wb: &mut Workbook,
        dirty_seeds: &[(SheetId, RowId, ColId)],
        excluded_volatiles: &HashSet<CellCoord>,
    ) -> RecalcReport {
        let excl = if excluded_volatiles.is_empty() {
            None
        } else {
            Some(excluded_volatiles)
        };
        self.recalculate_dirty_inner(wb, dirty_seeds, excl)
    }

    fn recalculate_dirty_inner(
        &mut self,
        wb: &mut Workbook,
        dirty_seeds: &[(SheetId, RowId, ColId)],
        excluded_volatiles: Option<&HashSet<CellCoord>>,
    ) -> RecalcReport {
        let mut report = RecalcReport::default();
        let seed_set: CoordHashSet<CellCoord> = dirty_seeds
            .iter()
            .map(|&(s, r, c)| CellCoord::new(s, r, c))
            .collect();
        for &seed in &seed_set {
            self.sync_cached_row_mutation(wb, seed.sheet, seed.row);
        }

        // Step 0: Detect sheet axis layout shifts (`insert_rows_at`, `remove_row_at`, `move_row`),
        // deleted sheets, or out-of-band `SheetStore` formula clears in `O(sheets)` BEFORE touching
        // any formula entries!
        let mut shifted_sheets = CoordHashSet::default();
        let mut formula_cleared_sheets = CoordHashSet::default();
        for sheet in &wb.sheets {
            let cur_epochs = (sheet.rows.layout_epoch(), sheet.cols.layout_epoch());
            let prev = self.last_sheet_epochs.insert(sheet.id, cur_epochs);
            if let Some(prev_epochs) = prev {
                if prev_epochs != cur_epochs {
                    shifted_sheets.insert(sheet.id);
                }
            }
            let cur_fc_epoch = sheet.formula_clear_epoch();
            let prev_fc = self
                .last_sheet_formula_clear_epochs
                .insert(sheet.id, cur_fc_epoch);
            if prev_fc.is_some_and(|p| p != cur_fc_epoch) || (prev_fc.is_none() && cur_fc_epoch > 1)
            {
                formula_cleared_sheets.insert(sheet.id);
            }
        }
        let live_sheet_ids: CoordHashSet<SheetId> = wb.sheets.iter().map(|s| s.id).collect();
        let mut had_deleted_sheet = false;
        self.last_sheet_epochs.retain(|sid, _| {
            let keep = live_sheet_ids.contains(sid);
            if !keep {
                had_deleted_sheet = true;
            }
            keep
        });
        self.last_sheet_formula_clear_epochs
            .retain(|sid, _| live_sheet_ids.contains(sid));
        if had_deleted_sheet {
            if let Ok(mut caches) = self.sheet_row_caches.write() {
                caches.retain(|sid, _| live_sheet_ids.contains(sid));
            }
        }

        // Step 1: Upgrade any `PendingTail`/`BoundSheet::Named` bindings or shrunk boundary witnesses
        // ONLY when such formulas exist or a sheet axis actually shifted (O(1) skip on steady-state edits!).
        if !self.pending_tail_fids.is_empty() || !shifted_sheets.is_empty() {
            self.upgrade_pending_tail_bindings(wb, &shifted_sheets);
        }

        // Step 2: Detect formulas overwritten on `SheetStore` by plain constants or deleted rows/cols.
        // Fast O(|dirty_seeds|) path when no sheet deleted rows/cols/sheets or cleared formulas out-of-band!
        let mut worklist: VecDeque<CellCoord> = VecDeque::new();
        let mut queued: CoordHashSet<CellCoord> = CoordHashSet::default();
        let queued_index = RefCell::new(QueuedSpatialIndex::default());

        let mut overwritten_formulas = Vec::new();
        if had_deleted_sheet || !shifted_sheets.is_empty() || !formula_cleared_sheets.is_empty() {
            for (&coord, &fid) in &self.cell_to_fid {
                let Some(entry) = self.formulas.get(&fid) else {
                    continue;
                };
                let Some(sheet) = wb.sheet(coord.sheet) else {
                    overwritten_formulas.push(coord);
                    continue;
                };
                if !sheet.rows.contains(coord.row) || !sheet.cols.contains(coord.col) {
                    overwritten_formulas.push(coord);
                    continue;
                }
                if !entry.needs_initial_eval && sheet.get_formula(coord.row, coord.col) != Some(fid)
                {
                    overwritten_formulas.push(coord);
                }
            }
        } else {
            for &coord in &seed_set {
                let Some(&fid) = self.cell_to_fid.get(&coord) else {
                    continue;
                };
                let Some(entry) = self.formulas.get(&fid) else {
                    continue;
                };
                let Some(sheet) = wb.sheet(coord.sheet) else {
                    overwritten_formulas.push(coord);
                    continue;
                };
                if !sheet.rows.contains(coord.row) || !sheet.cols.contains(coord.col) {
                    overwritten_formulas.push(coord);
                    continue;
                }
                if !entry.needs_initial_eval && sheet.get_formula(coord.row, coord.col) != Some(fid)
                {
                    overwritten_formulas.push(coord);
                }
            }
        }
        for coord in overwritten_formulas {
            self.remove_formula(wb, (coord.sheet, coord.row, coord.col));
        }

        let mut init_work: Vec<CellCoord> = Vec::new();
        if self.spills.has_spread() || !self.circular_spill_ghosts.is_empty() {
            let mut spill_work = VecDeque::new();
            self.reconcile_spill_edits(wb, &seed_set, &mut spill_work, &mut queued);
            init_work.extend(spill_work);
        }

        // Sync formula_clear_epochs after any `remove_formula` called above so the next edit stays on the fast path.
        for sheet in &wb.sheets {
            self.last_sheet_formula_clear_epochs
                .insert(sheet.id, sheet.formula_clear_epoch());
        }

        // Step 4: Two-wave worklist seeding sorted deterministically by `(sheet, visual_row, visual_col)`
        // so evaluation order is 100% invariant to `HashMap`/`HashSet` seed and cell entry order.
        if had_deleted_sheet || !shifted_sheets.is_empty() {
            for entry in self.formulas.values() {
                if entry.needs_initial_eval {
                    if queued.insert(entry.owner) {
                        init_work.push(entry.owner);
                    }
                    continue;
                }
                if self.volatiles.contains(&entry.owner) {
                    continue;
                }
                if (seed_set.contains(&entry.owner)
                    || had_deleted_sheet
                    || entry.is_layout_sensitive
                    || shifted_sheets.contains(&entry.owner.sheet)
                    || ast_has_broken_ref(wb, entry.owner, &entry.ast))
                    && queued.insert(entry.owner)
                {
                    init_work.push(entry.owner);
                }
            }
        } else {
            for &coord in &self.needs_initial_eval_coords {
                if self.cell_to_fid.contains_key(&coord) && queued.insert(coord) {
                    init_work.push(coord);
                }
            }
            for &seed in &seed_set {
                if self.cell_to_fid.contains_key(&seed)
                    && !self.volatiles.contains(&seed)
                    && queued.insert(seed)
                {
                    init_work.push(seed);
                }
            }
        }

        for &seed in &seed_set {
            let mut seed_deps = VecDeque::new();
            let mut seed_dep_set = CoordHashSet::default();
            self.collect_formula_output_dependents(wb, seed, &mut seed_deps, &mut seed_dep_set);
            for dep in seed_deps {
                if !self.volatiles.contains(&dep) && queued.insert(dep) {
                    init_work.push(dep);
                }
            }
        }
        if !self.pending_wake_coords.is_empty() {
            let pending_wakes: Vec<CellCoord> = self.pending_wake_coords.drain().collect();
            for wc in pending_wakes {
                let mut wake_deps = VecDeque::new();
                let mut wake_set = CoordHashSet::default();
                self.collect_direct_dependents_of_cell(wb, wc, &mut wake_deps, &mut wake_set);
                for dep in wake_deps {
                    if !self.volatiles.contains(&dep) && queued.insert(dep) {
                        init_work.push(dep);
                    }
                }
            }
        }
        sort_coords_deterministic(wb, &mut init_work);
        for c in init_work {
            queued_index.borrow_mut().record_queued(wb, c);
            worklist.push_back(c);
        }

        let is_skipped_volatile = |vc: &CellCoord| -> bool {
            excluded_volatiles.is_some_and(|ex| ex.contains(vc) && !seed_set.contains(vc))
        };
        let has_live_volatiles = !self.volatiles.is_empty()
            && self
                .volatiles
                .iter()
                .any(|vc| !is_skipped_volatile(vc) && self.cell_to_fid.contains_key(vc));
        if worklist.is_empty() && !has_live_volatiles {
            self.populate_report_active_states(&CoordHashSet::default(), &mut report);
            self.refresh_stale_downstream_cells(wb);
            return report;
        }

        // Step 5: Heap-stack wavefront evaluation with on-demand precedent ordering, runtime cycle reachability,
        // two-wave volatile scheduling, unrestricted precedent-change requeueing, and value-equality pruning!
        let mut evaluated_this_pass: CoordHashSet<CellCoord> = CoordHashSet::default();
        let mut requeue_counts: CoordHashMap<CellCoord, u8> = CoordHashMap::default();
        let mut probed_dyn_cycles: CoordHashSet<(CellCoord, CellCoord)> = CoordHashSet::default();
        let mut overlay_values: CoordHashMap<CellCoord, EvalScalar> = CoordHashMap::default();
        let mut overlay_index = OverlaySheetIndex::default();
        let pass_caches = RefCell::new(RecalcPassCaches::default());
        let mut changed_set: CoordHashSet<CellCoord> = CoordHashSet::default();
        let mut circular_set: CoordHashSet<CellCoord> = CoordHashSet::default();
        let mut volatiles_seeded = false;

        loop {
            while let Some(cell) = worklist.pop_front() {
                if evaluated_this_pass.contains(&cell) || !self.cell_to_fid.contains_key(&cell) {
                    continue;
                }
                self.evaluate_cell_iterative(
                    wb,
                    cell,
                    &seed_set,
                    &mut worklist,
                    &mut queued,
                    &queued_index,
                    &mut evaluated_this_pass,
                    &mut requeue_counts,
                    &mut probed_dyn_cycles,
                    &mut overlay_values,
                    &mut overlay_index,
                    &pass_caches,
                    &mut changed_set,
                    &mut circular_set,
                    &mut report,
                );
            }

            if !volatiles_seeded {
                volatiles_seeded = true;
                let mut vol_wave: Vec<CellCoord> = Vec::new();
                for &vc in &self.volatiles {
                    if !is_skipped_volatile(&vc)
                        && self.cell_to_fid.contains_key(&vc)
                        && !evaluated_this_pass.contains(&vc)
                    {
                        vol_wave.push(vc);
                    }
                }
                sort_coords_deterministic(wb, &mut vol_wave);
                for vc in vol_wave {
                    queued.insert(vc);
                    worklist.push_back(vc);
                    queued_index.borrow_mut().record_queued(wb, vc);
                }
                if !worklist.is_empty() {
                    continue;
                }
            }
            break;
        }

        // Sync formula_clear_epochs after commits (e.g., if spill clears occurred).
        for sheet in &wb.sheets {
            self.last_sheet_formula_clear_epochs
                .insert(sheet.id, sheet.formula_clear_epoch());
        }

        let mut changed_vec: Vec<CellCoord> = changed_set.into_iter().collect();
        changed_vec.compact_sort();
        report.changed_cells = changed_vec;

        self.populate_report_active_states(&circular_set, &mut report);
        self.refresh_stale_downstream_cells(wb);
        report
    }

    pub(crate) fn sync_cached_row_mutation(
        &self,
        wb: &Workbook,
        sheet_id: SheetId,
        row_id: RowId,
    ) {
        let Ok(mut guard) = self.sheet_row_caches.write() else {
            return;
        };
        let Some(entry) = guard.get_mut(&sheet_id) else {
            return;
        };
        let Some(sheet) = wb.sheet(sheet_id) else {
            guard.remove(&sheet_id);
            return;
        };
        if entry.rows_epoch != sheet.rows.layout_epoch() {
            if sheet.has_row_data(row_id) {
                if !entry.rows.iter().any(|&(_, r)| r == row_id) {
                    if let Some(vr) = sheet.rows.index_of(row_id) {
                        entry.rows.push((vr, row_id));
                    }
                }
            } else {
                entry.rows.retain(|&(_, r)| r != row_id);
            }
            return;
        }
        if sheet.has_row_data(row_id) {
            if let Some(vr) = sheet.rows.index_of(row_id) {
                match entry.rows.binary_search_by_key(&vr, |&(v, _)| v) {
                    Ok(idx) => entry.rows[idx] = (vr, row_id),
                    Err(idx) => entry.rows.insert(idx, (vr, row_id)),
                }
            }
        } else if let Some(vr) = sheet.rows.index_of(row_id) {
            if let Ok(idx) = entry.rows.binary_search_by_key(&vr, |&(v, _)| v) {
                entry.rows.remove(idx);
            }
        } else {
            entry.rows.retain(|&(_, r)| r != row_id);
        }
    }

    /// Visits populated cells inside `rect` on a local sparse worksheet (`64 < pop <= 8_192`)
    /// using the set-cardinality-verified populated-row index (`S_cached <= S_actual && |S_cached| == |S_actual|`).
    /// Never holds the `RwLock` guard while invoking `f`.
    pub(crate) fn visit_verified_sparse_rows<F>(
        &self,
        sheet: &rspreadsheet_model::SheetStore,
        pop: usize,
        rect: VisualRect,
        mut f: F,
    ) where
        F: FnMut(u32, u32, RowId, ColId, rspreadsheet_model::CellView),
    {
        let r_start = rect.top_row;
        let r_end = rect.bottom_row.min(sheet.rows.len() - 1);
        let c_start = rect.left_col;
        let c_end = rect.right_col.min(sheet.cols.len() - 1);
        let cur_epoch = sheet.rows.layout_epoch();

        let mut stack_vrs = [0u32; 512];
        let mut heap_vrs: Vec<u32> = Vec::new();
        let mut vr_count = 0usize;

        {
            let Ok(mut guard) = self.sheet_row_caches.write() else {
                sheet.for_each_cell_in_visual_rect(rect, f);
                return;
            };

            let mut hit = false;
            if let Some(entry) = guard.get_mut(&sheet.id) {
                if entry.rows.len() == pop
                    && entry.rows.iter().all(|&(_, rid)| sheet.has_row_data(rid))
                {
                    if entry.rows_epoch != cur_epoch {
                        let mut all_resolved = true;
                        for slot in &mut entry.rows {
                            if let Some(vr) = sheet.rows.index_of(slot.1) {
                                slot.0 = vr;
                            } else {
                                all_resolved = false;
                                break;
                            }
                        }
                        if all_resolved {
                            entry.rows.compact_sort_by_key(|&(vr, _)| vr);
                            entry.rows_epoch = cur_epoch;
                            hit = true;
                        }
                    } else {
                        hit = true;
                    }
                }
            }

            if !hit {
                let full_rect = VisualRect {
                    top_row: 0,
                    left_col: 0,
                    bottom_row: sheet.rows.len() - 1,
                    right_col: sheet.cols.len() - 1,
                };
                let mut rows: Vec<(u32, RowId)> = Vec::with_capacity(pop);
                sheet.for_each_cell_in_visual_rect(full_rect, |vr, _vc, rid, _cid, _view| {
                    if rows.last().map_or(true, |&(last_vr, _)| last_vr != vr) {
                        rows.push((vr, rid));
                    }
                });
                guard.insert(
                    sheet.id,
                    CachedPopulatedRows {
                        rows_epoch: cur_epoch,
                        rows,
                    },
                );
            }

            if let Some(entry) = guard.get(&sheet.id) {
                let lo = entry.rows.partition_point(|&(vr, _)| vr < r_start);
                let hi = entry.rows.partition_point(|&(vr, _)| vr <= r_end);
                let slice = &entry.rows[lo..hi];
                vr_count = slice.len();
                if vr_count <= stack_vrs.len() {
                    for (dst, &(vr, _)) in stack_vrs[..vr_count].iter_mut().zip(slice.iter()) {
                        *dst = vr;
                    }
                } else {
                    heap_vrs.reserve(vr_count);
                    for &(vr, _) in slice {
                        heap_vrs.push(vr);
                    }
                }
            }
        }

        let vrs: &[u32] = if vr_count <= stack_vrs.len() {
            &stack_vrs[..vr_count]
        } else {
            &heap_vrs
        };
        for &vr in vrs {
            let row_rect = VisualRect {
                top_row: vr,
                left_col: c_start,
                bottom_row: vr,
                right_col: c_end,
            };
            sheet.for_each_cell_in_visual_rect(row_rect, &mut f);
        }
    }

    fn populate_report_active_states(
        &mut self,
        pass_circulars: &CoordHashSet<CellCoord>,
        report: &mut RecalcReport,
    ) {
        self.active_circulars
            .retain(|c| self.cell_to_fid.contains_key(c));
        let mut circ_union: CoordHashSet<CellCoord> = self.active_circulars.clone();
        for &c in pass_circulars {
            if self.cell_to_fid.contains_key(&c) {
                circ_union.insert(c);
                self.active_circulars.insert(c);
            }
        }
        let mut circ_vec: Vec<CellCoord> = circ_union.into_iter().collect();
        circ_vec.compact_sort();
        report.circular_cells = circ_vec;

        let mut conflicts: Vec<(CellCoord, Vec<CellCoord>)> = self
            .spills
            .iter()
            .filter(|(_, sp)| !sp.blocked_cells.is_empty())
            .map(|(&anchor, sp)| (anchor, sp.blocked_cells.clone()))
            .collect();
        conflicts.compact_sort_by_key(|(a, _)| *a);
        report.spill_conflicts = conflicts;
    }

    /// Evaluates `root_cell` and any on-demand dirty precedents iteratively using an explicit
    /// heap work-stack (`0` Rust call-stack recursion, so linear chains of `1,000`–`50,000+` rows
    /// evaluate cleanly on `1 MiB` WASM stacks without false `#CALC!` depth cutoffs).
    #[allow(clippy::too_many_arguments)]
    fn evaluate_cell_iterative(
        &mut self,
        wb: &mut Workbook,
        root_cell: CellCoord,
        seed_set: &CoordHashSet<CellCoord>,
        worklist: &mut VecDeque<CellCoord>,
        queued: &mut CoordHashSet<CellCoord>,
        queued_index: &RefCell<QueuedSpatialIndex>,
        evaluated_this_pass: &mut CoordHashSet<CellCoord>,
        requeue_counts: &mut CoordHashMap<CellCoord, u8>,
        probed_dyn_cycles: &mut CoordHashSet<(CellCoord, CellCoord)>,
        overlay_values: &mut CoordHashMap<CellCoord, EvalScalar>,
        overlay_index: &mut OverlaySheetIndex,
        pass_caches: &RefCell<RecalcPassCaches>,
        changed_set: &mut CoordHashSet<CellCoord>,
        circular_set: &mut CoordHashSet<CellCoord>,
        report: &mut RecalcReport,
    ) {
        if evaluated_this_pass.contains(&root_cell) {
            return;
        }
        let Some(&root_fid) = self.cell_to_fid.get(&root_cell) else {
            return;
        };

        let mut active_stack: Vec<CellCoord> = Vec::new();
        let mut active_set: CoordHashSet<CellCoord> = CoordHashSet::default();
        let mut frames: Vec<EvalCellFrame> = Vec::new();

        active_stack.push(root_cell);
        active_set.insert(root_cell);
        let root_precs =
            self.queued_precedents_of(wb, root_fid, queued, queued_index, evaluated_this_pass);
        frames.push(EvalCellFrame {
            cell: root_cell,
            fid: root_fid,
            stage: EvalCellStage::ForcePrecs {
                precs: root_precs,
                idx: 0,
            },
        });

        'frames: while let Some(mut frame) = frames.pop() {
            let cell = frame.cell;
            let fid = frame.fid;

            match &mut frame.stage {
                EvalCellStage::ForcePrecs { precs, idx } => {
                    while *idx < precs.len() {
                        let prec = precs[*idx];
                        *idx += 1;
                        if !active_set.contains(&prec) && !evaluated_this_pass.contains(&prec) {
                            if let Some(&prec_fid) = self.cell_to_fid.get(&prec) {
                                frames.push(frame);
                                active_stack.push(prec);
                                active_set.insert(prec);
                                let child_precs = self.queued_precedents_of(
                                    wb,
                                    prec_fid,
                                    queued,
                                    queued_index,
                                    evaluated_this_pass,
                                );
                                frames.push(EvalCellFrame {
                                    cell: prec,
                                    fid: prec_fid,
                                    stage: EvalCellStage::ForcePrecs {
                                        precs: child_precs,
                                        idx: 0,
                                    },
                                });
                                continue 'frames;
                            }
                        }
                    }

                    let Some(ast) = self.formulas.get(&fid).map(|e| Arc::clone(&e.ast)) else {
                        let popped = active_stack.pop();
                        debug_assert_eq!(popped, Some(cell));
                        active_set.remove(&cell);
                        continue 'frames;
                    };

                    if circular_set.contains(&cell) {
                        let popped = active_stack.pop();
                        debug_assert_eq!(popped, Some(cell));
                        active_set.remove(&cell);
                        evaluated_this_pass.insert(cell);
                        queued_index.borrow_mut().mark_evaluated(cell);
                        report.evaluated_count += 1;
                        self.commit_cell_outcome(
                            wb,
                            cell,
                            fid,
                            EvaluatedOutcome::Circular,
                            seed_set,
                            worklist,
                            queued,
                            queued_index,
                            evaluated_this_pass,
                            requeue_counts,
                            circular_set,
                            overlay_values,
                            overlay_index,
                            changed_set,
                        );
                        continue 'frames;
                    }

                    // Preserve cached `<v>` for external workbook formulas (direct or via
                    // external `DefinedName`s) when no external `SheetReferenceResolver` is
                    // attached (never auto-open external files and never clobber Excel's cached
                    // value with `#REF!`).
                    if self.resolver.is_none()
                        && self.ast_references_external_workbook(wb, cell.sheet, &ast)
                    {
                        let cached = wb
                            .sheet(cell.sheet)
                            .map_or(CellValue::Empty, |s| s.get_value(cell.row, cell.col));
                        self.stale_external_cells.insert(cell);
                        if !cached.is_empty() {
                            let scalar = EvalScalar::from_cell_value(&cached, &wb.strings);
                            self.update_dynamic_edges(fid, Vec::new(), Vec::new());
                            let popped = active_stack.pop();
                            debug_assert_eq!(popped, Some(cell));
                            active_set.remove(&cell);
                            evaluated_this_pass.insert(cell);
                            queued_index.borrow_mut().mark_evaluated(cell);
                            report.evaluated_count += 1;
                            self.commit_cell_outcome(
                                wb,
                                cell,
                                fid,
                                EvaluatedOutcome::PreserveCached(scalar),
                                seed_set,
                                worklist,
                                queued,
                                queued_index,
                                evaluated_this_pass,
                                requeue_counts,
                                circular_set,
                                overlay_values,
                                overlay_index,
                                changed_set,
                            );
                            continue 'frames;
                        }
                    }

                    let include_evaluated_reads = requeue_counts.get(&cell).copied().unwrap_or(0)
                        > 0
                        || self.is_volatile_coord(cell);
                    let track_uneval_reads = self.active_stack_has_dependents(wb, &active_stack);
                    let has_cond_branch = self
                        .formulas
                        .get(&fid)
                        .is_some_and(|e| e.has_conditional_branch);
                    let legacy_implicit = self.is_legacy_implicit_intersection(fid);
                    let res1 = self.run_single_eval(
                        wb,
                        cell,
                        &ast,
                        legacy_implicit,
                        overlay_values,
                        Some(overlay_index),
                        Some(pass_caches),
                        &active_stack,
                        &active_set,
                        evaluated_this_pass,
                        has_cond_branch.then_some(&*queued),
                        queued_index,
                        include_evaluated_reads,
                        track_uneval_reads,
                    );
                    self.rng_state = res1.next_rng;

                    // 1. Mark any direct `active_stack` cycle hits recorded by `EvalSession` (immune to `IFERROR`!).
                    let mut hit_cycle = mark_active_stack_cycles(
                        &active_stack,
                        &res1.cycle_targets,
                        circular_set,
                    );

                    // 2. Check `dyn_deps`, `sp_deps`, AND `uneval_formula_reads`.
                    let mut late_dirty = ReadFormulaTracker::default();
                    let mut runtime_formula_targets = ReadFormulaTracker::default();

                    for &rf in &res1.uneval_formula_reads {
                        if !active_set.contains(&rf) {
                            if queued.contains(&rf)
                                && !evaluated_this_pass.contains(&rf)
                            {
                                late_dirty.record(rf);
                            }
                            if !evaluated_this_pass.contains(&rf)
                                || include_evaluated_reads
                                || self.active_circulars.contains(&rf)
                            {
                                runtime_formula_targets.record(rf);
                            }
                        }
                    }

                    for dep in &res1.dyn_deps {
                        if let Some(st) = wb.sheet(dep.sheet) {
                            for (pos, &ac) in active_stack.iter().enumerate() {
                                if ac.sheet == dep.sheet {
                                    let direct_in = st
                                        .rows
                                        .index_of(ac.row)
                                        .zip(st.cols.index_of(ac.col))
                                        .is_some_and(|(vr, vc)| dep.rect.contains(vr, vc));
                                    if direct_in
                                        || self.active_cell_spills_into_rect(st, ac, dep.rect)
                                    {
                                        for &member in &active_stack[pos..] {
                                            circular_set.insert(member);
                                        }
                                        hit_cycle = true;
                                    }
                                }
                            }
                            if !hit_cycle {
                                // Fast rect-scoped formula discovery (0 full-workbook `cell_to_fid` scan!):
                                // every live formula is either attached on `SheetStore` (`view.formula.is_some()`),
                                // pending initial eval, or a spilling anchor.
                                let mut record_dyn_fc = |fc: CellCoord| {
                                    if active_set.contains(&fc) || !self.cell_to_fid.contains_key(&fc)
                                    {
                                        return;
                                    }
                                    if queued.contains(&fc)
                                        && !evaluated_this_pass.contains(&fc)
                                    {
                                        late_dirty.record(fc);
                                    }
                                    if !evaluated_this_pass.contains(&fc)
                                        || include_evaluated_reads
                                        || self.active_circulars.contains(&fc)
                                    {
                                        runtime_formula_targets.record(fc);
                                    }
                                };
                                st.for_each_cell_in_visual_rect(
                                    dep.rect,
                                    |_vr, _vc, rid, cid, view| {
                                        if view.formula.is_some() {
                                            record_dyn_fc(CellCoord::new(dep.sheet, rid, cid));
                                        }
                                    },
                                );
                                if !self.needs_initial_eval_coords.is_empty() {
                                    for &fc in &self.needs_initial_eval_coords {
                                        if fc.sheet == dep.sheet
                                            && st
                                                .rows
                                                .index_of(fc.row)
                                                .zip(st.cols.index_of(fc.col))
                                                .is_some_and(|(vr, vc)| dep.rect.contains(vr, vc))
                                        {
                                            record_dyn_fc(fc);
                                        }
                                    }
                                }
                                for &anchor in &self.spills.spread {
                                    if anchor.sheet == dep.sheet
                                        && self.active_cell_spills_into_rect(st, anchor, dep.rect)
                                    {
                                        record_dyn_fc(anchor);
                                    }
                                }
                                for &anchor in self.circular_spill_ghosts.keys() {
                                    if anchor.sheet == dep.sheet
                                        && self.active_cell_spills_into_rect(st, anchor, dep.rect)
                                    {
                                        record_dyn_fc(anchor);
                                    }
                                }
                            }
                        }
                    }

                    for &sp in &res1.sp_deps {
                        if active_set.contains(&sp) {
                            if let Some(pos) = active_stack.iter().position(|&c| c == sp) {
                                for &member in &active_stack[pos..] {
                                    circular_set.insert(member);
                                }
                            }
                            hit_cycle = true;
                        } else {
                            if queued.contains(&sp)
                                && !evaluated_this_pass.contains(&sp)
                            {
                                late_dirty.record(sp);
                            }
                            if self.cell_to_fid.contains_key(&sp)
                                && !evaluated_this_pass.contains(&sp)
                            {
                                runtime_formula_targets.record(sp);
                            }
                        }
                    }

                    if !hit_cycle
                        && track_uneval_reads
                        && !(runtime_formula_targets.vec.is_empty() && res1.settled_reads.is_empty())
                    {
                        let (reached_targets, path_nodes) = self.find_downstream_paths_from_stack(
                            wb,
                            &active_stack,
                            &runtime_formula_targets.vec,
                            &res1.settled_reads,
                            evaluated_this_pass,
                        );
                        for target in reached_targets {
                            if probed_dyn_cycles.insert((cell, target)) {
                                for &pnode in &path_nodes {
                                    if !active_set.contains(&pnode) {
                                        evaluated_this_pass.remove(&pnode);
                                        overlay_index.reopened += 1;
                                        queued.insert(pnode);
                                        queued_index.borrow_mut().record_queued(wb, pnode);
                                    }
                                }
                                late_dirty.record(target);
                            }
                        }
                    }

                    if hit_cycle || circular_set.contains(&cell) {
                        self.update_dynamic_edges(fid, res1.dyn_deps, res1.sp_deps);
                        let popped = active_stack.pop();
                        debug_assert_eq!(popped, Some(cell));
                        active_set.remove(&cell);
                        evaluated_this_pass.insert(cell);
                        queued_index.borrow_mut().mark_evaluated(cell);
                        report.evaluated_count += 1;
                        self.commit_cell_outcome(
                            wb,
                            cell,
                            fid,
                            EvaluatedOutcome::Circular,
                            seed_set,
                            worklist,
                            queued,
                            queued_index,
                            evaluated_this_pass,
                            requeue_counts,
                            circular_set,
                            overlay_values,
                            overlay_index,
                            changed_set,
                        );
                    } else if !late_dirty.vec.is_empty() {
                        let mut late_dirty = late_dirty.vec;
                        sort_coords_deterministic(wb, &mut late_dirty);
                        frames.push(EvalCellFrame {
                            cell,
                            fid,
                            stage: EvalCellStage::AfterLateDirty {
                                ast,
                                res1_dyn_deps: res1.dyn_deps,
                                res1_sp_deps: res1.sp_deps,
                                late_dirty,
                                idx: 0,
                            },
                        });
                    } else {
                        self.update_dynamic_edges(fid, res1.dyn_deps, res1.sp_deps);
                        let outcome = if circular_set.contains(&cell) {
                            EvaluatedOutcome::Circular
                        } else if res1.external_cache_miss || res1.unparseable_dep_miss {
                            if res1.external_cache_miss {
                                self.stale_external_cells.insert(cell);
                            } else {
                                self.stale_external_cells.remove(&cell);
                            }
                            if res1.unparseable_dep_miss {
                                self.stale_unparseable_dep_cells.insert(cell);
                            } else {
                                self.stale_unparseable_dep_cells.remove(&cell);
                            }
                            let cached = wb
                                .sheet(cell.sheet)
                                .map_or(CellValue::Empty, |s| s.get_value(cell.row, cell.col));
                            if !cached.is_empty() {
                                EvaluatedOutcome::PreserveCached(EvalScalar::from_cell_value(
                                    &cached,
                                    &wb.strings,
                                ))
                            } else {
                                classify_finalized_value(res1.val)
                            }
                        } else {
                            self.stale_external_cells.remove(&cell);
                            self.stale_unparseable_dep_cells.remove(&cell);
                            classify_finalized_value(res1.val)
                        };
                        let popped = active_stack.pop();
                        debug_assert_eq!(popped, Some(cell));
                        active_set.remove(&cell);
                        evaluated_this_pass.insert(cell);
                        queued_index.borrow_mut().mark_evaluated(cell);
                        report.evaluated_count += 1;
                        self.commit_cell_outcome(
                            wb,
                            cell,
                            fid,
                            outcome,
                            seed_set,
                            worklist,
                            queued,
                            queued_index,
                            evaluated_this_pass,
                            requeue_counts,
                            circular_set,
                            overlay_values,
                            overlay_index,
                            changed_set,
                        );
                    }
                }

                EvalCellStage::AfterLateDirty {
                    ast,
                    res1_dyn_deps,
                    res1_sp_deps,
                    late_dirty,
                    idx,
                } => {
                    while *idx < late_dirty.len() {
                        let target = late_dirty[*idx];
                        *idx += 1;
                        if active_set.contains(&target) {
                            if let Some(pos) = active_stack.iter().position(|&c| c == target) {
                                for &member in &active_stack[pos..] {
                                    circular_set.insert(member);
                                }
                            }
                        } else if !evaluated_this_pass.contains(&target) {
                            if let Some(&t_fid) = self.cell_to_fid.get(&target) {
                                frames.push(frame);
                                active_stack.push(target);
                                active_set.insert(target);
                                let child_precs = self.queued_precedents_of(
                                    wb,
                                    t_fid,
                                    queued,
                                    queued_index,
                                    evaluated_this_pass,
                                );
                                frames.push(EvalCellFrame {
                                    cell: target,
                                    fid: t_fid,
                                    stage: EvalCellStage::ForcePrecs {
                                        precs: child_precs,
                                        idx: 0,
                                    },
                                });
                                continue 'frames;
                            }
                        }
                    }

                    let dyn_deps_taken = std::mem::take(res1_dyn_deps);
                    let sp_deps_taken = std::mem::take(res1_sp_deps);
                    let outcome = if circular_set.contains(&cell) {
                        self.update_dynamic_edges(fid, dyn_deps_taken, sp_deps_taken);
                        EvaluatedOutcome::Circular
                    } else {
                        let include_evaluated_reads =
                            requeue_counts.get(&cell).copied().unwrap_or(0) > 0
                                || self.is_volatile_coord(cell);
                        let has_cond_branch = self
                            .formulas
                            .get(&fid)
                            .is_some_and(|e| e.has_conditional_branch);
                        let legacy_implicit = self.is_legacy_implicit_intersection(fid);
                        let res2 = self.run_single_eval(
                            wb,
                            cell,
                            ast,
                            legacy_implicit,
                            overlay_values,
                            Some(overlay_index),
                            Some(pass_caches),
                            &active_stack,
                            &active_set,
                            evaluated_this_pass,
                            has_cond_branch.then_some(&*queued),
                            queued_index,
                            include_evaluated_reads,
                            false,
                        );
                        self.rng_state = res2.next_rng;
                        // If a nested conditional branch in `res2` unlocked a second dirty conditional
                        // precedent (e.g. `IF(B1=1, C1, 0)` where `B1` was evaluated in the first wave
                        // and `C1` is also queued & unevaluated), run one more `AfterLateDirty` step!
                        if !circular_set.contains(&cell) {
                            let mut extra_late: Vec<CellCoord> = res2
                                .uneval_formula_reads
                                .iter()
                                .copied()
                                .filter(|rf| {
                                    !active_set.contains(rf)
                                        && queued.contains(rf)
                                        && !evaluated_this_pass.contains(rf)
                                })
                                .collect();
                            if !extra_late.is_empty() {
                                sort_coords_deterministic(wb, &mut extra_late);
                                let next_idx = late_dirty.len();
                                late_dirty.extend(extra_late);
                                *res1_dyn_deps = res2.dyn_deps;
                                *res1_sp_deps = res2.sp_deps;
                                *idx = next_idx;
                                frames.push(frame);
                                continue 'frames;
                            }
                        }
                        let hit2 = mark_active_stack_cycles(
                            &active_stack,
                            &res2.cycle_targets,
                            circular_set,
                        );
                        self.update_dynamic_edges(fid, res2.dyn_deps, res2.sp_deps);
                        if hit2 || circular_set.contains(&cell) {
                            EvaluatedOutcome::Circular
                        } else if res2.external_cache_miss || res2.unparseable_dep_miss {
                            if res2.external_cache_miss {
                                self.stale_external_cells.insert(cell);
                            } else {
                                self.stale_external_cells.remove(&cell);
                            }
                            if res2.unparseable_dep_miss {
                                self.stale_unparseable_dep_cells.insert(cell);
                            } else {
                                self.stale_unparseable_dep_cells.remove(&cell);
                            }
                            let cached = wb
                                .sheet(cell.sheet)
                                .map_or(CellValue::Empty, |s| s.get_value(cell.row, cell.col));
                            if !cached.is_empty() {
                                EvaluatedOutcome::PreserveCached(EvalScalar::from_cell_value(
                                    &cached,
                                    &wb.strings,
                                ))
                            } else {
                                classify_finalized_value(res2.val)
                            }
                        } else {
                            self.stale_external_cells.remove(&cell);
                            self.stale_unparseable_dep_cells.remove(&cell);
                            classify_finalized_value(res2.val)
                        }
                    };

                    let popped = active_stack.pop();
                    debug_assert_eq!(popped, Some(cell));
                    active_set.remove(&cell);
                    evaluated_this_pass.insert(cell);
                    queued_index.borrow_mut().mark_evaluated(cell);
                    report.evaluated_count += 1;
                    self.commit_cell_outcome(
                        wb,
                        cell,
                        fid,
                        outcome,
                        seed_set,
                        worklist,
                        queued,
                        queued_index,
                        evaluated_this_pass,
                        requeue_counts,
                        circular_set,
                        overlay_values,
                        overlay_index,
                        changed_set,
                    );
                }
            }
        }
    }

    /// Returns `true` iff at least one coordinate on `active_stack` (or its spill output) has any
    /// direct formula dependent in `point_dependents`, `spill_dependents`, `range_watchers`, or
    /// `dynamic_watchers`.
    fn active_stack_has_dependents(&self, wb: &Workbook, active_stack: &[CellCoord]) -> bool {
        for &ac in active_stack {
            if self.point_dependents.contains_key(&ac) || self.spill_dependents.contains_key(&ac) {
                return true;
            }
            if self
                .spills
                .get(&ac)
                .is_some_and(|sp| !sp.ghost_cells.is_empty())
                || self
                    .circular_spill_ghosts
                    .get(&ac)
                    .is_some_and(|g| !g.is_empty())
            {
                return true;
            }
            let has_rw = self
                .range_watchers
                .get(&ac.sheet)
                .is_some_and(|v| !v.is_empty());
            let has_dw = self
                .dynamic_watchers
                .get(&ac.sheet)
                .is_some_and(|v| !v.is_empty());
            if has_rw || has_dw {
                if let Some(sheet) = wb.sheet(ac.sheet) {
                    if let (Some(vr), Some(vc)) =
                        (sheet.rows.index_of(ac.row), sheet.cols.index_of(ac.col))
                    {
                        if has_rw && self.watched_rects_on(sheet).has_any_at(vr, vc) {
                            return true;
                        }
                        if has_dw {
                            if let Some(dws) = self.dynamic_watchers.get(&ac.sheet) {
                                if dws.iter().any(|&(_, r)| r.contains(vr, vc)) {
                                    return true;
                                }
                            }
                        }
                    } else {
                        return true;
                    }
                } else {
                    return true;
                }
            }
        }
        false
    }

    /// Forward-BFS from `active_stack` over the formula dependency graph to check whether any
    /// dynamic target in `targets`, or formula of `target_ranges` that this pass has not calculated,
    /// actually depends (directly or transitively) on a cell currently
    /// on `active_stack`. Returns `(reached_targets, all_intermediate_nodes_on_paths)`.
    fn find_downstream_paths_from_stack(
        &self,
        wb: &Workbook,
        active_stack: &[CellCoord],
        targets: &[CellCoord],
        target_ranges: &[(SheetId, VisualRect)],
        evaluated: &CoordHashSet<CellCoord>,
    ) -> (Vec<CellCoord>, Vec<CellCoord>) {
        let stack_set: CoordHashSet<CellCoord> = active_stack.iter().copied().collect();
        let mut bfs_q: VecDeque<CellCoord> = VecDeque::new();
        let mut visited: CoordHashSet<CellCoord> = stack_set.clone();
        let mut reverse_parents: CoordHashMap<CellCoord, Vec<CellCoord>> = CoordHashMap::default();

        for &ac in active_stack {
            let mut direct_q = VecDeque::new();
            let mut direct_s = CoordHashSet::default();
            self.collect_formula_output_dependents(wb, ac, &mut direct_q, &mut direct_s);
            for dep in direct_q {
                if !stack_set.contains(&dep) {
                    reverse_parents.entry(dep).or_default().push(ac);
                    if visited.insert(dep) {
                        bfs_q.push_back(dep);
                    }
                }
            }
        }

        if bfs_q.is_empty() {
            return (Vec::new(), Vec::new());
        }

        while let Some(cur) = bfs_q.pop_front() {
            let mut direct_q = VecDeque::new();
            let mut direct_s = CoordHashSet::default();
            self.collect_formula_output_dependents(wb, cur, &mut direct_q, &mut direct_s);
            for dep in direct_q {
                if !stack_set.contains(&dep) {
                    let parents = reverse_parents.entry(dep).or_default();
                    if !parents.contains(&cur) {
                        parents.push(cur);
                    }
                    if visited.insert(dep) {
                        bfs_q.push_back(dep);
                    }
                }
            }
        }

        let mut reached = Vec::new();
        for &t in targets {
            if visited.contains(&t) && !stack_set.contains(&t) {
                reached.push(t);
            }
        }
        if !target_ranges.is_empty() {
            for &c in &visited {
                let in_range = |&(sid, rect): &(SheetId, VisualRect)| {
                    sid == c.sheet
                        && wb.sheet(sid).is_some_and(|s| {
                            s.rows
                                .index_of(c.row)
                                .zip(s.cols.index_of(c.col))
                                .is_some_and(|(vr, vc)| rect.contains(vr, vc))
                        })
                };
                if !stack_set.contains(&c)
                    && !evaluated.contains(&c)
                    && target_ranges.iter().any(in_range)
                    && self.formula_can_depend_on_other_formula(c)
                    && !reached.contains(&c)
                {
                    reached.push(c);
                }
            }
        }
        if reached.is_empty() {
            return (Vec::new(), Vec::new());
        }

        // Trace backwards from `reached` to collect only nodes lying on directed paths `active_stack -> ... -> t`.
        let mut path_set: CoordHashSet<CellCoord> = CoordHashSet::default();
        let mut back_q: VecDeque<CellCoord> = VecDeque::new();
        for &t in &reached {
            if path_set.insert(t) {
                back_q.push_back(t);
            }
        }
        while let Some(node) = back_q.pop_front() {
            if let Some(ps) = reverse_parents.get(&node) {
                for &p in ps {
                    if !stack_set.contains(&p) && path_set.insert(p) {
                        back_q.push_back(p);
                    }
                }
            }
        }

        (reached, path_set.into_iter().collect())
    }

    /// A session that evaluates formulas as if they stood in the cell `at`, for formulas that belong
    /// to a rule and not to a cell. `values` replaces the contents of cells.
    pub fn session_at<'a>(
        &'a self,
        wb: &'a Workbook,
        at: CellCoord,
        values: &'a CoordHashMap<CellCoord, EvalScalar>,
    ) -> EvalSession<'a> {
        self.session_at_with_spills(wb, at, values, None)
    }

    /// Variant of [`Self::session_at`] that additionally resolves `SpillRef` (`A1#`) bounds against
    /// `overlay_spills` before falling back to `self.spills`.
    pub fn session_at_with_spills<'a>(
        &'a self,
        wb: &'a Workbook,
        at: CellCoord,
        values: &'a CoordHashMap<CellCoord, EvalScalar>,
        overlay_spills: Option<&'a CoordHashMap<CellCoord, Option<VisualRect>>>,
    ) -> EvalSession<'a> {
        EvalSession {
            wb,
            graph: self,
            caller: at,
            culture: &self.culture,
            resolver: self.resolver.as_deref(),
            depth: 0,
            rng_state: self.rng_state,
            now_unix_ms: self.now_unix_ms,
            tz_offset_minutes: self.tz_offset_minutes,
            dynamic_deps: Vec::new(),
            spill_deps: Vec::new(),
            cycle_targets: RefCell::new(Vec::new()),
            overlay_values: values,
            overlay_index: None,
            pass_caches: None,
            overlay_spills,
            active_cells: &[],
            active_set: None,
            evaluated_cells: None,
            queued_cells: None,
            queued_index: None,
            include_evaluated_reads: false,
            track_uneval_reads: false,
            empty_env: Arc::clone(&self.empty_env),
            read_formulas: RefCell::new(ReadFormulaTracker::default()),
            settled_reads: RefCell::new(Vec::new()),
            external_cache_miss: std::cell::Cell::new(false),
            unparseable_dep_miss: std::cell::Cell::new(false),
            legacy_implicit_intersection: false,
            vm_vals_pool: Vec::new(),
            _text_input_locale: TextInputLocaleScope::enter(self.culture.locale),
        }
    }

    /// Builds a read-only overlay map starting from `(seed -> seed_val)` and evaluating any
    /// transitive dependent formulas (including dynamic array spill outputs, e.g. `B5 = A5:A6*2`
    /// spilling into `B5:B6` referenced by `C5 = SUM(B5:B6)` when validating a Custom Data
    /// Validation rule `=C5<=100` on `A6`) without mutating `wb` or `self`.
    pub fn eval_overlay_dependents(
        &self,
        wb: &Workbook,
        seed: CellCoord,
        seed_val: EvalScalar,
    ) -> CoordHashMap<CellCoord, EvalScalar> {
        self.eval_overlay_dependents_with_spills(wb, seed, seed_val)
            .0
    }

    /// Like [`Self::eval_overlay_dependents`], also returning per-anchor overlay spill bounds
    /// (`Some(rect)` for active overlay spills, `None` when blocked/scalar) so `SpillRef` (`B1#`)
    /// resolves against hypothetical overlay shapes both inside dependent formulas and in the
    /// caller's rule formula.
    pub fn eval_overlay_dependents_with_spills(
        &self,
        wb: &Workbook,
        seed: CellCoord,
        seed_val: EvalScalar,
    ) -> (
        CoordHashMap<CellCoord, EvalScalar>,
        CoordHashMap<CellCoord, Option<VisualRect>>,
    ) {
        let mut overlay = CoordHashMap::default();
        overlay.insert(seed, seed_val);
        let mut overlay_spills: CoordHashMap<CellCoord, Option<VisualRect>> = CoordHashMap::default();

        let mut bfs: VecDeque<CellCoord> = VecDeque::new();
        let mut seen: CoordHashSet<CellCoord> = CoordHashSet::default();
        let mut order: Vec<CellCoord> = Vec::new();
        seen.insert(seed);
        self.collect_formula_output_dependents(wb, seed, &mut bfs, &mut seen);
        if let Some(sp_deps) = self.spill_dependents.get(&seed) {
            sp_deps.for_each(|dep| {
                if self.cell_to_fid.contains_key(&dep) && seen.insert(dep) {
                    bfs.push_back(dep);
                }
            });
        }
        if let Some(&owner) = self.spill_owners.get(&seed) {
            if self.cell_to_fid.contains_key(&owner) && seen.insert(owner) {
                bfs.push_back(owner);
            }
        }
        for (&anchor, sp) in self.spills.iter() {
            if sp.blocked_cells.contains(&seed)
                && self.cell_to_fid.contains_key(&anchor)
                && seen.insert(anchor)
            {
                bfs.push_back(anchor);
            }
        }

        const MAX_DEPS: usize = 4096;
        while let Some(coord) = bfs.pop_front() {
            if order.len() >= MAX_DEPS {
                break;
            }
            if self.cell_to_fid.contains_key(&coord) {
                order.push(coord);
                self.collect_formula_output_dependents(wb, coord, &mut bfs, &mut seen);
                if let Some(sp_deps) = self.spill_dependents.get(&coord) {
                    sp_deps.for_each(|dep| {
                        if self.cell_to_fid.contains_key(&dep) && seen.insert(dep) {
                            bfs.push_back(dep);
                        }
                    });
                }
            }
        }

        if order.is_empty() {
            return (overlay, overlay_spills);
        }

        // Track spilled ghost coordinates written by each formula anchor inside `overlay`,
        // seeded with each formula's currently materialized spill ghosts so shrinking or
        // erroring formulas clear their previous ghosts to `Empty` in `overlay`.
        let mut overlay_ghosts: CoordHashMap<CellCoord, Vec<CellCoord>> = CoordHashMap::default();
        for &dep in &order {
            if let Some(sp) = self.spills.get(&dep) {
                if !sp.ghost_cells.is_empty() {
                    overlay_ghosts.insert(
                        dep,
                        sp.ghost_cells.iter().map(|&(gc, _)| gc).collect(),
                    );
                }
            }
        }

        const MAX_OVERLAY_PASSES: usize = 32;
        let mut pass = 0usize;
        while pass < order.len().min(MAX_OVERLAY_PASSES) {
            pass += 1;
            let mut changed = false;
            let mut newly_spilled: Vec<CellCoord> = Vec::new();
            for &dep in &order {
                let Some(&fid) = self.cell_to_fid.get(&dep) else {
                    continue;
                };
                let Some(entry) = self.formulas.get(&fid) else {
                    continue;
                };
                if self.resolver.is_none()
                    && self.ast_references_external_workbook(wb, dep.sheet, &entry.ast)
                {
                    let cached = wb
                        .sheet(dep.sheet)
                        .map_or(CellValue::Empty, |s| s.get_value(dep.row, dep.col));
                    if !cached.is_empty() {
                        let sc = EvalScalar::from_cell_value(&cached, &wb.strings);
                        if overlay.get(&dep) != Some(&sc) {
                            overlay.insert(dep, sc);
                            changed = true;
                        }
                        continue;
                    }
                }
                let mut sess =
                    self.session_at_with_spills(wb, dep, &overlay, Some(&overlay_spills));
                sess.legacy_implicit_intersection = entry.legacy_implicit_intersection;
                let val = sess.eval_expr(dep.sheet, &entry.ast, &self.empty_env);
                let val = sess.finalize_top_level(val);
                if sess.external_cache_miss.get() || sess.unparseable_dep_miss.get() {
                    let cached = wb
                        .sheet(dep.sheet)
                        .map_or(CellValue::Empty, |s| s.get_value(dep.row, dep.col));
                    if !cached.is_empty() {
                        let sc = EvalScalar::from_cell_value(&cached, &wb.strings);
                        if overlay.get(&dep) != Some(&sc) {
                            overlay.insert(dep, sc);
                            changed = true;
                        }
                        continue;
                    }
                }

                let prev_ghosts = overlay_ghosts.get(&dep).cloned().unwrap_or_default();
                let next_spill_rect: Option<VisualRect> = match val {
                    EvalValue::Array(arr) if arr.rows > 1 || arr.cols > 1 => {
                        let mut next_ghosts: Vec<CellCoord> = Vec::new();
                        let mut blocked = false;
                        let mut resolved_rect: Option<VisualRect> = None;
                        if let Some(sheet) = wb.sheet(dep.sheet) {
                            if let (Some(avr), Some(avc)) = (
                                sheet.rows.index_of(dep.row),
                                sheet.cols.index_of(dep.col),
                            ) {
                                let end_r = (avr as u64) + (arr.rows as u64);
                                let end_c = (avc as u64) + (arr.cols as u64);
                                if end_r > EXCEL_MAX_ROWS as u64 || end_c > EXCEL_MAX_COLS as u64 {
                                    blocked = true;
                                } else {
                                    // Check obstruction against overlay + workbook (ignoring `dep`'s
                                    // own ghosts, EXCEPT `seed` which holds the candidate input).
                                    'obs: for r in 0..arr.rows {
                                        for c in 0..arr.cols {
                                            if r == 0 && c == 0 {
                                                continue;
                                            }
                                            if let Some((rid, cid)) =
                                                sheet.cell_ids_at(avr + r as u32, avc + c as u32)
                                            {
                                                let gc = CellCoord::new(dep.sheet, rid, cid);
                                                let is_own_ghost = gc != seed
                                                    && (self
                                                        .spill_owners
                                                        .get(&gc)
                                                        .is_some_and(|&ow| ow == dep)
                                                        || prev_ghosts.contains(&gc));
                                                if is_own_ghost {
                                                    continue;
                                                }
                                                let occupied = if let Some(ov) = overlay.get(&gc) {
                                                    !ov.is_empty()
                                                } else {
                                                    sheet.get_formula(rid, cid).is_some()
                                                        || !sheet.get_value(rid, cid).is_empty()
                                                };
                                                if occupied {
                                                    blocked = true;
                                                    break 'obs;
                                                }
                                            }
                                        }
                                    }
                                }

                                if blocked {
                                    let spill_err = EvalScalar::Error(CellError::Spill);
                                    if overlay.get(&dep) != Some(&spill_err) {
                                        overlay.insert(dep, spill_err);
                                        changed = true;
                                    }
                                } else {
                                    resolved_rect = Some(VisualRect {
                                        top_row: avr,
                                        left_col: avc,
                                        bottom_row: (end_r - 1) as u32,
                                        right_col: (end_c - 1) as u32,
                                    });
                                    let top_raw = arr.get(0, 0).clone();
                                    let anchor_sc = if top_raw.is_empty() {
                                        EvalScalar::Number(0.0)
                                    } else {
                                        top_raw
                                    };
                                    if overlay.get(&dep) != Some(&anchor_sc) {
                                        overlay.insert(dep, anchor_sc);
                                        changed = true;
                                    }
                                    for r in 0..arr.rows {
                                        for c in 0..arr.cols {
                                            if r == 0 && c == 0 {
                                                continue;
                                            }
                                            if let Some((rid, cid)) =
                                                sheet.cell_ids_at(avr + r as u32, avc + c as u32)
                                            {
                                                let gc = CellCoord::new(dep.sheet, rid, cid);
                                                let raw = arr.get(r, c).clone();
                                                let sc = if raw.is_empty() {
                                                    EvalScalar::Number(0.0)
                                                } else {
                                                    raw
                                                };
                                                if overlay.get(&gc) != Some(&sc) {
                                                    overlay.insert(gc, sc);
                                                    changed = true;
                                                    if !prev_ghosts.contains(&gc) {
                                                        newly_spilled.push(gc);
                                                    }
                                                }
                                                next_ghosts.push(gc);
                                            }
                                        }
                                    }
                                }
                            } else {
                                let sc = sess.to_scalar(&EvalValue::Array(arr));
                                if overlay.get(&dep) != Some(&sc) {
                                    overlay.insert(dep, sc);
                                    changed = true;
                                }
                            }
                        }

                        for old_gc in &prev_ghosts {
                            if *old_gc != seed
                                && !next_ghosts.contains(old_gc)
                                && overlay.get(old_gc) != Some(&EvalScalar::Empty)
                            {
                                overlay.insert(*old_gc, EvalScalar::Empty);
                                changed = true;
                            }
                        }
                        if next_ghosts.is_empty() {
                            overlay_ghosts.remove(&dep);
                        } else {
                            overlay_ghosts.insert(dep, next_ghosts);
                        }
                        resolved_rect
                    }
                    other => {
                        let is_dynamic_1x1 = matches!(other, EvalValue::Array(_))
                            || entry.ast.is_static_dynamic_array();
                        let sc = sess.to_scalar(&other);
                        let rect = if is_dynamic_1x1
                            && !matches!(sc, EvalScalar::Error(CellError::Spill))
                        {
                            wb.sheet(dep.sheet).and_then(|s| {
                                let vr = s.rows.index_of(dep.row)?;
                                let vc = s.cols.index_of(dep.col)?;
                                Some(VisualRect {
                                    top_row: vr,
                                    left_col: vc,
                                    bottom_row: vr,
                                    right_col: vc,
                                })
                            })
                        } else {
                            None
                        };
                        if overlay.get(&dep) != Some(&sc) {
                            overlay.insert(dep, sc);
                            changed = true;
                        }
                        for old_gc in &prev_ghosts {
                            if *old_gc != seed && overlay.get(old_gc) != Some(&EvalScalar::Empty) {
                                overlay.insert(*old_gc, EvalScalar::Empty);
                                changed = true;
                            }
                        }
                        overlay_ghosts.remove(&dep);
                        rect
                    }
                };
                let prev_spill_rect = overlay_spills
                    .get(&dep)
                    .copied()
                    .unwrap_or_else(|| self.active_spill_rect_for_eval(wb, dep));
                if prev_spill_rect != next_spill_rect {
                    changed = true;
                }
                overlay_spills.insert(dep, next_spill_rect);
            }
            if !newly_spilled.is_empty() && order.len() < MAX_DEPS {
                let prev_order_len = order.len();
                let mut extra_q = VecDeque::new();
                for gc in newly_spilled {
                    self.collect_direct_dependents_of_cell(wb, gc, &mut extra_q, &mut seen);
                }
                while let Some(coord) = extra_q.pop_front() {
                    if order.len() >= MAX_DEPS {
                        break;
                    }
                    if self.cell_to_fid.contains_key(&coord) {
                        order.push(coord);
                        if let Some(sp) = self.spills.get(&coord) {
                            if !sp.ghost_cells.is_empty() {
                                overlay_ghosts.insert(
                                    coord,
                                    sp.ghost_cells.iter().map(|&(gc, _)| gc).collect(),
                                );
                            }
                        }
                        self.collect_formula_output_dependents(wb, coord, &mut extra_q, &mut seen);
                        if let Some(sp_deps) = self.spill_dependents.get(&coord) {
                            sp_deps.for_each(|d| {
                                if self.cell_to_fid.contains_key(&d) && seen.insert(d) {
                                    extra_q.push_back(d);
                                }
                            });
                        }
                    }
                }
                if order.len() > prev_order_len {
                    changed = true;
                }
            }
            if !changed {
                break;
            }
        }

        (overlay, overlay_spills)
    }

    #[allow(clippy::too_many_arguments)]
    fn run_single_eval(
        &self,
        wb: &Workbook,
        owner: CellCoord,
        ast: &ExprAst,
        legacy_implicit_intersection: bool,
        overlay_values: &CoordHashMap<CellCoord, EvalScalar>,
        overlay_index: Option<&OverlaySheetIndex>,
        pass_caches: Option<&RefCell<RecalcPassCaches>>,
        active_stack: &[CellCoord],
        active_set: &CoordHashSet<CellCoord>,
        evaluated_this_pass: &CoordHashSet<CellCoord>,
        queued_cells: Option<&CoordHashSet<CellCoord>>,
        queued_index: &RefCell<QueuedSpatialIndex>,
        include_evaluated_reads: bool,
        track_uneval_reads: bool,
    ) -> SingleEvalResult {
        let mut session = EvalSession {
            wb,
            graph: self,
            caller: owner,
            culture: &self.culture,
            resolver: self.resolver.as_deref(),
            depth: 0,
            rng_state: self.rng_state,
            now_unix_ms: self.now_unix_ms,
            tz_offset_minutes: self.tz_offset_minutes,
            dynamic_deps: Vec::new(),
            spill_deps: Vec::new(),
            cycle_targets: RefCell::new(Vec::new()),
            overlay_values,
            overlay_index,
            pass_caches,
            overlay_spills: None,
            active_cells: active_stack,
            active_set: Some(active_set),
            evaluated_cells: Some(evaluated_this_pass),
            queued_cells,
            queued_index: Some(queued_index),
            include_evaluated_reads,
            track_uneval_reads,
            empty_env: Arc::clone(&self.empty_env),
            read_formulas: RefCell::new(ReadFormulaTracker::default()),
            settled_reads: RefCell::new(Vec::new()),
            external_cache_miss: std::cell::Cell::new(false),
            unparseable_dep_miss: std::cell::Cell::new(false),
            legacy_implicit_intersection,
            vm_vals_pool: Vec::new(),
            _text_input_locale: TextInputLocaleScope::enter(self.culture.locale),
        };
        let raw_val = session.eval_expr(owner.sheet, ast, &self.empty_env);
        let val = session.finalize_top_level(raw_val);
        if track_uneval_reads {
            // Lookups and conditional sums look only at the cells they need, but the formula depends
            // on the whole range: a cell in there that reads this formula closes a circle.
            let entry = self.cell_to_fid.get(&owner).and_then(|fid| self.formulas.get(fid));
            for (sid, range) in entry.map_or(&[][..], |e| e.uncond_static_ranges()) {
                if let Some(sheet) = wb.sheet(*sid) {
                    if let Some(rect) = range.resolve(sheet) {
                        session.record_formula_reads_in_rect(sheet, rect);
                    }
                }
            }
        }
        let external_cache_miss = session.external_cache_miss.get();
        let unparseable_dep_miss = session.unparseable_dep_miss.get();
        SingleEvalResult {
            val,
            dyn_deps: session.dynamic_deps,
            sp_deps: session.spill_deps,
            uneval_formula_reads: session.read_formulas.into_inner().vec,
            settled_reads: session.settled_reads.into_inner(),
            cycle_targets: session.cycle_targets.into_inner(),
            external_cache_miss,
            unparseable_dep_miss,
            next_rng: session.rng_state,
        }
    }

    #[allow(clippy::too_many_arguments)]
    fn commit_cell_outcome(
        &mut self,
        wb: &mut Workbook,
        anchor: CellCoord,
        fid: FormulaId,
        outcome: EvaluatedOutcome,
        seed_set: &CoordHashSet<CellCoord>,
        worklist: &mut VecDeque<CellCoord>,
        queued: &mut CoordHashSet<CellCoord>,
        queued_index: &RefCell<QueuedSpatialIndex>,
        evaluated_this_pass: &mut CoordHashSet<CellCoord>,
        requeue_counts: &mut CoordHashMap<CellCoord, u8>,
        circular_set: &CoordHashSet<CellCoord>,
        overlay_values: &mut CoordHashMap<CellCoord, EvalScalar>,
        overlay_index: &mut OverlaySheetIndex,
        changed_set: &mut CoordHashSet<CellCoord>,
    ) {
        let was_initial = self
            .formulas
            .get(&fid)
            .is_some_and(|e| e.needs_initial_eval);
        let was_circular = self.active_circulars.contains(&anchor);
        let is_circular = matches!(outcome, EvaluatedOutcome::Circular);
        self.needs_initial_eval_coords.remove(&anchor);
        if let Some(entry_mut) = self.formulas.get_mut(&fid) {
            entry_mut.needs_initial_eval = false;
            entry_mut.last_was_dynamic_array = !entry_mut.legacy_implicit_intersection
                && (matches!(outcome, EvaluatedOutcome::DynamicArray(ref arr) if arr.rows > 1 || arr.cols > 1)
                    || entry_mut.ast.is_static_dynamic_array());
        }

        if is_circular {
            self.active_circulars.insert(anchor);
        } else {
            self.active_circulars.remove(&anchor);
        }

        let old_anchor_val = wb
            .sheet(anchor.sheet)
            .map_or(CellValue::Empty, |s| s.get_value(anchor.row, anchor.col));
        let old_spill_dims = self.spills.get(&anchor).and_then(|sp| sp.spill_dims);
        let old_ghosts: Vec<(CellCoord, CellValue)> = self
            .spills
            .get(&anchor)
            .map(|sp| sp.ghost_cells.clone())
            .unwrap_or_default();
        let old_spill_rect = self.active_spill_rect_for_eval(wb, anchor);

        let cleared_ghost_coords = self.clear_spill_of_anchor(wb, anchor, seed_set);
        let mut modified_coords: Vec<CellCoord> = Vec::new();
        let mut released_circular_ghosts: Vec<CellCoord> = Vec::new();

        match outcome {
            EvaluatedOutcome::Circular => {
                // Retain historical ghost spill footprint for `anchor` across `#CALC!` turns using
                // relative `(dr, dc)` offsets so row/col insertions between `anchor` and former ghost
                // cells break the cycle cleanly instead of trapping shifted `RowId`/`ColId`s!
                let mut retained_slots: Vec<CircularGhostSlot> = Vec::new();
                if let Some((sr, sc)) = old_spill_dims {
                    if sr > 1 || sc > 1 {
                        if let Some(sheet) = wb.sheet(anchor.sheet) {
                            if let (Some(avr), Some(avc)) = (
                                sheet.rows.index_of(anchor.row),
                                sheet.cols.index_of(anchor.col),
                            ) {
                                for dr in 0..sr {
                                    for dc in 0..sc {
                                        if dr == 0 && dc == 0 {
                                            continue;
                                        }
                                        let Some(vr) = avr.checked_add(dr) else {
                                            continue;
                                        };
                                        let Some(vc) = avc.checked_add(dc) else {
                                            continue;
                                        };
                                        if let Some((rid, cid)) = sheet.cell_ids_at(vr, vc) {
                                            let gc = CellCoord::new(anchor.sheet, rid, cid);
                                            if sheet.get_formula(rid, cid).is_none()
                                                && !self.cell_to_fid.contains_key(&gc)
                                                && sheet.get_value(rid, cid).is_empty()
                                                && self
                                                    .spill_owners
                                                    .get(&gc)
                                                    .map_or(true, |&ow| ow == anchor)
                                            {
                                                retained_slots.push(CircularGhostSlot {
                                                    coord: gc,
                                                    dr,
                                                    dc,
                                                });
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                } else if !old_ghosts.is_empty() {
                    if let Some(sheet) = wb.sheet(anchor.sheet) {
                        if let (Some(avr), Some(avc)) = (
                            sheet.rows.index_of(anchor.row),
                            sheet.cols.index_of(anchor.col),
                        ) {
                            for &(gc, _) in &old_ghosts {
                                if let (Some(vr), Some(vc)) =
                                    (sheet.rows.index_of(gc.row), sheet.cols.index_of(gc.col))
                                {
                                    if vr >= avr
                                        && vc >= avc
                                        && (vr != avr || vc != avc)
                                        && sheet.get_formula(gc.row, gc.col).is_none()
                                        && !self.cell_to_fid.contains_key(&gc)
                                        && sheet.get_value(gc.row, gc.col).is_empty()
                                        && self
                                            .spill_owners
                                            .get(&gc)
                                            .map_or(true, |&ow| ow == anchor)
                                    {
                                        retained_slots.push(CircularGhostSlot {
                                            coord: gc,
                                            dr: vr - avr,
                                            dc: vc - avc,
                                        });
                                    }
                                }
                            }
                        }
                    }
                } else if let Some(existing) = self.circular_spill_ghosts.get(&anchor).cloned() {
                    if let Some(sheet) = wb.sheet(anchor.sheet) {
                        if let (Some(avr), Some(avc)) = (
                            sheet.rows.index_of(anchor.row),
                            sheet.cols.index_of(anchor.col),
                        ) {
                            for slot in existing {
                                let gc = slot.coord;
                                if sheet.rows.index_of(gc.row) == avr.checked_add(slot.dr)
                                    && sheet.cols.index_of(gc.col) == avc.checked_add(slot.dc)
                                    && sheet.get_formula(gc.row, gc.col).is_none()
                                    && !self.cell_to_fid.contains_key(&gc)
                                    && sheet.get_value(gc.row, gc.col).is_empty()
                                    && self
                                        .spill_owners
                                        .get(&gc)
                                        .map_or(true, |&ow| ow == anchor)
                                {
                                    retained_slots.push(slot);
                                }
                            }
                        }
                    }
                }
                self.clear_circular_spill_of_anchor(anchor);
                if !retained_slots.is_empty() {
                    for &slot in &retained_slots {
                        self.circular_spill_owners
                            .insert(slot.coord, (anchor, slot.dr, slot.dc));
                    }
                    self.circular_spill_ghosts.insert(anchor, retained_slots);
                }

                let err_cv = CellValue::Error(CellError::Calc);
                if let Some(sheet) = wb.sheet_mut(anchor.sheet) {
                    sheet.set_formula(anchor.row, anchor.col, Some(fid));
                    sheet.set_value(anchor.row, anchor.col, err_cv.clone());
                }
                overlay_values.insert(anchor, EvalScalar::Error(CellError::Calc));
                overlay_index.record_write(wb, anchor);
                self.spills.remove(&anchor);
                if old_anchor_val != err_cv || was_initial {
                    modified_coords.push(anchor);
                }
                for (gc, _) in cleared_ghost_coords {
                    overlay_values.insert(gc, EvalScalar::Empty);
                    overlay_index.record_write(wb, gc);
                    modified_coords.push(gc);
                }
            }
            EvaluatedOutcome::Scalar(scalar) => {
                released_circular_ghosts = self.clear_circular_spill_of_anchor(anchor);
                let new_cv = scalar.clone().into_cell_value(wb);
                if let Some(sheet) = wb.sheet_mut(anchor.sheet) {
                    sheet.set_formula(anchor.row, anchor.col, Some(fid));
                    sheet.set_value(anchor.row, anchor.col, new_cv.clone());
                }
                overlay_values.insert(anchor, scalar);
                overlay_index.record_write(wb, anchor);
                let is_static_da = self
                    .formulas
                    .get(&fid)
                    .is_some_and(|e| e.ast.is_static_dynamic_array());
                if is_static_da {
                    self.spills.insert(
                        anchor,
                        SpillEntry {
                            attempted_rect: None,
                            spill_dims: Some((1, 1)),
                            ghost_cells: Vec::new(),
                            blocked_cells: Vec::new(),
                            is_dynamic_result: true,
                        },
                    );
                } else {
                    self.spills.remove(&anchor);
                }
                if old_anchor_val != new_cv {
                    modified_coords.push(anchor);
                }
                for (gc, old_gv) in cleared_ghost_coords {
                    overlay_values.insert(gc, EvalScalar::Empty);
                    overlay_index.record_write(wb, gc);
                    if !old_gv.is_empty() {
                        modified_coords.push(gc);
                    }
                }
            }
            EvaluatedOutcome::PreserveCached(scalar) => {
                released_circular_ghosts = self.clear_circular_spill_of_anchor(anchor);
                let new_cv = scalar.clone().into_cell_value(wb);
                if let Some(sheet) = wb.sheet_mut(anchor.sheet) {
                    sheet.set_formula(anchor.row, anchor.col, Some(fid));
                    sheet.set_value(anchor.row, anchor.col, new_cv.clone());
                }
                overlay_values.insert(anchor, scalar);
                overlay_index.record_write(wb, anchor);
                self.spills.remove(&anchor);
                if old_anchor_val != new_cv || was_initial {
                    modified_coords.push(anchor);
                }
                for (gc, old_gv) in cleared_ghost_coords {
                    overlay_values.insert(gc, EvalScalar::Empty);
                    overlay_index.record_write(wb, gc);
                    if !old_gv.is_empty() {
                        modified_coords.push(gc);
                    }
                }
            }
            EvaluatedOutcome::DynamicArray(arr) => {
                released_circular_ghosts = self.clear_circular_spill_of_anchor(anchor);
                self.apply_dynamic_array_spill(
                    wb,
                    anchor,
                    fid,
                    arr,
                    &old_anchor_val,
                    &old_ghosts,
                    cleared_ghost_coords,
                    overlay_values,
                    overlay_index,
                    &mut modified_coords,
                );
            }
        }

        let new_spill_rect = self.active_spill_rect_for_eval(wb, anchor);
        let spill_shape_changed = old_spill_rect != new_spill_rect;

        let exited_cycle = was_circular && !is_circular;

        // Value-Equality Propagation Pruning!
        if modified_coords.is_empty()
            && !spill_shape_changed
            && !exited_cycle
            && released_circular_ghosts.is_empty()
        {
            return;
        }

        let mut try_wake_or_requeue = |dep: CellCoord, from_coord: CellCoord, wb_ref: &Workbook| {
            if (dep == anchor && from_coord == anchor) || circular_set.contains(&dep) {
                return;
            }
            if !evaluated_this_pass.contains(&dep) {
                if queued.insert(dep) {
                    worklist.push_back(dep);
                    queued_index.borrow_mut().record_queued(wb_ref, dep);
                }
            } else {
                let cnt = requeue_counts.entry(dep).or_insert(0);
                if *cnt < MAX_REQUEUES_PER_CELL_PER_PASS {
                    *cnt += 1;
                    evaluated_this_pass.remove(&dep);
                    overlay_index.reopened += 1;
                    queued.insert(dep);
                    worklist.push_back(dep);
                    queued_index.borrow_mut().record_queued(wb_ref, dep);
                }
            }
        };

        let mut woken_batch: Vec<(CellCoord, CellCoord)> = Vec::new();
        let mut record_wake = |dep: CellCoord, from_coord: CellCoord| {
            woken_batch.push((dep, from_coord));
        };

        // Batched dependency wake-up across all modified cells (anchor + spilled ghost cells):
        // handles point/spill edges per-coord and intersects range/dynamic watchers ONCE over
        // the bounding rectangle (so a 50k-row spill into previously empty full-column tails
        // wakes `SUM(A:A)` / `VLOOKUP(..., A:B, ...)` in `O(watchers)` instead of `O(K * watchers)`).
        if modified_coords.len() <= 2 {
            for &mc in &modified_coords {
                self.sync_cached_row_mutation(wb, mc.sheet, mc.row);
                changed_set.insert(mc);
                let mut next_deps = VecDeque::new();
                let mut next_set = CoordHashSet::default();
                self.collect_direct_dependents_of_cell(wb, mc, &mut next_deps, &mut next_set);
                for dep in next_deps {
                    record_wake(dep, mc);
                }
            }
        } else {
            let mut woken: CoordHashSet<CellCoord> = CoordHashSet::default();
            let mut bbox_by_sheet: CoordHashMap<SheetId, Option<VisualRect>> =
                CoordHashMap::default();
            for &mc in &modified_coords {
                self.sync_cached_row_mutation(wb, mc.sheet, mc.row);
                changed_set.insert(mc);
                if let Some(pts) = self.point_dependents.get(&mc) {
                    pts.for_each(|dep| {
                        if self.cell_to_fid.contains_key(&dep) && woken.insert(dep) {
                            record_wake(dep, mc);
                        }
                    });
                }
                if let Some(sps) = self.spill_dependents.get(&mc) {
                    sps.for_each(|dep| {
                        if self.cell_to_fid.contains_key(&dep) && woken.insert(dep) {
                            record_wake(dep, mc);
                        }
                    });
                }
                let entry = bbox_by_sheet.entry(mc.sheet).or_insert(None);
                if let Some(st) = wb.sheet(mc.sheet) {
                    if let (Some(vr), Some(vc)) =
                        (st.rows.index_of(mc.row), st.cols.index_of(mc.col))
                    {
                        *entry = Some(match *entry {
                            None => VisualRect {
                                top_row: vr,
                                left_col: vc,
                                bottom_row: vr,
                                right_col: vc,
                            },
                            Some(b) => VisualRect {
                                top_row: b.top_row.min(vr),
                                left_col: b.left_col.min(vc),
                                bottom_row: b.bottom_row.max(vr),
                                right_col: b.right_col.max(vc),
                            },
                        });
                    }
                }
            }
            for (sid, rect_opt) in bbox_by_sheet {
                let mut push_rect_dep = |dep: CellCoord| {
                    if self.cell_to_fid.contains_key(&dep) && woken.insert(dep) {
                        record_wake(dep, anchor);
                    }
                };
                if let Some(st) = wb.sheet(sid) {
                    if let Some(rect) = rect_opt {
                        if self
                            .range_watchers
                            .get(&sid)
                            .is_some_and(|v| !v.is_empty())
                        {
                            self.watched_rects_on(st)
                                .for_each_intersecting(rect, &mut push_rect_dep);
                        }
                        if let Some(dyn_ws) = self.dynamic_watchers.get(&sid) {
                            for &(dep, wrect) in dyn_ws {
                                if wrect.intersects(rect) {
                                    push_rect_dep(dep);
                                }
                            }
                        }
                    } else {
                        if let Some(watchers) = self.range_watchers.get(&sid) {
                            for (dep, _) in watchers {
                                push_rect_dep(*dep);
                            }
                        }
                        if let Some(dyn_ws) = self.dynamic_watchers.get(&sid) {
                            for &(dep, _) in dyn_ws {
                                push_rect_dep(dep);
                            }
                        }
                    }
                }
            }
        }

        if exited_cycle && !modified_coords.contains(&anchor) {
            let mut next_deps = VecDeque::new();
            let mut next_set = CoordHashSet::default();
            self.collect_formula_output_dependents(wb, anchor, &mut next_deps, &mut next_set);
            for dep in next_deps {
                record_wake(dep, anchor);
            }
        }

        for rgc in &released_circular_ghosts {
            if !modified_coords.contains(rgc) {
                let mut next_deps = VecDeque::new();
                let mut next_set = CoordHashSet::default();
                self.collect_direct_dependents_of_cell(wb, *rgc, &mut next_deps, &mut next_set);
                for dep in next_deps {
                    record_wake(dep, *rgc);
                }
            }
        }

        // Wake `A1#` spill dependents whenever `spill_shape_changed` OR ANY cell in the spilled range
        // (`anchor` OR any `ghost_cell`!) modified its value!
        if spill_shape_changed || !modified_coords.is_empty() || exited_cycle {
            if let Some(sp_deps) = self.spill_dependents.get(&anchor).map(SmallDepSet::to_vec) {
                for dep in sp_deps {
                    record_wake(dep, anchor);
                }
            }
        }

        if woken_batch.len() > 1 {
            woken_batch.compact_sort_by_key(|&(dep, _)| coord_sort_key(wb, dep));
        }
        for (dep, from_coord) in woken_batch {
            try_wake_or_requeue(dep, from_coord, wb);
        }
    }

    #[allow(clippy::too_many_arguments)]
    fn apply_dynamic_array_spill(
        &mut self,
        wb: &mut Workbook,
        anchor: CellCoord,
        fid: FormulaId,
        arr: Array2D,
        old_anchor_val: &CellValue,
        old_ghosts: &[(CellCoord, CellValue)],
        cleared_ghosts: Vec<(CellCoord, CellValue)>,
        overlay_values: &mut CoordHashMap<CellCoord, EvalScalar>,
        overlay_index: &mut OverlaySheetIndex,
        modified_coords: &mut Vec<CellCoord>,
    ) {
        let Some((vr, vc)) = wb
            .sheet(anchor.sheet)
            .and_then(|s| Some((s.rows.index_of(anchor.row)?, s.cols.index_of(anchor.col)?)))
        else {
            return;
        };

        let end_row_u64 = (vr as u64) + (arr.rows as u64);
        let end_col_u64 = (vc as u64) + (arr.cols as u64);

        if end_row_u64 > EXCEL_MAX_ROWS as u64 || end_col_u64 > EXCEL_MAX_COLS as u64 {
            let err_cv = CellValue::Error(CellError::Spill);
            if let Some(sheet) = wb.sheet_mut(anchor.sheet) {
                sheet.set_formula(anchor.row, anchor.col, Some(fid));
                sheet.set_value(anchor.row, anchor.col, err_cv.clone());
            }
            overlay_values.insert(anchor, EvalScalar::Error(CellError::Spill));
            overlay_index.record_write(wb, anchor);
            self.spills.insert(
                anchor,
                SpillEntry {
                    attempted_rect: None,
                    spill_dims: None,
                    ghost_cells: Vec::new(),
                    blocked_cells: vec![anchor],
                    is_dynamic_result: true,
                },
            );
            if *old_anchor_val != err_cv {
                modified_coords.push(anchor);
            }
            for (gc, old_gv) in cleared_ghosts {
                overlay_values.insert(gc, EvalScalar::Empty);
                overlay_index.record_write(wb, gc);
                if !old_gv.is_empty() {
                    modified_coords.push(gc);
                }
            }
            return;
        }

        let bot_row = (end_row_u64 - 1) as u32;
        let right_col = (end_col_u64 - 1) as u32;
        let target_rect = VisualRect {
            top_row: vr,
            left_col: vc,
            bottom_row: bot_row,
            right_col,
        };

        if let Some(sheet) = wb.sheet_mut(anchor.sheet) {
            let _ = sheet.ensure_grid_size(bot_row + 1, right_col + 1);
        }

        let mut blockers: Vec<CellCoord> = Vec::new();
        if !target_rect.is_single_cell() {
            if let Some(sheet) = wb.sheet(anchor.sheet) {
                for &(m, m_rect) in sheet.active_merges_shared().iter() {
                    if m_rect.intersects(target_rect) {
                        blockers.push(CellCoord::new(anchor.sheet, m.top_row, m.left_col));
                    }
                }
                for r_off in 0..(arr.rows as u32) {
                    for c_off in 0..(arr.cols as u32) {
                        if r_off == 0 && c_off == 0 {
                            continue;
                        }
                        let tr = vr + r_off;
                        let tc = vc + c_off;
                        if let Some((rid, cid)) = sheet.cell_ids_at(tr, tc) {
                            let coord = CellCoord::new(anchor.sheet, rid, cid);
                            let view = sheet.get_cell(rid, cid);
                            let has_other_formula =
                                view.formula.is_some() || self.cell_to_fid.contains_key(&coord);
                            let has_other_spill = self
                                .spill_owners
                                .get(&coord)
                                .is_some_and(|&ow| ow != anchor);
                            if (!view.value.is_empty() || has_other_formula || has_other_spill)
                                && !blockers.contains(&coord)
                            {
                                blockers.push(coord);
                            }
                        }
                    }
                }
            }
        }

        if !blockers.is_empty() {
            let err_cv = CellValue::Error(CellError::Spill);
            if let Some(sheet) = wb.sheet_mut(anchor.sheet) {
                sheet.set_formula(anchor.row, anchor.col, Some(fid));
                sheet.set_value(anchor.row, anchor.col, err_cv.clone());
            }
            overlay_values.insert(anchor, EvalScalar::Error(CellError::Spill));
            overlay_index.record_write(wb, anchor);
            self.spills.insert(
                anchor,
                SpillEntry {
                    attempted_rect: Some(target_rect),
                    spill_dims: None,
                    ghost_cells: Vec::new(),
                    blocked_cells: blockers,
                    is_dynamic_result: true,
                },
            );
            if *old_anchor_val != err_cv {
                modified_coords.push(anchor);
            }
            for (gc, old_gv) in cleared_ghosts {
                overlay_values.insert(gc, EvalScalar::Empty);
                overlay_index.record_write(wb, gc);
                if !old_gv.is_empty() {
                    modified_coords.push(gc);
                }
            }
            return;
        }

        let old_ghost_map: CoordHashMap<CellCoord, CellValue> = old_ghosts.iter().cloned().collect();
        let mut new_ghosts: Vec<(CellCoord, CellValue)> =
            Vec::with_capacity(arr.values.len().saturating_sub(1));

        let top_left_scalar = arr.get(0, 0).clone();
        let anchor_scalar = if top_left_scalar.is_empty() {
            EvalScalar::Number(0.0)
        } else {
            top_left_scalar
        };
        let anchor_cv = anchor_scalar.clone().into_cell_value(wb);
        if let Some(sheet) = wb.sheet_mut(anchor.sheet) {
            sheet.set_formula(anchor.row, anchor.col, Some(fid));
            sheet.set_value(anchor.row, anchor.col, anchor_cv.clone());
        }
        overlay_values.insert(anchor, anchor_scalar);
        overlay_index.record_write(wb, anchor);
        if *old_anchor_val != anchor_cv {
            modified_coords.push(anchor);
        }

        for r in 0..arr.rows {
            for c in 0..arr.cols {
                if r == 0 && c == 0 {
                    continue;
                }
                let raw_sc = arr.get(r, c).clone();
                let sc = if raw_sc.is_empty() {
                    EvalScalar::Number(0.0)
                } else {
                    raw_sc
                };
                let cv = sc.clone().into_cell_value(wb);
                if let Some(sheet) = wb.sheet_mut(anchor.sheet) {
                    if let Some((rid, cid)) = sheet.cell_ids_at(vr + r as u32, vc + c as u32) {
                        let g_coord = CellCoord::new(anchor.sheet, rid, cid);
                        sheet.set_value(rid, cid, cv.clone());
                        overlay_values.insert(g_coord, sc);
                        overlay_index.record_write(wb, g_coord);
                        self.spill_owners.insert(g_coord, anchor);
                        if old_ghost_map.get(&g_coord) != Some(&cv) {
                            modified_coords.push(g_coord);
                        }
                        if self
                            .circular_spill_owners
                            .get(&g_coord)
                            .is_some_and(|&(ow, _, _)| ow != anchor)
                        {
                            self.circular_spill_owners.remove(&g_coord);
                        }
                        new_ghosts.push((g_coord, cv));
                    }
                }
            }
        }

        let new_ghost_coords: CoordHashSet<CellCoord> = new_ghosts.iter().map(|(c, _)| *c).collect();
        for (gc, old_gv) in cleared_ghosts {
            if !new_ghost_coords.contains(&gc) {
                overlay_values.insert(gc, EvalScalar::Empty);
                overlay_index.record_write(wb, gc);
                if !old_gv.is_empty() {
                    modified_coords.push(gc);
                }
            }
        }

        self.spills.insert(
            anchor,
            SpillEntry {
                attempted_rect: None,
                spill_dims: Some((arr.rows as u32, arr.cols as u32)),
                ghost_cells: new_ghosts,
                blocked_cells: Vec::new(),
                is_dynamic_result: true,
            },
        );
    }

    #[must_use]
    fn clear_spill_of_anchor(
        &mut self,
        wb: &mut Workbook,
        anchor: CellCoord,
        seed_set: &CoordHashSet<CellCoord>,
    ) -> Vec<(CellCoord, CellValue)> {
        let Some(sp) = self.spills.get_mut(&anchor) else {
            return Vec::new();
        };
        let old_ghosts = std::mem::take(&mut sp.ghost_cells);
        let mut cleared = Vec::with_capacity(old_ghosts.len());

        for (g_coord, ghost_val) in old_ghosts {
            if self.spill_owners.get(&g_coord) == Some(&anchor) {
                self.spill_owners.remove(&g_coord);
            }
            let Some(sheet) = wb.sheet_mut(g_coord.sheet) else {
                continue;
            };
            let current_val = sheet.get_value(g_coord.row, g_coord.col);
            let has_formula = sheet.get_formula(g_coord.row, g_coord.col).is_some()
                || self.cell_to_fid.contains_key(&g_coord);
            let user_edited_same_val = seed_set.contains(&g_coord) && !current_val.is_empty();

            if !has_formula && current_val == ghost_val && !user_edited_same_val {
                sheet.set_value(g_coord.row, g_coord.col, CellValue::Empty);
                cleared.push((g_coord, ghost_val));
            }
        }
        cleared
    }

    fn reconcile_spill_edits(
        &mut self,
        wb: &mut Workbook,
        seed_set: &CoordHashSet<CellCoord>,
        worklist: &mut VecDeque<CellCoord>,
        queued: &mut CoordHashSet<CellCoord>,
    ) {
        let mut dirty_anchors = Vec::new();
        for (&anchor, sp) in &mut self.spills.entries {
            let Some(sheet) = wb.sheet(anchor.sheet) else {
                continue;
            };
            let mut tampered = false;
            sp.ghost_cells.retain(|(g_coord, ghost_val)| {
                let cur_val = sheet.get_value(g_coord.row, g_coord.col);
                let has_formula = sheet.get_formula(g_coord.row, g_coord.col).is_some()
                    || self.cell_to_fid.contains_key(g_coord);
                let user_edited = (seed_set.contains(g_coord) && !cur_val.is_empty())
                    || has_formula
                    || cur_val != *ghost_val;
                if user_edited {
                    self.spill_owners.remove(g_coord);
                    tampered = true;
                    false
                } else {
                    true
                }
            });
            if tampered {
                dirty_anchors.push(anchor);
                continue;
            }

            if !sp.blocked_cells.is_empty() {
                let obstacle_changed = sp.blocked_cells.iter().any(|bc| {
                    seed_set.contains(bc)
                        || (sheet.get_value(bc.row, bc.col).is_empty()
                            && sheet.get_formula(bc.row, bc.col).is_none()
                            && !self.cell_to_fid.contains_key(bc))
                }) || sp.attempted_rect.is_some_and(|rect| {
                    seed_set.iter().any(|sc| {
                        sc.sheet == anchor.sheet
                            && sheet
                                .rows
                                .index_of(sc.row)
                                .zip(sheet.cols.index_of(sc.col))
                                .is_some_and(|(vr, vc)| rect.contains(vr, vc))
                    })
                });
                if obstacle_changed {
                    dirty_anchors.push(anchor);
                }
            }
        }

        let circ_anchors: Vec<CellCoord> = self.circular_spill_ghosts.keys().copied().collect();
        for anchor in circ_anchors {
            let anchor_pos = wb.sheet(anchor.sheet).and_then(|s| {
                Some((
                    s.rows.index_of(anchor.row)?,
                    s.cols.index_of(anchor.col)?,
                ))
            });
            let Some((avr, avc)) = anchor_pos else {
                let old_coords = self.clear_circular_spill_of_anchor(anchor);
                self.pending_wake_coords.extend(old_coords);
                continue;
            };

            if let Some(slots) = self.circular_spill_ghosts.get(&anchor) {
                let mut need_r = 0u32;
                let mut need_c = 0u32;
                for slot in slots {
                    if let (Some(vr), Some(vc)) = (avr.checked_add(slot.dr), avc.checked_add(slot.dc))
                    {
                        if vr < EXCEL_MAX_ROWS && vc < EXCEL_MAX_COLS {
                            need_r = need_r.max(vr + 1);
                            need_c = need_c.max(vc + 1);
                        }
                    }
                }
                if need_r > 0 || need_c > 0 {
                    if let Some(sheet_mut) = wb.sheet_mut(anchor.sheet) {
                        let _ = sheet_mut.ensure_grid_size(need_r, need_c);
                    }
                }
            }

            let Some(sheet) = wb.sheet(anchor.sheet) else {
                continue;
            };
            let Some(mut slots) = self.circular_spill_ghosts.remove(&anchor) else {
                continue;
            };
            // Phase 1: Detach all old `(coord -> anchor)` entries first so in-place shifts
            // (e.g. `remove_row_at` shifting `dr = 2` up into `dr = 1`) never alias or clobber!
            for s in &slots {
                if self
                    .circular_spill_owners
                    .get(&s.coord)
                    .is_some_and(|&(ow, _, _)| ow == anchor)
                {
                    self.circular_spill_owners.remove(&s.coord);
                }
            }

            let mut tampered = false;
            // Phase 2: Re-resolve every `(dr, dc)` offset at `(avr + dr, avc + dc)`.
            slots.retain_mut(|slot| {
                let old_gc = slot.coord;
                let (Some(vr), Some(vc)) = (avr.checked_add(slot.dr), avc.checked_add(slot.dc))
                else {
                    self.pending_wake_coords.insert(old_gc);
                    tampered = true;
                    return false;
                };
                if vr >= EXCEL_MAX_ROWS || vc >= EXCEL_MAX_COLS {
                    self.pending_wake_coords.insert(old_gc);
                    tampered = true;
                    return false;
                }
                let Some((rid, cid)) = sheet.cell_ids_at(vr, vc) else {
                    self.pending_wake_coords.insert(old_gc);
                    tampered = true;
                    return false;
                };
                let cur_gc = CellCoord::new(anchor.sheet, rid, cid);
                let cur_val = sheet.get_value(rid, cid);
                let has_formula = sheet.get_formula(rid, cid).is_some()
                    || self.cell_to_fid.contains_key(&cur_gc);
                let other_spill = self
                    .spill_owners
                    .get(&cur_gc)
                    .is_some_and(|&ow| ow != anchor);
                if has_formula || !cur_val.is_empty() || other_spill {
                    if cur_gc != old_gc {
                        self.pending_wake_coords.insert(old_gc);
                    }
                    tampered = true;
                    false
                } else {
                    if cur_gc != old_gc {
                        self.pending_wake_coords.insert(old_gc);
                        self.pending_wake_coords.insert(cur_gc);
                        slot.coord = cur_gc;
                        tampered = true;
                    }
                    true
                }
            });

            // Phase 3: Re-attach all surviving `(coord -> (anchor, dr, dc))` entries cleanly.
            if !slots.is_empty() {
                for &s in &slots {
                    self.circular_spill_owners
                        .insert(s.coord, (anchor, s.dr, s.dc));
                }
                self.circular_spill_ghosts.insert(anchor, slots);
            }
            if tampered && !dirty_anchors.contains(&anchor) {
                dirty_anchors.push(anchor);
            }
        }

        for anchor in dirty_anchors {
            if self.cell_to_fid.contains_key(&anchor) && queued.insert(anchor) {
                worklist.push_back(anchor);
            }
        }
    }

    fn collect_direct_dependents_of_cell(
        &self,
        wb: &Workbook,
        cell: CellCoord,
        out_q: &mut VecDeque<CellCoord>,
        out_set: &mut CoordHashSet<CellCoord>,
    ) {
        let mut push = |dep: CellCoord| {
            if self.cell_to_fid.contains_key(&dep) && out_set.insert(dep) {
                out_q.push_back(dep);
            }
        };

        if let Some(pts) = self.point_dependents.get(&cell) {
            pts.for_each(&mut push);
        }
        if let Some(sps) = self.spill_dependents.get(&cell) {
            sps.for_each(&mut push);
        }

        let pos_opt = wb
            .sheet(cell.sheet)
            .and_then(|s| Some((s, s.rows.index_of(cell.row)?, s.cols.index_of(cell.col)?)));

        if let Some(watchers) = self.range_watchers.get(&cell.sheet) {
            if !watchers.is_empty() {
                match pos_opt {
                    Some((sheet, vr, vc)) => {
                        self.watched_rects_on(sheet).for_each_at(vr, vc, &mut push);
                    }
                    None => {
                        for (dep, _) in watchers {
                            push(*dep);
                        }
                    }
                }
            }
        }

        if let Some(dyn_ws) = self.dynamic_watchers.get(&cell.sheet) {
            match pos_opt {
                Some((_, vr, vc)) => {
                    for &(dep, rect) in dyn_ws {
                        if rect.contains(vr, vc) {
                            push(dep);
                        }
                    }
                }
                None => {
                    for &(dep, _) in dyn_ws {
                        push(dep);
                    }
                }
            }
        }
    }

    /// Collects all direct dependents of `cell` AND, if `cell` owns spilled ghost cells
    /// (currently active in `spills` or preserved in `circular_spill_ghosts`), all direct
    /// dependents of `cell`'s ghost cells using bounding-rectangle intersection in `O(watchers)`.
    fn collect_formula_output_dependents(
        &self,
        wb: &Workbook,
        cell: CellCoord,
        out_q: &mut VecDeque<CellCoord>,
        out_set: &mut CoordHashSet<CellCoord>,
    ) {
        self.collect_direct_dependents_of_cell(wb, cell, out_q, out_set);

        let active_ghosts = self
            .spills
            .get(&cell)
            .map(|sp| sp.ghost_cells.as_slice())
            .unwrap_or(&[]);
        let circ_ghosts = self
            .circular_spill_ghosts
            .get(&cell)
            .map(|v| v.as_slice())
            .unwrap_or(&[]);
        if active_ghosts.is_empty() && circ_ghosts.is_empty() {
            return;
        }

        let mut push = |dep: CellCoord| {
            if self.cell_to_fid.contains_key(&dep) && out_set.insert(dep) {
                out_q.push_back(dep);
            }
        };

        let sheet_opt = wb.sheet(cell.sheet);
        let mut bbox: Option<VisualRect> = None;
        let mut extend_bbox = |gc: CellCoord| {
            if let Some(pts) = self.point_dependents.get(&gc) {
                pts.for_each(&mut push);
            }
            if let Some(st) = sheet_opt {
                if let (Some(vr), Some(vc)) = (st.rows.index_of(gc.row), st.cols.index_of(gc.col)) {
                    bbox = Some(match bbox {
                        None => VisualRect {
                            top_row: vr,
                            left_col: vc,
                            bottom_row: vr,
                            right_col: vc,
                        },
                        Some(b) => VisualRect {
                            top_row: b.top_row.min(vr),
                            left_col: b.left_col.min(vc),
                            bottom_row: b.bottom_row.max(vr),
                            right_col: b.right_col.max(vc),
                        },
                    });
                }
            }
        };

        for &(gc, _) in active_ghosts {
            extend_bbox(gc);
        }
        if let Some(st) = sheet_opt {
            if let (Some(avr), Some(avc)) = (
                st.rows.index_of(cell.row),
                st.cols.index_of(cell.col),
            ) {
                for slot in circ_ghosts {
                    if st.rows.index_of(slot.coord.row) == avr.checked_add(slot.dr)
                        && st.cols.index_of(slot.coord.col) == avc.checked_add(slot.dc)
                    {
                        extend_bbox(slot.coord);
                    }
                }
            }
        } else {
            for slot in circ_ghosts {
                extend_bbox(slot.coord);
            }
        }

        if let (Some(st), Some(ghost_rect)) = (sheet_opt, bbox) {
            if self
                .range_watchers
                .get(&cell.sheet)
                .is_some_and(|v| !v.is_empty())
            {
                self.watched_rects_on(st)
                    .for_each_intersecting(ghost_rect, &mut push);
            }
            if let Some(dyn_ws) = self.dynamic_watchers.get(&cell.sheet) {
                for &(dep, rect) in dyn_ws {
                    if rect.intersects(ghost_rect) {
                        push(dep);
                    }
                }
            }
        }
    }

    fn effective_spill_rect_for_deps(
        &self,
        wb: &Workbook,
        anchor: CellCoord,
    ) -> Option<VisualRect> {
        if let Some(rect) = self.active_spill_rect_for_eval(wb, anchor) {
            return Some(rect);
        }
        let ghosts = self.circular_spill_ghosts.get(&anchor)?;
        let sheet = wb.sheet(anchor.sheet)?;
        let avr = sheet.rows.index_of(anchor.row)?;
        let avc = sheet.cols.index_of(anchor.col)?;
        let mut min_r = avr;
        let mut max_r = avr;
        let mut min_c = avc;
        let mut max_c = avc;
        for slot in ghosts {
            if let (Some(gr), Some(gc_v)) = (
                sheet.rows.index_of(slot.coord.row),
                sheet.cols.index_of(slot.coord.col),
            ) {
                if avr.checked_add(slot.dr) == Some(gr) && avc.checked_add(slot.dc) == Some(gc_v) {
                    min_r = min_r.min(gr);
                    max_r = max_r.max(gr);
                    min_c = min_c.min(gc_v);
                    max_c = max_c.max(gc_v);
                }
            }
        }
        Some(VisualRect {
            top_row: min_r,
            left_col: min_c,
            bottom_row: max_r,
            right_col: max_c,
        })
    }

    pub(crate) fn record_queued_formulas_in_rect<F>(
        &self,
        _wb: &Workbook,
        sheet: &rspreadsheet_model::SheetStore,
        rect: VisualRect,
        mut on_coord: F,
    ) where
        F: FnMut(CellCoord),
    {
        sheet.for_each_cell_in_visual_rect(rect, |_vr, _vc, rid, cid, view| {
            if view.formula.is_some() {
                on_coord(CellCoord::new(sheet.id, rid, cid));
            }
        });
        let cells = u64::from(rect.row_span()) * u64::from(rect.col_span());
        if cells < self.needs_initial_eval_coords.len() as u64 {
            for vr in rect.top_row..=rect.bottom_row {
                for vc in rect.left_col..=rect.right_col {
                    if let Some((rid, cid)) = sheet.cell_ids_at(vr, vc) {
                        let fc = CellCoord::new(sheet.id, rid, cid);
                        if self.needs_initial_eval_coords.contains(&fc) {
                            on_coord(fc);
                        }
                    }
                }
            }
        } else {
            for &fc in &self.needs_initial_eval_coords {
                if fc.sheet == sheet.id
                    && sheet
                        .rows
                        .index_of(fc.row)
                        .zip(sheet.cols.index_of(fc.col))
                        .is_some_and(|(vr, vc)| rect.contains(vr, vc))
                {
                    on_coord(fc);
                }
            }
        }
        for &anchor in &self.spills.spread {
            if anchor.sheet == sheet.id && self.active_cell_spills_into_rect(sheet, anchor, rect) {
                on_coord(anchor);
            }
        }
    }

    fn queued_precedents_of(
        &self,
        wb: &Workbook,
        fid: FormulaId,
        queued: &CoordHashSet<CellCoord>,
        queued_index: &RefCell<QueuedSpatialIndex>,
        evaluated: &CoordHashSet<CellCoord>,
    ) -> Vec<CellCoord> {
        let Some(entry) = self.formulas.get(&fid) else {
            return Vec::new();
        };
        let mut found = ReadFormulaTracker::default();
        let mut add = |c: CellCoord| {
            if c != entry.owner && queued.contains(&c) && !evaluated.contains(&c) {
                found.record(c);
            }
        };

        for &pt in entry.uncond_point_precedents() {
            add(pt);
            if let Some(spill_anchor) = self.effective_spill_owner_coord(wb, pt) {
                add(spill_anchor);
            }
        }
        for &sp in entry.uncond_static_spills() {
            add(sp);
        }
        let dyn_spills = if entry.has_conditional_branch {
            &[][..]
        } else {
            entry.dynamic_spills()
        };
        for &sp in dyn_spills {
            add(sp);
        }

        let uncond_ranges = entry.uncond_static_ranges();
        let dyn_deps = if entry.has_conditional_branch {
            &[][..]
        } else {
            entry.dynamic_deps()
        };

        if !uncond_ranges.is_empty() || !dyn_deps.is_empty() {
            let ranges: Vec<(SheetId, VisualRect)> = uncond_ranges
                .iter()
                .filter_map(|(sid, wr)| Some((*sid, wr.resolve(wb.sheet(*sid)?)?)))
                .collect();
            let cells: usize = ranges
                .iter()
                .map(|(_, r)| (r.row_span() as usize).saturating_mul(r.col_span() as usize))
                .fold(0, usize::saturating_add);
            if cells < queued.len() && cells <= 64 && dyn_deps.is_empty() {
                for (sid, rect) in &ranges {
                    let Some(sheet) = wb.sheet(*sid) else {
                        continue;
                    };
                    for vr in rect.top_row..=rect.bottom_row {
                        for vc in rect.left_col..=rect.right_col {
                            if let Some((row, col)) = sheet.cell_ids_at(vr, vc) {
                                add(CellCoord::new(*sid, row, col));
                            }
                        }
                    }
                }
            } else {
                for &(sid, rect) in &ranges {
                    queued_index.borrow_mut().for_each_live_in_rect(sid, rect, evaluated, &mut add);
                }
                for d in dyn_deps {
                    queued_index.borrow_mut().for_each_live_in_rect(d.sheet, d.rect, evaluated, &mut add);
                }
            }

            // Also check active or circular spill anchors that could spill into any precedent range
            // from outside the range (O(|spills|) instead of O(|queued|)!).
            if self.spills.has_spread() || !self.circular_spill_ghosts.is_empty() {
                for &anchor in self
                    .spills
                    .spread
                    .iter()
                    .chain(self.circular_spill_ghosts.keys())
                {
                    if anchor == entry.owner
                        || !queued.contains(&anchor)
                        || evaluated.contains(&anchor)
                    {
                        continue;
                    }
                    let Some(sp_rect) = self.effective_spill_rect_for_deps(wb, anchor) else {
                        continue;
                    };
                    let hits_static = ranges
                        .iter()
                        .any(|&(sid, r)| sid == anchor.sheet && r.intersects(sp_rect));
                    let hits_dyn = dyn_deps
                        .iter()
                        .any(|d| d.sheet == anchor.sheet && d.rect.intersects(sp_rect));
                    if hits_static || hits_dyn {
                        add(anchor);
                    }
                }
            }
        }

        let mut out = found.vec;
        sort_coords_deterministic(wb, &mut out);
        out
    }

    fn upgrade_pending_tail_bindings(&mut self, wb: &mut Workbook, shifted_sheets: &CoordHashSet<SheetId>) {
        if !self.pending_tail_fids.is_empty() {
            let mut required_sizes: CoordHashMap<SheetId, (u32, u32)> = CoordHashMap::default();
            for &fid in &self.pending_tail_fids {
                if let Some(entry) = self.formulas.get(&fid) {
                    collect_pending_tail_bounds(
                        wb,
                        entry.owner.sheet,
                        &entry.ast,
                        &mut required_sizes,
                    );
                }
            }
            for (sid, (min_r, min_c)) in required_sizes {
                if let Some(sheet) = wb.sheet_mut(sid) {
                    let _ = sheet.ensure_grid_size(
                        min_r.min(EXCEL_MAX_ROWS),
                        min_c.min(EXCEL_MAX_COLS),
                    );
                }
            }
        }

        // Only inspect formulas that either have pending-tail/named-sheet refs, watch a shifted sheet,
        // or contain structured table references whose resolved table slice may have shifted.
        let candidate_fids: Vec<FormulaId> = if shifted_sheets.is_empty() {
            self.pending_tail_fids.iter().copied().collect()
        } else {
            self.formulas
                .iter()
                .filter_map(|(&fid, entry)| {
                    if self.pending_tail_fids.contains(&fid)
                        || entry
                            .static_ranges()
                            .iter()
                            .any(|(sid, _)| shifted_sheets.contains(sid))
                        || ast_has_structured_ref(&entry.ast)
                    {
                        Some(fid)
                    } else {
                        None
                    }
                })
                .collect()
        };

        for fid in candidate_fids {
            let mut changed = false;
            let Some(entry_mut) = self.formulas.get_mut(&fid) else {
                continue;
            };
            let owner_sheet = entry_mut.owner.sheet;
            let has_struct_ref = !shifted_sheets.is_empty() && ast_has_structured_ref(&entry_mut.ast);
            // Mutate in-place via `Arc::make_mut` without unconditionally cloning every AST!
            let ast_mut = Arc::make_mut(&mut entry_mut.ast);
            upgrade_ast_axes(wb, owner_sheet, ast_mut, &mut changed);
            let still_pending = ast_has_pending_tail_or_named_sheet(ast_mut);
            if still_pending {
                self.pending_tail_fids.insert(fid);
            } else {
                self.pending_tail_fids.remove(&fid);
            }
            if changed || has_struct_ref {
                let updated_ast = Arc::clone(&self.formulas[&fid].ast);
                self.replace_entry_ast_and_static_edges(wb, fid, updated_ast);
            }
        }
    }
}

/// Pins unqualified [`ExprAst::StructuredRef`] nodes to the exact `TableDef` containing `owner`
/// (resolving `table_id` and `ColId`s even when multiple tables on the same sheet share column names).
fn refine_unqualified_structured_refs(wb: &Workbook, owner: CellCoord, root_ast: &mut ExprAst) {
    let owner_vr_vc = wb.sheet(owner.sheet).and_then(|sh| {
        Some((sh.rows.index_of(owner.row)?, sh.cols.index_of(owner.col)?))
    });
    let mut stack = walk_from(root_ast);
    while let Some(ast) = stack.pop() {
        match ast {
            ExprAst::StructuredRef(sr) => {
                if sr.table_name.is_empty() && sr.table_id.is_none() {
                    if let Some((sh, tbl, rect, _)) = find_table_for_structured_ref(
                        wb,
                        owner.sheet,
                        owner_vr_vc,
                        "",
                        sr.table_sheet,
                        None,
                    ) {
                        sr.table_sheet = Some(sh.id);
                        sr.table_id = Some(tbl.id);
                        if sr.col_start_id.is_none() {
                            if let Some(cname) = sr.col_start_name.as_deref() {
                                if let Some((_, cid)) =
                                    find_table_column_by_name(wb, sh, tbl, rect, cname)
                                {
                                    sr.col_start_id = Some(cid);
                                }
                            }
                        }
                        if sr.col_end_id.is_none() {
                            if let Some(cname) = sr.col_end_name.as_deref() {
                                if let Some((_, cid)) =
                                    find_table_column_by_name(wb, sh, tbl, rect, cname)
                                {
                                    sr.col_end_id = Some(cid);
                                }
                            }
                        }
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
                for a in args {
                    stack.push(a);
                }
            }
            _ => {}
        }
    }
}

fn ast_has_structured_ref(root_ast: &ExprAst) -> bool {
    let mut stack = walk_from(root_ast);
    while let Some(ast) = stack.pop() {
        match ast {
            ExprAst::StructuredRef(_) => return true,
            ExprAst::UnaryOp { expr, .. } => stack.push(expr),
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                stack.push(rhs);
                stack.push(lhs);
            }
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

fn collect_ast_name_refs(root_ast: &ExprAst, owner_sheet: SheetId, out: &mut Vec<(SheetId, String)>) {
    let mut stack = walk_from(root_ast);
    while let Some(ast) = stack.pop() {
        match ast {
            ExprAst::NameRef(name) => out.push((owner_sheet, name.to_string())),
            ExprAst::UnaryOp { expr, .. } => stack.push(expr),
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                stack.push(rhs);
                stack.push(lhs);
            }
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
}

fn ast_has_pending_tail_or_named_sheet(root_ast: &ExprAst) -> bool {
    let mut stack = walk_from(root_ast);
    while let Some(ast) = stack.pop() {
        match ast {
            ExprAst::CellRef(cr) => {
                if matches!(cr.sheet, BoundSheet::External(_)) {
                    continue;
                }
                if matches!(cr.sheet, BoundSheet::Named(_))
                    || matches!(cr.row, BoundAxis::PendingTail(_))
                    || matches!(cr.col, BoundAxis::PendingTail(_))
                {
                    return true;
                }
            }
            ExprAst::RangeRef(rr) => {
                if matches!(rr.sheet, BoundSheet::External(_)) {
                    continue;
                }
                if matches!(rr.sheet, BoundSheet::Named(_))
                    || matches!(rr.r1, BoundAxis::PendingTail(_))
                    || matches!(rr.c1, BoundAxis::PendingTail(_))
                    || matches!(rr.r2, BoundAxis::PendingTail(_))
                    || matches!(rr.c2, BoundAxis::PendingTail(_))
                {
                    return true;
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
                for arg in args {
                    stack.push(arg);
                }
            }
            _ => {}
        }
    }
    false
}

fn mark_active_stack_cycles(
    active_stack: &[CellCoord],
    cycle_targets: &[CellCoord],
    circular_set: &mut CoordHashSet<CellCoord>,
) -> bool {
    let mut hit = false;
    for ct in cycle_targets {
        if let Some(pos) = active_stack.iter().position(|c| c == ct) {
            for &member in &active_stack[pos..] {
                circular_set.insert(member);
            }
            hit = true;
        }
    }
    hit
}

fn classify_finalized_value(val: EvalValue) -> EvaluatedOutcome {
    match val {
        EvalValue::Omitted => EvaluatedOutcome::Scalar(EvalScalar::Number(0.0)),
        EvalValue::Scalar(s) => {
            if s.is_empty() {
                EvaluatedOutcome::Scalar(EvalScalar::Number(0.0))
            } else {
                EvaluatedOutcome::Scalar(s)
            }
        }
        EvalValue::Callable(_) => EvaluatedOutcome::Scalar(EvalScalar::Error(CellError::Calc)),
        EvalValue::Array(arr) => EvaluatedOutcome::DynamicArray(arr),
        EvalValue::Reference(_) => EvaluatedOutcome::Scalar(EvalScalar::Error(CellError::Value)),
    }
}

fn resolve_local_sheet_id(
    wb: &Workbook,
    owner_sheet: SheetId,
    sheet: &BoundSheet,
) -> Option<SheetId> {
    match sheet {
        BoundSheet::Current => Some(owner_sheet),
        BoundSheet::Local(sid) => wb.sheet(*sid).map(|_| *sid),
        BoundSheet::Named(name) => wb.sheet_id_by_name(name),
        BoundSheet::External(_) => None,
    }
}

#[inline]
fn coord_sort_key(wb: &Workbook, c: CellCoord) -> (u16, u32, u32, u64, u64) {
    let (vr, vc) = wb
        .sheet(c.sheet)
        .map(|s| {
            (
                s.rows.index_of(c.row).unwrap_or(u32::MAX),
                s.cols.index_of(c.col).unwrap_or(u32::MAX),
            )
        })
        .unwrap_or((u32::MAX, u32::MAX));
    (c.sheet.0, vr, vc, c.row.0, c.col.0)
}

#[inline]
fn sort_coords_deterministic(wb: &Workbook, coords: &mut [CellCoord]) {
    if coords.len() > 1 {
        coords.sort_by_cached_key(|&c| coord_sort_key(wb, c));
    }
}

struct StaticPrecedentsSplit {
    uncond_points_len: usize,
    uncond_ranges_len: usize,
    uncond_spills_len: usize,
    has_conditional_branch: bool,
}

impl StaticPrecedentsSplit {
    #[inline]
    fn uncond_points_u16(&self, total_points: usize) -> u16 {
        if self.uncond_points_len >= total_points {
            u16::MAX
        } else {
            u16::try_from(self.uncond_points_len).unwrap_or(u16::MAX)
        }
    }
}

/// Index of the first argument whose references are not read, or only read on some paths: the
/// branches of `IF` and the like, and a reference that is only looked at for its position or formula.
fn deferred_arg_start(func: &BuiltinOrLambda, args: &[ExprAst]) -> Option<usize> {
    let arity = args.len();
    let BuiltinOrLambda::Named(name) = func else {
        return None;
    };
    let (clean, _) = crate::xlfn::strip_openxml_prefix(name);
    if clean.eq_ignore_ascii_case("IF")
        || clean.eq_ignore_ascii_case("IFERROR")
        || clean.eq_ignore_ascii_case("IFNA")
        || clean.eq_ignore_ascii_case("IFS")
        || clean.eq_ignore_ascii_case("CHOOSE")
    {
        Some(1usize)
    } else if clean.eq_ignore_ascii_case("SWITCH") {
        Some(if arity >= 3 { 2usize } else { 1usize })
    } else if clean.eq_ignore_ascii_case("LAMBDA") && arity > 0 {
        Some(arity - 1)
    } else if matches!(
        args,
        [ExprAst::CellRef(_) | ExprAst::RangeRef(_) | ExprAst::StructuredRef(_)]
    ) && [
        "ROW", "COLUMN", "ROWS", "COLUMNS", "AREAS", "ISREF", "ISFORMULA", "FORMULATEXT",
    ]
    .iter()
    .any(|name| clean.eq_ignore_ascii_case(name))
    {
        // `ROWS(A$1:A5)` is not circular when `A5` refers back to it.
        Some(0)
    } else {
        None
    }
}

#[allow(clippy::too_many_arguments)]
fn visit_static_precedent_subtree(
    wb: &Workbook,
    root_owner: CellCoord,
    owner_sheet: SheetId,
    tree: &ExprAst,
    in_cond_pass: bool,
    has_cond: &mut bool,
    visited_uncond_names: &mut HashSet<(SheetId, String)>,
    visited_all_names: &mut HashSet<(SheetId, String)>,
    uncond_defs: &mut VecDeque<(SheetId, ExprAst)>,
    cond_defs: &mut VecDeque<(SheetId, ExprAst)>,
    points: &mut Vec<CellCoord>,
    ranges: &mut Vec<(SheetId, WatchedBoundRange)>,
    spills: &mut Vec<CellCoord>,
) {
    let mut nodes: Vec<(&ExprAst, bool)> = walk_from((tree, in_cond_pass));
    while let Some((ast, is_cond)) = nodes.pop() {
        if !in_cond_pass && is_cond {
            *has_cond = true;
            continue;
        }
        match ast {
            ExprAst::Literal(_)
            | ExprAst::TextLiteral(_)
            | ExprAst::OmittedArg
            | ExprAst::ArrayLiteral(_)
            | ExprAst::ExternalName { .. } => {}
            ExprAst::NameRef(name) => {
                if let Some(def) = wb.defined_name(name, Some(owner_sheet)) {
                    let scope_sheet = def.scope.unwrap_or(owner_sheet);
                    let key = (scope_sheet, name.to_lowercase());
                    if !is_cond {
                        if visited_uncond_names.insert(key.clone()) {
                            visited_all_names.insert(key);
                            if let Ok(parsed) = parse_formula(wb, scope_sheet, &def.formula) {
                                uncond_defs.push_back((scope_sheet, parsed));
                            }
                        }
                    } else if visited_all_names.insert(key) {
                        if let Ok(parsed) = parse_formula(wb, scope_sheet, &def.formula) {
                            cond_defs.push_back((scope_sheet, parsed));
                        }
                    }
                }
            }
            ExprAst::CellRef(cr) => {
                if !in_cond_pass || is_cond {
                    let Some(sid) = resolve_local_sheet_id(wb, owner_sheet, &cr.sheet) else {
                        continue;
                    };
                    if let (
                        &BoundAxis::Live { id: rid, .. },
                        &BoundAxis::Live { id: cid, .. },
                    ) = (&cr.row, &cr.col)
                    {
                        let coord = CellCoord::new(sid, rid, cid);
                        if cr.spill_range && !spills.contains(&coord) {
                            spills.push(coord);
                        }
                        if !points.contains(&coord) {
                            points.push(coord);
                        }
                    } else if !cr.row.is_deleted() && !cr.col.is_deleted() {
                        ranges.push((
                            sid,
                            WatchedBoundRange {
                                r1: cr.row.clone(),
                                c1: cr.col.clone(),
                                r2: cr.row.clone(),
                                c2: cr.col.clone(),
                                row_witness: AxisSpanWitness::default(),
                                col_witness: AxisSpanWitness::default(),
                            },
                        ));
                    }
                }
            }
            ExprAst::RangeRef(rr) => {
                if !in_cond_pass || is_cond {
                    if let Some(sid) = resolve_local_sheet_id(wb, owner_sheet, &rr.sheet) {
                        ranges.push((
                            sid,
                            WatchedBoundRange {
                                r1: rr.r1.clone(),
                                c1: rr.c1.clone(),
                                r2: rr.r2.clone(),
                                c2: rr.c2.clone(),
                                row_witness: rr.row_witness.clone(),
                                col_witness: rr.col_witness.clone(),
                            },
                        ));
                    }
                }
            }
            ExprAst::StructuredRef(sr) => {
                if !in_cond_pass || is_cond {
                    let eff_owner = if owner_sheet == root_owner.sheet {
                        root_owner
                    } else {
                        CellCoord::new(owner_sheet, root_owner.row, root_owner.col)
                    };
                    if let Ok((sid, rect)) = resolve_structured_ref_rect(
                        wb,
                        eff_owner,
                        &sr.table_name,
                        sr.table_sheet,
                        sr.table_id,
                        sr.item_spec,
                        sr.col_start_name.as_deref(),
                        sr.col_start_id,
                        sr.col_end_name.as_deref(),
                        sr.col_end_id,
                    ) {
                        if let Some(st) = wb.sheet(sid) {
                            if rect.is_single_cell() {
                                if let Some((rid, cid)) = st.cell_ids_at(rect.top_row, rect.left_col)
                                {
                                    let c = CellCoord::new(sid, rid, cid);
                                    if !points.contains(&c) {
                                        points.push(c);
                                    }
                                }
                            } else {
                                ranges.push((
                                    sid,
                                    WatchedBoundRange {
                                        r1: BoundAxis::bind_on_axis(
                                            Some(&st.rows),
                                            rect.top_row,
                                            false,
                                            EXCEL_MAX_ROWS,
                                        ),
                                        c1: BoundAxis::bind_on_axis(
                                            Some(&st.cols),
                                            rect.left_col,
                                            false,
                                            EXCEL_MAX_COLS,
                                        ),
                                        r2: BoundAxis::bind_on_axis(
                                            Some(&st.rows),
                                            rect.bottom_row,
                                            false,
                                            EXCEL_MAX_ROWS,
                                        ),
                                        c2: BoundAxis::bind_on_axis(
                                            Some(&st.cols),
                                            rect.right_col,
                                            false,
                                            EXCEL_MAX_COLS,
                                        ),
                                        row_witness: AxisSpanWitness::capture(
                                            Some(&st.rows),
                                            rect.top_row,
                                            rect.bottom_row,
                                        ),
                                        col_witness: AxisSpanWitness::capture(
                                            Some(&st.cols),
                                            rect.left_col,
                                            rect.right_col,
                                        ),
                                    },
                                ));
                            }
                        }
                    }
                }
            }
            ExprAst::UnaryOp { expr, .. } => nodes.push((expr, is_cond)),
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                nodes.push((rhs, is_cond));
                nodes.push((lhs, is_cond));
            }
            ExprAst::FuncCall { func, args } => {
                if let BuiltinOrLambda::Callee(c) = func {
                    nodes.push((c, is_cond));
                }
                let lazy_kind = deferred_arg_start(func, args);
                for (idx, arg) in args.iter().enumerate().rev() {
                    let child_cond = is_cond || lazy_kind.is_some_and(|cut| idx >= cut);
                    nodes.push((arg, child_cond));
                }
            }
        }
    }
}

/// Iteratively collects static cell/range/spill precedents from `root_ast` (0 call-stack recursion),
/// placing unconditionally-evaluated precedents in the prefix `[0..uncond_*_len]` and lazy
/// conditional-branch precedents (`IF`, `IFS`, `SWITCH`, `CHOOSE`, `IFERROR`, `IFNA`, `LAMBDA` body)
/// after them so `ForcePrecs` never pushes untaken branch references onto `active_stack`.
fn collect_static_precedents(
    wb: &Workbook,
    root_owner: CellCoord,
    root_ast: &ExprAst,
    points: &mut Vec<CellCoord>,
    ranges: &mut Vec<(SheetId, WatchedBoundRange)>,
    spills: &mut Vec<CellCoord>,
) -> StaticPrecedentsSplit {
    let root_owner_sheet = root_owner.sheet;
    let mut visited_uncond_names: HashSet<(SheetId, String)> = HashSet::new();
    let mut visited_all_names: HashSet<(SheetId, String)> = HashSet::new();
    let mut uncond_def_q: VecDeque<(SheetId, ExprAst)> = VecDeque::new();
    let mut cond_def_q: VecDeque<(SheetId, ExprAst)> = VecDeque::new();
    let mut has_conditional_branch = false;

    // Pass 1: Collect strictly unconditional precedents into prefix `[0..uncond_*_len]`.
    visit_static_precedent_subtree(
        wb,
        root_owner,
        root_owner_sheet,
        root_ast,
        false,
        &mut has_conditional_branch,
        &mut visited_uncond_names,
        &mut visited_all_names,
        &mut uncond_def_q,
        &mut cond_def_q,
        points,
        ranges,
        spills,
    );
    while let Some((scope_sheet, def_ast)) = uncond_def_q.pop_front() {
        visit_static_precedent_subtree(
            wb,
            root_owner,
            scope_sheet,
            &def_ast,
            false,
            &mut has_conditional_branch,
            &mut visited_uncond_names,
            &mut visited_all_names,
            &mut uncond_def_q,
            &mut cond_def_q,
            points,
            ranges,
            spills,
        );
    }

    let uncond_points_len = points.len();
    let uncond_ranges_len = ranges.len();
    let uncond_spills_len = spills.len();

    // Pass 2: If any lazy conditional branches were encountered, append their precedents after the prefix.
    if has_conditional_branch {
        let mut dummy_cond = true;
        let mut seen_cond_walk_names: HashSet<(SheetId, String)> = HashSet::new();
        let mut uncond_def_walk_q: VecDeque<(SheetId, ExprAst)> =
            VecDeque::from([(root_owner_sheet, root_ast.clone())]);
        while let Some((owner_sheet, tree)) = uncond_def_walk_q.pop_front() {
            let mut nodes: Vec<(&ExprAst, bool)> = vec![(&tree, false)];
            while let Some((ast, is_cond)) = nodes.pop() {
                if is_cond {
                    let mut ignore_uncond = VecDeque::new();
                    visit_static_precedent_subtree(
                        wb,
                        root_owner,
                        owner_sheet,
                        ast,
                        true,
                        &mut dummy_cond,
                        &mut visited_uncond_names,
                        &mut visited_all_names,
                        &mut ignore_uncond,
                        &mut cond_def_q,
                        points,
                        ranges,
                        spills,
                    );
                    continue;
                }
                match ast {
                    ExprAst::NameRef(name) => {
                        if let Some(def) = wb.defined_name(name, Some(owner_sheet)) {
                            let scope_sheet = def.scope.unwrap_or(owner_sheet);
                            let key = (scope_sheet, name.to_lowercase());
                            if seen_cond_walk_names.insert(key) {
                                if let Ok(parsed) = parse_formula(wb, scope_sheet, &def.formula) {
                                    uncond_def_walk_q.push_back((scope_sheet, parsed));
                                }
                            }
                        }
                    }
                    ExprAst::UnaryOp { expr, .. } => nodes.push((expr, false)),
                    ExprAst::BinaryOp { lhs, rhs, .. } => {
                        nodes.push((rhs, false));
                        nodes.push((lhs, false));
                    }
                    ExprAst::FuncCall { func, args } => {
                        if let BuiltinOrLambda::Callee(c) = func {
                            nodes.push((c, false));
                        }
                        let lazy_kind = deferred_arg_start(func, args);
                        for (idx, arg) in args.iter().enumerate().rev() {
                            let child_cond = lazy_kind.is_some_and(|cut| idx >= cut);
                            nodes.push((arg, child_cond));
                        }
                    }
                    _ => {}
                }
            }
        }
        while let Some((scope_sheet, def_ast)) = cond_def_q.pop_front() {
            let mut ignore_uncond = VecDeque::new();
            visit_static_precedent_subtree(
                wb,
                root_owner,
                scope_sheet,
                &def_ast,
                true,
                &mut dummy_cond,
                &mut visited_uncond_names,
                &mut visited_all_names,
                &mut ignore_uncond,
                &mut cond_def_q,
                points,
                ranges,
                spills,
            );
        }
    }

    StaticPrecedentsSplit {
        uncond_points_len,
        uncond_ranges_len,
        uncond_spills_len,
        has_conditional_branch,
    }
}

/// Iteratively collects `PendingTail` grid expansion bounds (0 call-stack recursion).
fn collect_pending_tail_bounds(
    wb: &Workbook,
    owner_sheet: SheetId,
    root_ast: &ExprAst,
    req: &mut CoordHashMap<SheetId, (u32, u32)>,
) {
    let mut stack = walk_from(root_ast);
    while let Some(ast) = stack.pop() {
        match ast {
            ExprAst::CellRef(cr) => {
                let Some(sid) = resolve_local_sheet_id(wb, owner_sheet, &cr.sheet) else {
                    continue;
                };
                let st = wb.sheet(sid);
                let mut need_r = 0u32;
                let mut need_c = 0u32;
                if matches!(cr.row, BoundAxis::PendingTail(_)) {
                    if let Some((vr, _)) = cr.row.resolve_index(st.map(|s| &s.rows), EXCEL_MAX_ROWS)
                    {
                        need_r = vr + 1;
                    }
                }
                if matches!(cr.col, BoundAxis::PendingTail(_)) {
                    if let Some((vc, _)) = cr.col.resolve_index(st.map(|s| &s.cols), EXCEL_MAX_COLS)
                    {
                        need_c = vc + 1;
                    }
                }
                if need_r > 0 || need_c > 0 {
                    let entry = req.entry(sid).or_insert((0, 0));
                    entry.0 = entry.0.max(need_r);
                    entry.1 = entry.1.max(need_c);
                }
            }
            ExprAst::RangeRef(rr) => {
                let Some(sid) = resolve_local_sheet_id(wb, owner_sheet, &rr.sheet) else {
                    continue;
                };
                let st = wb.sheet(sid);
                let mut need_r = 0u32;
                let mut need_c = 0u32;
                for r in [&rr.r1, &rr.r2] {
                    if matches!(r, BoundAxis::PendingTail(_)) {
                        if let Some((vr, _)) = r.resolve_index(st.map(|s| &s.rows), EXCEL_MAX_ROWS)
                        {
                            need_r = need_r.max(vr + 1);
                        }
                    }
                }
                for c in [&rr.c1, &rr.c2] {
                    if matches!(c, BoundAxis::PendingTail(_)) {
                        if let Some((vc, _)) = c.resolve_index(st.map(|s| &s.cols), EXCEL_MAX_COLS)
                        {
                            need_c = need_c.max(vc + 1);
                        }
                    }
                }
                if (need_r > 0 && need_r <= 65_536) || (need_c > 0 && need_c <= EXCEL_MAX_COLS) {
                    let entry = req.entry(sid).or_insert((0, 0));
                    if need_r <= 65_536 {
                        entry.0 = entry.0.max(need_r);
                    }
                    entry.1 = entry.1.max(need_c);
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
                for arg in args {
                    stack.push(arg);
                }
            }
            _ => {}
        }
    }
}

/// Iteratively upgrades `PendingTail` coordinates AND re-anchors any shrunk `RangeRef` boundary
/// endpoints to their surviving `StableId`s on `wb` (0 call-stack recursion).
fn upgrade_ast_axes(
    wb: &Workbook,
    owner_sheet: SheetId,
    root_ast: &mut ExprAst,
    changed: &mut bool,
) {
    let mut stack = walk_from(root_ast);
    while let Some(ast) = stack.pop() {
        match ast {
            ExprAst::CellRef(cr) => {
                if let BoundSheet::Named(ref name) = cr.sheet {
                    if let Some(sid) = wb.sheet_id_by_name(name) {
                        cr.sheet = BoundSheet::Local(sid);
                        *changed = true;
                    }
                }
                if let Some(sid) = resolve_local_sheet_id(wb, owner_sheet, &cr.sheet) {
                    if let Some(st) = wb.sheet(sid) {
                        let prev_r = cr.row.clone();
                        let prev_c = cr.col.clone();
                        cr.row.try_upgrade_in_place(&st.rows, EXCEL_MAX_ROWS);
                        cr.col.try_upgrade_in_place(&st.cols, EXCEL_MAX_COLS);
                        if cr.row != prev_r || cr.col != prev_c {
                            *changed = true;
                        }
                    }
                }
            }
            ExprAst::RangeRef(rr) => {
                if let BoundSheet::Named(ref name) = rr.sheet {
                    if let Some(sid) = wb.sheet_id_by_name(name) {
                        rr.sheet = BoundSheet::Local(sid);
                        *changed = true;
                    }
                }
                if let Some(sid) = resolve_local_sheet_id(wb, owner_sheet, &rr.sheet) {
                    if let Some(st) = wb.sheet(sid) {
                        let before = (rr.r1.clone(), rr.c1.clone(), rr.r2.clone(), rr.c2.clone());
                        let mut witness_changed = false;

                        // Row axis: first shrink dead boundary endpoints via `row_witness` if needed, then upgrade PendingTail!
                        if !rr.r1.is_whole_axis()
                            && !rr.r2.is_whole_axis()
                            && !rr.r1.is_deleted()
                            && !rr.r2.is_deleted()
                        {
                            let r1_dead =
                                rr.r1.resolve_index(Some(&st.rows), EXCEL_MAX_ROWS).is_none();
                            let r2_dead =
                                rr.r2.resolve_index(Some(&st.rows), EXCEL_MAX_ROWS).is_none();
                            if r1_dead || r2_dead {
                                if let Some(((vr1, abs1), (vr2, abs2))) = resolve_range_axis_pair(
                                    &rr.r1,
                                    &rr.r2,
                                    &rr.row_witness,
                                    Some(&st.rows),
                                    EXCEL_MAX_ROWS,
                                ) {
                                    rr.r1 = BoundAxis::bind_on_axis(
                                        Some(&st.rows),
                                        vr1,
                                        abs1,
                                        EXCEL_MAX_ROWS,
                                    );
                                    rr.r2 = BoundAxis::bind_on_axis(
                                        Some(&st.rows),
                                        vr2,
                                        abs2,
                                        EXCEL_MAX_ROWS,
                                    );
                                    rr.row_witness =
                                        AxisSpanWitness::capture(Some(&st.rows), vr1, vr2);
                                } else {
                                    rr.r1 = BoundAxis::Deleted;
                                    rr.r2 = BoundAxis::Deleted;
                                    rr.row_witness = AxisSpanWitness::default();
                                }
                                witness_changed = true;
                            } else {
                                let prev_r_pair = (rr.r1.clone(), rr.r2.clone());
                                rr.r1.try_upgrade_in_place(&st.rows, EXCEL_MAX_ROWS);
                                rr.r2.try_upgrade_in_place(&st.rows, EXCEL_MAX_ROWS);
                                if let (Some((vr1, _)), Some((vr2, _))) = (
                                    rr.r1.resolve_index(Some(&st.rows), EXCEL_MAX_ROWS),
                                    rr.r2.resolve_index(Some(&st.rows), EXCEL_MAX_ROWS),
                                ) {
                                    if (rr.r1 != prev_r_pair.0 || rr.r2 != prev_r_pair.1)
                                        || !rr.row_witness.is_up_to_date(&st.rows, vr1, vr2)
                                    {
                                        rr.row_witness =
                                            AxisSpanWitness::capture(Some(&st.rows), vr1, vr2);
                                        witness_changed = true;
                                    }
                                }
                            }
                        }

                        // Col axis: shrink dead boundary endpoints via `col_witness` if needed, then upgrade PendingTail!
                        if !rr.c1.is_whole_axis()
                            && !rr.c2.is_whole_axis()
                            && !rr.c1.is_deleted()
                            && !rr.c2.is_deleted()
                        {
                            let c1_dead =
                                rr.c1.resolve_index(Some(&st.cols), EXCEL_MAX_COLS).is_none();
                            let c2_dead =
                                rr.c2.resolve_index(Some(&st.cols), EXCEL_MAX_COLS).is_none();
                            if c1_dead || c2_dead {
                                if let Some(((vc1, abs1), (vc2, abs2))) = resolve_range_axis_pair(
                                    &rr.c1,
                                    &rr.c2,
                                    &rr.col_witness,
                                    Some(&st.cols),
                                    EXCEL_MAX_COLS,
                                ) {
                                    rr.c1 = BoundAxis::bind_on_axis(
                                        Some(&st.cols),
                                        vc1,
                                        abs1,
                                        EXCEL_MAX_COLS,
                                    );
                                    rr.c2 = BoundAxis::bind_on_axis(
                                        Some(&st.cols),
                                        vc2,
                                        abs2,
                                        EXCEL_MAX_COLS,
                                    );
                                    rr.col_witness =
                                        AxisSpanWitness::capture(Some(&st.cols), vc1, vc2);
                                } else {
                                    rr.c1 = BoundAxis::Deleted;
                                    rr.c2 = BoundAxis::Deleted;
                                    rr.col_witness = AxisSpanWitness::default();
                                }
                                witness_changed = true;
                            } else {
                                let prev_c_pair = (rr.c1.clone(), rr.c2.clone());
                                rr.c1.try_upgrade_in_place(&st.cols, EXCEL_MAX_COLS);
                                rr.c2.try_upgrade_in_place(&st.cols, EXCEL_MAX_COLS);
                                if let (Some((vc1, _)), Some((vc2, _))) = (
                                    rr.c1.resolve_index(Some(&st.cols), EXCEL_MAX_COLS),
                                    rr.c2.resolve_index(Some(&st.cols), EXCEL_MAX_COLS),
                                ) {
                                    if (rr.c1 != prev_c_pair.0 || rr.c2 != prev_c_pair.1)
                                        || !rr.col_witness.is_up_to_date(&st.cols, vc1, vc2)
                                    {
                                        rr.col_witness =
                                            AxisSpanWitness::capture(Some(&st.cols), vc1, vc2);
                                        witness_changed = true;
                                    }
                                }
                            }
                        }

                        if rr.r1 != before.0
                            || rr.c1 != before.1
                            || rr.r2 != before.2
                            || rr.c2 != before.3
                            || witness_changed
                        {
                            *changed = true;
                        }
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
                for arg in args {
                    stack.push(arg);
                }
            }
            _ => {}
        }
    }
}

/// Whether removing `runs` from `target_sheet` can change this formula: it holds a range there, a
/// reference past the end of the grid, or one into the removed rows (`rows_axis`) or columns.
fn removal_may_change_ast(
    wb: &Workbook,
    owner_sheet: SheetId,
    target_sheet: SheetId,
    st: &rspreadsheet_model::SheetStore,
    rows_axis: bool,
    runs: &[IndexRun],
    root_ast: &ExprAst,
) -> bool {
    let removed = |at: Option<u32>| at.map_or(true, |at| surviving_span(runs, at, at).is_none());
    let mut stack = walk_from(root_ast);
    while let Some(ast) = stack.pop() {
        match ast {
            ExprAst::CellRef(cr) => {
                let removed = match (rows_axis, &cr.row, &cr.col) {
                    (true, BoundAxis::Live { id, .. }, _) => removed(st.rows.index_of(*id)),
                    (false, _, BoundAxis::Live { id, .. }) => removed(st.cols.index_of(*id)),
                    _ => true,
                };
                if removed && resolve_local_sheet_id(wb, owner_sheet, &cr.sheet) == Some(target_sheet)
                {
                    return true;
                }
            }
            ExprAst::RangeRef(rr) => {
                if resolve_local_sheet_id(wb, owner_sheet, &rr.sheet) == Some(target_sheet) {
                    return true;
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
                stack.extend(args);
            }
            _ => {}
        }
    }
    false
}

/// Checkpoints any `PendingTail` coordinates targeting `target_sheet` immediately BEFORE
/// `on_before_remove_rows` / `on_before_remove_cols` deletes entries on `st`.
fn upgrade_ast_pending_tails_on_sheet(
    wb: &Workbook,
    owner_sheet: SheetId,
    target_sheet: SheetId,
    st: &rspreadsheet_model::SheetStore,
    rows_axis: bool,
    root_ast: &mut ExprAst,
    changed: &mut bool,
) {
    let mut stack = walk_from(root_ast);
    while let Some(ast) = stack.pop() {
        match ast {
            ExprAst::CellRef(cr) => {
                if resolve_local_sheet_id(wb, owner_sheet, &cr.sheet) != Some(target_sheet) {
                    continue;
                }
                if rows_axis {
                    let prev = cr.row.clone();
                    cr.row.try_upgrade_in_place(&st.rows, EXCEL_MAX_ROWS);
                    if cr.row != prev {
                        *changed = true;
                    }
                } else {
                    let prev = cr.col.clone();
                    cr.col.try_upgrade_in_place(&st.cols, EXCEL_MAX_COLS);
                    if cr.col != prev {
                        *changed = true;
                    }
                }
            }
            ExprAst::RangeRef(rr) => {
                if resolve_local_sheet_id(wb, owner_sheet, &rr.sheet) != Some(target_sheet) {
                    continue;
                }
                if rows_axis {
                    if !rr.r1.is_whole_axis()
                        && !rr.r2.is_whole_axis()
                        && !rr.r1.is_deleted()
                        && !rr.r2.is_deleted()
                    {
                        let prev = (rr.r1.clone(), rr.r2.clone());
                        if matches!(rr.r1, BoundAxis::PendingTail(_))
                            || matches!(rr.r2, BoundAxis::PendingTail(_))
                        {
                            rr.r1.try_upgrade_in_place(&st.rows, EXCEL_MAX_ROWS);
                            rr.r2.try_upgrade_in_place(&st.rows, EXCEL_MAX_ROWS);
                        }
                        if let (Some((vr1, _)), Some((vr2, _))) = (
                            rr.r1.resolve_index(Some(&st.rows), EXCEL_MAX_ROWS),
                            rr.r2.resolve_index(Some(&st.rows), EXCEL_MAX_ROWS),
                        ) {
                            if (rr.r1 != prev.0 || rr.r2 != prev.1)
                                || !rr.row_witness.is_up_to_date(&st.rows, vr1, vr2)
                            {
                                rr.row_witness =
                                    AxisSpanWitness::capture(Some(&st.rows), vr1, vr2);
                                *changed = true;
                            }
                        } else if rr.r1 != prev.0 || rr.r2 != prev.1 {
                            *changed = true;
                        }
                    }
                } else if !rr.c1.is_whole_axis()
                    && !rr.c2.is_whole_axis()
                    && !rr.c1.is_deleted()
                    && !rr.c2.is_deleted()
                {
                    let prev = (rr.c1.clone(), rr.c2.clone());
                    if matches!(rr.c1, BoundAxis::PendingTail(_))
                        || matches!(rr.c2, BoundAxis::PendingTail(_))
                    {
                        rr.c1.try_upgrade_in_place(&st.cols, EXCEL_MAX_COLS);
                        rr.c2.try_upgrade_in_place(&st.cols, EXCEL_MAX_COLS);
                    }
                    if let (Some((vc1, _)), Some((vc2, _))) = (
                        rr.c1.resolve_index(Some(&st.cols), EXCEL_MAX_COLS),
                        rr.c2.resolve_index(Some(&st.cols), EXCEL_MAX_COLS),
                    ) {
                        if (rr.c1 != prev.0 || rr.c2 != prev.1)
                            || !rr.col_witness.is_up_to_date(&st.cols, vc1, vc2)
                        {
                            rr.col_witness = AxisSpanWitness::capture(Some(&st.cols), vc1, vc2);
                            *changed = true;
                        }
                    } else if rr.c1 != prev.0 || rr.c2 != prev.1 {
                        *changed = true;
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
                for arg in args {
                    stack.push(arg);
                }
            }
            _ => {}
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn shrink_ast_ranges_before_row_removal(
    wb: &Workbook,
    owner_sheet: SheetId,
    target_sheet: SheetId,
    st: &rspreadsheet_model::SheetStore,
    runs: &[IndexRun],
    root_ast: &mut ExprAst,
    changed: &mut bool,
) {
    let mut stack = walk_from(root_ast);
    while let Some(ast) = stack.pop() {
        match ast {
            // The reference itself shows `#REF!` once its row is gone. Marking it changed has it captured
            // for Undo: until then, other edits may write that `#REF!` into the formula.
            ExprAst::CellRef(cr) => {
                if resolve_local_sheet_id(wb, owner_sheet, &cr.sheet) == Some(target_sheet)
                    && cr
                        .row
                        .resolve_index(Some(&st.rows), EXCEL_MAX_ROWS)
                        .is_some_and(|(at, _)| surviving_span(runs, at, at).is_none())
                {
                    *changed = true;
                }
            }
            ExprAst::RangeRef(rr) => {
                if resolve_local_sheet_id(wb, owner_sheet, &rr.sheet) != Some(target_sheet) {
                    continue;
                }
                if rr.r1.is_whole_axis()
                    || rr.r2.is_whole_axis()
                    || rr.r1.is_deleted()
                    || rr.r2.is_deleted()
                {
                    continue;
                }
                let Some(((vr1, abs1), (vr2, abs2))) = resolve_range_axis_pair(
                    &rr.r1,
                    &rr.r2,
                    &rr.row_witness,
                    Some(&st.rows),
                    EXCEL_MAX_ROWS,
                ) else {
                    continue;
                };
                let ((top_r, top_abs), (bot_r, bot_abs)) = if vr1 <= vr2 {
                    ((vr1, abs1), (vr2, abs2))
                } else {
                    ((vr2, abs2), (vr1, abs1))
                };
                match surviving_span(runs, top_r, bot_r) {
                    Some(left) if left == (top_r, bot_r) => continue,
                    Some((first, last)) => {
                        rr.r1 =
                            BoundAxis::bind_on_axis(Some(&st.rows), first, top_abs, EXCEL_MAX_ROWS);
                        rr.r2 =
                            BoundAxis::bind_on_axis(Some(&st.rows), last, bot_abs, EXCEL_MAX_ROWS);
                        rr.row_witness = AxisSpanWitness::capture(Some(&st.rows), first, last);
                    }
                    None => {
                        rr.r1 = BoundAxis::Deleted;
                        rr.r2 = BoundAxis::Deleted;
                        rr.row_witness = AxisSpanWitness::default();
                    }
                }
                *changed = true;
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
                for arg in args {
                    stack.push(arg);
                }
            }
            _ => {}
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn shrink_ast_ranges_before_col_removal(
    wb: &Workbook,
    owner_sheet: SheetId,
    target_sheet: SheetId,
    st: &rspreadsheet_model::SheetStore,
    runs: &[IndexRun],
    root_ast: &mut ExprAst,
    changed: &mut bool,
) {
    let mut stack = walk_from(root_ast);
    while let Some(ast) = stack.pop() {
        match ast {
            // The reference itself shows `#REF!` once its col is gone. Marking it changed has it captured
            // for Undo: until then, other edits may write that `#REF!` into the formula.
            ExprAst::CellRef(cr) => {
                if resolve_local_sheet_id(wb, owner_sheet, &cr.sheet) == Some(target_sheet)
                    && cr
                        .col
                        .resolve_index(Some(&st.cols), EXCEL_MAX_COLS)
                        .is_some_and(|(at, _)| surviving_span(runs, at, at).is_none())
                {
                    *changed = true;
                }
            }
            ExprAst::RangeRef(rr) => {
                if resolve_local_sheet_id(wb, owner_sheet, &rr.sheet) != Some(target_sheet) {
                    continue;
                }
                if rr.c1.is_whole_axis()
                    || rr.c2.is_whole_axis()
                    || rr.c1.is_deleted()
                    || rr.c2.is_deleted()
                {
                    continue;
                }
                let Some(((vc1, abs1), (vc2, abs2))) = resolve_range_axis_pair(
                    &rr.c1,
                    &rr.c2,
                    &rr.col_witness,
                    Some(&st.cols),
                    EXCEL_MAX_COLS,
                ) else {
                    continue;
                };
                let ((left_c, left_abs), (right_c, right_abs)) = if vc1 <= vc2 {
                    ((vc1, abs1), (vc2, abs2))
                } else {
                    ((vc2, abs2), (vc1, abs1))
                };
                match surviving_span(runs, left_c, right_c) {
                    Some(left) if left == (left_c, right_c) => continue,
                    Some((first, last)) => {
                        rr.c1 = BoundAxis::bind_on_axis(
                            Some(&st.cols),
                            first,
                            left_abs,
                            EXCEL_MAX_COLS,
                        );
                        rr.c2 = BoundAxis::bind_on_axis(
                            Some(&st.cols),
                            last,
                            right_abs,
                            EXCEL_MAX_COLS,
                        );
                        rr.col_witness = AxisSpanWitness::capture(Some(&st.cols), first, last);
                    }
                    None => {
                        rr.c1 = BoundAxis::Deleted;
                        rr.c2 = BoundAxis::Deleted;
                        rr.col_witness = AxisSpanWitness::default();
                    }
                }
                *changed = true;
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
                for arg in args {
                    stack.push(arg);
                }
            }
            _ => {}
        }
    }
}

/// Iteratively checks whether any cell or range reference in `root_ast` is broken (`#REF!`) (0 call-stack recursion).
fn ast_has_broken_ref(wb: &Workbook, owner: CellCoord, root_ast: &ExprAst) -> bool {
    let owner_sheet = owner.sheet;
    let mut stack = walk_from(root_ast);
    while let Some(ast) = stack.pop() {
        match ast {
            ExprAst::CellRef(cr) => {
                if matches!(cr.sheet, BoundSheet::External(_)) {
                    if cr.row.is_deleted() || cr.col.is_deleted() {
                        return true;
                    }
                    continue;
                }
                let Some(sid) = resolve_local_sheet_id(wb, owner_sheet, &cr.sheet) else {
                    return true;
                };
                let Some(st) = wb.sheet(sid) else {
                    return true;
                };
                if cr.row.resolve_index(Some(&st.rows), EXCEL_MAX_ROWS).is_none()
                    || cr.col.resolve_index(Some(&st.cols), EXCEL_MAX_COLS).is_none()
                {
                    return true;
                }
            }
            ExprAst::RangeRef(rr) => {
                if matches!(rr.sheet, BoundSheet::External(_)) {
                    if rr.r1.is_deleted()
                        || rr.c1.is_deleted()
                        || rr.r2.is_deleted()
                        || rr.c2.is_deleted()
                    {
                        return true;
                    }
                    continue;
                }
                let Some(sid) = resolve_local_sheet_id(wb, owner_sheet, &rr.sheet) else {
                    return true;
                };
                let Some(st) = wb.sheet(sid) else {
                    return true;
                };
                if (WatchedBoundRange {
                    r1: rr.r1.clone(),
                    c1: rr.c1.clone(),
                    r2: rr.r2.clone(),
                    c2: rr.c2.clone(),
                    row_witness: rr.row_witness.clone(),
                    col_witness: rr.col_witness.clone(),
                })
                .resolve(st)
                .is_none()
                {
                    return true;
                }
            }
            ExprAst::StructuredRef(sr) => {
                if matches!(
                    resolve_structured_ref_rect(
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
                    ),
                    Err(CellError::Ref)
                ) {
                    return true;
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
                for arg in args {
                    stack.push(arg);
                }
            }
            _ => {}
        }
    }
    false
}

#[cfg(test)]
mod dep_set_and_cache_tests {
    use super::*;
    use rspreadsheet_model::SheetStore;

    #[test]
    fn small_dep_set_is_compact_and_handles_one_small_large_transitions() {
        assert!(
            std::mem::size_of::<SmallDepSet>() <= 32,
            "SmallDepSet grew to {} B",
            std::mem::size_of::<SmallDepSet>()
        );
        let mut set = SmallDepSet::default();
        assert!(set.is_empty());
        let coords: Vec<CellCoord> = (1..=24u64)
            .map(|i| CellCoord::new(SheetId(0), RowId(i), ColId(1)))
            .collect();
        set.insert(coords[0]);
        assert!(matches!(set, SmallDepSet::One(_)));
        set.insert(coords[0]);
        assert!(matches!(set, SmallDepSet::One(_)));
        for &c in &coords[1..10] {
            set.insert(c);
        }
        assert!(matches!(set, SmallDepSet::Small(_)));
        for &c in &coords[10..] {
            set.insert(c);
        }
        assert!(matches!(set, SmallDepSet::Large(_)));
        let collected = set.to_vec();
        assert_eq!(collected.len(), 24);
        for &c in &coords {
            set.remove(&c);
        }
        assert!(set.is_empty());
    }

    #[test]
    fn mark_all_loaded_formulas_cached_avoids_recalculating_unrelated_formulas_on_first_edit() {
        let mut wb = Workbook::empty();
        let mut sh = SheetStore::with_dimensions(SheetId(0), "S1", 200, 4);
        for r in 0..200u32 {
            let rid = sh.rows.id_at(r).unwrap();
            let c0 = sh.cols.id_at(0).unwrap();
            let c1 = sh.cols.id_at(1).unwrap();
            sh.set_value(rid, c0, CellValue::Number(f64::from(r + 1)));
            sh.set_value(rid, c1, CellValue::Number(f64::from((r + 1) * 2)));
        }
        wb.push_sheet(sh).unwrap();

        let mut calc = CalcGraph::new();
        for r in 0..200u32 {
            let rid = wb.sheets[0].rows.id_at(r).unwrap();
            let c1 = wb.sheets[0].cols.id_at(1).unwrap();
            let row1 = r + 1;
            let fid = calc
                .parse_and_bind(&wb, (SheetId(0), rid, c1), &format!("=A{row1}*2"))
                .unwrap();
            wb.sheets[0].set_formula(rid, c1, Some(fid));
        }
        calc.mark_all_loaded_formulas_cached(&wb);

        // Editing an unrelated cell C1 must evaluate 0 formulas!
        let r0 = wb.sheets[0].rows.id_at(0).unwrap();
        let c2 = wb.sheets[0].cols.id_at(2).unwrap();
        wb.sheets[0].set_value(r0, c2, CellValue::Number(999.0));
        let rep0 = calc.recalculate_dirty(&mut wb, &[(SheetId(0), r0, c2)]);
        assert_eq!(rep0.evaluated_count, 0);

        // Editing A5 must evaluate ONLY B5 (1 formula, not all 200)!
        let r4 = wb.sheets[0].rows.id_at(4).unwrap();
        let c0 = wb.sheets[0].cols.id_at(0).unwrap();
        wb.sheets[0].set_value(r4, c0, CellValue::Number(50.0));
        let rep1 = calc.recalculate_dirty(&mut wb, &[(SheetId(0), r4, c0)]);
        assert_eq!(rep1.evaluated_count, 1);
        assert_eq!(wb.sheets[0].get_value_at(4, 1), CellValue::Number(100.0));
    }
}
