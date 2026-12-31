//! Lightweight delta-based Undo/Redo stack (`~64–128 B/cell`) for single-user / unbootstrapped mode.
//!
//! Avoids both `O(cells)` CRDT `CollabReplica::bootstrap_from_workbook` and full `Workbook::clone()`
//! snapshots when editing loaded workbooks offline. Each transaction records only the pre-mutation
//! state of touched cells, styles, comments, hyperlinks, axis metrics, compact row-visibility bitsets,
//! merges, auto-filters, conditional formatting / data validation rules, defined names, page setup,
//! and lightweight structural/sheet deltas.

use std::collections::HashMap;
use std::sync::Arc;

use rspreadsheet_calc::ExprAst;
use rspreadsheet_model::{
    AutoFilterState, AxisMetric, CellComment, CellCoord, CellExtra, CellValue, ColId,
    ConditionalFormatRule, CoordHashMap, CoordHashSet, DataValidationRule, DefinedName, Hyperlink, IndexRun,
    MergedRegion, PageSetup, RowId, RuleId, SheetDrawing, SheetId, SheetStore, SheetVisibility, StyleId,
    TableDef, VisualRect, Workbook,
};

/// Saved pre-mutation content (value or live/verbatim formula) of a single cell.
#[derive(Clone, PartialEq, Debug)]
pub(crate) enum SavedCellContent {
    Plain(CellValue),
    BoundFormula {
        formula_a1: String,
        cached_value: CellValue,
        is_cse_array: bool,
        is_legacy_implicit: bool,
        loaded_is_dynamic_array: bool,
        loaded_array_ref: Option<VisualRect>,
    },
    VerbatimFormula {
        display_formula: String,
        cached_value: CellValue,
        is_dynamic_array: bool,
        is_cse_array: bool,
        array_ref: Option<VisualRect>,
        unshifted: bool,
    },
}

#[derive(Clone, PartialEq, Debug)]
pub(crate) struct DeletedCellSnapshot {
    pub row: RowId,
    pub col: ColId,
    pub content: SavedCellContent,
    pub style: StyleId,
    pub extra: Option<CellExtra>,
}

/// Parts of a sheet that refer to its rows and columns and change when some of them are deleted.
#[derive(Clone, PartialEq, Debug)]
pub(crate) struct SheetFeatures {
    page_setup: PageSetup,
    merges: Vec<MergedRegion>,
    auto_filter: Option<AutoFilterState>,
    conditional_formats: Vec<ConditionalFormatRule>,
    data_validations: Vec<DataValidationRule>,
    tables: Vec<TableDef>,
    drawings: Vec<SheetDrawing>,
}

impl SheetFeatures {
    pub(crate) fn of(store: &SheetStore) -> Self {
        Self {
            page_setup: store.page_setup.clone(),
            merges: store.merges.clone(),
            auto_filter: store.auto_filter.clone(),
            conditional_formats: store.conditional_formats.clone(),
            data_validations: store.data_validations.clone(),
            tables: store.tables.clone(),
            drawings: store.drawings.clone(),
        }
    }

    pub(crate) fn restore(self, store: &mut SheetStore) {
        store.page_setup = self.page_setup;
        store.merges.clear();
        for merge in self.merges {
            let _ = store.add_merge(merge);
        }
        store.auto_filter = self.auto_filter;
        store.conditional_formats = self.conditional_formats;
        store.data_validations = self.data_validations;
        store.tables = self.tables;
        store.drawings = self.drawings;
    }
}

#[derive(Clone, PartialEq, Debug)]
pub(crate) struct DeletedRowsSnapshot {
    pub sheet: SheetId,
    /// Where the deleted rows were, one run per stretch of neighbours.
    pub runs: Vec<IndexRun>,
    pub rows: Vec<(RowId, AxisMetric)>,
    pub appended_padding_rows: Vec<RowId>,
    pub cells: Vec<DeletedCellSnapshot>,
    pub pre_shrink_asts: Vec<(CellCoord, Arc<ExprAst>)>,
    pub prev_anchored_asts: Vec<(CellCoord, Option<ExprAst>)>,
    pub features: SheetFeatures,
}

#[derive(Clone, PartialEq, Debug)]
pub(crate) struct DeletedColsSnapshot {
    pub sheet: SheetId,
    /// Where the deleted cols were, one run per stretch of neighbours.
    pub runs: Vec<IndexRun>,
    pub cols: Vec<(ColId, AxisMetric)>,
    pub appended_padding_cols: Vec<ColId>,
    pub cells: Vec<DeletedCellSnapshot>,
    pub pre_shrink_asts: Vec<(CellCoord, Arc<ExprAst>)>,
    pub prev_anchored_asts: Vec<(CellCoord, Option<ExprAst>)>,
    pub features: SheetFeatures,
}

#[derive(Clone, PartialEq, Debug)]
pub(crate) struct DeletedSheetSnapshot {
    pub at_idx: usize,
    pub store: SheetStore,
    pub prev_active_sheet: SheetId,
    pub local_defined_names: Vec<(usize, DefinedName)>,
    pub cell_formulas: Vec<(CellCoord, SavedCellContent)>,
    /// Formulas of other sheets that refer to this one: they read `#REF!` once it is gone.
    pub formulas_elsewhere: Vec<(CellCoord, SavedCellContent)>,
    pub view_flags: Option<(bool, bool)>,
}

/// Atomic pre-mutation delta entry captured inside a [`LocalUndoTx`].
#[derive(Clone, PartialEq, Debug)]
pub(crate) enum LocalUndoEntry {
    CellContent {
        coord: CellCoord,
        prev: SavedCellContent,
    },
    CellStyle {
        coord: CellCoord,
        prev_style: StyleId,
    },
    CellComment {
        coord: CellCoord,
        prev_comment: Option<CellComment>,
    },
    CellHyperlink {
        coord: CellCoord,
        prev_link: Option<Hyperlink>,
    },
    RowMetric {
        sheet: SheetId,
        row: RowId,
        prev_metric: AxisMetric,
    },
    ColMetric {
        sheet: SheetId,
        col: ColId,
        prev_metric: AxisMetric,
    },
    /// Compact 4-bit-per-row visibility bitset (`hidden | hidden_by_hand<<1 | hidden_by_filter<<2`)
    /// replacing 100,000+ individual `RowMetric` entries during AutoFilter operations.
    BulkRowVisibility {
        sheet: SheetId,
        row_count: u32,
        prev_packed: Vec<u64>,
    },
    AutoFilter {
        sheet: SheetId,
        prev_filter: Option<AutoFilterState>,
    },
    SheetMerges {
        sheet: SheetId,
        prev_merges: Vec<MergedRegion>,
    },
    ConditionalFormat {
        sheet: SheetId,
        id: RuleId,
        prev_rule: Option<(usize, ConditionalFormatRule)>,
    },
    DataValidation {
        sheet: SheetId,
        id: RuleId,
        prev_rule: Option<(usize, DataValidationRule)>,
    },
    DefinedName {
        scope: Option<SheetId>,
        lower_name: String,
        prev_defined: Option<(usize, DefinedName)>,
    },
    PageSetup {
        sheet: SheetId,
        prev_setup: Box<PageSetup>,
    },
    Drawing {
        sheet: SheetId,
        id: u32,
        /// `None` when there was none: a chart was inserted.
        prev: Option<Box<SheetDrawing>>,
    },
    SheetRename {
        seq: u64,
        sheet: SheetId,
        prev_name: String,
    },
    SheetOrder {
        seq: u64,
        prev_order: Vec<SheetId>,
    },
    SheetProps {
        seq: u64,
        sheet: SheetId,
        prev_visible: SheetVisibility,
        prev_tab_color: Option<u32>,
    },
    RemoveAddedSheet {
        seq: u64,
        sheet: SheetId,
        prev_active_sheet: SheetId,
    },
    RestoreDeletedSheet {
        seq: u64,
        snapshot: Box<DeletedSheetSnapshot>,
    },
    RemoveInsertedRows {
        seq: u64,
        sheet: SheetId,
        at_row: u32,
        rows: Vec<RowId>,
    },
    ReinsertRows {
        seq: u64,
        sheet: SheetId,
        at_row: u32,
        rows: Vec<RowId>,
    },
    RestoreDeletedRows {
        seq: u64,
        snapshot: Box<DeletedRowsSnapshot>,
    },
    ReapplyDeleteRows {
        seq: u64,
        sheet: SheetId,
        padding_count: u32,
        rows: Vec<RowId>,
    },
    RemoveInsertedCols {
        seq: u64,
        sheet: SheetId,
        at_col: u32,
        cols: Vec<ColId>,
    },
    ReinsertCols {
        seq: u64,
        sheet: SheetId,
        at_col: u32,
        cols: Vec<ColId>,
    },
    RestoreDeletedCols {
        seq: u64,
        snapshot: Box<DeletedColsSnapshot>,
    },
    ReapplyDeleteCols {
        seq: u64,
        sheet: SheetId,
        padding_count: u32,
        cols: Vec<ColId>,
    },
    /// Formulas of defined names, rules and charts, rewritten because the cells they point at moved.
    RuleTexts {
        seq: u64,
        texts: RuleTexts,
    },
}

/// Whose formulas a [`RuleTexts`] entry holds.
#[derive(Clone, PartialEq, Debug)]
pub(crate) enum RuleOwner {
    /// Scope and name.
    Name(Option<SheetId>, String),
    Format(SheetId, RuleId),
    Validation(SheetId, RuleId),
    Chart(SheetId, u32),
}

pub(crate) type RuleTexts = Vec<(RuleOwner, Vec<String>)>;

/// Exchanges the formulas in `texts` with those in `wb`, so that doing it twice changes nothing.
pub(crate) fn swap_rule_texts(wb: &mut Workbook, texts: &mut RuleTexts) {
    for (owner, saved) in texts {
        let live = match owner {
            RuleOwner::Name(scope, name) => wb
                .defined_names
                .iter_mut()
                .find(|n| n.scope == *scope && n.name == *name)
                .map(|n| vec![&mut n.formula]),
            RuleOwner::Format(sheet, id) => wb
                .sheet_mut(*sheet)
                .and_then(|s| s.conditional_formats.iter_mut().find(|r| r.id == *id))
                .map(|r| r.kind.formulas_mut()),
            RuleOwner::Validation(sheet, id) => wb
                .sheet_mut(*sheet)
                .and_then(|s| s.data_validations.iter_mut().find(|r| r.id == *id))
                .map(|r| r.kind.formulas_mut()),
            RuleOwner::Chart(sheet, id) => wb
                .sheet_mut(*sheet)
                .and_then(|s| s.drawings.iter_mut().find(|d| d.id == *id)?.chart.as_mut())
                .map(|chart| chart.formulas.iter_mut().collect()),
        };
        for (live, saved) in live.into_iter().flatten().zip(saved) {
            std::mem::swap(live, saved);
        }
    }
}

/// Deduplication key ensuring an open transaction captures only the initial pre-transaction state
/// of each cell, axis, or rule even if mutated multiple times inside one `begin_edit_group`.
#[derive(Clone, PartialEq, Eq, Hash, Debug)]
pub(crate) enum UndoTargetKey {
    CellContent(CellCoord),
    CellStyle(CellCoord),
    CellComment(CellCoord),
    CellHyperlink(CellCoord),
    RowMetric(SheetId, RowId),
    ColMetric(SheetId, ColId),
    SheetRowVisibility(SheetId),
    AutoFilter(SheetId),
    SheetMerges(SheetId),
    ConditionalFormat(SheetId, RuleId),
    DataValidation(SheetId, RuleId),
    DefinedName(Option<SheetId>, String),
    PageSetup(SheetId),
    Drawing(SheetId, u32),
    Structural(u64),
}

impl LocalUndoEntry {
    pub(crate) fn target_key(&self) -> UndoTargetKey {
        match self {
            Self::CellContent { coord, .. } => UndoTargetKey::CellContent(*coord),
            Self::CellStyle { coord, .. } => UndoTargetKey::CellStyle(*coord),
            Self::CellComment { coord, .. } => UndoTargetKey::CellComment(*coord),
            Self::CellHyperlink { coord, .. } => UndoTargetKey::CellHyperlink(*coord),
            Self::RowMetric { sheet, row, .. } => UndoTargetKey::RowMetric(*sheet, *row),
            Self::ColMetric { sheet, col, .. } => UndoTargetKey::ColMetric(*sheet, *col),
            Self::BulkRowVisibility { sheet, .. } => UndoTargetKey::SheetRowVisibility(*sheet),
            Self::AutoFilter { sheet, .. } => UndoTargetKey::AutoFilter(*sheet),
            Self::SheetMerges { sheet, .. } => UndoTargetKey::SheetMerges(*sheet),
            Self::ConditionalFormat { sheet, id, .. } => {
                UndoTargetKey::ConditionalFormat(*sheet, *id)
            }
            Self::DataValidation { sheet, id, .. } => UndoTargetKey::DataValidation(*sheet, *id),
            Self::DefinedName {
                scope, lower_name, ..
            } => UndoTargetKey::DefinedName(*scope, lower_name.clone()),
            Self::PageSetup { sheet, .. } => UndoTargetKey::PageSetup(*sheet),
            Self::Drawing { sheet, id, .. } => UndoTargetKey::Drawing(*sheet, *id),
            Self::SheetRename { seq, .. }
            | Self::SheetOrder { seq, .. }
            | Self::SheetProps { seq, .. }
            | Self::RemoveAddedSheet { seq, .. }
            | Self::RestoreDeletedSheet { seq, .. }
            | Self::RemoveInsertedRows { seq, .. }
            | Self::ReinsertRows { seq, .. }
            | Self::RestoreDeletedRows { seq, .. }
            | Self::ReapplyDeleteRows { seq, .. }
            | Self::RemoveInsertedCols { seq, .. }
            | Self::ReinsertCols { seq, .. }
            | Self::RestoreDeletedCols { seq, .. }
            | Self::ReapplyDeleteCols { seq, .. }
            | Self::RuleTexts { seq, .. } => UndoTargetKey::Structural(*seq),
        }
    }

    #[inline]
    pub(crate) const fn is_structural(&self) -> bool {
        matches!(
            self,
            Self::SheetRename { .. }
                | Self::SheetOrder { .. }
                | Self::SheetProps { .. }
                | Self::RemoveAddedSheet { .. }
                | Self::RestoreDeletedSheet { .. }
                | Self::RemoveInsertedRows { .. }
                | Self::ReinsertRows { .. }
                | Self::RestoreDeletedRows { .. }
                | Self::ReapplyDeleteRows { .. }
                | Self::RemoveInsertedCols { .. }
                | Self::ReinsertCols { .. }
                | Self::RestoreDeletedCols { .. }
                | Self::ReapplyDeleteCols { .. }
                | Self::RuleTexts { .. }
        )
    }

    #[inline]
    pub(crate) fn exceeds_baseline_cell_budget(&self) -> bool {
        match self {
            Self::RemoveAddedSheet { .. } | Self::RestoreDeletedSheet { .. } => true,
            Self::RestoreDeletedRows { snapshot, .. } => {
                snapshot.cells.len() > LocalDeltaUndo::MAX_TRACKED_BASELINE_ENTRIES
            }
            Self::RestoreDeletedCols { snapshot, .. } => {
                snapshot.cells.len() > LocalDeltaUndo::MAX_TRACKED_BASELINE_ENTRIES
            }
            _ => false,
        }
    }
}

/// A committed or in-progress grouped undo transaction.
#[derive(Clone, Default, Debug)]
pub(crate) struct LocalUndoTx {
    pub(crate) entries: Vec<LocalUndoEntry>,
}

impl LocalUndoTx {
    #[inline]
    pub(crate) fn is_empty(&self) -> bool {
        self.entries.is_empty()
    }
}

/// Per-workbook lightweight delta Undo/Redo manager used whenever `!collab_bootstrapped`.
#[derive(Default, Debug)]
pub(crate) struct LocalDeltaUndo {
    undo_stack: Vec<LocalUndoTx>,
    redo_stack: Vec<LocalUndoTx>,
    active_tx: LocalUndoTx,
    active_seen: CoordHashSet<UndoTargetKey>,
    baseline_entries: Vec<LocalUndoEntry>,
    baseline_seen: CoordHashSet<UndoTargetKey>,
    baseline_freezes: HashMap<SheetId, (u32, u32)>,
    init_p0_axes: HashMap<SheetId, (u64, u64)>,
    init_formula_values: CoordHashMap<CellCoord, CellValue>,
    baseline_dropped: bool,
    next_structural_seq: u64,
    group_depth: u32,
    /// Steps dropped from the bottom of `undo_stack`.
    evicted: u32,
}

impl LocalDeltaUndo {
    const MAX_DEPTH: usize = 128;
    /// Small bounded pre-LAN delta cap (~1 MiB). Once exceeded or when a structural offline edit
    /// occurs, `baseline_entries` is freed immediately (`baseline_dropped = true`) instead of
    /// leaking unbounded RAM or promoting 25M-cell workbooks into `CollabReplica`.
    const MAX_TRACKED_BASELINE_ENTRIES: usize = 16_384;

    pub(crate) fn from_loaded_workbook(
        wb: &Workbook,
        init_formula_values: CoordHashMap<CellCoord, CellValue>,
    ) -> Self {
        let mut init_p0_axes = HashMap::with_capacity(wb.sheets.len());
        for sh in &wb.sheets {
            let max_r = sh
                .rows
                .as_slice()
                .iter()
                .filter(|r| r.peer_id() == 0)
                .map(|r| r.seq())
                .max()
                .unwrap_or(0);
            let max_c = sh
                .cols
                .as_slice()
                .iter()
                .filter(|c| c.peer_id() == 0)
                .map(|c| c.seq())
                .max()
                .unwrap_or(0);
            init_p0_axes.insert(sh.id, (max_r, max_c));
        }
        Self {
            init_p0_axes,
            init_formula_values,
            ..Self::default()
        }
    }

    #[inline]
    pub(crate) fn alloc_structural_seq(&mut self) -> u64 {
        self.next_structural_seq = self.next_structural_seq.wrapping_add(1);
        self.next_structural_seq
    }

    /// Frees accumulated pre-LAN baseline delta tracking so offline editing never leaks RAM;
    /// if LAN collaboration is later started, `CollabReplica` bootstraps directly from `self.wb`.
    pub(crate) fn drop_baseline(&mut self) {
        self.baseline_entries.clear();
        self.baseline_entries.shrink_to_fit();
        self.baseline_seen.clear();
        self.baseline_seen.shrink_to_fit();
        self.baseline_freezes.clear();
        self.init_p0_axes.clear();
        self.init_formula_values.clear();
        self.init_formula_values.shrink_to_fit();
        self.baseline_dropped = true;
    }

    /// Opens (or nests) a grouped undo transaction.
    #[inline]
    pub(crate) fn begin_group(&mut self) {
        self.group_depth = self.group_depth.saturating_add(1);
    }

    /// Closes one level of grouped undo transaction, committing to `undo_stack` when outermost
    /// depth reaches `0` and at least one entry was recorded.
    pub(crate) fn end_group(&mut self) {
        if self.group_depth == 0 {
            return;
        }
        self.group_depth -= 1;
        if self.group_depth == 0 {
            self.flush_active_to_undo();
        }
    }

    /// Returns `true` if `key_probe` has NOT yet been captured in the active transaction.
    #[inline]
    pub(crate) fn needs_capture_cell_content(&self, coord: CellCoord) -> bool {
        self.group_depth == 0
            || !self
                .active_seen
                .contains(&UndoTargetKey::CellContent(coord))
    }

    /// Returns `true` if `SheetRowVisibility(sheet)` has NOT yet been captured in the active transaction.
    #[inline]
    pub(crate) fn needs_capture_row_visibility(&self, sheet: SheetId) -> bool {
        self.group_depth == 0
            || !self
                .active_seen
                .contains(&UndoTargetKey::SheetRowVisibility(sheet))
    }

    /// Records a pre-mutation [`LocalUndoEntry`]. If no group is currently open (`group_depth == 0`),
    /// commits it immediately as a single-entry transaction.
    pub(crate) fn record_entry(&mut self, entry: LocalUndoEntry) {
        if !self.baseline_dropped {
            if entry.exceeds_baseline_cell_budget()
                || self.baseline_entries.len() >= Self::MAX_TRACKED_BASELINE_ENTRIES
            {
                self.drop_baseline();
            } else if !entry.is_structural() {
                let base_key = entry.target_key();
                if self.baseline_seen.insert(base_key) {
                    self.baseline_entries.push(entry.clone());
                }
            }
        }
        if self.group_depth == 0 {
            let tx = LocalUndoTx {
                entries: vec![entry],
            };
            self.push_committed_tx(tx);
            return;
        }
        let key = entry.target_key();
        if self.active_seen.insert(key) {
            self.active_tx.entries.push(entry);
        }
    }

    #[inline]
    pub(crate) fn baseline_entries(&self) -> &[LocalUndoEntry] {
        &self.baseline_entries
    }

    #[inline]
    pub(crate) fn baseline_freezes(&self) -> &HashMap<SheetId, (u32, u32)> {
        &self.baseline_freezes
    }

    #[inline]
    pub(crate) fn init_p0_axes(&self) -> &HashMap<SheetId, (u64, u64)> {
        &self.init_p0_axes
    }

    #[inline]
    pub(crate) fn init_formula_values(&self) -> &CoordHashMap<CellCoord, CellValue> {
        &self.init_formula_values
    }

    #[inline]
    pub(crate) fn is_baseline_dropped(&self) -> bool {
        self.baseline_dropped
    }

    #[inline]
    pub(crate) fn record_baseline_freeze(&mut self, sheet: SheetId, prev_rows: u32, prev_cols: u32) {
        if !self.baseline_dropped {
            self.baseline_freezes
                .entry(sheet)
                .or_insert((prev_rows, prev_cols));
        }
    }

    #[inline]
    pub(crate) fn undo_stack(&self) -> &[LocalUndoTx] {
        &self.undo_stack
    }

    /// Steps between the opened file and now, those too old to undo included.
    pub(crate) fn depth(&self) -> u32 {
        self.evicted + self.undo_stack.len() as u32
    }

    #[inline]
    pub(crate) fn active_tx(&self) -> &LocalUndoTx {
        &self.active_tx
    }

    #[inline]
    pub(crate) fn has_local_changes(&self) -> bool {
        self.baseline_dropped
            || !self.baseline_entries.is_empty()
            || !self.baseline_freezes.is_empty()
            || !self.undo_stack.is_empty()
            || !self.active_tx.is_empty()
    }

    /// Offline single-user editing NEVER auto-promotes to `CollabReplica` (preventing 32-bit WASM OOM
    /// on multi-million-cell workbooks). `CollabReplica` is bootstrapped only on explicit LAN sync.
    #[inline]
    pub(crate) const fn should_promote_to_collab(&self) -> bool {
        false
    }

    fn flush_active_to_undo(&mut self) {
        self.active_seen.clear();
        if self.active_tx.is_empty() {
            return;
        }
        let tx = std::mem::take(&mut self.active_tx);
        self.push_committed_tx(tx);
    }

    fn push_committed_tx(&mut self, tx: LocalUndoTx) {
        if tx.is_empty() {
            return;
        }
        if self.undo_stack.len() >= Self::MAX_DEPTH {
            let evicted = self.undo_stack.remove(0);
            self.evicted += 1;
            if !self.baseline_dropped && evicted.entries.iter().any(LocalUndoEntry::is_structural) {
                self.drop_baseline();
            }
        }
        self.undo_stack.push(tx);
        self.redo_stack.clear();
    }

    #[inline]
    pub(crate) fn pop_undo(&mut self) -> Option<LocalUndoTx> {
        self.flush_active_to_undo();
        self.group_depth = 0;
        let popped = self.undo_stack.pop();
        if let Some(ref tx) = popped {
            if !self.baseline_dropped && tx.entries.iter().any(LocalUndoEntry::is_structural) {
                self.drop_baseline();
            }
        }
        popped
    }

    #[inline]
    pub(crate) fn push_redo(&mut self, tx: LocalUndoTx) {
        if !tx.is_empty() {
            if self.redo_stack.len() >= Self::MAX_DEPTH {
                self.redo_stack.remove(0);
            }
            self.redo_stack.push(tx);
        }
    }

    #[inline]
    pub(crate) fn pop_redo(&mut self) -> Option<LocalUndoTx> {
        self.flush_active_to_undo();
        self.group_depth = 0;
        self.redo_stack.pop()
    }

    #[inline]
    pub(crate) fn push_undo_from_redo(&mut self, tx: LocalUndoTx) {
        if !tx.is_empty() {
            if self.undo_stack.len() >= Self::MAX_DEPTH {
                self.undo_stack.remove(0);
            }
            self.undo_stack.push(tx);
        }
    }

    /// Clears all local undo/redo history and returns any open `group_depth` so transitioning to
    /// `CollabReplica` mid-group can open the matching CRDT transaction depth cleanly.
    pub(crate) fn clear_and_take_group_depth(&mut self) -> u32 {
        let depth = self.group_depth;
        self.undo_stack.clear();
        self.redo_stack.clear();
        self.active_tx.entries.clear();
        self.active_seen.clear();
        self.baseline_entries.clear();
        self.baseline_seen.clear();
        self.baseline_freezes.clear();
        self.init_p0_axes.clear();
        self.init_formula_values.clear();
        self.baseline_dropped = false;
        self.group_depth = 0;
        depth
    }
}
