//! Lightweight delta-based Undo/Redo stack (`~64–128 B/cell`) for single-user / unbootstrapped mode.
//!
//! Avoids both `O(cells)` CRDT `CollabReplica::bootstrap_from_workbook` and full `Workbook::clone()`
//! snapshots when editing loaded workbooks offline. Each transaction records only the pre-mutation
//! state of touched cells, styles, comments, hyperlinks, axis metrics, merges, auto-filters,
//! conditional formatting / data validation rules, and defined names (deduplicated per target key
//! within an open transaction group).

use std::collections::{HashMap, HashSet};

use rspreadsheet_model::{
    AutoFilterState, AxisMetric, CellComment, CellCoord, CellValue, ColId, ConditionalFormatRule,
    DataValidationRule, DefinedName, Hyperlink, MergedRegion, RowId, RuleId, SheetId, StyleId,
    VisualRect,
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
    AutoFilter(SheetId),
    SheetMerges(SheetId),
    ConditionalFormat(SheetId, RuleId),
    DataValidation(SheetId, RuleId),
    DefinedName(Option<SheetId>, String),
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
            Self::AutoFilter { sheet, .. } => UndoTargetKey::AutoFilter(*sheet),
            Self::SheetMerges { sheet, .. } => UndoTargetKey::SheetMerges(*sheet),
            Self::ConditionalFormat { sheet, id, .. } => {
                UndoTargetKey::ConditionalFormat(*sheet, *id)
            }
            Self::DataValidation { sheet, id, .. } => UndoTargetKey::DataValidation(*sheet, *id),
            Self::DefinedName {
                scope, lower_name, ..
            } => UndoTargetKey::DefinedName(*scope, lower_name.clone()),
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
    active_seen: HashSet<UndoTargetKey>,
    baseline_entries: Vec<LocalUndoEntry>,
    baseline_seen: HashSet<UndoTargetKey>,
    baseline_freezes: HashMap<SheetId, (u32, u32)>,
    group_depth: u32,
}

impl LocalDeltaUndo {
    const MAX_DEPTH: usize = 128;
    pub(crate) const MAX_BASELINE_ENTRIES: usize = 500_000;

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

    /// Records a pre-mutation [`LocalUndoEntry`]. If no group is currently open (`group_depth == 0`),
    /// commits it immediately as a single-entry transaction.
    pub(crate) fn record_entry(&mut self, entry: LocalUndoEntry) {
        let base_key = entry.target_key();
        if self.baseline_seen.insert(base_key) {
            self.baseline_entries.push(entry.clone());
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
    pub(crate) fn record_baseline_freeze(&mut self, sheet: SheetId, prev_rows: u32, prev_cols: u32) {
        self.baseline_freezes
            .entry(sheet)
            .or_insert((prev_rows, prev_cols));
    }

    #[inline]
    pub(crate) fn undo_stack(&self) -> &[LocalUndoTx] {
        &self.undo_stack
    }

    #[inline]
    pub(crate) fn active_tx(&self) -> &LocalUndoTx {
        &self.active_tx
    }

    #[inline]
    pub(crate) fn has_local_changes(&self) -> bool {
        !self.baseline_entries.is_empty() || !self.baseline_freezes.is_empty()
    }

    #[inline]
    pub(crate) fn should_promote_to_collab(&self) -> bool {
        self.baseline_entries.len() >= Self::MAX_BASELINE_ENTRIES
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
            self.undo_stack.remove(0);
        }
        self.undo_stack.push(tx);
        self.redo_stack.clear();
    }

    #[inline]
    pub(crate) fn pop_undo(&mut self) -> Option<LocalUndoTx> {
        self.flush_active_to_undo();
        self.group_depth = 0;
        self.undo_stack.pop()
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
        self.group_depth = 0;
        depth
    }
}
