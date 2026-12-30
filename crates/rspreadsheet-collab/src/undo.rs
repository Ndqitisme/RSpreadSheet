//! Per-Peer Transaction-Scoped Undo/Redo Manager (`PeerUndoManager`).
//!
//! Safety invariant:
//! `undo()` and `redo()` inspect each target register's current winning [`Hlc`] and ONLY revert
//! or re-apply registers that still carry `applied_hlc` emitted by this exact peer's transaction.
//! Any cell or axis modified more recently by a collaborator is preserved 100% untouched.

use std::sync::Arc;

use rspreadsheet_model::{
    AutoFilterState, AxisMetric, CellComment, CellCoord, CellStyle, ColId, CoordHashMap,
    CoordHashSet, MergedRegion, RowId, SheetId, SheetVisibility,
};

use crate::frackey::FracKey;
use crate::hlc::Hlc;
use crate::oplog::CellContent;
use crate::records::{Record, RecordKey};

/// Default upper limit on retained undo transactions per peer (`256`).
pub const DEFAULT_MAX_UNDO_HISTORY: usize = 256;

/// Identifies an individual LWW register tracked inside an undo/redo transaction.
#[derive(Clone, PartialEq, Eq, Hash, Debug)]
pub enum UndoTarget {
    SheetAlive(SheetId),
    SheetName(SheetId),
    SheetPos(SheetId),
    SheetVisible(SheetId),
    SheetTabColor(SheetId),
    RowAlive(SheetId, RowId),
    RowPos(SheetId, RowId),
    RowMetric(SheetId, RowId),
    ColAlive(SheetId, ColId),
    ColPos(SheetId, ColId),
    ColMetric(SheetId, ColId),
    CellContent(CellCoord),
    CellStyle(CellCoord),
    CellComment(CellCoord),
    AutoFilter(SheetId),
    MergeAlive(SheetId, MergedRegion),
    Record(RecordKey),
}

/// Captured pre-mutation and post-mutation values for one LWW register.
#[derive(Clone, PartialEq, Debug)]
pub enum UndoTransition {
    SheetAlive {
        sheet: SheetId,
        prev: bool,
        next: bool,
    },
    SheetName {
        sheet: SheetId,
        prev: String,
        next: String,
    },
    SheetPos {
        sheet: SheetId,
        prev: FracKey,
        next: FracKey,
    },
    SheetVisible {
        sheet: SheetId,
        prev: SheetVisibility,
        next: SheetVisibility,
    },
    SheetTabColor {
        sheet: SheetId,
        prev: Option<u32>,
        next: Option<u32>,
    },
    RowAlive {
        sheet: SheetId,
        row: RowId,
        prev: bool,
        next: bool,
    },
    RowPos {
        sheet: SheetId,
        row: RowId,
        prev: FracKey,
        next: FracKey,
    },
    RowMetric {
        sheet: SheetId,
        row: RowId,
        prev: AxisMetric,
        next: AxisMetric,
    },
    ColAlive {
        sheet: SheetId,
        col: ColId,
        prev: bool,
        next: bool,
    },
    ColPos {
        sheet: SheetId,
        col: ColId,
        prev: FracKey,
        next: FracKey,
    },
    ColMetric {
        sheet: SheetId,
        col: ColId,
        prev: AxisMetric,
        next: AxisMetric,
    },
    CellContent {
        coord: CellCoord,
        prev: CellContent,
        next: CellContent,
    },
    /// Shared with the pool of the replica, as a bulk edit gives thousands of cells the same style.
    CellStyle {
        coord: CellCoord,
        prev: Arc<CellStyle>,
        next: Arc<CellStyle>,
    },
    CellComment {
        coord: CellCoord,
        prev: Option<CellComment>,
        next: Option<CellComment>,
    },
    AutoFilter {
        sheet: SheetId,
        prev: Option<Box<AutoFilterState>>,
        next: Option<Box<AutoFilterState>>,
    },
    MergeAlive {
        sheet: SheetId,
        region: MergedRegion,
        prev: bool,
        next: bool,
    },
    Record {
        key: RecordKey,
        prev: Option<Box<Record>>,
        next: Option<Box<Record>>,
    },
}

impl UndoTransition {
    #[inline]
    pub fn target(&self) -> UndoTarget {
        match *self {
            Self::SheetAlive { sheet, .. } => UndoTarget::SheetAlive(sheet),
            Self::SheetName { sheet, .. } => UndoTarget::SheetName(sheet),
            Self::SheetPos { sheet, .. } => UndoTarget::SheetPos(sheet),
            Self::SheetVisible { sheet, .. } => UndoTarget::SheetVisible(sheet),
            Self::SheetTabColor { sheet, .. } => UndoTarget::SheetTabColor(sheet),
            Self::RowAlive { sheet, row, .. } => UndoTarget::RowAlive(sheet, row),
            Self::RowPos { sheet, row, .. } => UndoTarget::RowPos(sheet, row),
            Self::RowMetric { sheet, row, .. } => UndoTarget::RowMetric(sheet, row),
            Self::ColAlive { sheet, col, .. } => UndoTarget::ColAlive(sheet, col),
            Self::ColPos { sheet, col, .. } => UndoTarget::ColPos(sheet, col),
            Self::ColMetric { sheet, col, .. } => UndoTarget::ColMetric(sheet, col),
            Self::CellContent { coord, .. } => UndoTarget::CellContent(coord),
            Self::CellStyle { coord, .. } => UndoTarget::CellStyle(coord),
            Self::CellComment { coord, .. } => UndoTarget::CellComment(coord),
            Self::AutoFilter { sheet, .. } => UndoTarget::AutoFilter(sheet),
            Self::MergeAlive { sheet, region, .. } => UndoTarget::MergeAlive(sheet, region),
            Self::Record { ref key, .. } => UndoTarget::Record(key.clone()),
        }
    }

    #[inline]
    pub fn is_noop(&self) -> bool {
        match self {
            Self::SheetAlive { prev, next, .. } => prev == next,
            Self::SheetName { prev, next, .. } => prev == next,
            Self::SheetPos { prev, next, .. } => prev == next,
            Self::SheetVisible { prev, next, .. } => prev == next,
            Self::SheetTabColor { prev, next, .. } => prev == next,
            Self::RowAlive { prev, next, .. } => prev == next,
            Self::RowPos { prev, next, .. } => prev == next,
            Self::RowMetric { prev, next, .. } => prev == next,
            Self::ColAlive { prev, next, .. } => prev == next,
            Self::ColPos { prev, next, .. } => prev == next,
            Self::ColMetric { prev, next, .. } => prev == next,
            Self::CellContent { prev, next, .. } => prev == next,
            Self::CellStyle { prev, next, .. } => prev == next,
            Self::CellComment { prev, next, .. } => prev == next,
            Self::AutoFilter { prev, next, .. } => prev == next,
            Self::MergeAlive { prev, next, .. } => prev == next,
            Self::Record { prev, next, .. } => prev == next,
        }
    }

    fn update_next(&mut self, newer: Self) {
        match (self, newer) {
            (
                Self::SheetAlive { next, .. },
                Self::SheetAlive {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::SheetName { next, .. },
                Self::SheetName {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::SheetPos { next, .. },
                Self::SheetPos {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::SheetVisible { next, .. },
                Self::SheetVisible {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::SheetTabColor { next, .. },
                Self::SheetTabColor {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::RowAlive { next, .. },
                Self::RowAlive {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::RowPos { next, .. },
                Self::RowPos {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::RowMetric { next, .. },
                Self::RowMetric {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::ColAlive { next, .. },
                Self::ColAlive {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::ColPos { next, .. },
                Self::ColPos {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::ColMetric { next, .. },
                Self::ColMetric {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::CellContent { next, .. },
                Self::CellContent {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::CellStyle { next, .. },
                Self::CellStyle {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::CellComment { next, .. },
                Self::CellComment {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::AutoFilter { next, .. },
                Self::AutoFilter {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::MergeAlive { next, .. },
                Self::MergeAlive {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            (
                Self::Record { next, .. },
                Self::Record {
                    next: newer_next, ..
                },
            ) => *next = newer_next,
            _ => unreachable!("UndoTransition::update_next called with mismatched UndoTarget"),
        }
    }
}

/// One register record inside a [`PeerUndoTransaction`], guarded by `applied_hlc`.
#[derive(Clone, PartialEq, Debug)]
pub struct UndoRecord {
    pub transition: UndoTransition,
    /// [`Hlc`] held by this register immediately prior to this step, allowing multi-step
    /// consecutive `undo()` / `redo()` on the same target to relink causal ownership safely
    /// without ever overwriting an intervening collaborator edit.
    pub prev_hlc: Hlc,
    /// Exact [`Hlc`] stamped onto this register by our peer when this change (or undo) was applied.
    /// If the register's current [`Hlc`] differs, another peer (or subsequent transaction) modified
    /// it and `undo()`/`redo()` MUST leave that register untouched (`None` when skipped).
    pub applied_hlc: Option<Hlc>,
}

/// Atomic local transaction containing one or more register [`UndoRecord`]s.
#[derive(Clone, PartialEq, Debug, Default)]
pub struct PeerUndoTransaction {
    pub records: Vec<UndoRecord>,
}

impl PeerUndoTransaction {
    #[inline]
    pub fn is_empty(&self) -> bool {
        self.records.is_empty()
    }

    /// Appends or coalesces a register transition within the active transaction.
    ///
    /// If coalescing cancels out to a net no-op (`prev == next`), returns
    /// `Some((target, orig_prev_hlc, applied_hlc))` so the caller can relink any preceding
    /// transaction on `target` in `undo_stack` to the updated register timestamp.
    pub fn push_or_coalesce(
        &mut self,
        prev_reg_hlc: Hlc,
        applied_hlc: Hlc,
        transition: UndoTransition,
    ) -> Option<(UndoTarget, Hlc, Hlc)> {
        if transition.is_noop() {
            return None;
        }
        let target = transition.target();
        if let Some(pos) = self.records.iter().position(|r| r.transition.target() == target) {
            // Only coalesce if no external op intervened on this register mid-transaction.
            if self.records[pos].applied_hlc == Some(prev_reg_hlc) {
                let orig_prev_hlc = self.records[pos].prev_hlc;
                self.records[pos].transition.update_next(transition);
                self.records[pos].applied_hlc = Some(applied_hlc);
                if self.records[pos].transition.is_noop() {
                    self.records.remove(pos);
                    return Some((target, orig_prev_hlc, applied_hlc));
                }
                return None;
            }
            // If a remote op intervened mid-transaction, supersede the earlier record cleanly.
            self.records.remove(pos);
        }
        self.records.push(UndoRecord {
            transition,
            prev_hlc: prev_reg_hlc,
            applied_hlc: Some(applied_hlc),
        });
        None
    }
}

/// Per-peer transaction-scoped undo/redo stack manager.
#[derive(Clone, Debug)]
pub struct PeerUndoManager {
    peer_id: u32,
    max_history: usize,
    tx_depth: u32,
    active_tx: PeerUndoTransaction,
    /// Registers touched by `active_tx`, so a bulk edit does not rescan its records for each cell.
    active_targets: CoordHashSet<UndoTarget>,
    undo_stack: Vec<PeerUndoTransaction>,
    redo_stack: Vec<PeerUndoTransaction>,
}

impl PeerUndoManager {
    pub fn new(peer_id: u32) -> Self {
        Self {
            peer_id,
            max_history: DEFAULT_MAX_UNDO_HISTORY,
            tx_depth: 0,
            active_tx: PeerUndoTransaction::default(),
            active_targets: CoordHashSet::default(),
            undo_stack: Vec::new(),
            redo_stack: Vec::new(),
        }
    }

    pub fn with_max_history(mut self, max_history: usize) -> Self {
        self.max_history = max_history.max(1);
        self
    }

    #[inline]
    pub const fn peer_id(&self) -> u32 {
        self.peer_id
    }

    #[inline]
    pub const fn in_transaction(&self) -> bool {
        self.tx_depth > 0
    }

    #[inline]
    pub fn can_undo(&self) -> bool {
        !self.undo_stack.is_empty() || !self.active_tx.is_empty()
    }

    #[inline]
    pub fn can_redo(&self) -> bool {
        !self.redo_stack.is_empty()
    }

    #[inline]
    pub fn undo_depth(&self) -> usize {
        self.undo_stack.len() + usize::from(!self.active_tx.is_empty())
    }

    #[inline]
    pub fn redo_depth(&self) -> usize {
        self.redo_stack.len()
    }

    /// Resets all undo/redo stacks (used on `bootstrap_from_workbook` or `import_compacted_snapshot`).
    pub fn clear(&mut self) {
        self.tx_depth = 0;
        self.active_tx.records.clear();
        self.active_targets.clear();
        self.undo_stack.clear();
        self.redo_stack.clear();
    }

    /// Makes room for `records` more changes in the open transaction.
    pub(crate) fn reserve(&mut self, records: usize) {
        self.active_tx.records.reserve(records);
        self.active_targets.reserve(records);
    }

    /// Opens a grouped undo transaction (supports nested `begin_transaction`/`commit_transaction` pairs).
    pub fn begin_transaction(&mut self) {
        self.tx_depth = self.tx_depth.saturating_add(1);
    }

    /// Closes the current grouped undo transaction, pushing it onto the undo stack when outermost.
    pub fn commit_transaction(&mut self) {
        if self.tx_depth > 0 {
            self.tx_depth -= 1;
        }
        if self.tx_depth == 0 {
            self.flush_active_tx();
        }
    }

    /// Records a local mutation made by `self.peer_id` and clears the redo stack.
    pub fn record_local_change(
        &mut self,
        prev_reg_hlc: Hlc,
        applied_hlc: Hlc,
        transition: UndoTransition,
    ) {
        debug_assert_eq!(applied_hlc.peer_id, self.peer_id);
        self.redo_stack.clear();
        if self.active_targets.insert(transition.target()) {
            if !transition.is_noop() {
                self.active_tx.records.push(UndoRecord {
                    transition,
                    prev_hlc: prev_reg_hlc,
                    applied_hlc: Some(applied_hlc),
                });
            }
        } else if let Some((target, orig_prev_hlc, new_hlc)) =
            self.active_tx
                .push_or_coalesce(prev_reg_hlc, applied_hlc, transition)
        {
            self.relink_undo_targets(vec![(target, (orig_prev_hlc, new_hlc))]);
        }
        if self.tx_depth == 0 {
            self.flush_active_tx();
        }
    }

    /// When `undo()` reverts a register from `expected_hlc -> new_hlc` (restoring the value that
    /// originally had `restored_prev_hlc`), updates the most recent record for `target` in
    /// `undo_stack` if and only if its `applied_hlc == Some(restored_prev_hlc)`.
    pub(crate) fn relink_undo_targets(&mut self, relinks: Relinks) {
        relink(&mut self.undo_stack, relinks);
    }

    /// Symmetric relinking on `redo_stack` when `redo()` re-applies a register transition from
    /// `expected_hlc -> new_hlc`, updating the next waiting transaction on `target` in `redo_stack`
    /// if and only if its `applied_hlc == Some(restored_prev_hlc)`.
    pub(crate) fn relink_redo_targets(&mut self, relinks: Relinks) {
        relink(&mut self.redo_stack, relinks);
    }

    /// Updates `applied_hlc` (and compressed `next` key) on an already-recorded explicit user
    /// `MoveRow` / `MoveCol` record if internal `FracKey` maintenance rebalances that same axis
    /// entry, without pushing internal rebalance maintenance ops onto `PeerUndoManager`.
    pub(crate) fn on_internal_rebalance_pos(
        &mut self,
        target: UndoTarget,
        prev_hlc: Hlc,
        new_hlc: Hlc,
        new_pos: &FracKey,
    ) {
        if let Some(rec) = self
            .active_tx
            .records
            .iter_mut()
            .find(|r| r.transition.target() == target)
        {
            if rec.applied_hlc == Some(prev_hlc) {
                rec.applied_hlc = Some(new_hlc);
                match &mut rec.transition {
                    UndoTransition::RowPos { next, .. } | UndoTransition::ColPos { next, .. } => {
                        *next = new_pos.clone();
                    }
                    _ => {}
                }
            }
            return;
        }

        for tx in self.undo_stack.iter_mut().rev() {
            if let Some(rec) = tx
                .records
                .iter_mut()
                .find(|r| r.transition.target() == target)
            {
                if rec.applied_hlc == Some(prev_hlc) {
                    rec.applied_hlc = Some(new_hlc);
                    match &mut rec.transition {
                        UndoTransition::RowPos { next, .. }
                        | UndoTransition::ColPos { next, .. } => {
                            *next = new_pos.clone();
                        }
                        _ => {}
                    }
                }
                return;
            }
        }
    }

    /// Pops the latest undo transaction (auto-committing any open transaction first).
    pub(crate) fn pop_for_undo(&mut self) -> Option<PeerUndoTransaction> {
        self.tx_depth = 0;
        self.flush_active_tx();
        self.undo_stack.pop()
    }

    /// Pushes a processed undo transaction onto the redo stack.
    pub(crate) fn push_to_redo(&mut self, tx: PeerUndoTransaction) {
        if tx.records.iter().any(|r| r.applied_hlc.is_some()) {
            self.redo_stack.push(tx);
        }
    }

    /// Pops the latest redo transaction (auto-committing any open transaction first).
    pub(crate) fn pop_for_redo(&mut self) -> Option<PeerUndoTransaction> {
        self.tx_depth = 0;
        self.flush_active_tx();
        self.redo_stack.pop()
    }

    /// Pushes a re-applied redo transaction back onto the undo stack.
    pub(crate) fn push_restored_undo(&mut self, tx: PeerUndoTransaction) {
        if tx.records.iter().any(|r| r.applied_hlc.is_some()) {
            self.push_undo_bounded(tx);
        }
    }

    fn flush_active_tx(&mut self) {
        // Clearing costs as much as the set once held, which after a bulk edit every later one would pay.
        if self.active_targets.capacity() > 1024 {
            self.active_targets = CoordHashSet::default();
        } else {
            self.active_targets.clear();
        }
        if !self.active_tx.is_empty() {
            let tx = std::mem::take(&mut self.active_tx);
            self.push_undo_bounded(tx);
        }
    }

    fn push_undo_bounded(&mut self, tx: PeerUndoTransaction) {
        if self.undo_stack.len() >= self.max_history {
            let drop_count = self.undo_stack.len() + 1 - self.max_history;
            self.undo_stack.drain(0..drop_count);
        }
        self.undo_stack.push(tx);
    }
}

/// The timestamp each register had before a transaction and the one it has now, both restoring the
/// same value.
pub(crate) type Relinks = Vec<(UndoTarget, (Hlc, Hlc))>;

/// Updates the latest record of every target. One pass, as transactions hold up to 100 000 cells.
fn relink(stack: &mut [PeerUndoTransaction], relinks: Relinks) {
    if stack.is_empty() {
        return;
    }
    let mut relinks: CoordHashMap<_, _> = relinks.into_iter().collect();
    for rec in stack.iter_mut().rev().flat_map(|tx| &mut tx.records) {
        if relinks.is_empty() {
            return;
        }
        if let Some((restored, new)) = relinks.remove(&rec.transition.target()) {
            if rec.applied_hlc == Some(restored) {
                rec.applied_hlc = Some(new);
            }
        }
    }
}
