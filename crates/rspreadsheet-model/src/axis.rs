//! Bidirectional `O(1)` axis index (`0..len` <-> `StableId`) and DPI-aware `AxisMetric`.

use std::fmt;
use std::hash::Hash;
use std::sync::{Arc, Mutex, MutexGuard, PoisonError};

use crate::compact_sort::CompactSort;
use crate::hash::CoordHashMap;
use crate::ids::{MAX_PEER_ID, MAX_SEQ, StableAxisId};

/// Error returned when an [`AxisIndex`] allocation exceeds 24-bit peer ID,
/// 40-bit per-peer sequence space, or 32-bit axis length limits.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum AxisError {
    /// `peer_id` exceeds [`MAX_PEER_ID`] (`0xFF_FFFF`).
    PeerIdOutOfRange { peer_id: u32 },
    /// Per-peer 40-bit sequence counter exceeded [`MAX_SEQ`] (`0xFF_FFFF_FFFF`).
    SequenceExhausted { peer_id: u32 },
    /// Requested entry count overflows `u32` axis indexing.
    LengthOverflow { requested: u64 },
}

impl fmt::Display for AxisError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            Self::PeerIdOutOfRange { peer_id } => write!(
                f,
                "peer_id {peer_id:#x} exceeds 24-bit MAX_PEER_ID ({MAX_PEER_ID:#x})"
            ),
            Self::SequenceExhausted { peer_id } => write!(
                f,
                "AxisIndex exhausted 40-bit sequence space for peer_id {peer_id}"
            ),
            Self::LengthOverflow { requested } => {
                write!(f, "AxisIndex length {requested} exceeds u32::MAX")
            }
        }
    }
}

impl std::error::Error for AxisError {}

/// Default data row height at 96 DPI (`30px` per `docs/DESIGN.md` §4.2).
pub const DEFAULT_ROW_HEIGHT_PX: u16 = 30;

/// Minimum interactive row height (`20px` per `docs/DESIGN.md` §4.2).
pub const MIN_ROW_HEIGHT_PX: u16 = 20;

/// Default data column width at 96 DPI (`120px` per `docs/DESIGN.md` §4.2).
pub const DEFAULT_COL_WIDTH_PX: u16 = 120;

/// Minimum interactive column width (`36px` per `docs/DESIGN.md` §4.2).
pub const MIN_COL_WIDTH_PX: u16 = 36;

/// Column header height in Sheet mode (`28px` per `docs/DESIGN.md` §4.2).
pub const SHEET_COL_HEADER_HEIGHT_PX: u16 = 28;

/// Column header height in Table mode (`32px` per `docs/DESIGN.md` §4.2).
pub const TABLE_COL_HEADER_HEIGHT_PX: u16 = 32;

/// Row header width in Sheet mode (`44px` per `docs/DESIGN.md` §4.2).
pub const SHEET_ROW_HEADER_WIDTH_PX: u16 = 44;

/// Row header width in Table mode (`40px` per `docs/DESIGN.md` §4.2).
pub const TABLE_ROW_HEADER_WIDTH_PX: u16 = 40;

/// Tracks row/column pixel dimension, explicit user sizing state, visibility, and outline grouping.
///
/// Entries with `explicitly_sized == false` continue tracking [`AxisIndex::default_size_px`] across
/// DPI or look-mode changes, and an Undo restoring `explicitly_sized == false` returns the entry
/// to the *current* default size.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct AxisMetric {
    pub size_px: u16,
    pub explicitly_sized: bool,
    pub hidden: bool,
    /// Set on a hidden row that stays hidden when the filter lets it through again.
    pub hidden_by_hand: bool,
    /// Set on a row currently hidden because it does not match the active AutoFilter.
    pub hidden_by_filter: bool,
    pub outline_level: u8,
    /// Set on the summary line of a group that is shut; see [`crate::outline`].
    pub collapsed: bool,
}

impl AxisMetric {
    #[inline]
    pub const fn default_for(default_size_px: u16) -> Self {
        Self {
            size_px: default_size_px,
            explicitly_sized: false,
            hidden: false,
            hidden_by_hand: false,
            hidden_by_filter: false,
            outline_level: 0,
            collapsed: false,
        }
    }

    #[inline]
    pub const fn explicit(size_px: u16) -> Self {
        Self {
            size_px,
            explicitly_sized: true,
            hidden: false,
            hidden_by_hand: false,
            hidden_by_filter: false,
            outline_level: 0,
            collapsed: false,
        }
    }

    /// Effective rendered size in pixels (`0` when `hidden == true`).
    #[inline]
    pub const fn effective_size_px(self) -> u16 {
        if self.hidden {
            0
        } else {
            self.size_px
        }
    }

    #[inline]
    const fn is_purely_default(self) -> bool {
        !self.explicitly_sized
            && !self.hidden
            && !self.hidden_by_hand
            && !self.hidden_by_filter
            && self.outline_level == 0
            && !self.collapsed
    }
}

impl Default for AxisMetric {
    fn default() -> Self {
        Self::default_for(DEFAULT_ROW_HEIGHT_PX)
    }
}

/// Bidirectional `O(1)` mapping between visual indices `0..len` and stable axis IDs (`RowId` / `ColId`).
#[derive(Clone, Debug)]
pub struct AxisIndex<Id: Copy + Eq + Hash> {
    order: Vec<Id>,
    pos_of: CoordHashMap<Id, u32>,
    metrics: CoordHashMap<Id, AxisMetric>,
    default_size_px: u16,
    next_seq_by_peer: CoordHashMap<u32, u64>,
    /// Incremented whenever existing visual indices shift (mid-insert, remove, or move).
    /// Pure tail appends (`ensure_len`, `insert_at(len, ...)`) preserve existing indices `0..old_len`
    /// so `DenseNumericRow` fast-path column offsets remain valid without re-indexing.
    layout_epoch: u64,
    /// Incremented on any length, order, default-size, or per-item metric change (used by spatial
    /// indices to skip redundant Fenwick tree rebuilds on cell-only edits).
    metric_epoch: u64,
    shared_order: SharedOrder<Id>,
}

/// Copy of an axis order handed out to everything that has to remember a long stretch of it, with the
/// layout epoch it was taken at.
#[derive(Debug)]
struct SharedOrder<Id>(Mutex<Option<(u64, Arc<[Id]>)>>);

impl<Id> SharedOrder<Id> {
    fn get(&self) -> MutexGuard<'_, Option<(u64, Arc<[Id]>)>> {
        self.0.lock().unwrap_or_else(PoisonError::into_inner)
    }
}

impl<Id> Default for SharedOrder<Id> {
    fn default() -> Self {
        Self(Mutex::new(None))
    }
}

impl<Id> Clone for SharedOrder<Id> {
    fn clone(&self) -> Self {
        Self(Mutex::new(self.get().clone()))
    }
}

impl<Id: Copy + Eq + Hash> PartialEq for AxisIndex<Id> {
    fn eq(&self, other: &Self) -> bool {
        if self.default_size_px != other.default_size_px || self.order != other.order {
            return false;
        }
        self.order
            .iter()
            .all(|&id| self.metric_of(id) == other.metric_of(id))
    }
}

impl<Id: Copy + Eq + Hash> Eq for AxisIndex<Id> {}

impl<Id: Copy + Eq + Hash> AxisIndex<Id> {
    /// Creates an empty axis with the specified default pixel size (`30` for rows, `120` for columns).
    pub fn new(default_size_px: u16) -> Self {
        Self {
            order: Vec::new(),
            pos_of: CoordHashMap::default(),
            metrics: CoordHashMap::default(),
            default_size_px,
            next_seq_by_peer: CoordHashMap::default(),
            layout_epoch: 1,
            metric_epoch: 1,
            shared_order: SharedOrder::default(),
        }
    }

    /// Number of live entries on this axis.
    #[inline]
    pub fn len(&self) -> u32 {
        self.order.len() as u32
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.order.is_empty()
    }

    #[inline]
    pub fn default_size_px(&self) -> u16 {
        self.default_size_px
    }

    /// Updates the axis default size. Every entry with `explicitly_sized == false` automatically
    /// adopts `new_default_px` in `O(1)`.
    #[inline]
    pub fn set_default_size_px(&mut self, new_default_px: u16) {
        if self.default_size_px != new_default_px {
            self.default_size_px = new_default_px;
            self.metric_epoch = self.metric_epoch.wrapping_add(1);
        }
    }

    /// Monotonic counter incremented when any existing ID's visual index shifts.
    #[inline]
    pub fn layout_epoch(&self) -> u64 {
        self.layout_epoch
    }

    /// Monotonic counter incremented when axis length, order, default size, or any entry metric changes.
    #[inline]
    pub fn metric_epoch(&self) -> u64 {
        self.metric_epoch
    }

    /// Returns the stable ID at `visual_idx` in `O(1)`.
    #[inline]
    pub fn id_at(&self, visual_idx: u32) -> Option<Id> {
        self.order.get(visual_idx as usize).copied()
    }

    /// Returns the zero-based visual index of `id` in `O(1)`.
    #[inline]
    pub fn index_of(&self, id: Id) -> Option<u32> {
        self.pos_of.get(&id).copied()
    }

    #[inline]
    pub fn contains(&self, id: Id) -> bool {
        self.pos_of.contains_key(&id)
    }

    /// Slice of all live IDs in visual order `0..len`.
    #[inline]
    pub fn as_slice(&self) -> &[Id] {
        &self.order
    }

    /// The ids up to at least `min_len`, or up to the end, in one allocation that every caller shares
    /// until existing entries move. With `only_known`, nothing unless such a copy already exists.
    pub fn shared_order(&self, min_len: u32, only_known: bool) -> Option<Arc<[Id]>> {
        let mut known = self.shared_order.get();
        if let Some((epoch, order)) = known.as_ref() {
            if *epoch == self.layout_epoch && order.len() >= self.order.len().min(min_len as usize) {
                return Some(Arc::clone(order));
            }
        }
        *known = None;
        if only_known {
            return None;
        }
        let order: Arc<[Id]> = Arc::from(self.order.as_slice());
        *known = Some((self.layout_epoch, Arc::clone(&order)));
        Some(order)
    }

    /// Iterates over `(visual_idx, Id)` in visual order.
    pub fn iter(&self) -> impl Iterator<Item = (u32, Id)> + '_ {
        self.order
            .iter()
            .copied()
            .enumerate()
            .map(|(i, id)| (i as u32, id))
    }

    /// Inserts a known `id` at `visual_idx` (clamped to `0..=len`).
    ///
    /// If `id` already exists in the axis, moves it cleanly to preserve bijection invariance.
    pub fn insert_raw_id(&mut self, visual_idx: u32, id: Id) {
        if self.pos_of.contains_key(&id) {
            let target = if self.order.is_empty() {
                0
            } else {
                visual_idx.min(self.len() - 1)
            };
            self.move_id(id, target);
            return;
        }
        let idx = (visual_idx as usize).min(self.order.len());
        let shifted_existing = idx < self.order.len();
        self.order.insert(idx, id);
        for (pos, &item) in self.order[idx..].iter().enumerate() {
            self.pos_of.insert(item, (idx + pos) as u32);
        }
        if shifted_existing {
            self.layout_epoch = self.layout_epoch.wrapping_add(1);
        }
        self.metric_epoch = self.metric_epoch.wrapping_add(1);
    }

    /// Batch-inserts a slice of known `ids` at `visual_idx` in a single `O(len)` pass (skipping any
    /// IDs already present on the axis to preserve bijection invariance).
    pub fn insert_raw_ids(&mut self, visual_idx: u32, ids: &[Id]) {
        if ids.is_empty() {
            return;
        }
        if ids.len() == 1 {
            self.insert_raw_id(visual_idx, ids[0]);
            return;
        }
        let fresh: Vec<Id> = ids
            .iter()
            .copied()
            .filter(|id| !self.pos_of.contains_key(id))
            .collect();
        if fresh.is_empty() {
            return;
        }
        let idx = (visual_idx as usize).min(self.order.len());
        let shifted_existing = idx < self.order.len();
        self.order.splice(idx..idx, fresh);
        for (pos, &item) in self.order[idx..].iter().enumerate() {
            self.pos_of.insert(item, (idx + pos) as u32);
        }
        if shifted_existing {
            self.layout_epoch = self.layout_epoch.wrapping_add(1);
        }
        self.metric_epoch = self.metric_epoch.wrapping_add(1);
    }

    /// The runs the rows or columns `ids` lie in; ids not on this axis are left out.
    pub fn runs_of(&self, ids: &[Id]) -> Vec<IndexRun> {
        let mut at: Vec<u32> = ids.iter().filter_map(|&id| self.index_of(id)).collect();
        at.compact_sort();
        at.dedup();
        let mut runs: Vec<IndexRun> = Vec::new();
        for i in at {
            match runs.last_mut() {
                Some((_, end)) if *end == i => *end += 1,
                _ => runs.push((i, i + 1)),
            }
        }
        runs
    }

    /// Removes the ids in `runs` in a single pass over the axis.
    pub fn remove_runs(&mut self, runs: &[IndexRun]) {
        let Some(&(first, _)) = runs.first() else {
            return;
        };
        for &(start, end) in runs {
            for id in &self.order[start as usize..end as usize] {
                self.pos_of.remove(id);
                self.metrics.remove(id);
            }
        }
        let mut at = 0u32;
        self.order.retain(|_| {
            at += 1;
            run_at(runs, at - 1).is_none()
        });
        self.reindex_from(first);
    }

    /// Puts `ids` back so that they fill `runs` again: the reverse of [`Self::remove_runs`].
    pub fn insert_runs(&mut self, runs: &[IndexRun], ids: &[Id]) {
        let Some(&(first, _)) = runs.first() else {
            return;
        };
        let first = first.min(self.len());
        let tail = self.order.split_off(first as usize);
        let (mut ids, mut tail) = (ids.iter().copied(), tail.into_iter());
        for &(start, end) in runs {
            let gap = (start as usize).saturating_sub(self.order.len());
            self.order.extend(tail.by_ref().take(gap));
            self.order.extend(ids.by_ref().take((end - start) as usize));
        }
        self.order.extend(tail);
        self.reindex_from(first);
    }

    fn reindex_from(&mut self, first: u32) {
        for (pos, &id) in (first..).zip(&self.order[first as usize..]) {
            self.pos_of.insert(id, pos);
        }
        self.layout_epoch = self.layout_epoch.wrapping_add(1);
        self.metric_epoch = self.metric_epoch.wrapping_add(1);
    }

    /// Removes `id` from the axis, returning its former visual index if it was present.
    pub fn remove_id(&mut self, id: Id) -> Option<u32> {
        let idx = self.pos_of.remove(&id)?;
        let idx_usize = idx as usize;
        self.order.remove(idx_usize);
        self.metrics.remove(&id);
        for (offset, &item) in self.order[idx_usize..].iter().enumerate() {
            self.pos_of.insert(item, (idx_usize + offset) as u32);
        }
        self.layout_epoch = self.layout_epoch.wrapping_add(1);
        self.metric_epoch = self.metric_epoch.wrapping_add(1);
        Some(idx)
    }

    /// Moves an existing `id` to `target_visual_idx` (clamped to `0..len`).
    /// Returns `false` if `id` does not exist on this axis.
    pub fn move_id(&mut self, id: Id, target_visual_idx: u32) -> bool {
        let Some(from_u32) = self.index_of(id) else {
            return false;
        };
        let last = self.len().saturating_sub(1);
        let to_u32 = target_visual_idx.min(last);
        if from_u32 == to_u32 {
            return true;
        }
        let from = from_u32 as usize;
        let to = to_u32 as usize;
        let moved = self.order.remove(from);
        self.order.insert(to, moved);

        let lo = from.min(to);
        let hi = from.max(to);
        for (offset, &item) in self.order[lo..=hi].iter().enumerate() {
            self.pos_of.insert(item, (lo + offset) as u32);
        }
        self.layout_epoch = self.layout_epoch.wrapping_add(1);
        self.metric_epoch = self.metric_epoch.wrapping_add(1);
        true
    }

    /// Hidden rows or columns, in no particular order.
    pub fn hidden(&self) -> impl Iterator<Item = (Id, AxisMetric)> + '_ {
        self.metrics
            .iter()
            .filter(|(id, metric)| metric.hidden && self.pos_of.contains_key(id))
            .map(|(&id, &metric)| (id, metric))
    }

    /// Returns the metric of `id`. Unsized entries automatically reflect [`Self::default_size_px`].
    #[inline]
    pub fn metric_of(&self, id: Id) -> AxisMetric {
        match self.metrics.get(&id) {
            Some(&m) if m.explicitly_sized => m,
            Some(&m) => AxisMetric {
                size_px: self.default_size_px,
                ..m
            },
            None => AxisMetric::default_for(self.default_size_px),
        }
    }

    /// Sets the metric of `id`. Purely default metrics are pruned from the sparse map to save RAM.
    pub fn set_metric(&mut self, id: Id, metric: AxisMetric) {
        if metric.is_purely_default() {
            if self.metrics.remove(&id).is_some() {
                self.metric_epoch = self.metric_epoch.wrapping_add(1);
            }
        } else {
            let normalized = if metric.explicitly_sized {
                metric
            } else {
                AxisMetric {
                    size_px: self.default_size_px,
                    ..metric
                }
            };
            if self.metrics.insert(id, normalized) != Some(normalized) {
                self.metric_epoch = self.metric_epoch.wrapping_add(1);
            }
        }
    }

    /// Resets `id` back to the axis default metric (`explicitly_sized = false, hidden = false, outline_level = 0`).
    #[inline]
    pub fn reset_metric(&mut self, id: Id) {
        if self.metrics.remove(&id).is_some() {
            self.metric_epoch = self.metric_epoch.wrapping_add(1);
        }
    }

    /// Number of entries currently holding non-default metrics.
    #[inline]
    pub fn custom_metric_count(&self) -> usize {
        self.metrics.len()
    }

    /// Iterates over all IDs currently holding non-default metrics (in arbitrary order).
    #[inline]
    pub fn custom_metric_ids(&self) -> impl Iterator<Item = Id> + '_ {
        self.metrics.keys().copied()
    }
}

impl<Id: StableAxisId> AxisIndex<Id> {
    /// Creates an axis pre-populated with `initial_len` entries owned by `peer_id = 0`.
    pub fn with_len(default_size_px: u16, initial_len: u32) -> Self {
        let mut axis = Self::new(default_size_px);
        axis.ensure_len(initial_len);
        axis
    }

    /// Fallible constructor pre-populating `initial_len` entries owned by `peer_id = 0`.
    pub fn try_with_len(default_size_px: u16, initial_len: u32) -> Result<Self, AxisError> {
        let mut axis = Self::new(default_size_px);
        axis.try_ensure_len(initial_len)?;
        Ok(axis)
    }

    /// Reconstructs an [`AxisIndex`] directly from a known ordered `Vec<Id>` in `O(len)`,
    /// validating uniqueness and advancing per-peer sequence watermarks so future allocations
    /// never collide (used by fast binary codecs such as `RSWB`).
    pub fn try_from_raw_order(default_size_px: u16, order: Vec<Id>) -> Result<Self, AxisError> {
        if order.len() > u32::MAX as usize {
            return Err(AxisError::LengthOverflow {
                requested: order.len() as u64,
            });
        }
        let mut pos_of = CoordHashMap::with_capacity_and_hasher(order.len(), Default::default());
        let mut axis = Self {
            order: Vec::new(),
            pos_of: CoordHashMap::default(),
            metrics: CoordHashMap::default(),
            default_size_px,
            next_seq_by_peer: CoordHashMap::default(),
            layout_epoch: 1,
            metric_epoch: 1,
            shared_order: SharedOrder::default(),
        };
        for (idx, &id) in order.iter().enumerate() {
            if pos_of.insert(id, idx as u32).is_some() {
                return Err(AxisError::LengthOverflow {
                    requested: idx as u64,
                });
            }
            axis.observe_id(id);
        }
        axis.order = order;
        axis.pos_of = pos_of;
        Ok(axis)
    }

    fn try_alloc_next_id(&mut self, peer_id: u32) -> Result<Id, AxisError> {
        if peer_id > MAX_PEER_ID {
            return Err(AxisError::PeerIdOutOfRange { peer_id });
        }
        let entry = self.next_seq_by_peer.entry(peer_id).or_insert(1);
        loop {
            let seq = *entry;
            if seq > MAX_SEQ {
                return Err(AxisError::SequenceExhausted { peer_id });
            }
            *entry = seq + 1;
            let candidate = Id::from_peer_seq(peer_id, seq);
            if !self.pos_of.contains_key(&candidate) {
                return Ok(candidate);
            }
        }
    }

    /// Keeps `id`, which belongs to a deleted row or column, from being given to a new one.
    pub fn reserve_id(&mut self, id: Id) {
        self.observe_id(id);
    }

    fn observe_id(&mut self, id: Id) {
        let p24 = id.peer_id() & MAX_PEER_ID;
        let next = id.seq().saturating_add(1);
        self.next_seq_by_peer
            .entry(p24)
            .and_modify(|cur| {
                if *cur < next {
                    *cur = next;
                }
            })
            .or_insert(next.max(1));
    }

    /// `count` new ids for `peer_id`; on failure none of them is taken.
    fn try_alloc_ids(&mut self, peer_id: u32, count: usize) -> Result<Vec<Id>, AxisError> {
        let prev_watermark = self.next_seq_by_peer.get(&peer_id).copied();
        let mut created = Vec::with_capacity(count);
        for _ in 0..count {
            match self.try_alloc_next_id(peer_id) {
                Ok(id) => created.push(id),
                Err(err) => {
                    match prev_watermark {
                        Some(prev) => {
                            self.next_seq_by_peer.insert(peer_id, prev);
                        }
                        None => {
                            self.next_seq_by_peer.remove(&peer_id);
                        }
                    }
                    return Err(err);
                }
            }
        }
        Ok(created)
    }

    /// Fallibly inserts `count` newly minted IDs for `peer_id` at `visual_idx` (clamped to `0..=len`).
    ///
    /// Rejects `peer_id > MAX_PEER_ID` instead of silently masking high bits into another peer's space,
    /// and rolls back sequence watermarks atomically if the 40-bit sequence space is exhausted.
    pub fn try_insert_at(
        &mut self,
        visual_idx: u32,
        count: u32,
        peer_id: u32,
    ) -> Result<Vec<Id>, AxisError> {
        if peer_id > MAX_PEER_ID {
            return Err(AxisError::PeerIdOutOfRange { peer_id });
        }
        if count == 0 {
            return Ok(Vec::new());
        }
        let total = (self.order.len() as u64).saturating_add(count as u64);
        if total > u32::MAX as u64 {
            return Err(AxisError::LengthOverflow { requested: total });
        }

        let created = self.try_alloc_ids(peer_id, count as usize)?;

        let idx = (visual_idx as usize).min(self.order.len());
        let shifted_existing = idx < self.order.len();
        self.order.splice(idx..idx, created.iter().copied());
        for (offset, &item) in self.order[idx..].iter().enumerate() {
            self.pos_of.insert(item, (idx + offset) as u32);
        }
        if shifted_existing {
            self.layout_epoch = self.layout_epoch.wrapping_add(1);
        }
        self.metric_epoch = self.metric_epoch.wrapping_add(1);
        Ok(created)
    }

    /// [`Self::try_insert_at`] at several places in one pass: the new ids fill `runs`, which count
    /// the ids added before them.
    pub fn try_insert_runs(&mut self, runs: &[IndexRun], peer_id: u32) -> Result<Vec<Id>, AxisError> {
        if peer_id > MAX_PEER_ID {
            return Err(AxisError::PeerIdOutOfRange { peer_id });
        }
        let count: u64 = runs.iter().map(|&(start, end)| u64::from(end - start)).sum();
        let total = (self.order.len() as u64).saturating_add(count);
        if total > u32::MAX as u64 {
            return Err(AxisError::LengthOverflow { requested: total });
        }
        let created = self.try_alloc_ids(peer_id, count as usize)?;
        self.add_runs(runs, &created);
        Ok(created)
    }

    /// Puts new `ids` in so that they fill `runs`. Formulas that point past the end of the axis work
    /// out what happened to it from `layout_epoch`, which counts one step for every place where ids
    /// went in between others.
    pub fn add_runs(&mut self, runs: &[IndexRun], ids: &[Id]) {
        let (len, epoch) = (self.len(), self.layout_epoch);
        let mut added = 0;
        let mut between = 0;
        for &(start, end) in runs {
            between += u64::from(start - added < len);
            added += end - start;
        }
        self.insert_runs(runs, ids);
        self.layout_epoch = epoch.wrapping_add(between);
    }

    /// Inserts `count` newly minted IDs for `peer_id` at `visual_idx` (clamped to `0..=len`).
    ///
    /// # Panics
    /// Panics if `peer_id > MAX_PEER_ID`, sequence space is exhausted, or axis length overflows `u32`.
    /// Prefer [`Self::try_insert_at`] when handling untrusted or network inputs.
    pub fn insert_at(&mut self, visual_idx: u32, count: u32, peer_id: u32) -> Vec<Id> {
        self.try_insert_at(visual_idx, count, peer_id)
            .unwrap_or_else(|e| panic!("{e}"))
    }

    /// Inserts a specific `id` (e.g. from remote CRDT op or snapshot) at `visual_idx` and advances
    /// the local sequence watermark for `id.peer_id()` so future local allocations never collide.
    pub fn insert_with_id(&mut self, visual_idx: u32, id: Id) {
        self.observe_id(id);
        self.insert_raw_id(visual_idx, id);
    }

    /// Fallibly ensures the axis has at least `min_len` entries by appending new IDs for `peer_id = 0`.
    pub fn try_ensure_len(&mut self, min_len: u32) -> Result<(), AxisError> {
        self.try_ensure_len_for_peer(min_len, 0)
    }

    /// Fallibly ensures the axis has at least `min_len` entries by appending new IDs for `peer_id` in `O(delta)`.
    pub fn try_ensure_len_for_peer(&mut self, min_len: u32, peer_id: u32) -> Result<(), AxisError> {
        if peer_id > MAX_PEER_ID {
            return Err(AxisError::PeerIdOutOfRange { peer_id });
        }
        let cur = self.len();
        if min_len <= cur {
            return Ok(());
        }
        let delta = (min_len - cur) as usize;
        let created = self.try_alloc_ids(peer_id, delta)?;
        self.order.reserve(delta);
        self.pos_of.reserve(delta);
        for (offset, id) in created.into_iter().enumerate() {
            let pos = cur + (offset as u32);
            self.order.push(id);
            self.pos_of.insert(id, pos);
        }
        self.metric_epoch = self.metric_epoch.wrapping_add(1);
        Ok(())
    }

    /// Ensures the axis has at least `min_len` entries by appending new IDs for `peer_id = 0` in `O(delta)`.
    pub fn ensure_len(&mut self, min_len: u32) {
        self.try_ensure_len(min_len)
            .unwrap_or_else(|e| panic!("{e}"));
    }
}

/// Neighbouring rows or columns by index: `(start, end)`, without `end`. Lists of runs are sorted and
/// do not touch each other.
pub type IndexRun = (u32, u32);

fn run_at(runs: &[IndexRun], index: u32) -> Option<IndexRun> {
    let run = *runs.get(runs.partition_point(|&(_, end)| end <= index))?;
    (run.0 <= index).then_some(run)
}

/// Index of the row or column `index` after new ones are put in so that they fill `runs`.
pub fn index_after_insert(runs: &[IndexRun], index: u32) -> u32 {
    let mut at = index;
    for &(start, end) in runs {
        if start > at {
            break;
        }
        at += end - start;
    }
    at
}

/// What is left of `first..=last` once `runs` are removed, by the indices before the removal.
pub fn surviving_span(runs: &[IndexRun], first: u32, last: u32) -> Option<(u32, u32)> {
    let first = run_at(runs, first).map_or(first, |(_, end)| end);
    let last = run_at(runs, last).map_or(Some(last), |(start, _)| start.checked_sub(1))?;
    (first <= last).then_some((first, last))
}

/// Index of the row or column `index` after `runs` are removed, and `true`; for a removed one, the
/// index of the next that is left, and `false`.
pub fn index_without_runs(runs: &[IndexRun], index: u32) -> (u32, bool) {
    let before = |&(start, end): &IndexRun| end.min(index).saturating_sub(start);
    let removed: u32 = runs.iter().map(before).sum();
    (index - removed, run_at(runs, index).is_none())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::RowId;

    #[test]
    fn rows_put_in_at_several_places_lie_as_when_put_in_one_place_at_a_time() {
        let runs: [IndexRun; 3] = [(1, 3), (5, 6), (8, 9)];
        let mut together = AxisIndex::<RowId>::with_len(20, 6);
        let mut apart = together.clone();
        let added = together.try_insert_runs(&runs, 4).unwrap();
        for (at, ids) in [(1, &added[..2]), (5, &added[2..3]), (8, &added[3..])] {
            apart.insert_raw_ids(at, ids);
        }
        assert_eq!(together.as_slice(), apart.as_slice());
        assert_eq!(together.layout_epoch(), apart.layout_epoch());
        for (i, &id) in together.as_slice().iter().enumerate() {
            assert_eq!(together.index_of(id), Some(i as u32));
        }
        let moved: Vec<u32> = (0..6).map(|i| index_after_insert(&runs, i)).collect();
        let old = AxisIndex::<RowId>::with_len(20, 6);
        let expected: Vec<u32> = old.as_slice().iter().map(|&id| together.index_of(id).unwrap()).collect();
        assert_eq!(moved, expected);
    }
}
