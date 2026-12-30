//! Formula Abstract Syntax Tree anchored to `StableId` (`RowId` / `ColId` / `SheetId`),
//! boundary-shrinking range witnesses, external sheet resolver trait, iterative AST walkers/drop,
//! and round-trip formula formatter (`DisplayLocale` / `OpenXmlXlfn`).

use std::hash::{Hash, Hasher};
use std::sync::Arc;

use rspreadsheet_locale::{NumberCulture, round_15_significant};
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{
    AxisIndex, CellCoord, CellError, CellValue, ColId, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, RowId,
    SheetId, SheetStore, StableAxisId, TableDef, VisualRect, Workbook, col_index_to_letters,
    excel_names_eq_ignore_case, format_a1, quote_sheet_name,
};
pub use rspreadsheet_model::SheetReferenceResolver;

use crate::functions::is_known_builtin;
use crate::value::split_lambda_param;
use crate::xlfn::{
    is_classic_array_function_name, is_dynamic_array_function_name, is_volatile_function_name,
    openxml_function_prefix,
};

/// Parses a leading `[n]` numeric external workbook index from an unquoted `BoundSheet::External`
/// string (e.g. `"[1]Sheet1"` -> `Some(1)`, `"[9]Sheet1"` -> `Some(9)`, `"[0]Sheet1"` -> `Some(0)`,
/// `"[Book.xlsx]Sheet1"` -> `None`).
pub fn parse_external_workbook_index(raw_sheet: &str) -> Option<u32> {
    let rest = raw_sheet.strip_prefix('[')?;
    let close = rest.find(']')?;
    let digits = &rest[..close];
    if digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    digits.parse::<u32>().ok()
}

/// Scans raw formula text (even if unparseable, such as `=SUM([1]!Bang[Gia])`,
/// `=SUM('[9]Q1-2026'!Bang[Gia])`, `=SUM('[1]Sales (2026)'!Bang[Gia])`, or
/// `=SUM('[Book.xlsx]Sheet1'!Bang[Gia])`) outside double-quoted string literals and returns every
/// external workbook index referenced before `!` (reporting `0` for non-numeric `[Book.xlsx]`
/// references, matching [`ExprAst::invalid_external_workbook_index`]).
pub fn scan_raw_external_workbook_indices(formula: &str) -> Vec<u32> {
    let mut out = Vec::new();
    let bytes = formula.as_bytes();
    let mut i = 0usize;
    let mut in_double = false;
    while i < bytes.len() {
        let b = bytes[i];
        if b == b'"' {
            if in_double && i + 1 < bytes.len() && bytes[i + 1] == b'"' {
                i += 2;
                continue;
            }
            in_double = !in_double;
            i += 1;
            continue;
        }
        if in_double {
            i += 1;
            continue;
        }

        // Single-quoted external sheet prefix `'...'!` (supports escaped `''` and characters such
        // as `-`, `(`, `)`, spaces, or non-numeric `[Book.xlsx]` inside quotes).
        if b == b'\'' {
            let content_start = i + 1;
            let mut j = content_start;
            let mut closed_at = None;
            while j < bytes.len() {
                if bytes[j] == b'\'' {
                    if j + 1 < bytes.len() && bytes[j + 1] == b'\'' {
                        j += 2;
                        continue;
                    }
                    closed_at = Some(j);
                    j += 1;
                    break;
                }
                j += 1;
            }
            if let Some(end_q) = closed_at {
                if j < bytes.len() && bytes[j] == b'!' {
                    let inner = &formula[content_start..end_q];
                    if let Some(open) = inner.find('[') {
                        let after_open = &inner[open + 1..];
                        if let Some(close) = after_open.find(']') {
                            let inside = &after_open[..close];
                            if !inside.is_empty() && inside.bytes().all(|c| c.is_ascii_digit()) {
                                out.push(inside.parse::<u32>().unwrap_or(0));
                            } else if !inside.is_empty() {
                                out.push(0);
                            }
                        }
                    }
                    i = j + 1;
                    continue;
                }
            }
            i = j;
            continue;
        }

        // Unquoted `[n]...` or `[Book.xlsx]...` immediately preceding `!`.
        if b == b'[' {
            let start = i + 1;
            let mut j = start;
            while j < bytes.len() && bytes[j] != b']' && bytes[j] != b'[' {
                j += 1;
            }
            if j > start && j < bytes.len() && bytes[j] == b']' {
                let mut k = j + 1;
                let mut found_bang = false;
                while k < bytes.len() {
                    match bytes[k] {
                        b'!' => {
                            found_bang = true;
                            break;
                        }
                        b'"' | b'\'' | b'(' | b')' | b',' | b';' | b'+' | b'-' | b'*' | b'/'
                        | b'=' | b'<' | b'>' | b'^' | b'&' | b'[' | b']' => break,
                        _ => k += 1,
                    }
                }
                if found_bang {
                    let inside = &formula[start..j];
                    if inside.bytes().all(|c| c.is_ascii_digit()) {
                        out.push(inside.parse::<u32>().unwrap_or(0));
                    } else {
                        out.push(0);
                    }
                }
                i = j + 1;
                continue;
            }
        }
        i += 1;
    }
    out
}

/// The stack of a walk that starts at `root`, with room for what an ordinary formula puts on it:
/// binding one walks it many times.
pub(crate) fn walk_from<T>(root: T) -> Vec<T> {
    let mut stack = Vec::with_capacity(8);
    stack.push(root);
    stack
}

/// Heap-boxed state for [`BoundAxis::PendingTail`] so [`BoundAxis`] stays compact (`16 B`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct PendingTailAxis<Id> {
    pub visual_idx: u32,
    pub anchor_before: Option<(Id, u32)>,
    pub base_p0_seq: u64,
    pub base_epoch: u64,
    pub base_live_p0: u32,
    pub base_other_dead: u32,
    pub absolute: bool,
}

/// Axis coordinate bound to a stable `RowId` or `ColId` so concurrent row/column
/// insertions, deletions, and moves automatically shift A1 addresses without string rewriting.
#[derive(Clone, PartialEq, Eq, Hash, Debug)]
pub enum BoundAxis<Id> {
    /// Anchored directly to a live `StableId` on the target worksheet's axis.
    Live { id: Id, absolute: bool },
    /// Coordinate beyond the target worksheet's currently materialized sparse axis tail
    /// at immutable `parse_and_bind(&Workbook)` time. Boxed so [`BoundAxis`] stays `16 B`.
    PendingTail(Box<PendingTailAxis<Id>>),
    /// Full-column (`D:D`) or full-row (`5:5`) wildcard on the orthogonal axis.
    WholeAxis,
    /// Deleted row/column target (`#REF!`).
    Deleted,
}

fn max_peer0_seq<Id: StableAxisId>(axis: &AxisIndex<Id>) -> u64 {
    let mut max_seq = 0u64;
    for &id in axis.as_slice() {
        if id.peer_id() == 0 {
            let s = id.seq();
            if s > max_seq {
                max_seq = s;
            }
        }
    }
    max_seq
}

fn count_live_peer0_up_to<Id: StableAxisId>(axis: &AxisIndex<Id>, max_seq: u64) -> u32 {
    let mut cnt = 0u32;
    for &id in axis.as_slice() {
        if id.peer_id() == 0 && id.seq() <= max_seq {
            cnt += 1;
        }
    }
    cnt
}

/// Returns `(max_minted_peer0_seq, total_dead_other_peers, completely_dead_other_peers)` on `axis`.
/// Fast `O(len)` zero-allocation scan when `layout_epoch <= 1` (no removals/mid-inserts yet).
fn probe_minted_watermarks<Id: StableAxisId>(axis: &AxisIndex<Id>) -> (u64, u32, u64) {
    if axis.layout_epoch() <= 1 {
        return (max_peer0_seq(axis), 0, 0);
    }
    let mut probe = axis.clone();
    let max_p0 = match probe.try_insert_at(probe.len(), 1, 0) {
        Ok(ids) => ids[0].seq().saturating_sub(1),
        Err(_) => max_peer0_seq(axis),
    };

    let mut live_by_peer: Vec<(u32, u64)> = Vec::new();
    for &id in axis.as_slice() {
        let p = id.peer_id();
        if p != 0 {
            if let Some(entry) = live_by_peer.iter_mut().find(|(ep, _)| *ep == p) {
                entry.1 += 1;
            } else {
                live_by_peer.push((p, 1));
            }
        }
    }
    for cand in 1..=16u32 {
        if !live_by_peer.iter().any(|(ep, _)| *ep == cand) {
            live_by_peer.push((cand, 0));
        }
    }

    let mut total_other_dead = 0u64;
    let mut completely_dead_other = 0u64;
    for (p, live_cnt) in live_by_peer {
        if let Ok(ids) = probe.try_insert_at(probe.len(), 1, p) {
            let minted = ids[0].seq().saturating_sub(1);
            if minted > 0 {
                let dead = minted.saturating_sub(live_cnt);
                total_other_dead = total_other_dead.saturating_add(dead);
                if live_cnt == 0 {
                    completely_dead_other += 1;
                }
            }
        }
    }
    (
        max_p0,
        u32::try_from(total_other_dead).unwrap_or(u32::MAX),
        completely_dead_other,
    )
}

fn resolve_pending_tail_prefix<Id: StableAxisId>(
    ax: &AxisIndex<Id>,
    anchor_before: Option<(Id, u32)>,
    base_p0_seq: u64,
) -> (i64, usize, i64) {
    match anchor_before {
        Some((anchor_id, old_idx)) => {
            let old_len = (old_idx as i64) + 1;
            if let Some(new_idx) = ax.index_of(anchor_id) {
                (
                    (new_idx as i64) - (old_idx as i64),
                    (new_idx + 1) as usize,
                    old_len,
                )
            } else {
                // Anchor itself was deleted; locate end of surviving prefix (`peer_id == 0 && seq <= base_p0_seq`).
                let slice = ax.as_slice();
                let mut last_prefix_pos: Option<usize> = None;
                for (pos, &id) in slice.iter().enumerate() {
                    if id.peer_id() == 0 && id.seq() <= base_p0_seq {
                        last_prefix_pos = Some(pos);
                    }
                }
                let cur_prefix_end = last_prefix_pos.map_or(0, |p| p + 1);
                (
                    (cur_prefix_end as i64) - old_len,
                    cur_prefix_end,
                    old_len,
                )
            }
        }
        None => (0i64, 0usize, 0i64),
    }
}

impl<Id: StableAxisId> BoundAxis<Id> {
    /// Binds `visual_idx` against `axis` (if available) within `max_limit`.
    pub fn bind_on_axis(
        axis: Option<&AxisIndex<Id>>,
        visual_idx: u32,
        absolute: bool,
        max_limit: u32,
    ) -> Self {
        if visual_idx >= max_limit {
            return Self::Deleted;
        }
        match axis {
            Some(ax) => {
                if let Some(id) = ax.id_at(visual_idx) {
                    Self::Live { id, absolute }
                } else {
                    let anchor_before = if ax.is_empty() {
                        None
                    } else {
                        let last_idx = ax.len() - 1;
                        ax.id_at(last_idx).map(|id| (id, last_idx))
                    };
                    let (base_p0_seq, base_other_dead, _) = probe_minted_watermarks(ax);
                    let base_epoch = ax.layout_epoch();
                    let base_live_p0 = count_live_peer0_up_to(ax, base_p0_seq);
                    Self::PendingTail(Box::new(PendingTailAxis {
                        visual_idx,
                        anchor_before,
                        base_p0_seq,
                        base_epoch,
                        base_live_p0,
                        base_other_dead,
                        absolute,
                    }))
                }
            }
            None => Self::PendingTail(Box::new(PendingTailAxis {
                visual_idx,
                anchor_before: None,
                base_p0_seq: 0,
                base_epoch: 1,
                base_live_p0: 0,
                base_other_dead: 0,
                absolute,
            })),
        }
    }

    /// Convenience constructor for [`Self::PendingTail`].
    #[inline]
    pub fn pending_tail(
        visual_idx: u32,
        anchor_before: Option<(Id, u32)>,
        base_p0_seq: u64,
        base_epoch: u64,
        base_live_p0: u32,
        base_other_dead: u32,
        absolute: bool,
    ) -> Self {
        Self::PendingTail(Box::new(PendingTailAxis {
            visual_idx,
            anchor_before,
            base_p0_seq,
            base_epoch,
            base_live_p0,
            base_other_dead,
            absolute,
        }))
    }

    /// For a `PendingTail`, returns the current visual index where the post-capture tail begins on `ax`.
    fn pending_tail_start(&self, ax: &AxisIndex<Id>) -> Option<u32> {
        match self {
            Self::PendingTail(pt) => {
                let (_, tail_start, _) =
                    resolve_pending_tail_prefix(ax, pt.anchor_before, pt.base_p0_seq);
                u32::try_from(tail_start).ok()
            }
            _ => None,
        }
    }

    fn resolve_pending_with_policy(
        &self,
        ax: &AxisIndex<Id>,
        max_limit: u32,
        policy: DeletedTargetPolicy,
    ) -> Option<u32> {
        let Self::PendingTail(pt) = self else {
            return None;
        };
        let PendingTailAxis {
            visual_idx,
            anchor_before,
            base_p0_seq,
            base_epoch,
            base_live_p0,
            base_other_dead,
            ..
        } = **pt;
        let (prefix_delta, tail_start, old_prefix_len) =
            resolve_pending_tail_prefix(ax, anchor_before, base_p0_seq);
        let mut target = (visual_idx as i64) + prefix_delta;
        let slice = ax.as_slice();
        if tail_start <= slice.len() {
            let tail = &slice[tail_start..];
            target = adjust_pending_tail_over_slice(
                ax,
                tail,
                tail_start,
                old_prefix_len,
                base_p0_seq,
                base_epoch,
                base_live_p0,
                base_other_dead,
                visual_idx as i64,
                target,
                policy,
            )?;
        }
        if target < 0 || target >= max_limit as i64 {
            None
        } else {
            Some(target as u32)
        }
    }

    /// Resolves this bound axis coordinate to `(visual_idx, absolute)` against `axis`.
    /// Returns `None` if deleted or out of Excel bounds.
    pub fn resolve_index(&self, axis: Option<&AxisIndex<Id>>, max_limit: u32) -> Option<(u32, bool)> {
        match self {
            &Self::Live { id, absolute } => {
                let ax = axis?;
                let idx = ax.index_of(id)?;
                if idx < max_limit {
                    Some((idx, absolute))
                } else {
                    None
                }
            }
            Self::PendingTail(pt) => {
                let visual_idx = pt.visual_idx;
                let absolute = pt.absolute;
                let Some(ax) = axis else {
                    return (visual_idx < max_limit).then_some((visual_idx, absolute));
                };
                let resolved = self.resolve_pending_with_policy(
                    ax,
                    max_limit,
                    DeletedTargetPolicy::StrictNone,
                )?;
                Some((resolved, absolute))
            }
            Self::WholeAxis | Self::Deleted => None,
        }
    }

    /// Upgrades `PendingTail` to `Live` if `axis` now covers the resolved visual index,
    /// or refreshes `PendingTail` checkpoint (`visual_idx`, `anchor_before`, `base_p0_seq`)
    /// if the axis grew partially toward `visual_idx`.
    pub fn try_upgrade_in_place(&mut self, axis: &AxisIndex<Id>, max_limit: u32) {
        if matches!(self, Self::PendingTail(_)) {
            if let Some((idx, absolute)) = self.resolve_index(Some(axis), max_limit) {
                if let Some(id) = axis.id_at(idx) {
                    *self = Self::Live { id, absolute };
                } else {
                    *self = Self::bind_on_axis(Some(axis), idx, absolute, max_limit);
                }
            } else {
                *self = Self::Deleted;
            }
        }
    }

    #[inline]
    pub fn absolute_flag(&self) -> bool {
        match self {
            Self::Live { absolute, .. } => *absolute,
            Self::PendingTail(pt) => pt.absolute,
            Self::WholeAxis | Self::Deleted => false,
        }
    }

    #[inline]
    pub const fn is_whole_axis(&self) -> bool {
        matches!(self, Self::WholeAxis)
    }

    #[inline]
    pub const fn is_deleted(&self) -> bool {
        matches!(self, Self::Deleted)
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum DeletedTargetPolicy {
    StrictNone,
    ShrinkForward,
    ShrinkBackward,
}

fn apply_deleted_gap_policy(
    gap_first_orig: i64,
    gap_last_orig: i64,
    cur_orig: &mut i64,
    target: &mut i64,
    policy: DeletedTargetPolicy,
) -> bool {
    if *cur_orig >= gap_first_orig && *cur_orig <= gap_last_orig {
        match policy {
            DeletedTargetPolicy::StrictNone => return false,
            DeletedTargetPolicy::ShrinkForward => {
                let new_orig = gap_last_orig + 1;
                *target += new_orig - *cur_orig;
                *cur_orig = new_orig;
            }
            DeletedTargetPolicy::ShrinkBackward => {
                let new_orig = gap_first_orig - 1;
                if new_orig < 0 {
                    return false;
                }
                *target -= *cur_orig - new_orig;
                *cur_orig = new_orig;
                return true;
            }
        }
    }
    if gap_first_orig < *cur_orig {
        let deleted_before = (gap_last_orig.min(*cur_orig - 1) - gap_first_orig + 1).max(0);
        *target -= deleted_before;
    }
    true
}

/// Scans `tail` (`&ax.as_slice()[tail_start..]`) to distinguish natural `ensure_len` tail expansions
/// (`peer_id == 0`, monotonically increasing `seq > base_p0_seq`) from explicit mid-insertions
/// (`insert_rows_at` / `insert_cols_at`, including `peer_id == 0` mid-insertions that were later
/// deleted!) and natural-row deletions (both interior gaps and trailing deletions of newly
/// materialized natural rows).
///
/// Returns `None` under [`DeletedTargetPolicy::StrictNone`] if `orig_visual_idx` itself was
/// materialized by `ensure_len` and then deleted.
#[allow(clippy::too_many_arguments)]
fn adjust_pending_tail_over_slice<Id: StableAxisId>(
    ax: &AxisIndex<Id>,
    tail: &[Id],
    tail_start: usize,
    old_prefix_len: i64,
    base_p0_seq: u64,
    base_epoch: u64,
    base_live_p0: u32,
    base_other_dead: u32,
    orig_visual_idx: i64,
    initial_target: i64,
    policy: DeletedTargetPolicy,
) -> Option<i64> {
    let mut target = initial_target;

    // Fast path: if `layout_epoch` has not changed since capture, zero deletions and zero
    // mid-insertions have occurred anywhere on `ax` (only pure tail appends!).
    if ax.layout_epoch() == base_epoch {
        for (offset, &id) in tail.iter().enumerate() {
            let is_nat = id.peer_id() == 0 && id.seq() > base_p0_seq;
            if !is_nat {
                let cur_idx = (tail_start + offset) as i64;
                if cur_idx <= target {
                    target += 1;
                }
            }
        }
        return Some(target);
    }

    // Fast check: are all `peer_id == 0 && seq > base_p0_seq` entries in `tail` strictly ascending?
    let mut prev_p0 = base_p0_seq;
    let mut p0_strictly_ascending = true;
    for &id in tail {
        if id.peer_id() == 0 && id.seq() > base_p0_seq {
            if id.seq() <= prev_p0 {
                p0_strictly_ascending = false;
                break;
            }
            prev_p0 = id.seq();
        }
    }

    // Only allocate a suffix-min buffer in the rare case where `insert_at(..., peer_id = 0)` spliced
    // higher-seq `peer_id == 0` IDs ahead of lower-seq `ensure_len` IDs.
    let suffix_min_p0: Vec<u64> = if p0_strictly_ascending {
        Vec::new()
    } else {
        let mut smin = vec![u64::MAX; tail.len()];
        let mut running = u64::MAX;
        for (i, &id) in tail.iter().enumerate().rev() {
            if id.peer_id() == 0 && id.seq() > base_p0_seq && id.seq() < running {
                running = id.seq();
            }
            smin[i] = running;
        }
        smin
    };

    // Collect contiguous sequence runs in `(base_p0_seq + 1)..=max_minted` that are NO LONGER alive
    // anywhere on `ax` (note: an ID alive in `prefix` via `insert_rows_at(2, 1, 0)` is NOT dead!).
    let (max_minted, cur_other_dead, completely_dead_other) = probe_minted_watermarks(ax);
    let mut dead_runs: Vec<(u64, u64)> = Vec::new();
    let mut dead_new_p0_count = 0u64;
    if max_minted > base_p0_seq {
        let mut run_start: Option<u64> = None;
        for s in (base_p0_seq + 1)..=max_minted {
            if !ax.contains(Id::from_peer_seq(0, s)) {
                dead_new_p0_count += 1;
                if run_start.is_none() {
                    run_start = Some(s);
                }
            } else if let Some(lo) = run_start.take() {
                dead_runs.push((lo, s - 1));
            }
        }
        if let Some(lo) = run_start {
            dead_runs.push((lo, max_minted));
        }
    }

    // Distinguish dead IDs minted by `ensure_len` (`+0` layout_epoch to mint, `+1` to delete)
    // from dead IDs minted by `insert_at(idx < len, count, 0)`:
    // (A) Dead siblings of a partially-surviving `LiveMid` batch (`insert_rows_at(2, 2, 0)` + `remove_row_at(2)`),
    //     whose `+1` batch `layout_epoch` is already carried by the surviving `LiveMid` row(s); AND
    // (B) Completely-deleted `insert_at` batches (`+1` batch `layout_epoch` + `+1` per deleted row),
    //     accounting accurately for multi-row single batches AND multiple 1-row batches merged into one dead run!
    if !dead_runs.is_empty() {
        let full_slice = ax.as_slice();
        let mut cur_live_old_p0 = 0u64;
        let mut cur_other_peers = 0u64;
        let mut prev_old_seq = 0u64;
        let mut old_move_inversions = 0u64;

        let mut live_p0_mid_runs = 0u64;
        let mut in_p0_mid_run = false;
        let mut prev_p0_mid_seq = 0u64;

        let mut other_peer_runs = 0u64;
        let mut in_other_run = false;
        let mut prev_other_peer = 0u32;
        let mut prev_other_seq = 0u64;

        let mut live_mid_seqs: Vec<u64> = Vec::new();
        let mut live_nat_seqs: Vec<u64> = Vec::new();

        for (pos, &id) in full_slice.iter().enumerate() {
            if id.peer_id() == 0 {
                in_other_run = false;
                if id.seq() <= base_p0_seq {
                    cur_live_old_p0 += 1;
                    if id.seq() < prev_old_seq {
                        old_move_inversions += 1;
                    } else {
                        prev_old_seq = id.seq();
                    }
                    in_p0_mid_run = false;
                } else {
                    let is_mid = if pos < tail_start {
                        true
                    } else {
                        let off = pos - tail_start;
                        !p0_strictly_ascending && id.seq() > suffix_min_p0[off]
                    };
                    if is_mid {
                        live_mid_seqs.push(id.seq());
                        if !in_p0_mid_run || id.seq() <= prev_p0_mid_seq {
                            live_p0_mid_runs += 1;
                            in_p0_mid_run = true;
                        }
                        prev_p0_mid_seq = id.seq();
                    } else {
                        live_nat_seqs.push(id.seq());
                        in_p0_mid_run = false;
                    }
                }
            } else {
                in_p0_mid_run = false;
                cur_other_peers += 1;
                if !in_other_run
                    || id.peer_id() != prev_other_peer
                    || id.seq() <= prev_other_seq
                {
                    other_peer_runs += 1;
                    in_other_run = true;
                }
                prev_other_peer = id.peer_id();
                prev_other_seq = id.seq();
            }
        }

        live_mid_seqs.compact_sort();

        // Step A: Any dead run adjacent in sequence space to a surviving `LiveMid` ID belongs to
        // that surviving `insert_at(..., count >= 2, 0)` batch (unless it borders a surviving
        // `LiveNat` tail on the left, which came from a prior `ensure_len` tail deletion).
        if !live_mid_seqs.is_empty() {
            dead_runs.retain(|&(lo, hi)| {
                let follows_live_mid =
                    lo > base_p0_seq + 1 && live_mid_seqs.binary_search(&(lo - 1)).is_ok();
                let precedes_live_mid = live_mid_seqs.binary_search(&(hi + 1)).is_ok()
                    && (lo == base_p0_seq + 1 || live_nat_seqs.binary_search(&(lo - 1)).is_err());
                !(follows_live_mid || precedes_live_mid)
            });
        }

        // Step B: Strip completely-deleted `insert_at(..., 0)` batches using exact `layout_epoch` accounting.
        if !dead_runs.is_empty() {
            let base_other_peers =
                (old_prefix_len.max(0) as u64).saturating_sub(base_live_p0 as u64);
            let deleted_old_p0 = (base_live_p0 as u64).saturating_sub(cur_live_old_p0);
            let new_other_dead = (cur_other_dead as u64).saturating_sub(base_other_dead as u64);
            let deleted_other_fallback = base_other_peers.saturating_sub(cur_other_peers);
            let total_other_deletes = new_other_dead.max(deleted_other_fallback);

            let min_delete_epochs = deleted_old_p0
                .saturating_add(dead_new_p0_count)
                .saturating_add(total_other_deletes);

            let new_other_live = cur_other_peers.saturating_sub(base_other_peers);
            let live_other_batches = if new_other_live > 0 {
                other_peer_runs.min(new_other_live).max(1)
            } else {
                0
            };
            let dead_other_batches = if base_other_dead == 0 && new_other_dead > 0 {
                completely_dead_other
            } else {
                0
            };

            let explained_non_del = live_p0_mid_runs
                .saturating_add(live_other_batches)
                .saturating_add(dead_other_batches)
                .saturating_add(old_move_inversions);
            let epoch_delta = ax.layout_epoch().wrapping_sub(base_epoch);
            let mut rem_batches = epoch_delta
                .saturating_sub(min_delete_epochs)
                .saturating_sub(explained_non_del) as usize;

            if rem_batches > 0 {
                let first_nat_seq = live_nat_seqs.first().copied();
                let last_nat_seq = live_nat_seqs.last().copied();
                match (first_nat_seq, last_nat_seq) {
                    (Some(f_nat), Some(l_nat)) => {
                        // 1. Pre-natural dead runs (`hi < f_nat`) were minted before `ensure_len`!
                        //    A run of length `L` absorbs `min(rem_batches, L)` mid-insert batches.
                        while rem_batches > 0
                            && dead_runs.first().is_some_and(|&(_, hi)| hi < f_nat)
                        {
                            let (lo, hi) = dead_runs.remove(0);
                            let run_len = ((hi - lo + 1) as usize).max(1);
                            rem_batches = rem_batches.saturating_sub(run_len);
                        }
                        // 2. Post-natural dead runs (`lo > l_nat`) absorb any remaining mid-insert batches.
                        while rem_batches > 0
                            && dead_runs.last().is_some_and(|&(lo, _)| lo > l_nat)
                        {
                            let (lo, hi) = dead_runs.pop().unwrap();
                            let run_len = ((hi - lo + 1) as usize).max(1);
                            rem_batches = rem_batches.saturating_sub(run_len);
                        }
                        // 3. Interior dead runs between `ensure_len` waves (`f_nat < lo && hi < l_nat`).
                        while rem_batches > 0 && !dead_runs.is_empty() {
                            let (lo, hi) = dead_runs.pop().unwrap();
                            let run_len = ((hi - lo + 1) as usize).max(1);
                            rem_batches = rem_batches.saturating_sub(run_len);
                        }
                    }
                    _ => {
                        while rem_batches > 0 && !dead_runs.is_empty() {
                            let (lo, hi) = dead_runs.pop().unwrap();
                            let run_len = ((hi - lo + 1) as usize).max(1);
                            rem_batches = rem_batches.saturating_sub(run_len);
                        }
                    }
                }
            }
        }
    }

    let mut cur_orig = orig_visual_idx;
    let mut nat_pos = old_prefix_len;
    let mut run_idx = 0usize;

    for (offset, &id) in tail.iter().enumerate() {
        let cur_idx = (tail_start + offset) as i64;
        let is_natural = if id.peer_id() == 0 && id.seq() > base_p0_seq {
            if p0_strictly_ascending {
                true
            } else {
                id.seq() <= suffix_min_p0[offset]
            }
        } else {
            false
        };

        if is_natural {
            let s = id.seq();
            while run_idx < dead_runs.len() && dead_runs[run_idx].1 < s {
                let (lo, hi) = dead_runs[run_idx];
                let len = (hi - lo + 1) as i64;
                let gap_first_orig = nat_pos;
                let gap_last_orig = nat_pos + len - 1;
                if !apply_deleted_gap_policy(
                    gap_first_orig,
                    gap_last_orig,
                    &mut cur_orig,
                    &mut target,
                    policy,
                ) {
                    return None;
                }
                nat_pos += len;
                run_idx += 1;
            }
            nat_pos += 1;
        } else {
            // Explicit row/column insertion (`insert_rows_at` / `insert_cols_at`)!
            if cur_idx <= target {
                target += 1;
            }
        }
    }

    // Apply any remaining trailing deleted natural `ensure_len` runs.
    while run_idx < dead_runs.len() {
        let (lo, hi) = dead_runs[run_idx];
        let len = (hi - lo + 1) as i64;
        let gap_first_orig = nat_pos;
        let gap_last_orig = nat_pos + len - 1;
        if !apply_deleted_gap_policy(
            gap_first_orig,
            gap_last_orig,
            &mut cur_orig,
            &mut target,
            policy,
        ) {
            return None;
        }
        nat_pos += len;
        run_idx += 1;
    }

    Some(target)
}

/// Retains the exact `StableId` span for materialized range coordinates via shared `Arc<[Id]>`
/// (one copy of the axis for all the long ranges on it, see [`AxisIndex::shared_order`]),
/// so deleting boundary rows or columns directly on `SheetStore` (whether 80 rows or 2,500+ rows
/// on `> 4,096`-row spans!) shrinks `A101:A5100 -> A36:A2900` and `A1:A5000 -> A1:A2870`
/// without ever expanding outward past the original range boundaries, turning into `#REF!`
/// only when the entire span is deleted.
#[derive(Clone, Debug)]
pub struct AxisSpanWitness<Id> {
    order: Arc<[Id]>,
    /// The span within `order`, without its end.
    span: (u32, u32),
    captured_epoch: u64,
}

impl<Id> Default for AxisSpanWitness<Id> {
    fn default() -> Self {
        Self {
            order: Arc::from([]),
            span: (0, 0),
            captured_epoch: 0,
        }
    }
}

impl<Id> PartialEq for AxisSpanWitness<Id> {
    #[inline]
    fn eq(&self, _other: &Self) -> bool {
        true
    }
}

impl<Id> Eq for AxisSpanWitness<Id> {}

impl<Id> Hash for AxisSpanWitness<Id> {
    #[inline]
    fn hash<H: Hasher>(&self, _state: &mut H) {}
}

impl<Id: StableAxisId> AxisSpanWitness<Id> {
    /// Legacy window constant preserved for API compatibility.
    pub const CAP: usize = 2048;
    /// Spans up to this many entries always get a copy of their own.
    const SHORT: u32 = 64;

    /// Captures all materialized `StableId`s across `[idx1.min(idx2) ..= idx1.max(idx2)]`.
    pub fn capture(axis: Option<&AxisIndex<Id>>, idx1: u32, idx2: u32) -> Self {
        let Some(ax) = axis else {
            return Self::default();
        };
        if ax.is_empty() {
            return Self::default();
        }
        let lo = idx1.min(idx2);
        let hi = idx1.max(idx2);
        if lo >= ax.len() {
            return Self::default();
        }
        let clamped_hi = hi.min(ax.len() - 1);
        let len = clamped_hi - lo + 1;
        // A shared copy lives as long as any range that uses it, so a range much shorter than the
        // axis takes one only if it is there already.
        let shared = (len > Self::SHORT)
            .then(|| ax.shared_order(clamped_hi + 1, len < ax.len() / 4))
            .flatten();
        let (order, span) = match shared {
            Some(order) => (order, (lo, clamped_hi + 1)),
            None => (Arc::from(&ax.as_slice()[lo as usize..=clamped_hi as usize]), (0, len)),
        };
        Self {
            order,
            span,
            captured_epoch: ax.layout_epoch(),
        }
    }

    /// Returns `true` in `O(1)` if this witness already reflects `ax` across `[idx1..=idx2]`
    /// with no intervening layout mutations or newly materialized span entries.
    #[inline]
    pub fn is_up_to_date(&self, ax: &AxisIndex<Id>, idx1: u32, idx2: u32) -> bool {
        if self.captured_epoch != ax.layout_epoch() {
            return false;
        }
        if ax.is_empty() {
            return self.is_empty();
        }
        let lo = idx1.min(idx2);
        let hi = idx1.max(idx2);
        if lo >= ax.len() {
            return self.is_empty();
        }
        let clamped_hi = hi.min(ax.len() - 1);
        self.span.1 - self.span.0 == clamped_hi - lo + 1
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.span.0 == self.span.1
    }

    fn ids(&self) -> &[Id] {
        &self.order[self.span.0 as usize..self.span.1 as usize]
    }

    fn min_max_alive(&self, ax: &AxisIndex<Id>) -> Option<(u32, u32)> {
        let mut min_v = u32::MAX;
        let mut max_v = 0u32;
        let mut any_alive = false;

        for &id in self.ids() {
            if let Some(v) = ax.index_of(id) {
                min_v = min_v.min(v);
                max_v = max_v.max(v);
                any_alive = true;
            }
        }
        if any_alive {
            Some((min_v, max_v))
        } else {
            None
        }
    }
}

/// Resolves a range endpoint pair `(a1, a2)` against `axis`, automatically shrinking deleted
/// boundary endpoints via `witness` (and unmaterialized `PendingTail` spans!) when surviving interior
/// cells remain (Excel range-shrinking rule, supporting both forward `A2:A5` and reversed `A5:A2` ranges).
pub fn resolve_range_axis_pair<Id: StableAxisId>(
    a1: &BoundAxis<Id>,
    a2: &BoundAxis<Id>,
    witness: &AxisSpanWitness<Id>,
    axis: Option<&AxisIndex<Id>>,
    max_limit: u32,
) -> Option<((u32, bool), (u32, bool))> {
    if a1.is_deleted() || a2.is_deleted() || a1.is_whole_axis() || a2.is_whole_axis() {
        return None;
    }
    let r1 = a1.resolve_index(axis, max_limit);
    let r2 = a2.resolve_index(axis, max_limit);
    match (r1, r2) {
        (Some(p1), Some(p2)) => Some((p1, p2)),
        (None, Some((v2, abs2))) => {
            let ax = axis?;
            let mut min_opt: Option<u32> = None;
            let mut max_opt: Option<u32> = None;
            let mut extend = |lo_cand: u32, hi_cand: u32| {
                min_opt = Some(min_opt.map_or(lo_cand, |m| m.min(lo_cand)));
                max_opt = Some(max_opt.map_or(hi_cand, |m| m.max(hi_cand)));
            };
            if let Some((w_min, w_max)) = witness.min_max_alive(ax) {
                extend(w_min, w_max);
            }
            match (a1, a2) {
                (BoundAxis::Live { .. }, BoundAxis::PendingTail(_)) => {
                    if let Some(t_start) = a2.pending_tail_start(ax) {
                        if t_start <= v2 {
                            extend(t_start, v2);
                        }
                    }
                }
                (BoundAxis::PendingTail(pt1), BoundAxis::PendingTail(pt2)) => {
                    let orig1 = pt1.visual_idx;
                    let orig2 = pt2.visual_idx;
                    if orig1 <= orig2 {
                        if let Some(fwd) = a1.resolve_pending_with_policy(
                            ax,
                            max_limit,
                            DeletedTargetPolicy::ShrinkForward,
                        ) {
                            if fwd <= v2 {
                                extend(fwd, v2);
                            }
                        }
                    } else if let Some(bwd) = a1.resolve_pending_with_policy(
                        ax,
                        max_limit,
                        DeletedTargetPolicy::ShrinkBackward,
                    ) {
                        if bwd >= v2 {
                            extend(v2, bwd);
                        }
                    }
                }
                (BoundAxis::PendingTail(_), BoundAxis::Live { .. }) => {
                    if let Some(bwd) = a1.resolve_pending_with_policy(
                        ax,
                        max_limit,
                        DeletedTargetPolicy::ShrinkBackward,
                    ) {
                        if bwd >= v2 {
                            extend(v2, bwd);
                        }
                    }
                }
                _ => {}
            }
            let (Some(s_min), Some(s_max)) = (min_opt, max_opt) else {
                return None;
            };
            let lo = s_min.min(v2);
            let hi = s_max.max(v2);
            let shrunk_v1 = if v2 == hi { lo } else { hi };
            if shrunk_v1 < max_limit && v2 < max_limit {
                Some(((shrunk_v1, a1.absolute_flag()), (v2, abs2)))
            } else {
                None
            }
        }
        (Some((v1, abs1)), None) => {
            let ax = axis?;
            let mut min_opt: Option<u32> = None;
            let mut max_opt: Option<u32> = None;
            let mut extend = |lo_cand: u32, hi_cand: u32| {
                min_opt = Some(min_opt.map_or(lo_cand, |m| m.min(lo_cand)));
                max_opt = Some(max_opt.map_or(hi_cand, |m| m.max(hi_cand)));
            };
            if let Some((w_min, w_max)) = witness.min_max_alive(ax) {
                extend(w_min, w_max);
            }
            match (a1, a2) {
                (BoundAxis::PendingTail(_), BoundAxis::Live { .. }) => {
                    if let Some(t_start) = a1.pending_tail_start(ax) {
                        if t_start <= v1 {
                            extend(t_start, v1);
                        }
                    }
                }
                (BoundAxis::Live { .. }, BoundAxis::PendingTail(_)) => {
                    if let Some(bwd) = a2.resolve_pending_with_policy(
                        ax,
                        max_limit,
                        DeletedTargetPolicy::ShrinkBackward,
                    ) {
                        if bwd >= v1 {
                            extend(v1, bwd);
                        }
                    }
                }
                (BoundAxis::PendingTail(pt1), BoundAxis::PendingTail(pt2)) => {
                    let orig1 = pt1.visual_idx;
                    let orig2 = pt2.visual_idx;
                    if orig1 <= orig2 {
                        if let Some(bwd) = a2.resolve_pending_with_policy(
                            ax,
                            max_limit,
                            DeletedTargetPolicy::ShrinkBackward,
                        ) {
                            if bwd >= v1 {
                                extend(v1, bwd);
                            }
                        }
                    } else if let Some(fwd) = a2.resolve_pending_with_policy(
                        ax,
                        max_limit,
                        DeletedTargetPolicy::ShrinkForward,
                    ) {
                        if fwd <= v1 {
                            extend(fwd, v1);
                        }
                    }
                }
                _ => {}
            }
            let (Some(s_min), Some(s_max)) = (min_opt, max_opt) else {
                return None;
            };
            let lo = s_min.min(v1);
            let hi = s_max.max(v1);
            let shrunk_v2 = if v1 == lo { hi } else { lo };
            if v1 < max_limit && shrunk_v2 < max_limit {
                Some(((v1, abs1), (shrunk_v2, a2.absolute_flag())))
            } else {
                None
            }
        }
        (None, None) => {
            let ax = axis?;
            let mut min_opt: Option<u32> = None;
            let mut max_opt: Option<u32> = None;
            let mut extend = |lo_cand: u32, hi_cand: u32| {
                min_opt = Some(min_opt.map_or(lo_cand, |m| m.min(lo_cand)));
                max_opt = Some(max_opt.map_or(hi_cand, |m| m.max(hi_cand)));
            };
            if let Some((w_min, w_max)) = witness.min_max_alive(ax) {
                extend(w_min, w_max);
            }
            match (a1, a2) {
                (BoundAxis::PendingTail(pt1), BoundAxis::PendingTail(pt2)) => {
                    let (lo_pt, hi_pt) = if pt1.visual_idx <= pt2.visual_idx {
                        (a1, a2)
                    } else {
                        (a2, a1)
                    };
                    if let (Some(f), Some(b)) = (
                        lo_pt.resolve_pending_with_policy(
                            ax,
                            max_limit,
                            DeletedTargetPolicy::ShrinkForward,
                        ),
                        hi_pt.resolve_pending_with_policy(
                            ax,
                            max_limit,
                            DeletedTargetPolicy::ShrinkBackward,
                        ),
                    ) {
                        if f <= b {
                            extend(f, b);
                        }
                    }
                }
                (BoundAxis::Live { .. }, BoundAxis::PendingTail(_)) => {
                    if let (Some(t_start), Some(b)) = (
                        a2.pending_tail_start(ax),
                        a2.resolve_pending_with_policy(
                            ax,
                            max_limit,
                            DeletedTargetPolicy::ShrinkBackward,
                        ),
                    ) {
                        if t_start <= b {
                            extend(t_start, b);
                        }
                    }
                }
                (BoundAxis::PendingTail(_), BoundAxis::Live { .. }) => {
                    if let (Some(t_start), Some(b)) = (
                        a1.pending_tail_start(ax),
                        a1.resolve_pending_with_policy(
                            ax,
                            max_limit,
                            DeletedTargetPolicy::ShrinkBackward,
                        ),
                    ) {
                        if t_start <= b {
                            extend(t_start, b);
                        }
                    }
                }
                _ => {}
            }
            let (Some(min_v), Some(max_v)) = (min_opt, max_opt) else {
                return None;
            };
            if min_v < max_limit && max_v < max_limit {
                Some(((min_v, a1.absolute_flag()), (max_v, a2.absolute_flag())))
            } else {
                None
            }
        }
    }
}

/// Worksheet target of a cell or range reference.
#[derive(Clone, PartialEq, Eq, Hash, Debug)]
pub enum BoundSheet {
    /// Unqualified reference on the formula's own worksheet (`A1`).
    Current,
    /// Qualified reference bound to an existing worksheet in the same [`Workbook`] (`Sheet2!A1`).
    Local(SheetId),
    /// Sheet name not yet present in [`Workbook`] or belonging to an external worksheet
    /// resolved dynamically via [`SheetReferenceResolver`] (`'Kho hàng'!A1`).
    Named(Box<str>),
    /// External workbook reference (`[1]Sheet1`, `[2]Sheet 1`, `C:\Data\[Book.xlsx]Sheet1`, `[1]`).
    /// Never attaches to local `SheetStore` axes, never shifts on local row/col/sheet mutations,
    /// and preserves its exact external prefix across round-trips.
    External(Box<str>),
}

/// Returns `true` when `raw` (unquoted sheet prefix before `!`) references an external workbook
/// via `[n]Sheet`, `[n]`, or `'C:\...\[Book.xlsx]Sheet'` syntax.
#[inline]
pub fn is_external_workbook_sheet_ref(raw: &str) -> bool {
    if let Some(open) = raw.find('[') {
        if let Some(rel_close) = raw[open + 1..].find(']') {
            return rel_close > 0;
        }
    }
    false
}

/// Formats an external workbook sheet prefix (`[1]Sheet1` -> `[1]Sheet1!`, `[1]` -> `[1]!`,
/// `[2]Sheet 1` -> `'[2]Sheet 1'!`, `C:\Data\[Book.xlsx]Sheet1` -> `'C:\Data\[Book.xlsx]Sheet1'!`).
pub fn format_external_sheet_prefix(raw: &str) -> String {
    let is_simple_unquoted = if let Some(rest) = raw.strip_prefix('[') {
        if let Some(close) = rest.find(']') {
            let idx_part = &rest[..close];
            let sheet_part = &rest[close + 1..];
            !idx_part.is_empty()
                && idx_part.bytes().all(|b| b.is_ascii_digit())
                && (sheet_part.is_empty()
                    || (sheet_part
                        .chars()
                        .next()
                        .is_some_and(|c| c.is_ascii_alphabetic() || c == '_')
                        && sheet_part
                            .chars()
                            .all(|c| c.is_ascii_alphanumeric() || c == '_')))
        } else {
            false
        }
    } else {
        false
    };

    if is_simple_unquoted {
        let mut out = String::with_capacity(raw.len() + 1);
        out.push_str(raw);
        out.push('!');
        return out;
    }

    let mut out = String::with_capacity(raw.len() + 4);
    out.push('\'');
    for ch in raw.chars() {
        if ch == '\'' {
            out.push('\'');
            out.push('\'');
        } else {
            out.push(ch);
        }
    }
    out.push('\'');
    out.push('!');
    out
}

/// Unary formula operators.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub enum UnaryOp {
    /// Leading `+` (`+C2&"-"&D2`).
    Plus,
    /// Leading `-` (`-A1`).
    Minus,
    /// Postfix `%` (`50%` -> `0.5`).
    Percent,
    /// Prefix `@` implicit intersection (`@A1:A10`, serialized as `_xlfn.SINGLE(A1:A10)` in OpenXML).
    ImplicitIntersection,
}

/// Binary formula operators ordered with exact Excel precedence semantics.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub enum BinaryOp {
    /// Dynamic range operator `:` (`A1:INDEX(A1:A10, 5)`).
    Range,
    /// Whitespace range intersection (`A1:C3 B2:D4`).
    Intersect,
    /// Comma multi-area union inside parentheses (`(A1:B2, C3:D4)`).
    Union,
    /// Exponentiation `^` (left-associative in Excel: `2^3^2 == 64`).
    Pow,
    /// Multiplication `*`.
    Mul,
    /// Division `/`.
    Div,
    /// Addition `+`.
    Add,
    /// Subtraction `-`.
    Sub,
    /// Text concatenation `&`.
    Concat,
    /// Equality `=`.
    Eq,
    /// Inequality `<>`.
    Ne,
    /// Less-than `<`.
    Lt,
    /// Less-than-or-equal `<=`.
    Le,
    /// Greater-than `>`.
    Gt,
    /// Greater-than-or-equal `>=`.
    Ge,
}

impl BinaryOp {
    /// Operator precedence level used for round-trip parenthesization (higher binds tighter).
    #[inline]
    pub const fn precedence(self) -> u8 {
        match self {
            Self::Range => 80,
            Self::Intersect => 75,
            Self::Union => 70,
            Self::Pow => 50,
            Self::Mul | Self::Div => 40,
            Self::Add | Self::Sub => 30,
            Self::Concat => 20,
            Self::Eq | Self::Ne | Self::Lt | Self::Le | Self::Gt | Self::Ge => 10,
        }
    }

    #[inline]
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Range => ":",
            Self::Intersect => " ",
            Self::Union => ",",
            Self::Pow => "^",
            Self::Mul => "*",
            Self::Div => "/",
            Self::Add => "+",
            Self::Sub => "-",
            Self::Concat => "&",
            Self::Eq => "=",
            Self::Ne => "<>",
            Self::Lt => "<",
            Self::Le => "<=",
            Self::Gt => ">",
            Self::Ge => ">=",
        }
    }
}

/// Scalar element inside an array constant `{1, 2; "a", TRUE}`.
#[derive(Clone, PartialEq, Debug)]
pub enum ArrayLiteralItem {
    Empty,
    Number(f64),
    Bool(bool),
    Text(Box<str>),
    Error(CellError),
}

/// Function callee: either a named builtin/custom/lexical identifier or an inline expression (`LAMBDA(x,x+1)(5)`).
#[derive(Clone, PartialEq, Debug)]
pub enum BuiltinOrLambda {
    Named(Box<str>),
    Callee(Box<ExprAst>),
}

/// Trim mode for Excel 365 Trim References (`A1.:.E10`, `A1:.E10`, `A1.:E10`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub enum TrimRefMode {
    None,
    Leading,
    Trailing,
    Both,
}

/// Bitmask of OpenXML structured-reference item specifiers (`#All`, `#Headers`, `#Data`, `#Totals`, `#This Row`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub struct StructuredItemSpec(pub u8);

impl StructuredItemSpec {
    /// Implicit `#Data` (e.g., `Bang1[Gia]` or `Bang1[]`).
    pub const NONE: Self = Self(0);
    /// `#All` (headers + data + totals).
    pub const ALL: Self = Self(0x01);
    /// `#Headers`.
    pub const HEADERS: Self = Self(0x02);
    /// `#Data` (explicit `[#Data]`).
    pub const DATA: Self = Self(0x04);
    /// `#Totals`.
    pub const TOTALS: Self = Self(0x08);
    /// `#This Row` / `@`.
    pub const THIS_ROW: Self = Self(0x10);
    /// Style bit combined with [`Self::THIS_ROW`] when parsed from `[#This Row]` instead of `@`.
    pub const EXPLICIT_THIS_ROW: Self = Self(0x20);

    #[inline]
    pub const fn contains(self, flag: Self) -> bool {
        (self.0 & flag.0) == flag.0
    }

    #[inline]
    pub const fn union(self, other: Self) -> Self {
        Self(self.0 | other.0)
    }

    #[inline]
    pub const fn semantic_bits(self) -> u8 {
        self.0 & 0x1F
    }
}

/// Stable-ID-anchored Excel Formula Abstract Syntax Tree.
///
/// Implements iterative `Drop`, spine-iterative `Clone` and `PartialEq`, and heap-stack walkers
/// so deep expression trees never overflow constrained `1 MiB` WASM / worker call stacks.
/// Heap-boxed payload for [`ExprAst::CellRef`].
#[derive(Clone, PartialEq, Debug)]
pub struct CellRefNode {
    pub sheet: BoundSheet,
    pub row: BoundAxis<RowId>,
    pub col: BoundAxis<ColId>,
    pub spill_range: bool,
}

/// Heap-boxed payload for [`ExprAst::RangeRef`].
#[derive(Clone, Debug)]
pub struct RangeRefNode {
    pub sheet: BoundSheet,
    pub r1: BoundAxis<RowId>,
    pub c1: BoundAxis<ColId>,
    pub r2: BoundAxis<RowId>,
    pub c2: BoundAxis<ColId>,
    pub row_witness: AxisSpanWitness<RowId>,
    pub col_witness: AxisSpanWitness<ColId>,
}

impl PartialEq for RangeRefNode {
    fn eq(&self, other: &Self) -> bool {
        self.sheet == other.sheet
            && self.r1 == other.r1
            && self.c1 == other.c1
            && self.r2 == other.r2
            && self.c2 == other.c2
    }
}

/// Heap-boxed payload for [`ExprAst::StructuredRef`].
#[derive(Clone, PartialEq, Debug)]
pub struct StructuredRefNode {
    /// Target table name (`""` when unqualified inside the containing table, e.g. `[@Gia]`).
    pub table_name: Box<str>,
    /// Worksheet containing the bound table (if resolved at bind time).
    pub table_sheet: Option<SheetId>,
    /// Stable `TableDef::id` on `table_sheet` (if resolved at bind time).
    pub table_id: Option<u32>,
    /// Item specifier bitmask (`#All`, `#Headers`, `#Data`, `#Totals`, `#This Row` / `@`).
    pub item_spec: StructuredItemSpec,
    /// Start column name (unescaped) when a column or column range is referenced.
    pub col_start_name: Option<Box<str>>,
    /// Stable `ColId` of `col_start_name` if resolved at bind time.
    pub col_start_id: Option<ColId>,
    /// End column name (unescaped) for a multi-column span `[Col1]:[Col2]`.
    pub col_end_name: Option<Box<str>>,
    /// Stable `ColId` of `col_end_name` if resolved at bind time.
    pub col_end_id: Option<ColId>,
}

/// Parsed, `StableId`-bound Excel formula AST node (`<= 48 B` on x86_64, `<= 40 B` on wasm32).
#[derive(Debug)]
pub enum ExprAst {
    /// Numeric, boolean, error, or interned cell literal.
    Literal(CellValue),
    /// Inline string literal (`"hello"`) stored directly in the AST without mutating `Workbook::strings` during parse.
    TextLiteral(Box<str>),
    /// Omitted argument slot in a function call (`f(a, , c)`).
    OmittedArg,
    /// Constant 2D array literal (`{1,2;3,4}`).
    ArrayLiteral(Vec<Vec<ArrayLiteralItem>>),
    /// Single cell reference (`A1`, `$B$2`, `'Kho hàng'!C3`, `A1#`, `Kho!#REF!`).
    CellRef(Box<CellRefNode>),
    /// Rectangular cell/row/column range reference (`A1:B10`, `D:D`, `5:5`, `'Kho hàng'!$A$1:$C$20`).
    RangeRef(Box<RangeRefNode>),
    /// Defined name, `LET`/`LAMBDA` lexical variable, or eta-reduced function identifier (`SUM`).
    NameRef(Box<str>),
    /// External workbook or sheet-qualified defined name (`[1]!GlobalRate`, `[1]Sheet1!ExtPrice`).
    ExternalName {
        sheet: BoundSheet,
        name: Box<str>,
    },
    /// Structured Excel Table reference (`Bang1[Gia]`, `Bang1[[#This Row],[Gia]]`, `[@Gia]`, `Bang1[#Totals]`).
    StructuredRef(Box<StructuredRefNode>),
    /// Prefix/postfix unary operation (`+`, `-`, `%`, `@`).
    UnaryOp {
        op: UnaryOp,
        expr: Box<ExprAst>,
    },
    /// Binary operation (`^`, `*`, `/`, `+`, `-`, `&`, `=`, `<>`, `<`, `<=`, `>`, `>=`, `:`, ` `, `,`).
    BinaryOp {
        op: BinaryOp,
        lhs: Box<ExprAst>,
        rhs: Box<ExprAst>,
    },
    /// Function or lambda invocation.
    FuncCall {
        func: BuiltinOrLambda,
        args: Vec<ExprAst>,
    },
}

impl ExprAst {
    #[inline]
    fn has_nested_children(&self) -> bool {
        match self {
            Self::UnaryOp { expr, .. } => !matches!(**expr, Self::OmittedArg),
            Self::BinaryOp { lhs, rhs, .. } => {
                !matches!(**lhs, Self::OmittedArg) || !matches!(**rhs, Self::OmittedArg)
            }
            Self::FuncCall { func, args } => {
                !args.is_empty() || matches!(func, BuiltinOrLambda::Callee(_))
            }
            _ => false,
        }
    }

    fn drain_children_into(&mut self, stack: &mut Vec<ExprAst>) {
        match self {
            Self::UnaryOp { expr, .. } => {
                let child = std::mem::replace(&mut **expr, Self::OmittedArg);
                if child.has_nested_children() {
                    stack.push(child);
                }
            }
            Self::BinaryOp { lhs, rhs, .. } => {
                let left = std::mem::replace(&mut **lhs, Self::OmittedArg);
                let right = std::mem::replace(&mut **rhs, Self::OmittedArg);
                if left.has_nested_children() {
                    stack.push(left);
                }
                if right.has_nested_children() {
                    stack.push(right);
                }
            }
            Self::FuncCall { func, args } => {
                if let BuiltinOrLambda::Callee(callee_box) = func {
                    let callee = std::mem::replace(&mut **callee_box, Self::OmittedArg);
                    if callee.has_nested_children() {
                        stack.push(callee);
                    }
                }
                for child in std::mem::take(args) {
                    if child.has_nested_children() {
                        stack.push(child);
                    }
                }
            }
            _ => {}
        }
    }
}

impl Drop for ExprAst {
    fn drop(&mut self) {
        if !self.has_nested_children() {
            return;
        }
        let mut stack = Vec::new();
        self.drain_children_into(&mut stack);
        while let Some(mut node) = stack.pop() {
            node.drain_children_into(&mut stack);
        }
    }
}

enum CloneTask<'a> {
    Visit(&'a ExprAst),
    BuildUnary(UnaryOp),
    BuildBinary(BinaryOp),
    BuildNamedCall(&'a str, usize),
    BuildCalleeCall(usize),
}

impl Clone for ExprAst {
    fn clone(&self) -> Self {
        let mut tasks = walk_from(CloneTask::Visit(self));
        let mut vals: Vec<ExprAst> = Vec::new();

        while let Some(task) = tasks.pop() {
            match task {
                CloneTask::Visit(node) => match node {
                    Self::Literal(v) => vals.push(Self::Literal(v.clone())),
                    Self::TextLiteral(s) => vals.push(Self::TextLiteral(s.clone())),
                    Self::OmittedArg => vals.push(Self::OmittedArg),
                    Self::ArrayLiteral(rows) => vals.push(Self::ArrayLiteral(rows.clone())),
                    Self::CellRef(cr) => vals.push(Self::CellRef(cr.clone())),
                    Self::RangeRef(rr) => vals.push(Self::RangeRef(rr.clone())),
                    Self::NameRef(s) => vals.push(Self::NameRef(s.clone())),
                    Self::ExternalName { sheet, name } => vals.push(Self::ExternalName {
                        sheet: sheet.clone(),
                        name: name.clone(),
                    }),
                    Self::StructuredRef(sr) => vals.push(Self::StructuredRef(sr.clone())),
                    Self::UnaryOp { op, expr } => {
                        tasks.push(CloneTask::BuildUnary(*op));
                        tasks.push(CloneTask::Visit(expr));
                    }
                    Self::BinaryOp { op, lhs, rhs } => {
                        tasks.push(CloneTask::BuildBinary(*op));
                        tasks.push(CloneTask::Visit(rhs));
                        tasks.push(CloneTask::Visit(lhs));
                    }
                    Self::FuncCall { func, args } => match func {
                        BuiltinOrLambda::Named(name) => {
                            tasks.push(CloneTask::BuildNamedCall(name, args.len()));
                            for arg in args.iter().rev() {
                                tasks.push(CloneTask::Visit(arg));
                            }
                        }
                        BuiltinOrLambda::Callee(callee) => {
                            tasks.push(CloneTask::BuildCalleeCall(args.len()));
                            for arg in args.iter().rev() {
                                tasks.push(CloneTask::Visit(arg));
                            }
                            tasks.push(CloneTask::Visit(callee));
                        }
                    },
                },
                CloneTask::BuildUnary(op) => {
                    let expr = vals.pop().expect("clone unary operand");
                    vals.push(Self::UnaryOp {
                        op,
                        expr: Box::new(expr),
                    });
                }
                CloneTask::BuildBinary(op) => {
                    let rhs = vals.pop().expect("clone binary rhs");
                    let lhs = vals.pop().expect("clone binary lhs");
                    vals.push(Self::BinaryOp {
                        op,
                        lhs: Box::new(lhs),
                        rhs: Box::new(rhs),
                    });
                }
                CloneTask::BuildNamedCall(name, arity) => {
                    let args = vals.split_off(vals.len() - arity);
                    vals.push(Self::FuncCall {
                        func: BuiltinOrLambda::Named(name.into()),
                        args,
                    });
                }
                CloneTask::BuildCalleeCall(arity) => {
                    let args = vals.split_off(vals.len() - arity);
                    let callee = vals.pop().expect("clone callee");
                    vals.push(Self::FuncCall {
                        func: BuiltinOrLambda::Callee(Box::new(callee)),
                        args,
                    });
                }
            }
        }

        vals.pop().expect("cloned root ExprAst")
    }
}

impl PartialEq for ExprAst {
    fn eq(&self, other: &Self) -> bool {
        let mut pairs: Vec<(&ExprAst, &ExprAst)> = vec![(self, other)];
        while let Some((a, b)) = pairs.pop() {
            match (a, b) {
                (Self::Literal(x), Self::Literal(y)) => {
                    if x != y {
                        return false;
                    }
                }
                (Self::TextLiteral(x), Self::TextLiteral(y)) => {
                    if x != y {
                        return false;
                    }
                }
                (Self::OmittedArg, Self::OmittedArg) => {}
                (Self::ArrayLiteral(x), Self::ArrayLiteral(y)) => {
                    if x != y {
                        return false;
                    }
                }
                (Self::CellRef(c1), Self::CellRef(c2)) => {
                    if c1 != c2 {
                        return false;
                    }
                }
                (Self::RangeRef(r1), Self::RangeRef(r2)) => {
                    if r1 != r2 {
                        return false;
                    }
                }
                (Self::NameRef(x), Self::NameRef(y)) => {
                    if x != y {
                        return false;
                    }
                }
                (
                    Self::ExternalName {
                        sheet: s1,
                        name: n1,
                    },
                    Self::ExternalName {
                        sheet: s2,
                        name: n2,
                    },
                ) => {
                    if s1 != s2 || n1 != n2 {
                        return false;
                    }
                }
                (Self::StructuredRef(s1), Self::StructuredRef(s2)) => {
                    if s1 != s2 {
                        return false;
                    }
                }
                (
                    Self::UnaryOp { op: op1, expr: e1 },
                    Self::UnaryOp { op: op2, expr: e2 },
                ) => {
                    if op1 != op2 {
                        return false;
                    }
                    pairs.push((e1, e2));
                }
                (
                    Self::BinaryOp {
                        op: op1,
                        lhs: l1,
                        rhs: r1,
                    },
                    Self::BinaryOp {
                        op: op2,
                        lhs: l2,
                        rhs: r2,
                    },
                ) => {
                    if op1 != op2 {
                        return false;
                    }
                    pairs.push((r1, r2));
                    pairs.push((l1, l2));
                }
                (
                    Self::FuncCall {
                        func: f1,
                        args: args1,
                    },
                    Self::FuncCall {
                        func: f2,
                        args: args2,
                    },
                ) => {
                    if args1.len() != args2.len() {
                        return false;
                    }
                    match (f1, f2) {
                        (BuiltinOrLambda::Named(n1), BuiltinOrLambda::Named(n2)) => {
                            if n1 != n2 {
                                return false;
                            }
                        }
                        (BuiltinOrLambda::Callee(c1), BuiltinOrLambda::Callee(c2)) => {
                            pairs.push((c1, c2));
                        }
                        _ => return false,
                    }
                    for (x, y) in args1.iter().zip(args2.iter()) {
                        pairs.push((x, y));
                    }
                }
                _ => return false,
            }
        }
        true
    }
}

/// Output dialect for [`crate::CalcGraph::format_formula`].
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub enum FormulaDialect {
    /// Formula bar display string with leading `'='`, stripped of `_xlfn.` / `_xlws.` / `_xlpm.`
    /// prefixes, using the graph's configured [`NumberCulture`].
    DisplayLocale,
    /// Formula bar display string with leading `'='` using an explicit [`NumberCulture`].
    DisplayWithCulture(NumberCulture),
    /// OpenXML `<f>` serialization without leading `'='`, invariant `.` decimal and `,` separators,
    /// and full `[MS-XLSX]` `_xlfn.` / `_xlws.` / `_xlpm.` prefixes.
    OpenXmlXlfn,
}

/// Metadata bundle returned by [`crate::CalcGraph::formula_export`] so `rspreadsheet-wasm` and
/// `rspreadsheet-xlsx` can emit OpenXML `<f>`, `_xlfn.`, `cm="1"` (`XLDAPR`), and `ref="A1:C5"`.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct FormulaExport {
    /// OpenXML `<f>` formula text (no leading `'='`, includes `_xlfn.` / `_xlws.` / `_xlpm.`).
    pub xml_formula: String,
    /// `true` when this cell requires `XLDAPR` dynamic-array metadata (`cm` attribute + `xl/metadata.xml`).
    pub is_dynamic_array: bool,
    /// A1 range string (`"B2:D5"` or `"B2"`) when `is_dynamic_array` is active on a live anchor cell.
    pub spill_ref: Option<String>,
}

impl ExprAst {
    /// Returns `true` if any node in this AST is a structured Excel table reference (`Bang1[Gia]`, `[@Gia]`).
    pub fn contains_structured_ref(&self) -> bool {
        let mut stack = walk_from(self);
        while let Some(node) = stack.pop() {
            match node {
                Self::StructuredRef(_) => return true,
                Self::UnaryOp { expr, .. } => stack.push(expr),
                Self::BinaryOp { lhs, rhs, .. } => {
                    stack.push(rhs);
                    stack.push(lhs);
                }
                Self::FuncCall { func, args } => {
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

    /// Returns `true` if any node in this AST references an external workbook (`[n]Sheet!A1`,
    /// `'[n]Sheet 1'!A1:B10`, `[1]!GlobalName`, `'C:\...\[Book.xlsx]Sheet1'!A1`).
    pub fn contains_external_workbook_ref(&self) -> bool {
        let mut stack = walk_from(self);
        while let Some(node) = stack.pop() {
            match node {
                Self::CellRef(cr) if matches!(cr.sheet, BoundSheet::External(_)) => return true,
                Self::RangeRef(rr) if matches!(rr.sheet, BoundSheet::External(_)) => return true,
                Self::ExternalName { .. } => return true,
                Self::Literal(_)
                | Self::TextLiteral(_)
                | Self::OmittedArg
                | Self::ArrayLiteral(_)
                | Self::CellRef(_)
                | Self::RangeRef(_)
                | Self::NameRef(_)
                | Self::StructuredRef(_) => {}
                Self::UnaryOp { expr, .. } => stack.push(expr),
                Self::BinaryOp { lhs, rhs, .. } => {
                    stack.push(rhs);
                    stack.push(lhs);
                }
                Self::FuncCall { func, args } => {
                    if let BuiltinOrLambda::Callee(c) = func {
                        stack.push(c);
                    }
                    for arg in args {
                        stack.push(arg);
                    }
                }
            }
        }
        false
    }

    /// Returns `true` if this AST calls a function that is neither built in, a defined name, nor
    /// bound by `LET`/`LAMBDA` inside the formula (an add-in function, `GETPIVOTDATA`, ...).
    pub fn calls_unknown_function(&self, wb: &Workbook, sheet: SheetId) -> bool {
        let mut stack = walk_from(self);
        let mut unknown = Vec::new();
        let mut names = Vec::new();
        while let Some(node) = stack.pop() {
            match node {
                Self::NameRef(name) => names.push(name),
                Self::UnaryOp { expr, .. } => stack.push(expr),
                Self::BinaryOp { lhs, rhs, .. } => stack.extend([&**lhs, &**rhs]),
                Self::FuncCall { func, args } => {
                    match func {
                        BuiltinOrLambda::Callee(callee) => stack.push(callee),
                        BuiltinOrLambda::Named(name) => {
                            if !is_known_builtin(&name.to_ascii_uppercase())
                                && wb.defined_name(name, Some(sheet)).is_none()
                            {
                                unknown.push(name);
                            }
                        }
                    }
                    stack.extend(args);
                }
                _ => {}
            }
        }
        unknown
            .iter()
            .any(|f| !names.iter().any(|n| n.to_lowercase() == f.to_lowercase()))
    }

    /// Whether the formula calls the function `name` anywhere, not looking into defined names.
    pub fn calls_function(&self, name: &str) -> bool {
        let mut stack = walk_from(self);
        while let Some(node) = stack.pop() {
            match node {
                Self::NameRef(called) if called.eq_ignore_ascii_case(name) => return true,
                Self::UnaryOp { expr, .. } => stack.push(expr),
                Self::BinaryOp { lhs, rhs, .. } => {
                    stack.push(rhs);
                    stack.push(lhs);
                }
                Self::FuncCall { func, args } => {
                    match func {
                        BuiltinOrLambda::Named(called) => {
                            if crate::xlfn::strip_openxml_prefix(called).0.eq_ignore_ascii_case(name) {
                                return true;
                            }
                        }
                        BuiltinOrLambda::Callee(callee) => stack.push(callee),
                    }
                    stack.extend(args);
                }
                _ => {}
            }
        }
        false
    }

    /// Returns `Some(bad_index)` if any external workbook reference in this AST uses an index
    /// outside `1..=max_links` (or a non-numeric `[Book.xlsx]` external path, reported as `0`).
    /// Returns `None` when every external reference points to a valid `1..=max_links` link (or
    /// the formula has no external references).
    pub fn invalid_external_workbook_index(&self, max_links: u32) -> Option<u32> {
        let mut stack = walk_from(self);
        while let Some(node) = stack.pop() {
            match node {
                Self::CellRef(cr) => {
                    if let BoundSheet::External(ref raw) = cr.sheet {
                        match parse_external_workbook_index(raw) {
                            Some(idx) if idx >= 1 && idx <= max_links => {}
                            Some(idx) => return Some(idx),
                            None => return Some(0),
                        }
                    }
                }
                Self::RangeRef(rr) => {
                    if let BoundSheet::External(ref raw) = rr.sheet {
                        match parse_external_workbook_index(raw) {
                            Some(idx) if idx >= 1 && idx <= max_links => {}
                            Some(idx) => return Some(idx),
                            None => return Some(0),
                        }
                    }
                }
                Self::ExternalName {
                    sheet: BoundSheet::External(raw),
                    ..
                } => match parse_external_workbook_index(raw) {
                    Some(idx) if idx >= 1 && idx <= max_links => {}
                    Some(idx) => return Some(idx),
                    None => return Some(0),
                },
                Self::Literal(_)
                | Self::TextLiteral(_)
                | Self::OmittedArg
                | Self::ArrayLiteral(_)
                | Self::NameRef(_)
                | Self::ExternalName { .. }
                | Self::StructuredRef(_) => {}
                Self::UnaryOp { expr, .. } => stack.push(expr),
                Self::BinaryOp { lhs, rhs, .. } => {
                    stack.push(rhs);
                    stack.push(lhs);
                }
                Self::FuncCall { func, args } => {
                    if let BuiltinOrLambda::Callee(c) = func {
                        stack.push(c);
                    }
                    for arg in args {
                        stack.push(arg);
                    }
                }
            }
        }
        None
    }

    /// Returns `true` if any node in this AST invokes a volatile function (`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `INDIRECT`, `OFFSET`).
    pub fn contains_volatile(&self) -> bool {
        let mut stack = walk_from(self);
        while let Some(node) = stack.pop() {
            match node {
                Self::Literal(_)
                | Self::TextLiteral(_)
                | Self::OmittedArg
                | Self::ArrayLiteral(_)
                | Self::CellRef(_)
                | Self::RangeRef(_)
                | Self::NameRef(_)
                | Self::ExternalName { .. }
                | Self::StructuredRef(_) => {}
                Self::UnaryOp { expr, .. } => stack.push(expr),
                Self::BinaryOp { lhs, rhs, .. } => {
                    stack.push(rhs);
                    stack.push(lhs);
                }
                Self::FuncCall { func, args } => {
                    match func {
                        BuiltinOrLambda::Named(name) if is_volatile_function_name(name) => {
                            return true;
                        }
                        BuiltinOrLambda::Named(_) => {}
                        BuiltinOrLambda::Callee(c) => stack.push(c),
                    }
                    for arg in args {
                        stack.push(arg);
                    }
                }
            }
        }
        false
    }

    /// Returns `true` if this AST depends on visual row/column indices (`ROW`, `COLUMN`, `ROWS`, `COLUMNS`, `OFFSET`, `INDIRECT`, `SUBTOTAL`, `AGGREGATE`, `ADDRESS`).
    pub fn is_layout_sensitive(&self) -> bool {
        let mut stack = walk_from(self);
        while let Some(node) = stack.pop() {
            match node {
                Self::Literal(_)
                | Self::TextLiteral(_)
                | Self::OmittedArg
                | Self::ArrayLiteral(_)
                | Self::ExternalName { .. } => {}
                Self::CellRef(cr) => {
                    if cr.spill_range {
                        return true;
                    }
                }
                Self::RangeRef(rr) => {
                    if !matches!(rr.sheet, BoundSheet::External(_)) {
                        return true;
                    }
                }
                Self::NameRef(_) | Self::StructuredRef(_) => return true,
                Self::UnaryOp { expr, .. } => stack.push(expr),
                Self::BinaryOp { lhs, rhs, .. } => {
                    stack.push(rhs);
                    stack.push(lhs);
                }
                Self::FuncCall { func, args } => {
                    match func {
                        BuiltinOrLambda::Named(name)
                            if matches!(
                                name.as_ref(),
                                "ROW"
                                    | "COLUMN"
                                    | "ROWS"
                                    | "COLUMNS"
                                    | "OFFSET"
                                    | "INDIRECT"
                                    | "SUBTOTAL"
                                    | "AGGREGATE"
                                    | "ADDRESS"
                                    | "FORMULATEXT"
                                    | "CELL"
                            ) =>
                        {
                            return true;
                        }
                        BuiltinOrLambda::Named(_) => {}
                        BuiltinOrLambda::Callee(c) => stack.push(c),
                    }
                    for arg in args {
                        stack.push(arg);
                    }
                }
            }
        }
        false
    }

    /// Returns `true` if this AST calls a function that arrived together with dynamic arrays (`FILTER`,
    /// `UNIQUE`, `XLOOKUP`, ...), and not merely one that has always returned arrays (`TRANSPOSE`, `LINEST`).
    pub fn calls_dynamic_array_era_function(&self) -> bool {
        if matches!(self, Self::UnaryOp { op: UnaryOp::ImplicitIntersection, .. }) {
            return false;
        }
        let mut stack = vec![self];
        while let Some(node) = stack.pop() {
            match node {
                Self::UnaryOp { op, expr } => {
                    if *op != UnaryOp::ImplicitIntersection {
                        stack.push(expr);
                    }
                }
                Self::BinaryOp { lhs, rhs, .. } => {
                    stack.push(rhs);
                    stack.push(lhs);
                }
                Self::FuncCall { func, args } => {
                    match func {
                        BuiltinOrLambda::Named(name) => {
                            if is_dynamic_array_function_name(name)
                                && !is_classic_array_function_name(name)
                            {
                                return true;
                            }
                        }
                        BuiltinOrLambda::Callee(c) => stack.push(c),
                    }
                    stack.extend(args.iter());
                }
                _ => {}
            }
        }
        false
    }

    /// Static heuristic indicating whether this AST uses Excel 365 dynamic-array constructs
    /// (unless wrapped at top-level in `@` implicit intersection).
    pub fn is_static_dynamic_array(&self) -> bool {
        if matches!(
            self,
            Self::UnaryOp {
                op: UnaryOp::ImplicitIntersection,
                ..
            }
        ) {
            return false;
        }
        let mut stack = walk_from(self);
        while let Some(node) = stack.pop() {
            match node {
                Self::ArrayLiteral(_) => return true,
                Self::CellRef(cr) => {
                    if cr.spill_range {
                        return true;
                    }
                }
                Self::Literal(_)
                | Self::TextLiteral(_)
                | Self::OmittedArg
                | Self::RangeRef(_)
                | Self::NameRef(_)
                | Self::ExternalName { .. }
                | Self::StructuredRef(_) => {}
                Self::UnaryOp { op, expr } => {
                    if *op != UnaryOp::ImplicitIntersection {
                        stack.push(expr);
                    }
                }
                Self::BinaryOp { lhs, rhs, .. } => {
                    stack.push(rhs);
                    stack.push(lhs);
                }
                Self::FuncCall { func, args } => {
                    match func {
                        BuiltinOrLambda::Named(name) if is_dynamic_array_function_name(name) => {
                            return true;
                        }
                        BuiltinOrLambda::Named(_) => {}
                        BuiltinOrLambda::Callee(c) => stack.push(c),
                    }
                    for arg in args {
                        stack.push(arg);
                    }
                }
            }
        }
        false
    }
}

enum FmtTask<'a> {
    Node {
        node: &'a ExprAst,
        parent_prec: u8,
        is_right_operand_same_prec: bool,
    },
    PushChar(char),
    PushStr(&'static str),
    PushOwned(String),
    PushLexicalParam(&'a str),
    TruncateLexicalParams(usize),
}

/// Formats `ast` anchored on `owner_sheet` using `dialect` and `default_culture`
/// via an explicit heap worklist (0 call-stack recursion).
pub fn format_expr_ast(
    wb: &Workbook,
    owner_sheet: SheetId,
    ast: &ExprAst,
    dialect: FormulaDialect,
    default_culture: &NumberCulture,
) -> String {
    let (openxml, culture) = match dialect {
        FormulaDialect::DisplayLocale => (false, *default_culture),
        FormulaDialect::DisplayWithCulture(c) => (false, c),
        FormulaDialect::OpenXmlXlfn => (true, NumberCulture::EN_US),
    };
    let mut out = String::with_capacity(64);
    if !openxml {
        out.push('=');
    }
    let mut lexical_params: Vec<&str> = Vec::new();
    let mut tasks: Vec<FmtTask<'_>> = vec![FmtTask::Node {
        node: ast,
        parent_prec: 0,
        is_right_operand_same_prec: false,
    }];

    while let Some(task) = tasks.pop() {
        match task {
            FmtTask::PushChar(ch) => out.push(ch),
            FmtTask::PushStr(s) => out.push_str(s),
            FmtTask::PushOwned(s) => out.push_str(&s),
            FmtTask::PushLexicalParam(p) => lexical_params.push(p),
            FmtTask::TruncateLexicalParams(len) => lexical_params.truncate(len),
            FmtTask::Node {
                node,
                parent_prec,
                is_right_operand_same_prec,
            } => fmt_step(
                wb,
                owner_sheet,
                node,
                openxml,
                &culture,
                &mut lexical_params,
                parent_prec,
                is_right_operand_same_prec,
                &mut out,
                &mut tasks,
            ),
        }
    }
    out
}

#[allow(clippy::too_many_arguments)]
fn fmt_step<'a>(
    wb: &Workbook,
    owner_sheet: SheetId,
    node: &'a ExprAst,
    openxml: bool,
    culture: &NumberCulture,
    lexical_params: &mut Vec<&'a str>,
    parent_prec: u8,
    is_right_operand_same_prec: bool,
    out: &mut String,
    tasks: &mut Vec<FmtTask<'a>>,
) {
    let sep = culture.list_sep;
    match node {
        ExprAst::Literal(val) => match val {
            CellValue::Empty => {}
            CellValue::Number(n) => fmt_number(*n, culture, out),
            CellValue::Bool(b) => out.push_str(if *b { "TRUE" } else { "FALSE" }),
            CellValue::Text(sid) => fmt_quoted_string(wb.strings.get(*sid), out),
            CellValue::Error(e) => out.push_str(e.as_str()),
        },
        ExprAst::TextLiteral(s) => fmt_quoted_string(s, out),
        ExprAst::OmittedArg => {}
        ExprAst::ArrayLiteral(rows) => {
            let col_sep = if openxml || culture.decimal_sep == '.' {
                ','
            } else {
                '\\'
            };
            out.push('{');
            for (r_idx, row) in rows.iter().enumerate() {
                if r_idx > 0 {
                    out.push(';');
                }
                for (c_idx, item) in row.iter().enumerate() {
                    if c_idx > 0 {
                        out.push(col_sep);
                    }
                    match item {
                        ArrayLiteralItem::Empty => {}
                        ArrayLiteralItem::Number(n) => fmt_number(*n, culture, out),
                        ArrayLiteralItem::Bool(b) => {
                            out.push_str(if *b { "TRUE" } else { "FALSE" })
                        }
                        ArrayLiteralItem::Text(s) => fmt_quoted_string(s, out),
                        ArrayLiteralItem::Error(e) => out.push_str(e.as_str()),
                    }
                }
            }
            out.push('}');
        }
        ExprAst::CellRef(cr) => {
            if openxml && cr.spill_range {
                out.push_str("_xlfn.ANCHORARRAY(");
                fmt_cell_ref_core(wb, owner_sheet, &cr.sheet, &cr.row, &cr.col, false, out);
                out.push(')');
            } else {
                fmt_cell_ref_core(
                    wb,
                    owner_sheet,
                    &cr.sheet,
                    &cr.row,
                    &cr.col,
                    cr.spill_range,
                    out,
                );
            }
        }
        ExprAst::RangeRef(rr) => {
            fmt_range_ref(
                wb,
                owner_sheet,
                &rr.sheet,
                &rr.r1,
                &rr.c1,
                &rr.r2,
                &rr.c2,
                &rr.row_witness,
                &rr.col_witness,
                out,
            );
        }
        ExprAst::NameRef(name) => {
            let is_param = lexical_params
                .iter()
                .any(|p| excel_names_eq_ignore_case(p, name));
            if openxml && is_param {
                out.push_str("_xlpm.");
                out.push_str(name);
            } else if openxml && !openxml_function_prefix(&name.to_ascii_uppercase()).is_empty() {
                let upper = name.to_ascii_uppercase();
                let is_defined = wb.defined_name(name, Some(owner_sheet)).is_some();
                if !is_defined {
                    out.push_str(openxml_function_prefix(&upper));
                }
                out.push_str(name);
            } else {
                out.push_str(name);
            }
        }
        ExprAst::ExternalName { sheet, name } => {
            if let Ok((Some(prefix), _)) = resolve_sheet_for_format(wb, owner_sheet, sheet) {
                out.push_str(&prefix);
            }
            out.push_str(name);
        }
        ExprAst::StructuredRef(sr) => {
            fmt_structured_ref(
                wb,
                owner_sheet,
                openxml,
                &sr.table_name,
                sr.table_sheet,
                sr.table_id,
                sr.item_spec,
                sr.col_start_name.as_deref(),
                sr.col_start_id,
                sr.col_end_name.as_deref(),
                sr.col_end_id,
                out,
            );
        }
        ExprAst::UnaryOp { op, expr } => match op {
            UnaryOp::ImplicitIntersection => {
                if openxml {
                    out.push_str("_xlfn.SINGLE(");
                    tasks.push(FmtTask::PushChar(')'));
                    tasks.push(FmtTask::Node {
                        node: expr,
                        parent_prec: 0,
                        is_right_operand_same_prec: false,
                    });
                } else {
                    let my_prec = 60u8;
                    let need_parens = my_prec < parent_prec;
                    if need_parens {
                        out.push('(');
                    }
                    out.push('@');
                    if need_parens {
                        tasks.push(FmtTask::PushChar(')'));
                    }
                    tasks.push(FmtTask::Node {
                        node: expr,
                        parent_prec: my_prec,
                        is_right_operand_same_prec: false,
                    });
                }
            }
            UnaryOp::Plus | UnaryOp::Minus => {
                let my_prec = 60u8;
                let need_parens = my_prec < parent_prec;
                if need_parens {
                    out.push('(');
                }
                out.push(if *op == UnaryOp::Plus { '+' } else { '-' });
                if need_parens {
                    tasks.push(FmtTask::PushChar(')'));
                }
                tasks.push(FmtTask::Node {
                    node: expr,
                    parent_prec: my_prec,
                    is_right_operand_same_prec: false,
                });
            }
            UnaryOp::Percent => {
                let my_prec = 65u8;
                let need_parens = my_prec < parent_prec;
                if need_parens {
                    out.push('(');
                    tasks.push(FmtTask::PushChar(')'));
                }
                tasks.push(FmtTask::PushChar('%'));
                tasks.push(FmtTask::Node {
                    node: expr,
                    parent_prec: my_prec,
                    is_right_operand_same_prec: false,
                });
            }
        },
        ExprAst::BinaryOp { op, lhs, rhs } => {
            let my_prec = op.precedence();
            let force_union_parens = *op == BinaryOp::Union && parent_prec == 0;
            let need_parens =
                force_union_parens || my_prec < parent_prec || is_right_operand_same_prec;
            if need_parens {
                out.push('(');
                tasks.push(FmtTask::PushChar(')'));
            }
            let rhs_same_prec = matches!(
                rhs.as_ref(),
                ExprAst::BinaryOp { op: r_op, .. }
                    if r_op.precedence() == my_prec
                        && matches!(
                            op,
                            BinaryOp::Sub
                                | BinaryOp::Div
                                | BinaryOp::Pow
                                | BinaryOp::Eq
                                | BinaryOp::Ne
                                | BinaryOp::Lt
                                | BinaryOp::Le
                                | BinaryOp::Gt
                                | BinaryOp::Ge
                        )
            );
            tasks.push(FmtTask::Node {
                node: rhs,
                parent_prec: my_prec,
                is_right_operand_same_prec: rhs_same_prec,
            });
            if *op == BinaryOp::Union {
                tasks.push(FmtTask::PushChar(sep));
            } else {
                tasks.push(FmtTask::PushStr(op.as_str()));
            }
            tasks.push(FmtTask::Node {
                node: lhs,
                parent_prec: my_prec,
                is_right_operand_same_prec: false,
            });
        }
        ExprAst::FuncCall { func, args } => match func {
            BuiltinOrLambda::Named(name) => {
                let upper = name.to_ascii_uppercase();
                if upper == "LET" {
                    if openxml {
                        out.push_str("_xlfn.LET(");
                    } else {
                        out.push_str("LET(");
                    }
                    let base_len = lexical_params.len();
                    let pair_end = args.len().saturating_sub(1);
                    // Build forward sequence of tasks for LET arguments, then push in reverse onto `tasks`!
                    let mut seq: Vec<FmtTask<'a>> = Vec::with_capacity(args.len() * 3 + 2);
                    let mut i = 0;
                    while i < args.len() {
                        if i > 0 {
                            seq.push(FmtTask::PushChar(sep));
                        }
                        if i < pair_end && i % 2 == 0 {
                            if let Some(param_name) = extract_ident_name(&args[i]) {
                                let mut decl = String::new();
                                if openxml {
                                    decl.push_str("_xlpm.");
                                }
                                decl.push_str(param_name);
                                seq.push(FmtTask::PushOwned(decl));
                                if i + 1 < args.len() {
                                    seq.push(FmtTask::PushChar(sep));
                                    seq.push(FmtTask::Node {
                                        node: &args[i + 1],
                                        parent_prec: 0,
                                        is_right_operand_same_prec: false,
                                    });
                                }
                                seq.push(FmtTask::PushLexicalParam(param_name));
                                i += 2;
                                continue;
                            }
                        }
                        seq.push(FmtTask::Node {
                            node: &args[i],
                            parent_prec: 0,
                            is_right_operand_same_prec: false,
                        });
                        i += 1;
                    }
                    seq.push(FmtTask::TruncateLexicalParams(base_len));
                    seq.push(FmtTask::PushChar(')'));
                    for t in seq.into_iter().rev() {
                        tasks.push(t);
                    }
                    return;
                }
                if upper == "LAMBDA" {
                    if openxml {
                        out.push_str("_xlfn.LAMBDA(");
                    } else {
                        out.push_str("LAMBDA(");
                    }
                    let base_len = lexical_params.len();
                    let param_count = args.len().saturating_sub(1);
                    let mut seq: Vec<FmtTask<'a>> = Vec::with_capacity(args.len() * 2 + 2);
                    for (idx, arg) in args.iter().enumerate() {
                        if idx > 0 {
                            seq.push(FmtTask::PushChar(sep));
                        }
                        if idx < param_count {
                            if let Some(declared) = extract_ident_name(arg) {
                                let (param_name, optional) = split_lambda_param(declared);
                                let decl = match (openxml, optional) {
                                    (true, true) => format!("_xlop.{param_name}"),
                                    (true, false) => format!("_xlpm.{param_name}"),
                                    (false, _) => declared.to_string(),
                                };
                                seq.push(FmtTask::PushOwned(decl));
                                seq.push(FmtTask::PushLexicalParam(param_name));
                                continue;
                            }
                        }
                        seq.push(FmtTask::Node {
                            node: arg,
                            parent_prec: 0,
                            is_right_operand_same_prec: false,
                        });
                    }
                    seq.push(FmtTask::TruncateLexicalParams(base_len));
                    seq.push(FmtTask::PushChar(')'));
                    for t in seq.into_iter().rev() {
                        tasks.push(t);
                    }
                    return;
                }

                let is_param_fn = lexical_params
                    .iter()
                    .any(|p| excel_names_eq_ignore_case(p, name));
                if openxml {
                    if is_param_fn {
                        out.push_str("_xlpm.");
                        out.push_str(name);
                    } else {
                        out.push_str(openxml_function_prefix(&upper));
                        out.push_str(&upper);
                    }
                } else if is_param_fn {
                    out.push_str(name);
                } else {
                    out.push_str(&upper);
                }
                out.push('(');
                tasks.push(FmtTask::PushChar(')'));
                for (idx, arg) in args.iter().enumerate().rev() {
                    tasks.push(FmtTask::Node {
                        node: arg,
                        parent_prec: 0,
                        is_right_operand_same_prec: false,
                    });
                    if idx > 0 {
                        tasks.push(FmtTask::PushChar(sep));
                    }
                }
            }
            BuiltinOrLambda::Callee(callee) => {
                let wrap =
                    !matches!(callee.as_ref(), ExprAst::FuncCall { .. } | ExprAst::NameRef(_));
                tasks.push(FmtTask::PushChar(')'));
                for (idx, arg) in args.iter().enumerate().rev() {
                    tasks.push(FmtTask::Node {
                        node: arg,
                        parent_prec: 0,
                        is_right_operand_same_prec: false,
                    });
                    if idx > 0 {
                        tasks.push(FmtTask::PushChar(sep));
                    }
                }
                tasks.push(FmtTask::PushChar('('));
                if wrap {
                    tasks.push(FmtTask::PushChar(')'));
                }
                tasks.push(FmtTask::Node {
                    node: callee,
                    parent_prec: 0,
                    is_right_operand_same_prec: false,
                });
                if wrap {
                    tasks.push(FmtTask::PushChar('('));
                }
            }
        },
    }
}

fn extract_ident_name(expr: &ExprAst) -> Option<&str> {
    match expr {
        ExprAst::NameRef(s) => Some(s.as_ref()),
        _ => None,
    }
}

fn fmt_number(val: f64, culture: &NumberCulture, out: &mut String) {
    if !val.is_finite() {
        out.push_str(CellError::Num.as_str());
        return;
    }
    let clean = round_15_significant(val);
    if clean == 0.0 {
        out.push('0');
        return;
    }
    let mut s = clean.to_string();
    if culture.decimal_sep != '.' {
        if let Some(dot) = s.find('.') {
            let mut buf = [0u8; 4];
            s.replace_range(dot..dot + 1, culture.decimal_sep.encode_utf8(&mut buf));
        }
    }
    out.push_str(&s);
}

fn fmt_quoted_string(s: &str, out: &mut String) {
    out.push('"');
    for ch in s.chars() {
        if ch == '"' {
            out.push('"');
            out.push('"');
        } else {
            out.push(ch);
        }
    }
    out.push('"');
}

/// Resolves `BoundSheet` against `wb` for coordinate formatting:
/// - `Ok((Some(sheet_prefix), Option<&SheetStore>))` when the sheet reference is valid (or external `Named`).
/// - `Err(())` when `BoundSheet::Local(sid)` points to a worksheet that was deleted from `wb` (`#REF!`).
fn resolve_sheet_for_format<'a>(
    wb: &'a Workbook,
    owner_sheet: SheetId,
    sheet: &BoundSheet,
) -> Result<(Option<String>, Option<&'a SheetStore>), ()> {
    match sheet {
        BoundSheet::Current => Ok((None, wb.sheet(owner_sheet))),
        BoundSheet::Local(sid) => {
            let Some(st) = wb.sheet(*sid) else {
                return Err(());
            };
            let prefix = format!("{}!", quote_sheet_name(&st.name));
            Ok((Some(prefix), Some(st)))
        }
        BoundSheet::Named(name) => {
            let prefix = format!("{}!", quote_sheet_name(name));
            Ok((Some(prefix), wb.sheet_by_name(name)))
        }
        BoundSheet::External(raw) => Ok((Some(format_external_sheet_prefix(raw)), None)),
    }
}

fn fmt_cell_ref_core(
    wb: &Workbook,
    owner_sheet: SheetId,
    sheet: &BoundSheet,
    row: &BoundAxis<RowId>,
    col: &BoundAxis<ColId>,
    spill_range: bool,
    out: &mut String,
) {
    let Ok((prefix_opt, st_opt)) = resolve_sheet_for_format(wb, owner_sheet, sheet) else {
        out.push_str("#REF!");
        return;
    };

    // Preserve explicit `Kho!#REF!` / `[1]Sheet1!#REF!` when both axes were explicitly parsed as `Deleted` on a qualified sheet.
    if row.is_deleted() && col.is_deleted() {
        if let Some(prefix) = prefix_opt {
            if matches!(
                sheet,
                BoundSheet::Named(_) | BoundSheet::Local(_) | BoundSheet::External(_)
            ) {
                out.push_str(&prefix);
            }
        }
        out.push_str("#REF!");
        return;
    }

    let r_axis = st_opt.map(|s| &s.rows);
    let c_axis = st_opt.map(|s| &s.cols);
    let Some((vr, abs_r)) = row.resolve_index(r_axis, EXCEL_MAX_ROWS) else {
        out.push_str("#REF!");
        return;
    };
    let Some((vc, abs_c)) = col.resolve_index(c_axis, EXCEL_MAX_COLS) else {
        out.push_str("#REF!");
        return;
    };

    if let Some(prefix) = prefix_opt {
        out.push_str(&prefix);
    }
    out.push_str(&format_a1(vr, vc, abs_r, abs_c));
    if spill_range {
        out.push('#');
    }
}

#[allow(clippy::too_many_arguments)]
fn fmt_range_ref(
    wb: &Workbook,
    owner_sheet: SheetId,
    sheet: &BoundSheet,
    r1: &BoundAxis<RowId>,
    c1: &BoundAxis<ColId>,
    r2: &BoundAxis<RowId>,
    c2: &BoundAxis<ColId>,
    row_witness: &AxisSpanWitness<RowId>,
    col_witness: &AxisSpanWitness<ColId>,
    out: &mut String,
) {
    let Ok((prefix_opt, st_opt)) = resolve_sheet_for_format(wb, owner_sheet, sheet) else {
        out.push_str("#REF!");
        return;
    };
    let r_axis = st_opt.map(|s| &s.rows);
    let c_axis = st_opt.map(|s| &s.cols);

    // Case 1: Full-column reference `D:D` or `$D:$F` (`r1` & `r2` are `WholeAxis`)
    if r1.is_whole_axis() && r2.is_whole_axis() {
        let Some(((vc1, abs_c1), (vc2, abs_c2))) =
            resolve_range_axis_pair(c1, c2, col_witness, c_axis, EXCEL_MAX_COLS)
        else {
            out.push_str("#REF!");
            return;
        };
        let ((lo_c, lo_abs), (hi_c, hi_abs)) = if vc1 <= vc2 {
            ((vc1, abs_c1), (vc2, abs_c2))
        } else {
            ((vc2, abs_c2), (vc1, abs_c1))
        };
        if let Some(prefix) = prefix_opt {
            out.push_str(&prefix);
        }
        if lo_abs {
            out.push('$');
        }
        out.push_str(&col_index_to_letters(lo_c));
        out.push(':');
        if hi_abs {
            out.push('$');
        }
        out.push_str(&col_index_to_letters(hi_c));
        return;
    }

    // Case 2: Full-row reference `5:5` or `$5:$10` (`c1` & `c2` are `WholeAxis`)
    if c1.is_whole_axis() && c2.is_whole_axis() {
        let Some(((vr1, abs_r1), (vr2, abs_r2))) =
            resolve_range_axis_pair(r1, r2, row_witness, r_axis, EXCEL_MAX_ROWS)
        else {
            out.push_str("#REF!");
            return;
        };
        let ((lo_r, lo_abs), (hi_r, hi_abs)) = if vr1 <= vr2 {
            ((vr1, abs_r1), (vr2, abs_r2))
        } else {
            ((vr2, abs_r2), (vr1, abs_r1))
        };
        if let Some(prefix) = prefix_opt {
            out.push_str(&prefix);
        }
        if lo_abs {
            out.push('$');
        }
        out.push_str(&(lo_r as u64 + 1).to_string());
        out.push(':');
        if hi_abs {
            out.push('$');
        }
        out.push_str(&(hi_r as u64 + 1).to_string());
        return;
    }

    // Case 3: Standard rectangular range `A1:B10`
    let (Some(((vr1, abs_r1), (vr2, abs_r2))), Some(((vc1, abs_c1), (vc2, abs_c2)))) = (
        resolve_range_axis_pair(r1, r2, row_witness, r_axis, EXCEL_MAX_ROWS),
        resolve_range_axis_pair(c1, c2, col_witness, c_axis, EXCEL_MAX_COLS),
    ) else {
        out.push_str("#REF!");
        return;
    };

    let ((top_r, top_abs), (bot_r, bot_abs)) = if vr1 <= vr2 {
        ((vr1, abs_r1), (vr2, abs_r2))
    } else {
        ((vr2, abs_r2), (vr1, abs_r1))
    };
    let ((left_c, left_abs), (right_c, right_abs)) = if vc1 <= vc2 {
        ((vc1, abs_c1), (vc2, abs_c2))
    } else {
        ((vc2, abs_c2), (vc1, abs_c1))
    };

    if let Some(prefix) = prefix_opt {
        out.push_str(&prefix);
    }
    out.push_str(&format_a1(top_r, left_c, top_abs, left_abs));
    out.push(':');
    out.push_str(&format_a1(bot_r, right_c, bot_abs, right_abs));
}

/// Resolves a [`TableDef`] to its current live `(VisualRect, effective_totals_row_count)` on `sheet`.
/// Returns `None` if the header row (when `header_row_count > 0`) or all rows/columns were deleted.
pub fn resolve_table_visual_rect(sheet: &SheetStore, table: &TableDef) -> Option<(VisualRect, u32)> {
    let header_vr = if table.header_row_count > 0 {
        Some(sheet.rows.index_of(table.range.start_row)?)
    } else {
        None
    };

    let (top_row, bottom_row) = match (
        sheet.rows.index_of(table.range.start_row),
        sheet.rows.index_of(table.range.end_row),
    ) {
        (Some(r1), Some(r2)) => (r1.min(r2), r1.max(r2)),
        _ => {
            let mut lo: Option<u32> = None;
            let mut hi: Option<u32> = None;
            for (vr, rid) in sheet.rows.iter() {
                if rid.0 >= table.range.start_row.0 && rid.0 <= table.range.end_row.0 {
                    lo = Some(lo.map_or(vr, |cur| cur.min(vr)));
                    hi = Some(hi.map_or(vr, |cur| cur.max(vr)));
                }
            }
            (lo?, hi?)
        }
    };
    if let Some(h_vr) = header_vr {
        if h_vr != top_row {
            return None;
        }
    }

    let totals_deleted =
        table.totals_row_count > 0 && sheet.rows.index_of(table.range.end_row).is_none();
    let effective_totals = if totals_deleted {
        0
    } else {
        table.totals_row_count
    };

    let (left_col, right_col) = match (
        sheet.cols.index_of(table.range.start_col),
        sheet.cols.index_of(table.range.end_col),
    ) {
        (Some(c1), Some(c2)) => (c1.min(c2), c1.max(c2)),
        _ => {
            let mut lo: Option<u32> = None;
            let mut hi: Option<u32> = None;
            for col_def in &table.columns {
                if let Some(vc) = sheet.cols.index_of(col_def.col) {
                    lo = Some(lo.map_or(vc, |cur| cur.min(vc)));
                    hi = Some(hi.map_or(vc, |cur| cur.max(vc)));
                }
            }
            for (vc, cid) in sheet.cols.iter() {
                if cid.0 >= table.range.start_col.0 && cid.0 <= table.range.end_col.0 {
                    lo = Some(lo.map_or(vc, |cur| cur.min(vc)));
                    hi = Some(hi.map_or(vc, |cur| cur.max(vc)));
                }
            }
            (lo?, hi?)
        }
    };

    Some((
        VisualRect {
            top_row,
            left_col,
            bottom_row,
            right_col,
        },
        effective_totals,
    ))
}

/// Extracts the live header text for a column at `(header_row, col_idx)` when `header_row_count > 0`.
pub fn live_table_header_text(
    wb: &Workbook,
    sheet: &SheetStore,
    header_row: u32,
    col_idx: u32,
) -> Option<String> {
    match sheet.get_value_at(header_row, col_idx) {
        CellValue::Text(sid) => {
            let s = wb.strings.get(sid).trim();
            if s.is_empty() {
                None
            } else {
                Some(s.to_string())
            }
        }
        CellValue::Number(n) if n.is_finite() => Some(format!("{}", round_15_significant(n))),
        CellValue::Bool(b) => Some(if b { "TRUE" } else { "FALSE" }.to_string()),
        _ => None,
    }
}

/// Resolves the live unique name of a table column `col_id` (consistent across worksheet headers,
/// `table*.xml`, and structured formula references).
pub fn resolve_table_column_live_name(
    wb: &Workbook,
    sheet: &SheetStore,
    table: &TableDef,
    table_rect: VisualRect,
    col_id: ColId,
) -> Option<String> {
    let vc = sheet.cols.index_of(col_id)?;
    if vc < table_rect.left_col || vc > table_rect.right_col {
        return None;
    }
    let resolved = rspreadsheet_model::resolve_table_column_names(
        wb,
        sheet,
        table,
        table_rect,
        |n| format!("{}", round_15_significant(n)),
    );
    resolved
        .into_iter()
        .find(|&(_, cid, _)| cid == col_id)
        .map(|(_, _, name)| name)
}

/// Finds a column's `(visual_col, ColId)` inside `table` by its canonical unique name
/// (case-insensitive), falling back to stored `TableColumnDef::name` only when no live column
/// matches.
pub fn find_table_column_by_name(
    wb: &Workbook,
    sheet: &SheetStore,
    table: &TableDef,
    table_rect: VisualRect,
    col_name: &str,
) -> Option<(u32, ColId)> {
    let resolved = rspreadsheet_model::resolve_table_column_names(
        wb,
        sheet,
        table,
        table_rect,
        |n| format!("{}", round_15_significant(n)),
    );
    if let Some((vc, cid, _)) = resolved
        .into_iter()
        .find(|(_, _, name)| excel_names_eq_ignore_case(name, col_name))
    {
        return Some((vc, cid));
    }
    for col_def in &table.columns {
        if excel_names_eq_ignore_case(&col_def.name, col_name) {
            if let Some(vc) = sheet.cols.index_of(col_def.col) {
                if vc >= table_rect.left_col && vc <= table_rect.right_col {
                    return Some((vc, col_def.col));
                }
            }
        }
    }
    None
}

/// Finds the target `(SheetStore, TableDef, VisualRect, effective_totals_row_count)` for a
/// structured table reference.
pub fn find_table_for_structured_ref<'a>(
    wb: &'a Workbook,
    owner_sheet: SheetId,
    owner_vr_vc: Option<(u32, u32)>,
    table_name: &str,
    table_sheet: Option<SheetId>,
    table_id: Option<u32>,
) -> Option<(&'a SheetStore, &'a TableDef, VisualRect, u32)> {
    if table_name.is_empty() {
        let sh = wb.sheet(owner_sheet)?;
        if let Some((vr, vc)) = owner_vr_vc {
            for tbl in &sh.tables {
                if let Some((rect, eff_tot)) = resolve_table_visual_rect(sh, tbl) {
                    if rect.contains(vr, vc) {
                        return Some((sh, tbl, rect, eff_tot));
                    }
                }
            }
            // An unqualified structured reference (`[@Col]` / `[Col]`) is only valid when the
            // owning cell lies inside a table on this worksheet.
            return None;
        }
        if let Some(tid) = table_id {
            if let Some(tbl) = sh.tables.iter().find(|t| t.id == tid) {
                let (rect, eff_tot) = resolve_table_visual_rect(sh, tbl)?;
                return Some((sh, tbl, rect, eff_tot));
            }
            return None;
        }
        if sh.tables.len() == 1 {
            let tbl = &sh.tables[0];
            let (rect, eff_tot) = resolve_table_visual_rect(sh, tbl)?;
            return Some((sh, tbl, rect, eff_tot));
        }
        return None;
    }

    if let (Some(sid), Some(tid)) = (table_sheet, table_id) {
        if let Some(sh) = wb.sheet(sid) {
            if let Some(tbl) = sh.tables.iter().find(|t| t.id == tid) {
                let (rect, eff_tot) = resolve_table_visual_rect(sh, tbl)?;
                return Some((sh, tbl, rect, eff_tot));
            }
        }
    }

    for sh in &wb.sheets {
        for tbl in &sh.tables {
            if excel_names_eq_ignore_case(&tbl.name, table_name)
                || excel_names_eq_ignore_case(&tbl.display_name, table_name)
            {
                let (rect, eff_tot) = resolve_table_visual_rect(sh, tbl)?;
                return Some((sh, tbl, rect, eff_tot));
            }
        }
    }
    None
}

/// Resolves an [`ExprAst::StructuredRef`] to `(target_sheet_id, VisualRect)` for evaluation or
/// dependency registration.
#[allow(clippy::too_many_arguments)]
pub fn resolve_structured_ref_rect(
    wb: &Workbook,
    owner_coord: CellCoord,
    table_name: &str,
    table_sheet: Option<SheetId>,
    table_id: Option<u32>,
    item_spec: StructuredItemSpec,
    col_start_name: Option<&str>,
    col_start_id: Option<ColId>,
    col_end_name: Option<&str>,
    col_end_id: Option<ColId>,
) -> Result<(SheetId, VisualRect), CellError> {
    let owner_vr_vc = wb.sheet(owner_coord.sheet).and_then(|sh| {
        Some((
            sh.rows.index_of(owner_coord.row)?,
            sh.cols.index_of(owner_coord.col)?,
        ))
    });
    let Some((sheet, table, table_rect, eff_totals)) = find_table_for_structured_ref(
        wb,
        owner_coord.sheet,
        owner_vr_vc,
        table_name,
        table_sheet,
        table_id,
    ) else {
        if table_name.is_empty() && owner_vr_vc.is_some() {
            let table_still_exists = table_id.is_some_and(|tid| {
                wb.sheet(owner_coord.sheet)
                    .is_some_and(|sh| sh.tables.iter().any(|t| t.id == tid))
            });
            if table_id.is_some() && !table_still_exists {
                return Err(CellError::Ref);
            }
            return Err(CellError::Name);
        }
        return Err(if table_id.is_some() {
            CellError::Ref
        } else {
            CellError::Name
        });
    };

    let hdr_rows = table.header_row_count;
    let tot_rows = eff_totals;
    let data_top = table_rect.top_row.saturating_add(hdr_rows);
    let data_bottom_excl = table_rect
        .bottom_row
        .saturating_add(1)
        .saturating_sub(tot_rows);

    let sem = item_spec.semantic_bits();
    let (top_row, bottom_row) = if sem == StructuredItemSpec::NONE.0 || sem == StructuredItemSpec::DATA.0 {
        if data_top >= data_bottom_excl {
            return Err(CellError::Ref);
        }
        (data_top, data_bottom_excl - 1)
    } else if sem == StructuredItemSpec::ALL.0 {
        (table_rect.top_row, table_rect.bottom_row)
    } else if sem == StructuredItemSpec::HEADERS.0 {
        if hdr_rows == 0 {
            return Err(CellError::Ref);
        }
        let h_end = table_rect
            .top_row
            .saturating_add(hdr_rows - 1)
            .min(table_rect.bottom_row);
        (table_rect.top_row, h_end)
    } else if sem == StructuredItemSpec::TOTALS.0 {
        if tot_rows == 0 {
            return Err(CellError::Ref);
        }
        let t_start = table_rect
            .bottom_row
            .saturating_add(1)
            .saturating_sub(tot_rows)
            .max(table_rect.top_row);
        (t_start, table_rect.bottom_row)
    } else if sem == (StructuredItemSpec::HEADERS.0 | StructuredItemSpec::DATA.0) {
        if data_bottom_excl <= table_rect.top_row {
            return Err(CellError::Ref);
        }
        (table_rect.top_row, data_bottom_excl - 1)
    } else if sem == (StructuredItemSpec::DATA.0 | StructuredItemSpec::TOTALS.0) {
        // Without a totals row this is the data alone.
        (data_top.min(table_rect.bottom_row), table_rect.bottom_row)
    } else if sem == StructuredItemSpec::THIS_ROW.0 {
        if owner_coord.sheet != sheet.id {
            return Err(CellError::Value);
        }
        let Some((vr, _)) = owner_vr_vc else {
            return Err(CellError::Value);
        };
        if vr < data_top || vr >= data_bottom_excl {
            return Err(CellError::Value);
        }
        (vr, vr)
    } else {
        return Err(CellError::Ref);
    };

    let resolve_col = |cid_opt: Option<ColId>, cname_opt: Option<&str>| -> Result<u32, CellError> {
        if let Some(cid) = cid_opt {
            let vc = sheet.cols.index_of(cid).ok_or(CellError::Ref)?;
            if vc < table_rect.left_col || vc > table_rect.right_col {
                return Err(CellError::Ref);
            }
            return Ok(vc);
        }
        if let Some(cname) = cname_opt {
            let (vc, _) = find_table_column_by_name(wb, sheet, table, table_rect, cname)
                .ok_or(CellError::Ref)?;
            return Ok(vc);
        }
        Err(CellError::Ref)
    };

    let (left_col, right_col) = match (
        col_start_id.is_some() || col_start_name.is_some(),
        col_end_id.is_some() || col_end_name.is_some(),
    ) {
        (false, false) => (table_rect.left_col, table_rect.right_col),
        (true, false) => {
            let c1 = resolve_col(col_start_id, col_start_name)?;
            (c1, c1)
        }
        (true, true) => {
            let c1 = resolve_col(col_start_id, col_start_name)?;
            let c2 = resolve_col(col_end_id, col_end_name)?;
            (c1.min(c2), c1.max(c2))
        }
        (false, true) => return Err(CellError::Ref),
    };

    Ok((
        sheet.id,
        VisualRect {
            top_row,
            left_col,
            bottom_row,
            right_col,
        },
    ))
}

fn escape_structured_ref_col_name(name: &str, out: &mut String) {
    for ch in name.chars() {
        if matches!(ch, '\'' | '[' | ']' | '#' | '@') {
            out.push('\'');
        }
        out.push(ch);
    }
}

fn needs_inner_brackets_after_at(name: &str) -> bool {
    rspreadsheet_model::table_col_needs_inner_brackets_after_at(name)
}

#[allow(clippy::too_many_arguments)]
fn fmt_structured_ref(
    wb: &Workbook,
    owner_sheet: SheetId,
    openxml: bool,
    table_name: &str,
    table_sheet: Option<SheetId>,
    table_id: Option<u32>,
    item_spec: StructuredItemSpec,
    col_start_name: Option<&str>,
    col_start_id: Option<ColId>,
    col_end_name: Option<&str>,
    col_end_id: Option<ColId>,
    out: &mut String,
) {
    let resolved_tbl =
        find_table_for_structured_ref(wb, owner_sheet, None, table_name, table_sheet, table_id);

    if table_id.is_some() && resolved_tbl.is_none() {
        out.push_str("#REF!");
        return;
    }

    let live_table_name: &str = if table_name.is_empty() {
        ""
    } else if let Some((_, tbl, _, _)) = resolved_tbl {
        &tbl.name
    } else {
        table_name
    };

    let resolve_live_col_name = |cid_opt: Option<ColId>, fallback: Option<&str>| -> Option<String> {
        if let Some(cid) = cid_opt {
            if let Some((sh, tbl, rect, _)) = resolved_tbl {
                return resolve_table_column_live_name(wb, sh, tbl, rect, cid);
            }
            return None;
        }
        fallback.map(str::to_string)
    };

    let c1_live = if col_start_id.is_some() || col_start_name.is_some() {
        match resolve_live_col_name(col_start_id, col_start_name) {
            Some(name) => Some(name),
            None => {
                out.push_str("#REF!");
                return;
            }
        }
    } else {
        None
    };

    let c2_live = if col_end_id.is_some() || col_end_name.is_some() {
        match resolve_live_col_name(col_end_id, col_end_name) {
            Some(name) => Some(name),
            None => {
                out.push_str("#REF!");
                return;
            }
        }
    } else {
        None
    };

    out.push_str(live_table_name);
    let sem = item_spec.semantic_bits();

    // Implicit #Data (no item specifier)
    if sem == StructuredItemSpec::NONE.0 {
        match (c1_live.as_deref(), c2_live.as_deref()) {
            (None, None) => out.push_str("[]"),
            (Some(c1), None) => {
                out.push('[');
                escape_structured_ref_col_name(c1, out);
                out.push(']');
            }
            (Some(c1), Some(c2)) => {
                out.push_str("[[");
                escape_structured_ref_col_name(c1, out);
                out.push_str("]:[");
                escape_structured_ref_col_name(c2, out);
                out.push_str("]]");
            }
            (None, Some(_)) => out.push_str("#REF!"),
        }
        return;
    }

    // Shorthand `@` syntax for `#This Row` is display-only in Excel; OpenXML `<f>` requires
    // canonical `[#This Row]` / `[[#This Row],[Col]]` (Excel parses `@` inside `<f>` as `#REF!`).
    if !openxml
        && sem == StructuredItemSpec::THIS_ROW.0
        && !item_spec.contains(StructuredItemSpec::EXPLICIT_THIS_ROW)
    {
        match (c1_live.as_deref(), c2_live.as_deref()) {
            (None, None) => out.push_str("[@]"),
            (Some(c1), None) => {
                if needs_inner_brackets_after_at(c1) {
                    out.push_str("[@[");
                    escape_structured_ref_col_name(c1, out);
                    out.push_str("]]");
                } else {
                    out.push_str("[@");
                    out.push_str(c1);
                    out.push(']');
                }
            }
            (Some(c1), Some(c2)) => {
                out.push_str("[@[");
                escape_structured_ref_col_name(c1, out);
                out.push_str("]:[");
                escape_structured_ref_col_name(c2, out);
                out.push_str("]]");
            }
            (None, Some(_)) => out.push_str("#REF!"),
        }
        return;
    }

    let mut tags: Vec<&'static str> = Vec::with_capacity(2);
    if item_spec.contains(StructuredItemSpec::ALL) {
        tags.push("#All");
    }
    if item_spec.contains(StructuredItemSpec::HEADERS) {
        tags.push("#Headers");
    }
    if item_spec.contains(StructuredItemSpec::DATA) {
        tags.push("#Data");
    }
    if item_spec.contains(StructuredItemSpec::TOTALS) {
        tags.push("#Totals");
    }
    if item_spec.contains(StructuredItemSpec::THIS_ROW) {
        tags.push("#This Row");
    }

    if tags.len() == 1 && c1_live.is_none() {
        out.push('[');
        out.push_str(tags[0]);
        out.push(']');
        return;
    }

    out.push('[');
    for (idx, tag) in tags.iter().enumerate() {
        if idx > 0 {
            out.push(',');
        }
        out.push('[');
        out.push_str(tag);
        out.push(']');
    }
    if let Some(c1) = c1_live.as_deref() {
        if !tags.is_empty() {
            out.push(',');
        }
        out.push('[');
        escape_structured_ref_col_name(c1, out);
        out.push(']');
        if let Some(c2) = c2_live.as_deref() {
            out.push_str(":[");
            escape_structured_ref_col_name(c2, out);
            out.push(']');
        }
    }
    out.push(']');
}

#[cfg(test)]
mod size_tests {
    use super::*;

    #[test]
    fn expr_ast_and_bound_axis_stay_compact() {
        let bound_row = std::mem::size_of::<BoundAxis<RowId>>();
        let bound_col = std::mem::size_of::<BoundAxis<ColId>>();
        let expr_size = std::mem::size_of::<ExprAst>();
        assert!(
            bound_row <= 16,
            "BoundAxis<RowId> grew to {bound_row} B (budget <= 16 B)"
        );
        assert!(
            bound_col <= 16,
            "BoundAxis<ColId> grew to {bound_col} B (budget <= 16 B)"
        );
        assert!(
            expr_size <= 48,
            "ExprAst grew to {expr_size} B (budget <= 48 B on 64-bit)"
        );
        #[cfg(target_arch = "wasm32")]
        assert!(
            expr_size <= 40,
            "ExprAst grew to {expr_size} B (budget <= 40 B on wasm32)"
        );
    }
}
