//! Row and column groups (the outline), worked out from the level each line carries.
//!
//! A group is shut when all its lines are hidden and its summary line says so
//! ([`AxisMetric::collapsed`]). Many programs leave that mark out, so lines hidden by hand also count
//! as shut, but lines that only a filter hides never do. A summary line that is itself hidden inside
//! an outer group is asked for its mark alone, because there everything is hidden anyway.

use std::sync::Arc;

use crate::axis::{AxisIndex, AxisMetric};
use crate::compact_sort::CompactSort;
use crate::ids::{SheetId, StableAxisId};
use crate::workbook::UnknownPartsStore;

/// Excel's deepest outline level.
pub const MAX_OUTLINE_LEVEL: u8 = 7;

/// Bits of [`UnknownPartsStore::outline_flags`]: what `<outlinePr>` says when it differs from the
/// default.
pub const OUTLINE_SUMMARY_ABOVE: u8 = 1;
pub const OUTLINE_SUMMARY_LEFT: u8 = 2;
pub const OUTLINE_APPLY_STYLES: u8 = 4;

/// Not a part of the file: the writer leaves everything below this folder out.
const OUTLINE_FLAGS_PATH: &str = "__rspreadsheet_internal__/outline.bin";

/// Neighbouring lines of level `level` or deeper.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct OutlineGroup {
    pub level: u8,
    pub first: u32,
    pub last: u32,
    /// Line with the button. `None` when the group touches the edge of the sheet.
    pub summary: Option<u32>,
    pub collapsed: bool,
}

struct OpenGroup {
    first: u32,
    all_hidden: bool,
    any_by_hand: bool,
}

/// Lines with an outline level or the mark of a shut group, in visual order.
pub fn outline_lines<Id: StableAxisId>(axis: &AxisIndex<Id>) -> Vec<(u32, AxisMetric)> {
    let mut lines: Vec<(u32, AxisMetric)> = axis
        .custom_metric_ids()
        .filter_map(|id| {
            let metric = axis.metric_of(id);
            if metric.outline_level == 0 && !metric.collapsed {
                return None;
            }
            Some((axis.index_of(id)?, metric))
        })
        .collect();
    lines.compact_sort_by_key(|&(index, _)| index);
    lines
}

/// All groups of an axis. Those of one level are in visual order; an inner group comes before the
/// outer one it ends with. `summary_first` is set when summaries stand above or left of their group.
pub fn outline_groups<Id: StableAxisId>(axis: &AxisIndex<Id>, summary_first: bool) -> Vec<OutlineGroup> {
    groups_of_lines(&outline_lines(axis), axis.len(), summary_first, &|index| {
        axis.id_at(index).map(|id| axis.metric_of(id))
    })
}

/// [`outline_groups`] of `lines`, which hold at least every line with a level. `metric_at` is asked for
/// the summary lines.
pub fn groups_of_lines(
    lines: &[(u32, AxisMetric)],
    len: u32,
    summary_first: bool,
    metric_at: &dyn Fn(u32) -> Option<AxisMetric>,
) -> Vec<OutlineGroup> {
    let mut groups = Vec::new();
    let mut open: Vec<OpenGroup> = Vec::new();
    let mut close = |open: &mut Vec<OpenGroup>, down_to: usize, last: u32| {
        while open.len() > down_to {
            let level = open.len() as u8;
            let Some(group) = open.pop() else { break };
            let summary = if summary_first {
                group.first.checked_sub(1)
            } else {
                Some(last + 1).filter(|&index| index < len)
            };
            let metric = summary.and_then(metric_at);
            let marked = metric.map_or(false, |m| m.collapsed);
            let enclosed = metric.map_or(false, |m| m.hidden && m.outline_level > 0);
            groups.push(OutlineGroup {
                level,
                first: group.first,
                last,
                summary,
                collapsed: group.all_hidden && (marked || (group.any_by_hand && !enclosed)),
            });
        }
    };
    let mut previous = 0;
    for &(index, metric) in lines {
        let level = usize::from(metric.outline_level.min(MAX_OUTLINE_LEVEL));
        let kept = if index == previous + 1 { level } else { 0 };
        close(&mut open, kept, previous);
        while open.len() < level {
            open.push(OpenGroup {
                first: index,
                all_hidden: true,
                any_by_hand: false,
            });
        }
        for group in &mut open {
            group.all_hidden &= metric.hidden;
            group.any_by_hand |= metric.hidden_by_hand;
        }
        previous = index;
    }
    close(&mut open, 0, previous);
    groups
}

impl AxisMetric {
    /// Flag byte of the shared-editing formats. Peers from before outlines reject unknown bits, so the
    /// mark of a hidden summary line is sent as "hidden" without a reason, which they read as hidden.
    /// A visible line needs no mark: its group is known to be shut from the hidden lines.
    pub const fn wire_flags(self) -> u8 {
        let marked = self.collapsed
            && self.hidden
            && self.hidden_by_hand
            && !self.hidden_by_filter
            && self.outline_level > 0;
        self.explicitly_sized as u8
            | (self.hidden as u8) << 1
            | ((self.hidden_by_hand && !marked) as u8) << 2
            | (self.hidden_by_filter as u8) << 3
    }

    /// Reads what [`Self::wire_flags`] wrote; `None` for unknown bits.
    pub const fn from_wire(size_px: u16, flags: u8, outline_level: u8) -> Option<Self> {
        if flags & !0x0F != 0 {
            return None;
        }
        let marked = flags & 0x0E == 0x02 && outline_level > 0;
        Some(Self {
            size_px,
            explicitly_sized: flags & 0x01 != 0,
            hidden: flags & 0x02 != 0,
            hidden_by_hand: flags & 0x04 != 0 || marked,
            hidden_by_filter: flags & 0x08 != 0,
            outline_level,
            collapsed: marked,
        })
    }
}

impl UnknownPartsStore {
    /// `OUTLINE_*` bits of a sheet. They travel with the preserved parts, which every shared copy of
    /// the workbook already carries.
    pub fn outline_flags(&self, sheet: SheetId) -> u8 {
        self.raw_zip_entries
            .get(OUTLINE_FLAGS_PATH)
            .and_then(|raw| raw.chunks_exact(3).find(|r| is_of(r, sheet)))
            .map_or(0, |r| r[2])
    }

    pub fn set_outline_flags(&mut self, sheet: SheetId, flags: u8) {
        if self.outline_flags(sheet) == flags {
            return;
        }
        let old = self.raw_zip_entries.remove(OUTLINE_FLAGS_PATH);
        let mut raw: Vec<u8> = Vec::new();
        for record in old.iter().flat_map(|raw| raw.chunks_exact(3)) {
            if !is_of(record, sheet) {
                raw.extend_from_slice(record);
            }
        }
        if flags != 0 {
            raw.extend_from_slice(&sheet.0.to_le_bytes());
            raw.push(flags);
        }
        if !raw.is_empty() {
            self.raw_zip_entries.insert(OUTLINE_FLAGS_PATH.to_owned(), Arc::from(raw));
        }
    }
}

fn is_of(record: &[u8], sheet: SheetId) -> bool {
    record[..2] == sheet.0.to_le_bytes()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::ids::RowId;

    fn axis(lines: &[(u8, bool, bool)]) -> AxisIndex<RowId> {
        let mut axis = AxisIndex::with_len(30, lines.len() as u32);
        for (i, &(level, hidden, collapsed)) in lines.iter().enumerate() {
            let id = axis.id_at(i as u32).unwrap();
            let metric = AxisMetric {
                outline_level: level,
                hidden,
                hidden_by_hand: hidden,
                collapsed,
                ..AxisMetric::default_for(30)
            };
            axis.set_metric(id, metric);
        }
        axis
    }

    fn shown(groups: &[OutlineGroup]) -> Vec<(u8, u32, u32, Option<u32>, bool)> {
        groups
            .iter()
            .map(|g| (g.level, g.first, g.last, g.summary, g.collapsed))
            .collect()
    }

    #[test]
    fn nested_groups_and_their_summaries() {
        let rows = axis(&[
            (0, false, false),
            (2, false, false),
            (2, false, false),
            (1, false, false),
            (2, true, false),
            (1, false, false),
            (0, false, false),
        ]);
        assert_eq!(
            shown(&outline_groups(&rows, false)),
            [(2, 1, 2, Some(3), false), (2, 4, 4, Some(5), true), (1, 1, 5, Some(6), false)]
        );
        assert_eq!(
            shown(&outline_groups(&rows, true)),
            [(2, 1, 2, Some(0), false), (2, 4, 4, Some(3), true), (1, 1, 5, Some(0), false)]
        );
    }

    #[test]
    fn groups_at_the_edges_and_apart() {
        let rows = axis(&[(1, false, false), (0, false, false), (3, false, false)]);
        assert_eq!(
            shown(&outline_groups(&rows, false)),
            [
                (1, 0, 0, Some(1), false),
                (3, 2, 2, None, false),
                (2, 2, 2, None, false),
                (1, 2, 2, None, false)
            ]
        );
        assert!(outline_groups(&axis(&[(0, true, false)]), false).is_empty());
    }

    #[test]
    fn inner_group_inside_a_shut_one_goes_by_its_mark() {
        for marked in [false, true] {
            let rows = axis(&[(2, true, false), (1, true, marked), (0, false, false)]);
            assert_eq!(
                shown(&outline_groups(&rows, false)),
                [(2, 0, 0, Some(1), marked), (1, 0, 1, Some(2), true)]
            );
        }
    }

    #[test]
    fn a_filter_does_not_shut_a_group() {
        let mut rows = axis(&[(1, true, false), (1, true, false), (0, false, false)]);
        for index in 0..2 {
            let id = rows.id_at(index).unwrap();
            let mut metric = rows.metric_of(id);
            metric.hidden_by_hand = false;
            metric.hidden_by_filter = true;
            rows.set_metric(id, metric);
        }
        assert!(!outline_groups(&rows, false)[0].collapsed);
        let id = rows.id_at(2).unwrap();
        rows.set_metric(id, AxisMetric { collapsed: true, ..rows.metric_of(id) });
        assert!(outline_groups(&rows, false)[0].collapsed);
    }

    #[test]
    fn wire_flags_stay_within_the_bits_old_peers_accept() {
        for bits in 0..64u8 {
            let metric = AxisMetric {
                size_px: 30,
                explicitly_sized: bits & 1 != 0,
                hidden: bits & 2 != 0,
                hidden_by_hand: bits & 4 != 0,
                hidden_by_filter: bits & 8 != 0,
                collapsed: bits & 16 != 0,
                outline_level: bits >> 5,
            };
            let flags = metric.wire_flags();
            assert_eq!(flags & !0x0F, 0);
            assert_eq!(flags & 0x02 != 0, metric.hidden);
            let read = AxisMetric::from_wire(30, flags, metric.outline_level).unwrap();
            let marked = bits & 0x3E == 0x36;
            let legacy = bits & 0x2E == 0x22;
            assert_eq!(read.collapsed, marked || legacy, "{metric:?}");
            assert_eq!(read.hidden_by_hand, metric.hidden_by_hand || legacy, "{metric:?}");
        }
        assert_eq!(AxisMetric::from_wire(30, 0x10, 0), None);
    }

    #[test]
    fn flags_are_kept_per_sheet() {
        let mut parts = UnknownPartsStore::default();
        parts.set_outline_flags(SheetId(1), OUTLINE_SUMMARY_ABOVE);
        parts.set_outline_flags(SheetId(300), OUTLINE_SUMMARY_LEFT);
        parts.set_outline_flags(SheetId(1), OUTLINE_APPLY_STYLES);
        assert_eq!(parts.outline_flags(SheetId(1)), OUTLINE_APPLY_STYLES);
        assert_eq!(parts.outline_flags(SheetId(300)), OUTLINE_SUMMARY_LEFT);
        assert_eq!(parts.outline_flags(SheetId(2)), 0);
        parts.set_outline_flags(SheetId(1), 0);
        parts.set_outline_flags(SheetId(300), 0);
        assert!(parts.raw_zip_entries.is_empty());
    }
}
