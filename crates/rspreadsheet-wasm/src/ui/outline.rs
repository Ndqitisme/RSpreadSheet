//! Row and column groups: grouping, and hiding or showing the detail under a summary line.

use rspreadsheet_model::{
    groups_of_lines, outline_lines, AxisIndex, OutlineGroup, StableAxisId, MAX_OUTLINE_LEVEL,
    OUTLINE_SUMMARY_LEFT,
};

use super::*;

// Values of `action`.
const GROUP: u8 = 0;
const UNGROUP: u8 = 1;
pub(crate) const CLEAR: u8 = 2;
pub(crate) const SHOW_DETAIL: u8 = 3;
const HIDE_DETAIL: u8 = 4;
const OPEN: u8 = 5;
const SHUT: u8 = 6;
const SHOW_LEVELS: u8 = 7;

type Lines = Vec<(u32, AxisMetric)>;

#[wasm_bindgen]
impl WorkbookEngine {
    /// Groups of the rows (`cols` false) or columns: whether summaries come first, then level, first
    /// line, last line, summary line (`u32::MAX` for none) and whether it is shut for each.
    #[must_use]
    pub fn outline(&self, sheet: u16, cols: bool) -> Vec<u32> {
        if self.sheet_id_at(sheet).is_none() {
            return vec![0];
        }
        let mut out = vec![u32::from(self.summary_first(sheet, cols))];
        for g in self.groups(sheet, cols, &self.lines(sheet, cols)) {
            let summary = g.summary.unwrap_or(u32::MAX);
            out.extend([u32::from(g.level), g.first, g.last, summary, u32::from(g.collapsed)]);
        }
        out
    }

    /// Changes the groups of the given rows and columns: groups (0) or ungroups (1) them, clears their
    /// levels (2), shows (3) or hides (4) the detail they belong to, opens (5) or shuts (6) the group
    /// of `level` that starts there, or shows everything up to `level` (7). Returns whether anything
    /// changed.
    pub fn edit_outline(
        &mut self,
        sheet: u16,
        rows: &[u32],
        cols: &[u32],
        action: u8,
        level: u8,
        now_ms: f64,
    ) -> Result<bool, JsValue> {
        self.edit_outline_native(sheet, rows, cols, action, level, now_ms)
            .map_err(js_err)
    }
}

/// Tells whether lines asked for in ascending order lie in a shut group.
struct Shut {
    groups: Vec<(u32, u32)>,
    next: usize,
    /// First line after the groups passed so far.
    end: u32,
}

impl Shut {
    fn new(groups: &[OutlineGroup]) -> Self {
        Self { groups: shut_extents(groups), next: 0, end: 0 }
    }

    fn is_around(&mut self, index: u32) -> bool {
        while let Some(&(first, last)) = self.groups.get(self.next) {
            if first > index {
                break;
            }
            self.end = self.end.max(last + 1);
            self.next += 1;
        }
        index < self.end
    }
}

fn shut_extents(groups: &[OutlineGroup]) -> Vec<(u32, u32)> {
    let mut extents = Vec::new();
    for g in groups {
        if g.collapsed {
            extents.push((g.first, g.last));
        }
    }
    extents.compact_sort();
    extents
}

fn touches(spans: &[u32], first: u32, last: u32) -> bool {
    spans.as_chunks::<2>().0.iter().any(|s| s[0] <= last && s[1] >= first)
}

/// The level that joins a new line between two others to every group both belong to.
fn level_between<Id: StableAxisId>(axis: &AxisIndex<Id>, at: u32) -> u8 {
    let level = |index| axis.id_at(index).map_or(0, |id| axis.metric_of(id).outline_level);
    at.checked_sub(1).map_or(0, level).min(level(at))
}

impl WorkbookEngine {
    fn summary_first(&self, sheet: u16, cols: bool) -> bool {
        let bit = if cols { OUTLINE_SUMMARY_LEFT } else { OUTLINE_SUMMARY_ABOVE };
        self.wb.unknown_parts.outline_flags(self.wb.sheets[sheet as usize].id) & bit != 0
    }

    fn lines(&self, sheet: u16, cols: bool) -> Lines {
        let store = &self.wb.sheets[sheet as usize];
        if cols {
            outline_lines(&store.cols)
        } else {
            outline_lines(&store.rows)
        }
    }

    fn groups(&self, sheet: u16, cols: bool, lines: &Lines) -> Vec<OutlineGroup> {
        let store = &self.wb.sheets[sheet as usize];
        let len = if cols { store.cols.len() } else { store.rows.len() };
        groups_of_lines(lines, len, self.summary_first(sheet, cols), &|index| {
            Some(self.axis_metric(sheet, cols, index))
        })
    }

    pub fn edit_outline_native(
        &mut self,
        sheet: u16,
        rows: &[u32],
        cols: &[u32],
        action: u8,
        level: u8,
        now_ms: f64,
    ) -> Result<bool, WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let mut result = Ok(false);
        self.begin_edit_group();
        for (is_cols, spans) in [(false, rows), (true, cols)] {
            let Ok(changed) = result else { break };
            if spans.is_empty() {
                continue;
            }
            result = if action == GROUP {
                self.group_lines(sheet, is_cols, spans, now_ms)
            } else {
                let edits = self.outline_edits(sheet, is_cols, spans, action, level);
                let any = !edits.is_empty();
                self.apply_edits(edits, now_ms).map(|()| any)
            }
            .map(|any| any || changed);
        }
        self.end_edit_group();
        result
    }

    fn group_lines(
        &mut self,
        sheet: u16,
        cols: bool,
        spans: &[u32],
        now_ms: f64,
    ) -> Result<bool, WasmEngineError> {
        let changed = std::cell::Cell::new(false);
        self.edit_axis(sheet, cols, spans, now_ms, &|_, _, metric| {
            if metric.outline_level < MAX_OUTLINE_LEVEL {
                metric.outline_level += 1;
                changed.set(true);
            }
        })?;
        Ok(changed.get())
    }

    fn outline_edits(&self, sheet: u16, cols: bool, spans: &[u32], action: u8, level: u8) -> Vec<SheetEdit> {
        let old = self.lines(sheet, cols);
        let before = self.groups(sheet, cols, &old);
        let mut new = old.clone();
        let mut after = before.clone();
        match action {
            UNGROUP | CLEAR => {
                for (index, metric) in &mut new {
                    if touches(spans, *index, *index) {
                        let left = metric.outline_level.saturating_sub(1);
                        metric.outline_level = if action == CLEAR { 0 } else { left };
                    }
                }
                // A shut group that still holds the same lines stays shut; the lines of any other are
                // shown.
                let shut = shut_extents(&before);
                after = self.groups(sheet, cols, &new);
                for g in &mut after {
                    g.collapsed = shut.binary_search(&(g.first, g.last)).is_ok();
                }
            }
            SHOW_LEVELS => {
                for g in &mut after {
                    g.collapsed = g.level >= level;
                }
            }
            OPEN | SHUT => {
                let Some(at) = after.iter().position(|g| g.level == level && spans[0] == g.first) else {
                    return Vec::new();
                };
                let button = after[at].summary;
                after[at].collapsed = action == SHUT;
                for g in &mut after {
                    // Groups that end at one summary line show one state, so they open together.
                    g.collapsed &= action == SHUT || button.is_none() || g.summary != button;
                }
            }
            _ => {
                let mut target = None;
                for g in &mut after {
                    let selected = touches(spans, g.first, g.last)
                        || g.summary.is_some_and(|s| touches(spans, s, s));
                    if !selected || g.collapsed == (action == HIDE_DETAIL) {
                        continue;
                    }
                    if action == SHOW_DETAIL {
                        // Inside a shut group there is nothing to show yet.
                        g.collapsed = g.summary.is_some_and(|s| {
                            let summary = self.axis_metric(sheet, cols, s);
                            summary.hidden && summary.outline_level > 0
                        });
                    } else if target.is_none_or(|first| first < g.first) {
                        // Groups come innermost first, so only the last target can lie inside this one.
                        g.collapsed = true;
                        target = Some(g.first);
                    }
                }
            }
        }
        self.line_edits(sheet, cols, &old, new, &before, &after)
    }

    /// Edits that take the lines from `old` to the levels in `new` and leave exactly the groups `after`
    /// marks shut. Lines hidden by hand or by a filter in groups that were open stay hidden.
    fn line_edits(
        &self,
        sheet: u16,
        cols: bool,
        old: &Lines,
        mut new: Lines,
        before: &[OutlineGroup],
        after: &[OutlineGroup],
    ) -> Vec<SheetEdit> {
        let store = &self.wb.sheets[sheet as usize];
        let mut buttons = Vec::new();
        for g in after {
            buttons.extend(g.summary.filter(|_| g.collapsed));
        }
        buttons.compact_sort();
        let (mut before, mut after) = (Shut::new(before), Shut::new(after));
        let mut same_levels = true;
        let mut changed = Vec::new();
        for ((index, metric), (_, current)) in new.iter_mut().zip(old) {
            let was_shut = before.is_around(*index);
            if after.is_around(*index) {
                metric.hidden_by_hand = true;
                metric.hidden = true;
            } else if was_shut {
                metric.hidden_by_hand = false;
                metric.hidden = metric.hidden_by_filter;
            }
            metric.collapsed =
                metric.hidden && metric.outline_level > 0 && buttons.binary_search(index).is_ok();
            if *metric != *current {
                same_levels &= metric.outline_level == current.outline_level;
                changed.push((*index, *metric));
            }
        }
        let (Some(&(first, _)), Some(&(last, _))) = (changed.first(), changed.last()) else {
            return Vec::new();
        };
        let mut edits = Vec::new();
        if cols || !same_levels {
            for (index, metric) in changed {
                edits.extend(if cols {
                    store.cols.id_at(index).map(|id| SheetEdit::Col(store.id, id, metric))
                } else {
                    store.rows.id_at(index).map(|id| SheetEdit::Row(store.id, id, metric))
                });
            }
            return edits;
        }
        let mut next_packed = vec![0u64; ((last - first) / 16 + 1) as usize];
        let mut next = 0;
        for index in first..=last {
            let metric = if changed[next].0 == index {
                next += 1;
                changed[next - 1].1
            } else {
                self.axis_metric(sheet, false, index)
            };
            let offset = index - first;
            next_packed[(offset / 16) as usize] |= pack_row_vis_nibble(metric) << ((offset % 16) * 4);
        }
        edits.push(SheetEdit::BulkRowVisibility {
            sheet: store.id,
            start_row: first,
            row_count: last - first + 1,
            next_packed,
        });
        edits
    }

    /// Runs `insert`, which adds `count` lines at `at`, and puts them into the groups around them.
    pub(crate) fn insert_within_outline(
        &mut self,
        sheet: u16,
        cols: bool,
        at: u32,
        count: u32,
        now_ms: f64,
        insert: fn(&mut Self, u16, u32, u32, f64),
    ) {
        let level = self.wb.sheets.get(sheet as usize).map_or(0, |store| {
            if cols {
                level_between(&store.cols, at)
            } else {
                level_between(&store.rows, at)
            }
        });
        if level == 0 || count == 0 {
            return insert(self, sheet, at, count, now_ms);
        }
        self.begin_edit_group();
        insert(self, sheet, at, count, now_ms);
        #[cfg(feature = "collab")]
        if self.collab_bootstrapped {
            self.collab.project_if_stale(&mut self.wb);
            self.reconcile_formulas_from_collab(&[]);
        }
        let span = [at, at.saturating_add(count - 1)];
        let _ = self.edit_axis(sheet, cols, &span, now_ms, &|_, _, metric| metric.outline_level = level);
        self.end_edit_group();
    }
}
