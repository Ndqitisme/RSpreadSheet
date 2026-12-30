//! Row and column groups: grouping, and hiding or showing the detail under a summary line.

use rspreadsheet_model::{
    groups_of_lines, outline_lines, AxisIndex, OutlineGroup, StableAxisId, MAX_OUTLINE_LEVEL, OUTLINE_SUMMARY_LEFT,
};

use super::*;

const UNGROUP: u8 = 1;
pub(crate) const CLEAR: u8 = 2;
const SHOW_DETAIL: u8 = 3;
const HIDE_DETAIL: u8 = 4;

/// Stands for "no summary line" and "every group" in the numbers exchanged with the grid.
const NONE: u32 = u32::MAX;

#[wasm_bindgen]
impl WorkbookEngine {
    /// Groups of the rows (`cols` false) or columns: whether summaries come first, then level, first
    /// line, last line, summary line and whether it is shut for each.
    #[must_use]
    pub fn outline(&self, sheet: u16, cols: bool) -> Vec<u32> {
        let mut out = vec![u32::from(self.summary_first(sheet, cols))];
        for g in self.groups(sheet, cols) {
            let summary = g.summary.unwrap_or(NONE);
            out.extend([u32::from(g.level), g.first, g.last, summary, u32::from(g.collapsed)]);
        }
        out
    }

    /// Shuts or opens the group of `level` that starts at `first`. Without `first`, shuts every group
    /// of `level` and deeper and opens the others.
    pub fn set_outline_shut(
        &mut self,
        sheet: u16,
        cols: bool,
        level: u8,
        first: Option<u32>,
        shut: bool,
        now_ms: f64,
    ) -> Result<bool, JsValue> {
        self.set_outline_shut_native(sheet, cols, level, first, shut, now_ms)
            .map_err(js_err)
    }

    /// Groups (0), ungroups (1) or clears the levels (2) of the given rows and columns, or shows (3)
    /// or hides (4) the detail they belong to. Returns whether anything changed.
    pub fn edit_outline(
        &mut self,
        sheet: u16,
        rows: &[u32],
        cols: &[u32],
        action: u8,
        now_ms: f64,
    ) -> Result<bool, JsValue> {
        self.edit_outline_native(sheet, rows, cols, action, now_ms)
            .map_err(js_err)
    }
}

/// Tells whether lines asked for in ascending order lie in one of several groups.
struct Shut {
    groups: Vec<(u32, u32)>,
    next: usize,
    /// First line after the groups passed so far.
    end: u32,
}

impl Shut {
    fn new<'a>(groups: impl Iterator<Item = &'a OutlineGroup>) -> Self {
        let mut groups: Vec<_> = groups.map(|g| (g.first, g.last)).collect();
        groups.compact_sort();
        Self { groups, next: 0, end: 0 }
    }

    fn is_around(&mut self, index: u32) -> bool {
        while let Some(&(_, last)) = self.groups.get(self.next).filter(|g| g.0 <= index) {
            self.end = self.end.max(last + 1);
            self.next += 1;
        }
        index < self.end
    }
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
        self.sheet_id_at(sheet)
            .is_some_and(|id| self.wb.unknown_parts.outline_flags(id) & bit != 0)
    }

    fn groups(&self, sheet: u16, cols: bool) -> Vec<OutlineGroup> {
        let summary_first = self.summary_first(sheet, cols);
        self.wb.sheets.get(sheet as usize).map_or_else(Vec::new, |store| {
            if cols {
                outline_groups(&store.cols, summary_first)
            } else {
                outline_groups(&store.rows, summary_first)
            }
        })
    }

    pub fn set_outline_shut_native(
        &mut self,
        sheet: u16,
        cols: bool,
        level: u8,
        first: Option<u32>,
        shut: bool,
        now_ms: f64,
    ) -> Result<bool, WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let groups = self.groups(sheet, cols);
        let edits = match first {
            None => self.shut_edits(sheet, cols, &groups, |g| g.level >= level),
            Some(first) => {
                let Some(target) = groups.iter().find(|g| (g.level, g.first) == (level, first)) else {
                    return Ok(false);
                };
                self.shut_edits(sheet, cols, &groups, |g| {
                    if shut {
                        g.collapsed || g == target
                    } else {
                        g.collapsed && g != target && !shares_button(g, target)
                    }
                })
            }
        };
        self.apply_outline_edits(edits, now_ms)
    }

    pub fn edit_outline_native(
        &mut self,
        sheet: u16,
        rows: &[u32],
        cols: &[u32],
        action: u8,
        now_ms: f64,
    ) -> Result<bool, WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let mut changed = false;
        self.begin_edit_group();
        let result = [(false, rows), (true, cols)].into_iter().try_for_each(|(is_cols, spans)| {
            if spans.is_empty() {
                return Ok(());
            }
            changed |= if action >= SHOW_DETAIL {
                self.show_detail(sheet, is_cols, spans, action != HIDE_DETAIL, now_ms)?
            } else {
                self.change_levels(sheet, is_cols, spans, action, now_ms)?
            };
            Ok(())
        });
        self.end_edit_group();
        result.map(|()| changed)
    }

    fn show_detail(
        &mut self,
        sheet: u16,
        cols: bool,
        spans: &[u32],
        show: bool,
        now_ms: f64,
    ) -> Result<bool, WasmEngineError> {
        let groups = self.groups(sheet, cols);
        let selected = |g: &OutlineGroup| {
            touches(spans, g.first, g.last) || g.summary.is_some_and(|s| touches(spans, s, s))
        };
        let mut targets: Vec<&OutlineGroup> = Vec::new();
        for g in groups.iter().filter(|g| g.collapsed == show && selected(g)) {
            // Groups come innermost first, so only the last target can lie inside this one.
            let holds_target = targets.last().is_some_and(|t| t.first >= g.first);
            let enclosed = g.summary.is_some_and(|s| {
                let summary = self.axis_metric(sheet, cols, s);
                summary.hidden && summary.outline_level > 0
            });
            if if show { !enclosed } else { !holds_target } {
                targets.push(g);
            }
        }
        let Some(edges) = targets.first().zip(targets.last()).map(|(a, b)| (a.last, b.last)) else {
            return Ok(false);
        };
        let targets: HashSet<(u32, u8)> = targets.iter().map(|g| (g.first, g.level)).collect();
        let buttons: HashSet<u32> = groups
            .iter()
            .filter(|g| targets.contains(&(g.first, g.level)))
            .filter_map(|g| g.summary)
            .collect();
        let edits = self.shut_edits(sheet, cols, &groups, |g| {
            let target = (edges.0..=edges.1).contains(&g.last) && targets.contains(&(g.first, g.level));
            if show {
                g.collapsed && !target && !g.summary.is_some_and(|s| buttons.contains(&s))
            } else {
                g.collapsed || target
            }
        });
        self.apply_outline_edits(edits, now_ms)
    }

    /// Edits that leave exactly the groups `stays_shut` names shut. Lines hidden by hand or by a filter
    /// in groups that were open stay hidden.
    fn shut_edits(
        &self,
        sheet: u16,
        cols: bool,
        groups: &[OutlineGroup],
        stays_shut: impl Fn(&OutlineGroup) -> bool,
    ) -> Vec<SheetEdit> {
        let after: Vec<&OutlineGroup> = groups.iter().filter(|g| stays_shut(g)).collect();
        let lines = self.lines(sheet, cols);
        self.line_edits(sheet, cols, lines.iter().map(|&(i, m)| (i, m, m.outline_level)), groups, &after)
    }

    fn lines(&self, sheet: u16, cols: bool) -> Vec<(u32, AxisMetric)> {
        let store = &self.wb.sheets[sheet as usize];
        if cols {
            outline_lines(&store.cols)
        } else {
            outline_lines(&store.rows)
        }
    }

    /// `lines` holds the metric of each line and the level it gets.
    fn line_edits(
        &self,
        sheet: u16,
        cols: bool,
        lines: impl Iterator<Item = (u32, AxisMetric, u8)>,
        before: &[OutlineGroup],
        after: &[&OutlineGroup],
    ) -> Vec<SheetEdit> {
        let store = &self.wb.sheets[sheet as usize];
        let mut before = Shut::new(before.iter().filter(|g| g.collapsed));
        let buttons: HashSet<u32> = after.iter().filter_map(|g| g.summary).collect();
        let mut after = Shut::new(after.iter().copied());
        let mut same_levels = true;
        let mut changed = Vec::new();
        for (index, current, outline_level) in lines {
            let mut metric = AxisMetric { outline_level, ..current };
            let was_shut = before.is_around(index);
            if after.is_around(index) {
                metric.hidden_by_hand = true;
                metric.hidden = true;
            } else if was_shut {
                metric.hidden_by_hand = false;
                metric.hidden = metric.hidden_by_filter;
            }
            metric.collapsed = metric.hidden && outline_level > 0 && buttons.contains(&index);
            if metric != current {
                same_levels &= outline_level == current.outline_level;
                changed.push((index, metric));
            }
        }
        let (Some(&(first, _)), Some(&(last, _))) = (changed.first(), changed.last()) else {
            return Vec::new();
        };
        if cols || !same_levels {
            return changed
                .into_iter()
                .filter_map(|(index, metric)| {
                    Some(if cols {
                        SheetEdit::Col(store.id, store.cols.id_at(index)?, metric)
                    } else {
                        SheetEdit::Row(store.id, store.rows.id_at(index)?, metric)
                    })
                })
                .collect();
        }
        let mut next_packed = vec![0u64; ((last - first) / 16 + 1) as usize];
        let mut changed = changed.into_iter().peekable();
        for (offset, id) in (0..).zip(&store.rows.as_slice()[first as usize..=last as usize]) {
            let metric = changed
                .next_if(|&(index, _)| index == first + offset)
                .map_or_else(|| store.rows.metric_of(*id), |(_, metric)| metric);
            next_packed[(offset / 16) as usize] |= pack_row_vis_nibble(metric) << ((offset % 16) * 4);
        }
        vec![SheetEdit::BulkRowVisibility {
            sheet: store.id,
            start_row: first,
            row_count: last - first + 1,
            next_packed,
        }]
    }

    pub(crate) fn open_groups_within(
        &mut self,
        sheet: u16,
        first: u32,
        last: u32,
        now_ms: f64,
    ) -> Result<bool, WasmEngineError> {
        let groups = self.groups(sheet, false);
        let edits = self.shut_edits(sheet, false, &groups, |g| {
            g.collapsed && (g.last < first || g.first > last)
        });
        self.apply_outline_edits(edits, now_ms)
    }

    fn apply_outline_edits(&mut self, edits: Vec<SheetEdit>, now_ms: f64) -> Result<bool, WasmEngineError> {
        let changed = !edits.is_empty();
        self.apply_edits(edits, now_ms).map(|()| changed)
    }

    /// A shut group that still holds the same lines stays shut; the lines of any other are shown.
    fn change_levels(
        &mut self,
        sheet: u16,
        cols: bool,
        spans: &[u32],
        action: u8,
        now_ms: f64,
    ) -> Result<bool, WasmEngineError> {
        if !matches!(action, UNGROUP | CLEAR) {
            let changed = std::cell::Cell::new(false);
            self.edit_axis(sheet, cols, spans, now_ms, &|_, _, metric| {
                if metric.outline_level < MAX_OUTLINE_LEVEL {
                    metric.outline_level += 1;
                    changed.set(true);
                }
            })?;
            return Ok(changed.get());
        }
        let groups = self.groups(sheet, cols);
        let old = self.lines(sheet, cols);
        let mut new = old.clone();
        for (index, metric) in &mut new {
            if touches(spans, *index, *index) {
                let left = metric.outline_level.saturating_sub(1);
                metric.outline_level = if action == CLEAR { 0 } else { left };
            }
        }
        let store = &self.wb.sheets[sheet as usize];
        let len = if cols { store.cols.len() } else { store.rows.len() };
        let left = groups_of_lines(&new, len, self.summary_first(sheet, cols), &|_| None);
        let shut: HashSet<(u32, u32)> =
            groups.iter().filter(|g| g.collapsed).map(|g| (g.first, g.last)).collect();
        let after: Vec<&OutlineGroup> =
            left.iter().filter(|g| shut.contains(&(g.first, g.last))).collect();
        let lines = old.iter().zip(&new).map(|(&(i, m), (_, to))| (i, m, to.outline_level));
        let edits = self.line_edits(sheet, cols, lines, &groups, &after);
        self.apply_outline_edits(edits, now_ms)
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

/// Groups that end at the same summary line show one state, so they open together.
fn shares_button(a: &OutlineGroup, b: &OutlineGroup) -> bool {
    a.summary.is_some() && a.summary == b.summary
}
