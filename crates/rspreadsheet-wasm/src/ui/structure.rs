//! Rows, columns and sheets as the user arranges them: hiding, sizes, order, tab colours, copies.
//!
//! Rows and columns are given as flat `[first, last]` pairs.

#[cfg(feature = "collab")]
use std::cmp::Ordering;

#[cfg(feature = "collab")]
use rspreadsheet_model::formula_refs::AxisRef;

use super::*;
#[cfg(feature = "collab")]
use crate::local_undo::{swap_rule_texts, LocalUndoEntry, RuleOwner, RuleTexts};

/// Width of a lower-case letter or digit at the default font size, and the text padding inside a cell.
const CHAR_WIDTH_PX: f64 = 7.5;
const CELL_PADDING_PX: f64 = 20.0;

#[wasm_bindgen]
impl WorkbookEngine {
    /// Hides or shows rows (`cols` false) or columns. Rows a filter leaves out stay hidden. Showing
    /// lines of which none is hidden shows the hidden ones next to them.
    pub fn set_hidden(
        &mut self,
        sheet: u16,
        cols: bool,
        spans: &[u32],
        hidden: bool,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_hidden_native(sheet, cols, spans, hidden, now_ms)
            .map_err(js_err)
    }

    /// Fails when inserting `count` rows (`cols` false) or columns before `at` would push cells with
    /// contents off the sheet.
    pub fn check_insert(&self, sheet: u16, cols: bool, at: u32, count: u32) -> Result<(), JsValue> {
        self.end_can_give_way(sheet, cols, at, count)
            .map(|_| ())
            .map_err(js_err)
    }

    /// Gives rows or columns the same size.
    pub fn set_axis_size(
        &mut self,
        sheet: u16,
        cols: bool,
        spans: &[u32],
        px: f64,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_axis_size_native(sheet, cols, spans, px, now_ms)
            .map_err(js_err)
    }

    /// Sizes rows or columns to their contents.
    pub fn auto_fit(
        &mut self,
        sheet: u16,
        cols: bool,
        spans: &[u32],
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.auto_fit_native(sheet, cols, spans, now_ms)
            .map_err(js_err)
    }

    /// Moves a sheet to position `to` among all sheets, hidden ones included.
    pub fn move_sheet(&mut self, sheet: u16, to: u16, now_ms: f64) -> Result<(), JsValue> {
        self.move_sheet_native(sheet, to, now_ms).map_err(js_err)
    }

    /// Hides or shows a sheet. The last visible sheet cannot be hidden.
    pub fn set_sheet_hidden(
        &mut self,
        sheet: u16,
        hidden: bool,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_sheet_hidden_native(sheet, hidden, now_ms)
            .map_err(js_err)
    }

    /// Sets the tab colour (`0xAARRGGBB`); `None` removes it.
    pub fn set_sheet_tab_color(
        &mut self,
        sheet: u16,
        argb: Option<u32>,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_sheet_tab_color_native(sheet, argb, now_ms)
            .map_err(js_err)
    }

    /// Copies a sheet with everything on it, puts the copy after it and returns its index.
    pub fn duplicate_sheet(&mut self, sheet: u16, now_ms: f64) -> Result<u16, JsValue> {
        self.duplicate_sheet_native(sheet, now_ms).map_err(js_err)
    }
}

fn indices(spans: &[u32], len: u32) -> impl Iterator<Item = u32> + '_ {
    spans
        .as_chunks::<2>()
        .0
        .iter()
        .flat_map(move |s| s[0]..=s[1].min(len.saturating_sub(1)))
}

impl WorkbookEngine {
    pub(super) fn axis_metric(&self, sheet: u16, cols: bool, index: u32) -> AxisMetric {
        let store = &self.wb.sheets[sheet as usize];
        if cols {
            let id = store.cols.id_at(index);
            id.map_or_else(AxisMetric::default, |id| store.cols.metric_of(id))
        } else {
            let id = store.rows.id_at(index);
            id.map_or_else(AxisMetric::default, |id| store.rows.metric_of(id))
        }
    }

    /// Applies `change` to the metric of every row or column in `spans`.
    pub(super) fn edit_axis(
        &mut self,
        sheet: u16,
        cols: bool,
        spans: &[u32],
        now_ms: f64,
        change: &dyn Fn(&Self, u32, &mut AxisMetric),
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let store = &self.wb.sheets[sheet as usize];
        let len = if cols {
            store.cols.len()
        } else {
            store.rows.len()
        };
        // Whole rows and columns end with the grid, which grows as the user scrolls.
        if let Some(last) = indices(spans, len).max() {
            let (row, col) = if cols { (0, last) } else { (last, 0) };
            self.coord_at(sheet, row, col)?;
        }
        let mut edits = Vec::new();
        for index in indices(spans, len) {
            let current = self.axis_metric(sheet, cols, index);
            let mut metric = current;
            change(self, index, &mut metric);
            if metric == current {
                continue;
            }
            let store = &self.wb.sheets[sheet as usize];
            edits.extend(if cols {
                let id = store.cols.id_at(index);
                id.map(|id| SheetEdit::Col(sheet_id, id, metric))
            } else {
                let id = store.rows.id_at(index);
                id.map(|id| SheetEdit::Row(sheet_id, id, metric))
            });
        }
        self.apply_edits(edits, now_ms)
    }

    pub fn set_hidden_native(
        &mut self,
        sheet: u16,
        cols: bool,
        spans: &[u32],
        hidden: bool,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let filter = (!cols && self.is_filtering(sheet))
            .then(|| self.filter_rect(sheet))
            .flatten();
        let beside = self.hidden_beside(sheet, cols, spans);
        let spans = if hidden { spans } else { &beside };
        // Rows shown again that the filter leaves out stay hidden.
        let mut filtered_out = HashSet::new();
        if let (false, Some(r)) = (hidden, filter) {
            let store = &self.wb.sheets[sheet as usize];
            if let Some(state) = &store.auto_filter {
                let rows = r.top_row + 1..=r.bottom_row;
                let tests = self.filter_tests(store, Some(state), &rows);
                filtered_out.extend(
                    indices(spans, store.rows.len())
                        .filter(|row| rows.contains(row))
                        .filter(|row| !row_passes(&self.wb, &self.culture, store, &tests, *row)),
                );
            }
        }
        self.edit_axis(sheet, cols, spans, now_ms, &|_, index, metric| {
            metric.hidden_by_hand = hidden;
            if !hidden {
                metric.hidden_by_filter = filtered_out.contains(&index);
                metric.collapsed = false;
            }
            metric.hidden = hidden || metric.hidden_by_filter;
        })
    }

    /// `spans`, or the hidden lines touching them when they hold none.
    fn hidden_beside(&self, sheet: u16, cols: bool, spans: &[u32]) -> Vec<u32> {
        let store = &self.wb.sheets[sheet as usize];
        let len = if cols {
            store.cols.len()
        } else {
            store.rows.len()
        };
        let is_hidden = |index: &u32| self.axis_metric(sheet, cols, *index).hidden;
        if indices(spans, len).any(|i| is_hidden(&i)) {
            return spans.to_vec();
        }
        let mut beside = Vec::new();
        for &[first, last] in spans.as_chunks::<2>().0 {
            if first >= len || first > last {
                continue;
            }
            let last = last.min(len - 1);
            let before = (0..first).rev().take_while(is_hidden).last();
            let after_start = last.saturating_add(1);
            let after = (after_start..len).take_while(is_hidden).last();
            beside.extend(before.into_iter().flat_map(|i| [i, first - 1]));
            beside.extend(after.into_iter().flat_map(|i| [after_start, i]));
        }
        beside
    }

    pub fn set_axis_size_native(
        &mut self,
        sheet: u16,
        cols: bool,
        spans: &[u32],
        px: f64,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let min = if cols {
            MIN_COL_WIDTH_PX
        } else {
            MIN_ROW_HEIGHT_PX
        };
        self.edit_axis(sheet, cols, spans, now_ms, &|_, _, metric| {
            metric.size_px = clamp_axis_px(px, min);
            metric.explicitly_sized = true;
        })
    }

    /// Whether the last lines of the sheet can be dropped to insert `count` lines before `at`, as
    /// Excel does with blank ones. `false` when the new lines would themselves be the dropped ones.
    pub fn end_can_give_way(
        &self,
        sheet: u16,
        cols: bool,
        at: u32,
        count: u32,
    ) -> Result<bool, WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let store = &self.wb.sheets[sheet as usize];
        let used = store.used_visual_bounds();
        let pictures = store.drawings.iter().filter(|d| d.edit != DrawingEdit::Deleted);
        let (len, max, used_len) = if cols {
            let used_len = used.map_or(0, |r| r.right_col + 1);
            let last = pictures.filter_map(|d| store.cols.index_of(d.anchor.last_cell()?.col)).max();
            (store.cols.len(), EXCEL_MAX_COLS, used_len.max(last.map_or(0, |c| c + 1)))
        } else {
            let used_len = used.map_or(0, |r| r.bottom_row + 1);
            let last = pictures.filter_map(|d| store.rows.index_of(d.anchor.last_cell()?.row)).max();
            (store.rows.len(), EXCEL_MAX_ROWS, used_len.max(last.map_or(0, |r| r + 1)))
        };
        if at < used_len && used_len.saturating_add(count) > max {
            return Err(WasmEngineError::InsertDoesNotFit);
        }
        Ok(len.max(at).saturating_add(count).saturating_sub(max) <= len.saturating_sub(at))
    }

    pub(crate) fn drop_blank_end(&mut self, sheet: u16, cols: bool, at: u32, count: u32, now_ms: f64) {
        // Otherwise the grid grows back to where the user had scrolled.
        if let Some(floor) = self
            .sheet_id_at(sheet)
            .and_then(|id| self.view.grid_floor.get_mut(&id))
        {
            let len = if cols { &mut floor.1 } else { &mut floor.0 };
            *len = (*len).min(at);
        }
        if cols {
            self.delete_cols(sheet, at, count, now_ms);
        } else {
            self.delete_rows(sheet, at, count, now_ms);
        }
    }

    pub fn auto_fit_native(
        &mut self,
        sheet: u16,
        cols: bool,
        spans: &[u32],
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let needed = if cols {
            self.text_widths(sheet, spans)
        } else {
            self.text_heights(sheet, spans)
        };
        let default_px = if cols {
            f64::from(self.wb.sheets[sheet as usize].cols.default_size_px())
        } else {
            f64::from(self.wb.sheets[sheet as usize].rows.default_size_px())
        };
        self.edit_axis(sheet, cols, spans, now_ms, &|_, index, metric| {
            match needed.get(&index) {
                Some(&px) if cols || px > default_px => {
                    metric.size_px = px.round() as u16;
                    metric.explicitly_sized = true;
                }
                // Excel leaves a column without contents alone, and gives such a row its usual height.
                _ if cols => {}
                _ => {
                    metric.size_px = default_px as u16;
                    metric.explicitly_sized = false;
                }
            }
        })
    }

    /// Width of the widest text of each column that has any.
    fn text_widths(&self, sheet: u16, spans: &[u32]) -> HashMap<u32, f64> {
        let store = &self.wb.sheets[sheet as usize];
        let mut widths = HashMap::new();
        let Some(used) = store.used_visual_bounds() else {
            return widths;
        };
        let merged: Vec<VisualRect> = store
            .active_merges()
            .into_iter()
            .map(|(_, m)| m)
            .filter(|m| m.col_span() > 1)
            .collect();
        let filter = self.filter_rect(sheet);
        for col in indices(spans, store.cols.len()) {
            let column = VisualRect::normalized(used.top_row, col, used.bottom_row, col);
            store.for_each_cell_in_visual_rect(column, |row, _, rid, cid, view| {
                let text = self.display_text(&view, store.get_extra(rid, cid));
                if text.is_empty() || merged.iter().any(|m| m.contains(row, col)) {
                    return;
                }
                let units = text.lines().map(text_units).fold(0.0, f64::max);
                let mut px = units * self.char_width_px(&view) + CELL_PADDING_PX;
                if filter.is_some_and(|f| (f.left_col..=f.right_col).contains(&col)) {
                    px += 24.0;
                }
                let px = px.clamp(MIN_COL_WIDTH_PX, MAX_AUTO_FIT_PX);
                let widest = widths.entry(col).or_insert(px);
                *widest = widest.max(px);
            });
        }
        widths
    }

    fn char_width_px(&self, view: &CellView) -> f64 {
        let style = self.wb.styles.get(view.style);
        let bold = if style.bold { 1.08 } else { 1.0 };
        CHAR_WIDTH_PX * f64::from(style.font_size_pt / DEFAULT_FONT_SIZE_PT) * bold
    }

    /// Height of the tallest text of each row that has any, wrapped at the width of its column.
    pub(super) fn text_heights(&self, sheet: u16, spans: &[u32]) -> HashMap<u32, f64> {
        let store = &self.wb.sheets[sheet as usize];
        let mut heights = HashMap::new();
        let Some(used) = store.used_visual_bounds() else {
            return heights;
        };
        let merged = store.active_merges();
        for row in indices(spans, store.rows.len().min(used.bottom_row + 1)) {
            let line = VisualRect::normalized(row, used.left_col, row, used.right_col);
            store.for_each_cell_in_visual_rect(line, |_, col, rid, cid, view| {
                let text = self.display_text(&view, store.get_extra(rid, cid));
                if text.is_empty() || merged.iter().any(|(_, m)| m.contains(row, col)) {
                    return;
                }
                let style = self.wb.styles.get(view.style);
                let width = f64::from(store.cols.metric_of(cid).size_px) - CELL_PADDING_PX;
                let lines = if style.wrap_text {
                    let per_line = (width / self.char_width_px(&view)).max(1.0);
                    text.lines().map(|l| wrapped_lines(l, per_line)).sum()
                } else {
                    1
                };
                let first = f64::from(line_height_px(style.font_size_pt));
                let more = f64::from(style.font_size_pt) * 12.0 / 11.0 * 1.5;
                let px = (first + more * lines.saturating_sub(1) as f64).min(MAX_ROW_FIT_PX);
                let tallest = heights.entry(row).or_insert(px);
                *tallest = tallest.max(px);
            });
        }
        heights
    }


    /// Applies a change to the list of sheets and brings formulas and layout in line with it.
    #[cfg(feature = "collab")]
    fn edit_sheets(&mut self, mutation: LocalMutation, now_ms: f64) -> Result<(), WasmEngineError> {
        self.ensure_collab_bootstrapped();
        self.collab
            .try_apply_local_mutation(&mut self.wb, mutation, sanitize_now_ms(now_ms))?;
        // The caller goes by the new order and visibility, also within a group of edits.
        self.collab.project_if_stale(&mut self.wb);
        self.reconcile_formulas_from_collab(&[]);
        self.ensure_min_grid();
        self.rebuild_all_spatials();
        Ok(())
    }

    /// Saves the workbook for Undo, changes its sheets and recalculates.
    #[cfg(not(feature = "collab"))]
    fn edit_sheets(&mut self, change: impl FnOnce(&mut Workbook)) {
        let snap = self.capture_fallback_snapshot();
        change(&mut self.wb);
        self.fallback_undo.record(snap);
        self.resync_formulas_and_recalc(&[]);
        self.rebuild_all_spatials();
    }

    pub fn move_sheet_native(
        &mut self,
        sheet: u16,
        to: u16,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        #[cfg(feature = "collab")]
        {
            if self.use_collab_for_mutation() {
                return self.edit_sheets(
                    LocalMutation::MoveSheet {
                        sheet: sheet_id,
                        target_idx: to as usize,
                    },
                    now_ms,
                );
            }
            self.update_calc_clock(now_ms);
            let prev_order: Vec<SheetId> = self.wb.sheets.iter().map(|s| s.id).collect();
            let target_idx = (to as usize).min(self.wb.sheets.len().saturating_sub(1));
            if (sheet as usize) != target_idx {
                let seq = self.local_undo.alloc_structural_seq();
                self.local_undo
                    .record_entry(LocalUndoEntry::SheetOrder { seq, prev_order });
                let moved = self.wb.sheets.remove(sheet as usize);
                self.wb
                    .sheets
                    .insert((to as usize).min(self.wb.sheets.len()), moved);
                self.reproject_all_live_formulas();
                let _ = self.calc.recalculate_all(&mut self.wb);
                self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
                self.rebuild_all_spatials();
            }
            Ok(())
        }
        #[cfg(not(feature = "collab"))]
        {
            let _ = (sheet_id, now_ms);
            self.edit_sheets(|wb| {
                let moved = wb.sheets.remove(sheet as usize);
                wb.sheets.insert((to as usize).min(wb.sheets.len()), moved);
            });
            Ok(())
        }
    }

    pub fn set_sheet_hidden_native(
        &mut self,
        sheet: u16,
        hidden: bool,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let others_visible = self
            .wb
            .sheets
            .iter()
            .any(|s| s.id != sheet_id && s.visible == SheetVisibility::Visible);
        if hidden && !others_visible {
            return Err(WasmEngineError::LastVisibleSheet);
        }
        let visible = if hidden {
            SheetVisibility::Hidden
        } else {
            SheetVisibility::Visible
        };
        #[cfg(feature = "collab")]
        {
            if self.use_collab_for_mutation() {
                return self.edit_sheets(
                    LocalMutation::SetSheetVisible {
                        sheet: sheet_id,
                        visible,
                    },
                    now_ms,
                );
            }
            self.update_calc_clock(now_ms);
            let cur_vis = self.wb.sheets[sheet as usize].visible;
            let cur_color = self.wb.sheets[sheet as usize].tab_color_argb;
            if cur_vis != visible {
                let seq = self.local_undo.alloc_structural_seq();
                self.local_undo.record_entry(LocalUndoEntry::SheetProps {
                    seq,
                    sheet: sheet_id,
                    prev_visible: cur_vis,
                    prev_tab_color: cur_color,
                });
                self.wb.sheets[sheet as usize].visible = visible;
                self.rebuild_all_spatials();
            }
            Ok(())
        }
        #[cfg(not(feature = "collab"))]
        {
            let _ = now_ms;
            self.edit_sheets(|wb| wb.sheets[sheet as usize].visible = visible);
            Ok(())
        }
    }

    pub fn set_sheet_tab_color_native(
        &mut self,
        sheet: u16,
        argb: Option<u32>,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        #[cfg(feature = "collab")]
        {
            if self.use_collab_for_mutation() {
                return self.edit_sheets(
                    LocalMutation::SetSheetTabColor {
                        sheet: sheet_id,
                        argb,
                    },
                    now_ms,
                );
            }
            self.update_calc_clock(now_ms);
            let cur_vis = self.wb.sheets[sheet as usize].visible;
            let cur_color = self.wb.sheets[sheet as usize].tab_color_argb;
            if cur_color != argb {
                let seq = self.local_undo.alloc_structural_seq();
                self.local_undo.record_entry(LocalUndoEntry::SheetProps {
                    seq,
                    sheet: sheet_id,
                    prev_visible: cur_vis,
                    prev_tab_color: cur_color,
                });
                self.wb.sheets[sheet as usize].tab_color_argb = argb;
            }
            Ok(())
        }
        #[cfg(not(feature = "collab"))]
        {
            let _ = (sheet_id, now_ms);
            self.edit_sheets(|wb| wb.sheets[sheet as usize].tab_color_argb = argb);
            Ok(())
        }
    }

    /// "Kho (2)", the way Excel names a copy, cut to the length a sheet name may have.
    fn copy_name(&self, name: &str) -> String {
        let base = match name.rsplit_once(" (") {
            Some((base, n))
                if n.strip_suffix(')')
                    .is_some_and(|n| n.parse::<u32>().is_ok()) =>
            {
                base
            }
            _ => name,
        };
        (2..)
            .map(|n| {
                let suffix = format!(" ({n})");
                let mut kept = base.to_string();
                while kept.encode_utf16().count() + suffix.len() > 31 {
                    kept.pop();
                }
                kept + &suffix
            })
            .find(|name| self.wb.sheet_by_name(name).is_none())
            .unwrap_or_else(|| format!("{base} (copy)"))
    }

    pub fn duplicate_sheet_native(
        &mut self,
        sheet: u16,
        now_ms: f64,
    ) -> Result<u16, WasmEngineError> {
        let from = self.require_sheet_id(sheet)?;
        let name = self.copy_name(&self.wb.sheets[sheet as usize].name);
        self.update_calc_clock(now_ms);
        let now = sanitize_now_ms(now_ms);
        #[cfg(feature = "collab")]
        if self.use_collab_for_mutation() {
            self.collab.begin_transaction();
            let result = self.copy_sheet(from, sheet, name.clone(), now);
            self.collab.commit_transaction();
            result?;
            if let Some(to) = self.wb.sheet_id_by_name(&name) {
                copy_preserved_sheet_protection(&mut self.wb, from, to);
                self.collab
                    .sync_baseline_unknown_parts(self.wb.unknown_parts.clone());
            }
        } else {
            self.duplicate_sheet_offline_unbootstrapped(from, sheet, &name)?;
        }
        #[cfg(not(feature = "collab"))]
        {
            let _ = now;
            let snap = self.capture_fallback_snapshot();
            let formulas: Vec<_> = snap
                .formulas
                .iter()
                .filter(|(at, ..)| at.sheet == from)
                .cloned()
                .collect();
            let verbatim_on_sheet: Vec<_> = snap
                .verbatim_formulas
                .iter()
                .filter(|(at, _, _, _, _, _)| at.sheet == from)
                .cloned()
                .collect();
            let id = self.wb.add_sheet(name.clone())?;
            let orig_name = self.wb.sheets[sheet as usize].name.clone();
            let next_table_id = self
                .wb
                .sheets
                .iter()
                .flat_map(|s| &s.tables)
                .map(|t| t.id.saturating_add(1))
                .max()
                .unwrap_or(1);
            let mut used_table_names_lower: Vec<String> = self
                .wb
                .sheets
                .iter()
                .flat_map(|s| &s.tables)
                .map(|t| t.name.to_ascii_lowercase())
                .collect();
            let mut table_renames: Vec<(String, String)> = Vec::new();
            let mut copy = self.wb.sheets[sheet as usize].clone();
            (copy.id, copy.name) = (id, name.clone());
            copy.visible = SheetVisibility::Visible;
            for (offset, table) in copy.tables.iter_mut().enumerate() {
                let new_id = next_table_id.saturating_add(offset as u32);
                let old_name = table.name.clone();
                let new_name = rspreadsheet_model::allocate_unique_table_name(
                    &old_name,
                    new_id,
                    &mut used_table_names_lower,
                );
                table.id = new_id;
                table.name = new_name.clone();
                table.display_name = new_name.clone();
                for col in &mut table.columns {
                    if let Some(ref mut f) = col.calculated_column_formula {
                        *f = rspreadsheet_model::rewrite_table_name_in_formula(
                            f, &old_name, &new_name,
                        );
                    }
                    if let Some(ref mut f) = col.totals_row_formula {
                        *f = rspreadsheet_model::rewrite_table_name_in_formula(
                            f, &old_name, &new_name,
                        );
                    }
                }
                table_renames.push((old_name, new_name));
            }
            copy.raw_ext_lst = None;
            for ext in copy.data_bar_exts.values_mut() {
                ext.x14_id = None;
            }
            let stale_formula_cells: Vec<(RowId, ColId)> = copy
                .iter_populated_cells()
                .into_iter()
                .filter_map(|(_, _, r, c, v)| v.formula.map(|_| (r, c)))
                .collect();
            for (r, c) in stale_formula_cells {
                copy.set_formula(r, c, None);
            }
            for rule in &mut copy.conditional_formats {
                for formula in rule.kind.formulas_mut() {
                    *formula = rewrite_sheet_refs_in_formula(formula, &orig_name, &name);
                }
            }
            for rule in &mut copy.data_validations {
                for formula in rule.kind.formulas_mut() {
                    *formula = rewrite_sheet_refs_in_formula(formula, &orig_name, &name);
                }
            }
            for chart in copy.drawings.iter_mut().filter_map(|d| d.chart.as_mut()) {
                for formula in &mut chart.formulas {
                    *formula = rewrite_sheet_refs_in_formula(formula, &orig_name, &name);
                }
            }
            self.wb.sheets.pop();
            self.wb.sheets.insert(sheet as usize + 1, copy);
            copy_preserved_sheet_protection(&mut self.wb, from, id);
            let local_names: Vec<_> = self
                .wb
                .defined_names
                .iter()
                .filter(|dn| dn.scope == Some(from))
                .cloned()
                .collect();
            for mut dn in local_names {
                dn.scope = Some(id);
                dn.formula = rewrite_sheet_refs_in_formula(&dn.formula, &orig_name, &name);
                self.wb.set_defined_name(dn);
            }
            self.fallback_undo.record(snap);
            for (at, text, is_cse_array, is_legacy_implicit, loaded_da, loaded_rect) in formulas {
                let coord = CellCoord::new(id, at.row, at.col);
                let mut rewritten = rewrite_sheet_refs_in_formula(&text, &orig_name, &name);
                for (old_tbl, new_tbl) in &table_renames {
                    rewritten =
                        rspreadsheet_model::rewrite_table_name_in_formula(&rewritten, old_tbl, new_tbl);
                }
                if let Ok(mut rec) = self.bind_stored_formula(coord, &rewritten) {
                    rec.is_cse_array = is_cse_array;
                    rec.is_legacy_implicit = is_legacy_implicit;
                    rec.loaded_is_dynamic_array = loaded_da;
                    rec.loaded_array_ref = loaded_rect;
                    let fid = rec.fid;
                    self.calc
                        .set_legacy_implicit_intersection(fid, is_legacy_implicit);
                    self.bound_formulas.insert(coord, rec);
                    if let Some(store) = self.wb.sheet_mut(id) {
                        store.set_formula(at.row, at.col, Some(fid));
                    }
                } else {
                    self.register_verbatim_formula(
                        coord,
                        rewritten,
                        loaded_da,
                        is_cse_array,
                        loaded_rect,
                        false,
                    );
                }
            }
            for (at, xml_formula, is_dynamic_array, is_cse_array, array_ref, unshifted) in
                verbatim_on_sheet
            {
                let coord = CellCoord::new(id, at.row, at.col);
                let mut rewritten = rewrite_sheet_refs_in_formula(&xml_formula, &orig_name, &name);
                for (old_tbl, new_tbl) in &table_renames {
                    rewritten =
                        rspreadsheet_model::rewrite_table_name_in_formula(&rewritten, old_tbl, new_tbl);
                }
                self.register_verbatim_formula(
                    coord,
                    rewritten,
                    is_dynamic_array,
                    is_cse_array,
                    array_ref,
                    unshifted,
                );
            }
            self.resync_formulas_and_recalc(&[]);
        }
        self.ensure_min_grid();
        self.rebuild_all_spatials();
        let at = self.wb.sheets.iter().position(|s| s.name == name);
        Ok(at.unwrap_or(sheet as usize) as u16)
    }

    #[cfg(feature = "collab")]
    fn duplicate_sheet_offline_unbootstrapped(
        &mut self,
        from: SheetId,
        sheet: u16,
        name: &str,
    ) -> Result<(), WasmEngineError> {
        self.flush_pending_loaded_spill_ghosts(None);
        let prev_active = self.wb.active_sheet;
        let orig_name = self.wb.sheets[sheet as usize].name.clone();
        let formulas: Vec<_> = self
            .bound_formulas
            .iter()
            .filter(|(at, _)| at.sheet == from)
            .map(|(&at, rec)| {
                let ast_opt = self.calc.ast_of(rec.fid).cloned();
                let text = Self::canonical_formula_from_calc(&self.calc, &self.wb, at.sheet, rec.fid)
                    .or_else(|| rec.installed_a1.clone())
                    .unwrap_or_default();
                (
                    at,
                    ast_opt,
                    text,
                    rec.is_cse_array,
                    rec.is_legacy_implicit,
                    rec.loaded_is_dynamic_array,
                    rec.loaded_array_ref,
                )
            })
            .collect();
        let verbatim_on_sheet: Vec<_> = self
            .verbatim_formulas
            .iter()
            .filter(|(at, _)| at.sheet == from)
            .map(|(&at, vrec)| {
                (
                    at,
                    vrec.xml_formula.clone(),
                    vrec.is_dynamic_array,
                    vrec.is_cse_array,
                    vrec.array_ref,
                    vrec.unshifted,
                )
            })
            .collect();

        let id = self.wb.add_sheet(name.to_string())?;
        let next_table_id = self
            .wb
            .sheets
            .iter()
            .flat_map(|s| &s.tables)
            .map(|t| t.id.saturating_add(1))
            .max()
            .unwrap_or(1);
        let mut used_table_names_lower: Vec<String> = self
            .wb
            .sheets
            .iter()
            .flat_map(|s| &s.tables)
            .map(|t| t.name.to_ascii_lowercase())
            .collect();
        let mut table_map: Vec<(u32, u32, String, String)> = Vec::new();
        let mut copy = self.wb.sheets[sheet as usize].clone();
        (copy.id, copy.name) = (id, name.to_string());
        copy.visible = SheetVisibility::Visible;
        // Copied as values, the cells an array spills into would block the copied array.
        for ghost in self.collect_live_spill_ghost_coords() {
            if ghost.sheet == from {
                copy.set_value(ghost.row, ghost.col, CellValue::Empty);
            }
        }
        for (offset, table) in copy.tables.iter_mut().enumerate() {
            let old_id = table.id;
            let new_id = next_table_id.saturating_add(offset as u32);
            let old_name = table.name.clone();
            let new_name = rspreadsheet_model::allocate_unique_table_name(
                &old_name,
                new_id,
                &mut used_table_names_lower,
            );
            table.id = new_id;
            table.name = new_name.clone();
            table.display_name = new_name.clone();
            for col in &mut table.columns {
                if let Some(ref mut f) = col.calculated_column_formula {
                    *f = rspreadsheet_model::rewrite_table_name_in_formula(f, &old_name, &new_name);
                }
                if let Some(ref mut f) = col.totals_row_formula {
                    *f = rspreadsheet_model::rewrite_table_name_in_formula(f, &old_name, &new_name);
                }
            }
            table_map.push((old_id, new_id, old_name, new_name));
        }
        copy.raw_ext_lst = None;
        for ext in copy.data_bar_exts.values_mut() {
            ext.x14_id = None;
        }
        let stale_formula_cells: Vec<(RowId, ColId)> = copy
            .iter_populated_cells()
            .into_iter()
            .filter_map(|(_, _, r, c, v)| v.formula.map(|_| (r, c)))
            .collect();
        for (r, c) in stale_formula_cells {
            copy.set_formula(r, c, None);
        }
        for rule in &mut copy.conditional_formats {
            for formula in rule.kind.formulas_mut() {
                *formula = rewrite_sheet_refs_in_formula(formula, &orig_name, name);
            }
        }
        for rule in &mut copy.data_validations {
            for formula in rule.kind.formulas_mut() {
                *formula = rewrite_sheet_refs_in_formula(formula, &orig_name, name);
            }
        }
        for chart in copy.drawings.iter_mut().filter_map(|d| d.chart.as_mut()) {
            for formula in &mut chart.formulas {
                *formula = rewrite_sheet_refs_in_formula(formula, &orig_name, name);
            }
        }
        self.wb.sheets.pop();
        self.wb.sheets.insert(sheet as usize + 1, copy);
        copy_preserved_sheet_protection(&mut self.wb, from, id);
        let local_names: Vec<_> = self
            .wb
            .defined_names
            .iter()
            .filter(|dn| dn.scope == Some(from))
            .cloned()
            .collect();
        for mut dn in local_names {
            dn.scope = Some(id);
            dn.formula = rewrite_sheet_refs_in_formula(&dn.formula, &orig_name, name);
            self.wb.set_defined_name(dn);
        }

        for (at, ast_opt, text, is_cse_array, is_legacy_implicit, loaded_da, loaded_rect) in
            formulas
        {
            let coord = CellCoord::new(id, at.row, at.col);
            let mut rewritten = if let Some(mut ast) = ast_opt {
                super::clip::for_each_reference(&mut ast, |node| match node {
                    ExprAst::CellRef(cr)
                        if cr.sheet == rspreadsheet_calc::ast::BoundSheet::Local(from) =>
                    {
                        cr.sheet = rspreadsheet_calc::ast::BoundSheet::Current;
                    }
                    ExprAst::RangeRef(rr)
                        if rr.sheet == rspreadsheet_calc::ast::BoundSheet::Local(from) =>
                    {
                        rr.sheet = rspreadsheet_calc::ast::BoundSheet::Current;
                    }
                    ExprAst::StructuredRef(sr)
                        if sr.table_sheet.is_none() || sr.table_sheet == Some(from) =>
                    {
                        let matched = sr
                            .table_id
                            .and_then(|tid| {
                                table_map.iter().find(|(old_id, _, _, _)| *old_id == tid)
                            })
                            .or_else(|| {
                                (!sr.table_name.is_empty()).then(|| {
                                    table_map.iter().find(|(_, _, old_nm, _)| {
                                        rspreadsheet_model::excel_names_eq_ignore_case(
                                            old_nm,
                                            sr.table_name.as_ref(),
                                        )
                                    })
                                })?
                            });
                        if let Some(&(_, new_id, _, ref new_name)) = matched {
                            sr.table_id = Some(new_id);
                            if sr.table_sheet == Some(from) {
                                sr.table_sheet = Some(id);
                            }
                            if !sr.table_name.is_empty() {
                                sr.table_name = new_name.clone().into_boxed_str();
                            }
                        }
                    }
                    _ => {}
                });
                format_expr_ast(
                    &self.wb,
                    id,
                    &ast,
                    FormulaDialect::DisplayWithCulture(NumberCulture::EN_US),
                    &NumberCulture::EN_US,
                )
            } else {
                rewrite_sheet_refs_in_formula(&text, &orig_name, name)
            };
            for (_, _, old_tbl, new_tbl) in &table_map {
                rewritten =
                    rspreadsheet_model::rewrite_table_name_in_formula(&rewritten, old_tbl, new_tbl);
            }
            if let Ok(mut rec) = self.bind_stored_formula(coord, &rewritten) {
                rec.is_cse_array = is_cse_array;
                rec.is_legacy_implicit = is_legacy_implicit;
                rec.loaded_is_dynamic_array = loaded_da;
                rec.loaded_array_ref = loaded_rect;
                let fid = rec.fid;
                self.calc
                    .set_legacy_implicit_intersection(fid, is_legacy_implicit);
                self.bound_formulas.insert(coord, rec);
                if let Some(store) = self.wb.sheet_mut(id) {
                    store.set_formula(at.row, at.col, Some(fid));
                }
            } else {
                self.register_verbatim_formula(
                    coord,
                    rewritten,
                    loaded_da,
                    is_cse_array,
                    loaded_rect,
                    false,
                );
            }
        }
        for (at, xml_formula, is_dynamic_array, is_cse_array, array_ref, unshifted) in
            verbatim_on_sheet
        {
            let coord = CellCoord::new(id, at.row, at.col);
            let mut rewritten = rewrite_sheet_refs_in_formula(&xml_formula, &orig_name, name);
            for (_, _, old_tbl, new_tbl) in &table_map {
                rewritten =
                    rspreadsheet_model::rewrite_table_name_in_formula(&rewritten, old_tbl, new_tbl);
            }
            let fid = self.register_verbatim_formula(
                coord,
                rewritten,
                is_dynamic_array,
                is_cse_array,
                array_ref,
                unshifted,
            );
            if let Some(store) = self.wb.sheet_mut(id) {
                store.set_formula(at.row, at.col, fid);
            }
        }

        let seq = self.local_undo.alloc_structural_seq();
        self.local_undo.record_entry(LocalUndoEntry::RemoveAddedSheet {
            seq,
            sheet: id,
            prev_active_sheet: prev_active,
        });
        let _ = self.calc.recalculate_all(&mut self.wb);
        self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
        Ok(())
    }

    #[cfg(feature = "collab")]
    fn copy_sheet(
        &mut self,
        from: SheetId,
        index: u16,
        name: String,
        now: u64,
    ) -> Result<(), WasmEngineError> {
        self.collab.try_apply_local_mutation(
            &mut self.wb,
            LocalMutation::AddSheet { name: name.clone() },
            now,
        )?;
        self.collab.project_if_stale(&mut self.wb);
        let Some(to) = self.wb.sheet_id_by_name(&name) else {
            return Ok(());
        };
        self.collab.try_apply_local_mutation(
            &mut self.wb,
            LocalMutation::CopySheetContents { from, to },
            now,
        )?;
        self.collab.try_apply_local_mutation(
            &mut self.wb,
            LocalMutation::MoveSheet {
                sheet: to,
                target_idx: index as usize + 1,
            },
            now,
        )?;
        self.collab.project_if_stale(&mut self.wb);
        let copied: Vec<CellCoord> = self
            .bound_formulas
            .keys()
            .chain(self.verbatim_formulas.keys())
            .filter(|at| at.sheet == from)
            .map(|at| CellCoord::new(to, at.row, at.col))
            .collect();
        self.remap_copied_sheet_table_formulas(from, to, &copied, now)?;
        self.reconcile_formulas_from_collab(&copied);
        self.follow_sheet_copy(from, to, now)
    }

    /// Remaps CRDT structured table references on a newly duplicated worksheet `to` so unqualified
    /// (`[@Col]`) and qualified (`Bang1[Col]`) references bind to `to`'s copied table IDs/names
    /// BEFORE `reconcile_formulas_from_collab` projects them (preventing `#REF!` on both local and
    /// remote peers).
    #[cfg(feature = "collab")]
    fn remap_copied_sheet_table_formulas(
        &mut self,
        from: SheetId,
        to: SheetId,
        copied: &[CellCoord],
        now: u64,
    ) -> Result<(), WasmEngineError> {
        let table_map: Vec<(u32, u32, String, String)> = match (
            self.wb.sheet(from),
            self.wb.sheet(to),
        ) {
            (Some(src), Some(dst)) => src
                .tables
                .iter()
                .zip(dst.tables.iter())
                .map(|(st, dt)| (st.id, dt.id, st.name.clone(), dt.name.clone()))
                .collect(),
            _ => Vec::new(),
        };
        if table_map.is_empty() {
            return Ok(());
        }

        let mut updates: Vec<(CellCoord, CellValue, String, bool)> = Vec::new();
        for &coord in copied {
            let Some(raw_collab_src) = self.collab.cell_formula(coord).map(str::to_string) else {
                continue;
            };
            let is_cse_array = self.collab.cell_is_cse_array(coord);
            let cached_val = self
                .wb
                .sheet(coord.sheet)
                .map(|s| s.get_value(coord.row, coord.col))
                .unwrap_or(CellValue::Empty);
            let (unwrapped, meta_is_da, meta_array_ref, meta_is_legacy_implicit) =
                crate::decode_crdt_formula_envelope(&raw_collab_src);
            if is_encoded_crdt_formula(unwrapped) {
                if let Some(mut anchored) = decode_anchored_formula(unwrapped) {
                    let mut changed = false;
                    super::clip::for_each_reference(&mut anchored, |node| {
                        if let ExprAst::StructuredRef(sr) = node {
                            let targets_from =
                                sr.table_sheet.is_none() || sr.table_sheet == Some(from);
                            if !targets_from {
                                return;
                            }
                            let matched = sr
                                .table_id
                                .and_then(|tid| {
                                    table_map.iter().find(|(old_id, _, _, _)| *old_id == tid)
                                })
                                .or_else(|| {
                                    (!sr.table_name.is_empty()).then(|| {
                                        table_map.iter().find(|(_, _, old_nm, _)| {
                                            rspreadsheet_model::excel_names_eq_ignore_case(
                                                old_nm,
                                                sr.table_name.as_ref(),
                                            )
                                        })
                                    })?
                                });
                            if let Some(&(_, new_id, _, ref new_name)) = matched {
                                sr.table_id = Some(new_id);
                                if sr.table_sheet == Some(from) {
                                    sr.table_sheet = Some(to);
                                }
                                if !sr.table_name.is_empty() {
                                    sr.table_name = new_name.clone().into_boxed_str();
                                }
                                changed = true;
                            }
                        }
                    });
                    if changed {
                        let reencoded = encode_anchored_formula(&self.wb, &anchored);
                        let wrapped = crate::encode_crdt_formula_envelope(
                            &reencoded,
                            meta_is_da,
                            meta_array_ref,
                            meta_is_legacy_implicit,
                        );
                        updates.push((coord, cached_val, wrapped, is_cse_array));
                    }
                }
            } else {
                let mut rewritten = unwrapped.to_string();
                for (_, _, old_nm, new_nm) in &table_map {
                    rewritten = rspreadsheet_model::rewrite_table_name_in_formula(
                        &rewritten, old_nm, new_nm,
                    );
                }
                if rewritten != unwrapped {
                    let wrapped = crate::encode_crdt_formula_envelope(
                        &rewritten,
                        meta_is_da,
                        meta_array_ref,
                        meta_is_legacy_implicit,
                    );
                    updates.push((coord, cached_val, wrapped, is_cse_array));
                }
            }
        }

        for (coord, cached_val, new_src, is_cse_array) in updates {
            let crdt_val = CrdtValue::from_model(&cached_val, &self.wb);
            self.collab.try_apply_local_mutation(
                &mut self.wb,
                LocalMutation::SetCellContent {
                    sheet: coord.sheet,
                    row: coord.row,
                    col: coord.col,
                    content: CellContent {
                        value: crdt_val,
                        formula: Some(new_src),
                        is_cse_array,
                    },
                },
                now,
            )?;
        }
        self.collab.project_if_stale(&mut self.wb);
        Ok(())
    }
}

/// Rewrites explicit references to local `orig_name` inside a copied sheet's formula
/// (`'O''Brien'!A1` -> `'O''Brien (2)'!A1`) without touching external workbook references
/// (`[1]Sheet1!A1` or `[1]Sheet1!A1:Sheet1!B2`).
pub(crate) fn rewrite_sheet_refs_in_formula(
    formula: &str,
    orig_name: &str,
    new_name: &str,
) -> String {
    use rspreadsheet_model::formula_refs::{
        FormulaPiece, is_external_sheet_piece, split_formula_refs,
    };
    let pieces = split_formula_refs(formula);
    let mut rebuilt = String::with_capacity(formula.len());
    let mut ext_ref_active = false;
    let mut prev_was_ext_colon = false;
    for piece in pieces {
        match piece {
            FormulaPiece::Sheet(s) => {
                if is_external_sheet_piece(s) || prev_was_ext_colon {
                    ext_ref_active = true;
                    prev_was_ext_colon = false;
                    rebuilt.push_str(s);
                    continue;
                }
                ext_ref_active = false;
                prev_was_ext_colon = false;
                let matches_local = s.strip_suffix('!').is_some_and(|n| {
                    let unquoted = rspreadsheet_model::unquote_sheet_name(n);
                    rspreadsheet_model::excel_names_eq_ignore_case(
                        unquoted.as_deref().unwrap_or(n),
                        orig_name,
                    )
                });
                if matches_local {
                    rebuilt.push_str(&rspreadsheet_model::quote_sheet_name(new_name));
                    rebuilt.push('!');
                } else {
                    rebuilt.push_str(s);
                }
            }
            FormulaPiece::Cell { .. } | FormulaPiece::Rows { .. } | FormulaPiece::Cols { .. } => {
                prev_was_ext_colon = false;
                rebuilt.push_str(&piece.to_string());
            }
            FormulaPiece::Text(":") if ext_ref_active => {
                prev_was_ext_colon = true;
                ext_ref_active = false;
                rebuilt.push(':');
            }
            other => {
                ext_ref_active = false;
                prev_was_ext_colon = false;
                rebuilt.push_str(&other.to_string());
            }
        }
    }
    rebuilt
}

/// Cell the relative references of each rule on a sheet are written for; `true` for a validation.
#[cfg(feature = "collab")]
pub(crate) type RuleBases = HashMap<(bool, RuleId), (u32, u32)>;

#[cfg(feature = "collab")]
impl WorkbookEngine {
    pub(crate) fn rule_bases(&self, sheet: SheetId) -> RuleBases {
        let Some(store) = self.wb.sheet(sheet) else {
            return RuleBases::new();
        };
        let formats = store.conditional_formats.iter();
        let validations = store.data_validations.iter();
        formats
            .map(|r| ((false, r.id), &r.ranges))
            .chain(validations.map(|r| ((true, r.id), &r.ranges)))
            .filter_map(|(key, ranges)| {
                Some((key, rspreadsheet_model::rule_base_cell(ranges, store)?))
            })
            .collect()
    }

    /// Puts what `rewrite` makes of every formula of a name, rule or chart in place, and returns the formulas
    /// it replaced.
    pub(crate) fn rewrite_rule_formulas(
        &mut self,
        rewrite: impl Fn(&Workbook, &RuleOwner, &str) -> String,
    ) -> RuleTexts {
        let wb = &self.wb;
        let mut texts = RuleTexts::new();
        let mut add = |owner: RuleOwner, formulas: Vec<&mut String>| {
            let new: Vec<String> = formulas.iter().map(|f| rewrite(wb, &owner, f)).collect();
            if new.iter().zip(&formulas).any(|(new, old)| new != *old) {
                texts.push((owner, new));
            }
        };
        for name in &wb.defined_names {
            let owner = RuleOwner::Name(name.scope, name.name.clone());
            add(owner, vec![&mut name.formula.clone()]);
        }
        for sheet in &wb.sheets {
            for rule in &sheet.conditional_formats {
                let owner = RuleOwner::Format(sheet.id, rule.id);
                add(owner, rule.kind.clone().formulas_mut());
            }
            for rule in &sheet.data_validations {
                let owner = RuleOwner::Validation(sheet.id, rule.id);
                add(owner, rule.kind.clone().formulas_mut());
            }
            for drawing in &sheet.drawings {
                if let Some(chart) = &drawing.chart {
                    let owner = RuleOwner::Chart(sheet.id, drawing.id);
                    add(owner, chart.formulas.clone().iter_mut().collect());
                }
            }
        }
        swap_rule_texts(&mut self.wb, &mut texts);
        texts
    }

    pub(crate) fn record_rule_texts(&mut self, texts: RuleTexts) {
        if texts.is_empty() {
            return;
        }
        let seq = self.local_undo.alloc_structural_seq();
        self.local_undo
            .record_entry(LocalUndoEntry::RuleTexts { seq, texts });
    }

    /// Follows rows (or columns) of `edited` that moved, in the formulas of names, rules and charts. `place`
    /// maps an old index to the new one, and says whether that row is still there; `bases` are the
    /// rules' cells before the move.
    pub(crate) fn shifted_rule_formulas(
        &mut self,
        edited: SheetId,
        rows: bool,
        bases: &RuleBases,
        place: &dyn Fn(u32) -> (u32, bool),
    ) -> RuleTexts {
        let moved = self.rule_bases(edited);
        self.rewrite_rule_formulas(|wb, owner, formula| {
            let (home, key) = match owner {
                RuleOwner::Name(..) => (None, None),
                RuleOwner::Format(sheet, id) => (Some(*sheet), Some((false, *id))),
                RuleOwner::Validation(sheet, id) => (Some(*sheet), Some((true, *id))),
                RuleOwner::Chart(sheet, _) => (Some(*sheet), None),
            };
            let axis = |cell: &(u32, u32)| if rows { cell.0 } else { cell.1 };
            let base = |cells: &RuleBases| Some(axis(cells.get(&key?)?));
            let bases = if home == Some(edited) {
                base(bases).zip(base(&moved))
            } else {
                // Nothing moved around a rule of another sheet.
                key.map(|_| (0, 0))
            };
            let shift = FormulaShift {
                wb,
                home,
                edited,
                rows,
                bases,
                place: Some(place),
            };
            shift.apply_for(owner, formula)
        })
    }

    /// Turns the references into `sheet`, which is about to be deleted, into `#REF!`.
    pub(crate) fn break_rule_formulas(&mut self, sheet: SheetId) -> RuleTexts {
        self.rewrite_rule_formulas(|wb, owner, formula| {
            let home = match owner {
                RuleOwner::Name(home, _) => *home,
                RuleOwner::Format(home, _)
                | RuleOwner::Validation(home, _)
                | RuleOwner::Chart(home, _) => Some(*home),
            };
            if home == Some(sheet) {
                return formula.to_owned();
            }
            let shift = FormulaShift {
                wb,
                home,
                edited: sheet,
                rows: true,
                bases: None,
                place: None,
            };
            shift.apply_for(owner, formula)
        })
    }

    pub(crate) fn shift_rule_formulas(
        &mut self,
        edited: SheetId,
        rows: bool,
        bases: &RuleBases,
        place: &dyn Fn(u32) -> (u32, bool),
    ) {
        let texts = self.shifted_rule_formulas(edited, rows, bases, place);
        self.record_rule_texts(texts);
    }
}

/// See [`WorkbookEngine::shifted_rule_formulas`]. The results match what the shared workbook makes of
/// the same edit (`project_formula` in `rspreadsheet-collab`).
#[cfg(feature = "collab")]
struct FormulaShift<'a> {
    wb: &'a Workbook,
    home: Option<SheetId>,
    edited: SheetId,
    rows: bool,
    /// Index of the cell relative references count from, before and after. A name has none, and its
    /// relative references stay as they are.
    bases: Option<(u32, u32)>,
    /// `None` when the whole sheet goes.
    place: Option<&'a dyn Fn(u32) -> (u32, bool)>,
}

#[cfg(feature = "collab")]
impl FormulaShift<'_> {
    fn apply_for(&self, owner: &RuleOwner, formula: &str) -> String {
        if !matches!(owner, RuleOwner::Chart(..)) {
            return self.apply(formula);
        }
        let pinned = rspreadsheet_model::formula_refs::pin_formula_refs(formula);
        let moved = self.apply(&pinned);
        if moved == pinned {
            formula.to_owned()
        } else {
            moved
        }
    }

    fn apply(&self, formula: &str) -> String {
        use rspreadsheet_model::formula_refs::{
            is_external_sheet_piece, split_formula_refs, FormulaPiece,
        };
        let pieces = split_formula_refs(formula);
        let mut out = String::with_capacity(formula.len());
        let mut sheet = self.home;
        let mut external = false;
        let mut i = 0;
        while i < pieces.len() {
            let start = i;
            if let FormulaPiece::Sheet(name) = &pieces[i] {
                // The second sheet of `[1]A!B1:A!B2` belongs to the other workbook too.
                external = is_external_sheet_piece(name) || (external && i > 0);
                sheet = name
                    .strip_suffix('!')
                    .and_then(|name| self.wb.sheet_id_by_name(name));
                i += 1;
            } else if !(external && pieces[i] == FormulaPiece::Text(":")) {
                external = false;
                sheet = self.home;
            }
            let (mut refs, len) = match pieces.get(i..).unwrap_or_default() {
                [a @ FormulaPiece::Cell { .. }, FormulaPiece::Text(":"), b @ FormulaPiece::Cell { .. }, ..] => {
                    (vec![a.clone(), b.clone()], 3)
                }
                [a @ (FormulaPiece::Cell { .. }
                | FormulaPiece::Rows { .. }
                | FormulaPiece::Cols { .. }), ..] => (vec![a.clone()], 1),
                _ => (vec![], usize::from(i == start)),
            };
            i += len;
            let mut ends: Vec<&mut AxisRef> = refs
                .iter_mut()
                .flat_map(|piece| match piece {
                    FormulaPiece::Cell { row, .. } if self.rows => vec![row],
                    FormulaPiece::Cell { col, .. } if !self.rows => vec![col],
                    FormulaPiece::Rows { from, to, .. } if self.rows => vec![from, to],
                    FormulaPiece::Cols { from, to, .. } if !self.rows => vec![from, to],
                    _ => vec![],
                })
                .collect();
            let before: Vec<AxisRef> = ends.iter().map(|end| **end).collect();
            let after = match sheet {
                Some(_) if external || len == 0 => Some(before.clone()),
                Some(sheet) if sheet == self.edited && self.place.is_none() => None,
                Some(sheet) if !ends.is_empty() => self.moved(sheet, &before),
                _ => Some(before.clone()),
            };
            match after {
                None => out.push_str("#REF!"),
                Some(after) if after != before => {
                    for (end, to) in ends.iter_mut().zip(after) {
                        **end = to;
                    }
                    if let FormulaPiece::Sheet(name) = &pieces[start] {
                        out.push_str(name);
                    }
                    let texts: Vec<String> = refs.iter().map(ToString::to_string).collect();
                    out.push_str(&texts.join(":"));
                }
                Some(_) => pieces[start..i]
                    .iter()
                    .for_each(|piece| out.push_str(&piece.to_string())),
            }
        }
        out
    }

    /// New ends of one reference into `sheet`; `None` when what it pointed at is gone.
    fn moved(&self, sheet: SheetId, ends: &[AxisRef]) -> Option<Vec<AxisRef>> {
        let max = if self.rows {
            EXCEL_MAX_ROWS
        } else {
            EXCEL_MAX_COLS
        };
        if self.bases.is_none() && ends.iter().any(|&(_, pinned)| !pinned) {
            return Some(ends.to_vec());
        }
        let place = |index| match self.place {
            Some(place) if sheet == self.edited => place(index),
            _ => (index, true),
        };
        if let &[(a, true), (b, true)] = ends {
            let ((first, _), (last, alive)) = (place(a.min(b)), place(a.max(b)));
            let last = if alive { last } else { last.checked_sub(1)? };
            return (first <= last && last < max).then(|| vec![(first, true), (last, true)]);
        }
        ends.iter()
            .enumerate()
            .map(|(nth, &(index, pinned))| {
                let (at, alive) = place(index);
                if pinned {
                    return match alive {
                        true => Some((at, true)),
                        false if ends.len() == 1 => None,
                        false => Some((at.checked_sub(nth as u32)?, true)),
                    };
                }
                let (from, to) = self.bases?;
                let offset = if Some(sheet) != self.home || sheet != self.edited {
                    i64::from(index) - i64::from(from)
                } else {
                    // Deleted neighbours in between do not count.
                    let (base, base_alive) = place(from);
                    let distance = i64::from(at) - i64::from(base);
                    match index.cmp(&from) {
                        Ordering::Equal => 0,
                        Ordering::Greater => distance + i64::from(!base_alive),
                        Ordering::Less => distance - i64::from(!alive),
                    }
                };
                Some((u32::try_from(i64::from(to) + offset).ok()?, false))
            })
            .collect::<Option<Vec<_>>>()
            .filter(|ends| ends.iter().all(|&(index, _)| index < max))
    }
}

/// Characters as wide as they are tall: Chinese, Japanese and Korean, and full-width forms.
fn is_cjk(c: char) -> bool {
    matches!(c, '\u{2E80}'..='\u{9FFF}' | '\u{AC00}'..='\u{D7AF}' | '\u{F900}'..='\u{FAFF}'
        | '\u{FF01}'..='\u{FF60}' | '\u{FFE0}'..='\u{FFE6}' | '\u{20000}'..='\u{3FFFF}')
}

/// Punctuation that never starts a line.
fn closes(c: char) -> bool {
    "、。〉》」』】！），：；？".contains(c)
}

/// Width of a character next to a lower-case letter, on the wide side of Segoe UI and Arial.
fn char_units(c: char) -> f64 {
    match c {
        c if is_cjk(c) => 1.87,
        'M' | 'W' | '@' | '%' => 1.75,
        c if c.is_uppercase() => 1.3,
        _ => 1.0,
    }
}

fn text_units(text: &str) -> f64 {
    text.chars().map(char_units).sum()
}

/// Lines one paragraph takes at a width of `per_line` lower-case letters, breaking between words and
/// after any CJK character.
fn wrapped_lines(paragraph: &str, per_line: f64) -> usize {
    let mut lines = 1;
    let mut used = 0.0;
    let mut gap = 0.0;
    let mut rest = paragraph;
    while let Some(first) = rest.chars().next() {
        let end = if first == ' ' {
            1
        } else if is_cjk(first) {
            let after = &rest[first.len_utf8()..];
            rest.len() - after.trim_start_matches(closes).len()
        } else {
            rest.find(|c| c == ' ' || is_cjk(c)).unwrap_or(rest.len())
        };
        let (piece, after) = rest.split_at(end);
        rest = after;
        let mut width = text_units(piece);
        if piece == " " {
            gap += width;
            continue;
        }
        if used + gap + width <= per_line {
            used += gap + width;
        } else {
            lines += usize::from(used > 0.0);
            // A word longer than the line is broken across lines.
            while width > per_line {
                lines += 1;
                width -= per_line;
            }
            used = width;
        }
        gap = 0.0;
    }
    lines
}

#[cfg(test)]
mod tests {
    use super::wrapped_lines;

    #[test]
    fn text_wraps_between_words_and_breaks_long_ones() {
        assert_eq!(wrapped_lines("", 10.0), 1);
        assert_eq!(wrapped_lines("một hai ba", 10.0), 1);
        assert_eq!(wrapped_lines("một hai ba bốn", 10.0), 2);
        assert_eq!(wrapped_lines("abcdefghijkl", 5.0), 3);
        assert_eq!(wrapped_lines("ab abcdefghij c", 5.0), 4);
        assert_eq!(wrapped_lines("越南赐昌FREETREND", 14.0), 2);
        assert_eq!(wrapped_lines("越南赐昌越南", 6.0), 2);
        assert_eq!(wrapped_lines("越南，赐昌", 4.0), 3);
    }

    #[cfg(not(feature = "collab"))]
    #[test]
    fn duplicate_sheet_no_default_features_rewrites_formulas_cf_and_dv_with_apostrophe() {
        let mut e = crate::WorkbookEngine::new("en-US");
        e.rename_sheet_native(0, "O'Brien").unwrap();
        e.set_cell_input_native(0, 0, 0, "10", 1_000.0).unwrap();
        e.set_cell_input_native(0, 1, 0, "='O''Brien'!A1*2", 1_001.0)
            .unwrap();
        assert_eq!(e.get_cell_display(0, 1, 0), "20");

        let cf_fields: Vec<String> = [
            "kind",
            "formula",
            "formula1",
            "='O''Brien'!$A$1>50",
            "style.bgColor",
            "#FF0000",
        ]
        .into_iter()
        .map(str::to_string)
        .collect();
        e.set_conditional_format_native(0, "", &[0, 0, 0, 0], cf_fields, (0, 0), 1_002.0)
            .unwrap();

        let dv_fields: Vec<String> = [
            "kind",
            "custom",
            "formula1",
            "='O''Brien'!$A$1>0",
            "showError",
            "true",
            "errorStyle",
            "stop",
        ]
        .into_iter()
        .map(str::to_string)
        .collect();
        e.set_data_validation_native(0, &[0, 1, 0, 1], dv_fields, (0, 1), 1_003.0)
            .unwrap();

        let dup_idx = e.duplicate_sheet_native(0, 1_004.0).unwrap();
        assert_eq!(dup_idx, 1);

        e.set_cell_input_native(dup_idx, 0, 0, "100", 1_005.0)
            .unwrap();
        assert_eq!(
            e.get_cell_display(dup_idx, 1, 0),
            "200",
            "duplicated sheet formula must point to duplicated sheet"
        );
        assert_eq!(
            e.get_cell_display(0, 1, 0),
            "20",
            "original sheet must stay untouched"
        );

        let cf_json = e.conditional_formats(dup_idx, 0, 0);
        assert!(
            cf_json.contains("O''Brien (2)"),
            "duplicated CF formula must reference 'O''Brien (2)': {cf_json}"
        );
        let dv_json = e.data_validations(dup_idx, 0, 1);
        assert!(
            dv_json.contains("O''Brien (2)"),
            "duplicated DV formula must reference 'O''Brien (2)': {dv_json}"
        );
    }
}
