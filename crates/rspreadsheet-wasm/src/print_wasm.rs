//! WASM Page Setup & Lazy Two-Phase Print Pagination / Vector HTML Bridge (`print_wasm.rs`).
//!
//! Connects [`rspreadsheet_model::PageSetup`] and [`rspreadsheet_layout::compute_print_plan`] /
//! [`rspreadsheet_layout::render_print_plan_to_html`] directly to JavaScript without ever
//! serializing whole-sheet cell snapshots (`0 B` whole-table JSON, `< 10ms` planning on `50,000 × 26`).

use std::fmt::Write as _;

use rspreadsheet_layout::{
    append_print_plan_sections_html, compute_print_plan, render_print_plan_to_html,
    wrap_print_document_html, MediaBytesResolver, PrintHtmlRenderOptions, PrintPlan,
    PrintPlanOptions, RuleContext,
};
use rspreadsheet_locale::LocaleId;
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{
    excel_names_eq_ignore_case, resolve_stable_range, PageMargins, PageOrder, PageOrientation,
    PageSetup, PaperSize, SheetStore, SheetVisibility, VisualRect, EXCEL_MAX_COLS, EXCEL_MAX_ROWS,
};
use rspreadsheet_xlsx::inflate_media_asset;
use wasm_bindgen::prelude::*;

use super::error::WasmEngineError;
use super::rules;
use super::smart_data::{parse_json_str, JsonVal};
use super::ui::{push_json_str, JsonFields, SheetEdit};
use super::WorkbookEngine;

#[derive(Clone, PartialEq)]
pub(crate) struct LayoutGeometryStamp {
    rows_layout_epoch: u64,
    rows_metric_epoch: u64,
    cols_layout_epoch: u64,
    cols_metric_epoch: u64,
    merges_epoch: u64,
    used_bounds: Option<VisualRect>,
    page_setup: PageSetup,
    local_filter_sig: Option<(String, u32)>,
}

#[derive(Clone, Copy, PartialEq, Eq, Debug, Default)]
enum PrintScopeMode {
    #[default]
    ActiveSheet,
    Selection,
    Workbook,
}

#[derive(Clone, Default)]
struct ParsedPrintOverride {
    has_setup_patch: bool,
    scope: PrintScopeMode,
    selection_range: Option<VisualRect>,
    ignore_print_area: bool,
    locale_override: Option<String>,
    date_text: Option<String>,
    explicit_default_header: Option<Option<String>>,
    explicit_default_footer: Option<Option<String>>,
}

#[wasm_bindgen]
impl WorkbookEngine {
    /// Returns the persisted [`PageSetup`] of `sheet` (0-based index) as compact JSON.
    #[cold]
    #[must_use]
    pub fn get_sheet_page_setup_json(&self, sheet: u32) -> String {
        let Some(idx) = u16::try_from(sheet).ok().map(usize::from) else {
            return serialize_page_setup_json(None, &PageSetup::default());
        };
        let Some(store) = self.wb.sheets.get(idx) else {
            return serialize_page_setup_json(None, &PageSetup::default());
        };
        serialize_page_setup_json(Some(store), &store.page_setup)
    }

    /// Monotonic per-sheet layout geometry epoch incrementing ONLY when row heights, column widths,
    /// row/column visibility (including AutoFilter & LocalFilterView), row/column count, merged
    /// regions, `PageSetup`, or `used_visual_bounds` boundary change — remaining constant across
    /// cell value/formula edits inside the already-used region.
    #[must_use]
    pub fn layout_geometry_epoch(&self, sheet: u16) -> u32 {
        let Some(store) = self.wb.sheets.get(sheet as usize) else {
            return 0;
        };
        let local_filter_sig = self
            .filter_views
            .active_view_for(store.id)
            .map(|v| (v.id.clone(), v.hidden_count));
        let stamp = LayoutGeometryStamp {
            rows_layout_epoch: store.rows.layout_epoch(),
            rows_metric_epoch: store.rows.metric_epoch(),
            cols_layout_epoch: store.cols.layout_epoch(),
            cols_metric_epoch: store.cols.metric_epoch(),
            merges_epoch: store.merges_epoch(),
            used_bounds: store.used_visual_bounds(),
            page_setup: store.page_setup.clone(),
            local_filter_sig,
        };
        let mut map = self.geometry_epochs.borrow_mut();
        match map.get_mut(&store.id) {
            Some((prev_stamp, epoch)) => {
                if *prev_stamp != stamp {
                    *prev_stamp = stamp;
                    *epoch = epoch.wrapping_add(1).max(1);
                }
                *epoch
            }
            None => {
                map.insert(store.id, (stamp, 1));
                1
            }
        }
    }

    /// Patches and persists `sheet`'s [`PageSetup`] (with full Undo/Redo, CRDT sync, and `.xlsx` / `RSWB` persistence).
    #[cold]
    pub fn set_sheet_page_setup_json(
        &mut self,
        sheet: u32,
        json: &str,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        let sheet_u16 = u16::try_from(sheet).map_err(|_| {
            JsValue::from_str(
                &WasmEngineError::SheetOutOfRange {
                    sheet: u16::MAX,
                    count: self.wb.sheets.len(),
                }
                .to_string(),
            )
        })?;
        self.set_sheet_page_setup_native(sheet_u16, json, now_ms)
            .map_err(|e| JsValue::from_str(&e.to_string()))
    }

    /// Computes Phase-1 pagination metrics, scale, paper dimensions, print area, and `rowBreaks` / `colBreaks`
    /// in `< 10ms` with **0 bytes of cell JSON**, honoring both `AutoFilter` and `LocalFilterView` hidden rows.
    #[cold]
    #[must_use]
    pub fn compute_print_plan_json(&mut self, sheet: u32, override_json: &str) -> String {
        self.ensure_spatials_synced();
        let parsed_val = non_empty_json(override_json);
        let meta = parse_override_meta(parsed_val.as_ref());

        let idx = u16::try_from(sheet)
            .ok()
            .map(usize::from)
            .filter(|&i| i < self.wb.sheets.len())
            .unwrap_or_else(|| {
                self.wb
                    .sheets
                    .iter()
                    .position(|s| s.id == self.wb.active_sheet)
                    .unwrap_or(0)
            });

        if self.wb.sheets.is_empty() {
            return empty_plan_json();
        }

        if meta.scope == PrintScopeMode::Workbook {
            return self.compute_workbook_print_plan_json(idx, parsed_val.as_ref(), &meta);
        }

        let plan = self.build_sheet_print_plan(idx, parsed_val.as_ref(), &meta);
        serialize_print_plan_json(&plan)
    }

    /// Renders only the requested 1-based page range `start_page..=end_page` directly from Rust into
    /// standalone Light-Paper (`#FFFFFF` paper, `#22252A` ink) vector HTML/SVG.
    #[cold]
    #[must_use]
    pub fn render_print_pages_html(
        &mut self,
        sheet: u32,
        start_page: u32,
        end_page: u32,
        title: &str,
        override_json: &str,
    ) -> String {
        self.ensure_spatials_synced();
        let parsed_val = non_empty_json(override_json);
        let meta = parse_override_meta(parsed_val.as_ref());

        let wb_title = if title.trim().is_empty() {
            "RSpreadsheet"
        } else {
            title
        };
        let eff_locale = meta
            .locale_override
            .as_deref()
            .unwrap_or(&self.locale_id);
        let html_lang = html_lang_for_locale(eff_locale);
        let date_str = meta
            .date_text
            .clone()
            .unwrap_or_else(|| iso_date_from_unix_ms(self.calc.clock_unix_ms()));

        let default_hdr_owned = meta
            .explicit_default_header
            .as_ref()
            .and_then(Clone::clone)
            .filter(|s| !s.trim().is_empty());
        let default_ftr_owned = meta
            .explicit_default_footer
            .as_ref()
            .and_then(Clone::clone)
            .filter(|s| !s.trim().is_empty());

        if self.wb.sheets.is_empty() {
            return wrap_print_document_html(html_lang, wb_title, 210.0, 297.0, "");
        }

        let idx = u16::try_from(sheet)
            .ok()
            .map(usize::from)
            .filter(|&i| i < self.wb.sheets.len())
            .unwrap_or_else(|| {
                self.wb
                    .sheets
                    .iter()
                    .position(|s| s.id == self.wb.active_sheet)
                    .unwrap_or(0)
            });

        if meta.scope == PrintScopeMode::Workbook {
            return self.render_workbook_pages_html(
                idx,
                start_page,
                end_page,
                wb_title,
                html_lang,
                &date_str,
                default_hdr_owned.as_deref(),
                default_ftr_owned.as_deref(),
                parsed_val.as_ref(),
                &meta,
            );
        }

        let plan = self.build_sheet_print_plan(idx, parsed_val.as_ref(), &meta);
        let lo = start_page.max(1);
        let hi = if end_page == 0 {
            plan.total_pages.max(1)
        } else {
            end_page.max(lo)
        };

        let formulas = rules::CalcRuleFormulas {
            wb: &self.wb,
            calc: &self.calc,
            verbatim_formulas: &self.verbatim_formulas,
            verbatim_fid_to_coord: &self.verbatim_fid_to_coord,
        };
        let rule_ctx = RuleContext {
            formulas: &formulas,
            cache: &self.rule_cache,
            clock_unix_ms: self.calc.clock_unix_ms(),
            tz_offset_minutes: self.calc.timezone_offset_minutes(),
        };
        let wb_media = &self.wb.media;
        let resolver = |mid| {
            let asset = wb_media.get(mid)?;
            let bytes = inflate_media_asset(asset).ok()?;
            Some((asset.mime, bytes))
        };

        let opts = PrintHtmlRenderOptions {
            html_lang,
            workbook_title: wb_title,
            date_text: &date_str,
            default_header: default_hdr_owned.as_deref(),
            default_footer: default_ftr_owned.as_deref(),
            global_page_offset: 0,
            global_total_pages: None,
            emit_blank_page_when_empty: true,
            spatial: self.spatials.get(idx),
            media_resolver: Some(&resolver as &MediaBytesResolver<'_>),
        };

        render_print_plan_to_html(
            &self.wb,
            &plan,
            &self.culture,
            lo,
            hi,
            Some(rule_ctx),
            &opts,
        )
    }
}

impl WorkbookEngine {
    #[cold]
    #[inline(never)]
    pub fn set_sheet_page_setup_native(
        &mut self,
        sheet: u16,
        json: &str,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let Some(val) = parse_json_str(json.trim()) else {
            return Ok(());
        };

        // Pre-expand grid axes if `printArea`, `titleRows`, or `titleCols` extends past current materialized bounds.
        let mut need_max_row: Option<u32> = None;
        let mut need_max_col: Option<u32> = None;
        if let Some(pa_val) = val.get("printArea") {
            if let Some(rect) = parse_rect_json(pa_val) {
                need_max_row = Some(need_max_row.map_or(rect.bottom_row, |r| r.max(rect.bottom_row)));
                need_max_col = Some(need_max_col.map_or(rect.right_col, |c| c.max(rect.right_col)));
            }
        }
        if let Some(tr_val) = val.get("titleRows") {
            if let Some((_, r1)) = parse_pair_json(tr_val, EXCEL_MAX_ROWS - 1) {
                need_max_row = Some(need_max_row.map_or(r1, |r| r.max(r1)));
            }
        } else if let Some(rep_r) = val.get("repeatHeaderRows").and_then(JsonVal::as_u32) {
            if rep_r > 0 && rep_r <= EXCEL_MAX_ROWS {
                need_max_row = Some(need_max_row.map_or(rep_r - 1, |r| r.max(rep_r - 1)));
            }
        }
        if let Some(tc_val) = val.get("titleCols") {
            if let Some((_, c1)) = parse_pair_json(tc_val, EXCEL_MAX_COLS - 1) {
                need_max_col = Some(need_max_col.map_or(c1, |c| c.max(c1)));
            }
        } else if let Some(rep_c) = val.get("repeatHeaderCols").and_then(JsonVal::as_u32) {
            if rep_c > 0 && rep_c <= EXCEL_MAX_COLS {
                need_max_col = Some(need_max_col.map_or(rep_c - 1, |c| c.max(rep_c - 1)));
            }
        }

        if need_max_row.is_some() || need_max_col.is_some() {
            let r = need_max_row.unwrap_or(0);
            let c = need_max_col.unwrap_or(0);
            let _ = self.coord_at(sheet, r, c)?;
        }

        let (next_setup, touched_print_area, touched_print_titles, unchanged) = {
            let store = &self.wb.sheets[sheet as usize];
            let mut next = store.page_setup.clone();
            let (t_pa, t_pt) = apply_page_setup_patch(store, &mut next, &val);
            let same = next == store.page_setup;
            (next, t_pa, t_pt, same)
        };

        let mut edits = Vec::new();
        if !unchanged {
            edits.push(SheetEdit::PageSetup(sheet_id, Box::new(next_setup)));
        }

        // Clean up any preserved multi-area `_xlnm.Print_Area` / `_xlnm.Print_Titles` DefinedNames
        // scoped to this sheet so `.xlsx` save synthesizes strictly from `sheet.page_setup`.
        if touched_print_area {
            let existing_pa: Vec<String> = self
                .wb
                .defined_names
                .iter()
                .filter(|dn| {
                    dn.scope == Some(sheet_id)
                        && excel_names_eq_ignore_case(&dn.name, "_xlnm.Print_Area")
                })
                .map(|dn| dn.name.clone())
                .collect();
            for name in existing_pa {
                edits.push(SheetEdit::Name(Some(sheet_id), name, None));
            }
        }
        if touched_print_titles {
            let existing_pt: Vec<String> = self
                .wb
                .defined_names
                .iter()
                .filter(|dn| {
                    dn.scope == Some(sheet_id)
                        && excel_names_eq_ignore_case(&dn.name, "_xlnm.Print_Titles")
                })
                .map(|dn| dn.name.clone())
                .collect();
            for name in existing_pt {
                edits.push(SheetEdit::Name(Some(sheet_id), name, None));
            }
        }

        if edits.is_empty() {
            return Ok(());
        }
        self.apply_edits(edits, now_ms)
    }

    #[cold]
    #[inline(never)]
    fn build_sheet_print_plan(
        &self,
        sheet_idx: usize,
        parsed_override: Option<&JsonVal>,
        meta: &ParsedPrintOverride,
    ) -> PrintPlan {
        let store = &self.wb.sheets[sheet_idx];
        let temp_setup = if meta.has_setup_patch {
            if let Some(val) = parsed_override {
                let mut tmp = store.page_setup.clone();
                let _ = apply_page_setup_patch(store, &mut tmp, val);
                Some(tmp)
            } else {
                None
            }
        } else {
            None
        };

        let area_override = if meta.scope == PrintScopeMode::Selection {
            meta.selection_range
        } else {
            None
        };

        let opts = PrintPlanOptions {
            setup_override: temp_setup.as_ref(),
            area_override,
            ignore_print_area: meta.ignore_print_area || meta.scope == PrintScopeMode::Selection,
            spatial: self.spatials.get(sheet_idx),
        };
        compute_print_plan(&self.wb, store.id, &opts)
    }

    #[cold]
    #[inline(never)]
    fn compute_workbook_print_plan_json(
        &self,
        active_idx: usize,
        parsed_override: Option<&JsonVal>,
        meta: &ParsedPrintOverride,
    ) -> String {
        let mut sheet_plans: Vec<(usize, PrintPlan, u32)> = Vec::new();
        let mut raw_total = 0u32;
        for (idx, sh) in self.wb.sheets.iter().enumerate() {
            if sh.visible != SheetVisibility::Visible {
                continue;
            }
            let p = self.build_sheet_print_plan(idx, parsed_override, meta);
            let eff_pages = p.total_pages;
            raw_total = raw_total.saturating_add(eff_pages);
            sheet_plans.push((idx, p, eff_pages));
        }

        let active_plan = sheet_plans
            .iter()
            .find(|(i, _, _)| *i == active_idx)
            .or_else(|| sheet_plans.first())
            .map(|(_, p, _)| p);

        let Some(ref_plan) = active_plan else {
            return empty_plan_json();
        };

        serialize_print_plan_with_totals(ref_plan, raw_total.max(1), raw_total)
    }

    #[cold]
    #[inline(never)]
    #[allow(clippy::too_many_arguments)]
    fn render_workbook_pages_html(
        &self,
        _active_idx: usize,
        start_page: u32,
        end_page: u32,
        wb_title: &str,
        html_lang: &str,
        date_str: &str,
        default_hdr: Option<&str>,
        default_ftr: Option<&str>,
        parsed_override: Option<&JsonVal>,
        meta: &ParsedPrintOverride,
    ) -> String {
        let mut non_empty_plans: Vec<(usize, PrintPlan)> = Vec::new();
        let mut first_visible_plan: Option<(usize, PrintPlan)> = None;
        let mut total_pages = 0u32;

        for (idx, sh) in self.wb.sheets.iter().enumerate() {
            if sh.visible != SheetVisibility::Visible {
                continue;
            }
            let p = self.build_sheet_print_plan(idx, parsed_override, meta);
            if first_visible_plan.is_none() {
                first_visible_plan = Some((idx, p.clone()));
            }
            if p.total_pages > 0 {
                total_pages = total_pages.saturating_add(p.total_pages);
                non_empty_plans.push((idx, p));
            }
        }

        let formulas = rules::CalcRuleFormulas {
            wb: &self.wb,
            calc: &self.calc,
            verbatim_formulas: &self.verbatim_formulas,
            verbatim_fid_to_coord: &self.verbatim_fid_to_coord,
        };
        let wb_media = &self.wb.media;
        let resolver = |mid| {
            let asset = wb_media.get(mid)?;
            let bytes = inflate_media_asset(asset).ok()?;
            Some((asset.mime, bytes))
        };

        if non_empty_plans.is_empty() {
            let Some((idx, plan)) = first_visible_plan else {
                return wrap_print_document_html(html_lang, wb_title, 210.0, 297.0, "");
            };
            let opts = PrintHtmlRenderOptions {
                html_lang,
                workbook_title: wb_title,
                date_text: date_str,
                default_header: default_hdr,
                default_footer: default_ftr,
                global_page_offset: 0,
                global_total_pages: Some(1),
                emit_blank_page_when_empty: true,
                spatial: self.spatials.get(idx),
                media_resolver: Some(&resolver as &MediaBytesResolver<'_>),
            };
            return render_print_plan_to_html(&self.wb, &plan, &self.culture, 1, 1, None, &opts);
        }

        let lo = start_page.max(1).min(total_pages);
        let hi = if end_page == 0 {
            total_pages
        } else {
            end_page.max(lo).min(total_pages)
        };

        let (pw, ph) = (
            non_empty_plans[0].1.paper_width_mm,
            non_empty_plans[0].1.paper_height_mm,
        );

        let mut matching_segments: Vec<(usize, &PrintPlan, u32, u32, u32)> = Vec::new();
        let mut cursor = 0u32;
        for (idx, plan) in &non_empty_plans {
            let seg_start = cursor + 1;
            let seg_end = cursor + plan.total_pages;
            if seg_end >= lo && seg_start <= hi {
                let local_lo = lo.saturating_sub(cursor).max(1);
                let local_hi = (hi - cursor).min(plan.total_pages);
                matching_segments.push((*idx, plan, cursor, local_lo, local_hi));
            }
            cursor = seg_end;
        }

        let mut sections = String::new();
        let seg_len = matching_segments.len();
        for (seg_i, (idx, plan, offset, local_lo, local_hi)) in
            matching_segments.into_iter().enumerate()
        {
            let rule_ctx = RuleContext {
                formulas: &formulas,
                cache: &self.rule_cache,
                clock_unix_ms: self.calc.clock_unix_ms(),
                tz_offset_minutes: self.calc.timezone_offset_minutes(),
            };
            let opts = PrintHtmlRenderOptions {
                html_lang,
                workbook_title: wb_title,
                date_text: date_str,
                default_header: default_hdr,
                default_footer: default_ftr,
                global_page_offset: offset,
                global_total_pages: Some(total_pages),
                emit_blank_page_when_empty: false,
                spatial: self.spatials.get(idx),
                media_resolver: Some(&resolver as &MediaBytesResolver<'_>),
            };
            append_print_plan_sections_html(
                &mut sections,
                &self.wb,
                plan,
                &self.culture,
                local_lo,
                local_hi,
                Some(rule_ctx),
                &opts,
                seg_i + 1 == seg_len,
            );
        }

        wrap_print_document_html(html_lang, wb_title, pw, ph, &sections)
    }
}

/* ============================================================================
 * PageSetup <-> JSON Serialization & Patching Helpers
 * ============================================================================ */

fn non_empty_json(raw: &str) -> Option<JsonVal> {
    let trimmed = raw.trim();
    if trimmed.is_empty() || trimmed == "{}" || trimmed == "null" {
        None
    } else {
        parse_json_str(trimmed)
    }
}

fn parse_override_meta(val: Option<&JsonVal>) -> ParsedPrintOverride {
    let Some(v) = val else {
        return ParsedPrintOverride::default();
    };
    let scope = match v.get("scope").and_then(JsonVal::as_str) {
        Some(s) if s.eq_ignore_ascii_case("selection") => PrintScopeMode::Selection,
        Some(s) if s.eq_ignore_ascii_case("workbook") => PrintScopeMode::Workbook,
        _ => PrintScopeMode::ActiveSheet,
    };
    let selection_range = v.get("selectionRange").and_then(parse_rect_json);
    let ignore_print_area = v
        .get("ignorePrintArea")
        .and_then(JsonVal::as_bool)
        .unwrap_or(false);
    let locale_override = v
        .get("locale")
        .and_then(JsonVal::as_str)
        .map(str::to_string);
    let date_text = v
        .get("printDateText")
        .and_then(JsonVal::as_str)
        .map(str::to_string);

    let explicit_default_header = v.get("headerTemplate").map(|hv| match hv {
        JsonVal::Str(s) if !s.trim().is_empty() => Some(s.clone()),
        _ => None,
    });
    let explicit_default_footer = v.get("footerTemplate").map(|fv| match fv {
        JsonVal::Str(s) if !s.trim().is_empty() => Some(s.clone()),
        _ => None,
    });

    let has_setup_patch = [
        "paperSize",
        "customPaperWidthMm",
        "customPaperHeightMm",
        "orientation",
        "fitMode",
        "scalePercent",
        "useFitToPage",
        "fitToWidth",
        "fitToHeight",
        "marginsMm",
        "centerHorizontally",
        "centerVertically",
        "pageOrder",
        "showGridlines",
        "showHeadings",
        "blackAndWhite",
        "printArea",
        "titleRows",
        "titleCols",
        "repeatHeaderRows",
        "repeatHeaderCols",
        "manualRowBreaks",
        "manualColBreaks",
        "headerTemplate",
        "footerTemplate",
    ]
    .iter()
    .any(|k| v.get(k).is_some());

    ParsedPrintOverride {
        has_setup_patch,
        scope,
        selection_range,
        ignore_print_area,
        locale_override,
        date_text,
        explicit_default_header,
        explicit_default_footer,
    }
}

/// Applies JSON patch fields onto `ps`, returning `(touched_print_area, touched_print_titles)`.
#[cold]
#[inline(never)]
fn apply_page_setup_patch(
    store: &SheetStore,
    ps: &mut PageSetup,
    val: &JsonVal,
) -> (bool, bool) {
    let mut touched_pa = false;
    let mut touched_pt = false;

    if let Some(paper_str) = val.get("paperSize").and_then(JsonVal::as_str) {
        if paper_str.eq_ignore_ascii_case("Letter") {
            ps.paper_size = PaperSize::Letter;
        } else if paper_str.eq_ignore_ascii_case("A3") {
            ps.paper_size = PaperSize::A3;
        } else if paper_str.eq_ignore_ascii_case("Legal") {
            ps.paper_size = PaperSize::Legal;
        } else if paper_str.eq_ignore_ascii_case("A5") {
            ps.paper_size = PaperSize::A5;
        } else if paper_str.eq_ignore_ascii_case("B5") {
            ps.paper_size = PaperSize::B5;
        } else if paper_str.eq_ignore_ascii_case("Custom") {
            let (cur_w, cur_h) = ps.paper_size.dimensions_mm();
            let w = val
                .get("customPaperWidthMm")
                .and_then(JsonVal::as_f64)
                .map_or(cur_w, |v| (v as f32).clamp(40.0, 2000.0));
            let h = val
                .get("customPaperHeightMm")
                .and_then(JsonVal::as_f64)
                .map_or(cur_h, |v| (v as f32).clamp(40.0, 2000.0));
            ps.paper_size = PaperSize::CustomMm {
                width_mm: w,
                height_mm: h,
            };
        } else {
            ps.paper_size = PaperSize::A4;
        }
    }

    if let Some(orient_str) = val.get("orientation").and_then(JsonVal::as_str) {
        ps.orientation = if orient_str.eq_ignore_ascii_case("landscape") {
            PageOrientation::Landscape
        } else {
            PageOrientation::Portrait
        };
    }

    if let Some(sc) = val.get("scalePercent").and_then(JsonVal::as_f64) {
        ps.scale_percent = (sc.round() as i64).clamp(10, 400) as u16;
    }

    let explicit_ftw = val.get("fitToWidth").and_then(JsonVal::as_u32);
    let explicit_fth = val.get("fitToHeight").and_then(JsonVal::as_u32);

    if let Some(fm) = val.get("fitMode").and_then(JsonVal::as_str) {
        if fm.eq_ignore_ascii_case("actual") {
            ps.use_fit_to_page = false;
        } else if fm.eq_ignore_ascii_case("fit-sheet") {
            ps.use_fit_to_page = true;
            ps.fit_to_width = Some(1);
            ps.fit_to_height = Some(1);
        } else if fm.eq_ignore_ascii_case("fit-columns") {
            ps.use_fit_to_page = true;
            ps.fit_to_width = Some(1);
            ps.fit_to_height = None;
        } else if fm.eq_ignore_ascii_case("fit-rows") {
            ps.use_fit_to_page = true;
            ps.fit_to_width = None;
            ps.fit_to_height = Some(1);
        } else if fm.eq_ignore_ascii_case("fit-custom") {
            ps.use_fit_to_page = true;
            if let Some(w) = explicit_ftw {
                ps.fit_to_width = (w > 0).then_some(w.min(32767) as u16);
            }
            if let Some(h) = explicit_fth {
                ps.fit_to_height = (h > 0).then_some(h.min(32767) as u16);
            }
        }
    } else {
        if let Some(uf) = val.get("useFitToPage").and_then(JsonVal::as_bool) {
            ps.use_fit_to_page = uf;
        }
        if let Some(w) = explicit_ftw {
            ps.fit_to_width = (w > 0).then_some(w.min(32767) as u16);
        }
        if let Some(h) = explicit_fth {
            ps.fit_to_height = (h > 0).then_some(h.min(32767) as u16);
        }
    }

    if let Some(m_obj) = val.get("marginsMm") {
        let mm_to_in = |mm: f64| (mm.clamp(0.0, 200.0)) / PageMargins::MM_PER_INCH;
        if let Some(v) = m_obj.get("top").and_then(JsonVal::as_f64) {
            ps.margins.top_in = mm_to_in(v);
        }
        if let Some(v) = m_obj.get("right").and_then(JsonVal::as_f64) {
            ps.margins.right_in = mm_to_in(v);
        }
        if let Some(v) = m_obj.get("bottom").and_then(JsonVal::as_f64) {
            ps.margins.bottom_in = mm_to_in(v);
        }
        if let Some(v) = m_obj.get("left").and_then(JsonVal::as_f64) {
            ps.margins.left_in = mm_to_in(v);
        }
        if let Some(v) = m_obj.get("header").and_then(JsonVal::as_f64) {
            ps.margins.header_in = mm_to_in(v);
        }
        if let Some(v) = m_obj.get("footer").and_then(JsonVal::as_f64) {
            ps.margins.footer_in = mm_to_in(v);
        }
    }

    if let Some(ch) = val.get("centerHorizontally").and_then(JsonVal::as_bool) {
        ps.center_horizontally = ch;
    }
    if let Some(cv) = val.get("centerVertically").and_then(JsonVal::as_bool) {
        ps.center_vertically = cv;
    }
    if let Some(po) = val.get("pageOrder").and_then(JsonVal::as_str) {
        ps.page_order = if po.eq_ignore_ascii_case("over-then-down")
            || po.eq_ignore_ascii_case("overThenDown")
        {
            PageOrder::OverThenDown
        } else {
            PageOrder::DownThenOver
        };
    }
    if let Some(sg) = val.get("showGridlines").and_then(JsonVal::as_bool) {
        ps.print_gridlines = sg;
    }
    if let Some(sh) = val.get("showHeadings").and_then(JsonVal::as_bool) {
        ps.print_headings = sh;
    }
    if let Some(bw) = val.get("blackAndWhite").and_then(JsonVal::as_bool) {
        ps.black_and_white = bw;
    }

    if let Some(pa_val) = val.get("printArea") {
        touched_pa = true;
        if matches!(pa_val, JsonVal::Null) {
            ps.print_area = None;
        } else if let Some(rect) = parse_rect_json(pa_val) {
            ps.print_area = store.stable_range(rect);
        }
    }

    if let Some(tr_val) = val.get("titleRows") {
        touched_pt = true;
        if matches!(tr_val, JsonVal::Null) {
            ps.print_title_rows = None;
        } else if let Some((r0, r1)) = parse_pair_json(tr_val, EXCEL_MAX_ROWS - 1) {
            ps.print_title_rows = match (store.rows.id_at(r0), store.rows.id_at(r1)) {
                (Some(id0), Some(id1)) => Some((id0, id1)),
                _ => None,
            };
        }
    } else if let Some(rep_r) = val.get("repeatHeaderRows").and_then(JsonVal::as_u32) {
        touched_pt = true;
        if rep_r == 0 {
            ps.print_title_rows = None;
        } else {
            let end_r = (rep_r - 1).min(EXCEL_MAX_ROWS - 1);
            ps.print_title_rows = match (store.rows.id_at(0), store.rows.id_at(end_r)) {
                (Some(id0), Some(id1)) => Some((id0, id1)),
                _ => None,
            };
        }
    }

    if let Some(tc_val) = val.get("titleCols") {
        touched_pt = true;
        if matches!(tc_val, JsonVal::Null) {
            ps.print_title_cols = None;
        } else if let Some((c0, c1)) = parse_pair_json(tc_val, EXCEL_MAX_COLS - 1) {
            ps.print_title_cols = match (store.cols.id_at(c0), store.cols.id_at(c1)) {
                (Some(id0), Some(id1)) => Some((id0, id1)),
                _ => None,
            };
        }
    } else if let Some(rep_c) = val.get("repeatHeaderCols").and_then(JsonVal::as_u32) {
        touched_pt = true;
        if rep_c == 0 {
            ps.print_title_cols = None;
        } else {
            let end_c = (rep_c - 1).min(EXCEL_MAX_COLS - 1);
            ps.print_title_cols = match (store.cols.id_at(0), store.cols.id_at(end_c)) {
                (Some(id0), Some(id1)) => Some((id0, id1)),
                _ => None,
            };
        }
    }

    if let Some(rows) = val.get("manualRowBreaks").and_then(parse_index_list) {
        ps.manual_row_breaks = rows.filter_map(|r| store.rows.id_at(r)).collect();
    }
    if let Some(cols) = val.get("manualColBreaks").and_then(parse_index_list) {
        ps.manual_col_breaks = cols.filter_map(|c| store.cols.id_at(c)).collect();
    }

    if let Some(hv) = val.get("headerTemplate") {
        match hv {
            JsonVal::Null => {
                ps.header_footer.odd_header = None;
            }
            JsonVal::Str(s) => {
                ps.header_footer.odd_header = (!s.trim().is_empty()).then(|| s.clone());
            }
            _ => {}
        }
    }
    if let Some(fv) = val.get("footerTemplate") {
        match fv {
            JsonVal::Null => {
                ps.header_footer.odd_footer = None;
            }
            JsonVal::Str(s) => {
                ps.header_footer.odd_footer = (!s.trim().is_empty()).then(|| s.clone());
            }
            _ => {}
        }
    }

    (touched_pa, touched_pt)
}

#[cold]
#[inline(never)]
fn serialize_page_setup_json(store: Option<&SheetStore>, ps: &PageSetup) -> String {
    let mut out = String::with_capacity(384);
    let mut json = JsonFields::open(&mut out);

    let (paper_str, (pw, ph)) = match ps.paper_size {
        PaperSize::A4 => ("A4", ps.paper_size.dimensions_mm()),
        PaperSize::Letter => ("Letter", ps.paper_size.dimensions_mm()),
        PaperSize::A3 => ("A3", ps.paper_size.dimensions_mm()),
        PaperSize::Legal => ("Legal", ps.paper_size.dimensions_mm()),
        size if size == PaperSize::A5 => ("A5", size.dimensions_mm()),
        size if size == PaperSize::B5 => ("B5", size.dimensions_mm()),
        PaperSize::CustomMm { .. } => ("Custom", ps.paper_size.dimensions_mm()),
    };
    push_json_str(json.key("paperSize"), paper_str);
    let _ = write!(json.key("customPaperWidthMm"), "{pw:.2}");
    let _ = write!(json.key("customPaperHeightMm"), "{ph:.2}");

    let orient_str = match ps.orientation {
        PageOrientation::Portrait => "portrait",
        PageOrientation::Landscape => "landscape",
    };
    push_json_str(json.key("orientation"), orient_str);

    let fit_w = ps.fit_to_width.unwrap_or(0);
    let fit_h = ps.fit_to_height.unwrap_or(0);
    let fit_mode = if !ps.use_fit_to_page {
        "actual"
    } else if fit_w == 1 && fit_h == 1 {
        "fit-sheet"
    } else if fit_w == 1 && fit_h == 0 {
        "fit-columns"
    } else if fit_w == 0 && fit_h == 1 {
        "fit-rows"
    } else {
        "fit-custom"
    };
    push_json_str(json.key("fitMode"), fit_mode);
    let _ = write!(json.key("scalePercent"), "{}", ps.scale_percent);
    let _ = write!(json.key("useFitToPage"), "{}", ps.use_fit_to_page);
    let _ = write!(json.key("fitToWidth"), "{fit_w}");
    let _ = write!(json.key("fitToHeight"), "{fit_h}");

    {
        let m = &ps.margins;
        let mut mj = JsonFields::open(json.key("marginsMm"));
        let _ = write!(mj.key("top"), "{:.2}", m.top_mm());
        let _ = write!(mj.key("right"), "{:.2}", m.right_mm());
        let _ = write!(mj.key("bottom"), "{:.2}", m.bottom_mm());
        let _ = write!(mj.key("left"), "{:.2}", m.left_mm());
        let _ = write!(
            mj.key("header"),
            "{:.2}",
            m.header_in * PageMargins::MM_PER_INCH
        );
        let _ = write!(
            mj.key("footer"),
            "{:.2}",
            m.footer_in * PageMargins::MM_PER_INCH
        );
        mj.close();
    }

    let _ = write!(json.key("centerHorizontally"), "{}", ps.center_horizontally);
    let _ = write!(json.key("centerVertically"), "{}", ps.center_vertically);
    let order_str = match ps.page_order {
        PageOrder::DownThenOver => "down-then-over",
        PageOrder::OverThenDown => "over-then-down",
    };
    push_json_str(json.key("pageOrder"), order_str);
    let _ = write!(json.key("showGridlines"), "{}", ps.print_gridlines);
    let _ = write!(json.key("showHeadings"), "{}", ps.print_headings);
    let _ = write!(json.key("blackAndWhite"), "{}", ps.black_and_white);

    let resolved_pa = store.and_then(|st| {
        ps.print_area
            .as_ref()
            .and_then(|pa| resolve_stable_range(pa, &st.rows, &st.cols))
    });
    push_opt_rect(json.key("printArea"), resolved_pa);

    let title_rows = store.and_then(|st| {
        let (r0, r1) = ps.print_title_rows?;
        let i0 = st.rows.index_of(r0)?;
        let i1 = st.rows.index_of(r1)?;
        Some((i0.min(i1), i0.max(i1)))
    });
    let title_cols = store.and_then(|st| {
        let (c0, c1) = ps.print_title_cols?;
        let i0 = st.cols.index_of(c0)?;
        let i1 = st.cols.index_of(c1)?;
        Some((i0.min(i1), i0.max(i1)))
    });

    push_opt_pair(json.key("titleRows"), title_rows);
    push_opt_pair(json.key("titleCols"), title_cols);
    let rep_rows = match title_rows {
        Some((0, r1)) => r1 + 1,
        _ => 0,
    };
    let rep_cols = match title_cols {
        Some((0, c1)) => c1 + 1,
        _ => 0,
    };
    let _ = write!(json.key("repeatHeaderRows"), "{rep_rows}");
    let _ = write!(json.key("repeatHeaderCols"), "{rep_cols}");

    let (mut row_breaks, mut col_breaks) = store.map_or_else(Default::default, |st| {
        let rows = ps.manual_row_breaks.iter();
        let cols = ps.manual_col_breaks.iter();
        (
            rows.filter_map(|&id| st.rows.index_of(id)).collect::<Vec<u32>>(),
            cols.filter_map(|&id| st.cols.index_of(id)).collect::<Vec<u32>>(),
        )
    });
    row_breaks.compact_sort();
    col_breaks.compact_sort();
    push_u32_array(json.key("manualRowBreaks"), &row_breaks);
    push_u32_array(json.key("manualColBreaks"), &col_breaks);

    let hf = &ps.header_footer;
    let has_non_empty =
        |opt: &Option<String>| opt.as_deref().is_some_and(|s| !s.trim().is_empty());
    let has_hdr = has_non_empty(&hf.odd_header)
        || has_non_empty(&hf.even_header)
        || has_non_empty(&hf.first_header);
    let has_ftr = has_non_empty(&hf.odd_footer)
        || has_non_empty(&hf.even_footer)
        || has_non_empty(&hf.first_footer);
    let _ = write!(json.key("hasExplicitHeader"), "{has_hdr}");
    let _ = write!(json.key("hasExplicitFooter"), "{has_ftr}");

    match hf.odd_header.as_deref().filter(|s| !s.trim().is_empty()) {
        Some(s) => push_json_str(json.key("headerTemplate"), s),
        None => json.key("headerTemplate").push_str("null"),
    }
    match hf.odd_footer.as_deref().filter(|s| !s.trim().is_empty()) {
        Some(s) => push_json_str(json.key("footerTemplate"), s),
        None => json.key("footerTemplate").push_str("null"),
    }

    json.close();
    out
}

#[cold]
#[inline(never)]
fn serialize_print_plan_json(plan: &PrintPlan) -> String {
    serialize_print_plan_with_totals(plan, plan.total_pages.max(1), plan.total_pages)
}

#[cold]
#[inline(never)]
fn serialize_print_plan_with_totals(
    plan: &PrintPlan,
    display_total: u32,
    raw_total: u32,
) -> String {
    let mut out = String::with_capacity(288 + (plan.row_breaks.len() + plan.col_breaks.len()) * 6);
    let mut json = JsonFields::open(&mut out);
    let _ = write!(json.key("totalPages"), "{display_total}");
    let _ = write!(json.key("rawTotalPages"), "{raw_total}");
    let _ = write!(json.key("scale"), "{:.4}", plan.scale);
    let _ = write!(json.key("paperWidthMm"), "{:.2}", plan.paper_width_mm);
    let _ = write!(json.key("paperHeightMm"), "{:.2}", plan.paper_height_mm);
    let _ = write!(json.key("printableWidthPx"), "{:.2}", plan.printable_width_px);
    let _ = write!(
        json.key("printableHeightPx"),
        "{:.2}",
        plan.printable_height_px
    );
    push_opt_rect(json.key("printArea"), plan.print_area);
    push_opt_rect(json.key("explicitPrintArea"), plan.explicit_print_area);
    push_u32_array(json.key("rowBreaks"), &plan.row_breaks);
    push_u32_array(json.key("colBreaks"), &plan.col_breaks);
    push_u32_array(json.key("manualRowBreaks"), &plan.manual_row_breaks);
    push_u32_array(json.key("manualColBreaks"), &plan.manual_col_breaks);
    json.close();
    out
}

fn empty_plan_json() -> String {
    "{\"totalPages\":1,\"rawTotalPages\":0,\"scale\":1,\"paperWidthMm\":210,\"paperHeightMm\":297,\"printableWidthPx\":659.3,\"printableHeightPx\":978.5,\"printArea\":null,\"explicitPrintArea\":null,\"rowBreaks\":[],\"colBreaks\":[],\"manualRowBreaks\":[],\"manualColBreaks\":[]}".to_string()
}

fn parse_rect_json(val: &JsonVal) -> Option<VisualRect> {
    match val {
        JsonVal::Arr(items) if items.len() >= 4 => {
            let r1 = items[0].as_u32()?.min(EXCEL_MAX_ROWS - 1);
            let c1 = items[1].as_u32()?.min(EXCEL_MAX_COLS - 1);
            let r2 = items[2].as_u32()?.min(EXCEL_MAX_ROWS - 1);
            let c2 = items[3].as_u32()?.min(EXCEL_MAX_COLS - 1);
            Some(VisualRect::normalized(r1, c1, r2, c2))
        }
        JsonVal::Obj(_) => {
            let r1 = val.get("startRow")?.as_u32()?.min(EXCEL_MAX_ROWS - 1);
            let c1 = val.get("startCol")?.as_u32()?.min(EXCEL_MAX_COLS - 1);
            let r2 = val.get("endRow")?.as_u32()?.min(EXCEL_MAX_ROWS - 1);
            let c2 = val.get("endCol")?.as_u32()?.min(EXCEL_MAX_COLS - 1);
            Some(VisualRect::normalized(r1, c1, r2, c2))
        }
        _ => None,
    }
}

fn parse_pair_json(val: &JsonVal, max_idx: u32) -> Option<(u32, u32)> {
    match val {
        JsonVal::Arr(items) if items.len() >= 2 => {
            let a = items[0].as_u32()?.min(max_idx);
            let b = items[1].as_u32()?.min(max_idx);
            Some((a.min(b), a.max(b)))
        }
        _ => None,
    }
}

fn parse_index_list(val: &JsonVal) -> Option<impl Iterator<Item = u32> + '_> {
    match val {
        JsonVal::Arr(items) => Some(items.iter().filter_map(JsonVal::as_u32)),
        _ => None,
    }
}

fn push_opt_rect(out: &mut String, rect: Option<VisualRect>) {
    match rect {
        Some(r) => {
            let _ = write!(
                out,
                "[{},{},{},{}]",
                r.top_row, r.left_col, r.bottom_row, r.right_col
            );
        }
        None => out.push_str("null"),
    }
}

fn push_opt_pair(out: &mut String, pair: Option<(u32, u32)>) {
    match pair {
        Some((a, b)) => {
            let _ = write!(out, "[{a},{b}]");
        }
        None => out.push_str("null"),
    }
}

fn push_u32_array(out: &mut String, list: &[u32]) {
    out.push('[');
    for (i, &v) in list.iter().enumerate() {
        if i > 0 {
            out.push(',');
        }
        let _ = write!(out, "{v}");
    }
    out.push(']');
}

fn html_lang_for_locale(locale: &str) -> &'static str {
    match LocaleId::from_locale_tag_lossy(locale) {
        LocaleId::ZhCn => "zh-CN",
        LocaleId::EnUs => "en-US",
        LocaleId::ViVn => "vi",
    }
}

fn iso_date_from_unix_ms(unix_ms_opt: Option<f64>) -> String {
    let secs = match unix_ms_opt {
        Some(ms) if ms.is_finite() && ms > 0.0 => (ms as i64).div_euclid(1_000),
        _ => 1_767_225_600,
    };
    let z = secs.div_euclid(86_400) + 719_468;
    let era = z.div_euclid(146_097);
    let doe = z.rem_euclid(146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146_096) / 365;
    let y = yoe as i64 + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let year = y + i64::from(m <= 2);
    format!("{year:04}-{m:02}-{d:02}")
}
