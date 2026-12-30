//! Verification suite for WASM Two-Phase Print Pagination, PageSetup Persistence,
//! Undo/Redo (Collab + LocalDeltaUndo), and 50,000 × 26 Filtered Table Stress Testing.

use std::collections::HashSet;
use std::time::Instant;

use rspreadsheet_model::{
    AutoFilterState, CellCoord, CellValue, ColumnFilter, ColumnFilterKind, DefinedName, FormulaId,
    VisualRect, Workbook,
};
use rspreadsheet_wasm::WorkbookEngine;
use rspreadsheet_xlsx::{FormulaExport, FormulaExportSource, write_xlsx_bytes};

const NOW: f64 = 1_800_000_000_000.0;

struct NoFormulas;
impl FormulaExportSource for NoFormulas {
    fn formula_for_cell(&self, _coord: CellCoord, _fid: FormulaId) -> Option<FormulaExport> {
        None
    }
}

fn extract_json_u32(json: &str, key: &str) -> u32 {
    let needle = format!("\"{key}\":");
    let idx = json
        .find(&needle)
        .unwrap_or_else(|| panic!("missing key {key} in {json}"));
    let tail = &json[idx + needle.len()..];
    let digits: String = tail
        .chars()
        .take_while(|ch| ch.is_ascii_digit())
        .collect();
    digits
        .parse::<u32>()
        .unwrap_or_else(|e| panic!("bad u32 for {key} in {json}: {e}"))
}

#[test]
fn stress_50000x26_autofilter_lazy_print_preview_print_area_and_xlsx_rswb_roundtrip() {
    const ROWS: u32 = 50_000;
    const COLS: u32 = 26;

    // Build a 50,000-row × 26-column sales detail workbook (`销售订单明细信息_filter.xlsx` simulation)
    // with an active AutoFilter on column B ("已审核" visible every 10th row; 45,000 rows filtered out).
    let mut wb = Workbook::new();
    let approved_sid = wb.strings.intern("已审核");
    let hidden_sid = wb.strings.intern("草稿_HIDDEN_TOKEN");
    let col_headers: Vec<_> = (0..COLS)
        .map(|c| wb.strings.intern(&format!("字段_{c:02}")))
        .collect();
    let row_codes: Vec<_> = (0..ROWS)
        .map(|r| {
            if r % 10 == 0 || r <= 50 || r >= ROWS - 20 {
                Some(wb.strings.intern(&format!("SO-{r:06}")))
            } else {
                None
            }
        })
        .collect();

    {
        let sheet = &mut wb.sheets[0];
        sheet.name = "销售订单明细".to_string();
        sheet.ensure_grid_size(ROWS, COLS).unwrap();

        for (c, &h_sid) in col_headers.iter().enumerate() {
            let (rid, cid) = sheet.cell_ids_at(0, c as u32).unwrap();
            sheet.set_value(rid, cid, CellValue::Text(h_sid));
        }

        for r in 1..ROWS {
            let matches_filter = r % 10 == 0;
            let (rid, cid_a) = sheet.cell_ids_at(r, 0).unwrap();
            if !matches_filter {
                let mut m = sheet.rows.metric_of(rid);
                m.hidden = true;
                m.hidden_by_filter = true;
                sheet.rows.set_metric(rid, m);
            }
            if let Some(code_sid) = row_codes[r as usize] {
                let status_sid = if matches_filter {
                    approved_sid
                } else {
                    hidden_sid
                };
                sheet.set_value(rid, cid_a, CellValue::Text(code_sid));
                let (_, cid_b) = sheet.cell_ids_at(r, 1).unwrap();
                sheet.set_value(rid, cid_b, CellValue::Text(status_sid));
                for c in 2..COLS {
                    let (_, cid) = sheet.cell_ids_at(r, c).unwrap();
                    sheet.set_value(rid, cid, CellValue::Number((r as f64) * 10.0 + (c as f64)));
                }
            }
        }

        let range = sheet
            .stable_range(VisualRect::normalized(0, 0, ROWS - 1, COLS - 1))
            .unwrap();
        let col_b_id = sheet.cols.id_at(1).unwrap();
        let mut allowed = HashSet::new();
        allowed.insert("已审核".to_string());
        sheet.auto_filter = Some(AutoFilterState {
            range,
            column_filters: vec![ColumnFilter {
                col: col_b_id,
                kind: ColumnFilterKind::Values {
                    allowed,
                    include_blanks: false,
                    dates: Vec::new(),
                },
            }],
            sort_specs: Vec::new(),
        });
    }

    let xlsx_seed = write_xlsx_bytes(&wb, &NoFormulas).unwrap();
    let mut eng = WorkbookEngine::load_bytes_native(&xlsx_seed, false).unwrap();
    assert_eq!(eng.sheet_names(), vec!["销售订单明细"]);

    // 1. Defense-in-depth check: `range_snapshot` over 50,000 × 26 (>130,000 populated cells) MUST NOT
    //    OOM or trap; it returns a valid JSON array capped to <= 65,536 entries and <= 16 MiB.
    let capped_snap = eng.range_snapshot(0, &[0, 0, ROWS - 1, COLS - 1]);
    assert!(
        capped_snap.starts_with('[') && capped_snap.ends_with(']'),
        "range_snapshot must return a valid JSON array"
    );
    assert_eq!(
        capped_snap.matches("\"row\":").count(),
        65_536,
        "1.3M-cell range_snapshot must safely cap at 65,536 cells"
    );
    assert!(capped_snap.len() <= 16 * 1024 * 1024 + 4096);

    // 2. Phase-1 `compute_print_plan_json` on 50,000 × 26 filtered sheet: zero cell serialization!
    let t_plan = Instant::now();
    let plan_json = eng.compute_print_plan_json(0, "{}");
    let plan_ms = t_plan.elapsed().as_secs_f64() * 1000.0;
    let total_pages = extract_json_u32(&plan_json, "totalPages");
    println!(
        "[stress-50k-x-26] compute_print_plan_json: {plan_ms:.2} ms, totalPages={total_pages}"
    );
    assert!(
        total_pages > 20,
        "5,000 visible rows across 26 cols must paginate into multiple pages: {plan_json}"
    );
    assert!(plan_json.contains("\"printArea\":[0,0,49999,25]"), "{plan_json}");
    assert!(
        plan_json.contains("\"rowBreaks\":[320,640,960,"),
        "rowBreaks must skip the 90% AutoFilter-hidden rows: {plan_json}"
    );
    let budget_ms = if cfg!(debug_assertions) { 250.0 } else { 50.0 };
    assert!(
        plan_ms < budget_ms,
        "compute_print_plan_json took {plan_ms:.2} ms (budget {budget_ms} ms)"
    );

    // 3. Lazy Per-Page Preview: page 1 -> page 2 -> last page (`total_pages`).
    for &page_no in &[1u32, 2u32, total_pages] {
        let t_page = Instant::now();
        let html = eng.render_print_pages_html(0, page_no, page_no, "销售订单明细信息", "{}");
        let page_ms = t_page.elapsed().as_secs_f64() * 1000.0;
        println!(
            "[stress-50k-x-26] render_print_pages_html(page={page_no}): {page_ms:.2} ms, bytes={}",
            html.len()
        );
        assert!(html.contains("data-rs-print=\"light-only\""));
        assert!(html.contains(&format!("data-page=\"{page_no}\"")));
        assert!(
            !html.contains("草稿_HIDDEN_TOKEN"),
            "filtered-out rows must never appear in printed output (page {page_no})"
        );
        assert!(
            html.len() < 120_000,
            "single-page vector HTML must stay compact (<120 KB), got {} B",
            html.len()
        );
        assert!(
            page_ms < budget_ms,
            "single-page render took {page_ms:.2} ms (budget {budget_ms} ms)"
        );
    }

    // Verify workbook identity never degraded to placeholder `Sheet1` / `A1:Z1000`.
    assert_eq!(eng.sheet_names(), vec!["销售订单明细"]);
    assert_eq!(eng.get_cell_display(0, 10, 0), "SO-000010");

    // 4. Set Print Area `A1:H40` (`[0, 0, 39, 7]`) + Landscape + Fit Columns + Repeat row 1.
    eng.set_sheet_page_setup_native(
        0,
        r#"{"printArea":[0,0,39,7],"orientation":"landscape","paperSize":"A4","fitMode":"fit-columns","repeatHeaderRows":1,"showGridlines":true,"centerHorizontally":true}"#,
        NOW,
    )
    .unwrap();

    let pa_setup = eng.get_sheet_page_setup_json(0);
    assert!(pa_setup.contains("\"printArea\":[0,0,39,7]"), "{pa_setup}");
    assert!(pa_setup.contains("\"orientation\":\"landscape\""), "{pa_setup}");
    assert!(pa_setup.contains("\"fitMode\":\"fit-columns\""), "{pa_setup}");
    assert!(pa_setup.contains("\"repeatHeaderRows\":1"), "{pa_setup}");
    assert!(pa_setup.contains("\"centerHorizontally\":true"), "{pa_setup}");

    let pa_plan = eng.compute_print_plan_json(0, "{}");
    assert!(pa_plan.contains("\"explicitPrintArea\":[0,0,39,7]"), "{pa_plan}");
    assert_eq!(extract_json_u32(&pa_plan, "totalPages"), 1);

    // 5. Save `.xlsx` AND `RSWB`, reload both, and confirm Print Area `A1:H40` + PageSetup survive 100%!
    let saved_xlsx = eng.save_xlsx_native().unwrap();
    let saved_rswb = eng.export_rswb_native();

    for (label, bytes) in [("xlsx", &saved_xlsx), ("rswb", &saved_rswb)] {
        let mut reloaded = WorkbookEngine::load_bytes_native(bytes, false).unwrap();
        assert_eq!(reloaded.sheet_names(), vec!["销售订单明细"], "{label}");
        let setup_after = reloaded.get_sheet_page_setup_json(0);
        assert!(
            setup_after.contains("\"printArea\":[0,0,39,7]"),
            "{label} lost printArea: {setup_after}"
        );
        assert!(
            setup_after.contains("\"orientation\":\"landscape\""),
            "{label} lost orientation: {setup_after}"
        );
        assert!(
            setup_after.contains("\"fitMode\":\"fit-columns\""),
            "{label} lost fitMode: {setup_after}"
        );
        assert!(
            setup_after.contains("\"repeatHeaderRows\":1"),
            "{label} lost repeatHeaderRows: {setup_after}"
        );
        let plan_after = reloaded.compute_print_plan_json(0, "{}");
        assert!(
            plan_after.contains("\"explicitPrintArea\":[0,0,39,7]"),
            "{label} plan mismatch: {plan_after}"
        );
    }
}

#[cfg(feature = "collab")]
#[test]
fn page_setup_undo_redo_works_in_both_collab_and_local_delta_modes_and_cleans_defined_names() {
    // Part A: Collab-bootstrapped engine (`WorkbookEngine::new`)
    let mut booted = WorkbookEngine::new("vi-VN");
    assert!(booted.is_collab_bootstrapped());
    booted
        .set_cell_input_native(0, 0, 0, "Doanh thu", NOW)
        .unwrap();
    booted
        .set_sheet_page_setup_native(
            0,
            r#"{"paperSize":"Legal","orientation":"landscape","fitMode":"fit-custom","fitToWidth":2,"fitToHeight":3,"blackAndWhite":true,"pageOrder":"over-then-down","printArea":[0,0,15,5],"headerTemplate":"&C&B Báo cáo","footerTemplate":"Trang &P/&N"}"#,
            NOW + 1.0,
        )
        .unwrap();

    let s1 = booted.get_sheet_page_setup_json(0);
    assert!(s1.contains("\"paperSize\":\"Legal\""), "{s1}");
    assert!(s1.contains("\"fitMode\":\"fit-custom\""), "{s1}");
    assert!(s1.contains("\"fitToWidth\":2"), "{s1}");
    assert!(s1.contains("\"fitToHeight\":3"), "{s1}");
    assert!(s1.contains("\"blackAndWhite\":true"), "{s1}");
    assert!(s1.contains("\"pageOrder\":\"over-then-down\""), "{s1}");
    assert!(s1.contains("\"printArea\":[0,0,15,5]"), "{s1}");

    assert!(booted.undo(NOW + 2.0));
    let s_undone = booted.get_sheet_page_setup_json(0);
    assert!(s_undone.contains("\"paperSize\":\"A4\""), "{s_undone}");
    assert!(s_undone.contains("\"printArea\":null"), "{s_undone}");

    assert!(booted.redo(NOW + 3.0));
    let s_redone = booted.get_sheet_page_setup_json(0);
    assert!(s_redone.contains("\"paperSize\":\"Legal\""), "{s_redone}");
    assert!(s_redone.contains("\"printArea\":[0,0,15,5]"), "{s_redone}");

    // Part B: Loaded `.xlsx` with preserved multi-area `_xlnm.Print_Area` DefinedName (unbootstrapped `LocalDeltaUndo`)
    let mut wb = Workbook::new();
    let sid = wb.sheets[0].id;
    let item_sid = wb.strings.intern("Mục 1");
    wb.sheets[0].name = "BảngKê".to_string();
    wb.sheets[0].ensure_grid_size(20, 10).unwrap();
    let (r0, c0) = wb.sheets[0].cell_ids_at(0, 0).unwrap();
    wb.sheets[0].set_value(r0, c0, CellValue::Text(item_sid));
    wb.defined_names.push(DefinedName {
        name: "_xlnm.Print_Area".to_string(),
        scope: Some(sid),
        formula: "'BảngKê'!$A$1:$C$5,'BảngKê'!$A$8:$C$12".to_string(),
        hidden: false,
        comment: None,
    });
    let bytes = write_xlsx_bytes(&wb, &NoFormulas).unwrap();

    let mut unbooted = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    assert!(!unbooted.is_collab_bootstrapped());

    // Setting a single Print Area removes the stale multi-area `_xlnm.Print_Area` DefinedName cleanly.
    unbooted
        .set_sheet_page_setup_native(0, r#"{"printArea":[0,0,9,4]}"#, NOW + 10.0)
        .unwrap();
    assert!(!unbooted.is_collab_bootstrapped());
    assert!(
        unbooted
            .get_sheet_page_setup_json(0)
            .contains("\"printArea\":[0,0,9,4]")
    );

    // Undo restores both `page_setup.print_area == None` AND the preserved `_xlnm.Print_Area` DefinedName!
    assert!(unbooted.undo(NOW + 11.0));
    assert!(
        unbooted
            .get_sheet_page_setup_json(0)
            .contains("\"printArea\":null")
    );
    assert!(
        unbooted.defined_names().contains("_xlnm.Print_Area"),
        "undo must restore preserved multi-area _xlnm.Print_Area DefinedName"
    );

    // Redo re-applies `printArea` and removes the stale DefinedName so `.xlsx` save synthesizes `$A$1:$E$10`.
    assert!(unbooted.redo(NOW + 12.0));
    assert!(!unbooted.defined_names().contains("$A$8:$C$12"));
    let saved = unbooted.save_xlsx_native().unwrap();
    let reopened = WorkbookEngine::load_bytes_native(&saved, false).unwrap();
    assert!(
        reopened
            .get_sheet_page_setup_json(0)
            .contains("\"printArea\":[0,0,9,4]")
    );
}

#[test]
fn selection_and_whole_workbook_print_scopes_and_local_filter_view_work_accurately() {
    let mut eng = WorkbookEngine::new("vi-VN");
    eng.rename_sheet_native(0, "ĐơnHàng").unwrap();
    eng.set_cell_input_native(0, 0, 0, "Mã", NOW).unwrap();
    eng.set_cell_input_native(0, 0, 1, "Trạng thái", NOW).unwrap();
    eng.set_cell_input_native(0, 1, 0, "DH-01", NOW).unwrap();
    eng.set_cell_input_native(0, 1, 1, "Mở", NOW).unwrap();
    eng.set_cell_input_native(0, 2, 0, "DH-02-AN", NOW).unwrap();
    eng.set_cell_input_native(0, 2, 1, "Đóng", NOW).unwrap();

    // Activate a viewer-only LocalFilterView hiding "Đóng" (`DH-02-AN`).
    let view_json = eng.save_local_filter_view(
        0,
        "Chỉ đơn Mở",
        0,
        0,
        2,
        1,
        r#"[{"col":1,"values":["Mở"]}]"#,
    );
    assert!(view_json.contains("\"id\":\"fv-1\""), "{view_json}");
    assert!(eng.apply_local_filter_view(0, "fv-1"));

    let html_filtered = eng.render_print_pages_html(0, 1, 1, "SổBánHàng", "{}");
    assert!(html_filtered.contains("DH-01"));
    assert!(
        !html_filtered.contains("DH-02-AN"),
        "LocalFilterView hidden rows must be omitted from print preview"
    );
    eng.exit_local_filter_view(0);

    // Selection scope prints ONLY the selected cells (`B2:B2` -> "Mở", omitting "DH-01" and "DH-02-AN").
    let html_sel = eng.render_print_pages_html(
        0,
        1,
        1,
        "SổBánHàng",
        r#"{"scope":"selection","selectionRange":[1,1,1,1]}"#,
    );
    assert!(html_sel.contains(">Mở<"));
    assert!(!html_sel.contains("DH-01"));
    assert!(!html_sel.contains("DH-02-AN"));

    // Add second visible sheet and render Whole-Workbook scope page 1 and page 2 lazily.
    let s1 = eng.add_sheet(Some("TổngHợp".to_string()));
    eng.set_cell_input_native(s1, 0, 0, "Tổng cộng: 999", NOW + 2.0)
        .unwrap();

    let wb_plan = eng.compute_print_plan_json(0, r#"{"scope":"workbook"}"#);
    assert_eq!(extract_json_u32(&wb_plan, "totalPages"), 2, "{wb_plan}");

    let wb_p1_default =
        eng.render_print_pages_html(0, 1, 1, "SổBánHàng", r#"{"scope":"workbook"}"#);
    assert!(wb_p1_default.contains("DH-01"));
    assert!(!wb_p1_default.contains("Tổng cộng: 999"));
    assert!(
        !wb_p1_default.contains("<footer ") && !wb_p1_default.contains("Trang 1 / 2"),
        "default workbook print must have no fabricated footer: {wb_p1_default}"
    );

    let wb_p1 = eng.render_print_pages_html(
        0,
        1,
        1,
        "SổBánHàng",
        r#"{"scope":"workbook","footerTemplate":"Trang &P / &N"}"#,
    );
    assert!(wb_p1.contains("DH-01"));
    assert!(!wb_p1.contains("Tổng cộng: 999"));
    assert!(wb_p1.contains("Trang 1 / 2"), "{wb_p1}");

    let wb_p2 = eng.render_print_pages_html(
        0,
        2,
        2,
        "SổBánHàng",
        r#"{"scope":"workbook","footerTemplate":"Trang &P / &N"}"#,
    );
    assert!(wb_p2.contains("Tổng cộng: 999"));
    assert!(!wb_p2.contains("DH-01"));
    assert!(wb_p2.contains("Trang 2 / 2"), "{wb_p2}");
}
