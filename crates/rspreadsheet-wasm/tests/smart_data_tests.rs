//! Comprehensive integration tests for the Phase 2 Pure-Rust Smart Data Engine:
//! - View Flags (`show_gridlines`, `show_formulas`) + RSF1 rendering + `.xlsx` round-trip
//! - Flash Fill (`Ctrl+E`): Vietnamese name split/initials, multi-column templates, email,
//!   digits-only, case/trim, affixes, fixed slice, multi-example disambiguation, Undo & Collab
//! - Data Cleanup: `trim_whitespace`, `change_case`, `convert_text_to_numbers`,
//!   `remove_blank_rows`, `inspect_cleanup_suggestions`
//! - Column Stats (`column_stats`) & Deterministic Fisher-Yates (`randomize_range`)
//! - Fill Down (`Ctrl+D`) & Fill Right (`Ctrl+R`) with relative formula ref shifting
//! - Local Filter Views (`list_filter_views`, `save_local_filter_view`, `apply_local_filter_view`,
//!   `exit_local_filter_view`, `delete_local_filter_view`) verifying 0 CRDT ops emitted!

use rspreadsheet_layout::{Rsf1HAlign, VIEWPORT_FLAG_HIDE_GRIDLINES, decode_rsf1_frame};
use rspreadsheet_wasm::WorkbookEngine;
use rspreadsheet_xlsx::OpcArchive;

const NOW: f64 = 1_800_000_000_000.0;

fn seeded_engine(locale: &str, rows: &[&[&str]]) -> WorkbookEngine {
    let mut e = WorkbookEngine::new(locale);
    for (r, row) in rows.iter().enumerate() {
        for (c, v) in row.iter().enumerate() {
            if !v.is_empty() {
                e.set_cell_input_native(0, r as u32, c as u32, v, NOW)
                    .unwrap();
            }
        }
    }
    e
}

fn col_displays(e: &WorkbookEngine, col: u32, rows: std::ops::Range<u32>) -> Vec<String> {
    rows.map(|r| e.get_cell_display(0, r, col)).collect()
}

/* ============================================================================
 * 1. View Flags (`show_gridlines` & `show_formulas`) + RSF1 + `.xlsx` Round-Trip
 * ============================================================================ */

#[test]
fn view_flags_rsf1_rendering_crdt_rematerialization_and_xlsx_round_trip() {
    let mut eng = seeded_engine("vi-VN", &[&["10", "20", "=A1+B1", "=1/0"]]);
    assert_eq!(
        eng.get_sheet_view_flags(0),
        "{\"showGridlines\":true,\"showFormulas\":false}"
    );
    assert!(!eng.set_sheet_show_gridlines(99, false));
    assert!(!eng.set_sheet_show_formulas(99, true));

    // Default `.xlsx` omits both `showGridLines` and `showFormulas`.
    let default_xlsx = eng.save_xlsx_native().unwrap();
    let default_arc = OpcArchive::read(&default_xlsx).unwrap();
    let default_xml =
        std::str::from_utf8(default_arc.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(!default_xml.contains("showGridLines"), "{default_xml}");
    assert!(!default_xml.contains("showFormulas"), "{default_xml}");

    // Default RSF1 frame shows evaluated `30` (right-aligned) and gridlines enabled.
    let len0 = eng.render_viewport(0, 0.0, 0.0, 800.0, 300.0, 1.0);
    assert!(len0 > 0);
    let dec0 = decode_rsf1_frame(eng.render_buffer_slice()).unwrap();
    assert_eq!(dec0.header.viewport_flags & VIEWPORT_FLAG_HIDE_GRIDLINES, 0);
    let c2_default = dec0
        .cells
        .iter()
        .find(|c| c.text == "30")
        .expect("evaluated formula cell =A1+B1 -> 30");
    assert_eq!(c2_default.cmd.h_align(), Rsf1HAlign::Right);

    // Enable `show_gridlines = false` and `show_formulas = true`.
    assert!(eng.set_sheet_show_gridlines(0, false));
    assert!(eng.set_sheet_show_formulas(0, true));
    assert_eq!(
        eng.get_sheet_view_flags(0),
        "{\"showGridlines\":false,\"showFormulas\":true}"
    );

    // RSF1 frame must set HIDE_GRIDLINES and emit raw formula text (`=A1+B1`, `=1/0`) left-aligned!
    let _ = eng.render_viewport(0, 0.0, 0.0, 800.0, 300.0, 1.0);
    let dec1 = decode_rsf1_frame(eng.render_buffer_slice()).unwrap();
    assert!(dec1.header.hide_gridlines());
    let f1 = dec1
        .cells
        .iter()
        .find(|c| c.text == "=A1+B1")
        .expect("raw formula =A1+B1 in Show Formulas mode");
    assert_eq!(f1.cmd.h_align(), Rsf1HAlign::Left);
    let f2 = dec1
        .cells
        .iter()
        .find(|c| c.text == "=1/0")
        .expect("raw formula =1/0 in Show Formulas mode");
    assert_eq!(f2.cmd.h_align(), Rsf1HAlign::Left);

    // View flags survive structural CRDT rematerialization (`insert_rows` + `undo`).
    eng.insert_rows(0, 5, 1, NOW);
    assert_eq!(
        eng.get_sheet_view_flags(0),
        "{\"showGridlines\":false,\"showFormulas\":true}"
    );
    assert!(eng.undo(NOW));
    assert_eq!(
        eng.get_sheet_view_flags(0),
        "{\"showGridlines\":false,\"showFormulas\":true}"
    );

    // `.xlsx` export writes `showGridLines="0"` and `showFormulas="1"` and reload preserves both!
    let xlsx = eng.save_xlsx_native().unwrap();
    let arc = OpcArchive::read(&xlsx).unwrap();
    let xml = std::str::from_utf8(arc.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(xml.contains("showGridLines=\"0\""), "{xml}");
    assert!(xml.contains("showFormulas=\"1\""), "{xml}");

    let mut reloaded = WorkbookEngine::load_bytes_native(&xlsx, false).unwrap();
    assert_eq!(
        reloaded.get_sheet_view_flags(0),
        "{\"showGridlines\":false,\"showFormulas\":true}"
    );
    let _ = reloaded.render_viewport(0, 0.0, 0.0, 800.0, 300.0, 1.0);
    // Toggle back to defaults: RSF1 restores evaluated values & gridlines!
    assert!(reloaded.set_sheet_show_gridlines(0, true));
    assert!(reloaded.set_sheet_show_formulas(0, false));
    assert_eq!(
        reloaded.get_sheet_view_flags(0),
        "{\"showGridlines\":true,\"showFormulas\":false}"
    );
    let _ = reloaded.render_viewport(0, 0.0, 0.0, 800.0, 300.0, 1.0);
    let dec3 = decode_rsf1_frame(reloaded.render_buffer_slice()).unwrap();
    assert!(!dec3.header.hide_gridlines());
    assert!(dec3.cells.iter().any(|c| c.text == "30"));
}

/* ============================================================================
 * 2. Pure-Rust Flash Fill (`Ctrl+E`)
 * ============================================================================ */

#[test]
fn flash_fill_vietnamese_names_split_initials_and_undo() {
    // 1. Vietnamese last word (Tên) with header row present and cursor on row 2 (immediately below example!)
    let mut e = seeded_engine(
        "vi-VN",
        &[
            &["Họ và tên", "Tên"],
            &["Nguyễn Văn An", "An"],
            &["Trần Thị Bình", ""],
            &["Lê Hoàng Minh Cường", ""],
            &["Đặng Đức Huy", ""],
        ],
    );
    let res = e.flash_fill(0, 2, 1, 2, 1);
    assert!(res.contains("\"filled\":3"), "{res}");
    assert!(
        res.contains("\"appliedRange\":{\"startRow\":2,\"startCol\":1,\"endRow\":4,\"endCol\":1}"),
        "{res}"
    );
    assert_eq!(
        col_displays(&e, 1, 1..5),
        vec!["An", "Bình", "Cường", "Huy"]
    );

    // 1-step Undo reverts all 3 filled cells atomically!
    assert!(e.undo(NOW));
    assert_eq!(col_displays(&e, 1, 1..5), vec!["An", "", "", ""]);
    assert!(e.redo(NOW));
    assert_eq!(
        col_displays(&e, 1, 1..5),
        vec!["An", "Bình", "Cường", "Huy"]
    );

    // Collab delta replicates Flash Fill results to a peer cleanly!
    #[cfg(feature = "collab")]
    {
        let mut peer = WorkbookEngine::new("vi-VN");
        let delta = e.collab_export_delta_native(&[]).unwrap();
        let applied = peer.collab_import_delta_native(&delta, NOW).unwrap();
        assert!(applied > 0);
        assert_eq!(
            col_displays(&peer, 1, 1..5),
            vec!["An", "Bình", "Cường", "Huy"]
        );
    }

    // 2. Vietnamese initials (`"NVA"` and `"N.V.A"`) with header row that does NOT match pattern.
    let mut e2 = seeded_engine(
        "vi-VN",
        &[
            &["Full Name", "Initials", "Dotted"],
            &["Nguyễn Văn An", "NVA", "N.V.A"],
            &["Trần Thị Bình", "", ""],
            &["Đặng Quốc Huy", "", ""],
        ],
    );
    let r_init = e2.flash_fill(0, 2, 1, 2, 1);
    assert!(r_init.contains("\"filled\":2"), "{r_init}");
    assert_eq!(col_displays(&e2, 1, 0..4), vec!["Initials", "NVA", "TTB", "ĐQH"]);

    let r_dot = e2.flash_fill(0, 1, 2, 3, 2);
    assert!(r_dot.contains("\"filled\":2"), "{r_dot}");
    assert_eq!(col_displays(&e2, 2, 1..4), vec!["N.V.A", "T.T.B", "Đ.Q.H"]);

    // 3. Vietnamese Họ + Tên đệm (`AllBeforeLast`)
    let mut e3 = seeded_engine(
        "vi-VN",
        &[
            &["Nguyễn Văn An", "Nguyễn Văn"],
            &["Trần Thị Minh Bình", ""],
            &["Lê Huy", ""],
        ],
    );
    let r_before = e3.flash_fill(0, 0, 1, 2, 1);
    assert!(r_before.contains("\"filled\":2"), "{r_before}");
    assert_eq!(
        col_displays(&e3, 1, 0..3),
        vec!["Nguyễn Văn", "Trần Thị Minh", "Lê"]
    );
}

#[test]
fn flash_fill_multi_col_templates_email_digits_case_affix_slice_and_right_source() {
    // 1. Multi-column template combine + case transform: `("SP001", "Cà phê") -> "[SP001] CÀ PHÊ"`
    let mut e = seeded_engine(
        "vi-VN",
        &[
            &["SP001", "Cà phê", "[SP001] CÀ PHÊ"],
            &["SP002", "Trà xanh", ""],
            &["SP003", "Đường đen", ""],
        ],
    );
    let res = e.flash_fill(0, 0, 2, 2, 2);
    assert!(res.contains("\"filled\":2"), "{res}");
    assert_eq!(
        col_displays(&e, 2, 0..3),
        vec!["[SP001] CÀ PHÊ", "[SP002] TRÀ XANH", "[SP003] ĐƯỜNG ĐEN"]
    );

    // 2. Email domain & user extraction + Vietnamese ASCII-folded email generation
    let mut e_mail = seeded_engine(
        "vi-VN",
        &[
            &["an.nguyen@company.vn", "company.vn"],
            &["binh.tran@example.vn", ""],
            &["cuong@gmail.com", ""],
        ],
    );
    let res_dom = e_mail.flash_fill(0, 0, 1, 2, 1);
    assert!(res_dom.contains("\"filled\":2"), "{res_dom}");
    assert_eq!(
        col_displays(&e_mail, 1, 0..3),
        vec!["company.vn", "example.vn", "gmail.com"]
    );

    let mut e_gen = seeded_engine(
        "vi-VN",
        &[
            &["Nguyễn Văn An", "an.nguyen@company.vn"],
            &["Trần Thị Bình", ""],
            &["Đặng Quốc Huy", ""],
        ],
    );
    let res_gen = e_gen.flash_fill(0, 0, 1, 2, 1);
    assert!(res_gen.contains("\"filled\":2"), "{res_gen}");
    assert_eq!(
        col_displays(&e_gen, 1, 0..3),
        vec![
            "an.nguyen@company.vn",
            "binh.tran@company.vn",
            "huy.dang@company.vn"
        ]
    );

    // 3. Digits-only extraction preserving leading zero
    let mut e_dig = seeded_engine(
        "vi-VN",
        &[
            &["(090) 123-4567", "0901234567"],
            &["(091) 888-9999", ""],
            &["098.765.4321", ""],
        ],
    );
    let res_dig = e_dig.flash_fill(0, 0, 1, 2, 1);
    assert!(res_dig.contains("\"filled\":2"), "{res_dig}");
    assert_eq!(
        col_displays(&e_dig, 1, 0..3),
        vec!["0901234567", "0918889999", "0987654321"]
    );

    // 4. Case + trim transform & right-adjacent source column (target in col 0, source in col 1!)
    let mut e_right = seeded_engine(
        "vi-VN",
        &[
            &["Nguyễn Văn An", "  nguyễn   văn an  "],
            &["", "  trần  thị bình  "],
            &["", "  đặng   quốc huy "],
        ],
    );
    let res_right = e_right.flash_fill(0, 0, 0, 2, 0);
    assert!(res_right.contains("\"filled\":2"), "{res_right}");
    assert_eq!(
        col_displays(&e_right, 0, 0..3),
        vec!["Nguyễn Văn An", "Trần Thị Bình", "Đặng Quốc Huy"]
    );

    // 5. Multi-example disambiguation (`"A-B-C" -> "C"` & `"X-Y" -> "Y"` selects `index=-1`, not `2`)
    let mut e_dis = seeded_engine(
        "vi-VN",
        &[
            &["A-B-C", "C"],
            &["X-Y", "Y"],
            &["P-Q-R-S", ""],
            &["M-N", ""],
        ],
    );
    let res_dis = e_dis.flash_fill(0, 0, 1, 3, 1);
    assert!(res_dis.contains("\"filled\":2"), "{res_dis}");
    assert_eq!(col_displays(&e_dis, 1, 0..4), vec!["C", "Y", "S", "N"]);

    // 6. Fixed slice (`"VN20260001"` -> `"VN"`) & no-example guard
    let mut e_slice = seeded_engine(
        "vi-VN",
        &[
            &["VN20260001", "VN"],
            &["US20250099", ""],
            &["JP20240123", ""],
        ],
    );
    let res_slice = e_slice.flash_fill(0, 0, 1, 2, 1);
    assert!(res_slice.contains("\"filled\":2"), "{res_slice}");
    assert_eq!(col_displays(&e_slice, 1, 0..3), vec!["VN", "US", "JP"]);

    let mut e_empty = seeded_engine("vi-VN", &[&["abc", ""], &["def", ""]]);
    assert_eq!(
        e_empty.flash_fill(0, 0, 1, 1, 1),
        "{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}"
    );
}

/* ============================================================================
 * 3. Smart Data Cleanup, Cleanup Suggestions, Column Stats, Randomize & Fill
 * ============================================================================ */

#[test]
fn trim_whitespace_change_case_and_text_to_numbers_with_undo() {
    let mut e = seeded_engine(
        "vi-VN",
        &[
            &["  Nguyễn   Văn  An  ", "=\"  keep   spaces  \"", "123"],
            &["\tđà\u{00A0}\u{00A0}nẵng  ", "  line 1  \n  line   2  ", ""],
        ],
    );
    let trim_res = e.trim_whitespace(0, 0, 0, 1, 2);
    assert_eq!(trim_res, "{\"trimmedCells\":3}");
    assert_eq!(e.get_cell_display(0, 0, 0), "Nguyễn Văn An");
    // Formula cell MUST be untouched!
    assert_eq!(e.get_cell_display(0, 0, 1), "  keep   spaces  ");
    assert_eq!(e.get_cell_display(0, 0, 2), "123");
    assert_eq!(e.get_cell_display(0, 1, 0), "đà nẵng");
    assert_eq!(e.get_cell_display(0, 1, 1), "line 1\nline 2");

    // 1-step Undo restores all trimmed cells
    assert!(e.undo(NOW));
    assert_eq!(e.get_cell_display(0, 0, 0), "  Nguyễn   Văn  An  ");
    assert!(e.redo(NOW));

    // Change Case: upper / lower / title / sentence (Vietnamese aware, skips formulas & numbers!)
    assert_eq!(e.change_case(0, 0, 0, 1, 2, "upper"), "{\"changedCells\":3}");
    assert_eq!(e.get_cell_display(0, 0, 0), "NGUYỄN VĂN AN");
    assert_eq!(e.get_cell_display(0, 1, 0), "ĐÀ NẴNG");
    assert_eq!(e.get_cell_display(0, 0, 1), "  keep   spaces  ");

    assert_eq!(e.change_case(0, 0, 0, 1, 2, "lower"), "{\"changedCells\":3}");
    assert_eq!(e.get_cell_display(0, 0, 0), "nguyễn văn an");
    assert_eq!(e.get_cell_display(0, 1, 0), "đà nẵng");

    assert_eq!(e.change_case(0, 0, 0, 1, 2, "title"), "{\"changedCells\":3}");
    assert_eq!(e.get_cell_display(0, 0, 0), "Nguyễn Văn An");
    assert_eq!(e.get_cell_display(0, 1, 0), "Đà Nẵng");

    assert_eq!(
        e.change_case(0, 0, 0, 0, 0, "sentence"),
        "{\"changedCells\":1}"
    );
    assert_eq!(e.get_cell_display(0, 0, 0), "Nguyễn văn an");

    assert!(e.undo(NOW));
    assert_eq!(e.get_cell_display(0, 0, 0), "Nguyễn Văn An");

    // Text to numbers (vi-VN thousands/decimal, currency, percent, accounting parens, preserves leading zero IDs & formulas!)
    let mut tn = seeded_engine(
        "vi-VN",
        &[
            &["'1.234,56", "'1.500.000 ₫", "'12,5%", "'(500,5)"],
            &["'0901234567", "'abc", "=\"999\"", "'42"],
        ],
    );
    let conv = tn.convert_text_to_numbers(0, 0, 0, 1, 3);
    assert_eq!(conv, "{\"convertedCells\":5}");
    assert!(tn.cell_snapshot(0, 0, 0).contains("\"rawValue\":1234.56"));
    assert!(tn.cell_snapshot(0, 0, 1).contains("\"rawValue\":1500000"));
    assert!(tn.cell_snapshot(0, 0, 2).contains("\"rawValue\":0.125"));
    assert!(tn.cell_snapshot(0, 0, 3).contains("\"rawValue\":-500.5"));
    assert!(tn.cell_snapshot(0, 1, 3).contains("\"rawValue\":42"));
    // Leading-zero phone & formula stay untouched!
    assert!(tn.cell_snapshot(0, 1, 0).contains("\"valueKind\":\"text\""));
    assert_eq!(tn.get_cell_display(0, 1, 0), "0901234567");
    assert_eq!(tn.get_cell_formula(0, 1, 2).as_deref(), Some("=\"999\""));

    assert!(tn.undo(NOW));
    assert!(tn.cell_snapshot(0, 0, 0).contains("\"valueKind\":\"text\""));
}

#[test]
fn remove_blank_rows_cleanup_suggestions_and_randomize_range() {
    let mut e = seeded_engine(
        "vi-VN",
        &[
            &["Hà Nội", "'100", "keep_outside"],
            &["", "", "stay_row_1"],
            &["  hà nội  ", "'200", "stay_row_2"],
            &["", "", "stay_row_3"],
            &["Hà Nội", "'100", "stay_row_4"],
        ],
    );

    // Inspect cleanup suggestions across A1:B5 (cols 0..=1)
    let sugg = e.inspect_cleanup_suggestions(0, 0, 0, 4, 1);
    assert!(sugg.contains("\"duplicateRows\":1"), "{sugg}");
    assert!(sugg.contains("\"whitespaceCells\":1"), "{sugg}");
    assert!(sugg.contains("\"textNumberCells\":3"), "{sugg}");
    assert!(sugg.contains("\"blankRows\":2"), "{sugg}");
    assert!(sugg.contains("\"inconsistentCaseCols\":1"), "{sugg}");
    assert!(sugg.contains("\"scannedRows\":5"), "{sugg}");
    assert!(sugg.contains("\"scannedCols\":2"), "{sugg}");

    // Remove blank rows ONLY in cols 0..=1: col 2 ("stay_row_*") MUST stay untouched!
    let rem = e.remove_blank_rows(0, 0, 0, 4, 1);
    assert_eq!(rem, "{\"removedRows\":2}");
    assert_eq!(col_displays(&e, 0, 0..5), vec!["Hà Nội", "  hà nội  ", "Hà Nội", "", ""]);
    assert_eq!(e.get_cell_display(0, 1, 2), "stay_row_1");
    assert_eq!(e.get_cell_display(0, 3, 2), "stay_row_3");

    // Clean whitespace + case + text-to-numbers -> live recount drops all 4 counters to 0!
    let _ = e.trim_whitespace(0, 0, 0, 4, 1);
    let _ = e.change_case(0, 0, 0, 4, 1, "title");
    let _ = e.convert_text_to_numbers(0, 0, 0, 4, 1);
    let sugg_after = e.inspect_cleanup_suggestions(0, 0, 0, 4, 1);
    assert!(sugg_after.contains("\"whitespaceCells\":0"), "{sugg_after}");
    assert!(sugg_after.contains("\"textNumberCells\":0"), "{sugg_after}");
    assert!(sugg_after.contains("\"blankRows\":0"), "{sugg_after}");
    assert!(sugg_after.contains("\"inconsistentCaseCols\":0"), "{sugg_after}");

    // Undo blank row removal (undo 4 steps back)
    for _ in 0..4 {
        assert!(e.undo(NOW));
    }
    assert_eq!(col_displays(&e, 0, 0..5), vec!["Hà Nội", "", "  hà nội  ", "", "Hà Nội"]);

    // Deterministic Fisher-Yates randomize_range preserving row pairs & styles + 1-step Undo!
    let mut r1 = seeded_engine(
        "vi-VN",
        &[
            &["A", "1"],
            &["B", "2"],
            &["C", "3"],
            &["D", "4"],
            &["E", "5"],
            &["F", "6"],
        ],
    );
    let mut r2 = seeded_engine(
        "vi-VN",
        &[
            &["A", "1"],
            &["B", "2"],
            &["C", "3"],
            &["D", "4"],
            &["E", "5"],
            &["F", "6"],
        ],
    );
    let mut r3 = seeded_engine(
        "vi-VN",
        &[
            &["A", "1"],
            &["B", "2"],
            &["C", "3"],
            &["D", "4"],
            &["E", "5"],
            &["F", "6"],
        ],
    );
    r1.apply_styles_native(0, "0 0 0 1\tb=1", NOW).unwrap();
    assert_eq!(r1.randomize_range(0, 0, 0, 5, 1, 42.0), "{\"shuffledRows\":6}");
    assert_eq!(r2.randomize_range(0, 0, 0, 5, 1, 42.0), "{\"shuffledRows\":6}");
    assert_eq!(r3.randomize_range(0, 0, 0, 5, 1, 999.0), "{\"shuffledRows\":6}");

    let order1 = col_displays(&r1, 0, 0..6);
    let order2 = col_displays(&r2, 0, 0..6);
    let order3 = col_displays(&r3, 0, 0..6);
    assert_eq!(order1, order2, "same seed must produce identical permutation");
    assert_ne!(order1, order3, "different seeds should diverge");

    // Every row kept its `(letter, number)` pairing and `"A"` kept bold style!
    for row in 0..6u32 {
        let letter = r1.get_cell_display(0, row, 0);
        let num = r1.get_cell_display(0, row, 1);
        let expected_num = match letter.as_str() {
            "A" => "1",
            "B" => "2",
            "C" => "3",
            "D" => "4",
            "E" => "5",
            "F" => "6",
            other => panic!("unexpected value {other}"),
        };
        assert_eq!(num, expected_num);
        if letter == "A" {
            assert!(r1.cell_snapshot(0, row, 0).contains("\"bold\":true"));
        }
    }

    assert!(r1.undo(NOW));
    assert_eq!(col_displays(&r1, 0, 0..6), vec!["A", "B", "C", "D", "E", "F"]);
}

#[test]
fn column_stats_numeric_mixed_and_empty() {
    let e = seeded_engine(
        "en-US",
        &[
            &["10"],
            &["20"],
            &["20"],
            &["40"],
            &[""],
            &["hello"],
            &["TRUE"],
            &["=1/0"],
        ],
    );
    let stats = e.column_stats(0, 0, 0, 7);
    assert!(stats.contains("\"totalRows\":8"), "{stats}");
    assert!(stats.contains("\"nonEmpty\":7"), "{stats}");
    assert!(stats.contains("\"empty\":1"), "{stats}");
    assert!(stats.contains("\"uniqueCount\":6"), "{stats}");
    assert!(stats.contains("\"numericCount\":4"), "{stats}");
    assert!(stats.contains("\"textCount\":1"), "{stats}");
    assert!(stats.contains("\"boolCount\":1"), "{stats}");
    assert!(stats.contains("\"errorCount\":1"), "{stats}");
    assert!(stats.contains("\"sum\":90"), "{stats}");
    assert!(stats.contains("\"average\":22.5"), "{stats}");
    assert!(stats.contains("\"median\":20"), "{stats}");
    assert!(stats.contains("\"min\":10"), "{stats}");
    assert!(stats.contains("\"max\":40"), "{stats}");
    // Top value is "20" with count 2
    assert!(
        stats.contains("\"topValues\":[{\"value\":\"20\",\"count\":2"),
        "{stats}"
    );

    // Pure text / empty column returns null for numeric aggregates
    let empty_stats = e.column_stats(0, 5, 0, 4);
    assert!(empty_stats.contains("\"totalRows\":5"), "{empty_stats}");
    assert!(empty_stats.contains("\"nonEmpty\":0"), "{empty_stats}");
    assert!(empty_stats.contains("\"sum\":null"), "{empty_stats}");
    assert!(empty_stats.contains("\"median\":null"), "{empty_stats}");
    assert!(empty_stats.contains("\"topValues\":[]"), "{empty_stats}");

    // >10 distinct values caps topValues at 10, sorted by count desc then value asc
    let mut big = WorkbookEngine::new("en-US");
    for i in 0..12u32 {
        big.set_cell_input_native(0, i, 0, &format!("Item{:02}", i), NOW)
            .unwrap();
    }
    big.set_cell_input_native(0, 12, 0, "Item05", NOW).unwrap();
    let big_stats = big.column_stats(0, 0, 0, 12);
    assert!(big_stats.contains("\"uniqueCount\":12"), "{big_stats}");
    assert!(
        big_stats.contains("\"topValues\":[{\"value\":\"Item05\",\"count\":2"),
        "{big_stats}"
    );
    assert_eq!(big_stats.matches("\"pct\":").count(), 10, "{big_stats}");
}

#[test]
fn fill_down_and_fill_right_shift_formulas_and_undo() {
    let mut e = seeded_engine(
        "vi-VN",
        &[
            &["10", "=A1*2", ""],
            &["20", "", ""],
            &["30", "", ""],
        ],
    );
    // Multi-row Fill Down (`Ctrl+D`) on B1:B3
    assert_eq!(e.fill_down(0, 0, 1, 2, 1), 2);
    assert_eq!(e.get_cell_formula(0, 1, 1).as_deref(), Some("=A2*2"));
    assert_eq!(e.get_cell_formula(0, 2, 1).as_deref(), Some("=A3*2"));
    assert_eq!(col_displays(&e, 1, 0..3), vec!["20", "40", "60"]);

    // Single-row Fill Down on B4 copies from B3 (`=A4*2`)
    e.set_cell_input_native(0, 3, 0, "40", NOW).unwrap();
    assert_eq!(e.fill_down(0, 3, 1, 3, 1), 1);
    assert_eq!(e.get_cell_formula(0, 3, 1).as_deref(), Some("=A4*2"));
    assert_eq!(e.get_cell_display(0, 3, 1), "80");

    // Row 0 single-row Fill Down is a no-op
    assert_eq!(e.fill_down(0, 0, 0, 0, 0), 0);

    // Multi-column Fill Right (`Ctrl+R`) on B1:D3
    assert_eq!(e.fill_right(0, 0, 1, 2, 3), 6);
    assert_eq!(e.get_cell_formula(0, 0, 2).as_deref(), Some("=B1*2"));
    assert_eq!(e.get_cell_formula(0, 2, 3).as_deref(), Some("=C3*2"));
    assert_eq!(e.get_cell_display(0, 0, 2), "40");
    assert_eq!(e.get_cell_display(0, 0, 3), "80");

    // 1-step Undo reverts Fill Right cleanly
    assert!(e.undo(NOW));
    assert_eq!(e.get_cell_display(0, 0, 2), "");
    assert_eq!(e.get_cell_display(0, 2, 3), "");

    // Single-column Fill Right on col 2 row 0 copies from col 1
    assert_eq!(e.fill_right(0, 0, 2, 0, 2), 1);
    assert_eq!(e.get_cell_formula(0, 0, 2).as_deref(), Some("=B1*2"));
    // Col 0 single-col Fill Right is a no-op
    assert_eq!(e.fill_right(0, 0, 0, 0, 0), 0);
}

/* ============================================================================
 * 4. Local Filter Views (ZERO CRDT Ops Emitted!)
 * ============================================================================ */

#[test]
fn local_filter_views_apply_exit_delete_snapshot_and_emit_zero_crdt_ops() {
    let mut e = seeded_engine(
        "vi-VN",
        &[
            &["Miền", "Doanh thu"],
            &["Bắc", "100"],
            &["Nam", "250"],
            &["Bắc", "300"],
            &["Trung", "50"],
        ],
    );

    #[cfg(feature = "collab")]
    let sv_before = e.collab_state_vector();

    assert_eq!(e.list_filter_views(0), "[]");

    // 1. Save a local filter view with explicit JSON criteria (`Miền == "Bắc"` & `Doanh thu > 150`)
    let v1_json = e.save_local_filter_view(
        0,
        "Miền Bắc lớn",
        0,
        0,
        4,
        1,
        r#"[{"col":0,"values":["Bắc"]},{"col":1,"op":"greaterThan","value":"150"}]"#,
    );
    assert!(v1_json.contains("\"id\":\"fv-1\""), "{v1_json}");
    assert!(v1_json.contains("\"name\":\"Miền Bắc lớn\""), "{v1_json}");
    assert!(v1_json.contains("\"active\":false"), "{v1_json}");
    assert!(v1_json.contains("\"criteriaCount\":2"), "{v1_json}");
    assert!(v1_json.contains("\"hiddenCount\":3"), "{v1_json}");

    // Not active yet -> all rows visible
    for r in 0..=4 {
        assert!(!e.is_row_hidden(0, r));
    }

    // 2. Apply local filter view -> only header (row 0) and row 3 ("Bắc", 300) stay visible!
    assert!(e.apply_local_filter_view(0, "fv-1"));
    assert!(!e.is_row_hidden(0, 0));
    assert!(e.is_row_hidden(0, 1));
    assert!(e.is_row_hidden(0, 2));
    assert!(!e.is_row_hidden(0, 3));
    assert!(e.is_row_hidden(0, 4));

    let list_active = e.list_filter_views(0);
    assert!(list_active.contains("\"active\":true"), "{list_active}");
    // Sheet's shared AutoFilter MUST remain untouched (`[]`)!
    assert!(e.auto_filter_range(0).is_empty());

    // Verify rendered RSF1 frame omits hidden rows (only header + row 3 drawn)
    let _ = e.render_viewport(0, 0.0, 0.0, 400.0, 300.0, 1.0);
    let dec = decode_rsf1_frame(e.render_buffer_slice()).unwrap();
    assert!(dec.cells.iter().any(|c| c.text == "300"));
    assert!(!dec.cells.iter().any(|c| c.text == "250"));
    assert!(!dec.cells.iter().any(|c| c.text == "50"));

    // Verify CRDT outbox emitted ZERO ops!
    #[cfg(feature = "collab")]
    {
        let sv_after = e.collab_state_vector();
        assert_eq!(sv_before, sv_after, "Local Filter View must emit 0 CRDT ops!");
        let delta = e.collab_export_delta_native(&sv_before).unwrap();
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let applied = peer_b.collab_import_delta_native(&delta, NOW).unwrap();
        assert_eq!(applied, 0, "LAN peer must receive 0 ops from Local Filter View!");
    }

    // 3. Editing row 1's revenue to 500 dynamically reveals row 1 under the active local view!
    e.set_cell_input_native(0, 1, 1, "500", NOW).unwrap();
    assert!(!e.is_row_hidden(0, 1));
    assert!(e.is_row_hidden(0, 2));

    // 4. Exit local filter view -> all rows restored!
    assert!(e.exit_local_filter_view(0));
    assert!(!e.exit_local_filter_view(0));
    for r in 0..=4 {
        assert!(!e.is_row_hidden(0, r));
    }

    // 5. Empty `criteria_json` snapshots the sheet's active AutoFilter!
    e.set_auto_filter_native(0, &[0, 0, 4, 1], NOW).unwrap();
    e.filter_column_native(0, 0, Some(vec!["Nam".to_string()]), NOW)
        .unwrap();
    let v2_json = e.save_local_filter_view(0, "Snapshot AutoFilter", 0, 0, 0, 0, "");
    assert!(v2_json.contains("\"id\":\"fv-2\""), "{v2_json}");
    assert!(v2_json.contains("\"criteriaCount\":1"), "{v2_json}");
    assert!(v2_json.contains("\"hiddenCount\":3"), "{v2_json}");

    // Clear shared AutoFilter, then apply local snapshot `fv-2`: only row 2 ("Nam") visible!
    e.clear_filters(0, NOW).unwrap();
    for r in 0..=4 {
        assert!(!e.is_row_hidden(0, r));
    }
    assert!(e.apply_local_filter_view(0, "fv-2"));
    assert!(e.is_row_hidden(0, 1));
    assert!(!e.is_row_hidden(0, 2));
    assert!(e.is_row_hidden(0, 3));
    assert!(e.is_row_hidden(0, 4));

    // 6. Deleting the active filter view automatically exits it and restores visibility!
    assert!(e.delete_local_filter_view(0, "fv-2"));
    assert!(!e.delete_local_filter_view(0, "fv-2"));
    for r in 0..=4 {
        assert!(!e.is_row_hidden(0, r));
    }
    assert!(!e.list_filter_views(0).contains("fv-2"));

    // 7. Column-keyed object & text `contains` criteria JSON also work seamlessly!
    let v3 = e.save_local_filter_view(0, "Trung only", 0, 0, 4, 1, r#"{"0":["Trung"]}"#);
    assert!(v3.contains("\"id\":\"fv-3\""), "{v3}");
    assert!(e.apply_local_filter_view(0, "fv-3"));
    assert!(e.is_row_hidden(0, 1));
    assert!(e.is_row_hidden(0, 2));
    assert!(e.is_row_hidden(0, 3));
    assert!(!e.is_row_hidden(0, 4));
    assert!(e.exit_local_filter_view(0));
}

/* ============================================================================
 * 5. Phase 3 Regressions: OOM Clamping, Sampling, Merge/Spill Guards, Stable Filter Views & Currency
 * ============================================================================ */

#[test]
fn ctrl_space_ctrl_a_and_sparse_wide_clamping_prevent_oom_and_scatter() {
    const MAX_ROW: u32 = 1_048_575;
    const MAX_COL: u32 = 16_383;

    // 1. randomize_range on Ctrl+Space (1M rows) & Ctrl+A (17B cells): shuffles ONLY used rows!
    let mut r_eng = seeded_engine(
        "vi-VN",
        &[&["A", "1"], &["B", "2"], &["C", "3"], &["D", "4"]],
    );
    let r_col = r_eng.randomize_range(0, 0, 0, MAX_ROW, 1, 7.0);
    assert_eq!(r_col, "{\"shuffledRows\":4}");
    let r_all = r_eng.randomize_range(0, 0, 0, MAX_ROW, MAX_COL, 11.0);
    assert_eq!(r_all, "{\"shuffledRows\":4}");
    // All 4 values must still reside inside rows 0..4 (never scattered into row 500,000!)
    let mut letters = col_displays(&r_eng, 0, 0..4);
    letters.sort();
    assert_eq!(letters, vec!["A", "B", "C", "D"]);
    assert_eq!(r_eng.get_cell_display(0, 50, 0), "");

    // 2. remove_blank_rows on Shift+Space (16k cols) & Ctrl+Space (1M rows)
    let mut b_eng = seeded_engine(
        "vi-VN",
        &[&["Row0", "10"], &["", ""], &["Row2", "20"]],
    );
    let b_res = b_eng.remove_blank_rows(0, 0, 0, 10, MAX_COL);
    assert_eq!(b_res, "{\"removedRows\":1}");
    assert_eq!(col_displays(&b_eng, 0, 0..3), vec!["Row0", "Row2", ""]);

    // 3. fill_down on Ctrl+Space & Ctrl+A, and fill_right on Shift+Space & Ctrl+A
    let mut f_eng = seeded_engine(
        "vi-VN",
        &[
            &["10", "=A1*2", ""],
            &["20", "", ""],
            &["30", "", ""],
        ],
    );
    assert_eq!(f_eng.fill_down(0, 0, 1, MAX_ROW, 1), 2);
    assert_eq!(col_displays(&f_eng, 1, 0..4), vec!["20", "40", "60", ""]);
    // Clamping a multi-row/multi-col whole selection to 1 row/col must be a 0-cell no-op (never copy from row/col above/left!)
    assert_eq!(f_eng.fill_down(0, 2, 1, MAX_ROW, 1), 0);
    assert_eq!(f_eng.get_cell_display(0, 2, 1), "60");
    assert_eq!(f_eng.fill_right(0, 0, 1, 2, MAX_COL), 0); // col 1 is already rightmost used col!
    assert_eq!(col_displays(&f_eng, 1, 0..3), vec!["20", "40", "60"]);
    f_eng.set_cell_input_native(0, 0, 2, "hdr", NOW).unwrap();
    assert_eq!(f_eng.fill_right(0, 0, 1, MAX_ROW, MAX_COL), 3);
    assert_eq!(col_displays(&f_eng, 2, 0..3), vec!["40", "80", "120"]);

    // Empty sheet Ctrl+A fill_down/fill_right are safe 0-cell no-ops
    let mut empty = WorkbookEngine::new("vi-VN");
    assert_eq!(empty.fill_down(0, 0, 0, MAX_ROW, MAX_COL), 0);
    assert_eq!(empty.fill_right(0, 0, 0, MAX_ROW, MAX_COL), 0);
    assert_eq!(
        empty.randomize_range(0, 0, 0, MAX_ROW, MAX_COL, 1.0),
        "{\"shuffledRows\":0}"
    );

    // 4. flash_fill on Ctrl+Space (A:B across 1M rows) + concise human-friendly pattern labels
    let mut ff = seeded_engine(
        "vi-VN",
        &[
            &["Nguyễn Văn An", "An"],
            &["Trần Thị Bình", ""],
            &["Lê Minh Cường", ""],
        ],
    );
    let ff_res = ff.flash_fill(0, 0, 0, MAX_ROW, 1);
    assert!(ff_res.contains("\"filled\":2"), "{ff_res}");
    assert!(ff_res.contains("\"pattern\":\"split\""), "{ff_res}");
    assert!(
        !ff_res.contains("token(") && !ff_res.contains("template(") && !ff_res.contains("col "),
        "Flash Fill must never leak raw Rust DSL: {ff_res}"
    );
    assert_eq!(col_displays(&ff, 1, 0..4), vec!["An", "Bình", "Cường", ""]);

    // 5. inspect_cleanup_suggestions on sparse-wide sheet (cell at col 5000) + Ctrl+A
    let mut wide = WorkbookEngine::new("vi-VN");
    for r in 0..20u32 {
        wide.set_cell_input_native(0, r, 0, if r % 2 == 0 { "dup" } else { "uniq" }, NOW)
            .unwrap();
        wide.set_cell_input_native(0, r, 5000, "tag", NOW).unwrap();
    }
    let wide_sugg = wide.inspect_cleanup_suggestions(0, 0, 0, MAX_ROW, MAX_COL);
    assert!(wide_sugg.contains("\"duplicateRows\":18"), "{wide_sugg}");

    // 6. save_local_filter_view on Ctrl+Space (0..1M) clamps hiddenCount to materialized rows!
    let mut fv = seeded_engine(
        "vi-VN",
        &[&["Khu vực"], &["Bắc"], &["Nam"], &["Bắc"]],
    );
    let fv_json = fv.save_local_filter_view(
        0,
        "Full col",
        0,
        0,
        MAX_ROW,
        0,
        r#"[{"col":0,"values":["Bắc"]}]"#,
    );
    // Must NEVER report ~1,048,570 hidden rows!
    assert!(!fv_json.contains("1048"), "{fv_json}");
}

#[test]
fn flash_fill_guards_merged_slaves_and_spill_ghosts_and_scales_on_large_rows() {
    // 1. Merged slave protection: A1:B1 merged title, A3:B3 merged row, B4:B5 vertical merge
    let mut e = seeded_engine(
        "vi-VN",
        &[
            &["Bảng nhân sự", ""],
            &["Nguyễn Văn An", "An"],
            &["Trần Thị Bình", ""],
            &["Lê Minh Cường", ""],
            &["Đặng Quốc Huy", ""],
            &["Phạm Thu Hà", ""],
        ],
    );
    e.merge_native(0, &[0, 0, 0, 1], NOW).unwrap(); // B1 is slave
    e.merge_native(0, &[2, 0, 2, 1], NOW).unwrap(); // B3 is slave
    e.merge_native(0, &[3, 1, 4, 1], NOW).unwrap(); // B4 is master, B5 is slave

    let res = e.flash_fill(0, 1, 1, 5, 1);
    assert!(res.contains("\"filled\":2"), "{res}"); // fills B4 ("Cường") and B6 ("Hà") ONLY!
    assert_eq!(e.get_cell_display(0, 0, 1), ""); // B1 slave untouched
    assert_eq!(e.get_cell_display(0, 2, 1), ""); // B3 slave untouched
    assert_eq!(e.get_cell_display(0, 3, 1), "Cường"); // B4 merge master filled
    assert_eq!(e.get_cell_display(0, 4, 1), ""); // B5 slave untouched!
    assert_eq!(e.get_cell_display(0, 5, 1), "Hà"); // B6 filled

    // 2. Spill ghost protection (empty-string spill ghost must NOT be overwritten -> no #SPILL!)
    let mut sp = seeded_engine(
        "vi-VN",
        &[
            &["Nguyễn Văn An", "An", ""],
            &["Trần Thị Bình", "", ""],
            &["Lê Minh Cường", "", ""],
        ],
    );
    // Put a horizontal spill in A2 that spills empty string "" into B2!
    sp.set_cell_input_native(0, 1, 0, r#"=HSTACK("Trần Thị Bình", "")"#, NOW)
        .unwrap();
    let sp_res = sp.flash_fill(0, 0, 1, 2, 1);
    assert!(sp_res.contains("\"filled\":1"), "{sp_res}"); // fills ONLY B3, skips spill ghost B2!
    assert_eq!(sp.get_cell_display(0, 1, 0), "Trần Thị Bình"); // NOT #SPILL!
    assert_eq!(sp.get_cell_display(0, 1, 1), "");
    assert_eq!(sp.get_cell_display(0, 2, 1), "Cường");

    // 3. Large-table O(1) verification sampling (1,000 rows with multi-col combine template)
    let mut big = WorkbookEngine::new("vi-VN");
    big.set_cell_input_native(0, 0, 0, "Nguyễn", NOW).unwrap();
    big.set_cell_input_native(0, 0, 1, "An", NOW).unwrap();
    big.set_cell_input_native(0, 0, 2, "Nguyễn - An", NOW).unwrap();
    for r in 1..1000u32 {
        big.set_cell_input_native(0, r, 0, &format!("Họ{r}"), NOW)
            .unwrap();
        big.set_cell_input_native(0, r, 1, &format!("Tên{r}"), NOW)
            .unwrap();
    }
    let big_res = big.flash_fill(0, 0, 2, 999, 2);
    assert!(big_res.contains("\"filled\":999"), "{big_res}");
    assert!(big_res.contains("\"pattern\":\"combine\""), "{big_res}");
    assert_eq!(big.get_cell_display(0, 999, 2), "Họ999 - Tên999");
}

#[test]
fn local_filter_views_stable_range_unfiltered_empty_array_and_delete_sheet_cleanup() {
    let mut e = seeded_engine(
        "vi-VN",
        &[
            &["Miền", "Doanh thu"],
            &["Bắc", "100"],
            &["Nam", "250"],
            &["Bắc", "300"],
            &["Trung", "50"],
        ],
    );

    // 1. Explicit "[]" saves an UNFILTERED view even when shared AutoFilter is active!
    e.set_auto_filter_native(0, &[0, 0, 4, 1], NOW).unwrap();
    e.filter_column_native(0, 0, Some(vec!["Nam".to_string()]), NOW)
        .unwrap();
    assert!(e.is_row_hidden(0, 1));
    assert!(!e.is_row_hidden(0, 2));

    let unfiltered = e.save_local_filter_view(0, "Xem tất cả", 0, 0, 4, 1, "[]");
    assert!(unfiltered.contains("\"criteriaCount\":0"), "{unfiltered}");
    assert!(unfiltered.contains("\"hiddenCount\":0"), "{unfiltered}");
    assert!(e.apply_local_filter_view(0, "fv-1"));
    // Unfiltered local view overrides shared AutoFilter locally -> all rows visible!
    for r in 0..=4 {
        assert!(!e.is_row_hidden(0, r), "row {r} should be visible in unfiltered local view");
    }
    assert!(e.exit_local_filter_view(0));
    e.clear_filters(0, NOW).unwrap();

    // 2. StableRange + ColId: inserting a column before col 0 and rows above row 0 keeps filtering
    //    the exact shifted column & rows!
    let v2 = e.save_local_filter_view(
        0,
        "Doanh thu cao",
        0,
        0,
        4,
        1,
        r#"[{"col":1,"op":"greaterThan","value":"150"}]"#,
    );
    assert!(v2.contains("\"id\":\"fv-2\""), "{v2}");
    assert!(e.apply_local_filter_view(0, "fv-2"));
    // Before shift: row 1 (100) hidden, row 2 (250) visible, row 3 (300) visible, row 4 (50) hidden
    assert!(e.is_row_hidden(0, 1));
    assert!(!e.is_row_hidden(0, 2));
    assert!(!e.is_row_hidden(0, 3));
    assert!(e.is_row_hidden(0, 4));

    // Insert 1 column at col 0 (shifts Doanh thu from col 1 -> col 2) and 2 rows at row 0 (shifts table to rows 2..=6)
    e.insert_cols(0, 0, 1, NOW);
    e.insert_rows(0, 0, 2, NOW);

    assert!(!e.is_row_hidden(0, 0)); // inserted blank row above
    assert!(!e.is_row_hidden(0, 1)); // inserted blank row above
    assert!(!e.is_row_hidden(0, 2)); // shifted header row
    assert!(e.is_row_hidden(0, 3));  // shifted row 1 (100) still hidden!
    assert!(!e.is_row_hidden(0, 4)); // shifted row 2 (250) still visible!
    assert!(!e.is_row_hidden(0, 5)); // shifted row 3 (300) still visible!
    assert!(e.is_row_hidden(0, 6));  // shifted row 4 (50) still hidden!

    // 3. delete_sheet cleans up filter_views and sheet_view_flags with zero leak!
    let s1 = e.add_sheet(Some("TempSheet".to_string()));
    e.set_cell_input_native(s1, 0, 0, "Col", NOW).unwrap();
    e.set_cell_input_native(s1, 1, 0, "Val", NOW).unwrap();
    assert!(e.set_sheet_show_gridlines(u32::from(s1), false));
    assert!(e.set_sheet_show_formulas(u32::from(s1), true));
    let _ = e.save_local_filter_view(u32::from(s1), "Tmp", 0, 0, 1, 0, r#"[{"col":0,"values":["Val"]}]"#);
    assert!(e.apply_local_filter_view(u32::from(s1), "fv-3"));
    assert!(e.delete_sheet(s1));

    // New sheet added afterward has clean defaults and empty filter views!
    let s2 = e.add_sheet(Some("FreshSheet".to_string()));
    assert_eq!(e.list_filter_views(u32::from(s2)), "[]");
    assert_eq!(
        e.get_sheet_view_flags(u32::from(s2)),
        "{\"showGridlines\":true,\"showFormulas\":false}"
    );
}

#[test]
fn remove_duplicates_matches_cleanup_suggestions_and_currency_plus_col_indices() {
    // 1. Exact #70 P1 #5 repro: 1 duplicate non-blank row + 2 blank rows -> remove_duplicates removes 1!
    let mut dup = seeded_engine(
        "vi-VN",
        &[
            &["Hà Nội", "100"],
            &["", ""],
            &["Đà Nẵng", "200"],
            &["", ""],
            &["Hà Nội", "100"],
            &["Huế", "300"],
        ],
    );
    let before = dup.inspect_cleanup_suggestions(0, 0, 0, 5, 1);
    assert!(before.contains("\"duplicateRows\":1"), "{before}");
    assert!(before.contains("\"blankRows\":2"), "{before}");

    let removed = dup
        .remove_duplicates_native(0, &[0, 0, 5, 1], &[0, 1], NOW)
        .unwrap();
    assert_eq!(removed, 1, "must skip blank rows and match duplicateRows=1");
    let after = dup.inspect_cleanup_suggestions(0, 0, 0, 5, 1);
    assert!(after.contains("\"duplicateRows\":0"), "{after}");
    assert!(after.contains("\"blankRows\":2"), "{after}");

    // 2. Vietnamese currency case-insensitivity (`vnđ`, `VNĐ`, `VnĐ`, `đ`, `Đ`) + currency format override
    let mut cur = seeded_engine(
        "vi-VN",
        &[
            &["'100 vnđ", "'200 VNĐ", "'300 VnĐ", "'400 đ", "'500 Đ"],
            &["'Đ 600", "'1.250,50 vnđ", "'100 đồng", "'đường 100", "'700 vnđ"],
        ],
    );
    // Give (1, 4) an existing custom numeric format (must be preserved when converting!)
    cur.apply_styles_native(0, "1 4 1 4\tfmt=0.000", NOW).unwrap();
    let res = cur.convert_text_to_numbers(0, 0, 0, 1, 4);
    assert_eq!(res, "{\"convertedCells\":8}");
    assert!(cur.cell_snapshot(0, 0, 0).contains("\"rawValue\":100"));
    assert_eq!(cur.get_cell_display(0, 0, 0), "100 ₫");
    assert_eq!(cur.get_cell_display(0, 0, 1), "200 ₫");
    assert_eq!(cur.get_cell_display(0, 0, 2), "300 ₫");
    assert_eq!(cur.get_cell_display(0, 0, 3), "400 ₫");
    assert_eq!(cur.get_cell_display(0, 0, 4), "500 ₫");
    assert_eq!(cur.get_cell_display(0, 1, 0), "600 ₫");
    assert_eq!(cur.get_cell_display(0, 1, 1), "1.250,50 ₫");
    // Non-currency Vietnamese prose MUST NOT be parsed as currency!
    assert!(cur.cell_snapshot(0, 1, 2).contains("\"valueKind\":\"text\""));
    assert!(cur.cell_snapshot(0, 1, 3).contains("\"valueKind\":\"text\""));
    // Existing custom format on (1, 4) preserved (`700,000` instead of overwritten with `₫`)!
    assert_eq!(cur.get_cell_display(0, 1, 4), "700,000");

    // 3. inspect_cleanup_suggestions returns exact `inconsistentCaseColIndices` skipping styled header & codes!
    let mut cs = seeded_engine(
        "vi-VN",
        &[
            &["TÊN SP", "MÃ", "KHU VỰC"],
            &["cà phê", "SKU-01", "Hà Nội"],
            &["TRÀ XANH", "SKU-02", "hà nội"],
        ],
    );
    cs.apply_styles_native(0, "0 0 0 2\tb=1", NOW).unwrap();
    let cs_sugg = cs.inspect_cleanup_suggestions(0, 0, 0, 2, 2);
    assert!(cs_sugg.contains("\"inconsistentCaseCols\":2"), "{cs_sugg}");
    assert!(
        cs_sugg.contains("\"inconsistentCaseColIndices\":[0,2]"),
        "{cs_sugg}"
    );
}

#[test]
fn flash_fill_overwrites_existing_column_worknv_screenshot_all_selection_modes_and_undo() {
    use rspreadsheet_xlsx::{EmptyFormulaSource, write_xlsx_bytes};

    // Reproduce exact user WorkNV layout:
    // Col 2 (C): 客户下单日期 ("2026-11-30", ...)
    // Col 5 (F): 客户单号 ("IVL2611250093", ...)
    // Col 6 (G): 销售单号 ("SO26113000375", ...)
    // Col 7 (H): 销售项次 (pre-populated with "'0001" across rows 1..=19!)
    // Col 8 (I): 生产通知单号 ("CO26113001180", ...)
    let sample_dates = [
        "2026-11-30",
        "2026-11-25",
        "2026-11-27",
        "2026-11-16",
        "2026-11-30",
        "2026-11-19",
        "2026-12-01",
        "2026-12-02",
        "2026-12-03",
        "2026-12-04",
        "2026-12-05",
        "2026-12-06",
        "2026-12-07",
        "2026-12-08",
        "2026-12-09",
        "2026-12-10",
        "2026-12-11",
        "2026-12-12",
        "2026-12-13",
    ];
    let build_worknv_xlsx = |pre_seed_h2_h4: bool| -> Vec<u8> {
        let mut wb = rspreadsheet_model::Workbook::empty();
        let mut sh = rspreadsheet_model::SheetStore::with_dimensions(
            rspreadsheet_model::SheetId(0),
            "Sheet1",
            25,
            10,
        );
        let headers = [
            (0, "公司"),
            (2, "客户下单日期"),
            (5, "客户单号"),
            (6, "销售单号"),
            (7, "销售项次"),
            (8, "生产通知单号"),
        ];
        let r0 = sh.rows.id_at(0).unwrap();
        for (c, txt) in headers {
            let cid = sh.cols.id_at(c).unwrap();
            let sid = wb.strings.intern(txt);
            sh.set_value(r0, cid, rspreadsheet_model::CellValue::Text(sid));
        }
        let s0001 = wb.strings.intern("0001");
        for (idx, dt) in sample_dates.iter().enumerate() {
            let r = (idx + 1) as u32;
            let rid = sh.rows.id_at(r).unwrap();
            let yymmdd = format!("{}{}{}", &dt[2..4], &dt[5..7], &dt[8..10]);
            let s_co = wb.strings.intern("VN");
            let s_dt = wb.strings.intern(dt);
            let s_po = wb.strings.intern(&format!("IVL{yymmdd}00{:02}", idx + 1));
            let s_so = wb.strings.intern(&format!("SO{yymmdd}00{:03}", idx + 375));
            let s_mo = wb.strings.intern(&format!("CO{yymmdd}01{:03}", idx + 180));
            sh.set_value(rid, sh.cols.id_at(0).unwrap(), rspreadsheet_model::CellValue::Text(s_co));
            sh.set_value(rid, sh.cols.id_at(2).unwrap(), rspreadsheet_model::CellValue::Text(s_dt));
            sh.set_value(rid, sh.cols.id_at(5).unwrap(), rspreadsheet_model::CellValue::Text(s_po));
            sh.set_value(rid, sh.cols.id_at(6).unwrap(), rspreadsheet_model::CellValue::Text(s_so));
            if pre_seed_h2_h4 && idx < 3 {
                let n: f64 = yymmdd.parse().unwrap();
                sh.set_value(rid, sh.cols.id_at(7).unwrap(), rspreadsheet_model::CellValue::Number(n));
            } else {
                sh.set_value(rid, sh.cols.id_at(7).unwrap(), rspreadsheet_model::CellValue::Text(s0001));
            }
            sh.set_value(rid, sh.cols.id_at(8).unwrap(), rspreadsheet_model::CellValue::Text(s_mo));
        }
        wb.push_sheet(sh).unwrap();
        write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap()
    };

    let raw_xlsx = build_worknv_xlsx(false);

    // Mode A: User types H2=261130, H3=261125, H4=261127, selects H2:H17 (rows 1..=16), presses Ctrl+E!
    {
        let mut e = WorkbookEngine::load_bytes_native(&raw_xlsx, false).unwrap();
        e.set_cell_input_native(0, 1, 7, "261130", NOW).unwrap();
        e.set_cell_input_native(0, 2, 7, "261125", NOW + 1.0).unwrap();
        e.set_cell_input_native(0, 3, 7, "261127", NOW + 2.0).unwrap();

        let res = e.flash_fill(0, 1, 7, 16, 7);
        assert!(res.contains("\"filled\":13"), "Mode A H2:H17 failed: {res}");
        // Header H1 untouched!
        assert_eq!(e.get_cell_display(0, 0, 7), "销售项次");
        // H5..H17 filled as numbers matching G5..G17!
        assert_eq!(e.get_cell_display(0, 4, 7), "261116");
        assert!(e.cell_snapshot(0, 4, 7).contains("\"valueKind\":\"number\""));
        assert_eq!(e.get_cell_display(0, 5, 7), "261130");
        assert_eq!(e.get_cell_display(0, 6, 7), "261119");
        assert_eq!(e.get_cell_display(0, 16, 7), "261210");
        // Rows BELOW selection H18..H20 MUST stay untouched ("0001")!
        assert_eq!(e.get_cell_display(0, 17, 7), "0001");
        assert_eq!(e.get_cell_display(0, 18, 7), "0001");
        assert_eq!(e.get_cell_display(0, 19, 7), "0001");

        // Single Undo restores H5:H17 back to "0001" while keeping H2:H4!
        assert!(e.undo(NOW + 10.0));
        assert_eq!(e.get_cell_display(0, 1, 7), "261130");
        assert_eq!(e.get_cell_display(0, 4, 7), "0001");
        assert_eq!(e.get_cell_display(0, 16, 7), "0001");
    }

    // Mode B: User types H2:H4, selects ONLY H2:H4 (rows 1..=3), presses Ctrl+E -> expands down to H20!
    {
        let mut e = WorkbookEngine::load_bytes_native(&raw_xlsx, false).unwrap();
        e.set_cell_input_native(0, 1, 7, "261130", NOW).unwrap();
        e.set_cell_input_native(0, 2, 7, "261125", NOW + 1.0).unwrap();
        e.set_cell_input_native(0, 3, 7, "261127", NOW + 2.0).unwrap();

        let res = e.flash_fill(0, 1, 7, 3, 7);
        assert!(res.contains("\"filled\":16"), "Mode B H2:H4 failed: {res}");
        assert_eq!(e.get_cell_display(0, 0, 7), "销售项次");
        assert_eq!(e.get_cell_display(0, 4, 7), "261116");
        assert_eq!(e.get_cell_display(0, 19, 7), "261213");
    }

    // Mode C: User types H2:H4, single cursor on H4 (or H5), presses Ctrl+E -> expands down to H20!
    for cursor_row in [3u32, 4u32] {
        let mut e = WorkbookEngine::load_bytes_native(&raw_xlsx, false).unwrap();
        e.set_cell_input_native(0, 1, 7, "261130", NOW).unwrap();
        e.set_cell_input_native(0, 2, 7, "261125", NOW + 1.0).unwrap();
        e.set_cell_input_native(0, 3, 7, "261127", NOW + 2.0).unwrap();

        let res = e.flash_fill(0, cursor_row, 7, cursor_row, 7);
        assert!(
            res.contains("\"filled\":16"),
            "Mode C cursor row {cursor_row} failed: {res}"
        );
        assert_eq!(e.get_cell_display(0, 0, 7), "销售项次");
        assert_eq!(e.get_cell_display(0, 4, 7), "261116");
        assert_eq!(e.get_cell_display(0, 19, 7), "261213");
    }

    // Mode D: NO manual typing history (H2:H4 already saved in file above H5:H20="0001") -> prefix cutpoint!
    {
        let preseeded_xlsx = build_worknv_xlsx(true);
        let mut e = WorkbookEngine::load_bytes_native(&preseeded_xlsx, false).unwrap();
        let res = e.flash_fill(0, 1, 7, 16, 7);
        assert!(res.contains("\"filled\":13"), "Mode D prefix inference failed: {res}");
        assert_eq!(e.get_cell_display(0, 4, 7), "261116");
        assert_eq!(e.get_cell_display(0, 16, 7), "261210");
        assert_eq!(e.get_cell_display(0, 17, 7), "0001");
    }
}

#[test]
fn flash_fill_date_reformat_right_neighbor_gap_brackets_padding_and_variable_prefix_digits() {
    // 1. Date reformat (YYYY-MM-DD -> YYMMDD & DD/MM/YYYY)
    let mut e_date = seeded_engine(
        "vi-VN",
        &[
            &["2026-11-30", "261130", "30/11/2026"],
            &["2026-11-25", "", ""],
            &["2026-01-05", "", ""],
        ],
    );
    let r1 = e_date.flash_fill(0, 0, 1, 2, 1);
    assert!(r1.contains("\"filled\":2"), "{r1}");
    assert!(r1.contains("\"pattern\":\"date-reformat\""), "{r1}");
    assert_eq!(e_date.get_cell_display(0, 1, 1), "261125");
    assert_eq!(e_date.get_cell_display(0, 2, 1), "260105");

    let r2 = e_date.flash_fill(0, 0, 2, 2, 2);
    assert!(r2.contains("\"filled\":2"), "{r2}");
    assert_eq!(e_date.get_cell_display(0, 1, 2), "25/11/2026");
    assert_eq!(e_date.get_cell_display(0, 2, 2), "05/01/2026");

    // 2. Right-side source column works EVEN WHEN left column is populated with unrelated data!
    let mut e_lr = seeded_engine(
        "vi-VN",
        &[
            &["noise-A", "01180", "CO26113001180"],
            &["noise-B", "", "CO26112501691"],
            &["noise-C", "", "CO26112701070"],
        ],
    );
    let r_lr = e_lr.flash_fill(0, 0, 1, 2, 1);
    assert!(r_lr.contains("\"filled\":2"), "{r_lr}");
    assert_eq!(e_lr.get_cell_display(0, 1, 1), "01691");
    assert_eq!(e_lr.get_cell_display(0, 2, 1), "01070");

    // 3. Stepping across 1 blank column (Col A -> blank Col B -> Target Col C)
    let mut e_gap = seeded_engine(
        "vi-VN",
        &[
            &["Áo thun (SKU-101)", "", "SKU-101"],
            &["Quần jean (SKU-205)", "", ""],
            &["Giày thể thao (SKU-309)", "", ""],
        ],
    );
    let r_gap = e_gap.flash_fill(0, 0, 2, 2, 2);
    assert!(r_gap.contains("\"filled\":2"), "{r_gap}");
    assert!(r_gap.contains("\"pattern\":\"between\""), "{r_gap}");
    assert_eq!(e_gap.get_cell_display(0, 1, 2), "SKU-205");
    assert_eq!(e_gap.get_cell_display(0, 2, 2), "SKU-309");

    // 4. Zero-padding ("1" -> "'0001") & unpadding ("'0001" -> "1")
    let mut e_pad = seeded_engine(
        "vi-VN",
        &[
            &["1", "'0001"],
            &["12", ""],
            &["345", ""],
        ],
    );
    let r_pad = e_pad.flash_fill(0, 0, 1, 2, 1);
    assert!(r_pad.contains("\"filled\":2"), "{r_pad}");
    assert_eq!(e_pad.get_cell_display(0, 1, 1), "0012");
    assert_eq!(e_pad.get_cell_display(0, 2, 1), "0345");

    // 5. Variable-length alpha prefix digit-run slice ("SO26113000375", "ORD26112500489" -> "261130", "261125")
    let mut e_var = seeded_engine(
        "vi-VN",
        &[
            &["SO26113000375", "261130"],
            &["ORD26112500489", "261125"],
            &["X26112700159", ""],
            &["ORDER26111600183", ""],
        ],
    );
    let r_var = e_var.flash_fill(0, 0, 1, 3, 1);
    assert!(r_var.contains("\"filled\":2"), "{r_var}");
    assert_eq!(e_var.get_cell_display(0, 2, 1), "261127");
    assert_eq!(e_var.get_cell_display(0, 3, 1), "261116");
}
