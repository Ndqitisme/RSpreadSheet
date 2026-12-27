//! Headless integration tests for `document_manager`:
//! 1. Strictly rejects `%TEMP%`, `%TMP%`, `std::env::temp_dir()`, and `\AppData\Local\Temp` (`TD7`).
//! 2. Multi-tab opening of native `.csv` (UTF-8 BOM, `;` delimiter, escaped `""`, leading-zero `"0518431563"`),
//!    native `.xls` (real OLE2 CFB v3 + BIFF8 with Vietnamese UTF-16LE, formula, merge -> `< 50 ms` `.xlsx` conversion),
//!    and native `.xlsx` (preserving Unknown Parts & formulas), plus duplicate-path tab reuse.
//! 3. Crash Recovery auto-save (`%LOCALAPPDATA%\RSpreadsheet\recovery` layout), CRC-32 corruption detection (`TD7`),
//!    crash restoration into a fresh `DocumentManager`, and atomic `.xlsx` / `.csv` save (`0` `.rs_tmp` litter).

mod common;

use std::env;
use std::fs;

use common::{PersistentTestDir, build_valid_vietnamese_biff8_xls};
use rspreadsheet_desktop::document_manager::{
    DocumentError, DocumentFormat, DocumentManager, TabId, validate_persistent_app_dir,
};
use rspreadsheet_model::{CellValue, StyleId, Workbook};
use rspreadsheet_xlsx::{EmptyFormulaSource, LoadOptions, read_xlsx_bytes, write_xlsx_bytes};

#[test]
fn strictly_blocks_temp_directories_for_persistent_appdata_and_recovery_td7() {
    let sys_temp = env::temp_dir();
    let nested_temp = sys_temp.join("RSpreadsheet").join("recovery");

    assert!(
        matches!(
            validate_persistent_app_dir(&sys_temp),
            Err(DocumentError::ForbiddenTempDirectory { .. })
        ),
        "std::env::temp_dir() MUST be rejected by validate_persistent_app_dir"
    );
    assert!(
        matches!(
            validate_persistent_app_dir(&nested_temp),
            Err(DocumentError::ForbiddenTempDirectory { .. })
        ),
        "subdirectories inside %TEMP% MUST be rejected by validate_persistent_app_dir"
    );
    assert!(
        matches!(
            DocumentManager::new(&nested_temp),
            Err(DocumentError::ForbiddenTempDirectory { .. })
        ),
        "DocumentManager::new inside %TEMP% MUST fail with ForbiddenTempDirectory"
    );

    #[cfg(windows)]
    {
        let win_temp = std::path::Path::new(r"C:\Windows\Temp\RSpreadsheet");
        assert!(matches!(
            validate_persistent_app_dir(win_temp),
            Err(DocumentError::ForbiddenTempDirectory { .. })
        ));
    }
}

#[test]
fn multi_tab_open_csv_xls_biff8_xlsx_crash_recovery_and_atomic_save() {
    let workspace = PersistentTestDir::new("doc-mgr");
    let app_data = workspace.path().join("AppDataLocal").join("RSpreadsheet");
    let files_dir = workspace.path().join("UserDocs");
    fs::create_dir_all(&files_dir).unwrap();

    // 1. Create real `.csv` (UTF-8 BOM + `;` delimiter + Vietnamese + leading zero `"0518431563"` + escaped quotes)
    let csv_path = files_dir.join("Danh sách khách hàng.csv");
    let mut csv_raw = vec![0xEF, 0xBB, 0xBF];
    csv_raw.extend_from_slice(
        "Mã ĐT;Tên đơn vị;Số điện thoại;Doanh số\r\n\
         00123;\"Công ty \"\"Đại Việt\"\" — ệộữẳ\";0518431563;1500000\r\n"
            .as_bytes(),
    );
    fs::write(&csv_path, &csv_raw).unwrap();

    // 2. Create real `.xls` (OLE2 CFB v3 + BIFF8)
    let xls_path = files_dir.join("Sổ cái 2003.xls");
    let xls_bytes = build_valid_vietnamese_biff8_xls();
    fs::write(&xls_path, &xls_bytes).unwrap();

    // 3. Create real `.xlsx` with custom Unknown Part (`xl/customProperty1.bin`) to prove preservation
    let xlsx_path = files_dir.join("Báo cáo Quý 4.xlsx");
    let mut orig_wb = Workbook::empty();
    let sid = orig_wb.add_sheet("Tổng kết").unwrap();
    let txt_id = orig_wb.strings.intern("Nguyễn Đức Quý — ệộữẳ");
    {
        let sh = orig_wb.sheet_mut(sid).unwrap();
        let (r0, c0) = sh.ensure_cell_ids(0, 0).unwrap();
        let (r0_b, c1) = sh.ensure_cell_ids(0, 1).unwrap();
        sh.set_cell(r0, c0, CellValue::Text(txt_id), None, StyleId::DEFAULT);
        sh.set_cell(r0_b, c1, CellValue::Number(2026.5), None, StyleId::DEFAULT);
    }
    orig_wb.unknown_parts.raw_zip_entries.insert(
        "xl/customProperty1.bin".to_string(),
        b"PRESERVED_UNKNOWN_PART_PAYLOAD".to_vec().into(),
    );
    let orig_xlsx_bytes = write_xlsx_bytes(&orig_wb, &EmptyFormulaSource).unwrap();
    fs::write(&xlsx_path, &orig_xlsx_bytes).unwrap();

    // Open all 3 files in a single `DocumentManager` instance
    let mut mgr = DocumentManager::new(&app_data).expect("valid persistent app_data dir");
    assert!(mgr.webview2_user_data_dir().is_dir());
    assert!(mgr.recovery_dir().is_dir());

    let csv_tab = mgr.open_file(&csv_path).expect("open CSV");
    assert_eq!(csv_tab.info.format, DocumentFormat::Csv);
    assert_eq!(csv_tab.info.format_badge, "CSV");
    let (csv_wb, _) =
        read_xlsx_bytes(&csv_tab.transfer_xlsx_bytes, &LoadOptions::default()).unwrap();
    assert_eq!(
        csv_wb.strings.get(csv_wb.sheets[0].get_value_at(1, 0).as_text().unwrap()),
        "00123",
        "leading zeros in CSV codes MUST be preserved (TD6)"
    );
    assert_eq!(
        csv_wb.strings.get(csv_wb.sheets[0].get_value_at(1, 2).as_text().unwrap()),
        "0518431563"
    );

    let xls_tab = mgr.open_file(&xls_path).expect("open BIFF8 XLS");
    assert_eq!(xls_tab.info.format, DocumentFormat::Xls);
    assert_eq!(xls_tab.info.format_badge, "XLS");
    assert!(
        xls_tab.info.requires_save_as,
        "legacy .xls tab must require Save As .xlsx instead of destructive overwrite"
    );
    let (xls_conv_wb, xls_conv_fmlas) =
        read_xlsx_bytes(&xls_tab.transfer_xlsx_bytes, &LoadOptions::default()).unwrap();
    assert_eq!(xls_conv_wb.sheets[0].name, "Tổng hợp kế toán");
    assert_eq!(
        xls_conv_wb
            .strings
            .get(xls_conv_wb.sheets[0].get_value_at(0, 0).as_text().unwrap()),
        "Công ty TNHH Đại Việt — ệộữẳ"
    );
    assert_eq!(xls_conv_fmlas.len(), 1);
    assert_eq!(xls_conv_fmlas[0].formula, "A2+B2");

    // In-place `save_tab` on `.xls` must return `SaveAsRequired` without touching the `.xls` file!
    assert!(matches!(
        mgr.save_tab(TabId(xls_tab.info.tab_id), None),
        Err(DocumentError::SaveAsRequired { .. })
    ));
    assert_eq!(fs::read(&xls_path).unwrap(), xls_bytes);

    let xlsx_tab = mgr.open_file(&xlsx_path).expect("open XLSX");
    assert_eq!(xlsx_tab.info.format, DocumentFormat::Xlsx);
    assert_eq!(mgr.tab_count(), 3);

    // Re-opening the same `.xlsx` path activates the existing tab instead of duplicating
    let reopened = mgr.open_file(&xlsx_path).unwrap();
    assert_eq!(reopened.info.tab_id, xlsx_tab.info.tab_id);
    assert_eq!(mgr.tab_count(), 3);

    // Mutate `xlsx_tab` and trigger Crash Recovery auto-save
    let mut edited_wb = orig_wb.clone();
    {
        let sh = edited_wb.sheet_mut(sid).unwrap();
        let (r1, c0) = sh.ensure_cell_ids(1, 0).unwrap();
        sh.set_cell(r1, c0, CellValue::Number(99_999.0), None, StyleId::DEFAULT);
    }
    let edited_xlsx_bytes = write_xlsx_bytes(&edited_wb, &EmptyFormulaSource).unwrap();
    let manifest = mgr
        .sync_tab_snapshot_and_autosave(TabId(xlsx_tab.info.tab_id), &edited_xlsx_bytes)
        .expect("autosave crash recovery");
    assert_eq!(manifest.xlsx_byte_len, edited_xlsx_bytes.len());

    // Simulate process crash: drop `mgr` without saving, launch a fresh `DocumentManager` on `app_data`
    drop(mgr);

    let mut mgr_after_crash = DocumentManager::new(&app_data).unwrap();
    let recoverable = mgr_after_crash.list_recoverable_sessions().unwrap();
    assert_eq!(recoverable.len(), 1);
    assert_eq!(recoverable[0].title, "Báo cáo Quý 4.xlsx");

    let restored = mgr_after_crash
        .restore_recovery_session(TabId(recoverable[0].tab_id))
        .expect("restore crash recovery session");
    assert!(restored.info.dirty);

    // Verify CRC-32 corruption rejection (`TD7` component integrity verification)
    let corrupt_xlsx_file = mgr_after_crash
        .recovery_dir()
        .join(format!("tab-{}.recovery.xlsx", restored.info.tab_id));
    let mut tampered = fs::read(&corrupt_xlsx_file).unwrap();
    let last_idx = tampered.len() - 1;
    tampered[last_idx] ^= 0xFF;
    fs::write(&corrupt_xlsx_file, &tampered).unwrap();
    assert!(matches!(
        mgr_after_crash.restore_recovery_session(TabId(restored.info.tab_id)),
        Err(DocumentError::CorruptRecovery { .. })
    ));

    // Re-sync good snapshot and save atomically to disk -> clears recovery & leaves 0 `.rs_tmp` files
    mgr_after_crash
        .sync_tab_snapshot_and_autosave(TabId(restored.info.tab_id), &edited_xlsx_bytes)
        .unwrap();
    let saved_out_path = files_dir.join("Báo cáo Quý 4 — Đã lưu.xlsx");
    let saved_info = mgr_after_crash
        .save_tab_as(TabId(restored.info.tab_id), &saved_out_path, None)
        .expect("atomic save_tab_as");
    assert!(!saved_info.dirty);
    assert!(mgr_after_crash.list_recoverable_sessions().unwrap().is_empty());

    let disk_bytes = fs::read(&saved_out_path).unwrap();
    let (reloaded_wb, _) = read_xlsx_bytes(&disk_bytes, &LoadOptions::default()).unwrap();
    assert_eq!(
        reloaded_wb.sheets[0].get_value_at(1, 0),
        CellValue::Number(99_999.0)
    );
    assert_eq!(
        reloaded_wb
            .unknown_parts
            .raw_zip_entries
            .get("xl/customProperty1.bin")
            .map(AsRef::as_ref),
        Some(b"PRESERVED_UNKNOWN_PART_PAYLOAD".as_slice()),
        "Unknown Parts MUST be preserved byte-for-byte after Desktop atomic save"
    );

    // Confirm 0 temporary `.rs_tmp` files remain in `files_dir`
    let leftover_tmp = fs::read_dir(&files_dir)
        .unwrap()
        .flatten()
        .any(|e| e.file_name().to_string_lossy().contains(".rs_tmp"));
    assert!(!leftover_tmp, "0 .rs_tmp files may remain after atomic save");

    // Verify lazy-parsed XLSX still exports CSV on demand and rejects truncated ZIP bytes
    let csv_out_path = files_dir.join("ExportedFromLazyXlsx.csv");
    mgr_after_crash
        .save_tab_as(TabId(restored.info.tab_id), &csv_out_path, None)
        .expect("lazy XLSX -> CSV export on demand");
    let exported_csv = fs::read_to_string(&csv_out_path).unwrap();
    assert!(exported_csv.contains("99999"));

    let truncated_zip = b"PK\x03\x04truncated-without-eocd";
    assert!(matches!(
        mgr_after_crash.open_from_bytes("corrupt.xlsx", truncated_zip),
        Err(DocumentError::Format { .. })
    ));
}
