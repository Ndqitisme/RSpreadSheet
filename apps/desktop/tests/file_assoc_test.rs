//! Headless unit & integration tests for `file_assoc`:
//! - Verifies Windows 10/11 per-user (`HKCU`, 0 Admin) key & command generation for `.csv`, `.xls`, `.xlsx`.
//! - Exercises Vietnamese directory names with spaces (`"C:\Ứng dụng Văn phòng\RSpreadsheet\rspreadsheet.exe" "%1"`).
//! - Proves zero pollution of the host machine's real Windows Registry by running against [`InMemoryRegistryBackend`].
//! - Proves clean unregistration removes all RSpreadsheet keys while leaving third-party keys (e.g. `Excel.Sheet.12`) intact (`D3`).

use std::path::Path;

use rspreadsheet_desktop::file_assoc::{
    CAPABILITIES_SUBKEY, FILE_ASSOC_CAPABILITIES_SUBKEY, InMemoryRegistryBackend,
    REGISTERED_APP_NAME, REGISTERED_APPLICATIONS_SUBKEY, RegistryBackend,
    format_open_command, register_file_associations_with_backend,
    unregister_file_associations_with_backend,
};

#[test]
fn hkcu_registration_creates_standard_win10_11_progids_capabilities_and_preserves_excel_defaults() {
    let mut reg = InMemoryRegistryBackend::new();

    // Pre-populate existing Microsoft Excel entries to verify RSpreadsheet NEVER hijacks or deletes them!
    reg.set_string_value(r"Software\Classes\.xlsx", None, "Excel.Sheet.12")
        .unwrap();
    reg.set_string_value(
        r"Software\Classes\.xlsx\OpenWithProgids",
        Some("Excel.Sheet.12"),
        "",
    )
    .unwrap();

    let exe_path = Path::new(r"C:\Ứng dụng Văn phòng\RSpreadsheet ệộữẳ\rspreadsheet.exe");
    register_file_associations_with_backend(&mut reg, exe_path)
        .expect("HKCU registration must succeed");

    assert_eq!(
        reg.shell_notify_count, 1,
        "SHChangeNotify must fire once after registration"
    );

    let expected_cmd =
        "\"C:\\Ứng dụng Văn phòng\\RSpreadsheet ệộữẳ\\rspreadsheet.exe\" \"%1\"";
    let expected_icon =
        "\"C:\\Ứng dụng Văn phòng\\RSpreadsheet ệộữẳ\\rspreadsheet.exe\",0";

    for (ext, prog_id) in [
        (".csv", "RSpreadsheet.CSV"),
        (".xls", "RSpreadsheet.XLS"),
        (".xlsx", "RSpreadsheet.XLSX"),
    ] {
        assert_eq!(
            reg.get_value(&format!(r"Software\Classes\{prog_id}\shell\open\command"), None),
            Some(expected_cmd),
            "ProgID {prog_id} open command mismatch"
        );
        assert_eq!(
            reg.get_value(&format!(r"Software\Classes\{prog_id}\DefaultIcon"), None),
            Some(expected_icon),
            "ProgID {prog_id} DefaultIcon mismatch"
        );
        assert_eq!(
            reg.get_value(
                &format!(r"Software\Classes\{ext}\OpenWithProgids"),
                Some(prog_id)
            ),
            Some(""),
            "{ext}\\OpenWithProgids must contain {prog_id}"
        );
        assert_eq!(
            reg.get_value(FILE_ASSOC_CAPABILITIES_SUBKEY, Some(ext)),
            Some(prog_id),
            "Capabilities\\FileAssociations must map {ext} -> {prog_id}"
        );
    }

    // Existing Excel default ProgID MUST remain untouched!
    assert_eq!(
        reg.get_value(r"Software\Classes\.xlsx", None),
        Some("Excel.Sheet.12")
    );
    assert_eq!(
        reg.get_value(
            r"Software\Classes\.xlsx\OpenWithProgids",
            Some("Excel.Sheet.12")
        ),
        Some("")
    );

    assert_eq!(
        reg.get_value(CAPABILITIES_SUBKEY, Some("ApplicationName")),
        Some("RSpreadsheet")
    );
    assert_eq!(
        reg.get_value(REGISTERED_APPLICATIONS_SUBKEY, Some(REGISTERED_APP_NAME)),
        Some(CAPABILITIES_SUBKEY)
    );

    // Unregister cleanly and verify 0 RSpreadsheet residue while Excel keys remain intact
    unregister_file_associations_with_backend(&mut reg)
        .expect("HKCU unregistration must succeed");
    assert_eq!(reg.shell_notify_count, 2);

    for (ext, prog_id) in [
        (".csv", "RSpreadsheet.CSV"),
        (".xls", "RSpreadsheet.XLS"),
        (".xlsx", "RSpreadsheet.XLSX"),
    ] {
        assert!(!reg.has_key(&format!(r"Software\Classes\{prog_id}")));
        assert_eq!(
            reg.get_value(
                &format!(r"Software\Classes\{ext}\OpenWithProgids"),
                Some(prog_id)
            ),
            None
        );
    }
    assert!(!reg.has_key(r"Software\RSpreadsheet"));
    assert_eq!(
        reg.get_value(REGISTERED_APPLICATIONS_SUBKEY, Some(REGISTERED_APP_NAME)),
        None
    );

    // Verify Excel keys were NOT deleted (`D3`)
    assert_eq!(
        reg.get_value(r"Software\Classes\.xlsx", None),
        Some("Excel.Sheet.12")
    );
    assert_eq!(
        reg.get_value(
            r"Software\Classes\.xlsx\OpenWithProgids",
            Some("Excel.Sheet.12")
        ),
        Some("")
    );
}

#[test]
fn format_open_command_rejects_empty_or_quote_injected_paths() {
    assert!(format_open_command(Path::new("")).is_err());
    assert!(format_open_command(Path::new("C:\\bad\"quote\\rspreadsheet.exe")).is_err());
}
