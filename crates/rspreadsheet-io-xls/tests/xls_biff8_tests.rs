//! Comprehensive unit & integration test suite for `rspreadsheet-io-xls` (`.xls` BIFF8):
//! - Magic-byte OLE2 detection (`D0 CF 11 E0 A1 B1 1A E1`).
//! - Actionable UI error reporting:
//!   - `XlsError::EmptyInput` on 0-byte input
//!   - `XlsError::NotAnXlsFile` on `.xlsx` ZIP (`PK\x03\x04`) or `.csv` text
//!   - `XlsError::Corrupted` on truncated/damaged OLE2 or BIFF8 streams
//!   - `XlsError::Encrypted` on BIFF8 `FilePass` (`0x002F`) password-protected workbooks AND on
//!     OLE2 `EncryptedPackage` modern Office encrypted workbooks
//! - Full valid OLE2 CFB v3 + BIFF8 multi-sheet binary reader verification (built in pure Rust):
//!   - Exact tab ordering (`["Tổng hợp", "Ẩn chi tiết"]` — NOT scrambled alphabetically by `BTreeMap`!)
//!     and `SheetVisibility` (`Visible` vs `Hidden`).
//!   - Vietnamese UTF-16LE strings (`"Công ty TNHH Đại Việt — ệộữẳ"`) and leading-zero phone string
//!     (`"0518431563"`) via `SST` (`0x00FC`) + `LABELSST` (`0x00FD`).
//!   - Pure numeric rows via `NUMBER` (`0x0203`) & `RK` (`0x027E`) triggering `DenseNumericRow` fast-path.
//!   - 1900 serial DateTime (`46381.0` = `2026-12-25`, `60.0` = `1900-02-29`) & Duration (`1.5` = `36:00:00`)
//!     via `XF` (`0x00E0`) format codes (`14` & `46`) receiving proper date/duration `StyleId`s.
//!   - `BOOLERR` (`0x0205`) booleans (`true`, `false`) and Excel errors (`#DIV/0!`, `#REF!`, `#N/A`).
//!   - `FORMULA` (`0x0006`) (`=A1+B1` with `PtgRef` + `PtgAdd` + cached `300.0`) returning `DeferredXlsFormula`.
//!   - `MERGECELLS` (`0x00E5`) (`A1:C1`).
//!   - Non-zero starting offset (`D5` = row 4, col 3 on Sheet 2) proving `range.start()` offset accuracy.

use rspreadsheet_io_xls::{
    OLE2_MAGIC, XlsError, XlsLoadOptions, is_ole2_magic, read_xls_bytes,
    read_xls_bytes_with_options,
};
use rspreadsheet_locale::{NumberCulture, format_excel_value, serial_to_ymdhms};
use rspreadsheet_model::{CellError, CellValue, SheetVisibility, VisualRect};

#[test]
fn ole2_magic_and_error_classifications() {
    assert!(is_ole2_magic(&OLE2_MAGIC));
    assert!(!is_ole2_magic(b"PK\x03\x04"));
    assert!(!is_ole2_magic(b""));

    // 1. Empty input
    assert_eq!(read_xls_bytes(b""), Err(XlsError::EmptyInput));

    // 2. Misnamed `.xlsx` ZIP passed to `.xls` reader
    assert!(matches!(
        read_xls_bytes(b"PK\x03\x04fake_xlsx"),
        Err(XlsError::NotAnXlsFile { .. })
    ));

    // 3. Plain CSV passed to `.xls` reader
    assert!(matches!(
        read_xls_bytes(b"Ma,Ten\n01,An\n"),
        Err(XlsError::NotAnXlsFile { .. })
    ));

    // 4. Truncated / corrupted OLE2 container
    let mut truncated_ole2 = OLE2_MAGIC.to_vec();
    truncated_ole2.extend_from_slice(&[0u8; 40]);
    assert!(matches!(
        read_xls_bytes(&truncated_ole2),
        Err(XlsError::Corrupted(_))
    ));

    // 5. OLE2 container carrying `EncryptedPackage` (modern password-encrypted Office file)
    let enc_pkg_cfb = wrap_ole2_v3_single_stream("EncryptedPackage", &[0xAA; 4096]);
    assert_eq!(read_xls_bytes(&enc_pkg_cfb), Err(XlsError::Encrypted));

    // 6. BIFF8 workbook containing `FilePass` (`0x002F`) password protection record
    let mut encrypted_biff = Vec::new();
    push_biff_record(&mut encrypted_biff, 0x0809, &biff8_bof_payload(0x0005)); // Workbook globals BOF
    push_biff_record(&mut encrypted_biff, 0x002F, &[0x01, 0x00, 0x01, 0x00]); // FilePass (wEncryptionType = 1)
    push_biff_record(&mut encrypted_biff, 0x000A, &[]); // EOF
    let encrypted_xls = wrap_ole2_v3_single_stream("Workbook", &encrypted_biff);
    assert_eq!(read_xls_bytes(&encrypted_xls), Err(XlsError::Encrypted));
}

#[test]
fn read_valid_biff8_multisheet_vietnamese_dates_errors_merges_formulas_and_dense_rows() {
    let xls_bytes = build_comprehensive_biff8_xls();
    assert!(is_ole2_magic(&xls_bytes));

    let (wb, formulas) = read_xls_bytes_with_options(&xls_bytes, &XlsLoadOptions::default())
        .expect("valid synthetic BIFF8 .xls must parse cleanly");

    assert!(!wb.date_system_1904);
    assert_eq!(wb.sheets.len(), 2);

    // Tab 0 is `"Tổng hợp"` (Visible) and Tab 1 is `"Ẩn chi tiết"` (Hidden).
    // Notice `"Ẩn chi tiết"` sorts BEFORE `"Tổng hợp"` in Unicode/BTreeMap order — this proves our
    // reader preserves exact BIFF8 `BoundSheet8` tab order instead of `BTreeMap` alphabetical order!
    assert_eq!(wb.sheets[0].name, "Tổng hợp");
    assert_eq!(wb.sheets[0].visible, SheetVisibility::Visible);
    assert_eq!(wb.sheets[1].name, "Ẩn chi tiết");
    assert_eq!(wb.sheets[1].visible, SheetVisibility::Hidden);
    assert_eq!(wb.active_sheet, wb.sheets[0].id);

    let sh1 = &wb.sheets[0];

    // Row 0 (`A1:C1` merged): `A1` = `"Công ty TNHH Đại Việt — ệộữẳ"`, `D1` = `"0518431563"` (leading zero preserved!)
    assert_eq!(
        wb.strings.get(sh1.get_value_at(0, 0).as_text().unwrap()),
        "Công ty TNHH Đại Việt — ệộữẳ"
    );
    assert_eq!(
        wb.strings.get(sh1.get_value_at(0, 3).as_text().unwrap()),
        "0518431563"
    );
    assert_eq!(sh1.active_merges().len(), 1);
    assert_eq!(
        sh1.active_merges()[0].1,
        VisualRect::normalized(0, 0, 0, 2)
    );

    // Row 1 (`A2:D2` pure numeric row: `100.0`, `200.0`, `300.5`, `42.0` via NUMBER + RK):
    // Must use `DenseNumericRow` fast-path!
    let r1_id = sh1.rows.id_at(1).unwrap();
    assert!(
        sh1.is_row_dense_numeric(r1_id),
        "pure numeric BIFF8 row must use DenseNumericRow fast-path"
    );
    assert_eq!(sh1.get_value_at(1, 0), CellValue::Number(100.0));
    assert_eq!(sh1.get_value_at(1, 1), CellValue::Number(200.0));
    assert_eq!(sh1.get_value_at(1, 2), CellValue::Number(300.5));
    assert_eq!(sh1.get_value_at(1, 3), CellValue::Number(42.0));

    // Row 2: 1900 Date (`A3` = `46381.0` -> `2026-12-25`), Lotus 1-2-3 leap day (`B3` = `60.0` -> `1900-02-29`),
    // and Duration (`C3` = `1.5` -> `36:00:00` with `[h]:mm:ss` style)!
    assert_eq!(sh1.get_value_at(2, 0), CellValue::Number(46_381.0));
    assert_eq!(
        serial_to_ymdhms(46_381.0, false),
        Some((2026, 12, 25, 0, 0, 0))
    );
    let (r2_id, c0_id) = sh1.cell_ids_at(2, 0).unwrap();
    let date_st = wb.styles.get(sh1.get_style(r2_id, c0_id));
    assert_eq!(date_st.num_fmt_id, 14);
    assert_eq!(
        format_excel_value(46_381.0, "dd/mm/yyyy", &NumberCulture::VI_VN_PINNED, false).text,
        "25/12/2026"
    );

    assert_eq!(sh1.get_value_at(2, 1), CellValue::Number(60.0));
    assert_eq!(serial_to_ymdhms(60.0, false), Some((1900, 2, 29, 0, 0, 0)));

    assert_eq!(sh1.get_value_at(2, 2), CellValue::Number(1.5));
    let (_, c2_id) = sh1.cell_ids_at(2, 2).unwrap();
    let dur_st = wb.styles.get(sh1.get_style(r2_id, c2_id));
    assert_eq!(dur_st.num_fmt_id, 46);

    // Row 3: Booleans & CellErrors (`A4`=true, `B4`=false, `C4`=`#DIV/0!`, `D4`=`#REF!`, `E4`=`#N/A`)
    assert_eq!(sh1.get_value_at(3, 0), CellValue::Bool(true));
    assert_eq!(sh1.get_value_at(3, 1), CellValue::Bool(false));
    assert_eq!(sh1.get_value_at(3, 2), CellValue::Error(CellError::Div0));
    assert_eq!(sh1.get_value_at(3, 3), CellValue::Error(CellError::Ref));
    assert_eq!(sh1.get_value_at(3, 4), CellValue::Error(CellError::NA));

    // Row 4: Formula cell (`A5` = `=A2+B2` with cached value `300.0`)
    assert_eq!(sh1.get_value_at(4, 0), CellValue::Number(300.0));
    assert_eq!(formulas.len(), 1);
    assert_eq!(formulas[0].formula, "A2+B2");
    assert!(!formulas[0].needs_recalc);

    // Sheet 2 (`"Ẩn chi tiết"`): single cell placed at non-zero offset `(row=4, col=3)` (`D5` = `777.25`),
    // verifying `range.start()` offset handling when rows 0..3 and cols 0..2 are empty!
    let sh2 = &wb.sheets[1];
    assert_eq!(sh2.get_value_at(0, 0), CellValue::Empty);
    assert_eq!(sh2.get_value_at(4, 3), CellValue::Number(777.25));
}

// ---------------------------------------------------------------------------
// Pure-Rust Minimal OLE2 CFB v3 + BIFF8 Binary Builders for Deterministic Tests
// ---------------------------------------------------------------------------

fn push_biff_record(out: &mut Vec<u8>, rec_type: u16, payload: &[u8]) {
    assert!(payload.len() <= u16::MAX as usize);
    out.extend_from_slice(&rec_type.to_le_bytes());
    out.extend_from_slice(&(payload.len() as u16).to_le_bytes());
    out.extend_from_slice(payload);
}

fn biff8_bof_payload(substream_dt: u16) -> [u8; 16] {
    let mut b = [0u8; 16];
    b[0..2].copy_from_slice(&0x0600u16.to_le_bytes()); // BIFF8 version
    b[2..4].copy_from_slice(&substream_dt.to_le_bytes()); // 0x0005 = Workbook globals, 0x0010 = Worksheet
    b[4..6].copy_from_slice(&0x0DBBu16.to_le_bytes()); // rupBuild
    b[6..8].copy_from_slice(&0x07CCu16.to_le_bytes()); // rupYear (1996)
    b
}

fn push_biff8_short_unicode_str(out: &mut Vec<u8>, s: &str) {
    let units: Vec<u16> = s.encode_utf16().collect();
    assert!(units.len() <= 255);
    out.push(units.len() as u8);
    out.push(0x01); // fHighByte = 1 (UTF-16LE)
    for u in units {
        out.extend_from_slice(&u.to_le_bytes());
    }
}

fn push_biff8_sst_unicode_str(out: &mut Vec<u8>, s: &str) {
    let units: Vec<u16> = s.encode_utf16().collect();
    out.extend_from_slice(&(units.len() as u16).to_le_bytes());
    out.push(0x01); // fHighByte = 1 (UTF-16LE), fRichSt = 0, fExtSt = 0
    for u in units {
        out.extend_from_slice(&u.to_le_bytes());
    }
}

fn make_xf_payload(ifmt: u16) -> [u8; 20] {
    let mut b = [0u8; 20];
    b[0..2].copy_from_slice(&0u16.to_le_bytes()); // ifnt = 0
    b[2..4].copy_from_slice(&ifmt.to_le_bytes()); // ifmt
    b
}

fn build_comprehensive_biff8_xls() -> Vec<u8> {
    // 1. Build Sheet 1 (`"Tổng hợp"`) substream
    let mut sh1 = Vec::new();
    push_biff_record(&mut sh1, 0x0809, &biff8_bof_payload(0x0010));

    // Dimensions (rows 0..5, cols 0..5)
    let mut dim1 = [0u8; 14];
    dim1[0..4].copy_from_slice(&0u32.to_le_bytes());
    dim1[4..8].copy_from_slice(&5u32.to_le_bytes());
    dim1[8..10].copy_from_slice(&0u16.to_le_bytes());
    dim1[10..12].copy_from_slice(&5u16.to_le_bytes());
    push_biff_record(&mut sh1, 0x0200, &dim1);

    // Row 0: `A1` -> SST[0] (`"Công ty TNHH Đại Việt — ệộữẳ"`), `D1` -> SST[1] (`"0518431563"`)
    for (col, sst_idx) in [(0u16, 0u32), (3u16, 1u32)] {
        let mut ls = [0u8; 10];
        ls[0..2].copy_from_slice(&0u16.to_le_bytes()); // row 0
        ls[2..4].copy_from_slice(&col.to_le_bytes());
        ls[4..6].copy_from_slice(&0u16.to_le_bytes()); // ixfe 0 (General)
        ls[6..10].copy_from_slice(&sst_idx.to_le_bytes());
        push_biff_record(&mut sh1, 0x00FD, &ls); // LabelSst
    }

    // Row 1: Pure numeric row (`A2`=100.0, `B2`=200.0, `C2`=300.5 via NUMBER, `D2`=42 via RK)
    for (col, val) in [(0u16, 100.0f64), (1u16, 200.0f64), (2u16, 300.5f64)] {
        let mut num = [0u8; 14];
        num[0..2].copy_from_slice(&1u16.to_le_bytes()); // row 1
        num[2..4].copy_from_slice(&col.to_le_bytes());
        num[4..6].copy_from_slice(&0u16.to_le_bytes()); // ixfe 0 (General)
        num[6..14].copy_from_slice(&val.to_le_bytes());
        push_biff_record(&mut sh1, 0x0203, &num); // Number
    }
    {
        // `D2` = 42 via RK (`0x027E`) integer mode (`(42 << 2) | 0x02`)
        let mut rk = [0u8; 10];
        rk[0..2].copy_from_slice(&1u16.to_le_bytes()); // row 1
        rk[2..4].copy_from_slice(&3u16.to_le_bytes()); // col 3
        rk[4..6].copy_from_slice(&0u16.to_le_bytes()); // ixfe 0
        rk[6..10].copy_from_slice(&((42u32 << 2) | 0x02).to_le_bytes());
        push_biff_record(&mut sh1, 0x027E, &rk);
    }

    // Row 2: Dates & Duration (`A3` = 46381.0 with ixfe=1 [ifmt=14], `B3` = 60.0 with ixfe=1, `C3` = 1.5 with ixfe=2 [ifmt=46])
    for (col, ixfe, val) in [(0u16, 1u16, 46_381.0f64), (1u16, 1u16, 60.0f64), (2u16, 2u16, 1.5f64)] {
        let mut num = [0u8; 14];
        num[0..2].copy_from_slice(&2u16.to_le_bytes()); // row 2
        num[2..4].copy_from_slice(&col.to_le_bytes());
        num[4..6].copy_from_slice(&ixfe.to_le_bytes());
        num[6..14].copy_from_slice(&val.to_le_bytes());
        push_biff_record(&mut sh1, 0x0203, &num);
    }

    // Row 3: Booleans & Errors (`0x0205` BoolErr)
    for (col, byte_val, is_err) in [
        (0u16, 1u8, 0u8),    // true
        (1u16, 0u8, 0u8),    // false
        (2u16, 0x07u8, 1u8), // #DIV/0!
        (3u16, 0x17u8, 1u8), // #REF!
        (4u16, 0x2Au8, 1u8), // #N/A
    ] {
        let mut be = [0u8; 8];
        be[0..2].copy_from_slice(&3u16.to_le_bytes()); // row 3
        be[2..4].copy_from_slice(&col.to_le_bytes());
        be[4..6].copy_from_slice(&0u16.to_le_bytes());
        be[6] = byte_val;
        be[7] = is_err;
        push_biff_record(&mut sh1, 0x0205, &be);
    }

    // Row 4: Formula `A5` = `=A2+B2` (`PtgRef(1, 0, rel)` + `PtgRef(1, 1, rel)` + `PtgAdd`) with cached `300.0`
    {
        let rgce: [u8; 11] = [
            0x44, 0x01, 0x00, 0x00, 0xC0, // PtgRef A2 (row=1, col=0, rowRel|colRel)
            0x44, 0x01, 0x00, 0x01, 0xC0, // PtgRef B2 (row=1, col=1, rowRel|colRel)
            0x03, // PtgAdd
        ];
        let mut fmla = Vec::with_capacity(22 + rgce.len());
        fmla.extend_from_slice(&4u16.to_le_bytes()); // row 4
        fmla.extend_from_slice(&0u16.to_le_bytes()); // col 0
        fmla.extend_from_slice(&0u16.to_le_bytes()); // ixfe 0
        fmla.extend_from_slice(&300.0f64.to_le_bytes()); // cached f64 value (byte[12..14] != 0xFFFF)
        fmla.extend_from_slice(&0u16.to_le_bytes()); // grbit
        fmla.extend_from_slice(&0u32.to_le_bytes()); // chn
        fmla.extend_from_slice(&(rgce.len() as u16).to_le_bytes()); // cce
        fmla.extend_from_slice(&rgce);
        push_biff_record(&mut sh1, 0x0006, &fmla);
    }

    // MergeCells (`0x00E5`): `A1:C1` (`rf=0, rl=0, cf=0, cl=2`)
    {
        let mut mc = [0u8; 10];
        mc[0..2].copy_from_slice(&1u16.to_le_bytes()); // count = 1
        mc[2..4].copy_from_slice(&0u16.to_le_bytes()); // rf = 0
        mc[4..6].copy_from_slice(&0u16.to_le_bytes()); // rl = 0
        mc[6..8].copy_from_slice(&0u16.to_le_bytes()); // cf = 0
        mc[8..10].copy_from_slice(&2u16.to_le_bytes()); // cl = 2
        push_biff_record(&mut sh1, 0x00E5, &mc);
    }

    push_biff_record(&mut sh1, 0x000A, &[]); // Worksheet 1 EOF

    // 2. Build Sheet 2 (`"Ẩn chi tiết"`, Hidden) substream with a single cell at `D5` (row=4, col=3)
    let mut sh2 = Vec::new();
    push_biff_record(&mut sh2, 0x0809, &biff8_bof_payload(0x0010));
    {
        let mut num = [0u8; 14];
        num[0..2].copy_from_slice(&4u16.to_le_bytes()); // row 4
        num[2..4].copy_from_slice(&3u16.to_le_bytes()); // col 3
        num[4..6].copy_from_slice(&0u16.to_le_bytes()); // ixfe 0
        num[6..14].copy_from_slice(&777.25f64.to_le_bytes());
        push_biff_record(&mut sh2, 0x0203, &num);
    }
    push_biff_record(&mut sh2, 0x000A, &[]); // Worksheet 2 EOF

    // 3. Build Workbook Globals substream with exact `BoundSheet8` `lbPlyPos` offsets!
    let build_globals = |sh1_pos: u32, sh2_pos: u32| -> Vec<u8> {
        let mut g = Vec::new();
        push_biff_record(&mut g, 0x0809, &biff8_bof_payload(0x0005)); // Workbook Globals BOF
        push_biff_record(&mut g, 0x0042, &1200u16.to_le_bytes()); // CODEPAGE = 1200 (UTF-16LE)
        push_biff_record(&mut g, 0x0022, &0u16.to_le_bytes()); // DateMode = 0 (1900 date system)

        // XF table:
        // XF[0] -> ifmt = 0 (General)
        // XF[1] -> ifmt = 14 (Built-in Date `dd/mm/yyyy`)
        // XF[2] -> ifmt = 46 (Built-in Duration `[h]:mm:ss`)
        push_biff_record(&mut g, 0x00E0, &make_xf_payload(0));
        push_biff_record(&mut g, 0x00E0, &make_xf_payload(14));
        push_biff_record(&mut g, 0x00E0, &make_xf_payload(46));

        // BoundSheet8 #0: `"Tổng hợp"`, hsState = 0x00 (Visible), dt = 0x00 (Worksheet)
        {
            let mut bs1 = Vec::new();
            bs1.extend_from_slice(&sh1_pos.to_le_bytes());
            bs1.push(0x00); // Visible
            bs1.push(0x00); // WorkSheet
            push_biff8_short_unicode_str(&mut bs1, "Tổng hợp");
            push_biff_record(&mut g, 0x0085, &bs1);
        }
        // BoundSheet8 #1: `"Ẩn chi tiết"`, hsState = 0x01 (Hidden), dt = 0x00 (Worksheet)
        {
            let mut bs2 = Vec::new();
            bs2.extend_from_slice(&sh2_pos.to_le_bytes());
            bs2.push(0x01); // Hidden
            bs2.push(0x00); // WorkSheet
            push_biff8_short_unicode_str(&mut bs2, "Ẩn chi tiết");
            push_biff_record(&mut g, 0x0085, &bs2);
        }

        // SST (`0x00FC`): 2 unique strings
        {
            let mut sst = Vec::new();
            sst.extend_from_slice(&2u32.to_le_bytes()); // cstTotal
            sst.extend_from_slice(&2u32.to_le_bytes()); // cstUnique
            push_biff8_sst_unicode_str(&mut sst, "Công ty TNHH Đại Việt — ệộữẳ");
            push_biff8_sst_unicode_str(&mut sst, "0518431563");
            push_biff_record(&mut g, 0x00FC, &sst);
        }

        push_biff_record(&mut g, 0x000A, &[]); // Globals EOF
        g
    };

    let dummy_globals = build_globals(0, 0);
    let sh1_offset = dummy_globals.len() as u32;
    let sh2_offset = sh1_offset + (sh1.len() as u32);
    let mut workbook_stream = build_globals(sh1_offset, sh2_offset);
    assert_eq!(workbook_stream.len() as u32, sh1_offset);
    workbook_stream.extend_from_slice(&sh1);
    workbook_stream.extend_from_slice(&sh2);

    wrap_ole2_v3_single_stream("Workbook", &workbook_stream)
}

/// Wraps a stream in a strict MS-CFB Version 3 (`512`-byte sectors) Compound File Binary container.
///
/// Pads the stream to `>= 4,096` bytes (`MINI_STREAM_CUTOFF`) so `cfb` reads directly from regular
/// FAT sectors without needing a MiniFAT chain (BIFF8 `EOF 0x000A` terminates record parsing cleanly
/// before trailing zero padding).
fn wrap_ole2_v3_single_stream(stream_name: &str, raw_stream: &[u8]) -> Vec<u8> {
    const SECTOR_SIZE: usize = 512;
    const FREE_SECT: u32 = 0xFFFF_FFFF;
    const END_OF_CHAIN: u32 = 0xFFFF_FFFE;
    const FAT_SECT: u32 = 0xFFFF_FFFD;
    const NO_STREAM: u32 = 0xFFFF_FFFF;

    let stream_len = raw_stream.len().max(4096);
    let num_stream_sectors = stream_len.div_ceil(SECTOR_SIZE);
    assert!(
        2 + num_stream_sectors <= 128,
        "test helper fits within 1 FAT sector (<= 63 KiB stream)"
    );

    let total_file_bytes = (1 + 2 + num_stream_sectors) * SECTOR_SIZE; // Header + FAT(s0) + Dir(s1) + Stream(s2..)
    let mut out = vec![0u8; total_file_bytes];

    // --- 512-byte CFB Header ---
    out[0..8].copy_from_slice(&OLE2_MAGIC);
    out[24..26].copy_from_slice(&0x003Eu16.to_le_bytes()); // Minor version
    out[26..28].copy_from_slice(&0x0003u16.to_le_bytes()); // Major version 3 (512-byte sectors)
    out[28..30].copy_from_slice(&0xFFFEu16.to_le_bytes()); // Little-endian BOM
    out[30..32].copy_from_slice(&9u16.to_le_bytes()); // Sector shift = 9 (512 B)
    out[32..34].copy_from_slice(&6u16.to_le_bytes()); // Mini-sector shift = 6 (64 B)
    out[40..44].copy_from_slice(&0u32.to_le_bytes()); // num_dir_sectors = 0 (mandatory for V3)
    out[44..48].copy_from_slice(&1u32.to_le_bytes()); // num_fat_sectors = 1
    out[48..52].copy_from_slice(&1u32.to_le_bytes()); // first_dir_sector = 1
    out[56..60].copy_from_slice(&4096u32.to_le_bytes()); // mini_stream_cutoff = 4096
    out[60..64].copy_from_slice(&END_OF_CHAIN.to_le_bytes()); // first_minifat_sector
    out[64..68].copy_from_slice(&0u32.to_le_bytes()); // num_minifat_sectors = 0
    out[68..72].copy_from_slice(&END_OF_CHAIN.to_le_bytes()); // first_difat_sector
    out[72..76].copy_from_slice(&0u32.to_le_bytes()); // num_difat_sectors = 0
    out[76..80].copy_from_slice(&0u32.to_le_bytes()); // DIFAT[0] -> sector 0 is FAT
    for i in 1..109usize {
        let off = 76 + i * 4;
        out[off..off + 4].copy_from_slice(&FREE_SECT.to_le_bytes());
    }

    // --- Sector 0 (offset 512): FAT ---
    let fat_base = SECTOR_SIZE;
    for i in 0..128usize {
        let val = if i == 0 {
            FAT_SECT
        } else if i == 1 {
            END_OF_CHAIN // Dir sector 1
        } else if i >= 2 && i < 2 + num_stream_sectors {
            if i + 1 < 2 + num_stream_sectors {
                (i + 1) as u32
            } else {
                END_OF_CHAIN
            }
        } else {
            FREE_SECT
        };
        let off = fat_base + i * 4;
        out[off..off + 4].copy_from_slice(&val.to_le_bytes());
    }

    // --- Sector 1 (offset 1024): Directory (4 × 128-byte entries) ---
    let dir_base = 2 * SECTOR_SIZE;
    write_cfb_dir_entry(
        &mut out[dir_base..dir_base + 128],
        "Root Entry",
        5, // ObjType::Root
        1, // Color::Black
        NO_STREAM,
        NO_STREAM,
        1, // child = entry 1
        END_OF_CHAIN,
        0,
    );
    write_cfb_dir_entry(
        &mut out[dir_base + 128..dir_base + 256],
        stream_name,
        2, // ObjType::Stream
        1, // Color::Black
        NO_STREAM,
        NO_STREAM,
        NO_STREAM,
        2, // start_sector = 2
        stream_len as u64,
    );
    for slot in 2..4usize {
        let e_base = dir_base + slot * 128;
        out[e_base + 68..e_base + 72].copy_from_slice(&NO_STREAM.to_le_bytes());
        out[e_base + 72..e_base + 76].copy_from_slice(&NO_STREAM.to_le_bytes());
        out[e_base + 76..e_base + 80].copy_from_slice(&NO_STREAM.to_le_bytes());
    }

    // --- Sectors 2..: Stream Payload ---
    let data_base = 3 * SECTOR_SIZE;
    out[data_base..data_base + raw_stream.len()].copy_from_slice(raw_stream);

    out
}

#[allow(clippy::too_many_arguments)]
fn write_cfb_dir_entry(
    buf: &mut [u8],
    name: &str,
    obj_type: u8,
    color: u8,
    left: u32,
    right: u32,
    child: u32,
    start_sector: u32,
    stream_len: u64,
) {
    let units: Vec<u16> = name.encode_utf16().collect();
    assert!(units.len() < 32);
    for (i, &u) in units.iter().enumerate() {
        buf[i * 2..i * 2 + 2].copy_from_slice(&u.to_le_bytes());
    }
    let name_bytes_with_null = ((units.len() + 1) * 2) as u16;
    buf[64..66].copy_from_slice(&name_bytes_with_null.to_le_bytes());
    buf[66] = obj_type;
    buf[67] = color;
    buf[68..72].copy_from_slice(&left.to_le_bytes());
    buf[72..76].copy_from_slice(&right.to_le_bytes());
    buf[76..80].copy_from_slice(&child.to_le_bytes());
    buf[116..120].copy_from_slice(&start_sector.to_le_bytes());
    buf[120..128].copy_from_slice(&stream_len.to_le_bytes());
}

#[test]
fn regression_l2_custom_max_cells_options_and_formula_prefix_stripping() {
    let xls_bytes = build_comprehensive_biff8_xls();

    // Custom tight `max_cells` triggers `XlsError::CellLimitExceeded` via `Xls::new_with_options`.
    let tight_opts = XlsLoadOptions {
        force_codepage: None,
        max_cells: 5,
        recalculate_on_load: false,
    };
    assert!(matches!(
        read_xls_bytes_with_options(&xls_bytes, &tight_opts),
        Err(XlsError::CellLimitExceeded { .. })
    ));

    // Custom generous `max_cells` (non-default `5_000_000`) + `recalculate_on_load: true` succeeds cleanly.
    let custom_opts = XlsLoadOptions {
        force_codepage: None,
        max_cells: 5_000_000,
        recalculate_on_load: true,
    };
    let (wb, formulas) = read_xls_bytes_with_options(&xls_bytes, &custom_opts).unwrap();
    assert_eq!(wb.sheets.len(), 2);
    assert_eq!(formulas.len(), 1);
    assert!(formulas[0].needs_recalc);
}

#[test]
fn enforces_workbook_wide_axis_slot_budget_for_xls() {
    let xls_bytes = build_comprehensive_biff8_xls();
    // Sheet 1 (5 rows + 5 cols = 10 slots) + Sheet 2 (5 rows + 4 cols = 9 slots) = 19 slots total.
    // A tight cumulative budget of 12 slots allows Sheet 1 (10) but rejects Sheet 2 (+9 -> 19 > 12).
    let err = rspreadsheet_io_xls::read_xls_bytes_with_axis_budget(
        &xls_bytes,
        &XlsLoadOptions::default(),
        12,
    )
    .expect_err("multi-sheet XLS exceeding cumulative axis slot budget must fail");
    assert!(
        err.to_string().contains("axis allocation budget exceeded"),
        "unexpected axis budget error: {err}"
    );
}
