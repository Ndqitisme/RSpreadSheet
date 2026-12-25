//! Native Rust integration tests for `rspreadsheet-xls-wasm`:
//! - End-to-end BIFF8 `.xls` -> `.xlsx` conversion round-tripped back through `read_xlsx_bytes`
//!   verifying sheets, tab order, visibility, Vietnamese UTF-16LE text, leading zeros, numbers,
//!   booleans, errors, 1900 dates + built-in date styles, merged regions, and formulas.
//! - End-to-end BIFF8 `.xls` -> TSV JSON (`[{"name":"...","tsv":"..."}]`) verifying tab delimiter,
//!   zero UTF-8 BOM, RFC 8259 JSON escaping, and sheet order.
//! - Input validation and rejection of empty, garbage, ZIP/XLSX, oversized, truncated OLE2, and
//!   password-protected (`FilePass` + `EncryptedPackage`) inputs with clear error codes.

use rspreadsheet_io_xls::OLE2_MAGIC;
use rspreadsheet_locale::serial_to_ymdhms;
use rspreadsheet_model::{CellError, CellValue, SheetVisibility, VisualRect};
use rspreadsheet_xls_wasm::{
    MAX_XLS_INPUT_BYTES, XlsWasmError, convert_xls_to_xlsx_native,
    decode_xls_sheets_tsv_json_native, is_ole2_xls_bytes,
};
use rspreadsheet_xlsx::{LoadOptions, ZIP_LOCAL_MAGIC, read_xlsx_bytes};

#[test]
fn convert_valid_biff8_xls_to_xlsx_preserves_workbook_fidelity() {
    let xls_bytes = build_biff8_test_xls();
    assert!(is_ole2_xls_bytes(&xls_bytes));

    let xlsx_bytes = convert_xls_to_xlsx_native(&xls_bytes)
        .expect("valid BIFF8 .xls must convert cleanly to .xlsx");

    assert!(
        xlsx_bytes.starts_with(&ZIP_LOCAL_MAGIC),
        "converted .xlsx must begin with PK\\x03\\x04 ZIP header"
    );

    let (wb, deferred_formulas) = read_xlsx_bytes(&xlsx_bytes, &LoadOptions::default())
        .expect("converted .xlsx must parse cleanly via read_xlsx_bytes");

    assert!(!wb.date_system_1904);
    assert_eq!(wb.sheets.len(), 2);

    // Exact tab order & visibility preserved (NOT alphabetized)
    assert_eq!(wb.sheets[0].name, "Tổng hợp");
    assert_eq!(wb.sheets[0].visible, SheetVisibility::Visible);
    assert_eq!(wb.sheets[1].name, "Ẩn chi tiết");
    assert_eq!(wb.sheets[1].visible, SheetVisibility::Hidden);

    let sh1 = &wb.sheets[0];

    // Row 0: Vietnamese text + leading-zero text + A1:C1 merge
    let a1_sid = sh1.get_value_at(0, 0).as_text().expect("A1 must be text");
    assert_eq!(wb.strings.get(a1_sid), "Công ty TNHH Đại Việt — \"ệộữẳ\"");
    let d1_sid = sh1.get_value_at(0, 3).as_text().expect("D1 must be text");
    assert_eq!(wb.strings.get(d1_sid), "0518431563");
    assert_eq!(sh1.active_merges().len(), 1);
    assert_eq!(
        sh1.active_merges()[0].1,
        VisualRect::normalized(0, 0, 0, 2)
    );

    // Row 1: numeric row (NUMBER + RK)
    assert_eq!(sh1.get_value_at(1, 0), CellValue::Number(100.0));
    assert_eq!(sh1.get_value_at(1, 1), CellValue::Number(200.0));
    assert_eq!(sh1.get_value_at(1, 2), CellValue::Number(300.5));
    assert_eq!(sh1.get_value_at(1, 3), CellValue::Number(42.0));

    // Row 2: 1900 dates + style num_fmt_id
    assert_eq!(sh1.get_value_at(2, 0), CellValue::Number(46_381.0));
    assert_eq!(
        serial_to_ymdhms(46_381.0, false),
        Some((2026, 12, 25, 0, 0, 0))
    );
    let (r2_id, c0_id) = sh1.cell_ids_at(2, 0).expect("A3 ids must exist");
    let date_st = wb.styles.get(sh1.get_style(r2_id, c0_id));
    assert_eq!(date_st.num_fmt_id, 14);
    assert_eq!(sh1.get_value_at(2, 1), CellValue::Number(60.0));

    // Row 3: booleans and errors
    assert_eq!(sh1.get_value_at(3, 0), CellValue::Bool(true));
    assert_eq!(sh1.get_value_at(3, 1), CellValue::Bool(false));
    assert_eq!(sh1.get_value_at(3, 2), CellValue::Error(CellError::Div0));
    assert_eq!(sh1.get_value_at(3, 3), CellValue::Error(CellError::Ref));
    assert_eq!(sh1.get_value_at(3, 4), CellValue::Error(CellError::NA));

    // Row 4: formula + cached value
    assert_eq!(sh1.get_value_at(4, 0), CellValue::Number(300.0));
    assert_eq!(deferred_formulas.len(), 1);
    assert_eq!(deferred_formulas[0].formula, "A2+B2");

    // Sheet 2: non-zero starting offset D5 (row 4, col 3)
    let sh2 = &wb.sheets[1];
    assert_eq!(sh2.get_value_at(0, 0), CellValue::Empty);
    assert_eq!(sh2.get_value_at(4, 3), CellValue::Number(777.25));
}

#[test]
fn decode_valid_biff8_xls_to_sheets_tsv_json() {
    let xls_bytes = build_biff8_test_xls();
    let json = decode_xls_sheets_tsv_json_native(&xls_bytes)
        .expect("valid BIFF8 .xls must decode cleanly to TSV JSON");

    assert!(json.starts_with('[') && json.ends_with(']'));
    assert!(
        !json.contains('\u{FEFF}'),
        "TSV output must not include UTF-8 BOM"
    );
    assert!(json.contains("\"name\":\"Tổng hợp\""));
    assert!(json.contains("\"name\":\"Ẩn chi tiết\""));
    // Embedded double quotes in A1 are CSV-doubled (`""`) and JSON-escaped (`\"\"`), separated by `\t`
    assert!(json.contains("Công ty TNHH Đại Việt"));
    assert!(json.contains("0518431563"));
    assert!(json.contains("100\\t200\\t300.5\\t42"));
    assert!(json.contains("TRUE\\tFALSE\\t#DIV/0!\\t#REF!\\t#N/A"));
    assert!(json.contains("777.25"));
}

#[test]
fn rejects_empty_garbage_zip_corrupted_encrypted_and_oversized_inputs() {
    // 1. Empty input
    let err = convert_xls_to_xlsx_native(b"").expect_err("empty must fail");
    assert_eq!(err, XlsWasmError::EmptyInput);
    assert_eq!(err.code(), "XLS_EMPTY_INPUT");
    assert!(err.to_string().contains("[XLS_EMPTY_INPUT]"));

    let err_tsv = decode_xls_sheets_tsv_json_native(b"").expect_err("empty tsv must fail");
    assert_eq!(err_tsv, XlsWasmError::EmptyInput);

    // 2. Garbage / plain text
    let err = convert_xls_to_xlsx_native(b"not an ole2 file").expect_err("garbage must fail");
    assert!(matches!(err, XlsWasmError::NotOle2 { is_zip: false, .. }));
    assert_eq!(err.code(), "XLS_NOT_OLE2");

    // 3. ZIP / .xlsx passed as .xls
    let err = convert_xls_to_xlsx_native(b"PK\x03\x04dummy_xlsx").expect_err("zip must fail");
    assert!(matches!(err, XlsWasmError::NotOle2 { is_zip: true, .. }));
    assert_eq!(err.code(), "XLS_NOT_OLE2");

    // 4. Truncated OLE2 container
    let mut truncated = OLE2_MAGIC.to_vec();
    truncated.extend_from_slice(&[0u8; 32]);
    let err = convert_xls_to_xlsx_native(&truncated).expect_err("truncated ole2 must fail");
    assert!(matches!(err, XlsWasmError::Corrupted(_)));
    assert_eq!(err.code(), "XLS_CORRUPTED");

    // 5. BIFF8 FilePass encrypted workbook
    let mut enc_biff = Vec::new();
    push_biff_record(&mut enc_biff, 0x0809, &biff8_bof_payload(0x0005));
    push_biff_record(&mut enc_biff, 0x002F, &[0x01, 0x00, 0x01, 0x00]);
    push_biff_record(&mut enc_biff, 0x000A, &[]);
    let enc_xls = wrap_ole2_v3_single_stream("Workbook", &enc_biff);
    let err = convert_xls_to_xlsx_native(&enc_xls).expect_err("FilePass must fail");
    assert_eq!(err, XlsWasmError::Encrypted);
    assert_eq!(err.code(), "XLS_ENCRYPTED");

    // 6. OLE2 EncryptedPackage
    let enc_pkg = wrap_ole2_v3_single_stream("EncryptedPackage", &[0x55; 4096]);
    let err = decode_xls_sheets_tsv_json_native(&enc_pkg).expect_err("EncryptedPackage must fail");
    assert_eq!(err, XlsWasmError::Encrypted);

    // 7. Oversized buffer guard
    let oversized = vec![0u8; MAX_XLS_INPUT_BYTES + 1];
    let err = convert_xls_to_xlsx_native(&oversized).expect_err("oversized must fail");
    assert_eq!(
        err,
        XlsWasmError::InputTooLarge {
            size: MAX_XLS_INPUT_BYTES + 1,
            max: MAX_XLS_INPUT_BYTES,
        }
    );
    assert_eq!(err.code(), "XLS_INPUT_TOO_LARGE");
}

// ---------------------------------------------------------------------------
// Deterministic Pure-Rust OLE2 CFB v3 + BIFF8 Fixture Builder
// ---------------------------------------------------------------------------

fn push_biff_record(out: &mut Vec<u8>, rec_type: u16, payload: &[u8]) {
    assert!(payload.len() <= u16::MAX as usize);
    out.extend_from_slice(&rec_type.to_le_bytes());
    out.extend_from_slice(&(payload.len() as u16).to_le_bytes());
    out.extend_from_slice(payload);
}

fn biff8_bof_payload(substream_dt: u16) -> [u8; 16] {
    let mut b = [0u8; 16];
    b[0..2].copy_from_slice(&0x0600u16.to_le_bytes());
    b[2..4].copy_from_slice(&substream_dt.to_le_bytes());
    b[4..6].copy_from_slice(&0x0DBBu16.to_le_bytes());
    b[6..8].copy_from_slice(&0x07CCu16.to_le_bytes());
    b
}

fn push_biff8_short_unicode_str(out: &mut Vec<u8>, s: &str) {
    let units: Vec<u16> = s.encode_utf16().collect();
    assert!(units.len() <= 255);
    out.push(units.len() as u8);
    out.push(0x01);
    for u in units {
        out.extend_from_slice(&u.to_le_bytes());
    }
}

fn push_biff8_sst_unicode_str(out: &mut Vec<u8>, s: &str) {
    let units: Vec<u16> = s.encode_utf16().collect();
    out.extend_from_slice(&(units.len() as u16).to_le_bytes());
    out.push(0x01);
    for u in units {
        out.extend_from_slice(&u.to_le_bytes());
    }
}

fn make_xf_payload(ifmt: u16) -> [u8; 20] {
    let mut b = [0u8; 20];
    b[0..2].copy_from_slice(&0u16.to_le_bytes());
    b[2..4].copy_from_slice(&ifmt.to_le_bytes());
    b
}

fn build_biff8_test_xls() -> Vec<u8> {
    let mut sh1 = Vec::new();
    push_biff_record(&mut sh1, 0x0809, &biff8_bof_payload(0x0010));

    let mut dim1 = [0u8; 14];
    dim1[4..8].copy_from_slice(&5u32.to_le_bytes());
    dim1[10..12].copy_from_slice(&5u16.to_le_bytes());
    push_biff_record(&mut sh1, 0x0200, &dim1);

    for (col, sst_idx) in [(0u16, 0u32), (3u16, 1u32)] {
        let mut ls = [0u8; 10];
        ls[2..4].copy_from_slice(&col.to_le_bytes());
        ls[6..10].copy_from_slice(&sst_idx.to_le_bytes());
        push_biff_record(&mut sh1, 0x00FD, &ls);
    }

    for (col, val) in [(0u16, 100.0f64), (1u16, 200.0f64), (2u16, 300.5f64)] {
        let mut num = [0u8; 14];
        num[0..2].copy_from_slice(&1u16.to_le_bytes());
        num[2..4].copy_from_slice(&col.to_le_bytes());
        num[6..14].copy_from_slice(&val.to_le_bytes());
        push_biff_record(&mut sh1, 0x0203, &num);
    }
    {
        let mut rk = [0u8; 10];
        rk[0..2].copy_from_slice(&1u16.to_le_bytes());
        rk[2..4].copy_from_slice(&3u16.to_le_bytes());
        rk[6..10].copy_from_slice(&((42u32 << 2) | 0x02).to_le_bytes());
        push_biff_record(&mut sh1, 0x027E, &rk);
    }

    for (col, ixfe, val) in [(0u16, 1u16, 46_381.0f64), (1u16, 1u16, 60.0f64)] {
        let mut num = [0u8; 14];
        num[0..2].copy_from_slice(&2u16.to_le_bytes());
        num[2..4].copy_from_slice(&col.to_le_bytes());
        num[4..6].copy_from_slice(&ixfe.to_le_bytes());
        num[6..14].copy_from_slice(&val.to_le_bytes());
        push_biff_record(&mut sh1, 0x0203, &num);
    }

    for (col, byte_val, is_err) in [
        (0u16, 1u8, 0u8),
        (1u16, 0u8, 0u8),
        (2u16, 0x07u8, 1u8),
        (3u16, 0x17u8, 1u8),
        (4u16, 0x2Au8, 1u8),
    ] {
        let mut be = [0u8; 8];
        be[0..2].copy_from_slice(&3u16.to_le_bytes());
        be[2..4].copy_from_slice(&col.to_le_bytes());
        be[6] = byte_val;
        be[7] = is_err;
        push_biff_record(&mut sh1, 0x0205, &be);
    }

    {
        let rgce: [u8; 11] = [
            0x44, 0x01, 0x00, 0x00, 0xC0, // PtgRef A2
            0x44, 0x01, 0x00, 0x01, 0xC0, // PtgRef B2
            0x03, // PtgAdd
        ];
        let mut fmla = Vec::with_capacity(22 + rgce.len());
        fmla.extend_from_slice(&4u16.to_le_bytes());
        fmla.extend_from_slice(&0u16.to_le_bytes());
        fmla.extend_from_slice(&0u16.to_le_bytes());
        fmla.extend_from_slice(&300.0f64.to_le_bytes());
        fmla.extend_from_slice(&0u16.to_le_bytes());
        fmla.extend_from_slice(&0u32.to_le_bytes());
        fmla.extend_from_slice(&(rgce.len() as u16).to_le_bytes());
        fmla.extend_from_slice(&rgce);
        push_biff_record(&mut sh1, 0x0006, &fmla);
    }

    {
        let mut mc = [0u8; 10];
        mc[0..2].copy_from_slice(&1u16.to_le_bytes());
        mc[8..10].copy_from_slice(&2u16.to_le_bytes());
        push_biff_record(&mut sh1, 0x00E5, &mc);
    }
    push_biff_record(&mut sh1, 0x000A, &[]);

    let mut sh2 = Vec::new();
    push_biff_record(&mut sh2, 0x0809, &biff8_bof_payload(0x0010));
    {
        let mut num = [0u8; 14];
        num[0..2].copy_from_slice(&4u16.to_le_bytes());
        num[2..4].copy_from_slice(&3u16.to_le_bytes());
        num[6..14].copy_from_slice(&777.25f64.to_le_bytes());
        push_biff_record(&mut sh2, 0x0203, &num);
    }
    push_biff_record(&mut sh2, 0x000A, &[]);

    let build_globals = |sh1_pos: u32, sh2_pos: u32| -> Vec<u8> {
        let mut g = Vec::new();
        push_biff_record(&mut g, 0x0809, &biff8_bof_payload(0x0005));
        push_biff_record(&mut g, 0x0042, &1200u16.to_le_bytes());
        push_biff_record(&mut g, 0x0022, &0u16.to_le_bytes());
        push_biff_record(&mut g, 0x00E0, &make_xf_payload(0));
        push_biff_record(&mut g, 0x00E0, &make_xf_payload(14));

        {
            let mut bs1 = Vec::new();
            bs1.extend_from_slice(&sh1_pos.to_le_bytes());
            bs1.push(0x00);
            bs1.push(0x00);
            push_biff8_short_unicode_str(&mut bs1, "Tổng hợp");
            push_biff_record(&mut g, 0x0085, &bs1);
        }
        {
            let mut bs2 = Vec::new();
            bs2.extend_from_slice(&sh2_pos.to_le_bytes());
            bs2.push(0x01);
            bs2.push(0x00);
            push_biff8_short_unicode_str(&mut bs2, "Ẩn chi tiết");
            push_biff_record(&mut g, 0x0085, &bs2);
        }
        {
            let mut sst = Vec::new();
            sst.extend_from_slice(&2u32.to_le_bytes());
            sst.extend_from_slice(&2u32.to_le_bytes());
            push_biff8_sst_unicode_str(&mut sst, "Công ty TNHH Đại Việt — \"ệộữẳ\"");
            push_biff8_sst_unicode_str(&mut sst, "0518431563");
            push_biff_record(&mut g, 0x00FC, &sst);
        }
        push_biff_record(&mut g, 0x000A, &[]);
        g
    };

    let dummy = build_globals(0, 0);
    let sh1_off = dummy.len() as u32;
    let sh2_off = sh1_off + (sh1.len() as u32);
    let mut wb_stream = build_globals(sh1_off, sh2_off);
    wb_stream.extend_from_slice(&sh1);
    wb_stream.extend_from_slice(&sh2);

    wrap_ole2_v3_single_stream("Workbook", &wb_stream)
}

fn wrap_ole2_v3_single_stream(stream_name: &str, raw_stream: &[u8]) -> Vec<u8> {
    const SECTOR_SIZE: usize = 512;
    const FREE_SECT: u32 = 0xFFFF_FFFF;
    const END_OF_CHAIN: u32 = 0xFFFF_FFFE;
    const FAT_SECT: u32 = 0xFFFF_FFFD;
    const NO_STREAM: u32 = 0xFFFF_FFFF;

    let stream_len = raw_stream.len().max(4096);
    let num_stream_sectors = stream_len.div_ceil(SECTOR_SIZE);
    let total_file_bytes = (1 + 2 + num_stream_sectors) * SECTOR_SIZE;
    let mut out = vec![0u8; total_file_bytes];

    out[0..8].copy_from_slice(&OLE2_MAGIC);
    out[24..26].copy_from_slice(&0x003Eu16.to_le_bytes());
    out[26..28].copy_from_slice(&0x0003u16.to_le_bytes());
    out[28..30].copy_from_slice(&0xFFFEu16.to_le_bytes());
    out[30..32].copy_from_slice(&9u16.to_le_bytes());
    out[32..34].copy_from_slice(&6u16.to_le_bytes());
    out[40..44].copy_from_slice(&0u32.to_le_bytes());
    out[44..48].copy_from_slice(&1u32.to_le_bytes());
    out[48..52].copy_from_slice(&1u32.to_le_bytes());
    out[56..60].copy_from_slice(&4096u32.to_le_bytes());
    out[60..64].copy_from_slice(&END_OF_CHAIN.to_le_bytes());
    out[64..68].copy_from_slice(&0u32.to_le_bytes());
    out[68..72].copy_from_slice(&END_OF_CHAIN.to_le_bytes());
    out[72..76].copy_from_slice(&0u32.to_le_bytes());
    out[76..80].copy_from_slice(&0u32.to_le_bytes());
    for i in 1..109usize {
        let off = 76 + i * 4;
        out[off..off + 4].copy_from_slice(&FREE_SECT.to_le_bytes());
    }

    let fat_base = SECTOR_SIZE;
    for i in 0..128usize {
        let val = if i == 0 {
            FAT_SECT
        } else if i == 1 {
            END_OF_CHAIN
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

    let dir_base = 2 * SECTOR_SIZE;
    write_cfb_dir_entry(
        &mut out[dir_base..dir_base + 128],
        "Root Entry",
        5,
        1,
        NO_STREAM,
        NO_STREAM,
        1,
        END_OF_CHAIN,
        0,
    );
    write_cfb_dir_entry(
        &mut out[dir_base + 128..dir_base + 256],
        stream_name,
        2,
        1,
        NO_STREAM,
        NO_STREAM,
        NO_STREAM,
        2,
        stream_len as u64,
    );
    for slot in 2..4usize {
        let e_base = dir_base + slot * 128;
        out[e_base + 68..e_base + 72].copy_from_slice(&NO_STREAM.to_le_bytes());
        out[e_base + 72..e_base + 76].copy_from_slice(&NO_STREAM.to_le_bytes());
        out[e_base + 76..e_base + 80].copy_from_slice(&NO_STREAM.to_le_bytes());
    }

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
