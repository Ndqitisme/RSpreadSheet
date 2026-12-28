//! Loop 5 RED-FIRST regression tests for `L5-1`:
//! Legacy `.xls` (BIFF8) -> `.xlsx` conversion must sanitize `calamine` `defined_names()` and
//! `worksheet_formula()` outputs so built-in 1-byte codes (`0x0D` `_FilterDatabase`, `0x06`
//! `Print_Area`, `0x07` `Print_Titles`), unsupported `ptg` diagnostics (`"Unsupported ptg: 1f"`,
//! `"empty rgce"`), deleted/external `#REF!$A$1`, unquoted space/diacritic sheet names
//! (`Đơn Hàng!$A$1:$A$2`), and unsupported cell formulas (`"Unrecognised formula for cell ..."`)
//! never emit corrupt XML or trigger Excel File Repair.

use rspreadsheet_io_xls::{OLE2_MAGIC, read_xls_bytes};
use rspreadsheet_model::CellValue;
use rspreadsheet_xls_wasm::convert_xls_to_xlsx_native;
use rspreadsheet_xlsx::{LoadOptions, OpcArchive, read_xlsx_bytes};

#[test]
fn l5_1_biff8_defined_names_and_unrecognised_cell_formulas_convert_to_clean_xlsx() {
    let xls_bytes = build_l5_1_biff8_xls();

    let (_, raw_formulas) = read_xls_bytes(&xls_bytes).expect("BIFF8 .xls must load");
    // Only the valid cell formula (`SUM(MyRange)`) may be attached; the unsupported cell `ptg`
    // (`"Unrecognised formula for cell ..."`) MUST be rejected so its cached value `999.5` survives!
    for df in &raw_formulas {
        assert!(
            !df.formula.starts_with("Unrecognised formula for cell"),
            "L5-1: bogus calamine diagnostic must never be attached as cell formula: {}",
            df.formula
        );
    }

    let xlsx_bytes =
        convert_xls_to_xlsx_native(&xls_bytes).expect("BIFF8 .xls must convert to .xlsx");
    let archive = OpcArchive::read(&xlsx_bytes).expect("valid OPC ZIP");
    let workbook_xml =
        std::str::from_utf8(archive.get("xl/workbook.xml").expect("xl/workbook.xml")).unwrap();
    let sheet1_xml = std::str::from_utf8(
        archive
            .get("xl/worksheets/sheet1.xml")
            .expect("xl/worksheets/sheet1.xml"),
    )
    .unwrap();

    // 1. AutoFilter built-in `0x0D` (`\r`) must NEVER emit `name="&#13;"` or control chars
    assert!(
        !workbook_xml.contains("&#13;") && !workbook_xml.contains("&#xD;"),
        "L5-1(1): xl/workbook.xml must not contain &#13; _FilterDatabase name: {workbook_xml}"
    );
    // 2. Built-in `0x06` (`Print_Area`) must NEVER strip to `name=""` (either mapped to
    //    `_xlnm.Print_Area` with `localSheetId="0"` or dropped cleanly)
    assert!(
        !workbook_xml.contains("name=\"\""),
        "L5-1(2): xl/workbook.xml must never emit empty <definedName name=\"\">: {workbook_xml}"
    );
    assert!(
        workbook_xml.contains("name=\"_xlnm.Print_Area\"")
            && workbook_xml.contains("localSheetId=\"0\""),
        "L5-1(2): valid BIFF8 Print_Area should map to _xlnm.Print_Area with localSheetId=\"0\": {workbook_xml}"
    );
    // 3. Constant/unsupported defined names (`"Unsupported ptg: 1f"`, `"empty rgce"`, `#REF!$A$1`)
    //    must NEVER be emitted into `<definedName>`
    assert!(
        !workbook_xml.contains("Unsupported ptg")
            && !workbook_xml.contains("empty rgce")
            && !workbook_xml.contains("#REF!$"),
        "L5-1(3): corrupt calamine definedName diagnostics must be dropped: {workbook_xml}"
    );
    // 4. Space/Vietnamese sheet name in `MyRange` (`Đơn Hàng!$A$1:$A$2`) MUST be single-quoted
    //    (`'Đơn Hàng'!$A$1:$A$2`, XML-escaped as `&apos;Đơn Hàng&apos;!$A$1:$A$2`) so `=SUM(MyRange)`
    //    evaluates to `30` instead of `#NAME?`!
    assert!(
        workbook_xml.contains("&apos;Đơn Hàng&apos;!$A$1:$A$2")
            || workbook_xml.contains("'Đơn Hàng'!$A$1:$A$2"),
        "L5-1(4): sheet name with spaces/diacritics must be single-quoted in <definedName>: {workbook_xml}"
    );
    // 5. Unsupported cell formula (`0x29` `PtgMemFunc`) must NOT emit `<f>Unrecognised formula...`
    //    and must preserve its cached BIFF8 numeric value `999.5`!
    assert!(
        !sheet1_xml.contains("Unrecognised formula"),
        "L5-1(4b): worksheet XML must never contain Unrecognised formula diagnostic: {sheet1_xml}"
    );

    let (reloaded, _) =
        read_xlsx_bytes(&xlsx_bytes, &LoadOptions::default()).expect("round-trip read_xlsx_bytes");
    let my_range = reloaded
        .defined_names
        .iter()
        .find(|dn| dn.name == "MyRange")
        .expect("MyRange defined name must survive");
    assert_eq!(my_range.formula, "'Đơn Hàng'!$A$1:$A$2");
    assert!(
        reloaded.sheets[0].page_setup.print_area.is_some(),
        "mapped _xlnm.Print_Area must populate reloaded sheet[0].page_setup.print_area"
    );
    assert_eq!(
        reloaded.sheets[0].get_value_at(3, 0),
        CellValue::Number(999.5),
        "cached BIFF8 cell value must survive when cell formula ptg is unsupported"
    );
}

// ---------------------------------------------------------------------------
// Synthetic BIFF8 Builder Reproducing All 5 `L5-1` `calamine` Failure Cases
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

fn push_biff8_lbl(out: &mut Vec<u8>, builtin: bool, itab_1based: u16, name: &[u8], rgce: &[u8]) {
    let mut p = Vec::with_capacity(15 + name.len() + rgce.len());
    let grbit: u16 = if builtin { 0x0020 } else { 0x0000 };
    p.extend_from_slice(&grbit.to_le_bytes());
    p.push(0); // chKey
    p.push(name.len() as u8); // cch
    p.extend_from_slice(&(rgce.len() as u16).to_le_bytes()); // cce
    p.extend_from_slice(&0u16.to_le_bytes()); // ixals
    p.extend_from_slice(&itab_1based.to_le_bytes()); // itab
    p.extend_from_slice(&[0, 0, 0, 0]); // custom menu/desc/help/status lengths
    p.push(0x00); // compressed 8-bit chars
    p.extend_from_slice(name);
    p.extend_from_slice(rgce);
    push_biff_record(out, 0x0018, &p);
}

fn ptg_area_3d(ixti: u16, r1: u16, r2: u16, c1: u16, c2: u16) -> [u8; 11] {
    let mut b = [0u8; 11];
    b[0] = 0x3B; // PtgArea3d
    b[1..3].copy_from_slice(&ixti.to_le_bytes());
    b[3..5].copy_from_slice(&r1.to_le_bytes());
    b[5..7].copy_from_slice(&r2.to_le_bytes());
    b[7..9].copy_from_slice(&c1.to_le_bytes()); // bit 14/15 = 0 -> $col$row absolute
    b[9..11].copy_from_slice(&c2.to_le_bytes());
    b
}

fn build_l5_1_biff8_xls() -> Vec<u8> {
    let mut sh1 = Vec::new();
    push_biff_record(&mut sh1, 0x0809, &biff8_bof_payload(0x0010));
    let mut dim = [0u8; 14];
    dim[4..8].copy_from_slice(&5u32.to_le_bytes());
    dim[10..12].copy_from_slice(&3u16.to_le_bytes());
    push_biff_record(&mut sh1, 0x0200, &dim);

    // A1 = 10.0, A2 = 20.0
    for (row, val) in [(0u16, 10.0f64), (1u16, 20.0f64)] {
        let mut num = [0u8; 14];
        num[0..2].copy_from_slice(&row.to_le_bytes());
        num[6..14].copy_from_slice(&val.to_le_bytes());
        push_biff_record(&mut sh1, 0x0203, &num);
    }

    // A3 (row=2, col=0): valid formula `=A1+A2` (cached 30.0)
    {
        let rgce: [u8; 11] = [
            0x44, 0x00, 0x00, 0x00, 0x00, // PtgRef $A$1
            0x44, 0x01, 0x00, 0x00, 0x00, // PtgRef $A$2
            0x03, // PtgAdd
        ];
        let mut fmla = Vec::with_capacity(22 + rgce.len());
        fmla.extend_from_slice(&2u16.to_le_bytes());
        fmla.extend_from_slice(&0u16.to_le_bytes());
        fmla.extend_from_slice(&0u16.to_le_bytes());
        fmla.extend_from_slice(&30.0f64.to_le_bytes());
        fmla.extend_from_slice(&0u16.to_le_bytes());
        fmla.extend_from_slice(&0u32.to_le_bytes());
        fmla.extend_from_slice(&(rgce.len() as u16).to_le_bytes());
        fmla.extend_from_slice(&rgce);
        push_biff_record(&mut sh1, 0x0006, &fmla);
    }

    // A4 (row=3, col=0): unsupported formula token `0x29` (`PtgMemFunc`) with cached `999.5`
    // -> calamine returns `Ok("Unrecognised formula for cell (3, 0): ...")`!
    {
        let rgce: [u8; 3] = [0x29, 0x00, 0x00];
        let mut fmla = Vec::with_capacity(22 + rgce.len());
        fmla.extend_from_slice(&3u16.to_le_bytes());
        fmla.extend_from_slice(&0u16.to_le_bytes());
        fmla.extend_from_slice(&0u16.to_le_bytes());
        fmla.extend_from_slice(&999.5f64.to_le_bytes());
        fmla.extend_from_slice(&0u16.to_le_bytes());
        fmla.extend_from_slice(&0u32.to_le_bytes());
        fmla.extend_from_slice(&(rgce.len() as u16).to_le_bytes());
        fmla.extend_from_slice(&rgce);
        push_biff_record(&mut sh1, 0x0006, &fmla);
    }
    push_biff_record(&mut sh1, 0x000A, &[]);

    let build_globals = |sh1_pos: u32| -> Vec<u8> {
        let mut g = Vec::new();
        push_biff_record(&mut g, 0x0809, &biff8_bof_payload(0x0005));
        push_biff_record(&mut g, 0x0042, &1200u16.to_le_bytes());
        let mut xf = [0u8; 20];
        xf[0..2].copy_from_slice(&0u16.to_le_bytes());
        push_biff_record(&mut g, 0x00E0, &xf);

        // Sheet 0: `"Đơn Hàng"` (contains space + Vietnamese diacritics!)
        {
            let mut bs = Vec::new();
            bs.extend_from_slice(&sh1_pos.to_le_bytes());
            bs.push(0x00);
            bs.push(0x00);
            push_biff8_short_unicode_str(&mut bs, "Đơn Hàng");
            push_biff_record(&mut g, 0x0085, &bs);
        }

        // Internal SUPBOOK (`0x01AE`): 1 sheet, self-ref `[0x01, 0x04]`
        push_biff_record(&mut g, 0x01AE, &[0x01, 0x00, 0x01, 0x04]);
        // EXTERNSHEET (`0x0017`):
        //   ixti 0 -> [supbook=0, first=0, last=0] (`Đơn Hàng`)
        //   ixti 1 -> [supbook=0, first=0xFFFE, last=0xFFFE] (`#REF`)
        let mut ext = Vec::new();
        ext.extend_from_slice(&2u16.to_le_bytes());
        ext.extend_from_slice(&0u16.to_le_bytes());
        ext.extend_from_slice(&0u16.to_le_bytes());
        ext.extend_from_slice(&0u16.to_le_bytes());
        ext.extend_from_slice(&0u16.to_le_bytes());
        ext.extend_from_slice(&0xFFFEu16.to_le_bytes());
        ext.extend_from_slice(&0xFFFEu16.to_le_bytes());
        push_biff_record(&mut g, 0x0017, &ext);

        // 1. Built-in `0x0D` (`_FilterDatabase` -> `\r`) on `Đơn Hàng!$A$1:$B$2`
        push_biff8_lbl(&mut g, true, 1, &[0x0D], &ptg_area_3d(0, 0, 1, 0, 1));
        // 2. Built-in `0x06` (`Print_Area` -> `\x06`) on `Đơn Hàng!$A$1:$B$2`
        push_biff8_lbl(&mut g, true, 1, &[0x06], &ptg_area_3d(0, 0, 1, 0, 1));
        // 3a. Constant `TaxRate = 0.1` (`PtgNum` `0x1F`) -> `"Unsupported ptg: 1f"`
        let mut ptg_num = vec![0x1Fu8];
        ptg_num.extend_from_slice(&0.1f64.to_le_bytes());
        push_biff8_lbl(&mut g, false, 0, b"TaxRate", &ptg_num);
        // 3b. Empty `rgce` -> `"empty rgce"`
        push_biff8_lbl(&mut g, false, 0, b"EmptyName", &[]);
        // 3c. Deleted sheet `ixti = 1` -> `"#REF!$A$1:$A$2"`
        push_biff8_lbl(&mut g, false, 0, b"BrokenRef", &ptg_area_3d(1, 0, 1, 0, 0));
        // 4. Valid user range `MyRange` on space-sheet `Đơn Hàng!$A$1:$A$2` (calamine omits quotes!)
        push_biff8_lbl(&mut g, false, 0, b"MyRange", &ptg_area_3d(0, 0, 1, 0, 0));

        push_biff_record(&mut g, 0x000A, &[]);
        g
    };

    let dummy = build_globals(0);
    let mut wb_stream = build_globals(dummy.len() as u32);
    wb_stream.extend_from_slice(&sh1);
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
    out[44..48].copy_from_slice(&1u32.to_le_bytes());
    out[48..52].copy_from_slice(&1u32.to_le_bytes());
    out[56..60].copy_from_slice(&4096u32.to_le_bytes());
    out[60..64].copy_from_slice(&END_OF_CHAIN.to_le_bytes());
    out[68..72].copy_from_slice(&END_OF_CHAIN.to_le_bytes());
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
    let write_dir = |buf: &mut [u8], name: &str, obj_type: u8, child: u32, start: u32, len: u64| {
        let units: Vec<u16> = name.encode_utf16().collect();
        for (i, &u) in units.iter().enumerate() {
            buf[i * 2..i * 2 + 2].copy_from_slice(&u.to_le_bytes());
        }
        buf[64..66].copy_from_slice(&(((units.len() + 1) * 2) as u16).to_le_bytes());
        buf[66] = obj_type;
        buf[67] = 1;
        buf[68..72].copy_from_slice(&NO_STREAM.to_le_bytes());
        buf[72..76].copy_from_slice(&NO_STREAM.to_le_bytes());
        buf[76..80].copy_from_slice(&child.to_le_bytes());
        buf[116..120].copy_from_slice(&start.to_le_bytes());
        buf[120..128].copy_from_slice(&len.to_le_bytes());
    };
    write_dir(
        &mut out[dir_base..dir_base + 128],
        "Root Entry",
        5,
        1,
        END_OF_CHAIN,
        0,
    );
    write_dir(
        &mut out[dir_base + 128..dir_base + 256],
        stream_name,
        2,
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
