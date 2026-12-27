//! Regression tests for Bug 5: split buffered (256 MiB) vs streamed XML decompression budgets.

use std::io::Write;

use rspreadsheet_model::CellValue;
use rspreadsheet_xlsx::{
    DEFAULT_MAX_STREAMED_UNCOMPRESSED_BYTES, DEFAULT_MAX_UNCOMPRESSED_BYTES, IoError, LoadOptions,
    OpcError, OpcWriter, XlsxLoadPhase, XlsxStreamLoader, ZipCompression, inspect_xlsx_metadata,
    inspect_xlsx_metadata_with_options, read_xlsx_bytes,
};

fn make_varied_chunk(seed: &mut u64, len: usize) -> String {
    let mut out = String::with_capacity(len);
    let alphabet = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_-";
    while out.len() < len {
        *seed = seed
            .wrapping_mul(6364136223846793005)
            .wrapping_add(1442695040888963407);
        let mut x = *seed;
        for _ in 0..8 {
            if out.len() >= len {
                break;
            }
            let ch = alphabet[(x & 63) as usize] as char;
            out.push(ch);
            x >>= 6;
        }
    }
    out
}

fn add_minimal_xlsx_parts(opc: &mut OpcWriter, include_sst: bool) {
    let sst_override = if include_sst {
        r#"<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>"#
    } else {
        ""
    };
    let ct = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  {sst_override}
</Types>"#
    );
    opc.add_auto("[Content_Types].xml", ct.as_bytes()).unwrap();
    opc.add_auto(
        "_rels/.rels",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
    )
    .unwrap();
    opc.add_auto(
        "xl/workbook.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="LargeSheet" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#,
    )
    .unwrap();
    let sst_rel = if include_sst {
        r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>"#
    } else {
        ""
    };
    let rels = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  {sst_rel}
</Relationships>"#
    );
    opc.add_auto("xl/_rels/workbook.xml.rels", rels.as_bytes())
        .unwrap();
}

/// Builds a valid `.xlsx` archive whose `xl/worksheets/sheet1.xml` exceeds `target_sheet_xml_bytes`.
fn build_large_streamed_sheet_xlsx(
    target_sheet_xml_bytes: usize,
    compression: ZipCompression,
) -> Vec<u8> {
    let mut opc = OpcWriter::with_deflate_level(1);
    add_minimal_xlsx_parts(&mut opc, false);

    let mut sheet_w = opc
        .begin_stream_entry("xl/worksheets/sheet1.xml", compression)
        .unwrap();
    sheet_w
        .write_all(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#,
        )
        .unwrap();

    let mut written: usize = 0;
    let mut row_idx: u32 = 1;
    let mut seed: u64 = 0x9E37_79B9_7F4A_7C15;
    let chunk_size = 64 * 1024;
    let pool: Vec<String> = (0..16)
        .map(|_| make_varied_chunk(&mut seed, chunk_size))
        .collect();

    while written < target_sheet_xml_bytes {
        let block = &pool[(row_idx as usize) % pool.len()];
        let prefix = format!(
            r#"<row r="{row_idx}"><c r="A{row_idx}"><v>{row_idx}</v></c></row><!--{row_idx:08x}:"#
        );
        let suffix = "-->";
        sheet_w.write_all(prefix.as_bytes()).unwrap();
        sheet_w.write_all(block.as_bytes()).unwrap();
        sheet_w.write_all(suffix.as_bytes()).unwrap();
        written += prefix.len() + block.len() + suffix.len();
        row_idx += 1;
    }

    let final_row = format!(
        r#"<row r="{row_idx}"><c r="A{row_idx}"><v>999999</v></c></row></sheetData></worksheet>"#
    );
    sheet_w.write_all(final_row.as_bytes()).unwrap();
    sheet_w.finish().unwrap();

    opc.finish()
}

#[test]
fn bug5_streamed_worksheet_exceeding_256mib_opens_in_inspect_and_read() {
    // Streamed cap must stay safely below i32::MAX (2 GiB - 1) for wasm32 linear-memory safety.
    const {
        assert!(
            DEFAULT_MAX_STREAMED_UNCOMPRESSED_BYTES > DEFAULT_MAX_UNCOMPRESSED_BYTES,
            "streamed budget must exceed 256 MiB buffered budget"
        );
        assert!(
            DEFAULT_MAX_STREAMED_UNCOMPRESSED_BYTES < i32::MAX as usize,
            "streamed budget must fit within signed 32-bit limits on wasm32"
        );
    }

    // 264 MiB > DEFAULT_MAX_UNCOMPRESSED_BYTES (256 MiB = 268,435,456 bytes).
    // Uses Stored so debug test runs in ~1s while genuinely exercising OpcEntryStream + CRC-32
    // + DecompressionBudget split across the exact 256 MiB boundary.
    let target = DEFAULT_MAX_UNCOMPRESSED_BYTES + 8 * 1024 * 1024;
    let xlsx = build_large_streamed_sheet_xlsx(target, ZipCompression::Stored);

    let meta = inspect_xlsx_metadata(&xlsx).unwrap_or_else(|err| {
        panic!("inspect_xlsx_metadata rejected valid 264 MiB streamed worksheet: {err}")
    });
    assert_eq!(meta.sheet_names, vec!["LargeSheet".to_string()]);
    assert_eq!(meta.active_sheet_index, 0);

    let (wb, _) = read_xlsx_bytes(&xlsx, &LoadOptions::default()).unwrap_or_else(|err| {
        panic!("read_xlsx_bytes rejected valid 264 MiB streamed worksheet: {err}")
    });
    assert_eq!(wb.sheets.len(), 1);
    assert_eq!(wb.sheets[0].name, "LargeSheet");
    let last_row = wb.sheets[0].rows.len().saturating_sub(1);
    assert_eq!(
        wb.sheets[0].get_value_at(last_row, 0),
        CellValue::Number(999999.0)
    );
}

#[test]
fn bug5_buffered_non_streamed_part_still_enforces_256mib_limit() {
    let mut opc = OpcWriter::with_deflate_level(1);
    add_minimal_xlsx_parts(&mut opc, false);
    opc.add_auto(
        "xl/worksheets/sheet1.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#,
    )
    .unwrap();

    let chunk = vec![b'A'; 1024 * 1024];
    let mut blob_w = opc
        .begin_stream_entry("xl/customXml/item1.xml", ZipCompression::Stored)
        .unwrap();
    for _ in 0..260 {
        blob_w.write_all(&chunk).unwrap();
    }
    blob_w.finish().unwrap();
    let xlsx = opc.finish();

    let inspect_err = inspect_xlsx_metadata(&xlsx).unwrap_err();
    assert!(
        matches!(
            inspect_err,
            IoError::Zip(OpcError::DecompressionLimitExceeded { ref entry, limit_bytes })
                if entry == "xl/customXml/item1.xml" && limit_bytes == DEFAULT_MAX_UNCOMPRESSED_BYTES
        ),
        "buffered >256 MiB unknown part must fail inspect_xlsx_metadata at 256 MiB, got {inspect_err:?}"
    );

    let read_err = read_xlsx_bytes(&xlsx, &LoadOptions::default()).unwrap_err();
    assert!(
        matches!(
            read_err,
            IoError::Zip(OpcError::DecompressionLimitExceeded { ref entry, limit_bytes })
                if entry == "xl/customXml/item1.xml" && limit_bytes == DEFAULT_MAX_UNCOMPRESSED_BYTES
        ),
        "buffered >256 MiB unknown part must fail read_xlsx_bytes at 256 MiB, got {read_err:?}"
    );
}

#[test]
fn bug5_deflated_split_budget_explicit_cap_and_combined_sst_worksheet_limit() {
    // 1. Deflated 512 KiB streamed worksheet passes when buffered cap is 128 KiB and streamed cap is 1 MiB.
    let xlsx_512k = build_large_streamed_sheet_xlsx(512 * 1024, ZipCompression::Deflate);
    let split_opts = LoadOptions {
        max_uncompressed_bytes: 128 * 1024,
        max_streamed_uncompressed_bytes: Some(1024 * 1024),
        ..LoadOptions::default()
    };
    let meta = inspect_xlsx_metadata_with_options(&xlsx_512k, &split_opts).unwrap();
    assert_eq!(meta.sheet_names, vec!["LargeSheet".to_string()]);
    let (wb, _) = read_xlsx_bytes(&xlsx_512k, &split_opts).unwrap();
    let last_row = wb.sheets[0].rows.len().saturating_sub(1);
    assert_eq!(
        wb.sheets[0].get_value_at(last_row, 0),
        CellValue::Number(999999.0)
    );

    // 2. Explicit caller max_uncompressed_bytes (without max_streamed_uncompressed_bytes) MUST cap
    //    streamed worksheets too (backwards-compatible with all security tests).
    let strict_opts = LoadOptions {
        max_uncompressed_bytes: 128 * 1024,
        ..LoadOptions::default()
    };
    let err_inspect = inspect_xlsx_metadata_with_options(&xlsx_512k, &strict_opts).unwrap_err();
    assert!(
        matches!(
            err_inspect,
            IoError::Zip(OpcError::DecompressionLimitExceeded { limit_bytes: 131_072, .. })
        ),
        "explicit max_uncompressed_bytes must cap streamed worksheet in inspect, got {err_inspect:?}"
    );
    let err_read = read_xlsx_bytes(&xlsx_512k, &strict_opts).unwrap_err();
    assert!(
        matches!(
            err_read,
            IoError::Zip(OpcError::DecompressionLimitExceeded { limit_bytes: 131_072, .. })
        ),
        "explicit max_uncompressed_bytes must cap streamed worksheet in read, got {err_read:?}"
    );

    // 3. Streamed cap rejects oversized streamed XML when exceeding max_streamed_uncompressed_bytes.
    let tight_streamed_opts = LoadOptions {
        max_streamed_uncompressed_bytes: Some(256 * 1024),
        ..LoadOptions::default()
    };
    let err_streamed = read_xlsx_bytes(&xlsx_512k, &tight_streamed_opts).unwrap_err();
    assert!(
        matches!(
            err_streamed,
            IoError::Zip(OpcError::DecompressionLimitExceeded { limit_bytes: 262_144, .. })
        ),
        "exceeding max_streamed_uncompressed_bytes must fail cleanly, got {err_streamed:?}"
    );

    // 4. sharedStrings.xml + sheet1.xml share the cumulative streamed budget.
    let mut opc = OpcWriter::with_deflate_level(1);
    add_minimal_xlsx_parts(&mut opc, true);
    let mut seed: u64 = 0xCAFE_BABE_1234_5678;
    let payload = make_varied_chunk(&mut seed, 180 * 1024);
    let sst_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>hello</t></si><!--{payload}--></sst>"#
    );
    opc.add_auto("xl/sharedStrings.xml", sst_xml.as_bytes())
        .unwrap();
    let sheet_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData><!--{payload}--></worksheet>"#
    );
    opc.add_auto("xl/worksheets/sheet1.xml", sheet_xml.as_bytes())
        .unwrap();
    let combined_xlsx = opc.finish();

    // Each streamed file is ~180 KiB (< 256 KiB individually), but combined ~360 KiB > 256 KiB!
    let err_combined_inspect =
        inspect_xlsx_metadata_with_options(&combined_xlsx, &tight_streamed_opts).unwrap_err();
    assert!(
        matches!(
            err_combined_inspect,
            IoError::Zip(OpcError::DecompressionLimitExceeded { .. })
        ),
        "combined sharedStrings + sheet1 exceeding streamed cap must fail inspect, got {err_combined_inspect:?}"
    );
    let err_combined_read = read_xlsx_bytes(&combined_xlsx, &tight_streamed_opts).unwrap_err();
    assert!(
        matches!(
            err_combined_read,
            IoError::Zip(OpcError::DecompressionLimitExceeded { .. })
        ),
        "combined sharedStrings + sheet1 exceeding streamed cap must fail read, got {err_combined_read:?}"
    );
}

#[test]
fn bug5_xlsx_stream_loader_steps_monotonically_with_real_progress_and_exact_parity() {
    let xlsx = build_large_streamed_sheet_xlsx(512 * 1024, ZipCompression::Deflate);
    let opts = LoadOptions {
        max_uncompressed_bytes: 128 * 1024,
        max_streamed_uncompressed_bytes: Some(1024 * 1024),
        ..LoadOptions::default()
    };

    let (expected_wb, expected_formulas) = read_xlsx_bytes(&xlsx, &opts).unwrap();

    let mut loader = XlsxStreamLoader::start(xlsx, opts).unwrap();
    let mut prev_done = 0u64;
    let mut steps = 0usize;
    loop {
        let finished = loader.step(2).unwrap();
        let (done, total, phase) = loader.progress();
        assert!(total > 0);
        assert!(done >= prev_done, "progress must be monotonic: {done} < {prev_done}");
        assert!(done <= total);
        prev_done = done;
        steps += 1;
        if finished {
            assert_eq!(phase, XlsxLoadPhase::Done);
            break;
        }
    }
    assert!(steps > 2, "expected multiple incremental steps, got {steps}");

    let (streamed_wb, streamed_formulas) = loader.finish().unwrap();
    assert_eq!(streamed_formulas.len(), expected_formulas.len());
    assert_eq!(streamed_wb.sheets.len(), expected_wb.sheets.len());
    assert_eq!(streamed_wb.sheets[0].rows.len(), expected_wb.sheets[0].rows.len());
    let last_row = streamed_wb.sheets[0].rows.len().saturating_sub(1);
    assert_eq!(
        streamed_wb.sheets[0].get_value_at(last_row, 0),
        CellValue::Number(999999.0)
    );
}
