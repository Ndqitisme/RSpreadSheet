//! `rspreadsheet-xls-wasm` — Lazy-loaded WebAssembly chunk converting legacy Excel `.xls`
//! (BIFF8/BIFF5 OLE2 Compound File Binary) buffers into standard `.xlsx` (OpenXML) or per-sheet
//! TSV JSON payloads without bloating the core WebAssembly bundle with `calamine` / `encoding_rs`.

#![forbid(unsafe_code)]
#![cfg_attr(not(test), deny(clippy::unwrap_used, clippy::expect_used))]

use std::fmt;

use rspreadsheet_io_xls::{OLE2_MAGIC, XlsError, is_ole2_magic, read_xls_bytes};
use rspreadsheet_xlsx::{
    FormulaExport, IoError, MapFormulaSource, ZIP_LOCAL_MAGIC, write_csv_bytes, write_xlsx_bytes,
};
use rspreadsheet_wasm_heap as _;
use wasm_bindgen::prelude::*;

/// Maximum accepted `.xls` input buffer size (`64 MiB`) to protect 32-bit WASM linear memory
/// against out-of-memory exhaustion from oversized or adversarial payloads.
pub const MAX_XLS_INPUT_BYTES: usize = 64 * 1024 * 1024;

/// Structured, actionable bilingual error returned by `.xls` conversion routines.
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum XlsWasmError {
    /// Input buffer has 0 bytes.
    EmptyInput,
    /// Input buffer exceeds [`MAX_XLS_INPUT_BYTES`].
    InputTooLarge { size: usize, max: usize },
    /// Input does not begin with the 8-byte OLE2 Compound File Binary header.
    NotOle2 { is_zip: bool, detail: String },
    /// Workbook is password-protected (`FilePass` BIFF record or OLE2 `EncryptedPackage`).
    Encrypted,
    /// Workbook cell allocation exceeds safe linear memory bounds.
    CellLimitExceeded { requested: usize, max: usize },
    /// Corrupted or truncated OLE2/BIFF stream.
    Corrupted(String),
    /// Spreadsheet data model constraint failure.
    Model(String),
    /// Error serializing the decoded workbook to `.xlsx`.
    XlsxExport(String),
    /// Non-UTF-8 byte sequence encountered during TSV serialization.
    Utf8Encoding(String),
}

impl XlsWasmError {
    /// Machine-readable error code matching `@rspreadsheet/wasm-xls` diagnostics.
    #[must_use]
    pub const fn code(&self) -> &'static str {
        match self {
            Self::EmptyInput => "XLS_EMPTY_INPUT",
            Self::InputTooLarge { .. } => "XLS_INPUT_TOO_LARGE",
            Self::NotOle2 { .. } => "XLS_NOT_OLE2",
            Self::Encrypted => "XLS_ENCRYPTED",
            Self::CellLimitExceeded { .. } => "XLS_CELL_LIMIT",
            Self::Corrupted(_) => "XLS_CORRUPTED",
            Self::Model(_) => "XLS_MODEL_ERROR",
            Self::XlsxExport(_) => "XLS_XLSX_EXPORT_ERROR",
            Self::Utf8Encoding(_) => "XLS_UTF8_ERROR",
        }
    }
}

impl fmt::Display for XlsWasmError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::EmptyInput => write!(
                f,
                "[{}] Tệp .xls rỗng (0 byte); chọn tệp Excel .xls hợp lệ / XLS file is empty (0 bytes).",
                self.code()
            ),
            Self::InputTooLarge { size, max } => write!(
                f,
                "[{}] Kích thước tệp .xls ({size} byte) vượt giới hạn an toàn WASM ({max} byte) / XLS input ({size} bytes) exceeds safe WASM limit ({max} bytes).",
                self.code()
            ),
            Self::NotOle2 { is_zip: true, .. } => write!(
                f,
                "[{}] Phát hiện chữ ký ZIP/OpenXML (.xlsx) thay vì OLE2 (.xls); mở trực tiếp dưới dạng .xlsx / Detected ZIP (.xlsx) header instead of legacy OLE2 (.xls).",
                self.code()
            ),
            Self::NotOle2 {
                is_zip: false,
                detail,
            } => write!(
                f,
                "[{}] Dữ liệu không phải tệp Excel .xls (OLE2) hợp lệ ({detail}) / Input is not a valid legacy Excel .xls (OLE2) file.",
                self.code()
            ),
            Self::Encrypted => write!(
                f,
                "[{}] Tệp .xls đang được bảo vệ bằng mật khẩu; mở khóa và lưu bản không mã hóa trong Excel / XLS workbook is password-protected; unlock and save an unencrypted copy in Excel.",
                self.code()
            ),
            Self::CellLimitExceeded { requested, max } => write!(
                f,
                "[{}] Tệp .xls yêu cầu {requested} ô, vượt giới hạn bộ nhớ an toàn ({max} ô) / XLS workbook requests {requested} cells, exceeding safe limit ({max}).",
                self.code()
            ),
            Self::Corrupted(detail) => write!(
                f,
                "[{}] Tệp .xls bị hỏng hoặc cắt cụt ({detail}) / XLS file is corrupted or truncated ({detail}).",
                self.code()
            ),
            Self::Model(detail) => write!(
                f,
                "[{}] Lỗi cấu trúc bảng tính khi đọc .xls ({detail}) / Spreadsheet model error while loading XLS ({detail}).",
                self.code()
            ),
            Self::XlsxExport(detail) => write!(
                f,
                "[{}] Không thể xuất bảng tính sang .xlsx ({detail}) / Failed to serialize workbook to .xlsx ({detail}).",
                self.code()
            ),
            Self::Utf8Encoding(detail) => write!(
                f,
                "[{}] Lỗi mã hóa UTF-8 khi xuất TSV ({detail}) / UTF-8 encoding error while exporting TSV ({detail}).",
                self.code()
            ),
        }
    }
}

impl std::error::Error for XlsWasmError {}

impl From<XlsError> for XlsWasmError {
    fn from(err: XlsError) -> Self {
        match err {
            XlsError::EmptyInput => Self::EmptyInput,
            XlsError::Encrypted => Self::Encrypted,
            XlsError::NotAnXlsFile { detail } => Self::NotOle2 {
                is_zip: detail.contains("ZIP") || detail.contains(".xlsx"),
                detail,
            },
            XlsError::Corrupted(detail) => Self::Corrupted(detail),
            XlsError::CellLimitExceeded { requested, max } => {
                Self::CellLimitExceeded { requested, max }
            }
            XlsError::Model(detail) => Self::Model(detail),
        }
    }
}

impl From<IoError> for XlsWasmError {
    fn from(err: IoError) -> Self {
        Self::XlsxExport(err.to_string())
    }
}

/// Validates leading OLE2 magic bytes and safe linear-memory size bounds before parsing.
fn validate_xls_input(ole2_bytes: &[u8]) -> Result<(), XlsWasmError> {
    if ole2_bytes.is_empty() {
        return Err(XlsWasmError::EmptyInput);
    }
    if ole2_bytes.len() > MAX_XLS_INPUT_BYTES {
        return Err(XlsWasmError::InputTooLarge {
            size: ole2_bytes.len(),
            max: MAX_XLS_INPUT_BYTES,
        });
    }
    if ole2_bytes.starts_with(&ZIP_LOCAL_MAGIC) {
        return Err(XlsWasmError::NotOle2 {
            is_zip: true,
            detail: "ZIP/OpenXML magic PK\\x03\\x04".to_string(),
        });
    }
    if !is_ole2_magic(ole2_bytes) {
        return Err(XlsWasmError::NotOle2 {
            is_zip: false,
            detail: format!(
                "missing OLE2 header {:02X} {:02X} {:02X} {:02X} {:02X} {:02X} {:02X} {:02X}",
                OLE2_MAGIC[0],
                OLE2_MAGIC[1],
                OLE2_MAGIC[2],
                OLE2_MAGIC[3],
                OLE2_MAGIC[4],
                OLE2_MAGIC[5],
                OLE2_MAGIC[6],
                OLE2_MAGIC[7]
            ),
        });
    }
    Ok(())
}

/// Pure-Rust implementation of `.xls` (OLE2 BIFF8/BIFF5) -> `.xlsx` (OpenXML) conversion.
///
/// Preserves sheet tab order, sheet visibility, cell values and types, 1900/1904 date serials
/// and built-in date/duration styles, merged regions, defined names, and BIFF formulas.
pub fn convert_xls_to_xlsx_native(ole2_bytes: &[u8]) -> Result<Vec<u8>, XlsWasmError> {
    validate_xls_input(ole2_bytes)?;
    let (wb, formulas) = read_xls_bytes(ole2_bytes)?;

    let mut formula_src = MapFormulaSource::new();
    for df in &formulas {
        let trimmed = df.formula.trim();
        if trimmed.is_empty()
            || trimmed.starts_with("Unrecognised formula for cell")
            || trimmed.starts_with("Unrecognized formula for cell")
            || trimmed.contains("Unsupported ptg:")
            || trimmed.eq_ignore_ascii_case("empty rgce")
        {
            continue;
        }
        let export = FormulaExport {
            xml_formula: df.formula.clone(),
            is_dynamic_array: false,
            spill_ref: None,
        };
        formula_src.insert_coord(df.coord, export.clone());
        formula_src.insert_formula_id(df.formula_id, export);
    }

    let xlsx_bytes = write_xlsx_bytes(&wb, &formula_src)?;
    Ok(xlsx_bytes)
}

/// Pure-Rust implementation of `.xls` -> JSON array `[{"name":"...","tsv":"..."}]` decoding.
///
/// Uses `rspreadsheet_xlsx::write_csv_bytes` with tab delimiter (`b'\t'`) and no UTF-8 BOM.
pub fn decode_xls_sheets_tsv_json_native(ole2_bytes: &[u8]) -> Result<String, XlsWasmError> {
    validate_xls_input(ole2_bytes)?;
    let (wb, _formulas) = read_xls_bytes(ole2_bytes)?;

    let mut json = String::with_capacity(wb.sheets.len().saturating_mul(128).saturating_add(2));
    json.push('[');

    for (idx, sheet) in wb.sheets.iter().enumerate() {
        if idx > 0 {
            json.push(',');
        }
        let tsv_bytes = write_csv_bytes(&wb, sheet.id, b'\t', false);
        let tsv = String::from_utf8(tsv_bytes)
            .map_err(|err| XlsWasmError::Utf8Encoding(err.to_string()))?;

        json.push_str("{\"name\":");
        push_json_string(&mut json, &sheet.name);
        json.push_str(",\"tsv\":");
        push_json_string(&mut json, &tsv);
        json.push('}');
    }

    json.push(']');
    Ok(json)
}

/// Appends an RFC 8259 JSON-escaped quoted string to `out` without pulling `serde_json` into WASM.
fn push_json_string(out: &mut String, input: &str) {
    const HEX: &[u8; 16] = b"0123456789abcdef";

    out.push('"');
    for ch in input.chars() {
        match ch {
            '"' => out.push_str("\\\""),
            '\\' => out.push_str("\\\\"),
            '\x08' => out.push_str("\\b"),
            '\x0C' => out.push_str("\\f"),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            c if (c as u32) < 0x20 => {
                let code = c as usize;
                out.push_str("\\u00");
                out.push(HEX[(code >> 4) & 0x0F] as char);
                out.push(HEX[code & 0x0F] as char);
            }
            c => out.push(c),
        }
    }
    out.push('"');
}

/// Converts a legacy Excel `.xls` (BIFF8/BIFF5 OLE2) byte buffer into a standard `.xlsx`
/// OpenXML byte buffer preserving sheets, values, types, merges, formulas, and 1900/1904 dates.
#[wasm_bindgen]
pub fn convert_xls_to_xlsx(ole2_bytes: &[u8]) -> Result<Vec<u8>, JsValue> {
    convert_xls_to_xlsx_native(ole2_bytes).map_err(|err| JsValue::from_str(&err.to_string()))
}

/// Decodes a legacy Excel `.xls` (BIFF8/BIFF5 OLE2) byte buffer into a JSON string encoding an
/// array of `{ "name": string, "tsv": string }` sheet objects (tab-delimited, without UTF-8 BOM).
#[wasm_bindgen]
pub fn decode_xls_sheets_tsv_json(ole2_bytes: &[u8]) -> Result<String, JsValue> {
    decode_xls_sheets_tsv_json_native(ole2_bytes).map_err(|err| JsValue::from_str(&err.to_string()))
}

/// Returns `true` if `bytes` begins with the 8-byte OLE2 Compound File Binary magic header
/// (`D0 CF 11 E0 A1 B1 1A E1`).
#[wasm_bindgen]
pub fn is_ole2_xls_bytes(bytes: &[u8]) -> bool {
    is_ole2_magic(bytes)
}
