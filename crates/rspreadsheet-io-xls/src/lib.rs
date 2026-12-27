//! `rspreadsheet-io-xls` — Legacy Excel BIFF8/BIFF5 (`.xls`) reader wrapping `calamine::Xls`,
//! isolated as a separate crate for lazy-loaded WASM chunking on the web and direct native linking
//! on desktop.

#![forbid(unsafe_code)]

use std::collections::HashSet;
use std::fmt;
use std::io::Cursor;

use calamine::{
    CellErrorType, Data, HeaderRow, Reader, SheetType, SheetVisible, Xls, XlsOptions,
    open_workbook_from_rs,
};
use rspreadsheet_locale::parse_date_input;
use rspreadsheet_model::utf8::strip_ascii_prefix_ignore_case;
use rspreadsheet_model::{
    CellCoord, CellError, CellValue, DefinedName, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, FormulaId,
    MergedRegion, SheetId, SheetVisibility, StyleId, Workbook, validate_sheet_name,
};

/// Magic bytes of an OLE2 Compound File Binary (`D0 CF 11 E0 A1 B1 1A E1`).
pub const OLE2_MAGIC: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

/// Magic bytes of a ZIP archive (`PK\x03\x04`) to detect `.xlsx` files misnamed with `.xls`.
const ZIP_MAGIC: [u8; 4] = [0x50, 0x4B, 0x03, 0x04];

/// Returns `true` when `bytes` begins with the 8-byte OLE2 Compound File magic header.
#[inline]
pub fn is_ole2_magic(bytes: &[u8]) -> bool {
    bytes.starts_with(&OLE2_MAGIC)
}

/// Options controlling `.xls` BIFF8/BIFF5 import behavior.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct XlsLoadOptions {
    /// Optional codepage override (e.g. `Some(1258)` for legacy Vietnamese `Windows-1258` files
    /// missing an explicit BIFF `CODEPAGE` record).
    pub force_codepage: Option<u16>,
    /// Maximum total cells across all ranges in the `.xls` workbook (`10,000,000` by default
    /// to protect WASM linear memory from adversarial sparse range dimensions).
    pub max_cells: usize,
    /// Mirrors `recalculate_on_load` (`false` by default to preserve cached BIFF formula values).
    pub recalculate_on_load: bool,
}

impl Default for XlsLoadOptions {
    fn default() -> Self {
        Self {
            force_codepage: None,
            max_cells: 10_000_000,
            recalculate_on_load: false,
        }
    }
}

/// Formula record extracted from a BIFF8/BIFF5 `.xls` worksheet cell.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct DeferredXlsFormula {
    pub coord: CellCoord,
    pub formula_id: FormulaId,
    /// Formula string without leading `'='` (and with any `_xlfn.`/`_xlws.`/`_xlpm.` prefixes stripped).
    pub formula: String,
    pub needs_recalc: bool,
}

/// Actionable, user-facing error enum for `.xls` BIFF8/BIFF5 reading (compliant with rule `B8`).
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum XlsError {
    /// Input byte slice is empty (0 bytes).
    EmptyInput,
    /// Workbook is password-protected (`FilePass` record in BIFF8 or OLE2 `EncryptedPackage`).
    Encrypted,
    /// Input is not an OLE2 `.xls` file (e.g. `.xlsx` ZIP or plain-text `.csv` renamed to `.xls`).
    NotAnXlsFile { detail: String },
    /// Malformed OLE2 CFB container or truncated/corrupted BIFF record stream.
    Corrupted(String),
    /// File exceeds configured `max_cells` memory protection limit.
    CellLimitExceeded { requested: usize, max: usize },
    /// Underlying `rspreadsheet-model` limit error.
    Model(String),
}

impl fmt::Display for XlsError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::EmptyInput => {
                f.write_str("XLS file is empty (0 bytes); please select a valid Excel .xls file")
            }
            Self::Encrypted => f.write_str(
                "XLS workbook is password-protected; please unlock and save an unencrypted copy in Excel",
            ),
            Self::NotAnXlsFile { detail } => {
                write!(f, "file is not a valid legacy Excel .xls (OLE2) document: {detail}")
            }
            Self::Corrupted(detail) => {
                write!(f, "XLS file is corrupted or truncated: {detail}")
            }
            Self::CellLimitExceeded { requested, max } => write!(
                f,
                "XLS workbook requests {requested} cells, exceeding safe memory limit of {max}"
            ),
            Self::Model(detail) => write!(f, "spreadsheet model error while loading XLS: {detail}"),
        }
    }
}

impl std::error::Error for XlsError {}

/// Checks if an OLE2 container holds an encrypted modern Office package (`EncryptedPackage` / `EncryptionInfo`).
fn has_ole2_encrypted_package_marker(bytes: &[u8]) -> bool {
    const ENC_PKG_UTF16LE: &[u8] = b"E\0n\0c\0r\0y\0p\0t\0e\0d\0P\0a\0c\0k\0a\0g\0e\0";
    const ENC_INFO_UTF16LE: &[u8] = b"E\0n\0c\0r\0y\0p\0t\0i\0o\0n\0I\0n\0f\0o\0";
    bytes
        .windows(ENC_PKG_UTF16LE.len())
        .any(|w| w == ENC_PKG_UTF16LE)
        || bytes
            .windows(ENC_INFO_UTF16LE.len())
            .any(|w| w == ENC_INFO_UTF16LE)
}

fn map_calamine_xls_error(err: calamine::XlsError, raw_bytes: &[u8]) -> XlsError {
    match err {
        calamine::XlsError::Password => XlsError::Encrypted,
        calamine::XlsError::CellLimitExceeded { requested, max } => {
            XlsError::CellLimitExceeded { requested, max }
        }
        other => {
            if has_ole2_encrypted_package_marker(raw_bytes) {
                XlsError::Encrypted
            } else {
                XlsError::Corrupted(other.to_string())
            }
        }
    }
}

/// Reads a legacy Excel `.xls` (BIFF8/BIFF5) byte buffer with default options into a [`Workbook`]
/// and any [`DeferredXlsFormula`] records.
pub fn read_xls_bytes(bytes: &[u8]) -> Result<(Workbook, Vec<DeferredXlsFormula>), XlsError> {
    read_xls_bytes_with_options(bytes, &XlsLoadOptions::default())
}

/// Reads a legacy Excel `.xls` (BIFF8/BIFF5) byte buffer with custom [`XlsLoadOptions`].
pub fn read_xls_bytes_with_options(
    bytes: &[u8],
    opts: &XlsLoadOptions,
) -> Result<(Workbook, Vec<DeferredXlsFormula>), XlsError> {
    if bytes.is_empty() {
        return Err(XlsError::EmptyInput);
    }
    if bytes.starts_with(&ZIP_MAGIC) {
        return Err(XlsError::NotAnXlsFile {
            detail: "detected ZIP/OpenXML (.xlsx) magic bytes; open as .xlsx instead".to_string(),
        });
    }
    if !is_ole2_magic(bytes) {
        return Err(XlsError::NotAnXlsFile {
            detail: "missing OLE2 Compound File header (D0 CF 11 E0 A1 B1 1A E1)".to_string(),
        });
    }

    let cursor = Cursor::new(bytes);
    let default_cal = XlsOptions::default();
    let mut xls: Xls<Cursor<&[u8]>> =
        if opts.force_codepage.is_none() && opts.max_cells == default_cal.max_cells {
            open_workbook_from_rs::<Xls<_>, _>(cursor)
                .map_err(|e| map_calamine_xls_error(e, bytes))?
        } else {
            let mut cal_opts = default_cal;
            cal_opts.force_codepage = opts.force_codepage;
            cal_opts.header_row = HeaderRow::FirstNonEmptyRow;
            cal_opts.max_cells = opts.max_cells;
            Xls::new_with_options(cursor, cal_opts).map_err(|e| map_calamine_xls_error(e, bytes))?
        };

    let mut wb = Workbook::empty();
    wb.date_system_1904 = xls.has_1904_epoch();

    // Pre-collect defined names from the workbook stream.
    let raw_defined_names: Vec<(String, String)> = xls.defined_names().to_vec();

    // IMPORTANT: iterate `sheets_metadata()` (workbook tab order!), NEVER `xls.worksheets()`
    // (which iterates a `BTreeMap` and scrambles tabs alphabetically!).
    let sheets_meta = xls.sheets_metadata().to_vec();

    let mut date_style_id: Option<StyleId> = None;
    let mut datetime_style_id: Option<StyleId> = None;
    let mut duration_style_id: Option<StyleId> = None;

    let mut all_formulas: Vec<DeferredXlsFormula> = Vec::new();
    let mut next_formula_id: u32 = 0;
    let mut dense_scratch: Vec<f64> = Vec::with_capacity(32);
    let mut opt_dense_scratch: Vec<Option<f64>> = Vec::with_capacity(32);

    for meta in &sheets_meta {
        if meta.typ != SheetType::WorkSheet {
            continue;
        }

        let range = xls
            .worksheet_range(&meta.name)
            .map_err(|e| map_calamine_xls_error(e, bytes))?;
        let formula_range = xls
            .worksheet_formula(&meta.name)
            .map_err(|e| map_calamine_xls_error(e, bytes))?;
        let merges = xls
            .merge_cells_by_sheet_name(&meta.name)
            .unwrap_or_default();

        let safe_name = make_unique_valid_sheet_name(&meta.name, &wb);
        let sid = wb
            .add_sheet(safe_name)
            .map_err(|e| XlsError::Model(e.to_string()))?;
        if let Some(sh) = wb.sheet_mut(sid) {
            sh.visible = match meta.visible {
                SheetVisible::Visible => SheetVisibility::Visible,
                SheetVisible::Hidden => SheetVisibility::Hidden,
                SheetVisible::VeryHidden => SheetVisibility::VeryHidden,
            };
        }

        // Collect rows that contain formulas so our `DenseNumericRow` fast-path never skips formula attachment.
        let (f_start_row, f_start_col) = formula_range.start().unwrap_or((0, 0));
        let mut formula_rows: HashSet<u32> = HashSet::new();
        let mut sheet_formulas: Vec<(u32, u32, String)> = Vec::new();
        for (rel_r, rel_c, f_str) in formula_range.used_cells() {
            if !f_str.is_empty() {
                let abs_r = f_start_row.saturating_add(rel_r as u32);
                let abs_c = f_start_col.saturating_add(rel_c as u32);
                if abs_r < EXCEL_MAX_ROWS && abs_c < EXCEL_MAX_COLS {
                    formula_rows.insert(abs_r);
                    sheet_formulas.push((abs_r, abs_c, strip_xlfn_prefixes(f_str)));
                }
            }
        }

        if let Some((start_row, start_col)) = range.start() {
            for (rel_r, row_slice) in range.rows().enumerate() {
                let v_row = start_row.saturating_add(rel_r as u32);
                if v_row >= EXCEL_MAX_ROWS {
                    break;
                }

                // Trim trailing empty cells in the rectangular `calamine::Range` row.
                let mut active_len = row_slice.len();
                while active_len > 0 && matches!(row_slice[active_len - 1], Data::Empty) {
                    active_len -= 1;
                }
                if active_len == 0 {
                    continue;
                }
                let max_take = (EXCEL_MAX_COLS.saturating_sub(start_col)) as usize;
                let active = &row_slice[..active_len.min(max_take)];
                if active.is_empty() {
                    continue;
                }

                let row_has_formula = formula_rows.contains(&v_row);

                // Check `DenseNumericRow` fast-path eligibility: only `Int` / finite `Float` (and optional `Empty`).
                if !row_has_formula {
                    let mut all_contiguous_num = true;
                    let mut only_num_and_empty = true;
                    let mut has_any_num = false;

                    for cell in active {
                        match *cell {
                            Data::Float(f) if f.is_finite() => has_any_num = true,
                            Data::Int(_) => has_any_num = true,
                            Data::Empty => all_contiguous_num = false,
                            _ => {
                                all_contiguous_num = false;
                                only_num_and_empty = false;
                                break;
                            }
                        }
                    }

                    if all_contiguous_num && has_any_num {
                        dense_scratch.clear();
                        dense_scratch.reserve(active.len());
                        for cell in active {
                            match *cell {
                                Data::Float(f) => dense_scratch.push(f),
                                Data::Int(i) => dense_scratch.push(i as f64),
                                _ => {}
                            }
                        }
                        let sh = wb
                            .sheet_mut(sid)
                            .ok_or_else(|| XlsError::Model("missing target XLS worksheet".to_string()))?;
                        sh.ensure_grid_size(v_row + 1, start_col + (dense_scratch.len() as u32))
                            .map_err(|e| XlsError::Model(e.to_string()))?;
                        if let Some(rid) = sh.rows.id_at(v_row) {
                            sh.try_bulk_load_row_numbers(rid, start_col, &dense_scratch)
                                .map_err(|e| XlsError::Model(e.to_string()))?;
                        }
                        continue;
                    }

                    if only_num_and_empty && has_any_num {
                        let first_rel = active
                            .iter()
                            .position(|c| !matches!(c, Data::Empty))
                            .unwrap_or(0);
                        let sub = &active[first_rel..];
                        opt_dense_scratch.clear();
                        opt_dense_scratch.reserve(sub.len());
                        for cell in sub {
                            match *cell {
                                Data::Float(f) => opt_dense_scratch.push(Some(f)),
                                Data::Int(i) => opt_dense_scratch.push(Some(i as f64)),
                                _ => opt_dense_scratch.push(None),
                            }
                        }
                        let eff_start_col = start_col + (first_rel as u32);
                        let sh = wb
                            .sheet_mut(sid)
                            .ok_or_else(|| XlsError::Model("missing target XLS worksheet".to_string()))?;
                        sh.ensure_grid_size(
                            v_row + 1,
                            eff_start_col + (opt_dense_scratch.len() as u32),
                        )
                        .map_err(|e| XlsError::Model(e.to_string()))?;
                        if let Some(rid) = sh.rows.id_at(v_row) {
                            sh.try_bulk_load_row_optional_numbers(
                                rid,
                                eff_start_col,
                                &opt_dense_scratch,
                            )
                            .map_err(|e| XlsError::Model(e.to_string()))?;
                        }
                        continue;
                    }
                }

                // General mixed-type row path.
                let mut staged: Vec<(u32, CellValue, StyleId)> = Vec::with_capacity(active.len());
                for (rel_c, cell_data) in active.iter().enumerate() {
                    let v_col = start_col + (rel_c as u32);
                    let (cv, style_id) = convert_calamine_data(
                        cell_data,
                        &mut wb,
                        &mut date_style_id,
                        &mut datetime_style_id,
                        &mut duration_style_id,
                    )?;
                    if !cv.is_empty() || !style_id.is_default() {
                        staged.push((v_col, cv, style_id));
                    }
                }

                if let Some(&(max_col, _, _)) = staged.last() {
                    let sh = wb
                        .sheet_mut(sid)
                        .ok_or_else(|| XlsError::Model("missing target XLS worksheet".to_string()))?;
                    sh.ensure_grid_size(v_row + 1, max_col + 1)
                        .map_err(|e| XlsError::Model(e.to_string()))?;
                    if let Some(rid) = sh.rows.id_at(v_row) {
                        for (v_col, cv, st) in staged {
                            if let Some(cid) = sh.cols.id_at(v_col) {
                                sh.set_cell(rid, cid, cv, None, st);
                            }
                        }
                    }
                }
            }
        }

        // Attach formulas while keeping cached BIFF values intact!
        if !sheet_formulas.is_empty() {
            let sh = wb
                .sheet_mut(sid)
                .ok_or_else(|| XlsError::Model("missing target XLS worksheet".to_string()))?;
            for (abs_r, abs_c, clean_formula) in sheet_formulas {
                let (rid, cid) = sh
                    .ensure_cell_ids(abs_r, abs_c)
                    .map_err(|e| XlsError::Model(e.to_string()))?;
                let had_val = !sh.get_value(rid, cid).is_empty();
                let fid = FormulaId(next_formula_id);
                next_formula_id = next_formula_id.saturating_add(1);
                sh.set_formula(rid, cid, Some(fid));
                all_formulas.push(DeferredXlsFormula {
                    coord: CellCoord::new(sid, rid, cid),
                    formula_id: fid,
                    formula: clean_formula,
                    needs_recalc: opts.recalculate_on_load || !had_val,
                });
            }
        }

        // Attach merged regions.
        if !merges.is_empty() {
            let sh = wb
                .sheet_mut(sid)
                .ok_or_else(|| XlsError::Model("missing target XLS worksheet".to_string()))?;
            for dim in merges {
                let (r1, c1) = dim.start;
                let (r2, c2) = dim.end;
                let bot = r1.max(r2);
                let right = c1.max(c2);
                if bot < EXCEL_MAX_ROWS
                    && right < EXCEL_MAX_COLS
                    && sh.ensure_grid_size(bot + 1, right + 1).is_ok()
                {
                    if let (Some(tr), Some(lc), Some(br), Some(rc)) = (
                        sh.rows.id_at(r1.min(r2)),
                        sh.cols.id_at(c1.min(c2)),
                        sh.rows.id_at(bot),
                        sh.cols.id_at(right),
                    ) {
                        let _ = sh.add_merge(MergedRegion::new(tr, lc, br, rc));
                    }
                }
            }
        }
    }

    if wb.sheets.is_empty() {
        return Err(XlsError::Corrupted(
            "XLS workbook contains no valid worksheets".to_string(),
        ));
    }

    for (name, formula) in raw_defined_names {
        if !name.is_empty() && !formula.is_empty() {
            wb.set_defined_name(DefinedName::new(name, None, strip_xlfn_prefixes(&formula)));
        }
    }

    // Ensure first visible sheet is active.
    if let Some(first_vis) = wb
        .sheets
        .iter()
        .find(|s| s.visible == SheetVisibility::Visible)
    {
        wb.active_sheet = first_vis.id;
    }

    Ok((wb, all_formulas))
}

fn convert_calamine_data(
    data: &Data,
    wb: &mut Workbook,
    date_style_id: &mut Option<StyleId>,
    datetime_style_id: &mut Option<StyleId>,
    duration_style_id: &mut Option<StyleId>,
) -> Result<(CellValue, StyleId), XlsError> {
    match data {
        Data::Empty => Ok((CellValue::Empty, StyleId::DEFAULT)),
        Data::Float(f) => Ok((CellValue::from_f64(*f), StyleId::DEFAULT)),
        Data::Int(i) => Ok((CellValue::from_f64(*i as f64), StyleId::DEFAULT)),
        Data::Bool(b) => Ok((CellValue::Bool(*b), StyleId::DEFAULT)),
        Data::String(s) => {
            let sid = wb
                .strings
                .try_intern(s)
                .map_err(|e| XlsError::Model(e.to_string()))?;
            Ok((CellValue::Text(sid), StyleId::DEFAULT))
        }
        Data::DateTime(dt) => {
            let serial = dt.as_f64();
            let style = if dt.is_duration() {
                get_or_create_num_fmt_style(wb, duration_style_id, 46, Some("[h]:mm:ss"))?
            } else if serial.fract().abs() > 1e-9 {
                get_or_create_num_fmt_style(wb, datetime_style_id, 22, Some("dd/mm/yyyy h:mm"))?
            } else {
                get_or_create_num_fmt_style(wb, date_style_id, 14, Some("dd/mm/yyyy"))?
            };
            Ok((CellValue::from_f64(serial), style))
        }
        Data::DateTimeIso(iso) => {
            if let Some(serial) = parse_date_input(iso, wb.date_system_1904) {
                let style = if serial.fract().abs() > 1e-9 {
                    get_or_create_num_fmt_style(
                        wb,
                        datetime_style_id,
                        22,
                        Some("dd/mm/yyyy h:mm"),
                    )?
                } else {
                    get_or_create_num_fmt_style(wb, date_style_id, 14, Some("dd/mm/yyyy"))?
                };
                Ok((CellValue::from_f64(serial), style))
            } else {
                let sid = wb
                    .strings
                    .try_intern(iso)
                    .map_err(|e| XlsError::Model(e.to_string()))?;
                Ok((CellValue::Text(sid), StyleId::DEFAULT))
            }
        }
        Data::DurationIso(dur) => {
            let sid = wb
                .strings
                .try_intern(dur)
                .map_err(|e| XlsError::Model(e.to_string()))?;
            Ok((CellValue::Text(sid), StyleId::DEFAULT))
        }
        Data::Error(err) => Ok((CellValue::Error(map_cell_error(err)), StyleId::DEFAULT)),
    }
}

fn get_or_create_num_fmt_style(
    wb: &mut Workbook,
    slot: &mut Option<StyleId>,
    num_fmt_id: u16,
    code: Option<&str>,
) -> Result<StyleId, XlsError> {
    if let Some(id) = *slot {
        return Ok(id);
    }
    let id = wb
        .styles
        .try_modify(StyleId::DEFAULT, |s| {
            s.num_fmt_id = num_fmt_id;
            s.num_fmt_code = code.map(str::to_string);
        })
        .map_err(|e| XlsError::Model(e.to_string()))?;
    *slot = Some(id);
    Ok(id)
}

fn map_cell_error(err: &CellErrorType) -> CellError {
    match err {
        CellErrorType::Null => CellError::Null,
        CellErrorType::Div0 => CellError::Div0,
        CellErrorType::Value => CellError::Value,
        CellErrorType::Ref => CellError::Ref,
        CellErrorType::Name => CellError::Name,
        CellErrorType::Num => CellError::Num,
        CellErrorType::NA => CellError::NA,
        CellErrorType::Spill => CellError::Spill,
        CellErrorType::Calc => CellError::Calc,
        _ => CellError::Value,
    }
}

fn strip_xlfn_prefixes(raw: &str) -> String {
    let s = raw.strip_prefix('=').unwrap_or(raw);
    if !s
        .as_bytes()
        .windows(3)
        .any(|w| w.eq_ignore_ascii_case(b"_xl"))
    {
        return s.to_string();
    }
    let mut out = String::with_capacity(s.len());
    let bytes = s.as_bytes();
    let mut i = 0usize;
    while i < bytes.len() {
        let Some(ch) = s[i..].chars().next() else {
            break;
        };
        if ch == '"' {
            let start = i;
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'"' {
                    i += 1;
                    if i < bytes.len() && bytes[i] == b'"' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += s[i..].chars().next().map_or(1, char::len_utf8);
            }
            out.push_str(&s[start..i]);
            continue;
        }
        if ch == '\'' {
            let start = i;
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'\'' {
                    i += 1;
                    if i < bytes.len() && bytes[i] == b'\'' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += s[i..].chars().next().map_or(1, char::len_utf8);
            }
            out.push_str(&s[start..i]);
            continue;
        }
        if ch == '[' {
            let start = i;
            i += 1;
            let mut depth = 1usize;
            while i < bytes.len() && depth > 0 {
                if bytes[i] == b'\'' && i + 1 < bytes.len() {
                    i += 1;
                    i += s[i..].chars().next().map_or(1, char::len_utf8);
                    continue;
                }
                match bytes[i] {
                    b'[' => depth += 1,
                    b']' => depth -= 1,
                    _ => {}
                }
                i += s[i..].chars().next().map_or(1, char::len_utf8);
            }
            out.push_str(&s[start..i]);
            continue;
        }
        if ch.is_alphabetic() || ch == '_' || ch == '\\' {
            let start = i;
            i += ch.len_utf8();
            while i < bytes.len() {
                let Some(c2) = s[i..].chars().next() else {
                    break;
                };
                if c2.is_alphanumeric()
                    || c2 == '_'
                    || c2 == '\\'
                    || (c2 == '.' && bytes.get(i + 1) != Some(&b':'))
                {
                    i += c2.len_utf8();
                } else {
                    break;
                }
            }
            let mut ident = &s[start..i];
            while let Some(rest) = strip_ascii_prefix_ignore_case(ident, "_xleta.")
                .or_else(|| strip_ascii_prefix_ignore_case(ident, "_xlfn."))
                .or_else(|| strip_ascii_prefix_ignore_case(ident, "_xlws."))
                .or_else(|| strip_ascii_prefix_ignore_case(ident, "_xlpm."))
                .filter(|r| !r.is_empty())
            {
                ident = rest;
            }
            out.push_str(ident);
            continue;
        }
        out.push(ch);
        i += ch.len_utf8();
    }
    out
}

fn make_unique_valid_sheet_name(raw_name: &str, wb: &Workbook) -> String {
    if validate_sheet_name(raw_name).is_ok() && wb.sheet_by_name(raw_name).is_none() {
        return raw_name.to_string();
    }
    let mut cleaned: String = raw_name
        .chars()
        .map(|ch| {
            if ch.is_control() || matches!(ch, ':' | '\\' | '/' | '?' | '*' | '[' | ']') {
                '_'
            } else {
                ch
            }
        })
        .collect();
    cleaned = cleaned.trim_matches('\'').to_string();
    if cleaned.is_empty() {
        cleaned = "Sheet".to_string();
    }
    cleaned = truncate_utf16(&cleaned, 31).trim_matches('\'').to_string();
    if cleaned.is_empty() {
        cleaned = "Sheet".to_string();
    }
    if validate_sheet_name(&cleaned).is_ok() && wb.sheet_by_name(&cleaned).is_none() {
        return cleaned;
    }
    for n in 2..=65535u32 {
        let suffix = format!("_{n}");
        let base = truncate_utf16(&cleaned, 31usize.saturating_sub(suffix.len()));
        let cand = format!("{}{suffix}", base.trim_matches('\''));
        if validate_sheet_name(&cand).is_ok() && wb.sheet_by_name(&cand).is_none() {
            return cand;
        }
    }
    let _ = SheetId::default();
    format!("Sheet{}", wb.sheets.len() + 1)
}

fn truncate_utf16(s: &str, max_units: usize) -> String {
    let mut used = 0usize;
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
        let w = ch.len_utf16();
        if used + w > max_units {
            break;
        }
        used += w;
        out.push(ch);
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn strip_xlfn_prefixes_never_panics_on_multibyte_utf8_identifiers() {
        let samples = [
            "中文名称测试",
            "表格区域",
            "Đơn_hàng_nhãn_mác",
            "a中文名称测试",
            "ab表格区域",
            "📊🚀🎯🔥✅",
            "a📊🚀🎯",
        ];

        for sample in samples {
            let bounds: Vec<usize> = sample
                .char_indices()
                .map(|(i, _)| i)
                .chain(std::iter::once(sample.len()))
                .filter(|&len| len > 0)
                .collect();
            for &end in &bounds {
                let ident = &sample[..end];
                // Contains `_xlfn.` so it enters the identifier-stripping loop, then scans `ident`!
                // Previously panicked on `&ident[..6]` when `ident` was multi-byte UTF-8 > 6 bytes.
                let formula = format!("=_xlfn.XLOOKUP({ident}, 表格区域, Đơn_hàng)");
                assert_eq!(
                    strip_xlfn_prefixes(&formula),
                    format!("XLOOKUP({ident}, 表格区域, Đơn_hàng)")
                );
                let mixed = format!("=_XlFn.{ident}(A1)");
                let stripped = strip_xlfn_prefixes(&mixed);
                if ident.chars().next().is_some_and(|c| c.is_alphanumeric() || c == '_') {
                    assert_eq!(stripped, format!("{ident}(A1)"));
                } else {
                    // Non-alphanumeric emoji stops the identifier scan at `_XlFn.` without panicking.
                    assert_eq!(stripped, format!("_XlFn.{ident}(A1)"));
                }
            }
        }
    }
}
