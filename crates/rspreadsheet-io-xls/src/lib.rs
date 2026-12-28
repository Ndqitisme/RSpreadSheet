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
    MergedRegion, SheetId, SheetVisibility, StyleId, Workbook, col_letters_to_index,
    excel_names_eq_ignore_case, parse_a1_cell, quote_sheet_name, unquote_sheet_name,
    validate_sheet_name,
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

/// Default workbook-wide ceiling on total materialized row + column axis slots across all sheets.
pub const DEFAULT_MAX_TOTAL_AXIS_SLOTS: u64 = 4_000_000;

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

fn ensure_xls_grid_size_budgeted(
    wb: &mut Workbook,
    sid: SheetId,
    min_rows: u32,
    min_cols: u32,
    max_total_slots: u64,
) -> Result<(), XlsError> {
    let Some(cur_sh) = wb.sheet(sid) else {
        return Err(XlsError::Model("missing target XLS worksheet".to_string()));
    };
    let cur_rows = cur_sh.rows.len();
    let cur_cols = cur_sh.cols.len();
    if min_rows <= cur_rows && min_cols <= cur_cols {
        return Ok(());
    }
    let target_rows = cur_rows.max(min_rows);
    let target_cols = cur_cols.max(min_cols);
    let added =
        u64::from(target_rows - cur_rows).saturating_add(u64::from(target_cols - cur_cols));
    let existing_total: u64 = wb
        .sheets
        .iter()
        .map(|s| u64::from(s.rows.len()).saturating_add(u64::from(s.cols.len())))
        .fold(0u64, u64::saturating_add);
    let projected = existing_total.saturating_add(added);
    if projected > max_total_slots {
        return Err(XlsError::Model(format!(
            "XLS workbook axis allocation budget exceeded ({projected} slots requested, limit {max_total_slots})"
        )));
    }
    let sh = wb
        .sheet_mut(sid)
        .ok_or_else(|| XlsError::Model("missing target XLS worksheet".to_string()))?;
    sh.ensure_grid_size(target_rows, target_cols)
        .map_err(|e| XlsError::Model(e.to_string()))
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

/// Actionable, user-facing error enum for `.xls` BIFF8/BIFF5 reading.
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

/// Reads a legacy Excel `.xls` (BIFF8/BIFF5) byte buffer with custom [`XlsLoadOptions`],
/// enforcing [`DEFAULT_MAX_TOTAL_AXIS_SLOTS`] across all worksheets.
pub fn read_xls_bytes_with_options(
    bytes: &[u8],
    opts: &XlsLoadOptions,
) -> Result<(Workbook, Vec<DeferredXlsFormula>), XlsError> {
    read_xls_bytes_with_axis_budget(bytes, opts, DEFAULT_MAX_TOTAL_AXIS_SLOTS)
}

/// Reads a legacy Excel `.xls` (BIFF8/BIFF5) byte buffer with custom [`XlsLoadOptions`] and an
/// explicit workbook-wide axis-slot allocation ceiling (`max_total_axis_slots`).
pub fn read_xls_bytes_with_axis_budget(
    bytes: &[u8],
    opts: &XlsLoadOptions,
    max_total_axis_slots: u64,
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
    let mut sheet_mappings: Vec<XlsSheetMapping> = Vec::with_capacity(sheets_meta.len());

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
            .add_sheet(safe_name.clone())
            .map_err(|e| XlsError::Model(e.to_string()))?;
        sheet_mappings.push(XlsSheetMapping {
            raw_name: meta.name.clone(),
            safe_name,
            sheet_id: sid,
        });
        if let Some(sh) = wb.sheet_mut(sid) {
            sh.visible = match meta.visible {
                SheetVisible::Visible => SheetVisibility::Visible,
                SheetVisible::Hidden => SheetVisibility::Hidden,
                SheetVisible::VeryHidden => SheetVisibility::VeryHidden,
            };
        }

        // Collect rows that contain valid formulas so our `DenseNumericRow` fast-path never skips
        // formula attachment, while rejecting `calamine` error diagnostic strings (`"Unrecognised
        // formula for cell ..."`) so cached BIFF8 values survive intact.
        let (f_start_row, f_start_col) = formula_range.start().unwrap_or((0, 0));
        let mut formula_rows: HashSet<u32> = HashSet::new();
        let mut sheet_formulas: Vec<(u32, u32, String)> = Vec::new();
        for (rel_r, rel_c, f_str) in formula_range.used_cells() {
            if !f_str.is_empty() && !is_calamine_diagnostic_formula(f_str) {
                let abs_r = f_start_row.saturating_add(rel_r as u32);
                let abs_c = f_start_col.saturating_add(rel_c as u32);
                if abs_r < EXCEL_MAX_ROWS && abs_c < EXCEL_MAX_COLS {
                    let cleaned = strip_xlfn_prefixes(f_str);
                    if !cleaned.trim().is_empty() && !is_calamine_diagnostic_formula(&cleaned) {
                        formula_rows.insert(abs_r);
                        sheet_formulas.push((abs_r, abs_c, cleaned));
                    }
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
                        ensure_xls_grid_size_budgeted(
                            &mut wb,
                            sid,
                            v_row.saturating_add(1),
                            start_col.saturating_add(dense_scratch.len() as u32),
                            max_total_axis_slots,
                        )?;
                        let sh = wb
                            .sheet_mut(sid)
                            .ok_or_else(|| XlsError::Model("missing target XLS worksheet".to_string()))?;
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
                        ensure_xls_grid_size_budgeted(
                            &mut wb,
                            sid,
                            v_row.saturating_add(1),
                            eff_start_col.saturating_add(opt_dense_scratch.len() as u32),
                            max_total_axis_slots,
                        )?;
                        let sh = wb
                            .sheet_mut(sid)
                            .ok_or_else(|| XlsError::Model("missing target XLS worksheet".to_string()))?;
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
                    ensure_xls_grid_size_budgeted(
                        &mut wb,
                        sid,
                        v_row.saturating_add(1),
                        max_col.saturating_add(1),
                        max_total_axis_slots,
                    )?;
                    let sh = wb
                        .sheet_mut(sid)
                        .ok_or_else(|| XlsError::Model("missing target XLS worksheet".to_string()))?;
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
            for (abs_r, abs_c, clean_formula) in sheet_formulas {
                ensure_xls_grid_size_budgeted(
                    &mut wb,
                    sid,
                    abs_r.saturating_add(1),
                    abs_c.saturating_add(1),
                    max_total_axis_slots,
                )?;
                let sh = wb
                    .sheet_mut(sid)
                    .ok_or_else(|| XlsError::Model("missing target XLS worksheet".to_string()))?;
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
            for dim in merges {
                let (r1, c1) = dim.start;
                let (r2, c2) = dim.end;
                let bot = r1.max(r2);
                let right = c1.max(c2);
                if bot < EXCEL_MAX_ROWS && right < EXCEL_MAX_COLS {
                    ensure_xls_grid_size_budgeted(
                        &mut wb,
                        sid,
                        bot.saturating_add(1),
                        right.saturating_add(1),
                        max_total_axis_slots,
                    )?;
                    let sh = wb
                        .sheet_mut(sid)
                        .ok_or_else(|| XlsError::Model("missing target XLS worksheet".to_string()))?;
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

    // Match longest sheet prefixes first so unquoted `calamine` 3D refs (`Đơn Hàng!A1`) are
    // quoted cleanly in both cell formulas and defined names.
    sheet_mappings.sort_by_key(|a| std::cmp::Reverse(a.raw_name.len()));
    for df in &mut all_formulas {
        df.formula = quote_unquoted_xls_sheet_refs_in_formula(&df.formula, &sheet_mappings);
    }

    for (raw_name, raw_formula) in raw_defined_names {
        if let Some(dn) = sanitize_xls_defined_name(&raw_name, &raw_formula, &sheet_mappings) {
            wb.set_defined_name(dn);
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

#[derive(Clone, Debug)]
struct XlsSheetMapping {
    raw_name: String,
    safe_name: String,
    sheet_id: SheetId,
}

fn is_calamine_diagnostic_formula(s: &str) -> bool {
    let trimmed = s.trim();
    trimmed.is_empty()
        || trimmed.starts_with("Unrecognised formula for cell")
        || trimmed.starts_with("Unrecognized formula for cell")
        || trimmed.starts_with("Unsupported ptg:")
        || trimmed.contains("Unsupported ptg:")
        || trimmed.eq_ignore_ascii_case("empty rgce")
        || trimmed
            .chars()
            .any(|ch| ch.is_control() && !matches!(ch, '\t' | '\n' | '\r'))
}

fn is_valid_xls_defined_name_ident(name: &str) -> bool {
    if name.is_empty() || name.encode_utf16().count() > 255 {
        return false;
    }
    if name.chars().any(|ch| ch.is_control() || ch.is_whitespace()) {
        return false;
    }
    let mut chars = name.chars();
    let Some(first) = chars.next() else {
        return false;
    };
    if !(first.is_alphabetic() || first == '_' || first == '\\') {
        return false;
    }
    if !chars.all(|ch| ch.is_alphanumeric() || matches!(ch, '_' | '.' | '\\' | '?')) {
        return false;
    }
    if name.eq_ignore_ascii_case("TRUE")
        || name.eq_ignore_ascii_case("FALSE")
        || name.eq_ignore_ascii_case("R")
        || name.eq_ignore_ascii_case("C")
    {
        return false;
    }
    if parse_a1_cell(name).is_some() || is_r1c1_cell_ident(name) {
        return false;
    }
    true
}

fn is_r1c1_cell_ident(name: &str) -> bool {
    let bytes = name.as_bytes();
    if !bytes.first().is_some_and(|b| b.eq_ignore_ascii_case(&b'R')) {
        return false;
    }
    let mut i = 1usize;
    while i < bytes.len() && bytes[i].is_ascii_digit() {
        i += 1;
    }
    if i >= bytes.len() || !bytes[i].eq_ignore_ascii_case(&b'C') {
        return false;
    }
    let c_start = i + 1;
    if c_start > bytes.len() {
        return false;
    }
    bytes[c_start..].iter().all(u8::is_ascii_digit) && (i > 1 || c_start < bytes.len())
}

fn is_valid_a1_or_axis_endpoint(token: &str) -> bool {
    let s = token.trim();
    if s.is_empty() {
        return false;
    }
    if parse_a1_cell(s).is_some() {
        return true;
    }
    let stripped = s.strip_prefix('$').unwrap_or(s);
    if stripped.is_empty() {
        return false;
    }
    if stripped.bytes().all(|b| b.is_ascii_digit()) {
        return stripped
            .parse::<u32>()
            .is_ok_and(|r| (1..=EXCEL_MAX_ROWS).contains(&r));
    }
    if stripped.bytes().all(|b| b.is_ascii_alphabetic()) {
        return col_letters_to_index(stripped).is_some();
    }
    false
}

fn is_valid_defined_name_ref_tail(tail: &str) -> bool {
    let t = tail.trim();
    if t.is_empty() || t.contains('#') {
        return false;
    }
    match t.split_once(':') {
        Some((a, b)) => is_valid_a1_or_axis_endpoint(a) && is_valid_a1_or_axis_endpoint(b),
        None => parse_a1_cell(t).is_some(),
    }
}

fn resolve_and_quote_xls_defined_name_ref(
    raw_formula: &str,
    mappings: &[XlsSheetMapping],
) -> Option<(SheetId, String)> {
    let cleaned = strip_xlfn_prefixes(raw_formula);
    let trimmed = cleaned.trim().strip_prefix('=').unwrap_or(cleaned.trim()).trim();
    if trimmed.is_empty() || is_calamine_diagnostic_formula(trimmed) || trimmed.contains("#REF") {
        return None;
    }

    if trimmed.starts_with('\'') {
        let bytes = trimmed.as_bytes();
        let mut i = 1usize;
        while i < bytes.len() {
            if bytes[i] == b'\'' {
                if i + 1 < bytes.len() && bytes[i + 1] == b'\'' {
                    i += 2;
                    continue;
                }
                if i + 1 < bytes.len() && bytes[i + 1] == b'!' {
                    let quoted_prefix = &trimmed[..=i];
                    let tail = &trimmed[i + 2..];
                    if !is_valid_defined_name_ref_tail(tail) {
                        return None;
                    }
                    let unquoted = unquote_sheet_name(quoted_prefix)?;
                    let m = mappings.iter().find(|m| {
                        m.raw_name == unquoted
                            || excel_names_eq_ignore_case(&m.raw_name, &unquoted)
                            || excel_names_eq_ignore_case(&m.safe_name, &unquoted)
                    })?;
                    return Some((
                        m.sheet_id,
                        format!("{}!{}", quote_sheet_name(&m.safe_name), tail.trim()),
                    ));
                }
                break;
            }
            i += 1;
        }
        return None;
    }

    for m in mappings {
        for cand in [m.raw_name.as_str(), m.safe_name.as_str()] {
            if let Some(after_prefix) = trimmed.get(cand.len()..) {
                if let Some(tail) = after_prefix.strip_prefix('!') {
                    let head = &trimmed[..cand.len()];
                    if (head == cand || excel_names_eq_ignore_case(head, cand))
                        && is_valid_defined_name_ref_tail(tail)
                    {
                        return Some((
                            m.sheet_id,
                            format!("{}!{}", quote_sheet_name(&m.safe_name), tail.trim()),
                        ));
                    }
                }
            }
        }
    }
    None
}

fn sanitize_xls_defined_name(
    raw_name: &str,
    raw_formula: &str,
    mappings: &[XlsSheetMapping],
) -> Option<DefinedName> {
    if raw_name.is_empty() {
        return None;
    }

    // BIFF8 `Lbl` built-in names (`fBuiltin = 1`) are stored as 1-byte codes `0x00..=0x0D`.
    // Map `0x06` (`Print_Area`) and `0x07` (`Print_Titles`) to their OOXML `_xlnm.*` equivalents
    // scoped to the resolved target worksheet (`localSheetId`), and drop `0x0D` (`_FilterDatabase`)
    // and legacy macro built-ins so Excel never encounters control-character or un-scoped names.
    if raw_name.len() == 1 && raw_name.as_bytes()[0] <= 0x0D {
        let builtin_ooxml = match raw_name.as_bytes()[0] {
            0x06 => "_xlnm.Print_Area",
            0x07 => "_xlnm.Print_Titles",
            _ => return None,
        };
        let (sid, quoted_formula) = resolve_and_quote_xls_defined_name_ref(raw_formula, mappings)?;
        return Some(DefinedName::new(builtin_ooxml, Some(sid), quoted_formula));
    }

    if strip_ascii_prefix_ignore_case(raw_name, "_xlnm.").is_some() {
        if raw_name.eq_ignore_ascii_case("_xlnm._FilterDatabase") {
            return None;
        }
        if raw_name.eq_ignore_ascii_case("_xlnm.Print_Area")
            || raw_name.eq_ignore_ascii_case("_xlnm.Print_Titles")
        {
            let (sid, quoted_formula) =
                resolve_and_quote_xls_defined_name_ref(raw_formula, mappings)?;
            return Some(DefinedName::new(raw_name, Some(sid), quoted_formula));
        }
    }

    if !is_valid_xls_defined_name_ident(raw_name) {
        return None;
    }

    let (_, quoted_formula) = resolve_and_quote_xls_defined_name_ref(raw_formula, mappings)?;
    Some(DefinedName::new(raw_name, None, quoted_formula))
}

fn is_formula_sheet_token_boundary(prev: Option<char>) -> bool {
    match prev {
        None => true,
        Some(ch) => matches!(
            ch,
            '(' | ',' | ';' | ':' | '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' | '{'
                | ' ' | '\t' | '\r' | '\n'
        ),
    }
}

fn quote_unquoted_xls_sheet_refs_in_formula(
    formula: &str,
    mappings: &[XlsSheetMapping],
) -> String {
    if !formula.contains('!') {
        return formula.to_string();
    }
    let mut out = String::with_capacity(formula.len() + 16);
    let bytes = formula.as_bytes();
    let mut i = 0usize;
    let mut prev_ch: Option<char> = None;

    while i < bytes.len() {
        let Some(ch) = formula[i..].chars().next() else {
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
                i += formula[i..].chars().next().map_or(1, char::len_utf8);
            }
            out.push_str(&formula[start..i]);
            prev_ch = Some('"');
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
                i += formula[i..].chars().next().map_or(1, char::len_utf8);
            }
            out.push_str(&formula[start..i]);
            prev_ch = out.chars().next_back();
            continue;
        }

        if is_formula_sheet_token_boundary(prev_ch) {
            // Collapse calamine deleted-sheet `#REF!A1` / `#REF!$A$1:$B$2` / `#REF!#REF!` -> `#REF!`
            if let Some(after_ref) = strip_ascii_prefix_ignore_case(&formula[i..], "#REF!") {
                if let Some(after_dup) = strip_ascii_prefix_ignore_case(after_ref, "#REF!") {
                    out.push_str("#REF!");
                    i = formula.len() - after_dup.len();
                    prev_ch = Some('!');
                    continue;
                }
                let ref_tail_len = after_ref
                    .bytes()
                    .take_while(|b| b.is_ascii_alphanumeric() || *b == b'$' || *b == b':')
                    .count();
                if ref_tail_len > 0 && is_valid_defined_name_ref_tail(&after_ref[..ref_tail_len]) {
                    out.push_str("#REF!");
                    i += 5 + ref_tail_len;
                    prev_ch = Some('!');
                    continue;
                }
            }

            let mut matched = false;
            for m in mappings {
                if let Some(rest) = formula[i..].strip_prefix(m.raw_name.as_str()) {
                    if rest.starts_with('!') {
                        let quoted = quote_sheet_name(&m.safe_name);
                        out.push_str(&quoted);
                        out.push('!');
                        i += m.raw_name.len() + 1;
                        prev_ch = Some('!');
                        matched = true;
                        break;
                    }
                }
            }
            if matched {
                continue;
            }
        }

        out.push(ch);
        i += ch.len_utf8();
        prev_ch = Some(ch);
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
