//! High-level headless [`Spreadsheet`] (aliased as [`WorkbookSession`]) session facade.

use std::collections::{HashMap, HashSet};
use std::fs;
use std::path::Path;
use std::sync::Arc;

use rspreadsheet_calc::{
    CalcGraph, CustomFunction, FormulaDialect, RecalcReport, SheetReferenceResolver,
    typed_formula_format,
};
use rspreadsheet_locale::{
    FormattedText, LocaleId, NumberCulture, builtin_num_fmt_code_for_locale, format_excel_text,
    format_excel_value_for_locale,
};
use rspreadsheet_model::{
    AxisMetric, BorderEdge, CellBorders, CellCoord, CellStyle, CellValue, ColId, DefinedName,
    EXCEL_MAX_COLS, EXCEL_MAX_ROWS, FormulaId, MergedRegion, RowId, SheetId, SheetStore,
    StringInterner, StyleId, VisualRect, Workbook, format_a1, quote_sheet_name,
};
use rspreadsheet_xlsx::{
    DeferredFormula, ExternalLinkCache, FormulaExport, FormulaExportSource, SpreadsheetFileFormat,
    UnsupportedContentReport, clear_unsupported_content, detect_format_magic,
    extract_external_link_count, extract_unsupported_content, extract_xf0_style,
    parse_external_link_cache, read_csv_streaming, read_xlsx_bytes, write_csv_bytes,
    write_xlsx_bytes_with_xf0,
};

use crate::address::{parse_cell_address, parse_range_address};
use crate::error::SpreadsheetError;
use crate::input::{ClassifiedInput, classify_user_input, is_explicit_text_style};
use crate::types::{
    BorderArea, CellData, CellErrorLocation, OpenOptions, SaveWarnings, SheetSummary, StylePatch,
    WorkbookSummary,
};

/// High-bit `FormulaId` base for unparseable OpenXML formulas preserved verbatim outside
/// `CalcGraph` so their IDs never collide with `CalcGraph`'s sequential `1..` IDs.
const VERBATIM_FORMULA_ID_BASE: u32 = 0x8000_0000;

/// Maximum cells mutated in a single `set_range_style` / `set_range_border` call to prevent OOM
/// on accidental full-sheet ranges such as `A1:XFD1048576`.
const MAX_BULK_STYLE_CELLS: u64 = 1_000_000;

#[derive(Clone, Debug)]
struct VerbatimFormula {
    fid: FormulaId,
    xml_formula: String,
    display_formula: String,
    is_dynamic_array: bool,
    is_cse_array: bool,
    array_ref: Option<VisualRect>,
    unshifted: bool,
}

#[derive(Clone, Debug)]
struct LoadedArrayMeta {
    is_cse_array: bool,
    loaded_is_dynamic_array: bool,
    loaded_array_ref: Option<VisualRect>,
}

struct CachedExternalResolver(ExternalLinkCache);

impl SheetReferenceResolver for CachedExternalResolver {
    fn resolve_sheet<'a>(&'a self, name: &str) -> Option<(&'a SheetStore, &'a StringInterner)> {
        self.0.resolve_sheet(name)
    }

    fn has_cached_cell(&self, name: &str, visual_row: u32, visual_col: u32) -> bool {
        self.0.has_cached_cell(name, visual_row, visual_col)
    }

    fn has_cached_range(
        &self,
        name: &str,
        rect: VisualRect,
        whole_cols: bool,
        whole_rows: bool,
    ) -> bool {
        self.0.has_cached_range(name, rect, whole_cols, whole_rows)
    }

    fn resolve_external_defined_name(&self, book_or_sheet: &str, name: &str) -> Option<String> {
        self.0.resolve_external_defined_name(book_or_sheet, name)
    }
}

struct ExportAdapter<'a> {
    wb: &'a Workbook,
    calc: &'a CalcGraph,
    loaded_array_meta: &'a HashMap<CellCoord, LoadedArrayMeta>,
    verbatim_formulas: &'a HashMap<CellCoord, VerbatimFormula>,
}

impl FormulaExportSource for ExportAdapter<'_> {
    fn formula_for_cell(&self, coord: CellCoord, formula_id: FormulaId) -> Option<FormulaExport> {
        if formula_id.0 >= VERBATIM_FORMULA_ID_BASE {
            let vrec = self.verbatim_formulas.get(&coord)?;
            if vrec.fid != formula_id {
                return None;
            }
            let spill_ref = if let Some(rect) = vrec.array_ref {
                Some(format_visual_rect_a1(rect))
            } else if vrec.is_cse_array {
                self.wb.sheet(coord.sheet).and_then(|sheet| {
                    let vr = sheet.rows.index_of(coord.row)?;
                    let vc = sheet.cols.index_of(coord.col)?;
                    Some(format_a1(vr, vc, false, false))
                })
            } else {
                None
            };
            return Some(FormulaExport {
                xml_formula: vrec.xml_formula.clone(),
                is_dynamic_array: vrec.is_dynamic_array,
                spill_ref,
            });
        }

        let mut exp = self.calc.formula_export(self.wb, formula_id)?;
        if let Some(meta) = self.loaded_array_meta.get(&coord) {
            if meta.loaded_is_dynamic_array {
                exp.is_dynamic_array = true;
            }
            if exp.spill_ref.is_none() {
                if let Some(rect) = meta.loaded_array_ref {
                    exp.spill_ref = Some(format_visual_rect_a1(rect));
                } else if !exp.is_dynamic_array && meta.is_cse_array {
                    if let Some(sheet) = self.wb.sheet(coord.sheet) {
                        if let (Some(vr), Some(vc)) = (
                            sheet.rows.index_of(coord.row),
                            sheet.cols.index_of(coord.col),
                        ) {
                            exp.spill_ref = Some(format_a1(vr, vc, false, false));
                        }
                    }
                }
            }
        }
        Some(FormulaExport {
            xml_formula: exp.xml_formula,
            is_dynamic_array: exp.is_dynamic_array,
            spill_ref: exp.spill_ref,
        })
    }
}

fn format_visual_rect_a1(rect: VisualRect) -> String {
    let start = format_a1(rect.top_row, rect.left_col, false, false);
    if rect.is_single_cell() {
        start
    } else {
        let end = format_a1(rect.bottom_row, rect.right_col, false, false);
        format!("{start}:{end}")
    }
}

/// High-level headless spreadsheet session wrapping RSpreadsheet's model, locale, calculation
/// graph, and lossless `.xlsx`/`.xls`/`.csv` codecs.
///
/// By default, every value or formula mutation incrementally recalculates affected dependents.
/// Call [`Self::pause_recalc`] (or [`Self::with_paused_recalc`]) when loading or updating large
/// batches of cells, then [`Self::resume_recalc`] to evaluate once in a single DAG pass.
pub struct Spreadsheet {
    wb: Workbook,
    calc: CalcGraph,
    locale: LocaleId,
    recalc_paused: bool,
    dirty_seeds: Vec<(SheetId, RowId, ColId)>,
    dirty_full: bool,
    verbatim_formulas: HashMap<CellCoord, VerbatimFormula>,
    loaded_array_meta: HashMap<CellCoord, LoadedArrayMeta>,
    pending_loaded_spill_ghosts: HashSet<CellCoord>,
    pending_loaded_spill_owners: HashMap<CellCoord, CellCoord>,
    preserved_cached_volatiles: HashSet<CellCoord>,
    xf0_style: Option<CellStyle>,
    external_link_count: u32,
    unshifted_warning_dismissed: bool,
}

/// Ergonomic alias for [`Spreadsheet`].
pub type WorkbookSession = Spreadsheet;

impl Default for Spreadsheet {
    fn default() -> Self {
        Self::new()
    }
}

impl Spreadsheet {
    /// Creates a new blank workbook with a single `"Sheet1"` worksheet using the default
    /// [`LocaleId::ViVn`] (`vi-VN`) locale.
    #[must_use]
    pub fn new() -> Self {
        Self::with_locale(LocaleId::ViVn)
    }

    /// Creates a new blank workbook with a single `"Sheet1"` worksheet configured for `locale`.
    #[must_use]
    pub fn with_locale(locale: LocaleId) -> Self {
        let wb = Workbook::new();
        let calc = CalcGraph::with_culture(locale.culture());
        Self {
            wb,
            calc,
            locale,
            recalc_paused: false,
            dirty_seeds: Vec::new(),
            dirty_full: false,
            verbatim_formulas: HashMap::new(),
            loaded_array_meta: HashMap::new(),
            pending_loaded_spill_ghosts: HashSet::new(),
            pending_loaded_spill_owners: HashMap::new(),
            preserved_cached_volatiles: HashSet::new(),
            xf0_style: None,
            external_link_count: 0,
            unshifted_warning_dismissed: false,
        }
    }

    /// Opens an `.xlsx` / `.xlsm` byte buffer with default [`OpenOptions`].
    pub fn from_xlsx_bytes(bytes: &[u8]) -> Result<Self, SpreadsheetError> {
        Self::from_xlsx_bytes_with_options(bytes, &OpenOptions::default())
    }

    /// Opens an `.xlsx` / `.xlsm` byte buffer with custom [`OpenOptions`].
    pub fn from_xlsx_bytes_with_options(
        bytes: &[u8],
        options: &OpenOptions,
    ) -> Result<Self, SpreadsheetError> {
        let mut load_opts = options.load_options.clone();
        load_opts.recalculate_on_load = options.recalculate_on_load;
        let (wb, deferred) = read_xlsx_bytes(bytes, &load_opts)?;
        Ok(Self::from_loaded_xlsx(wb, deferred, options))
    }

    /// Opens an `.xlsx` / `.xlsm` file from disk with default [`OpenOptions`].
    pub fn from_xlsx_file(path: impl AsRef<Path>) -> Result<Self, SpreadsheetError> {
        Self::from_xlsx_file_with_options(path, &OpenOptions::default())
    }

    /// Opens an `.xlsx` / `.xlsm` file from disk with custom [`OpenOptions`].
    pub fn from_xlsx_file_with_options(
        path: impl AsRef<Path>,
        options: &OpenOptions,
    ) -> Result<Self, SpreadsheetError> {
        let bytes = fs::read(path)?;
        Self::from_xlsx_bytes_with_options(&bytes, options)
    }

    /// Opens a legacy Excel `.xls` (BIFF8/BIFF5) byte buffer with default [`OpenOptions`].
    #[cfg(feature = "xls")]
    pub fn from_xls_bytes(bytes: &[u8]) -> Result<Self, SpreadsheetError> {
        Self::from_xls_bytes_with_options(bytes, &OpenOptions::default())
    }

    /// Opens a legacy Excel `.xls` (BIFF8/BIFF5) byte buffer with custom [`OpenOptions`].
    #[cfg(feature = "xls")]
    pub fn from_xls_bytes_with_options(
        bytes: &[u8],
        options: &OpenOptions,
    ) -> Result<Self, SpreadsheetError> {
        let xls_opts = rspreadsheet_io_xls::XlsLoadOptions {
            recalculate_on_load: options.recalculate_on_load,
            ..Default::default()
        };
        let (wb, xls_formulas) =
            rspreadsheet_io_xls::read_xls_bytes_with_options(bytes, &xls_opts)?;
        let deferred: Vec<DeferredFormula> = xls_formulas
            .into_iter()
            .map(|df| DeferredFormula {
                coord: df.coord,
                formula_id: df.formula_id,
                raw_xml_formula: df.formula.clone(),
                formula: df.formula,
                is_dynamic_array: false,
                array_ref: None,
                shared_group_index: None,
                needs_recalc: df.needs_recalc,
            })
            .collect();
        Ok(Self::from_loaded_xlsx(wb, deferred, options))
    }

    /// Opens a legacy Excel `.xls` file from disk.
    #[cfg(feature = "xls")]
    pub fn from_xls_file(path: impl AsRef<Path>) -> Result<Self, SpreadsheetError> {
        Self::from_xls_file_with_options(path, &OpenOptions::default())
    }

    /// Opens a legacy Excel `.xls` file from disk with custom [`OpenOptions`].
    #[cfg(feature = "xls")]
    pub fn from_xls_file_with_options(
        path: impl AsRef<Path>,
        options: &OpenOptions,
    ) -> Result<Self, SpreadsheetError> {
        let bytes = fs::read(path)?;
        Self::from_xls_bytes_with_options(&bytes, options)
    }

    /// Opens a `.csv` / `.tsv` byte buffer with default [`OpenOptions`].
    pub fn from_csv_bytes(bytes: &[u8]) -> Result<Self, SpreadsheetError> {
        Self::from_csv_bytes_with_options(bytes, &OpenOptions::default())
    }

    /// Opens a `.csv` / `.tsv` byte buffer with custom [`OpenOptions`].
    pub fn from_csv_bytes_with_options(
        bytes: &[u8],
        options: &OpenOptions,
    ) -> Result<Self, SpreadsheetError> {
        let wb = read_csv_streaming(bytes, &options.load_options)?;
        let calc = CalcGraph::with_culture(options.locale.culture());
        Ok(Self {
            wb,
            calc,
            locale: options.locale,
            recalc_paused: false,
            dirty_seeds: Vec::new(),
            dirty_full: false,
            verbatim_formulas: HashMap::new(),
            loaded_array_meta: HashMap::new(),
            pending_loaded_spill_ghosts: HashSet::new(),
            pending_loaded_spill_owners: HashMap::new(),
            preserved_cached_volatiles: HashSet::new(),
            xf0_style: None,
            external_link_count: 0,
            unshifted_warning_dismissed: false,
        })
    }

    /// Opens a `.csv` / `.tsv` file from disk.
    pub fn from_csv_file(path: impl AsRef<Path>) -> Result<Self, SpreadsheetError> {
        Self::from_csv_file_with_options(path, &OpenOptions::default())
    }

    /// Opens a `.csv` / `.tsv` file from disk with custom [`OpenOptions`].
    pub fn from_csv_file_with_options(
        path: impl AsRef<Path>,
        options: &OpenOptions,
    ) -> Result<Self, SpreadsheetError> {
        let bytes = fs::read(path)?;
        Self::from_csv_bytes_with_options(&bytes, options)
    }

    /// Auto-detects container format by magic bytes (`.xlsx`, `.xls`, or `.csv`) and opens the buffer.
    pub fn open_bytes(bytes: &[u8], options: &OpenOptions) -> Result<Self, SpreadsheetError> {
        match detect_format_magic(bytes) {
            SpreadsheetFileFormat::Xlsx => Self::from_xlsx_bytes_with_options(bytes, options),
            SpreadsheetFileFormat::Xls => {
                #[cfg(feature = "xls")]
                {
                    Self::from_xls_bytes_with_options(bytes, options)
                }
                #[cfg(not(feature = "xls"))]
                {
                    Err(SpreadsheetError::UnsupportedFormat(
                        "legacy .xls support requires compiling rspreadsheet with feature \"xls\""
                            .to_string(),
                    ))
                }
            }
            SpreadsheetFileFormat::Csv => Self::from_csv_bytes_with_options(bytes, options),
        }
    }

    /// Opens any supported spreadsheet file (`.xlsx`, `.xls`, or `.csv`) by sniffing its magic bytes.
    pub fn open_file(path: impl AsRef<Path>) -> Result<Self, SpreadsheetError> {
        Self::open_file_with_options(path, &OpenOptions::default())
    }

    /// Opens any supported spreadsheet file (`.xlsx`, `.xls`, or `.csv`) with custom [`OpenOptions`].
    pub fn open_file_with_options(
        path: impl AsRef<Path>,
        options: &OpenOptions,
    ) -> Result<Self, SpreadsheetError> {
        let bytes = fs::read(path)?;
        Self::open_bytes(&bytes, options)
    }

    fn from_loaded_xlsx(
        mut wb: Workbook,
        deferred: Vec<DeferredFormula>,
        options: &OpenOptions,
    ) -> Self {
        let xf0_style = extract_xf0_style(&wb);
        let external_link_count = extract_external_link_count(&wb);
        let ext_cache = parse_external_link_cache(&wb);

        let mut calc = CalcGraph::with_culture(options.locale.culture());
        if !ext_cache.is_empty() {
            calc.set_sheet_resolver(Some(Arc::new(CachedExternalResolver(ext_cache))));
        }

        let formula_coord_set: HashSet<CellCoord> = deferred.iter().map(|df| df.coord).collect();
        let mut verbatim_formulas = HashMap::new();
        let mut loaded_array_meta = HashMap::new();
        let mut loaded_spill_ghosts = HashSet::new();
        let mut loaded_spill_owners = HashMap::new();
        let mut formula_seeds = Vec::with_capacity(deferred.len());
        let mut bound_coords = HashSet::with_capacity(deferred.len());
        let mut next_verbatim_fid = VERBATIM_FORMULA_ID_BASE;

        for df in &deferred {
            let cell_tuple = (df.coord.sheet, df.coord.row, df.coord.col);
            if let Ok(fid) = calc.parse_and_bind(&wb, cell_tuple, &df.formula) {
                if let Some(sheet) = wb.sheet_mut(df.coord.sheet) {
                    sheet.set_formula(df.coord.row, df.coord.col, Some(fid));
                }
                // A plain `<f>` without `t="array"` or `XLDAPR` metadata was written by a pre-dynamic-array
                // formula: Excel evaluates it with implicit intersection and never spills it.
                calc.set_legacy_implicit_intersection(
                    fid,
                    !df.is_dynamic_array && df.array_ref.is_none(),
                );
                // The saved results of a spilled or Ctrl+Shift+Enter array belong to its first cell.
                if let Some(rect) = df.array_ref.filter(|rect| !rect.is_single_cell()) {
                    if let Some(sheet) = wb.sheet(df.coord.sheet) {
                        for vr in rect.top_row..=rect.bottom_row {
                            for vc in rect.left_col..=rect.right_col {
                                let Some((rid, cid)) = sheet.cell_ids_at(vr, vc) else {
                                    continue;
                                };
                                let c = CellCoord::new(df.coord.sheet, rid, cid);
                                if c != df.coord && !formula_coord_set.contains(&c) {
                                    loaded_spill_ghosts.insert(c);
                                    loaded_spill_owners.insert(c, df.coord);
                                }
                            }
                        }
                    }
                }
                if let (false, Some(rect)) = (df.is_dynamic_array, df.array_ref) {
                    calc.set_array_area(df.coord, rect.row_span(), rect.col_span());
                }
                let is_cse_array = !df.is_dynamic_array && df.array_ref.is_some();
                if is_cse_array || df.is_dynamic_array || df.array_ref.is_some() {
                    loaded_array_meta.insert(
                        df.coord,
                        LoadedArrayMeta {
                            is_cse_array,
                            loaded_is_dynamic_array: df.is_dynamic_array,
                            loaded_array_ref: df.array_ref,
                        },
                    );
                }
                bound_coords.insert(df.coord);
                formula_seeds.push(cell_tuple);
            } else {
                let trimmed = df.formula.trim();
                let xml_formula = trimmed.strip_prefix('=').unwrap_or(trimmed).to_string();
                if !xml_formula.is_empty() {
                    let vfid = FormulaId(next_verbatim_fid);
                    next_verbatim_fid = next_verbatim_fid.saturating_add(1);
                    if let Some(sheet) = wb.sheet_mut(df.coord.sheet) {
                        sheet.set_formula(df.coord.row, df.coord.col, Some(vfid));
                    }
                    verbatim_formulas.insert(
                        df.coord,
                        VerbatimFormula {
                            fid: vfid,
                            display_formula: format!("={xml_formula}"),
                            xml_formula,
                            is_dynamic_array: df.is_dynamic_array,
                            is_cse_array: !df.is_dynamic_array && df.array_ref.is_some(),
                            array_ref: df.array_ref,
                            unshifted: false,
                        },
                    );
                }
            }
        }

        let mut saved_ghost_values = Vec::with_capacity(loaded_spill_ghosts.len());
        for &g in &loaded_spill_ghosts {
            if let Some(sheet) = wb.sheet_mut(g.sheet) {
                let prev = sheet.get_value(g.row, g.col);
                if !prev.is_empty() {
                    saved_ghost_values.push((g, prev));
                    sheet.set_value(g.row, g.col, CellValue::Empty);
                }
            }
        }

        let preserved_cached_volatiles: HashSet<CellCoord> = if options.recalculate_on_load {
            HashSet::new()
        } else {
            deferred
                .iter()
                .filter(|df| !df.needs_recalc && calc.is_volatile_coord(df.coord))
                .map(|df| df.coord)
                .collect()
        };

        let any_uncached = deferred.iter().any(|df| df.needs_recalc);
        let (pending_loaded_spill_ghosts, pending_loaded_spill_owners) =
            if (options.recalculate_on_load || any_uncached) && !formula_seeds.is_empty() {
                if options.recalculate_on_load {
                    let _ = calc.recalculate_dirty(&mut wb, &formula_seeds);
                    (HashSet::new(), HashMap::new())
                } else {
                    let mut uncached_seeds = Vec::new();
                    for df in &deferred {
                        if df.needs_recalc {
                            if bound_coords.contains(&df.coord) {
                                uncached_seeds.push((df.coord.sheet, df.coord.row, df.coord.col));
                            }
                        } else if bound_coords.contains(&df.coord) {
                            calc.mark_loaded_formula_cached(df.coord);
                        }
                    }
                    let _ = calc.recalculate_dirty_excluding_volatiles(
                        &mut wb,
                        &uncached_seeds,
                        &preserved_cached_volatiles,
                    );
                    let mut kept_ghosts = HashSet::new();
                    let mut kept_owners = HashMap::new();
                    for (g, val) in saved_ghost_values {
                        if calc.is_spill_ghost((g.sheet, g.row, g.col)).is_none() {
                            if let Some(sheet) = wb.sheet_mut(g.sheet) {
                                if sheet.get_value(g.row, g.col).is_empty() {
                                    sheet.set_value(g.row, g.col, val);
                                    kept_ghosts.insert(g);
                                    if let Some(&owner) = loaded_spill_owners.get(&g) {
                                        kept_owners.insert(g, owner);
                                    }
                                }
                            }
                        }
                    }
                    (kept_ghosts, kept_owners)
                }
            } else {
                calc.mark_all_loaded_formulas_cached(&wb);
                for (g, val) in saved_ghost_values {
                    if let Some(sheet) = wb.sheet_mut(g.sheet) {
                        sheet.set_value(g.row, g.col, val);
                    }
                }
                (loaded_spill_ghosts, loaded_spill_owners)
            };

        let _ = calc.take_hidden_row_readers(&wb);

        Self {
            wb,
            calc,
            locale: options.locale,
            recalc_paused: false,
            dirty_seeds: Vec::new(),
            dirty_full: false,
            verbatim_formulas,
            loaded_array_meta,
            pending_loaded_spill_ghosts,
            pending_loaded_spill_owners,
            preserved_cached_volatiles,
            xf0_style,
            external_link_count,
            unshifted_warning_dismissed: false,
        }
    }

    /// Serializes this workbook to OpenXML `.xlsx` bytes, preserving Unknown Parts, `_xlfn.`
    /// prefixes, and `xl/metadata.xml` (`XLDAPR`) dynamic array metadata.
    pub fn to_xlsx_bytes(&self) -> Result<Vec<u8>, SpreadsheetError> {
        let adapter = ExportAdapter {
            wb: &self.wb,
            calc: &self.calc,
            loaded_array_meta: &self.loaded_array_meta,
            verbatim_formulas: &self.verbatim_formulas,
        };
        let bytes = write_xlsx_bytes_with_xf0(&self.wb, &adapter, self.xf0_style.as_ref())?;
        Ok(bytes)
    }

    /// Saves this workbook to an `.xlsx` file on disk atomically (sibling temp file + `fsync` + rename).
    pub fn save_xlsx(&self, path: impl AsRef<Path>) -> Result<(), SpreadsheetError> {
        let bytes = self.to_xlsx_bytes()?;
        crate::atomic_io::atomic_write_file(path, &bytes)?;
        Ok(())
    }

    /// Exports worksheet `sheet` to RFC 4180 CSV/TSV bytes.
    pub fn to_csv_bytes(
        &self,
        sheet: usize,
        delimiter: u8,
        utf8_bom: bool,
    ) -> Result<Vec<u8>, SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        let sep = if delimiter == 0 { b',' } else { delimiter };
        Ok(write_csv_bytes(&self.wb, sid, sep, utf8_bom))
    }

    /// Saves worksheet `sheet` to a `.csv` / `.tsv` file on disk atomically (sibling temp file + `fsync` + rename).
    pub fn save_csv(
        &self,
        sheet: usize,
        path: impl AsRef<Path>,
        delimiter: u8,
        utf8_bom: bool,
    ) -> Result<(), SpreadsheetError> {
        let bytes = self.to_csv_bytes(sheet, delimiter, utf8_bom)?;
        crate::atomic_io::atomic_write_file(path, &bytes)?;
        Ok(())
    }

    /// Returns the active display and input-parsing [`LocaleId`].
    #[inline]
    #[must_use]
    pub const fn locale(&self) -> LocaleId {
        self.locale
    }

    /// Switches the active [`LocaleId`] for formatting and formula display/parsing.
    pub fn set_locale(&mut self, locale: LocaleId) {
        self.locale = locale;
        self.calc.set_culture(locale.culture());
    }

    /// Returns the active [`NumberCulture`] derived from [`Self::locale`].
    #[inline]
    #[must_use]
    pub const fn culture(&self) -> NumberCulture {
        self.locale.culture()
    }

    /// Returns `true` if the workbook uses Excel's 1904 date system.
    #[inline]
    #[must_use]
    pub const fn date_system_1904(&self) -> bool {
        self.wb.date_system_1904
    }

    /// Sets whether the workbook uses Excel's 1904 date system.
    pub fn set_date_system_1904(&mut self, is_1904: bool) {
        self.wb.date_system_1904 = is_1904;
    }

    /// Sets the deterministic Unix epoch clock in milliseconds used by `NOW()` and `TODAY()`.
    pub fn set_clock_unix_ms(&mut self, unix_ms: f64) {
        if unix_ms.is_finite() && unix_ms >= 0.0 {
            self.calc.set_clock_unix_ms(unix_ms);
        }
    }

    /// Sets the local timezone offset in minutes relative to UTC (clamped to `-720..=840`).
    pub fn set_timezone_offset_minutes(&mut self, offset_minutes: i32) {
        self.calc
            .set_timezone_offset_minutes(offset_minutes.clamp(-720, 840));
    }

    /// Seeds the deterministic PRNG backing `RAND`, `RANDBETWEEN`, and `RANDARRAY`.
    pub fn set_random_seed(&mut self, seed: u64) {
        self.calc.set_random_seed(seed);
    }

    /// Registers a custom Rust formula function (matched case-insensitively).
    pub fn register_custom_function(&mut self, name: &str, handler: Box<dyn CustomFunction>) {
        self.calc.register_custom_function(name, handler);
    }

    /// Inserts or updates a workbook- or sheet-scoped [`DefinedName`].
    pub fn set_defined_name(&mut self, def: DefinedName) {
        self.wb.set_defined_name(def);
    }

    /// Returns the number of worksheets in the workbook.
    #[inline]
    #[must_use]
    pub fn sheet_count(&self) -> usize {
        self.wb.sheets.len()
    }

    /// Returns worksheet names in tab order.
    #[must_use]
    pub fn sheet_names(&self) -> Vec<String> {
        self.wb.sheets.iter().map(|s| s.name.clone()).collect()
    }

    /// Resolves a worksheet name (case-insensitive, Excel-compatible) to its 0-based tab index.
    #[must_use]
    pub fn sheet_index(&self, name: &str) -> Option<usize> {
        let target = self.wb.sheet_id_by_name(name)?;
        self.wb.sheets.iter().position(|s| s.id == target)
    }

    /// Returns the 0-based index of the currently active worksheet.
    #[must_use]
    pub fn active_sheet_index(&self) -> usize {
        self.wb
            .sheets
            .iter()
            .position(|s| s.id == self.wb.active_sheet)
            .unwrap_or(0)
    }

    /// Sets the active worksheet by 0-based index.
    pub fn set_active_sheet(&mut self, sheet: usize) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        self.wb.active_sheet = sid;
        Ok(())
    }

    /// Sets the active worksheet by name (case-insensitive).
    pub fn set_active_sheet_by_name(&mut self, name: &str) -> Result<(), SpreadsheetError> {
        let idx = self
            .sheet_index(name)
            .ok_or_else(|| SpreadsheetError::SheetNotFound(name.to_string()))?;
        self.set_active_sheet(idx)
    }

    /// Adds a new worksheet with a validated, unique Excel name and returns its 0-based index.
    pub fn add_sheet(&mut self, name: impl Into<String>) -> Result<usize, SpreadsheetError> {
        let _sid = self.wb.add_sheet(name)?;
        Ok(self.wb.sheets.len().saturating_sub(1))
    }

    /// Renames worksheet `sheet` after validating Excel name constraints and uniqueness.
    pub fn rename_sheet(
        &mut self,
        sheet: usize,
        new_name: impl Into<String>,
    ) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        self.wb.rename_sheet(sid, new_name)?;
        self.mark_all_verbatim_unshifted();
        self.schedule_full_recalc();
        Ok(())
    }

    /// Deletes worksheet `sheet` (preventing removal of the last visible worksheet) and cleans up
    /// formulas bound to it.
    pub fn delete_sheet(&mut self, sheet: usize) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        let coords_on_sheet: Vec<CellCoord> = self
            .wb
            .sheet(sid)
            .map(|sh| {
                sh.iter_populated_cells()
                    .into_iter()
                    .filter_map(|(_, _, rid, cid, view)| {
                        view.formula.map(|_| CellCoord::new(sid, rid, cid))
                    })
                    .collect()
            })
            .unwrap_or_default();

        // Validate removal constraints before detaching formulas so a rejected deletion
        // (e.g. attempting to delete the last visible sheet) leaves state untouched.
        let remaining_visible = self
            .wb
            .sheets
            .iter()
            .filter(|s| s.id != sid && s.visible == rspreadsheet_model::SheetVisibility::Visible)
            .count();
        if remaining_visible == 0 {
            return Err(SpreadsheetError::Workbook(
                rspreadsheet_model::WorkbookError::CannotRemoveLastVisibleSheet,
            ));
        }

        for coord in coords_on_sheet {
            self.calc
                .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
            self.verbatim_formulas.remove(&coord);
            self.loaded_array_meta.remove(&coord);
            self.preserved_cached_volatiles.remove(&coord);
        }
        self.pending_loaded_spill_ghosts.retain(|c| c.sheet != sid);
        self.pending_loaded_spill_owners
            .retain(|c, owner| c.sheet != sid && owner.sheet != sid);
        self.dirty_seeds.retain(|&(s, _, _)| s != sid);

        let _removed = self.wb.remove_sheet(sid)?;
        self.mark_all_verbatim_unshifted();
        self.schedule_full_recalc();
        Ok(())
    }

    /// Returns the used visual bounding rectangle of worksheet `sheet`, or `None` if empty.
    pub fn used_bounds(&self, sheet: usize) -> Result<Option<VisualRect>, SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        Ok(self.wb.sheet(sid).and_then(SheetStore::used_visual_bounds))
    }

    /// Pauses automatic recalculation after cell mutations until [`Self::resume_recalc`] is called.
    #[inline]
    pub fn pause_recalc(&mut self) {
        self.recalc_paused = true;
    }

    /// Returns `true` while automatic recalculation is paused.
    #[inline]
    #[must_use]
    pub const fn is_recalc_paused(&self) -> bool {
        self.recalc_paused
    }

    /// Resumes automatic recalculation and immediately evaluates all formulas dirtied while paused.
    pub fn resume_recalc(&mut self) -> RecalcReport {
        self.recalc_paused = false;
        self.recalculate_pending()
    }

    /// Executes `f` with automatic recalculation paused, then resumes and recalculates once.
    pub fn with_paused_recalc<F, R>(&mut self, f: F) -> (R, RecalcReport)
    where
        F: FnOnce(&mut Self) -> R,
    {
        let was_paused = self.recalc_paused;
        self.recalc_paused = true;
        let out = f(self);
        self.recalc_paused = was_paused;
        let report = if was_paused {
            RecalcReport::default()
        } else {
            self.recalculate_pending()
        };
        (out, report)
    }

    /// Forces a full recalculation of every formula in the workbook (including volatile formulas).
    pub fn recalculate(&mut self) -> RecalcReport {
        self.flush_pending_loaded_spill_ghosts();
        self.preserved_cached_volatiles.clear();
        self.dirty_seeds.clear();
        self.dirty_full = false;
        self.calc.recalculate_all(&mut self.wb)
    }

    /// Evaluates only formulas dirtied since the last recalculation pass.
    pub fn recalculate_dirty(&mut self) -> RecalcReport {
        self.recalculate_pending()
    }

    fn recalculate_pending(&mut self) -> RecalcReport {
        if self.dirty_full {
            return self.recalculate();
        }
        if self.dirty_seeds.is_empty() {
            return RecalcReport::default();
        }
        self.flush_pending_loaded_spill_ghosts();
        self.preserved_cached_volatiles.clear();
        let seeds = std::mem::take(&mut self.dirty_seeds);
        self.calc.recalculate_dirty(&mut self.wb, &seeds)
    }

    fn finish_mutation_seed(&mut self, seed: (SheetId, RowId, ColId)) {
        if self.recalc_paused {
            self.dirty_seeds.push(seed);
        } else {
            self.flush_pending_loaded_spill_ghosts();
            self.preserved_cached_volatiles.clear();
            let _ = self.calc.recalculate_dirty(&mut self.wb, &[seed]);
        }
    }

    fn schedule_full_recalc(&mut self) {
        if self.recalc_paused {
            self.dirty_full = true;
        } else {
            let _ = self.recalculate();
        }
    }

    /// Recalculates the formulas that inserting or removing rows or columns of `sheet` can change.
    fn recalculate_after_shift(&mut self, sheet: SheetId) {
        if self.recalc_paused || self.dirty_full || !self.dirty_seeds.is_empty() {
            self.schedule_full_recalc();
            return;
        }
        self.flush_pending_loaded_spill_ghosts();
        self.preserved_cached_volatiles.clear();
        let _ = self.calc.recalculate_after_shift(&mut self.wb, sheet);
    }

    fn flush_pending_loaded_spill_ghosts(&mut self) {
        if self.pending_loaded_spill_ghosts.is_empty() {
            return;
        }
        let ghosts = std::mem::take(&mut self.pending_loaded_spill_ghosts);
        let owners = std::mem::take(&mut self.pending_loaded_spill_owners);
        let mut touched_owners = HashSet::new();
        for g in ghosts {
            if let Some(sheet) = self.wb.sheet_mut(g.sheet) {
                sheet.set_value(g.row, g.col, CellValue::Empty);
            }
            if let Some(owner) = owners.get(&g).copied() {
                touched_owners.insert(owner);
            }
        }
        for owner in touched_owners {
            self.calc.mark_loaded_formula_needs_eval(owner);
        }
    }

    fn mark_all_verbatim_unshifted(&mut self) {
        for vrec in self.verbatim_formulas.values_mut() {
            vrec.unshifted = true;
        }
        self.unshifted_warning_dismissed = false;
    }

    /// Writes a typed [`CellData`] value to `(sheet, row, col)` (0-based), replacing any formula
    /// previously bound to that cell.
    pub fn set_value(
        &mut self,
        sheet: usize,
        row: u32,
        col: u32,
        value: impl Into<CellData>,
    ) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        let (rid, cid) = self.ensure_cell_ids(sid, row, col)?;
        let coord = CellCoord::new(sid, rid, cid);
        self.clear_cell_formula_binding(coord);

        let model_val = self.cell_data_to_model(value.into())?;
        if let Some(store) = self.wb.sheet_mut(sid) {
            store.set_value(rid, cid, model_val);
        }
        self.finish_mutation_seed((sid, rid, cid));
        Ok(())
    }

    /// Writes a typed [`CellData`] value to an A1 address (`"Sheet1!B2"`, `"A1"` on active sheet).
    pub fn set_value_a1(
        &mut self,
        address: &str,
        value: impl Into<CellData>,
    ) -> Result<(), SpreadsheetError> {
        let parsed = parse_cell_address(address)?;
        let sheet = self.resolve_optional_sheet(parsed.sheet.as_deref())?;
        self.set_value(sheet, parsed.row, parsed.col, value)
    }

    /// Parses and applies user-style text input to `(sheet, row, col)`:
    ///
    /// - Leading `'='` installs and evaluates a formula.
    /// - Leading `'\''` forces literal text with text (`@`) number format.
    /// - Numbers, percentages (`"12,5%"`), dates, times, booleans (`TRUE`/`FALSE`), and error
    ///   literals (`#N/A`) are classified according to [`Self::locale`].
    /// - Leading-zero digit strings (`"0518431563"`) are preserved as text.
    pub fn set_input(
        &mut self,
        sheet: usize,
        row: u32,
        col: u32,
        input: &str,
    ) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        let (rid, cid) = self.ensure_cell_ids(sid, row, col)?;
        let coord = CellCoord::new(sid, rid, cid);

        let cur_style_id = self
            .wb
            .sheet(sid)
            .map_or(StyleId::DEFAULT, |s| s.get_style(rid, cid));
        let (is_text_cell, is_general_num_fmt) = {
            let cur_style = self.wb.styles.get(cur_style_id);
            (
                is_explicit_text_style(cur_style),
                cur_style.num_fmt_id == 0 && cur_style.num_fmt_code.is_none(),
            )
        };

        let classified = classify_user_input(
            input,
            &self.locale.culture(),
            self.wb.date_system_1904,
            is_text_cell,
        );

        match classified {
            ClassifiedInput::Empty => {
                self.clear_cell_formula_binding(coord);
                if let Some(store) = self.wb.sheet_mut(sid) {
                    store.set_value(rid, cid, CellValue::Empty);
                }
            }
            ClassifiedInput::Formula(raw_formula) => {
                self.install_formula_at(coord, &raw_formula)?;
                let format = is_general_num_fmt
                    .then(|| self.calc.formula_id_at((sid, rid, cid)))
                    .flatten()
                    .and_then(|fid| self.calc.ast_of(fid))
                    .and_then(|ast| {
                        typed_formula_format(&self.wb, &self.locale.culture(), sid, ast)
                    });
                if let Some((id, code)) = format {
                    let style = self.wb.styles.try_modify(cur_style_id, |s| {
                        s.num_fmt_id = id;
                        s.num_fmt_code = code;
                    })?;
                    if let Some(store) = self.wb.sheet_mut(sid) {
                        store.set_style(rid, cid, style);
                    }
                }
            }
            ClassifiedInput::Number { value, auto_format } => {
                self.clear_cell_formula_binding(coord);
                let mut target_style = None;
                if let Some((fmt_id, fmt_code)) = auto_format {
                    if is_general_num_fmt {
                        let new_sid = self.wb.styles.try_modify(cur_style_id, |s| {
                            s.num_fmt_id = fmt_id;
                            s.num_fmt_code = fmt_code.map(str::to_string);
                        })?;
                        target_style = Some(new_sid);
                    }
                }
                if let Some(store) = self.wb.sheet_mut(sid) {
                    store.set_value(rid, cid, CellValue::from_f64(value));
                    if let Some(new_sid) = target_style {
                        store.set_style(rid, cid, new_sid);
                    }
                }
            }
            ClassifiedInput::Bool(b) => {
                self.clear_cell_formula_binding(coord);
                if let Some(store) = self.wb.sheet_mut(sid) {
                    store.set_value(rid, cid, CellValue::Bool(b));
                }
            }
            ClassifiedInput::Error(err) => {
                self.clear_cell_formula_binding(coord);
                if let Some(store) = self.wb.sheet_mut(sid) {
                    store.set_value(rid, cid, CellValue::Error(err));
                }
            }
            ClassifiedInput::Text {
                text,
                force_text_format,
            } => {
                self.clear_cell_formula_binding(coord);
                let str_id = self.wb.strings.try_intern(&text)?;
                let mut target_style = None;
                if force_text_format && !is_text_cell {
                    let new_sid = self.wb.styles.try_modify(cur_style_id, |s| {
                        s.num_fmt_id = 49;
                        s.num_fmt_code = Some("@".to_string());
                    })?;
                    target_style = Some(new_sid);
                }
                if let Some(store) = self.wb.sheet_mut(sid) {
                    store.set_value(rid, cid, CellValue::Text(str_id));
                    if let Some(new_sid) = target_style {
                        store.set_style(rid, cid, new_sid);
                    }
                }
            }
        }

        self.finish_mutation_seed((sid, rid, cid));
        Ok(())
    }

    /// Parses and applies user-style text input to an A1 address (`"Sheet1!B2"`, `"A1"`).
    pub fn set_input_a1(&mut self, address: &str, input: &str) -> Result<(), SpreadsheetError> {
        let parsed = parse_cell_address(address)?;
        let sheet = self.resolve_optional_sheet(parsed.sheet.as_deref())?;
        self.set_input(sheet, parsed.row, parsed.col, input)
    }

    /// Installs and evaluates an Excel formula at `(sheet, row, col)` (leading `'='` is optional).
    ///
    /// Accepts both localized formula separators for [`Self::locale`] (e.g. `=SUM(A1;B1)` in
    /// `vi-VN`) and standard OpenXML/English separators (`=SUM(A1,B1)`).
    pub fn set_formula(
        &mut self,
        sheet: usize,
        row: u32,
        col: u32,
        formula: &str,
    ) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        let (rid, cid) = self.ensure_cell_ids(sid, row, col)?;
        let coord = CellCoord::new(sid, rid, cid);
        self.install_formula_at(coord, formula)?;
        self.finish_mutation_seed((sid, rid, cid));
        Ok(())
    }

    /// Installs and evaluates an Excel formula at an A1 address (`"Sheet1!C1"`, `"C1"`).
    pub fn set_formula_a1(&mut self, address: &str, formula: &str) -> Result<(), SpreadsheetError> {
        let parsed = parse_cell_address(address)?;
        let sheet = self.resolve_optional_sheet(parsed.sheet.as_deref())?;
        self.set_formula(sheet, parsed.row, parsed.col, formula)
    }

    /// Clears the value and formula of `(sheet, row, col)` while preserving cell formatting.
    pub fn clear_cell(
        &mut self,
        sheet: usize,
        row: u32,
        col: u32,
    ) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        if row >= EXCEL_MAX_ROWS || col >= EXCEL_MAX_COLS {
            return Err(SpreadsheetError::CellOutOfBounds { row, col });
        }
        let ids = self.wb.sheet(sid).and_then(|s| s.cell_ids_at(row, col));
        let Some((rid, cid)) = ids else {
            return Ok(());
        };
        let coord = CellCoord::new(sid, rid, cid);
        self.clear_cell_formula_binding(coord);
        if let Some(store) = self.wb.sheet_mut(sid) {
            store.set_value(rid, cid, CellValue::Empty);
        }
        self.finish_mutation_seed((sid, rid, cid));
        Ok(())
    }

    /// Clears the value and formula of an A1 cell address.
    pub fn clear_a1(&mut self, address: &str) -> Result<(), SpreadsheetError> {
        let parsed = parse_cell_address(address)?;
        let sheet = self.resolve_optional_sheet(parsed.sheet.as_deref())?;
        self.clear_cell(sheet, parsed.row, parsed.col)
    }

    /// Reads the typed [`CellData`] value of `(sheet, row, col)`.
    pub fn get_value(
        &self,
        sheet: usize,
        row: u32,
        col: u32,
    ) -> Result<CellData, SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        if row >= EXCEL_MAX_ROWS || col >= EXCEL_MAX_COLS {
            return Err(SpreadsheetError::CellOutOfBounds { row, col });
        }
        let val = self
            .wb
            .sheet(sid)
            .map_or(CellValue::Empty, |s| s.get_value_at(row, col));
        Ok(self.model_to_cell_data(&val))
    }

    /// Reads the typed [`CellData`] value of an A1 cell address (`"Sheet1!B2"`, `"B2"`).
    pub fn get_value_a1(&self, address: &str) -> Result<CellData, SpreadsheetError> {
        let parsed = parse_cell_address(address)?;
        let sheet = self.resolve_optional_sheet(parsed.sheet.as_deref())?;
        self.get_value(sheet, parsed.row, parsed.col)
    }

    /// Returns the locale-formatted display text (and optional SSF section color such as `[Red]`)
    /// of `(sheet, row, col)`.
    pub fn get_formatted_with_color(
        &self,
        sheet: usize,
        row: u32,
        col: u32,
    ) -> Result<FormattedText, SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        if row >= EXCEL_MAX_ROWS || col >= EXCEL_MAX_COLS {
            return Err(SpreadsheetError::CellOutOfBounds { row, col });
        }
        let Some(store) = self.wb.sheet(sid) else {
            return Ok(FormattedText::plain(String::new()));
        };
        let Some((rid, cid)) = store.cell_ids_at(row, col) else {
            return Ok(FormattedText::plain(String::new()));
        };
        let view = store.get_cell(rid, cid);
        let style = self.wb.styles.get(view.style);
        let fmt_code = style
            .num_fmt_code
            .as_deref()
            .or_else(|| builtin_num_fmt_code_for_locale(style.num_fmt_id, self.locale))
            .unwrap_or("General");

        let formatted = match view.value {
            CellValue::Empty => FormattedText::plain(String::new()),
            CellValue::Bool(true) => FormattedText::plain("TRUE"),
            CellValue::Bool(false) => FormattedText::plain("FALSE"),
            CellValue::Error(err) => FormattedText::plain(err.as_str()),
            CellValue::Text(str_id) => {
                let raw = self.wb.strings.get(str_id);
                format_excel_text(raw, fmt_code)
            }
            CellValue::Number(n) => {
                format_excel_value_for_locale(n, fmt_code, self.locale, self.wb.date_system_1904)
            }
        };
        Ok(formatted)
    }

    /// Returns the locale-formatted display text and optional SSF section color for an A1 address.
    pub fn get_formatted_with_color_a1(
        &self,
        address: &str,
    ) -> Result<FormattedText, SpreadsheetError> {
        let parsed = parse_cell_address(address)?;
        let sheet = self.resolve_optional_sheet(parsed.sheet.as_deref())?;
        self.get_formatted_with_color(sheet, parsed.row, parsed.col)
    }

    /// Returns the locale-formatted display text of `(sheet, row, col)`.
    pub fn get_formatted(
        &self,
        sheet: usize,
        row: u32,
        col: u32,
    ) -> Result<String, SpreadsheetError> {
        Ok(self.get_formatted_with_color(sheet, row, col)?.text)
    }

    /// Returns the locale-formatted display text of an A1 cell address.
    pub fn get_formatted_a1(&self, address: &str) -> Result<String, SpreadsheetError> {
        Ok(self.get_formatted_with_color_a1(address)?.text)
    }

    /// Returns the formula text (with leading `'='`) bound to `(sheet, row, col)`, or `None`.
    pub fn get_formula(
        &self,
        sheet: usize,
        row: u32,
        col: u32,
    ) -> Result<Option<String>, SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        if row >= EXCEL_MAX_ROWS || col >= EXCEL_MAX_COLS {
            return Err(SpreadsheetError::CellOutOfBounds { row, col });
        }
        let Some(store) = self.wb.sheet(sid) else {
            return Ok(None);
        };
        let Some((rid, cid)) = store.cell_ids_at(row, col) else {
            return Ok(None);
        };
        let Some(fid) = store.get_formula(rid, cid) else {
            return Ok(None);
        };
        let coord = CellCoord::new(sid, rid, cid);
        if fid.0 >= VERBATIM_FORMULA_ID_BASE {
            return Ok(self
                .verbatim_formulas
                .get(&coord)
                .map(|v| v.display_formula.clone()));
        }
        let text = self
            .calc
            .format_formula(&self.wb, fid, FormulaDialect::DisplayLocale);
        if text.is_empty() {
            Ok(None)
        } else if text.starts_with('=') {
            Ok(Some(text))
        } else {
            Ok(Some(format!("={text}")))
        }
    }

    /// Returns the formula text (with leading `'='`) bound to an A1 cell address, or `None`.
    pub fn get_formula_a1(&self, address: &str) -> Result<Option<String>, SpreadsheetError> {
        let parsed = parse_cell_address(address)?;
        let sheet = self.resolve_optional_sheet(parsed.sheet.as_deref())?;
        self.get_formula(sheet, parsed.row, parsed.col)
    }

    /// Returns the resolved [`CellStyle`] of `(sheet, row, col)`.
    pub fn get_style(
        &self,
        sheet: usize,
        row: u32,
        col: u32,
    ) -> Result<CellStyle, SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        if row >= EXCEL_MAX_ROWS || col >= EXCEL_MAX_COLS {
            return Err(SpreadsheetError::CellOutOfBounds { row, col });
        }
        let style_id = self
            .wb
            .sheet(sid)
            .and_then(|s| s.cell_ids_at(row, col).map(|(r, c)| s.get_style(r, c)))
            .unwrap_or(StyleId::DEFAULT);
        Ok(self.wb.styles.get(style_id).clone())
    }

    /// Returns the resolved [`CellStyle`] of an A1 cell address.
    pub fn get_style_a1(&self, address: &str) -> Result<CellStyle, SpreadsheetError> {
        let parsed = parse_cell_address(address)?;
        let sheet = self.resolve_optional_sheet(parsed.sheet.as_deref())?;
        self.get_style(sheet, parsed.row, parsed.col)
    }

    /// Applies `patch` across every cell in `rect` on worksheet `sheet`.
    pub fn set_range_style(
        &mut self,
        sheet: usize,
        rect: VisualRect,
        patch: &StylePatch,
    ) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        Self::validate_rect_bounds(rect, true)?;
        self.ensure_grid_for_rect(sid, rect)?;

        let mut cache: HashMap<StyleId, StyleId> = HashMap::new();
        for vr in rect.top_row..=rect.bottom_row {
            for vc in rect.left_col..=rect.right_col {
                let Some((rid, cid, cur_sid)) = self.wb.sheet(sid).and_then(|s| {
                    let (r, c) = s.cell_ids_at(vr, vc)?;
                    Some((r, c, s.get_style(r, c)))
                }) else {
                    continue;
                };
                let next_sid = if let Some(&mapped) = cache.get(&cur_sid) {
                    mapped
                } else {
                    let created = self.wb.styles.try_modify(cur_sid, |st| patch.apply_to(st))?;
                    cache.insert(cur_sid, created);
                    created
                };
                if next_sid != cur_sid {
                    if let Some(store) = self.wb.sheet_mut(sid) {
                        store.set_style(rid, cid, next_sid);
                    }
                }
            }
        }
        Ok(())
    }

    /// Applies `patch` across an A1 range (`"Sheet1!A1:D1"`, `"A1:C10"`).
    pub fn set_range_style_a1(
        &mut self,
        range: &str,
        patch: &StylePatch,
    ) -> Result<(), SpreadsheetError> {
        let parsed = parse_range_address(range)?;
        let sheet = self.resolve_optional_sheet(parsed.sheet.as_deref())?;
        self.set_range_style(sheet, parsed.rect, patch)
    }

    /// Resets formatting on every cell in `rect` to [`StyleId::DEFAULT`] while preserving values
    /// and formulas.
    pub fn clear_range_style(
        &mut self,
        sheet: usize,
        rect: VisualRect,
    ) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        Self::validate_rect_bounds(rect, true)?;
        let Some(store) = self.wb.sheet_mut(sid) else {
            return Ok(());
        };
        let max_r = rect.bottom_row.min(store.rows.len().saturating_sub(1));
        let max_c = rect.right_col.min(store.cols.len().saturating_sub(1));
        if rect.top_row > max_r || rect.left_col > max_c {
            return Ok(());
        }
        for vr in rect.top_row..=max_r {
            let Some(rid) = store.rows.id_at(vr) else {
                continue;
            };
            for vc in rect.left_col..=max_c {
                let Some(cid) = store.cols.id_at(vc) else {
                    continue;
                };
                if store.get_style(rid, cid) != StyleId::DEFAULT {
                    store.set_style(rid, cid, StyleId::DEFAULT);
                }
            }
        }
        Ok(())
    }

    /// Applies a 10-mode [`BorderArea`] border placement with `edge` onto `rect` of worksheet `sheet`.
    pub fn set_range_border(
        &mut self,
        sheet: usize,
        rect: VisualRect,
        area: BorderArea,
        edge: BorderEdge,
    ) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        Self::validate_rect_bounds(rect, true)?;
        self.ensure_grid_for_rect(sid, rect)?;

        let mut cache: HashMap<(StyleId, u8), StyleId> = HashMap::new();
        for vr in rect.top_row..=rect.bottom_row {
            for vc in rect.left_col..=rect.right_col {
                let mask = border_edge_mask(rect, vr, vc, area);
                if mask == 0 {
                    continue;
                }
                let Some((rid, cid, cur_sid)) = self.wb.sheet(sid).and_then(|s| {
                    let (r, c) = s.cell_ids_at(vr, vc)?;
                    Some((r, c, s.get_style(r, c)))
                }) else {
                    continue;
                };
                let next_sid = if let Some(&mapped) = cache.get(&(cur_sid, mask)) {
                    mapped
                } else {
                    let created = self.wb.styles.try_modify(cur_sid, |st| {
                        if area == BorderArea::None {
                            st.borders = CellBorders::default();
                        } else {
                            if (mask & EDGE_TOP) != 0 {
                                st.borders.top = edge;
                            }
                            if (mask & EDGE_RIGHT) != 0 {
                                st.borders.right = edge;
                            }
                            if (mask & EDGE_BOTTOM) != 0 {
                                st.borders.bottom = edge;
                            }
                            if (mask & EDGE_LEFT) != 0 {
                                st.borders.left = edge;
                            }
                        }
                    })?;
                    cache.insert((cur_sid, mask), created);
                    created
                };
                if next_sid != cur_sid {
                    if let Some(store) = self.wb.sheet_mut(sid) {
                        store.set_style(rid, cid, next_sid);
                    }
                }
            }
        }
        Ok(())
    }

    /// Applies a 10-mode [`BorderArea`] border placement onto an A1 range (`"Sheet1!A1:D10"`).
    pub fn set_range_border_a1(
        &mut self,
        range: &str,
        area: BorderArea,
        edge: BorderEdge,
    ) -> Result<(), SpreadsheetError> {
        let parsed = parse_range_address(range)?;
        let sheet = self.resolve_optional_sheet(parsed.sheet.as_deref())?;
        self.set_range_border(sheet, parsed.rect, area, edge)
    }

    /// Merges cells in `rect` on worksheet `sheet`.
    pub fn merge_cells(&mut self, sheet: usize, rect: VisualRect) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        Self::validate_rect_bounds(rect, false)?;
        self.ensure_grid_for_rect(sid, rect)?;
        let Some(store) = self.wb.sheet_mut(sid) else {
            return Err(SpreadsheetError::SheetIndexOutOfRange {
                index: sheet,
                count: self.wb.sheets.len(),
            });
        };
        let (Some(tr), Some(lc), Some(br), Some(rc)) = (
            store.rows.id_at(rect.top_row),
            store.cols.id_at(rect.left_col),
            store.rows.id_at(rect.bottom_row),
            store.cols.id_at(rect.right_col),
        ) else {
            return Err(SpreadsheetError::CellOutOfBounds {
                row: rect.bottom_row,
                col: rect.right_col,
            });
        };
        store.add_merge(MergedRegion::new(tr, lc, br, rc))?;
        Ok(())
    }

    /// Merges cells in an A1 range (`"Sheet1!A1:C1"`).
    pub fn merge_cells_a1(&mut self, range: &str) -> Result<(), SpreadsheetError> {
        let parsed = parse_range_address(range)?;
        let sheet = self.resolve_optional_sheet(parsed.sheet.as_deref())?;
        self.merge_cells(sheet, parsed.rect)
    }

    /// Unmerges any merged regions intersecting `rect` on worksheet `sheet`.
    pub fn unmerge_cells(
        &mut self,
        sheet: usize,
        rect: VisualRect,
    ) -> Result<usize, SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        Self::validate_rect_bounds(rect, false)?;
        let removed = self
            .wb
            .sheet_mut(sid)
            .map_or(0, |s| s.unmerge_intersecting(rect).len());
        Ok(removed)
    }

    /// Inserts `count` rows before 0-based `at_row` on worksheet `sheet` and shifts live formula
    /// references automatically via stable row IDs.
    pub fn insert_rows(
        &mut self,
        sheet: usize,
        at_row: u32,
        count: u32,
    ) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        if count == 0 {
            return Ok(());
        }
        if at_row > EXCEL_MAX_ROWS {
            return Err(SpreadsheetError::CellOutOfBounds {
                row: at_row,
                col: 0,
            });
        }
        if let Some(store) = self.wb.sheet_mut(sid) {
            if at_row > store.rows.len() {
                store.ensure_grid_size(at_row, store.cols.len().max(1))?;
            }
            let _ = store.insert_rows_at(at_row, count, 0)?;
        }
        self.mark_all_verbatim_unshifted();
        self.recalculate_after_shift(sid);
        Ok(())
    }

    /// Deletes `count` rows starting at 0-based `at_row` on worksheet `sheet`, shrinking formula
    /// ranges (or turning fully deleted references into `#REF!`).
    pub fn delete_rows(
        &mut self,
        sheet: usize,
        at_row: u32,
        count: u32,
    ) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        if count == 0 {
            return Ok(());
        }
        if at_row >= EXCEL_MAX_ROWS {
            return Err(SpreadsheetError::CellOutOfBounds {
                row: at_row,
                col: 0,
            });
        }
        let removed = self.calc.remove_rows_at(&mut self.wb, sid, at_row, count);
        if !removed.is_empty() {
            let removed_set: HashSet<RowId> = removed.into_iter().collect();
            self.purge_deleted_row_formulas(sid, &removed_set);
            self.mark_all_verbatim_unshifted();
            self.recalculate_after_shift(sid);
        }
        Ok(())
    }

    /// Inserts `count` columns before 0-based `at_col` on worksheet `sheet`.
    pub fn insert_cols(
        &mut self,
        sheet: usize,
        at_col: u32,
        count: u32,
    ) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        if count == 0 {
            return Ok(());
        }
        if at_col > EXCEL_MAX_COLS {
            return Err(SpreadsheetError::CellOutOfBounds {
                row: 0,
                col: at_col,
            });
        }
        if let Some(store) = self.wb.sheet_mut(sid) {
            if at_col > store.cols.len() {
                store.ensure_grid_size(store.rows.len().max(1), at_col)?;
            }
            let _ = store.insert_cols_at(at_col, count, 0)?;
        }
        self.mark_all_verbatim_unshifted();
        self.recalculate_after_shift(sid);
        Ok(())
    }

    /// Deletes `count` columns starting at 0-based `at_col` on worksheet `sheet`.
    pub fn delete_cols(
        &mut self,
        sheet: usize,
        at_col: u32,
        count: u32,
    ) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        if count == 0 {
            return Ok(());
        }
        if at_col >= EXCEL_MAX_COLS {
            return Err(SpreadsheetError::CellOutOfBounds {
                row: 0,
                col: at_col,
            });
        }
        let removed = self.calc.remove_cols_at(&mut self.wb, sid, at_col, count);
        if !removed.is_empty() {
            let removed_set: HashSet<ColId> = removed.into_iter().collect();
            self.purge_deleted_col_formulas(sid, &removed_set);
            self.mark_all_verbatim_unshifted();
            self.recalculate_after_shift(sid);
        }
        Ok(())
    }

    /// Sets an explicit height in pixels (`1..=4096`) for 0-based `row` on worksheet `sheet`.
    pub fn set_row_height(
        &mut self,
        sheet: usize,
        row: u32,
        height_px: u16,
    ) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        if row >= EXCEL_MAX_ROWS {
            return Err(SpreadsheetError::CellOutOfBounds { row, col: 0 });
        }
        if let Some(store) = self.wb.sheet_mut(sid) {
            store.ensure_grid_size(row + 1, store.cols.len().max(1))?;
            if let Some(rid) = store.rows.id_at(row) {
                store
                    .rows
                    .set_metric(rid, AxisMetric::explicit(height_px.clamp(1, 4096)));
            }
        }
        Ok(())
    }

    /// Sets an explicit width in pixels (`1..=4096`) for 0-based `col` on worksheet `sheet`.
    pub fn set_col_width(
        &mut self,
        sheet: usize,
        col: u32,
        width_px: u16,
    ) -> Result<(), SpreadsheetError> {
        let sid = self.require_sheet_id(sheet)?;
        if col >= EXCEL_MAX_COLS {
            return Err(SpreadsheetError::CellOutOfBounds { row: 0, col });
        }
        if let Some(store) = self.wb.sheet_mut(sid) {
            store.ensure_grid_size(store.rows.len().max(1), col + 1)?;
            if let Some(cid) = store.cols.id_at(col) {
                store
                    .cols
                    .set_metric(cid, AxisMetric::explicit(width_px.clamp(1, 4096)));
            }
        }
        Ok(())
    }

    /// Scans all worksheets and returns every cell currently holding an Excel error value.
    #[must_use]
    pub fn find_errors(&self) -> Vec<CellErrorLocation> {
        let mut out = Vec::new();
        for (sheet_index, sheet) in self.wb.sheets.iter().enumerate() {
            let quoted_sheet = quote_sheet_name(&sheet.name);
            sheet.for_each_populated_cell(|vr, vc, _, _, view| {
                if let CellValue::Error(err) = view.value {
                    let cell_a1 = format_a1(vr, vc, false, false);
                    out.push(CellErrorLocation {
                        sheet_index,
                        sheet_name: sheet.name.clone(),
                        row: vr,
                        col: vc,
                        address: format!("{quoted_sheet}!{cell_a1}"),
                        error_code: err.as_str().to_string(),
                        error: err,
                    });
                }
            });
        }
        out.sort_by(|a, b| {
            a.sheet_index
                .cmp(&b.sheet_index)
                .then(a.row.cmp(&b.row))
                .then(a.col.cmp(&b.col))
        });
        out
    }

    /// Returns the raw [`UnsupportedContentReport`] from OpenXML loading and verbatim formula shifts.
    #[must_use]
    pub fn unsupported_content(&self) -> UnsupportedContentReport {
        let mut rep = extract_unsupported_content(&self.wb);
        if !self.unshifted_warning_dismissed {
            let mut per_sheet: HashMap<SheetId, u32> = HashMap::new();
            for (coord, vrec) in &self.verbatim_formulas {
                if vrec.unshifted {
                    *per_sheet.entry(coord.sheet).or_insert(0) += 1;
                }
            }
            for sh in &self.wb.sheets {
                if let Some(&cnt) = per_sheet.get(&sh.id) {
                    rep.record_unshifted_formulas(&sh.name, cnt);
                }
            }
        }
        rep
    }

    /// Returns structured [`SaveWarnings`] including unsupported OpenXML features and stale external links.
    #[must_use]
    pub fn save_warnings(&self) -> SaveWarnings {
        let report = self.unsupported_content();
        SaveWarnings::from_report(&report, self.calc.stale_cached_cell_count())
    }

    /// Dismisses recorded save warnings after the caller confirms overwriting an `.xlsx` file.
    pub fn clear_save_warnings(&mut self) {
        clear_unsupported_content(&mut self.wb);
        self.unshifted_warning_dismissed = true;
    }

    /// Returns the number of external workbook link targets registered in the loaded `.xlsx`.
    #[inline]
    #[must_use]
    pub const fn external_link_count(&self) -> u32 {
        self.external_link_count
    }

    /// Builds a comprehensive [`WorkbookSummary`] covering every sheet, formula count, error list,
    /// and save warnings.
    #[must_use]
    pub fn summary(&self) -> WorkbookSummary {
        let mut sheets = Vec::with_capacity(self.wb.sheets.len());
        let mut total_populated = 0usize;
        let mut total_formulas = 0usize;
        let mut total_errors = 0usize;
        let mut errors = Vec::new();

        for (sheet_index, sheet) in self.wb.sheets.iter().enumerate() {
            let mut populated = 0usize;
            let mut formulas = 0usize;
            let mut sheet_errors = 0usize;
            let quoted_sheet = quote_sheet_name(&sheet.name);

            sheet.for_each_populated_cell(|vr, vc, _, _, view| {
                if !view.value.is_empty() || view.formula.is_some() {
                    populated += 1;
                }
                if view.formula.is_some() {
                    formulas += 1;
                }
                if let CellValue::Error(err) = view.value {
                    sheet_errors += 1;
                    let cell_a1 = format_a1(vr, vc, false, false);
                    errors.push(CellErrorLocation {
                        sheet_index,
                        sheet_name: sheet.name.clone(),
                        row: vr,
                        col: vc,
                        address: format!("{quoted_sheet}!{cell_a1}"),
                        error_code: err.as_str().to_string(),
                        error: err,
                    });
                }
            });

            let used_bounds = sheet.used_visual_bounds();
            let used_range = used_bounds.map(format_visual_rect_a1);

            total_populated += populated;
            total_formulas += formulas;
            total_errors += sheet_errors;

            sheets.push(SheetSummary {
                index: sheet_index,
                name: sheet.name.clone(),
                populated_cells: populated,
                formula_cells: formulas,
                error_cells: sheet_errors,
                used_range,
                used_bounds,
            });
        }

        errors.sort_by(|a, b| {
            a.sheet_index
                .cmp(&b.sheet_index)
                .then(a.row.cmp(&b.row))
                .then(a.col.cmp(&b.col))
        });

        WorkbookSummary {
            locale: self.locale.tag().to_string(),
            date_system_1904: self.wb.date_system_1904,
            sheet_count: self.wb.sheets.len(),
            total_populated_cells: total_populated,
            total_formula_cells: total_formulas,
            total_error_cells: total_errors,
            sheets,
            errors,
            warnings: self.save_warnings(),
        }
    }

    /// Returns a read-only reference to the underlying [`Workbook`] model.
    #[inline]
    #[must_use]
    pub const fn workbook(&self) -> &Workbook {
        &self.wb
    }

    /// Returns a read-only reference to the underlying [`CalcGraph`] calculation engine.
    #[inline]
    #[must_use]
    pub const fn calc_graph(&self) -> &CalcGraph {
        &self.calc
    }

    fn require_sheet_id(&self, sheet: usize) -> Result<SheetId, SpreadsheetError> {
        self.wb
            .sheets
            .get(sheet)
            .map(|s| s.id)
            .ok_or(SpreadsheetError::SheetIndexOutOfRange {
                index: sheet,
                count: self.wb.sheets.len(),
            })
    }

    fn resolve_optional_sheet(&self, name: Option<&str>) -> Result<usize, SpreadsheetError> {
        match name {
            Some(sheet_name) => self
                .sheet_index(sheet_name)
                .ok_or_else(|| SpreadsheetError::SheetNotFound(sheet_name.to_string())),
            None => Ok(self.active_sheet_index()),
        }
    }

    fn ensure_cell_ids(
        &mut self,
        sid: SheetId,
        row: u32,
        col: u32,
    ) -> Result<(RowId, ColId), SpreadsheetError> {
        if row >= EXCEL_MAX_ROWS || col >= EXCEL_MAX_COLS {
            return Err(SpreadsheetError::CellOutOfBounds { row, col });
        }
        let sheet_count = self.wb.sheets.len();
        let store = self
            .wb
            .sheet_mut(sid)
            .ok_or(SpreadsheetError::SheetIndexOutOfRange {
                index: sid.0 as usize,
                count: sheet_count,
            })?;
        Ok(store.ensure_cell_ids(row, col)?)
    }

    fn ensure_grid_for_rect(
        &mut self,
        sid: SheetId,
        rect: VisualRect,
    ) -> Result<(), SpreadsheetError> {
        let sheet_count = self.wb.sheets.len();
        let store = self
            .wb
            .sheet_mut(sid)
            .ok_or(SpreadsheetError::SheetIndexOutOfRange {
                index: sid.0 as usize,
                count: sheet_count,
            })?;
        store.ensure_grid_size(rect.bottom_row + 1, rect.right_col + 1)?;
        Ok(())
    }

    fn validate_rect_bounds(
        rect: VisualRect,
        check_cell_limit: bool,
    ) -> Result<(), SpreadsheetError> {
        if rect.bottom_row >= EXCEL_MAX_ROWS || rect.right_col >= EXCEL_MAX_COLS {
            return Err(SpreadsheetError::CellOutOfBounds {
                row: rect.bottom_row,
                col: rect.right_col,
            });
        }
        if check_cell_limit {
            let cells = u64::from(rect.row_span()).saturating_mul(u64::from(rect.col_span()));
            if cells > MAX_BULK_STYLE_CELLS {
                return Err(SpreadsheetError::RangeTooLarge {
                    cell_count: cells,
                    max_cells: MAX_BULK_STYLE_CELLS,
                });
            }
        }
        Ok(())
    }

    fn clear_cell_formula_binding(&mut self, coord: CellCoord) {
        self.calc
            .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
        self.verbatim_formulas.remove(&coord);
        self.loaded_array_meta.remove(&coord);
        self.preserved_cached_volatiles.remove(&coord);
        self.pending_loaded_spill_ghosts.remove(&coord);
        self.pending_loaded_spill_owners.remove(&coord);
    }

    fn install_formula_at(
        &mut self,
        coord: CellCoord,
        formula_src: &str,
    ) -> Result<(), SpreadsheetError> {
        let cell_tuple = (coord.sheet, coord.row, coord.col);
        let culture = self.locale.culture();
        let fid = match self
            .calc
            .parse_and_bind_localized(&self.wb, cell_tuple, formula_src, &culture)
        {
            Ok(id) => id,
            Err(primary_err) => {
                if culture.decimal_sep == ',' {
                    self.calc
                        .parse_and_bind(&self.wb, cell_tuple, formula_src)
                        .map_err(|_| SpreadsheetError::FormulaParse(primary_err))?
                } else {
                    return Err(SpreadsheetError::FormulaParse(primary_err));
                }
            }
        };

        self.verbatim_formulas.remove(&coord);
        self.loaded_array_meta.remove(&coord);
        self.preserved_cached_volatiles.remove(&coord);
        if let Some(store) = self.wb.sheet_mut(coord.sheet) {
            store.set_formula(coord.row, coord.col, Some(fid));
        }
        Ok(())
    }

    fn cell_data_to_model(&mut self, data: CellData) -> Result<CellValue, SpreadsheetError> {
        Ok(match data {
            CellData::Empty => CellValue::Empty,
            CellData::Number(n) => CellValue::from_f64(n),
            CellData::Bool(b) => CellValue::Bool(b),
            CellData::Error(err) => CellValue::Error(err),
            CellData::Text(s) => CellValue::Text(self.wb.strings.try_intern(&s)?),
        })
    }

    fn model_to_cell_data(&self, val: &CellValue) -> CellData {
        match *val {
            CellValue::Empty => CellData::Empty,
            CellValue::Number(n) => CellData::Number(n),
            CellValue::Bool(b) => CellData::Bool(b),
            CellValue::Error(err) => CellData::Error(err),
            CellValue::Text(id) => CellData::Text(self.wb.strings.get(id).to_string()),
        }
    }

    fn purge_deleted_row_formulas(&mut self, sid: SheetId, removed: &HashSet<RowId>) {
        let to_drop: Vec<CellCoord> = self
            .verbatim_formulas
            .keys()
            .chain(self.loaded_array_meta.keys())
            .filter(|c| c.sheet == sid && removed.contains(&c.row))
            .copied()
            .collect();
        for c in to_drop {
            self.verbatim_formulas.remove(&c);
            self.loaded_array_meta.remove(&c);
            self.preserved_cached_volatiles.remove(&c);
        }
        self.pending_loaded_spill_ghosts
            .retain(|c| !(c.sheet == sid && removed.contains(&c.row)));
        self.pending_loaded_spill_owners.retain(|c, owner| {
            !(c.sheet == sid && removed.contains(&c.row))
                && !(owner.sheet == sid && removed.contains(&owner.row))
        });
        self.dirty_seeds
            .retain(|&(s, r, _)| !(s == sid && removed.contains(&r)));
    }

    fn purge_deleted_col_formulas(&mut self, sid: SheetId, removed: &HashSet<ColId>) {
        let to_drop: Vec<CellCoord> = self
            .verbatim_formulas
            .keys()
            .chain(self.loaded_array_meta.keys())
            .filter(|c| c.sheet == sid && removed.contains(&c.col))
            .copied()
            .collect();
        for c in to_drop {
            self.verbatim_formulas.remove(&c);
            self.loaded_array_meta.remove(&c);
            self.preserved_cached_volatiles.remove(&c);
        }
        self.pending_loaded_spill_ghosts
            .retain(|c| !(c.sheet == sid && removed.contains(&c.col)));
        self.pending_loaded_spill_owners.retain(|c, owner| {
            !(c.sheet == sid && removed.contains(&c.col))
                && !(owner.sheet == sid && removed.contains(&owner.col))
        });
        self.dirty_seeds
            .retain(|&(s, _, c)| !(s == sid && removed.contains(&c)));
    }
}

const EDGE_TOP: u8 = 0b0001;
const EDGE_RIGHT: u8 = 0b0010;
const EDGE_BOTTOM: u8 = 0b0100;
const EDGE_LEFT: u8 = 0b1000;
const EDGE_ALL: u8 = EDGE_TOP | EDGE_RIGHT | EDGE_BOTTOM | EDGE_LEFT;

#[inline]
const fn border_edge_mask(rect: VisualRect, vr: u32, vc: u32, area: BorderArea) -> u8 {
    match area {
        BorderArea::All | BorderArea::None => EDGE_ALL,
        BorderArea::Outer => {
            let mut m = 0u8;
            if vr == rect.top_row {
                m |= EDGE_TOP;
            }
            if vr == rect.bottom_row {
                m |= EDGE_BOTTOM;
            }
            if vc == rect.left_col {
                m |= EDGE_LEFT;
            }
            if vc == rect.right_col {
                m |= EDGE_RIGHT;
            }
            m
        }
        BorderArea::Inner => {
            let mut m = 0u8;
            if vr > rect.top_row {
                m |= EDGE_TOP;
            }
            if vr < rect.bottom_row {
                m |= EDGE_BOTTOM;
            }
            if vc > rect.left_col {
                m |= EDGE_LEFT;
            }
            if vc < rect.right_col {
                m |= EDGE_RIGHT;
            }
            m
        }
        BorderArea::Top => {
            if vr == rect.top_row {
                EDGE_TOP
            } else {
                0
            }
        }
        BorderArea::Bottom => {
            if vr == rect.bottom_row {
                EDGE_BOTTOM
            } else {
                0
            }
        }
        BorderArea::Left => {
            if vc == rect.left_col {
                EDGE_LEFT
            } else {
                0
            }
        }
        BorderArea::Right => {
            if vc == rect.right_col {
                EDGE_RIGHT
            } else {
                0
            }
        }
        BorderArea::CenterH => {
            let mut m = 0u8;
            if vr > rect.top_row {
                m |= EDGE_TOP;
            }
            if vr < rect.bottom_row {
                m |= EDGE_BOTTOM;
            }
            m
        }
        BorderArea::CenterV => {
            let mut m = 0u8;
            if vc > rect.left_col {
                m |= EDGE_LEFT;
            }
            if vc < rect.right_col {
                m |= EDGE_RIGHT;
            }
            m
        }
    }
}
