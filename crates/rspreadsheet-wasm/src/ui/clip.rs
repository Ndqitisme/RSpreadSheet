//! Copying cells from one place to others: paste with its options, moving cut cells, filling.

use rspreadsheet_calc::ast::{BoundAxis, BoundSheet, BuiltinOrLambda};
use rspreadsheet_calc::parse_formula;
use rspreadsheet_locale::{serial_to_ymdhms, ymd_to_serial};
use rspreadsheet_xlsx::xlsx::transpose_formula;

use super::clip_rules::{ClipRule, Lines, RuleKinds};
use super::series::{FillMode, Seed, Series, days_in_month};
use super::*;

#[derive(Clone)]
enum Content {
    Blank,
    /// A number, logical value or error.
    Value(CellValue),
    Text(String),
    /// Localized formula text, the value it shows, and optional internal workbook metadata
    /// `Some((is_cse_array, loaded_is_dynamic_array, loaded_array_ref))` when copied from an
    /// existing cell in this workbook (`None` for clipboard TSV from outside).
    Formula(
        String,
        Box<Content>,
        Option<(bool, bool, Option<VisualRect>)>,
    ),
    /// Preserved unparseable formula text, cached value it shows,
    /// `(is_dynamic_array, is_cse_array, array_ref)`, and whether it moved from origin.
    VerbatimFormula(
        String,
        Box<Content>,
        (bool, bool, Option<VisualRect>),
        bool,
    ),
    /// Value of an array whose formula, copied along, writes it again wherever it is pasted.
    Spilled(Box<Content>),
    /// Text from another program, read the way typed input is.
    Input(String),
}

#[derive(Clone)]
enum ClipStyle {
    /// The source says nothing about formatting.
    Keep,
    Full(CellStyle),
    /// Tab-separated `key=value` pairs, see [`apply_style_key`].
    Patch(String),
}

#[derive(Clone)]
struct ClipCell {
    content: Content,
    style: ClipStyle,
    comment: Option<CellComment>,
    link: Option<Hyperlink>,
}

/// Copied cells. They are kept apart from the workbook, so later edits do not change what is pasted.
pub(crate) struct Clip {
    /// Sheet row of each copied line: rows left out by a filter are not copied.
    rows: Vec<u32>,
    left: u32,
    cols: u32,
    /// Cells by line and column inside the block; the others are like `blank`.
    cells: HashMap<(u32, u32), ClipCell>,
    blank: ClipCell,
    /// Merged ranges relative to the block.
    merges: Vec<VisualRect>,
    /// `None` for cells of another program, which leave the rules of the target alone.
    rules: Option<Vec<ClipRule>>,
    /// Empty when the source has no column widths.
    widths: Vec<AxisMetric>,
    whole_rows: bool,
    whole_cols: bool,
    /// Set for cut cells, whose place is looked up again when they are pasted.
    cut: Option<(SheetId, StableRange)>,
}

impl Clip {
    fn cell(&self, row: u32, col: u32) -> &ClipCell {
        self.cells.get(&(row, col)).unwrap_or(&self.blank)
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum PasteWhat {
    All,
    Formulas,
    Values,
    Formats,
    Comments,
    Validation,
    Widths,
    ValuesAndNumberFormats,
    AllButBorders,
}

impl PasteWhat {
    fn parse(name: &str) -> Self {
        match name {
            "formulas" => Self::Formulas,
            "values" => Self::Values,
            "formats" => Self::Formats,
            "comments" => Self::Comments,
            "validation" => Self::Validation,
            "widths" => Self::Widths,
            "values-number-formats" => Self::ValuesAndNumberFormats,
            "all-but-borders" => Self::AllButBorders,
            _ => Self::All,
        }
    }

    const fn has_contents(self) -> bool {
        !matches!(self, Self::Formats | Self::Comments | Self::Validation)
    }

    const fn has_formulas(self) -> bool {
        matches!(self, Self::All | Self::AllButBorders | Self::Formulas)
    }

    /// Merged cells are part of what is pasted.
    const fn has_layout(self) -> bool {
        matches!(self, Self::All | Self::AllButBorders | Self::Formats)
    }

    const fn has_comments(self) -> bool {
        matches!(self, Self::All | Self::AllButBorders | Self::Comments)
    }

    const fn has_links(self) -> bool {
        matches!(self, Self::All | Self::AllButBorders)
    }

    const fn rules(self) -> RuleKinds {
        RuleKinds {
            validations: matches!(self, Self::All | Self::AllButBorders | Self::Validation),
            formats: self.has_layout(),
        }
    }

    /// Style of a pasted cell, `None` when it does not change.
    fn restyle(self, source: &ClipStyle, current: &CellStyle, vi: bool) -> Option<CellStyle> {
        let source = match source {
            ClipStyle::Keep => return None,
            ClipStyle::Full(style) => style.clone(),
            ClipStyle::Patch(keys) => {
                let mut style = current.clone();
                for (key, value) in keys.split('\t').filter_map(|p| p.split_once('=')) {
                    apply_style_key(&mut style, key, value, vi);
                }
                style
            }
        };
        let next = match self {
            Self::All | Self::Formats => source,
            Self::AllButBorders => CellStyle {
                borders: current.borders,
                ..source
            },
            Self::ValuesAndNumberFormats => CellStyle {
                num_fmt_id: source.num_fmt_id,
                num_fmt_code: source.num_fmt_code,
                ..current.clone()
            },
            Self::Formulas
            | Self::Values
            | Self::Comments
            | Self::Validation
            | Self::Widths => return None,
        };
        (next != *current).then_some(next)
    }
}

struct PasteOptions {
    what: PasteWhat,
    /// `+`, `-`, `*` or `/` between the target and the pasted value.
    operation: Option<char>,
    skip_blanks: bool,
    transpose: bool,
}

impl PasteOptions {
    fn new(what: &str, operation: &str, skip_blanks: bool, transpose: bool) -> Self {
        Self {
            what: PasteWhat::parse(what),
            operation: match operation {
                "add" => Some('+'),
                "subtract" => Some('-'),
                "multiply" => Some('*'),
                "divide" => Some('/'),
                _ => None,
            },
            skip_blanks,
            transpose,
        }
    }
}

#[wasm_bindgen]
impl WorkbookEngine {
    /// Keeps a copy of `range` for [`Self::paste`]. Pasting cut cells moves them.
    pub fn copy_range(&mut self, sheet: u16, range: &[u32], cut: bool) {
        self.settle_loaded_spills();
        self.clip = rect_from(range).and_then(|rect| self.read_clip(sheet, rect, cut));
    }

    /// Pastes the copied cells into the selection `target` and returns the range they fill, which is
    /// empty when there are none. The block repeats when the selection is a multiple of it.
    ///
    /// `what`: `all`, `formulas`, `values`, `formats`, `comments`, `validation`, `widths`, `values-number-formats`
    /// or `all-but-borders`. `operation`: `none`, `add`, `subtract`, `multiply` or `divide`.
    #[allow(clippy::too_many_arguments)]
    pub fn paste(
        &mut self,
        sheet: u16,
        target: &[u32],
        what: &str,
        operation: &str,
        skip_blanks: bool,
        transpose: bool,
        now_ms: f64,
    ) -> Result<Vec<u32>, JsValue> {
        self.paste_native(
            sheet,
            target,
            what,
            operation,
            skip_blanks,
            transpose,
            now_ms,
        )
        .map_err(js_err)
    }

    /// Pastes cells that come from another program or workbook. `tsv` holds what would be typed into
    /// them, `styles` one line per formatted cell as in [`Self::apply_styles`] and `merges` ranges,
    /// both relative to the block. `origin` is the cell its formulas were written in.
    ///
    /// Any external workbook reference (`[n]Sheet!A1`) in `tsv` is rejected with
    /// `[WASM_INVALID_EXTERNAL_LINK]` because no cached values were provided; use
    /// [`Self::paste_cells_with_values`] to downgrade foreign external formulas to cached values.
    #[allow(clippy::too_many_arguments)]
    pub fn paste_cells(
        &mut self,
        sheet: u16,
        target: &[u32],
        origin: &[u32],
        tsv: &str,
        styles: &str,
        merges: &[u32],
        what: &str,
        operation: &str,
        skip_blanks: bool,
        transpose: bool,
        now_ms: f64,
    ) -> Result<Vec<u32>, JsValue> {
        self.paste_cells_native(
            sheet,
            target,
            origin,
            tsv,
            None,
            styles,
            merges,
            what,
            operation,
            skip_blanks,
            transpose,
            now_ms,
        )
        .map_err(js_err)
    }

    /// Pastes cells copied or cut earlier from this same workbook (`isSameWorkbook === true`) when
    /// the internal clipboard was already consumed (e.g. second `Ctrl+V` after `Ctrl+X` + `Ctrl+V`).
    ///
    /// Preserves valid external workbook references (`1..=external_link_count`) as live formulas
    /// without downgrading or emitting a cross-workbook paste notice, while still rejecting
    /// out-of-range `[0]` / `[>N]` or non-numeric `[Book.xlsx]` external links with
    /// `[WASM_INVALID_EXTERNAL_LINK]`.
    #[allow(clippy::too_many_arguments)]
    pub fn paste_cells_same_workbook(
        &mut self,
        sheet: u16,
        target: &[u32],
        origin: &[u32],
        tsv: &str,
        styles: &str,
        merges: &[u32],
        what: &str,
        operation: &str,
        skip_blanks: bool,
        transpose: bool,
        now_ms: f64,
    ) -> Result<Vec<u32>, JsValue> {
        self.paste_cells_same_workbook_native(
            sheet,
            target,
            origin,
            tsv,
            styles,
            merges,
            what,
            operation,
            skip_blanks,
            transpose,
            now_ms,
        )
        .map_err(js_err)
    }

    /// Pastes cells that come from another workbook along with a parallel `values_tsv` of their
    /// cached display values. Any formula in `tsv` referencing an external workbook (`[n]...`) is
    /// downgraded to its cached value from `values_tsv` instead of silently pointing to this
    /// workbook's `[n]` link, recording a notice retrievable via [`Self::take_last_paste_notice_json`].
    #[allow(clippy::too_many_arguments)]
    pub fn paste_cells_with_values(
        &mut self,
        sheet: u16,
        target: &[u32],
        origin: &[u32],
        tsv: &str,
        values_tsv: &str,
        styles: &str,
        merges: &[u32],
        what: &str,
        operation: &str,
        skip_blanks: bool,
        transpose: bool,
        now_ms: f64,
    ) -> Result<Vec<u32>, JsValue> {
        self.paste_cells_native(
            sheet,
            target,
            origin,
            tsv,
            Some(values_tsv),
            styles,
            merges,
            what,
            operation,
            skip_blanks,
            transpose,
            now_ms,
        )
        .map_err(js_err)
    }

    /// Gives `target` the formatting of `source`, repeated as pasting would.
    pub fn paint_format(
        &mut self,
        source_sheet: u16,
        source: &[u32],
        sheet: u16,
        target: &[u32],
        now_ms: f64,
    ) -> Result<(), JsValue> {
        let options = PasteOptions::new("formats", "none", false, false);
        let clip = rect_from(source).and_then(|rect| self.read_clip(source_sheet, rect, false));
        if let Some(clip) = clip {
            self.paste_clip(&clip, sheet, target, &options, now_ms)
                .map_err(js_err)?;
        }
        Ok(())
    }

    /// Continues from the first cell of every column of `range` (of every row when `along_rows`) by
    /// `step` until `stop`, both given as typed. `kind`: `linear`, `growth`, `day`, `weekday`,
    /// `month` or `year`. A single cell grows into as many cells as `stop` needs. Returns the range
    /// filled.
    #[allow(clippy::too_many_arguments)]
    pub fn fill_steps(
        &mut self,
        sheet: u16,
        range: &[u32],
        along_rows: bool,
        kind: &str,
        step: &str,
        stop: &str,
        now_ms: f64,
    ) -> Result<Vec<u32>, JsValue> {
        self.fill_steps_native(sheet, range, along_rows, kind, step, stop, now_ms)
            .map_err(js_err)
    }

    /// Last row a double-click on the fill handle of `range` fills: as far as the neighbouring
    /// column, left before right, has data without a gap.
    #[must_use]
    pub fn fill_down_end(&self, sheet: u16, range: &[u32]) -> u32 {
        let (Some(r), Some(store)) = (rect_from(range), self.wb.sheets.get(sheet as usize)) else {
            return 0;
        };
        let end_beside = |col: u32| {
            (r.bottom_row + 1..store.rows.len())
                .take_while(|&row| !store.get_value_at(row, col).is_empty())
                .last()
        };
        r.left_col
            .checked_sub(1)
            .and_then(end_beside)
            .or_else(|| end_beside(r.right_col + 1))
            .unwrap_or(r.bottom_row)
    }
}

/// Returns the offending external workbook index if `input` (a formula starting with `=`)
/// references any external workbook (`[n]Sheet!A1`, `'[Book.xlsx]Sheet1'!A1`, `[1]!Name`, etc.).
fn detect_external_ref_in_pasted_formula(
    wb: &Workbook,
    sheet_id: SheetId,
    culture: &NumberCulture,
    input: &str,
) -> Option<u32> {
    if let Ok(ast) = rspreadsheet_calc::parse_formula_with_culture(wb, sheet_id, input, culture)
        .or_else(|_| parse_formula(wb, sheet_id, input))
    {
        if ast.contains_external_workbook_ref() {
            return ast.invalid_external_workbook_index(0).or(Some(1));
        }
    }
    let raw_indices = rspreadsheet_calc::scan_raw_external_workbook_indices(input);
    raw_indices.into_iter().next()
}

/// Builds the copied block from what another program put on the clipboard, safeguarding against
/// cross-workbook `[n]` external-link rebinding.
#[allow(clippy::too_many_arguments)]
fn clip_from_text_checked(
    wb: &Workbook,
    sheet_id: SheetId,
    culture: &NumberCulture,
    max_links: u32,
    same_workbook: bool,
    parse_formulas: bool,
    origin: &[u32],
    tsv: &str,
    values_tsv: Option<&str>,
    styles: &str,
    merges: &[u32],
) -> Result<(Clip, u32), WasmEngineError> {
    let blank = ClipCell {
        content: Content::Blank,
        style: ClipStyle::Keep,
        comment: None,
        link: None,
    };
    let lines = parse_tsv_rows(tsv);
    let value_lines = values_tsv.map(parse_tsv_rows);
    let mut cells: HashMap<(u32, u32), ClipCell> = HashMap::new();
    let mut downgraded_external_count = 0u32;
    for (r, line) in lines.iter().enumerate() {
        for (c, input) in line.iter().enumerate().filter(|(_, i)| !i.is_empty()) {
            let content = if !parse_formulas {
                if input.starts_with('=') {
                    Content::Text(input.clone())
                } else {
                    Content::Input(input.clone())
                }
            } else if input.starts_with('=') {
                if same_workbook {
                    if let Ok(ast) =
                        rspreadsheet_calc::parse_formula_with_culture(wb, sheet_id, input, culture)
                            .or_else(|_| parse_formula(wb, sheet_id, input))
                    {
                        if let Some(bad_idx) = ast.invalid_external_workbook_index(max_links) {
                            return Err(WasmEngineError::InvalidExternalLink {
                                index: bad_idx,
                                max_links,
                            });
                        }
                        Content::Formula(
                            input.clone(),
                            Box::new(Content::Blank),
                            Some((false, false, None)),
                        )
                    } else {
                        for idx in rspreadsheet_calc::scan_raw_external_workbook_indices(input) {
                            if idx == 0 || idx > max_links {
                                return Err(WasmEngineError::InvalidExternalLink {
                                    index: idx,
                                    max_links,
                                });
                            }
                        }
                        Content::VerbatimFormula(
                            input.clone(),
                            Box::new(Content::Blank),
                            (false, false, None),
                            false,
                        )
                    }
                } else if let Some(ext_idx) =
                    detect_external_ref_in_pasted_formula(wb, sheet_id, culture, input)
                {
                    if let Some(ref val_rows) = value_lines {
                        downgraded_external_count = downgraded_external_count.saturating_add(1);
                        let cached = val_rows
                            .get(r)
                            .and_then(|row| row.get(c))
                            .map(String::as_str)
                            .unwrap_or("");
                        let trimmed_cached = cached.trim_start();
                        if cached.is_empty() {
                            Content::Blank
                        } else if trimmed_cached.starts_with('=')
                            || trimmed_cached.starts_with('\'')
                        {
                            Content::Text(cached.to_string())
                        } else {
                            Content::Input(cached.to_string())
                        }
                    } else {
                        return Err(WasmEngineError::InvalidExternalLink {
                            index: ext_idx,
                            max_links,
                        });
                    }
                } else {
                    Content::Formula(input.clone(), Box::new(Content::Blank), None)
                }
            } else {
                Content::Input(input.clone())
            };
            let cell = ClipCell {
                content,
                ..blank.clone()
            };
            cells.insert((r as u32, c as u32), cell);
        }
    }
    for line in styles.lines() {
        let Some((at, keys)) = line.split_once('\t') else {
            continue;
        };
        let at: Vec<u32> = at.split(' ').filter_map(|n| n.parse().ok()).collect();
        if let [r, c, ..] = at[..] {
            let cell = cells.entry((r, c)).or_insert_with(|| blank.clone());
            cell.style = ClipStyle::Patch(keys.to_string());
        }
    }
    let (top, left) = match *origin {
        [r, c] => (r, c),
        _ => (0, 0),
    };
    let clip = Clip {
        rows: (top..top + lines.len() as u32).collect(),
        left,
        cols: lines.iter().map(Vec::len).max().unwrap_or(0) as u32,
        cells,
        blank,
        merges: rects_from(merges),
        rules: None,
        widths: Vec::new(),
        whole_rows: false,
        whole_cols: false,
        cut: None,
    };
    Ok((clip, downgraded_external_count))
}

/// Length the pasted block takes along one side: the selection's when it holds the block a whole
/// number of times.
fn pasted_span(selected: u32, copied: u32) -> Option<u32> {
    if selected.is_multiple_of(copied) {
        Some(selected)
    } else {
        (selected == 1).then_some(copied)
    }
}

/// Calls `visit` for every reference in `ast`.
pub(crate) fn for_each_reference(ast: &mut ExprAst, mut visit: impl FnMut(&mut ExprAst)) {
    let mut stack = vec![ast];
    while let Some(node) = stack.pop() {
        match node {
            ExprAst::CellRef(_) | ExprAst::RangeRef(_) | ExprAst::StructuredRef(_) => visit(node),
            ExprAst::UnaryOp { expr, .. } => stack.push(expr),
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                stack.push(lhs);
                stack.push(rhs);
            }
            ExprAst::FuncCall { func, args } => {
                if let BuiltinOrLambda::Callee(callee) = func {
                    stack.push(callee);
                }
                stack.extend(args.iter_mut());
            }
            ExprAst::Literal(_)
            | ExprAst::TextLiteral(_)
            | ExprAst::OmittedArg
            | ExprAst::ArrayLiteral(_)
            | ExprAst::NameRef(_)
            | ExprAst::ExternalName { .. } => {}
        }
    }
}

/// Where cut cells go.
struct Move {
    from: SheetId,
    rect: VisualRect,
    to: SheetId,
    /// Top left cell of the target.
    top: u32,
    left: u32,
}

impl Move {
    fn target(&self) -> VisualRect {
        VisualRect::normalized(
            self.top,
            self.left,
            self.top + self.rect.row_span() - 1,
            self.left + self.rect.col_span() - 1,
        )
    }

    fn shifted(&self, row: u32, col: u32) -> (u32, u32) {
        (
            row - self.rect.top_row + self.top,
            col - self.rect.left_col + self.left,
        )
    }
}

impl WorkbookEngine {
    fn read_clip(&self, sheet: u16, rect: VisualRect, cut: bool) -> Option<Clip> {
        let store = self.wb.sheets.get(sheet as usize)?;
        let whole_cols = rect.top_row == 0 && rect.bottom_row + 1 >= store.rows.len();
        let whole_rows = rect.left_col == 0 && rect.right_col + 1 >= store.cols.len();
        let mut rect = rect;
        // Whole rows and columns are copied up to the last cell in use.
        if whole_cols || whole_rows {
            let used = store.used_visual_bounds();
            if whole_cols {
                rect.bottom_row = used.map_or(0, |u| u.bottom_row);
            }
            if whole_rows {
                rect.right_col = used.map_or(0, |u| u.right_col);
            }
        }
        let filtering = self.is_filtering(sheet);
        let is_hidden = |row: u32| {
            let id = store.rows.id_at(row);
            id.is_some_and(|id| store.rows.metric_of(id).hidden)
        };
        let rows: Vec<u32> = (rect.top_row..=rect.bottom_row)
            .filter(|&row| cut || !filtering || !is_hidden(row))
            .collect();
        let line_of: HashMap<u32, u32> = (0..).zip(&rows).map(|(i, &row)| (row, i)).collect();
        let mut cells = HashMap::new();
        store.for_each_cell_in_visual_rect(rect, |row, col, rid, cid, view| {
            let Some(&line) = line_of.get(&row) else {
                return;
            };
            let shown = self.shown_content(&view, store.get_extra(rid, cid));
            let coord = CellCoord::new(store.id, rid, cid);
            let content = if let Some(vrec) = self.verbatim_formulas.get(&coord) {
                Content::VerbatimFormula(
                    vrec.display_formula.clone(),
                    Box::new(shown),
                    (vrec.is_dynamic_array, vrec.is_cse_array, vrec.array_ref),
                    vrec.unshifted,
                )
            } else {
                match self.get_cell_formula(sheet, row, col) {
                    Some(formula) => {
                        let meta = self.bound_formulas.get(&coord).map(|b| {
                            (
                                b.is_cse_array,
                                b.loaded_is_dynamic_array,
                                b.loaded_array_ref,
                            )
                        });
                        Content::Formula(
                            formula,
                            Box::new(shown),
                            Some(meta.unwrap_or((false, false, None))),
                        )
                    }
                    None if self.spills_from_inside((store.id, rid, cid), rect) => {
                        Content::Spilled(Box::new(shown))
                    }
                    None => shown,
                }
            };
            let cell = ClipCell {
                content,
                style: ClipStyle::Full(self.wb.styles.get(view.style).clone()),
                comment: store.get_comment(rid, cid).cloned(),
                link: store.get_hyperlink(rid, cid).cloned(),
            };
            cells.insert((line, col - rect.left_col), cell);
        });
        let merges = store
            .active_merges()
            .into_iter()
            .filter_map(|(_, m)| {
                (rect.contains(m.top_row, m.left_col) && rect.contains(m.bottom_row, m.right_col))
                    .then(|| {
                        Some(VisualRect::normalized(
                            *line_of.get(&m.top_row)?,
                            m.left_col - rect.left_col,
                            *line_of.get(&m.bottom_row)?,
                            m.right_col - rect.left_col,
                        ))
                    })
                    .flatten()
            })
            .collect();
        let corners = store
            .cell_ids_at(rect.top_row, rect.left_col)
            .zip(store.cell_ids_at(rect.bottom_row, rect.right_col));
        Some(Clip {
            rows,
            left: rect.left_col,
            cols: rect.col_span(),
            cells,
            blank: ClipCell {
                content: Content::Blank,
                style: ClipStyle::Full(CellStyle::default()),
                comment: None,
                link: None,
            },
            merges,
            rules: Some(self.copied_rules(store, rect)),
            widths: (rect.left_col..=rect.right_col)
                .map(|col| self.axis_metric(sheet, true, col))
                .collect(),
            whole_rows,
            whole_cols,
            cut: corners
                .filter(|_| cut)
                .map(|((r1, c1), (r2, c2))| (store.id, StableRange::new(r1, c1, r2, c2))),
        })
    }

    fn shown_content(&self, view: &CellView, extra: Option<&CellExtra>) -> Content {
        match &view.value {
            CellValue::Empty => {
                let text = self.display_text(view, extra);
                if text.is_empty() {
                    Content::Blank
                } else {
                    Content::Text(text)
                }
            }
            CellValue::Text(sid) => Content::Text(self.wb.strings.get(*sid).to_string()),
            value => Content::Value(value.clone()),
        }
    }

    /// Whether the cell shows part of an array whose formula is inside `rect`.
    fn spills_from_inside(&self, cell: (SheetId, RowId, ColId), rect: VisualRect) -> bool {
        let Some(anchor) = self.calc.is_spill_ghost(cell) else {
            return false;
        };
        let store = self.wb.sheet(cell.0);
        store
            .and_then(|s| s.rows.index_of(anchor.row).zip(s.cols.index_of(anchor.col)))
            .is_some_and(|(r, c)| rect.contains(r, c))
    }

    /// Pure-Rust native equivalent of [`Self::paste_cells`] / [`Self::paste_cells_with_values`].
    #[allow(clippy::too_many_arguments)]
    pub fn paste_cells_native(
        &mut self,
        sheet: u16,
        target: &[u32],
        origin: &[u32],
        tsv: &str,
        values_tsv: Option<&str>,
        styles: &str,
        merges: &[u32],
        what: &str,
        operation: &str,
        skip_blanks: bool,
        transpose: bool,
        now_ms: f64,
    ) -> Result<Vec<u32>, WasmEngineError> {
        self.paste_cells_checked_inner(
            sheet,
            target,
            origin,
            tsv,
            values_tsv,
            false,
            styles,
            merges,
            what,
            operation,
            skip_blanks,
            transpose,
            now_ms,
        )
    }

    /// Pure-Rust native equivalent of [`Self::paste_cells_same_workbook`].
    #[allow(clippy::too_many_arguments)]
    pub fn paste_cells_same_workbook_native(
        &mut self,
        sheet: u16,
        target: &[u32],
        origin: &[u32],
        tsv: &str,
        styles: &str,
        merges: &[u32],
        what: &str,
        operation: &str,
        skip_blanks: bool,
        transpose: bool,
        now_ms: f64,
    ) -> Result<Vec<u32>, WasmEngineError> {
        self.paste_cells_checked_inner(
            sheet,
            target,
            origin,
            tsv,
            None,
            true,
            styles,
            merges,
            what,
            operation,
            skip_blanks,
            transpose,
            now_ms,
        )
    }

    #[allow(clippy::too_many_arguments)]
    fn paste_cells_checked_inner(
        &mut self,
        sheet: u16,
        target: &[u32],
        origin: &[u32],
        tsv: &str,
        values_tsv: Option<&str>,
        same_workbook: bool,
        styles: &str,
        merges: &[u32],
        what: &str,
        operation: &str,
        skip_blanks: bool,
        transpose: bool,
        now_ms: f64,
    ) -> Result<Vec<u32>, WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        self.last_paste_notice = None;
        let options = PasteOptions::new(what, operation, skip_blanks, transpose);
        let (clip, downgraded) = clip_from_text_checked(
            &self.wb,
            sheet_id,
            &self.culture,
            self.external_link_count,
            same_workbook,
            options.what.has_formulas(),
            origin,
            tsv,
            values_tsv,
            styles,
            merges,
        )?;
        let res = self.paste_clip(&clip, sheet, target, &options, now_ms)?;
        if downgraded > 0 {
            self.last_paste_notice = Some(("EXTERNAL_FORMULA_PASTED_AS_VALUES", downgraded));
        }
        Ok(res)
    }

    #[allow(clippy::too_many_arguments)]
    pub fn paste_native(
        &mut self,
        sheet: u16,
        target: &[u32],
        what: &str,
        operation: &str,
        skip_blanks: bool,
        transpose: bool,
        now_ms: f64,
    ) -> Result<Vec<u32>, WasmEngineError> {
        let options = PasteOptions::new(what, operation, skip_blanks, transpose);
        let Some(clip) = self.clip.take() else {
            return Ok(Vec::new());
        };
        self.begin_edit_group();
        let result = match clip.cut {
            Some((from, range)) => self.move_cells(from, &range, sheet, target, now_ms),
            None => self.paste_clip(&clip, sheet, target, &options, now_ms),
        };
        self.end_edit_group();
        if clip.cut.is_none() || result.is_err() {
            self.clip = Some(clip);
        }
        result
    }

    fn paste_clip(
        &mut self,
        clip: &Clip,
        sheet: u16,
        target: &[u32],
        options: &PasteOptions,
        now_ms: f64,
    ) -> Result<Vec<u32>, WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let what = options.what;
        let lines = clip.rows.len() as u32;
        let (height, width) = if options.transpose {
            (clip.cols, lines)
        } else {
            (lines, clip.cols)
        };
        let Some(selected) = rect_from(target).filter(|_| height > 0 && width > 0) else {
            return Ok(target.to_vec());
        };
        let store = &self.wb.sheets[sheet as usize];
        // Over whole rows and columns, one line repeats down to the last cell in use.
        let selected_span = |whole: bool, copied_whole: bool, span: u32, copied: u32, last: u32| {
            if whole && copied == 1 && !copied_whole {
                last + 1
            } else if whole {
                1
            } else {
                span
            }
        };
        let all_rows = selected.top_row == 0 && selected.bottom_row + 1 >= store.rows.len();
        let all_cols = selected.left_col == 0 && selected.right_col + 1 >= store.cols.len();
        let used = (all_rows || all_cols)
            .then(|| store.used_visual_bounds())
            .flatten();
        let rows = selected_span(
            all_rows,
            clip.whole_cols,
            selected.row_span(),
            height,
            used.map_or(0, |u| u.bottom_row),
        );
        let cols = selected_span(
            all_cols,
            clip.whole_rows,
            selected.col_span(),
            width,
            used.map_or(0, |u| u.right_col),
        );
        let (rows, cols) = pasted_span(rows, height)
            .zip(pasted_span(cols, width))
            .unwrap_or((height, width));
        let (top, left) = (selected.top_row, selected.left_col);
        if rows > EXCEL_MAX_ROWS - top || cols > EXCEL_MAX_COLS - left {
            return Err(WasmEngineError::PasteDoesNotFit);
        }
        let area = VisualRect::normalized(top, left, top + rows - 1, left + cols - 1);
        let result = flat_rect(area).to_vec();
        self.make_room(sheet, area, now_ms)?;

        if what == PasteWhat::Widths {
            if clip.widths.is_empty() || options.transpose {
                return Ok(result);
            }
            let sheet_id = self.require_sheet_id(sheet)?;
            let mut edits = Vec::new();
            for col in left..=area.right_col {
                let source = clip.widths[((col - left) % width) as usize];
                let mut metric = self.axis_metric(sheet, true, col);
                metric.size_px = source.size_px;
                metric.explicitly_sized = source.explicitly_sized;
                let id = self.wb.sheets[sheet as usize].cols.id_at(col);
                edits.extend(id.map(|id| SheetEdit::Col(sheet_id, id, metric)));
            }
            self.apply_edits(edits, now_ms)?;
            return Ok(result);
        }

        let vi = is_vi_locale_id(&self.locale_id);
        if what.has_contents() {
            let tiles = (rows / height) as usize * (cols / width) as usize;
            let formulas = clip.cells.values().filter(|c| matches!(c.content, Content::Formula(..)));
            self.reserve_cell_edits(clip.cells.len() * tiles, formulas.count() * tiles);
        }
        self.edit_cells(now_ms, |engine, now| {
            let covered = if what.has_layout() {
                engine.unmerge_inside(sheet, area, None, now)?;
                HashSet::new()
            } else {
                engine.covered_cells(sheet, area)
            };
            let mut touched = Vec::new();
            let mut tallest = BTreeMap::new();
            let mut heap = HeapAhead::default();
            for row in top..=area.bottom_row {
                heap.before((clip.cells.len() / lines as usize).min(cols as usize));
                for col in left..=area.right_col {
                    if covered.contains(&(row, col)) {
                        continue;
                    }
                    let (r, c) = ((row - top) % height, (col - left) % width);
                    let (line, column) = if options.transpose { (c, r) } else { (r, c) };
                    let cell = clip.cell(line, column);
                    if options.skip_blanks && matches!(cell.content, Content::Blank) {
                        continue;
                    }
                    let coord = engine.coord_at(sheet, row, col)?;
                    let store = &engine.wb.sheets[sheet as usize];
                    let current = engine.wb.styles.get(store.get_style(coord.row, coord.col));
                    let style = what.restyle(&cell.style, current, vi);
                    if let Some(style) = &style {
                        let pt = tallest.entry(row).or_insert(0.0_f32);
                        *pt = pt.max(style.font_size_pt);
                    }
                    if what.has_comments() && !matches!(cell.style, ClipStyle::Keep) {
                        let old = store.get_comment(coord.row, coord.col);
                        let keeps = what == PasteWhat::Comments && cell.comment.is_none();
                        if !keeps && old != cell.comment.as_ref() {
                            engine
                                .apply_edit(SheetEdit::Comment(coord, cell.comment.clone()), now)?;
                        }
                    }
                    if what.has_links() && !matches!(cell.style, ClipStyle::Keep) {
                        engine.write_link(coord, cell.link.as_ref(), now)?;
                    }
                    let content = what.has_contents().then(|| {
                        let from = (clip.rows[line as usize], clip.left + column);
                        shifted(&cell.content, from, (row, col), options.transpose)
                    });
                    let content = match content {
                        Some(
                            Content::Formula(_, shown, _)
                            | Content::VerbatimFormula(_, shown, _, _)
                            | Content::Spilled(shown),
                        ) if !what.has_formulas() => Some(*shown),
                        other => other.map(|c| drop_outdated_value(c, &cell.content)),
                    };
                    let content = match (content, options.operation) {
                        (Some(content), Some(op)) => {
                            engine.combine(coord, (row, col), &content, op)
                        }
                        (content, _) => content,
                    };
                    if engine.write_cell(coord, (row, col), content, style, now)? {
                        touched.push(coord);
                    }
                }
            }
            if what.has_layout() {
                for tile_top in (top..=area.bottom_row).step_by(height as usize) {
                    for tile_left in (left..=area.right_col).step_by(width as usize) {
                        for m in &clip.merges {
                            let m = if options.transpose {
                                VisualRect::normalized(
                                    m.left_col,
                                    m.top_row,
                                    m.right_col,
                                    m.bottom_row,
                                )
                            } else {
                                *m
                            };
                            engine.merge_at(sheet, m, (tile_top, tile_left), now)?;
                        }
                    }
                }
            }
            engine.grow_rows(sheet, tallest, now)?;
            Ok(touched)
        })?;
        if let Some(rules) = &clip.rules {
            let of_rows = |i: u32| clip.rows[i as usize];
            let of_cols = |i: u32| clip.left + i;
            let rows: Lines = (top..=area.bottom_row)
                .map(|row| (row, (row - top) % height))
                .map(|(row, i)| (row, if options.transpose { of_cols(i) } else { of_rows(i) }))
                .collect();
            let cols: Lines = (left..=area.right_col)
                .map(|col| (col, (col - left) % width))
                .map(|(col, i)| (col, if options.transpose { of_rows(i) } else { of_cols(i) }))
                .collect();
            self.cut_rules(sheet, &[area], what.rules(), now_ms)?;
            self.paste_rules(rules, sheet, (&rows, &cols), what.rules(), options.transpose, now_ms)?;
        }
        Ok(result)
    }

    fn write_link(
        &mut self,
        at: CellCoord,
        link: Option<&Hyperlink>,
        now: u64,
    ) -> Result<(), WasmEngineError> {
        let store = self.wb.sheet(at.sheet);
        if store.is_some_and(|s| s.get_hyperlink(at.row, at.col) != link) {
            self.apply_edit(SheetEdit::Hyperlink(at, link.cloned()), now)?;
        }
        Ok(())
    }

    fn grow_rows(
        &mut self,
        sheet: u16,
        tallest: BTreeMap<u32, f32>,
        now: u64,
    ) -> Result<(), WasmEngineError> {
        let mut edits = Vec::new();
        let larger = tallest
            .into_iter()
            .filter(|&(_, pt)| pt > DEFAULT_FONT_SIZE_PT)
            .collect();
        self.push_taller_rows(sheet, larger, &mut edits)?;
        edits
            .into_iter()
            .try_for_each(|edit| self.apply_edit(edit, now))
    }

    /// Cells hidden under merged ones in `area`.
    fn covered_cells(&self, sheet: u16, area: VisualRect) -> HashSet<(u32, u32)> {
        let mut covered = HashSet::new();
        for (_, m) in self.wb.sheets[sheet as usize].active_merges() {
            if m.intersects(area) {
                for row in m.top_row..=m.bottom_row {
                    covered.extend((m.left_col..=m.right_col).map(|col| (row, col)));
                }
                covered.remove(&(m.top_row, m.left_col));
            }
        }
        covered
    }

    /// Splits the merged ranges touching `area`, except those inside `keep`.
    fn unmerge_inside(
        &mut self,
        sheet: u16,
        area: VisualRect,
        keep: Option<VisualRect>,
        now: u64,
    ) -> Result<(), WasmEngineError> {
        let store = &self.wb.sheets[sheet as usize];
        let sheet_id = store.id;
        let doomed: Vec<MergedRegion> = store
            .active_merges()
            .into_iter()
            .filter(|(_, m)| {
                m.intersects(area) && !keep.is_some_and(|k| k.contains(m.top_row, m.left_col))
            })
            .map(|(region, _)| region)
            .collect();
        doomed
            .into_iter()
            .try_for_each(|region| self.apply_edit(SheetEdit::Unmerge(sheet_id, region), now))
    }

    /// Merges `range`, given relative to the cell `at`.
    fn merge_at(
        &mut self,
        sheet: u16,
        range: VisualRect,
        at: (u32, u32),
        now: u64,
    ) -> Result<(), WasmEngineError> {
        let a = self.coord_at(sheet, at.0 + range.top_row, at.1 + range.left_col)?;
        let b = self.coord_at(sheet, at.0 + range.bottom_row, at.1 + range.right_col)?;
        let region = MergedRegion::new(a.row, a.col, b.row, b.col);
        self.apply_edit(SheetEdit::Merge(a.sheet, region), now)
    }

    /// Writes contents and style, each unless `None`. Returns whether the contents changed.
    fn write_cell(
        &mut self,
        coord: CellCoord,
        at: (u32, u32),
        content: Option<Content>,
        style: Option<CellStyle>,
        now: u64,
    ) -> Result<bool, WasmEngineError> {
        // A formula typed into a cell with the text format would stay text.
        let style_last = style.as_ref().is_some_and(is_explicit_text_style);
        let (before, after) = if style_last {
            (None, style)
        } else {
            (style, None)
        };
        if let Some(style) = before {
            self.apply_edit(SheetEdit::Style(coord, style), now)?;
        }
        let wrote = match content {
            None => false,
            Some(Content::Formula(text, shown, Some((is_cse, loaded_da, loaded_rect)))) => {
                let cached_val = match *shown {
                    Content::Value(v) => v,
                    Content::Text(s) => CellValue::Text(self.wb.strings.intern(&s)),
                    _ => CellValue::Empty,
                };
                self.write_internal_formula_cell(
                    coord.sheet,
                    at.0,
                    at.1,
                    &text,
                    cached_val,
                    is_cse,
                    loaded_da,
                    loaded_rect,
                    now,
                )?;
                true
            }
            Some(Content::Formula(text, _, None) | Content::Input(text)) => {
                self.apply_single_cell_edit_inner(coord.sheet, at.0, at.1, &text, now, true, false, false)?;
                true
            }
            Some(Content::VerbatimFormula(text, shown, (is_da, is_cse, array_ref), moved)) => {
                let cached_val = match *shown {
                    Content::Value(v) => v,
                    Content::Text(s) => CellValue::Text(self.wb.strings.intern(&s)),
                    _ => CellValue::Empty,
                };
                self.write_verbatim_formula_cell_with_meta(
                    coord,
                    &text,
                    cached_val,
                    is_da,
                    is_cse,
                    array_ref,
                    moved,
                    now,
                )?;
                true
            }
            Some(Content::Blank | Content::Spilled(_)) => {
                self.write_value(coord, CellValue::Empty, now)?
            }
            Some(Content::Value(value)) => self.write_value(coord, value, now)?,
            Some(Content::Text(text)) => {
                let sid = self.wb.strings.intern(&text);
                self.write_value(coord, CellValue::Text(sid), now)?
            }
        };
        if let Some(style) = after {
            self.apply_edit(SheetEdit::Style(coord, style), now)?;
        }
        Ok(wrote)
    }

    fn write_value(
        &mut self,
        coord: CellCoord,
        value: CellValue,
        now: u64,
    ) -> Result<bool, WasmEngineError> {
        let had_formula = self.bound_formulas.contains_key(&coord)
            || self.verbatim_formulas.contains_key(&coord);
        let store = self.wb.sheet(coord.sheet);
        let was_blank = store.is_none_or(|s| s.get_value(coord.row, coord.col).is_empty());
        if value.is_empty() && was_blank && !had_formula {
            return Ok(false);
        }
        self.write_plain_cell_value(coord, value, None, now)?;
        Ok(true)
    }

    fn typed_number(&self, text: &str) -> Option<f64> {
        let date1904 = self.wb.date_system_1904;
        match classify_user_input(text, &self.culture, date1904, false, true) {
            ClassifiedCellInput::Number { value, .. } => Some(value),
            _ => None,
        }
    }

    /// Number as it is typed into a formula.
    fn number_text(&self, n: f64) -> String {
        let text = NumberCulture::format_edit_text(n);
        if self.culture.decimal_sep == ',' {
            text
        } else {
            text.replace(',', ".")
        }
    }

    /// Result of `target op pasted`; `None` leaves the target as it is, as Excel does with text.
    fn combine(
        &self,
        coord: CellCoord,
        at: (u32, u32),
        pasted: &Content,
        op: char,
    ) -> Option<Content> {
        enum Operand {
            Number(f64),
            Formula(String),
        }
        let store = self.wb.sheet(coord.sheet)?;
        let operand = |content: &Content| match content {
            Content::Blank | Content::Spilled(_) => Some(Operand::Number(0.0)),
            Content::Value(CellValue::Number(n)) => Some(Operand::Number(*n)),
            Content::Formula(text, _, _) | Content::VerbatimFormula(text, _, _, _) => {
                Some(Operand::Formula(text.clone()))
            }
            Content::Input(text) => self.typed_number(text).map(Operand::Number),
            Content::Value(_) | Content::Text(_) => None,
        };
        let index = self.wb.sheets.iter().position(|s| s.id == coord.sheet)?;
        let current = match self.get_cell_formula(index as u16, at.0, at.1) {
            Some(text) => Operand::Formula(text),
            None => {
                let view = store.get_cell(coord.row, coord.col);
                operand(&self.shown_content(&view, None))?
            }
        };
        let term = |operand: &Operand| match operand {
            Operand::Number(n) => self.number_text(*n),
            Operand::Formula(text) => format!("({})", text.trim_start_matches('=')),
        };
        Some(match (current, operand(pasted)?) {
            (Operand::Number(a), Operand::Number(b)) => Content::Value(match op {
                '+' => CellValue::from_f64(round_15_significant(a + b)),
                '-' => CellValue::from_f64(round_15_significant(a - b)),
                '*' => CellValue::from_f64(a * b),
                _ if b == 0.0 => CellValue::Error(CellError::Div0),
                _ => CellValue::from_f64(a / b),
            }),
            (a, b) => Content::Formula(
                format!("={}{op}{}", term(&a), term(&b)),
                Box::new(Content::Blank),
                None,
            ),
        })
    }


    fn rect_has_filter_hidden_rows(&mut self, sheet_idx: usize, rect: VisualRect) -> bool {
        if self.filter_views.has_any_active() {
            self.ensure_spatials_synced();
        }
        let Some(store) = self.wb.sheets.get(sheet_idx) else {
            return false;
        };
        let has_lfv = self.filter_views.active_view_for(store.id).is_some();
        let has_af = store.is_filtering();
        if !has_lfv && !has_af {
            return false;
        }
        if store.rows.is_empty() {
            return false;
        }
        let hi = rect.bottom_row.min(store.rows.len() - 1);
        if rect.top_row > hi {
            return false;
        }
        let sp = self.spatials.get(sheet_idx);
        (rect.top_row..=hi).any(|r| {
            let Some(rid) = store.rows.id_at(r) else {
                return false;
            };
            let m = store.rows.metric_of(rid);
            if has_lfv {
                sp.is_some_and(|s| s.is_row_hidden(r)) && !m.hidden_by_hand
            } else {
                m.hidden_by_filter || (m.hidden && !m.hidden_by_hand)
            }
        })
    }

    /// Moves the cells of `range`. References to them follow, wherever they are.
    fn move_cells(
        &mut self,
        from: SheetId,
        range: &StableRange,
        sheet: u16,
        target: &[u32],
        now_ms: f64,
    ) -> Result<Vec<u32>, WasmEngineError> {
        let to = self.require_sheet_id(sheet)?;
        let source = self
            .wb
            .sheets
            .iter()
            .position(|s| s.id == from)
            .ok_or(WasmEngineError::CutCellsGone)?;
        let store = &self.wb.sheets[source];
        let rect = resolve_stable_range(range, &store.rows, &store.cols)
            .ok_or(WasmEngineError::CutCellsGone)?;
        let source = source as u16;
        let Some(selected) = rect_from(target) else {
            return Ok(Vec::new());
        };
        let (top, left) = (selected.top_row, selected.left_col);
        if rect.row_span() > EXCEL_MAX_ROWS - top || rect.col_span() > EXCEL_MAX_COLS - left {
            return Err(WasmEngineError::PasteDoesNotFit);
        }
        let moved = Move {
            from,
            rect,
            to,
            top,
            left,
        };
        let area = moved.target();
        let result = flat_rect(area).to_vec();
        if from == to && area == rect {
            return Ok(result);
        }
        if self.rect_has_filter_hidden_rows(source as usize, rect)
            || self.rect_has_filter_hidden_rows(sheet as usize, area)
        {
            return Err(WasmEngineError::CutMoveAcrossFilteredRows);
        }
        self.make_room(sheet, area, now_ms)?;
        let Some(clip) = self.read_clip(source, rect, true) else {
            return Ok(result);
        };
        let formulas = self.formulas_after_move(&moved);
        let names = self.names_after_move(&moved);
        self.edit_cells(now_ms, |engine, now| {
            let mut touched = Vec::new();
            engine.unmerge_inside(source, rect, None, now)?;
            engine.unmerge_inside(sheet, area, None, now)?;
            for (at, block) in [(source, rect), (sheet, area)] {
                for coord in engine.filled_cells(at, block) {
                    engine.write_value(coord, CellValue::Empty, now)?;
                    engine.apply_edit(SheetEdit::Style(coord, CellStyle::default()), now)?;
                    engine.apply_edit(SheetEdit::Comment(coord, None), now)?;
                    engine.write_link(coord, None, now)?;
                    touched.push(coord);
                }
            }
            for (&(line, col), cell) in &clip.cells {
                let at = (top + line, left + col);
                let coord = engine.coord_at(sheet, at.0, at.1)?;
                let style = match &cell.style {
                    ClipStyle::Full(style) => Some(style.clone()),
                    _ => None,
                };
                // Formulas are written below, once all moved cells are in place.
                let from_pos = (clip.rows[line as usize], clip.left + col);
                let content = match &cell.content {
                    Content::Formula(..) => None,
                    Content::VerbatimFormula(
                        text,
                        shown,
                        (is_da, is_cse, rect),
                        was_unshifted,
                    ) => Some(Content::VerbatimFormula(
                        text.clone(),
                        shown.clone(),
                        (*is_da, *is_cse, shift_opt_rect(*rect, from_pos, at, false)),
                        *was_unshifted || from != to || from_pos != at,
                    )),
                    other => Some(other.clone()),
                };
                engine.write_cell(coord, at, content, style, now)?;
                if cell.comment.is_some() {
                    engine.apply_edit(SheetEdit::Comment(coord, cell.comment.clone()), now)?;
                }
                engine.write_link(coord, cell.link.as_ref(), now)?;
                touched.push(coord);
            }
            for m in &clip.merges {
                engine.merge_at(sheet, *m, (top, left), now)?;
            }
            for (coord, text, cached_val, is_cse_array, loaded_da, loaded_rect) in formulas {
                touched.push(engine.write_formula_preserving_cache(
                    coord,
                    &text,
                    cached_val,
                    is_cse_array,
                    loaded_da,
                    loaded_rect,
                    now,
                )?);
            }
            Ok(touched)
        })?;
        if !names.is_empty() {
            self.apply_edits(names, now_ms)?;
            // Formulas that use the names now depend on other cells.
            self.reproject_all_live_formulas();
            self.recalculate();
        }
        let kinds = PasteWhat::All.rules();
        self.cut_rules(source, &[rect], kinds, now_ms)?;
        self.cut_rules(sheet, &[area], kinds, now_ms)?;
        let rows: Lines = (area.top_row..=area.bottom_row).zip(rect.top_row..).collect();
        let cols: Lines = (area.left_col..=area.right_col).zip(rect.left_col..).collect();
        let rules = clip.rules.as_deref().unwrap_or_default();
        self.paste_rules(rules, sheet, (&rows, &cols), kinds, false, now_ms)?;
        Ok(result)
    }

    #[allow(clippy::too_many_arguments)]
    fn write_formula_preserving_cache(
        &mut self,
        coord: CellCoord,
        text: &str,
        cached_val: CellValue,
        is_cse_array: bool,
        loaded_da: bool,
        loaded_rect: Option<VisualRect>,
        now: u64,
    ) -> Result<CellCoord, WasmEngineError> {
        let at = self
            .wb
            .sheet(coord.sheet)
            .and_then(|s| s.rows.index_of(coord.row).zip(s.cols.index_of(coord.col)));
        let Some((row, col)) = at else {
            return Ok(coord);
        };
        self.write_internal_formula_cell(
            coord.sheet,
            row,
            col,
            text,
            cached_val,
            is_cse_array,
            loaded_da,
            loaded_rect,
            now,
        )
    }

    fn filled_cells(&self, sheet: u16, rect: VisualRect) -> Vec<CellCoord> {
        let store = &self.wb.sheets[sheet as usize];
        let mut cells = Vec::new();
        store.for_each_cell_in_visual_rect(rect, |_, _, rid, cid, _| {
            cells.push(CellCoord::new(store.id, rid, cid));
        });
        cells
    }

    /// Formulas that change because cells move, with the place each one has afterwards.
    #[allow(clippy::type_complexity)]
    fn formulas_after_move(
        &self,
        moved: &Move,
    ) -> Vec<(
        CellCoord,
        String,
        CellValue,
        bool,
        bool,
        Option<VisualRect>,
    )> {
        let (Some(source), Some(target)) = (self.wb.sheet(moved.from), self.wb.sheet(moved.to))
        else {
            return Vec::new();
        };
        let area = moved.target();
        let mut out = Vec::new();
        for (&coord, rec) in &self.bound_formulas {
            let place = self
                .wb
                .sheet(coord.sheet)
                .and_then(|s| s.rows.index_of(coord.row).zip(s.cols.index_of(coord.col)));
            let Some((row, col)) = place else {
                continue;
            };
            let moves = coord.sheet == moved.from && moved.rect.contains(row, col);
            if !moves && coord.sheet == moved.to && area.contains(row, col) {
                continue;
            }
            let owner = if moves { moved.to } else { coord.sheet };
            let Some(mut ast) = self.calc.ast_of(rec.fid).cloned() else {
                continue;
            };
            let mut changed = moves;
            for_each_reference(&mut ast, |node| {
                let sheet = match node {
                    ExprAst::CellRef(cr) => &mut cr.sheet,
                    ExprAst::RangeRef(rr) => &mut rr.sheet,
                    _ => return,
                };
                let refers_to = match sheet {
                    BoundSheet::Current => Some(coord.sheet),
                    BoundSheet::Local(id) => Some(*id),
                    BoundSheet::Named(name) => self.wb.sheet_id_by_name(name),
                    BoundSheet::External(_) => None,
                };
                let name_for = |id: SheetId| {
                    if id == owner {
                        BoundSheet::Current
                    } else {
                        BoundSheet::Local(id)
                    }
                };
                if refers_to == Some(moved.from) && move_reference(node, moved, source, target) {
                    changed = true;
                    match node {
                        ExprAst::CellRef(cr) => cr.sheet = name_for(moved.to),
                        ExprAst::RangeRef(rr) => rr.sheet = name_for(moved.to),
                        _ => {}
                    }
                } else {
                    let sheet = match node {
                        ExprAst::CellRef(cr) => Some(&mut cr.sheet),
                        ExprAst::RangeRef(rr) => Some(&mut rr.sheet),
                        _ => None,
                    };
                    if let Some(sheet) = sheet {
                        if *sheet == BoundSheet::Current && owner != coord.sheet {
                            *sheet = BoundSheet::Local(coord.sheet);
                        }
                    }
                }
            });
            if !changed {
                continue;
            }
            let after = if moves {
                let (r, c) = moved.shifted(row, col);
                match target.cell_ids_at(r, c) {
                    Some((rid, cid)) => CellCoord::new(moved.to, rid, cid),
                    None => continue,
                }
            } else {
                coord
            };
            let cached_val = self
                .wb
                .sheet(coord.sheet)
                .map(|s| s.get_value(coord.row, coord.col))
                .unwrap_or(CellValue::Empty);
            let shifted_rect = if moves {
                let (to_r, to_c) = moved.shifted(row, col);
                rec.loaded_array_ref.and_then(|r| {
                    let dr = i64::from(to_r) - i64::from(row);
                    let dc = i64::from(to_c) - i64::from(col);
                    let r1 = u32::try_from(i64::from(r.top_row) + dr).ok()?;
                    let c1 = u32::try_from(i64::from(r.left_col) + dc).ok()?;
                    let r2 = u32::try_from(i64::from(r.bottom_row) + dr).ok()?;
                    let c2 = u32::try_from(i64::from(r.right_col) + dc).ok()?;
                    (r2 < EXCEL_MAX_ROWS && c2 < EXCEL_MAX_COLS)
                        .then(|| VisualRect::normalized(r1, c1, r2, c2))
                })
            } else {
                rec.loaded_array_ref
            };
            out.push((
                after,
                self.formula_text(owner, &ast),
                cached_val,
                rec.is_cse_array,
                rec.loaded_is_dynamic_array,
                shifted_rect,
            ));
        }
        out
    }

    /// Names that refer to moved cells.
    fn names_after_move(&self, moved: &Move) -> Vec<SheetEdit> {
        let (Some(source), Some(target)) = (self.wb.sheet(moved.from), self.wb.sheet(moved.to))
        else {
            return Vec::new();
        };
        let mut edits = Vec::new();
        for name in &self.wb.defined_names {
            let Some(home) = name.scope.or_else(|| self.wb.sheets.first().map(|s| s.id)) else {
                continue;
            };
            let Ok(mut ast) = parse_formula(&self.wb, home, &name.formula) else {
                continue;
            };
            let mut changed = false;
            for_each_reference(&mut ast, |node| {
                let sheet = match node {
                    ExprAst::CellRef(cr) => &cr.sheet,
                    ExprAst::RangeRef(rr) => &rr.sheet,
                    _ => return,
                };
                let refers_to = match sheet {
                    BoundSheet::Current => Some(home),
                    BoundSheet::Local(id) => Some(*id),
                    BoundSheet::Named(name) => self.wb.sheet_id_by_name(name),
                    BoundSheet::External(_) => None,
                };
                if refers_to == Some(moved.from) && move_reference(node, moved, source, target) {
                    changed = true;
                    match node {
                        ExprAst::CellRef(cr) => cr.sheet = BoundSheet::Local(moved.to),
                        ExprAst::RangeRef(rr) => rr.sheet = BoundSheet::Local(moved.to),
                        _ => {}
                    }
                }
            });
            if changed {
                let dialect = FormulaDialect::OpenXmlXlfn;
                let next = DefinedName {
                    formula: format_expr_ast(&self.wb, home, &ast, dialect, &self.culture),
                    ..name.clone()
                };
                edits.push(SheetEdit::Name(name.scope, name.name.clone(), Some(next)));
            }
        }
        edits
    }

    fn formula_text(&self, owner: SheetId, ast: &ExprAst) -> String {
        let dialect = FormulaDialect::DisplayWithCulture(self.culture);
        format_expr_ast(&self.wb, owner, ast, dialect, &self.culture)
    }

    /// Points the formulas of a copied sheet that name the original at the copy.
    #[cfg(feature = "collab")]
    pub(super) fn follow_sheet_copy(
        &mut self,
        from: SheetId,
        to: SheetId,
        now: u64,
    ) -> Result<(), WasmEngineError> {
        let mut edits = Vec::new();
        for (&coord, rec) in self.bound_formulas.iter().filter(|(at, _)| at.sheet == to) {
            let Some(mut ast) = self.calc.ast_of(rec.fid).cloned() else {
                continue;
            };
            let mut changed = false;
            for_each_reference(&mut ast, |node| {
                let sheet = match node {
                    ExprAst::CellRef(cr) => Some(&mut cr.sheet),
                    ExprAst::RangeRef(rr) => Some(&mut rr.sheet),
                    _ => None,
                };
                if let Some(sheet) = sheet {
                    if *sheet == BoundSheet::Local(from) {
                        *sheet = BoundSheet::Current;
                        changed = true;
                    }
                }
            });
            if changed {
                let cached_val = self
                    .wb
                    .sheet(coord.sheet)
                    .map(|s| s.get_value(coord.row, coord.col))
                    .unwrap_or(CellValue::Empty);
                edits.push((
                    coord,
                    self.formula_text(to, &ast),
                    cached_val,
                    rec.is_cse_array,
                    rec.loaded_is_dynamic_array,
                    rec.loaded_array_ref,
                ));
            }
        }
        let mut verbatim_edits = Vec::new();
        if let (Some(orig_name), Some(new_name)) = (
            self.wb.sheet(from).map(|s| s.name.clone()),
            self.wb.sheet(to).map(|s| s.name.clone()),
        ) {
            for (&coord, vrec) in self
                .verbatim_formulas
                .iter()
                .filter(|(at, _)| at.sheet == to)
            {
                let rewritten = super::structure::rewrite_sheet_refs_in_formula(
                    &vrec.xml_formula,
                    &orig_name,
                    &new_name,
                );
                if rewritten != vrec.xml_formula {
                    let cached_val = self
                        .wb
                        .sheet(coord.sheet)
                        .map(|s| s.get_value(coord.row, coord.col))
                        .unwrap_or(CellValue::Empty);
                    verbatim_edits.push((
                        coord,
                        format!("={rewritten}"),
                        cached_val,
                        vrec.is_dynamic_array,
                        vrec.is_cse_array,
                        vrec.array_ref,
                        vrec.unshifted,
                    ));
                }
            }
        }
        let mut touched = Vec::with_capacity(edits.len());
        for (coord, text, cached_val, is_cse_array, loaded_da, loaded_rect) in edits {
            let at = self.write_formula_preserving_cache(
                coord,
                &text,
                cached_val,
                is_cse_array,
                loaded_da,
                loaded_rect,
                now,
            )?;
            touched.push((at.sheet, at.row, at.col));
        }
        for (coord, display_formula, cached_val, is_da, is_cse, array_ref, unshifted) in
            verbatim_edits
        {
            self.write_verbatim_formula_cell_with_meta(
                coord,
                &display_formula,
                cached_val,
                is_da,
                is_cse,
                array_ref,
                unshifted,
                now,
            )?;
        }
        self.resync_formulas_and_recalc(&touched);
        Ok(())
    }


    pub fn fill_range_native(
        &mut self,
        sheet: u16,
        source: &[u32],
        target: &[u32],
        mode: &str,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let (Some(src), Some(dst)) = (rect_from(source), rect_from(target)) else {
            return Ok(());
        };
        self.settle_loaded_spills();
        self.make_room(sheet, dst, now_ms)?;
        let Some(clip) = self
            .read_clip(sheet, src, false)
            .filter(|c| !c.rows.is_empty())
        else {
            return Ok(());
        };
        let what = match mode {
            "formats" => PasteWhat::Formats,
            "values" => PasteWhat::Formulas,
            _ => PasteWhat::All,
        };
        let series_mode = match mode {
            "auto" | "values" => FillMode::Auto,
            "inverted" => FillMode::Inverted,
            "series" => FillMode::Series,
            _ => FillMode::Copy,
        };
        let down = dst.top_row < src.top_row || dst.bottom_row > src.bottom_row;
        let lines = clip.rows.len() as u32;
        let date1904 = self.wb.date_system_1904;
        let series: Vec<Series> = if down {
            (0..clip.cols)
                .map(|c| (0..lines).map(|r| seed(clip.cell(r, c))).collect())
                .map(|seeds| Series::new(seeds, series_mode, date1904))
                .collect()
        } else {
            (0..lines)
                .map(|r| (0..clip.cols).map(|c| seed(clip.cell(r, c))).collect())
                .map(|seeds| Series::new(seeds, series_mode, date1904))
                .collect()
        };
        // Target lines with their distance from the first source line, nearest first.
        let store = &self.wb.sheets[sheet as usize];
        let filtering = self.is_filtering(sheet);
        let shown = |row: &u32| {
            let id = store.rows.id_at(*row);
            !filtering || !id.is_some_and(|id| store.rows.metric_of(id).hidden)
        };
        let places: Vec<(u32, i64)> = if down {
            let after = (src.bottom_row + 1..=dst.bottom_row).filter(shown);
            let before = (dst.top_row..src.top_row).rev().filter(shown);
            after
                .zip(i64::from(lines)..)
                .chain(before.zip((i64::MIN..0).rev()))
                .collect()
        } else {
            let after = src.right_col + 1..=dst.right_col;
            let before = (dst.left_col..src.left_col).rev();
            after
                .zip(i64::from(clip.cols)..)
                .chain(before.zip((i64::MIN..0).rev()))
                .collect()
        };
        self.begin_edit_group();
        let mut result = self.edit_cells(now_ms, |engine, now| {
            if what.has_layout() {
                engine.unmerge_inside(sheet, dst, Some(src), now)?;
            }
            let mut touched = Vec::new();
            let mut tallest = BTreeMap::new();
            for &(place, at) in &places {
                for (across, line) in series.iter().enumerate() {
                    let across = across as u32;
                    let index = line.source_index(at) as u32;
                    let (r, c) = if down {
                        (index, across)
                    } else {
                        (across, index)
                    };
                    let (row, col) = if down {
                        (place, src.left_col + across)
                    } else {
                        (clip.rows[across as usize], place)
                    };
                    let cell = clip.cell(r, c);
                    let coord = engine.coord_at(sheet, row, col)?;
                    let store = &engine.wb.sheets[sheet as usize];
                    let current = engine.wb.styles.get(store.get_style(coord.row, coord.col));
                    let style = what.restyle(&cell.style, current, false);
                    if let Some(style) = &style {
                        let pt = tallest.entry(row).or_insert(0.0_f32);
                        *pt = pt.max(style.font_size_pt);
                    }
                    let content = what.has_contents().then(|| match line.value_at(at) {
                        Some(Seed::Number(n) | Seed::Date(n)) => {
                            Content::Value(CellValue::from_f64(n))
                        }
                        Some(Seed::Text(text)) => Content::Text(text),
                        Some(Seed::Other) | None => {
                            let from = (clip.rows[r as usize], clip.left + c);
                            let content = shifted(&cell.content, from, (row, col), false);
                            drop_outdated_value(content, &cell.content)
                        }
                    });
                    if what.has_links() {
                        engine.write_link(coord, cell.link.as_ref(), now)?;
                    }
                    if engine.write_cell(coord, (row, col), content, style, now)? {
                        touched.push(coord);
                    }
                }
            }
            if what.has_layout() && !filtering {
                let span = if down { lines } else { clip.cols };
                for m in &clip.merges {
                    let (first, last) = if down {
                        (m.top_row, m.bottom_row)
                    } else {
                        (m.left_col, m.right_col)
                    };
                    for &(place, at) in &places {
                        let fits = places.iter().any(|&(p, _)| p == place + last - first);
                        if at.rem_euclid(i64::from(span)) != i64::from(first) || !fits {
                            continue;
                        }
                        let (rel_merge, corner) = if down {
                            (
                                VisualRect::normalized(
                                    0,
                                    m.left_col,
                                    m.bottom_row - m.top_row,
                                    m.right_col,
                                ),
                                (place, src.left_col),
                            )
                        } else {
                            (
                                VisualRect::normalized(
                                    m.top_row,
                                    0,
                                    m.bottom_row,
                                    m.right_col - m.left_col,
                                ),
                                (src.top_row, place),
                            )
                        };
                        engine.merge_at(sheet, rel_merge, corner, now)?;
                    }
                }
            }
            engine.grow_rows(sheet, tallest, now)?;
            Ok(touched)
        });
        if result.is_ok() {
            result = self.fill_rules(&clip, sheet, (src, dst), down, &places, what, now_ms);
        }
        self.end_edit_group();
        result
    }

    /// Extends the rules of the filled cells `src` over `dst`. `places` are the lines filled, with
    /// their distance from the first line of `src`.
    #[allow(clippy::too_many_arguments)]
    fn fill_rules(
        &mut self,
        clip: &Clip,
        sheet: u16,
        (src, dst): (VisualRect, VisualRect),
        down: bool,
        places: &[(u32, i64)],
        what: PasteWhat,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let along = |span: u32, source: &dyn Fn(u32) -> u32| -> Lines {
            places
                .iter()
                .map(|&(to, at)| (to, source(at.rem_euclid(i64::from(span)) as u32)))
                .collect()
        };
        let rows = clip.rows.iter().map(|&row| (row, row)).collect();
        let cols = (src.left_col..=src.right_col).map(|col| (col, col)).collect();
        let (rows, cols) = if down {
            (along(clip.rows.len() as u32, &|i| clip.rows[i as usize]), cols)
        } else {
            (rows, along(clip.cols, &|i| src.left_col + i))
        };
        self.cut_rules(sheet, &dst.minus(src), what.rules(), now_ms)?;
        let rules = clip.rules.as_deref().unwrap_or_default();
        self.paste_rules(rules, sheet, (&rows, &cols), what.rules(), false, now_ms)
    }

    #[allow(clippy::too_many_arguments)]
    pub fn fill_steps_native(
        &mut self,
        sheet: u16,
        range: &[u32],
        along_rows: bool,
        kind: &str,
        step: &str,
        stop: &str,
        now_ms: f64,
    ) -> Result<Vec<u32>, WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let Some(mut area) = rect_from(range) else {
            return Ok(Vec::new());
        };
        let number = |text: &str| {
            let number = self.typed_number(text);
            number.ok_or(WasmEngineError::SeriesNeedsNumber)
        };
        let step = number(step)?;
        let stop = match stop.trim() {
            "" => None,
            text => Some(number(text)?),
        };
        let (room, selected) = if along_rows {
            (EXCEL_MAX_COLS - area.left_col, area.col_span())
        } else {
            (EXCEL_MAX_ROWS - area.top_row, area.row_span())
        };
        let store = &self.wb.sheets[sheet as usize];
        let grid = if along_rows {
            store.cols.len()
        } else {
            store.rows.len()
        };
        let open_ended = selected == 1 || selected >= grid;
        const MAX_OPEN_ENDED_SERIES: u32 = 50_000;
        let limit = if open_ended {
            room.min(MAX_OPEN_ENDED_SERIES + 1)
        } else {
            selected
        };
        if open_ended && stop.is_none() {
            return Err(WasmEngineError::SeriesNeedsStop);
        }
        let starts: Vec<(u32, u32)> = if along_rows {
            (area.top_row..=area.bottom_row)
                .map(|row| (row, area.left_col))
                .collect()
        } else {
            (area.left_col..=area.right_col)
                .map(|col| (area.top_row, col))
                .collect()
        };
        let date1904 = self.wb.date_system_1904;
        let mut lines = Vec::new();
        for (row, col) in starts {
            let CellValue::Number(first) = store.get_value_at(row, col) else {
                continue;
            };
            if kind == "growth" && open_ended {
                let Some(stop_val) = stop else {
                    return Err(WasmEngineError::SeriesNeedsStop);
                };
                if first == 0.0 || step == 1.0 || step == -1.0 {
                    return Err(WasmEngineError::SeriesNeedsStop);
                }
                if step == 0.0 {
                    // Sequence is `first, 0, 0, ...`: if `stop` lies strictly beyond 0 from
                    // `first`, 0 can never reach `stop`.
                    if (first > 0.0 && stop_val < 0.0) || (first < 0.0 && stop_val > 0.0) {
                        return Err(WasmEngineError::SeriesNeedsStop);
                    }
                } else if step > 0.0 && step < 1.0 {
                    if (first > 0.0 && stop_val <= 0.0) || (first < 0.0 && stop_val >= 0.0) {
                        return Err(WasmEngineError::SeriesNeedsStop);
                    }
                } else if step < 0.0 && step > -1.0 && stop_val == 0.0 {
                    return Err(WasmEngineError::SeriesNeedsStop);
                }
            }
            let passed = |value: f64| {
                stop.is_some_and(|stop| {
                    if kind == "growth" {
                        if step < 0.0 {
                            if step.abs() >= 1.0 {
                                value.abs() > stop.abs()
                            } else {
                                value.abs() < stop.abs()
                            }
                        } else if step == 0.0 {
                            if first > 0.0 {
                                value < stop
                            } else {
                                value > stop
                            }
                        } else {
                            let grows = (first >= 0.0 && step >= 1.0)
                                || (first < 0.0 && step < 1.0);
                            if grows { value > stop } else { value < stop }
                        }
                    } else if step >= 0.0 {
                        value > stop
                    } else {
                        value < stop
                    }
                })
            };
            let mut values = Vec::new();
            while (values.len() as u32) < limit {
                let next = stepped(kind, first, step, values.len(), values.last(), date1904);
                match next.filter(|v| v.is_finite() && !passed(*v)) {
                    Some(value) => {
                        if open_ended && values.last() == Some(&value) {
                            // Degenerated to a constant (e.g. `step = 0` after step 1 or float
                            // stagnation). If `value == stop` (e.g. `first=10, step=0, stop=0`),
                            // we already reached `stop` and can finish cleanly!
                            if stop == Some(value) {
                                break;
                            }
                            return Err(WasmEngineError::SeriesNeedsStop);
                        }
                        values.push(value);
                    }
                    None => break,
                }
                if open_ended && (values.len() as u32) > MAX_OPEN_ENDED_SERIES {
                    return Err(WasmEngineError::SeriesNeedsStop);
                }
            }
            let style = store
                .cell_ids_at(row, col)
                .map(|(r, c)| self.wb.styles.get(store.get_style(r, c)).clone())
                .unwrap_or_default();
            lines.push((row, col, values, style));
        }
        let longest = lines.iter().map(|l| l.2.len() as u32).max();
        let Some(longest) = longest else {
            return Err(WasmEngineError::SeriesNeedsStart);
        };
        if longest == 0 {
            return Ok(flat_rect(area).to_vec());
        }
        if open_ended && along_rows {
            area.right_col = area.left_col + longest - 1;
        } else if open_ended {
            area.bottom_row = area.top_row + longest - 1;
        }
        if self.wb.sheets[sheet as usize]
            .active_merges()
            .iter()
            .any(|(_, m)| m.intersects(area))
        {
            return Err(WasmEngineError::MergedCellsInRange);
        }
        self.make_room(sheet, area, now_ms)?;
        self.edit_cells(now_ms, |engine, now| {
            let mut touched = Vec::new();
            for (row, col, values, style) in lines {
                for (i, value) in (0u32..).zip(values).skip(1) {
                    let at = if along_rows {
                        (row, col + i)
                    } else {
                        (row + i, col)
                    };
                    let coord = engine.coord_at(sheet, at.0, at.1)?;
                    let content = Content::Value(CellValue::from_f64(value));
                    engine.write_cell(coord, at, Some(content), Some(style.clone()), now)?;
                    touched.push(coord);
                }
            }
            Ok(touched)
        })?;
        Ok(flat_rect(area).to_vec())
    }
}

/// Moves `node` along when every cell it refers to moves.
fn move_reference(
    node: &mut ExprAst,
    moved: &Move,
    source: &SheetStore,
    target: &SheetStore,
) -> bool {
    let row_of = |axis: &BoundAxis<RowId>| axis.resolve_index(Some(&source.rows), EXCEL_MAX_ROWS);
    let col_of = |axis: &BoundAxis<ColId>| axis.resolve_index(Some(&source.cols), EXCEL_MAX_COLS);
    let place = |row: (u32, bool), col: (u32, bool)| {
        if !moved.rect.contains(row.0, col.0) {
            return None;
        }
        let (r, c) = moved.shifted(row.0, col.0);
        let (rid, cid) = target.cell_ids_at(r, c)?;
        Some((
            BoundAxis::Live {
                id: rid,
                absolute: row.1,
            },
            BoundAxis::Live {
                id: cid,
                absolute: col.1,
            },
        ))
    };
    match node {
        ExprAst::CellRef(cr) => {
            let Some((r, c)) = row_of(&cr.row)
                .zip(col_of(&cr.col))
                .and_then(|(r, c)| place(r, c))
            else {
                return false;
            };
            (cr.row, cr.col) = (r, c);
            true
        }
        ExprAst::RangeRef(rr) => {
            let first = row_of(&rr.r1)
                .zip(col_of(&rr.c1))
                .and_then(|(r, c)| place(r, c));
            let last = row_of(&rr.r2)
                .zip(col_of(&rr.c2))
                .and_then(|(r, c)| place(r, c));
            let Some((first, last)) = first.zip(last) else {
                return false;
            };
            (rr.r1, rr.c1) = first;
            (rr.r2, rr.c2) = last;
            true
        }
        _ => false,
    }
}

fn shift_opt_rect(
    rect_opt: Option<VisualRect>,
    from: (u32, u32),
    to: (u32, u32),
    transpose: bool,
) -> Option<VisualRect> {
    if transpose {
        return None;
    }
    let rect = rect_opt?;
    let dr = i64::from(to.0) - i64::from(from.0);
    let dc = i64::from(to.1) - i64::from(from.1);
    let r1 = u32::try_from(i64::from(rect.top_row) + dr).ok()?;
    let c1 = u32::try_from(i64::from(rect.left_col) + dc).ok()?;
    let r2 = u32::try_from(i64::from(rect.bottom_row) + dr).ok()?;
    let c2 = u32::try_from(i64::from(rect.right_col) + dc).ok()?;
    (r2 < EXCEL_MAX_ROWS && c2 < EXCEL_MAX_COLS).then(|| VisualRect::normalized(r1, c1, r2, c2))
}

/// `content` as it reads in the cell `to` after being copied from `from`.
fn shifted(content: &Content, from: (u32, u32), to: (u32, u32), transpose: bool) -> Content {
    match content {
        Content::Formula(text, shown, meta) => {
            let text = if transpose {
                transpose_formula(text, from, to)
            } else {
                translate_shared_formula(text, from, to)
            };
            let next_meta = meta.map(|(is_cse, is_da, rect)| {
                (is_cse, is_da, shift_opt_rect(rect, from, to, transpose))
            });
            Content::Formula(text, shown.clone(), next_meta)
        }
        Content::VerbatimFormula(text, shown, (is_da, is_cse, rect), was_unshifted) => {
            Content::VerbatimFormula(
                text.clone(),
                shown.clone(),
                (*is_da, *is_cse, shift_opt_rect(*rect, from, to, transpose)),
                *was_unshifted || from != to || transpose,
            )
        }
        other => other.clone(),
    }
}

/// A copied formula that now reads other cells must not start from the value of its source: it
/// would be kept, and look right, when the new external reference has no cached value.
fn drop_outdated_value(content: Content, source: &Content) -> Content {
    match (content, source) {
        (Content::Formula(text, _, meta), Content::Formula(before, ..)) if text != *before => {
            Content::Formula(text, Box::new(Content::Blank), meta)
        }
        (content, _) => content,
    }
}

fn seed(cell: &ClipCell) -> Seed {
    let is_date = match &cell.style {
        ClipStyle::Full(style) => number_format_category(style) == "date",
        _ => false,
    };
    match &cell.content {
        Content::Value(CellValue::Number(n)) if is_date => Seed::Date(*n),
        Content::Value(CellValue::Number(n)) => Seed::Number(*n),
        Content::Text(text) => Seed::Text(text.clone()),
        _ => Seed::Other,
    }
}

/// The `n`-th value of a series that starts with `first`.
fn stepped(
    kind: &str,
    first: f64,
    step: f64,
    n: usize,
    previous: Option<&f64>,
    date1904: bool,
) -> Option<f64> {
    let count = n as f64;
    let by_months = |months: f64| -> Option<f64> {
        if !months.is_finite() || months.abs() > 1e12 {
            return None;
        }
        let (y, m, d, ..) = serial_to_ymdhms(first.floor(), date1904)?;
        let at = i64::from(y)
            .checked_mul(12)?
            .checked_add(i64::from(m) - 1)?
            .checked_add(months as i64)?;
        let (y, m) = (
            i32::try_from(at.div_euclid(12)).ok()?,
            at.rem_euclid(12) as u32 + 1,
        );
        let serial = ymd_to_serial(y, m, d.min(days_in_month(y, m)), date1904)?;
        Some(serial + first.fract())
    };
    match kind {
        "growth" => Some(round_15_significant(first * step.powf(count))),
        "month" => by_months(step.trunc() * count),
        "year" => by_months(step.trunc() * count * 12.0),
        "weekday" => {
            let Some(&previous) = previous else {
                return Some(first);
            };
            let step_trunc = step.trunc();
            if !step_trunc.is_finite() || step_trunc.abs() > 1e15 {
                return None;
            }
            let k = step_trunc as i64;
            if k == 0 {
                return Some(previous);
            }
            let prev_floor = previous.floor();
            if !prev_floor.is_finite() || prev_floor.abs() > 1e15 {
                return None;
            }
            let base_day = prev_floor as i64;
            let frac = previous - prev_floor;
            let shift = if date1904 { 6i64 } else { 0i64 };
            // 0 = Sat, 1 = Sun, 2 = Mon, 3 = Tue, 4 = Wed, 5 = Thu, 6 = Fri
            let dow = base_day.checked_add(shift)?.rem_euclid(7);
            let target_day = if k > 0 {
                let (mon, tot) = if dow >= 2 {
                    let wd = dow - 2;
                    (base_day.checked_sub(wd)?, wd.checked_add(k)?)
                } else {
                    let next_mon = base_day.checked_add(2 - dow)?;
                    (next_mon, k.checked_sub(1)?)
                };
                let weeks = tot.div_euclid(5);
                let rem = tot.rem_euclid(5);
                mon.checked_add(weeks.checked_mul(7)?)?.checked_add(rem)?
            } else {
                let (mon, tot) = if dow >= 2 {
                    let wd = dow - 2;
                    (base_day.checked_sub(wd)?, wd.checked_add(k)?)
                } else {
                    let prev_fri = base_day.checked_sub(dow + 1)?;
                    let prev_mon = prev_fri.checked_sub(4)?;
                    (prev_mon, 4i64.checked_add(k.checked_add(1)?)?)
                };
                let weeks = tot.div_euclid(5);
                let rem = tot.rem_euclid(5);
                mon.checked_add(weeks.checked_mul(7)?)?.checked_add(rem)?
            };
            Some((target_day as f64) + frac)
        }
        _ => Some(round_15_significant(first + step * count)),
    }
}
