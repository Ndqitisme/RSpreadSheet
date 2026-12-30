//! The commands of the Data menu that rewrite a block of cells: sort, remove duplicates, text to
//! columns and subtotals, with the current region and the header row they start from.

use std::cmp::Ordering;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::fmt::Write as _;
use std::ops::RangeInclusive;

use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{SortOrder, SortSpec, MAX_OUTLINE_LEVEL};

use super::filter::ColumnKind;
use super::rules::CellPos;
use super::ui::outline::{CLEAR, SHOW_DETAIL};
use super::ui::{
    CellRecord, JsonFields, SheetEdit, flat_rect, push_css_color, push_json_str, rect_from,
};
use super::*;

/// More groups than this mean that the data is not sorted, and take many seconds to calculate.
const MAX_SUBTOTALS: usize = 10_000;


/// What a sort level compares. A colour level brings the cells with that colour together.
#[derive(Clone, Copy, PartialEq, Eq)]
enum SortBy {
    Value,
    Fill(Option<u32>),
    Font(Option<u32>),
}

struct SortLevel {
    col: u32,
    by: SortBy,
    descending: bool,
}

/// Declared in Excel's ascending order.
#[derive(Clone, Copy)]
enum SortKey {
    Number(f64),
    /// Position of the text in the order of the user's language.
    Text(u32),
    Bool(bool),
    Error,
    /// Whether the cell has the colour of its level.
    Color(bool),
    Blank,
}

impl SortKey {
    fn compare(self, other: Self, descending: bool) -> Ordering {
        let rank = |key: Self| match key {
            Self::Number(_) => 0,
            Self::Text(_) => 1,
            Self::Bool(_) => 2,
            Self::Error => 3,
            Self::Color(_) => 4,
            Self::Blank => 5,
        };
        let ascending = match (self, other) {
            (Self::Blank, _) | (_, Self::Blank) => return rank(self).cmp(&rank(other)),
            (Self::Number(a), Self::Number(b)) => a.total_cmp(&b),
            (Self::Text(a), Self::Text(b)) => a.cmp(&b),
            (Self::Bool(a), Self::Bool(b)) => a.cmp(&b),
            (Self::Color(a), Self::Color(b)) => b.cmp(&a),
            _ => rank(self).cmp(&rank(other)),
        };
        if descending { ascending.reverse() } else { ascending }
    }
}

/// How Text to Columns cuts a line.
enum SplitRule {
    Delimited {
        delimiters: Vec<char>,
        merge: bool,
        quote: Option<char>,
    },
    /// Character positions where a new column starts.
    Fixed(Vec<usize>),
}

impl SplitRule {
    /// `breaks` selects fixed width.
    fn new(delimiters: &str, merge: bool, quote: Option<char>, breaks: Option<Vec<u32>>) -> Self {
        match breaks {
            Some(at) => Self::Fixed(at.into_iter().map(|b| b as usize).collect()),
            None => Self::Delimited {
                delimiters: delimiters.chars().collect(),
                merge,
                quote,
            },
        }
    }

    fn split(&self, line: &str) -> Vec<String> {
        match self {
            Self::Fixed(breaks) => {
                let chars: Vec<char> = line.chars().collect();
                let mut starts: Vec<usize> = breaks.iter().copied().filter(|b| *b < chars.len()).collect();
                starts.extend([0, chars.len()]);
                starts.compact_sort();
                starts.dedup();
                starts
                    .windows(2)
                    .map(|w| chars[w[0]..w[1]].iter().collect::<String>().trim().to_string())
                    .collect()
            }
            Self::Delimited {
                delimiters,
                merge,
                quote,
            } => {
                let mut parts = vec![String::new()];
                let mut quoted = false;
                let mut at_start = true;
                let mut after_delimiter = false;
                let mut chars = line.chars().peekable();
                while let Some(c) = chars.next() {
                    if quoted {
                        if Some(c) != *quote {
                            if let Some(last) = parts.last_mut() {
                                last.push(c);
                            }
                        } else if chars.peek() == quote.as_ref() {
                            chars.next();
                            if let Some(last) = parts.last_mut() {
                                last.push(c);
                            }
                        } else {
                            quoted = false;
                        }
                    } else if delimiters.contains(&c) {
                        if !(*merge && after_delimiter) {
                            parts.push(String::new());
                        }
                        at_start = true;
                        after_delimiter = true;
                        continue;
                    } else if at_start && Some(c) == *quote {
                        quoted = true;
                    } else if let Some(last) = parts.last_mut() {
                        last.push(c);
                    }
                    at_start = false;
                    after_delimiter = false;
                }
                parts
            }
        }
    }
}

/// Column format in Text to Columns.
#[derive(Clone, Copy, PartialEq, Eq)]
enum SplitFormat {
    General,
    Text,
    /// Positions of day, month and year.
    Date([usize; 3]),
    Skip,
}

impl SplitFormat {
    fn parse(name: &str) -> Self {
        match name {
            "text" => Self::Text,
            "dmy" => Self::Date([0, 1, 2]),
            "mdy" => Self::Date([1, 0, 2]),
            "ymd" => Self::Date([2, 1, 0]),
            "skip" => Self::Skip,
            _ => Self::General,
        }
    }
}

/// Rewrites a date in the given order as `dd/mm/yyyy`. Digits without separators are cut in the
/// same order; two-digit years follow Excel: up to 29 is 20xx.
fn date_as_dmy(text: &str, [day, month, year]: [usize; 3]) -> Option<String> {
    let text = text.trim();
    let mut parts: Vec<&str> = text.split(['/', '-', '.', ' ']).filter(|p| !p.is_empty()).collect();
    if parts.len() == 1 && matches!(text.len(), 6 | 8) && text.is_ascii() {
        let long = text.len() - 4;
        parts.clear();
        let mut at = 0;
        for i in 0..3 {
            let len = if i == year { long } else { 2 };
            parts.push(text.get(at..at + len)?);
            at += len;
        }
    }
    if parts.len() != 3 {
        return None;
    }
    let y: u32 = parts[year].parse().ok()?;
    let y = match (parts[year].len(), y) {
        (1 | 2, 0..=29) => 2000 + y,
        (1 | 2, _) => 1900 + y,
        _ => y,
    };
    Some(format!("{}/{}/{y}", parts[day], parts[month]))
}

/// Grows `(row, col)` to the block of filled cells around it: the largest rectangle whose
/// surrounding cells, corners included, are all blank.
fn grow_region(
    (row, col): (u32, u32),
    limit: (u32, u32),
    filled: impl Fn(RangeInclusive<u32>, RangeInclusive<u32>) -> bool,
) -> VisualRect {
    let mut r = VisualRect::normalized(row, col, row, col);
    loop {
        let before = r;
        let cols = |r: VisualRect| r.left_col.saturating_sub(1)..=(r.right_col + 1).min(limit.1);
        let rows = |r: VisualRect| r.top_row.saturating_sub(1)..=(r.bottom_row + 1).min(limit.0);
        while r.bottom_row < limit.0 && filled(r.bottom_row + 1..=r.bottom_row + 1, cols(r)) {
            r.bottom_row += 1;
        }
        while r.top_row > 0 && filled(r.top_row - 1..=r.top_row - 1, cols(r)) {
            r.top_row -= 1;
        }
        while r.right_col < limit.1 && filled(rows(r), r.right_col + 1..=r.right_col + 1) {
            r.right_col += 1;
        }
        while r.left_col > 0 && filled(rows(r), r.left_col - 1..=r.left_col - 1) {
            r.left_col -= 1;
        }
        if r == before {
            return r;
        }
    }
}

fn js_err(err: WasmEngineError) -> JsValue {
    JsValue::from_str(&err.to_string())
}

#[wasm_bindgen]
impl WorkbookEngine {
    /// `[top, left, bottom, right]` of the filled block around a cell, as Ctrl+Shift+* selects it.
    #[must_use]
    pub fn current_region(&self, sheet: u16, row: u32, col: u32) -> Vec<u32> {
        let Some(store) = self.wb.sheets.get(sheet as usize) else {
            return vec![row, col, row, col];
        };
        let limit = store
            .used_visual_bounds()
            .map_or((row, col), |u| (u.bottom_row.max(row), u.right_col.max(col)));
        let region = grow_region((row, col), limit, |rows, cols| {
            rows.into_iter()
                .any(|r| cols.clone().any(|c| self.is_filled(store, r, c)))
        });
        flat_rect(region).to_vec()
    }

    /// JSON `DataDescription` of a range: whether its first row reads as a header, and the title,
    /// kind and colours of each column.
    #[must_use]
    pub fn describe_data(&self, sheet: u16, range: &[u32]) -> String {
        let (Some(store), Some(rect)) = (self.wb.sheets.get(sheet as usize), rect_from(range)) else {
            return String::from("{\"hasHeader\":false,\"columns\":[]}");
        };
        let below = (rect.top_row + 1).min(rect.bottom_row)..=rect.bottom_row;
        let kinds: Vec<ColumnKind> = (rect.left_col..=rect.right_col)
            .map(|c| self.column_kind(sheet, below.clone(), c))
            .collect();
        let mut out = String::new();
        let mut json = JsonFields::open(&mut out);
        let header = self.has_header(store, rect, &kinds);
        json.key("hasHeader").push_str(if header { "true" } else { "false" });
        let list = json.key("columns");
        list.push('[');
        for (col, kind) in (rect.left_col..=rect.right_col).zip(kinds) {
            if col > rect.left_col {
                list.push(',');
            }
            let mut styles: HashSet<rspreadsheet_model::StyleId> = HashSet::new();
            let column = VisualRect::normalized(rect.top_row, col, rect.bottom_row, col);
            store.for_each_cell_in_visual_rect(column, |_, _, _, _, view| {
                styles.insert(view.style);
            });
            let mut fields = JsonFields::open(list);
            push_json_str(fields.key("title"), &self.display_at(store, rect.top_row, col));
            push_json_str(fields.key("kind"), kind.name());
            for (name, color) in [
                ("fills", (|s| s.bg_argb) as fn(&CellStyle) -> Option<u32>),
                ("fonts", |s| s.fg_argb),
            ] {
                let mut colors: Vec<u32> =
                    styles.iter().filter_map(|id| color(self.wb.styles.get(*id))).collect();
                colors.compact_sort();
                colors.dedup();
                let list = fields.key(name);
                list.push('[');
                for (i, argb) in colors.into_iter().enumerate() {
                    if i > 0 {
                        list.push(',');
                    }
                    push_css_color(list, argb);
                }
                list.push(']');
            }
            fields.close();
        }
        list.push(']');
        json.close();
        out
    }

    /// Distinct texts in the given columns of `range`. The host puts them in the order of the user's
    /// language and passes their positions to [`Self::sort_range`].
    #[must_use]
    pub fn sort_texts(&self, sheet: u16, range: &[u32], cols: &[u32]) -> Vec<String> {
        self.text_ids(sheet, rect_from(range), cols).1
    }

    /// Sorts the rows of `range`, which has no header row. `levels` holds `column, by, descending,
    /// colour` per level, where `by` is 0 for values, 1 for the cell colour and 2 for the font colour,
    /// and colour is `RRGGBB` plus one, or 0 for cells without one. `ranks` is the position of each
    /// text of [`Self::sort_texts`] for the columns compared by value.
    pub fn sort_range(
        &mut self,
        sheet: u16,
        range: &[u32],
        levels: &[u32],
        ranks: &[u32],
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.sort_range_native(sheet, range, levels, ranks, now_ms)
            .map_err(js_err)
    }

    /// Removes the rows of `range` whose displayed values in `cols` repeat an earlier row, moves the
    /// rest up and returns how many were removed.
    pub fn remove_duplicates(
        &mut self,
        sheet: u16,
        range: &[u32],
        cols: &[u32],
        now_ms: f64,
    ) -> Result<u32, JsValue> {
        self.remove_duplicates_native(sheet, range, cols, now_ms)
            .map_err(js_err)
    }

    /// JSON `SplitPreview` of splitting the column `source`: its first `limit` rows, the number of
    /// columns, and how many filled cells the result would replace.
    #[allow(clippy::too_many_arguments)]
    #[must_use]
    pub fn split_preview(
        &self,
        sheet: u16,
        source: &[u32],
        delimiters: &str,
        merge: bool,
        quote: Option<char>,
        breaks: Option<Vec<u32>>,
        formats: Vec<String>,
        target: &[u32],
        limit: u32,
    ) -> String {
        let rule = SplitRule::new(delimiters, merge, quote, breaks);
        let mut out = String::new();
        let mut json = JsonFields::open(&mut out);
        let (Some(store), Some(rect), &[top, left]) =
            (self.wb.sheets.get(sheet as usize), rect_from(source), target)
        else {
            json.close();
            return out;
        };
        let (mut columns, mut replaced) = (0, 0u32);
        let list = json.key("rows");
        list.push('[');
        for row in rect.top_row..=rect.bottom_row {
            let parts = rule.split(&self.display_at(store, row, rect.left_col));
            columns = columns.max(parts.len());
            let at = top + (row - rect.top_row);
            let kept = (0..parts.len()).filter(|i| split_format(&formats, *i) != SplitFormat::Skip);
            replaced += (left..)
                .zip(kept)
                .filter(|&(col, _)| {
                    let own = col == rect.left_col && (rect.top_row..=rect.bottom_row).contains(&at);
                    !own && self.is_filled(store, at, col)
                })
                .count() as u32;
            if row - rect.top_row < limit {
                list.push_str(if row == rect.top_row { "[" } else { ",[" });
                for (i, part) in parts.iter().enumerate() {
                    if i > 0 {
                        list.push(',');
                    }
                    push_json_str(list, part);
                }
                list.push(']');
            }
        }
        list.push(']');
        let _ = write!(json.key("columns"), "{columns}");
        let _ = write!(json.key("replaced"), "{replaced}");
        json.close();
        out
    }

    /// Splits the texts of the column `source` into columns starting at `target` (`[row, col]`).
    /// `breaks` selects fixed width. `formats` holds `general`, `text`, `dmy`, `mdy`, `ymd` or `skip`
    /// per column.
    #[allow(clippy::too_many_arguments)]
    pub fn split_text(
        &mut self,
        sheet: u16,
        source: &[u32],
        delimiters: &str,
        merge: bool,
        quote: Option<char>,
        breaks: Option<Vec<u32>>,
        formats: Vec<String>,
        target: &[u32],
        now_ms: f64,
    ) -> Result<(), JsValue> {
        let rule = SplitRule::new(delimiters, merge, quote, breaks);
        self.split_text_native(sheet, source, &rule, &formats, target, now_ms)
            .map_err(js_err)
    }

    /// Adds a subtotal row below each run of equal values in `group_col` and a grand total below
    /// `range`, which has no header row. `function` is the first argument of `SUBTOTAL`; `labels` are
    /// the group label, with `{}` for the value, and the grand total label. Without `cols` the
    /// existing subtotals are only removed.
    #[allow(clippy::too_many_arguments)]
    pub fn add_subtotals(
        &mut self,
        sheet: u16,
        range: &[u32],
        group_col: u32,
        function: u8,
        cols: &[u32],
        replace: bool,
        labels: Vec<String>,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.add_subtotals_native(sheet, range, group_col, function, cols, replace, &labels, now_ms)
            .map_err(js_err)
    }
}

fn split_format(formats: &[String], column: usize) -> SplitFormat {
    formats.get(column).map_or(SplitFormat::General, |f| SplitFormat::parse(f))
}

impl WorkbookEngine {
    fn is_filled(&self, store: &SheetStore, row: u32, col: u32) -> bool {
        store.cell_ids_at(row, col).is_some_and(|(rid, cid)| {
            let view = store.get_cell(rid, cid);
            !view.value.is_empty() || view.formula.is_some()
        })
    }

    /// Excel's guess: titles are text over other kinds of values, or are formatted differently from
    /// the row below.
    fn has_header(&self, store: &SheetStore, rect: VisualRect, kinds: &[ColumnKind]) -> bool {
        if rect.top_row == rect.bottom_row {
            return false;
        }
        let look = |row, col| {
            let (rid, cid) = store.cell_ids_at(row, col)?;
            let s = self.wb.styles.get(store.get_style(rid, cid));
            Some((s.bold, s.italic, s.bg_argb, s.fg_argb, s.font_size_pt.to_bits(), s.h_align))
        };
        let (mut texts, mut others, mut differs, mut styled) = (0, 0, false, false);
        for (col, kind) in (rect.left_col..=rect.right_col).zip(kinds) {
            match store.get_value_at(rect.top_row, col) {
                CellValue::Empty => continue,
                CellValue::Text(_) => texts += 1,
                _ => others += 1,
            }
            differs |= *kind != ColumnKind::Text;
            styled |= look(rect.top_row, col) != look(rect.top_row + 1, col);
        }
        texts > 0 && (styled || (others == 0 && differs))
    }

    /// Texts in the given columns with their position in the list next to them. Its order depends on
    /// the texts alone: the recovery journal replays ranks on a workbook that numbered them otherwise.
    fn text_ids(
        &self,
        sheet: u16,
        rect: Option<VisualRect>,
        cols: &[u32],
    ) -> (BTreeMap<rspreadsheet_model::StringId, usize>, Vec<String>) {
        let mut ids = BTreeMap::new();
        if let (Some(store), Some(rect)) = (self.wb.sheets.get(sheet as usize), rect) {
            for &col in cols {
                let column = VisualRect::normalized(rect.top_row, col, rect.bottom_row, col);
                store.for_each_cell_in_visual_rect(column, |_, _, _, _, view| {
                    if let CellValue::Text(id) = view.value {
                        ids.insert(id, 0);
                    }
                });
            }
        }
        let mut texts: Vec<String> = ids
            .keys()
            .map(|&id| self.wb.strings.get(id).to_string())
            .collect();
        texts.compact_sort();
        for (&id, position) in &mut ids {
            *position = texts.partition_point(|text| text.as_str() < self.wb.strings.get(id));
        }
        (ids, texts)
    }

    /// Height of the merged cells in `rect` when they cut it into equal blocks of rows, 1 when there
    /// are none, `None` when moving rows would tear them.
    fn merged_block_height(store: &SheetStore, rect: VisualRect) -> Option<u32> {
        let merges: Vec<VisualRect> = store
            .active_merges()
            .into_iter()
            .map(|(_, m)| m)
            .filter(|m| m.intersects(rect))
            .collect();
        let Some(first) = merges.first() else {
            return Some(1);
        };
        let height = first.row_span();
        let mut per_column: HashMap<(u32, u32), u32> = HashMap::new();
        for m in &merges {
            let inside = m.top_row >= rect.top_row
                && m.bottom_row <= rect.bottom_row
                && m.left_col >= rect.left_col
                && m.right_col <= rect.right_col;
            if !inside || m.row_span() != height || !(m.top_row - rect.top_row).is_multiple_of(height) {
                return None;
            }
            *per_column.entry((m.left_col, m.right_col)).or_default() += 1;
        }
        let whole = rect.row_span().is_multiple_of(height);
        (whole && per_column.values().all(|n| n * height == rect.row_span())).then_some(height)
    }

    fn sort_key(
        &self,
        store: &SheetStore,
        row: u32,
        level: &SortLevel,
        texts: &BTreeMap<rspreadsheet_model::StringId, usize>,
        ranks: &[u32],
    ) -> SortKey {
        let rgb = |argb: Option<u32>| argb.map(|c| c & 0x00FF_FFFF);
        let ids = store.cell_ids_at(row, level.col);
        let style_id = ids.map_or(rspreadsheet_model::StyleId::DEFAULT, |(rid, cid)| {
            store.get_style(rid, cid)
        });
        let style = self.wb.styles.get(style_id);
        match level.by {
            SortBy::Fill(color) => return SortKey::Color(rgb(style.bg_argb) == color),
            SortBy::Font(color) => return SortKey::Color(rgb(style.fg_argb) == color),
            SortBy::Value => {}
        }
        let Some((rid, cid)) = ids else {
            return SortKey::Blank;
        };
        let view = store.get_cell(rid, cid);
        match view.value {
            CellValue::Empty => SortKey::Blank,
            CellValue::Number(n) => SortKey::Number(n),
            CellValue::Bool(b) => SortKey::Bool(b),
            CellValue::Error(_) => SortKey::Error,
            CellValue::Text(id) => {
                SortKey::Text(texts.get(&id).and_then(|i| ranks.get(*i)).copied().unwrap_or(0))
            }
        }
    }

    pub fn sort_range_native(
        &mut self,
        sheet: u16,
        range: &[u32],
        levels: &[u32],
        ranks: &[u32],
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let Some(rect) = rect_from(range) else {
            return Ok(());
        };
        let levels: Vec<SortLevel> = levels
            .as_chunks::<4>()
            .0
            .iter()
            .map(|&[col, by, descending, color]| SortLevel {
                col,
                by: match by {
                    1 => SortBy::Fill(color.checked_sub(1)),
                    2 => SortBy::Font(color.checked_sub(1)),
                    _ => SortBy::Value,
                },
                descending: descending == 1,
            })
            .collect();
        let by_value: Vec<u32> = levels
            .iter()
            .filter(|l| l.by == SortBy::Value)
            .map(|l| l.col)
            .collect();
        let (texts, _) = self.text_ids(sheet, Some(rect), &by_value);

        let store = &self.wb.sheets[sheet as usize];
        let height =
            Self::merged_block_height(store, rect).ok_or(WasmEngineError::SortAcrossMergedCells)?;
        let filter_rect = self.filter_rect(sheet);
        let sorting_auto_filter = filter_rect.is_some_and(|f| {
            rect.top_row > f.top_row
                && rect.bottom_row <= f.bottom_row
                && rect.left_col <= f.right_col
                && rect.right_col >= f.left_col
        });
        let filtering = store.is_filtering();
        // As in Excel, manually hidden rows stay where they are; when sorting an AutoFilter
        // range while a filter is active, rows hidden only by the filter are sorted together with
        // the rest of the range and the filter is reapplied afterwards so clearing it leaves the
        // full dataset sorted cleanly.
        let blocks: Vec<u32> = (rect.top_row..=rect.bottom_row)
            .step_by(height as usize)
            .filter(|&r| {
                if !self.spatials[sheet as usize].is_row_hidden(r) {
                    return true;
                }
                if sorting_auto_filter && filtering {
                    store
                        .rows
                        .id_at(r)
                        .is_none_or(|rid| !store.rows.metric_of(rid).hidden_by_hand)
                } else {
                    false
                }
            })
            .collect();
        let mut order: Vec<(u32, Vec<SortKey>)> = blocks
            .iter()
            .map(|&row| {
                let keys = levels.iter().map(|l| self.sort_key(store, row, l, &texts, ranks));
                (row, keys.collect())
            })
            .collect();
        order.sort_by(|(_, a), (_, b)| {
            a.iter()
                .zip(b)
                .zip(&levels)
                .map(|((a, b), level)| a.compare(*b, level.descending))
                .find(|o| o.is_ne())
                .unwrap_or(Ordering::Equal)
        });

        let mut moves = Vec::new();
        for (&to, &(from, _)) in blocks.iter().zip(&order) {
            if to != from {
                for i in 0..height {
                    for col in rect.left_col..=rect.right_col {
                        moves.push(((to + i, col), Some((from + i, col))));
                    }
                }
            }
        }
        let filter = store.auto_filter.clone().filter(|_| {
            filter_rect.is_some_and(|f| {
                (f.top_row + 1, f.bottom_row) == (rect.top_row, rect.bottom_row)
                    && by_value.iter().all(|c| (f.left_col..=f.right_col).contains(c))
            })
        });
        self.begin_edit_group();
        let mut result = self.rearrange_cells(sheet, &moves, now_ms);
        if let (Ok(()), Some(mut filter)) = (&result, filter) {
            let store = &self.wb.sheets[sheet as usize];
            filter.sort_specs = levels
                .iter()
                .filter(|l| l.by == SortBy::Value)
                .filter_map(|l| {
                    Some(SortSpec {
                        col: store.cols.id_at(l.col)?,
                        order: if l.descending {
                            SortOrder::Descending
                        } else {
                            SortOrder::Ascending
                        },
                    })
                })
                .collect();
            result = if filtering {
                self.apply_filter_state(sheet, filter, now_ms)
            } else {
                self.apply_edits(vec![SheetEdit::AutoFilter(sheet_id, Some(filter))], now_ms)
            };
        } else if result.is_ok() && sorting_auto_filter && filtering {
            result = self.refresh_filter_native(sheet, false, now_ms);
        }
        self.end_edit_group();
        result
    }

    /// Fills each cell with what another cell held before the call, or with nothing.
    pub(crate) fn rearrange_cells(
        &mut self,
        sheet: u16,
        moves: &[(CellPos, Option<CellPos>)],
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let records: Vec<CellRecord> = moves
            .iter()
            .map(|(_, from)| {
                from.map_or_else(CellRecord::default, |(r, c)| self.read_record(sheet, r, c))
            })
            .collect();
        let formulas = records.iter().filter(|rec| rec.formula.is_some()).count();
        self.reserve_cell_edits(records.len(), formulas);
        self.edit_cells(now_ms, |engine, now| {
            let mut touched = Vec::with_capacity(moves.len());
            let mut heap = HeapAhead::default();
            for (&(to, from), rec) in moves.iter().zip(records) {
                heap.before(1);
                let coord = engine.write_record(sheet, to, &rec, from.unwrap_or(to), now)?;
                let store = &engine.wb.sheets[sheet as usize];
                let relinked = store.get_hyperlink(coord.row, coord.col) != rec.link.as_ref();
                if store.get_comment(coord.row, coord.col) != rec.comment.as_ref() {
                    engine.apply_edit(SheetEdit::Comment(coord, rec.comment), now)?;
                }
                if relinked {
                    engine.apply_edit(SheetEdit::Hyperlink(coord, rec.link), now)?;
                }
                touched.push(coord);
            }
            Ok(touched)
        })
    }

    pub(crate) fn refuse_merges(&self, sheet: u16, rect: VisualRect) -> Result<(), WasmEngineError> {
        let merges = self.wb.sheets[sheet as usize].active_merges();
        if merges.iter().any(|(_, m)| m.intersects(rect)) {
            return Err(WasmEngineError::MergedCellsInRange);
        }
        Ok(())
    }

    pub fn remove_duplicates_native(
        &mut self,
        sheet: u16,
        range: &[u32],
        cols: &[u32],
        now_ms: f64,
    ) -> Result<u32, WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let Some(req) = rect_from(range) else {
            return Ok(0);
        };
        let store = &self.wb.sheets[sheet as usize];
        let Some(used) = store.used_visual_bounds() else {
            return Ok(0);
        };
        if !req.intersects(used) {
            return Ok(0);
        }
        let rect = VisualRect::normalized(
            req.top_row.max(used.top_row),
            req.left_col.max(used.left_col),
            req.bottom_row.min(used.bottom_row),
            req.right_col.min(used.right_col),
        );
        self.refuse_merges(sheet, rect)?;
        let store = &self.wb.sheets[sheet as usize];
        let mut seen: HashSet<Vec<String>> = HashSet::new();
        let kept: Vec<u32> = (rect.top_row..=rect.bottom_row)
            .filter(|&row| {
                let key: Vec<String> = cols
                    .iter()
                    .map(|&c| self.display_at(store, row, c).to_lowercase())
                    .collect();
                // Skip all-blank rows so duplicate removal never silently deletes blank rows and
                // matches `inspect_cleanup_suggestions`'s duplicate count 1:1.
                if key.iter().all(String::is_empty) {
                    return true;
                }
                seen.insert(key)
            })
            .collect();
        let removed = rect.row_span() - kept.len() as u32;
        if removed == 0 {
            return Ok(0);
        }
        let mut moves = Vec::new();
        let mut sources = kept.into_iter();
        for to in rect.top_row..=rect.bottom_row {
            let from = sources.next();
            if from != Some(to) {
                for col in rect.left_col..=rect.right_col {
                    moves.push(((to, col), from.map(|row| (row, col))));
                }
            }
        }
        let filtering = self.is_filtering(sheet);
        self.begin_edit_group();
        let mut result = self.rearrange_cells(sheet, &moves, now_ms);
        // Rows moved under the filter, so which of them it hides has to be worked out again.
        if filtering && result.is_ok() {
            result = self.refresh_filter_native(sheet, false, now_ms);
        }
        self.end_edit_group();
        result.map(|()| removed)
    }

    /// Pure-Rust native equivalent of [`Self::split_text`].
    #[allow(clippy::too_many_arguments)]
    pub fn split_text_with_options_native(
        &mut self,
        sheet: u16,
        source: &[u32],
        delimiters: &str,
        merge: bool,
        quote: Option<char>,
        breaks: Option<Vec<u32>>,
        formats: &[String],
        target: &[u32],
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let rule = SplitRule::new(delimiters, merge, quote, breaks);
        self.split_text_native(sheet, source, &rule, formats, target, now_ms)
    }

    fn split_text_native(
        &mut self,
        sheet: u16,
        source: &[u32],
        rule: &SplitRule,
        formats: &[String],
        target: &[u32],
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let (Some(rect), &[top, left]) = (rect_from(source), target) else {
            return Ok(());
        };
        let store = &self.wb.sheets[sheet as usize];
        let mut cells = Vec::new();
        for row in rect.top_row..=rect.bottom_row {
            let line = self.display_at(store, row, rect.left_col);
            if line.is_empty() {
                continue;
            }
            let kept = rule
                .split(&line)
                .into_iter()
                .enumerate()
                .map(|(i, part)| (split_format(formats, i), part))
                .filter(|(format, _)| *format != SplitFormat::Skip);
            for (col, (format, part)) in (left..).zip(kept) {
                cells.push((top + (row - rect.top_row), col, format, part));
            }
        }
        let Some(last_col) = cells.iter().map(|c| c.1).max() else {
            return Ok(());
        };
        let bottom = top + (rect.bottom_row - rect.top_row);
        self.refuse_merges(sheet, VisualRect::normalized(top, left, bottom, last_col))?;
        self.coord_at(sheet, bottom, last_col)?;
        self.edit_cells(now_ms, |engine, now| {
            let mut touched = Vec::with_capacity(cells.len());
            for (row, col, format, part) in cells {
                let coord = engine.coord_at(sheet, row, col)?;
                let style = engine.wb.sheets[sheet as usize].get_style(coord.row, coord.col);
                let mut style = engine.wb.styles.get(style).clone();
                let value = engine.split_value(format, &part, &mut style);
                engine.write_plain_cell_value(coord, value, Some(style), now)?;
                touched.push(coord);
            }
            Ok(touched)
        })
    }

    /// Value of one part in its column format; `style` receives the number format that goes with it.
    fn split_value(&mut self, format: SplitFormat, part: &str, style: &mut CellStyle) -> CellValue {
        if format == SplitFormat::Text {
            style.num_fmt_id = 49;
            style.num_fmt_code = Some("@".to_string());
        } else if is_explicit_text_style(style) {
            style.num_fmt_id = 0;
            style.num_fmt_code = None;
        }
        let date1904 = self.wb.date_system_1904;
        let dated = match format {
            SplitFormat::Date(order) => date_as_dmy(part, order)
                .and_then(|dmy| try_parse_date(&dmy, &NumberCulture::VI_VN_PINNED, date1904))
                .map(|(serial, _)| {
                    let shown = if self.culture.decimal_sep == ',' {
                        (14, None)
                    } else {
                        (164, Some("mm/dd/yyyy"))
                    };
                    (serial, Some(shown))
                }),
            _ => None,
        };
        let input = match dated {
            Some((value, auto_format)) => ClassifiedCellInput::Number { value, auto_format },
            None => {
                // When the user explicitly chose a Date order (`dmy`/`mdy`/`ymd`) and the text
                // is not valid in that order, keep it as text (as Excel does) instead of falling
                // back to the locale's default date order.
                let as_text = format == SplitFormat::Text
                    || matches!(format, SplitFormat::Date(_))
                    || part.starts_with(['\'', '=']);
                if as_text && !part.is_empty() {
                    ClassifiedCellInput::Text {
                        text: part.to_string(),
                        force_text_format: false,
                    }
                } else {
                    classify_user_input(part, &self.culture, date1904, false, true)
                }
            }
        };
        match input {
            ClassifiedCellInput::Number { value, auto_format } => {
                if let Some((id, code)) = auto_format {
                    let general = style.num_fmt_id == 0 && style.num_fmt_code.is_none();
                    if general || dated.is_some() {
                        style.num_fmt_id = id;
                        style.num_fmt_code = code.map(str::to_string);
                    }
                }
                CellValue::from_f64(value)
            }
            ClassifiedCellInput::Bool(b) => CellValue::Bool(b),
            ClassifiedCellInput::Error(err) => CellValue::Error(err),
            ClassifiedCellInput::Empty => CellValue::Empty,
            ClassifiedCellInput::Text { text, .. } | ClassifiedCellInput::Formula(text) => {
                CellValue::Text(self.wb.strings.intern(&text))
            }
        }
    }

    /// Whether a row holds subtotals made by [`Self::add_subtotals`] or by Excel.
    fn is_subtotal_row(&self, sheet: u16, row: u32, rect: VisualRect) -> bool {
        (rect.left_col..=rect.right_col).any(|col| {
            self.get_cell_formula(sheet, row, col)
                .is_some_and(|f| f.starts_with("=SUBTOTAL("))
        })
    }

    #[allow(clippy::too_many_arguments)]
    pub fn add_subtotals_native(
        &mut self,
        sheet: u16,
        range: &[u32],
        group_col: u32,
        function: u8,
        cols: &[u32],
        replace: bool,
        labels: &[String],
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let (Some(rect), [group_label, grand_label]) = (rect_from(range), labels) else {
            return Ok(());
        };
        self.refuse_merges(sheet, rect)?;
        self.update_calc_clock(now_ms);
        self.begin_edit_group();
        let result = self.write_subtotals(
            sheet, rect, group_col, function, cols, replace, group_label, grand_label, now_ms,
        );
        self.end_edit_group();
        result
    }

    #[allow(clippy::too_many_arguments)]
    fn write_subtotals(
        &mut self,
        sheet: u16,
        mut rect: VisualRect,
        group_col: u32,
        function: u8,
        cols: &[u32],
        replace: bool,
        group_label: &str,
        grand_label: &str,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        if !cols.is_empty() {
            if group_col < rect.left_col || group_col > rect.right_col {
                return Err(WasmEngineError::CellOutOfBounds {
                    row: rect.top_row,
                    col: group_col,
                });
            }
            for &c in cols {
                if c < rect.left_col || c > rect.right_col {
                    return Err(WasmEngineError::CellOutOfBounds {
                        row: rect.top_row,
                        col: c,
                    });
                }
            }
        }

        let mut existing: Vec<u32> = (rect.top_row..=rect.bottom_row)
            .filter(|&row| self.is_subtotal_row(sheet, row, rect))
            .collect();
        let effective_cols: Vec<u32> = cols.iter().copied().filter(|&c| c != group_col).collect();
        let store = &self.wb.sheets[sheet as usize];
        let mut previous = None;
        let mut groups = 0;
        for row in (rect.top_row..=rect.bottom_row).filter(|r| existing.binary_search(r).is_err()) {
            let title = Some(self.display_at(store, row, group_col).to_lowercase());
            groups += usize::from(title != previous);
            previous = title;
        }
        if groups > MAX_SUBTOTALS && !effective_cols.is_empty() {
            return Err(WasmEngineError::TooManyGroups);
        }
        // Outer groups first: those inside open once they can be seen.
        while self.edit_outline_native(sheet, &[rect.top_row, rect.bottom_row], &[], SHOW_DETAIL, 0, now_ms)? {}
        if replace && !existing.is_empty() {
            if existing.len() as u32 == rect.row_span() {
                return Ok(());
            }
            self.delete_row_set(sheet, &existing, now_ms)?;
            rect.bottom_row -= existing.len() as u32;
            existing.clear();
            self.edit_outline_native(sheet, &[rect.top_row, rect.bottom_row], &[], CLEAR, 0, now_ms)?;
        }

        if effective_cols.is_empty() {
            return Ok(());
        }

        // Runs of equal values; a subtotal row of another level ends a run.
        struct Group {
            first: u32,
            last: u32,
            title: String,
        }
        let store = &self.wb.sheets[sheet as usize];
        let skip: HashSet<u32> = existing.into_iter().collect();
        // Subtotals within subtotals go one level deeper than those already there.
        let nested = !skip.is_empty();
        let mut groups: Vec<Group> = Vec::new();
        for row in (rect.top_row..=rect.bottom_row).filter(|r| !skip.contains(r)) {
            let title = self.display_at(store, row, group_col);
            match groups.last_mut() {
                Some(g) if g.last + 1 == row && g.title.to_lowercase() == title.to_lowercase() => {
                    g.last = row;
                }
                _ => groups.push(Group {
                    first: row,
                    last: row,
                    title,
                }),
            }
        }
        let Some(last_data) = groups.last().map(|g| g.last) else {
            return Ok(());
        };
        let mut at: Vec<u32> = groups.iter().map(|g| g.last + 1).collect();
        at.push(rect.bottom_row + 1);
        self.insert_rows_at(sheet, &at, now_ms)?;

        // (row, label, first and last row to total, row to take the formats from, is_grand)
        let mut rows: Vec<(u32, String, u32, u32, u32, bool)> = (0..)
            .zip(&groups)
            .map(|(i, g)| {
                let label = group_label.replace("{}", &g.title);
                (g.last + 1 + i, label, g.first + i, g.last + i, g.last + i, false)
            })
            .collect();
        let added = groups.len() as u32;
        let grand_row = rect.bottom_row + 1 + added;
        rows.push((
            grand_row,
            grand_label.to_string(),
            rect.top_row,
            rect.bottom_row + added,
            last_data + added - 1,
            true,
        ));
        let group_subtotal_rows: HashSet<u32> =
            rows.iter().filter(|r| !r.5).map(|r| r.0).collect();

        self.edit_cells(now_ms, |engine, now| {
            let mut touched = Vec::new();
            for (row, label, first, last, like, _) in rows {
                for col in rect.left_col..=rect.right_col {
                    let mut style = engine.read_record(sheet, like, col).style;
                    let total = effective_cols.contains(&col);
                    // The label is text, and a count has no currency or date format.
                    if col == group_col || (total && matches!(function, 2 | 3)) {
                        style.num_fmt_id = 0;
                        style.num_fmt_code = None;
                    }
                    style.bold |= col == group_col;
                    let coord = engine.coord_at(sheet, row, col)?;
                    if style != CellStyle::default() {
                        engine.apply_edit(SheetEdit::Style(coord, style), now)?;
                    }
                    if col == group_col {
                        let text = CellValue::Text(engine.wb.strings.intern(&label));
                        engine.write_plain_cell_value(coord, text, None, now)?;
                    } else if total {
                        let letters = rspreadsheet_model::col_index_to_letters(col);
                        let sep = engine.culture.list_sep;
                        let formula = format!(
                            "=SUBTOTAL({function}{sep}{letters}{}:{letters}{})",
                            first + 1,
                            last + 1
                        );
                        engine.apply_single_cell_edit(coord.sheet, row, col, &formula, now, false)?;
                    } else {
                        continue;
                    }
                    touched.push(coord);
                }
            }
            Ok(touched)
        })?;

        // Detail rows end up two levels below the grand total and one below their own subtotal.
        let mut outline_edits = Vec::new();
        let store = &self.wb.sheets[sheet as usize];
        let level_at = |row: u32| {
            store.rows.id_at(row).map_or(0, |id| store.rows.metric_of(id).outline_level)
        };
        for row in rect.top_row..=grand_row {
            let Some(rid) = store.rows.id_at(row) else {
                continue;
            };
            let is_subtotal = group_subtotal_rows.contains(&row);
            if nested && !is_subtotal && row != grand_row && self.is_subtotal_row(sheet, row, rect) {
                continue;
            }
            let detail_level = level_at(if is_subtotal { row - 1 } else { row });
            let target_level: u8 = if row == grand_row {
                0
            } else if nested && detail_level > 0 {
                (detail_level + u8::from(!is_subtotal)).min(MAX_OUTLINE_LEVEL)
            } else if is_subtotal {
                1
            } else {
                2
            };
            let mut m = store.rows.metric_of(rid);
            if m.outline_level != target_level {
                m.outline_level = target_level;
                outline_edits.push(SheetEdit::Row(store.id, rid, m));
            }
        }
        if !outline_edits.is_empty() {
            self.apply_edits(outline_edits, now_ms)?;
        }
        Ok(())
    }

    /// Inserts one blank row before each of the given positions (ascending) in a single pass.
    fn insert_rows_at(&mut self, sheet: u16, at: &[u32], now_ms: f64) -> Result<(), WasmEngineError> {
        #[cfg(feature = "collab")]
        if self.use_collab_for_mutation() {
            let now = sanitize_now_ms(now_ms);
            let sheet_id = self.require_sheet_id(sheet)?;
            self.register_row(sheet, at.last().map_or(0, |r| r.saturating_sub(1)), now)?;
            self.collab.try_apply_local_mutation(
                &mut self.wb,
                LocalMutation::InsertRowsAt {
                    sheet: sheet_id,
                    at: at.to_vec(),
                },
                now,
            )?;
            self.show_moved_rows();
            return Ok(());
        }
        for row in at.iter().rev() {
            self.insert_rows_plain(sheet, *row, 1, now_ms);
        }
        Ok(())
    }

    fn delete_row_set(&mut self, sheet: u16, rows: &[u32], now_ms: f64) -> Result<(), WasmEngineError> {
        #[cfg(feature = "collab")]
        if self.use_collab_for_mutation() {
            let now = sanitize_now_ms(now_ms);
            let sheet_id = self.require_sheet_id(sheet)?;
            self.register_row(sheet, rows.last().copied().unwrap_or(0), now)?;
            let store = &self.wb.sheets[sheet as usize];
            let rows = rows.iter().filter_map(|r| store.rows.id_at(*r)).collect();
            self.collab.try_apply_local_mutation(
                &mut self.wb,
                LocalMutation::DeleteRows {
                    sheet: sheet_id,
                    rows,
                },
                now,
            )?;
            self.show_moved_rows();
            return Ok(());
        }
        let spans: Vec<u32> = rows.iter().flat_map(|&row| [row, row]).collect();
        self.delete_row_spans(sheet, &spans, now_ms);
        Ok(())
    }

    /// Blank rows shown for scrolling are not in the shared state until an edit reaches them.
    #[cfg(feature = "collab")]
    fn register_row(&mut self, sheet: u16, row: u32, now: u64) -> Result<(), WasmEngineError> {
        self.ensure_collab_bootstrapped();
        let at = self.coord_at(sheet, row, 0)?;
        if self.collab.row_frackey(at.sheet, at.row).is_none() {
            let metric = self.wb.sheets[sheet as usize].rows.metric_of(at.row);
            self.apply_edit(SheetEdit::Row(at.sheet, at.row, metric), now)?;
        }
        Ok(())
    }

    /// Brings the workbook in line with inserted or deleted rows in the middle of an edit group,
    /// which otherwise waits until the group ends.
    #[cfg(feature = "collab")]
    fn show_moved_rows(&mut self) {
        if self.collab_bootstrapped {
            self.collab.project_if_stale(&mut self.wb);
            self.reconcile_formulas_from_collab(&[]);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn delimited(delimiters: &str, merge: bool, line: &str) -> Vec<String> {
        SplitRule::new(delimiters, merge, Some('"'), None).split(line)
    }

    #[test]
    fn delimited_lines() {
        assert_eq!(delimited(";", false, "a;;b;"), ["a", "", "b", ""]);
        assert_eq!(delimited(";", true, "a;;b"), ["a", "b"]);
        assert_eq!(delimited("; ", true, "a; b"), ["a", "b"]);
        assert_eq!(delimited(",", false, r#""Hà Nội, VN",1"#), ["Hà Nội, VN", "1"]);
        assert_eq!(delimited(",", false, r#""a ""b"" c",5" ống"#), [r#"a "b" c"#, r#"5" ống"#]);
        assert_eq!(delimited(",", true, r#""",x"#), ["", "x"]);
        assert_eq!(delimited("", false, "a b"), ["a b"]);
        assert_eq!(delimited(",", false, r#""chưa đóng, 1"#), ["chưa đóng, 1"]);
    }

    #[test]
    fn fixed_width_counts_characters() {
        let split = |breaks: &[u32], line| SplitRule::new("", false, None, Some(breaks.to_vec())).split(line);
        assert_eq!(split(&[2, 5], "ĐĂ001Cam"), ["ĐĂ", "001", "Cam"]);
        assert_eq!(split(&[5, 2, 2], "ĐĂ001"), ["ĐĂ", "001"]);
        assert_eq!(split(&[3], "ab"), ["ab"]);
        assert_eq!(split(&[], "ab"), ["ab"]);
        assert_eq!(split(&[1], ""), [] as [&str; 0]);
    }

    #[test]
    fn dates_in_each_order() {
        let (dmy, mdy, ymd) = ([0, 1, 2], [1, 0, 2], [2, 1, 0]);
        assert_eq!(date_as_dmy("25/12/2026", dmy).as_deref(), Some("25/12/2026"));
        assert_eq!(date_as_dmy("12-25-26", mdy).as_deref(), Some("25/12/2026"));
        assert_eq!(date_as_dmy("20261225", ymd).as_deref(), Some("25/12/2026"));
        assert_eq!(date_as_dmy("251230", dmy).as_deref(), Some("25/12/1930"));
        assert_eq!(date_as_dmy("2026.1.5", ymd).as_deref(), Some("5/1/2026"));
        for text in ["", "25/12", "abc", "ngày 5"] {
            assert_eq!(date_as_dmy(text, dmy), None, "{text}");
        }
    }

    #[test]
    fn region_stops_at_blank_rows_and_columns_and_follows_corners() {
        let region = |map: &[&str], at| {
            let limit = (map.len() as u32 - 1, map[0].len() as u32 - 1);
            let r = grow_region(at, limit, |rows, cols| {
                rows.into_iter().any(|r| {
                    cols.clone().any(|c| map[r as usize].as_bytes()[c as usize] == b'x')
                })
            });
            flat_rect(r)
        };
        let map = ["xx..x", "x.x..", ".....", "xxx.."];
        assert_eq!(region(&map, (0, 0)), [0, 0, 1, 2]);
        assert_eq!(region(&map, (3, 1)), [3, 0, 3, 2]);
        assert_eq!(region(&["...", "...", "..."], (1, 1)), [1, 1, 1, 1]);
        assert_eq!(region(&["x..", ".x.", "..x"], (1, 1)), [0, 0, 2, 2]);
        assert_eq!(region(&["xxx", "x.x", "xxx"], (1, 1)), [0, 0, 2, 2], "a blank cell inside the block");
    }
}
