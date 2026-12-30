//! What one recalculation pass remembers about whole columns, so that thousands of formulas that read
//! the same column do not each read it again.
//!
//! - [`ColumnIndex`]: the rows that hold each value, for `VLOOKUP`, `MATCH`, `COUNTIF`, `SUMIFS`, ...
//!   One index serves every range of its column, also ranges that grow by one row per formula.
//! - [`RunningFold`]: sum, count, smallest and largest number from a first row down to any later row,
//!   for running totals and shares of a total. Numbers are added in the order a plain scan adds them, so
//!   the result has the same bits.
//! - [`DependentFormulas`]: the formulas of a column that a runtime cycle could pass through.
//!
//! [`OverlaySheetIndex::write_log`] lists the rows a pass writes. Each structure replays what was
//! written since it was last used, so it never serves a value from before a write.

use std::cell::RefMut;
use std::sync::Arc;

use rspreadsheet_locale::excel_snap_add;
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{
    CellCoord, CellError, CellValue, CoordHashMap, SheetId, SheetStore, VisualRect,
};

use crate::eval::{EvalSession, OverlaySheetIndex, RecalcPassCaches};
use crate::value::{EvalScalar, ScalarKey, SheetTarget, parse_scalar_text_to_number};

/// Ranges shorter than this are read directly.
const MIN_INDEXED_ROWS: u32 = 64;
/// A range that covers less than this share of its column gets an index only once the column has been
/// asked for [`EAGER_REQUESTS`] times.
const MIN_COVERED_SHARE: u32 = 4;
const EAGER_REQUESTS: u32 = 8;
/// Different first rows (or columns) for which a pass keeps running folds, for example of moving sums.
const MAX_FOLDS: usize = 256;
const MAX_FOLD_COLS: u32 = 16;

const EMPTY: u32 = u32::MAX;

/// The rows of a range that match a criterion: `rows[lo..hi]`, counted from `base`.
pub(crate) struct MatchedRows {
    rows: Arc<Vec<u32>>,
    lo: usize,
    hi: usize,
    base: u32,
}

impl MatchedRows {
    pub(crate) fn all(rows: Arc<Vec<u32>>) -> Self {
        let hi = rows.len();
        Self {
            rows,
            lo: 0,
            hi,
            base: 0,
        }
    }

    pub(crate) fn len(&self) -> usize {
        self.hi - self.lo
    }

    /// Ascending offsets from the first row of the range.
    pub(crate) fn offsets(&self) -> impl Iterator<Item = u32> + '_ {
        self.rows[self.lo..self.hi].iter().map(|r| r - self.base)
    }

    /// Keeps the offsets of `candidates` (ascending) that are matched here too.
    pub(crate) fn retain_matched(&self, candidates: &mut Vec<u32>) {
        let mut rest = &self.rows[self.lo..self.hi];
        candidates.retain(|&off| {
            let row = off + self.base;
            // Gallop: the next match is usually close to the previous one.
            let mut step = 1;
            while step < rest.len() && rest[step] < row {
                step *= 2;
            }
            let end = (step + 1).min(rest.len());
            let at = rest[..end].partition_point(|&r| r < row);
            rest = &rest[at..];
            rest.first() == Some(&row)
        });
    }
}

/// Rows of one column by the value they hold.
#[derive(Default)]
pub(crate) struct ColumnIndex {
    replayed: usize,
    /// Position in `rows` of the value each row holds, or [`EMPTY`].
    held: Vec<u32>,
    ids: CoordHashMap<ScalarKey, u32>,
    rows: Vec<Arc<Vec<u32>>>,
    /// Texts that criteria read as a number.
    number_texts: CoordHashMap<u64, Vec<u32>>,
    /// First empty row at or after a row, and last one at or before it, as far as asked for.
    empty_from: CoordHashMap<u32, u32>,
    empty_until: CoordHashMap<u32, Option<u32>>,
}

impl ColumnIndex {
    fn id_of(&mut self, value: &EvalScalar, date1904: bool) -> u32 {
        if value.is_empty() {
            return EMPTY;
        }
        let key = ScalarKey::from_scalar(value);
        if let Some(&id) = self.ids.get(&key) {
            return id;
        }
        let id = self.rows.len() as u32;
        self.rows.push(Arc::new(Vec::new()));
        if let EvalScalar::Text(text) = value {
            if let Some(n) = parse_scalar_text_to_number(text, date1904) {
                if let ScalarKey::Number(bits) = ScalarKey::from_scalar(&EvalScalar::Number(n)) {
                    self.number_texts.entry(bits).or_default().push(id);
                }
            }
        }
        self.ids.insert(key, id);
        id
    }

    fn set(&mut self, row: u32, value: &EvalScalar, date1904: bool) {
        let id = self.id_of(value, date1904);
        let at = row as usize;
        if at >= self.held.len() {
            if id == EMPTY {
                return;
            }
            self.held.resize(at + 1, EMPTY);
        }
        let old = std::mem::replace(&mut self.held[at], id);
        if old == id {
            return;
        }
        if old == EMPTY || id == EMPTY {
            self.empty_from.clear();
            self.empty_until.clear();
        }
        if old != EMPTY {
            let rows = Arc::make_mut(&mut self.rows[old as usize]);
            if let Ok(pos) = rows.binary_search(&row) {
                rows.remove(pos);
            }
        }
        if id != EMPTY {
            let rows = Arc::make_mut(&mut self.rows[id as usize]);
            if rows.last().map_or(true, |&last| last < row) {
                rows.push(row);
            } else if let Err(pos) = rows.binary_search(&row) {
                rows.insert(pos, row);
            }
        }
    }

    fn rows_holding(&self, key: &ScalarKey) -> Option<&Arc<Vec<u32>>> {
        self.ids.get(key).map(|&id| &self.rows[id as usize])
    }

    /// Offset from `rect.top_row` of the first (or last) row of `rect` that holds `needle`.
    fn find(&mut self, rect: VisualRect, needle: &EvalScalar, last: bool) -> Option<usize> {
        let row = if needle.is_empty() {
            if last {
                self.last_empty(rect.bottom_row)
            } else {
                Some(self.first_empty(rect.top_row))
            }
        } else {
            let rows = self.rows_holding(&ScalarKey::from_scalar(needle))?;
            if last {
                let end = rows.partition_point(|&r| r <= rect.bottom_row);
                end.checked_sub(1).map(|at| rows[at])
            } else {
                rows.get(rows.partition_point(|&r| r < rect.top_row)).copied()
            }
        }?;
        (rect.top_row..=rect.bottom_row)
            .contains(&row)
            .then(|| (row - rect.top_row) as usize)
    }

    fn first_empty(&mut self, from: u32) -> u32 {
        if let Some(&row) = self.empty_from.get(&from) {
            return row;
        }
        let held = self.held.get(from as usize..).unwrap_or(&[]);
        let row = from + held.iter().position(|&id| id == EMPTY).unwrap_or(held.len()) as u32;
        self.empty_from.insert(from, row);
        row
    }

    fn last_empty(&mut self, until: u32) -> Option<u32> {
        if until as usize >= self.held.len() {
            return Some(until);
        }
        if let Some(&row) = self.empty_until.get(&until) {
            return row;
        }
        let row = self.held[..=until as usize]
            .iter()
            .rposition(|&id| id == EMPTY)
            .map(|at| at as u32);
        self.empty_until.insert(until, row);
        row
    }

    fn matching(&self, rect: VisualRect, key: &ScalarKey) -> MatchedRows {
        let mut texts: &[u32] = &[];
        if let ScalarKey::Number(bits) = key {
            texts = self.number_texts.get(bits).map_or(&[], Vec::as_slice);
        }
        let own = self.rows_holding(key);
        let rows = if texts.is_empty() {
            own.map_or_else(Arc::default, Arc::clone)
        } else {
            let mut all: Vec<u32> = own.map_or_else(Vec::new, |rows| rows.as_ref().clone());
            for &id in texts {
                all.extend_from_slice(&self.rows[id as usize]);
            }
            all.compact_sort();
            Arc::new(all)
        };
        let lo = rows.partition_point(|&r| r < rect.top_row);
        let hi = rows.partition_point(|&r| r <= rect.bottom_row);
        MatchedRows {
            rows,
            lo,
            hi,
            base: rect.top_row,
        }
    }
}

/// What a plain scan from the first row has gathered at one row.
#[derive(Clone, Copy)]
pub(crate) struct Fold {
    pub(crate) sum: f64,
    pub(crate) count: u64,
    /// Meaningless while `count` is 0.
    pub(crate) min: f64,
    pub(crate) max: f64,
}

impl Fold {
    const NOTHING: Self = Self {
        sum: 0.0,
        count: 0,
        min: 0.0,
        max: 0.0,
    };

    fn add(&mut self, n: f64) {
        self.sum = excel_snap_add(self.sum, n);
        if self.count == 0 {
            self.min = n;
            self.max = n;
        } else {
            self.min = self.min.min(n);
            self.max = self.max.max(n);
        }
        self.count += 1;
    }
}

#[derive(Default)]
pub(crate) struct RunningFold {
    /// One entry per column.
    replayed: Vec<usize>,
    /// State after each row, from the first row of the range.
    after: Vec<Fold>,
    /// Row (counted the same way) of the first error, where the scan stops.
    error: Option<(usize, CellError)>,
}

/// Formulas of a column that read other formulas, by row.
#[derive(Default)]
pub(crate) struct DependentFormulas {
    all: Vec<(u32, CellCoord)>,
    /// Those not calculated yet when last looked at.
    waiting: Vec<(u32, CellCoord)>,
    reopened: u64,
}

#[derive(Default)]
pub(crate) struct ColumnCaches {
    index: CoordHashMap<(SheetId, u32), ColumnIndex>,
    requests: CoordHashMap<(SheetId, u32), u32>,
    folds: CoordHashMap<(SheetId, u32, u32, u32), RunningFold>,
    dependent_formulas: CoordHashMap<(SheetId, u32), DependentFormulas>,
}

fn scalar_at(session: &EvalSession<'_>, sheet: &SheetStore, row: u32, col: u32) -> EvalScalar {
    let Some((rid, cid)) = sheet.cell_ids_at(row, col) else {
        return EvalScalar::Empty;
    };
    session
        .overlay_values
        .get(&CellCoord::new(sheet.id, rid, cid))
        .cloned()
        .unwrap_or_else(|| {
            EvalScalar::from_cell_value(&sheet.get_value(rid, cid), &session.wb.strings)
        })
}

fn column_rect(col: u32, top_row: u32, bottom_row: u32) -> VisualRect {
    VisualRect {
        top_row,
        left_col: col,
        bottom_row,
        right_col: col,
    }
}

impl EvalSession<'_> {
    /// The caches of this pass, when a range of `sheet` may be answered from them: spilled cells and
    /// open circular references need the cell-by-cell scan.
    fn column_caches(&self) -> Option<(RefMut<'_, RecalcPassCaches>, &OverlaySheetIndex)> {
        if self.graph.has_any_circular_spills() || self.graph.has_any_spills() {
            return None;
        }
        Some((self.pass_caches?.borrow_mut(), self.overlay_index?))
    }

    /// The up-to-date index of the column of `rect`, building it when that pays off.
    fn with_column_index<R>(
        &self,
        sid: SheetId,
        rect: VisualRect,
        read: impl FnOnce(&mut ColumnIndex) -> R,
    ) -> Option<R> {
        if rect.left_col != rect.right_col || rect.row_span() < MIN_INDEXED_ROWS {
            return None;
        }
        let sheet = self.wb.sheet(sid)?;
        if self
            .area_scan_flags(&SheetTarget::Local(sid), sheet, rect)
            .check_active
        {
            return None;
        }
        self.record_formula_reads_in_rect(sheet, rect);
        let (mut caches, overlay) = self.column_caches()?;
        let caches = &mut caches.columns;
        let col = rect.left_col;
        let key = (sid, col);
        let written = overlay.write_log(sid, col);
        let date1904 = self.date1904();
        if !caches.index.contains_key(&key) {
            let last = sheet.used_visual_bounds().map_or(0, |b| b.bottom_row);
            let asked = caches.requests.entry(key).or_insert(0);
            *asked += 1;
            if rect.row_span().saturating_mul(MIN_COVERED_SHARE) <= last && *asked < EAGER_REQUESTS {
                return None;
            }
            let mut index = ColumnIndex::default();
            sheet.for_each_cell_in_visual_rect(
                column_rect(col, 0, last),
                |row, _, _, _, view| {
                    let value = EvalScalar::from_cell_value(&view.value, &self.wb.strings);
                    index.set(row, &value, date1904);
                },
            );
            caches.index.insert(key, index);
        }
        let index = caches.index.get_mut(&key)?;
        for &row in &written[index.replayed..] {
            index.set(row, &scalar_at(self, sheet, row, col), date1904);
        }
        index.replayed = written.len();
        Some(read(index))
    }

    /// Exact lookup of `needle` in a one-column range: offset of the first or last match.
    pub(crate) fn find_in_column(
        &self,
        sid: SheetId,
        rect: VisualRect,
        needle: &EvalScalar,
        last: bool,
    ) -> Option<Option<usize>> {
        self.with_column_index(sid, rect, |index| index.find(rect, needle, last))
    }

    /// Rows of a one-column range that hold `key`. A number also matches texts that read as it.
    pub(crate) fn matching_rows_in_column(
        &self,
        sid: SheetId,
        rect: VisualRect,
        key: &ScalarKey,
    ) -> Option<MatchedRows> {
        self.with_column_index(sid, rect, |index| index.matching(rect, key))
    }

    /// Sum, count, smallest and largest of the numbers in `rect`, exactly as a scan would find them.
    pub(crate) fn fold_numbers(
        &self,
        sid: SheetId,
        rect: VisualRect,
    ) -> Option<Result<Fold, CellError>> {
        if rect.row_span() < MIN_INDEXED_ROWS || rect.col_span() > MAX_FOLD_COLS {
            return None;
        }
        let sheet = self.wb.sheet(sid)?;
        let flags = self.area_scan_flags(&SheetTarget::Local(sid), sheet, rect);
        if flags.check_active {
            return None;
        }
        let last = sheet.used_visual_bounds().map_or(0, |b| b.bottom_row);
        self.record_formula_reads_in_rect(sheet, rect);
        let (mut caches, overlay) = self.column_caches()?;
        let folds = &mut caches.columns.folds;
        let key = (sid, rect.left_col, rect.right_col, rect.top_row);
        if folds.len() >= MAX_FOLDS && !folds.contains_key(&key) {
            return None;
        }
        let Some(rows) = rect.bottom_row.min(last).checked_sub(rect.top_row) else {
            return Some(Ok(Fold::NOTHING));
        };
        let rows = rows as usize + 1;

        let fold = folds.entry(key).or_default();
        fold.replayed.resize(rect.col_span() as usize, 0);
        for (col, replayed) in (rect.left_col..=rect.right_col).zip(&mut fold.replayed) {
            let written = overlay.write_log(sid, col);
            for &row in &written[*replayed..] {
                let Some(at) = row.checked_sub(rect.top_row).map(|at| at as usize) else {
                    continue;
                };
                fold.after.truncate(at);
                fold.error = fold.error.filter(|&(row, _)| row < at);
            }
            *replayed = written.len();
        }

        let read = fold.after.len();
        if read < rows && fold.error.is_none() {
            let mut state = fold.after.last().copied().unwrap_or(Fold::NOTHING);
            let mut error = None;
            let after = &mut fold.after;
            let rest = VisualRect {
                top_row: rect.top_row + read as u32,
                bottom_row: rect.top_row + (rows - 1) as u32,
                ..rect
            };
            sheet.for_each_cell_in_visual_rect(rest, |vr, _, rid, cid, view| {
                if error.is_some() {
                    return;
                }
                let at = (vr - rect.top_row) as usize;
                // Rows without cells, and the previous row once this one starts.
                after.resize(at.max(after.len()), state);
                let written = if flags.check_overlay {
                    self.overlay_values.get(&CellCoord::new(sid, rid, cid))
                } else {
                    None
                };
                let value = match (written, view.value) {
                    (Some(EvalScalar::Number(n)), _) => Ok(*n),
                    (Some(EvalScalar::Error(e)), _) => Err(*e),
                    (None, CellValue::Number(n)) => Ok(n),
                    (None, CellValue::Error(e)) => Err(e),
                    _ => return,
                };
                match value {
                    Ok(n) => state.add(n),
                    Err(e) => error = Some((at, e)),
                }
            });
            let end = error.map_or(rows, |(at, _)| at);
            after.resize(end, state);
            fold.error = error;
        }
        if let Some((_, e)) = fold.error.filter(|&(at, _)| at < rows) {
            return Some(Err(e));
        }
        fold.after.get(rows - 1).map(|state| Ok(*state))
    }

    /// Reports the formulas inside `rect` that this calculation depends on and that are not settled
    /// yet, without visiting the cells of a long range.
    pub(crate) fn record_formula_reads_in_rect(&self, sheet: &SheetStore, rect: VisualRect) {
        if self.queued_cells.is_none() && !self.track_uneval_reads {
            return;
        }
        let spills = self.graph.has_any_spills() || self.graph.has_any_circular_spills();
        let cells = u64::from(rect.row_span()) * u64::from(rect.col_span());
        if !spills && cells <= u64::from(MIN_INDEXED_ROWS) {
            for row in rect.top_row..=rect.bottom_row {
                for col in rect.left_col..=rect.right_col {
                    if let Some((rid, cid)) = sheet.cell_ids_at(row, col) {
                        let c = CellCoord::new(sheet.id, rid, cid);
                        if self.graph.has_formula_coord(c) {
                            self.record_unevaluated_formula_read(c);
                        }
                    }
                }
            }
            return;
        }
        let settled = |c: &CellCoord| self.evaluated_cells.is_some_and(|done| done.contains(c));
        let quick = !self.include_evaluated_reads
            && !self.graph.has_any_active_circular()
            && rect.col_span() <= MAX_FOLD_COLS;
        let (Some((mut caches, overlay)), Some(queue), Some(done), true) = (
            self.column_caches(),
            self.queued_index,
            self.evaluated_cells,
            quick,
        ) else {
            self.graph
                .record_queued_formulas_in_rect(self.wb, sheet, rect, |c| {
                    self.record_unevaluated_formula_read(c);
                });
            return;
        };
        queue
            .borrow_mut()
            .for_each_live_in_rect(self.wb, sheet.id, rect, done, |c| {
                self.record_unevaluated_formula_read(c);
            });
        if !self.track_uneval_reads {
            return;
        }
        // Settled formulas matter only when they lead back here. Instead of listing them all, name the
        // range and let the search from this cell look for it.
        let bottom = rect.bottom_row;
        for col in rect.left_col..=rect.right_col {
            let formulas = caches
                .columns
                .dependent_formulas
                .entry((sheet.id, col))
                .or_insert_with(|| {
                    let all = self.graph.dependent_formulas_in_column(sheet, col);
                    DependentFormulas {
                        waiting: all.clone(),
                        all,
                        reopened: overlay.reopened,
                    }
                });
            if formulas.reopened != overlay.reopened {
                formulas.reopened = overlay.reopened;
                formulas.waiting.clone_from(&formulas.all);
            }
            let from = formulas
                .waiting
                .partition_point(|&(row, _)| row < rect.top_row);
            let passed = formulas.waiting[from..]
                .iter()
                .take_while(|(row, c)| *row <= bottom && settled(c))
                .count();
            let waits = formulas
                .waiting
                .get(from + passed)
                .is_some_and(|&(row, _)| row <= bottom);
            if passed > 32 {
                formulas.waiting.retain(|(_, c)| !settled(c));
            }
            if waits {
                self.settled_reads.borrow_mut().push((sheet.id, rect));
                return;
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn rect(top: u32, bottom: u32) -> VisualRect {
        column_rect(0, top, bottom)
    }

    fn text(s: &str) -> EvalScalar {
        EvalScalar::Text(s.into())
    }

    #[test]
    fn one_index_answers_every_range_of_a_column_and_follows_writes() {
        let mut index = ColumnIndex::default();
        for (row, value) in [text("a"), text("b"), EvalScalar::Empty, text("A"), EvalScalar::Number(7.0), text("7")]
            .iter()
            .enumerate()
        {
            index.set(row as u32, value, false);
        }
        assert_eq!(index.find(rect(0, 5), &text("a"), false), Some(0));
        assert_eq!(index.find(rect(1, 5), &text("a"), false), Some(2));
        assert_eq!(index.find(rect(1, 2), &text("a"), false), None);
        assert_eq!(index.find(rect(0, 5), &text("a"), true), Some(3));
        assert_eq!(index.find(rect(0, 5), &EvalScalar::Empty, false), Some(2));
        assert_eq!(index.find(rect(3, 9), &EvalScalar::Empty, false), Some(3));
        assert_eq!(index.find(rect(0, 1), &EvalScalar::Empty, false), None);
        assert_eq!(index.find(rect(0, 5), &EvalScalar::Empty, true), Some(2));

        let seven = ScalarKey::from_scalar(&EvalScalar::Number(7.0));
        let found = index.matching(rect(1, 5), &seven);
        assert_eq!(found.offsets().collect::<Vec<_>>(), [3, 4]);

        index.set(0, &text("b"), false);
        index.set(3, &EvalScalar::Empty, false);
        assert_eq!(index.find(rect(0, 5), &text("a"), false), None);
        assert_eq!(index.find(rect(0, 5), &text("b"), true), Some(1));
        assert_eq!(index.find(rect(3, 5), &EvalScalar::Empty, false), Some(0));
    }

    #[test]
    fn matches_of_two_columns_are_intersected() {
        let list = |rows: &[u32], base| MatchedRows {
            rows: Arc::new(rows.to_vec()),
            lo: 0,
            hi: rows.len(),
            base,
        };
        let mut left: Vec<u32> = (0..100).step_by(3).collect();
        let every_fifth: Vec<u32> = (0..100).step_by(5).map(|r| r + 10).collect();
        list(&every_fifth, 10).retain_matched(&mut left);
        assert_eq!(left, [0, 15, 30, 45, 60, 75, 90]);
        list(&[], 0).retain_matched(&mut left);
        assert!(left.is_empty());
    }
}
