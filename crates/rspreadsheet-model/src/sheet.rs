//! Chunked sparse worksheet storage (`64` rows/chunk) with a **Dense Numeric Row** fast-path
//! (`Vec<f64>` + 64-bit validity bitmask) for high-density numeric tables.

use std::fmt;
use std::sync::{Arc, RwLock};

use crate::axis::{AxisError, AxisIndex, DEFAULT_COL_WIDTH_PX, DEFAULT_ROW_HEIGHT_PX};
use crate::drawing::SheetDrawing;
use crate::features::{
    AutoFilterState, CellComment, ConditionalFormatRule, DataBarExt, DataValidationRule,
    Hyperlink, MergeError, MergedRegion, PageSetup, RuleId, TableDef,
};
use crate::hash::CoordHashMap;
use crate::ids::{
    ColId, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, FormulaId, RowId, SheetId, StableRange, StyleId,
    VisualRect,
};
use crate::style::RichTextRun;
use crate::value::CellValue;

/// Number of row slots grouped into a single sparse allocation block.
pub const CHUNK_ROWS: usize = 64;

const _: () = assert!(CHUNK_ROWS == 64);

/// Error returned when a worksheet coordinate or expansion exceeds Excel limits
/// ([`EXCEL_MAX_ROWS`] = `1,048,576`, [`EXCEL_MAX_COLS`] = `16,384`) or axis ID bounds.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum GridBoundsError {
    /// Requested row index or row count exceeds [`EXCEL_MAX_ROWS`].
    RowOutOfBounds { requested: u64, max: u32 },
    /// Requested column index or column count exceeds [`EXCEL_MAX_COLS`].
    ColOutOfBounds { requested: u64, max: u32 },
    /// Underlying [`AxisIndex`] peer/sequence allocation error.
    Axis(AxisError),
}

impl fmt::Display for GridBoundsError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            Self::RowOutOfBounds { requested, max } => {
                write!(f, "requested row count/index {requested} exceeds Excel limit {max}")
            }
            Self::ColOutOfBounds { requested, max } => {
                write!(f, "requested column count/index {requested} exceeds Excel limit {max}")
            }
            Self::Axis(err) => fmt::Display::fmt(&err, f),
        }
    }
}

impl std::error::Error for GridBoundsError {}

impl From<AxisError> for GridBoundsError {
    #[inline]
    fn from(err: AxisError) -> Self {
        Self::Axis(err)
    }
}

const NO_FORMULA_RAW: u32 = u32::MAX;

/// Visibility state of a worksheet tab.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
#[repr(u8)]
pub enum SheetVisibility {
    #[default]
    Visible = 0,
    Hidden = 1,
    VeryHidden = 2,
}

/// Compact per-cell payload used inside sparse rows (no heap overhead for rare attachments).
#[derive(Clone, PartialEq, Debug)]
pub struct CompactCell {
    pub value: CellValue,
    formula_raw: u32,
    pub style: StyleId,
}

impl Default for CompactCell {
    fn default() -> Self {
        Self {
            value: CellValue::Empty,
            formula_raw: NO_FORMULA_RAW,
            style: StyleId::DEFAULT,
        }
    }
}

impl CompactCell {
    #[inline]
    pub const fn new(value: CellValue, formula: Option<FormulaId>, style: StyleId) -> Self {
        let formula_raw = match formula {
            Some(fid) => {
                assert!(fid.0 != NO_FORMULA_RAW, "FormulaId(u32::MAX) is reserved");
                fid.0
            }
            None => NO_FORMULA_RAW,
        };
        Self {
            value,
            formula_raw,
            style,
        }
    }

    #[inline]
    pub const fn formula(&self) -> Option<FormulaId> {
        if self.formula_raw == NO_FORMULA_RAW {
            None
        } else {
            Some(FormulaId(self.formula_raw))
        }
    }

    #[inline]
    pub fn set_formula(&mut self, formula: Option<FormulaId>) {
        self.formula_raw = match formula {
            Some(fid) => {
                assert!(fid.0 != NO_FORMULA_RAW, "FormulaId(u32::MAX) is reserved");
                fid.0
            }
            None => NO_FORMULA_RAW,
        };
    }

    #[inline]
    pub const fn is_trivially_empty(&self) -> bool {
        self.value.is_empty() && self.formula_raw == NO_FORMULA_RAW && self.style.is_default()
    }
}

/// Optional rich attachments stored out-of-line only for cells that actually carry them.
#[derive(Clone, PartialEq, Eq, Debug, Default)]
pub struct CellExtra {
    pub rich_text: Option<Vec<RichTextRun>>,
    pub comment: Option<CellComment>,
    pub hyperlink: Option<Hyperlink>,
    /// Explicit per-cell checkbox toggle flag (in addition to `CellStyle::checkbox`).
    pub checkbox: bool,
}

impl CellExtra {
    #[inline]
    pub fn is_empty(&self) -> bool {
        self.rich_text.is_none()
            && self.comment.is_none()
            && self.hyperlink.is_none()
            && !self.checkbox
    }
}

/// Complete read snapshot of a cell's core fields and attachment presence.
#[derive(Clone, PartialEq, Debug, Default)]
pub struct CellView {
    pub value: CellValue,
    pub formula: Option<FormulaId>,
    pub style: StyleId,
    pub has_extra: bool,
}

/// Contiguous numeric row storage (`Vec<f64>` + 1-bit-per-column validity mask + shared
/// `Arc<[ColId]>` + Boyer-Moore majority [`StyleId`] + sorted per-offset style exceptions).
///
/// Shares a single `Arc<[ColId]>` across thousands of rows with the same column span and keeps
/// styled numeric tables compact (~8–10 B/cell vs 32 B/cell in sparse storage) while remaining
/// immune to concurrent CRDT column insertions and reordering.
#[derive(Clone, PartialEq, Debug)]
pub struct DenseNumericRow {
    start_visual_col: u32,
    cols_epoch: u64,
    col_ids: Arc<[ColId]>,
    col_ids_sorted: bool,
    /// When `col_ids[i].0 == base + i` for all `i`, stores `Some(base)` for branchless `O(1)`
    /// offset calculation (`0` HashMap probes, valid even across column inserts/reorders).
    contiguous_base: Option<u64>,
    values: Vec<f64>,
    valid_bits: Vec<u64>,
    valid_count: u32,
    /// Majority [`StyleId`] shared by valid numeric cells on this row (Boyer-Moore vote).
    default_style: StyleId,
    /// Exceptions for valid offsets whose [`StyleId`] differs from `default_style`, sorted by offset.
    other_styles: Box<[(u32, StyleId)]>,
}

fn boyer_moore_majority_style(styles: impl Iterator<Item = StyleId>) -> StyleId {
    let mut candidate = StyleId::DEFAULT;
    let mut lead = 0i32;
    for s in styles {
        if lead == 0 {
            candidate = s;
        }
        if s == candidate {
            lead += 1;
        } else {
            lead -= 1;
        }
    }
    candidate
}

impl DenseNumericRow {
    #[inline]
    fn detect_contiguous_base(col_ids: &[ColId]) -> Option<u64> {
        let first = col_ids.first()?.0;
        if col_ids
            .iter()
            .enumerate()
            .all(|(i, c)| first.checked_add(i as u64) == Some(c.0))
        {
            Some(first)
        } else {
            None
        }
    }

    fn from_numbers(
        start_visual_col: u32,
        cols_epoch: u64,
        col_ids: Arc<[ColId]>,
        numbers: &[f64],
    ) -> Self {
        debug_assert_eq!(col_ids.len(), numbers.len());
        let col_ids_sorted = col_ids.windows(2).all(|w| w[0] < w[1]);
        let contiguous_base = Self::detect_contiguous_base(&col_ids);
        let len = numbers.len();
        let word_count = len.div_ceil(64);
        let mut valid_bits = vec![u64::MAX; word_count];
        let rem = len % 64;
        if rem != 0 {
            if let Some(last) = valid_bits.last_mut() {
                *last = (1u64 << rem) - 1;
            }
        }
        let values: Vec<f64> = numbers
            .iter()
            .map(|&v| if v == 0.0 { 0.0 } else { v })
            .collect();
        Self {
            start_visual_col,
            cols_epoch,
            col_ids,
            col_ids_sorted,
            contiguous_base,
            values,
            valid_bits,
            valid_count: len as u32,
            default_style: StyleId::DEFAULT,
            other_styles: Box::default(),
        }
    }

    fn from_numbers_with_styles(
        start_visual_col: u32,
        cols_epoch: u64,
        col_ids: Arc<[ColId]>,
        numbers: &[f64],
        styles: &[StyleId],
    ) -> Self {
        let mut row = Self::from_numbers(start_visual_col, cols_epoch, col_ids, numbers);
        let len = numbers.len();
        let style_at_i = |i: usize| styles.get(i).copied().unwrap_or(StyleId::DEFAULT);
        let default_style = boyer_moore_majority_style((0..len).map(style_at_i));
        let other_styles: Vec<(u32, StyleId)> = (0..len)
            .filter_map(|i| {
                let s = style_at_i(i);
                (s != default_style).then_some((i as u32, s))
            })
            .collect();
        row.default_style = default_style;
        row.other_styles = other_styles.into_boxed_slice();
        row
    }

    fn from_optional_numbers(
        start_visual_col: u32,
        cols_epoch: u64,
        col_ids: Arc<[ColId]>,
        numbers: &[Option<f64>],
    ) -> Self {
        debug_assert_eq!(col_ids.len(), numbers.len());
        let col_ids_sorted = col_ids.windows(2).all(|w| w[0] < w[1]);
        let contiguous_base = Self::detect_contiguous_base(&col_ids);
        let len = numbers.len();
        let word_count = len.div_ceil(64);
        let mut valid_bits = vec![0u64; word_count];
        let mut values = vec![0.0; len];
        let mut valid_count = 0u32;
        for (i, item) in numbers.iter().copied().enumerate() {
            if let Some(v) = item {
                values[i] = if v == 0.0 { 0.0 } else { v };
                valid_bits[i / 64] |= 1u64 << (i % 64);
                valid_count += 1;
            }
        }
        Self {
            start_visual_col,
            cols_epoch,
            col_ids,
            col_ids_sorted,
            contiguous_base,
            values,
            valid_bits,
            valid_count,
            default_style: StyleId::DEFAULT,
            other_styles: Box::default(),
        }
    }

    fn from_optional_numbers_with_styles(
        start_visual_col: u32,
        cols_epoch: u64,
        col_ids: Arc<[ColId]>,
        numbers: &[Option<f64>],
        styles: &[StyleId],
    ) -> Self {
        let mut row = Self::from_optional_numbers(start_visual_col, cols_epoch, col_ids, numbers);
        let style_at_i = |i: usize| styles.get(i).copied().unwrap_or(StyleId::DEFAULT);
        let default_style = boyer_moore_majority_style(
            numbers
                .iter()
                .enumerate()
                .filter_map(|(i, opt)| opt.map(|_| style_at_i(i))),
        );
        let other_styles: Vec<(u32, StyleId)> = numbers
            .iter()
            .enumerate()
            .filter_map(|(i, opt)| {
                (*opt)?;
                let s = style_at_i(i);
                (s != default_style).then_some((i as u32, s))
            })
            .collect();
        row.default_style = default_style;
        row.other_styles = other_styles.into_boxed_slice();
        row
    }

    #[inline]
    pub fn len(&self) -> usize {
        self.values.len()
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.valid_count == 0
    }

    #[inline]
    pub fn valid_count(&self) -> u32 {
        self.valid_count
    }

    #[inline]
    pub fn values(&self) -> &[f64] {
        &self.values
    }

    #[inline]
    pub fn valid_bits(&self) -> &[u64] {
        &self.valid_bits
    }

    #[inline]
    pub fn col_ids(&self) -> &[ColId] {
        &self.col_ids
    }

    /// Majority [`StyleId`] shared by valid numeric cells on this row.
    #[inline]
    pub fn default_style(&self) -> StyleId {
        self.default_style
    }

    /// Sorted `(offset, StyleId)` exceptions for valid offsets differing from [`Self::default_style`].
    #[inline]
    pub fn other_styles(&self) -> &[(u32, StyleId)] {
        &self.other_styles
    }

    /// Estimated per-row heap allocation in bytes (excluding the shared `Arc<[ColId]>`).
    #[inline]
    pub fn heap_bytes_estimate(&self) -> usize {
        self.values.capacity() * std::mem::size_of::<f64>()
            + self.valid_bits.capacity() * std::mem::size_of::<u64>()
            + self.other_styles.len() * std::mem::size_of::<(u32, StyleId)>()
    }

    /// Returns `Some(base)` when `col_ids[i].0 == base + i` for all `i`, enabling `O(1)`
    /// offset lookups with zero `HashMap` probes.
    #[inline]
    pub fn contiguous_base(&self) -> Option<u64> {
        self.contiguous_base
    }

    #[inline]
    pub fn is_valid_at(&self, offset: usize) -> bool {
        if offset >= self.values.len() {
            return false;
        }
        (self.valid_bits[offset / 64] & (1u64 << (offset % 64))) != 0
    }

    #[inline]
    fn style_at_valid(&self, offset: usize) -> StyleId {
        if self.other_styles.is_empty() {
            return self.default_style;
        }
        match self
            .other_styles
            .binary_search_by_key(&(offset as u32), |&(at, _)| at)
        {
            Ok(idx) => self.other_styles[idx].1,
            Err(_) => self.default_style,
        }
    }

    /// Returns the [`StyleId`] of `offset` (`StyleId::DEFAULT` if `offset` is empty/out of range).
    #[inline]
    pub fn style_at(&self, offset: usize) -> StyleId {
        if !self.is_valid_at(offset) {
            return StyleId::DEFAULT;
        }
        self.style_at_valid(offset)
    }

    fn set_style_override_at(&mut self, offset: usize, style: StyleId) {
        let key = offset as u32;
        if style == self.default_style {
            self.remove_style_override_at(offset);
            return;
        }
        match self.other_styles.binary_search_by_key(&key, |&(at, _)| at) {
            Ok(idx) => self.other_styles[idx].1 = style,
            Err(idx) => {
                let mut vec = std::mem::take(&mut self.other_styles).into_vec();
                vec.insert(idx, (key, style));
                self.other_styles = vec.into_boxed_slice();
            }
        }
    }

    fn remove_style_override_at(&mut self, offset: usize) {
        if self.other_styles.is_empty() {
            return;
        }
        let key = offset as u32;
        if let Ok(idx) = self.other_styles.binary_search_by_key(&key, |&(at, _)| at) {
            let mut vec = std::mem::take(&mut self.other_styles).into_vec();
            vec.remove(idx);
            self.other_styles = vec.into_boxed_slice();
        }
    }

    #[inline]
    fn offset_of(&self, col: ColId, cols: &AxisIndex<ColId>) -> Option<usize> {
        if let Some(base) = self.contiguous_base {
            let diff = col.0.checked_sub(base)?;
            let rel = usize::try_from(diff).ok()?;
            return (rel < self.col_ids.len()).then_some(rel);
        }
        if self.cols_epoch == cols.layout_epoch() {
            let v_col = cols.index_of(col)?;
            let rel = v_col.checked_sub(self.start_visual_col)? as usize;
            if rel < self.col_ids.len() && self.col_ids[rel] == col {
                return Some(rel);
            }
            None
        } else if self.col_ids_sorted {
            self.col_ids.binary_search(&col).ok()
        } else {
            self.col_ids.iter().position(|&c| c == col)
        }
    }

    #[inline]
    fn get_number(&self, col: ColId, cols: &AxisIndex<ColId>) -> Option<f64> {
        let off = self.offset_of(col, cols)?;
        if self.is_valid_at(off) {
            Some(self.values[off])
        } else {
            None
        }
    }

    #[inline]
    fn get_style(&self, col: ColId, cols: &AxisIndex<ColId>) -> StyleId {
        let Some(off) = self.offset_of(col, cols) else {
            return StyleId::DEFAULT;
        };
        self.style_at(off)
    }

    #[inline]
    fn get_number_and_style(&self, col: ColId, cols: &AxisIndex<ColId>) -> Option<(f64, StyleId)> {
        let off = self.offset_of(col, cols)?;
        if self.is_valid_at(off) {
            Some((self.values[off], self.style_at_valid(off)))
        } else {
            None
        }
    }

    /// Updates value in place while preserving each cell's existing [`StyleId`].
    ///
    /// Returns `Err(())` when clearing a valid cell with a non-default style (must promote to
    /// `SparseRow` so the empty cell retains its style) or when writing a number outside the span.
    fn try_set_value_in_place(
        &mut self,
        col: ColId,
        cols: &AxisIndex<ColId>,
        val: Option<f64>,
    ) -> Result<(), ()> {
        let Some(off) = self.offset_of(col, cols) else {
            // Out-of-span cells are already empty with default style.
            return if val.is_none() { Ok(()) } else { Err(()) };
        };
        let word_idx = off / 64;
        let mask = 1u64 << (off % 64);
        let was_valid = (self.valid_bits[word_idx] & mask) != 0;
        match val {
            Some(n) => {
                self.values[off] = n;
                if !was_valid {
                    self.valid_bits[word_idx] |= mask;
                    self.valid_count += 1;
                    if !self.default_style.is_default() {
                        self.set_style_override_at(off, StyleId::DEFAULT);
                    }
                }
                Ok(())
            }
            None => {
                if !was_valid {
                    return Ok(());
                }
                if !self.style_at_valid(off).is_default() {
                    // Clearing only value on a styled cell must preserve its non-default style.
                    return Err(());
                }
                self.values[off] = 0.0;
                self.valid_bits[word_idx] &= !mask;
                self.valid_count -= 1;
                self.remove_style_override_at(off);
                Ok(())
            }
        }
    }

    /// Clears BOTH value and style at `col` in place without ever promoting to `SparseRow`.
    fn clear_cell_in_place(&mut self, col: ColId, cols: &AxisIndex<ColId>) {
        let Some(off) = self.offset_of(col, cols) else {
            return;
        };
        let word = &mut self.valid_bits[off / 64];
        let mask = 1u64 << (off % 64);
        if (*word & mask) != 0 {
            self.values[off] = 0.0;
            *word &= !mask;
            self.valid_count -= 1;
            self.remove_style_override_at(off);
        }
    }

    /// Updates [`StyleId`] in place for a valid numeric cell (or no-ops when assigning
    /// `StyleId::DEFAULT` to an empty cell). Promotes only when styling an empty cell.
    fn try_set_style_in_place(
        &mut self,
        col: ColId,
        cols: &AxisIndex<ColId>,
        style: StyleId,
    ) -> Result<(), ()> {
        let Some(off) = self.offset_of(col, cols) else {
            return if style.is_default() { Ok(()) } else { Err(()) };
        };
        if self.is_valid_at(off) {
            self.set_style_override_at(off, style);
            Ok(())
        } else if style.is_default() {
            Ok(())
        } else {
            Err(())
        }
    }

    /// Atomically updates both numeric value and [`StyleId`] inside the dense span.
    fn try_set_number_and_style_in_place(
        &mut self,
        col: ColId,
        cols: &AxisIndex<ColId>,
        val: f64,
        style: StyleId,
    ) -> Result<(), ()> {
        let Some(off) = self.offset_of(col, cols) else {
            return Err(());
        };
        self.values[off] = val;
        let word = &mut self.valid_bits[off / 64];
        let mask = 1u64 << (off % 64);
        if (*word & mask) == 0 {
            *word |= mask;
            self.valid_count += 1;
        }
        self.set_style_override_at(off, style);
        Ok(())
    }

    fn to_sparse(&self) -> SparseRow {
        let mut cells = Vec::with_capacity(self.valid_count as usize);
        for (i, &col_id) in self.col_ids.iter().enumerate() {
            if self.is_valid_at(i) {
                cells.push((
                    col_id,
                    CompactCell::new(
                        CellValue::Number(self.values[i]),
                        None,
                        self.style_at_valid(i),
                    ),
                ));
            }
        }
        cells.sort_unstable_by_key(|(cid, _)| *cid);
        SparseRow { cells }
    }
}

/// Cache-friendly sorted vector of `(ColId, CompactCell)` for general mixed-type rows.
#[derive(Clone, PartialEq, Debug, Default)]
struct SparseRow {
    cells: Vec<(ColId, CompactCell)>,
}

impl SparseRow {
    #[inline]
    fn get(&self, col: ColId) -> Option<&CompactCell> {
        let idx = self
            .cells
            .binary_search_by_key(&col, |(cid, _)| *cid)
            .ok()?;
        Some(&self.cells[idx].1)
    }

    #[inline]
    fn get_mut(&mut self, col: ColId) -> Option<&mut CompactCell> {
        let idx = self
            .cells
            .binary_search_by_key(&col, |(cid, _)| *cid)
            .ok()?;
        Some(&mut self.cells[idx].1)
    }

    fn upsert(&mut self, col: ColId) -> &mut CompactCell {
        match self.cells.binary_search_by_key(&col, |(cid, _)| *cid) {
            Ok(idx) => &mut self.cells[idx].1,
            Err(idx) => {
                self.cells.insert(idx, (col, CompactCell::default()));
                &mut self.cells[idx].1
            }
        }
    }

    fn remove(&mut self, col: ColId) {
        if let Ok(idx) = self.cells.binary_search_by_key(&col, |(cid, _)| *cid) {
            self.cells.remove(idx);
        }
    }

    fn remove_if_empty(&mut self, col: ColId) {
        if let Ok(idx) = self.cells.binary_search_by_key(&col, |(cid, _)| *cid) {
            if self.cells[idx].1.is_trivially_empty() {
                self.cells.remove(idx);
            }
        }
    }

    #[inline]
    fn is_empty(&self) -> bool {
        self.cells.is_empty()
    }
}

#[derive(Clone, PartialEq, Debug, Default)]
enum RowStorage {
    #[default]
    Empty,
    DenseNumeric(DenseNumericRow),
    Sparse(SparseRow),
}

impl RowStorage {
    #[inline]
    fn is_empty(&self) -> bool {
        match self {
            Self::Empty => true,
            Self::DenseNumeric(d) => d.is_empty(),
            Self::Sparse(s) => s.is_empty(),
        }
    }
}

#[derive(Clone, Debug)]
struct RowChunk {
    rows: [RowStorage; CHUNK_ROWS],
    /// Exact 64-bit slot occupancy bitmask (`1u64 << in_chunk`) mirroring `SheetStore::row_slots`.
    /// Immune to `u8` counter drift/overflow even across unlimited write-clear cycles.
    occupied_mask: u64,
}

impl Default for RowChunk {
    fn default() -> Self {
        Self {
            rows: std::array::from_fn(|_| RowStorage::Empty),
            occupied_mask: 0,
        }
    }
}

/// Cached resolved active merges validated against axis epochs and `self.merges`.
#[derive(Clone, Debug)]
struct ActiveMergesCache {
    rows_epoch: u64,
    rows_len: u32,
    cols_epoch: u64,
    cols_len: u32,
    source_merges: Vec<MergedRegion>,
    active: Arc<[(MergedRegion, VisualRect)]>,
}

#[derive(Default)]
struct ActiveMergesCacheSlot {
    inner: RwLock<Option<Arc<ActiveMergesCache>>>,
}

impl Clone for ActiveMergesCacheSlot {
    fn clone(&self) -> Self {
        let snap = self.inner.read().ok().and_then(|g| g.clone());
        Self {
            inner: RwLock::new(snap),
        }
    }
}

impl fmt::Debug for ActiveMergesCacheSlot {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str("ActiveMergesCacheSlot")
    }
}

/// Borrowed single-row accessor fetched once per row (`O(1)` `row_slots` lookup amortized across
/// all columns read on that row — used by viewport rendering and multi-column formula scans).
#[derive(Clone, Copy)]
pub struct RowView<'a> {
    storage: Option<&'a RowStorage>,
    cols: &'a AxisIndex<ColId>,
    extras: &'a CoordHashMap<(RowId, ColId), CellExtra>,
    row: RowId,
    row_has_extras: bool,
}

impl<'a> RowView<'a> {
    /// Reads a combined [`CellView`] snapshot for `col` on this row without re-probing `row_slots`.
    #[inline]
    pub fn get_cell(&self, col: ColId) -> CellView {
        let has_extra = self.row_has_extras && self.extras.contains_key(&(self.row, col));
        match self.storage {
            None | Some(RowStorage::Empty) => CellView {
                value: CellValue::Empty,
                formula: None,
                style: StyleId::DEFAULT,
                has_extra,
            },
            Some(RowStorage::DenseNumeric(dense)) => match dense.get_number_and_style(col, self.cols)
            {
                Some((n, style)) => CellView {
                    value: CellValue::Number(n),
                    formula: None,
                    style,
                    has_extra,
                },
                None => CellView {
                    value: CellValue::Empty,
                    formula: None,
                    style: StyleId::DEFAULT,
                    has_extra,
                },
            },
            Some(RowStorage::Sparse(sparse)) => match sparse.get(col) {
                Some(c) => CellView {
                    value: c.value.clone(),
                    formula: c.formula(),
                    style: c.style,
                    has_extra,
                },
                None => CellView {
                    value: CellValue::Empty,
                    formula: None,
                    style: StyleId::DEFAULT,
                    has_extra,
                },
            },
        }
    }

    /// Reads the scalar [`CellValue`] for `col` on this row without re-probing `row_slots`.
    #[inline]
    pub fn get_value(&self, col: ColId) -> CellValue {
        match self.storage {
            None | Some(RowStorage::Empty) => CellValue::Empty,
            Some(RowStorage::DenseNumeric(dense)) => dense
                .get_number(col, self.cols)
                .map_or(CellValue::Empty, CellValue::Number),
            Some(RowStorage::Sparse(sparse)) => sparse
                .get(col)
                .map_or(CellValue::Empty, |c| c.value.clone()),
        }
    }

    /// Reads the optional [`FormulaId`] for `col` on this row.
    #[inline]
    pub fn get_formula(&self, col: ColId) -> Option<FormulaId> {
        match self.storage {
            Some(RowStorage::Sparse(sparse)) => sparse.get(col).and_then(CompactCell::formula),
            _ => None,
        }
    }

    /// Reads the optional [`CellExtra`] for `col` on this row (`O(1)` skip when row has no extras).
    #[inline]
    pub fn get_extra(&self, col: ColId) -> Option<&'a CellExtra> {
        if !self.row_has_extras {
            return None;
        }
        self.extras.get(&(self.row, col))
    }

    /// Returns `true` if this row has neither stored cells nor extras.
    #[inline]
    pub fn is_empty(&self) -> bool {
        !self.row_has_extras && matches!(self.storage, None | Some(RowStorage::Empty))
    }
}

/// Worksheet store combining stable `RowId`/`ColId` axes, `64`-row sparse chunks,
/// a `DenseNumericRow` fast-path, and full Excel worksheet metadata.
#[derive(Clone, Debug)]
pub struct SheetStore {
    pub id: SheetId,
    pub name: String,
    pub visible: SheetVisibility,
    pub tab_color_argb: Option<u32>,
    pub rows: AxisIndex<RowId>,
    pub cols: AxisIndex<ColId>,
    pub frozen_rows: u32,
    pub frozen_cols: u32,
    /// Whether ambient cell gridlines are shown (`true` by default).
    pub show_gridlines: bool,
    /// Whether formula cells render raw formula text (`=...`) instead of evaluated values (`false` by default).
    pub show_formulas: bool,
    pub merges: Vec<MergedRegion>,
    pub conditional_formats: Vec<ConditionalFormatRule>,
    /// Side-map of Excel 2010+ (`x14:dataBar`) extended formatting options keyed by [`RuleId`].
    pub data_bar_exts: CoordHashMap<RuleId, DataBarExt>,
    pub data_validations: Vec<DataValidationRule>,
    pub auto_filter: Option<AutoFilterState>,
    pub tables: Vec<TableDef>,
    pub drawings: Vec<SheetDrawing>,
    pub page_setup: PageSetup,
    /// Preserved raw XML bytes of worksheet `<extLst>` for lossless `.xlsx` round-trip.
    pub raw_ext_lst: Option<Vec<u8>>,

    row_slots: CoordHashMap<RowId, u32>,
    free_slots: Vec<u32>,
    next_slot: u32,
    chunks: Vec<Option<Box<RowChunk>>>,
    extras: CoordHashMap<(RowId, ColId), CellExtra>,
    extra_cols_by_row: CoordHashMap<RowId, Vec<ColId>>,
    cached_col_span: Option<(u32, u64, Arc<[ColId]>)>,
    active_merges_cache: ActiveMergesCacheSlot,
    formula_clear_epoch: u64,
}

impl PartialEq for SheetStore {
    fn eq(&self, other: &Self) -> bool {
        self.id == other.id
            && self.name == other.name
            && self.visible == other.visible
            && self.tab_color_argb == other.tab_color_argb
            && self.rows == other.rows
            && self.cols == other.cols
            && self.frozen_rows == other.frozen_rows
            && self.frozen_cols == other.frozen_cols
            && self.show_gridlines == other.show_gridlines
            && self.show_formulas == other.show_formulas
            && self.merges == other.merges
            && self.conditional_formats == other.conditional_formats
            && self.data_bar_exts == other.data_bar_exts
            && self.data_validations == other.data_validations
            && self.auto_filter == other.auto_filter
            && self.tables == other.tables
            && self.drawings == other.drawings
            && self.page_setup == other.page_setup
            && self.raw_ext_lst == other.raw_ext_lst
            && self.iter_populated_cells() == other.iter_populated_cells()
            && self
                .extras
                .iter()
                .filter(|(&(r, c), _)| self.rows.contains(r) && self.cols.contains(c))
                .all(|(k, v)| other.extras.get(k) == Some(v))
            && other
                .extras
                .iter()
                .filter(|(&(r, c), _)| other.rows.contains(r) && other.cols.contains(c))
                .all(|(k, v)| self.extras.get(k) == Some(v))
    }
}

impl SheetStore {
    /// Creates a new worksheet with `30px` default row height and `120px` default column width (`docs/DESIGN.md`).
    pub fn new(id: SheetId, name: impl Into<String>) -> Self {
        Self {
            id,
            name: name.into(),
            visible: SheetVisibility::Visible,
            tab_color_argb: None,
            rows: AxisIndex::new(DEFAULT_ROW_HEIGHT_PX),
            cols: AxisIndex::new(DEFAULT_COL_WIDTH_PX),
            frozen_rows: 0,
            frozen_cols: 0,
            show_gridlines: true,
            show_formulas: false,
            merges: Vec::new(),
            conditional_formats: Vec::new(),
            data_bar_exts: CoordHashMap::default(),
            data_validations: Vec::new(),
            auto_filter: None,
            tables: Vec::new(),
            drawings: Vec::new(),
            page_setup: PageSetup::default(),
            raw_ext_lst: None,
            row_slots: CoordHashMap::default(),
            free_slots: Vec::new(),
            next_slot: 0,
            chunks: Vec::new(),
            extras: CoordHashMap::default(),
            extra_cols_by_row: CoordHashMap::default(),
            cached_col_span: None,
            active_merges_cache: ActiveMergesCacheSlot::default(),
            formula_clear_epoch: 1,
        }
    }

    /// Returns the Excel 2010+ (`x14:dataBar`) extended metadata associated with `rule_id`, if any.
    #[inline]
    pub fn data_bar_ext(&self, rule_id: RuleId) -> Option<&DataBarExt> {
        self.data_bar_exts.get(&rule_id)
    }

    /// Associates Excel 2010+ (`x14:dataBar`) extended metadata with a conditional format `rule_id`.
    #[inline]
    pub fn set_data_bar_ext(&mut self, rule_id: RuleId, ext: DataBarExt) {
        self.data_bar_exts.insert(rule_id, ext);
    }

    /// Creates a worksheet pre-populated with `initial_rows x initial_cols` axis IDs (`peer_id = 0`),
    /// clamping dimensions safely to [`EXCEL_MAX_ROWS`] and [`EXCEL_MAX_COLS`].
    pub fn with_dimensions(
        id: SheetId,
        name: impl Into<String>,
        initial_rows: u32,
        initial_cols: u32,
    ) -> Self {
        let mut sheet = Self::new(id, name);
        let _ = sheet.ensure_grid_size(
            initial_rows.min(EXCEL_MAX_ROWS),
            initial_cols.min(EXCEL_MAX_COLS),
        );
        sheet
    }

    /// Fallible constructor returning [`GridBoundsError`] if `initial_rows > EXCEL_MAX_ROWS`
    /// or `initial_cols > EXCEL_MAX_COLS`.
    pub fn try_with_dimensions(
        id: SheetId,
        name: impl Into<String>,
        initial_rows: u32,
        initial_cols: u32,
    ) -> Result<Self, GridBoundsError> {
        let mut sheet = Self::new(id, name);
        sheet.ensure_grid_size(initial_rows, initial_cols)?;
        Ok(sheet)
    }

    /// Ensures at least `row_count` rows (`<= EXCEL_MAX_ROWS`) and `col_count` columns (`<= EXCEL_MAX_COLS`)
    /// exist on the axes (`peer_id = 0`).
    #[inline]
    pub fn ensure_grid_size(
        &mut self,
        row_count: u32,
        col_count: u32,
    ) -> Result<(), GridBoundsError> {
        if row_count > EXCEL_MAX_ROWS {
            return Err(GridBoundsError::RowOutOfBounds {
                requested: row_count as u64,
                max: EXCEL_MAX_ROWS,
            });
        }
        if col_count > EXCEL_MAX_COLS {
            return Err(GridBoundsError::ColOutOfBounds {
                requested: col_count as u64,
                max: EXCEL_MAX_COLS,
            });
        }
        self.rows.try_ensure_len(row_count)?;
        self.cols.try_ensure_len(col_count)?;
        Ok(())
    }

    /// Ensures `(visual_row, visual_col)` exists within Excel grid bounds (`0..EXCEL_MAX_ROWS`, `0..EXCEL_MAX_COLS`)
    /// and returns its `(RowId, ColId)` without wrapping or panicking on `u32::MAX`.
    #[inline]
    pub fn ensure_cell_ids(
        &mut self,
        visual_row: u32,
        visual_col: u32,
    ) -> Result<(RowId, ColId), GridBoundsError> {
        if visual_row >= EXCEL_MAX_ROWS {
            return Err(GridBoundsError::RowOutOfBounds {
                requested: (visual_row as u64) + 1,
                max: EXCEL_MAX_ROWS,
            });
        }
        if visual_col >= EXCEL_MAX_COLS {
            return Err(GridBoundsError::ColOutOfBounds {
                requested: (visual_col as u64) + 1,
                max: EXCEL_MAX_COLS,
            });
        }
        self.ensure_grid_size(visual_row + 1, visual_col + 1)?;
        match (self.rows.id_at(visual_row), self.cols.id_at(visual_col)) {
            (Some(rid), Some(cid)) => Ok((rid, cid)),
            _ => Err(GridBoundsError::RowOutOfBounds {
                requested: (visual_row as u64) + 1,
                max: EXCEL_MAX_ROWS,
            }),
        }
    }

    /// Inserts `count` rows at `visual_idx` for `peer_id`, enforcing [`EXCEL_MAX_ROWS`] and 24-bit `peer_id` bounds.
    pub fn insert_rows_at(
        &mut self,
        visual_idx: u32,
        count: u32,
        peer_id: u32,
    ) -> Result<Vec<RowId>, GridBoundsError> {
        let total = (self.rows.len() as u64).saturating_add(count as u64);
        if total > EXCEL_MAX_ROWS as u64 {
            return Err(GridBoundsError::RowOutOfBounds {
                requested: total,
                max: EXCEL_MAX_ROWS,
            });
        }
        self.rows
            .try_insert_at(visual_idx, count, peer_id)
            .map_err(GridBoundsError::Axis)
    }

    /// Inserts `count` columns at `visual_idx` for `peer_id`, enforcing [`EXCEL_MAX_COLS`] and 24-bit `peer_id` bounds.
    pub fn insert_cols_at(
        &mut self,
        visual_idx: u32,
        count: u32,
        peer_id: u32,
    ) -> Result<Vec<ColId>, GridBoundsError> {
        let total = (self.cols.len() as u64).saturating_add(count as u64);
        if total > EXCEL_MAX_COLS as u64 {
            return Err(GridBoundsError::ColOutOfBounds {
                requested: total,
                max: EXCEL_MAX_COLS,
            });
        }
        self.cols
            .try_insert_at(visual_idx, count, peer_id)
            .map_err(GridBoundsError::Axis)
    }

    /// Looks up `(RowId, ColId)` at `(visual_row, visual_col)` without growing the axes.
    #[inline]
    pub fn cell_ids_at(&self, visual_row: u32, visual_col: u32) -> Option<(RowId, ColId)> {
        Some((self.rows.id_at(visual_row)?, self.cols.id_at(visual_col)?))
    }

    #[inline]
    fn row_storage(&self, row: RowId) -> Option<&RowStorage> {
        let &slot = self.row_slots.get(&row)?;
        let chunk = self.chunks.get(slot as usize / CHUNK_ROWS)?.as_ref()?;
        Some(&chunk.rows[slot as usize % CHUNK_ROWS])
    }

    fn alloc_or_get_slot(&mut self, row: RowId) -> u32 {
        if let Some(&slot) = self.row_slots.get(&row) {
            return slot;
        }
        let slot = self.free_slots.pop().unwrap_or_else(|| {
            let s = self.next_slot;
            self.next_slot = self
                .next_slot
                .checked_add(1)
                .expect("SheetStore row slot counter overflow");
            s
        });
        let chunk_idx = slot as usize / CHUNK_ROWS;
        if chunk_idx >= self.chunks.len() {
            self.chunks.resize_with(chunk_idx + 1, || None);
        }
        self.row_slots.insert(row, slot);
        slot
    }

    fn write_row_storage(&mut self, row: RowId, next: RowStorage) {
        if next.is_empty() {
            self.release_row_slot(row);
            return;
        }
        let slot = self.alloc_or_get_slot(row);
        let chunk_idx = slot as usize / CHUNK_ROWS;
        let in_chunk = slot as usize % CHUNK_ROWS;
        let chunk = self.chunks[chunk_idx].get_or_insert_with(|| Box::new(RowChunk::default()));
        chunk.rows[in_chunk] = next;
        chunk.occupied_mask |= 1u64 << in_chunk;
    }

    fn release_row_slot(&mut self, row: RowId) {
        let Some(slot) = self.row_slots.remove(&row) else {
            return;
        };
        let chunk_idx = slot as usize / CHUNK_ROWS;
        let in_chunk = slot as usize % CHUNK_ROWS;
        if let Some(Some(chunk)) = self.chunks.get_mut(chunk_idx) {
            chunk.rows[in_chunk] = RowStorage::Empty;
            chunk.occupied_mask &= !(1u64 << in_chunk);
            if chunk.occupied_mask == 0 {
                self.chunks[chunk_idx] = None;
            }
        }
        self.free_slots.push(slot);
    }

    fn shared_col_span(
        &mut self,
        start_visual_col: u32,
        len: usize,
    ) -> Result<Arc<[ColId]>, GridBoundsError> {
        let end_u64 = (start_visual_col as u64).saturating_add(len as u64);
        if end_u64 > EXCEL_MAX_COLS as u64 {
            return Err(GridBoundsError::ColOutOfBounds {
                requested: end_u64,
                max: EXCEL_MAX_COLS,
            });
        }
        let end = end_u64 as u32;
        self.cols.try_ensure_len(end)?;
        let epoch = self.cols.layout_epoch();
        if let Some((cached_start, cached_epoch, ref arc)) = self.cached_col_span {
            if cached_start == start_visual_col && cached_epoch == epoch && arc.len() == len {
                return Ok(Arc::clone(arc));
            }
        }
        let slice = &self.cols.as_slice()[start_visual_col as usize..end as usize];
        let arc: Arc<[ColId]> = Arc::from(slice);
        self.cached_col_span = Some((start_visual_col, epoch, Arc::clone(&arc)));
        Ok(arc)
    }

    /// Streaming loader: appends a new row (`peer_id = 0`) at the end of `self.rows`
    /// and bulk-loads `values`, enforcing [`EXCEL_MAX_ROWS`] and [`EXCEL_MAX_COLS`].
    pub fn append_numeric_row(
        &mut self,
        start_visual_col: u32,
        values: &[f64],
    ) -> Result<RowId, GridBoundsError> {
        let end_col = (start_visual_col as u64).saturating_add(values.len() as u64);
        if end_col > EXCEL_MAX_COLS as u64 {
            return Err(GridBoundsError::ColOutOfBounds {
                requested: end_col,
                max: EXCEL_MAX_COLS,
            });
        }
        let idx = self.rows.len();
        let rid = self.insert_rows_at(idx, 1, 0)?[0];
        self.try_bulk_load_row_numbers(rid, start_visual_col, values)?;
        Ok(rid)
    }

    /// Fallible bulk loader storing `values` on `row` starting at `start_visual_col`,
    /// returning [`GridBoundsError`] if `start_visual_col + values.len() > EXCEL_MAX_COLS`.
    /// Any non-finite `NaN`/`±Inf` values are normalized to `CellValue::Error(CellError::Num)`.
    pub fn try_bulk_load_row_numbers(
        &mut self,
        row: RowId,
        start_visual_col: u32,
        values: &[f64],
    ) -> Result<(), GridBoundsError> {
        if values.is_empty() {
            self.release_row_slot(row);
            return Ok(());
        }
        let col_ids = self.shared_col_span(start_visual_col, values.len())?;
        if values.iter().all(|v| v.is_finite()) {
            let epoch = self.cols.layout_epoch();
            let dense = DenseNumericRow::from_numbers(start_visual_col, epoch, col_ids, values);
            self.write_row_storage(row, RowStorage::DenseNumeric(dense));
        } else {
            let mut cells = Vec::with_capacity(values.len());
            for (&cid, &v) in col_ids.iter().zip(values.iter()) {
                cells.push((
                    cid,
                    CompactCell::new(CellValue::from_f64(v), None, StyleId::DEFAULT),
                ));
            }
            cells.sort_unstable_by_key(|(cid, _)| *cid);
            self.write_row_storage(row, RowStorage::Sparse(SparseRow { cells }));
        }
        Ok(())
    }

    /// Fast-path bulk loader storing a contiguous slice of `f64` numbers in a [`DenseNumericRow`]
    /// (`Vec<f64>` + validity bitmask + shared `Arc<[ColId]>`).
    ///
    /// Clamps columns extending past [`EXCEL_MAX_COLS`] without panicking and normalizes non-finite
    /// `NaN`/`±Inf` values to `#NUM!`.
    pub fn bulk_load_row_numbers(&mut self, row: RowId, start_visual_col: u32, values: &[f64]) {
        if start_visual_col >= EXCEL_MAX_COLS || values.is_empty() {
            self.release_row_slot(row);
            return;
        }
        let max_take = (EXCEL_MAX_COLS - start_visual_col) as usize;
        let clamped = &values[..values.len().min(max_take)];
        let _ = self.try_bulk_load_row_numbers(row, start_visual_col, clamped);
    }

    /// Fallible bulk loader for numeric rows with blank gaps (`None`), enforcing [`EXCEL_MAX_COLS`].
    pub fn try_bulk_load_row_optional_numbers(
        &mut self,
        row: RowId,
        start_visual_col: u32,
        values: &[Option<f64>],
    ) -> Result<(), GridBoundsError> {
        if values.iter().all(Option::is_none) {
            self.release_row_slot(row);
            return Ok(());
        }
        let col_ids = self.shared_col_span(start_visual_col, values.len())?;
        if values
            .iter()
            .all(|opt| opt.map_or(true, |v| v.is_finite()))
        {
            let epoch = self.cols.layout_epoch();
            let dense =
                DenseNumericRow::from_optional_numbers(start_visual_col, epoch, col_ids, values);
            self.write_row_storage(row, RowStorage::DenseNumeric(dense));
        } else {
            let mut cells = Vec::new();
            for (&cid, &opt_v) in col_ids.iter().zip(values.iter()) {
                if let Some(v) = opt_v {
                    cells.push((
                        cid,
                        CompactCell::new(CellValue::from_f64(v), None, StyleId::DEFAULT),
                    ));
                }
            }
            cells.sort_unstable_by_key(|(cid, _)| *cid);
            self.write_row_storage(row, RowStorage::Sparse(SparseRow { cells }));
        }
        Ok(())
    }

    /// Fallible bulk loader storing contiguous styled numeric values in a [`DenseNumericRow`]
    /// using Boyer-Moore majority style compression (`default_style` + sorted `other_styles`).
    pub fn try_bulk_load_row_numbers_with_styles(
        &mut self,
        row: RowId,
        start_visual_col: u32,
        values: &[f64],
        styles: &[StyleId],
    ) -> Result<(), GridBoundsError> {
        if values.is_empty() {
            self.release_row_slot(row);
            return Ok(());
        }
        let col_ids = self.shared_col_span(start_visual_col, values.len())?;
        if values.iter().all(|v| v.is_finite()) {
            let epoch = self.cols.layout_epoch();
            let dense = DenseNumericRow::from_numbers_with_styles(
                start_visual_col,
                epoch,
                col_ids,
                values,
                styles,
            );
            self.write_row_storage(row, RowStorage::DenseNumeric(dense));
        } else {
            let mut cells = Vec::with_capacity(values.len());
            for (i, (&cid, &v)) in col_ids.iter().zip(values.iter()).enumerate() {
                let st = styles.get(i).copied().unwrap_or(StyleId::DEFAULT);
                cells.push((cid, CompactCell::new(CellValue::from_f64(v), None, st)));
            }
            cells.sort_unstable_by_key(|(cid, _)| *cid);
            self.write_row_storage(row, RowStorage::Sparse(SparseRow { cells }));
        }
        Ok(())
    }

    /// Fallible bulk loader for styled numeric rows with blank gaps (`None`), backed by a
    /// [`DenseNumericRow`] validity bitmask and Boyer-Moore majority style compression.
    pub fn try_bulk_load_row_optional_numbers_with_styles(
        &mut self,
        row: RowId,
        start_visual_col: u32,
        values: &[Option<f64>],
        styles: &[StyleId],
    ) -> Result<(), GridBoundsError> {
        if values.iter().all(Option::is_none) {
            self.release_row_slot(row);
            return Ok(());
        }
        let col_ids = self.shared_col_span(start_visual_col, values.len())?;
        if values
            .iter()
            .all(|opt| opt.map_or(true, |v| v.is_finite()))
        {
            let epoch = self.cols.layout_epoch();
            let dense = DenseNumericRow::from_optional_numbers_with_styles(
                start_visual_col,
                epoch,
                col_ids,
                values,
                styles,
            );
            self.write_row_storage(row, RowStorage::DenseNumeric(dense));
        } else {
            let mut cells = Vec::new();
            for (i, (&cid, &opt_v)) in col_ids.iter().zip(values.iter()).enumerate() {
                if let Some(v) = opt_v {
                    let st = styles.get(i).copied().unwrap_or(StyleId::DEFAULT);
                    cells.push((cid, CompactCell::new(CellValue::from_f64(v), None, st)));
                }
            }
            cells.sort_unstable_by_key(|(cid, _)| *cid);
            self.write_row_storage(row, RowStorage::Sparse(SparseRow { cells }));
        }
        Ok(())
    }

    /// Fast-path bulk loader for numeric rows that contain blank gaps (`None`), backed by the
    /// [`DenseNumericRow`] 64-bit validity bitmask. Clamps columns extending past [`EXCEL_MAX_COLS`].
    pub fn bulk_load_row_optional_numbers(
        &mut self,
        row: RowId,
        start_visual_col: u32,
        values: &[Option<f64>],
    ) {
        if start_visual_col >= EXCEL_MAX_COLS || values.iter().all(Option::is_none) {
            self.release_row_slot(row);
            return;
        }
        let max_take = (EXCEL_MAX_COLS - start_visual_col) as usize;
        let clamped = &values[..values.len().min(max_take)];
        let _ = self.try_bulk_load_row_optional_numbers(row, start_visual_col, clamped);
    }

    /// Fallible bulk loader storing mixed-type, styled, or formula cells on `row` in a single
    /// exact-sized `SparseRow` allocation without per-cell `HashMap` probes, binary searches,
    /// or repeated `Vec` reallocations.
    ///
    /// - Enforces [`EXCEL_MAX_COLS`] for every `(visual_col, ...)` entry.
    /// - Normalizes `NaN`/`±Inf` to `#NUM!` and `-0.0` to `0.0` matching [`Self::set_cell`].
    /// - Safely handles non-monotonic or duplicate columns (last write wins, including clearing
    ///   an earlier column with an empty default-styled entry) and drops empty default-styled cells.
    pub fn try_bulk_load_row_cells(
        &mut self,
        row: RowId,
        cells: &mut [(u32, CellValue, Option<FormulaId>, StyleId)],
    ) -> Result<(), GridBoundsError> {
        let mut max_col_plus_one: u32 = 0;
        let mut strictly_monotonic_cols = true;
        let mut prev_vcol: Option<u32> = None;
        let mut non_empty_count: usize = 0;

        for (v_col, value, formula, style) in cells.iter() {
            if *v_col >= EXCEL_MAX_COLS {
                return Err(GridBoundsError::ColOutOfBounds {
                    requested: u64::from(*v_col) + 1,
                    max: EXCEL_MAX_COLS,
                });
            }
            if let Some(prev) = prev_vcol {
                if *v_col <= prev {
                    strictly_monotonic_cols = false;
                }
            }
            prev_vcol = Some(*v_col);
            max_col_plus_one = max_col_plus_one.max(*v_col + 1);
            if !value.is_empty() || formula.is_some() || !style.is_default() {
                non_empty_count += 1;
            }
        }

        let had_formula = matches!(
            self.row_storage(row),
            Some(RowStorage::Sparse(sp)) if sp.cells.iter().any(|(_, c)| c.formula().is_some())
        );

        if cells.is_empty() || (strictly_monotonic_cols && non_empty_count == 0) {
            self.release_row_slot(row);
            if had_formula {
                self.formula_clear_epoch = self.formula_clear_epoch.wrapping_add(1);
            }
            return Ok(());
        }

        self.cols.try_ensure_len(max_col_plus_one)?;

        let mut sparse_cells: Vec<(ColId, CompactCell)> = Vec::with_capacity(if strictly_monotonic_cols {
            non_empty_count
        } else {
            cells.len()
        });
        let mut sorted_by_cid = true;
        let mut prev_cid: Option<ColId> = None;

        for (v_col, value, formula, style) in cells.iter_mut() {
            let Some(cid) = self.cols.id_at(*v_col) else {
                continue;
            };
            let norm_val = std::mem::take(value).normalized();
            let cell = CompactCell::new(norm_val, *formula, *style);
            let cell_empty =
                cell.value.is_empty() && cell.formula().is_none() && cell.style.is_default();
            if strictly_monotonic_cols && cell_empty {
                continue;
            }
            if let Some(prev) = prev_cid {
                if cid <= prev {
                    sorted_by_cid = false;
                }
            }
            prev_cid = Some(cid);
            sparse_cells.push((cid, cell));
        }

        if !sorted_by_cid || !strictly_monotonic_cols {
            sparse_cells.sort_by_key(|(cid, _)| *cid);
            let mut write_idx: usize = 0;
            for read_idx in 0..sparse_cells.len() {
                if write_idx > 0 && sparse_cells[write_idx - 1].0 == sparse_cells[read_idx].0 {
                    sparse_cells.swap(write_idx - 1, read_idx);
                } else {
                    if write_idx != read_idx {
                        sparse_cells.swap(write_idx, read_idx);
                    }
                    write_idx += 1;
                }
            }
            sparse_cells.truncate(write_idx);
            sparse_cells.retain(|(_, c)| {
                !(c.value.is_empty() && c.formula().is_none() && c.style.is_default())
            });
            sparse_cells.shrink_to_fit();
        }

        if had_formula {
            self.formula_clear_epoch = self.formula_clear_epoch.wrapping_add(1);
        }

        if sparse_cells.is_empty() {
            self.release_row_slot(row);
        } else {
            self.write_row_storage(row, RowStorage::Sparse(SparseRow { cells: sparse_cells }));
        }
        Ok(())
    }

    /// Returns `true` if `row` is currently stored using the [`DenseNumericRow`] representation.
    #[inline]
    pub fn is_row_dense_numeric(&self, row: RowId) -> bool {
        matches!(self.row_storage(row), Some(RowStorage::DenseNumeric(_)))
    }

    /// Direct zero-copy access to `row`'s [`DenseNumericRow`] if stored in dense mode.
    #[inline]
    pub fn dense_numeric_row(&self, row: RowId) -> Option<&DenseNumericRow> {
        match self.row_storage(row) {
            Some(RowStorage::DenseNumeric(d)) => Some(d),
            _ => None,
        }
    }

    /// Number of allocated 64-row chunks currently active in memory.
    pub fn allocated_chunk_count(&self) -> usize {
        self.chunks.iter().filter(|c| c.is_some()).count()
    }

    /// Reads the scalar [`CellValue`] at `(row, col)`.
    pub fn get_value(&self, row: RowId, col: ColId) -> CellValue {
        match self.row_storage(row) {
            None | Some(RowStorage::Empty) => CellValue::Empty,
            Some(RowStorage::DenseNumeric(dense)) => dense
                .get_number(col, &self.cols)
                .map_or(CellValue::Empty, CellValue::Number),
            Some(RowStorage::Sparse(sparse)) => sparse
                .get(col)
                .map_or(CellValue::Empty, |c| c.value.clone()),
        }
    }

    /// Reads the scalar [`CellValue`] at visual coordinates `(visual_row, visual_col)`.
    #[inline]
    pub fn get_value_at(&self, visual_row: u32, visual_col: u32) -> CellValue {
        let Some((rid, cid)) = self.cell_ids_at(visual_row, visual_col) else {
            return CellValue::Empty;
        };
        self.get_value(rid, cid)
    }

    /// Reads the optional [`FormulaId`] attached to `(row, col)`.
    pub fn get_formula(&self, row: RowId, col: ColId) -> Option<FormulaId> {
        match self.row_storage(row) {
            Some(RowStorage::Sparse(sparse)) => sparse.get(col).and_then(CompactCell::formula),
            _ => None,
        }
    }

    /// Reads the [`StyleId`] of `(row, col)` (defaults to [`StyleId::DEFAULT`]).
    pub fn get_style(&self, row: RowId, col: ColId) -> StyleId {
        match self.row_storage(row) {
            Some(RowStorage::DenseNumeric(dense)) => dense.get_style(col, &self.cols),
            Some(RowStorage::Sparse(sparse)) => {
                sparse.get(col).map_or(StyleId::DEFAULT, |c| c.style)
            }
            _ => StyleId::DEFAULT,
        }
    }

    /// Monotonic counter incremented whenever an existing attached `Some(FormulaId)` is cleared
    /// or replaced on this sheet (enables `CalcGraph::recalculate_dirty` to skip scanning all
    /// workbook formulas on normal edits).
    #[inline]
    pub fn formula_clear_epoch(&self) -> u64 {
        self.formula_clear_epoch
    }

    /// Fetches a single-row [`RowView`] accessor in `O(1)` so callers reading multiple columns
    /// on the same row pay `row_slots.get(&row)` only once.
    #[inline]
    pub fn row_view(&self, row: RowId) -> RowView<'_> {
        RowView {
            storage: self.row_storage(row),
            cols: &self.cols,
            extras: &self.extras,
            row,
            row_has_extras: !self.extras.is_empty() && self.extra_cols_by_row.contains_key(&row),
        }
    }

    /// Reads a combined [`CellView`] snapshot of `(row, col)`.
    pub fn get_cell(&self, row: RowId, col: ColId) -> CellView {
        let has_extra = !self.extras.is_empty() && self.extras.contains_key(&(row, col));
        match self.row_storage(row) {
            None | Some(RowStorage::Empty) => CellView {
                value: CellValue::Empty,
                formula: None,
                style: StyleId::DEFAULT,
                has_extra,
            },
            Some(RowStorage::DenseNumeric(dense)) => {
                match dense.get_number_and_style(col, &self.cols) {
                    Some((n, style)) => CellView {
                        value: CellValue::Number(n),
                        formula: None,
                        style,
                        has_extra,
                    },
                    None => CellView {
                        value: CellValue::Empty,
                        formula: None,
                        style: StyleId::DEFAULT,
                        has_extra,
                    },
                }
            }
            Some(RowStorage::Sparse(sparse)) => match sparse.get(col) {
                Some(c) => CellView {
                    value: c.value.clone(),
                    formula: c.formula(),
                    style: c.style,
                    has_extra,
                },
                None => CellView {
                    value: CellValue::Empty,
                    formula: None,
                    style: StyleId::DEFAULT,
                    has_extra,
                },
            },
        }
    }

    fn mutate_sparse_row<F>(&mut self, row: RowId, f: F)
    where
        F: FnOnce(&mut SparseRow),
    {
        let Some(&slot) = self.row_slots.get(&row) else {
            let mut sparse = SparseRow::default();
            f(&mut sparse);
            if !sparse.is_empty() {
                self.write_row_storage(row, RowStorage::Sparse(sparse));
            }
            return;
        };
        let chunk_idx = slot as usize / CHUNK_ROWS;
        let in_chunk = slot as usize % CHUNK_ROWS;
        let chunk = self.chunks[chunk_idx]
            .as_mut()
            .expect("allocated row slot must point to a live chunk");

        let promoted = match &chunk.rows[in_chunk] {
            RowStorage::DenseNumeric(dense) => Some(dense.to_sparse()),
            _ => None,
        };
        if let Some(sparse) = promoted {
            chunk.rows[in_chunk] = RowStorage::Sparse(sparse);
            chunk.occupied_mask |= 1u64 << in_chunk;
        }

        if matches!(chunk.rows[in_chunk], RowStorage::Empty) {
            let mut sparse = SparseRow::default();
            f(&mut sparse);
            if !sparse.is_empty() {
                chunk.rows[in_chunk] = RowStorage::Sparse(sparse);
                chunk.occupied_mask |= 1u64 << in_chunk;
            } else {
                self.release_row_slot(row);
            }
            return;
        }

        if let RowStorage::Sparse(ref mut sparse) = chunk.rows[in_chunk] {
            f(sparse);
            if sparse.is_empty() {
                self.release_row_slot(row);
            }
        }
    }

    /// Sets the [`CellValue`] of `(row, col)` (normalizing `NaN`/`±Inf` to `#NUM!` and `-0.0` to `0.0`).
    ///
    /// Keeps [`DenseNumericRow`] intact in `O(1)` when updating numbers inside the dense span OR
    /// when clearing any cell (both inside and outside the dense span!); promotes to sparse cell
    /// storage only when assigning non-numeric values or non-empty numbers outside the dense span.
    pub fn set_value(&mut self, row: RowId, col: ColId, value: CellValue) {
        let value = value.normalized();

        if let Some(&slot) = self.row_slots.get(&row) {
            let chunk_idx = slot as usize / CHUNK_ROWS;
            let in_chunk = slot as usize % CHUNK_ROWS;
            if let Some(Some(chunk)) = self.chunks.get_mut(chunk_idx) {
                if let RowStorage::DenseNumeric(ref mut dense) = chunk.rows[in_chunk] {
                    match &value {
                        CellValue::Empty => {
                            if dense.try_set_value_in_place(col, &self.cols, None).is_ok() {
                                if dense.is_empty() {
                                    self.release_row_slot(row);
                                }
                                return;
                            }
                        }
                        CellValue::Number(n)
                            if dense
                                .try_set_value_in_place(col, &self.cols, Some(*n))
                                .is_ok() =>
                        {
                            return;
                        }
                        _ => {}
                    }
                }
            }
        }

        if value.is_empty() {
            if self.row_storage(row).is_none() {
                return;
            }
            self.mutate_sparse_row(row, |sparse| {
                if let Some(cell) = sparse.get_mut(col) {
                    cell.value = CellValue::Empty;
                    sparse.remove_if_empty(col);
                }
            });
            return;
        }

        self.mutate_sparse_row(row, |sparse| {
            let cell = sparse.upsert(col);
            cell.value = value;
            sparse.remove_if_empty(col);
        });
    }

    /// Ensures `(visual_row, visual_col)` exists within Excel limits and sets its [`CellValue`],
    /// returning `(RowId, ColId)`.
    pub fn set_value_at(
        &mut self,
        visual_row: u32,
        visual_col: u32,
        value: CellValue,
    ) -> Result<(RowId, ColId), GridBoundsError> {
        let (rid, cid) = self.ensure_cell_ids(visual_row, visual_col)?;
        self.set_value(rid, cid, value);
        Ok((rid, cid))
    }

    /// Sets or clears the [`FormulaId`] of `(row, col)`.
    pub fn set_formula(&mut self, row: RowId, col: ColId, formula: Option<FormulaId>) {
        if formula.is_none() && !matches!(self.row_storage(row), Some(RowStorage::Sparse(_))) {
            return;
        }
        let mut cleared_existing = false;
        self.mutate_sparse_row(row, |sparse| {
            let cell = sparse.upsert(col);
            if cell.formula().is_some() && cell.formula() != formula {
                cleared_existing = true;
            }
            cell.set_formula(formula);
            sparse.remove_if_empty(col);
        });
        if cleared_existing {
            self.formula_clear_epoch = self.formula_clear_epoch.wrapping_add(1);
        }
    }

    /// Sets the [`StyleId`] of `(row, col)`.
    pub fn set_style(&mut self, row: RowId, col: ColId, style: StyleId) {
        if let Some(&slot) = self.row_slots.get(&row) {
            let chunk_idx = slot as usize / CHUNK_ROWS;
            let in_chunk = slot as usize % CHUNK_ROWS;
            if let Some(Some(chunk)) = self.chunks.get_mut(chunk_idx) {
                if let RowStorage::DenseNumeric(ref mut dense) = chunk.rows[in_chunk] {
                    if dense.try_set_style_in_place(col, &self.cols, style).is_ok() {
                        return;
                    }
                }
            }
        } else if style.is_default() {
            return;
        }
        self.mutate_sparse_row(row, |sparse| {
            let cell = sparse.upsert(col);
            cell.style = style;
            sparse.remove_if_empty(col);
        });
    }

    /// Atomically sets value, formula, and style for `(row, col)` (normalizing `NaN`/`±Inf` to `#NUM!`).
    pub fn set_cell(
        &mut self,
        row: RowId,
        col: ColId,
        value: CellValue,
        formula: Option<FormulaId>,
        style: StyleId,
    ) {
        let value = value.normalized();
        if formula.is_none() {
            if let Some(&slot) = self.row_slots.get(&row) {
                let chunk_idx = slot as usize / CHUNK_ROWS;
                let in_chunk = slot as usize % CHUNK_ROWS;
                if let Some(Some(chunk)) = self.chunks.get_mut(chunk_idx) {
                    if let RowStorage::DenseNumeric(ref mut dense) = chunk.rows[in_chunk] {
                        match &value {
                            CellValue::Empty if style.is_default() => {
                                dense.clear_cell_in_place(col, &self.cols);
                                if dense.is_empty() {
                                    self.release_row_slot(row);
                                }
                                return;
                            }
                            CellValue::Number(n)
                                if dense
                                    .try_set_number_and_style_in_place(col, &self.cols, *n, style)
                                    .is_ok() =>
                            {
                                return;
                            }
                            _ => {}
                        }
                    }
                }
            } else if style.is_default() {
                self.set_value(row, col, value);
                return;
            }
        }
        if value.is_empty() && formula.is_none() && style.is_default() {
            let mut cleared_existing = false;
            self.mutate_sparse_row(row, |sparse| {
                if sparse.get(col).and_then(CompactCell::formula).is_some() {
                    cleared_existing = true;
                }
                sparse.remove(col);
            });
            if cleared_existing {
                self.formula_clear_epoch = self.formula_clear_epoch.wrapping_add(1);
            }
            return;
        }
        let mut cleared_existing = false;
        self.mutate_sparse_row(row, |sparse| {
            let cell = sparse.upsert(col);
            if cell.formula().is_some() && cell.formula() != formula {
                cleared_existing = true;
            }
            cell.value = value;
            cell.set_formula(formula);
            cell.style = style;
            sparse.remove_if_empty(col);
        });
        if cleared_existing {
            self.formula_clear_epoch = self.formula_clear_epoch.wrapping_add(1);
        }
    }

    fn remove_extra_entry(&mut self, row: RowId, col: ColId) {
        if self.extras.remove(&(row, col)).is_some() {
            if let Some(cols) = self.extra_cols_by_row.get_mut(&row) {
                if let Some(pos) = cols.iter().position(|&c| c == col) {
                    cols.swap_remove(pos);
                }
                if cols.is_empty() {
                    self.extra_cols_by_row.remove(&row);
                }
            }
        }
    }

    fn update_extra_entry<F>(&mut self, row: RowId, col: ColId, f: F)
    where
        F: FnOnce(&mut CellExtra),
    {
        let existed = self.extras.contains_key(&(row, col));
        let entry = self.extras.entry((row, col)).or_default();
        f(entry);
        if entry.is_empty() {
            self.extras.remove(&(row, col));
            if existed {
                if let Some(cols) = self.extra_cols_by_row.get_mut(&row) {
                    if let Some(pos) = cols.iter().position(|&c| c == col) {
                        cols.swap_remove(pos);
                    }
                    if cols.is_empty() {
                        self.extra_cols_by_row.remove(&row);
                    }
                }
            }
        } else if !existed {
            self.extra_cols_by_row.entry(row).or_default().push(col);
        }
    }

    /// Clears value, formula, style, and all rich attachments on `(row, col)`.
    pub fn clear_cell(&mut self, row: RowId, col: ColId) {
        self.remove_extra_entry(row, col);
        if let Some(&slot) = self.row_slots.get(&row) {
            let chunk_idx = slot as usize / CHUNK_ROWS;
            let in_chunk = slot as usize % CHUNK_ROWS;
            if let Some(Some(chunk)) = self.chunks.get_mut(chunk_idx) {
                if let RowStorage::DenseNumeric(ref mut dense) = chunk.rows[in_chunk] {
                    dense.clear_cell_in_place(col, &self.cols);
                    if dense.is_empty() {
                        self.release_row_slot(row);
                    }
                    return;
                }
            }
        }
        if self.row_storage(row).is_some() {
            let mut cleared_existing = false;
            self.mutate_sparse_row(row, |sparse| {
                if sparse.get(col).and_then(CompactCell::formula).is_some() {
                    cleared_existing = true;
                }
                sparse.remove(col);
            });
            if cleared_existing {
                self.formula_clear_epoch = self.formula_clear_epoch.wrapping_add(1);
            }
        }
    }

    /// Clears all cell data and attachments stored on `row` in `O(extras_on_row)`.
    pub fn clear_row_data(&mut self, row: RowId) {
        let had_formula = matches!(
            self.row_storage(row),
            Some(RowStorage::Sparse(sp)) if sp.cells.iter().any(|(_, c)| c.formula().is_some())
        );
        self.release_row_slot(row);
        if had_formula {
            self.formula_clear_epoch = self.formula_clear_epoch.wrapping_add(1);
        }
        if let Some(cols) = self.extra_cols_by_row.remove(&row) {
            for col in cols {
                self.extras.remove(&(row, col));
            }
        }
    }

    /// Clears all cell data and attachments stored across all rows for `col`
    /// without promoting any [`DenseNumericRow`] whose span does not cover `col`.
    pub fn clear_col_data(&mut self, col: ColId) {
        let extra_rows_with_col: Vec<RowId> = self
            .extras
            .keys()
            .filter_map(|&(r, c)| if c == col { Some(r) } else { None })
            .collect();
        for r in extra_rows_with_col {
            self.remove_extra_entry(r, col);
        }
        let row_ids: Vec<RowId> = self.row_slots.keys().copied().collect();
        for rid in row_ids {
            self.clear_cell(rid, col);
        }
    }

    /// Attaches or clears inline [`RichTextRun`]s on `(row, col)`.
    pub fn set_rich_text(&mut self, row: RowId, col: ColId, runs: Option<Vec<RichTextRun>>) {
        self.update_extra_entry(row, col, |entry| {
            entry.rich_text = runs.filter(|r| !r.is_empty());
        });
    }

    #[inline]
    pub fn get_rich_text(&self, row: RowId, col: ColId) -> Option<&[RichTextRun]> {
        if self.extras.is_empty() {
            return None;
        }
        self.extras.get(&(row, col))?.rich_text.as_deref()
    }

    /// Attaches or clears a [`CellComment`] / note on `(row, col)`.
    pub fn set_comment(&mut self, row: RowId, col: ColId, comment: Option<CellComment>) {
        self.update_extra_entry(row, col, |entry| {
            entry.comment = comment;
        });
    }

    #[inline]
    pub fn get_comment(&self, row: RowId, col: ColId) -> Option<&CellComment> {
        if self.extras.is_empty() {
            return None;
        }
        self.extras.get(&(row, col))?.comment.as_ref()
    }

    /// Cells carrying a [`CellComment`], in no particular order.
    pub fn iter_comments(&self) -> impl Iterator<Item = (RowId, ColId, &CellComment)> {
        self.extras
            .iter()
            .filter_map(|(&(row, col), extra)| Some((row, col, extra.comment.as_ref()?)))
    }

    /// Attaches or clears a [`Hyperlink`] on `(row, col)`.
    pub fn set_hyperlink(&mut self, row: RowId, col: ColId, hyperlink: Option<Hyperlink>) {
        self.update_extra_entry(row, col, |entry| {
            entry.hyperlink = hyperlink;
        });
    }

    #[inline]
    pub fn get_hyperlink(&self, row: RowId, col: ColId) -> Option<&Hyperlink> {
        if self.extras.is_empty() {
            return None;
        }
        self.extras.get(&(row, col))?.hyperlink.as_ref()
    }

    /// Sets or clears the per-cell checkbox flag on `(row, col)`.
    pub fn set_checkbox(&mut self, row: RowId, col: ColId, enabled: bool) {
        self.update_extra_entry(row, col, |entry| {
            entry.checkbox = enabled;
        });
    }

    #[inline]
    pub fn has_checkbox(&self, row: RowId, col: ColId) -> bool {
        if self.extras.is_empty() {
            return false;
        }
        self.extras
            .get(&(row, col))
            .is_some_and(|extra| extra.checkbox)
    }

    #[inline]
    pub fn get_extra(&self, row: RowId, col: ColId) -> Option<&CellExtra> {
        if self.extras.is_empty() {
            return None;
        }
        self.extras.get(&(row, col))
    }

    /// Validates whether `region` can be added without missing anchors, 1x1 degeneracy, or overlapping an existing merge.
    pub fn validate_merge(&self, region: MergedRegion) -> Result<VisualRect, MergeError> {
        let Some(rect) = region.resolve_endpoints_normalized(&self.rows, &self.cols) else {
            return Err(MergeError::MissingAnchorAxis);
        };
        if rect.is_single_cell() {
            return Err(MergeError::SingleCellRegion);
        }
        for (idx, existing) in self.merges.iter().enumerate() {
            if let Some(existing_rect) = existing.resolve_visual(&self.rows, &self.cols) {
                if rect.intersects(existing_rect) {
                    return Err(MergeError::OverlapsExisting {
                        existing_index: idx,
                    });
                }
            }
        }
        Ok(rect)
    }

    /// Purges any degenerate, missing-anchor, anchor-inverted, or overlapping zombie entries from
    /// `self.merges`, returning all removed entries.
    pub fn sanitize_merges(&mut self) -> Vec<MergedRegion> {
        let mut removed = Vec::new();
        let mut kept: Vec<MergedRegion> = Vec::with_capacity(self.merges.len());
        let mut kept_rects: Vec<VisualRect> = Vec::with_capacity(self.merges.len());

        for m in self.merges.drain(..) {
            let Some(rect) = m.resolve_visual(&self.rows, &self.cols) else {
                removed.push(m);
                continue;
            };
            if rect.is_single_cell() || kept_rects.iter().any(|r| r.intersects(rect)) {
                removed.push(m);
                continue;
            }
            kept.push(m);
            kept_rects.push(rect);
        }
        self.merges = kept;
        if !removed.is_empty() {
            self.invalidate_active_merges_cache();
        }
        removed
    }

    /// Whether the filter of the sheet has a condition.
    pub fn is_filtering(&self) -> bool {
        self.auto_filter
            .as_ref()
            .is_some_and(|af| !af.column_filters.is_empty())
    }

    /// Invalidates the cached resolved active merges list.
    #[inline]
    fn invalidate_active_merges_cache(&mut self) {
        if let Ok(mut guard) = self.active_merges_cache.inner.write() {
            *guard = None;
        }
    }

    /// Returns all currently valid, non-overlapping merged regions with their visual rectangles,
    /// served from an interior-mutable cache validated against axis epochs and `self.merges`
    /// (`O(1)` when empty or cached, avoiding `O(M²)` pairwise checks on every 60 FPS frame).
    pub fn active_merges_shared(&self) -> Arc<[(MergedRegion, VisualRect)]> {
        if self.merges.is_empty() {
            return Arc::from([]);
        }
        let rows_epoch = self.rows.layout_epoch();
        let rows_len = self.rows.len();
        let cols_epoch = self.cols.layout_epoch();
        let cols_len = self.cols.len();

        if let Ok(guard) = self.active_merges_cache.inner.read() {
            if let Some(ref cached) = *guard {
                if cached.rows_epoch == rows_epoch
                    && cached.rows_len == rows_len
                    && cached.cols_epoch == cols_epoch
                    && cached.cols_len == cols_len
                    && cached.source_merges == self.merges
                {
                    return Arc::clone(&cached.active);
                }
            }
        }

        let mut out: Vec<(MergedRegion, VisualRect)> = Vec::with_capacity(self.merges.len());
        for &m in &self.merges {
            if let Some(rect) = m.resolve_visual(&self.rows, &self.cols) {
                if !rect.is_single_cell() && !out.iter().any(|(_, r)| r.intersects(rect)) {
                    out.push((m, rect));
                }
            }
        }
        let active: Arc<[(MergedRegion, VisualRect)]> = Arc::from(out);
        if let Ok(mut guard) = self.active_merges_cache.inner.write() {
            *guard = Some(Arc::new(ActiveMergesCache {
                rows_epoch,
                rows_len,
                cols_epoch,
                cols_len,
                source_merges: self.merges.clone(),
                active: Arc::clone(&active),
            }));
        }
        active
    }

    /// Returns all currently valid, non-overlapping merged regions with their visual rectangles.
    pub fn active_merges(&self) -> Vec<(MergedRegion, VisualRect)> {
        self.active_merges_shared().to_vec()
    }

    /// Registers a [`MergedRegion`] (canonicalizing top-left / bottom-right order and pruning any
    /// stale zombie merges) after verifying no overlap.
    pub fn add_merge(&mut self, region: MergedRegion) -> Result<MergedRegion, MergeError> {
        self.sanitize_merges();
        let rect = self.validate_merge(region)?;
        let normalized = MergedRegion {
            top_row: self.rows.id_at(rect.top_row).unwrap(),
            left_col: self.cols.id_at(rect.left_col).unwrap(),
            bottom_row: self.rows.id_at(rect.bottom_row).unwrap(),
            right_col: self.cols.id_at(rect.right_col).unwrap(),
        };
        self.merges.push(normalized);
        self.invalidate_active_merges_cache();
        Ok(normalized)
    }

    /// Finds the active [`MergedRegion`] (and its [`VisualRect`]) covering `(row, col)`, if any.
    pub fn merge_covering(&self, row: RowId, col: ColId) -> Option<(MergedRegion, VisualRect)> {
        if self.merges.is_empty() {
            return None;
        }
        let v_row = self.rows.index_of(row)?;
        let v_col = self.cols.index_of(col)?;
        for &(m, rect) in self.active_merges_shared().iter() {
            if rect.contains(v_row, v_col) {
                return Some((m, rect));
            }
        }
        None
    }

    /// Removes all merged regions intersecting `target_rect`, returning the removed regions.
    pub fn unmerge_intersecting(&mut self, target_rect: VisualRect) -> Vec<MergedRegion> {
        let mut removed = Vec::new();
        let rows = &self.rows;
        let cols = &self.cols;
        self.merges.retain(|m| {
            let overlaps = m
                .resolve_visual(rows, cols)
                .is_some_and(|r| r.intersects(target_rect));
            if overlaps {
                removed.push(*m);
                false
            } else {
                true
            }
        });
        if !removed.is_empty() {
            self.invalidate_active_merges_cache();
        }
        removed
    }

    /// Removes `row` from the worksheet, shrinking any [`MergedRegion`] whose boundary or interior
    /// contains `row` (e.g. a `3x3` merge loses its `top_row` and shrinks cleanly to `2x3`, or
    /// dissolves if reduced to `1x1`, leaving zero zombie entries in `self.merges`) and clearing `row`'s cell data.
    pub fn remove_row(&mut self, row: RowId) -> Option<u32> {
        let v_row = self.rows.index_of(row)?;
        let mut updated_merges = Vec::with_capacity(self.merges.len());

        for mut m in self.merges.drain(..) {
            let Some(rect) = m.resolve_visual(&self.rows, &self.cols) else {
                continue;
            };
            if v_row < rect.top_row || v_row > rect.bottom_row {
                if !rect.is_single_cell() {
                    updated_merges.push(m);
                }
                continue;
            }
            if rect.top_row == rect.bottom_row {
                // Single-row horizontal merge deleted completely with this row.
                continue;
            }
            if v_row == rect.top_row {
                let new_top_idx = rect.top_row + 1;
                if new_top_idx == rect.bottom_row && rect.left_col == rect.right_col {
                    // Shrunk to 1x1 -> dissolve merge.
                    continue;
                }
                if let Some(next_top_id) = self.rows.id_at(new_top_idx) {
                    m.top_row = next_top_id;
                    updated_merges.push(m);
                }
            } else if v_row == rect.bottom_row {
                let new_bot_idx = rect.bottom_row - 1;
                if rect.top_row == new_bot_idx && rect.left_col == rect.right_col {
                    // Shrunk to 1x1 -> dissolve merge.
                    continue;
                }
                if let Some(prev_bot_id) = self.rows.id_at(new_bot_idx) {
                    m.bottom_row = prev_bot_id;
                    updated_merges.push(m);
                }
            } else {
                // Interior row of a >= 3-row merge removed; top and bottom anchors remain valid.
                updated_merges.push(m);
            }
        }

        self.merges = updated_merges;
        self.invalidate_active_merges_cache();

        if !self.tables.is_empty() {
            let mut updated_tables = Vec::with_capacity(self.tables.len());
            for mut tbl in self.tables.drain(..) {
                match (
                    self.rows.index_of(tbl.range.start_row),
                    self.rows.index_of(tbl.range.end_row),
                ) {
                    (Some(r1), Some(r2)) => {
                        let (top, bot) = (r1.min(r2), r1.max(r2));
                        if v_row < top || v_row > bot {
                            updated_tables.push(tbl);
                        } else if top == bot {
                            // Last surviving row of the table was removed.
                        } else if v_row == top {
                            if tbl.header_row_count > 0 {
                                // Deleting the table header row detaches the table.
                            } else if let Some(next_id) = self.rows.id_at(top + 1) {
                                if tbl.range.start_row == row {
                                    tbl.range.start_row = next_id;
                                }
                                if tbl.range.end_row == row {
                                    tbl.range.end_row = next_id;
                                }
                                updated_tables.push(tbl);
                            }
                        } else if v_row == bot {
                            if let Some(prev_id) = self.rows.id_at(bot - 1) {
                                if tbl.range.start_row == row {
                                    tbl.range.start_row = prev_id;
                                }
                                if tbl.range.end_row == row {
                                    tbl.range.end_row = prev_id;
                                }
                                if tbl.totals_row_count > 0 {
                                    tbl.totals_row_count = 0;
                                }
                                updated_tables.push(tbl);
                            }
                        } else {
                            updated_tables.push(tbl);
                        }
                    }
                    _ => updated_tables.push(tbl),
                }
            }
            self.tables = updated_tables;
        }

        self.clear_row_data(row);
        self.page_setup.manual_row_breaks.retain(|&r| r != row);
        self.rows.remove_id(row)
    }

    /// Removes the row at `visual_row` (shrinking/dissolving affected merges) and returns its [`RowId`].
    pub fn remove_row_at(&mut self, visual_row: u32) -> Option<RowId> {
        let rid = self.rows.id_at(visual_row)?;
        self.remove_row(rid)?;
        Some(rid)
    }

    /// Removes `col` from the worksheet, shrinking any [`MergedRegion`] whose boundary or interior
    /// contains `col` (or dissolving it if reduced to `1x1`, leaving zero zombies) and clearing `col`'s cell data.
    pub fn remove_col(&mut self, col: ColId) -> Option<u32> {
        let v_col = self.cols.index_of(col)?;
        let mut updated_merges = Vec::with_capacity(self.merges.len());

        for mut m in self.merges.drain(..) {
            let Some(rect) = m.resolve_visual(&self.rows, &self.cols) else {
                continue;
            };
            if v_col < rect.left_col || v_col > rect.right_col {
                if !rect.is_single_cell() {
                    updated_merges.push(m);
                }
                continue;
            }
            if rect.left_col == rect.right_col {
                // Single-column vertical merge deleted completely with this column.
                continue;
            }
            if v_col == rect.left_col {
                let new_left_idx = rect.left_col + 1;
                if new_left_idx == rect.right_col && rect.top_row == rect.bottom_row {
                    continue;
                }
                if let Some(next_left_id) = self.cols.id_at(new_left_idx) {
                    m.left_col = next_left_id;
                    updated_merges.push(m);
                }
            } else if v_col == rect.right_col {
                let new_right_idx = rect.right_col - 1;
                if rect.left_col == new_right_idx && rect.top_row == rect.bottom_row {
                    continue;
                }
                if let Some(prev_right_id) = self.cols.id_at(new_right_idx) {
                    m.right_col = prev_right_id;
                    updated_merges.push(m);
                }
            } else {
                updated_merges.push(m);
            }
        }

        self.merges = updated_merges;
        self.invalidate_active_merges_cache();

        if !self.tables.is_empty() {
            let mut updated_tables = Vec::with_capacity(self.tables.len());
            for mut tbl in self.tables.drain(..) {
                tbl.columns.retain(|c| c.col != col);
                match (
                    self.cols.index_of(tbl.range.start_col),
                    self.cols.index_of(tbl.range.end_col),
                ) {
                    (Some(c1), Some(c2)) => {
                        let (left, right) = (c1.min(c2), c1.max(c2));
                        if v_col < left || v_col > right {
                            updated_tables.push(tbl);
                        } else if left == right {
                            // Last surviving column of the table was removed.
                        } else if v_col == left {
                            if let Some(next_id) = self.cols.id_at(left + 1) {
                                if tbl.range.start_col == col {
                                    tbl.range.start_col = next_id;
                                }
                                if tbl.range.end_col == col {
                                    tbl.range.end_col = next_id;
                                }
                                updated_tables.push(tbl);
                            }
                        } else if v_col == right {
                            if let Some(prev_id) = self.cols.id_at(right - 1) {
                                if tbl.range.start_col == col {
                                    tbl.range.start_col = prev_id;
                                }
                                if tbl.range.end_col == col {
                                    tbl.range.end_col = prev_id;
                                }
                                updated_tables.push(tbl);
                            }
                        } else {
                            updated_tables.push(tbl);
                        }
                    }
                    _ => updated_tables.push(tbl),
                }
            }
            self.tables = updated_tables;
        }

        self.clear_col_data(col);
        self.page_setup.manual_col_breaks.retain(|&c| c != col);
        self.cols.remove_id(col)
    }

    /// Removes the column at `visual_col` (shrinking/dissolving affected merges) and returns its [`ColId`].
    pub fn remove_col_at(&mut self, visual_col: u32) -> Option<ColId> {
        let cid = self.cols.id_at(visual_col)?;
        self.remove_col(cid)?;
        Some(cid)
    }

    /// Moves `row` to `target_visual_idx` ONLY if doing so does not tear, invert the anchor of,
    /// stretch, or overlap any active [`MergedRegion`].
    pub fn move_row(
        &mut self,
        row: RowId,
        target_visual_idx: u32,
    ) -> Result<bool, MergeError> {
        let Some(from) = self.rows.index_of(row) else {
            return Ok(false);
        };
        let to = target_visual_idx.min(self.rows.len().saturating_sub(1));
        if from == to {
            return Ok(true);
        }

        let mut projected: Vec<(usize, VisualRect)> = Vec::with_capacity(self.merges.len());
        for (idx, m) in self.merges.iter().enumerate() {
            let Some(rect) = m.resolve_visual(&self.rows, &self.cols) else {
                continue;
            };
            let new_top = map_moved_index(rect.top_row, from, to);
            let new_bot = map_moved_index(rect.bottom_row, from, to);
            if new_top > new_bot || (new_bot - new_top) != (rect.bottom_row - rect.top_row) {
                return Err(MergeError::BrokenByAxisMove {
                    existing_index: idx,
                });
            }
            let next_rect = VisualRect {
                top_row: new_top,
                left_col: rect.left_col,
                bottom_row: new_bot,
                right_col: rect.right_col,
            };
            if projected.iter().any(|&(_, prev)| prev.intersects(next_rect)) {
                return Err(MergeError::BrokenByAxisMove {
                    existing_index: idx,
                });
            }
            projected.push((idx, next_rect));
        }

        self.sanitize_merges();
        Ok(self.rows.move_id(row, to))
    }

    /// Moves `col` to `target_visual_idx` ONLY if doing so does not tear, invert the anchor of,
    /// stretch, or overlap any active [`MergedRegion`].
    pub fn move_col(
        &mut self,
        col: ColId,
        target_visual_idx: u32,
    ) -> Result<bool, MergeError> {
        let Some(from) = self.cols.index_of(col) else {
            return Ok(false);
        };
        let to = target_visual_idx.min(self.cols.len().saturating_sub(1));
        if from == to {
            return Ok(true);
        }

        let mut projected: Vec<(usize, VisualRect)> = Vec::with_capacity(self.merges.len());
        for (idx, m) in self.merges.iter().enumerate() {
            let Some(rect) = m.resolve_visual(&self.rows, &self.cols) else {
                continue;
            };
            let new_left = map_moved_index(rect.left_col, from, to);
            let new_right = map_moved_index(rect.right_col, from, to);
            if new_left > new_right || (new_right - new_left) != (rect.right_col - rect.left_col) {
                return Err(MergeError::BrokenByAxisMove {
                    existing_index: idx,
                });
            }
            let next_rect = VisualRect {
                top_row: rect.top_row,
                left_col: new_left,
                bottom_row: rect.bottom_row,
                right_col: new_right,
            };
            if projected.iter().any(|&(_, prev)| prev.intersects(next_rect)) {
                return Err(MergeError::BrokenByAxisMove {
                    existing_index: idx,
                });
            }
            projected.push((idx, next_rect));
        }

        self.sanitize_merges();
        Ok(self.cols.move_id(col, to))
    }

    /// Moves `row` to `target_visual_idx` (e.g. during remote CRDT replay), automatically dissolving
    /// only those merged regions that would otherwise be torn, inverted, or overlapped by the move.
    pub fn move_row_splitting_merges(&mut self, row: RowId, target_visual_idx: u32) -> bool {
        let Some(from) = self.rows.index_of(row) else {
            return false;
        };
        let to = target_visual_idx.min(self.rows.len().saturating_sub(1));
        if from == to {
            self.sanitize_merges();
            return true;
        }
        let rows = &self.rows;
        let cols = &self.cols;
        self.merges.retain(|m| {
            let Some(rect) = m.resolve_visual(rows, cols) else {
                return false;
            };
            let new_top = map_moved_index(rect.top_row, from, to);
            let new_bot = map_moved_index(rect.bottom_row, from, to);
            new_top <= new_bot && (new_bot - new_top) == (rect.bottom_row - rect.top_row)
        });
        let moved = self.rows.move_id(row, to);
        self.sanitize_merges();
        moved
    }

    /// Moves `col` to `target_visual_idx` (e.g. during remote CRDT replay), automatically dissolving
    /// only those merged regions that would otherwise be torn, inverted, or overlapped by the move.
    pub fn move_col_splitting_merges(&mut self, col: ColId, target_visual_idx: u32) -> bool {
        let Some(from) = self.cols.index_of(col) else {
            return false;
        };
        let to = target_visual_idx.min(self.cols.len().saturating_sub(1));
        if from == to {
            self.sanitize_merges();
            return true;
        }
        let rows = &self.rows;
        let cols = &self.cols;
        self.merges.retain(|m| {
            let Some(rect) = m.resolve_visual(rows, cols) else {
                return false;
            };
            let new_left = map_moved_index(rect.left_col, from, to);
            let new_right = map_moved_index(rect.right_col, from, to);
            new_left <= new_right && (new_right - new_left) == (rect.right_col - rect.left_col)
        });
        let moved = self.cols.move_id(col, to);
        self.sanitize_merges();
        moved
    }

    /// Returns `true` in `O(1)` if `row` currently exists on `self.rows` and holds any populated
    /// cell value, formula, non-default style, or rich attachment (`comment`, `hyperlink`, `checkbox`, `rich_text`).
    #[inline]
    pub fn has_row_data(&self, row: RowId) -> bool {
        self.rows.contains(row)
            && (self.row_slots.contains_key(&row) || self.extra_cols_by_row.contains_key(&row))
    }

    /// Total number of live rows on `self.rows` currently holding at least one populated cell or attachment
    /// (`O(populated_rows)` with zero heap allocations).
    pub fn populated_row_count(&self) -> usize {
        let mut count = self
            .row_slots
            .keys()
            .filter(|&&r| self.rows.contains(r))
            .count();
        for &r in self.extra_cols_by_row.keys() {
            if !self.row_slots.contains_key(&r) && self.rows.contains(r) {
                count += 1;
            }
        }
        count
    }

    /// Returns all live rows that hold stored cell data, extras, or custom row metrics, sorted by
    /// ascending visual row index (`O(pop log pop)` on sparse sheets instead of scanning `1,048,576`
    /// empty rows).
    pub fn populated_or_custom_metric_rows(&self) -> Vec<(u32, RowId)> {
        let approx_pop = self
            .row_slots
            .len()
            .saturating_add(self.extra_cols_by_row.len())
            .saturating_add(self.rows.custom_metric_count());
        if approx_pop.saturating_mul(4) >= self.rows.len() as usize {
            let mut out = Vec::with_capacity(approx_pop.min(self.rows.len() as usize));
            for (v_row, rid) in self.rows.iter() {
                let m = self.rows.metric_of(rid);
                let has_metric = m.explicitly_sized || m.hidden || m.outline_level > 0;
                if has_metric
                    || self.row_slots.contains_key(&rid)
                    || self.extra_cols_by_row.contains_key(&rid)
                {
                    out.push((v_row, rid));
                }
            }
            return out;
        }
        let mut out: Vec<(u32, RowId)> = Vec::with_capacity(approx_pop);
        for &rid in self.row_slots.keys() {
            if let Some(vr) = self.rows.index_of(rid) {
                out.push((vr, rid));
            }
        }
        for &rid in self.extra_cols_by_row.keys() {
            if !self.row_slots.contains_key(&rid) {
                if let Some(vr) = self.rows.index_of(rid) {
                    out.push((vr, rid));
                }
            }
        }
        if self.rows.custom_metric_count() > 0 {
            for rid in self.rows.custom_metric_ids() {
                if self.row_slots.contains_key(&rid) || self.extra_cols_by_row.contains_key(&rid) {
                    continue;
                }
                if let Some(vr) = self.rows.index_of(rid) {
                    let m = self.rows.metric_of(rid);
                    if m.explicitly_sized || m.hidden || m.outline_level > 0 {
                        out.push((vr, rid));
                    }
                }
            }
        }
        out.sort_unstable_by_key(|&(vr, _)| vr);
        out
    }

    /// Anchors `rect` on the rows and columns that are there now. A rectangle that reaches the last
    /// row or column Excel allows stays open-ended.
    pub fn stable_range(&self, rect: VisualRect) -> Option<StableRange> {
        let whole_cols = rect.bottom_row == EXCEL_MAX_ROWS - 1;
        let whole_rows = rect.right_col == EXCEL_MAX_COLS - 1;
        Some(StableRange {
            start_row: match rect.top_row {
                0 if whole_cols => RowId::FIRST,
                top => self.rows.id_at(top)?,
            },
            start_col: match rect.left_col {
                0 if whole_rows => ColId::FIRST,
                left => self.cols.id_at(left)?,
            },
            end_row: if whole_cols { RowId::LAST } else { self.rows.id_at(rect.bottom_row)? },
            end_col: if whole_rows { ColId::LAST } else { self.cols.id_at(rect.right_col)? },
        })
    }

    /// Visits every populated cell inside `rect` in ascending visual `(visual_row, visual_col)` order
    /// (zero heap allocations when `<= 64` populated rows or dense linear scans; `O(pop log pop)` sparse
    /// fast-path on mega-ranges like `SUM(A:A)` across `1,048,576` rows so empty rows are skipped).
    #[inline]
    pub fn for_each_cell_in_visual_rect<F>(&self, rect: VisualRect, mut f: F)
    where
        F: FnMut(u32, u32, RowId, ColId, CellView),
    {
        self.for_each_cell_in_visual_rect_dyn(rect, &mut f);
    }

    #[inline(never)]
    fn for_each_cell_in_visual_rect_dyn(
        &self,
        rect: VisualRect,
        f: &mut dyn FnMut(u32, u32, RowId, ColId, CellView),
    ) {
        if self.rows.is_empty() || self.cols.is_empty() {
            return;
        }
        if rect.top_row > rect.bottom_row || rect.left_col > rect.right_col {
            return;
        }
        if rect.top_row >= self.rows.len() || rect.left_col >= self.cols.len() {
            return;
        }
        let pop_upper = self
            .row_slots
            .len()
            .saturating_add(self.extra_cols_by_row.len());
        if pop_upper == 0 {
            return;
        }

        let r_start = rect.top_row;
        let r_end = rect.bottom_row.min(self.rows.len() - 1);
        let c_start = rect.left_col;
        let c_end = rect.right_col.min(self.cols.len() - 1);
        let row_span = (r_end - r_start + 1) as usize;

        // Zero-allocation stack fast-path when scanning huge row ranges (e.g. `SUM(A:A)`) with few populated rows.
        if pop_upper <= 64 && row_span > pop_upper.saturating_mul(4).max(64) {
            let mut hit_rows = [(0u32, RowId::INVALID); 64];
            let mut hit_len = 0usize;
            for &rid in self.row_slots.keys() {
                if let Some(vr) = self.rows.index_of(rid) {
                    if vr >= r_start && vr <= r_end {
                        hit_rows[hit_len] = (vr, rid);
                        hit_len += 1;
                    }
                }
            }
            for &rid in self.extra_cols_by_row.keys() {
                if !self.row_slots.contains_key(&rid) {
                    if let Some(vr) = self.rows.index_of(rid) {
                        if vr >= r_start && vr <= r_end {
                            hit_rows[hit_len] = (vr, rid);
                            hit_len += 1;
                        }
                    }
                }
            }
            hit_rows[..hit_len].sort_unstable_by_key(|&(vr, _)| vr);
            for &(vr, rid) in &hit_rows[..hit_len] {
                self.emit_row_cells_in_col_window(vr, rid, c_start, c_end, f);
            }
            return;
        }

        // Sparse mega-range fast-path (`O(pop log pop)` instead of `O(row_span)` HashMap probes,
        // e.g. `SUM(A:A)` across `1,048,576` rows with hundreds or thousands of populated rows).
        if pop_upper > 64 && row_span > pop_upper.saturating_mul(8) {
            let mut hit_rows: Vec<(u32, RowId)> = Vec::with_capacity(pop_upper);
            for &rid in self.row_slots.keys() {
                if let Some(vr) = self.rows.index_of(rid) {
                    if vr >= r_start && vr <= r_end {
                        hit_rows.push((vr, rid));
                    }
                }
            }
            for &rid in self.extra_cols_by_row.keys() {
                if !self.row_slots.contains_key(&rid) {
                    if let Some(vr) = self.rows.index_of(rid) {
                        if vr >= r_start && vr <= r_end {
                            hit_rows.push((vr, rid));
                        }
                    }
                }
            }
            hit_rows.sort_unstable_by_key(|&(vr, _)| vr);
            for (vr, rid) in hit_rows {
                self.emit_row_cells_in_col_window(vr, rid, c_start, c_end, f);
            }
            return;
        }

        let row_slice = self.rows.as_slice();
        for v_row in r_start..=r_end {
            let rid = row_slice[v_row as usize];
            if !self.row_slots.contains_key(&rid) && !self.extra_cols_by_row.contains_key(&rid) {
                continue;
            }
            self.emit_row_cells_in_col_window(v_row, rid, c_start, c_end, f);
        }
    }

    fn emit_row_cells_in_col_window(
        &self,
        v_row: u32,
        rid: RowId,
        c_start: u32,
        c_end: u32,
        f: &mut dyn FnMut(u32, u32, RowId, ColId, CellView),
    ) {
        let row_has_extras = self.extra_cols_by_row.contains_key(&rid);
        let col_span = (c_end - c_start + 1) as usize;
        let col_slice = self.cols.as_slice();

        match self.row_storage(rid) {
            None | Some(RowStorage::Empty) => {
                if !row_has_extras {
                    return;
                }
                for v_col in c_start..=c_end {
                    let cid = col_slice[v_col as usize];
                    if self.extras.contains_key(&(rid, cid)) {
                        f(
                            v_row,
                            v_col,
                            rid,
                            cid,
                            CellView {
                                value: CellValue::Empty,
                                formula: None,
                                style: StyleId::DEFAULT,
                                has_extra: true,
                            },
                        );
                    }
                }
            }
            Some(RowStorage::DenseNumeric(dense)) => {
                if !row_has_extras && dense.cols_epoch == self.cols.layout_epoch() {
                    let d_start = dense.start_visual_col;
                    let d_end_excl = d_start.saturating_add(dense.len() as u32);
                    let ov_start = c_start.max(d_start);
                    let ov_end_excl = c_end.saturating_add(1).min(d_end_excl);
                    if ov_start >= ov_end_excl {
                        return;
                    }
                    for v_col in ov_start..ov_end_excl {
                        let off = (v_col - d_start) as usize;
                        if dense.is_valid_at(off) {
                            let cid = dense.col_ids[off];
                            f(
                                v_row,
                                v_col,
                                rid,
                                cid,
                                CellView {
                                    value: CellValue::Number(dense.values[off]),
                                    formula: None,
                                    style: dense.style_at_valid(off),
                                    has_extra: false,
                                },
                            );
                        }
                    }
                    return;
                }

                if !row_has_extras && dense.len() <= 32 && col_span > dense.len().saturating_mul(4)
                {
                    let mut hits = [(0u32, 0usize); 32];
                    let mut hlen = 0usize;
                    for (off, &cid) in dense.col_ids.iter().enumerate() {
                        if dense.is_valid_at(off) {
                            if let Some(vc) = self.cols.index_of(cid) {
                                if vc >= c_start && vc <= c_end {
                                    hits[hlen] = (vc, off);
                                    hlen += 1;
                                }
                            }
                        }
                    }
                    hits[..hlen].sort_unstable_by_key(|&(vc, _)| vc);
                    for &(vc, off) in &hits[..hlen] {
                        f(
                            v_row,
                            vc,
                            rid,
                            dense.col_ids[off],
                            CellView {
                                value: CellValue::Number(dense.values[off]),
                                formula: None,
                                style: dense.style_at_valid(off),
                                has_extra: false,
                            },
                        );
                    }
                    return;
                }

                for v_col in c_start..=c_end {
                    let cid = col_slice[v_col as usize];
                    let num_style_opt = dense.get_number_and_style(cid, &self.cols);
                    let has_extra = row_has_extras && self.extras.contains_key(&(rid, cid));
                    if let Some((n, style)) = num_style_opt {
                        f(
                            v_row,
                            v_col,
                            rid,
                            cid,
                            CellView {
                                value: CellValue::Number(n),
                                formula: None,
                                style,
                                has_extra,
                            },
                        );
                    } else if has_extra {
                        f(
                            v_row,
                            v_col,
                            rid,
                            cid,
                            CellView {
                                value: CellValue::Empty,
                                formula: None,
                                style: StyleId::DEFAULT,
                                has_extra: true,
                            },
                        );
                    }
                }
            }
            Some(RowStorage::Sparse(sparse)) => {
                if !row_has_extras
                    && sparse.cells.len() <= 32
                    && col_span > sparse.cells.len().saturating_mul(4)
                {
                    let mut hits = [(0u32, 0usize); 32];
                    let mut hlen = 0usize;
                    for (c_idx, &(cid, _)) in sparse.cells.iter().enumerate() {
                        if let Some(vc) = self.cols.index_of(cid) {
                            if vc >= c_start && vc <= c_end {
                                hits[hlen] = (vc, c_idx);
                                hlen += 1;
                            }
                        }
                    }
                    hits[..hlen].sort_unstable_by_key(|&(vc, _)| vc);
                    for &(vc, c_idx) in &hits[..hlen] {
                        let (cid, ref cell) = sparse.cells[c_idx];
                        f(
                            v_row,
                            vc,
                            rid,
                            cid,
                            CellView {
                                value: cell.value.clone(),
                                formula: cell.formula(),
                                style: cell.style,
                                has_extra: false,
                            },
                        );
                    }
                    return;
                }

                for v_col in c_start..=c_end {
                    let cid = col_slice[v_col as usize];
                    let has_extra = row_has_extras && self.extras.contains_key(&(rid, cid));
                    if let Some(cell) = sparse.get(cid) {
                        f(
                            v_row,
                            v_col,
                            rid,
                            cid,
                            CellView {
                                value: cell.value.clone(),
                                formula: cell.formula(),
                                style: cell.style,
                                has_extra,
                            },
                        );
                    } else if has_extra {
                        f(
                            v_row,
                            v_col,
                            rid,
                            cid,
                            CellView {
                                value: CellValue::Empty,
                                formula: None,
                                style: StyleId::DEFAULT,
                                has_extra: true,
                            },
                        );
                    }
                }
            }
        }
    }

    /// Visits every populated cell stored directly in `row`'s `DenseNumericRow` or `SparseRow`
    /// without allocating or touching other rows (does not include extras-only empty cells).
    pub fn for_each_stored_cell_in_row<F>(&self, row: RowId, mut f: F)
    where
        F: FnMut(u32, ColId, CellView),
    {
        let row_has_extras = !self.extras.is_empty() && self.extra_cols_by_row.contains_key(&row);
        match self.row_storage(row) {
            None | Some(RowStorage::Empty) => {}
            Some(RowStorage::DenseNumeric(dense)) => {
                for (i, &cid) in dense.col_ids().iter().enumerate() {
                    if dense.is_valid_at(i) {
                        if let Some(v_col) = self.cols.index_of(cid) {
                            f(
                                v_col,
                                cid,
                                CellView {
                                    value: CellValue::Number(dense.values()[i]),
                                    formula: None,
                                    style: dense.style_at_valid(i),
                                    has_extra: row_has_extras
                                        && self.extras.contains_key(&(row, cid)),
                                },
                            );
                        }
                    }
                }
            }
            Some(RowStorage::Sparse(sparse)) => {
                for &(cid, ref cell) in &sparse.cells {
                    if let Some(v_col) = self.cols.index_of(cid) {
                        f(
                            v_col,
                            cid,
                            CellView {
                                value: cell.value.clone(),
                                formula: cell.formula(),
                                style: cell.style,
                                has_extra: row_has_extras
                                    && self.extras.contains_key(&(row, cid)),
                            },
                        );
                    }
                }
            }
        }
    }

    /// Visits every live cell that carries an entry in `extras` (`comment`, `hyperlink`, `rich_text`,
    /// or `checkbox`) without any stored value/formula/style in `row_storage`.
    pub fn for_each_extras_only_cell<F>(&self, mut f: F)
    where
        F: FnMut(u32, u32, RowId, ColId),
    {
        if self.extras.is_empty() {
            return;
        }
        let mut extras_only: Vec<(u32, u32, RowId, ColId)> = Vec::new();
        for &(rid, cid) in self.extras.keys() {
            let Some(v_row) = self.rows.index_of(rid) else {
                continue;
            };
            let Some(v_col) = self.cols.index_of(cid) else {
                continue;
            };
            let already_included = match self.row_storage(rid) {
                None | Some(RowStorage::Empty) => false,
                Some(RowStorage::DenseNumeric(d)) => d.get_number(cid, &self.cols).is_some(),
                Some(RowStorage::Sparse(s)) => s.get(cid).is_some(),
            };
            if !already_included {
                extras_only.push((v_row, v_col, rid, cid));
            }
        }
        if extras_only.len() > 1 {
            extras_only.sort_unstable_by_key(|&(vr, vc, _, _)| (vr, vc));
        }
        for (vr, vc, rid, cid) in extras_only {
            f(vr, vc, rid, cid);
        }
    }

    /// Visits every live cell holding non-default data (`value`, `formula`, `style`, or `extra`)
    /// with zero intermediate `Vec` allocation on dense sheets and `O(pop log pop)` on sparse sheets.
    #[inline]
    pub fn for_each_populated_cell<F>(&self, mut f: F)
    where
        F: FnMut(u32, u32, RowId, ColId, CellView),
    {
        self.for_each_populated_cell_dyn(&mut f);
    }

    #[inline(never)]
    fn for_each_populated_cell_dyn(&self, f: &mut dyn FnMut(u32, u32, RowId, ColId, CellView)) {
        let emit_row = |v_row: u32,
                        rid: RowId,
                        f: &mut dyn FnMut(u32, u32, RowId, ColId, CellView)| {
            let row_has_extras =
                !self.extras.is_empty() && self.extra_cols_by_row.contains_key(&rid);
            match self.row_storage(rid) {
                None | Some(RowStorage::Empty) => {}
                Some(RowStorage::DenseNumeric(dense)) => {
                    for (i, &cid) in dense.col_ids().iter().enumerate() {
                        if dense.is_valid_at(i) {
                            if let Some(v_col) = self.cols.index_of(cid) {
                                f(
                                    v_row,
                                    v_col,
                                    rid,
                                    cid,
                                    CellView {
                                        value: CellValue::Number(dense.values()[i]),
                                        formula: None,
                                        style: dense.style_at_valid(i),
                                        has_extra: row_has_extras
                                            && self.extras.contains_key(&(rid, cid)),
                                    },
                                );
                            }
                        }
                    }
                }
                Some(RowStorage::Sparse(sparse)) => {
                    for &(cid, ref cell) in &sparse.cells {
                        if let Some(v_col) = self.cols.index_of(cid) {
                            f(
                                v_row,
                                v_col,
                                rid,
                                cid,
                                CellView {
                                    value: cell.value.clone(),
                                    formula: cell.formula(),
                                    style: cell.style,
                                    has_extra: row_has_extras
                                        && self.extras.contains_key(&(rid, cid)),
                                },
                            );
                        }
                    }
                }
            }
        };

        if self.row_slots.len().saturating_mul(4) < self.rows.len() as usize {
            let mut live_rows: Vec<(u32, RowId)> = Vec::with_capacity(self.row_slots.len());
            for &rid in self.row_slots.keys() {
                if let Some(v_row) = self.rows.index_of(rid) {
                    live_rows.push((v_row, rid));
                }
            }
            live_rows.sort_unstable_by_key(|&(vr, _)| vr);
            for (v_row, rid) in live_rows {
                emit_row(v_row, rid, f);
            }
        } else {
            for (v_row, rid) in self.rows.iter() {
                emit_row(v_row, rid, f);
            }
        }
        // Include cells that only carry extras (comment/hyperlink/checkbox) without value/style/formula,
        // sorted by visual `(row, col)` so iteration order is 100% deterministic across processes.
        if !self.extras.is_empty() {
            let mut extras_only: Vec<(u32, u32, RowId, ColId)> = Vec::new();
            for &(rid, cid) in self.extras.keys() {
                let Some(v_row) = self.rows.index_of(rid) else {
                    continue;
                };
                let Some(v_col) = self.cols.index_of(cid) else {
                    continue;
                };
                let already_included = match self.row_storage(rid) {
                    None | Some(RowStorage::Empty) => false,
                    Some(RowStorage::DenseNumeric(d)) => d.get_number(cid, &self.cols).is_some(),
                    Some(RowStorage::Sparse(s)) => s.get(cid).is_some(),
                };
                if !already_included {
                    extras_only.push((v_row, v_col, rid, cid));
                }
            }
            if extras_only.len() > 1 {
                extras_only.sort_unstable_by_key(|&(vr, vc, _, _)| (vr, vc));
            }
            for (v_row, v_col, rid, cid) in extras_only {
                f(
                    v_row,
                    v_col,
                    rid,
                    cid,
                    CellView {
                        value: CellValue::Empty,
                        formula: None,
                        style: StyleId::DEFAULT,
                        has_extra: true,
                    },
                );
            }
        }
    }

    /// Iterates over all live cells holding non-default data (`value`, `formula`, `style`, or `extra`)
    /// in visual `(row_idx, col_idx)` order.
    pub fn iter_populated_cells(&self) -> Vec<(u32, u32, RowId, ColId, CellView)> {
        let mut out = Vec::new();
        self.for_each_populated_cell(|vr, vc, rid, cid, view| {
            out.push((vr, vc, rid, cid, view));
        });
        out.sort_unstable_by_key(|&(vr, vc, _, _, _)| (vr, vc));
        out
    }

    /// Computes the bounding [`VisualRect`] of all populated cells and valid merged regions on this sheet.
    pub fn used_visual_bounds(&self) -> Option<VisualRect> {
        let mut min_r = u32::MAX;
        let mut min_c = u32::MAX;
        let mut max_r = 0u32;
        let mut max_c = 0u32;
        let mut any = false;

        let mut visit_row = |v_row: u32, rid: RowId| match self.row_storage(rid) {
            None | Some(RowStorage::Empty) => {}
            Some(RowStorage::DenseNumeric(dense)) => {
                if dense.cols_epoch == self.cols.layout_epoch() && !dense.is_empty() {
                    // O(words) first/last valid bit scan when cols_epoch matches!
                    let mut first_off = None;
                    let mut last_off = None;
                    for (w_idx, &word) in dense.valid_bits.iter().enumerate() {
                        if word != 0 {
                            let lo = w_idx * 64 + word.trailing_zeros() as usize;
                            let hi = w_idx * 64 + (63 - word.leading_zeros() as usize);
                            if first_off.is_none() {
                                first_off = Some(lo);
                            }
                            last_off = Some(hi);
                        }
                    }
                    if let (Some(lo), Some(hi)) = (first_off, last_off) {
                        let c_lo = dense.start_visual_col + lo as u32;
                        let c_hi = dense.start_visual_col + hi as u32;
                        min_r = min_r.min(v_row);
                        max_r = max_r.max(v_row);
                        min_c = min_c.min(c_lo);
                        max_c = max_c.max(c_hi);
                        any = true;
                    }
                } else {
                    for (i, &cid) in dense.col_ids().iter().enumerate() {
                        if dense.is_valid_at(i) {
                            if let Some(v_col) = self.cols.index_of(cid) {
                                min_r = min_r.min(v_row);
                                max_r = max_r.max(v_row);
                                min_c = min_c.min(v_col);
                                max_c = max_c.max(v_col);
                                any = true;
                            }
                        }
                    }
                }
            }
            Some(RowStorage::Sparse(sparse)) => {
                for &(cid, _) in &sparse.cells {
                    if let Some(v_col) = self.cols.index_of(cid) {
                        min_r = min_r.min(v_row);
                        max_r = max_r.max(v_row);
                        min_c = min_c.min(v_col);
                        max_c = max_c.max(v_col);
                        any = true;
                    }
                }
            }
        };

        if self.row_slots.len().saturating_mul(4) < self.rows.len() as usize {
            for &rid in self.row_slots.keys() {
                if let Some(v_row) = self.rows.index_of(rid) {
                    visit_row(v_row, rid);
                }
            }
        } else {
            for (v_row, rid) in self.rows.iter() {
                visit_row(v_row, rid);
            }
        }

        for &(rid, cid) in self.extras.keys() {
            if let (Some(vr), Some(vc)) = (self.rows.index_of(rid), self.cols.index_of(cid)) {
                min_r = min_r.min(vr);
                max_r = max_r.max(vr);
                min_c = min_c.min(vc);
                max_c = max_c.max(vc);
                any = true;
            }
        }

        if !self.merges.is_empty() {
            for &(_, rect) in self.active_merges_shared().iter() {
                min_r = min_r.min(rect.top_row);
                max_r = max_r.max(rect.bottom_row);
                min_c = min_c.min(rect.left_col);
                max_c = max_c.max(rect.right_col);
                any = true;
            }
        }

        if any {
            Some(VisualRect {
                top_row: min_r,
                left_col: min_c,
                bottom_row: max_r,
                right_col: max_c,
            })
        } else {
            None
        }
    }
}

#[inline]
const fn map_moved_index(idx: u32, from: u32, to: u32) -> u32 {
    if idx == from {
        to
    } else if from < to && idx > from && idx <= to {
        idx - 1
    } else if to < from && idx >= to && idx < from {
        idx + 1
    } else {
        idx
    }
}

#[cfg(test)]
mod bulk_load_cells_tests {
    use super::*;
    use crate::{CellError, StringId};

    #[test]
    fn try_bulk_load_row_cells_monotonic_out_of_order_duplicates_and_bounds() {
        let mut sheet = SheetStore::new(SheetId(0), "BulkTest");
        sheet.ensure_grid_size(3, 5).expect("grid size");
        let r0 = sheet.rows.id_at(0).expect("row 0");
        let r1 = sheet.rows.id_at(1).expect("row 1");

        let mut row0 = vec![
            (0, CellValue::Text(StringId(1)), None, StyleId(2)),
            (1, CellValue::Empty, None, StyleId::DEFAULT),
            (2, CellValue::Number(f64::NAN), None, StyleId::DEFAULT),
            (4, CellValue::Bool(true), Some(FormulaId(7)), StyleId(1)),
        ];
        sheet.try_bulk_load_row_cells(r0, &mut row0).expect("bulk row0");
        assert_eq!(sheet.get_value_at(0, 0), CellValue::Text(StringId(1)));
        assert_eq!(
            sheet.get_style(r0, sheet.cols.id_at(0).expect("c0")),
            StyleId(2)
        );
        assert_eq!(sheet.get_value_at(0, 1), CellValue::Empty);
        assert_eq!(sheet.get_value_at(0, 2), CellValue::Error(CellError::Num));
        assert_eq!(sheet.get_value_at(0, 4), CellValue::Bool(true));
        assert_eq!(
            sheet.get_formula(r0, sheet.cols.id_at(4).expect("c4")),
            Some(FormulaId(7))
        );

        let mut row1 = vec![
            (3, CellValue::Number(10.0), None, StyleId::DEFAULT),
            (1, CellValue::Number(20.0), None, StyleId::DEFAULT),
            (3, CellValue::Number(99.0), None, StyleId(3)),
            (1, CellValue::Empty, None, StyleId::DEFAULT),
        ];
        sheet.try_bulk_load_row_cells(r1, &mut row1).expect("bulk row1");
        assert_eq!(sheet.get_value_at(1, 1), CellValue::Empty);
        assert_eq!(sheet.get_value_at(1, 3), CellValue::Number(99.0));
        assert_eq!(
            sheet.get_style(r1, sheet.cols.id_at(3).expect("c3")),
            StyleId(3)
        );

        let epoch_before = sheet.formula_clear_epoch();
        let mut empty_row = Vec::new();
        sheet
            .try_bulk_load_row_cells(r0, &mut empty_row)
            .expect("clear r0");
        assert!(sheet.formula_clear_epoch() > epoch_before);
        assert_eq!(sheet.get_value_at(0, 4), CellValue::Empty);

        let mut oob = vec![(EXCEL_MAX_COLS, CellValue::Number(1.0), None, StyleId::DEFAULT)];
        let err = sheet.try_bulk_load_row_cells(r1, &mut oob).unwrap_err();
        assert!(matches!(err, GridBoundsError::ColOutOfBounds { .. }));
    }
}
