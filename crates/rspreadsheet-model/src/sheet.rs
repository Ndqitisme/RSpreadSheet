//! Chunked sparse worksheet storage (`64` rows/chunk) with a **Dense Numeric Row** fast-path
//! (`Vec<f64>` + 64-bit validity bitmask) for high-density numeric tables.

use std::collections::HashSet;
use std::fmt;
use std::sync::{Arc, RwLock};

use crate::compact_sort::CompactSort;
use crate::axis::{
    surviving_span, AxisError, AxisIndex, IndexRun, DEFAULT_COL_WIDTH_PX, DEFAULT_ROW_HEIGHT_PX,
};
use crate::drawing::SheetDrawing;
use crate::features::{
    AutoFilterState, CellComment, ConditionalFormatRule, DataBarExt, DataValidationRule,
    Hyperlink, MergeError, MergedRegion, PageSetup, RuleId, TableDef,
};
use crate::hash::CoordHashMap;
use crate::ids::{
    ColId, FormulaId, RowId, SheetId, StableAxisId, StableRange, StringId, StyleId, VisualRect,
    EXCEL_MAX_COLS, EXCEL_MAX_ROWS,
};
use crate::style::RichTextRun;
use crate::value::{CellError, CellValue};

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

/// Finds `col` in a row whose column ids do not count up by one. `visual_start` is the position of
/// the first of them while the columns are still laid out as when the row was packed.
fn scattered_offset_of(
    col_ids: &[ColId],
    sorted: bool,
    visual_start: Option<u32>,
    col: ColId,
    cols: &AxisIndex<ColId>,
) -> Option<usize> {
    if let Some(start) = visual_start {
        let rel = cols.index_of(col)?.checked_sub(start)? as usize;
        (col_ids.get(rel) == Some(&col)).then_some(rel)
    } else if sorted {
        col_ids.binary_search(&col).ok()
    } else {
        col_ids.iter().position(|&c| c == col)
    }
}

/// Sets the entry of `offset` in a list sorted by offset.
fn put_at<T: Copy>(list: &mut Box<[(u32, T)]>, offset: usize, item: T) {
    let key = offset as u32;
    match list.binary_search_by_key(&key, |&(at, _)| at) {
        Ok(idx) => list[idx].1 = item,
        Err(idx) => {
            let mut vec = std::mem::take(list).into_vec();
            vec.insert(idx, (key, item));
            *list = vec.into_boxed_slice();
        }
    }
}

/// Removes the entry of `offset`, if there is one, from a list sorted by offset.
fn remove_at<T: Copy>(list: &mut Box<[(u32, T)]>, offset: usize) -> bool {
    let Ok(idx) = list.binary_search_by_key(&(offset as u32), |&(at, _)| at) else {
        return false;
    };
    let mut vec = std::mem::take(list).into_vec();
    vec.remove(idx);
    *list = vec.into_boxed_slice();
    true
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
    pub fn start_visual_col(&self) -> u32 {
        self.start_visual_col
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
        if style == self.default_style {
            self.remove_style_override_at(offset);
        } else {
            put_at(&mut self.other_styles, offset, style);
        }
    }

    fn remove_style_override_at(&mut self, offset: usize) {
        remove_at(&mut self.other_styles, offset);
    }

    #[inline]
    fn offset_of(&self, col: ColId, cols: &AxisIndex<ColId>) -> Option<usize> {
        if let Some(base) = self.contiguous_base {
            let rel = usize::try_from(col.0.checked_sub(base)?).ok()?;
            return (rel < self.col_ids.len()).then_some(rel);
        }
        let visual_start = (self.cols_epoch == cols.layout_epoch()).then_some(self.start_visual_col);
        scattered_offset_of(&self.col_ids, self.col_ids_sorted, visual_start, col, cols)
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
        cells.compact_sort_by_key(|(cid, _)| *cid);
        SparseRow { cells }
    }
}

/// Legacy uncompressed slot tag constants for [`SheetStore::try_bulk_load_row_mixed_raw`].
pub const DENSE_MIXED_TAG_ABSENT: u8 = 0;
pub const DENSE_MIXED_TAG_EMPTY: u8 = 1;
pub const DENSE_MIXED_TAG_NUMBER: u8 = 2;
pub const DENSE_MIXED_TAG_BOOL: u8 = 3;
pub const DENSE_MIXED_TAG_TEXT: u8 = 4;
pub const DENSE_MIXED_TAG_ERROR: u8 = 5;

/// Packed 32-bit word layout constants for [`DenseMixedRow`] (`3-bit tag | 29-bit payload`).
pub const DENSE_MIXED_WORD_TAG_SHIFT: u32 = 29;
pub const DENSE_MIXED_WORD_PAYLOAD_MASK: u32 = (1u32 << DENSE_MIXED_WORD_TAG_SHIFT) - 1;
pub const DENSE_MIXED_PACKED_ABSENT: u32 = 0;
pub const DENSE_MIXED_PACKED_EMPTY: u32 = 1;
pub const DENSE_MIXED_PACKED_BOOL: u32 = 2;
pub const DENSE_MIXED_PACKED_ERROR: u32 = 3;
pub const DENSE_MIXED_PACKED_TEXT: u32 = 4;
pub const DENSE_MIXED_PACKED_INLINE_INT: u32 = 5;
pub const DENSE_MIXED_PACKED_SCALED_100: u32 = 6;
pub const DENSE_MIXED_PACKED_FLOAT_POOL: u32 = 7;

const DENSE_MIXED_WORD_ABSENT: u32 = 0;
const DENSE_MIXED_WORD_EMPTY: u32 = DENSE_MIXED_PACKED_EMPTY << DENSE_MIXED_WORD_TAG_SHIFT;
const I29_MIN: i64 = -(1i64 << 28);
const I29_MAX: i64 = (1i64 << 28) - 1;

#[inline]
const fn packed_word_tag(word: u32) -> u32 {
    word >> DENSE_MIXED_WORD_TAG_SHIFT
}

#[inline]
const fn packed_word_payload(word: u32) -> u32 {
    word & DENSE_MIXED_WORD_PAYLOAD_MASK
}

#[inline]
const fn make_packed_word(tag: u32, payload: u32) -> u32 {
    (tag << DENSE_MIXED_WORD_TAG_SHIFT) | (payload & DENSE_MIXED_WORD_PAYLOAD_MASK)
}

#[inline]
const fn pack_i29(val: i32) -> u32 {
    (val as u32) & DENSE_MIXED_WORD_PAYLOAD_MASK
}

#[inline]
const fn unpack_i29(payload: u32) -> i32 {
    ((payload << 3) as i32) >> 3
}

#[inline]
fn try_pack_inline_number(raw_n: f64) -> Option<u32> {
    let n = if raw_n == 0.0 { 0.0 } else { raw_n };
    if (I29_MIN as f64..=I29_MAX as f64).contains(&n) {
        let i = n as i32;
        if (i as f64).to_bits() == n.to_bits() {
            return Some(make_packed_word(DENSE_MIXED_PACKED_INLINE_INT, pack_i29(i)));
        }
        let scaled = (n * 100.0).round();
        if (I29_MIN as f64..=I29_MAX as f64).contains(&scaled) {
            let s = scaled as i32;
            if (f64::from(s) / 100.0).to_bits() == n.to_bits() {
                return Some(make_packed_word(DENSE_MIXED_PACKED_SCALED_100, pack_i29(s)));
            }
        }
    }
    None
}

#[inline]
fn try_pack_mixed_value(
    value: &CellValue,
    floats: &mut Vec<f64>,
    reuse_float_slot: Option<usize>,
) -> Result<u32, ()> {
    match *value {
        CellValue::Empty => Ok(DENSE_MIXED_WORD_EMPTY),
        CellValue::Bool(b) => Ok(make_packed_word(DENSE_MIXED_PACKED_BOOL, u32::from(b))),
        CellValue::Error(err) => Ok(make_packed_word(
            DENSE_MIXED_PACKED_ERROR,
            u32::from(err.code()),
        )),
        CellValue::Text(sid) => {
            if sid.0 > DENSE_MIXED_WORD_PAYLOAD_MASK {
                return Err(());
            }
            Ok(make_packed_word(DENSE_MIXED_PACKED_TEXT, sid.0))
        }
        CellValue::Number(raw_n) => {
            let n = if raw_n == 0.0 { 0.0 } else { raw_n };
            if let Some(word) = try_pack_inline_number(n) {
                return Ok(word);
            }
            if let Some(slot) = reuse_float_slot {
                if slot < floats.len() {
                    floats[slot] = n;
                    return Ok(make_packed_word(DENSE_MIXED_PACKED_FLOAT_POOL, slot as u32));
                }
            }
            let idx = floats.len();
            if idx > DENSE_MIXED_WORD_PAYLOAD_MASK as usize {
                return Err(());
            }
            floats.push(n);
            Ok(make_packed_word(DENSE_MIXED_PACKED_FLOAT_POOL, idx as u32))
        }
    }
}

#[inline]
fn decode_packed_word(word: u32, floats: &[f64]) -> CellValue {
    match packed_word_tag(word) {
        DENSE_MIXED_PACKED_BOOL => CellValue::Bool(packed_word_payload(word) != 0),
        DENSE_MIXED_PACKED_ERROR => CellValue::Error(
            CellError::from_code(packed_word_payload(word) as u8).unwrap_or(CellError::Value),
        ),
        DENSE_MIXED_PACKED_TEXT => CellValue::Text(StringId(packed_word_payload(word))),
        DENSE_MIXED_PACKED_INLINE_INT => {
            CellValue::Number(f64::from(unpack_i29(packed_word_payload(word))))
        }
        DENSE_MIXED_PACKED_SCALED_100 => {
            CellValue::Number(f64::from(unpack_i29(packed_word_payload(word))) / 100.0)
        }
        DENSE_MIXED_PACKED_FLOAT_POOL => {
            let idx = packed_word_payload(word) as usize;
            CellValue::Number(floats.get(idx).copied().unwrap_or(0.0))
        }
        _ => CellValue::Empty,
    }
}

/// Contiguous mixed-type row storage (`4 B` tagged `u32` word per slot + compact overflow
/// `Box<[f64]>` float pool + shared `Arc<[ColId]>` + Boyer-Moore majority [`StyleId`] + sorted
/// style exceptions + sorted sparse formula slice).
///
/// Packs text (`StringId`), booleans, errors, empty cells, 29-bit signed integers
/// (`-268,435,456..=268,435,455`), and 2-decimal currency values (`±2,684,354.55`) inline at
/// **4 bytes/slot** (vs `32 B/cell` in `SparseRow` and `9 B/slot` in the legacy tag+u64 layout),
/// while storing arbitrary non-inline `f64` values out-of-line in `floats`.
#[derive(Clone, Debug)]
pub struct DenseMixedRow {
    start_visual_col: u32,
    cols_epoch: u64,
    col_ids: Arc<[ColId]>,
    col_ids_sorted: bool,
    contiguous_base: Option<u64>,
    words: Box<[u32]>,
    floats: Box<[f64]>,
    populated_count: u32,
    default_style: StyleId,
    other_styles: Box<[(u32, StyleId)]>,
    formulas: Box<[(u32, FormulaId)]>,
}

impl PartialEq for DenseMixedRow {
    fn eq(&self, other: &Self) -> bool {
        if self.start_visual_col != other.start_visual_col
            || self.cols_epoch != other.cols_epoch
            || self.col_ids != other.col_ids
            || self.populated_count != other.populated_count
            || self.default_style != other.default_style
            || self.other_styles != other.other_styles
            || self.formulas != other.formulas
            || self.words.len() != other.words.len()
        {
            return false;
        }
        for i in 0..self.words.len() {
            let wa = self.words[i];
            let wb = other.words[i];
            let ta = packed_word_tag(wa);
            let tb = packed_word_tag(wb);
            if (ta == DENSE_MIXED_PACKED_ABSENT) != (tb == DENSE_MIXED_PACKED_ABSENT) {
                return false;
            }
            if wa == wb && ta != DENSE_MIXED_PACKED_FLOAT_POOL {
                continue;
            }
            if decode_packed_word(wa, &self.floats) != decode_packed_word(wb, &other.floats) {
                return false;
            }
        }
        true
    }
}

impl DenseMixedRow {
    #[allow(clippy::too_many_arguments)]
    fn from_packed_parts(
        start_visual_col: u32,
        cols_epoch: u64,
        col_ids: Arc<[ColId]>,
        words: Box<[u32]>,
        floats: Box<[f64]>,
        default_style: StyleId,
        other_styles: Box<[(u32, StyleId)]>,
        formulas: Box<[(u32, FormulaId)]>,
    ) -> Self {
        debug_assert_eq!(col_ids.len(), words.len());
        let col_ids_sorted = col_ids.windows(2).all(|w| w[0] < w[1]);
        let contiguous_base = DenseNumericRow::detect_contiguous_base(&col_ids);
        let populated_count = words
            .iter()
            .filter(|&&w| packed_word_tag(w) != DENSE_MIXED_PACKED_ABSENT)
            .count() as u32;
        Self {
            start_visual_col,
            cols_epoch,
            col_ids,
            col_ids_sorted,
            contiguous_base,
            words,
            floats,
            populated_count,
            default_style,
            other_styles,
            formulas,
        }
    }

    #[inline]
    pub fn start_visual_col(&self) -> u32 {
        self.start_visual_col
    }

    #[inline]
    pub fn len(&self) -> usize {
        self.words.len()
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.populated_count == 0
    }

    #[inline]
    pub fn populated_count(&self) -> u32 {
        self.populated_count
    }

    #[inline]
    pub fn col_ids(&self) -> &[ColId] {
        &self.col_ids
    }

    /// Packed 32-bit slot words (`3-bit tag | 29-bit payload`).
    #[inline]
    pub fn words(&self) -> &[u32] {
        &self.words
    }

    /// Overflow `f64` pool referenced by [`DENSE_MIXED_PACKED_FLOAT_POOL`] words.
    #[inline]
    pub fn floats(&self) -> &[f64] {
        &self.floats
    }

    #[inline]
    pub fn default_style(&self) -> StyleId {
        self.default_style
    }

    #[inline]
    pub fn other_styles(&self) -> &[(u32, StyleId)] {
        &self.other_styles
    }

    #[inline]
    pub fn formulas(&self) -> &[(u32, FormulaId)] {
        &self.formulas
    }

    #[inline]
    pub fn contiguous_base(&self) -> Option<u64> {
        self.contiguous_base
    }

    /// Estimated per-row heap allocation in bytes (excluding the shared `Arc<[ColId]>`).
    #[inline]
    pub fn heap_bytes_estimate(&self) -> usize {
        self.words.len() * std::mem::size_of::<u32>()
            + self.floats.len() * std::mem::size_of::<f64>()
            + self.other_styles.len() * std::mem::size_of::<(u32, StyleId)>()
            + self.formulas.len() * std::mem::size_of::<(u32, FormulaId)>()
    }

    #[inline]
    pub fn is_present_at(&self, offset: usize) -> bool {
        offset < self.words.len()
            && packed_word_tag(self.words[offset]) != DENSE_MIXED_PACKED_ABSENT
    }

    #[inline]
    pub fn value_at(&self, offset: usize) -> CellValue {
        if offset >= self.words.len() {
            return CellValue::Empty;
        }
        decode_packed_word(self.words[offset], &self.floats)
    }

    #[inline]
    fn style_at_present(&self, offset: usize) -> StyleId {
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

    #[inline]
    pub fn style_at(&self, offset: usize) -> StyleId {
        if !self.is_present_at(offset) {
            return StyleId::DEFAULT;
        }
        self.style_at_present(offset)
    }

    #[inline]
    pub fn formula_at(&self, offset: usize) -> Option<FormulaId> {
        if self.formulas.is_empty() {
            return None;
        }
        match self
            .formulas
            .binary_search_by_key(&(offset as u32), |&(at, _)| at)
        {
            Ok(idx) => Some(self.formulas[idx].1),
            Err(_) => None,
        }
    }

    fn set_style_override_at(&mut self, offset: usize, style: StyleId) {
        if style == self.default_style {
            self.remove_style_override_at(offset);
        } else {
            put_at(&mut self.other_styles, offset, style);
        }
    }

    fn remove_style_override_at(&mut self, offset: usize) {
        remove_at(&mut self.other_styles, offset);
    }

    fn set_formula_at(&mut self, offset: usize, fid: FormulaId) {
        assert!(fid.0 != NO_FORMULA_RAW, "FormulaId(u32::MAX) is reserved");
        put_at(&mut self.formulas, offset, fid);
    }

    fn remove_formula_at(&mut self, offset: usize) -> bool {
        remove_at(&mut self.formulas, offset)
    }

    #[inline]
    fn cleanup_if_trivially_empty(&mut self, offset: usize) {
        if packed_word_tag(self.words[offset]) == DENSE_MIXED_PACKED_EMPTY
            && self.style_at_present(offset).is_default()
            && self.formula_at(offset).is_none()
        {
            self.words[offset] = DENSE_MIXED_WORD_ABSENT;
            self.populated_count -= 1;
            self.remove_style_override_at(offset);
        }
    }

    /// Rebuilds `self.floats` keeping only slots still referenced by `DENSE_MIXED_PACKED_FLOAT_POOL`
    /// words and remaps their 29-bit indices, guaranteeing `self.floats.len() <= self.words.len()`.
    fn compact_floats(&mut self) {
        let mut compacted = Vec::new();
        for w in &mut self.words {
            if packed_word_tag(*w) == DENSE_MIXED_PACKED_FLOAT_POOL {
                let old_idx = packed_word_payload(*w) as usize;
                let new_idx = compacted.len() as u32;
                compacted.push(self.floats[old_idx]);
                *w = make_packed_word(DENSE_MIXED_PACKED_FLOAT_POOL, new_idx);
            }
        }
        self.floats = compacted.into_boxed_slice();
    }

    fn write_word_value_in_place(&mut self, off: usize, value: &CellValue) -> Result<(), ()> {
        let old_word = self.words[off];
        let reuse_float_slot = (packed_word_tag(old_word) == DENSE_MIXED_PACKED_FLOAT_POOL)
            .then_some(packed_word_payload(old_word) as usize);
        match *value {
            CellValue::Empty => {
                self.words[off] = DENSE_MIXED_WORD_EMPTY;
                Ok(())
            }
            CellValue::Bool(b) => {
                self.words[off] = make_packed_word(DENSE_MIXED_PACKED_BOOL, u32::from(b));
                Ok(())
            }
            CellValue::Error(err) => {
                self.words[off] =
                    make_packed_word(DENSE_MIXED_PACKED_ERROR, u32::from(err.code()));
                Ok(())
            }
            CellValue::Text(sid) => {
                if sid.0 > DENSE_MIXED_WORD_PAYLOAD_MASK {
                    return Err(());
                }
                self.words[off] = make_packed_word(DENSE_MIXED_PACKED_TEXT, sid.0);
                Ok(())
            }
            CellValue::Number(raw_n) => {
                let n = if raw_n == 0.0 { 0.0 } else { raw_n };
                if let Some(word) = try_pack_inline_number(n) {
                    self.words[off] = word;
                    return Ok(());
                }
                if let Some(slot) = reuse_float_slot {
                    if slot < self.floats.len() {
                        self.floats[slot] = n;
                        self.words[off] =
                            make_packed_word(DENSE_MIXED_PACKED_FLOAT_POOL, slot as u32);
                        return Ok(());
                    }
                }
                if self.floats.len() >= self.words.len() {
                    self.compact_floats();
                }
                let idx = self.floats.len();
                if idx > DENSE_MIXED_WORD_PAYLOAD_MASK as usize {
                    return Err(());
                }
                let mut vec = std::mem::take(&mut self.floats).into_vec();
                vec.push(n);
                self.floats = vec.into_boxed_slice();
                self.words[off] = make_packed_word(DENSE_MIXED_PACKED_FLOAT_POOL, idx as u32);
                Ok(())
            }
        }
    }

    #[inline]
    fn offset_of(&self, col: ColId, cols: &AxisIndex<ColId>) -> Option<usize> {
        if let Some(base) = self.contiguous_base {
            let rel = usize::try_from(col.0.checked_sub(base)?).ok()?;
            return (rel < self.col_ids.len()).then_some(rel);
        }
        let visual_start = (self.cols_epoch == cols.layout_epoch()).then_some(self.start_visual_col);
        scattered_offset_of(&self.col_ids, self.col_ids_sorted, visual_start, col, cols)
    }

    #[inline]
    fn get_value(&self, col: ColId, cols: &AxisIndex<ColId>) -> CellValue {
        let Some(off) = self.offset_of(col, cols) else {
            return CellValue::Empty;
        };
        self.value_at(off)
    }

    #[inline]
    fn get_formula(&self, col: ColId, cols: &AxisIndex<ColId>) -> Option<FormulaId> {
        if self.formulas.is_empty() {
            return None;
        }
        let off = self.offset_of(col, cols)?;
        self.formula_at(off)
    }

    #[inline]
    fn get_style(&self, col: ColId, cols: &AxisIndex<ColId>) -> StyleId {
        let Some(off) = self.offset_of(col, cols) else {
            return StyleId::DEFAULT;
        };
        self.style_at(off)
    }

    #[inline]
    fn get_cell_tuple(
        &self,
        col: ColId,
        cols: &AxisIndex<ColId>,
    ) -> Option<(CellValue, Option<FormulaId>, StyleId)> {
        let off = self.offset_of(col, cols)?;
        if !self.is_present_at(off) {
            return None;
        }
        Some((
            self.value_at(off),
            self.formula_at(off),
            self.style_at_present(off),
        ))
    }

    fn try_set_value_in_place(
        &mut self,
        col: ColId,
        cols: &AxisIndex<ColId>,
        value: CellValue,
    ) -> Result<(), ()> {
        let Some(off) = self.offset_of(col, cols) else {
            return if value.is_empty() { Ok(()) } else { Err(()) };
        };
        let was_absent = packed_word_tag(self.words[off]) == DENSE_MIXED_PACKED_ABSENT;
        if value.is_empty() {
            if was_absent {
                return Ok(());
            }
            self.words[off] = DENSE_MIXED_WORD_EMPTY;
            self.cleanup_if_trivially_empty(off);
            return Ok(());
        }
        self.write_word_value_in_place(off, &value)?;
        if was_absent {
            self.populated_count += 1;
            if !self.default_style.is_default() {
                self.set_style_override_at(off, StyleId::DEFAULT);
            }
        }
        Ok(())
    }

    fn try_set_style_in_place(
        &mut self,
        col: ColId,
        cols: &AxisIndex<ColId>,
        style: StyleId,
    ) -> Result<(), ()> {
        let Some(off) = self.offset_of(col, cols) else {
            return if style.is_default() { Ok(()) } else { Err(()) };
        };
        let was_absent = packed_word_tag(self.words[off]) == DENSE_MIXED_PACKED_ABSENT;
        if was_absent {
            if style.is_default() {
                return Ok(());
            }
            self.words[off] = DENSE_MIXED_WORD_EMPTY;
            self.populated_count += 1;
            self.set_style_override_at(off, style);
            return Ok(());
        }
        self.set_style_override_at(off, style);
        self.cleanup_if_trivially_empty(off);
        Ok(())
    }

    fn try_set_formula_in_place(
        &mut self,
        col: ColId,
        cols: &AxisIndex<ColId>,
        formula: Option<FormulaId>,
    ) -> Result<bool, ()> {
        let Some(off) = self.offset_of(col, cols) else {
            return if formula.is_none() {
                Ok(false)
            } else {
                Err(())
            };
        };
        let prev = self.formula_at(off);
        let cleared_existing = prev.is_some() && prev != formula;
        let was_absent = packed_word_tag(self.words[off]) == DENSE_MIXED_PACKED_ABSENT;
        match formula {
            Some(fid) => {
                if was_absent {
                    self.words[off] = DENSE_MIXED_WORD_EMPTY;
                    self.populated_count += 1;
                    if !self.default_style.is_default() {
                        self.set_style_override_at(off, StyleId::DEFAULT);
                    }
                }
                self.set_formula_at(off, fid);
            }
            None => {
                if !was_absent {
                    self.remove_formula_at(off);
                    self.cleanup_if_trivially_empty(off);
                }
            }
        }
        Ok(cleared_existing)
    }

    fn try_set_cell_in_place(
        &mut self,
        col: ColId,
        cols: &AxisIndex<ColId>,
        value: CellValue,
        formula: Option<FormulaId>,
        style: StyleId,
    ) -> Result<bool, ()> {
        let Some(off) = self.offset_of(col, cols) else {
            return if value.is_empty() && formula.is_none() && style.is_default() {
                Ok(false)
            } else {
                Err(())
            };
        };
        let prev_f = self.formula_at(off);
        let cleared_existing = prev_f.is_some() && prev_f != formula;
        let was_absent = packed_word_tag(self.words[off]) == DENSE_MIXED_PACKED_ABSENT;
        if value.is_empty() && formula.is_none() && style.is_default() {
            if !was_absent {
                self.words[off] = DENSE_MIXED_WORD_ABSENT;
                self.populated_count -= 1;
                self.remove_style_override_at(off);
                self.remove_formula_at(off);
            }
            return Ok(cleared_existing);
        }
        self.write_word_value_in_place(off, &value)?;
        if was_absent {
            self.populated_count += 1;
        }
        self.set_style_override_at(off, style);
        match formula {
            Some(fid) => self.set_formula_at(off, fid),
            None => {
                self.remove_formula_at(off);
            }
        }
        Ok(cleared_existing)
    }

    fn clear_cell_in_place(&mut self, col: ColId, cols: &AxisIndex<ColId>) -> bool {
        let Some(off) = self.offset_of(col, cols) else {
            return false;
        };
        if packed_word_tag(self.words[off]) == DENSE_MIXED_PACKED_ABSENT {
            return false;
        }
        let had_formula = self.remove_formula_at(off);
        self.words[off] = DENSE_MIXED_WORD_ABSENT;
        self.populated_count -= 1;
        self.remove_style_override_at(off);
        had_formula
    }

    fn to_sparse(&self) -> SparseRow {
        let mut cells = Vec::with_capacity(self.populated_count as usize);
        for (i, &col_id) in self.col_ids.iter().enumerate() {
            if self.is_present_at(i) {
                cells.push((
                    col_id,
                    CompactCell::new(
                        self.value_at(i),
                        self.formula_at(i),
                        self.style_at_present(i),
                    ),
                ));
            }
        }
        cells.compact_sort_by_key(|(cid, _)| *cid);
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
    DenseMixed(DenseMixedRow),
    Sparse(SparseRow),
}

impl RowStorage {
    #[inline]
    fn is_empty(&self) -> bool {
        match self {
            Self::Empty => true,
            Self::DenseNumeric(d) => d.is_empty(),
            Self::DenseMixed(m) => m.is_empty(),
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

/// The last cells that lost their formula, one per step of `epoch`.
#[derive(Clone, Debug)]
struct FormulaClears {
    epoch: u64,
    cells: Vec<(RowId, ColId)>,
}

impl Default for FormulaClears {
    fn default() -> Self {
        Self {
            epoch: 1,
            cells: Vec::new(),
        }
    }
}

impl FormulaClears {
    /// Past this many, looking at every formula of the sheet costs about as much.
    const MAX_CELLS: usize = 4096;

    fn note_cell(&mut self, row: RowId, col: ColId) {
        if self.cells.len() == Self::MAX_CELLS {
            self.cells.clear();
        }
        self.cells.push((row, col));
        self.epoch = self.epoch.wrapping_add(1);
    }

    fn note_rows(&mut self) {
        self.cells.clear();
        self.epoch = self.epoch.wrapping_add(1);
    }
}

/// Cached resolved active merges validated against axis epochs and `merges_epoch`.
#[derive(Clone, Debug)]
struct ActiveMergesCache {
    rows_epoch: u64,
    rows_len: u32,
    cols_epoch: u64,
    cols_len: u32,
    merges_epoch: u64,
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

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
struct UsedBoundsCache {
    rows_layout_epoch: u64,
    cols_layout_epoch: u64,
    merges_epoch: u64,
    bounds: Option<VisualRect>,
}

#[derive(Default)]
struct UsedBoundsCacheSlot {
    inner: RwLock<Option<UsedBoundsCache>>,
}

impl Clone for UsedBoundsCacheSlot {
    fn clone(&self) -> Self {
        let snap = self.inner.read().ok().and_then(|g| *g);
        Self {
            inner: RwLock::new(snap),
        }
    }
}

impl fmt::Debug for UsedBoundsCacheSlot {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str("UsedBoundsCacheSlot")
    }
}

#[inline]
fn read_cell_view(
    storage: Option<&RowStorage>,
    col: ColId,
    cols: &AxisIndex<ColId>,
    has_extra: bool,
) -> CellView {
    let cell = match storage {
        None | Some(RowStorage::Empty) => None,
        Some(RowStorage::DenseNumeric(dense)) => dense
            .get_number_and_style(col, cols)
            .map(|(n, style)| (CellValue::Number(n), None, style)),
        Some(RowStorage::DenseMixed(mixed)) => mixed.get_cell_tuple(col, cols),
        Some(RowStorage::Sparse(sparse)) => {
            sparse.get(col).map(|c| (c.value.clone(), c.formula(), c.style))
        }
    };
    let (value, formula, style) = cell.unwrap_or((CellValue::Empty, None, StyleId::DEFAULT));
    CellView {
        value,
        formula,
        style,
        has_extra,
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
        read_cell_view(self.storage, col, self.cols, has_extra)
    }

    /// Reads the scalar [`CellValue`] for `col` on this row without re-probing `row_slots`.
    #[inline]
    pub fn get_value(&self, col: ColId) -> CellValue {
        match self.storage {
            None | Some(RowStorage::Empty) => CellValue::Empty,
            Some(RowStorage::DenseNumeric(dense)) => dense
                .get_number(col, self.cols)
                .map_or(CellValue::Empty, CellValue::Number),
            Some(RowStorage::DenseMixed(mixed)) => mixed.get_value(col, self.cols),
            Some(RowStorage::Sparse(sparse)) => sparse
                .get(col)
                .map_or(CellValue::Empty, |c| c.value.clone()),
        }
    }

    /// Reads the optional [`FormulaId`] for `col` on this row.
    #[inline]
    pub fn get_formula(&self, col: ColId) -> Option<FormulaId> {
        match self.storage {
            Some(RowStorage::DenseMixed(mixed)) => mixed.get_formula(col, self.cols),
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
    merges: Vec<MergedRegion>,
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
    used_bounds_cache: UsedBoundsCacheSlot,
    merges_epoch: u64,
    formula_clears: FormulaClears,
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
            used_bounds_cache: UsedBoundsCacheSlot::default(),
            merges_epoch: 1,
            formula_clears: FormulaClears::default(),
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
        self.invalidate_used_bounds_cache();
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
            cells.compact_sort_by_key(|(cid, _)| *cid);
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
        self.invalidate_used_bounds_cache();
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
            cells.compact_sort_by_key(|(cid, _)| *cid);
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
        self.invalidate_used_bounds_cache();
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
            cells.compact_sort_by_key(|(cid, _)| *cid);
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
        self.invalidate_used_bounds_cache();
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
            cells.compact_sort_by_key(|(cid, _)| *cid);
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
        self.invalidate_used_bounds_cache();
        let mut max_col_plus_one: u32 = 0;
        let mut min_populated_col: u32 = u32::MAX;
        let mut max_populated_col: u32 = 0;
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
                min_populated_col = min_populated_col.min(*v_col);
                max_populated_col = max_populated_col.max(*v_col);
            }
        }

        let had_formula = match self.row_storage(row) {
            Some(RowStorage::Sparse(sp)) => sp.cells.iter().any(|(_, c)| c.formula().is_some()),
            Some(RowStorage::DenseMixed(m)) => !m.formulas.is_empty(),
            _ => false,
        };

        if cells.is_empty() || (strictly_monotonic_cols && non_empty_count == 0) {
            self.release_row_slot(row);
            if had_formula {
                self.formula_clears.note_rows();
            }
            return Ok(());
        }

        self.cols.try_ensure_len(max_col_plus_one)?;

        let dense_span = if non_empty_count > 0 && min_populated_col <= max_populated_col {
            (max_populated_col - min_populated_col + 1) as usize
        } else {
            0
        };
        let all_packable_strings = cells.iter().all(|(_, value, _, _)| match value {
            CellValue::Text(sid) => sid.0 <= DENSE_MIXED_WORD_PAYLOAD_MASK,
            _ => true,
        });
        let qualify_dense_mixed = all_packable_strings
            && non_empty_count >= 4
            && dense_span > 0
            && dense_span <= EXCEL_MAX_COLS as usize
            && non_empty_count.saturating_mul(32) > dense_span.saturating_mul(5).saturating_add(64);

        if qualify_dense_mixed {
            let start_visual_col = min_populated_col;
            let col_ids = self.shared_col_span(start_visual_col, dense_span)?;
            let epoch = self.cols.layout_epoch();
            let mut words = vec![DENSE_MIXED_WORD_ABSENT; dense_span].into_boxed_slice();
            let mut floats: Vec<f64> = Vec::new();
            let mut slot_styles = vec![StyleId::DEFAULT; dense_span];
            let mut formula_map: Vec<(u32, FormulaId)> = Vec::new();
            let mut has_duplicate_formula_cols = false;

            for (v_col, value, formula, style) in cells.iter_mut() {
                if *v_col < start_visual_col {
                    continue;
                }
                let off = (*v_col - start_visual_col) as usize;
                if off >= dense_span {
                    continue;
                }
                let norm_val = std::mem::take(value).normalized();
                if norm_val.is_empty() && formula.is_none() && style.is_default() {
                    if packed_word_tag(words[off]) != DENSE_MIXED_PACKED_ABSENT {
                        words[off] = DENSE_MIXED_WORD_ABSENT;
                        slot_styles[off] = StyleId::DEFAULT;
                        if !formula_map.is_empty() {
                            has_duplicate_formula_cols = true;
                            formula_map.retain(|&(at, _)| at != off as u32);
                        }
                    }
                    continue;
                }
                let prev_word = words[off];
                let prev_present = packed_word_tag(prev_word) != DENSE_MIXED_PACKED_ABSENT;
                let reuse_slot = (packed_word_tag(prev_word) == DENSE_MIXED_PACKED_FLOAT_POOL)
                    .then_some(packed_word_payload(prev_word) as usize);
                let packed = try_pack_mixed_value(&norm_val, &mut floats, reuse_slot)
                    .expect("all_packable_strings verified and row width <= EXCEL_MAX_COLS");
                words[off] = packed;
                slot_styles[off] = *style;
                if let Some(fid) = *formula {
                    assert!(fid.0 != NO_FORMULA_RAW, "FormulaId(u32::MAX) is reserved");
                    if prev_present && !formula_map.is_empty() {
                        has_duplicate_formula_cols = true;
                        formula_map.retain(|&(at, _)| at != off as u32);
                    }
                    formula_map.push((off as u32, fid));
                } else if prev_present && !formula_map.is_empty() {
                    has_duplicate_formula_cols = true;
                    formula_map.retain(|&(at, _)| at != off as u32);
                }
            }

            let populated = words
                .iter()
                .filter(|&&w| packed_word_tag(w) != DENSE_MIXED_PACKED_ABSENT)
                .count();
            if floats.len() > words.len() {
                let mut compacted = Vec::with_capacity(words.len());
                for w in &mut words {
                    if packed_word_tag(*w) == DENSE_MIXED_PACKED_FLOAT_POOL {
                        let old_idx = packed_word_payload(*w) as usize;
                        let new_idx = compacted.len() as u32;
                        compacted.push(floats[old_idx]);
                        *w = make_packed_word(DENSE_MIXED_PACKED_FLOAT_POOL, new_idx);
                    }
                }
                floats = compacted;
            }
            if had_formula {
                self.formula_clears.note_rows();
            }
            if populated == 0 {
                self.release_row_slot(row);
                return Ok(());
            }

            let default_style = boyer_moore_majority_style(words.iter().enumerate().filter_map(
                |(i, &w)| {
                    (packed_word_tag(w) != DENSE_MIXED_PACKED_ABSENT).then_some(slot_styles[i])
                },
            ));
            let other_styles: Box<[(u32, StyleId)]> = words
                .iter()
                .enumerate()
                .filter_map(|(i, &w)| {
                    if packed_word_tag(w) != DENSE_MIXED_PACKED_ABSENT
                        && slot_styles[i] != default_style
                    {
                        Some((i as u32, slot_styles[i]))
                    } else {
                        None
                    }
                })
                .collect::<Vec<_>>()
                .into_boxed_slice();

            if !strictly_monotonic_cols || has_duplicate_formula_cols {
                formula_map.compact_sort_by_key(|&(at, _)| at);
            }
            let formulas = formula_map.into_boxed_slice();
            let mixed = DenseMixedRow::from_packed_parts(
                start_visual_col,
                epoch,
                col_ids,
                words,
                floats.into_boxed_slice(),
                default_style,
                other_styles,
                formulas,
            );
            self.write_row_storage(row, RowStorage::DenseMixed(mixed));
            return Ok(());
        }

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
            sparse_cells.compact_sort_by_key(|(cid, _)| *cid);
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
            self.formula_clears.note_rows();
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

    /// Returns `true` if `row` is currently stored using the [`DenseMixedRow`] representation.
    #[inline]
    pub fn is_row_dense_mixed(&self, row: RowId) -> bool {
        matches!(self.row_storage(row), Some(RowStorage::DenseMixed(_)))
    }

    /// Direct zero-copy access to `row`'s [`DenseMixedRow`] if stored in dense mixed mode.
    #[inline]
    pub fn dense_mixed_row(&self, row: RowId) -> Option<&DenseMixedRow> {
        match self.row_storage(row) {
            Some(RowStorage::DenseMixed(m)) => Some(m),
            _ => None,
        }
    }

    /// Direct zero-copy access to `row`'s sparse `(ColId, CompactCell)` slice if stored sparsely.
    #[inline]
    pub fn sparse_row_cells(&self, row: RowId) -> Option<&[(ColId, CompactCell)]> {
        match self.row_storage(row) {
            Some(RowStorage::Sparse(s)) => Some(&s.cells),
            _ => None,
        }
    }

    /// Iterates over all [`RowId`]s that currently hold cell storage (in arbitrary order).
    #[inline]
    pub fn iter_stored_row_ids(&self) -> impl Iterator<Item = RowId> + '_ {
        self.row_slots.keys().copied()
    }

    /// Number of rows currently holding cell storage.
    #[inline]
    pub fn stored_row_count(&self) -> usize {
        self.row_slots.len()
    }

    /// Direct raw-slice loader for [`DenseNumericRow`] (used by fast binary codecs such as `RSWB`).
    ///
    /// Defensively normalizes `-0.0 -> 0.0`, converts any non-finite (`NaN`/`±Inf`) valid numbers
    /// to `#NUM!` via sparse fallback, and sanitizes `other_styles` offsets to stay in-bounds and
    /// strictly sorted so `binary_search` invariants always hold.
    #[allow(clippy::too_many_arguments)]
    pub fn try_bulk_load_row_numeric_raw(
        &mut self,
        row: RowId,
        start_visual_col: u32,
        mut values: Vec<f64>,
        valid_bits: Vec<u64>,
        default_style: StyleId,
        other_styles: Box<[(u32, StyleId)]>,
    ) -> Result<(), GridBoundsError> {
        self.invalidate_used_bounds_cache();
        let len = values.len();
        if len == 0 {
            self.release_row_slot(row);
            return Ok(());
        }
        let col_ids = self.shared_col_span(start_visual_col, len)?;
        let epoch = self.cols.layout_epoch();
        let col_ids_sorted = col_ids.windows(2).all(|w| w[0] < w[1]);
        let contiguous_base = DenseNumericRow::detect_contiguous_base(&col_ids);
        let expected_words = len.div_ceil(64);
        let mut bits = valid_bits;
        bits.resize(expected_words, 0);
        let rem = len % 64;
        if rem != 0 {
            if let Some(last) = bits.last_mut() {
                *last &= (1u64 << rem) - 1;
            }
        }

        // Sanitize other_styles: keep in-bounds valid offsets, strictly ascending.
        let other_styles_ok = other_styles.iter().enumerate().all(|(idx, &(off, _))| {
            let o = off as usize;
            o < len
                && (bits[o / 64] & (1u64 << (o % 64))) != 0
                && (idx == 0 || other_styles[idx - 1].0 < off)
        });
        let clean_other_styles = if other_styles_ok {
            other_styles
        } else {
            let mut v: Vec<(u32, StyleId)> = other_styles
                .into_vec()
                .into_iter()
                .filter(|&(off, _)| {
                    let o = off as usize;
                    o < len && (bits[o / 64] & (1u64 << (o % 64))) != 0
                })
                .collect();
            v.compact_sort_by_key(|&(off, _)| off);
            v.dedup_by(|a, b| {
                if a.0 == b.0 {
                    b.1 = a.1;
                    true
                } else {
                    false
                }
            });
            v.into_boxed_slice()
        };

        let mut any_non_finite = false;
        for (i, val) in values.iter_mut().enumerate() {
            if (bits[i / 64] & (1u64 << (i % 64))) != 0 {
                if !val.is_finite() {
                    any_non_finite = true;
                } else if *val == 0.0 {
                    *val = 0.0;
                }
            } else {
                *val = 0.0;
            }
        }

        let valid_count: u32 = bits.iter().map(|w| w.count_ones()).sum();
        if valid_count == 0 {
            self.release_row_slot(row);
            return Ok(());
        }
        if any_non_finite {
            let mut cells = Vec::with_capacity(valid_count as usize);
            for (i, (&cid, &v)) in col_ids.iter().zip(values.iter()).enumerate() {
                if (bits[i / 64] & (1u64 << (i % 64))) != 0 {
                    let st = clean_other_styles
                        .binary_search_by_key(&(i as u32), |&(at, _)| at)
                        .map_or(default_style, |idx| clean_other_styles[idx].1);
                    cells.push((cid, CompactCell::new(CellValue::from_f64(v), None, st)));
                }
            }
            cells.compact_sort_by_key(|(cid, _)| *cid);
            self.write_row_storage(row, RowStorage::Sparse(SparseRow { cells }));
            return Ok(());
        }

        let dense = DenseNumericRow {
            start_visual_col,
            cols_epoch: epoch,
            col_ids,
            col_ids_sorted,
            contiguous_base,
            values,
            valid_bits: bits,
            valid_count,
            default_style,
            other_styles: clean_other_styles,
        };
        self.write_row_storage(row, RowStorage::DenseNumeric(dense));
        Ok(())
    }

    /// Direct packed 32-bit word loader for [`DenseMixedRow`] (zero-repack fast path for `RSWB`).
    ///
    /// Defensively sanitizes packed word tags (`0..=7`), bounds-checks [`DENSE_MIXED_PACKED_FLOAT_POOL`]
    /// indices, converts non-finite `floats` (`NaN`/`±Inf`) to `#NUM!` and `-0.0` to `0.0`, rejects
    /// reserved `FormulaId(u32::MAX)`, and guarantees `other_styles` and `formulas` are in-bounds
    /// and strictly ascending by offset.
    #[allow(clippy::too_many_arguments)]
    pub fn try_bulk_load_row_mixed_packed(
        &mut self,
        row: RowId,
        start_visual_col: u32,
        mut words: Box<[u32]>,
        mut floats: Box<[f64]>,
        default_style: StyleId,
        other_styles: Box<[(u32, StyleId)]>,
        formulas: Box<[(u32, FormulaId)]>,
    ) -> Result<(), GridBoundsError> {
        self.invalidate_used_bounds_cache();
        let len = words.len();
        if len == 0 {
            self.release_row_slot(row);
            return Ok(());
        }
        let col_ids = self.shared_col_span(start_visual_col, len)?;
        let epoch = self.cols.layout_epoch();

        for f in floats.iter_mut() {
            if *f == 0.0 {
                *f = 0.0;
            }
        }

        for word in words.iter_mut() {
            let tag = packed_word_tag(*word);
            let payload = packed_word_payload(*word);
            match tag {
                DENSE_MIXED_PACKED_ABSENT => *word = DENSE_MIXED_WORD_ABSENT,
                DENSE_MIXED_PACKED_EMPTY => *word = DENSE_MIXED_WORD_EMPTY,
                DENSE_MIXED_PACKED_BOOL => {
                    *word = make_packed_word(DENSE_MIXED_PACKED_BOOL, u32::from(payload != 0));
                }
                DENSE_MIXED_PACKED_ERROR => {
                    let valid = CellError::from_code(payload as u8).unwrap_or(CellError::Value);
                    *word = make_packed_word(DENSE_MIXED_PACKED_ERROR, u32::from(valid.code()));
                }
                DENSE_MIXED_PACKED_TEXT
                | DENSE_MIXED_PACKED_INLINE_INT
                | DENSE_MIXED_PACKED_SCALED_100 => {}
                DENSE_MIXED_PACKED_FLOAT_POOL => {
                    let idx = payload as usize;
                    match floats.get(idx).copied() {
                        Some(n) if n.is_finite() => {}
                        _ => {
                            *word = make_packed_word(
                                DENSE_MIXED_PACKED_ERROR,
                                u32::from(CellError::Num.code()),
                            );
                        }
                    }
                }
                _ => *word = DENSE_MIXED_WORD_ABSENT,
            }
        }

        let styles_ok = other_styles.iter().enumerate().all(|(idx, &(off, _))| {
            let o = off as usize;
            o < len
                && packed_word_tag(words[o]) != DENSE_MIXED_PACKED_ABSENT
                && (idx == 0 || other_styles[idx - 1].0 < off)
        });
        let clean_styles = if styles_ok {
            other_styles
        } else {
            let mut v: Vec<(u32, StyleId)> = other_styles
                .into_vec()
                .into_iter()
                .filter(|&(off, _)| {
                    let o = off as usize;
                    o < len && packed_word_tag(words[o]) != DENSE_MIXED_PACKED_ABSENT
                })
                .collect();
            v.compact_sort_by_key(|&(off, _)| off);
            v.dedup_by(|a, b| {
                if a.0 == b.0 {
                    b.1 = a.1;
                    true
                } else {
                    false
                }
            });
            v.into_boxed_slice()
        };

        let formulas_ok = formulas.iter().enumerate().all(|(idx, &(off, fid))| {
            let o = off as usize;
            o < len
                && packed_word_tag(words[o]) != DENSE_MIXED_PACKED_ABSENT
                && fid.0 != NO_FORMULA_RAW
                && (idx == 0 || formulas[idx - 1].0 < off)
        });
        let clean_formulas = if formulas_ok {
            formulas
        } else {
            let mut v: Vec<(u32, FormulaId)> = formulas
                .into_vec()
                .into_iter()
                .filter(|&(off, fid)| {
                    let o = off as usize;
                    o < len
                        && packed_word_tag(words[o]) != DENSE_MIXED_PACKED_ABSENT
                        && fid.0 != NO_FORMULA_RAW
                })
                .collect();
            v.compact_sort_by_key(|&(off, _)| off);
            v.dedup_by(|a, b| {
                if a.0 == b.0 {
                    b.1 = a.1;
                    true
                } else {
                    false
                }
            });
            v.into_boxed_slice()
        };

        let mixed = DenseMixedRow::from_packed_parts(
            start_visual_col,
            epoch,
            col_ids,
            words,
            floats,
            default_style,
            clean_styles,
            clean_formulas,
        );
        self.write_row_storage(row, RowStorage::DenseMixed(mixed));
        Ok(())
    }

    /// Direct raw-slice loader for [`DenseMixedRow`] (accepting legacy `u8` tags + `u64` payloads
    /// and packing them into the 4 B/slot representation).
    ///
    /// Defensively sanitizes slot tags (`0..=5`), normalizes `NaN`/`±Inf` -> `#NUM!` and
    /// `-0.0` -> `0.0`, rejects reserved `FormulaId(u32::MAX)`, and guarantees `other_styles` and
    /// `formulas` are in-bounds and strictly ascending by offset.
    #[allow(clippy::too_many_arguments, clippy::boxed_local)]
    pub fn try_bulk_load_row_mixed_raw(
        &mut self,
        row: RowId,
        start_visual_col: u32,
        tags: Box<[u8]>,
        payloads: Box<[u64]>,
        default_style: StyleId,
        other_styles: Box<[(u32, StyleId)]>,
        formulas: Box<[(u32, FormulaId)]>,
    ) -> Result<(), GridBoundsError> {
        self.invalidate_used_bounds_cache();
        let len = tags.len();
        if len == 0 || len != payloads.len() {
            self.release_row_slot(row);
            return Ok(());
        }
        let mut words = Vec::with_capacity(len);
        let mut floats = Vec::new();
        for i in 0..len {
            let word = match tags[i] {
                DENSE_MIXED_TAG_ABSENT => DENSE_MIXED_WORD_ABSENT,
                DENSE_MIXED_TAG_EMPTY => DENSE_MIXED_WORD_EMPTY,
                DENSE_MIXED_TAG_NUMBER => {
                    let n = f64::from_bits(payloads[i]);
                    if !n.is_finite() {
                        make_packed_word(
                            DENSE_MIXED_PACKED_ERROR,
                            u32::from(CellError::Num.code()),
                        )
                    } else {
                        try_pack_mixed_value(&CellValue::Number(n), &mut floats, None)
                            .unwrap_or_else(|()| {
                                make_packed_word(
                                    DENSE_MIXED_PACKED_ERROR,
                                    u32::from(CellError::Num.code()),
                                )
                            })
                    }
                }
                DENSE_MIXED_TAG_BOOL => {
                    make_packed_word(DENSE_MIXED_PACKED_BOOL, u32::from(payloads[i] != 0))
                }
                DENSE_MIXED_TAG_TEXT => {
                    let sid = payloads[i] as u32;
                    if sid > DENSE_MIXED_WORD_PAYLOAD_MASK {
                        // Overflow beyond 29-bit StringId: fall back to sparse storage cleanly.
                        let col_ids = self.shared_col_span(start_visual_col, len)?;
                        let mut cells = Vec::new();
                        for (j, &cid) in col_ids.iter().enumerate() {
                            if tags[j] == DENSE_MIXED_TAG_ABSENT {
                                continue;
                            }
                            let val = match tags[j] {
                                DENSE_MIXED_TAG_EMPTY => CellValue::Empty,
                                DENSE_MIXED_TAG_NUMBER => {
                                    CellValue::from_f64(f64::from_bits(payloads[j]))
                                }
                                DENSE_MIXED_TAG_BOOL => CellValue::Bool(payloads[j] != 0),
                                DENSE_MIXED_TAG_TEXT => {
                                    CellValue::Text(StringId(payloads[j] as u32))
                                }
                                DENSE_MIXED_TAG_ERROR => CellValue::Error(
                                    CellError::from_code(payloads[j] as u8)
                                        .unwrap_or(CellError::Value),
                                ),
                                _ => continue,
                            };
                            let st = other_styles
                                .binary_search_by_key(&(j as u32), |&(at, _)| at)
                                .map_or(default_style, |idx| other_styles[idx].1);
                            let fid = formulas
                                .binary_search_by_key(&(j as u32), |&(at, _)| at)
                                .ok()
                                .map(|idx| formulas[idx].1)
                                .filter(|f| f.0 != NO_FORMULA_RAW);
                            cells.push((cid, CompactCell::new(val, fid, st)));
                        }
                        cells.compact_sort_by_key(|(cid, _)| *cid);
                        self.write_row_storage(row, RowStorage::Sparse(SparseRow { cells }));
                        return Ok(());
                    }
                    make_packed_word(DENSE_MIXED_PACKED_TEXT, sid)
                }
                DENSE_MIXED_TAG_ERROR => {
                    let valid =
                        CellError::from_code(payloads[i] as u8).unwrap_or(CellError::Value);
                    make_packed_word(DENSE_MIXED_PACKED_ERROR, u32::from(valid.code()))
                }
                _ => DENSE_MIXED_WORD_ABSENT,
            };
            words.push(word);
        }

        self.try_bulk_load_row_mixed_packed(
            row,
            start_visual_col,
            words.into_boxed_slice(),
            floats.into_boxed_slice(),
            default_style,
            other_styles,
            formulas,
        )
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
            Some(RowStorage::DenseMixed(mixed)) => mixed.get_value(col, &self.cols),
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
            Some(RowStorage::DenseMixed(mixed)) => mixed.get_formula(col, &self.cols),
            Some(RowStorage::Sparse(sparse)) => sparse.get(col).and_then(CompactCell::formula),
            _ => None,
        }
    }

    /// Reads the [`StyleId`] of `(row, col)` (defaults to [`StyleId::DEFAULT`]).
    pub fn get_style(&self, row: RowId, col: ColId) -> StyleId {
        match self.row_storage(row) {
            Some(RowStorage::DenseNumeric(dense)) => dense.get_style(col, &self.cols),
            Some(RowStorage::DenseMixed(mixed)) => mixed.get_style(col, &self.cols),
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
        self.formula_clears.epoch
    }

    /// Cells whose formula was cleared or replaced since [`Self::formula_clear_epoch`] was `epoch`,
    /// repeats included. `None` when they are too many to have been kept.
    pub fn formulas_cleared_since(&self, epoch: u64) -> Option<&[(RowId, ColId)]> {
        let cells = &self.formula_clears.cells;
        let steps = usize::try_from(self.formula_clears.epoch.wrapping_sub(epoch)).ok()?;
        cells.get(cells.len().checked_sub(steps)?..)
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
        read_cell_view(self.row_storage(row), col, &self.cols, has_extra)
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
            RowStorage::DenseMixed(mixed) => Some(mixed.to_sparse()),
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
        self.set_value_inner(row, col, value);
        self.notify_used_bounds_cell_after_write(row, col);
    }

    fn set_value_inner(&mut self, row: RowId, col: ColId, value: CellValue) {
        let value = value.normalized();

        if let Some(&slot) = self.row_slots.get(&row) {
            let chunk_idx = slot as usize / CHUNK_ROWS;
            let in_chunk = slot as usize % CHUNK_ROWS;
            if let Some(Some(chunk)) = self.chunks.get_mut(chunk_idx) {
                match &mut chunk.rows[in_chunk] {
                    RowStorage::DenseNumeric(dense) => match &value {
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
                    },
                    RowStorage::DenseMixed(mixed) => {
                        if mixed
                            .try_set_value_in_place(col, &self.cols, value.clone())
                            .is_ok()
                        {
                            if mixed.is_empty() {
                                self.release_row_slot(row);
                            }
                            return;
                        }
                    }
                    _ => {}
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
        self.set_formula_inner(row, col, formula);
        self.notify_used_bounds_cell_after_write(row, col);
    }

    fn set_formula_inner(&mut self, row: RowId, col: ColId, formula: Option<FormulaId>) {
        if let Some(&slot) = self.row_slots.get(&row) {
            let chunk_idx = slot as usize / CHUNK_ROWS;
            let in_chunk = slot as usize % CHUNK_ROWS;
            if let Some(Some(chunk)) = self.chunks.get_mut(chunk_idx) {
                if let RowStorage::DenseMixed(ref mut mixed) = chunk.rows[in_chunk] {
                    if let Ok(cleared_existing) =
                        mixed.try_set_formula_in_place(col, &self.cols, formula)
                    {
                        if mixed.is_empty() {
                            self.release_row_slot(row);
                        }
                        if cleared_existing {
                            self.formula_clears.note_cell(row, col);
                        }
                        return;
                    }
                }
            }
        }
        if formula.is_none()
            && !matches!(
                self.row_storage(row),
                Some(RowStorage::Sparse(_) | RowStorage::DenseMixed(_))
            )
        {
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
            self.formula_clears.note_cell(row, col);
        }
    }

    /// Sets the [`StyleId`] of `(row, col)`.
    pub fn set_style(&mut self, row: RowId, col: ColId, style: StyleId) {
        self.set_style_inner(row, col, style);
        self.notify_used_bounds_cell_after_write(row, col);
    }

    fn set_style_inner(&mut self, row: RowId, col: ColId, style: StyleId) {
        if let Some(&slot) = self.row_slots.get(&row) {
            let chunk_idx = slot as usize / CHUNK_ROWS;
            let in_chunk = slot as usize % CHUNK_ROWS;
            if let Some(Some(chunk)) = self.chunks.get_mut(chunk_idx) {
                match &mut chunk.rows[in_chunk] {
                    RowStorage::DenseNumeric(dense) => {
                        if dense.try_set_style_in_place(col, &self.cols, style).is_ok() {
                            return;
                        }
                    }
                    RowStorage::DenseMixed(mixed) => {
                        if mixed.try_set_style_in_place(col, &self.cols, style).is_ok() {
                            if mixed.is_empty() {
                                self.release_row_slot(row);
                            }
                            return;
                        }
                    }
                    _ => {}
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
        self.set_cell_inner(row, col, value, formula, style);
        self.notify_used_bounds_cell_after_write(row, col);
    }

    fn set_cell_inner(
        &mut self,
        row: RowId,
        col: ColId,
        value: CellValue,
        formula: Option<FormulaId>,
        style: StyleId,
    ) {
        let value = value.normalized();
        if let Some(&slot) = self.row_slots.get(&row) {
            let chunk_idx = slot as usize / CHUNK_ROWS;
            let in_chunk = slot as usize % CHUNK_ROWS;
            if let Some(Some(chunk)) = self.chunks.get_mut(chunk_idx) {
                match &mut chunk.rows[in_chunk] {
                    RowStorage::DenseNumeric(dense) if formula.is_none() => match &value {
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
                    },
                    RowStorage::DenseMixed(mixed) => {
                        if let Ok(cleared_existing) = mixed.try_set_cell_in_place(
                            col,
                            &self.cols,
                            value.clone(),
                            formula,
                            style,
                        ) {
                            if mixed.is_empty() {
                                self.release_row_slot(row);
                            }
                            if cleared_existing {
                                self.formula_clears.note_cell(row, col);
                            }
                            return;
                        }
                    }
                    _ => {}
                }
            }
        } else if formula.is_none() && style.is_default() {
            self.set_value_inner(row, col, value);
            return;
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
                self.formula_clears.note_cell(row, col);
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
            self.formula_clears.note_cell(row, col);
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
        self.notify_used_bounds_cell_after_write(row, col);
    }

    /// Clears value, formula, style, and all rich attachments on `(row, col)`.
    pub fn clear_cell(&mut self, row: RowId, col: ColId) {
        self.clear_cell_inner(row, col);
        self.notify_used_bounds_cell_after_write(row, col);
    }

    fn clear_cell_inner(&mut self, row: RowId, col: ColId) {
        self.remove_extra_entry(row, col);
        if let Some(&slot) = self.row_slots.get(&row) {
            let chunk_idx = slot as usize / CHUNK_ROWS;
            let in_chunk = slot as usize % CHUNK_ROWS;
            if let Some(Some(chunk)) = self.chunks.get_mut(chunk_idx) {
                match &mut chunk.rows[in_chunk] {
                    RowStorage::DenseNumeric(dense) => {
                        dense.clear_cell_in_place(col, &self.cols);
                        if dense.is_empty() {
                            self.release_row_slot(row);
                        }
                        return;
                    }
                    RowStorage::DenseMixed(mixed) => {
                        let had_formula = mixed.clear_cell_in_place(col, &self.cols);
                        if mixed.is_empty() {
                            self.release_row_slot(row);
                        }
                        if had_formula {
                            self.formula_clears.note_cell(row, col);
                        }
                        return;
                    }
                    _ => {}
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
                self.formula_clears.note_cell(row, col);
            }
        }
    }

    /// Clears all cell data and attachments stored on `row` in `O(extras_on_row)`.
    pub fn clear_row_data(&mut self, row: RowId) {
        self.invalidate_used_bounds_cache();
        let had_formula = match self.row_storage(row) {
            Some(RowStorage::Sparse(sp)) => sp.cells.iter().any(|(_, c)| c.formula().is_some()),
            Some(RowStorage::DenseMixed(m)) => !m.formulas.is_empty(),
            _ => false,
        };
        self.release_row_slot(row);
        if had_formula {
            self.formula_clears.note_rows();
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
        self.invalidate_used_bounds_cache();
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
            self.clear_cell_inner(rid, col);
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

    /// Iterates over all `(RowId, ColId, &CellExtra)` entries stored on this sheet.
    #[inline]
    pub fn iter_extras(&self) -> impl Iterator<Item = (RowId, ColId, &CellExtra)> {
        self.extras
            .iter()
            .map(|(&(row, col), extra)| (row, col, extra))
    }

    /// Number of cells currently carrying a [`CellExtra`] attachment.
    #[inline]
    pub fn extras_count(&self) -> usize {
        self.extras.len()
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
        let mut kept = Vec::with_capacity(self.merges.len());
        let mut rects = Vec::with_capacity(self.merges.len());
        for m in self.merges.drain(..) {
            match m.resolve_visual(&self.rows, &self.cols) {
                Some(rect) if !rect.is_single_cell() => {
                    kept.push(m);
                    rects.push(rect);
                }
                _ => removed.push(m),
            }
        }
        let mut stays = first_of_overlapping(&rects).into_iter();
        kept.retain(|&m| {
            let stay = stays.next() == Some(true);
            if !stay {
                removed.push(m);
            }
            stay
        });
        self.merges = kept;
        if !removed.is_empty() {
            self.invalidate_active_merges_cache();
            self.invalidate_used_bounds_cache();
        }
        removed
    }

    /// Whether the filter of the sheet has a condition.
    pub fn is_filtering(&self) -> bool {
        self.auto_filter
            .as_ref()
            .is_some_and(|af| !af.column_filters.is_empty())
    }

    /// Monotonic counter incremented whenever merged regions are added, removed, shrunk, or sanitized.
    #[inline]
    pub fn merges_epoch(&self) -> u64 {
        self.merges_epoch
    }

    /// Invalidates the cached resolved active merges list.
    #[inline]
    fn invalidate_active_merges_cache(&mut self) {
        self.merges_epoch = self.merges_epoch.wrapping_add(1);
        if let Ok(mut guard) = self.active_merges_cache.inner.write() {
            *guard = None;
        }
    }

    #[inline]
    fn invalidate_used_bounds_cache(&mut self) {
        if let Ok(slot) = self.used_bounds_cache.inner.get_mut() {
            *slot = None;
        } else if let Ok(mut guard) = self.used_bounds_cache.inner.write() {
            *guard = None;
        }
    }

    #[inline]
    fn notify_used_bounds_cell_after_write(&mut self, row: RowId, col: ColId) {
        let rows_epoch = self.rows.layout_epoch();
        let cols_epoch = self.cols.layout_epoch();
        let Some(cached_opt) = self.used_bounds_cache.inner.get_mut().ok().and_then(|s| *s) else {
            return;
        };
        if cached_opt.rows_layout_epoch != rows_epoch
            || cached_opt.cols_layout_epoch != cols_epoch
            || cached_opt.merges_epoch != self.merges_epoch
        {
            self.invalidate_used_bounds_cache();
            return;
        }
        let view = self.get_cell(row, col);
        let populated = !view.value.is_empty()
            || view.formula.is_some()
            || !view.style.is_default()
            || view.has_extra;
        if populated {
            if let (Some(vr), Some(vc)) = (self.rows.index_of(row), self.cols.index_of(col)) {
                let expanded = Some(match cached_opt.bounds {
                    Some(b) => VisualRect {
                        top_row: b.top_row.min(vr),
                        left_col: b.left_col.min(vc),
                        bottom_row: b.bottom_row.max(vr),
                        right_col: b.right_col.max(vc),
                    },
                    None => VisualRect {
                        top_row: vr,
                        left_col: vc,
                        bottom_row: vr,
                        right_col: vc,
                    },
                });
                if let Ok(slot) = self.used_bounds_cache.inner.get_mut() {
                    if let Some(entry) = slot.as_mut() {
                        entry.bounds = expanded;
                    }
                }
            }
        } else if let Some(b) = cached_opt.bounds {
            match (self.rows.index_of(row), self.cols.index_of(col)) {
                (Some(vr), Some(vc))
                    if vr > b.top_row
                        && vr < b.bottom_row
                        && vc > b.left_col
                        && vc < b.right_col => {}
                _ => self.invalidate_used_bounds_cache(),
            }
        }
    }

    /// Returns all currently valid, non-overlapping merged regions with their visual rectangles,
    /// served from an interior-mutable cache validated against axis epochs and `merges_epoch`
    /// (`O(1)` when empty or cached).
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
                    && cached.merges_epoch == self.merges_epoch
                {
                    return Arc::clone(&cached.active);
                }
            }
        }

        let mut out: Vec<(MergedRegion, VisualRect)> = Vec::with_capacity(self.merges.len());
        let mut rects = Vec::with_capacity(self.merges.len());
        for &m in &self.merges {
            if let Some(rect) = m.resolve_visual(&self.rows, &self.cols) {
                if !rect.is_single_cell() {
                    out.push((m, rect));
                    rects.push(rect);
                }
            }
        }
        let mut stays = first_of_overlapping(&rects).into_iter();
        out.retain(|_| stays.next() == Some(true));
        let active: Arc<[(MergedRegion, VisualRect)]> = Arc::from(out);
        if let Ok(mut guard) = self.active_merges_cache.inner.write() {
            *guard = Some(Arc::new(ActiveMergesCache {
                rows_epoch,
                rows_len,
                cols_epoch,
                cols_len,
                merges_epoch: self.merges_epoch,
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
        let active = self.active_merges_shared();
        if active.len() != self.merges.len() {
            self.sanitize_merges();
        }
        let rect = self.validate_merge(region)?;
        let normalized = MergedRegion {
            top_row: self.rows.id_at(rect.top_row).unwrap(),
            left_col: self.cols.id_at(rect.left_col).unwrap(),
            bottom_row: self.rows.id_at(rect.bottom_row).unwrap(),
            right_col: self.cols.id_at(rect.right_col).unwrap(),
        };
        self.merges.push(normalized);
        self.invalidate_active_merges_cache();
        let rows_epoch = self.rows.layout_epoch();
        let cols_epoch = self.cols.layout_epoch();
        if let Ok(slot) = self.active_merges_cache.inner.get_mut() {
            let mut active = active.to_vec();
            active.push((normalized, rect));
            if active.len() == self.merges.len() {
                *slot = Some(Arc::new(ActiveMergesCache {
                    rows_epoch,
                    rows_len: self.rows.len(),
                    cols_epoch,
                    cols_len: self.cols.len(),
                    merges_epoch: self.merges_epoch,
                    active: Arc::from(active),
                }));
            }
        }
        if let Ok(slot) = self.used_bounds_cache.inner.get_mut() {
            if let Some(entry) = slot.as_mut() {
                if entry.rows_layout_epoch == rows_epoch && entry.cols_layout_epoch == cols_epoch {
                    entry.bounds = Some(match entry.bounds {
                        Some(b) => VisualRect {
                            top_row: b.top_row.min(rect.top_row),
                            left_col: b.left_col.min(rect.left_col),
                            bottom_row: b.bottom_row.max(rect.bottom_row),
                            right_col: b.right_col.max(rect.right_col),
                        },
                        None => rect,
                    });
                    entry.merges_epoch = self.merges_epoch;
                } else {
                    *slot = None;
                }
            }
        }
        Ok(normalized)
    }

    /// The merged regions as stored. [`Self::active_merges`] leaves out those that no longer hold.
    #[inline]
    pub fn merges(&self) -> &[MergedRegion] {
        &self.merges
    }

    /// Replaces the merged regions with a list that was valid on this sheet.
    pub fn set_merges(&mut self, merges: Vec<MergedRegion>) {
        self.merges = merges;
        self.invalidate_active_merges_cache();
        self.invalidate_used_bounds_cache();
    }

    /// [`Self::add_merge`] for a whole list in `O(M log M)`. Regions that cannot be added are left out.
    pub fn add_merges(&mut self, regions: Vec<MergedRegion>) {
        for region in regions {
            let corners = region
                .resolve_endpoints_normalized(&self.rows, &self.cols)
                .and_then(|rect| {
                    Some(MergedRegion {
                        top_row: self.rows.id_at(rect.top_row)?,
                        left_col: self.cols.id_at(rect.left_col)?,
                        bottom_row: self.rows.id_at(rect.bottom_row)?,
                        right_col: self.cols.id_at(rect.right_col)?,
                    })
                });
            self.merges.extend(corners);
        }
        self.sanitize_merges();
        self.invalidate_active_merges_cache();
        self.invalidate_used_bounds_cache();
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

    /// Splits `regions`, which are some of [`Self::active_merges`]. Regions that no longer hold go too.
    pub fn remove_merges(&mut self, regions: &[MergedRegion]) {
        let removed: HashSet<&MergedRegion> = regions.iter().collect();
        let active = self.active_merges_shared();
        let kept = active.iter().map(|&(region, _)| region).filter(|region| !removed.contains(region));
        self.set_merges(kept.collect());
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
            let rows_epoch = self.rows.layout_epoch();
            let cols_epoch = self.cols.layout_epoch();
            if let Ok(slot) = self.used_bounds_cache.inner.get_mut() {
                if let Some(entry) = slot.as_mut() {
                    let touches_edge = match entry.bounds {
                        None => true,
                        Some(b) => {
                            target_rect.top_row <= b.top_row
                                || target_rect.bottom_row >= b.bottom_row
                                || target_rect.left_col <= b.left_col
                                || target_rect.right_col >= b.right_col
                        }
                    };
                    if touches_edge
                        || entry.rows_layout_epoch != rows_epoch
                        || entry.cols_layout_epoch != cols_epoch
                    {
                        *slot = None;
                    } else {
                        entry.merges_epoch = self.merges_epoch;
                    }
                }
            }
        }
        removed
    }

    /// Removes `row`: a one-row [`Self::remove_rows`]. Returns the index it had.
    pub fn remove_row(&mut self, row: RowId) -> Option<u32> {
        let at = self.rows.index_of(row)?;
        self.remove_rows(&[row]);
        Some(at)
    }

    /// Removes `rows` with their cells in one pass. Merges, tables, rules, the filter and the print
    /// setup keep what is left of them: a `3x3` merge that loses its top row becomes `2x3`, and one
    /// left with a single cell is dissolved.
    pub fn remove_rows(&mut self, rows: &[RowId]) {
        let runs = self.rows.runs_of(rows);
        if runs.is_empty() {
            return;
        }
        let (axis, cols) = (&self.rows, &self.cols);
        let span = |first, last| surviving_span(&runs, first, last);
        let pair = |ends| shrink_pair(axis, &runs, ends, (RowId::FIRST, RowId::LAST));
        let shrink = |range: &mut StableRange| match pair((range.start_row, range.end_row)) {
            Some(ends) => {
                (range.start_row, range.end_row) = ends;
                true
            }
            None => false,
        };

        self.merges.retain_mut(|m| {
            let Some(rect) = m.resolve_visual(axis, cols) else {
                return false;
            };
            let Some((top, bottom)) = span(rect.top_row, rect.bottom_row) else {
                return false;
            };
            if let (true, Some(id)) = (top != rect.top_row, axis.id_at(top)) {
                m.top_row = id;
            }
            if let (true, Some(id)) = (bottom != rect.bottom_row, axis.id_at(bottom)) {
                m.bottom_row = id;
            }
            top != bottom || rect.left_col != rect.right_col
        });
        self.tables.retain_mut(|table| {
            let ends = (table.range.start_row, table.range.end_row);
            let (Some(first), Some(last)) = (axis.index_of(ends.0), axis.index_of(ends.1)) else {
                return true;
            };
            let Some((top, bottom)) = span(first.min(last), first.max(last)) else {
                return false;
            };
            // A table without its header row is a plain range.
            if top != first.min(last) && table.header_row_count > 0 {
                return false;
            }
            if bottom != first.max(last) {
                table.totals_row_count = 0;
            }
            shrink(&mut table.range)
        });
        self.conditional_formats.retain_mut(|rule| {
            rule.ranges.retain_mut(shrink);
            !rule.ranges.is_empty()
        });
        self.data_validations.retain_mut(|rule| {
            rule.ranges.retain_mut(shrink);
            !rule.ranges.is_empty()
        });
        let setup = &mut self.page_setup;
        setup.print_area = setup
            .print_area
            .and_then(|mut area| shrink(&mut area).then_some(area));
        setup.print_title_rows = setup.print_title_rows.and_then(pair);
        setup
            .manual_row_breaks
            .retain(|&row| axis.index_of(row).map_or(true, |at| span(at, at).is_some()));
        // Without its header row there is no filter.
        self.auto_filter = self.auto_filter.take().filter(|filter| {
            let at = |id, edge| {
                if id == edge {
                    Some(0)
                } else {
                    axis.index_of(id)
                }
            };
            let first = at(filter.range.start_row, RowId::FIRST);
            let last = match filter.range.end_row {
                RowId::LAST => axis.len().checked_sub(1),
                id => axis.index_of(id),
            };
            first
                .zip(last)
                .is_some_and(|(a, b)| span(a.min(b), a.min(b)).is_some())
        });
        self.auto_filter = self
            .auto_filter
            .take()
            .and_then(|mut filter| shrink(&mut filter.range).then_some(filter));

        self.invalidate_active_merges_cache();
        for &row in rows {
            self.clear_row_data(row);
        }
        self.rows.remove_runs(&runs);
    }

    /// Removes the row at `visual_row` (shrinking/dissolving affected merges) and returns its [`RowId`].
    pub fn remove_row_at(&mut self, visual_row: u32) -> Option<RowId> {
        let rid = self.rows.id_at(visual_row)?;
        self.remove_row(rid)?;
        Some(rid)
    }

    /// Removes `col`: a one-column [`Self::remove_cols`]. Returns the index it had.
    pub fn remove_col(&mut self, col: ColId) -> Option<u32> {
        let at = self.cols.index_of(col)?;
        self.remove_cols(&[col]);
        Some(at)
    }

    /// Removes `cols` with their cells in one pass; the counterpart of [`Self::remove_rows`].
    pub fn remove_cols(&mut self, cols: &[ColId]) {
        let runs = self.cols.runs_of(cols);
        if runs.is_empty() {
            return;
        }
        let (rows, axis) = (&self.rows, &self.cols);
        let span = |first, last| surviving_span(&runs, first, last);
        let pair = |ends| shrink_pair(axis, &runs, ends, (ColId::FIRST, ColId::LAST));
        let shrink = |range: &mut StableRange| match pair((range.start_col, range.end_col)) {
            Some(ends) => {
                (range.start_col, range.end_col) = ends;
                true
            }
            None => false,
        };

        self.merges.retain_mut(|m| {
            let Some(rect) = m.resolve_visual(rows, axis) else {
                return false;
            };
            let Some((left, right)) = span(rect.left_col, rect.right_col) else {
                return false;
            };
            if let (true, Some(id)) = (left != rect.left_col, axis.id_at(left)) {
                m.left_col = id;
            }
            if let (true, Some(id)) = (right != rect.right_col, axis.id_at(right)) {
                m.right_col = id;
            }
            left != right || rect.top_row != rect.bottom_row
        });
        self.tables.retain_mut(|table| {
            table.columns.retain(|c| !cols.contains(&c.col));
            axis.index_of(table.range.start_col).is_none()
                || axis.index_of(table.range.end_col).is_none()
                || shrink(&mut table.range)
        });
        self.conditional_formats.retain_mut(|rule| {
            rule.ranges.retain_mut(shrink);
            !rule.ranges.is_empty()
        });
        self.data_validations.retain_mut(|rule| {
            rule.ranges.retain_mut(shrink);
            !rule.ranges.is_empty()
        });
        let setup = &mut self.page_setup;
        setup.print_area = setup
            .print_area
            .and_then(|mut area| shrink(&mut area).then_some(area));
        setup.print_title_cols = setup.print_title_cols.and_then(pair);
        setup.manual_col_breaks.retain(|col| !cols.contains(col));
        self.auto_filter = self.auto_filter.take().and_then(|mut filter| {
            filter.column_filters.retain(|f| !cols.contains(&f.col));
            filter.sort_specs.retain(|s| !cols.contains(&s.col));
            shrink(&mut filter.range).then_some(filter)
        });

        self.invalidate_active_merges_cache();
        for &col in cols {
            self.clear_col_data(col);
        }
        self.cols.remove_runs(&runs);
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

        let mut moved_at = Vec::with_capacity(self.merges.len());
        let mut projected = Vec::with_capacity(self.merges.len());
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
            moved_at.push(idx);
            projected.push(VisualRect {
                top_row: new_top,
                left_col: rect.left_col,
                bottom_row: new_bot,
                right_col: rect.right_col,
            });
        }
        let stays = first_of_overlapping(&projected);
        if let Some(torn) = stays.iter().position(|stay| !stay) {
            return Err(MergeError::BrokenByAxisMove {
                existing_index: moved_at[torn],
            });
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

        let mut moved_at = Vec::with_capacity(self.merges.len());
        let mut projected = Vec::with_capacity(self.merges.len());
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
            moved_at.push(idx);
            projected.push(VisualRect {
                top_row: rect.top_row,
                left_col: new_left,
                bottom_row: rect.bottom_row,
                right_col: new_right,
            });
        }
        let stays = first_of_overlapping(&projected);
        if let Some(torn) = stays.iter().position(|stay| !stay) {
            return Err(MergeError::BrokenByAxisMove {
                existing_index: moved_at[torn],
            });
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
        out.compact_sort_by_key(|&(vr, _)| vr);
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
            hit_rows[..hit_len].compact_sort_by_key(|&(vr, _)| vr);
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
            hit_rows.compact_sort_by_key(|&(vr, _)| vr);
            for (vr, rid) in hit_rows {
                self.emit_row_cells_in_col_window(vr, rid, c_start, c_end, f);
            }
            return;
        }

        let row_slice = self.rows.as_slice();
        let has_any_extras = !self.extra_cols_by_row.is_empty();
        for v_row in r_start..=r_end {
            let rid = row_slice[v_row as usize];
            let storage = self.row_storage(rid);
            let row_has_extras = has_any_extras && self.extra_cols_by_row.contains_key(&rid);
            if storage.is_none() && !row_has_extras {
                continue;
            }
            self.emit_row_cells_in_col_window_inner(
                v_row,
                rid,
                storage,
                row_has_extras,
                c_start,
                c_end,
                f,
            );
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
        let row_has_extras =
            !self.extra_cols_by_row.is_empty() && self.extra_cols_by_row.contains_key(&rid);
        self.emit_row_cells_in_col_window_inner(
            v_row,
            rid,
            self.row_storage(rid),
            row_has_extras,
            c_start,
            c_end,
            f,
        );
    }

    #[allow(clippy::too_many_arguments)]
    fn emit_row_cells_in_col_window_inner(
        &self,
        v_row: u32,
        rid: RowId,
        storage: Option<&RowStorage>,
        row_has_extras: bool,
        c_start: u32,
        c_end: u32,
        f: &mut dyn FnMut(u32, u32, RowId, ColId, CellView),
    ) {
        let col_span = (c_end - c_start + 1) as usize;
        let col_slice = self.cols.as_slice();

        match storage {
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
                    hits[..hlen].compact_sort_by_key(|&(vc, _)| vc);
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
            Some(RowStorage::DenseMixed(mixed)) => {
                if !row_has_extras && mixed.cols_epoch == self.cols.layout_epoch() {
                    let d_start = mixed.start_visual_col;
                    let d_end_excl = d_start.saturating_add(mixed.len() as u32);
                    let ov_start = c_start.max(d_start);
                    let ov_end_excl = c_end.saturating_add(1).min(d_end_excl);
                    if ov_start >= ov_end_excl {
                        return;
                    }
                    for v_col in ov_start..ov_end_excl {
                        let off = (v_col - d_start) as usize;
                        if mixed.is_present_at(off) {
                            let cid = mixed.col_ids[off];
                            f(
                                v_row,
                                v_col,
                                rid,
                                cid,
                                CellView {
                                    value: mixed.value_at(off),
                                    formula: mixed.formula_at(off),
                                    style: mixed.style_at_present(off),
                                    has_extra: false,
                                },
                            );
                        }
                    }
                    return;
                }

                if !row_has_extras && mixed.len() <= 32 && col_span > mixed.len().saturating_mul(4)
                {
                    let mut hits = [(0u32, 0usize); 32];
                    let mut hlen = 0usize;
                    for (off, &cid) in mixed.col_ids.iter().enumerate() {
                        if mixed.is_present_at(off) {
                            if let Some(vc) = self.cols.index_of(cid) {
                                if vc >= c_start && vc <= c_end {
                                    hits[hlen] = (vc, off);
                                    hlen += 1;
                                }
                            }
                        }
                    }
                    hits[..hlen].compact_sort_by_key(|&(vc, _)| vc);
                    for &(vc, off) in &hits[..hlen] {
                        f(
                            v_row,
                            vc,
                            rid,
                            mixed.col_ids[off],
                            CellView {
                                value: mixed.value_at(off),
                                formula: mixed.formula_at(off),
                                style: mixed.style_at_present(off),
                                has_extra: false,
                            },
                        );
                    }
                    return;
                }

                for v_col in c_start..=c_end {
                    let cid = col_slice[v_col as usize];
                    let has_extra = row_has_extras && self.extras.contains_key(&(rid, cid));
                    if let Some((value, formula, style)) = mixed.get_cell_tuple(cid, &self.cols) {
                        f(
                            v_row,
                            v_col,
                            rid,
                            cid,
                            CellView {
                                value,
                                formula,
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
                    hits[..hlen].compact_sort_by_key(|&(vc, _)| vc);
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
            Some(RowStorage::DenseMixed(mixed)) => {
                for (i, &cid) in mixed.col_ids().iter().enumerate() {
                    if mixed.is_present_at(i) {
                        if let Some(v_col) = self.cols.index_of(cid) {
                            f(
                                v_col,
                                cid,
                                CellView {
                                    value: mixed.value_at(i),
                                    formula: mixed.formula_at(i),
                                    style: mixed.style_at_present(i),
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
                Some(RowStorage::DenseMixed(m)) => m.get_cell_tuple(cid, &self.cols).is_some(),
                Some(RowStorage::Sparse(s)) => s.get(cid).is_some(),
            };
            if !already_included {
                extras_only.push((v_row, v_col, rid, cid));
            }
        }
        if extras_only.len() > 1 {
            extras_only.compact_sort_by_key(|&(vr, vc, _, _)| (vr, vc));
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
                Some(RowStorage::DenseMixed(mixed)) => {
                    for (i, &cid) in mixed.col_ids().iter().enumerate() {
                        if mixed.is_present_at(i) {
                            if let Some(v_col) = self.cols.index_of(cid) {
                                f(
                                    v_row,
                                    v_col,
                                    rid,
                                    cid,
                                    CellView {
                                        value: mixed.value_at(i),
                                        formula: mixed.formula_at(i),
                                        style: mixed.style_at_present(i),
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
            live_rows.compact_sort_by_key(|&(vr, _)| vr);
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
        self.for_each_extras_only_cell(|v_row, v_col, rid, cid| {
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
        });
    }

    /// Iterates over all live cells holding non-default data (`value`, `formula`, `style`, or `extra`)
    /// in visual `(row_idx, col_idx)` order.
    pub fn iter_populated_cells(&self) -> Vec<(u32, u32, RowId, ColId, CellView)> {
        let mut out = Vec::new();
        self.for_each_populated_cell(|vr, vc, rid, cid, view| {
            out.push((vr, vc, rid, cid, view));
        });
        out.compact_sort_by_key(|&(vr, vc, _, _, _)| (vr, vc));
        out
    }

    /// Computes the bounding [`VisualRect`] of all populated cells and valid merged regions on this sheet.
    ///
    /// Served from an `O(1)` dirty-horizon cache validated against row/column layout epochs and
    /// active merges: non-empty cell and merge writes expand the cached horizon in `O(1)`, and
    /// clearing an interior cell leaves the outer boundary untouched; full lazy rescan runs only
    /// when an outer-edge witness cell/merge is cleared or axis layout shifts.
    pub fn used_visual_bounds(&self) -> Option<VisualRect> {
        let rows_epoch = self.rows.layout_epoch();
        let cols_epoch = self.cols.layout_epoch();

        if let Ok(guard) = self.used_bounds_cache.inner.read() {
            if let Some(cached) = *guard {
                if cached.rows_layout_epoch == rows_epoch
                    && cached.cols_layout_epoch == cols_epoch
                    && cached.merges_epoch == self.merges_epoch
                {
                    return cached.bounds;
                }
            }
        }

        let bounds = self.compute_used_visual_bounds_uncached();
        if let Ok(mut guard) = self.used_bounds_cache.inner.write() {
            *guard = Some(UsedBoundsCache {
                rows_layout_epoch: rows_epoch,
                cols_layout_epoch: cols_epoch,
                merges_epoch: self.merges_epoch,
                bounds,
            });
        }
        bounds
    }

    fn compute_used_visual_bounds_uncached(&self) -> Option<VisualRect> {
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
            Some(RowStorage::DenseMixed(mixed)) => {
                if mixed.cols_epoch == self.cols.layout_epoch() && !mixed.is_empty() {
                    let first_off = mixed
                        .words
                        .iter()
                        .position(|&w| packed_word_tag(w) != DENSE_MIXED_PACKED_ABSENT);
                    let last_off = mixed
                        .words
                        .iter()
                        .rposition(|&w| packed_word_tag(w) != DENSE_MIXED_PACKED_ABSENT);
                    if let (Some(lo), Some(hi)) = (first_off, last_off) {
                        let c_lo = mixed.start_visual_col + lo as u32;
                        let c_hi = mixed.start_visual_col + hi as u32;
                        min_r = min_r.min(v_row);
                        max_r = max_r.max(v_row);
                        min_c = min_c.min(c_lo);
                        max_c = max_c.max(c_hi);
                        any = true;
                    }
                } else {
                    for (i, &cid) in mixed.col_ids().iter().enumerate() {
                        if mixed.is_present_at(i) {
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

    /// Fast row-major visible-cell aggregation over `rect`, checking `is_row_hidden(visual_row, row_id)`
    /// once per row (instead of once per cell) and scanning [`DenseNumericRow`] / [`DenseMixedRow`]
    /// contiguous slices directly without constructing per-cell [`CellView`] snapshots.
    #[allow(clippy::too_many_arguments)]
    pub fn aggregate_visual_rect_visible<H>(
        &self,
        rect: VisualRect,
        is_row_hidden: H,
        filled: &mut f64,
        numeric: &mut f64,
        sum: &mut f64,
        min: &mut f64,
        max: &mut f64,
    ) where
        H: Fn(u32, RowId) -> bool,
    {
        if self.rows.is_empty() || self.cols.is_empty() || self.row_slots.is_empty() {
            return;
        }
        let max_r = self.rows.len() - 1;
        let max_c = self.cols.len() - 1;
        if rect.top_row > max_r || rect.left_col > max_c {
            return;
        }
        let top = rect.top_row;
        let bot = rect.bottom_row.min(max_r);
        let left = rect.left_col;
        let right = rect.right_col.min(max_c);
        if top > bot || left > right {
            return;
        }
        let cols_epoch = self.cols.layout_epoch();

        let mut visit_visible_row = |rid: RowId| {
            let Some(storage) = self.row_storage(rid) else {
                return;
            };
            match storage {
                RowStorage::Empty => {}
                RowStorage::DenseNumeric(dense) => {
                    if dense.is_empty() {
                        return;
                    }
                    if dense.cols_epoch == cols_epoch {
                        let d_start = dense.start_visual_col;
                        let d_end_excl = d_start.saturating_add(dense.len() as u32);
                        let c_lo = left.max(d_start);
                        let c_hi_excl = (right + 1).min(d_end_excl);
                        if c_lo >= c_hi_excl {
                            return;
                        }
                        let lo_off = (c_lo - d_start) as usize;
                        let hi_off = (c_hi_excl - d_start) as usize;
                        let w_lo = lo_off / 64;
                        let w_hi = (hi_off - 1) / 64;
                        for w in w_lo..=w_hi {
                            let mut bits = dense.valid_bits[w];
                            if w == w_lo {
                                bits &= !0u64 << (lo_off % 64);
                            }
                            if w == w_hi && (hi_off % 64) != 0 {
                                bits &= (1u64 << (hi_off % 64)) - 1;
                            }
                            if bits == u64::MAX {
                                let base = w * 64;
                                let slice = &dense.values[base..base + 64];
                                *filled += 64.0;
                                *numeric += 64.0;
                                for &n in slice {
                                    *sum += n;
                                    if n < *min {
                                        *min = n;
                                    }
                                    if n > *max {
                                        *max = n;
                                    }
                                }
                            } else {
                                let base = w * 64;
                                while bits != 0 {
                                    let tz = bits.trailing_zeros() as usize;
                                    bits &= bits - 1;
                                    let n = dense.values[base + tz];
                                    *filled += 1.0;
                                    *numeric += 1.0;
                                    *sum += n;
                                    if n < *min {
                                        *min = n;
                                    }
                                    if n > *max {
                                        *max = n;
                                    }
                                }
                            }
                        }
                    } else {
                        for vc in left..=right {
                            if let Some(cid) = self.cols.id_at(vc) {
                                if let Some(n) = dense.get_number(cid, &self.cols) {
                                    *filled += 1.0;
                                    *numeric += 1.0;
                                    *sum += n;
                                    *min = min.min(n);
                                    *max = max.max(n);
                                }
                            }
                        }
                    }
                }
                RowStorage::DenseMixed(mixed) => {
                    if mixed.is_empty() {
                        return;
                    }
                    if mixed.cols_epoch == cols_epoch {
                        let m_start = mixed.start_visual_col;
                        let m_end_excl = m_start.saturating_add(mixed.len() as u32);
                        let c_lo = left.max(m_start);
                        let c_hi_excl = (right + 1).min(m_end_excl);
                        if c_lo >= c_hi_excl {
                            return;
                        }
                        let lo_off = (c_lo - m_start) as usize;
                        let hi_off = (c_hi_excl - m_start) as usize;
                        for off in lo_off..hi_off {
                            let tag = packed_word_tag(mixed.words[off]);
                            if tag == DENSE_MIXED_PACKED_ABSENT || tag == DENSE_MIXED_PACKED_EMPTY {
                                continue;
                            }
                            *filled += 1.0;
                            if let CellValue::Number(n) = mixed.value_at(off) {
                                *numeric += 1.0;
                                *sum += n;
                                if n < *min {
                                    *min = n;
                                }
                                if n > *max {
                                    *max = n;
                                }
                            }
                        }
                    } else {
                        for vc in left..=right {
                            if let Some(cid) = self.cols.id_at(vc) {
                                let val = mixed.get_value(cid, &self.cols);
                                if !val.is_empty() {
                                    *filled += 1.0;
                                    if let CellValue::Number(n) = val {
                                        *numeric += 1.0;
                                        *sum += n;
                                        *min = min.min(n);
                                        *max = max.max(n);
                                    }
                                }
                            }
                        }
                    }
                }
                RowStorage::Sparse(sparse) => {
                    let span_cols = (right - left + 1) as usize;
                    if sparse.cells.len() <= span_cols {
                        let mut row_hits: Vec<(u32, &CellValue)> =
                            Vec::with_capacity(sparse.cells.len());
                        for (cid, cell) in &sparse.cells {
                            if !cell.value.is_empty() {
                                if let Some(vc) = self.cols.index_of(*cid) {
                                    if vc >= left && vc <= right {
                                        row_hits.push((vc, &cell.value));
                                    }
                                }
                            }
                        }
                        row_hits.compact_sort_by_key(|&(vc, _)| vc);
                        for (_, val) in row_hits {
                            *filled += 1.0;
                            if let CellValue::Number(n) = *val {
                                *numeric += 1.0;
                                *sum += n;
                                *min = min.min(n);
                                *max = max.max(n);
                            }
                        }
                    } else {
                        for vc in left..=right {
                            if let Some(cid) = self.cols.id_at(vc) {
                                if let Some(cell) = sparse.get(cid) {
                                    if !cell.value.is_empty() {
                                        *filled += 1.0;
                                        if let CellValue::Number(n) = cell.value {
                                            *numeric += 1.0;
                                            *sum += n;
                                            *min = min.min(n);
                                            *max = max.max(n);
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
        };

        let row_span = (bot - top + 1) as usize;
        if self.row_slots.len().saturating_mul(4) < row_span {
            let mut populated_rows: Vec<(u32, RowId)> = self
                .row_slots
                .keys()
                .filter_map(|&rid| {
                    let vr = self.rows.index_of(rid)?;
                    (vr >= top && vr <= bot && !is_row_hidden(vr, rid)).then_some((vr, rid))
                })
                .collect();
            populated_rows.compact_sort_by_key(|&(vr, _)| vr);
            for (_, rid) in populated_rows {
                visit_visible_row(rid);
            }
        } else {
            let row_slice = &self.rows.as_slice()[top as usize..=bot as usize];
            for (offset, &rid) in row_slice.iter().enumerate() {
                let vr = top + offset as u32;
                if !is_row_hidden(vr, rid) {
                    visit_visible_row(rid);
                }
            }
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

/// `ends` of a range of rows or columns after `runs` are removed; `None` when nothing is left of it.
fn shrink_pair<Id: StableAxisId>(
    axis: &AxisIndex<Id>,
    runs: &[IndexRun],
    ends: (Id, Id),
    (first_id, last_id): (Id, Id),
) -> Option<(Id, Id)> {
    if ends == (first_id, last_id) {
        return Some(ends);
    }
    let at = |id| match id {
        id if id == first_id => Some(0),
        id if id == last_id => axis.len().checked_sub(1),
        id => axis.index_of(id),
    };
    let (a, b) = (at(ends.0)?, at(ends.1)?);
    let (first, last) = (a.min(b), a.max(b));
    let (start, end) = surviving_span(runs, first, last)?;
    if (start, end) == (first, last) {
        return Some(ends);
    }
    Some((
        if ends.0 == first_id {
            first_id
        } else {
            axis.id_at(start)?
        },
        if ends.1 == last_id {
            last_id
        } else {
            axis.id_at(end)?
        },
    ))
}

/// For each rectangle, whether it stays when every one that overlaps an earlier one that stays is
/// dropped.
pub fn first_of_overlapping(rects: &[VisualRect]) -> Vec<bool> {
    let mut stays = vec![true; rects.len()];
    if are_disjoint(rects) {
        return stays;
    }
    let mut kept: Vec<VisualRect> = Vec::with_capacity(rects.len());
    for (stay, &rect) in stays.iter_mut().zip(rects) {
        *stay = !kept.iter().any(|k| k.intersects(rect));
        if *stay {
            kept.push(rect);
        }
    }
    stays
}

/// Goes down the sheet with the rectangles met last in each stretch of columns.
fn are_disjoint(rects: &[VisualRect]) -> bool {
    let mut by_top = rects.to_vec();
    by_top.compact_sort_by_key(|r| r.top_row);
    // Column spans here never overlap, so they are in order of both of their ends.
    let mut front: Vec<VisualRect> = Vec::new();
    for rect in by_top {
        let from = front.partition_point(|f| f.right_col < rect.left_col);
        let under = front[from..].partition_point(|f| f.left_col <= rect.right_col);
        let above = from..from + under;
        if front[above.clone()].iter().any(|f| f.bottom_row >= rect.top_row) {
            return false;
        }
        front.splice(above, [rect]);
    }
    true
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

    #[test]
    fn bug3_remove_row_and_col_shrink_page_setup_print_area_titles_and_breaks() {
        use crate::resolve_stable_range;

        let mut sheet = SheetStore::with_dimensions(SheetId(0), "PageSetupTest", 45, 12);
        sheet.page_setup.print_area = sheet.stable_range(VisualRect::normalized(0, 0, 39, 7)); // A1:H40
        sheet.page_setup.print_title_rows =
            Some((sheet.rows.id_at(0).unwrap(), sheet.rows.id_at(2).unwrap())); // rows 1..=3
        sheet.page_setup.print_title_cols =
            Some((sheet.cols.id_at(0).unwrap(), sheet.cols.id_at(1).unwrap())); // cols A..=B
        let brk_r = sheet.rows.id_at(10).unwrap();
        let dead_r = sheet.rows.id_at(39).unwrap();
        sheet.page_setup.manual_row_breaks = vec![brk_r, dead_r];

        // Delete row 40 (visual 39) -> printArea must shrink from A1:H40 to A1:H39, NOT become None!
        assert_eq!(sheet.remove_row_at(39), Some(dead_r));
        assert_eq!(
            resolve_stable_range(
                sheet.page_setup.print_area.as_ref().expect("print_area must survive boundary row delete"),
                &sheet.rows,
                &sheet.cols
            ),
            Some(VisualRect::normalized(0, 0, 38, 7))
        );
        assert_eq!(sheet.page_setup.manual_row_breaks, vec![brk_r]);

        // Delete row 1 (visual 0) -> print_title_rows (0..=2) must shrink to 2 rows (0..=1), and print_area to 0..=37!
        assert!(sheet.remove_row_at(0).is_some());
        let (tr0, tr1) = sheet
            .page_setup
            .print_title_rows
            .expect("print_title_rows must shrink from 3 to 2 rows");
        assert_eq!(
            (sheet.rows.index_of(tr0), sheet.rows.index_of(tr1)),
            (Some(0), Some(1))
        );
        assert_eq!(
            resolve_stable_range(
                sheet.page_setup.print_area.as_ref().unwrap(),
                &sheet.rows,
                &sheet.cols
            ),
            Some(VisualRect::normalized(0, 0, 37, 7))
        );

        // Delete col H (visual 7) and col A (visual 0) -> print_area shrinks to 0..=5, print_title_cols to 0..=0
        assert!(sheet.remove_col_at(7).is_some());
        assert!(sheet.remove_col_at(0).is_some());
        let (tc0, tc1) = sheet
            .page_setup
            .print_title_cols
            .expect("print_title_cols must shrink from 2 to 1 col");
        assert_eq!(
            (sheet.cols.index_of(tc0), sheet.cols.index_of(tc1)),
            (Some(0), Some(0))
        );
        assert_eq!(
            resolve_stable_range(
                sheet.page_setup.print_area.as_ref().unwrap(),
                &sheet.rows,
                &sheet.cols
            ),
            Some(VisualRect::normalized(0, 0, 37, 5))
        );
    }

    #[test]
    fn used_visual_bounds_o1_cache_stays_exact_across_interior_boundary_merge_and_axis_ops() {
        let mut sheet = SheetStore::with_dimensions(SheetId(0), "BoundsCache", 50, 20);
        assert_eq!(sheet.used_visual_bounds(), None);

        // 1. Expand O(1) via exterior cell writes
        sheet.set_value_at(2, 3, CellValue::Number(10.0)).unwrap();
        assert_eq!(sheet.used_visual_bounds(), Some(VisualRect::normalized(2, 3, 2, 3)));
        sheet.set_value_at(20, 12, CellValue::Number(99.0)).unwrap();
        assert_eq!(sheet.used_visual_bounds(), Some(VisualRect::normalized(2, 3, 20, 12)));

        // 2. Interior write + interior clear keep outer horizon (2,3)..(20,12) intact
        sheet.set_value_at(10, 7, CellValue::Number(55.0)).unwrap();
        assert_eq!(sheet.used_visual_bounds(), Some(VisualRect::normalized(2, 3, 20, 12)));
        let (r10, c7) = sheet.cell_ids_at(10, 7).unwrap();
        sheet.clear_cell(r10, c7);
        assert_eq!(sheet.used_visual_bounds(), Some(VisualRect::normalized(2, 3, 20, 12)));

        // 3. Clearing outer bottom-right witness shrinks accurately back to (2,3)..(2,3)
        let (r20, c12) = sheet.cell_ids_at(20, 12).unwrap();
        sheet.set_value(r20, c12, CellValue::Empty);
        assert_eq!(sheet.used_visual_bounds(), Some(VisualRect::normalized(2, 3, 2, 3)));

        // 4. Merge expands horizon and unmerge shrinks back
        let m = MergedRegion::new(
            sheet.rows.id_at(30).unwrap(),
            sheet.cols.id_at(15).unwrap(),
            sheet.rows.id_at(32).unwrap(),
            sheet.cols.id_at(17).unwrap(),
        );
        sheet.add_merge(m).unwrap();
        assert_eq!(sheet.used_visual_bounds(), Some(VisualRect::normalized(2, 3, 32, 17)));
        sheet.unmerge_intersecting(VisualRect::normalized(30, 15, 32, 17));
        assert_eq!(sheet.used_visual_bounds(), Some(VisualRect::normalized(2, 3, 2, 3)));

        // 5. Row insertion shifts (2,3) -> (4,3)
        sheet.insert_rows_at(0, 2, 0).unwrap();
        assert_eq!(sheet.used_visual_bounds(), Some(VisualRect::normalized(4, 3, 4, 3)));

        // 6. aggregate_visual_rect_visible matches full scan and skips hidden rows
        let r5 = sheet.rows.id_at(5).unwrap();
        let r6 = sheet.rows.id_at(6).unwrap();
        sheet.bulk_load_row_numbers(r5, 0, &[10.0, 20.0, 30.0]);
        sheet.bulk_load_row_numbers(r6, 0, &[100.0, 200.0, 300.0]);
        let (mut filled, mut numeric, mut sum, mut min, mut max) =
            (0.0, 0.0, 0.0, f64::INFINITY, f64::NEG_INFINITY);
        sheet.aggregate_visual_rect_visible(
            VisualRect::normalized(0, 0, 50, 19),
            |vr, _| vr == 6, // hide row 6
            &mut filled,
            &mut numeric,
            &mut sum,
            &mut min,
            &mut max,
        );
        assert_eq!((filled, numeric, sum, min, max), (4.0, 4.0, 70.0, 10.0, 30.0));
    }
}

#[cfg(test)]
mod merge_and_formula_clear_tests {
    use super::*;

    #[test]
    fn overlapping_rectangles_are_dropped_as_when_each_is_compared_with_all_before_it() {
        let mut seed = 7u32;
        let mut next = |below: u32| {
            seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
            (seed >> 8) % below
        };
        let (mut clean, mut mixed) = (0, 0);
        for round in 0..4000 {
            let span = 4 + round % 40;
            let rects: Vec<VisualRect> = (0..1 + next(12))
                .map(|_| {
                    let (top_row, left_col) = (next(span), next(span));
                    VisualRect {
                        top_row,
                        left_col,
                        bottom_row: top_row + next(5),
                        right_col: left_col + next(5),
                    }
                })
                .collect();
            let mut kept: Vec<VisualRect> = Vec::new();
            let expected: Vec<bool> = rects
                .iter()
                .map(|&rect| {
                    let stays = !kept.iter().any(|k| k.intersects(rect));
                    kept.extend(stays.then_some(rect));
                    stays
                })
                .collect();
            if expected.contains(&false) {
                mixed += 1;
            } else {
                clean += 1;
            }
            assert_eq!(first_of_overlapping(&rects), expected, "{rects:?}");
        }
        assert!(clean > 500 && mixed > 500, "{clean} {mixed}");
    }

    #[test]
    fn cells_that_lost_their_formula_are_known_back_to_any_recent_epoch() {
        let mut sheet = SheetStore::new(SheetId(0), "S");
        sheet.ensure_grid_size(3, 3).unwrap();
        let (rows, cols) = (sheet.rows.as_slice().to_vec(), sheet.cols.as_slice().to_vec());
        for (i, &col) in cols.iter().enumerate() {
            sheet.set_formula(rows[0], col, Some(FormulaId(i as u32)));
            sheet.set_formula(rows[1], col, Some(FormulaId(10 + i as u32)));
        }
        let start = sheet.formula_clear_epoch();
        assert_eq!(sheet.formulas_cleared_since(start), Some(&[][..]));
        sheet.set_formula(rows[0], cols[0], None);
        let middle = sheet.formula_clear_epoch();
        sheet.set_cell(rows[0], cols[1], CellValue::Number(1.0), None, StyleId::DEFAULT);
        let both = [(rows[0], cols[0]), (rows[0], cols[1])];
        assert_eq!(sheet.formulas_cleared_since(start), Some(&both[..]));
        assert_eq!(sheet.formulas_cleared_since(middle), Some(&both[1..]));

        // A whole row is not listed cell by cell.
        sheet.clear_row_data(rows[1]);
        assert_eq!(sheet.formulas_cleared_since(middle), None);
        let after = sheet.formula_clear_epoch();
        for i in 0..=FormulaClears::MAX_CELLS as u32 {
            sheet.set_formula(rows[2], cols[0], Some(FormulaId(100 + i)));
            sheet.set_formula(rows[2], cols[0], None);
        }
        assert_eq!(sheet.formulas_cleared_since(after), None);
        assert_eq!(sheet.formulas_cleared_since(sheet.formula_clear_epoch()), Some(&[][..]));
    }
}
