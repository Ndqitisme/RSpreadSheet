//! `O(log N)` Fenwick-tree (Binary Indexed Tree) pixel spatial index for up to `1,048,576` rows
//! and `16,384` columns, hidden-axis skipping, visible range queries, and 4-pane Freeze Panes
//! coordinate hit-testing.

use rspreadsheet_model::{
    AxisIndex, SheetStore, StableAxisId, SHEET_COL_HEADER_HEIGHT_PX, SHEET_ROW_HEADER_WIDTH_PX,
    TABLE_COL_HEADER_HEIGHT_PX, TABLE_ROW_HEADER_WIDTH_PX,
};

/// Identifier for one of the 4 Freeze Panes viewports (matching `Rsf1PaneId` in `@rspreadsheet/core`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
#[repr(u8)]
pub enum PaneId {
    /// Frozen rows × frozen columns quadrant (`0`).
    TopLeft = 0,
    /// Frozen rows × scrollable columns quadrant (`1`).
    TopRight = 1,
    /// Scrollable rows × frozen columns quadrant (`2`).
    BottomLeft = 2,
    /// Main scrollable rows × scrollable columns quadrant (`3`, also called `BottomRight`).
    Main = 3,
}

impl PaneId {
    /// Global viewport-level overlay target (`0xFF`).
    pub const GLOBAL_RAW: u8 = 0xFF;

    #[inline]
    pub const fn from_u8(raw: u8) -> Option<Self> {
        match raw {
            0 => Some(Self::TopLeft),
            1 => Some(Self::TopRight),
            2 => Some(Self::BottomLeft),
            3 => Some(Self::Main),
            _ => None,
        }
    }

    #[inline]
    pub const fn as_u8(self) -> u8 {
        self as u8
    }
}

/// Cell hit-test result within one of the 4 Freeze Panes quadrants.
#[derive(Clone, Copy, PartialEq, Debug)]
pub struct PaneHit {
    pub pane: PaneId,
    pub row: u32,
    pub col: u32,
    /// Pixel offset from the left edge of `col` (`0.0 <= offset_in_col_px <= col_width`).
    pub offset_in_col_px: f32,
    /// Pixel offset from the top edge of `row` (`0.0 <= offset_in_row_px <= row_height`).
    pub offset_in_row_px: f32,
}

/// Full canvas hit-test classification when row/column headers are included.
#[derive(Clone, Copy, PartialEq, Debug)]
pub enum CanvasHit {
    /// Top-left select-all corner box `(0..header_w, 0..header_h)`.
    LeadCorner,
    /// Column header cell (`A`, `B`, `C`, ...).
    ColHeader {
        col: u32,
        in_frozen_cols: bool,
        offset_in_col_px: f32,
    },
    /// Row header cell (`1`, `2`, `3`, ...).
    RowHeader {
        row: u32,
        in_frozen_rows: bool,
        offset_in_row_px: f32,
    },
    /// Data cell inside one of the 4 Freeze Panes.
    Cell(PaneHit),
}

/// Inclusive `(first_idx, last_idx)` range along one grid axis (`None` if no visible items intersect).
pub type AxisRange = Option<(u32, u32)>;

/// Visible row/column slice and scroll offset for one active Freeze Pane.
#[derive(Clone, Copy, PartialEq, Debug)]
pub struct PaneVisibleSlice {
    pub pane: PaneId,
    /// Inclusive `(first_row, last_row)` range (`None` if no visible rows exist in this pane).
    pub rows: Option<(u32, u32)>,
    /// Inclusive `(first_col, last_col)` range (`None` if no visible cols exist in this pane).
    pub cols: Option<(u32, u32)>,
    /// Effective horizontal scroll offset subtracted from sheet content X (`0.0` for frozen-col panes).
    pub scroll_off_x: f64,
    /// Effective vertical scroll offset subtracted from sheet content Y (`0.0` for frozen-row panes).
    pub scroll_off_y: f64,
    /// Clip rectangle `(x, y, w, h)` in canvas coordinates.
    pub clip_rect: (f32, f32, f32, f32),
}

/// Multi-pane visible layout summary computed in `O(log R + log C)` for one frame.
#[derive(Clone, PartialEq, Debug)]
pub struct VisibleViewportLayout {
    pub pane_count: u16,
    pub frozen_width_px: f32,
    pub frozen_height_px: f32,
    pub show_frozen_row_shadow: bool,
    pub show_frozen_col_shadow: bool,
    pub panes: Vec<PaneVisibleSlice>,
}

/// 1D Binary Indexed Tree (Fenwick tree) with `u64` prefix sums (overflow-proof across `1,048,576 × 65,535 px`)
/// and single-pass `O(log N)` binary lifting that skips arbitrarily long runs of hidden (`0 px`) entries.
#[derive(Clone, Debug, Default)]
struct FenwickAxis {
    /// 1-indexed Fenwick tree (`len + 1` elements; `tree[0]` unused).
    tree: Vec<u64>,
    /// Effective rendered pixel size (`0` when `hidden == true`).
    effective_sizes: Vec<u16>,
    /// Stored unhidden pixel size so `set_hidden(idx, false)` restores the exact prior metric.
    raw_sizes: Vec<u16>,
    /// Packed visibility bitset (`1` bit = hidden).
    hidden_bits: Vec<u64>,
    /// Cached sum of all `effective_sizes` (`O(1)` total content size).
    total_px: u64,
    /// Highest power of two `<= len` for single-pass `O(log N)` binary lifting.
    top_bit: usize,
}

impl FenwickAxis {
    fn rebuild<Id: StableAxisId>(&mut self, axis: &AxisIndex<Id>) {
        let n = axis.len() as usize;
        let default_px = axis.default_size_px();
        let word_count = n.div_ceil(64);

        self.effective_sizes.clear();
        self.raw_sizes.clear();
        self.hidden_bits.clear();
        self.hidden_bits.resize(word_count, 0);

        if axis.custom_metric_count() == 0 {
            // Fast-path: 0 HashMap lookups across 1,048,576 default-sized rows!
            self.effective_sizes.resize(n, default_px);
            self.raw_sizes.resize(n, default_px);
            if default_px == 0 && n > 0 {
                self.hidden_bits.fill(!0u64);
            }
        } else {
            self.effective_sizes.reserve(n);
            self.raw_sizes.reserve(n);
            for (idx, &id) in axis.as_slice().iter().enumerate() {
                let m = axis.metric_of(id);
                self.raw_sizes.push(m.size_px);
                if m.hidden || m.size_px == 0 {
                    self.hidden_bits[idx / 64] |= 1u64 << (idx % 64);
                    self.effective_sizes.push(0);
                } else {
                    self.effective_sizes.push(m.size_px);
                }
            }
        }

        self.rebuild_tree_in_place();
    }

    fn rebuild_from_raw_slices(&mut self, sizes_px: &[u16], hidden: Option<&[bool]>) {
        let n = sizes_px.len();
        let word_count = n.div_ceil(64);
        self.raw_sizes.clear();
        self.raw_sizes.extend_from_slice(sizes_px);
        self.effective_sizes.clear();
        self.effective_sizes.reserve(n);
        self.hidden_bits.clear();
        self.hidden_bits.resize(word_count, 0);

        for (i, &sz) in sizes_px.iter().enumerate() {
            let is_hid = hidden.and_then(|h| h.get(i)).copied().unwrap_or(false);
            if is_hid || sz == 0 {
                self.hidden_bits[i / 64] |= 1u64 << (i % 64);
                self.effective_sizes.push(0);
            } else {
                self.effective_sizes.push(sz);
            }
        }
        self.rebuild_tree_in_place();
    }

    /// `O(N)` linear-time in-place Fenwick tree construction.
    fn rebuild_tree_in_place(&mut self) {
        let n = self.effective_sizes.len();
        self.tree.clear();
        self.tree.resize(n + 1, 0);

        let mut total = 0u64;
        for i in 1..=n {
            let val = self.effective_sizes[i - 1] as u64;
            total += val;
            self.tree[i] += val;
            let parent = i + (i & i.wrapping_neg());
            if parent <= n {
                self.tree[parent] += self.tree[i];
            }
        }
        self.total_px = total;
        self.top_bit = if n == 0 {
            0
        } else {
            1usize << (usize::BITS - 1 - n.leading_zeros())
        };
    }

    #[inline]
    fn len(&self) -> u32 {
        self.effective_sizes.len() as u32
    }

    #[inline]
    fn is_hidden(&self, idx: u32) -> bool {
        let i = idx as usize;
        if i >= self.effective_sizes.len() {
            return false;
        }
        (self.hidden_bits[i / 64] & (1u64 << (i % 64))) != 0
    }

    #[inline]
    fn effective_size(&self, idx: u32) -> u16 {
        self.effective_sizes.get(idx as usize).copied().unwrap_or(0)
    }

    /// Updates `idx` to rendered pixel size `new_px` in `O(log N)`.
    ///
    /// Passing `new_px == 0` effectively hides `idx` (`effective_size == 0`); passing `new_px > 0`
    /// makes `idx` visible with size `new_px`.
    fn update_effective_size(&mut self, idx: u32, new_px: u16) {
        let i = idx as usize;
        if i >= self.effective_sizes.len() {
            return;
        }
        if new_px > 0 {
            self.raw_sizes[i] = new_px;
            self.hidden_bits[i / 64] &= !(1u64 << (i % 64));
        } else {
            self.hidden_bits[i / 64] |= 1u64 << (i % 64);
        }
        self.apply_delta(i, new_px);
    }

    fn set_hidden(&mut self, idx: u32, hidden: bool) {
        let i = idx as usize;
        if i >= self.effective_sizes.len() {
            return;
        }
        if hidden {
            self.hidden_bits[i / 64] |= 1u64 << (i % 64);
            self.apply_delta(i, 0);
        } else {
            let restored = self.raw_sizes[i];
            if restored > 0 {
                self.hidden_bits[i / 64] &= !(1u64 << (i % 64));
                self.apply_delta(i, restored);
            } else {
                self.hidden_bits[i / 64] |= 1u64 << (i % 64);
                self.apply_delta(i, 0);
            }
        }
    }

    fn apply_delta(&mut self, i: usize, new_effective_px: u16) {
        let old = self.effective_sizes[i];
        if old == new_effective_px {
            return;
        }
        self.effective_sizes[i] = new_effective_px;
        let n = self.effective_sizes.len();
        if new_effective_px >= old {
            let diff = (new_effective_px - old) as u64;
            self.total_px += diff;
            let mut pos = i + 1;
            while pos <= n {
                self.tree[pos] += diff;
                pos += pos & pos.wrapping_neg();
            }
        } else {
            let diff = (old - new_effective_px) as u64;
            self.total_px -= diff;
            let mut pos = i + 1;
            while pos <= n {
                self.tree[pos] -= diff;
                pos += pos & pos.wrapping_neg();
            }
        }
    }

    /// Prefix sum of `effective_sizes[0..count]` in `O(log N)`.
    fn prefix_sum(&self, count: u32) -> u64 {
        let mut idx = (count as usize).min(self.effective_sizes.len());
        let mut sum = 0u64;
        while idx > 0 {
            sum += self.tree[idx];
            idx &= idx - 1;
        }
        sum
    }

    /// Sum of `effective_sizes[start..=end_inclusive]` in `O(log N)`.
    fn range_sum_inclusive(&self, start: u32, end_inclusive: u32) -> u64 {
        if self.effective_sizes.is_empty() || start > end_inclusive {
            return 0;
        }
        let end_excl = end_inclusive.saturating_add(1);
        self.prefix_sum(end_excl)
            .saturating_sub(self.prefix_sum(start))
    }

    /// Finds `(visual_idx, offset_within_item_px)` for pixel coordinate `coord` in `O(log N)`
    /// via single-pass Fenwick binary lifting, skipping any number of consecutive hidden (`0 px`) items!
    fn locate(&self, coord: f64) -> (u32, f32) {
        let n = self.effective_sizes.len();
        if n == 0 || self.total_px == 0 {
            return (0, 0.0);
        }

        let safe = sanitize_scroll_px(coord);

        let total_f64 = self.total_px as f64;
        if safe >= total_f64 {
            // Find the exact last non-hidden item (`effective_size > 0`) in O(log N):
            // maximum `pos` such that `prefix_sum(pos) < total_px`.
            let (last_vis, last_prefix) = self.lift_strict_lt(self.total_px);
            let clamped_off = (safe - (last_prefix as f64))
                .min(self.effective_sizes[last_vis as usize] as f64)
                .max(0.0) as f32;
            return (last_vis, clamped_off);
        }

        // Since `0.0 <= safe < total_px`, the maximum `pos` with `(prefix_sum(pos) as f64) <= safe`
        // mathematically satisfies `pos < n`, `effective_sizes[pos] > 0` (NOT hidden!), and
        // `0.0 <= safe - prefix_sum(pos) < effective_sizes[pos]`.
        let mut pos = 0usize;
        let mut acc = 0u64;
        let mut bit = self.top_bit;
        while bit > 0 {
            let next = pos + bit;
            if next <= n {
                let candidate = acc + self.tree[next];
                if (candidate as f64) <= safe {
                    pos = next;
                    acc = candidate;
                }
            }
            bit >>= 1;
        }
        let offset_within = (safe - (acc as f64)).max(0.0) as f32;
        (pos as u32, offset_within)
    }

    /// Returns `(last_visible_idx, prefix_before_it)` assuming `self.total_px > 0`.
    fn lift_strict_lt(&self, target: u64) -> (u32, u64) {
        let n = self.effective_sizes.len();
        let mut pos = 0usize;
        let mut acc = 0u64;
        let mut bit = self.top_bit;
        while bit > 0 {
            let next = pos + bit;
            if next <= n && acc + self.tree[next] < target {
                pos = next;
                acc += self.tree[next];
            }
            bit >>= 1;
        }
        (pos.min(n.saturating_sub(1)) as u32, acc)
    }

    /// Computes the inclusive visible index range `(first_idx, last_idx)` overlapping pixel window
    /// `[start_px, start_px + span_px)` within index bounds `[min_idx, max_idx_inclusive]`.
    fn visible_window(
        &self,
        start_px: f64,
        span_px: f64,
        min_idx: u32,
        max_idx_inclusive: u32,
    ) -> Option<(u32, u32)> {
        let n = self.len();
        if n == 0
            || self.total_px == 0
            || span_px.is_nan()
            || span_px <= 0.0
            || min_idx >= n
            || min_idx > max_idx_inclusive
        {
            return None;
        }
        let max_clamped = max_idx_inclusive.min(n - 1);
        if self.range_sum_inclusive(min_idx, max_clamped) == 0 {
            return None;
        }

        let s = sanitize_scroll_px(start_px);
        if s >= self.total_px as f64 {
            return None;
        }

        let end_px = (s + span_px - 0.001).max(s);
        let (r0, _) = self.locate(s);
        let (r1, _) = self.locate(end_px);
        let first = r0.max(min_idx);
        let last = r1.min(max_clamped);
        if first > last || self.range_sum_inclusive(first, last) == 0 {
            None
        } else {
            Some((first, last))
        }
    }

    /// Appends `(index, offset_px, size_px)` of the frozen and the scrolled-to entries, `overscan`
    /// pixels past the viewport included, and returns how many of each there are.
    fn push_visible_headers(
        &self,
        frozen: u32,
        scroll: f64,
        viewport: f64,
        overscan: f64,
        out: &mut Vec<f64>,
    ) -> (f64, f64) {
        let mut push = |entries: std::ops::Range<u32>, mut offset: u64| {
            let mut count = 0.0;
            for idx in entries {
                let size = self.effective_size(idx);
                if size > 0 {
                    out.extend([f64::from(idx), offset as f64, f64::from(size)]);
                    offset += u64::from(size);
                    count += 1.0;
                }
            }
            (count, offset as f64)
        };
        let (frozen_count, frozen_px) = push(0..frozen, 0);
        let viewport = finite_px(viewport);
        if viewport <= frozen_px || self.len() <= frozen {
            return (frozen_count, 0.0);
        }
        let start = frozen_px + finite_px(scroll);
        let first = self.locate(start).0.max(frozen);
        let last = self.locate(start + (viewport - frozen_px) + overscan).0.min(self.len() - 1);
        (frozen_count, push(first..last + 1, self.prefix_sum(first)).0)
    }
}

/// Computes the standard row header width in pixels (`44px` Sheet / `40px` Table, auto-expanding by
/// `7px` per extra digit when `row_count >= 100,000` per `docs/DESIGN.md` §4.2).
#[inline]
pub fn default_row_header_width_px(row_count: u32, table_mode: bool) -> f32 {
    let base: u32 = if table_mode {
        TABLE_ROW_HEADER_WIDTH_PX as u32
    } else {
        SHEET_ROW_HEADER_WIDTH_PX as u32
    };
    let digits = decimal_digits_u32(row_count.max(1));
    let expanded = if digits > 5 {
        base + (digits - 5) * 7
    } else {
        base
    };
    expanded as f32
}

/// Computes the standard column header height in pixels (`28px` Sheet / `32px` Table per `docs/DESIGN.md` §4.2).
#[inline]
pub const fn default_col_header_height_px(table_mode: bool) -> f32 {
    if table_mode {
        TABLE_COL_HEADER_HEIGHT_PX as f32
    } else {
        SHEET_COL_HEADER_HEIGHT_PX as f32
    }
}

/// A pixel length from the page, `0` when it is negative or no finite number.
#[inline]
fn finite_px(px: f64) -> f64 {
    if px.is_finite() { px.max(0.0) } else { 0.0 }
}

#[inline]
fn sanitize_scroll_px(coord: f64) -> f64 {
    if coord.is_nan() || coord <= 0.0 {
        0.0
    } else {
        coord
    }
}

#[inline]
const fn decimal_digits_u32(mut n: u32) -> u32 {
    let mut d = 1;
    while n >= 10 {
        n /= 10;
        d += 1;
    }
    d
}

/// `O(log N)` 2D Fenwick pixel spatial index for worksheet rows (`<= 1,048,576`) and columns (`<= 16,384`),
/// supporting hidden rows/columns (`0 px`), dynamic resizing, visible range slicing, and 4-pane Freeze Panes hit-testing.
#[derive(Clone, Debug, Default)]
pub struct ViewportSpatialIndex {
    row_bit: FenwickAxis,
    col_bit: FenwickAxis,
    frozen_rows: u32,
    frozen_cols: u32,
}

impl ViewportSpatialIndex {
    /// Creates an empty spatial index. Call [`Self::rebuild_from_sheet`] to populate from a [`SheetStore`].
    pub fn new() -> Self {
        Self::default()
    }

    /// Creates and populates a spatial index directly from `sheet` in `O(R + C)`.
    pub fn from_sheet(sheet: &SheetStore) -> Self {
        let mut idx = Self::new();
        idx.rebuild_from_sheet(sheet);
        idx
    }

    /// Creates a spatial index from explicit row height and column width slices (handy for standalone layout tests).
    pub fn from_dimensions(
        row_heights_px: &[u16],
        col_widths_px: &[u16],
        frozen_rows: u32,
        frozen_cols: u32,
    ) -> Self {
        let mut idx = Self::new();
        idx.row_bit.rebuild_from_raw_slices(row_heights_px, None);
        idx.col_bit.rebuild_from_raw_slices(col_widths_px, None);
        idx.frozen_rows = frozen_rows.min(idx.row_count());
        idx.frozen_cols = frozen_cols.min(idx.col_count());
        idx
    }

    /// Rebuilds both row and column Fenwick trees from `sheet` in `O(R + C)` time.
    pub fn rebuild_from_sheet(&mut self, sheet: &SheetStore) {
        self.row_bit.rebuild(&sheet.rows);
        self.col_bit.rebuild(&sheet.cols);
        self.frozen_rows = sheet.frozen_rows.min(self.row_count());
        self.frozen_cols = sheet.frozen_cols.min(self.col_count());
    }

    /// Updates Freeze Panes row/column split counts (clamped to axis lengths).
    #[inline]
    pub fn set_freeze_panes(&mut self, frozen_rows: u32, frozen_cols: u32) {
        self.frozen_rows = frozen_rows.min(self.row_count());
        self.frozen_cols = frozen_cols.min(self.col_count());
    }

    /// Updates the rendered height of `visual_row` in `O(log R)` (`new_px == 0` hides the row).
    #[inline]
    pub fn update_row_height(&mut self, visual_row: u32, new_px: u16) {
        self.row_bit.update_effective_size(visual_row, new_px);
    }

    /// Updates the rendered width of `visual_col` in `O(log C)` (`new_px == 0` hides the column).
    #[inline]
    pub fn update_col_width(&mut self, visual_col: u32, new_px: u16) {
        self.col_bit.update_effective_size(visual_col, new_px);
    }

    /// Toggles visibility of `visual_row` in `O(log R)`, restoring its prior height when unhidden.
    #[inline]
    pub fn set_row_hidden(&mut self, visual_row: u32, hidden: bool) {
        self.row_bit.set_hidden(visual_row, hidden);
    }

    #[inline]
    pub fn row_count(&self) -> u32 {
        self.row_bit.len()
    }

    #[inline]
    pub fn col_count(&self) -> u32 {
        self.col_bit.len()
    }

    #[inline]
    pub fn frozen_rows(&self) -> u32 {
        self.frozen_rows
    }

    #[inline]
    pub fn frozen_cols(&self) -> u32 {
        self.frozen_cols
    }

    /// Total rendered content height across all visible rows (`O(1)`).
    #[inline]
    pub fn total_height_px(&self) -> u64 {
        self.row_bit.total_px
    }

    /// Total rendered content width across all visible columns (`O(1)`).
    #[inline]
    pub fn total_width_px(&self) -> u64 {
        self.col_bit.total_px
    }

    /// Total rendered height of frozen top rows `0..frozen_rows` (`O(log R)`).
    #[inline]
    pub fn frozen_height_px(&self) -> u64 {
        self.row_bit.prefix_sum(self.frozen_rows)
    }

    /// Total rendered width of frozen left columns `0..frozen_cols` (`O(log C)`).
    #[inline]
    pub fn frozen_width_px(&self) -> u64 {
        self.col_bit.prefix_sum(self.frozen_cols)
    }

    /// Effective rendered height of `visual_row` (`0` if hidden or out of bounds).
    #[inline]
    pub fn row_height_px(&self, visual_row: u32) -> u16 {
        self.row_bit.effective_size(visual_row)
    }

    /// Effective rendered width of `visual_col` (`0` if hidden or out of bounds).
    #[inline]
    pub fn col_width_px(&self, visual_col: u32) -> u16 {
        self.col_bit.effective_size(visual_col)
    }

    #[inline]
    pub fn is_row_hidden(&self, visual_row: u32) -> bool {
        self.row_bit.is_hidden(visual_row)
    }

    #[inline]
    pub fn is_col_hidden(&self, visual_col: u32) -> bool {
        self.col_bit.is_hidden(visual_col)
    }

    /// Visible column and row headers for one scroll position, in a single flat array:
    /// `[frozen_cols, scroll_cols, frozen_rows, scroll_rows, ...triples(index, offset_px, size_px)]`.
    #[must_use]
    pub fn visible_axis_layout(&self, scroll_x: f64, scroll_y: f64, vw: f64, vh: f64) -> Vec<f64> {
        let mut out = Vec::with_capacity(4 + 3 * 64);
        out.extend_from_slice(&[0.0; 4]);
        (out[0], out[1]) =
            self.col_bit
                .push_visible_headers(self.frozen_cols, scroll_x, vw, 120.0, &mut out);
        (out[2], out[3]) =
            self.row_bit
                .push_visible_headers(self.frozen_rows, scroll_y, vh, 30.0, &mut out);
        out
    }

    /// Cumulative Y offset of the top edge of `visual_row` in `O(log R)`.
    #[inline]
    pub fn row_offset_px(&self, visual_row: u32) -> u64 {
        self.row_bit.prefix_sum(visual_row)
    }

    /// Cumulative X offset of the left edge of `visual_col` in `O(log C)`.
    #[inline]
    pub fn col_offset_px(&self, visual_col: u32) -> u64 {
        self.col_bit.prefix_sum(visual_col)
    }

    /// Total pixel height of `start_row..=end_row_inclusive` in `O(log R)`.
    #[inline]
    pub fn range_height_px(&self, start_row: u32, end_row_inclusive: u32) -> u64 {
        self.row_bit
            .range_sum_inclusive(start_row, end_row_inclusive)
    }

    /// Total pixel width of `start_col..=end_col_inclusive` in `O(log C)`.
    #[inline]
    pub fn range_width_px(&self, start_col: u32, end_col_inclusive: u32) -> u64 {
        self.col_bit
            .range_sum_inclusive(start_col, end_col_inclusive)
    }

    /// Maps content Y coordinate `scroll_y` to `(visual_row, offset_within_row_px)` in `O(log R)`,
    /// automatically skipping hidden (`0 px`) rows.
    #[inline]
    pub fn row_at_y(&self, scroll_y: f64) -> (u32, f32) {
        self.row_bit.locate(scroll_y)
    }

    /// Maps content X coordinate `scroll_x` to `(visual_col, offset_within_col_px)` in `O(log C)`,
    /// automatically skipping hidden (`0 px`) columns.
    #[inline]
    pub fn col_at_x(&self, scroll_x: f64) -> (u32, f32) {
        self.col_bit.locate(scroll_x)
    }

    /// Computes inclusive visible `(rows, cols)` for a simple
    /// un-frozen content window `[scroll_x..scroll_x+viewport_w, scroll_y..scroll_y+viewport_h)`.
    pub fn visible_range(
        &self,
        scroll_x: f64,
        scroll_y: f64,
        viewport_w: f32,
        viewport_h: f32,
    ) -> (AxisRange, AxisRange) {
        let rows = self.row_bit.visible_window(
            scroll_y,
            (viewport_h as f64).max(0.0),
            0,
            self.row_count().saturating_sub(1),
        );
        let cols = self.col_bit.visible_window(
            scroll_x,
            (viewport_w as f64).max(0.0),
            0,
            self.col_count().saturating_sub(1),
        );
        (rows, cols)
    }

    /// Computes the complete 1-, 2-, or 4-pane Freeze Panes layout for `(scroll_x, scroll_y, viewport_w, viewport_h)`
    /// with optional `(origin_x_px, origin_y_px)` header offsets (`0.0, 0.0` for pure content space).
    pub fn visible_panes(
        &self,
        scroll_x: f64,
        scroll_y: f64,
        viewport_w: f32,
        viewport_h: f32,
        origin_x_px: f32,
        origin_y_px: f32,
    ) -> VisibleViewportLayout {
        let raw_sx = sanitize_scroll_px(scroll_x);
        let raw_sy = sanitize_scroll_px(scroll_y);
        let vw = finite_px(f64::from(viewport_w)) as f32;
        let vh = finite_px(f64::from(viewport_h)) as f32;
        let ox = if origin_x_px.is_finite() {
            origin_x_px.max(0.0)
        } else {
            0.0
        };
        let oy = if origin_y_px.is_finite() {
            origin_y_px.max(0.0)
        } else {
            0.0
        };

        let total_w_u64 = self.total_width_px();
        let total_h_u64 = self.total_height_px();
        let f_w_u64 = self.frozen_width_px();
        let f_h_u64 = self.frozen_height_px();

        let all_cols_frozen = self.frozen_cols > 0 && total_w_u64 > 0 && f_w_u64 >= total_w_u64;
        let all_rows_frozen = self.frozen_rows > 0 && total_h_u64 > 0 && f_h_u64 >= total_h_u64;

        // Only split into frozen vs scrollable quadrants when BOTH a non-empty frozen region AND
        // a non-empty scrollable region exist along that axis. When 100% of visible rows/cols are
        // frozen (`frozen >= count` or remaining rows/cols are all hidden), keep everything stationary
        // inside a single unsplit axis (`sx/sy = 0`, `pane_count` without phantom `None` panes, no scroll shadow).
        let has_frozen_cols = self.frozen_cols > 0 && f_w_u64 > 0 && f_w_u64 < total_w_u64;
        let has_frozen_rows = self.frozen_rows > 0 && f_h_u64 > 0 && f_h_u64 < total_h_u64;

        let sx = if all_cols_frozen { 0.0 } else { raw_sx };
        let sy = if all_rows_frozen { 0.0 } else { raw_sy };

        let f_w = if has_frozen_cols { f_w_u64 as f32 } else { 0.0 };
        let f_h = if has_frozen_rows { f_h_u64 as f32 } else { 0.0 };

        let pane_count: u16 = match (has_frozen_rows, has_frozen_cols) {
            (true, true) => 4,
            (true, false) | (false, true) => 2,
            (false, false) => 1,
        };

        let frozen_x = ox + f_w;
        let frozen_y = oy + f_h;
        let main_w = (vw - frozen_x).max(0.0);
        let main_h = (vh - frozen_y).max(0.0);

        let frozen_row_range = if has_frozen_rows {
            self.row_bit.visible_window(
                0.0,
                (f_h.min((vh - oy).max(0.0))) as f64,
                0,
                self.frozen_rows - 1,
            )
        } else {
            None
        };
        let frozen_col_range = if has_frozen_cols {
            self.col_bit.visible_window(
                0.0,
                (f_w.min((vw - ox).max(0.0))) as f64,
                0,
                self.frozen_cols - 1,
            )
        } else {
            None
        };

        let scroll_row_start = if has_frozen_rows { self.frozen_rows } else { 0 };
        let scroll_col_start = if has_frozen_cols { self.frozen_cols } else { 0 };

        let scroll_rows = if self.row_count() > scroll_row_start {
            self.row_bit.visible_window(
                (if has_frozen_rows { f_h_u64 as f64 } else { 0.0 }) + sy,
                main_h as f64,
                scroll_row_start,
                self.row_count() - 1,
            )
        } else {
            None
        };
        let scroll_cols = if self.col_count() > scroll_col_start {
            self.col_bit.visible_window(
                (if has_frozen_cols { f_w_u64 as f64 } else { 0.0 }) + sx,
                main_w as f64,
                scroll_col_start,
                self.col_count() - 1,
            )
        } else {
            None
        };

        let mut panes = Vec::with_capacity(pane_count as usize);
        if has_frozen_rows && has_frozen_cols {
            panes.push(PaneVisibleSlice {
                pane: PaneId::TopLeft,
                rows: frozen_row_range,
                cols: frozen_col_range,
                scroll_off_x: 0.0,
                scroll_off_y: 0.0,
                clip_rect: (
                    ox,
                    oy,
                    f_w.min((vw - ox).max(0.0)),
                    f_h.min((vh - oy).max(0.0)),
                ),
            });
        }
        if has_frozen_rows {
            panes.push(PaneVisibleSlice {
                pane: PaneId::TopRight,
                rows: frozen_row_range,
                cols: scroll_cols,
                scroll_off_x: sx,
                scroll_off_y: 0.0,
                clip_rect: (frozen_x, oy, main_w, f_h.min((vh - oy).max(0.0))),
            });
        }
        if has_frozen_cols {
            panes.push(PaneVisibleSlice {
                pane: PaneId::BottomLeft,
                rows: scroll_rows,
                cols: frozen_col_range,
                scroll_off_x: 0.0,
                scroll_off_y: sy,
                clip_rect: (ox, frozen_y, f_w.min((vw - ox).max(0.0)), main_h),
            });
        }
        panes.push(PaneVisibleSlice {
            pane: PaneId::Main,
            rows: scroll_rows,
            cols: scroll_cols,
            scroll_off_x: sx,
            scroll_off_y: sy,
            clip_rect: (frozen_x, frozen_y, main_w, main_h),
        });

        VisibleViewportLayout {
            pane_count,
            frozen_width_px: f_w,
            frozen_height_px: f_h,
            show_frozen_row_shadow: has_frozen_rows && sy > 0.0,
            show_frozen_col_shadow: has_frozen_cols && sx > 0.0,
            panes,
        }
    }

    /// Hit-tests a grid-relative point `(x_px, y_px)` (`(0, 0)` = top-left of the cell area, excluding headers)
    /// across all 4 Freeze Panes (`TopLeft`, `TopRight`, `BottomLeft`, `Main`) in `O(log R + log C)`.
    ///
    /// Returns `None` if `(x_px, y_px)` lies outside `[0..viewport_w, 0..viewport_h)`, if the grid is empty,
    /// or if the scrolled target coordinate exceeds the total visible content dimensions.
    pub fn hit_test(
        &self,
        x_px: f32,
        y_px: f32,
        scroll_x: f64,
        scroll_y: f64,
        viewport_w: f32,
        viewport_h: f32,
    ) -> Option<PaneHit> {
        if !x_px.is_finite()
            || !y_px.is_finite()
            || !viewport_w.is_finite()
            || !viewport_h.is_finite()
            || x_px < 0.0
            || y_px < 0.0
            || x_px >= viewport_w
            || y_px >= viewport_h
            || self.total_width_px() == 0
            || self.total_height_px() == 0
        {
            return None;
        }

        let total_w_u64 = self.total_width_px();
        let total_h_u64 = self.total_height_px();
        let f_w_u64 = self.frozen_width_px();
        let f_h_u64 = self.frozen_height_px();

        let all_cols_frozen = self.frozen_cols > 0 && f_w_u64 >= total_w_u64;
        let all_rows_frozen = self.frozen_rows > 0 && f_h_u64 >= total_h_u64;
        let has_col_split = self.frozen_cols > 0 && f_w_u64 > 0 && f_w_u64 < total_w_u64;
        let has_row_split = self.frozen_rows > 0 && f_h_u64 > 0 && f_h_u64 < total_h_u64;

        let sx = if all_cols_frozen {
            0.0
        } else {
            sanitize_scroll_px(scroll_x)
        };
        let sy = if all_rows_frozen {
            0.0
        } else {
            sanitize_scroll_px(scroll_y)
        };

        let in_frozen_cols = has_col_split && (x_px as f64) < (f_w_u64 as f64);
        let in_frozen_rows = has_row_split && (y_px as f64) < (f_h_u64 as f64);

        let (pane, sheet_x, sheet_y) = match (in_frozen_rows, in_frozen_cols) {
            (true, true) => (PaneId::TopLeft, x_px as f64, y_px as f64),
            (true, false) => (PaneId::TopRight, (x_px as f64) + sx, y_px as f64),
            (false, true) => (PaneId::BottomLeft, x_px as f64, (y_px as f64) + sy),
            (false, false) => (PaneId::Main, (x_px as f64) + sx, (y_px as f64) + sy),
        };

        if sheet_x >= total_w_u64 as f64 || sheet_y >= total_h_u64 as f64 {
            return None;
        }

        let (col, offset_in_col_px) = self.col_at_x(sheet_x);
        let (row, offset_in_row_px) = self.row_at_y(sheet_y);

        Some(PaneHit {
            pane,
            row,
            col,
            offset_in_col_px,
            offset_in_row_px,
        })
    }

    /// Hit-tests a full canvas point `(canvas_x_px, canvas_y_px)` including row/column header strips
    /// (`header_w_px`, `header_h_px`).
    #[allow(clippy::too_many_arguments)]
    pub fn hit_test_canvas(
        &self,
        canvas_x_px: f32,
        canvas_y_px: f32,
        scroll_x: f64,
        scroll_y: f64,
        viewport_w: f32,
        viewport_h: f32,
        header_w_px: f32,
        header_h_px: f32,
    ) -> Option<CanvasHit> {
        if !canvas_x_px.is_finite()
            || !canvas_y_px.is_finite()
            || !viewport_w.is_finite()
            || !viewport_h.is_finite()
            || !header_w_px.is_finite()
            || !header_h_px.is_finite()
            || canvas_x_px < 0.0
            || canvas_y_px < 0.0
            || canvas_x_px >= viewport_w
            || canvas_y_px >= viewport_h
        {
            return None;
        }

        let hw = header_w_px.max(0.0);
        let hh = header_h_px.max(0.0);
        let in_row_hdr = canvas_x_px < hw;
        let in_col_hdr = canvas_y_px < hh;

        if in_row_hdr && in_col_hdr {
            return Some(CanvasHit::LeadCorner);
        }

        let total_w_u64 = self.total_width_px();
        let total_h_u64 = self.total_height_px();
        let f_w_u64 = self.frozen_width_px();
        let f_h_u64 = self.frozen_height_px();

        let sx = if self.frozen_cols > 0 && total_w_u64 > 0 && f_w_u64 >= total_w_u64 {
            0.0
        } else {
            sanitize_scroll_px(scroll_x)
        };
        let sy = if self.frozen_rows > 0 && total_h_u64 > 0 && f_h_u64 >= total_h_u64 {
            0.0
        } else {
            sanitize_scroll_px(scroll_y)
        };

        if in_col_hdr {
            if total_w_u64 == 0 {
                return None;
            }
            let grid_x = (canvas_x_px as f64) - (hw as f64);
            let has_col_split = self.frozen_cols > 0 && f_w_u64 > 0 && f_w_u64 < total_w_u64;
            let in_frozen_cols = has_col_split && grid_x < (f_w_u64 as f64);
            let sheet_x = if in_frozen_cols { grid_x } else { grid_x + sx };
            if sheet_x >= total_w_u64 as f64 {
                return None;
            }
            let (col, offset_in_col_px) = self.col_at_x(sheet_x);
            return Some(CanvasHit::ColHeader {
                col,
                in_frozen_cols,
                offset_in_col_px,
            });
        }

        if in_row_hdr {
            if total_h_u64 == 0 {
                return None;
            }
            let grid_y = (canvas_y_px as f64) - (hh as f64);
            let has_row_split = self.frozen_rows > 0 && f_h_u64 > 0 && f_h_u64 < total_h_u64;
            let in_frozen_rows = has_row_split && grid_y < (f_h_u64 as f64);
            let sheet_y = if in_frozen_rows { grid_y } else { grid_y + sy };
            if sheet_y >= total_h_u64 as f64 {
                return None;
            }
            let (row, offset_in_row_px) = self.row_at_y(sheet_y);
            return Some(CanvasHit::RowHeader {
                row,
                in_frozen_rows,
                offset_in_row_px,
            });
        }

        self.hit_test(
            canvas_x_px - hw,
            canvas_y_px - hh,
            sx,
            sy,
            (viewport_w - hw).max(0.0),
            (viewport_h - hh).max(0.0),
        )
        .map(CanvasHit::Cell)
    }
}
