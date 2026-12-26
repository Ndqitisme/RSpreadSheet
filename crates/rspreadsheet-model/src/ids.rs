//! Stable identifiers and A1 coordinate utilities for sheets, rows, columns, strings, styles, and formulas.

use std::fmt;

/// Maximum 24-bit peer identifier encoded in [`RowId`] and [`ColId`].
pub const MAX_PEER_ID: u32 = (1 << 24) - 1;

/// Maximum 40-bit per-peer local sequence number encoded in [`RowId`] and [`ColId`].
pub const MAX_SEQ: u64 = (1u64 << 40) - 1;

/// Number of bits reserved for the local sequence number in a 64-bit axis ID.
pub const SEQ_BITS: u32 = 40;

/// Excel maximum row count per worksheet (`1,048,576`).
pub const EXCEL_MAX_ROWS: u32 = 1_048_576;

/// Excel maximum column count per worksheet (`16,384`, column `XFD`).
pub const EXCEL_MAX_COLS: u32 = 16_384;

/// Stable worksheet identifier within a [`crate::Workbook`].
#[derive(Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord, Debug, Default)]
pub struct SheetId(pub u16);

impl SheetId {
    #[inline]
    pub const fn new(raw: u16) -> Self {
        Self(raw)
    }

    #[inline]
    pub const fn raw(self) -> u16 {
        self.0
    }
}

/// Stable 64-bit row identifier encoded as `(peer_id_24bit << 40) | local_seq_40bit`.
///
/// Peer `0` is reserved for static initial rows or rows loaded from `.xlsx`/`.csv`/`.xls`.
#[derive(Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord, Debug, Default)]
pub struct RowId(pub u64);

impl RowId {
    pub const INVALID: Self = Self(0);
    /// In a [`StableRange`]: the first row of the sheet, whichever it is.
    pub const FIRST: Self = Self(0);
    /// In a [`StableRange`]: the last row Excel allows, so the range covers every row added later.
    pub const LAST: Self = Self(u64::MAX);

    /// Encodes `(peer_id & 0xFF_FFFF) << 40 | (seq & 0xFF_FFFF_FFFF)`.
    #[inline]
    pub const fn new(peer_id: u32, seq: u64) -> Self {
        let peer_part = ((peer_id & MAX_PEER_ID) as u64) << SEQ_BITS;
        let seq_part = seq & MAX_SEQ;
        Self(peer_part | seq_part)
    }

    /// Checked constructor returning `None` if `peer_id > MAX_PEER_ID` or `seq > MAX_SEQ`.
    #[inline]
    pub const fn try_new(peer_id: u32, seq: u64) -> Option<Self> {
        if peer_id > MAX_PEER_ID || seq > MAX_SEQ {
            None
        } else {
            Some(Self::new(peer_id, seq))
        }
    }

    #[inline]
    pub const fn from_raw(raw: u64) -> Self {
        Self(raw)
    }

    #[inline]
    pub const fn raw(self) -> u64 {
        self.0
    }

    #[inline]
    pub const fn peer_id(self) -> u32 {
        ((self.0 >> SEQ_BITS) & (MAX_PEER_ID as u64)) as u32
    }

    #[inline]
    pub const fn seq(self) -> u64 {
        self.0 & MAX_SEQ
    }
}

/// Stable 64-bit column identifier encoded as `(peer_id_24bit << 40) | local_seq_40bit`.
///
/// Peer `0` is reserved for static initial columns or columns loaded from `.xlsx`/`.csv`/`.xls`.
#[derive(Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord, Debug, Default)]
pub struct ColId(pub u64);

impl ColId {
    pub const INVALID: Self = Self(0);
    /// In a [`StableRange`]: the first column of the sheet, whichever it is.
    pub const FIRST: Self = Self(0);
    /// In a [`StableRange`]: the last column Excel allows, so the range covers every column added later.
    pub const LAST: Self = Self(u64::MAX);

    /// Encodes `(peer_id & 0xFF_FFFF) << 40 | (seq & 0xFF_FFFF_FFFF)`.
    #[inline]
    pub const fn new(peer_id: u32, seq: u64) -> Self {
        let peer_part = ((peer_id & MAX_PEER_ID) as u64) << SEQ_BITS;
        let seq_part = seq & MAX_SEQ;
        Self(peer_part | seq_part)
    }

    /// Checked constructor returning `None` if `peer_id > MAX_PEER_ID` or `seq > MAX_SEQ`.
    #[inline]
    pub const fn try_new(peer_id: u32, seq: u64) -> Option<Self> {
        if peer_id > MAX_PEER_ID || seq > MAX_SEQ {
            None
        } else {
            Some(Self::new(peer_id, seq))
        }
    }

    #[inline]
    pub const fn from_raw(raw: u64) -> Self {
        Self(raw)
    }

    #[inline]
    pub const fn raw(self) -> u64 {
        self.0
    }

    #[inline]
    pub const fn peer_id(self) -> u32 {
        ((self.0 >> SEQ_BITS) & (MAX_PEER_ID as u64)) as u32
    }

    #[inline]
    pub const fn seq(self) -> u64 {
        self.0 & MAX_SEQ
    }
}

/// Common trait implemented by 64-bit stable axis identifiers ([`RowId`] and [`ColId`]).
pub trait StableAxisId: Copy + Eq + std::hash::Hash + Ord + fmt::Debug {
    fn from_peer_seq(peer_id: u32, seq: u64) -> Self;
    fn try_from_peer_seq(peer_id: u32, seq: u64) -> Option<Self>;
    fn peer_id(self) -> u32;
    fn seq(self) -> u64;
    fn raw(self) -> u64;
    fn from_raw(raw: u64) -> Self;
}

impl StableAxisId for RowId {
    #[inline]
    fn from_peer_seq(peer_id: u32, seq: u64) -> Self {
        Self::new(peer_id, seq)
    }

    #[inline]
    fn try_from_peer_seq(peer_id: u32, seq: u64) -> Option<Self> {
        Self::try_new(peer_id, seq)
    }

    #[inline]
    fn peer_id(self) -> u32 {
        Self::peer_id(self)
    }

    #[inline]
    fn seq(self) -> u64 {
        Self::seq(self)
    }

    #[inline]
    fn raw(self) -> u64 {
        Self::raw(self)
    }

    #[inline]
    fn from_raw(raw: u64) -> Self {
        Self(raw)
    }
}

impl StableAxisId for ColId {
    #[inline]
    fn from_peer_seq(peer_id: u32, seq: u64) -> Self {
        Self::new(peer_id, seq)
    }

    #[inline]
    fn try_from_peer_seq(peer_id: u32, seq: u64) -> Option<Self> {
        Self::try_new(peer_id, seq)
    }

    #[inline]
    fn peer_id(self) -> u32 {
        Self::peer_id(self)
    }

    #[inline]
    fn seq(self) -> u64 {
        Self::seq(self)
    }

    #[inline]
    fn raw(self) -> u64 {
        Self::raw(self)
    }

    #[inline]
    fn from_raw(raw: u64) -> Self {
        Self(raw)
    }
}

/// Interned cell style identifier (`0` is always the default cell style).
#[derive(Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord, Debug, Default)]
pub struct StyleId(pub u16);

impl StyleId {
    pub const DEFAULT: Self = Self(0);

    #[inline]
    pub const fn is_default(self) -> bool {
        self.0 == 0
    }
}

/// Interned string identifier in [`crate::StringInterner`].
#[derive(Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord, Debug, Default)]
pub struct StringId(pub u32);

/// Interned formula AST identifier managed by the calculation engine.
#[derive(Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord, Debug, Default)]
pub struct FormulaId(pub u32);

/// Stable cell coordinate anchored to `(SheetId, RowId, ColId)`.
#[derive(Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord, Debug)]
pub struct CellCoord {
    pub sheet: SheetId,
    pub row: RowId,
    pub col: ColId,
}

impl CellCoord {
    #[inline]
    pub const fn new(sheet: SheetId, row: RowId, col: ColId) -> Self {
        Self { sheet, row, col }
    }
}

/// Rectangular cell range anchored by stable [`RowId`] and [`ColId`] endpoints.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct StableRange {
    pub start_row: RowId,
    pub start_col: ColId,
    pub end_row: RowId,
    pub end_col: ColId,
}

impl StableRange {
    #[inline]
    pub const fn new(start_row: RowId, start_col: ColId, end_row: RowId, end_col: ColId) -> Self {
        Self {
            start_row,
            start_col,
            end_row,
            end_col,
        }
    }

    #[inline]
    pub const fn single(row: RowId, col: ColId) -> Self {
        Self::new(row, col, row, col)
    }
}

/// Zero-based visual cell rectangle `(top_row..=bottom_row, left_col..=right_col)`.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct VisualRect {
    pub top_row: u32,
    pub left_col: u32,
    pub bottom_row: u32,
    pub right_col: u32,
}

impl VisualRect {
    #[inline]
    pub fn normalized(r1: u32, c1: u32, r2: u32, c2: u32) -> Self {
        Self {
            top_row: r1.min(r2),
            left_col: c1.min(c2),
            bottom_row: r1.max(r2),
            right_col: c1.max(c2),
        }
    }

    #[inline]
    pub const fn row_span(self) -> u32 {
        if self.bottom_row < self.top_row {
            0
        } else {
            (self.bottom_row - self.top_row).saturating_add(1)
        }
    }

    #[inline]
    pub const fn col_span(self) -> u32 {
        if self.right_col < self.left_col {
            0
        } else {
            (self.right_col - self.left_col).saturating_add(1)
        }
    }

    #[inline]
    pub const fn is_single_cell(self) -> bool {
        self.top_row == self.bottom_row && self.left_col == self.right_col
    }

    #[inline]
    pub const fn contains(self, visual_row: u32, visual_col: u32) -> bool {
        visual_row >= self.top_row
            && visual_row <= self.bottom_row
            && visual_col >= self.left_col
            && visual_col <= self.right_col
    }

    /// The parts of `self` outside `cut`, as up to four rectangles.
    pub fn minus(self, cut: Self) -> Vec<Self> {
        if !self.intersects(cut) {
            return vec![self];
        }
        let mut out = Vec::new();
        let (top, bottom) = (self.top_row.max(cut.top_row), self.bottom_row.min(cut.bottom_row));
        if self.top_row < top {
            out.push(Self { bottom_row: top - 1, ..self });
        }
        if self.left_col < cut.left_col {
            out.push(Self { top_row: top, bottom_row: bottom, right_col: cut.left_col - 1, ..self });
        }
        if self.right_col > cut.right_col {
            out.push(Self { top_row: top, bottom_row: bottom, left_col: cut.right_col + 1, ..self });
        }
        if self.bottom_row > bottom {
            out.push(Self { top_row: bottom + 1, ..self });
        }
        out
    }

    #[inline]
    pub const fn intersects(self, other: Self) -> bool {
        self.top_row <= self.bottom_row
            && self.left_col <= self.right_col
            && other.top_row <= other.bottom_row
            && other.left_col <= other.right_col
            && self.left_col <= other.right_col
            && other.left_col <= self.right_col
            && self.top_row <= other.bottom_row
            && other.top_row <= self.bottom_row
    }
}

/// Converts a zero-based column index (`0 -> "A"`, `25 -> "Z"`, `26 -> "AA"`, `16383 -> "XFD"`)
/// into uppercase Excel column letters.
pub fn col_index_to_letters(mut col: u32) -> String {
    let mut buf = [0u8; 8];
    let mut pos = buf.len();
    loop {
        pos -= 1;
        buf[pos] = b'A' + (col % 26) as u8;
        if col < 26 {
            break;
        }
        col = (col / 26) - 1;
    }
    String::from_utf8_lossy(&buf[pos..]).into_owned()
}

/// Parses Excel column letters (`"A" -> Some(0)`, `"Z" -> Some(25)`, `"AA" -> Some(26)`)
/// case-insensitively into a zero-based column index.
pub fn col_letters_to_index(letters: &str) -> Option<u32> {
    if letters.is_empty() {
        return None;
    }
    let mut acc: u32 = 0;
    for &b in letters.as_bytes() {
        let upper = b.to_ascii_uppercase();
        if !upper.is_ascii_uppercase() {
            return None;
        }
        let digit = (upper - b'A') as u32 + 1;
        acc = acc.checked_mul(26)?.checked_add(digit)?;
    }
    Some(acc - 1)
}

/// Formats a zero-based `(visual_row, visual_col)` pair into an A1 reference such as `"A1"` or `"$B$12"`.
pub fn format_a1(visual_row: u32, visual_col: u32, abs_row: bool, abs_col: bool) -> String {
    let col_str = col_index_to_letters(visual_col);
    let mut out = String::with_capacity(col_str.len() + 10);
    if abs_col {
        out.push('$');
    }
    out.push_str(&col_str);
    if abs_row {
        out.push('$');
    }
    out.push_str(&(visual_row as u64 + 1).to_string());
    out
}

/// Parses an A1 cell token (`"A1"`, `"$C$10"`, `"xfd1048576"`) into `(visual_row, visual_col, abs_row, abs_col)`.
pub fn parse_a1_cell(token: &str) -> Option<(u32, u32, bool, bool)> {
    let bytes = token.as_bytes();
    let mut idx = 0;
    let abs_col = if bytes.get(idx) == Some(&b'$') {
        idx += 1;
        true
    } else {
        false
    };
    let col_start = idx;
    while idx < bytes.len() && bytes[idx].is_ascii_alphabetic() {
        idx += 1;
    }
    if idx == col_start {
        return None;
    }
    let col = col_letters_to_index(&token[col_start..idx])?;

    let abs_row = if bytes.get(idx) == Some(&b'$') {
        idx += 1;
        true
    } else {
        false
    };
    let row_start = idx;
    if row_start >= bytes.len() || bytes[row_start] == b'0' {
        return None;
    }
    while idx < bytes.len() && bytes[idx].is_ascii_digit() {
        idx += 1;
    }
    if idx != bytes.len() {
        return None;
    }
    let row_1based: u32 = token[row_start..].parse().ok()?;
    let row = row_1based.checked_sub(1)?;
    if row >= EXCEL_MAX_ROWS || col >= EXCEL_MAX_COLS {
        return None;
    }
    Some((row, col, abs_row, abs_col))
}

fn looks_like_r1c1_ref(name: &str) -> bool {
    let bytes = name.as_bytes();
    if bytes.is_empty() {
        return false;
    }
    match bytes[0] {
        b'R' | b'r' => {
            if bytes.len() == 1 {
                return true;
            }
            let rest = &bytes[1..];
            if rest.iter().all(|b| b.is_ascii_digit()) {
                return true;
            }
            if let Some(c_pos) = rest.iter().position(|&b| b == b'C' || b == b'c') {
                let row_digits = &rest[..c_pos];
                let col_digits = &rest[c_pos + 1..];
                return row_digits.iter().all(|b| b.is_ascii_digit())
                    && col_digits.iter().all(|b| b.is_ascii_digit());
            }
            false
        }
        b'C' | b'c' => {
            bytes.len() == 1 || bytes[1..].iter().all(|b| b.is_ascii_digit())
        }
        _ => false,
    }
}

/// Quotes a sheet name for Excel formulas when necessary per ECMA-376
/// (`Kho hàng` -> `'Kho hàng'`, `A's` -> `'A''s'`, `Sheet.1` -> `'Sheet.1'`, `R1C1` -> `'R1C1'`).
pub fn quote_sheet_name(name: &str) -> String {
    let needs_quotes = name.is_empty()
        || name
            .chars()
            .next()
            .is_some_and(|c| !c.is_ascii_alphabetic() && c != '_')
        || name.eq_ignore_ascii_case("TRUE")
        || name.eq_ignore_ascii_case("FALSE")
        || parse_a1_cell(name).is_some()
        || looks_like_r1c1_ref(name)
        || !name
            .chars()
            .all(|c| c.is_ascii_alphanumeric() || c == '_');

    if !needs_quotes {
        return name.to_string();
    }

    let mut out = String::with_capacity(name.len() + 4);
    out.push('\'');
    for ch in name.chars() {
        if ch == '\'' {
            out.push('\'');
            out.push('\'');
        } else {
            out.push(ch);
        }
    }
    out.push('\'');
    out
}

/// Unquotes an Excel sheet reference token (`"'Kho hàng'"` -> `"Kho hàng"`, `"'A''s'"` -> `"A's"`, `"Sheet1"` -> `"Sheet1"`).
pub fn unquote_sheet_name(token: &str) -> Option<String> {
    if token.is_empty() {
        return None;
    }
    if let Some(inner) = token.strip_prefix('\'') {
        let inner = inner.strip_suffix('\'')?;
        let mut out = String::with_capacity(inner.len());
        let mut chars = inner.chars().peekable();
        while let Some(ch) = chars.next() {
            if ch == '\'' {
                if chars.peek() == Some(&'\'') {
                    chars.next();
                    out.push('\'');
                } else {
                    return None;
                }
            } else {
                out.push(ch);
            }
        }
        if out.is_empty() {
            None
        } else {
            Some(out)
        }
    } else {
        Some(token.to_string())
    }
}
