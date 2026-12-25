//! Core spreadsheet cell values and standard Excel error codes.

use std::fmt;

use crate::ids::StringId;

/// Standard Excel & Excel 365 error literals.
#[derive(Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord, Debug)]
#[repr(u8)]
pub enum CellError {
    /// `#NULL!` — empty intersection of two ranges.
    Null = 1,
    /// `#DIV/0!` — division by zero.
    Div0 = 2,
    /// `#VALUE!` — wrong operand or argument type.
    Value = 3,
    /// `#REF!` — deleted or invalid cell/sheet reference.
    Ref = 4,
    /// `#NAME?` — unrecognized function or defined name.
    Name = 5,
    /// `#NUM!` — invalid numeric domain or overflow.
    Num = 6,
    /// `#N/A` — lookup value not available.
    NA = 7,
    /// `#SPILL!` — dynamic array spill range is blocked or out of bounds.
    Spill = 8,
    /// `#CALC!` — calculation engine error (empty FILTER, nested array, LAMBDA error).
    Calc = 9,
}

impl CellError {
    /// Canonical Excel text representation of this error.
    #[inline]
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Null => "#NULL!",
            Self::Div0 => "#DIV/0!",
            Self::Value => "#VALUE!",
            Self::Ref => "#REF!",
            Self::Name => "#NAME?",
            Self::Num => "#NUM!",
            Self::NA => "#N/A",
            Self::Spill => "#SPILL!",
            Self::Calc => "#CALC!",
        }
    }

    /// Numeric discriminant (`1..=9`), matching Excel `ERROR.TYPE` for classic codes `1..=7`.
    #[inline]
    pub const fn code(self) -> u8 {
        self as u8
    }

    /// Reconstructs a [`CellError`] from its `u8` discriminant (`1..=9`).
    #[inline]
    pub const fn from_code(code: u8) -> Option<Self> {
        match code {
            1 => Some(Self::Null),
            2 => Some(Self::Div0),
            3 => Some(Self::Value),
            4 => Some(Self::Ref),
            5 => Some(Self::Name),
            6 => Some(Self::Num),
            7 => Some(Self::NA),
            8 => Some(Self::Spill),
            9 => Some(Self::Calc),
            _ => None,
        }
    }

    /// Parses an Excel error literal case-insensitively (`"#REF!"`, `"#div/0!"`, `"#N/A"`).
    pub fn parse(text: &str) -> Option<Self> {
        let s = text.trim();
        if s.eq_ignore_ascii_case("#NULL!") {
            Some(Self::Null)
        } else if s.eq_ignore_ascii_case("#DIV/0!") {
            Some(Self::Div0)
        } else if s.eq_ignore_ascii_case("#VALUE!") {
            Some(Self::Value)
        } else if s.eq_ignore_ascii_case("#REF!") {
            Some(Self::Ref)
        } else if s.eq_ignore_ascii_case("#NAME?") {
            Some(Self::Name)
        } else if s.eq_ignore_ascii_case("#NUM!") {
            Some(Self::Num)
        } else if s.eq_ignore_ascii_case("#N/A") {
            Some(Self::NA)
        } else if s.eq_ignore_ascii_case("#SPILL!") {
            Some(Self::Spill)
        } else if s.eq_ignore_ascii_case("#CALC!") {
            Some(Self::Calc)
        } else {
            None
        }
    }
}

impl fmt::Display for CellError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(self.as_str())
    }
}

impl std::str::FromStr for CellError {
    type Err = ();

    fn from_str(s: &str) -> Result<Self, Self::Err> {
        Self::parse(s).ok_or(())
    }
}

use std::hash::{Hash, Hasher};

#[inline]
fn canonical_f64_bits(val: f64) -> u64 {
    if val == 0.0 {
        0.0f64.to_bits()
    } else if val.is_nan() {
        f64::NAN.to_bits()
    } else {
        val.to_bits()
    }
}

/// Evaluated or stored scalar value of a spreadsheet cell.
///
/// Implements reflexive, symmetric, and transitive `PartialEq`/`Eq`/`Hash` via canonicalized IEEE 754
/// bits (`-0.0 == +0.0`, and any `NaN` bit pattern equals itself) so DAG dirty-checking and CRDT
/// convergence never enter infinite loops. Use [`CellValue::from_f64`] to map non-finite `NaN`/`Inf`
/// arithmetic results directly to `CellValue::Error(CellError::Num)` per Excel semantics.
#[derive(Clone, Debug, Default)]
pub enum CellValue {
    #[default]
    Empty,
    Number(f64),
    Bool(bool),
    Text(StringId),
    Error(CellError),
}

impl PartialEq for CellValue {
    #[inline]
    fn eq(&self, other: &Self) -> bool {
        match (self, other) {
            (Self::Empty, Self::Empty) => true,
            (Self::Number(a), Self::Number(b)) => canonical_f64_bits(*a) == canonical_f64_bits(*b),
            (Self::Bool(a), Self::Bool(b)) => a == b,
            (Self::Text(a), Self::Text(b)) => a == b,
            (Self::Error(a), Self::Error(b)) => a == b,
            _ => false,
        }
    }
}

impl Eq for CellValue {}

impl Hash for CellValue {
    fn hash<H: Hasher>(&self, state: &mut H) {
        std::mem::discriminant(self).hash(state);
        match *self {
            Self::Empty => {}
            Self::Number(n) => canonical_f64_bits(n).hash(state),
            Self::Bool(b) => b.hash(state),
            Self::Text(s) => s.hash(state),
            Self::Error(e) => e.hash(state),
        }
    }
}

impl CellValue {
    /// Constructs a validated numeric [`CellValue`], converting non-finite `NaN`/`±Infinity`
    /// into `CellValue::Error(CellError::Num)` (`#NUM!`) and canonicalizing `-0.0` to `+0.0`.
    #[inline]
    pub fn from_f64(n: f64) -> Self {
        if !n.is_finite() {
            Self::Error(CellError::Num)
        } else if n == 0.0 {
            Self::Number(0.0)
        } else {
            Self::Number(n)
        }
    }

    /// Normalizes `CellValue::Number(NaN | ±Inf | -0.0)` via [`Self::from_f64`], leaving other variants intact.
    #[inline]
    pub fn normalized(self) -> Self {
        match self {
            Self::Number(n) => Self::from_f64(n),
            other => other,
        }
    }

    #[inline]
    pub const fn is_empty(&self) -> bool {
        matches!(self, Self::Empty)
    }

    #[inline]
    pub const fn as_number(&self) -> Option<f64> {
        match *self {
            Self::Number(n) => Some(n),
            _ => None,
        }
    }

    #[inline]
    pub const fn as_bool(&self) -> Option<bool> {
        match *self {
            Self::Bool(b) => Some(b),
            _ => None,
        }
    }

    #[inline]
    pub const fn as_text(&self) -> Option<StringId> {
        match *self {
            Self::Text(id) => Some(id),
            _ => None,
        }
    }

    #[inline]
    pub const fn as_error(&self) -> Option<CellError> {
        match *self {
            Self::Error(err) => Some(err),
            _ => None,
        }
    }
}
