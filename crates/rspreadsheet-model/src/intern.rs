//! O(1) bidirectional string interner using `Arc<str>` with zero unsafe code.

use std::collections::HashMap;
use std::fmt;
use std::sync::Arc;

use crate::ids::StringId;

/// Error returned when [`StringInterner`] exceeds `u32::MAX + 1` unique strings.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum StringInternerError {
    CapacityExceeded,
}

impl fmt::Display for StringInternerError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            Self::CapacityExceeded => f.write_str("StringInterner exceeded u32::MAX strings"),
        }
    }
}

impl std::error::Error for StringInternerError {}

/// Deduplicated workbook string pool with `O(1)` interning and `O(1)` resolution.
///
/// String `0` is pre-populated with the empty string `""` so [`StringId::default()`] is always valid.
#[derive(Clone, Debug)]
pub struct StringInterner {
    entries: Vec<Arc<str>>,
    index: HashMap<Arc<str>, StringId>,
}

impl Default for StringInterner {
    fn default() -> Self {
        Self::new()
    }
}

impl PartialEq for StringInterner {
    fn eq(&self, other: &Self) -> bool {
        self.entries == other.entries
    }
}

impl Eq for StringInterner {}

impl StringInterner {
    /// Creates a new interner with `StringId(0)` reserved for `""`.
    pub fn new() -> Self {
        let empty: Arc<str> = Arc::from("");
        let mut index = HashMap::new();
        index.insert(Arc::clone(&empty), StringId(0));
        Self {
            entries: vec![empty],
            index,
        }
    }

    /// Creates a new interner pre-allocated for `capacity` unique strings.
    pub fn with_capacity(capacity: usize) -> Self {
        let cap = capacity.saturating_add(1);
        let empty: Arc<str> = Arc::from("");
        let mut entries = Vec::with_capacity(cap);
        let mut index = HashMap::with_capacity(cap);
        entries.push(Arc::clone(&empty));
        index.insert(empty, StringId(0));
        Self { entries, index }
    }

    /// Fallibly interns `s` in `O(1)` average time without panicking if `u32` capacity is full.
    pub fn try_intern(&mut self, s: &str) -> Result<StringId, StringInternerError> {
        if let Some(&id) = self.index.get(s) {
            return Ok(id);
        }
        let Ok(raw_id) = u32::try_from(self.entries.len()) else {
            return Err(StringInternerError::CapacityExceeded);
        };
        let id = StringId(raw_id);
        let arc: Arc<str> = Arc::from(s);
        self.entries.push(Arc::clone(&arc));
        self.index.insert(arc, id);
        Ok(id)
    }

    /// Interns `s` in `O(1)` average time, returning its existing [`StringId`] if already present.
    pub fn intern(&mut self, s: &str) -> StringId {
        self.try_intern(s).unwrap_or_else(|e| panic!("{e}"))
    }

    /// Looks up an existing string without inserting it (`O(1)`).
    #[inline]
    pub fn lookup(&self, s: &str) -> Option<StringId> {
        self.index.get(s).copied()
    }

    /// Resolves `id` to its string slice (`O(1)`), returning `None` if `id` is out of range.
    #[inline]
    pub fn resolve(&self, id: StringId) -> Option<&str> {
        self.entries.get(id.0 as usize).map(|s| &**s)
    }

    /// Resolves `id` to its string slice (`O(1)`), falling back to `""` if `id` is out of range.
    #[inline]
    pub fn get(&self, id: StringId) -> &str {
        self.resolve(id).unwrap_or("")
    }

    /// Resolves `id` to a shared `Arc<str>` in `O(1)` (atomic refcount increment, zero heap copy),
    /// falling back to the interned `""` if `id` is out of range.
    #[inline]
    pub fn get_arc(&self, id: StringId) -> Arc<str> {
        match self.entries.get(id.0 as usize) {
            Some(s) => Arc::clone(s),
            None => Arc::clone(&self.entries[0]),
        }
    }

    /// Total number of interned strings (including `StringId(0) == ""`).
    #[inline]
    pub fn len(&self) -> usize {
        self.entries.len()
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.entries.is_empty()
    }

    /// Iterates over all `(StringId, &str)` pairs in insertion order.
    pub fn iter(&self) -> impl Iterator<Item = (StringId, &str)> {
        self.entries
            .iter()
            .enumerate()
            .map(|(idx, s)| (StringId(idx as u32), &**s))
    }
}
