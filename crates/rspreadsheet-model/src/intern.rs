//! O(1) bidirectional string interner backed by a contiguous UTF-8 byte arena (`String` + `Vec<u32>`
//! offsets, zero per-string heap allocations) and a lazy `OnceLock` open-addressing `Vec<u32>`
//! reverse index (`4 B/slot`), with `#![forbid(unsafe_code)]`.

use std::collections::hash_map::RandomState;
use std::fmt;
use std::hash::{BuildHasher, Hasher};
use std::sync::{Arc, OnceLock, RwLock};

use crate::hash::CoordHashMap;
use crate::ids::StringId;

const FX_SEED_MUL: u64 = 0x517c_c1b7_2722_0a95;

/// Fast word-at-a-time 64-bit multiply-rotate string hasher seeded per [`StringInterner`] instance
/// from OS randomness via [`RandomState`] (3–4× faster than SipHash-1-3 while preventing static
/// precomputed collision tables, pure `std`, `#![forbid(unsafe_code)]`).
#[derive(Clone, Copy, Debug)]
struct SeededStrHasher(u64);

impl SeededStrHasher {
    #[inline]
    fn mix(&mut self, word: u64) {
        self.0 = (self.0.rotate_left(5) ^ word).wrapping_mul(FX_SEED_MUL);
    }

    #[inline]
    fn hash_str(seed: u64, s: &str) -> u64 {
        let mut h = Self(seed);
        h.write(s.as_bytes());
        // Final avalanche so sequential strings ("ORD-2-000001", "ORD-2-000002", ...) spread
        // uniformly across both low bucket bits and the top 8-bit control tag.
        let mut x = h.finish() ^ (s.len() as u64);
        x ^= x >> 33;
        x = x.wrapping_mul(0xff51_afd7_ed55_8ccd);
        x ^= x >> 33;
        x
    }
}

impl Hasher for SeededStrHasher {
    #[inline]
    fn finish(&self) -> u64 {
        self.0
    }

    #[inline]
    fn write(&mut self, bytes: &[u8]) {
        let mut chunks = bytes.chunks_exact(8);
        for chunk in chunks.by_ref() {
            let arr = [
                chunk[0], chunk[1], chunk[2], chunk[3], chunk[4], chunk[5], chunk[6], chunk[7],
            ];
            self.mix(u64::from_ne_bytes(arr));
        }
        let rem = chunks.remainder();
        if !rem.is_empty() {
            let mut tail = 0u64;
            for (i, &b) in rem.iter().enumerate() {
                tail |= (b as u64) << (i * 8);
            }
            self.mix(tail);
        }
    }

    #[inline]
    fn write_u8(&mut self, i: u8) {
        self.mix(u64::from(i));
    }

    #[inline]
    fn write_usize(&mut self, i: usize) {
        self.mix(i as u64);
    }
}

fn random_hash_seed() -> u64 {
    let mut h = RandomState::new().build_hasher();
    h.write_u64(FX_SEED_MUL);
    h.finish()
}

/// Compact open-addressing reverse lookup table storing `id` in `Vec<u32>` paired with a 1-byte
/// non-zero hash control tag `tags: Vec<u8>` (`0` = empty, `(h >> 56) as u8 | 1` = occupied).
/// Uses ~5 B/slot (vs ~48 B/entry for `HashMap<Arc<str>, StringId>`) and rejects 99.2% of probe
/// collisions in L1 cache without touching `offsets` or the UTF-8 byte arena.
#[derive(Clone, Debug)]
struct FlatStrIndex {
    tags: Vec<u8>,
    buckets: Vec<u32>,
    seed: u64,
    len: usize,
}

impl FlatStrIndex {
    #[inline]
    fn tag_of(hash: u64) -> u8 {
        ((hash >> 56) as u8) | 1
    }

    fn with_capacity(expected_items: usize) -> Self {
        const MAX_POW2_SLOTS: usize = 1usize << (usize::BITS - 1);
        let target = expected_items
            .saturating_mul(4)
            .saturating_div(3)
            .saturating_add(1)
            .max(16);
        let min_slots = target.checked_next_power_of_two().unwrap_or(MAX_POW2_SLOTS);
        Self {
            tags: vec![0u8; min_slots],
            buckets: vec![0u32; min_slots],
            seed: random_hash_seed(),
            len: 0,
        }
    }

    #[inline]
    fn slice_of<'a>(bytes: &'a str, offsets: &[u32], id: u32) -> &'a str {
        let idx = id as usize;
        let start = offsets[idx] as usize;
        let end = offsets[idx + 1] as usize;
        &bytes[start..end]
    }

    #[inline]
    fn lookup(&self, bytes: &str, offsets: &[u32], s: &str) -> Option<StringId> {
        let hash = SeededStrHasher::hash_str(self.seed, s);
        let tag = Self::tag_of(hash);
        let mask = self.tags.len() - 1;
        let mut slot = (hash as usize) & mask;
        loop {
            let t = self.tags[slot];
            if t == 0 {
                return None;
            }
            if t == tag {
                let id = self.buckets[slot];
                if Self::slice_of(bytes, offsets, id) == s {
                    return Some(StringId(id));
                }
            }
            slot = (slot + 1) & mask;
        }
    }

    /// Probes once for `s` using `hash`, returning either `Ok(existing_id)` or `Err(empty_slot)`
    /// ready for immediate insertion (caller must ensure load factor headroom first).
    #[inline]
    fn find_or_empty_slot(
        &self,
        bytes: &str,
        offsets: &[u32],
        s: &str,
        hash: u64,
        tag: u8,
    ) -> Result<StringId, usize> {
        let mask = self.tags.len() - 1;
        let mut slot = (hash as usize) & mask;
        loop {
            let t = self.tags[slot];
            if t == 0 {
                return Err(slot);
            }
            if t == tag {
                let id = self.buckets[slot];
                if Self::slice_of(bytes, offsets, id) == s {
                    return Ok(StringId(id));
                }
            }
            slot = (slot + 1) & mask;
        }
    }

    fn grow(&mut self, bytes: &str, offsets: &[u32]) {
        let new_cap = self
            .tags
            .len()
            .checked_mul(2)
            .expect("StringInterner index capacity overflow")
            .max(16);
        let mask = new_cap - 1;
        let mut new_tags = vec![0u8; new_cap];
        let mut new_buckets = vec![0u32; new_cap];
        for (old_slot, &t) in self.tags.iter().enumerate() {
            if t == 0 {
                continue;
            }
            let id = self.buckets[old_slot];
            let s = Self::slice_of(bytes, offsets, id);
            let hash = SeededStrHasher::hash_str(self.seed, s);
            let mut slot = (hash as usize) & mask;
            while new_tags[slot] != 0 {
                slot = (slot + 1) & mask;
            }
            new_tags[slot] = t;
            new_buckets[slot] = id;
        }
        self.tags = new_tags;
        self.buckets = new_buckets;
    }

    #[inline]
    fn ensure_insert_room(&mut self, bytes: &str, offsets: &[u32]) {
        if (self.len + 1).saturating_mul(4) >= self.tags.len().saturating_mul(3) {
            self.grow(bytes, offsets);
        }
    }

    /// Inserts `id` unless an identical string is already present (preserving first-seen `StringId`).
    fn insert_if_absent(&mut self, bytes: &str, offsets: &[u32], id: u32) {
        self.ensure_insert_room(bytes, offsets);
        let s = Self::slice_of(bytes, offsets, id);
        let hash = SeededStrHasher::hash_str(self.seed, s);
        let tag = Self::tag_of(hash);
        if let Err(slot) = self.find_or_empty_slot(bytes, offsets, s, hash, tag) {
            self.tags[slot] = tag;
            self.buckets[slot] = id;
            self.len += 1;
        }
    }
}

/// Error returned when [`StringInterner`] exceeds `u32::MAX` strings or `u32::MAX` UTF-8 bytes.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum StringInternerError {
    CapacityExceeded,
}

impl fmt::Display for StringInternerError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            Self::CapacityExceeded => f.write_str("StringInterner exceeded u32 capacity"),
        }
    }
}

impl std::error::Error for StringInternerError {}

/// Deduplicated workbook string pool with `O(1)` interning and `O(1)` zero-copy `&str` resolution.
///
/// Backed by a single contiguous UTF-8 byte arena (`bytes: String` + `offsets: Vec<u32>`) so
/// workbooks with millions of unique strings incur **0 per-string heap allocations**.
/// String `0` is pre-populated with `""` so [`StringId::default()`] is always valid.
/// Reverse lookup is deferred behind [`OnceLock`] (`0 B` during workbook hydration/rendering) and
/// built lazily on first [`Self::lookup`] or [`Self::try_intern`].
#[derive(Debug)]
pub struct StringInterner {
    bytes: String,
    offsets: Vec<u32>,
    index: OnceLock<FlatStrIndex>,
    arc_cache: OnceLock<RwLock<CoordHashMap<StringId, Arc<str>>>>,
    prealloc_cap: usize,
}

impl Clone for StringInterner {
    fn clone(&self) -> Self {
        Self {
            bytes: self.bytes.clone(),
            offsets: self.offsets.clone(),
            index: OnceLock::new(),
            arc_cache: OnceLock::new(),
            prealloc_cap: self.prealloc_cap,
        }
    }
}

impl Default for StringInterner {
    fn default() -> Self {
        Self::new()
    }
}

impl PartialEq for StringInterner {
    fn eq(&self, other: &Self) -> bool {
        self.offsets == other.offsets && self.bytes == other.bytes
    }
}

impl Eq for StringInterner {}

impl StringInterner {
    /// Creates a new interner with `StringId(0)` reserved for `""`.
    pub fn new() -> Self {
        Self {
            bytes: String::new(),
            offsets: vec![0, 0],
            index: OnceLock::new(),
            arc_cache: OnceLock::new(),
            prealloc_cap: 0,
        }
    }

    /// Creates a new interner pre-allocated for `capacity` unique strings.
    pub fn with_capacity(capacity: usize) -> Self {
        let cap = capacity.saturating_add(1);
        let mut offsets = Vec::with_capacity(cap.saturating_add(1));
        offsets.push(0);
        offsets.push(0);
        Self {
            bytes: String::with_capacity(capacity.saturating_mul(16)),
            offsets,
            index: OnceLock::new(),
            arc_cache: OnceLock::new(),
            prealloc_cap: cap,
        }
    }

    /// Creates an unpopulated arena pre-sized for incremental streaming hydration via
    /// [`Self::push_hydrated_str`] (zero intermediate `Vec<Arc<str>>` allocation).
    pub fn with_hydration_capacity(expected_strings: usize, expected_bytes: usize) -> Self {
        let mut offsets = Vec::with_capacity(expected_strings.saturating_add(1));
        offsets.push(0);
        Self {
            bytes: String::with_capacity(expected_bytes),
            offsets,
            index: OnceLock::new(),
            arc_cache: OnceLock::new(),
            prealloc_cap: 0,
        }
    }

    /// Appends the next pre-deduplicated string during streaming hydration (`RSWB` decode) without
    /// allocating an `Arc<str>` or touching the lazy reverse hash table.
    /// Guarantees `StringId(0) == ""` even if the first pushed string is non-empty.
    pub fn push_hydrated_str(&mut self, s: &str) -> Result<StringId, StringInternerError> {
        let next_idx = self.offsets.len() - 1;
        let Ok(raw_id) = u32::try_from(next_idx) else {
            return Err(StringInternerError::CapacityExceeded);
        };
        if raw_id == u32::MAX {
            return Err(StringInternerError::CapacityExceeded);
        }
        let slice_to_push = if next_idx == 0 { "" } else { s };
        let Some(new_byte_len) = self.bytes.len().checked_add(slice_to_push.len()) else {
            return Err(StringInternerError::CapacityExceeded);
        };
        let Ok(end_u32) = u32::try_from(new_byte_len) else {
            return Err(StringInternerError::CapacityExceeded);
        };
        self.bytes.push_str(slice_to_push);
        self.offsets.push(end_u32);
        if let Some(idx) = self.index.get_mut() {
            idx.insert_if_absent(&self.bytes, &self.offsets, raw_id);
        }
        Ok(StringId(raw_id))
    }

    /// Finalizes a streaming-hydrated interner, ensuring `StringId(0) == ""` exists even if 0
    /// strings were pushed.
    pub fn finish_hydration(&mut self) {
        if self.offsets.len() <= 1 {
            self.bytes.clear();
            self.offsets.clear();
            self.offsets.push(0);
            self.offsets.push(0);
        }
    }

    /// Fallibly reconstructs a [`StringInterner`] directly from an exact ordered list of `entries`
    /// without building the reverse lookup table upfront (ensuring `StringId(0) == ""`).
    pub fn try_from_entries(entries: Vec<Arc<str>>) -> Result<Self, StringInternerError> {
        if entries.is_empty() {
            return Ok(Self::new());
        }
        let total_bytes = entries
            .iter()
            .enumerate()
            .try_fold(0usize, |acc, (i, s)| {
                if i == 0 {
                    Some(acc)
                } else {
                    acc.checked_add(s.len())
                }
            })
            .ok_or(StringInternerError::CapacityExceeded)?;
        if u32::try_from(total_bytes).is_err() {
            return Err(StringInternerError::CapacityExceeded);
        }
        let mut pool = Self::with_hydration_capacity(entries.len(), total_bytes);
        for s in entries {
            pool.push_hydrated_str(&s)?;
        }
        pool.finish_hydration();
        Ok(pool)
    }

    /// Reconstructs a [`StringInterner`] directly from an exact ordered list of `entries` without
    /// building the reverse lookup table upfront (ensuring `StringId(0) == ""`).
    ///
    /// # Panics
    /// Panics if the combined UTF-8 byte length or entry count exceeds `u32::MAX`. Prefer
    /// [`Self::try_from_entries`] when loading untrusted inputs.
    pub fn from_entries(entries: Vec<Arc<str>>) -> Self {
        Self::try_from_entries(entries).unwrap_or_else(|e| panic!("{e}"))
    }

    /// Hydrates a [`StringInterner`] from an already-deduplicated ordered table of unique strings
    /// with `0 B` reverse-index overhead, deferring index construction until the first
    /// [`Self::lookup`] or [`Self::try_intern`] call.
    #[inline]
    pub fn hydrate_from_unique_strings(entries: Vec<Arc<str>>) -> Self {
        Self::from_entries(entries)
    }

    fn build_index(&self) -> FlatStrIndex {
        let count = self.len();
        let cap = count.max(self.prealloc_cap);
        let mut index = FlatStrIndex::with_capacity(cap);
        for id in 0..count {
            if let Ok(raw_id) = u32::try_from(id) {
                index.insert_if_absent(&self.bytes, &self.offsets, raw_id);
            }
        }
        index
    }

    #[inline]
    fn ensure_index(&self) -> &FlatStrIndex {
        self.index.get_or_init(|| self.build_index())
    }

    /// Fallibly interns `s` in `O(1)` average time without panicking if `u32` capacity is full.
    pub fn try_intern(&mut self, s: &str) -> Result<StringId, StringInternerError> {
        if s.is_empty() {
            return Ok(StringId(0));
        }
        if self.index.get().is_none() {
            let built = self.build_index();
            let _ = self.index.set(built);
        }
        let index = self
            .index
            .get_mut()
            .expect("OnceLock initialized immediately above");
        index.ensure_insert_room(&self.bytes, &self.offsets);
        let hash = SeededStrHasher::hash_str(index.seed, s);
        let tag = FlatStrIndex::tag_of(hash);
        let empty_slot = match index.find_or_empty_slot(&self.bytes, &self.offsets, s, hash, tag) {
            Ok(id) => return Ok(id),
            Err(slot) => slot,
        };
        let next_idx = self.offsets.len() - 1;
        let Ok(raw_id) = u32::try_from(next_idx) else {
            return Err(StringInternerError::CapacityExceeded);
        };
        if raw_id == u32::MAX {
            return Err(StringInternerError::CapacityExceeded);
        }
        let Some(new_byte_len) = self.bytes.len().checked_add(s.len()) else {
            return Err(StringInternerError::CapacityExceeded);
        };
        let Ok(end_u32) = u32::try_from(new_byte_len) else {
            return Err(StringInternerError::CapacityExceeded);
        };
        self.bytes.push_str(s);
        self.offsets.push(end_u32);
        index.tags[empty_slot] = tag;
        index.buckets[empty_slot] = raw_id;
        index.len += 1;
        Ok(StringId(raw_id))
    }

    /// Interns `s` in `O(1)` average time, returning its existing [`StringId`] if already present.
    pub fn intern(&mut self, s: &str) -> StringId {
        self.try_intern(s).unwrap_or_else(|e| panic!("{e}"))
    }

    /// Looks up an existing string without inserting it (`O(1)`).
    #[inline]
    pub fn lookup(&self, s: &str) -> Option<StringId> {
        if s.is_empty() {
            return Some(StringId(0));
        }
        self.ensure_index().lookup(&self.bytes, &self.offsets, s)
    }

    /// Resolves `id` to its string slice (`O(1)` zero-copy slice into the byte arena), returning
    /// `None` if `id` is out of range.
    #[inline]
    pub fn resolve(&self, id: StringId) -> Option<&str> {
        let idx = id.0 as usize;
        let start = *self.offsets.get(idx)? as usize;
        let end = *self.offsets.get(idx + 1)? as usize;
        Some(&self.bytes[start..end])
    }

    /// Resolves `id` to its string slice (`O(1)`), falling back to `""` if `id` is out of range.
    #[inline]
    pub fn get(&self, id: StringId) -> &str {
        self.resolve(id).unwrap_or("")
    }

    /// Resolves `id` to a shared `Arc<str>` cached lazily per [`StringId`] (preserving pointer
    /// identity across repeated calls for CRDT collab bootstrap while costing `0 B` when unused).
    pub fn get_arc(&self, id: StringId) -> Arc<str> {
        let resolved_id = if (id.0 as usize) < self.len() {
            id
        } else {
            StringId(0)
        };
        let cache = self
            .arc_cache
            .get_or_init(|| RwLock::new(CoordHashMap::default()));
        if let Ok(guard) = cache.read() {
            if let Some(existing) = guard.get(&resolved_id) {
                return Arc::clone(existing);
            }
        }
        let arc: Arc<str> = Arc::from(self.get(resolved_id));
        if let Ok(mut guard) = cache.write() {
            let entry = guard
                .entry(resolved_id)
                .or_insert_with(|| Arc::clone(&arc));
            return Arc::clone(entry);
        }
        arc
    }

    /// Total number of interned strings (including `StringId(0) == ""`).
    #[inline]
    pub fn len(&self) -> usize {
        self.offsets.len().saturating_sub(1)
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.len() == 0
    }

    /// Total UTF-8 payload bytes stored in the contiguous arena.
    #[inline]
    pub fn arena_bytes(&self) -> usize {
        self.bytes.len()
    }

    /// Iterates over all `(StringId, &str)` pairs in insertion order.
    pub fn iter(&self) -> impl Iterator<Item = (StringId, &str)> {
        let bytes = self.bytes.as_str();
        self.offsets
            .windows(2)
            .enumerate()
            .map(move |(idx, w)| (StringId(idx as u32), &bytes[w[0] as usize..w[1] as usize]))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn from_entries_stays_lazy_until_lookup_or_intern_and_deduplicates_accurately() {
        let entries = vec![
            Arc::from(""),
            Arc::from("Doanh thu"),
            Arc::from("Chi phí vận hành dài hơn 16 byte tiếng Việt"),
            Arc::from("Doanh thu"),
        ];
        let mut pool = StringInterner::from_entries(entries);
        assert!(
            pool.index.get().is_none(),
            "from_entries must not eagerly build reverse index"
        );
        assert_eq!(pool.get(StringId(0)), "");
        assert_eq!(pool.get(StringId(1)), "Doanh thu");
        assert_eq!(
            pool.get(StringId(2)),
            "Chi phí vận hành dài hơn 16 byte tiếng Việt"
        );
        // Empty-string lookup/intern stays fast without forcing reverse index initialization:
        assert_eq!(pool.lookup(""), Some(StringId(0)));
        assert_eq!(pool.intern(""), StringId(0));
        assert!(pool.index.get().is_none());

        // First non-empty lookup builds reverse index lazily and preserves first-seen StringId(1):
        assert_eq!(pool.lookup("Doanh thu"), Some(StringId(1)));
        assert_eq!(pool.lookup("Không tồn tại"), None);
        assert!(pool.index.get().is_some());

        // Subsequent `intern` deduplicates existing entries and appends new ones:
        assert_eq!(pool.intern("Doanh thu"), StringId(1));
        let new_id = pool.intern("Lợi nhuận ròng");
        assert_eq!(new_id, StringId(4));
        assert_eq!(pool.get(new_id), "Lợi nhuận ròng");
        assert_eq!(pool.lookup("Lợi nhuận ròng"), Some(StringId(4)));
    }

    #[test]
    fn hydrate_from_unique_strings_defers_hashmap_and_preserves_ids() {
        let entries: Vec<Arc<str>> = vec![
            Arc::from(""),
            Arc::from("SKU-001"),
            Arc::from("SKU-002"),
            Arc::from("Hà Nội"),
        ];
        let mut pool = StringInterner::hydrate_from_unique_strings(entries);
        assert!(pool.index.get().is_none());
        assert_eq!(pool.len(), 4);
        assert_eq!(pool.get(StringId(1)), "SKU-001");
        assert_eq!(pool.get(StringId(3)), "Hà Nội");
        assert!(pool.index.get().is_none());

        assert_eq!(pool.intern("SKU-002"), StringId(2));
        assert!(pool.index.get().is_some());
        assert_eq!(pool.intern("Đà Nẵng"), StringId(4));

        // Streaming hydration matches `from_entries` byte-for-byte with zero Arc allocations:
        let mut streamed = StringInterner::with_hydration_capacity(4, 32);
        for s in ["", "SKU-001", "SKU-002", "Hà Nội"] {
            streamed.push_hydrated_str(s).unwrap();
        }
        streamed.finish_hydration();
        assert!(streamed.index.get().is_none());
        assert!(streamed.arc_cache.get().is_none());
        assert_eq!(streamed.get(StringId(3)), "Hà Nội");
        let a1 = streamed.get_arc(StringId(3));
        let a2 = streamed.get_arc(StringId(3));
        assert!(Arc::ptr_eq(&a1, &a2));
    }
}
