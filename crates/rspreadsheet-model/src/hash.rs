//! Fast non-cryptographic 64-bit hasher for trusted internal coordinate and integer keys
//! (`CellCoord`, `RowId`, `ColId`, `SheetId`, `VisualRect`, `u32`, `u64`, `usize`).
//!
//! Avoids SipHash overhead on hot model and formula-evaluation tables while remaining
//! pure Rust (`#![forbid(unsafe_code)]`, zero external dependencies, MSRV 1.75).
//! Never use this hasher for attacker-controlled string keys.

use std::collections::{HashMap, HashSet};
use std::hash::{BuildHasherDefault, Hasher};

pub(crate) const FX_SEED_MUL: u64 = 0x517c_c1b7_2722_0a95;

/// Calls `f` with `bytes` as 64-bit words, the last one filled up with zeros.
#[inline]
pub(crate) fn for_each_word(bytes: &[u8], mut f: impl FnMut(u64)) {
    let mut chunks = bytes.chunks_exact(8);
    for chunk in chunks.by_ref() {
        let arr = [
            chunk[0], chunk[1], chunk[2], chunk[3], chunk[4], chunk[5], chunk[6], chunk[7],
        ];
        f(u64::from_ne_bytes(arr));
    }
    let rem = chunks.remainder();
    if !rem.is_empty() {
        let mut tail = 0u64;
        for (i, &b) in rem.iter().enumerate() {
            tail |= (b as u64) << (i * 8);
        }
        f(tail);
    }
}

/// Multiply-rotate 64-bit [`Hasher`] tuned for integer and coordinate keys.
#[derive(Clone, Copy, Default, Debug)]
pub struct CoordHasher(u64);

impl CoordHasher {
    #[inline]
    fn mix(&mut self, word: u64) {
        self.0 = (self.0.rotate_left(5) ^ word).wrapping_mul(FX_SEED_MUL);
    }
}

impl Hasher for CoordHasher {
    /// Folds the high bits down: a table picks its slot from the low bits, which the multiplication
    /// alone leaves at zero for keys that differ only in their high bits, such as the bits of whole
    /// numbers stored as `f64`.
    #[inline]
    fn finish(&self) -> u64 {
        let folded = (self.0 ^ (self.0 >> 32)).wrapping_mul(FX_SEED_MUL);
        folded ^ (folded >> 32)
    }

    #[inline]
    fn write(&mut self, bytes: &[u8]) {
        for_each_word(bytes, |word| self.mix(word));
    }

    #[inline]
    fn write_u8(&mut self, i: u8) {
        self.mix(u64::from(i));
    }

    #[inline]
    fn write_u16(&mut self, i: u16) {
        self.mix(u64::from(i));
    }

    #[inline]
    fn write_u32(&mut self, i: u32) {
        self.mix(u64::from(i));
    }

    #[inline]
    fn write_u64(&mut self, i: u64) {
        self.mix(i);
    }

    #[inline]
    fn write_usize(&mut self, i: usize) {
        self.mix(i as u64);
    }

    #[inline]
    fn write_i32(&mut self, i: i32) {
        self.mix(u64::from(i as u32));
    }

    #[inline]
    fn write_i64(&mut self, i: i64) {
        self.mix(i as u64);
    }
}

/// [`BuildHasherDefault`] wrapper for [`CoordHasher`].
pub type CoordBuildHasher = BuildHasherDefault<CoordHasher>;
/// [`HashMap`] backed by [`CoordHasher`] for trusted internal integer/coordinate keys.
pub type CoordHashMap<K, V> = HashMap<K, V, CoordBuildHasher>;
/// [`HashSet`] backed by [`CoordHasher`] for trusted internal integer/coordinate keys.
pub type CoordHashSet<K> = HashSet<K, CoordBuildHasher>;

#[cfg(test)]
mod tests {
    use super::CoordHasher;
    use std::collections::HashSet;
    use std::hash::Hasher;

    #[test]
    fn whole_numbers_as_float_bits_spread_over_the_low_bits() {
        let slots: HashSet<u64> = (0..4096u32)
            .map(|n| {
                let mut hasher = CoordHasher::default();
                hasher.write_u64(f64::from(n).to_bits());
                hasher.finish() & 0xfff
            })
            .collect();
        // A random spread of 4096 keys over 4096 slots fills about 63 % of them.
        assert!(slots.len() > 2000, "{} slots used", slots.len());
    }
}
