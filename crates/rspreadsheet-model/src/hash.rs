//! Fast non-cryptographic 64-bit hasher for trusted internal coordinate and integer keys
//! (`CellCoord`, `RowId`, `ColId`, `SheetId`, `VisualRect`, `u32`, `u64`, `usize`).
//!
//! Avoids SipHash overhead on hot model and formula-evaluation tables while remaining
//! pure Rust (`#![forbid(unsafe_code)]`, zero external dependencies, MSRV 1.75).
//! Never use this hasher for attacker-controlled string keys.

use std::collections::{HashMap, HashSet};
use std::hash::{BuildHasherDefault, Hasher};

const FX_SEED_MUL: u64 = 0x517c_c1b7_2722_0a95;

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
