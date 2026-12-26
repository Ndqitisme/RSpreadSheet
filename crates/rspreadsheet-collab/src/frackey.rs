//! Base-256 variable-length lexicographic fractional indexing (`FracKey`) with
//! deterministic `StableAxisId` tie-breaking and automatic `rebalance_window()`
//! whenever key length exceeds [`MAX_FRACKEY_LEN`] (`24` bytes).

use std::cmp::Ordering;

use rspreadsheet_model::StableAxisId;

use crate::error::CollabError;

/// Hard key-length threshold (`24` bytes)
/// above which `rebalance_window()` is triggered automatically.
pub const MAX_FRACKEY_LEN: usize = 24;

/// Evenly spaced positions of a whole sheet (at most 2^20 rows) all stay below this prefix.
const TAIL_START: [u8; 4] = [0xFF; 4];

/// Target upper key length (`12` bytes) selected by exponential window expansion during
/// rebalancing so subsequent adversarial insertions at the same position have ample headroom.
pub const REBALANCE_TARGET_LEN: usize = 12;

/// Variable-length base-256 lexicographic position key in `(0, 1)`.
///
/// Canonical invariant:
/// - `!self.0.is_empty()`
/// - `self.0.last() != Some(&0x00)`
///
/// Under this invariant, Rust's standard lexicographic `Vec<u8>` [`Ord`] is 100% isomorphic
/// to exact base-256 dyadic rationals $\sum_{i=0}^{k-1} b_i \cdot 256^{-(i+1)} \in (0, 1)$,
/// guaranteeing infinitely divisible ordering between any two distinct keys `left < right`.
#[derive(Clone, PartialEq, Eq, PartialOrd, Ord, Hash, Debug)]
pub struct FracKey(pub Vec<u8>);

impl Default for FracKey {
    #[inline]
    fn default() -> Self {
        Self::midpoint()
    }
}

impl FracKey {
    /// Canonical initial midpoint `0.5` (`[0x80]`).
    #[inline]
    pub fn midpoint() -> Self {
        Self(vec![0x80])
    }

    /// Validates and wraps a raw byte vector as a canonical [`FracKey`]
    /// (must be non-empty and must not end with `0x00`).
    #[inline]
    pub fn try_from_bytes(bytes: Vec<u8>) -> Result<Self, CollabError> {
        if bytes.is_empty() || bytes.last() == Some(&0x00) {
            return Err(CollabError::InvalidFracKey);
        }
        Ok(Self(bytes))
    }

    /// Returns `true` if this key satisfies the canonical non-empty, non-trailing-zero invariant.
    #[inline]
    pub fn is_valid(&self) -> bool {
        !self.0.is_empty() && self.0.last() != Some(&0x00)
    }

    /// Byte length of this fractional key.
    #[inline]
    pub fn len(&self) -> usize {
        self.0.len()
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    /// Raw byte slice of this key.
    #[inline]
    pub fn as_bytes(&self) -> &[u8] {
        &self.0
    }

    /// Returns `true` when this key exceeds [`MAX_FRACKEY_LEN`] (`24` bytes) and should trigger
    /// [`rebalance_window`].
    #[inline]
    pub fn needs_rebalance(&self) -> bool {
        self.0.len() > MAX_FRACKEY_LEN
    }

    /// Deterministic total ordering combining `(FracKey, Id)` so two peers concurrently
    /// inserting at the exact same position never collide or diverge.
    #[inline]
    pub fn cmp_with_id<Id: StableAxisId>(&self, self_id: Id, other: &Self, other_id: Id) -> Ordering {
        self.cmp(other).then_with(|| self_id.cmp(&other_id))
    }

    /// Fallibly generates a canonical [`FracKey`] strictly between `left` (`None` = $-\infty$)
    /// and `right` (`None` = $+\infty$).
    pub fn try_between(
        left: Option<&Self>,
        right: Option<&Self>,
    ) -> Result<Self, CollabError> {
        let mut keys = Self::try_between_n(left, right, 1)?;
        keys.pop().ok_or(CollabError::CorruptedPayload {
            context: "FracKey::try_between empty result",
        })
    }

    /// Position of a row or column that extends the sheet: past `last`, and otherwise decided by the
    /// id alone, so that people who extend a sheet at the same time agree where each row goes
    /// however far each of them went.
    pub fn for_tail(id: impl StableAxisId, last: Option<&Self>) -> Self {
        let mut key = TAIL_START.to_vec();
        key.extend_from_slice(&id.seq().to_be_bytes()[3..]);
        let by_id = Self::trimmed(key);
        match last {
            Some(last) if *last >= by_id => last.next_tail(),
            _ => by_id,
        }
    }

    /// The next position at the granularity of [`Self::for_tail`], or finer where that is used up.
    fn next_tail(&self) -> Self {
        let mut width = TAIL_START.len() + 5;
        loop {
            let mut key = self.0.clone();
            key.resize(width, 0);
            for digit in key.iter_mut().rev() {
                *digit = digit.wrapping_add(1);
                if *digit != 0 {
                    return Self::trimmed(key);
                }
            }
            width += 4;
        }
    }

    fn trimmed(mut key: Vec<u8>) -> Self {
        while key.last() == Some(&0) {
            key.pop();
        }
        Self(key)
    }

    /// Generates a canonical [`FracKey`] strictly between `left` and `right` (`left < result < right`).
    ///
    /// # Panics
    /// Panics if `left` or `right` violates [`Self::is_valid`] or if `left >= right`.
    pub fn between(left: Option<&Self>, right: Option<&Self>) -> Self {
        Self::try_between(left, right)
            .unwrap_or_else(|err| panic!("FracKey::between invalid bounds: {err}"))
    }

    /// Fallibly generates `count` strictly ascending, evenly spaced canonical [`FracKey`]s
    /// inside `(left, right)`.
    pub fn try_between_n(
        left: Option<&Self>,
        right: Option<&Self>,
        count: usize,
    ) -> Result<Vec<Self>, CollabError> {
        if let Some(l) = left {
            if !l.is_valid() {
                return Err(CollabError::InvalidFracKey);
            }
        }
        if let Some(r) = right {
            if !r.is_valid() {
                return Err(CollabError::InvalidFracKey);
            }
        }
        if let (Some(l), Some(r)) = (left, right) {
            if l >= r {
                return Err(CollabError::InvalidFracKeyOrder);
            }
        }
        if count == 0 {
            return Ok(Vec::new());
        }
        // Appending must leave the positions of the rows that come after it free.
        let next_tail = left.filter(|l| right.is_none() && l.0.starts_with(&TAIL_START));
        let next_tail = next_tail.map(Self::next_tail);
        let right = right.or(next_tail.as_ref());

        let base_len = left
            .map_or(0, |k| k.0.len())
            .max(right.map_or(0, |k| k.0.len()));
        let denom = (count as u64)
            .checked_add(1)
            .ok_or(CollabError::CorruptedPayload {
                context: "FracKey::try_between_n count overflow",
            })?;

        let mut extra = 0usize;
        let (width, a_num, diff) = loop {
            // Fixed-point big-endian width `1 + frac_len` where byte 0 is the integer digit (0 or 1).
            let frac_len = base_len + extra;
            let w = 1 + frac_len;

            let mut a = vec![0u8; w];
            if let Some(l) = left {
                a[1..1 + l.0.len()].copy_from_slice(&l.0);
            }

            let mut b = vec![0u8; w];
            match right {
                Some(r) => {
                    b[1..1 + r.0.len()].copy_from_slice(&r.0);
                }
                None => {
                    b[0] = 1; // R = 1.0
                }
            }

            let d = be_sub(&b, &a);
            if be_cmp_u64(&d, denom) != Ordering::Less {
                break (w, a, d);
            }
            extra += 1;
        };

        let mut out = Vec::with_capacity(count);
        for j in 1..=count {
            let step_j = be_mul_div_u64(&diff, j as u64, denom);
            let sum = be_add(&a_num, &step_j);
            debug_assert_eq!(sum.len(), width);
            debug_assert_eq!(sum[0], 0, "fractional midpoint in (0, 1) has integer part 0");

            // Drop leading integer byte `sum[0] == 0` and strip trailing 0x00 bytes.
            let mut frac = sum[1..].to_vec();
            while frac.last() == Some(&0x00) {
                frac.pop();
            }
            debug_assert!(!frac.is_empty());
            out.push(Self(frac));
        }

        Ok(out)
    }

    /// Generates `count` strictly ascending, evenly spaced canonical [`FracKey`]s inside `(left, right)`.
    pub fn between_n(left: Option<&Self>, right: Option<&Self>, count: usize) -> Vec<Self> {
        Self::try_between_n(left, right, count)
            .unwrap_or_else(|err| panic!("FracKey::between_n invalid bounds: {err}"))
    }
}

/// Rebalances an in-place slice of `keys` uniformly between `left_bound` and `right_bound`,
/// preserving their exact relative order while compressing key lengths.
pub fn rebalance_window(
    keys: &mut [FracKey],
    left_bound: Option<&FracKey>,
    right_bound: Option<&FracKey>,
) -> Result<(), CollabError> {
    if keys.is_empty() {
        return Ok(());
    }
    let fresh = FracKey::try_between_n(left_bound, right_bound, keys.len())?;
    keys.clone_from_slice(&fresh);
    Ok(())
}

/// Selects an exponentially expanding scapegoat window `(lo..hi)` around `trigger_idx`
/// and returns `(lo, hi, new_window_keys)` such that every rebalanced key in `lo..hi`
/// fits within `target_max_len` bytes (or rebalances the full slice `0..keys.len()`
/// down to `O(log_256 N)` bytes when boundaries are too tight).
///
/// Works even when adjacent keys in `keys` currently share identical `FracKey` values
/// (from concurrent peer insertions tied by `RowId`/`ColId`) by expanding past any tied
/// boundary so `left_bound < right_bound` always holds!
pub fn rebalance_around_index(
    keys: &[FracKey],
    trigger_idx: usize,
    target_max_len: usize,
) -> Result<(usize, usize, Vec<FracKey>), CollabError> {
    if keys.is_empty() {
        return Ok((0, 0, Vec::new()));
    }
    let idx = trigger_idx.min(keys.len() - 1);
    let target = target_max_len.max(4);

    // Phase 1: Depth-gated expansion — absorb only deep keys (`len >= min_absorb_len`) and any
    // equal/inverted neighbors around `idx`, preserving shallow anchor keys untouched whenever
    // the enclosing bounds already provide sufficient base-256 radix capacity.
    for min_absorb_len in [24usize, 20, 16, 13, 10, 7, 4, 3, 2] {
        let mut lo = idx;
        let mut hi = idx + 1;

        loop {
            let prev_bounds = (lo, hi);
            while lo > 0 && (keys[lo - 1].len() >= min_absorb_len || keys[lo - 1] >= keys[lo]) {
                lo -= 1;
            }
            while hi < keys.len()
                && (keys[hi].len() >= min_absorb_len || keys[hi - 1] >= keys[hi])
            {
                hi += 1;
            }
            if lo > 0 && hi < keys.len() && keys[lo - 1] >= keys[hi] {
                lo -= 1;
                hi += 1;
            }
            if (lo, hi) == prev_bounds {
                break;
            }
        }

        let left_bound = if lo == 0 { None } else { Some(&keys[lo - 1]) };
        let right_bound = if hi == keys.len() { None } else { Some(&keys[hi]) };

        if let Ok(candidate) = FracKey::try_between_n(left_bound, right_bound, hi - lo) {
            let max_len = candidate.iter().map(FracKey::len).max().unwrap_or(0);
            if max_len <= target || (lo == 0 && hi == keys.len()) {
                return Ok((lo, hi, candidate));
            }
        } else if lo == 0 && hi == keys.len() {
            let candidate = FracKey::try_between_n(None, None, keys.len())?;
            return Ok((0, keys.len(), candidate));
        }
    }

    // Phase 2: Fallback exponential radius expansion starting at `radius = 1` (only reached if
    // 1-byte keys themselves are tightly packed with no intermediate space).
    let mut radius = 1usize;

    loop {
        let mut lo = idx.saturating_sub(radius);
        let mut hi = idx.saturating_add(radius).saturating_add(1).min(keys.len());

        // Expand past any equal-key tie runs at the window boundaries so left_bound < right_bound.
        while lo > 0 && hi < keys.len() && keys[lo - 1] >= keys[hi] {
            lo = lo.saturating_sub(1);
            hi = (hi + 1).min(keys.len());
        }
        // Also ensure keys inside the window don't collide with an immediate outside neighbor
        // if the neighbor itself had an out-of-order/equal tie with an interior item.
        while lo > 0 && keys[lo - 1] >= keys[lo] {
            lo -= 1;
        }
        while hi < keys.len() && keys[hi - 1] >= keys[hi] {
            hi += 1;
        }

        let left_bound = if lo == 0 { None } else { Some(&keys[lo - 1]) };
        let right_bound = if hi == keys.len() { None } else { Some(&keys[hi]) };

        if let Ok(candidate) = FracKey::try_between_n(left_bound, right_bound, hi - lo) {
            let max_len = candidate.iter().map(FracKey::len).max().unwrap_or(0);
            if max_len <= target || (lo == 0 && hi == keys.len()) {
                return Ok((lo, hi, candidate));
            }
        } else if lo == 0 && hi == keys.len() {
            let candidate = FracKey::try_between_n(None, None, keys.len())?;
            return Ok((0, keys.len(), candidate));
        }

        if lo == 0 && hi == keys.len() {
            let candidate = FracKey::try_between_n(None, None, keys.len())?;
            return Ok((0, keys.len(), candidate));
        }
        radius = radius.saturating_mul(2);
    }
}

/* ============================================================================
 * Pure-std Big-Endian Fixed-Width Byte Arithmetic Helpers
 * ============================================================================ */

fn be_sub(b: &[u8], a: &[u8]) -> Vec<u8> {
    debug_assert_eq!(a.len(), b.len());
    let mut out = vec![0u8; b.len()];
    let mut borrow: i16 = 0;
    for i in (0..b.len()).rev() {
        let diff = (b[i] as i16) - (a[i] as i16) - borrow;
        if diff < 0 {
            out[i] = (diff + 256) as u8;
            borrow = 1;
        } else {
            out[i] = diff as u8;
            borrow = 0;
        }
    }
    debug_assert_eq!(borrow, 0, "be_sub called with b < a");
    out
}

fn be_add(a: &[u8], b: &[u8]) -> Vec<u8> {
    debug_assert_eq!(a.len(), b.len());
    let mut out = vec![0u8; a.len()];
    let mut carry: u16 = 0;
    for i in (0..a.len()).rev() {
        let sum = (a[i] as u16) + (b[i] as u16) + carry;
        out[i] = (sum & 0xFF) as u8;
        carry = sum >> 8;
    }
    debug_assert_eq!(carry, 0, "be_add overflowed fixed width");
    out
}

fn be_cmp_u64(x: &[u8], target: u64) -> Ordering {
    if x.len() > 8 && x[..x.len() - 8].iter().any(|&b| b != 0) {
        return Ordering::Greater;
    }
    let tail_start = x.len().saturating_sub(8);
    let mut val = 0u64;
    for &b in &x[tail_start..] {
        val = (val << 8) | (b as u64);
    }
    val.cmp(&target)
}

/// Computes `floor((x * mul) / div)` preserving `x.len()` big-endian bytes (`0 < mul < div`).
fn be_mul_div_u64(x: &[u8], mul: u64, div: u64) -> Vec<u8> {
    debug_assert!(div > 0 && mul < div);
    // Multiply `x` (width W) by `mul` (u64) into `W + 8` bytes.
    let w = x.len();
    let mut prod = vec![0u8; w + 8];
    let mut carry: u128 = 0;
    let mul128 = mul as u128;
    for i in (0..w).rev() {
        let acc = (x[i] as u128) * mul128 + carry;
        prod[i + 8] = (acc & 0xFF) as u8;
        carry = acc >> 8;
    }
    for j in (0..8).rev() {
        prod[j] = (carry & 0xFF) as u8;
        carry >>= 8;
    }

    // Divide `prod` (`W + 8` bytes) by `div` (u64). Since `mul < div`, quotient < x, so top 8 bytes are 0.
    let div128 = div as u128;
    let mut quot = vec![0u8; w + 8];
    let mut rem: u128 = 0;
    for (idx, &byte) in prod.iter().enumerate() {
        let cur = (rem << 8) | (byte as u128);
        quot[idx] = (cur / div128) as u8;
        rem = cur % div128;
    }
    debug_assert!(quot[..8].iter().all(|&b| b == 0));
    quot[8..].to_vec()
}
