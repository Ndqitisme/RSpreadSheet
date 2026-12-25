//! 64-bit Hybrid Logical Clock (`(wall_ms_48 << 16) | logical_16` + `peer_id: u32`)
//! with strict monotonicity, backward-clock resilience, and future-drift protection.

use crate::error::CollabError;

/// Number of bits dedicated to the logical counter inside [`Hlc::packed_time`].
pub const HLC_LOGICAL_BITS: u32 = 16;

/// Maximum 48-bit physical millisecond wall clock (`281,474,976,710,655` ms, ~year 10889 AD).
pub const HLC_MAX_WALL_MS: u64 = (1u64 << 48) - 1;

/// Maximum 16-bit logical counter (`65,535`).
pub const HLC_MAX_LOGICAL: u16 = u16::MAX;

/// Maximum valid `packed_time` (`u64::MAX`).
pub const HLC_MAX_PACKED: u64 = (HLC_MAX_WALL_MS << HLC_LOGICAL_BITS) | (HLC_MAX_LOGICAL as u64);

/// Default maximum tolerated future physical clock drift when observing remote HLCs (`5 minutes` = `300,000` ms).
pub const DEFAULT_MAX_DRIFT_MS: u64 = 300_000;

/// Hybrid Logical Clock timestamp forming a strict total order across distributed peers.
///
/// Layout:
/// - `packed_time`: `(wall_ms_48 << 16) | logical_16`
/// - `peer_id`: 32-bit deterministic tie-breaker when two peers emit at the exact same `(wall_ms, logical)`.
#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Debug, Default)]
pub struct Hlc {
    pub packed_time: u64,
    pub peer_id: u32,
}

impl Hlc {
    /// Minimal sentinel timestamp (`wall_ms = 0, logical = 0, peer_id = 0`).
    pub const ZERO: Self = Self {
        packed_time: 0,
        peer_id: 0,
    };

    /// Canonical baseline HLC (`wall_ms = 1, logical = 0, peer_id = 0`) used when bootstrapping
    /// an initial [`rspreadsheet_model::Workbook`] deterministically across replicas.
    pub const BOOTSTRAP: Self = Self {
        packed_time: 1u64 << HLC_LOGICAL_BITS,
        peer_id: 0,
    };

    /// Constructs an [`Hlc`] from `(wall_ms, logical, peer_id)`, clamping `wall_ms` to 48 bits.
    #[inline]
    pub const fn new(wall_ms: u64, logical: u16, peer_id: u32) -> Self {
        let clamped_wall = if wall_ms > HLC_MAX_WALL_MS {
            HLC_MAX_WALL_MS
        } else {
            wall_ms
        };
        Self {
            packed_time: (clamped_wall << HLC_LOGICAL_BITS) | (logical as u64),
            peer_id,
        }
    }

    /// Checked constructor returning [`CollabError::ClockOverflow`] if `wall_ms > HLC_MAX_WALL_MS`.
    #[inline]
    pub const fn try_new(wall_ms: u64, logical: u16, peer_id: u32) -> Result<Self, CollabError> {
        if wall_ms > HLC_MAX_WALL_MS {
            Err(CollabError::ClockOverflow)
        } else {
            Ok(Self {
                packed_time: (wall_ms << HLC_LOGICAL_BITS) | (logical as u64),
                peer_id,
            })
        }
    }

    /// Creates an initial clock anchor for `peer_id` at `packed_time = 0`.
    #[inline]
    pub const fn for_peer(peer_id: u32) -> Self {
        Self {
            packed_time: 0,
            peer_id,
        }
    }

    /// Extracts the 48-bit physical millisecond component.
    #[inline]
    pub const fn wall_ms(self) -> u64 {
        self.packed_time >> HLC_LOGICAL_BITS
    }

    /// Extracts the 16-bit logical counter component.
    #[inline]
    pub const fn logical(self) -> u16 {
        (self.packed_time & (HLC_MAX_LOGICAL as u64)) as u16
    }

    /// Advances this HLC for a local event at physical time `now_ms` with [`CollabError::ClockOverflow`] checking.
    ///
    /// Guarantees `next > prev` and `next > Hlc::ZERO` even if `now_ms` jumps backward, stands still
    /// across > 65,536 events, or starts at `now_ms == 0`.
    #[inline]
    pub fn try_tick(&mut self, now_ms: u64) -> Result<Self, CollabError> {
        let phys = now_ms.min(HLC_MAX_WALL_MS);
        let cur_wall = self.wall_ms();
        if phys > cur_wall {
            self.packed_time = phys << HLC_LOGICAL_BITS;
        } else {
            if self.packed_time == HLC_MAX_PACKED {
                return Err(CollabError::ClockOverflow);
            }
            self.packed_time += 1;
        }
        Ok(*self)
    }

    /// Advances this HLC for a local event at physical time `now_ms`, returning the new strictly
    /// greater [`Hlc`].
    ///
    /// # Panics
    /// Panics only if the 48-bit millisecond clock (`~year 10889 AD`) is completely exhausted.
    #[inline]
    pub fn tick(&mut self, now_ms: u64) -> Self {
        self.try_tick(now_ms)
            .expect("48-bit HLC wall clock exhausted")
    }

    /// Merges a `remote_hlc` at physical time `now_ms`, rejecting remote timestamps whose
    /// `wall_ms` exceeds `now_ms.saturating_add(DEFAULT_MAX_DRIFT_MS)`.
    #[inline]
    pub fn observe(&mut self, remote_hlc: Self, now_ms: u64) -> Result<Self, CollabError> {
        self.observe_with_max_drift(remote_hlc, now_ms, DEFAULT_MAX_DRIFT_MS)
    }

    /// Merges a `remote_hlc` at physical time `now_ms`, enforcing a custom `max_drift_ms` ceiling.
    ///
    /// On error (`ClockDriftExceeded` or `ClockOverflow`), `self` is left completely unmodified
    /// so a drifted/malicious peer cannot poison local timestamps.
    #[inline]
    pub fn observe_with_max_drift(
        &mut self,
        remote_hlc: Self,
        now_ms: u64,
        max_drift_ms: u64,
    ) -> Result<Self, CollabError> {
        let remote_wall = remote_hlc.wall_ms();
        let max_allowed_wall = now_ms.saturating_add(max_drift_ms);
        if remote_wall > max_allowed_wall {
            return Err(CollabError::ClockDriftExceeded {
                remote_wall_ms: remote_wall,
                now_ms,
                max_drift_ms,
            });
        }
        self.observe_unbounded(remote_hlc, now_ms)
    }

    /// Merges a `remote_hlc` at physical time `now_ms` without future-drift rejection
    /// (used when loading persisted snapshots from disk).
    ///
    /// Guarantees the updated local [`Hlc`] is strictly greater than both the prior `self`
    /// and `remote_hlc`.
    #[inline]
    pub fn observe_unbounded(
        &mut self,
        remote_hlc: Self,
        now_ms: u64,
    ) -> Result<Self, CollabError> {
        let phys_packed = now_ms.min(HLC_MAX_WALL_MS) << HLC_LOGICAL_BITS;
        let max_prev = self.packed_time.max(remote_hlc.packed_time);
        if phys_packed > max_prev {
            self.packed_time = phys_packed;
        } else {
            if max_prev == HLC_MAX_PACKED {
                return Err(CollabError::ClockOverflow);
            }
            self.packed_time = max_prev + 1;
        }
        Ok(*self)
    }
}

/// Stateful per-peer Hybrid Logical Clock generator with configurable future-drift protection.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct HlcClock {
    current: Hlc,
    max_drift_ms: u64,
}

impl HlcClock {
    /// Creates a new [`HlcClock`] for `peer_id` with [`DEFAULT_MAX_DRIFT_MS`] (`300,000` ms).
    #[inline]
    pub const fn new(peer_id: u32) -> Self {
        Self {
            current: Hlc::for_peer(peer_id),
            max_drift_ms: DEFAULT_MAX_DRIFT_MS,
        }
    }

    /// Configures a custom maximum allowed future clock drift in milliseconds.
    #[inline]
    pub const fn with_max_drift_ms(mut self, max_drift_ms: u64) -> Self {
        self.max_drift_ms = max_drift_ms;
        self
    }

    /// Updates the maximum allowed future clock drift in milliseconds.
    #[inline]
    pub fn set_max_drift_ms(&mut self, max_drift_ms: u64) {
        self.max_drift_ms = max_drift_ms;
    }

    #[inline]
    pub const fn max_drift_ms(&self) -> u64 {
        self.max_drift_ms
    }

    #[inline]
    pub const fn peer_id(&self) -> u32 {
        self.current.peer_id
    }

    /// Last emitted or observed [`Hlc`] on this replica.
    #[inline]
    pub const fn current(&self) -> Hlc {
        self.current
    }

    /// Emits the next strictly greater [`Hlc`] for a local mutation at `now_ms`.
    #[inline]
    pub fn tick(&mut self, now_ms: u64) -> Hlc {
        self.current.tick(now_ms)
    }

    /// Fallible variant of [`Self::tick`].
    #[inline]
    pub fn try_tick(&mut self, now_ms: u64) -> Result<Hlc, CollabError> {
        self.current.try_tick(now_ms)
    }

    /// Validates that `remote_hlc` does not exceed `now_ms + self.max_drift_ms` without mutating state.
    #[inline]
    pub fn check_drift(&self, remote_hlc: Hlc, now_ms: u64) -> Result<(), CollabError> {
        let remote_wall = remote_hlc.wall_ms();
        let max_allowed = now_ms.saturating_add(self.max_drift_ms);
        if remote_wall > max_allowed {
            Err(CollabError::ClockDriftExceeded {
                remote_wall_ms: remote_wall,
                now_ms,
                max_drift_ms: self.max_drift_ms,
            })
        } else {
            Ok(())
        }
    }

    /// Observes a remote [`Hlc`] at `now_ms`, enforcing `self.max_drift_ms`.
    #[inline]
    pub fn observe(&mut self, remote_hlc: Hlc, now_ms: u64) -> Result<Hlc, CollabError> {
        self.current
            .observe_with_max_drift(remote_hlc, now_ms, self.max_drift_ms)
    }

    /// Advances the clock past `remote_hlc` without drift rejection (used on local snapshot load / bootstrap).
    #[inline]
    pub fn observe_unbounded(&mut self, remote_hlc: Hlc, now_ms: u64) -> Result<Hlc, CollabError> {
        self.current.observe_unbounded(remote_hlc, now_ms)
    }
}
