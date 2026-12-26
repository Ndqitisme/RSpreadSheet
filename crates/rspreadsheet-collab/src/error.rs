//! Unified error types for `rspreadsheet-collab` CRDT, binary `RSOP`/`RSSN` codecs, and `RSWS v1`.

use std::fmt;

use rspreadsheet_model::{AxisError, GridBoundsError, MergeError, WorkbookError};

use crate::hlc::Hlc;
use crate::rsws::RswsProtocolError;

/// Errors returned by `rspreadsheet-collab` operations and binary decoders.
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum CollabError {
    /// Physical wall-clock timestamp exceeds 48-bit HLC limit (`(1 << 48) - 1` ms) or overflowed.
    ClockOverflow,
    /// Remote HLC timestamp drifted too far ahead of local physical `now_ms`.
    ClockDriftExceeded {
        remote_wall_ms: u64,
        now_ms: u64,
        max_drift_ms: u64,
    },
    /// Requested time-travel timestamp precedes the compaction horizon (`min_available_hlc`).
    HistoryCompacted {
        requested_hlc: Hlc,
        min_available_hlc: Hlc,
    },
    /// Invalid [`crate::FracKey`] (empty or ends with forbidden `0x00` trailing byte).
    InvalidFracKey,
    /// Caller passed `left >= right` to [`crate::FracKey::try_between`].
    InvalidFracKeyOrder,
    /// Binary `RSOP` / `RSSV` / `RSSN` payload has wrong magic header or unsupported version.
    InvalidBinaryHeader {
        expected: &'static str,
    },
    /// Binary buffer ended unexpectedly before all declared fields were read.
    TruncatedBuffer {
        context: &'static str,
    },
    /// Unexpected trailing bytes remained after decoding a complete binary payload.
    TrailingBytes {
        remaining: usize,
    },
    /// Varint exceeded maximum bit width (`u32` or `u64`).
    VarintOverflow,
    /// Invalid UTF-8 string inside a binary payload.
    InvalidUtf8 {
        context: &'static str,
    },
    /// Unknown discriminant or out-of-range field value inside a binary payload.
    CorruptedPayload {
        context: &'static str,
    },
    /// The edited row or column is neither in the workbook nor in the shared state. A blank row or
    /// column allocated on the workbook is discarded when it is rebuilt; look its ID up again.
    UnknownAxisId,
    /// Underlying worksheet / workbook model constraint error.
    Workbook(WorkbookError),
    /// Underlying grid dimension or axis ID error.
    GridBounds(GridBoundsError),
    /// Underlying cell merge validation error.
    Merge(MergeError),
    /// Underlying RSWS v1 WebSocket wire frame error.
    Rsws(RswsProtocolError),
}

impl fmt::Display for CollabError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::ClockOverflow => f.write_str("48-bit HLC wall clock overflowed"),
            Self::ClockDriftExceeded {
                remote_wall_ms,
                now_ms,
                max_drift_ms,
            } => write!(
                f,
                "remote HLC wall time ({remote_wall_ms} ms) exceeds local now ({now_ms} ms) by more than allowed drift ({max_drift_ms} ms)"
            ),
            Self::HistoryCompacted {
                requested_hlc,
                min_available_hlc,
            } => write!(
                f,
                "requested checkout HLC ({requested_hlc:?}) precedes compacted history horizon ({min_available_hlc:?})"
            ),
            Self::UnknownAxisId => f.write_str("edited row or column does not exist on the sheet"),
            Self::InvalidFracKey => {
                f.write_str("invalid FracKey: key must be non-empty and must not end with 0x00")
            }
            Self::InvalidFracKeyOrder => {
                f.write_str("invalid FracKey bounds: left bound must be strictly less than right bound")
            }
            Self::InvalidBinaryHeader { expected } => {
                write!(f, "invalid binary magic header or version (expected {expected})")
            }
            Self::TruncatedBuffer { context } => {
                write!(f, "truncated binary buffer while decoding {context}")
            }
            Self::TrailingBytes { remaining } => {
                write!(f, "unexpected {remaining} trailing byte(s) after binary payload")
            }
            Self::VarintOverflow => f.write_str("LEB128 varint overflowed target integer width"),
            Self::InvalidUtf8 { context } => {
                write!(f, "invalid UTF-8 string while decoding {context}")
            }
            Self::CorruptedPayload { context } => {
                write!(f, "corrupted or out-of-range field in {context}")
            }
            Self::Workbook(err) => fmt::Display::fmt(err, f),
            Self::GridBounds(err) => fmt::Display::fmt(err, f),
            Self::Merge(err) => fmt::Display::fmt(err, f),
            Self::Rsws(err) => fmt::Display::fmt(err, f),
        }
    }
}

impl std::error::Error for CollabError {}

impl From<WorkbookError> for CollabError {
    #[inline]
    fn from(err: WorkbookError) -> Self {
        Self::Workbook(err)
    }
}

impl From<GridBoundsError> for CollabError {
    #[inline]
    fn from(err: GridBoundsError) -> Self {
        Self::GridBounds(err)
    }
}

impl From<AxisError> for CollabError {
    #[inline]
    fn from(err: AxisError) -> Self {
        Self::GridBounds(GridBoundsError::Axis(err))
    }
}

impl From<MergeError> for CollabError {
    #[inline]
    fn from(err: MergeError) -> Self {
        Self::Merge(err)
    }
}

impl From<RswsProtocolError> for CollabError {
    #[inline]
    fn from(err: RswsProtocolError) -> Self {
        Self::Rsws(err)
    }
}
