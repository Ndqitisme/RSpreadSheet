//! `rspreadsheet-collab` — Pure-`std` 2D spreadsheet CRDT featuring Hybrid Logical Clocks (HLC),
//! base-256 fractional indexing with automatic window rebalancing, tombstones, compact `RSOP v1`
//! binary op-log, per-peer undo/redo, time-travel checkout, `RSSN v1` snapshot compaction, and
//! `RSWS v1` binary WebSocket wire frame codec (100% byte-compatible with `@rspreadsheet/collab`).

#![forbid(unsafe_code)]

pub mod error;
pub mod frackey;
pub mod hlc;
pub mod oplog;
pub mod records;
pub mod replica;
pub mod rsws;
pub mod snapshot;
pub mod undo;

pub use error::CollabError;
pub use frackey::{
    FracKey, MAX_FRACKEY_LEN, REBALANCE_TARGET_LEN, rebalance_around_index, rebalance_window,
};
pub use hlc::{
    DEFAULT_MAX_DRIFT_MS, HLC_LOGICAL_BITS, HLC_MAX_LOGICAL, HLC_MAX_PACKED, HLC_MAX_WALL_MS, Hlc,
    HlcClock,
};
pub use oplog::{
    BaselineSyncChunk, CellContent, CrdtOp, CrdtValue, FreezePanes, MAX_CHUNKED_ATTACHMENT_BYTES,
    OpId, OpPayload, PeerProgress, RSOP_MAGIC, RSSV_MAGIC, StateVector, decode_rsop_delta,
    encode_rsop_delta, encode_rsop_deltas,
};
pub use records::{Record, RecordKey, Records};
pub use replica::{
    AxisEntry, BOOTSTRAP_PEER_ID, CellRegister, CollabReplica, LocalMutation, LwwReg, MergeKey,
    PeerPresence, SheetBaselineMeta, SheetCrdt, WorkbookBaseline,
};
pub use rsws::{
    AckCheckpointFrame, ClientHelloFrame, ErrorFrame, JS_MAX_SAFE_INTEGER, MAX_COLOR_SLOT,
    MAX_RSWS_FRAME_BYTES, OpDeltaFrame, PresenceUpdateFrame, RSWS_PROTOCOL_VERSION,
    RswsCodecOptions, RswsErrorKind, RswsFrame, RswsFrameType, RswsPeerPresence, RswsProtocolError,
    ServerWelcomeFrame, StableCellCoord, StableCellRange, VisualCellCoord, VisualCellRange,
    ack_checkpoint_flags, client_hello_flags, decode_rsws_frame, decode_rsws_frame_with_options,
    encode_rsws_frame, encode_rsws_frame_with_options, is_retryable_rsws_error_code,
    op_delta_flags, presence_flags, rsws_error_code,
};
pub use snapshot::{CompactedState, RSSN_MAGIC, decode_compacted_state, encode_compacted_state};
pub use undo::{
    DEFAULT_MAX_UNDO_HISTORY, PeerUndoManager, PeerUndoTransaction, UndoRecord, UndoTarget,
    UndoTransition,
};
