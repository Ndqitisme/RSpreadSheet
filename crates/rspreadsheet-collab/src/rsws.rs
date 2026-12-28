//! RSWS v1 Binary WebSocket Frame Codec (Little-Endian) — 100% byte-for-byte compatible
//! with `packages/collab/src/protocol.ts` (`@rspreadsheet/collab`).
//!
//! Wire frame specifications (`packages/collab/src/protocol.ts`):
//! - `0x01 CLIENT_HELLO`:
//!   `[tag: u8][ver: u8][flags: u8][room_id: u16str][auth: u16str][sv: u32bytes][display_name?: u16str if flags & 0x01]`
//! - `0x02 SERVER_WELCOME`:
//!   `[tag: u8][peer_id: u32][color_slot: u8][missing_delta: u32bytes][peer_count: u16][PresenceRecord * peer_count]`
//! - `0x03 OP_DELTA`:
//!   `[tag: u8][flags: u8][delta: u32bytes][origin_peer_id?: u32 if flags & 0x01][client_seq?: u64 if flags & 0x02]`
//! - `0x04 PRESENCE_UPDATE`:
//!   `[tag: u8][PresenceRecord]`
//!   where `PresenceRecord = [flags: u8][peer_id: u32][color_slot: u8][sheet_id: u16][name: u16str][coords...]`
//!     - `flags & 0x01`: `HasCursor`
//!     - `flags & 0x02`: `HasSelection`
//!     - `flags & 0x04`: `IsLeaving`
//!     - `flags & 0x08`: `CoordIsStableU64` (`0` = `u32` visual row/col, `1` = `u64` StableId `RowId`/`ColId`)
//! - `0x05 ACK_CHECKPOINT`:
//!   `[tag: u8][flags: u8][state_vector: u32bytes][server_timestamp_ms?: u64 if flags & 0x01][acked_client_seq?: u64 if flags & 0x02]`
//! - `0x7F ERROR_FRAME`:
//!   `[tag: u8][error_code: u16][reason: u16str]`
//!
//! Hard invariant: Any frame exceeding [`MAX_RSWS_FRAME_BYTES`] (`16 MiB`) is rejected as a
//! whole with [`RswsErrorKind::FrameTooLarge`] — never silently truncated.

use std::fmt;

use rspreadsheet_model::{ColId, RowId, SheetId};

/// Wire protocol version (`2`).
pub const RSWS_PROTOCOL_VERSION: u8 = 2;

/// Hard upper limit per RSWS binary WebSocket frame: `16 MiB` (`16,777,216` bytes).
pub const MAX_RSWS_FRAME_BYTES: usize = 16 * 1024 * 1024;

/// Maximum valid peer presence color slot index (`0..=11`, 12 slots total).
pub const MAX_COLOR_SLOT: u8 = 11;

/// Minimum allowed collaboration room timezone offset in minutes (`-12:00` = `-720`).
pub const MIN_ROOM_TIMEZONE_OFFSET_MINUTES: i16 = -720;

/// Maximum allowed collaboration room timezone offset in minutes (`+14:00` = `+840`).
pub const MAX_ROOM_TIMEZONE_OFFSET_MINUTES: i16 = 840;

/// Extended `SERVER_WELCOME` wire tag (`0x08`) carrying upfront `flags: u8` and optional
/// room timezone offset (`i16` LE minutes), keeping `0x02` byte-identical for UTC rooms.
pub const SERVER_WELCOME_EXT_TAG: u8 = 0x08;

/// `SERVER_WELCOME` extended frame bit flags (`0x01`).
pub mod server_welcome_ext_flags {
    pub const HAS_TIMEZONE_OFFSET: u8 = 0x01;
    pub const MASK: u8 = HAS_TIMEZONE_OFFSET;
}

/// JavaScript `Number.MAX_SAFE_INTEGER` (`2^53 - 1` = `9,007,199,254,740,991`), enforced on
/// `client_seq`, `server_timestamp_ms`, and `acked_client_seq` for 100% JS interoperability.
pub const JS_MAX_SAFE_INTEGER: u64 = (1u64 << 53) - 1;

/// `CLIENT_HELLO` bit flags (`0x01`).
pub mod client_hello_flags {
    pub const HAS_DISPLAY_NAME: u8 = 0x01;
    pub const MASK: u8 = HAS_DISPLAY_NAME;
}

/// `OP_DELTA` bit flags (`0x01 | 0x02`).
pub mod op_delta_flags {
    pub const HAS_ORIGIN_PEER_ID: u8 = 0x01;
    pub const HAS_CLIENT_SEQ: u8 = 0x02;
    pub const MASK: u8 = HAS_ORIGIN_PEER_ID | HAS_CLIENT_SEQ;
}

/// `PresenceRecord` / `PRESENCE_UPDATE` bit flags (`0x01..0x08`).
pub mod presence_flags {
    pub const HAS_CURSOR: u8 = 0x01;
    pub const HAS_SELECTION: u8 = 0x02;
    pub const IS_LEAVING: u8 = 0x04;
    pub const COORD_IS_STABLE_U64: u8 = 0x08;
    pub const MASK: u8 = HAS_CURSOR | HAS_SELECTION | IS_LEAVING | COORD_IS_STABLE_U64;
}

/// `ACK_CHECKPOINT` bit flags (`0x01 | 0x02`).
pub mod ack_checkpoint_flags {
    pub const HAS_SERVER_TIMESTAMP: u8 = 0x01;
    pub const HAS_ACKED_CLIENT_SEQ: u8 = 0x02;
    pub const MASK: u8 = HAS_SERVER_TIMESTAMP | HAS_ACKED_CLIENT_SEQ;
}

/// Optional attributed `ERROR_FRAME` wire tag (`0x7D`) carrying upfront `flags: u8`
/// (`[0x7D][flags: u8][error_code: u16][reason: u16str][rejected_client_seq: u64]`),
/// preserving `0x7F` 100% wire-compatible with v1 handshake rejections AND strictly prefix-free.
pub const ERROR_FRAME_ATTRIBUTED_TAG: u8 = 0x7D;

/// `ERROR_FRAME` attributed extension bit flags (`0x01`).
pub mod error_frame_ext_flags {
    pub const HAS_REJECTED_CLIENT_SEQ: u8 = 0x01;
    pub const MASK: u8 = HAS_REJECTED_CLIENT_SEQ;
}

/// Frame type discriminants matching `RswsFrameType` in `@rspreadsheet/collab`.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
#[repr(u8)]
pub enum RswsFrameType {
    ClientHello = 0x01,
    ServerWelcome = 0x02,
    OpDelta = 0x03,
    PresenceUpdate = 0x04,
    AckCheckpoint = 0x05,
    ErrorFrame = 0x7F,
}

impl RswsFrameType {
    #[inline]
    pub const fn tag(self) -> u8 {
        self as u8
    }

    #[inline]
    pub const fn from_tag(tag: u8) -> Option<Self> {
        match tag {
            0x01 => Some(Self::ClientHello),
            0x02 => Some(Self::ServerWelcome),
            0x03 => Some(Self::OpDelta),
            0x04 => Some(Self::PresenceUpdate),
            0x05 => Some(Self::AckCheckpoint),
            0x7F => Some(Self::ErrorFrame),
            _ => None,
        }
    }
}

/// Standard RSWS `ERROR_FRAME` numeric error codes (`u16`).
pub mod rsws_error_code {
    pub const INVALID_PROTOCOL: u16 = 1001;
    pub const MALFORMED_FRAME: u16 = 1002;
    pub const FRAME_TOO_LARGE: u16 = 1003;
    pub const AUTH_FAILED: u16 = 2001;
    pub const AUTH_EXPIRED: u16 = 2002;
    pub const ROOM_NOT_FOUND: u16 = 2003;
    pub const FORBIDDEN_WRITE: u16 = 2004;
    pub const RATE_LIMITED: u16 = 3001;
    pub const SERVER_BUSY: u16 = 3002;
    /// Server failed to persist the room's `.xlsx` workbook to disk (non-fatal room notice).
    pub const SAVE_FAILED: u16 = 4001;
    /// One or more oversized attachments were omitted from live catch-up sync while remaining
    /// preserved on the server's saved `.xlsx` workbook (non-fatal room notice).
    pub const ATTACHMENTS_OMITTED: u16 = 4002;
    pub const INTERNAL_ERROR: u16 = 5000;
}

/// Returns `true` when an `ERROR_FRAME` `error_code` represents a transient/retryable error
/// (matching `isRetryableRswsErrorCode` in `packages/collab/src/protocol.ts`).
#[inline]
pub const fn is_retryable_rsws_error_code(error_code: u16) -> bool {
    error_code == rsws_error_code::RATE_LIMITED
        || error_code == rsws_error_code::SERVER_BUSY
        || error_code == rsws_error_code::INTERNAL_ERROR
        || (error_code >= 3000 && error_code < 4000)
        || (error_code >= 5000 && error_code < 6000)
}

/// Error codes matching `RswsProtocolErrorCode` in `@rspreadsheet/collab`.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub enum RswsErrorKind {
    FrameTooLarge,
    EmptyFrame,
    UnknownFrameType,
    UnsupportedProtocolVersion,
    TruncatedFrame,
    TrailingBytes,
    InvalidUtf8,
    InvalidField,
}

impl RswsErrorKind {
    /// Canonical string code matching TypeScript `RswsProtocolError.code`.
    #[inline]
    pub const fn as_code_str(self) -> &'static str {
        match self {
            Self::FrameTooLarge => "FRAME_TOO_LARGE",
            Self::EmptyFrame => "EMPTY_FRAME",
            Self::UnknownFrameType => "UNKNOWN_FRAME_TYPE",
            Self::UnsupportedProtocolVersion => "UNSUPPORTED_PROTOCOL_VERSION",
            Self::TruncatedFrame => "TRUNCATED_FRAME",
            Self::TrailingBytes => "TRAILING_BYTES",
            Self::InvalidUtf8 => "INVALID_UTF8",
            Self::InvalidField => "INVALID_FIELD",
        }
    }
}

/// Detailed RSWS v1 codec validation or framing error.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct RswsProtocolError {
    pub kind: RswsErrorKind,
    pub message: String,
    pub byte_length: Option<usize>,
    pub max_bytes: Option<usize>,
}

impl RswsProtocolError {
    pub fn new(kind: RswsErrorKind, message: impl Into<String>) -> Self {
        Self {
            kind,
            message: message.into(),
            byte_length: None,
            max_bytes: None,
        }
    }

    pub fn with_lengths(
        kind: RswsErrorKind,
        message: impl Into<String>,
        byte_length: Option<usize>,
        max_bytes: Option<usize>,
    ) -> Self {
        Self {
            kind,
            message: message.into(),
            byte_length,
            max_bytes,
        }
    }
}

impl fmt::Display for RswsProtocolError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "[{}] {}", self.kind.as_code_str(), self.message)
    }
}

impl std::error::Error for RswsProtocolError {}

/// Codec configuration options matching `RswsCodecOptions` in `@rspreadsheet/collab`.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default)]
pub struct RswsCodecOptions {
    /// Optional custom frame size ceiling (must be in `1..=MAX_RSWS_FRAME_BYTES`).
    pub max_frame_bytes: Option<usize>,
}

/// Zero-based visual cell coordinate (`u32`, wire `PresenceFlags::COORD_IS_STABLE_U64 == 0`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct VisualCellCoord {
    pub row: u32,
    pub col: u32,
}

impl VisualCellCoord {
    #[inline]
    pub const fn new(row: u32, col: u32) -> Self {
        Self { row, col }
    }
}

/// Zero-based visual cell range (`u32`, wire `PresenceFlags::COORD_IS_STABLE_U64 == 0`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct VisualCellRange {
    pub start_row: u32,
    pub start_col: u32,
    pub end_row: u32,
    pub end_col: u32,
}

impl VisualCellRange {
    #[inline]
    pub const fn new(start_row: u32, start_col: u32, end_row: u32, end_col: u32) -> Self {
        Self {
            start_row,
            start_col,
            end_row,
            end_col,
        }
    }
}

/// 64-bit CRDT StableId cursor coordinate (`wire PresenceFlags::COORD_IS_STABLE_U64 == 1`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct StableCellCoord {
    pub row_id: RowId,
    pub col_id: ColId,
}

impl StableCellCoord {
    #[inline]
    pub const fn new(row_id: RowId, col_id: ColId) -> Self {
        Self { row_id, col_id }
    }
}

/// 64-bit CRDT StableId selection range (`wire PresenceFlags::COORD_IS_STABLE_U64 == 1`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct StableCellRange {
    pub start_row_id: RowId,
    pub start_col_id: ColId,
    pub end_row_id: RowId,
    pub end_col_id: ColId,
}

impl StableCellRange {
    #[inline]
    pub const fn new(
        start_row_id: RowId,
        start_col_id: ColId,
        end_row_id: RowId,
        end_col_id: ColId,
    ) -> Self {
        Self {
            start_row_id,
            start_col_id,
            end_row_id,
            end_col_id,
        }
    }
}

/// Wire presence record supporting both visual `u32` coordinates (`bit3 = 0`) and
/// 64-bit CRDT `RowId`/`ColId` coordinates (`bit3 = 1`), matching `SyncPeerPresence` in TypeScript.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct RswsPeerPresence {
    pub peer_id: u32,
    pub display_name: String,
    pub color_slot: u8,
    pub active_sheet_id: SheetId,
    pub cursor: Option<VisualCellCoord>,
    pub selection: Option<VisualCellRange>,
    pub stable_cursor: Option<StableCellCoord>,
    pub stable_selection: Option<StableCellRange>,
}

impl RswsPeerPresence {
    /// Creates a baseline presence record without cursor or selection coordinates.
    pub fn new(
        peer_id: u32,
        display_name: impl Into<String>,
        color_slot: u8,
        active_sheet_id: SheetId,
    ) -> Self {
        Self {
            peer_id,
            display_name: display_name.into(),
            color_slot,
            active_sheet_id,
            cursor: None,
            selection: None,
            stable_cursor: None,
            stable_selection: None,
        }
    }
}

/// `0x01 CLIENT_HELLO` frame.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct ClientHelloFrame {
    pub protocol_version: u8,
    pub room_id: String,
    pub auth_token_or_pin: String,
    pub state_vector: Vec<u8>,
    pub display_name: Option<String>,
}

/// `0x02 SERVER_WELCOME` frame.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct ServerWelcomeFrame {
    pub assigned_peer_id: u32,
    pub color_slot: u8,
    pub missing_delta: Vec<u8>,
    pub active_peers: Vec<RswsPeerPresence>,
    /// Canonical room timezone offset in minutes relative to UTC (`-720..=840`; `0` = UTC).
    pub room_timezone_offset_minutes: i16,
}

/// `0x03 OP_DELTA` frame.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct OpDeltaFrame {
    pub delta: Vec<u8>,
    pub origin_peer_id: Option<u32>,
    pub client_seq: Option<u64>,
}

/// `0x04 PRESENCE_UPDATE` frame.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct PresenceUpdateFrame {
    pub presence: RswsPeerPresence,
    pub leaving: bool,
}

/// `0x05 ACK_CHECKPOINT` frame.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct AckCheckpointFrame {
    pub state_vector: Vec<u8>,
    pub server_timestamp_ms: Option<u64>,
    pub acked_client_seq: Option<u64>,
}

/// `0x7F ERROR_FRAME` frame.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct ErrorFrame {
    pub error_code: u16,
    pub reason: String,
    /// Optional client sequence number (`OP_DELTA.client_seq`) identifying the exact rejected edit.
    pub rejected_client_seq: Option<u64>,
}

/// Union of all 6 `RSWS v1` WebSocket binary frames.
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum RswsFrame {
    ClientHello(ClientHelloFrame),
    ServerWelcome(ServerWelcomeFrame),
    OpDelta(OpDeltaFrame),
    PresenceUpdate(PresenceUpdateFrame),
    AckCheckpoint(AckCheckpointFrame),
    Error(ErrorFrame),
}

impl RswsFrame {
    /// Returns the 1-byte wire frame type discriminant.
    #[inline]
    pub const fn frame_type(&self) -> RswsFrameType {
        match self {
            Self::ClientHello(_) => RswsFrameType::ClientHello,
            Self::ServerWelcome(_) => RswsFrameType::ServerWelcome,
            Self::OpDelta(_) => RswsFrameType::OpDelta,
            Self::PresenceUpdate(_) => RswsFrameType::PresenceUpdate,
            Self::AckCheckpoint(_) => RswsFrameType::AckCheckpoint,
            Self::Error(_) => RswsFrameType::ErrorFrame,
        }
    }
}

/// Encodes an [`RswsFrame`] using the default `16 MiB` ([`MAX_RSWS_FRAME_BYTES`]) frame ceiling.
#[inline]
pub fn encode_rsws_frame(frame: &RswsFrame) -> Result<Vec<u8>, RswsProtocolError> {
    encode_rsws_frame_with_options(frame, RswsCodecOptions::default())
}

/// Encodes an [`RswsFrame`] into a little-endian binary buffer, rejecting the entire frame
/// without truncation if it would exceed `options.max_frame_bytes` (default `16 MiB`).
pub fn encode_rsws_frame_with_options(
    frame: &RswsFrame,
    options: RswsCodecOptions,
) -> Result<Vec<u8>, RswsProtocolError> {
    let max_bytes = resolve_max_bytes(options.max_frame_bytes)?;
    match frame {
        RswsFrame::ClientHello(f) => encode_client_hello(f, max_bytes),
        RswsFrame::ServerWelcome(f) => encode_server_welcome(f, max_bytes),
        RswsFrame::OpDelta(f) => encode_op_delta(f, max_bytes),
        RswsFrame::PresenceUpdate(f) => encode_presence_update(f, max_bytes),
        RswsFrame::AckCheckpoint(f) => encode_ack_checkpoint(f, max_bytes),
        RswsFrame::Error(f) => encode_error_frame(f, max_bytes),
    }
}

/// Decodes a little-endian binary frame slice using the default `16 MiB` frame ceiling.
#[inline]
pub fn decode_rsws_frame(bytes: &[u8]) -> Result<RswsFrame, RswsProtocolError> {
    decode_rsws_frame_with_options(bytes, RswsCodecOptions::default())
}

/// Decodes a little-endian binary slice into an [`RswsFrame`], strictly enforcing field ranges,
/// reserved flag bits, UTF-8 validity, zero trailing bytes, and the `16 MiB` hard ceiling.
pub fn decode_rsws_frame_with_options(
    bytes: &[u8],
    options: RswsCodecOptions,
) -> Result<RswsFrame, RswsProtocolError> {
    let max_bytes = resolve_max_bytes(options.max_frame_bytes)?;
    if bytes.is_empty() {
        return Err(RswsProtocolError::with_lengths(
            RswsErrorKind::EmptyFrame,
            "RSWS frame cannot be empty (0 bytes).",
            Some(0),
            Some(max_bytes),
        ));
    }
    if bytes.len() > max_bytes {
        return Err(RswsProtocolError::with_lengths(
            RswsErrorKind::FrameTooLarge,
            format!(
                "RSWS frame size {} bytes exceeds limit of {} bytes (16 MiB); frame rejected without truncation.",
                bytes.len(),
                max_bytes
            ),
            Some(bytes.len()),
            Some(max_bytes),
        ));
    }

    let mut reader = BinaryReader::new(bytes);
    let tag = reader.read_u8()?;
    let frame = if tag == ERROR_FRAME_ATTRIBUTED_TAG {
        RswsFrame::Error(decode_attributed_error_frame(&mut reader)?)
    } else if tag == SERVER_WELCOME_EXT_TAG {
        RswsFrame::ServerWelcome(decode_server_welcome_ext(&mut reader)?)
    } else {
        let Some(frame_type) = RswsFrameType::from_tag(tag) else {
            return Err(RswsProtocolError::new(
                RswsErrorKind::UnknownFrameType,
                format!("Unknown RSWS frame tag 0x{tag:02x}."),
            ));
        };

        match frame_type {
            RswsFrameType::ClientHello => RswsFrame::ClientHello(decode_client_hello(&mut reader)?),
            RswsFrameType::ServerWelcome => {
                RswsFrame::ServerWelcome(decode_server_welcome(&mut reader)?)
            }
            RswsFrameType::OpDelta => RswsFrame::OpDelta(decode_op_delta(&mut reader)?),
            RswsFrameType::PresenceUpdate => {
                RswsFrame::PresenceUpdate(decode_presence_update(&mut reader)?)
            }
            RswsFrameType::AckCheckpoint => {
                RswsFrame::AckCheckpoint(decode_ack_checkpoint(&mut reader)?)
            }
            RswsFrameType::ErrorFrame => RswsFrame::Error(decode_error_frame(&mut reader)?),
        }
    };

    if reader.remaining() != 0 {
        return Err(RswsProtocolError::with_lengths(
            RswsErrorKind::TrailingBytes,
            format!(
                "Unexpected {} trailing byte(s) after RSWS frame 0x{tag:02x}.",
                reader.remaining()
            ),
            Some(bytes.len()),
            None,
        ));
    }

    Ok(frame)
}

/* ============================================================================
 * Encoders
 * ============================================================================ */

fn encode_client_hello(
    frame: &ClientHelloFrame,
    max_bytes: usize,
) -> Result<Vec<u8>, RswsProtocolError> {
    if frame.protocol_version == 0 {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            "Field \"protocolVersion\" must be an integer in 1..255, got 0.",
        ));
    }
    if frame.protocol_version != RSWS_PROTOCOL_VERSION {
        let guidance = if frame.protocol_version < RSWS_PROTOCOL_VERSION {
            "client update required"
        } else {
            "server update required"
        };
        return Err(RswsProtocolError::new(
            RswsErrorKind::UnsupportedProtocolVersion,
            format!(
                "Unsupported RSWS protocol version {}; expected {} ({guidance}).",
                frame.protocol_version, RSWS_PROTOCOL_VERSION
            ),
        ));
    }
    let room_bytes = validate_u16_str(&frame.room_id, "roomId")?;
    let auth_bytes = validate_u16_str(&frame.auth_token_or_pin, "authTokenOrPin")?;
    let sv_len_u32 = validate_u32_len(frame.state_vector.len(), max_bytes)?;
    let display_bytes = match &frame.display_name {
        Some(name) => Some(validate_u16_str(name, "displayName")?),
        None => None,
    };
    let flags = if display_bytes.is_some() {
        client_hello_flags::HAS_DISPLAY_NAME
    } else {
        0
    };

    let mut total = 1usize + 1 + 1 + 2 + room_bytes.len() + 2 + auth_bytes.len() + 4;
    total = checked_add_frame_size(total, frame.state_vector.len(), max_bytes)?;
    if let Some(disp) = display_bytes {
        total = checked_add_frame_size(total, 2 + disp.len(), max_bytes)?;
    }
    assert_frame_limit(total, max_bytes)?;

    let mut writer = BinaryWriter::with_capacity(total);
    writer.write_u8(RswsFrameType::ClientHello.tag());
    writer.write_u8(frame.protocol_version);
    writer.write_u8(flags);
    writer.write_u16_bytes(room_bytes);
    writer.write_u16_bytes(auth_bytes);
    writer.write_u32(sv_len_u32);
    writer.write_raw(&frame.state_vector);
    if let Some(disp) = display_bytes {
        writer.write_u16_bytes(disp);
    }
    debug_assert_eq!(writer.buf.len(), total);
    Ok(writer.buf)
}

fn encode_server_welcome(
    frame: &ServerWelcomeFrame,
    max_bytes: usize,
) -> Result<Vec<u8>, RswsProtocolError> {
    if frame.color_slot > MAX_COLOR_SLOT {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!(
                "Field \"colorSlot\" must be an integer in 0..{}, got {}.",
                MAX_COLOR_SLOT, frame.color_slot
            ),
        ));
    }
    if !(MIN_ROOM_TIMEZONE_OFFSET_MINUTES..=MAX_ROOM_TIMEZONE_OFFSET_MINUTES)
        .contains(&frame.room_timezone_offset_minutes)
    {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!(
                "Field \"roomTimezoneOffsetMinutes\" must be in {}..={}, got {}.",
                MIN_ROOM_TIMEZONE_OFFSET_MINUTES,
                MAX_ROOM_TIMEZONE_OFFSET_MINUTES,
                frame.room_timezone_offset_minutes
            ),
        ));
    }
    let Ok(peer_count_u16) = u16::try_from(frame.active_peers.len()) else {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!(
                "Field \"activePeers.length\" exceeds u16 maximum (65535): {}.",
                frame.active_peers.len()
            ),
        ));
    };
    let delta_len_u32 = validate_u32_len(frame.missing_delta.len(), max_bytes)?;

    let mut prepared_peers = Vec::with_capacity(frame.active_peers.len());
    let mut peers_byte_len = 0usize;
    for peer in &frame.active_peers {
        let prep = prepare_presence_record(peer, false)?;
        peers_byte_len = checked_add_frame_size(peers_byte_len, prep.byte_length, max_bytes)?;
        prepared_peers.push(prep);
    }

    let has_non_utc_tz = frame.room_timezone_offset_minutes != 0;
    let mut total = if has_non_utc_tz {
        1usize + 1 + 4 + 1 + 4
    } else {
        1usize + 4 + 1 + 4
    };
    total = checked_add_frame_size(total, frame.missing_delta.len(), max_bytes)?;
    total = checked_add_frame_size(total, 2, max_bytes)?;
    total = checked_add_frame_size(total, peers_byte_len, max_bytes)?;
    if has_non_utc_tz {
        total = checked_add_frame_size(total, 2, max_bytes)?;
    }
    assert_frame_limit(total, max_bytes)?;

    let mut writer = BinaryWriter::with_capacity(total);
    if has_non_utc_tz {
        writer.write_u8(SERVER_WELCOME_EXT_TAG);
        writer.write_u8(server_welcome_ext_flags::HAS_TIMEZONE_OFFSET);
    } else {
        writer.write_u8(RswsFrameType::ServerWelcome.tag());
    }
    writer.write_u32(frame.assigned_peer_id);
    writer.write_u8(frame.color_slot);
    writer.write_u32(delta_len_u32);
    writer.write_raw(&frame.missing_delta);
    writer.write_u16(peer_count_u16);
    for prep in &prepared_peers {
        write_presence_record(&mut writer, prep);
    }
    if has_non_utc_tz {
        writer.write_u16(frame.room_timezone_offset_minutes as u16);
    }
    debug_assert_eq!(writer.buf.len(), total);
    Ok(writer.buf)
}

fn encode_op_delta(
    frame: &OpDeltaFrame,
    max_bytes: usize,
) -> Result<Vec<u8>, RswsProtocolError> {
    let delta_len_u32 = validate_u32_len(frame.delta.len(), max_bytes)?;
    let mut flags = 0u8;
    if frame.origin_peer_id.is_some() {
        flags |= op_delta_flags::HAS_ORIGIN_PEER_ID;
    }
    if let Some(seq) = frame.client_seq {
        assert_safe_js_u64(seq, "clientSeq")?;
        flags |= op_delta_flags::HAS_CLIENT_SEQ;
    }

    let opt_tail = (if frame.origin_peer_id.is_some() { 4 } else { 0 })
        + (if frame.client_seq.is_some() { 8 } else { 0 });
    let mut total = 1usize + 1 + 4 + opt_tail;
    total = checked_add_frame_size(total, frame.delta.len(), max_bytes)?;
    assert_frame_limit(total, max_bytes)?;

    let mut writer = BinaryWriter::with_capacity(total);
    writer.write_u8(RswsFrameType::OpDelta.tag());
    writer.write_u8(flags);
    writer.write_u32(delta_len_u32);
    writer.write_raw(&frame.delta);
    if let Some(peer_id) = frame.origin_peer_id {
        writer.write_u32(peer_id);
    }
    if let Some(seq) = frame.client_seq {
        writer.write_u64(seq);
    }
    debug_assert_eq!(writer.buf.len(), total);
    Ok(writer.buf)
}

fn encode_presence_update(
    frame: &PresenceUpdateFrame,
    max_bytes: usize,
) -> Result<Vec<u8>, RswsProtocolError> {
    let prepared = prepare_presence_record(&frame.presence, frame.leaving)?;
    let total = checked_add_frame_size(1, prepared.byte_length, max_bytes)?;
    assert_frame_limit(total, max_bytes)?;

    let mut writer = BinaryWriter::with_capacity(total);
    writer.write_u8(RswsFrameType::PresenceUpdate.tag());
    write_presence_record(&mut writer, &prepared);
    debug_assert_eq!(writer.buf.len(), total);
    Ok(writer.buf)
}

fn encode_ack_checkpoint(
    frame: &AckCheckpointFrame,
    max_bytes: usize,
) -> Result<Vec<u8>, RswsProtocolError> {
    let sv_len_u32 = validate_u32_len(frame.state_vector.len(), max_bytes)?;
    let mut flags = 0u8;
    if let Some(ts) = frame.server_timestamp_ms {
        assert_safe_js_u64(ts, "serverTimestampMs")?;
        flags |= ack_checkpoint_flags::HAS_SERVER_TIMESTAMP;
    }
    if let Some(seq) = frame.acked_client_seq {
        assert_safe_js_u64(seq, "ackedClientSeq")?;
        flags |= ack_checkpoint_flags::HAS_ACKED_CLIENT_SEQ;
    }

    let opt_tail = (if frame.server_timestamp_ms.is_some() {
        8
    } else {
        0
    }) + (if frame.acked_client_seq.is_some() {
        8
    } else {
        0
    });
    let mut total = 1usize + 1 + 4 + opt_tail;
    total = checked_add_frame_size(total, frame.state_vector.len(), max_bytes)?;
    assert_frame_limit(total, max_bytes)?;

    let mut writer = BinaryWriter::with_capacity(total);
    writer.write_u8(RswsFrameType::AckCheckpoint.tag());
    writer.write_u8(flags);
    writer.write_u32(sv_len_u32);
    writer.write_raw(&frame.state_vector);
    if let Some(ts) = frame.server_timestamp_ms {
        writer.write_u64(ts);
    }
    if let Some(seq) = frame.acked_client_seq {
        writer.write_u64(seq);
    }
    debug_assert_eq!(writer.buf.len(), total);
    Ok(writer.buf)
}

fn encode_error_frame(
    frame: &ErrorFrame,
    max_bytes: usize,
) -> Result<Vec<u8>, RswsProtocolError> {
    let reason_bytes = validate_u16_str(&frame.reason, "reason")?;
    if let Some(seq) = frame.rejected_client_seq {
        assert_safe_js_u64(seq, "rejectedClientSeq")?;
        let total = checked_add_frame_size(1 + 1 + 2 + 2 + 8, reason_bytes.len(), max_bytes)?;
        assert_frame_limit(total, max_bytes)?;

        let mut writer = BinaryWriter::with_capacity(total);
        writer.write_u8(ERROR_FRAME_ATTRIBUTED_TAG);
        writer.write_u8(error_frame_ext_flags::HAS_REJECTED_CLIENT_SEQ);
        writer.write_u16(frame.error_code);
        writer.write_u16_bytes(reason_bytes);
        writer.write_u64(seq);
        debug_assert_eq!(writer.buf.len(), total);
        return Ok(writer.buf);
    }

    let total = checked_add_frame_size(1 + 2 + 2, reason_bytes.len(), max_bytes)?;
    assert_frame_limit(total, max_bytes)?;

    let mut writer = BinaryWriter::with_capacity(total);
    writer.write_u8(RswsFrameType::ErrorFrame.tag());
    writer.write_u16(frame.error_code);
    writer.write_u16_bytes(reason_bytes);
    debug_assert_eq!(writer.buf.len(), total);
    Ok(writer.buf)
}

/* ============================================================================
 * Decoders
 * ============================================================================ */

fn decode_client_hello(reader: &mut BinaryReader<'_>) -> Result<ClientHelloFrame, RswsProtocolError> {
    let protocol_version = reader.read_u8()?;
    if protocol_version != RSWS_PROTOCOL_VERSION {
        let guidance = if protocol_version < RSWS_PROTOCOL_VERSION {
            "client update required"
        } else {
            "server update required"
        };
        return Err(RswsProtocolError::new(
            RswsErrorKind::UnsupportedProtocolVersion,
            format!(
                "Unsupported RSWS protocol version {}; expected {} ({guidance}).",
                protocol_version, RSWS_PROTOCOL_VERSION
            ),
        ));
    }
    let flags = reader.read_u8()?;
    if (flags & !client_hello_flags::MASK) != 0 {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!("Invalid CLIENT_HELLO flags 0x{flags:02x}."),
        ));
    }
    let room_id = reader.read_u16_string("roomId")?;
    let auth_token_or_pin = reader.read_u16_string("authTokenOrPin")?;
    let state_vector = reader.read_u32_bytes("stateVector")?;
    let display_name = if (flags & client_hello_flags::HAS_DISPLAY_NAME) != 0 {
        Some(reader.read_u16_string("displayName")?)
    } else {
        None
    };

    Ok(ClientHelloFrame {
        protocol_version,
        room_id,
        auth_token_or_pin,
        state_vector,
        display_name,
    })
}

fn decode_server_welcome(
    reader: &mut BinaryReader<'_>,
) -> Result<ServerWelcomeFrame, RswsProtocolError> {
    let assigned_peer_id = reader.read_u32()?;
    let color_slot = reader.read_u8()?;
    if color_slot > MAX_COLOR_SLOT {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!(
                "SERVER_WELCOME colorSlot {} out of range 0..{}.",
                color_slot, MAX_COLOR_SLOT
            ),
        ));
    }
    let missing_delta = reader.read_u32_bytes("missingDelta")?;
    let peer_count = reader.read_u16()? as usize;
    // Minimum wire size of one PresenceRecord is 10 bytes (`u8 + u32 + u8 + u16 + u16`).
    if peer_count.saturating_mul(10) > reader.remaining() {
        return Err(RswsProtocolError::with_lengths(
            RswsErrorKind::TruncatedFrame,
            format!(
                "Truncated SERVER_WELCOME activePeers: declared {peer_count} peer(s), only {} byte(s) remaining.",
                reader.remaining()
            ),
            Some(reader.total_len()),
            None,
        ));
    }
    let mut active_peers = Vec::with_capacity(peer_count);
    for _ in 0..peer_count {
        let (presence, _leaving) = read_presence_record(reader)?;
        active_peers.push(presence);
    }

    Ok(ServerWelcomeFrame {
        assigned_peer_id,
        color_slot,
        missing_delta,
        active_peers,
        room_timezone_offset_minutes: 0,
    })
}

fn decode_server_welcome_ext(
    reader: &mut BinaryReader<'_>,
) -> Result<ServerWelcomeFrame, RswsProtocolError> {
    let flags = reader.read_u8()?;
    if flags == 0 || (flags & !server_welcome_ext_flags::MASK) != 0 {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!("Invalid extended SERVER_WELCOME flags 0x{flags:02x}."),
        ));
    }
    let mut base = decode_server_welcome(reader)?;
    if (flags & server_welcome_ext_flags::HAS_TIMEZONE_OFFSET) != 0 {
        let offset = reader.read_u16()? as i16;
        if !(MIN_ROOM_TIMEZONE_OFFSET_MINUTES..=MAX_ROOM_TIMEZONE_OFFSET_MINUTES).contains(&offset)
        {
            return Err(RswsProtocolError::new(
                RswsErrorKind::InvalidField,
                format!(
                    "SERVER_WELCOME roomTimezoneOffsetMinutes {offset} out of range {}..={}.",
                    MIN_ROOM_TIMEZONE_OFFSET_MINUTES, MAX_ROOM_TIMEZONE_OFFSET_MINUTES
                ),
            ));
        }
        base.room_timezone_offset_minutes = offset;
    }
    Ok(base)
}

fn decode_op_delta(reader: &mut BinaryReader<'_>) -> Result<OpDeltaFrame, RswsProtocolError> {
    let flags = reader.read_u8()?;
    if (flags & !op_delta_flags::MASK) != 0 {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!("Invalid OP_DELTA flags 0x{flags:02x}."),
        ));
    }
    let delta = reader.read_u32_bytes("delta")?;
    let origin_peer_id = if (flags & op_delta_flags::HAS_ORIGIN_PEER_ID) != 0 {
        Some(reader.read_u32()?)
    } else {
        None
    };
    let client_seq = if (flags & op_delta_flags::HAS_CLIENT_SEQ) != 0 {
        let raw_seq = reader.read_u64()?;
        if raw_seq > JS_MAX_SAFE_INTEGER {
            return Err(RswsProtocolError::new(
                RswsErrorKind::InvalidField,
                format!("OP_DELTA clientSeq {raw_seq} exceeds JS MAX_SAFE_INTEGER."),
            ));
        }
        Some(raw_seq)
    } else {
        None
    };

    Ok(OpDeltaFrame {
        delta,
        origin_peer_id,
        client_seq,
    })
}

fn decode_presence_update(
    reader: &mut BinaryReader<'_>,
) -> Result<PresenceUpdateFrame, RswsProtocolError> {
    let (presence, leaving) = read_presence_record(reader)?;
    Ok(PresenceUpdateFrame { presence, leaving })
}

fn decode_ack_checkpoint(
    reader: &mut BinaryReader<'_>,
) -> Result<AckCheckpointFrame, RswsProtocolError> {
    let flags = reader.read_u8()?;
    if (flags & !ack_checkpoint_flags::MASK) != 0 {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!("Invalid ACK_CHECKPOINT flags 0x{flags:02x}."),
        ));
    }
    let state_vector = reader.read_u32_bytes("stateVector")?;
    let server_timestamp_ms = if (flags & ack_checkpoint_flags::HAS_SERVER_TIMESTAMP) != 0 {
        let raw_ts = reader.read_u64()?;
        if raw_ts > JS_MAX_SAFE_INTEGER {
            return Err(RswsProtocolError::new(
                RswsErrorKind::InvalidField,
                format!("ACK_CHECKPOINT serverTimestampMs {raw_ts} exceeds JS MAX_SAFE_INTEGER."),
            ));
        }
        Some(raw_ts)
    } else {
        None
    };
    let acked_client_seq = if (flags & ack_checkpoint_flags::HAS_ACKED_CLIENT_SEQ) != 0 {
        let raw_seq = reader.read_u64()?;
        if raw_seq > JS_MAX_SAFE_INTEGER {
            return Err(RswsProtocolError::new(
                RswsErrorKind::InvalidField,
                format!("ACK_CHECKPOINT ackedClientSeq {raw_seq} exceeds JS MAX_SAFE_INTEGER."),
            ));
        }
        Some(raw_seq)
    } else {
        None
    };

    Ok(AckCheckpointFrame {
        state_vector,
        server_timestamp_ms,
        acked_client_seq,
    })
}

fn decode_error_frame(reader: &mut BinaryReader<'_>) -> Result<ErrorFrame, RswsProtocolError> {
    let error_code = reader.read_u16()?;
    let reason = reader.read_u16_string("reason")?;
    Ok(ErrorFrame {
        error_code,
        reason,
        rejected_client_seq: None,
    })
}

fn decode_attributed_error_frame(
    reader: &mut BinaryReader<'_>,
) -> Result<ErrorFrame, RswsProtocolError> {
    let flags = reader.read_u8()?;
    if flags == 0 || (flags & !error_frame_ext_flags::MASK) != 0 {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!("Invalid attributed ERROR_FRAME flags 0x{flags:02x}."),
        ));
    }
    let error_code = reader.read_u16()?;
    let reason = reader.read_u16_string("reason")?;
    let rejected_client_seq = if (flags & error_frame_ext_flags::HAS_REJECTED_CLIENT_SEQ) != 0 {
        let raw_seq = reader.read_u64()?;
        if raw_seq > JS_MAX_SAFE_INTEGER {
            return Err(RswsProtocolError::new(
                RswsErrorKind::InvalidField,
                format!("ERROR_FRAME rejectedClientSeq {raw_seq} exceeds JS MAX_SAFE_INTEGER."),
            ));
        }
        Some(raw_seq)
    } else {
        None
    };
    Ok(ErrorFrame {
        error_code,
        reason,
        rejected_client_seq,
    })
}

/* ============================================================================
 * Presence Record Helpers
 * ============================================================================ */

struct PreparedPresence<'a> {
    flags: u8,
    peer_id: u32,
    color_slot: u8,
    active_sheet_id: u16,
    display_name_bytes: &'a [u8],
    cursor: Option<VisualCellCoord>,
    selection: Option<VisualCellRange>,
    stable_cursor: Option<StableCellCoord>,
    stable_selection: Option<StableCellRange>,
    byte_length: usize,
}

fn prepare_presence_record<'a>(
    presence: &'a RswsPeerPresence,
    leaving: bool,
) -> Result<PreparedPresence<'a>, RswsProtocolError> {
    if presence.color_slot > MAX_COLOR_SLOT {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!(
                "Field \"presence.colorSlot\" must be an integer in 0..{}, got {}.",
                MAX_COLOR_SLOT, presence.color_slot
            ),
        ));
    }
    let display_name_bytes = validate_u16_str(&presence.display_name, "presence.displayName")?;

    let has_visual = presence.cursor.is_some() || presence.selection.is_some();
    let has_stable = presence.stable_cursor.is_some() || presence.stable_selection.is_some();
    if has_visual && has_stable {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            "PeerPresence cannot mix visual u32 coordinates (cursor/selection) with StableId u64 coordinates (stableCursor/stableSelection) in the same frame.",
        ));
    }

    let mut flags = if leaving {
        presence_flags::IS_LEAVING
    } else {
        0
    };
    let mut byte_length = 1usize + 4 + 1 + 2 + 2 + display_name_bytes.len();

    if has_stable {
        flags |= presence_flags::COORD_IS_STABLE_U64;
        if presence.stable_cursor.is_some() {
            flags |= presence_flags::HAS_CURSOR;
            byte_length += 16;
        }
        if presence.stable_selection.is_some() {
            flags |= presence_flags::HAS_SELECTION;
            byte_length += 32;
        }
    } else {
        if presence.cursor.is_some() {
            flags |= presence_flags::HAS_CURSOR;
            byte_length += 8;
        }
        if presence.selection.is_some() {
            flags |= presence_flags::HAS_SELECTION;
            byte_length += 16;
        }
    }

    Ok(PreparedPresence {
        flags,
        peer_id: presence.peer_id,
        color_slot: presence.color_slot,
        active_sheet_id: presence.active_sheet_id.0,
        display_name_bytes,
        cursor: presence.cursor,
        selection: presence.selection,
        stable_cursor: presence.stable_cursor,
        stable_selection: presence.stable_selection,
        byte_length,
    })
}

fn write_presence_record(writer: &mut BinaryWriter, rec: &PreparedPresence<'_>) {
    writer.write_u8(rec.flags);
    writer.write_u32(rec.peer_id);
    writer.write_u8(rec.color_slot);
    writer.write_u16(rec.active_sheet_id);
    writer.write_u16_bytes(rec.display_name_bytes);

    if (rec.flags & presence_flags::COORD_IS_STABLE_U64) != 0 {
        if let Some(cur) = rec.stable_cursor {
            writer.write_u64(cur.row_id.0);
            writer.write_u64(cur.col_id.0);
        }
        if let Some(sel) = rec.stable_selection {
            writer.write_u64(sel.start_row_id.0);
            writer.write_u64(sel.start_col_id.0);
            writer.write_u64(sel.end_row_id.0);
            writer.write_u64(sel.end_col_id.0);
        }
    } else {
        if let Some(cur) = rec.cursor {
            writer.write_u32(cur.row);
            writer.write_u32(cur.col);
        }
        if let Some(sel) = rec.selection {
            writer.write_u32(sel.start_row);
            writer.write_u32(sel.start_col);
            writer.write_u32(sel.end_row);
            writer.write_u32(sel.end_col);
        }
    }
}

fn read_presence_record(
    reader: &mut BinaryReader<'_>,
) -> Result<(RswsPeerPresence, bool), RswsProtocolError> {
    let flags = reader.read_u8()?;
    if (flags & !presence_flags::MASK) != 0 {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!("Invalid presence flags 0x{flags:02x}."),
        ));
    }
    let peer_id = reader.read_u32()?;
    let color_slot = reader.read_u8()?;
    if color_slot > MAX_COLOR_SLOT {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!(
                "Presence colorSlot {} out of range 0..{}.",
                color_slot, MAX_COLOR_SLOT
            ),
        ));
    }
    let active_sheet_id = SheetId(reader.read_u16()?);
    let display_name = reader.read_u16_string("presence.displayName")?;

    let is_stable_u64 = (flags & presence_flags::COORD_IS_STABLE_U64) != 0;
    let mut cursor = None;
    let mut selection = None;
    let mut stable_cursor = None;
    let mut stable_selection = None;

    if is_stable_u64 {
        if (flags & presence_flags::HAS_CURSOR) != 0 {
            let row_id = RowId(reader.read_u64()?);
            let col_id = ColId(reader.read_u64()?);
            stable_cursor = Some(StableCellCoord { row_id, col_id });
        }
        if (flags & presence_flags::HAS_SELECTION) != 0 {
            let start_row_id = RowId(reader.read_u64()?);
            let start_col_id = ColId(reader.read_u64()?);
            let end_row_id = RowId(reader.read_u64()?);
            let end_col_id = ColId(reader.read_u64()?);
            stable_selection = Some(StableCellRange {
                start_row_id,
                start_col_id,
                end_row_id,
                end_col_id,
            });
        }
    } else {
        if (flags & presence_flags::HAS_CURSOR) != 0 {
            let row = reader.read_u32()?;
            let col = reader.read_u32()?;
            cursor = Some(VisualCellCoord { row, col });
        }
        if (flags & presence_flags::HAS_SELECTION) != 0 {
            let start_row = reader.read_u32()?;
            let start_col = reader.read_u32()?;
            let end_row = reader.read_u32()?;
            let end_col = reader.read_u32()?;
            selection = Some(VisualCellRange {
                start_row,
                start_col,
                end_row,
                end_col,
            });
        }
    }

    let presence = RswsPeerPresence {
        peer_id,
        display_name,
        color_slot,
        active_sheet_id,
        cursor,
        selection,
        stable_cursor,
        stable_selection,
    };
    let leaving = (flags & presence_flags::IS_LEAVING) != 0;
    Ok((presence, leaving))
}

/* ============================================================================
 * Little-Endian Binary Writer, Reader & Validation Helpers
 * ============================================================================ */

struct BinaryWriter {
    buf: Vec<u8>,
}

impl BinaryWriter {
    #[inline]
    fn with_capacity(cap: usize) -> Self {
        Self {
            buf: Vec::with_capacity(cap),
        }
    }

    #[inline]
    fn write_u8(&mut self, val: u8) {
        self.buf.push(val);
    }

    #[inline]
    fn write_u16(&mut self, val: u16) {
        self.buf.extend_from_slice(&val.to_le_bytes());
    }

    #[inline]
    fn write_u32(&mut self, val: u32) {
        self.buf.extend_from_slice(&val.to_le_bytes());
    }

    #[inline]
    fn write_u64(&mut self, val: u64) {
        self.buf.extend_from_slice(&val.to_le_bytes());
    }

    #[inline]
    fn write_u16_bytes(&mut self, bytes: &[u8]) {
        self.write_u16(bytes.len() as u16);
        self.buf.extend_from_slice(bytes);
    }

    #[inline]
    fn write_raw(&mut self, bytes: &[u8]) {
        self.buf.extend_from_slice(bytes);
    }
}

struct BinaryReader<'a> {
    bytes: &'a [u8],
    offset: usize,
}

impl<'a> BinaryReader<'a> {
    #[inline]
    const fn new(bytes: &'a [u8]) -> Self {
        Self { bytes, offset: 0 }
    }

    #[inline]
    const fn total_len(&self) -> usize {
        self.bytes.len()
    }

    #[inline]
    const fn remaining(&self) -> usize {
        self.bytes.len() - self.offset
    }

    #[inline]
    fn take(&mut self, len: usize, field_name: &str) -> Result<&'a [u8], RswsProtocolError> {
        if len > self.remaining() {
            return Err(RswsProtocolError::with_lengths(
                RswsErrorKind::TruncatedFrame,
                format!(
                    "Truncated RSWS frame while reading {field_name}: need {len} byte(s), only {} remaining.",
                    self.remaining()
                ),
                Some(self.bytes.len()),
                None,
            ));
        }
        let slice = &self.bytes[self.offset..self.offset + len];
        self.offset += len;
        Ok(slice)
    }

    #[inline]
    fn read_u8(&mut self) -> Result<u8, RswsProtocolError> {
        Ok(self.take(1, "u8")?[0])
    }

    #[inline]
    fn read_u16(&mut self) -> Result<u16, RswsProtocolError> {
        let s = self.take(2, "u16")?;
        Ok(u16::from_le_bytes([s[0], s[1]]))
    }

    #[inline]
    fn read_u32(&mut self) -> Result<u32, RswsProtocolError> {
        let s = self.take(4, "u32")?;
        Ok(u32::from_le_bytes([s[0], s[1], s[2], s[3]]))
    }

    #[inline]
    fn read_u64(&mut self) -> Result<u64, RswsProtocolError> {
        let s = self.take(8, "u64")?;
        Ok(u64::from_le_bytes([
            s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7],
        ]))
    }

    fn read_u16_string(&mut self, field_name: &str) -> Result<String, RswsProtocolError> {
        let len = self.read_u16()? as usize;
        let slice = self.take(len, field_name)?;
        match std::str::from_utf8(slice) {
            Ok(s) => Ok(s.to_owned()),
            Err(_) => Err(RswsProtocolError::new(
                RswsErrorKind::InvalidUtf8,
                format!("Invalid UTF-8 byte sequence in RSWS field \"{field_name}\"."),
            )),
        }
    }

    fn read_u32_bytes(&mut self, field_name: &str) -> Result<Vec<u8>, RswsProtocolError> {
        let len_u32 = self.read_u32()?;
        let Ok(len) = usize::try_from(len_u32) else {
            return Err(RswsProtocolError::with_lengths(
                RswsErrorKind::TruncatedFrame,
                format!("Truncated RSWS frame while reading {field_name}."),
                Some(self.bytes.len()),
                None,
            ));
        };
        let slice = self.take(len, field_name)?;
        Ok(slice.to_vec())
    }
}

#[inline]
fn resolve_max_bytes(override_max: Option<usize>) -> Result<usize, RswsProtocolError> {
    match override_max {
        None => Ok(MAX_RSWS_FRAME_BYTES),
        Some(v) if (1..=MAX_RSWS_FRAME_BYTES).contains(&v) => Ok(v),
        Some(v) => Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!("maxFrameBytes must be an integer in 1..{MAX_RSWS_FRAME_BYTES}, got {v}."),
        )),
    }
}

#[inline]
fn assert_frame_limit(total_bytes: usize, max_bytes: usize) -> Result<(), RswsProtocolError> {
    if total_bytes > max_bytes {
        Err(RswsProtocolError::with_lengths(
            RswsErrorKind::FrameTooLarge,
            format!(
                "RSWS frame size {total_bytes} bytes exceeds limit of {max_bytes} bytes (16 MiB); frame rejected without truncation."
            ),
            Some(total_bytes),
            Some(max_bytes),
        ))
    } else {
        Ok(())
    }
}

#[inline]
fn checked_add_frame_size(
    acc: usize,
    add: usize,
    max_bytes: usize,
) -> Result<usize, RswsProtocolError> {
    match acc.checked_add(add) {
        Some(sum) if sum <= max_bytes => Ok(sum),
        Some(sum) => Err(RswsProtocolError::with_lengths(
            RswsErrorKind::FrameTooLarge,
            format!(
                "RSWS frame size {sum} bytes exceeds limit of {max_bytes} bytes (16 MiB); frame rejected without truncation."
            ),
            Some(sum),
            Some(max_bytes),
        )),
        None => Err(RswsProtocolError::with_lengths(
            RswsErrorKind::FrameTooLarge,
            format!("RSWS frame size overflowed limit of {max_bytes} bytes."),
            None,
            Some(max_bytes),
        )),
    }
}

#[inline]
fn validate_u16_str<'a>(value: &'a str, name: &str) -> Result<&'a [u8], RswsProtocolError> {
    let bytes = value.as_bytes();
    if bytes.len() > u16::MAX as usize {
        return Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!(
                "Field \"{name}\" UTF-8 length ({}) exceeds u16 maximum (65535).",
                bytes.len()
            ),
        ));
    }
    Ok(bytes)
}

#[inline]
fn validate_u32_len(len: usize, max_bytes: usize) -> Result<u32, RswsProtocolError> {
    if len > max_bytes {
        return Err(RswsProtocolError::with_lengths(
            RswsErrorKind::FrameTooLarge,
            format!(
                "RSWS payload length {len} bytes exceeds limit of {max_bytes} bytes (16 MiB); frame rejected without truncation."
            ),
            Some(len),
            Some(max_bytes),
        ));
    }
    u32::try_from(len).map_err(|_| {
        RswsProtocolError::with_lengths(
            RswsErrorKind::FrameTooLarge,
            format!("RSWS payload length {len} exceeds u32::MAX."),
            Some(len),
            Some(max_bytes),
        )
    })
}

#[inline]
fn assert_safe_js_u64(val: u64, name: &str) -> Result<(), RswsProtocolError> {
    if val > JS_MAX_SAFE_INTEGER {
        Err(RswsProtocolError::new(
            RswsErrorKind::InvalidField,
            format!("Field \"{name}\" ({val}) exceeds JS MAX_SAFE_INTEGER ({JS_MAX_SAFE_INTEGER})."),
        ))
    } else {
        Ok(())
    }
}
