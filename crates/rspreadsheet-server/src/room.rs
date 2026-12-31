//! Multi-room and single-workbook (Desktop LAN Share) collaboration room manager.
//!
//! Concurrency & lock-order invariant (zero deadlocks):
//! - Lock order is a strict one-way DAG:
//!   `per_room_loading_mutex` -> `RoomHandle::save_mutex` -> `RoomHandle::inner` ->
//!   `RoomHandle::peers` / `RoomManager::registry` (short-lived synchronous leaf locks, NEVER held across I/O or `.await`).
//! - All heavy disk/CPU operations (`.xlsx` ZIP read/write, `.rswal` recovery, `fsync`, compaction
//!   renames) run inside `tokio::task::spawn_blocking` so `/health` and sibling rooms respond
//!   instantly without ever stalling Tokio async worker threads.
//! - True Write-Ahead Logging: `handle_op_delta` validates the incoming delta and
//!   appends + `fsync`s `.rswal` BEFORE mutating the in-memory `CollabReplica` / `Workbook`,
//!   guaranteeing zero state-vector desynchronization on retry after transient disk failures.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::fs;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, AtomicU64, AtomicUsize, Ordering};
use std::sync::{Arc, Mutex as StdMutex};
use std::time::{SystemTime, UNIX_EPOCH};

use rspreadsheet_calc::{
    CalcGraph, parse_formula, scan_raw_external_workbook_indices,
};
use rspreadsheet_collab::{
    AckCheckpointFrame, BOOTSTRAP_PEER_ID, CellContent, CellRegister, CollabReplica,
    CompactedState, CrdtOp, CrdtValue, ErrorFrame, Hlc, LwwReg, MAX_COLOR_SLOT,
    MAX_RSWS_FRAME_BYTES, OpDeltaFrame, OpId, OpPayload, PresenceUpdateFrame, Record,
    RswsCodecOptions, RswsFrame, RswsPeerPresence, ServerWelcomeFrame, StateVector,
    decode_compacted_state, decode_rsop_delta, encode_compacted_state,
    encode_rsws_frame_with_options, rsws_error_code,
};
use rspreadsheet_locale::NumberCulture;
use rspreadsheet_model::utf8::{prefix_at_most_bytes, strip_ascii_prefix_ignore_case};
use rspreadsheet_model::{
    BorderEdge, BorderStyle, CellBorders, CellCoord, CellStyle, CellValue, ColId, FormulaId,
    HorizontalAlign, MAX_PEER_ID, RowId, SheetId, SheetStore, StyleId, UnderlineStyle,
    UnknownPartsStore, VerticalAlign, Workbook,
};
use rspreadsheet_xlsx::{
    DEFAULT_MAX_UNCOMPRESSED_BYTES, DeferredFormula, FormulaExport, LoadOptions, MapFormulaSource,
    extract_external_link_count, extract_xf0_style, parse_external_link_cache, read_xlsx_bytes,
    write_xlsx_bytes_with_xf0,
};
use tokio::sync::{Mutex, mpsc};

use crate::auth::RoomRole;
use crate::checkpoint::{
    RoomCheckpointDraft, RoomCheckpointSlot, apply_checkpoint_to_bootstrapped_replica,
    find_matching_room_checkpoint, remap_workbook_to_checkpoint, remove_room_checkpoint_if_exists,
};
use crate::crdt_formula::{
    ServerFormulaProjector, decode_anchored_formula, is_encoded_crdt_dynamic_array_formula,
    is_encoded_crdt_formula,
};
use crate::error::{ServerError, StorageError};
use crate::storage::{
    AtomicSaveReport, StorageLimits, WalEntry, WalFile, WalRecordKind, atomic_save_xlsx_for_room,
    room_storage_paths, validate_room_id,
};

/// Default maximum number of active collaboration rooms per server instance.
pub const DEFAULT_MAX_ROOMS: usize = 128;

/// Default maximum number of simultaneous WebSocket peers per room.
pub const DEFAULT_MAX_PEERS_PER_ROOM: usize = 64;

/// Maximum number of distinct CRDT peer IDs permitted in a single room's `StateVector`,
/// preventing unbounded state-vector growth and pre-authentication reconnect lockout.
pub const MAX_DISTINCT_PEERS_PER_ROOM: usize = 4_096;

/// Maximum encoded `StateVector` byte length permitted in a room (kept safely below the
/// 256 KiB pre-authentication `CLIENT_HELLO` limit so reconnecting peers always fit).
const MAX_ROOM_STATE_VECTOR_BYTES: usize = 128 * 1024;

/// Bounded outbound frame queue depth per connected WebSocket peer.
pub const PEER_OUTBOUND_QUEUE_CAPACITY: usize = 256;

/// High-bit sentinel base for unparseable formulas on server `.xlsx` export so they can NEVER
/// collide with `CalcGraph`'s sequential `1..` `FormulaId` space.
const SERVER_FALLBACK_FORMULA_ID_BASE: u32 = 0x8000_0000;

/// Size of the deltas a joining peer receives the workbook in.
const MAX_CATCH_UP_DELTA_BYTES: usize = 4 * 1024 * 1024;

/// How far a client's clock may run ahead. A day covers a computer set to the wrong time zone;
/// a change dated later than that would win over everybody's edits until the date is reached.
const MAX_CLIENT_CLOCK_LEAD_MS: u64 = 24 * 3_600_000;

/// Maximum UTF-8 byte length permitted for a collaborator `display_name` (control characters stripped).
pub const MAX_DISPLAY_NAME_BYTES: usize = 128;

/// Default uncompacted CRDT op-log length triggering automatic `.rswal` snapshot compaction.
pub const DEFAULT_AUTO_COMPACT_OPLOG_THRESHOLD: usize = 2_000;

/// Default `.rswal` byte threshold (`16 MiB`) triggering automatic snapshot compaction when
/// uncompacted operations are present.
pub const DEFAULT_AUTO_COMPACT_WAL_BYTES: u64 = 16 * 1024 * 1024;

/// Initial retry backoff (`5,000 ms`) after an automatic WAL compaction failure so failing
/// compactions do not re-run on every edit.
pub const DEFAULT_COMPACT_FAILURE_INITIAL_BACKOFF_MS: u64 = 5_000;

/// Maximum exponential retry backoff (`300,000 ms` = 5 minutes) after repeated WAL compaction
/// failures.
pub const DEFAULT_COMPACT_FAILURE_MAX_BACKOFF_MS: u64 = 300_000;

/// Default initial row count pre-materialized on brand-new collaboration rooms (`100` rows:
/// `RowId(0, 1..=100)`), matching `WorkbookEngine::new` (`MIN_VIEWPORT_GRID_ROWS = 100`) so
/// Web/WASM clients editing `A1:Z100` converge and persist 100% of cells without needing explicit
/// structural row insertions.
pub const DEFAULT_NEW_ROOM_ROWS: u32 = 100;

/// Default initial column count (`A..Z`, `26` columns: `ColId(0, 1..=26)`) pre-materialized on
/// brand-new collaboration rooms, matching `WorkbookEngine::new` (`MIN_VIEWPORT_GRID_COLS = 26`).
pub const DEFAULT_NEW_ROOM_COLS: u32 = 26;

fn default_new_room_workbook() -> Workbook {
    let mut wb = Workbook::empty();
    let sheet = SheetStore::with_dimensions(
        SheetId(0),
        "Sheet1",
        DEFAULT_NEW_ROOM_ROWS,
        DEFAULT_NEW_ROOM_COLS,
    );
    let _ = wb.push_sheet(sheet);
    wb
}

/// Maximum forward gap allowed between an incoming operation sequence and the known per-peer
/// sequence horizon, preventing `u64::MAX` sequence-overflow or sparse state-vector poisoning.
const MAX_ALLOWED_OP_SEQ_JUMP: u64 = 1_048_576;

/// Internal sidecar emitted by `rspreadsheet-xlsx` carrying `xf0StyleId` & sheet round-trip metadata.
const ROUNDTRIP_META_SIDECAR_PATH: &str = "__rspreadsheet_internal__/roundtrip_meta.xml";

/// Server-internal sidecar storing the exact `CellStyle` of the imported workbook's `cellXfs[0]`
/// (`Normal` style) so `CollabReplica::materialize_workbook()` style-table re-indexing never
/// swaps a styled cell (such as header `A1`) into `fonts[0]` / `cellXfs[0]`.
/// Automatically carried inside `CompactedSnapshot` (`RSSN v2`) and stripped by `rspreadsheet-xlsx`.
const SERVER_XF0_STYLE_SIDECAR_PATH: &str = "__rspreadsheet_internal__/server_xf0_style.bin";

/// Server-internal sidecar storing sorted 64-bit `(SheetId, RowId, ColId)` coordinates of Excel 365
/// Dynamic Array (`XLDAPR` / `cm="1"` / `<f t="array">`) formula cells across compaction/restart.
/// Automatically carried inside `CompactedSnapshot` (`RSSN v2`) and stripped by `rspreadsheet-xlsx`.
const SERVER_DYN_ARRAYS_SIDECAR_PATH: &str = "__rspreadsheet_internal__/server_dyn_arrays.bin";

const SERVER_XF0_STYLE_MAGIC: &[u8; 5] = b"RSXF\x01";
const SERVER_DYN_ARRAYS_MAGIC: &[u8; 5] = b"RSDA\x01";
const MAX_SIDECAR_STR_BYTES: usize = 4_096;
const MAX_SIDECAR_DYN_ARRAY_COORDS: usize = 1_048_576;

/// Returns current UTC epoch timestamp in milliseconds (`u64`), clamped to `JS_MAX_SAFE_INTEGER`.
pub fn unix_now_ms() -> u64 {
    let dur = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default();
    let ms = dur.as_millis();
    let capped = u64::try_from(ms).unwrap_or(rspreadsheet_collab::JS_MAX_SAFE_INTEGER);
    capped.min(rspreadsheet_collab::JS_MAX_SAFE_INTEGER)
}

/// Sanitizes an untrusted collaborator `display_name`, stripping control characters, trimming
/// whitespace, and truncating cleanly on a UTF-8 codepoint boundary to [`MAX_DISPLAY_NAME_BYTES`].
pub fn sanitize_display_name(raw: Option<&str>, fallback: &str) -> String {
    let Some(input) = raw else {
        return fallback.to_owned();
    };
    let mut clean = String::with_capacity(input.len().min(MAX_DISPLAY_NAME_BYTES));
    for ch in input.chars() {
        if ch.is_control() {
            continue;
        }
        let next_len = clean.len().saturating_add(ch.len_utf8());
        if next_len > MAX_DISPLAY_NAME_BYTES {
            break;
        }
        clean.push(ch);
    }
    let trimmed = clean.trim();
    if trimmed.is_empty() {
        fallback.to_owned()
    } else {
        trimmed.to_owned()
    }
}

/// Optional fixed single-room specification (ideal for `apps/desktop` "Chia sẻ LAN" button or
/// `--xlsx <file>` CLI mode).
#[derive(Clone, Debug)]
pub struct FixedRoomConfig {
    /// Validated room identifier (`[a-zA-Z0-9_-]{1,64}`).
    pub room_id: String,
    /// Target `.xlsx` path on disk for initial load (if existing) and atomic saves.
    pub xlsx_path: PathBuf,
    /// Optional pre-loaded in-memory [`Workbook`] when embedding in `apps/desktop`.
    pub initial_workbook: Option<Workbook>,
    /// Optional deferred formulas accompanying `initial_workbook`.
    pub initial_formulas: Vec<DeferredFormula>,
}

/// Configuration for [`RoomManager`].
#[derive(Clone, Debug)]
pub struct RoomManagerConfig {
    /// Persistent directory holding `<room>.rswal` WAL files and default `<room>.xlsx` workbooks.
    pub data_dir: PathBuf,
    /// Optional fixed room (when set and `auto_create_rooms == false`, only this room is served).
    pub fixed_room: Option<FixedRoomConfig>,
    /// When `true`, valid `[a-zA-Z0-9_-]{1,64}` rooms are created on demand by `ReadWrite` sessions.
    pub auto_create_rooms: bool,
    /// Maximum number of concurrent rooms allowed in memory.
    pub max_rooms: usize,
    /// Maximum number of concurrent connected peers in a single room.
    pub max_peers_per_room: usize,
    /// Maximum RSWS binary frame size (`1..=16 MiB`).
    pub max_frame_bytes: usize,
    /// Storage quotas for `.rswal`, `.xlsx`, and `data_dir`.
    pub storage_limits: StorageLimits,
    /// Automatic compaction threshold by uncompacted op-log count (`0` disables op-count trigger).
    pub auto_compact_oplog_threshold: usize,
    /// Automatic compaction threshold by `.rswal` byte length (`0` disables byte-size trigger).
    pub auto_compact_wal_bytes: u64,
    /// Canonical room timezone offset in minutes relative to UTC (`-720..=840`; default `0` = UTC).
    pub room_timezone_offset_minutes: i32,
}

impl Default for RoomManagerConfig {
    fn default() -> Self {
        Self {
            data_dir: PathBuf::from("rspreadsheet-data"),
            fixed_room: None,
            auto_create_rooms: true,
            max_rooms: DEFAULT_MAX_ROOMS,
            max_peers_per_room: DEFAULT_MAX_PEERS_PER_ROOM,
            max_frame_bytes: MAX_RSWS_FRAME_BYTES,
            storage_limits: StorageLimits::default(),
            auto_compact_oplog_threshold: DEFAULT_AUTO_COMPACT_OPLOG_THRESHOLD,
            auto_compact_wal_bytes: DEFAULT_AUTO_COMPACT_WAL_BYTES,
            room_timezone_offset_minutes: 0,
        }
    }
}

/// Snapshot of room metadata returned by `GET /api/rooms/{room}/info` and Desktop diagnostics.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct RoomInfoSnapshot {
    pub room_id: String,
    pub active_peers: usize,
    pub sheet_count: usize,
    pub oplog_len: usize,
    pub wal_bytes: u64,
    pub dirty_since_save: bool,
    pub room_timezone_offset_minutes: i32,
}

struct LivePeerEntry {
    peer_id: u32,
    color_slot: u8,
    role: RoomRole,
    presence: RswsPeerPresence,
    tx: mpsc::Sender<Vec<u8>>,
    /// Single prior peer ID bound if this connection replays offline operations minted before
    /// disconnecting/restarting; prevents forging arbitrary distinct peer IDs on one session.
    offline_peer_id: Option<u32>,
}

/// Ephemeral connected-peer registry & presence broadcast hub decoupled from [`RoomState`] so
/// cursor/presence broadcasts and disconnects NEVER block behind WAL `fsync` or compaction!
struct PeerHub {
    live_peers: BTreeMap<u32, LivePeerEntry>,
    max_peers: usize,
    codec_opts: RswsCodecOptions,
}

impl PeerHub {
    fn new(max_peers: usize, codec_opts: RswsCodecOptions) -> Self {
        Self {
            live_peers: BTreeMap::new(),
            max_peers,
            codec_opts,
        }
    }

    fn next_color_slot(&self) -> u8 {
        let taken: Vec<u8> = self.live_peers.values().map(|p| p.color_slot).collect();
        (0..=MAX_COLOR_SLOT)
            .find(|slot| !taken.contains(slot))
            .unwrap_or((taken.len() % (usize::from(MAX_COLOR_SLOT) + 1)) as u8)
    }

    fn broadcast_encoded(
        &mut self,
        except_peer: Option<u32>,
        frame_bytes: &[u8],
        ephemeral: bool,
        active_peer_count: &AtomicUsize,
    ) {
        let mut evicted_peers = Vec::new();
        for (&pid, entry) in &self.live_peers {
            if Some(pid) == except_peer {
                continue;
            }
            match entry.tx.try_send(frame_bytes.to_vec()) {
                Ok(()) => {}
                Err(mpsc::error::TrySendError::Closed(_)) => {
                    evicted_peers.push(pid);
                }
                Err(mpsc::error::TrySendError::Full(_)) => {
                    if !ephemeral {
                        // Never silently drop a committed OP_DELTA for a stalled peer:
                        // evicting closes `outbound_rx` so `ws.rs` signals `SERVER_BUSY` and
                        // forces a clean `StateVector` reconnect catch-up.
                        evicted_peers.push(pid);
                    }
                }
            }
        }
        if !evicted_peers.is_empty() {
            let mut leave_frames = Vec::new();
            for stale_pid in evicted_peers {
                if let Some(removed) = self.live_peers.remove(&stale_pid) {
                    if let Ok(leave_bytes) = encode_rsws_frame_with_options(
                        &RswsFrame::PresenceUpdate(PresenceUpdateFrame {
                            presence: removed.presence,
                            leaving: true,
                        }),
                        self.codec_opts,
                    ) {
                        leave_frames.push((stale_pid, leave_bytes));
                    }
                }
            }
            active_peer_count.store(self.live_peers.len(), Ordering::Release);
            for (stale_pid, leave_bytes) in leave_frames {
                for (&pid, entry) in &self.live_peers {
                    if pid != stale_pid {
                        let _ = entry.tx.try_send(leave_bytes.clone());
                    }
                }
            }
        }
    }
}

struct RoomState {
    room_id: String,
    data_dir: PathBuf,
    xlsx_path: PathBuf,
    wb: Workbook,
    replica: CollabReplica,
    wal: Option<WalFile>,
    storage_limits: StorageLimits,
    formula_coords: HashSet<CellCoord>,
    dynamic_array_coords: HashSet<CellCoord>,
    wal_is_clean_snapshot: bool,
    used_peer_ids: HashSet<u32>,
    max_peers: usize,
    max_frame_bytes: usize,
    auto_compact_oplog_threshold: usize,
    auto_compact_wal_bytes: u64,
    room_timezone_offset_minutes: i32,
    compaction_consecutive_failures: u32,
    compaction_retry_after_ms: u64,
    compaction_attempt_count: u64,
    dirty_since_save: bool,
    mutation_gen: u64,
    initial_activity_ms: u64,
    evicted: bool,
    closed: bool,
    recovered_wal_records: usize,
    truncated_wal_tail_bytes: u64,
}

struct RoomOpenParams {
    room_id: String,
    data_dir: PathBuf,
    xlsx_path: PathBuf,
    initial_wb: Option<Workbook>,
    initial_formulas: Vec<DeferredFormula>,
    max_peers: usize,
    max_frame_bytes: usize,
    storage_limits: StorageLimits,
    auto_compact_oplog_threshold: usize,
    auto_compact_wal_bytes: u64,
    room_timezone_offset_minutes: i32,
    fixed_target_xlsx: bool,
    create_if_missing: bool,
    now_ms: u64,
}

impl RoomState {
    fn open_or_recover(params: RoomOpenParams) -> Result<Self, ServerError> {
        let RoomOpenParams {
            room_id,
            data_dir,
            xlsx_path,
            initial_wb,
            initial_formulas,
            max_peers,
            max_frame_bytes,
            mut storage_limits,
            auto_compact_oplog_threshold,
            auto_compact_wal_bytes,
            room_timezone_offset_minutes,
            fixed_target_xlsx,
            create_if_missing,
            now_ms,
        } = params;
        validate_room_id(&room_id)?;
        storage_limits.max_wal_record_bytes =
            storage_limits.max_wal_record_bytes.min(max_frame_bytes);

        let wal_path = data_dir.join(format!("{room_id}.rswal"));
        if !fixed_target_xlsx && initial_wb.is_none() && !create_if_missing {
            let exists_on_disk = wal_path.exists() || xlsx_path.exists();
            if !exists_on_disk {
                return Err(ServerError::RoomNotFound(room_id));
            }
        }

        fs::create_dir_all(&data_dir)?;

        // 1. Open `.rswal` WAL FIRST to enforce Single Source of Truth:
        //    - If `.rswal` already holds a `CompactedSnapshot` checkpoint (`RSSN v2`), restore the
        //      entire grid, exact 64-bit `RowId`/`ColId`s, `StateVector`, `UnknownPartsStore`, and
        //      cell formulas directly from that checkpoint without ever re-numbering rows/cols to
        //      `RowId(0, 1..=N)` via `read_xlsx_bytes`.
        //    - Otherwise (fresh room or pre-checkpoint WAL containing only `RsopDelta`s against the
        //      un-overwritten seed `.xlsx`), load the initial workbook and inject 100% of baseline
        //      `DeferredFormula`s directly into CRDT `CellContent.formula` registers.
        let (wal, recovery) = WalFile::open_or_recover(&wal_path, storage_limits, now_ms)?;
        let recovered_wal_records = recovery.entries.len();
        let truncated_wal_tail_bytes = recovery.truncated_tail_bytes;

        let last_snapshot_idx = recovery
            .entries
            .iter()
            .rposition(|e| e.kind == WalRecordKind::CompactedSnapshot);

        let mut wb: Workbook;
        let mut replica = CollabReplica::new(BOOTSTRAP_PEER_ID);
        replica.set_max_clock_drift_ms(MAX_CLIENT_CLOCK_LEAD_MS);
        let mut formula_coords = HashSet::new();
        let mut dynamic_array_coords = HashSet::new();

        let mut matched_checkpoint: Option<RoomCheckpointSlot> = None;
        let replay_start_idx = if let Some(snap_idx) = last_snapshot_idx {
            wb = Workbook::empty();
            let snap_payload = &recovery.entries[snap_idx].payload;
            let snap = decode_compacted_state(snap_payload)?;
            sync_formula_coords_from_compacted_state(&snap, &mut formula_coords);
            sync_dynamic_array_coords_from_compacted_state(
                &snap,
                &formula_coords,
                &mut dynamic_array_coords,
            );
            replica.import_compacted_snapshot(&mut wb, snap_payload)?;
            snap_idx + 1
        } else {
            let (mut loaded_wb, mut deferred) = if let Some(mem_wb) = initial_wb {
                (mem_wb, initial_formulas)
            } else if xlsx_path.exists() {
                let bytes = fs::read(&xlsx_path)?;
                // Keep collaboration server pinned to the 256 MiB total decompression cap
                // (buffered + streamed combined) to bound multi-room server RAM.
                let server_opts = LoadOptions {
                    max_streamed_uncompressed_bytes: Some(DEFAULT_MAX_UNCOMPRESSED_BYTES as u64),
                    ..LoadOptions::default()
                };
                let parsed = read_xlsx_bytes(&bytes, &server_opts)?;
                matched_checkpoint = find_matching_room_checkpoint(&data_dir, &room_id, &bytes);
                parsed
            } else {
                (default_new_room_workbook(), Vec::new())
            };

            if let Some(ref cp) = matched_checkpoint {
                if !remap_workbook_to_checkpoint(&mut loaded_wb, &mut deferred, cp) {
                    matched_checkpoint = None;
                }
            }

            wb = loaded_wb;
            let xf0_style = extract_xf0_style(&wb);
            capture_xf0_style_sidecar(&mut wb);
            bootstrap_replica_with_formulas(
                &mut replica,
                &mut wb,
                &deferred,
                xf0_style.as_ref(),
                &mut formula_coords,
                &mut dynamic_array_coords,
                now_ms,
            )?;

            if let Some(ref cp) = matched_checkpoint {
                apply_checkpoint_to_bootstrapped_replica(
                    &mut replica,
                    &mut wb,
                    cp,
                    &recovery.entries,
                )?;
            }
            0
        };

        // 2. Replay any trailing WAL records committed after the base state / checkpoint in order.
        let mut has_post_checkpoint_wal_ops = false;
        for WalEntry {
            kind,
            timestamp_ms,
            payload,
        } in &recovery.entries[replay_start_idx..]
        {
            let replay_ts = (*timestamp_ms).max(now_ms);
            match kind {
                WalRecordKind::RsopDelta => {
                    let ops = decode_rsop_delta(payload)?;
                    if let Some(ref cp) = matched_checkpoint {
                        let unseen_ops: Vec<CrdtOp> = ops
                            .into_iter()
                            .filter(|op| !cp.state_vector.has_seen(op.id))
                            .collect();
                        if !unseen_ops.is_empty() {
                            has_post_checkpoint_wal_ops = true;
                            replica.import_remote_delta(&mut wb, payload, replay_ts)?;
                            sync_formula_coords_after_delta(
                                &replica,
                                &unseen_ops,
                                &mut formula_coords,
                                &mut dynamic_array_coords,
                            );
                        }
                    } else {
                        replica.import_remote_delta(&mut wb, payload, replay_ts)?;
                        sync_formula_coords_after_delta(
                            &replica,
                            &ops,
                            &mut formula_coords,
                            &mut dynamic_array_coords,
                        );
                    }
                }
                WalRecordKind::CompactedSnapshot => {
                    has_post_checkpoint_wal_ops = true;
                    let snap = decode_compacted_state(payload)?;
                    sync_formula_coords_from_compacted_state(&snap, &mut formula_coords);
                    sync_dynamic_array_coords_from_compacted_state(
                        &snap,
                        &formula_coords,
                        &mut dynamic_array_coords,
                    );
                    replica.import_compacted_snapshot(&mut wb, payload)?;
                }
            }
        }

        let wal_is_clean_snapshot =
            last_snapshot_idx.is_some_and(|snap_idx| snap_idx + 1 == recovery.entries.len());

        // 3. Peer ids with recorded changes stay taken: their `(peer_id, seq)` pairs are in use.
        let used_peer_ids = StateVector::decode(&replica.encode_state_vector())?
            .peers
            .into_keys()
            .collect();

        let dirty_since_save = if matched_checkpoint.is_some() {
            has_post_checkpoint_wal_ops || (fixed_target_xlsx && !xlsx_path.exists())
        } else {
            recovered_wal_records > 0 || (fixed_target_xlsx && !xlsx_path.exists())
        };

        Ok(Self {
            room_id,
            data_dir,
            xlsx_path,
            wb,
            replica,
            wal: Some(wal),
            storage_limits,
            formula_coords,
            dynamic_array_coords,
            wal_is_clean_snapshot,
            used_peer_ids,
            max_peers,
            max_frame_bytes,
            auto_compact_oplog_threshold,
            auto_compact_wal_bytes,
            room_timezone_offset_minutes,
            compaction_consecutive_failures: 0,
            compaction_retry_after_ms: 0,
            compaction_attempt_count: 0,
            dirty_since_save,
            mutation_gen: 0,
            initial_activity_ms: now_ms,
            evicted: false,
            closed: false,
            recovered_wal_records,
            truncated_wal_tail_bytes,
        })
    }

    fn take_wal(&mut self) -> Result<WalFile, StorageError> {
        self.wal.take().ok_or_else(|| {
            StorageError::io(
                "WAL handle is unavailable",
                std::io::Error::new(
                    std::io::ErrorKind::BrokenPipe,
                    "room WAL handle was already closed",
                ),
            )
        })
    }

    fn wal_path(&self) -> PathBuf {
        self.data_dir.join(format!("{}.rswal", self.room_id))
    }

    /// Runs a blocking WAL operation on Tokio's blocking pool while ensuring `self.wal` is NEVER
    /// silently lost or left dirty after a task panic or `JoinError`:
    /// - Panics inside `op` are caught with `catch_unwind`, dropping the potentially half-written
    ///   `WalFile` immediately and reopening via `WalFile::open_or_recover` so any partial tail
    ///   bytes are truncated cleanly before the next write.
    /// - If `spawn_blocking` itself fails with `JoinError` (e.g. task aborted), attempts to reopen
    ///   the `.rswal` file unless the room is evicted, restoring `self.wal` before returning the error.
    async fn run_wal_blocking<F>(
        &mut self,
        now_ms: u64,
        op_label: &'static str,
        op: F,
    ) -> Result<(), StorageError>
    where
        F: FnOnce(&mut WalFile) -> Result<(), StorageError> + Send + 'static,
    {
        if self.evicted || self.closed {
            return Err(StorageError::io(
                "WAL handle is unavailable",
                std::io::Error::new(
                    std::io::ErrorKind::BrokenPipe,
                    "room WAL handle is closed",
                ),
            ));
        }
        if self.wal.as_ref().is_none_or(|w| !w.is_open()) {
            self.try_reopen_wal(now_ms).await;
        }
        let mut wal = self.take_wal()?;
        let join = tokio::task::spawn_blocking(move || {
            match std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| op(&mut wal))) {
                Ok(inner) => (Some(wal), inner),
                Err(_) => {
                    // Drop the potentially half-written handle so OS buffers/locks close before
                    // `try_reopen_wal` runs `WalFile::open_or_recover` to truncate partial tails.
                    drop(wal);
                    (
                        None,
                        Err(StorageError::io(
                            format!("{op_label} panicked inside blocking task"),
                            std::io::Error::other("WAL blocking operation panicked"),
                        )),
                    )
                }
            }
        })
        .await;

        match join {
            Ok((Some(returned_wal), res)) => {
                self.wal = Some(returned_wal);
                res
            }
            Ok((None, res)) => {
                if !self.evicted && !self.closed {
                    self.try_reopen_wal(now_ms).await;
                }
                res
            }
            Err(join_err) => {
                if !self.evicted && !self.closed {
                    self.try_reopen_wal(now_ms).await;
                }
                Err(StorageError::io(
                    format!("{op_label} task aborted"),
                    std::io::Error::other(join_err.to_string()),
                ))
            }
        }
    }

    async fn try_reopen_wal(&mut self, now_ms: u64) {
        let wal_path = self.wal_path();
        let limits = self.storage_limits;
        if let Ok(Ok((reopened, _))) =
            tokio::task::spawn_blocking(move || WalFile::open_or_recover(&wal_path, limits, now_ms))
                .await
        {
            self.wal = Some(reopened);
        }
    }

    fn wal_current_len(&self) -> u64 {
        self.wal.as_ref().map_or(0, WalFile::current_len)
    }

    fn wal_limits(&self) -> Option<StorageLimits> {
        self.wal.as_ref().map(WalFile::limits)
    }

    fn can_attempt_compaction(&self, now_ms: u64) -> bool {
        self.compaction_consecutive_failures == 0 || now_ms >= self.compaction_retry_after_ms
    }

    fn record_compaction_success(&mut self) {
        self.compaction_consecutive_failures = 0;
        self.compaction_retry_after_ms = 0;
    }

    fn record_compaction_failure(&mut self, now_ms: u64) -> u64 {
        let shift = self.compaction_consecutive_failures.min(16);
        let delay = DEFAULT_COMPACT_FAILURE_INITIAL_BACKOFF_MS
            .saturating_mul(1u64 << shift)
            .min(DEFAULT_COMPACT_FAILURE_MAX_BACKOFF_MS);
        self.compaction_consecutive_failures =
            self.compaction_consecutive_failures.saturating_add(1);
        self.compaction_retry_after_ms = now_ms.saturating_add(delay);
        delay
    }

    fn should_auto_compact(&self, now_ms: u64) -> bool {
        if !self.can_attempt_compaction(now_ms) {
            return false;
        }
        let oplog_len = self.replica.oplog_len();
        if oplog_len == 0 {
            return false;
        }
        if self.auto_compact_oplog_threshold > 0 && oplog_len >= self.auto_compact_oplog_threshold {
            return true;
        }
        if self.auto_compact_wal_bytes > 0 && self.wal_current_len() >= self.auto_compact_wal_bytes
        {
            return true;
        }
        false
    }

    fn allocate_peer_id(&mut self) -> Result<u32, ServerError> {
        self.allocate_peer_id_with_rng(|buf| {
            getrandom::fill(buf).map_err(|e| {
                ServerError::Crypto(format!("OS CSPRNG failed while assigning a peer id: {e}"))
            })
        })
    }

    fn allocate_peer_id_with_rng<F>(&mut self, mut fill_random: F) -> Result<u32, ServerError>
    where
        F: FnMut(&mut [u8; 4]) -> Result<(), ServerError>,
    {
        // Drawn at random: someone who joined and was cut off before sending a change is not on
        // record after a restart, and must not find their id in the hands of another person.
        const MAX_RANDOM_ATTEMPTS: usize = 1024;
        for _ in 0..MAX_RANDOM_ATTEMPTS {
            let mut bytes = [0u8; 4];
            fill_random(&mut bytes)?;
            let id = u32::from_le_bytes(bytes) & MAX_PEER_ID;
            if id != BOOTSTRAP_PEER_ID && self.used_peer_ids.insert(id) {
                return Ok(id);
            }
        }
        Err(ServerError::CapacityExceeded(format!(
            "room {:?} failed to allocate an unused peer id after {MAX_RANDOM_ATTEMPTS} attempts",
            self.room_id
        )))
    }

    fn codec_options(&self) -> RswsCodecOptions {
        RswsCodecOptions {
            max_frame_bytes: Some(self.max_frame_bytes),
        }
    }

    fn build_export_workbook(&self) -> (Workbook, MapFormulaSource) {
        self.build_export_workbook_at(None)
    }

    fn build_export_workbook_at(
        &self,
        now_ms_override: Option<u64>,
    ) -> (Workbook, MapFormulaSource) {
        let mut export_wb = self.wb.clone();
        restore_xf0_style_in_export_workbook(&mut export_wb);
        // Clear any stale `FormulaId`s on `export_wb` BEFORE binding so unparseable formulas can
        // never inherit or collide with `CalcGraph` `FormulaId(1..)` handles.
        for sh in &mut export_wb.sheets {
            let clear_coords: Vec<(RowId, ColId)> = sh
                .iter_populated_cells()
                .into_iter()
                .filter_map(|(_, _, rid, cid, view)| view.formula.map(|_| (rid, cid)))
                .collect();
            for (rid, cid) in clear_coords {
                sh.set_formula(rid, cid, None);
            }
        }
        let mut formula_src = MapFormulaSource::new();
        let mut next_fallback_fid: u32 = SERVER_FALLBACK_FORMULA_ID_BASE;

        // Every baseline and collaborative formula lives on its stable 64-bit `(SheetId, RowId, ColId)`
        // inside `self.replica` (`CellContent.formula`), surviving arbitrary `InsertRows`/`DeleteRows`,
        // `compact_wal`, LRU eviction, and restarts without ever relying on re-numbered `RowId(0)`s.
        let mut all_coords: Vec<CellCoord> = self.formula_coords.iter().copied().collect();
        for sh in &export_wb.sheets {
            for (_, _, rid, cid, _) in sh.iter_populated_cells() {
                let c = CellCoord::new(sh.id, rid, cid);
                if self.replica.cell_formula(c).is_some() && !self.formula_coords.contains(&c) {
                    all_coords.push(c);
                }
            }
        }
        all_coords.sort();
        all_coords.dedup();

        // Project any `\x1fRSF1:...` CRDT-anchored AST formulas emitted by `WorkbookEngine`
        // Web/WASM clients into canonical `en-US` A1 formulas before binding/serializing to OpenXML,
        // and decode any `\x1fRSV1:...` multi-cell array metadata envelope.
        let mut resolved_formulas: Vec<(
            CellCoord,
            String,
            bool,
            bool,
            Option<rspreadsheet_model::VisualRect>,
        )> = Vec::with_capacity(all_coords.len());
        {
            let mut projector = ServerFormulaProjector::new(&export_wb, &self.replica);
            for coord in all_coords {
                let Some(raw_formula) = self.replica.cell_formula(coord) else {
                    continue;
                };
                let is_live = export_wb
                    .sheet(coord.sheet)
                    .is_some_and(|s| s.rows.contains(coord.row) && s.cols.contains(coord.col));
                if !is_live {
                    continue;
                }
                let (unwrapped, meta_da, meta_rect) =
                    rspreadsheet_model::formula_refs::decode_crdt_array_formula_meta(raw_formula);
                let encoded_crdt = is_encoded_crdt_formula(unwrapped);
                let resolved = if encoded_crdt {
                    let Some(projected) = projector.project_encoded(coord.sheet, unwrapped)
                    else {
                        continue;
                    };
                    projected
                } else {
                    unwrapped.to_owned()
                };
                let trimmed = resolved.trim();
                let clean = trimmed.strip_prefix('=').unwrap_or(trimmed).trim();
                if clean.is_empty() {
                    continue;
                }
                resolved_formulas.push((
                    coord,
                    clean.to_owned(),
                    encoded_crdt,
                    meta_da,
                    meta_rect,
                ));
            }
        }

        // Bind and evaluate formulas on `export_wb` using the room's configured timezone offset
        // (`0` = UTC by default, or operator-configured `--timezone`) so Web/WASM CRDT formulas
        // export both valid OpenXML `<f>` expressions and cached `<v>` matching every peer.
        let mut calc = CalcGraph::with_culture(NumberCulture::EN_US);
        calc.set_timezone_offset_minutes(self.room_timezone_offset_minutes);
        if let Some(ms) = now_ms_override {
            calc.set_clock_unix_ms(ms as f64);
        }
        let ext_cache = parse_external_link_cache(&export_wb);
        if !ext_cache.is_empty() {
            calc.set_sheet_resolver(Some(Arc::new(ext_cache)));
        }
        let mut pre_existing_cached: HashMap<CellCoord, CellValue> = HashMap::new();
        let mut bound_fids: HashMap<CellCoord, FormulaId> = HashMap::new();
        let mut any_needs_eval =
            self.dirty_since_save || self.mutation_gen > 0 || self.replica.oplog_len() > 0;

        for &(coord, ref clean, encoded_crdt, _, _) in &resolved_formulas {
            let cur_val = export_wb
                .sheet(coord.sheet)
                .map(|s| s.get_value(coord.row, coord.col))
                .unwrap_or(CellValue::Empty);
            let has_result = !cur_val.is_empty() && !matches!(cur_val, CellValue::Error(_));
            if encoded_crdt || cur_val.is_empty() {
                any_needs_eval = true;
            } else if has_result {
                pre_existing_cached.insert(coord, cur_val);
            }

            let with_eq = format!("={clean}");
            if let Ok(ast) = parse_formula(&export_wb, coord.sheet, &with_eq) {
                // The result saved by Excel stays, for this cell and for the cells that read it.
                if has_result && ast.calls_unknown_function(&export_wb, coord.sheet) {
                    continue;
                }
                let fid = calc.install_bound_ast(&export_wb, coord, ast);
                if attach_formula_on_live_cell(&mut export_wb, coord, fid) {
                    bound_fids.insert(coord, fid);
                }
            }
        }

        if calc.has_volatile_formulas() {
            any_needs_eval = true;
        }

        if any_needs_eval && !bound_fids.is_empty() {
            let _ = calc.recalculate_all(&mut export_wb);
            for (coord, saved_val) in pre_existing_cached {
                let should_preserve = calc.is_stale_external_cell(coord)
                    || bound_fids
                        .get(&coord)
                        .and_then(|&fid| calc.ast_of(fid))
                        .is_some_and(|ast| {
                            calc.ast_has_uncached_or_unparseable_dep(&export_wb, coord.sheet, ast)
                        });
                if should_preserve {
                    if let Some(sh) = export_wb.sheet_mut(coord.sheet) {
                        if matches!(sh.get_value(coord.row, coord.col), CellValue::Error(_)) {
                            sh.set_value(coord.row, coord.col, saved_val);
                        }
                    }
                }
            }
        }

        let format_rect_a1 = |rect: rspreadsheet_model::VisualRect| -> String {
            let a = rspreadsheet_model::format_a1(rect.top_row, rect.left_col, false, false);
            let b = rspreadsheet_model::format_a1(rect.bottom_row, rect.right_col, false, false);
            if a == b { a } else { format!("{a}:{b}") }
        };

        for (coord, clean, _, meta_da, meta_rect) in resolved_formulas {
            if let Some(&fid) = bound_fids.get(&coord) {
                let calc_exp = calc.formula_export(&export_wb, fid);
                let is_da = meta_da
                    || self.dynamic_array_coords.contains(&coord)
                    || is_excel365_dynamic_array_formula(&clean)
                    || calc_exp.as_ref().is_some_and(|e| e.is_dynamic_array);
                let is_cse = !is_da && self.replica.cell_is_cse_array(coord);
                let xml_formula = if calc
                    .ast_of(fid)
                    .is_some_and(rspreadsheet_calc::ExprAst::contains_structured_ref)
                {
                    calc_exp
                        .as_ref()
                        .map(|e| e.xml_formula.clone())
                        .unwrap_or(clean)
                } else {
                    clean
                };
                let mut spill_ref = if any_needs_eval {
                    calc_exp.and_then(|e| e.spill_ref)
                } else {
                    None
                };
                if spill_ref.is_none() {
                    if let Some(rect) = meta_rect {
                        spill_ref = Some(format_rect_a1(rect));
                    } else if is_cse {
                        if let Some(sh) = export_wb.sheet(coord.sheet) {
                            if let (Some(vr), Some(vc)) =
                                (sh.rows.index_of(coord.row), sh.cols.index_of(coord.col))
                            {
                                spill_ref =
                                    Some(rspreadsheet_model::format_a1(vr, vc, false, false));
                            }
                        }
                    }
                }
                formula_src.insert_coord(
                    coord,
                    FormulaExport {
                        xml_formula,
                        is_dynamic_array: is_da,
                        spill_ref,
                    },
                );
            } else {
                let fallback_fid = FormulaId(next_fallback_fid);
                next_fallback_fid = next_fallback_fid.saturating_add(1);
                if attach_formula_on_live_cell(&mut export_wb, coord, fallback_fid) {
                    let is_da = meta_da
                        || self.dynamic_array_coords.contains(&coord)
                        || is_excel365_dynamic_array_formula(&clean);
                    let is_cse = !is_da && self.replica.cell_is_cse_array(coord);
                    let mut spill_ref = meta_rect.map(format_rect_a1);
                    if spill_ref.is_none() && is_cse {
                        if let Some(sh) = export_wb.sheet(coord.sheet) {
                            if let (Some(vr), Some(vc)) =
                                (sh.rows.index_of(coord.row), sh.cols.index_of(coord.col))
                            {
                                spill_ref =
                                    Some(rspreadsheet_model::format_a1(vr, vc, false, false));
                            }
                        }
                    }
                    formula_src.insert_coord(
                        coord,
                        FormulaExport {
                            is_dynamic_array: is_da,
                            xml_formula: clean,
                            spill_ref,
                        },
                    );
                }
            }
        }

        (export_wb, formula_src)
    }
}

/// Bootstraps `replica` from `wb` and embeds 100% of initial `DeferredFormula`s directly into CRDT
/// `CellContent.formula` registers (`Hlc::BOOTSTRAP`) keyed by exact 64-bit `(SheetId, RowId, ColId)`,
/// so `CompactedSnapshot` (`RSSN v2`) and peer `missing_delta` transfers automatically preserve
/// all baseline formulas across row/col insertions, deletions, evictions, and server restarts.
fn bootstrap_replica_with_formulas(
    replica: &mut CollabReplica,
    wb: &mut Workbook,
    deferred: &[DeferredFormula],
    xf0_style: Option<&CellStyle>,
    formula_coords: &mut HashSet<CellCoord>,
    dynamic_array_coords: &mut HashSet<CellCoord>,
    now_ms: u64,
) -> Result<(), ServerError> {
    let mut anchored_by_coord: HashMap<CellCoord, String> = HashMap::new();
    if !deferred.is_empty() {
        let mut calc = CalcGraph::with_culture(NumberCulture::EN_US);
        let ext_cache = parse_external_link_cache(wb);
        if !ext_cache.is_empty() {
            calc.set_sheet_resolver(Some(Arc::new(ext_cache)));
        }
        let formula_coord_set: HashSet<CellCoord> = deferred.iter().map(|df| df.coord).collect();
        for df in deferred {
            if let Some(sheet) = wb.sheet_mut(df.coord.sheet) {
                sheet.set_formula(df.coord.row, df.coord.col, None);
            }
        }
        let mut loaded_spill_ghosts: HashSet<CellCoord> = HashSet::new();
        for df in deferred {
            let trimmed = df.formula.trim();
            let clean_body = trimmed.strip_prefix('=').unwrap_or(trimmed).trim();
            if clean_body.is_empty() {
                continue;
            }
            let with_eq = format!("={clean_body}");
            let cell_tuple = (df.coord.sheet, df.coord.row, df.coord.col);
            if let Ok(mut fid) = calc.parse_and_bind(wb, cell_tuple, &with_eq) {
                let expansions = calc
                    .ast_of(fid)
                    .map(|ast| {
                        crate::crdt_formula::collect_pending_tail_grid_expansion(
                            wb,
                            df.coord.sheet,
                            ast,
                        )
                    })
                    .unwrap_or_default();
                if !expansions.is_empty() {
                    for (sid, need_r, need_c) in expansions {
                        if let Some(st) = wb.sheet_mut(sid) {
                            let r = st.rows.len().max(need_r);
                            let c = st.cols.len().max(need_c);
                            let _ = st.ensure_grid_size(r, c);
                        }
                    }
                    if let Ok(rebound_fid) = calc.parse_and_bind(wb, cell_tuple, &with_eq) {
                        fid = rebound_fid;
                    }
                }
                if let Some(ast) = calc.ast_of(fid) {
                    let can_recompute_spill =
                        !calc.ast_has_uncached_or_unparseable_dep(wb, df.coord.sheet, ast);
                    if can_recompute_spill {
                        if let Some(rect) = df.array_ref {
                            if !rect.is_single_cell() {
                                if let Some(sheet) = wb.sheet(df.coord.sheet) {
                                    for vr in rect.top_row..=rect.bottom_row {
                                        for vc in rect.left_col..=rect.right_col {
                                            if let Some((rid, cid)) = sheet.cell_ids_at(vr, vc) {
                                                let c = CellCoord::new(df.coord.sheet, rid, cid);
                                                if c != df.coord && !formula_coord_set.contains(&c)
                                                {
                                                    loaded_spill_ghosts.insert(c);
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                    let detached = crate::crdt_formula::detach_ast_for_collab(wb, ast);
                    let encoded = crate::crdt_formula::encode_anchored_formula(wb, &detached);
                    anchored_by_coord.insert(df.coord, encoded);
                }
            }
        }
        // Strip cached dynamic-array spill ghost `<v>` cells BEFORE `bootstrap_from_workbook`
        // so spilled cached values are never committed as permanent CRDT constants (`#SPILL!`).
        for g in loaded_spill_ghosts {
            if let Some(sheet) = wb.sheet_mut(g.sheet) {
                if !sheet.get_value(g.row, g.col).is_empty() {
                    sheet.set_value(g.row, g.col, CellValue::Empty);
                }
            }
        }
    }

    replica.bootstrap_from_workbook(wb, now_ms);
    formula_coords.clear();
    dynamic_array_coords.clear();

    let custom_xf0 = xf0_style.filter(|st| **st != CellStyle::default());
    if deferred.is_empty() && custom_xf0.is_none() {
        // Fold deterministic bootstrap operations (`BOOTSTRAP_PEER_ID = 0`) into `compacted_base`
        // immediately so `oplog_len()` strictly reflects post-bootstrap client edits (`0` on a
        // clean read-only room, avoiding spurious WAL rewrites on idle eviction).
        replica.compact_oplog();
        return Ok(());
    }

    let mut snap = decode_compacted_state(&replica.export_compacted_snapshot(wb))?;
    let mut sorted_deferred: Vec<&DeferredFormula> = deferred.iter().collect();
    sorted_deferred.sort_by_key(|df| df.coord);

    let mut next_boot_seq = snap.state_vector.max_seq_for_peer(BOOTSTRAP_PEER_ID);

    if let Some(st) = custom_xf0 {
        next_boot_seq = next_boot_seq.saturating_add(1);
        let oid = OpId::new(BOOTSTRAP_PEER_ID, next_boot_seq);
        snap.default_style = LwwReg::new(Some(st.clone()), Hlc::BOOTSTRAP, oid);
        snap.state_vector.mark_seen(oid);
    }

    for df in sorted_deferred {
        let trimmed = df.formula.trim();
        let clean_body = trimmed.strip_prefix('=').unwrap_or(trimmed).trim();
        if clean_body.is_empty() {
            continue;
        }
        let axis_alive = snap.sheets.get(&df.coord.sheet).is_some_and(|sc| {
            sc.alive.value
                && sc.rows.get(&df.coord.row).is_some_and(|r| r.alive.value)
                && sc.cols.get(&df.coord.col).is_some_and(|c| c.alive.value)
        });
        if !axis_alive {
            continue;
        }

        let inner_formula = anchored_by_coord
            .get(&df.coord)
            .cloned()
            .unwrap_or_else(|| format!("={clean_body}"));
        let crdt_formula = rspreadsheet_model::formula_refs::encode_crdt_array_formula_meta(
            &inner_formula,
            df.is_dynamic_array,
            df.array_ref,
        );
        let is_cse_array = !df.is_dynamic_array && df.array_ref.is_some();
        let cached_val = wb
            .sheet(df.coord.sheet)
            .map(|s| s.get_value(df.coord.row, df.coord.col))
            .unwrap_or(CellValue::Empty);
        let crdt_val = CrdtValue::from_model(&cached_val, wb);
        if let Some(reg) = snap.cells.get_mut(&df.coord) {
            if reg.content.origin_op.seq > 0 {
                reg.content.value.formula = Some(crdt_formula);
                reg.content.value.is_cse_array = is_cse_array;
            } else {
                next_boot_seq = next_boot_seq.saturating_add(1);
                let oid = OpId::new(BOOTSTRAP_PEER_ID, next_boot_seq);
                reg.content = LwwReg::new(
                    CellContent {
                        value: crdt_val,
                        formula: Some(crdt_formula),
                        is_cse_array,
                    },
                    Hlc::BOOTSTRAP,
                    oid,
                );
                snap.state_vector.mark_seen(oid);
            }
        } else {
            next_boot_seq = next_boot_seq.saturating_add(1);
            let oid = OpId::new(BOOTSTRAP_PEER_ID, next_boot_seq);
            snap.cells.insert(
                df.coord,
                CellRegister {
                    content: LwwReg::new(
                        CellContent {
                            value: crdt_val,
                            formula: Some(crdt_formula),
                            is_cse_array,
                        },
                        Hlc::BOOTSTRAP,
                        oid,
                    ),
                    style: LwwReg::zero(CellStyle::default()),
                },
            );
            snap.state_vector.mark_seen(oid);
        }

        formula_coords.insert(df.coord);
        if df.is_dynamic_array {
            dynamic_array_coords.insert(df.coord);
        }
    }

    sync_dynamic_array_coords_to_sidecar(&mut snap, dynamic_array_coords, formula_coords);
    let encoded = encode_compacted_state(&snap);
    replica.import_compacted_snapshot(wb, &encoded)?;
    Ok(())
}

fn attach_formula_on_live_cell(wb: &mut Workbook, coord: CellCoord, fid: FormulaId) -> bool {
    let Some(sheet) = wb.sheet_mut(coord.sheet) else {
        return false;
    };
    if !sheet.rows.contains(coord.row) || !sheet.cols.contains(coord.col) {
        return false;
    }
    let view = sheet.get_cell(coord.row, coord.col);
    sheet.set_cell(coord.row, coord.col, view.value, Some(fid), view.style);
    true
}

fn sync_formula_coords_after_delta(
    replica: &CollabReplica,
    ops: &[CrdtOp],
    formula_coords: &mut HashSet<CellCoord>,
    dynamic_array_coords: &mut HashSet<CellCoord>,
) {
    for op in ops {
        if let OpPayload::SetCellContent { coord, ref content } = op.payload {
            let winning = replica.cell_formula(coord);
            match winning {
                Some(raw)
                    if !raw
                        .trim()
                        .strip_prefix('=')
                        .unwrap_or(raw.trim())
                        .trim()
                        .is_empty() =>
                {
                    formula_coords.insert(coord);
                    if winning == content.formula.as_deref() {
                        if is_excel365_dynamic_array_formula(raw) {
                            dynamic_array_coords.insert(coord);
                        } else {
                            dynamic_array_coords.remove(&coord);
                        }
                    }
                }
                _ => {
                    formula_coords.remove(&coord);
                    dynamic_array_coords.remove(&coord);
                }
            }
        }
    }
}

fn sync_formula_coords_from_compacted_state(
    snap: &CompactedState,
    formula_coords: &mut HashSet<CellCoord>,
) {
    formula_coords.clear();
    for (&coord, reg) in &snap.cells {
        if reg
            .content
            .value
            .formula
            .as_deref()
            .is_some_and(|s| !s.trim().strip_prefix('=').unwrap_or(s.trim()).trim().is_empty())
        {
            formula_coords.insert(coord);
        }
    }
}

fn find_raw_entry_key_ci(
    entries: &BTreeMap<String, Arc<[u8]>>,
    target: &str,
) -> Option<String> {
    if entries.contains_key(target) {
        return Some(target.to_owned());
    }
    entries
        .keys()
        .find(|k| k.eq_ignore_ascii_case(target))
        .cloned()
}

fn find_roundtrip_meta_open_tag(xml: &str) -> Option<(usize, usize)> {
    let bytes = xml.as_bytes();
    let needle = b"<roundtripMeta";
    let mut pos = 0usize;
    while pos + needle.len() <= bytes.len() {
        let rel = xml[pos..].find("<roundtripMeta")?;
        let start = pos + rel;
        let after = start + needle.len();
        let boundary_ok = bytes
            .get(after)
            .is_some_and(|&b| b.is_ascii_whitespace() || b == b'>' || b == b'/');
        if !boundary_ok {
            pos = after;
            continue;
        }
        let mut i = after;
        let mut quote: Option<u8> = None;
        while i < bytes.len() {
            let b = bytes[i];
            match quote {
                Some(q) => {
                    if b == q {
                        quote = None;
                    }
                }
                None => {
                    if b == b'"' || b == b'\'' {
                        quote = Some(b);
                    } else if b == b'>' {
                        return Some((start, i));
                    }
                }
            }
            i += 1;
        }
        return None;
    }
    None
}

fn find_attr_value_span_in_open_tag(
    xml: &str,
    tag_start: usize,
    tag_end: usize,
    target_attr: &str,
) -> Option<(usize, usize)> {
    let bytes = xml.as_bytes();
    let mut i = tag_start + "<roundtripMeta".len();
    while i < tag_end {
        while i < tag_end && bytes[i].is_ascii_whitespace() {
            i += 1;
        }
        if i >= tag_end || bytes[i] == b'/' || bytes[i] == b'>' {
            break;
        }
        let name_start = i;
        while i < tag_end
            && !bytes[i].is_ascii_whitespace()
            && bytes[i] != b'='
            && bytes[i] != b'/'
            && bytes[i] != b'>'
        {
            i += 1;
        }
        let name_end = i;
        while i < tag_end && bytes[i].is_ascii_whitespace() {
            i += 1;
        }
        if i >= tag_end || bytes[i] != b'=' {
            continue;
        }
        i += 1;
        while i < tag_end && bytes[i].is_ascii_whitespace() {
            i += 1;
        }
        if i >= tag_end || (bytes[i] != b'"' && bytes[i] != b'\'') {
            continue;
        }
        let quote = bytes[i];
        i += 1;
        let val_start = i;
        while i < tag_end && bytes[i] != quote {
            i += 1;
        }
        if i >= tag_end {
            return None;
        }
        let val_end = i;
        i += 1;

        if &xml[name_start..name_end] == target_attr {
            return Some((val_start, val_end));
        }
    }
    None
}

fn extract_roundtrip_meta_xf0_style_id(xml_bytes: &[u8]) -> Option<StyleId> {
    let xml = std::str::from_utf8(xml_bytes).ok()?;
    let (tag_start, tag_end) = find_roundtrip_meta_open_tag(xml)?;
    let (val_start, val_end) =
        find_attr_value_span_in_open_tag(xml, tag_start, tag_end, "xf0StyleId")?;
    xml[val_start..val_end].trim().parse::<u16>().ok().map(StyleId)
}

fn update_roundtrip_meta_xf0_style_id(
    unknown_parts: &mut UnknownPartsStore,
    new_sid: StyleId,
) {
    let sid_str = new_sid.0.to_string();
    let existing_key = find_raw_entry_key_ci(
        &unknown_parts.raw_zip_entries,
        ROUNDTRIP_META_SIDECAR_PATH,
    );
    if let Some(key) = existing_key {
        if let Some(raw_bytes) = unknown_parts.raw_zip_entries.get(&key) {
            if let Ok(xml) = std::str::from_utf8(raw_bytes) {
                if let Some((tag_start, tag_end)) = find_roundtrip_meta_open_tag(xml) {
                    let updated = if let Some((val_start, val_end)) =
                        find_attr_value_span_in_open_tag(xml, tag_start, tag_end, "xf0StyleId")
                    {
                        let mut out = String::with_capacity(xml.len() + 8);
                        out.push_str(&xml[..val_start]);
                        out.push_str(&sid_str);
                        out.push_str(&xml[val_end..]);
                        out
                    } else {
                        let insert_pos = if tag_end > tag_start
                            && xml.as_bytes().get(tag_end - 1) == Some(&b'/')
                        {
                            tag_end - 1
                        } else {
                            tag_end
                        };
                        let mut out = String::with_capacity(xml.len() + 20);
                        out.push_str(&xml[..insert_pos]);
                        out.push_str(" xf0StyleId=\"");
                        out.push_str(&sid_str);
                        out.push('"');
                        out.push_str(&xml[insert_pos..]);
                        out
                    };
                    unknown_parts
                        .raw_zip_entries
                        .insert(key, Arc::from(updated.into_bytes()));
                    return;
                }
            }
        }
    }

    let fallback_xml = format!("<roundtripMeta xf0StyleId=\"{sid_str}\"/>");
    unknown_parts.raw_zip_entries.insert(
        ROUNDTRIP_META_SIDECAR_PATH.to_owned(),
        Arc::from(fallback_xml.into_bytes()),
    );
}

fn write_opt_str(out: &mut Vec<u8>, s: &Option<String>) {
    match s {
        None => out.push(0),
        Some(val) => {
            out.push(1);
            let truncated = prefix_at_most_bytes(val, MAX_SIDECAR_STR_BYTES);
            out.extend_from_slice(&(truncated.len() as u32).to_le_bytes());
            out.extend_from_slice(truncated.as_bytes());
        }
    }
}

fn write_opt_u32(out: &mut Vec<u8>, v: Option<u32>) {
    match v {
        None => out.push(0),
        Some(n) => {
            out.push(1);
            out.extend_from_slice(&n.to_le_bytes());
        }
    }
}

fn write_border_edge(out: &mut Vec<u8>, edge: BorderEdge) {
    out.push(edge.style as u8);
    write_opt_u32(out, edge.color_argb);
}

fn encode_cell_style_sidecar(style: &CellStyle) -> Vec<u8> {
    let CellStyle {
        font_family,
        font_size_pt,
        bold,
        italic,
        underline,
        strike,
        fg_argb,
        bg_argb,
        borders,
        h_align,
        v_align,
        wrap_text,
        indent,
        num_fmt_id,
        num_fmt_code,
        checkbox,
        protection,
    } = style;

    let mut out = Vec::with_capacity(96);
    out.extend_from_slice(SERVER_XF0_STYLE_MAGIC);
    write_opt_str(&mut out, font_family);
    out.extend_from_slice(&font_size_pt.to_bits().to_le_bytes());
    let prot_flags = match protection {
        None => 0u8,
        Some(p) => 0x20 | (if !p.locked { 0x40 } else { 0 }) | (if p.hidden { 0x80 } else { 0 }),
    };
    let flags = u8::from(*bold)
        | (u8::from(*italic) << 1)
        | (u8::from(*strike) << 2)
        | (u8::from(*wrap_text) << 3)
        | (u8::from(*checkbox) << 4)
        | prot_flags;
    out.push(flags);
    out.push(*underline as u8);
    write_opt_u32(&mut out, *fg_argb);
    write_opt_u32(&mut out, *bg_argb);
    write_border_edge(&mut out, borders.top);
    write_border_edge(&mut out, borders.right);
    write_border_edge(&mut out, borders.bottom);
    write_border_edge(&mut out, borders.left);
    out.push(*h_align as u8);
    out.push(*v_align as u8);
    out.push(*indent);
    out.extend_from_slice(&num_fmt_id.to_le_bytes());
    write_opt_str(&mut out, num_fmt_code);
    out
}

struct SidecarReader<'a> {
    buf: &'a [u8],
    pos: usize,
}

impl<'a> SidecarReader<'a> {
    fn new(buf: &'a [u8]) -> Self {
        Self { buf, pos: 0 }
    }

    fn read_exact(&mut self, len: usize) -> Option<&'a [u8]> {
        let end = self.pos.checked_add(len)?;
        if end > self.buf.len() {
            return None;
        }
        let slice = &self.buf[self.pos..end];
        self.pos = end;
        Some(slice)
    }

    fn read_u8(&mut self) -> Option<u8> {
        Some(self.read_exact(1)?[0])
    }

    fn read_u16_le(&mut self) -> Option<u16> {
        let b = self.read_exact(2)?;
        Some(u16::from_le_bytes([b[0], b[1]]))
    }

    fn read_u32_le(&mut self) -> Option<u32> {
        let b = self.read_exact(4)?;
        Some(u32::from_le_bytes([b[0], b[1], b[2], b[3]]))
    }

    fn read_u64_le(&mut self) -> Option<u64> {
        let b = self.read_exact(8)?;
        Some(u64::from_le_bytes([
            b[0], b[1], b[2], b[3], b[4], b[5], b[6], b[7],
        ]))
    }

    fn read_opt_u32(&mut self) -> Option<Option<u32>> {
        match self.read_u8()? {
            0 => Some(None),
            1 => Some(Some(self.read_u32_le()?)),
            _ => None,
        }
    }

    fn read_opt_str(&mut self) -> Option<Option<String>> {
        match self.read_u8()? {
            0 => Some(None),
            1 => {
                let len = self.read_u32_le()? as usize;
                if len > MAX_SIDECAR_STR_BYTES {
                    return None;
                }
                let raw = self.read_exact(len)?;
                let s = std::str::from_utf8(raw).ok()?.to_owned();
                Some(Some(s))
            }
            _ => None,
        }
    }

    fn read_border_edge(&mut self) -> Option<BorderEdge> {
        let style = match self.read_u8()? {
            0 => BorderStyle::None,
            1 => BorderStyle::Thin,
            2 => BorderStyle::Medium,
            3 => BorderStyle::Thick,
            4 => BorderStyle::Dashed,
            5 => BorderStyle::Dotted,
            6 => BorderStyle::Double,
            7 => BorderStyle::Hair,
            8 => BorderStyle::MediumDashed,
            9 => BorderStyle::DashDot,
            10 => BorderStyle::MediumDashDot,
            11 => BorderStyle::DashDotDot,
            12 => BorderStyle::MediumDashDotDot,
            13 => BorderStyle::SlantDashDot,
            _ => return None,
        };
        let color_argb = self.read_opt_u32()?;
        Some(BorderEdge { style, color_argb })
    }

    fn is_eof(&self) -> bool {
        self.pos == self.buf.len()
    }
}

fn decode_cell_style_sidecar(bytes: &[u8]) -> Option<CellStyle> {
    let mut r = SidecarReader::new(bytes);
    if r.read_exact(SERVER_XF0_STYLE_MAGIC.len())? != SERVER_XF0_STYLE_MAGIC {
        return None;
    }
    let font_family = r.read_opt_str()?;
    let font_size_pt = f32::from_bits(r.read_u32_le()?);
    if !font_size_pt.is_finite() {
        return None;
    }
    let flags = r.read_u8()?;
    if (flags & 0x20) == 0 && (flags & 0xC0) != 0 {
        return None;
    }
    let protection = if (flags & 0x20) != 0 {
        Some(rspreadsheet_model::CellProtection {
            locked: (flags & 0x40) == 0,
            hidden: (flags & 0x80) != 0,
        })
    } else {
        None
    };
    let underline = match r.read_u8()? {
        0 => UnderlineStyle::None,
        1 => UnderlineStyle::Single,
        2 => UnderlineStyle::Double,
        3 => UnderlineStyle::SingleAccounting,
        4 => UnderlineStyle::DoubleAccounting,
        _ => return None,
    };
    let fg_argb = r.read_opt_u32()?;
    let bg_argb = r.read_opt_u32()?;
    let borders = CellBorders {
        top: r.read_border_edge()?,
        right: r.read_border_edge()?,
        bottom: r.read_border_edge()?,
        left: r.read_border_edge()?,
    };
    let h_align = match r.read_u8()? {
        0 => HorizontalAlign::General,
        1 => HorizontalAlign::Left,
        2 => HorizontalAlign::Center,
        3 => HorizontalAlign::Right,
        4 => HorizontalAlign::Fill,
        5 => HorizontalAlign::Justify,
        6 => HorizontalAlign::CenterContinuous,
        7 => HorizontalAlign::Distributed,
        _ => return None,
    };
    let v_align = match r.read_u8()? {
        0 => VerticalAlign::Top,
        1 => VerticalAlign::Middle,
        2 => VerticalAlign::Bottom,
        3 => VerticalAlign::Justify,
        4 => VerticalAlign::Distributed,
        _ => return None,
    };
    let indent = r.read_u8()?;
    let num_fmt_id = r.read_u16_le()?;
    let num_fmt_code = r.read_opt_str()?;
    if !r.is_eof() {
        return None;
    }
    Some(CellStyle {
        font_family,
        font_size_pt,
        bold: (flags & 1) != 0,
        italic: (flags & (1 << 1)) != 0,
        underline,
        strike: (flags & (1 << 2)) != 0,
        fg_argb,
        bg_argb,
        borders,
        h_align,
        v_align,
        wrap_text: (flags & (1 << 3)) != 0,
        indent,
        num_fmt_id,
        num_fmt_code,
        checkbox: (flags & (1 << 4)) != 0,
        protection,
    })
}

/// Captures the exact imported `cellXfs[0]` (`Normal`) [`CellStyle`] from `wb.styles` BEFORE
/// `CollabReplica::materialize_workbook()` rebuilds `wb.styles` in cell-coordinate order.
fn capture_xf0_style_sidecar(wb: &mut Workbook) {
    if find_raw_entry_key_ci(&wb.unknown_parts.raw_zip_entries, SERVER_XF0_STYLE_SIDECAR_PATH)
        .is_some()
    {
        return;
    }
    let Some(meta_key) = find_raw_entry_key_ci(
        &wb.unknown_parts.raw_zip_entries,
        ROUNDTRIP_META_SIDECAR_PATH,
    ) else {
        return;
    };
    let Some(meta_bytes) = wb.unknown_parts.raw_zip_entries.get(&meta_key) else {
        return;
    };
    let Some(xf0_sid) = extract_roundtrip_meta_xf0_style_id(meta_bytes) else {
        return;
    };
    if xf0_sid == StyleId::DEFAULT {
        return;
    }
    let Some(real_xf0_style) = wb.styles.resolve(xf0_sid).cloned() else {
        return;
    };
    let encoded = encode_cell_style_sidecar(&real_xf0_style);
    wb.unknown_parts
        .raw_zip_entries
        .insert(SERVER_XF0_STYLE_SIDECAR_PATH.to_owned(), Arc::from(encoded));
}

/// Re-interns the preserved `cellXfs[0]` [`CellStyle`] into `export_wb.styles` and updates
/// `xf0StyleId` in `__rspreadsheet_internal__/roundtrip_meta.xml` before calling `write_xlsx_bytes`.
///
/// When `server_xf0_style.bin` is corrupted or `export_wb.styles` has reached its `65,536` style
/// capacity ceiling, resets `xf0StyleId` cleanly to [`StyleId::DEFAULT`] (`0`) rather than keeping
/// a stale post-compaction style identifier.
fn restore_xf0_style_in_export_workbook(export_wb: &mut Workbook) {
    let Some(sidecar_key) = find_raw_entry_key_ci(
        &export_wb.unknown_parts.raw_zip_entries,
        SERVER_XF0_STYLE_SIDECAR_PATH,
    ) else {
        return;
    };
    let decoded_style = export_wb
        .unknown_parts
        .raw_zip_entries
        .get(&sidecar_key)
        .and_then(|encoded| decode_cell_style_sidecar(encoded));
    let target_sid = match decoded_style {
        Some(real_xf0_style) => export_wb
            .styles
            .try_intern(real_xf0_style)
            .unwrap_or(StyleId::DEFAULT),
        None => StyleId::DEFAULT,
    };
    update_roundtrip_meta_xf0_style_id(&mut export_wb.unknown_parts, target_sid);
}

fn encode_dyn_array_coords_sidecar(coords: &[CellCoord]) -> Vec<u8> {
    let capped_len = coords.len().min(MAX_SIDECAR_DYN_ARRAY_COORDS);
    let mut out = Vec::with_capacity(SERVER_DYN_ARRAYS_MAGIC.len() + 4 + capped_len * 18);
    out.extend_from_slice(SERVER_DYN_ARRAYS_MAGIC);
    out.extend_from_slice(&(capped_len as u32).to_le_bytes());
    for coord in &coords[..capped_len] {
        out.extend_from_slice(&coord.sheet.0.to_le_bytes());
        out.extend_from_slice(&coord.row.0.to_le_bytes());
        out.extend_from_slice(&coord.col.0.to_le_bytes());
    }
    out
}

fn decode_dyn_array_coords_sidecar(bytes: &[u8]) -> Option<Vec<CellCoord>> {
    let mut r = SidecarReader::new(bytes);
    if r.read_exact(SERVER_DYN_ARRAYS_MAGIC.len())? != SERVER_DYN_ARRAYS_MAGIC {
        return None;
    }
    let count = r.read_u32_le()? as usize;
    if count > MAX_SIDECAR_DYN_ARRAY_COORDS {
        return None;
    }
    let expected_remaining = count.checked_mul(18)?;
    if bytes.len().checked_sub(r.pos)? != expected_remaining {
        return None;
    }
    let mut coords = Vec::with_capacity(count);
    for _ in 0..count {
        let sheet = SheetId(r.read_u16_le()?);
        let row = RowId(r.read_u64_le()?);
        let col = ColId(r.read_u64_le()?);
        coords.push(CellCoord::new(sheet, row, col));
    }
    if !r.is_eof() {
        return None;
    }
    Some(coords)
}

fn sync_dynamic_array_coords_to_sidecar(
    snap: &mut CompactedState,
    dynamic_array_coords: &HashSet<CellCoord>,
    formula_coords: &HashSet<CellCoord>,
) {
    let mut live_coords: Vec<CellCoord> = dynamic_array_coords
        .iter()
        .copied()
        .filter(|coord| {
            formula_coords.contains(coord)
                && snap.sheets.get(&coord.sheet).is_some_and(|sc| {
                    sc.alive.value
                        && sc.rows.get(&coord.row).is_some_and(|r| r.alive.value)
                        && sc.cols.get(&coord.col).is_some_and(|c| c.alive.value)
                })
                && snap.cells.get(coord).is_some_and(|reg| {
                    reg.content.value.formula.as_deref().is_some_and(|s| {
                        !s.trim()
                            .strip_prefix('=')
                            .unwrap_or(s.trim())
                            .trim()
                            .is_empty()
                    })
                })
        })
        .collect();
    live_coords.sort();
    live_coords.dedup();

    let unknown_parts = &mut snap.wb_baseline.unknown_parts;

    if let Some(existing_key) = find_raw_entry_key_ci(
        &unknown_parts.raw_zip_entries,
        SERVER_DYN_ARRAYS_SIDECAR_PATH,
    ) {
        if live_coords.is_empty() {
            unknown_parts.raw_zip_entries.remove(&existing_key);
            return;
        }
        unknown_parts.raw_zip_entries.insert(
            existing_key,
            Arc::from(encode_dyn_array_coords_sidecar(&live_coords)),
        );
        return;
    }

    if !live_coords.is_empty() {
        unknown_parts.raw_zip_entries.insert(
            SERVER_DYN_ARRAYS_SIDECAR_PATH.to_owned(),
            Arc::from(encode_dyn_array_coords_sidecar(&live_coords)),
        );
    }
}

fn sync_dynamic_array_coords_from_compacted_state(
    snap: &CompactedState,
    formula_coords: &HashSet<CellCoord>,
    dynamic_array_coords: &mut HashSet<CellCoord>,
) {
    dynamic_array_coords.clear();
    if let Some(key) = find_raw_entry_key_ci(
        &snap.wb_baseline.unknown_parts.raw_zip_entries,
        SERVER_DYN_ARRAYS_SIDECAR_PATH,
    ) {
        if let Some(raw) = snap.wb_baseline.unknown_parts.raw_zip_entries.get(&key) {
            if let Some(coords) = decode_dyn_array_coords_sidecar(raw) {
                for coord in coords {
                    if formula_coords.contains(&coord) {
                        dynamic_array_coords.insert(coord);
                    }
                }
                return;
            }
        }
    }

    // Fallback for snapshots without an explicit dynamic-array sidecar: detect Excel 365
    // dynamic-array formulas directly from the surviving CRDT formula expressions.
    for (&coord, reg) in &snap.cells {
        if !formula_coords.contains(&coord) {
            continue;
        }
        if let Some(raw) = reg.content.value.formula.as_deref() {
            if is_excel365_dynamic_array_formula(raw) {
                dynamic_array_coords.insert(coord);
            }
        }
    }
}

#[inline]
fn is_formula_ident_start(ch: char) -> bool {
    ch.is_alphabetic() || ch == '_' || ch == '\\'
}

#[inline]
fn is_formula_ident_continue(ch: char) -> bool {
    ch.is_alphanumeric() || matches!(ch, '_' | '.' | '\\')
}

fn skip_excel_structured_brackets(src: &str, open_idx: usize) -> usize {
    let bytes = src.as_bytes();
    let mut i = open_idx + 1;
    let mut depth = 1usize;
    while i < bytes.len() && depth > 0 {
        if bytes[i] == b'\'' && i + 1 < bytes.len() {
            i += 1;
            i += src[i..].chars().next().map_or(1, char::len_utf8);
            continue;
        }
        match bytes[i] {
            b'[' => {
                depth += 1;
                i += 1;
            }
            b']' => {
                depth -= 1;
                i += 1;
            }
            _ => {
                i += src[i..].chars().next().map_or(1, char::len_utf8);
            }
        }
    }
    i
}

fn strip_balanced_outer_parens(mut s: &str) -> &str {
    loop {
        let trimmed = s.trim();
        let bytes = trimmed.as_bytes();
        if bytes.len() < 2 || bytes[0] != b'(' || bytes[bytes.len() - 1] != b')' {
            return trimmed;
        }
        let mut depth = 0usize;
        let mut i = 0usize;
        let mut wraps_whole = true;
        while i < bytes.len() {
            match bytes[i] {
                b'"' => {
                    i += 1;
                    while i < bytes.len() {
                        if bytes[i] == b'"' {
                            i += 1;
                            if i < bytes.len() && bytes[i] == b'"' {
                                i += 1;
                                continue;
                            }
                            break;
                        }
                        i += 1;
                    }
                    continue;
                }
                b'\'' => {
                    i += 1;
                    while i < bytes.len() {
                        if bytes[i] == b'\'' {
                            i += 1;
                            if i < bytes.len() && bytes[i] == b'\'' {
                                i += 1;
                                continue;
                            }
                            break;
                        }
                        i += 1;
                    }
                    continue;
                }
                b'[' => {
                    i = skip_excel_structured_brackets(trimmed, i);
                    continue;
                }
                b'(' => depth += 1,
                b')' => {
                    depth = depth.saturating_sub(1);
                    if depth == 0 && i + 1 < bytes.len() {
                        wraps_whole = false;
                        break;
                    }
                }
                _ => {}
            }
            i += 1;
        }
        if wraps_whole && depth == 0 {
            s = &trimmed[1..bytes.len() - 1];
        } else {
            return trimmed;
        }
    }
}

fn strip_xlfn_xlws_prefixes(mut s: &str) -> &str {
    loop {
        if let Some(rest) = strip_ascii_prefix_ignore_case(s, "_xlfn.") {
            s = rest;
            continue;
        }
        if let Some(rest) = strip_ascii_prefix_ignore_case(s, "_xlws.") {
            s = rest;
            continue;
        }
        break;
    }
    s
}

fn is_dynamic_array_function_name(name: &str) -> bool {
    let clean = strip_xlfn_xlws_prefixes(name);
    let upper = clean.to_ascii_uppercase();
    matches!(
        upper.as_str(),
        "FILTER"
            | "SORT"
            | "SORTBY"
            | "UNIQUE"
            | "SEQUENCE"
            | "RANDARRAY"
            | "VSTACK"
            | "HSTACK"
            | "TOCOL"
            | "TOROW"
            | "WRAPROWS"
            | "WRAPCOLS"
            | "TAKE"
            | "DROP"
            | "CHOOSEROWS"
            | "CHOOSECOLS"
            | "EXPAND"
            | "TEXTSPLIT"
            | "GROUPBY"
            | "PIVOTBY"
            | "XLOOKUP"
            | "REGEXEXTRACT"
            | "ANCHORARRAY"
            | "MODE.MULT"
    )
}

/// Detects whether an Excel formula expression requires Excel 365 Dynamic Array (`XLDAPR` /
/// `cm="1"` / `<f t="array">`) metadata, honoring explicit `@` / `SINGLE(...)` implicit-intersection
/// suppression and ignoring string literals, quoted sheet names, structured table references
/// (`[#Data]`), and error literals (`#N/A`, `#REF!`).
fn is_excel365_dynamic_array_formula(raw: &str) -> bool {
    let (raw, meta_da, _) = rspreadsheet_model::formula_refs::decode_crdt_array_formula_meta(raw);
    if meta_da {
        return true;
    }
    if is_encoded_crdt_formula(raw) {
        return is_encoded_crdt_dynamic_array_formula(raw);
    }
    let trimmed = raw.trim();
    let body = trimmed.strip_prefix('=').unwrap_or(trimmed).trim();
    if body.is_empty() {
        return false;
    }
    let unwrapped = strip_balanced_outer_parens(body);
    if unwrapped.starts_with('@') {
        return false;
    }

    // Check top-level explicit `SINGLE(...)` / `_xlfn.SINGLE(...)` implicit-intersection wrapper.
    if let Some(open_paren) = unwrapped.find('(') {
        let head = unwrapped[..open_paren].trim();
        if strip_xlfn_xlws_prefixes(head).eq_ignore_ascii_case("SINGLE")
            && unwrapped.ends_with(')')
            && strip_balanced_outer_parens(&unwrapped[open_paren..]).len()
                < unwrapped.len() - open_paren
        {
            return false;
        }
    }

    let bytes = unwrapped.as_bytes();
    let mut i = 0usize;
    while i < bytes.len() {
        let Some(ch) = unwrapped[i..].chars().next() else {
            break;
        };
        if ch == '"' {
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'"' {
                    i += 1;
                    if i < bytes.len() && bytes[i] == b'"' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += unwrapped[i..].chars().next().map_or(1, char::len_utf8);
            }
            continue;
        }
        if ch == '\'' {
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'\'' {
                    i += 1;
                    if i < bytes.len() && bytes[i] == b'\'' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += unwrapped[i..].chars().next().map_or(1, char::len_utf8);
            }
            continue;
        }
        if ch == '[' {
            i = skip_excel_structured_brackets(unwrapped, i);
            continue;
        }
        if ch == '#' {
            // Postfix spill range reference (`A1#`, `$C$4#`, `INDEX(...)#`), never an error literal (`#N/A`, `#REF!`).
            let prev_is_ref_end = i > 0
                && matches!(
                    bytes[i - 1],
                    b'0'..=b'9' | b'A'..=b'Z' | b'a'..=b'z' | b')' | b'_'
                );
            let next_is_alpha = bytes
                .get(i + 1)
                .is_some_and(|b| b.is_ascii_alphabetic());
            if prev_is_ref_end && !next_is_alpha {
                return true;
            }
            i += 1;
            continue;
        }
        if is_formula_ident_start(ch) {
            let start = i;
            i += ch.len_utf8();
            while i < bytes.len() {
                let Some(c2) = unwrapped[i..].chars().next() else {
                    break;
                };
                if c2 == '.' && bytes.get(i + 1) == Some(&b':') {
                    break;
                }
                if is_formula_ident_continue(c2) {
                    i += c2.len_utf8();
                } else {
                    break;
                }
            }
            let ident = &unwrapped[start..i];
            let mut lookahead = i;
            while lookahead < bytes.len() && bytes[lookahead].is_ascii_whitespace() {
                lookahead += 1;
            }
            if bytes.get(lookahead) == Some(&b'(') {
                let preceded_by_at = unwrapped[..start]
                    .trim_end()
                    .as_bytes()
                    .last()
                    .copied()
                    == Some(b'@');
                if !preceded_by_at && is_dynamic_array_function_name(ident) {
                    return true;
                }
            }
            continue;
        }
        i += ch.len_utf8();
    }
    false
}

fn validate_formula_external_links(
    wb: &Workbook,
    sheet: SheetId,
    raw_formula: &str,
    max_links: u32,
) -> Result<(), String> {
    let (raw_formula, _, _) =
        rspreadsheet_model::formula_refs::decode_crdt_array_formula_meta(raw_formula);
    if is_encoded_crdt_formula(raw_formula) {
        if let Some(ast) = decode_anchored_formula(raw_formula) {
            if let Some(bad_idx) = ast.invalid_external_workbook_index(max_links) {
                return Err(format!(
                    "[WASM_INVALID_EXTERNAL_LINK] External workbook link [{bad_idx}] does not exist (valid range: 1..={max_links})."
                ));
            }
        }
        return Ok(());
    }
    if let Ok(ast) = parse_formula(wb, sheet, raw_formula) {
        if let Some(bad_idx) = ast.invalid_external_workbook_index(max_links) {
            return Err(format!(
                "[WASM_INVALID_EXTERNAL_LINK] External workbook link [{bad_idx}] does not exist (valid range: 1..={max_links})."
            ));
        }
        return Ok(());
    }
    for idx in scan_raw_external_workbook_indices(raw_formula) {
        if idx == 0 || idx > max_links {
            return Err(format!(
                "[WASM_INVALID_EXTERNAL_LINK] External workbook link [{idx}] does not exist (valid range: 1..={max_links})."
            ));
        }
    }
    Ok(())
}

/// Strictly validates incoming client `RSOP v1` operations BEFORE writing to `.rswal` or mutating
/// in-memory CRDT state:
/// - Rejects `OpPayload::CompactedWatermark` (only the server may synthesize compaction watermarks).
/// - Rejects `BOOTSTRAP_PEER_ID` (`0`), out-of-range peer IDs (`> MAX_PEER_ID`), and zero/bootstrap HLCs.
/// - Enforces peer-identity attribution: each op must belong to `authenticated_peer_id`, an
///   already-seen op in `sv_before`, or at most one offline-reconnect `peer_id` bound once to
///   this connection (preventing a client from forging multiple distinct peer IDs while still
///   allowing fast Wi-Fi reconnects before a stale half-open socket times out).
/// - Enforces room-wide `MAX_DISTINCT_PEERS_PER_ROOM` and `MAX_ROOM_STATE_VECTOR_BYTES` ceilings
///   so a client cannot poison `StateVector` and lock out reconnecting peers.
/// - Rejects `u64::MAX` or excessive forward sequence jumps that could poison `StateVector`.
/// - Rejects formulas referencing external workbook indices `[n]` outside `1..=external_link_count`.
/// - Simulates HLC drift & overflow checks on a 12-byte copy so `replica.import_remote_delta` is
///   guaranteed infallible once `wal.append_and_sync` commits.
#[allow(clippy::too_many_arguments)]
fn validate_client_delta_ops(
    wb: &Workbook,
    authenticated_peer_id: u32,
    bound_offline_peer_id: Option<u32>,
    blocked_offline_peers: &HashSet<u32>,
    known_room_peers: &HashSet<u32>,
    incoming_ops: &[CrdtOp],
    sv_before: &StateVector,
    current_hlc: Hlc,
    now_ms: u64,
) -> Result<(StateVector, Option<u32>), String> {
    let mut sim_hlc = current_hlc;
    let mut sim_sv = sv_before.clone();
    let mut active_offline_peer = bound_offline_peer_id;
    let mut committed_own_peer = sv_before.peers.contains_key(&authenticated_peer_id);
    let mut max_seq_by_peer: HashMap<u32, u64> = HashMap::new();
    const MAX_OUT_OF_ORDER_SEQS_PER_PEER: usize = 64;
    let max_external_links = extract_external_link_count(wb);
    let default_sheet = wb.sheets.first().map(|s| s.id).unwrap_or(SheetId(0));

    for op in incoming_ops {
        if matches!(
            op.payload,
            OpPayload::CompactedWatermark { .. } | OpPayload::WorkbookBaselineSync(_)
        ) {
            return Err(
                "client OP_DELTA is not permitted to inject server-only baseline/compaction ops"
                    .to_string(),
            );
        }
        if op.id.peer_id == BOOTSTRAP_PEER_ID || op.id.peer_id > MAX_PEER_ID {
            return Err(format!(
                "client OP_DELTA carries invalid or reserved peer_id {}",
                op.id.peer_id
            ));
        }
        if op.hlc.peer_id == BOOTSTRAP_PEER_ID
            || op.hlc.peer_id > MAX_PEER_ID
            || op.hlc <= Hlc::BOOTSTRAP
        {
            return Err(
                "client OP_DELTA carries reserved bootstrap, out-of-range, or zero HLC timestamp"
                    .to_string(),
            );
        }
        if op.id.seq == 0 || op.id.seq == u64::MAX {
            return Err("client OP_DELTA carries invalid operation sequence boundary".to_string());
        }

        // Enforce sender peer identity: unseen operations may originate only from this session's
        // `authenticated_peer_id` or from at most one single offline-reconnect peer ID bound once
        // for this session. A connection may NEVER claim an offline peer ID that belongs to
        // another currently connected peer (or another connection's claimed offline peer ID), nor
        // adopt a foreign peer ID after already committing ops under its own `authenticated_peer_id`.
        if op.id.peer_id != authenticated_peer_id && !sv_before.has_seen(op.id) {
            if blocked_offline_peers.contains(&op.id.peer_id) {
                return Err(format!(
                    "client OP_DELTA cannot impersonate active peer {} from session peer {authenticated_peer_id}",
                    op.id.peer_id
                ));
            }
            match active_offline_peer {
                Some(bound) if bound == op.id.peer_id => {}
                None if !committed_own_peer
                    || (!sv_before.peers.contains_key(&op.id.peer_id)
                        && !known_room_peers.contains(&op.id.peer_id)) =>
                {
                    active_offline_peer = Some(op.id.peer_id);
                }
                None => {
                    return Err(format!(
                        "client OP_DELTA cannot adopt existing room peer {} after committing ops under session peer {authenticated_peer_id}",
                        op.id.peer_id
                    ));
                }
                Some(bound) => {
                    return Err(format!(
                        "client OP_DELTA mixes multiple unauthorized peer IDs ({bound} and {}) on peer {authenticated_peer_id}",
                        op.id.peer_id
                    ));
                }
            }
        } else if op.id.peer_id == authenticated_peer_id && !sv_before.has_seen(op.id) {
            committed_own_peer = true;
        }
        if op.hlc.peer_id != op.id.peer_id && op.hlc.peer_id != authenticated_peer_id {
            return Err(format!(
                "client OP_DELTA HLC peer_id {} does not match operation peer_id {}",
                op.hlc.peer_id, op.id.peer_id
            ));
        }

        let known_max = max_seq_by_peer
            .get(&op.id.peer_id)
            .copied()
            .unwrap_or_else(|| sv_before.max_seq_for_peer(op.id.peer_id));
        if op.id.seq > known_max.saturating_add(MAX_ALLOWED_OP_SEQ_JUMP) {
            return Err(format!(
                "operation sequence {} for peer {} exceeds allowed jump horizon above {}",
                op.id.seq, op.id.peer_id, known_max
            ));
        }
        if op.id.seq > known_max {
            max_seq_by_peer.insert(op.id.peer_id, op.id.seq);
        }

        sim_sv.mark_seen(op.id);
        if sim_sv.peers.len() > MAX_DISTINCT_PEERS_PER_ROOM {
            return Err(format!(
                "room StateVector distinct peer limit ({MAX_DISTINCT_PEERS_PER_ROOM}) exceeded"
            ));
        }
        if let Some(prog) = sim_sv.peers.get(&op.id.peer_id) {
            if prog.out_of_order.len() > MAX_OUT_OF_ORDER_SEQS_PER_PEER {
                return Err(format!(
                    "peer {} out-of-order sequence gap count ({}) exceeds safety cap ({MAX_OUT_OF_ORDER_SEQS_PER_PEER})",
                    op.id.peer_id,
                    prog.out_of_order.len()
                ));
            }
        }

        match &op.payload {
            OpPayload::SetCellContent { coord, content } => {
                if let Some(ref f) = content.formula {
                    validate_formula_external_links(wb, coord.sheet, f, max_external_links)?;
                }
            }
            OpPayload::SetRecord {
                record: Some(rec), ..
            } => match rec {
                Record::DefinedName(dn) => {
                    let sc = dn.scope.unwrap_or(default_sheet);
                    validate_formula_external_links(wb, sc, &dn.formula, max_external_links)?;
                }
                Record::ConditionalFormat(cf) => {
                    let mut kind_copy = cf.kind.clone();
                    for f in kind_copy.formulas_mut() {
                        validate_formula_external_links(
                            wb,
                            default_sheet,
                            f,
                            max_external_links,
                        )?;
                    }
                }
                Record::DataValidation(dv) => {
                    let mut kind_copy = dv.kind.clone();
                    for f in kind_copy.formulas_mut() {
                        validate_formula_external_links(
                            wb,
                            default_sheet,
                            f,
                            max_external_links,
                        )?;
                    }
                }
                Record::Hyperlink(_)
                | Record::PageSetup(_)
                | Record::Drawing(_)
                | Record::Chart(_) => {}
            },
            _ => {}
        }

        sim_hlc
            .observe_with_max_drift(op.hlc, now_ms, MAX_CLIENT_CLOCK_LEAD_MS)
            .map_err(|e| e.to_string())?;
    }

    let encoded_sv_len = sim_sv.encode().len();
    if encoded_sv_len > MAX_ROOM_STATE_VECTOR_BYTES {
        return Err(format!(
            "room StateVector encoded size ({encoded_sv_len} bytes) exceeds safety cap ({MAX_ROOM_STATE_VECTOR_BYTES} bytes)"
        ));
    }

    Ok((sim_sv, active_offline_peer))
}

/// Session descriptor returned to a WebSocket task when a peer joins a [`RoomHandle`].
pub struct JoinedPeerSession {
    pub peer_id: u32,
    pub color_slot: u8,
    pub role: RoomRole,
    pub welcome_frame: ServerWelcomeFrame,
    pub welcome_bytes: Vec<u8>,
    pub outbound_rx: mpsc::Receiver<Vec<u8>>,
}

/// Thread-safe handle to one active collaboration room.
#[derive(Clone)]
pub struct RoomHandle {
    room_id: String,
    save_mutex: Arc<Mutex<()>>,
    inner: Arc<Mutex<RoomState>>,
    peers: Arc<StdMutex<PeerHub>>,
    active_peer_count: Arc<AtomicUsize>,
    last_activity_ms: Arc<AtomicU64>,
    evicted_flag: Arc<AtomicBool>,
}

impl std::fmt::Debug for RoomHandle {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("RoomHandle")
            .field("room_id", &self.room_id)
            .finish()
    }
}

impl RoomHandle {
    fn from_state(state: RoomState) -> Self {
        let room_id = state.room_id.clone();
        let max_peers = state.max_peers;
        let codec_opts = state.codec_options();
        let initial_activity_ms = state.initial_activity_ms;
        Self {
            room_id,
            save_mutex: Arc::new(Mutex::new(())),
            inner: Arc::new(Mutex::new(state)),
            peers: Arc::new(StdMutex::new(PeerHub::new(max_peers, codec_opts))),
            active_peer_count: Arc::new(AtomicUsize::new(0)),
            last_activity_ms: Arc::new(AtomicU64::new(initial_activity_ms)),
            evicted_flag: Arc::new(AtomicBool::new(false)),
        }
    }

    #[inline]
    fn lock_peers(&self) -> std::sync::MutexGuard<'_, PeerHub> {
        match self.peers.lock() {
            Ok(g) => g,
            Err(p) => p.into_inner(),
        }
    }

    #[inline]
    fn touch_activity(&self, ts_ms: u64) {
        self.last_activity_ms.store(ts_ms, Ordering::Release);
    }

    /// Room identifier (`[a-zA-Z0-9_-]{1,64}`).
    #[inline]
    pub fn room_id(&self) -> &str {
        &self.room_id
    }

    #[inline]
    pub(crate) fn is_evicted(&self) -> bool {
        self.evicted_flag.load(Ordering::Acquire)
    }

    #[inline]
    pub(crate) fn approx_active_peers(&self) -> usize {
        self.active_peer_count.load(Ordering::Acquire)
    }

    /// Returns a diagnostic snapshot of room metrics (`active_peers`, `sheet_count`, `wal_bytes`).
    pub async fn info_snapshot(&self) -> RoomInfoSnapshot {
        let guard = self.inner.lock().await;
        let active_peers = self.lock_peers().live_peers.len();
        RoomInfoSnapshot {
            room_id: guard.room_id.clone(),
            active_peers,
            sheet_count: guard.wb.sheets.len(),
            oplog_len: guard.replica.oplog_len(),
            wal_bytes: guard.wal_current_len(),
            dirty_since_save: guard.dirty_since_save,
            room_timezone_offset_minutes: guard.room_timezone_offset_minutes,
        }
    }

    /// Number of WAL records replayed and torn tail bytes truncated during initial room recovery.
    pub async fn recovery_stats(&self) -> (usize, u64) {
        let guard = self.inner.lock().await;
        (guard.recovered_wal_records, guard.truncated_wal_tail_bytes)
    }

    /// Compaction attempt diagnostics: `(total_attempts, consecutive_failures, retry_after_ms)`.
    pub async fn compaction_stats(&self) -> (u64, u32, u64) {
        let guard = self.inner.lock().await;
        (
            guard.compaction_attempt_count,
            guard.compaction_consecutive_failures,
            guard.compaction_retry_after_ms,
        )
    }

    fn broadcast_save_failure(&self, reason: &str) {
        let mut msg = reason.to_owned();
        if msg.len() > 1024 {
            let mut cut = 1024;
            while cut > 0 && !msg.is_char_boundary(cut) {
                cut -= 1;
            }
            msg.truncate(cut);
        }
        let mut hub = self.lock_peers();
        let frame = RswsFrame::Error(ErrorFrame {
            error_code: rsws_error_code::SAVE_FAILED,
            reason: msg,
            rejected_client_seq: None,
        });
        if let Ok(bytes) = encode_rsws_frame_with_options(&frame, hub.codec_opts) {
            hub.broadcast_encoded(None, &bytes, true, &self.active_peer_count);
        }
    }

    /// Clones the current converged [`Workbook`] projection of this room (useful for in-process
    /// `apps/desktop` inspection and integration tests).
    pub async fn snapshot_workbook(&self) -> Workbook {
        let guard = self.inner.lock().await;
        guard.wb.clone()
    }

    /// Injects deterministic transient WAL write/fsync failures for durability regression testing.
    #[doc(hidden)]
    pub async fn set_simulated_wal_write_failures(&self, count: u32) {
        let mut guard = self.inner.lock().await;
        if let Some(ref mut wal) = guard.wal {
            wal.set_simulated_write_failures(count);
        }
    }

    /// Injects deterministic transient WAL compaction I/O failures for crash-recovery regression testing.
    #[doc(hidden)]
    pub async fn set_simulated_wal_compaction_failures(&self, count: u32) {
        let mut guard = self.inner.lock().await;
        if let Some(ref mut wal) = guard.wal {
            wal.set_simulated_compaction_failures(count);
        }
    }

    /// Serializes the room's current converged [`Workbook`] into OpenXML `.xlsx` bytes on Tokio's
    /// blocking pool without holding the room mutex across ZIP compression.
    pub async fn export_xlsx_bytes(&self) -> Result<Vec<u8>, ServerError> {
        self.export_xlsx_bytes_at_unix_ms(None).await
    }

    /// Serializes the room's current converged [`Workbook`] into OpenXML `.xlsx` bytes,
    /// optionally evaluating volatile date/time functions at an explicit Unix timestamp (`ms`).
    pub async fn export_xlsx_bytes_at_unix_ms(
        &self,
        now_ms_override: Option<u64>,
    ) -> Result<Vec<u8>, ServerError> {
        let (export_wb, formula_src, xf0_override) = {
            let guard = self.inner.lock().await;
            self.touch_activity(unix_now_ms());
            let (wb, src) = guard.build_export_workbook_at(now_ms_override);
            let xf0 = guard.replica.default_style().cloned();
            (wb, src, xf0)
        };
        let bytes = tokio::task::spawn_blocking(move || {
            write_xlsx_bytes_with_xf0(&export_wb, &formula_src, xf0_override.as_ref())
        })
        .await
        .map_err(|e| {
            ServerError::Io(std::io::Error::other(format!(
                "blocking .xlsx export task aborted: {e}"
            )))
        })??;
        Ok(bytes)
    }

    /// Registers a newly authenticated WebSocket peer, computes `missing_delta` from the client's
    /// `state_vector`, broadcasts the peer's arrival presence to existing colleagues, and returns
    /// [`JoinedPeerSession`].
    pub async fn join_peer(
        &self,
        role: RoomRole,
        client_state_vector: &[u8],
        display_name: Option<String>,
    ) -> Result<JoinedPeerSession, ServerError> {
        let mut guard = self.inner.lock().await;
        if guard.evicted || guard.closed {
            return Err(ServerError::RoomNotFound(guard.room_id.clone()));
        }
        self.touch_activity(unix_now_ms());
        let codec_opts = guard.codec_options();

        // Check peer capacity early under the short-lived `peers` leaf lock before exporting deltas.
        {
            let hub = self.lock_peers();
            if hub.live_peers.len() >= hub.max_peers {
                return Err(ServerError::CapacityExceeded(format!(
                    "room {:?} has reached maximum capacity of {} peers",
                    guard.room_id, hub.max_peers
                )));
            }
        }

        // A large workbook follows the welcome in further deltas (attachments <= 64 MiB are
        // automatically chunked to fit inside `max_delta`).
        let max_delta = MAX_CATCH_UP_DELTA_BYTES.min(guard.max_frame_bytes / 2);
        let mut deltas = guard
            .replica
            .export_deltas_since(client_state_vector, max_delta)?;
        // If any single non-chunkable part or attachment above the chunk reassembly ceiling still
        // exceeds a single frame, fall back to attachment-stripped sync (preserving SheetBaseline
        // tables/page_setup) and notify the joining peer explicitly via ATTACHMENTS_OMITTED (4002).
        let largest = guard.max_frame_bytes - guard.max_frame_bytes / 16;
        let mut attachments_omitted = false;
        if deltas.iter().any(|d| d.len() > largest) {
            attachments_omitted = true;
            eprintln!(
                "[rspreadsheet-server] room {:?}: one or more oversized attachments exceeded max frame ({} B); omitting from live sync for joining peer while preserving on server saves",
                guard.room_id, guard.max_frame_bytes
            );
            deltas = guard
                .replica
                .export_deltas_without_attachments(client_state_vector, max_delta)?;
        }
        let mut deltas = deltas.into_iter();
        let missing_delta = deltas.next().unwrap_or_default();

        let peer_id = guard.allocate_peer_id()?;
        let active_sheet: SheetId = guard.wb.active_sheet;
        let extra_notice = usize::from(attachments_omitted);
        let (tx, rx) = mpsc::channel(PEER_OUTBOUND_QUEUE_CAPACITY + deltas.len() + extra_notice);
        for delta in deltas {
            let frame = OpDeltaFrame { delta, origin_peer_id: None, client_seq: None };
            let bytes = encode_rsws_frame_with_options(&RswsFrame::OpDelta(frame), codec_opts)?;
            // The queue was made large enough for them.
            let _ = tx.try_send(bytes);
        }
        if attachments_omitted {
            let notice = RswsFrame::Error(ErrorFrame {
                error_code: rsws_error_code::ATTACHMENTS_OMITTED,
                reason: "One or more oversized attachments were omitted from live sync; server saves still preserve them.".to_owned(),
                rejected_client_seq: None,
            });
            if let Ok(bytes) = encode_rsws_frame_with_options(&notice, codec_opts) {
                let _ = tx.try_send(bytes);
            }
        }

        let (color_slot, welcome_frame, welcome_bytes) = {
            let mut hub = self.lock_peers();
            if hub.live_peers.len() >= hub.max_peers {
                return Err(ServerError::CapacityExceeded(format!(
                    "room {:?} has reached maximum capacity of {} peers",
                    guard.room_id, hub.max_peers
                )));
            }
            let color_slot = hub.next_color_slot();
            let active_peers: Vec<RswsPeerPresence> = hub
                .live_peers
                .values()
                .map(|p| p.presence.clone())
                .collect();

            let default_name = format!("Peer {peer_id}");
            let clean_name = sanitize_display_name(display_name.as_deref(), &default_name);
            let initial_presence =
                RswsPeerPresence::new(peer_id, clean_name, color_slot, active_sheet);

            let welcome_frame = ServerWelcomeFrame {
                assigned_peer_id: peer_id,
                color_slot,
                missing_delta,
                active_peers,
                room_timezone_offset_minutes: guard.room_timezone_offset_minutes as i16,
            };
            let welcome_bytes = encode_rsws_frame_with_options(
                &RswsFrame::ServerWelcome(welcome_frame.clone()),
                codec_opts,
            )?;

            hub.live_peers.insert(
                peer_id,
                LivePeerEntry {
                    peer_id,
                    color_slot,
                    role,
                    presence: initial_presence.clone(),
                    tx,
                    offline_peer_id: None,
                },
            );
            self.active_peer_count
                .store(hub.live_peers.len(), Ordering::Release);

            // Notify existing colleagues that this peer joined the room.
            if let Ok(join_presence_bytes) = encode_rsws_frame_with_options(
                &RswsFrame::PresenceUpdate(PresenceUpdateFrame {
                    presence: initial_presence,
                    leaving: false,
                }),
                codec_opts,
            ) {
                hub.broadcast_encoded(
                    Some(peer_id),
                    &join_presence_bytes,
                    true,
                    &self.active_peer_count,
                );
            }
            (color_slot, welcome_frame, welcome_bytes)
        };

        Ok(JoinedPeerSession {
            peer_id,
            color_slot,
            role,
            welcome_frame,
            welcome_bytes,
            outbound_rx: rx,
        })
    }

    /// Processes an incoming `OP_DELTA` frame with strict Write-Ahead Logging:
    /// 1. Verifies server-side `ReadWrite` role (never trusting client claims).
    /// 2. Validates `RSOP v1` payload, rejects `CompactedWatermark` / `BOOTSTRAP_PEER_ID` /
    ///    poisoned sequence jumps, and pre-verifies HLC drift before touching WAL or RAM.
    /// 3. Appends & `fsync`s `.rswal` on Tokio's blocking pool **BEFORE** applying the delta to
    ///    the in-memory CRDT replica / `Workbook` (if WAL I/O fails, RAM stays completely clean
    ///    so a subsequent client retry applies, persists, and broadcasts 100%).
    /// 4. Broadcasts newly applied deltas to live peers via the decoupled peer hub and triggers
    ///    background WAL compaction when configured thresholds are reached.
    pub async fn handle_op_delta(
        &self,
        peer_id: u32,
        frame: OpDeltaFrame,
        now_ms: u64,
    ) -> Result<Vec<u8>, OpDeltaReject> {
        // Quick pre-check before awaiting `self.inner` so disconnected or read-only peers fail fast.
        {
            let hub = self.lock_peers();
            let Some(peer_entry) = hub.live_peers.get(&peer_id) else {
                return Err(OpDeltaReject::SessionGone);
            };
            if !peer_entry.role.can_write() {
                return Err(OpDeltaReject::ForbiddenWrite);
            }
        }

        let (ack_bytes, bcast_bytes_opt) = {
            let mut guard = self.inner.lock().await;
            if guard.evicted || guard.closed {
                return Err(OpDeltaReject::SessionGone);
            }
            let codec_opts = guard.codec_options();

            // 1. Decode and strictly validate all incoming CRDT ops before touching WAL or RAM.
            let incoming_ops = decode_rsop_delta(&frame.delta)
                .map_err(|e| OpDeltaReject::MalformedDelta(e.to_string()))?;

            let sv_before = StateVector::decode(&guard.replica.encode_state_vector())
                .map_err(|e| OpDeltaReject::MalformedDelta(e.to_string()))?;

            // Re-read this session's `bound_offline_peer_id` AND snapshot all other live peer IDs
            // + their bound offline peer IDs while holding `self.inner` (preserving the global
            // `inner -> peers` lock order used in `join_room`), eliminating any TOCTOU window.
            let (bound_offline_peer_id, blocked_offline_peers) = {
                let hub = self.lock_peers();
                let Some(self_entry) = hub.live_peers.get(&peer_id) else {
                    return Err(OpDeltaReject::SessionGone);
                };
                if !self_entry.role.can_write() {
                    return Err(OpDeltaReject::ForbiddenWrite);
                }
                let bound = self_entry.offline_peer_id;
                let mut blocked = HashSet::with_capacity(hub.live_peers.len().saturating_mul(2));
                for (&other_id, entry) in &hub.live_peers {
                    if other_id != peer_id {
                        blocked.insert(other_id);
                        if let Some(other_offline) = entry.offline_peer_id {
                            blocked.insert(other_offline);
                        }
                    }
                }
                (bound, blocked)
            };

            let (sim_sv, resolved_offline_peer) = validate_client_delta_ops(
                &guard.wb,
                peer_id,
                bound_offline_peer_id,
                &blocked_offline_peers,
                &guard.used_peer_ids,
                &incoming_ops,
                &sv_before,
                guard.replica.current_hlc(),
                now_ms,
            )
            .map_err(OpDeltaReject::MalformedDelta)?;

            let has_unseen_ops = incoming_ops.iter().any(|op| !sv_before.has_seen(op.id));

            // 1b. Pre-encode outbound ACK_CHECKPOINT and (when needed) broadcast OP_DELTA BEFORE
            //     appending to `.rswal` or mutating RAM so frame-size rejections never leave WAL
            //     or peers out of sync.
            let preencoded_ack_bytes = encode_rsws_frame_with_options(
                &RswsFrame::AckCheckpoint(AckCheckpointFrame {
                    state_vector: sim_sv.encode(),
                    server_timestamp_ms: Some(now_ms),
                    acked_client_seq: frame.client_seq,
                }),
                codec_opts,
            )
            .map_err(|e| OpDeltaReject::FrameTooLarge(e.to_string()))?;

            let preencoded_bcast_opt = if has_unseen_ops {
                let broadcast_frame = RswsFrame::OpDelta(OpDeltaFrame {
                    delta: frame.delta.clone(),
                    origin_peer_id: Some(peer_id),
                    client_seq: None,
                });
                let encoded = encode_rsws_frame_with_options(&broadcast_frame, codec_opts)
                    .map_err(|e| OpDeltaReject::FrameTooLarge(e.to_string()))?;
                Some(encoded)
            } else {
                None
            };

            if has_unseen_ops {
                // 2. WRITE-AHEAD LOG FIRST: persist and `fsync` to `.rswal` BEFORE mutating RAM!
                let data_dir = guard.data_dir.clone();
                let delta_for_wal = frame.delta.clone();
                guard
                    .run_wal_blocking(now_ms, "blocking WAL write", move |wal| {
                        wal.check_can_append(Some(&data_dir), delta_for_wal.len())?;
                        wal.append_and_sync(WalRecordKind::RsopDelta, &delta_for_wal, now_ms)?;
                        Ok(())
                    })
                    .await
                    .map_err(OpDeltaReject::Storage)?;

                // 3. Apply validated delta to in-memory CRDT replica & `Workbook` only AFTER WAL fsync.
                {
                    let RoomState {
                        ref mut replica,
                        ref mut wb,
                        ref mut formula_coords,
                        ref mut dynamic_array_coords,
                        ref mut wal_is_clean_snapshot,
                        ref mut used_peer_ids,
                        ref mut dirty_since_save,
                        ref mut mutation_gen,
                        ..
                    } = *guard;

                    replica
                        .import_remote_delta(wb, &frame.delta, now_ms)
                        .map_err(|e| OpDeltaReject::MalformedDelta(e.to_string()))?;

                    for op in &incoming_ops {
                        if (1..=MAX_PEER_ID).contains(&op.id.peer_id) {
                            used_peer_ids.insert(op.id.peer_id);
                        }
                    }
                    sync_formula_coords_after_delta(
                        replica,
                        &incoming_ops,
                        formula_coords,
                        dynamic_array_coords,
                    );
                    *wal_is_clean_snapshot = false;
                    *dirty_since_save = true;
                    *mutation_gen = mutation_gen.wrapping_add(1);
                }
                self.touch_activity(now_ms);
            } else {
                // 100% duplicate replay of an already-committed delta: ensure WAL is synced before ACK.
                guard
                    .run_wal_blocking(now_ms, "blocking WAL sync", WalFile::flush_and_sync)
                    .await
                    .map_err(OpDeltaReject::Storage)?;
                self.touch_activity(now_ms);
            }

            let ack_frame = RswsFrame::AckCheckpoint(AckCheckpointFrame {
                state_vector: guard.replica.encode_state_vector(),
                server_timestamp_ms: Some(now_ms),
                acked_client_seq: frame.client_seq,
            });
            let ack_bytes = encode_rsws_frame_with_options(&ack_frame, codec_opts)
                .unwrap_or(preencoded_ack_bytes);

            if has_unseen_ops {
                // 4. Automatic WAL & op-log compaction when configured thresholds are reached.
                //    `compact_room_state_locked` logs failures and applies exponential backoff so
                //    compaction is not retried on every edit when failing.
                if guard.should_auto_compact(now_ms) {
                    let _ = compact_room_state_locked(&mut guard, now_ms).await;
                }
            }

            // Record bound `offline_peer_id` BEFORE dropping `self.inner` so no concurrent
            // `handle_op_delta` can snapshot `blocked_offline_peers` and claim the same ID.
            if resolved_offline_peer != bound_offline_peer_id {
                let mut hub = self.lock_peers();
                if let Some(entry) = hub.live_peers.get_mut(&peer_id) {
                    entry.offline_peer_id = resolved_offline_peer;
                }
            }

            (ack_bytes, preencoded_bcast_opt)
        };

        if let Some(bcast_bytes) = bcast_bytes_opt {
            let mut hub = self.lock_peers();
            hub.broadcast_encoded(
                Some(peer_id),
                &bcast_bytes,
                false,
                &self.active_peer_count,
            );
        }

        Ok(ack_bytes)
    }

    /// Updates and broadcasts ephemeral cursor/selection awareness for `peer_id`, stamping the
    /// server-verified `peer_id` and `color_slot` and sanitizing `display_name`.
    ///
    /// Acquires ONLY the short-lived synchronous `peers` hub lock (never contends with WAL `fsync`
    /// or compaction on `self.inner`).
    pub async fn handle_presence_update(&self, peer_id: u32, mut frame: PresenceUpdateFrame) {
        self.touch_activity(unix_now_ms());
        let mut hub = self.lock_peers();
        let codec_opts = hub.codec_opts;

        let Some(entry) = hub.live_peers.get_mut(&peer_id) else {
            return;
        };
        frame.presence.peer_id = entry.peer_id;
        frame.presence.color_slot = entry.color_slot;
        let prev_name = entry.presence.display_name.clone();
        frame.presence.display_name =
            sanitize_display_name(Some(&frame.presence.display_name), &prev_name);

        if frame.leaving {
            let final_presence = frame.presence.clone();
            hub.live_peers.remove(&peer_id);
            self.active_peer_count
                .store(hub.live_peers.len(), Ordering::Release);
            if let Ok(bytes) = encode_rsws_frame_with_options(
                &RswsFrame::PresenceUpdate(PresenceUpdateFrame {
                    presence: final_presence,
                    leaving: true,
                }),
                codec_opts,
            ) {
                hub.broadcast_encoded(Some(peer_id), &bytes, true, &self.active_peer_count);
            }
            return;
        }

        entry.presence = frame.presence.clone();
        if let Ok(bytes) =
            encode_rsws_frame_with_options(&RswsFrame::PresenceUpdate(frame), codec_opts)
        {
            hub.broadcast_encoded(Some(peer_id), &bytes, true, &self.active_peer_count);
        }
    }

    /// Removes `peer_id` upon WebSocket disconnect and broadcasts `PRESENCE_UPDATE (leaving=true)`
    /// to all remaining peers in the room.
    pub async fn remove_peer(&self, peer_id: u32) {
        self.touch_activity(unix_now_ms());
        let mut hub = self.lock_peers();
        let codec_opts = hub.codec_opts;
        if let Some(removed) = hub.live_peers.remove(&peer_id) {
            self.active_peer_count
                .store(hub.live_peers.len(), Ordering::Release);
            if let Ok(bytes) = encode_rsws_frame_with_options(
                &RswsFrame::PresenceUpdate(PresenceUpdateFrame {
                    presence: removed.presence,
                    leaving: true,
                }),
                codec_opts,
            ) {
                hub.broadcast_encoded(Some(peer_id), &bytes, true, &self.active_peer_count);
            }
        }
    }

    /// Checkpoints the room's `.rswal` WAL as a self-contained `CompactedSnapshot` (`RSSN v2`
    /// preserving exact 64-bit `RowId`/`ColId`s, formulas, and `StateVector`) and atomically saves
    /// the converged workbook to `.xlsx` inside `tokio::task::spawn_blocking` (with `.xlsx.tmp` ->
    /// `OpcArchive::read` verification -> `.xlsx.bak` -> atomic rename) without holding the room
    /// collaboration lock during ZIP I/O.
    ///
    /// When `force == false`, skips `.xlsx` rewrite if no mutations occurred since the last save.
    pub async fn flush_and_save_xlsx(
        &self,
        force: bool,
    ) -> Result<Option<AtomicSaveReport>, ServerError> {
        let _save_guard = self.save_mutex.lock().await;

        let snapshot_opt = {
            let mut guard = self.inner.lock().await;
            if guard.evicted || guard.closed {
                return Ok(None);
            }
            let now_ms = unix_now_ms();
            if !force && !guard.dirty_since_save {
                guard
                    .run_wal_blocking(now_ms, "blocking WAL flush", WalFile::flush_and_sync)
                    .await?;
                None
            } else {
                // Best-effort WAL checkpoint into a self-contained `CompactedSnapshot` (`RSSN v2`)
                // when not currently in compaction backoff. Writing `.xlsx` MUST NOT depend on
                // whether the WAL snapshot fits its limit: if compaction fails, log + back off,
                // flush the existing `.rswal`, and still proceed with atomic `.xlsx` persistence.
                if !guard.wal_is_clean_snapshot && guard.can_attempt_compaction(now_ms) {
                    if let Err(_compact_err) = compact_room_state_locked(&mut guard, now_ms).await {
                        if let Err(flush_err) = guard
                            .run_wal_blocking(now_ms, "blocking WAL flush", WalFile::flush_and_sync)
                            .await
                        {
                            eprintln!(
                                "[rspreadsheet-server] WAL flush failed for room {:?} after compaction error (proceeding with .xlsx save): {flush_err}",
                                guard.room_id
                            );
                        }
                    }
                } else if let Err(flush_err) = guard
                    .run_wal_blocking(now_ms, "blocking WAL flush", WalFile::flush_and_sync)
                    .await
                {
                    eprintln!(
                        "[rspreadsheet-server] WAL flush failed for room {:?} (proceeding with .xlsx save): {flush_err}",
                        guard.room_id
                    );
                }

                let limits = guard.wal_limits().unwrap_or_default();
                let target = guard.xlsx_path.clone();
                let data_dir = guard.data_dir.clone();
                let room_id = guard.room_id.clone();
                let wal_is_clean = guard.wal_is_clean_snapshot;
                let checkpoint_draft = if wal_is_clean {
                    None
                } else {
                    Some(RoomCheckpointDraft::capture(
                        &guard.room_id,
                        &guard.data_dir,
                        &guard.wb,
                        &guard.replica,
                    )?)
                };
                let gen_at_snap = guard.mutation_gen;
                let (export_wb, formula_src) = guard.build_export_workbook();
                let xf0_override = guard.replica.default_style().cloned();
                Some((
                    target,
                    data_dir,
                    room_id,
                    wal_is_clean,
                    checkpoint_draft,
                    export_wb,
                    formula_src,
                    xf0_override,
                    limits,
                    gen_at_snap,
                ))
            }
        };

        let Some((
            target,
            data_dir,
            room_id,
            wal_is_clean,
            checkpoint_draft,
            export_wb,
            formula_src,
            xf0_override,
            limits,
            gen_at_snap,
        )) = snapshot_opt
        else {
            return Ok(None);
        };

        let target_for_log = target.clone();
        let save_res = tokio::task::spawn_blocking(move || {
            let res = atomic_save_xlsx_for_room(
                &target,
                Some(&data_dir),
                &export_wb,
                &formula_src,
                xf0_override.as_ref(),
                &limits,
                checkpoint_draft,
            );
            if res.is_ok() && wal_is_clean {
                remove_room_checkpoint_if_exists(&data_dir, &room_id);
            }
            res
        })
        .await
        .map_err(|e| {
            ServerError::Io(std::io::Error::other(format!(
                "blocking atomic_save_xlsx task aborted: {e}"
            )))
        })
        .and_then(|inner| inner.map_err(ServerError::from));

        let report = match save_res {
            Ok(rep) => rep,
            Err(save_err) => {
                eprintln!(
                    "[rspreadsheet-server] Failed to save .xlsx for room {:?} to {:?}: {save_err}",
                    self.room_id, target_for_log
                );
                self.broadcast_save_failure(&format!(
                    "Failed to save workbook .xlsx for room {:?}: {save_err}",
                    self.room_id
                ));
                return Err(save_err);
            }
        };

        {
            let mut guard = self.inner.lock().await;
            if guard.mutation_gen == gen_at_snap {
                guard.dirty_since_save = false;
            }
        }

        Ok(Some(report))
    }

    /// Compacts the room's in-memory CRDT op-log and atomically rewrites `.rswal` as a single
    /// compacted `RSSN v2` snapshot record on Tokio's blocking thread pool.
    pub async fn compact_wal(&self, now_ms: u64) -> Result<(), ServerError> {
        let mut guard = self.inner.lock().await;
        if guard.evicted || guard.closed {
            return Ok(());
        }
        compact_room_state_locked(&mut guard, now_ms).await
    }

    /// Runs automatic WAL compaction if the room has exceeded configured op-log or byte thresholds.
    pub async fn compact_if_needed(&self, now_ms: u64) -> Result<bool, ServerError> {
        let mut guard = self.inner.lock().await;
        if guard.evicted || guard.closed || !guard.should_auto_compact(now_ms) {
            return Ok(false);
        }
        compact_room_state_locked(&mut guard, now_ms).await?;
        Ok(true)
    }

    /// Flushes and closes the room's underlying `.rswal` file handle during graceful server
    /// shutdown so OS file locks on Windows/Unix are released before `shutdown()` returns.
    pub async fn close_wal(&self) -> Result<(), ServerError> {
        let mut guard = self.inner.lock().await;
        guard.closed = true;
        if let Some(mut wal) = guard.wal.take() {
            tokio::task::spawn_blocking(move || wal.close())
                .await
                .map_err(|e| {
                    ServerError::Io(std::io::Error::other(format!(
                        "blocking WAL close task aborted: {e}"
                    )))
                })??;
        }
        Ok(())
    }
}

async fn compact_room_state_locked(guard: &mut RoomState, now_ms: u64) -> Result<(), ServerError> {
    guard.compaction_attempt_count = guard.compaction_attempt_count.saturating_add(1);
    let data_dir = guard.data_dir.clone();
    // Export compacted snapshot BEFORE clearing `oplog` so if `rewrite_compacted_in_dir` fails
    // (e.g. disk quota), in-memory `oplog` and `wal_is_clean_snapshot` remain completely intact!
    // Always sync live 64-bit `dynamic_array_coords` into `wb_baseline.unknown_parts` sidecar so
    // `XLDAPR` / `cm="1"` / `<f t="array">` metadata survives eviction, compaction, and restarts.
    let mut snap = decode_compacted_state(&guard.replica.export_compacted_snapshot(&guard.wb))?;
    sync_dynamic_array_coords_to_sidecar(
        &mut snap,
        &guard.dynamic_array_coords,
        &guard.formula_coords,
    );
    let snap_bytes = encode_compacted_state(&snap);
    if let Err(err) = guard
        .run_wal_blocking(now_ms, "blocking WAL compaction", move |wal| {
            wal.rewrite_compacted_in_dir(Some(&data_dir), &snap_bytes, now_ms)
        })
        .await
    {
        let backoff_ms = guard.record_compaction_failure(now_ms);
        eprintln!(
            "[rspreadsheet-server] WAL compaction failed for room {:?} (failure #{}, backing off {} ms): {err}",
            guard.room_id, guard.compaction_consecutive_failures, backoff_ms
        );
        return Err(err.into());
    }
    guard.replica.compact_oplog();
    guard.wal_is_clean_snapshot = true;
    guard.record_compaction_success();
    Ok(())
}

/// Typed rejection categories when processing an `OP_DELTA` frame.
#[derive(Debug)]
pub enum OpDeltaReject {
    /// Session was already removed.
    SessionGone,
    /// Authenticated session only holds `RoomRole::ReadOnly` (`FORBIDDEN_WRITE = 2004`).
    ForbiddenWrite,
    /// Invalid `RSOP v1` payload or unacceptable HLC clock drift (`MALFORMED_FRAME = 1002`).
    MalformedDelta(String),
    /// Outbound `ACK_CHECKPOINT` exceeded `max_frame_bytes` (`FRAME_TOO_LARGE = 1003`).
    FrameTooLarge(String),
    /// WAL or data directory quota/disk error (`SERVER_BUSY = 3002` / `INTERNAL_ERROR = 5000`).
    Storage(StorageError),
}

struct RoomRegistry {
    rooms: HashMap<String, RoomHandle>,
    reserved_openings: usize,
}

struct OpeningSlotReservation<'a> {
    registry: &'a StdMutex<RoomRegistry>,
    active: bool,
}

impl<'a> OpeningSlotReservation<'a> {
    fn disarm(&mut self) {
        self.active = false;
    }
}

impl Drop for OpeningSlotReservation<'_> {
    fn drop(&mut self) {
        if self.active {
            let mut reg = match self.registry.lock() {
                Ok(g) => g,
                Err(p) => p.into_inner(),
            };
            reg.reserved_openings = reg.reserved_openings.saturating_sub(1);
        }
    }
}

/// Thread-safe registry managing active collaboration rooms without holding global locks across I/O.
pub struct RoomManager {
    config: RoomManagerConfig,
    registry: StdMutex<RoomRegistry>,
    loading_locks: StdMutex<HashMap<String, Arc<Mutex<()>>>>,
}

impl std::fmt::Debug for RoomManager {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let count = self.room_count();
        f.debug_struct("RoomManager")
            .field("data_dir", &self.config.data_dir)
            .field("auto_create_rooms", &self.config.auto_create_rooms)
            .field("active_rooms", &count)
            .finish()
    }
}

impl RoomManager {
    fn validate_config(config: &RoomManagerConfig) -> Result<(), ServerError> {
        if config.max_rooms == 0 {
            return Err(ServerError::InvalidConfig(
                "max_rooms must be >= 1".to_string(),
            ));
        }
        if config.max_peers_per_room == 0 {
            return Err(ServerError::InvalidConfig(
                "max_peers_per_room must be >= 1".to_string(),
            ));
        }
        if config.max_frame_bytes == 0 || config.max_frame_bytes > MAX_RSWS_FRAME_BYTES {
            return Err(ServerError::InvalidConfig(format!(
                "max_frame_bytes must be in 1..={MAX_RSWS_FRAME_BYTES}, got {}",
                config.max_frame_bytes
            )));
        }
        if let Some(ref fixed) = config.fixed_room {
            validate_room_id(&fixed.room_id)?;
        }
        crate::validate_timezone_offset_minutes(config.room_timezone_offset_minutes)?;
        Ok(())
    }

    /// Initializes a [`RoomManager`] synchronously, creating `data_dir` and loading `fixed_room` if configured.
    pub fn new(config: RoomManagerConfig) -> Result<Self, ServerError> {
        Self::validate_config(&config)?;
        fs::create_dir_all(&config.data_dir)?;

        let mut initial_map = HashMap::new();
        if let Some(ref fixed) = config.fixed_room {
            let now_ms = unix_now_ms();
            let state = RoomState::open_or_recover(RoomOpenParams {
                room_id: fixed.room_id.clone(),
                data_dir: config.data_dir.clone(),
                xlsx_path: fixed.xlsx_path.clone(),
                initial_wb: fixed.initial_workbook.clone(),
                initial_formulas: fixed.initial_formulas.clone(),
                max_peers: config.max_peers_per_room,
                max_frame_bytes: config.max_frame_bytes,
                storage_limits: config.storage_limits,
                auto_compact_oplog_threshold: config.auto_compact_oplog_threshold,
                auto_compact_wal_bytes: config.auto_compact_wal_bytes,
                room_timezone_offset_minutes: config.room_timezone_offset_minutes,
                fixed_target_xlsx: true,
                create_if_missing: true,
                now_ms,
            })?;
            initial_map.insert(fixed.room_id.clone(), RoomHandle::from_state(state));
        }

        Ok(Self {
            config,
            registry: StdMutex::new(RoomRegistry {
                rooms: initial_map,
                reserved_openings: 0,
            }),
            loading_locks: StdMutex::new(HashMap::new()),
        })
    }

    /// Initializes a [`RoomManager`] asynchronously, running initial `.xlsx` / `.rswal` recovery
    /// on Tokio's `spawn_blocking` pool so async worker threads are never blocked.
    pub async fn new_async(config: RoomManagerConfig) -> Result<Self, ServerError> {
        Self::validate_config(&config)?;
        let data_dir = config.data_dir.clone();
        tokio::task::spawn_blocking(move || fs::create_dir_all(&data_dir))
            .await
            .map_err(|e| {
                ServerError::Io(std::io::Error::other(format!(
                    "blocking create_dir_all task aborted: {e}"
                )))
            })??;

        let mut initial_map = HashMap::new();
        if let Some(ref fixed) = config.fixed_room {
            let params = RoomOpenParams {
                room_id: fixed.room_id.clone(),
                data_dir: config.data_dir.clone(),
                xlsx_path: fixed.xlsx_path.clone(),
                initial_wb: fixed.initial_workbook.clone(),
                initial_formulas: fixed.initial_formulas.clone(),
                max_peers: config.max_peers_per_room,
                max_frame_bytes: config.max_frame_bytes,
                storage_limits: config.storage_limits,
                auto_compact_oplog_threshold: config.auto_compact_oplog_threshold,
                auto_compact_wal_bytes: config.auto_compact_wal_bytes,
                room_timezone_offset_minutes: config.room_timezone_offset_minutes,
                fixed_target_xlsx: true,
                create_if_missing: true,
                now_ms: unix_now_ms(),
            };
            let room_id = fixed.room_id.clone();
            let state = tokio::task::spawn_blocking(move || RoomState::open_or_recover(params))
                .await
                .map_err(|e| {
                    ServerError::Io(std::io::Error::other(format!(
                        "blocking fixed room recovery task aborted: {e}"
                    )))
                })??;
            initial_map.insert(room_id, RoomHandle::from_state(state));
        }

        Ok(Self {
            config,
            registry: StdMutex::new(RoomRegistry {
                rooms: initial_map,
                reserved_openings: 0,
            }),
            loading_locks: StdMutex::new(HashMap::new()),
        })
    }

    /// Configured durable `--data-dir` path.
    #[inline]
    pub fn data_dir(&self) -> &Path {
        &self.config.data_dir
    }

    /// Configured fixed target `.xlsx` path, if running in single-workbook / fixed-room mode.
    #[inline]
    pub fn fixed_xlsx_path(&self) -> Option<&Path> {
        self.config
            .fixed_room
            .as_ref()
            .map(|f| f.xlsx_path.as_path())
    }

    /// Number of rooms currently loaded in memory (O(1), never blocked by room disk I/O).
    pub fn room_count(&self) -> usize {
        match self.registry.lock() {
            Ok(g) => g.rooms.len(),
            Err(p) => p.into_inner().rooms.len(),
        }
    }

    /// Maximum configured `RSWS v1` frame byte size (`<= 16 MiB`).
    #[inline]
    pub const fn max_frame_bytes(&self) -> usize {
        self.config.max_frame_bytes
    }

    fn fast_get_loaded(&self, room_id: &str) -> Option<RoomHandle> {
        let guard = match self.registry.lock() {
            Ok(g) => g,
            Err(p) => p.into_inner(),
        };
        guard
            .rooms
            .get(room_id)
            .filter(|h| !h.is_evicted())
            .cloned()
    }

    fn acquire_per_room_loading_mutex(&self, room_id: &str) -> Arc<Mutex<()>> {
        let mut map = match self.loading_locks.lock() {
            Ok(g) => g,
            Err(p) => p.into_inner(),
        };
        // Opportunistically prune idle per-room locks (`strong_count == 1` means nobody holds/waits on it).
        if map.len() > self.config.max_rooms.saturating_mul(2).max(64) {
            map.retain(|_, arc| Arc::strong_count(arc) > 1);
        }
        Arc::clone(
            map.entry(room_id.to_owned())
                .or_insert_with(|| Arc::new(Mutex::new(()))),
        )
    }

    fn try_reserve_slot(&self) -> Option<OpeningSlotReservation<'_>> {
        let mut reg = match self.registry.lock() {
            Ok(g) => g,
            Err(p) => p.into_inner(),
        };
        if reg.rooms.len().saturating_add(reg.reserved_openings) < self.config.max_rooms {
            reg.reserved_openings += 1;
            Some(OpeningSlotReservation {
                registry: &self.registry,
                active: true,
            })
        } else {
            None
        }
    }

    /// Evicts one idle (`0` active peers), non-fixed room after persisting any dirty workbook state
    /// to `.xlsx` and closing its `.rswal` handle, atomically converting its freed capacity slot
    /// into an [`OpeningSlotReservation`].
    async fn try_evict_idle_room_for_slot(
        &self,
        exclude_room_id: &str,
    ) -> Result<Option<OpeningSlotReservation<'_>>, ServerError> {
        let fixed_id = self
            .config
            .fixed_room
            .as_ref()
            .map(|f| f.room_id.as_str());

        let candidates: Vec<RoomHandle> = {
            let reg = match self.registry.lock() {
                Ok(g) => g,
                Err(p) => p.into_inner(),
            };
            reg.rooms
                .values()
                .filter(|h| {
                    h.room_id() != exclude_room_id
                        && Some(h.room_id()) != fixed_id
                        && h.approx_active_peers() == 0
                        && !h.is_evicted()
                })
                .cloned()
                .collect()
        };

        if candidates.is_empty() {
            return Ok(None);
        }

        // Order idle candidates by oldest `last_activity_ms` first (LRU eviction).
        let mut timed_candidates: Vec<(u64, RoomHandle)> = Vec::with_capacity(candidates.len());
        for cand in candidates {
            if let Ok(g) = cand.inner.try_lock() {
                if cand.lock_peers().live_peers.is_empty() && !g.evicted {
                    timed_candidates.push((cand.last_activity_ms.load(Ordering::Acquire), cand.clone()));
                }
            }
        }
        timed_candidates.sort_by_key(|(ts, _)| *ts);

        for (_, cand) in timed_candidates {
            let _save_guard = cand.save_mutex.lock().await;
            let mut state_guard = cand.inner.lock().await;
            if !cand.lock_peers().live_peers.is_empty() || state_guard.evicted {
                continue;
            }

            // 1. Checkpoint `.rswal` into a self-contained `CompactedSnapshot` (`RSSN v2`) BEFORE
            //    overwriting `.xlsx` or closing the room. Never swallow compaction
            //    failures (such as `max_wal_file_bytes` / `max_data_dir_bytes` quota rejection):
            //    if compaction fails, refuse to evict so disk state is never left half-written!
            let needs_save = state_guard.dirty_since_save;
            let needs_compact = (needs_save || state_guard.replica.oplog_len() > 0)
                && !state_guard.wal_is_clean_snapshot;
            if needs_compact
                && compact_room_state_locked(&mut state_guard, unix_now_ms())
                    .await
                    .is_err()
            {
                continue;
            }

            // 2. Persist dirty state to `.xlsx` before evicting from memory so zero edits are lost.
            if needs_save {
                let limits = state_guard.wal_limits().unwrap_or_default();
                let target = state_guard.xlsx_path.clone();
                let data_dir = state_guard.data_dir.clone();
                let room_id = state_guard.room_id.clone();
                let wal_is_clean = state_guard.wal_is_clean_snapshot;
                let checkpoint_draft = if wal_is_clean {
                    None
                } else {
                    RoomCheckpointDraft::capture(
                        &state_guard.room_id,
                        &state_guard.data_dir,
                        &state_guard.wb,
                        &state_guard.replica,
                    )
                    .ok()
                };
                let (export_wb, formula_src) = state_guard.build_export_workbook();
                let xf0_override = state_guard.replica.default_style().cloned();
                let save_res = tokio::task::spawn_blocking(move || {
                    let res = atomic_save_xlsx_for_room(
                        &target,
                        Some(&data_dir),
                        &export_wb,
                        &formula_src,
                        xf0_override.as_ref(),
                        &limits,
                        checkpoint_draft,
                    );
                    if res.is_ok() && wal_is_clean {
                        remove_room_checkpoint_if_exists(&data_dir, &room_id);
                    }
                    res
                })
                .await
                .map_err(|e| {
                    ServerError::Io(std::io::Error::other(format!(
                        "blocking eviction .xlsx save aborted: {e}"
                    )))
                })?;
                if let Err(save_err) = save_res {
                    eprintln!(
                        "[rspreadsheet-server] Failed to save .xlsx during idle eviction for room {:?}: {save_err}",
                        state_guard.room_id
                    );
                    // Never evict a dirty room whose `.xlsx` save failed!
                    continue;
                }
                state_guard.dirty_since_save = false;
            }

            // Flush and close WAL handle cleanly on the blocking thread pool.
            if let Some(mut wal) = state_guard.wal.take() {
                let close_res = tokio::task::spawn_blocking(move || {
                    let res = wal.close();
                    (wal, res)
                })
                .await
                .map_err(|e| {
                    ServerError::Io(std::io::Error::other(format!(
                        "blocking eviction WAL close aborted: {e}"
                    )))
                })?;
                if close_res.1.is_err() {
                    state_guard.wal = Some(close_res.0);
                    continue;
                }
            }

            state_guard.evicted = true;

            // Atomically mark `evicted_flag`, verify the registry still holds THIS exact
            // `RoomHandle` (`Arc::ptr_eq`), remove it, and claim its freed slot under one lock.
            let mut reg = match self.registry.lock() {
                Ok(g) => g,
                Err(p) => p.into_inner(),
            };
            cand.evicted_flag.store(true, Ordering::Release);
            let is_same_handle = reg
                .rooms
                .get(cand.room_id())
                .is_some_and(|existing| Arc::ptr_eq(&existing.inner, &cand.inner));
            if is_same_handle {
                reg.rooms.remove(cand.room_id());
                reg.reserved_openings += 1;
                return Ok(Some(OpeningSlotReservation {
                    registry: &self.registry,
                    active: true,
                }));
            }
        }

        Ok(None)
    }

    /// Asynchronously looks up an existing room (already in RAM or persisted on disk as `.rswal` /
    /// `.xlsx`) WITHOUT creating brand-new empty rooms (safe for HTTP `GET` & `ReadOnly`).
    pub async fn open_existing_room(&self, room_id: &str) -> Result<RoomHandle, ServerError> {
        self.open_room_async(room_id, false).await
    }

    /// Asynchronously opens an existing room or creates a new room when `auto_create_rooms` is
    /// enabled (`ReadWrite` collaboration sessions).
    pub async fn open_or_create_room(&self, room_id: &str) -> Result<RoomHandle, ServerError> {
        self.open_room_async(room_id, true).await
    }

    async fn open_room_async(
        &self,
        room_id: &str,
        create_if_missing: bool,
    ) -> Result<RoomHandle, ServerError> {
        validate_room_id(room_id)?;

        if let Some(existing) = self.fast_get_loaded(room_id) {
            return Ok(existing);
        }

        let is_fixed_room = self
            .config
            .fixed_room
            .as_ref()
            .is_some_and(|f| f.room_id == room_id);
        if self.config.fixed_room.is_some() && !is_fixed_room && !self.config.auto_create_rooms {
            return Err(ServerError::RoomNotFound(room_id.to_owned()));
        }

        let per_room_lock = self.acquire_per_room_loading_mutex(room_id);
        let _room_load_guard = per_room_lock.lock().await;

        if let Some(existing) = self.fast_get_loaded(room_id) {
            return Ok(existing);
        }

        let (_, default_xlsx_path) = room_storage_paths(&self.config.data_dir, room_id)?;
        let target_xlsx_path = match &self.config.fixed_room {
            Some(fixed) if fixed.room_id == room_id => fixed.xlsx_path.clone(),
            _ => default_xlsx_path,
        };

        let effective_create = if is_fixed_room {
            true
        } else {
            create_if_missing && self.config.auto_create_rooms
        };

        // Pre-verify existence on blocking pool BEFORE evicting any idle room so a 404 probe by
        // a ReadOnly viewer never needlessly evicts a legitimate cached room!
        if !effective_create {
            let wal_check = self.config.data_dir.join(format!("{room_id}.rswal"));
            let xlsx_check = target_xlsx_path.clone();
            let exists =
                tokio::task::spawn_blocking(move || wal_check.exists() || xlsx_check.exists())
                    .await
                    .map_err(|e| {
                        ServerError::Io(std::io::Error::other(format!(
                            "blocking room existence check aborted: {e}"
                        )))
                    })?;
            if !exists {
                return Err(ServerError::RoomNotFound(room_id.to_owned()));
            }
        }

        let mut reservation = match self.try_reserve_slot() {
            Some(r) => r,
            None => match self.try_evict_idle_room_for_slot(room_id).await? {
                Some(r) => r,
                None => {
                    return Err(ServerError::CapacityExceeded(format!(
                        "maximum active room count ({}) exceeded",
                        self.config.max_rooms
                    )));
                }
            },
        };

        let params = RoomOpenParams {
            room_id: room_id.to_owned(),
            data_dir: self.config.data_dir.clone(),
            xlsx_path: target_xlsx_path,
            initial_wb: None,
            initial_formulas: Vec::new(),
            max_peers: self.config.max_peers_per_room,
            max_frame_bytes: self.config.max_frame_bytes,
            storage_limits: self.config.storage_limits,
            auto_compact_oplog_threshold: self.config.auto_compact_oplog_threshold,
            auto_compact_wal_bytes: self.config.auto_compact_wal_bytes,
            room_timezone_offset_minutes: self.config.room_timezone_offset_minutes,
            fixed_target_xlsx: is_fixed_room,
            create_if_missing: effective_create,
            now_ms: unix_now_ms(),
        };

        let state = tokio::task::spawn_blocking(move || RoomState::open_or_recover(params))
            .await
            .map_err(|e| {
                ServerError::Io(std::io::Error::other(format!(
                    "blocking room open/recovery task aborted: {e}"
                )))
            })??;

        let handle = RoomHandle::from_state(state);
        {
            let mut reg = match self.registry.lock() {
                Ok(g) => g,
                Err(p) => p.into_inner(),
            };
            reg.reserved_openings = reg.reserved_openings.saturating_sub(1);
            reservation.disarm();
            if let Some(already) = reg.rooms.get(room_id).filter(|h| !h.is_evicted()) {
                return Ok(already.clone());
            }
            reg.rooms.insert(room_id.to_owned(), handle.clone());
        }
        Ok(handle)
    }

    /// Synchronous room lookup/open helper (never holds the registry lock across disk I/O).
    pub fn get_or_open_room(&self, room_id: &str) -> Result<RoomHandle, ServerError> {
        validate_room_id(room_id)?;

        if let Some(existing) = self.fast_get_loaded(room_id) {
            return Ok(existing);
        }

        let (wal_path, default_xlsx_path) = room_storage_paths(&self.config.data_dir, room_id)?;
        let is_fixed_room = self
            .config
            .fixed_room
            .as_ref()
            .is_some_and(|f| f.room_id == room_id);
        let xlsx_path = match &self.config.fixed_room {
            Some(fixed) if fixed.room_id == room_id => fixed.xlsx_path.clone(),
            _ => default_xlsx_path,
        };
        let exists_on_disk = wal_path.exists() || xlsx_path.exists();
        let allowed_by_policy = if self.config.fixed_room.is_some() {
            is_fixed_room || self.config.auto_create_rooms
        } else {
            self.config.auto_create_rooms || exists_on_disk
        };

        if !allowed_by_policy {
            return Err(ServerError::RoomNotFound(room_id.to_owned()));
        }

        let mut reservation = self.try_reserve_slot().ok_or_else(|| {
            ServerError::CapacityExceeded(format!(
                "maximum active room count ({}) exceeded",
                self.config.max_rooms
            ))
        })?;

        let state = RoomState::open_or_recover(RoomOpenParams {
            room_id: room_id.to_owned(),
            data_dir: self.config.data_dir.clone(),
            xlsx_path,
            initial_wb: None,
            initial_formulas: Vec::new(),
            max_peers: self.config.max_peers_per_room,
            max_frame_bytes: self.config.max_frame_bytes,
            storage_limits: self.config.storage_limits,
            auto_compact_oplog_threshold: self.config.auto_compact_oplog_threshold,
            auto_compact_wal_bytes: self.config.auto_compact_wal_bytes,
            room_timezone_offset_minutes: self.config.room_timezone_offset_minutes,
            fixed_target_xlsx: is_fixed_room,
            create_if_missing: is_fixed_room || self.config.auto_create_rooms,
            now_ms: unix_now_ms(),
        })?;

        let handle = RoomHandle::from_state(state);
        let mut reg = match self.registry.lock() {
            Ok(g) => g,
            Err(p) => p.into_inner(),
        };
        reg.reserved_openings = reg.reserved_openings.saturating_sub(1);
        reservation.disarm();
        if let Some(existing) = reg.rooms.get(room_id).filter(|h| !h.is_evicted()) {
            // Another concurrent caller opened it first; return the winner.
            return Ok(existing.clone());
        }
        reg.rooms.insert(room_id.to_owned(), handle.clone());
        Ok(handle)
    }

    /// Snapshot list of all loaded [`RoomHandle`]s (clones `Arc` handles under short leaf lock).
    pub fn list_handles(&self) -> Vec<RoomHandle> {
        let guard = match self.registry.lock() {
            Ok(g) => g,
            Err(p) => p.into_inner(),
        };
        guard
            .rooms
            .values()
            .filter(|h| !h.is_evicted())
            .cloned()
            .collect()
    }

    /// Flushes WALs and atomically saves `.xlsx` files across all active rooms.
    pub async fn flush_and_save_all(
        &self,
        force: bool,
    ) -> Result<Vec<AtomicSaveReport>, ServerError> {
        let handles = self.list_handles();
        let mut reports = Vec::new();
        let mut first_err: Option<ServerError> = None;
        for handle in handles {
            match handle.flush_and_save_xlsx(force).await {
                Ok(Some(rep)) => reports.push(rep),
                Ok(None) => {}
                Err(err) => {
                    if first_err.is_none() {
                        first_err = Some(err);
                    }
                }
            }
        }
        if let Some(err) = first_err {
            return Err(err);
        }
        Ok(reports)
    }

    /// Runs automatic `.rswal` / CRDT op-log compaction on any room exceeding configured thresholds.
    pub async fn auto_compact_all_if_needed(&self, now_ms: u64) -> usize {
        let handles = self.list_handles();
        let mut compacted_count = 0usize;
        for handle in handles {
            if matches!(handle.compact_if_needed(now_ms).await, Ok(true)) {
                compacted_count += 1;
            }
        }
        compacted_count
    }

    /// Closes all active `.rswal` WAL file handles after final shutdown persistence so the host OS
    /// immediately releases exclusive file locks on `data_dir`.
    pub async fn close_all_wals(&self) {
        let handles = self.list_handles();
        for handle in handles {
            let _ = handle.close_wal().await;
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    struct TestTempDir(PathBuf);

    impl TestTempDir {
        fn new(name: &str) -> Self {
            let dir = std::env::temp_dir().join(format!(
                "rspreadsheet-room-{name}-{}-{}",
                std::process::id(),
                unix_now_ms()
            ));
            let _ = fs::remove_dir_all(&dir);
            if let Err(e) = fs::create_dir_all(&dir) {
                panic!("failed to create temp test dir {:?}: {e}", dir);
            }
            Self(dir)
        }
    }

    impl std::ops::Deref for TestTempDir {
        type Target = PathBuf;
        fn deref(&self) -> &Self::Target {
            &self.0
        }
    }

    impl Drop for TestTempDir {
        fn drop(&mut self) {
            for attempt in 0..16u32 {
                match fs::remove_dir_all(&self.0) {
                    Ok(()) => return,
                    Err(e) if e.kind() == std::io::ErrorKind::NotFound => return,
                    Err(_) if attempt < 15 => {
                        std::thread::yield_now();
                        std::thread::sleep(std::time::Duration::from_millis(
                            (15 * u64::from(attempt + 1)).min(100),
                        ));
                    }
                    Err(e) => {
                        eprintln!("[room::tests] failed to remove {:?}: {e}", self.0);
                        return;
                    }
                }
            }
        }
    }

    #[test]
    fn cell_style_sidecar_roundtrips_all_fields_and_rejects_corrupt_bytes() {
        let custom = CellStyle {
            font_family: Some("Times New Roman".to_string()),
            font_size_pt: 12.5,
            bold: true,
            italic: true,
            underline: UnderlineStyle::DoubleAccounting,
            strike: true,
            fg_argb: Some(0xFF1F_4E79),
            bg_argb: Some(0xFFFF_F2CC),
            borders: CellBorders {
                top: BorderEdge::new(BorderStyle::Thin, Some(0xFF00_0000)),
                right: BorderEdge::new(BorderStyle::Medium, Some(0xFF11_2233)),
                bottom: BorderEdge::new(BorderStyle::Double, None),
                left: BorderEdge::new(BorderStyle::SlantDashDot, Some(0xFFAA_BBCC)),
            },
            h_align: HorizontalAlign::Center,
            v_align: VerticalAlign::Bottom,
            wrap_text: true,
            indent: 3,
            num_fmt_id: 164,
            num_fmt_code: Some("#,##0.00 \"₫\"".to_string()),
            checkbox: true,
            protection: Some(rspreadsheet_model::CellProtection {
                locked: false,
                hidden: true,
            }),
        };
        let encoded = encode_cell_style_sidecar(&custom);
        assert_eq!(decode_cell_style_sidecar(&encoded), Some(custom));

        let def_encoded = encode_cell_style_sidecar(&CellStyle::default());
        assert_eq!(
            decode_cell_style_sidecar(&def_encoded),
            Some(CellStyle::default())
        );

        assert_eq!(decode_cell_style_sidecar(b"BAD!"), None);
        assert_eq!(
            decode_cell_style_sidecar(&encoded[..encoded.len() - 1]),
            None
        );
        let mut extra = encoded;
        extra.push(0);
        assert_eq!(decode_cell_style_sidecar(&extra), None);
    }

    #[test]
    fn roundtrip_meta_xf0_style_id_extract_and_update_preserves_other_elements() {
        let raw = br#"<roundtripMeta origWbPath="xl/workbook.xml" xf0StyleId="1"><wsTab modelId="0" xmlSheetId="1" relId="rId1" relTarget="worksheets/sheet1.xml" zipPath="xl/worksheets/sheet1.xml"/><cellMeta s="0" r="1" c="1" vm="2"/></roundtripMeta>"#;
        assert_eq!(extract_roundtrip_meta_xf0_style_id(raw), Some(StyleId(1)));

        let mut store = UnknownPartsStore::default();
        store
            .raw_zip_entries
            .insert(ROUNDTRIP_META_SIDECAR_PATH.to_owned(), Arc::from(raw.as_slice()));
        update_roundtrip_meta_xf0_style_id(&mut store, StyleId(42));
        let updated = store
            .raw_zip_entries
            .get(ROUNDTRIP_META_SIDECAR_PATH)
            .map(|b| std::str::from_utf8(b).unwrap_or(""))
            .unwrap_or("");
        assert_eq!(
            extract_roundtrip_meta_xf0_style_id(updated.as_bytes()),
            Some(StyleId(42))
        );
        assert!(updated.contains("origWbPath=\"xl/workbook.xml\""));
        assert!(updated.contains("<wsTab modelId=\"0\""));
        assert!(updated.contains("<cellMeta s=\"0\" r=\"1\" c=\"1\" vm=\"2\"/>"));
    }

    #[test]
    fn restore_xf0_style_resets_stale_id_to_zero_on_corrupt_sidecar_or_style_table_cap() {
        let stale_meta = br#"<roundtripMeta origWbPath="xl/workbook.xml" xf0StyleId="7"><wsTab modelId="0" xmlSheetId="1" relId="rId1" relTarget="worksheets/sheet1.xml" zipPath="xl/worksheets/sheet1.xml"/><cellMeta s="0" r="1" c="1" vm="2"/></roundtripMeta>"#;

        // Case 1: Corrupted `server_xf0_style.bin` resets stale `xf0StyleId="7"` to `0`
        let mut corrupt_wb = Workbook::empty();
        corrupt_wb
            .unknown_parts
            .raw_zip_entries
            .insert(ROUNDTRIP_META_SIDECAR_PATH.to_owned(), Arc::from(stale_meta.as_slice()));
        corrupt_wb.unknown_parts.raw_zip_entries.insert(
            SERVER_XF0_STYLE_SIDECAR_PATH.to_owned(),
            Arc::from(b"RSXF\x01corrupt".as_slice()),
        );
        restore_xf0_style_in_export_workbook(&mut corrupt_wb);

        let after_corrupt = corrupt_wb
            .unknown_parts
            .raw_zip_entries
            .get(ROUNDTRIP_META_SIDECAR_PATH)
            .map(|b| std::str::from_utf8(b).unwrap_or(""))
            .unwrap_or("");
        assert_eq!(
            extract_roundtrip_meta_xf0_style_id(after_corrupt.as_bytes()),
            Some(StyleId::DEFAULT)
        );
        assert!(after_corrupt.contains("<wsTab modelId=\"0\""));
        assert!(after_corrupt.contains("<cellMeta s=\"0\" r=\"1\" c=\"1\" vm=\"2\"/>"));

        // Case 2: Style table saturated at `65,536` (`StyleTable::MAX_CAPACITY`) resets stale `xf0StyleId` to `0` without panicking
        let mut capped_wb = Workbook::empty();
        for idx in 1..(rspreadsheet_model::StyleTable::MAX_CAPACITY as u32) {
            let s = CellStyle {
                fg_argb: Some(0xFF00_0000 | idx),
                ..CellStyle::default()
            };
            assert!(capped_wb.styles.try_intern(s).is_ok());
        }
        assert_eq!(
            capped_wb.styles.len(),
            rspreadsheet_model::StyleTable::MAX_CAPACITY
        );

        let uninterned_xf0 = CellStyle {
            font_family: Some("Times New Roman".to_string()),
            font_size_pt: 13.0,
            ..CellStyle::default()
        };
        assert!(capped_wb.styles.lookup(&uninterned_xf0).is_none());

        capped_wb
            .unknown_parts
            .raw_zip_entries
            .insert(ROUNDTRIP_META_SIDECAR_PATH.to_owned(), Arc::from(stale_meta.as_slice()));
        capped_wb.unknown_parts.raw_zip_entries.insert(
            SERVER_XF0_STYLE_SIDECAR_PATH.to_owned(),
            Arc::from(encode_cell_style_sidecar(&uninterned_xf0)),
        );
        restore_xf0_style_in_export_workbook(&mut capped_wb);

        let after_cap = capped_wb
            .unknown_parts
            .raw_zip_entries
            .get(ROUNDTRIP_META_SIDECAR_PATH)
            .map(|b| std::str::from_utf8(b).unwrap_or(""))
            .unwrap_or("");
        assert_eq!(
            extract_roundtrip_meta_xf0_style_id(after_cap.as_bytes()),
            Some(StyleId::DEFAULT)
        );
        assert!(after_cap.contains("<wsTab modelId=\"0\""));
        assert!(after_cap.contains("<cellMeta s=\"0\" r=\"1\" c=\"1\" vm=\"2\"/>"));
    }

    #[test]
    fn dyn_array_coords_sidecar_roundtrips_and_rejects_corrupt_bytes() {
        let coords = vec![
            CellCoord::new(SheetId(0), RowId::new(0, 4), ColId::new(0, 3)),
            CellCoord::new(SheetId(1), RowId::new(7, 99), ColId::new(2, 11)),
        ];
        let encoded = encode_dyn_array_coords_sidecar(&coords);
        assert_eq!(decode_dyn_array_coords_sidecar(&encoded), Some(coords));
        assert_eq!(decode_dyn_array_coords_sidecar(b"RSDA\x01\x01\x00\x00\x00"), None);
    }

    #[test]
    fn excel365_dynamic_array_formula_detector_matches_da_and_excludes_at_or_literals() {
        for da in [
            "=_xlfn._xlws.FILTER(A2:A3,A2:A3>50)",
            "=FILTER(A2:A4, A2:A4>50)",
            "=UNIQUE(A2:A4)",
            "=_xlfn.UNIQUE(A2:A4)",
            "=SORT(UNIQUE(A2:A10))",
            "=SORTBY(A2:B10, B2:B10, -1)",
            "=SEQUENCE(5, 1)",
            "=RANDARRAY(3, 2)",
            "=VSTACK(A1:A3, B1:B3)",
            "=HSTACK(A1:A3, B1:B3)",
            "=TOCOL(A1:C3)",
            "=TOROW(A1:C3)",
            "=WRAPROWS(A1:A6, 2)",
            "=WRAPCOLS(A1:A6, 2)",
            "=TAKE(A1:A5, 2)",
            "=DROP(A1:A5, 1)",
            "=CHOOSEROWS(A1:B5, 1, 3)",
            "=CHOOSECOLS(A1:D5, 2, 4)",
            "=EXPAND(A1:A2, 4, 2, 0)",
            "=TEXTSPLIT(A1, \",\")",
            "=GROUPBY(A1:A5, B1:B5, SUM)",
            "=PIVOTBY(A1:A5, B1:B5, C1:C5, SUM)",
            "=XLOOKUP(\"k\", A1:A5, B1:C5)",
            "=REGEXEXTRACT(A1, \"[0-9]+\", 1)",
            "=ANCHORARRAY(C4)",
            "=_xlfn.MODE.MULT(A1:A10)",
            "=SUM(C4#)",
            "=INDEX(A1:B5, 1, 0)#",
        ] {
            assert!(
                is_excel365_dynamic_array_formula(da),
                "expected dynamic array formula: {da}"
            );
        }

        for non_da in [
            "",
            "=",
            "=SUM(A2:A4)",
            "=AVERAGE(A2:A3)",
            "=@FILTER(A2:A3,A2:A3>50)",
            "=@UNIQUE(A2:A4)",
            "=(@FILTER(A2:A3,A2:A3>50))",
            "=_xlfn.SINGLE(FILTER(A2:A3,A2:A3>50))",
            "=SUM(@FILTER(A2:A3,A2:A3>50))",
            "=IFERROR(A1/B1, \"#DIV/0!\")",
            "=IF(A1=0, #N/A, A1)",
            "=SUM(Table1[#Data])",
            "=\"UNIQUE(A1:A5)\"",
            "='FILTER'!A1 + 1",
        ] {
            assert!(
                !is_excel365_dynamic_array_formula(non_da),
                "expected non-dynamic-array formula: {non_da}"
            );
        }
    }

    #[tokio::test]
    async fn run_wal_blocking_recovers_wal_after_panic_and_missing_handle() {
        let dir_guard = TestTempDir::new("wal-recover");
        let dir = (*dir_guard).clone();

        let mut state = match RoomState::open_or_recover(RoomOpenParams {
            room_id: "wal-recover".to_owned(),
            data_dir: dir.clone(),
            xlsx_path: dir.join("wal-recover.xlsx"),
            initial_wb: None,
            initial_formulas: Vec::new(),
            max_peers: 8,
            max_frame_bytes: 16 * 1024 * 1024,
            storage_limits: StorageLimits::default(),
            auto_compact_oplog_threshold: 10_000,
            auto_compact_wal_bytes: 64 * 1024 * 1024,
            room_timezone_offset_minutes: 0,
            fixed_target_xlsx: false,
            create_if_missing: true,
            now_ms: 1_700_000_000_000,
        }) {
            Ok(s) => s,
            Err(e) => panic!("open_or_recover failed: {e}"),
        };

        // 1. A panic inside the blocking WAL closure must drop the dirty `WalFile` handle and
        //    reopen via `WalFile::open_or_recover` so any partial torn tail bytes are truncated!
        let wal_path = state.wal_path();
        let before_len = state.wal_current_len();
        let panic_res = state
            .run_wal_blocking(1_700_000_000_100, "test panic", move |_wal| {
                // Simulate partial torn bytes written to the WAL file right before panicking.
                let mut f = match fs::OpenOptions::new().append(true).open(&wal_path) {
                    Ok(f) => f,
                    Err(e) => panic!("failed to open WAL for torn tail test: {e}"),
                };
                if let Err(e) =
                    std::io::Write::write_all(&mut f, &[0xDE, 0xAD, 0xBE, 0xEF, 0x01])
                {
                    panic!("failed to write torn tail bytes: {e}");
                }
                panic!("simulated blocking WAL panic");
            })
            .await;
        assert!(panic_res.is_err());
        assert!(
            state.wal.is_some(),
            "state.wal must be reopened cleanly after a blocking task panic"
        );
        assert_eq!(
            state.wal_current_len(),
            before_len,
            "reopening WAL after panic must truncate torn tail bytes cleanly"
        );

        // 2. Even if `state.wal` were somehow dropped (simulating a JoinError abort), the next
        //    `run_wal_blocking` reopens `.rswal` cleanly and succeeds!
        state.wal = None;
        let ok_res = state
            .run_wal_blocking(1_700_000_000_200, "test reopen", |wal| {
                wal.append_and_sync(WalRecordKind::RsopDelta, b"ping", 1_700_000_000_200)?;
                Ok(())
            })
            .await;
        assert!(ok_res.is_ok(), "reopened WAL should succeed: {ok_res:?}");
        assert!(state.wal.is_some());

        // 3. `PeerHub` allows presence updates to complete immediately even while `RoomHandle::inner` is locked.
        let handle = RoomHandle::from_state(state);
        let p1 = match handle
            .join_peer(RoomRole::ReadWrite, &[], Some("Alice".to_owned()))
            .await
        {
            Ok(p) => p,
            Err(e) => panic!("p1 join failed: {e}"),
        };
        let mut p2 = match handle
            .join_peer(RoomRole::ReadWrite, &[], Some("Bob".to_owned()))
            .await
        {
            Ok(p) => p,
            Err(e) => panic!("p2 join failed: {e}"),
        };
        let _inner_hold = handle.inner.lock().await;
        let mut pres = RswsPeerPresence::new(p1.peer_id, "Alice".to_owned(), p1.color_slot, SheetId(0));
        pres.cursor = Some(rspreadsheet_collab::VisualCellCoord { row: 7, col: 3 });
        handle
            .handle_presence_update(
                p1.peer_id,
                PresenceUpdateFrame {
                    presence: pres,
                    leaving: false,
                },
            )
            .await;
        let got_frame = p2.outbound_rx.try_recv();
        assert!(
            got_frame.is_ok(),
            "presence broadcast must succeed without blocking on RoomHandle::inner"
        );
        drop(_inner_hold);

        // 4. `flush_and_save_xlsx(false)` uses `run_wal_blocking` cleanly even after recovery.
        if let Err(e) = handle.flush_and_save_xlsx(false).await {
            panic!("flush_and_save_xlsx failed: {e}");
        }
        if let Err(e) = handle.close_wal().await {
            panic!("close_wal failed: {e}");
        }
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn dynamic_array_formula_detector_never_panics_on_multibyte_utf8_names() {
        let samples = [
            "中文名称测试",
            "表格区域",
            "Đơn_hàng_nhãn_mác",
            "📊🚀🎯🔥",
            "a中文名称测试",
            "aĐơn_hàng",
            "a📊🚀🎯",
        ];

        for sample in samples {
            let bounds: Vec<usize> = sample
                .char_indices()
                .map(|(i, _)| i)
                .chain(std::iter::once(sample.len()))
                .filter(|&len| len > 0)
                .collect();
            for &end in &bounds {
                let name = &sample[..end];
                assert_eq!(strip_xlfn_xlws_prefixes(name), name);
                assert_eq!(
                    strip_xlfn_xlws_prefixes(&format!("_XlFn._XlWs.{name}")),
                    name
                );
                // Plain-text formula with multi-byte function name -> `is_excel365_dynamic_array_formula`
                // Previously panicked/aborted release server at `s[..6]`!
                assert!(!is_excel365_dynamic_array_formula(&format!("={name}(A1)")));
                assert!(is_excel365_dynamic_array_formula(&format!(
                    "=_xlfn._xlws.FILTER({name}, A1:A5>0)"
                )));
            }
        }
    }

    #[tokio::test]
    async fn wal_closed_state_returns_broken_pipe_recovers_failed_reopen_and_stays_closed_after_shutdown() {
        let dir_guard = TestTempDir::new("wal-closed-reopen");
        let dir = (*dir_guard).clone();

        let mut state = match RoomState::open_or_recover(RoomOpenParams {
            room_id: "wal-reopen".to_owned(),
            data_dir: dir.clone(),
            xlsx_path: dir.join("wal-reopen.xlsx"),
            initial_wb: None,
            initial_formulas: Vec::new(),
            max_peers: 8,
            max_frame_bytes: 16 * 1024 * 1024,
            storage_limits: StorageLimits::default(),
            auto_compact_oplog_threshold: 10_000,
            auto_compact_wal_bytes: 64 * 1024 * 1024,
            room_timezone_offset_minutes: 0,
            fixed_target_xlsx: false,
            create_if_missing: true,
            now_ms: 1_700_000_000_000,
        }) {
            Ok(s) => s,
            Err(e) => panic!("open_or_recover failed: {e}"),
        };

        // 1. Reproduce Windows compaction reopen failure: `state.wal` is `Some(WalFile { file: None })`.
        let wal_ref = match state.wal.as_mut() {
            Some(w) => w,
            None => panic!("expected open WAL"),
        };
        assert!(wal_ref.is_open());
        if let Err(e) = wal_ref.close() {
            panic!("wal.close failed: {e}");
        }
        assert!(!wal_ref.is_open());

        // `flush_and_sync()` MUST return `Err(BrokenPipe)` instead of silent `Ok(())`.
        match wal_ref.flush_and_sync() {
            Err(StorageError::Io { source, .. }) => {
                assert_eq!(source.kind(), std::io::ErrorKind::BrokenPipe);
            }
            other => panic!("expected BrokenPipe on closed WalFile::flush_and_sync, got {other:?}"),
        }

        // 2. `run_wal_blocking` sees `!wal.is_open()`, calls `try_reopen_wal`, and un-wedges the room!
        let healed = state
            .run_wal_blocking(1_700_000_000_100, "test heal", |wal| {
                wal.append_and_sync(WalRecordKind::RsopDelta, b"healed", 1_700_000_000_100)?;
                wal.flush_and_sync()
            })
            .await;
        assert!(healed.is_ok(), "expected room WAL to heal cleanly: {healed:?}");
        assert!(state.wal.as_ref().is_some_and(WalFile::is_open));

        // 3. Verify `allocate_peer_id` retry cap returns `CapacityExceeded` instead of looping forever.
        state.used_peer_ids.insert(42);
        let cap_err = state.allocate_peer_id_with_rng(|buf| {
            *buf = 42u32.to_le_bytes();
            Ok(())
        });
        assert!(
            matches!(cap_err, Err(ServerError::CapacityExceeded(_))),
            "expected CapacityExceeded when RNG collides past retry cap, got {cap_err:?}"
        );

        // 4. After `close_wal()`, `closed == true`: `run_wal_blocking` and `handle_op_delta` MUST
        //    reject and NEVER reopen `.rswal`!
        let wal_path = state.wal_path();
        let handle = RoomHandle::from_state(state);
        let peer = match handle
            .join_peer(RoomRole::ReadWrite, &[], Some("Tester".to_owned()))
            .await
        {
            Ok(p) => p,
            Err(e) => panic!("join_peer failed: {e}"),
        };
        if let Err(e) = handle.close_wal().await {
            panic!("close_wal failed: {e}");
        }

        let op_res = handle
            .handle_op_delta(
                peer.peer_id,
                OpDeltaFrame {
                    delta: Vec::new(),
                    origin_peer_id: None,
                    client_seq: Some(1),
                },
                1_700_000_000_200,
            )
            .await;
        assert!(
            matches!(op_res, Err(OpDeltaReject::SessionGone)),
            "expected SessionGone on closed room handle_op_delta, got {op_res:?}"
        );

        {
            let mut guard = handle.inner.lock().await;
            assert!(guard.closed);
            assert!(guard.wal.is_none());
            let wal_res = guard
                .run_wal_blocking(1_700_000_000_300, "post-close", WalFile::flush_and_sync)
                .await;
            assert!(
                matches!(
                    wal_res,
                    Err(StorageError::Io { ref source, .. })
                        if source.kind() == std::io::ErrorKind::BrokenPipe
                ),
                "expected BrokenPipe on closed room run_wal_blocking, got {wal_res:?}"
            );
            assert!(
                guard.wal.is_none(),
                "closed room must NEVER reopen .rswal"
            );
        }

        // Confirm OS exclusive lock on `.rswal` is actually released!
        let reopen_check =
            WalFile::open_or_recover(&wal_path, StorageLimits::default(), 1_700_000_000_400);
        assert!(
            reopen_check.is_ok(),
            "expected .rswal lock to be released after close_wal: {reopen_check:?}"
        );
        drop(reopen_check);
        let _ = fs::remove_dir_all(&dir);
    }

    #[tokio::test]
    async fn handle_op_delta_rejects_evicted_room_and_eviction_ptr_eq_protects_replaced_handle() {
        let dir_guard = TestTempDir::new("evict-ptr-eq");
        let dir = (*dir_guard).clone();

        let mgr = match RoomManager::new_async(RoomManagerConfig {
            data_dir: dir.clone(),
            auto_create_rooms: true,
            max_rooms: 1,
            ..RoomManagerConfig::default()
        })
        .await
        {
            Ok(m) => m,
            Err(e) => panic!("RoomManager::new_async failed: {e}"),
        };

        let room_a = match mgr.open_or_create_room("room_a").await {
            Ok(r) => r,
            Err(e) => panic!("open room_a failed: {e}"),
        };
        let peer_a = match room_a
            .join_peer(RoomRole::ReadWrite, &[], Some("Alice".to_owned()))
            .await
        {
            Ok(p) => p,
            Err(e) => panic!("join_peer failed: {e}"),
        };
        // Mark evicted without removing peer entry to directly test `handle_op_delta`'s guard.
        {
            let mut g = room_a.inner.lock().await;
            g.evicted = true;
        }
        let op_res = room_a
            .handle_op_delta(
                peer_a.peer_id,
                OpDeltaFrame {
                    delta: Vec::new(),
                    origin_peer_id: None,
                    client_seq: Some(1),
                },
                unix_now_ms(),
            )
            .await;
        assert!(
            matches!(op_res, Err(OpDeltaReject::SessionGone)),
            "handle_op_delta must reject evicted room immediately: {op_res:?}"
        );

        // Restore evicted=false, leave room_a idle, and verify opening room_b evicts room_a cleanly
        // with `evicted_flag` set atomically under registry lock.
        {
            let mut g = room_a.inner.lock().await;
            g.evicted = false;
        }
        room_a.remove_peer(peer_a.peer_id).await;
        let room_b = match mgr.open_or_create_room("room_b").await {
            Ok(r) => r,
            Err(e) => panic!("open room_b failed: {e}"),
        };
        assert!(room_a.is_evicted());
        assert!(!room_b.is_evicted());
        assert_eq!(mgr.room_count(), 1);

        mgr.close_all_wals().await;
        let _ = fs::remove_dir_all(&dir);
    }

    #[tokio::test]
    async fn collab_server_keeps_256mib_decompression_pin_for_streamed_xlsx() {
        use rspreadsheet_xlsx::{OpcWriter, ZipCompression};
        use std::io::Write;

        let dir_guard = TestTempDir::new("server-256mib-pin");
        let dir = (*dir_guard).clone();

        // Build an .xlsx with a 264 MiB Stored streamed worksheet (> 256 MiB server pin,
        // even though desktop/WASM allow up to 1.5 GiB streamed).
        let mut opc = OpcWriter::new();
        opc.add_auto(
            "[Content_Types].xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#,
        )
        .ok();
        opc.add_auto(
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
        )
        .ok();
        opc.add_auto(
            "xl/workbook.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#,
        )
        .ok();
        opc.add_auto(
            "xl/_rels/workbook.xml.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#,
        )
        .ok();
        let mut sheet_w = match opc.begin_stream_entry("xl/worksheets/sheet1.xml", ZipCompression::Stored) {
            Ok(w) => w,
            Err(e) => panic!("begin_stream_entry failed: {e}"),
        };
        let _ = sheet_w.write_all(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><!--"#,
        );
        let pad = vec![b'X'; 1024 * 1024];
        for _ in 0..264 {
            let _ = sheet_w.write_all(&pad);
        }
        let _ = sheet_w.write_all(b"--></worksheet>");
        if let Err(e) = sheet_w.finish() {
            panic!("sheet_w.finish failed: {e}");
        }
        let xlsx_bytes = opc.finish();

        let room_xlsx = dir.join("oversized_stream.xlsx");
        if let Err(e) = fs::write(&room_xlsx, &xlsx_bytes) {
            panic!("failed to write test xlsx: {e}");
        }

        let mgr = match RoomManager::new_async(RoomManagerConfig {
            data_dir: dir.clone(),
            auto_create_rooms: false,
            ..RoomManagerConfig::default()
        })
        .await
        {
            Ok(m) => m,
            Err(e) => panic!("RoomManager::new_async failed: {e}"),
        };

        let open_res = mgr.open_or_create_room("oversized_stream").await;
        match open_res {
            Err(ServerError::Xlsx(rspreadsheet_xlsx::IoError::Zip(
                rspreadsheet_xlsx::OpcError::DecompressionLimitExceeded { limit_bytes, .. },
            ))) => {
                assert_eq!(limit_bytes, DEFAULT_MAX_UNCOMPRESSED_BYTES);
            }
            Ok(_) => panic!("collab server MUST reject >256 MiB streamed xlsx to bound server RAM"),
            Err(other) => panic!("expected DecompressionLimitExceeded(256 MiB), got {other:?}"),
        }

        mgr.close_all_wals().await;
        let _ = fs::remove_dir_all(&dir);
    }

    #[tokio::test]
    async fn server_preserves_unparseable_formulas_validates_ext_links_and_recalcs_ext_cache() {
        let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>"#;
        let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
        let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <externalReferences><externalReference r:id="rId3"/></externalReferences>
</workbook>"#;
        let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>"#;
        let styles = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#;
        let ext_link = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
    <sheetNames><sheetName val="Sheet1"/></sheetNames>
    <sheetDataSet>
      <sheetData sheetId="0">
        <row r="1"><cell r="A1"><v>42</v></cell></row>
      </sheetData>
    </sheetDataSet>
  </externalBook>
</externalLink>"#;
        let ext_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="Catalog.xlsx" TargetMode="External"/>
</Relationships>"#;
        let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row>
    <row r="2"><c r="A2"><f>SUM(Bang1[Gia])</f><v>6</v></c></row>
    <row r="3"><c r="A3"><f>[1]Sheet1!A1+B3</f><v>52</v></c><c r="B3"><v>10</v></c></row>
  </sheetData>
</worksheet>"#;

        let mut opc = rspreadsheet_xlsx::OpcWriter::with_deflate_level(1);
        for (p, x) in [
            ("[Content_Types].xml", ct),
            ("_rels/.rels", root_rels),
            ("xl/workbook.xml", wb_xml),
            ("xl/_rels/workbook.xml.rels", wb_rels),
            ("xl/styles.xml", styles),
            ("xl/worksheets/sheet1.xml", sheet1),
            ("xl/externalLinks/externalLink1.xml", ext_link),
            ("xl/externalLinks/_rels/externalLink1.xml.rels", ext_rels),
        ] {
            if let Err(e) = opc.add_auto(p, x.as_bytes()) {
                panic!("opc.add_auto({p}) failed: {e}");
            }
        }
        let xlsx_bytes = opc.finish();

        let dir_guard = TestTempDir::new("srv-r2");
        let dir = (*dir_guard).clone();
        if let Err(e) = fs::write(dir.join("room_r2.xlsx"), &xlsx_bytes) {
            panic!("write room_r2.xlsx failed: {e}");
        }

        let mgr = match RoomManager::new_async(RoomManagerConfig {
            data_dir: dir.clone(),
            auto_create_rooms: false,
            ..RoomManagerConfig::default()
        })
        .await
        {
            Ok(m) => m,
            Err(e) => panic!("RoomManager::new_async failed: {e}"),
        };
        let room = match mgr.open_or_create_room("room_r2").await {
            Ok(r) => r,
            Err(e) => panic!("open_or_create_room failed: {e}"),
        };

        // 1. Reject invalid external links inside client CRDT deltas BEFORE mutating WAL/RAM
        //    (plain `[9]`, single-quoted hyphenated sheet `'[9]Q1-2026'!Bang[Gia]`, and
        //    non-numeric `'[Book.xlsx]Sheet1'!Bang[Gia]`).
        for bad_formula in [
            "=[9]Sheet1!Q7",
            "=SUM('[9]Q1-2026'!Bang[Gia])",
            "=SUM('[Book.xlsx]Sheet1'!Bang[Gia])",
        ] {
            let bad_op = CrdtOp {
                id: OpId::new(1, 1),
                hlc: Hlc::new(unix_now_ms(), 1, 1),
                payload: OpPayload::SetCellContent {
                    coord: CellCoord::new(SheetId(0), RowId::from_raw(0), ColId::from_raw(0)),
                    content: CellContent {
                        value: CrdtValue::Empty,
                        formula: Some(bad_formula.to_string()),
                        is_cse_array: false,
                    },
                },
            };
            let guard = room.inner.lock().await;
            let sv = match StateVector::decode(&guard.replica.encode_state_vector()) {
                Ok(v) => v,
                Err(e) => panic!("StateVector::decode failed: {e}"),
            };
            let empty_blocked = HashSet::new();
            match validate_client_delta_ops(
                &guard.wb,
                1,
                None,
                &empty_blocked,
                &guard.used_peer_ids,
                &[bad_op],
                &sv,
                guard.replica.current_hlc(),
                unix_now_ms(),
            ) {
                Err(err) => assert!(
                    err.contains("WASM_INVALID_EXTERNAL_LINK"),
                    "unexpected error for {bad_formula}: {err}"
                ),
                Ok(_) => panic!("server must reject invalid external link {bad_formula}"),
            }
        }

        // 2. Apply a real client delta editing constant B3 from 10 -> 20, then export `.xlsx`:
        //    - A3 (`[1]Sheet1!A1+B3`) MUST recalculate live from 52 -> 62 via ExternalLinkCache.
        //    - A2 (`SUM(Bang1[Gia])`) MUST stay verbatim `<f>SUM(Bang1[Gia])</f>` with `<v>6</v>`.
        let (b3_coord, delta_bytes) = {
            let guard = room.inner.lock().await;
            let Some(sh) = guard.wb.sheets.first() else {
                panic!("missing Sheet1");
            };
            let Some((r2, c1)) = sh.cell_ids_at(2, 1) else {
                panic!("missing B3 cell ids");
            };
            let coord = CellCoord::new(sh.id, r2, c1);
            let op = CrdtOp {
                id: OpId::new(1, 1),
                hlc: Hlc::new(unix_now_ms(), 1, 1),
                payload: OpPayload::SetCellContent {
                    coord,
                    content: CellContent {
                        value: CrdtValue::number(20.0),
                        formula: None,
                        is_cse_array: false,
                    },
                },
            };
            (coord, rspreadsheet_collab::encode_rsop_delta(&[op]))
        };
        let _ = b3_coord;
        {
            let mut guard = room.inner.lock().await;
            let RoomState {
                ref mut replica,
                ref mut wb,
                ref mut dirty_since_save,
                ref mut mutation_gen,
                ..
            } = *guard;
            if let Err(e) = replica.import_remote_delta(wb, &delta_bytes, unix_now_ms()) {
                panic!("import_remote_delta failed: {e}");
            }
            *dirty_since_save = true;
            *mutation_gen = mutation_gen.wrapping_add(1);
        }

        let exported = match room.export_xlsx_bytes().await {
            Ok(b) => b,
            Err(e) => panic!("export_xlsx_bytes failed: {e}"),
        };
        let arch = match rspreadsheet_xlsx::OpcArchive::read(&exported) {
            Ok(a) => a,
            Err(e) => panic!("OpcArchive::read failed: {e}"),
        };
        let Some(raw_s1) = arch.get("xl/worksheets/sheet1.xml") else {
            panic!("missing xl/worksheets/sheet1.xml");
        };
        let out_s1 = match std::str::from_utf8(raw_s1) {
            Ok(s) => s,
            Err(e) => panic!("invalid utf-8 in sheet1.xml: {e}"),
        };
        assert!(out_s1.contains("<f>1+1</f>"), "{out_s1}");
        assert!(
            out_s1.contains("<f>SUM(Bang1[Gia])</f><v>6</v>"),
            "A2 verbatim formula and cached <v>6</v> must survive client edit: {out_s1}"
        );
        assert!(
            out_s1.contains("<f>[1]Sheet1!A1+B3</f><v>62</v>"),
            "A3 mixed external formula must recalculate from 52 to 62 on server export: {out_s1}"
        );

        mgr.close_all_wals().await;
        let _ = fs::remove_dir_all(&dir);
    }

    #[tokio::test]
    async fn loop1_l1_3_server_exports_verbatim_and_uncached_external_multicell_array_formulas() {
        let mut opc = rspreadsheet_xlsx::OpcWriter::with_deflate_level(1);
        let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>"#;
        let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
        let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <externalReferences><externalReference r:id="rId3"/></externalReferences>
</workbook>"#;
        let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>
</Relationships>"#;
        let styles = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#;
        let meta = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">
  <metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>
  <futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>
  <cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>
</metadata>"#;
        let ext_link = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
    <sheetNames><sheetName val="Sheet1"/></sheetNames>
    <sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>1</v></cell></row></sheetData></sheetDataSet>
  </externalBook>
</externalLink>"#;
        let ext_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="BookSource.xlsx" TargetMode="External"/>
</Relationships>"#;
        let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row>
    <row r="2">
      <c r="B2" cm="1"><f t="array" ref="B2:B4">_xlfn.SORT(Bang1[Gia])</f><v>10</v></c>
      <c r="D2"><f t="array" ref="D2:D4">Bang1[Gia]*2</f><v>100</v></c>
      <c r="E2" cm="1"><f t="array" ref="E2:E4">[1]Sheet1!Z1:Z3*2</f><v>7</v></c>
    </row>
    <row r="3"><c r="B3"><v>20</v></c><c r="D3"><v>200</v></c><c r="E3"><v>8</v></c></row>
    <row r="4"><c r="B4"><v>30</v></c><c r="D4"><v>300</v></c><c r="E4"><v>9</v></c></row>
  </sheetData>
</worksheet>"#;
        for (p, s) in [
            ("[Content_Types].xml", ct),
            ("_rels/.rels", root_rels),
            ("xl/workbook.xml", wb_xml),
            ("xl/_rels/workbook.xml.rels", wb_rels),
            ("xl/styles.xml", styles),
            ("xl/metadata.xml", meta),
            ("xl/worksheets/sheet1.xml", sheet1),
            ("xl/externalLinks/externalLink1.xml", ext_link),
            ("xl/externalLinks/_rels/externalLink1.xml.rels", ext_rels),
        ] {
            if let Err(e) = opc.add_auto(p, s.as_bytes()) {
                panic!("opc.add_auto({p}) failed: {e}");
            }
        }
        let xlsx_bytes = opc.finish();
        let dir_guard = TestTempDir::new("srv-l1-3");
        let dir = (*dir_guard).clone();
        if let Err(e) = fs::write(dir.join("room_l1_3.xlsx"), &xlsx_bytes) {
            panic!("write room_l1_3.xlsx failed: {e}");
        }
        let mgr = match RoomManager::new_async(RoomManagerConfig {
            data_dir: dir.clone(),
            auto_create_rooms: false,
            ..RoomManagerConfig::default()
        })
        .await
        {
            Ok(m) => m,
            Err(e) => panic!("RoomManager::new_async failed: {e}"),
        };
        let room = match mgr.open_or_create_room("room_l1_3").await {
            Ok(r) => r,
            Err(e) => panic!("open_or_create_room failed: {e}"),
        };
        {
            let mut guard = room.inner.lock().await;
            guard.dirty_since_save = true;
            guard.mutation_gen = 1;
        }
        let exported = match room.export_xlsx_bytes().await {
            Ok(b) => b,
            Err(e) => panic!("export_xlsx_bytes failed: {e}"),
        };
        let arch = match rspreadsheet_xlsx::OpcArchive::read(&exported) {
            Ok(a) => a,
            Err(e) => panic!("OpcArchive::read failed: {e}"),
        };
        let Some(raw_s1) = arch.get("xl/worksheets/sheet1.xml") else {
            panic!("missing xl/worksheets/sheet1.xml");
        };
        let out_s1 = match std::str::from_utf8(raw_s1) {
            Ok(s) => s,
            Err(e) => panic!("invalid utf-8: {e}"),
        };
        assert!(
            out_s1.contains("ref=\"B2:B4\"")
                && out_s1.contains("ref=\"D2:D4\"")
                && out_s1.contains("ref=\"E2:E4\""),
            "Server export lost multi-cell array refs on B2/D2/E2: {out_s1}"
        );
        mgr.close_all_wals().await;
        let _ = fs::remove_dir_all(&dir);
    }
}
