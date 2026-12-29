//! Durable Write-Ahead Log (`.rswal`) with magic header + CRC-32 crash recovery, strict room ID
//! path-traversal prevention, storage quota enforcement, and atomic `.xlsx` saving.
//!
//! ### `.rswal` Binary Wire Layout (Little-Endian)
//! - **20-byte File Header:**
//!   `[magic: *b"RSWAL\x01" (6B)][flags: u16 (2B)][created_unix_ms: u64 (8B)][header_crc32: u32 (4B)]`
//! - **Sequential Records (`17 + payload_len` bytes each):**
//!   `[kind: u8 (1B)][timestamp_ms: u64 (8B)][payload_len: u32 (4B)][crc32: u32 (4B)][payload]`
//!   where `crc32` is computed over `kind || timestamp_ms || payload_len || payload`.
//! - **Crash Recovery:** On startup, if the final record was partially written due to power loss
//!   or abnormal shutdown (truncated tail or tail CRC-32 mismatch), the WAL safely truncates back
//!   to the last committed record boundary and `fsync`s before accepting new mutations.
//!
//! ### Atomic `.xlsx` Persistence
//! 1. Serialize `Workbook` to bytes and reject empty (`0 B`) or over-limit buffers.
//! 2. Write to `<file>.xlsx.tmp`, flush, and `File::sync_all()` (`fsync`).
//! 3. Read back `<file>.xlsx.tmp` from disk, verify `len > 0`, and validate full OPC ZIP integrity,
//!    CRC-32 checksums, and required parts (`[Content_Types].xml`, `xl/workbook.xml`) via
//!    [`OpcArchive::read`]. Reject and delete `.tmp` if verification fails.
//! 4. If `<file>.xlsx` already exists and passes `OpcArchive::read` (`len > 0`), atomically preserve
//!    it as `<file>.xlsx.bak` (never overwriting a good backup with an empty/corrupt file).
//! 5. Atomically replace `<file>.xlsx.tmp` -> `<file>.xlsx` (supporting Windows destination overwrite).

use std::collections::HashSet;
use std::ffi::OsString;
use std::fs::{self, File, OpenOptions};
use std::io::{Read, Seek, SeekFrom, Write};
use std::path::{Path, PathBuf};
use std::thread;
use std::time::Duration;

use crc32fast::Hasher;
use rspreadsheet_collab::MAX_RSWS_FRAME_BYTES;
use rspreadsheet_model::{CellStyle, Workbook};
use rspreadsheet_xlsx::{FormulaExportSource, OpcArchive, write_xlsx_bytes_with_xf0};

use crate::error::StorageError;

/// 6-byte magic header prefix for `.rswal` v1 Write-Ahead Logs.
pub const RSWAL_MAGIC: [u8; 6] = *b"RSWAL\x01";

/// Fixed byte length of the `.rswal` file header.
pub const WAL_HEADER_BYTES: usize = 20;

/// Fixed byte length of each `.rswal` record header (`1 + 8 + 4 + 4`).
pub const WAL_RECORD_HEADER_BYTES: usize = 17;

/// Maximum permitted length of a `room_id` (`[a-zA-Z0-9_-]{1,64}`).
pub const MAX_ROOM_ID_LEN: usize = 64;

/// Default maximum compacted snapshot (`RSSN v2`) payload size in `.rswal` (`512 MiB`),
/// decoupled from the `16 MiB` `RSWS v1` WebSocket frame cap so large workbooks accepted by
/// `rspreadsheet-xlsx` compact cleanly.
pub const DEFAULT_MAX_WAL_SNAPSHOT_BYTES: usize = 512 * 1024 * 1024;

/// Default maximum WAL file size (`512 MiB`).
pub const DEFAULT_MAX_WAL_FILE_BYTES: u64 = 512 * 1024 * 1024;

/// Default maximum exported `.xlsx` file size (`128 MiB`).
pub const DEFAULT_MAX_XLSX_FILE_BYTES: u64 = 128 * 1024 * 1024;

/// Default maximum total size of `--data-dir` (`2 GiB`).
pub const DEFAULT_MAX_DATA_DIR_BYTES: u64 = 2 * 1024 * 1024 * 1024;

/// Explicit storage size ceilings protecting disk and memory.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct StorageLimits {
    /// Maximum payload bytes in a single incremental `RsopDelta` WAL record (default `16 MiB` matching `MAX_RSWS_FRAME_BYTES`).
    pub max_wal_record_bytes: usize,
    /// Maximum payload bytes in a single compacted `CompactedSnapshot` (`RSSN v2`) WAL record
    /// (decoupled from `max_frame_bytes`; default `512 MiB`).
    pub max_wal_snapshot_bytes: usize,
    /// Maximum size of a single `.rswal` file in bytes.
    pub max_wal_file_bytes: u64,
    /// Maximum size of a saved `.xlsx` file in bytes.
    pub max_xlsx_file_bytes: u64,
    /// Maximum total bytes across top-level files inside `data_dir`.
    pub max_data_dir_bytes: u64,
}

impl Default for StorageLimits {
    fn default() -> Self {
        Self {
            max_wal_record_bytes: MAX_RSWS_FRAME_BYTES,
            max_wal_snapshot_bytes: DEFAULT_MAX_WAL_SNAPSHOT_BYTES,
            max_wal_file_bytes: DEFAULT_MAX_WAL_FILE_BYTES,
            max_xlsx_file_bytes: DEFAULT_MAX_XLSX_FILE_BYTES,
            max_data_dir_bytes: DEFAULT_MAX_DATA_DIR_BYTES,
        }
    }
}

/// Strict room identifier validator blocking path traversal (`..`, `/`, `\`, `:`) and Windows
/// reserved device names. Accepts ONLY `[a-zA-Z0-9_-]{1,64}`.
pub fn validate_room_id(room_id: &str) -> Result<(), StorageError> {
    if room_id.is_empty() || room_id.len() > MAX_ROOM_ID_LEN {
        return Err(StorageError::InvalidRoomId(room_id.to_owned()));
    }
    if !room_id
        .bytes()
        .all(|b| b.is_ascii_alphanumeric() || b == b'_' || b == b'-')
    {
        return Err(StorageError::InvalidRoomId(room_id.to_owned()));
    }
    if is_windows_reserved_device_name(room_id) {
        return Err(StorageError::InvalidRoomId(room_id.to_owned()));
    }
    Ok(())
}

/// Resolves a validated `room_id` to its `.rswal` and `.xlsx` paths inside `data_dir`.
pub fn room_storage_paths(
    data_dir: &Path,
    room_id: &str,
) -> Result<(PathBuf, PathBuf), StorageError> {
    validate_room_id(room_id)?;
    let wal_path = data_dir.join(format!("{room_id}.rswal"));
    let xlsx_path = data_dir.join(format!("{room_id}.xlsx"));
    Ok((wal_path, xlsx_path))
}

fn is_windows_reserved_device_name(name: &str) -> bool {
    let upper = name.to_ascii_uppercase();
    matches!(
        upper.as_str(),
        "CON"
            | "PRN"
            | "AUX"
            | "NUL"
            | "COM1"
            | "COM2"
            | "COM3"
            | "COM4"
            | "COM5"
            | "COM6"
            | "COM7"
            | "COM8"
            | "COM9"
            | "LPT1"
            | "LPT2"
            | "LPT3"
            | "LPT4"
            | "LPT5"
            | "LPT6"
            | "LPT7"
            | "LPT8"
            | "LPT9"
    )
}

/// Discriminant for entries persisted inside a `.rswal` Write-Ahead Log.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
#[repr(u8)]
pub enum WalRecordKind {
    /// Incremental `RSOP v1` operation delta.
    RsopDelta = 0x01,
    /// Full compacted CRDT snapshot (`RSSN v1`).
    CompactedSnapshot = 0x02,
}

impl WalRecordKind {
    #[inline]
    pub const fn from_tag(tag: u8) -> Option<Self> {
        match tag {
            0x01 => Some(Self::RsopDelta),
            0x02 => Some(Self::CompactedSnapshot),
            _ => None,
        }
    }
}

/// One validated record recovered from a `.rswal` file.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct WalEntry {
    pub kind: WalRecordKind,
    pub timestamp_ms: u64,
    pub payload: Vec<u8>,
}

/// Summary returned when opening and recovering a `.rswal` file.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct WalRecovery {
    /// Committed entries recovered in exact append order.
    pub entries: Vec<WalEntry>,
    /// Number of torn/uncommitted trailing bytes safely truncated during recovery (`0` on clean shutdown).
    pub truncated_tail_bytes: u64,
    /// Byte offset at the end of the recovered WAL file.
    pub valid_end_offset: u64,
    /// Pre-truncation `.rswal` backup file path created before discarding trailing bytes (`None` if no truncation occurred).
    pub backup_path: Option<PathBuf>,
}

/// Append-only, CRC-32-protected Write-Ahead Log handle for a collaboration room.
pub struct WalFile {
    path: PathBuf,
    file: Option<File>,
    current_len: u64,
    created_unix_ms: u64,
    limits: StorageLimits,
    fail_next_writes: u32,
    fail_next_compactions: u32,
}

impl std::fmt::Debug for WalFile {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("WalFile")
            .field("path", &self.path)
            .field("current_len", &self.current_len)
            .field("created_unix_ms", &self.created_unix_ms)
            .finish()
    }
}

impl WalFile {
    /// Opens an existing `.rswal` file (recovering all valid records and safely truncating any
    /// torn trailing record from power loss) or initializes a fresh `.rswal` file.
    pub fn open_or_recover(
        path: &Path,
        limits: StorageLimits,
        now_ms: u64,
    ) -> Result<(Self, WalRecovery), StorageError> {
        if let Some(parent) = path.parent() {
            if !parent.as_os_str().is_empty() {
                fs::create_dir_all(parent).map_err(|e| {
                    StorageError::io(
                        format!("failed to create WAL directory {:?}", parent),
                        e,
                    )
                })?;
            }
        }

        let mut file = open_wal_exclusive(path)?;
        let initial_len = file
            .metadata()
            .map_err(|e| StorageError::io(format!("failed to stat WAL {:?}", path), e))?
            .len();

        if initial_len > limits.max_wal_file_bytes {
            return Err(StorageError::LimitExceeded {
                resource: "WAL file",
                requested_bytes: initial_len,
                max_bytes: limits.max_wal_file_bytes,
            });
        }

        if initial_len == 0 {
            write_wal_header(&mut file, now_ms, path)?;
            let wal = Self {
                path: path.to_path_buf(),
                file: Some(file),
                current_len: WAL_HEADER_BYTES as u64,
                created_unix_ms: now_ms,
                limits,
                fail_next_writes: 0,
                fail_next_compactions: 0,
            };
            let rec = WalRecovery {
                entries: Vec::new(),
                truncated_tail_bytes: 0,
                valid_end_offset: WAL_HEADER_BYTES as u64,
                backup_path: None,
            };
            return Ok((wal, rec));
        }

        let mut raw = Vec::with_capacity(usize::try_from(initial_len).unwrap_or(0));
        file.seek(SeekFrom::Start(0))
            .map_err(|e| StorageError::io("failed to seek WAL to start", e))?;
        file.read_to_end(&mut raw)
            .map_err(|e| StorageError::io(format!("failed to read WAL {:?}", path), e))?;

        if raw.len() < WAL_HEADER_BYTES {
            // Check if this was a torn first-time header creation (partial RSWAL magic or all zeros).
            let looks_like_torn_init =
                RSWAL_MAGIC.starts_with(&raw) || raw.iter().all(|&b| b == 0);
            if looks_like_torn_init {
                let backup_path = backup_wal_before_truncation(path, &raw, now_ms)?;
                eprintln!(
                    "{}",
                    format_wal_truncation_log(path, &backup_path, initial_len, 0)
                );
                file.set_len(0)
                    .map_err(|e| StorageError::io("failed to reset torn initial WAL header", e))?;
                file.seek(SeekFrom::Start(0))
                    .map_err(|e| StorageError::io("failed to seek reset WAL", e))?;
                write_wal_header(&mut file, now_ms, path)?;
                let wal = Self {
                    path: path.to_path_buf(),
                    file: Some(file),
                    current_len: WAL_HEADER_BYTES as u64,
                    created_unix_ms: now_ms,
                    limits,
                    fail_next_writes: 0,
                    fail_next_compactions: 0,
                };
                let rec = WalRecovery {
                    entries: Vec::new(),
                    truncated_tail_bytes: initial_len,
                    valid_end_offset: WAL_HEADER_BYTES as u64,
                    backup_path: Some(backup_path),
                };
                return Ok((wal, rec));
            }
            return Err(StorageError::CorruptedWalHeader {
                path: path.display().to_string(),
                reason: format!(
                    "file length {} is shorter than 20-byte RSWAL header",
                    raw.len()
                ),
            });
        }

        let created_unix_ms = verify_wal_header(&raw[..WAL_HEADER_BYTES], path)?;

        let mut entries = Vec::new();
        let mut cursor = WAL_HEADER_BYTES;
        while cursor < raw.len() {
            let rem = raw.len() - cursor;
            if rem < WAL_RECORD_HEADER_BYTES {
                // Fewer bytes than a single WAL record header remain before EOF; no committed
                // record can follow this incomplete power-loss tail.
                break;
            }

            let (kind, timestamp_ms, payload_slice, record_end) =
                match parse_wal_record_at(&raw, cursor) {
                    WalRecordParse::Valid {
                        kind,
                        timestamp_ms,
                        payload,
                        record_end,
                    } => (kind, timestamp_ms, payload, record_end),
                    WalRecordParse::Corrupted {
                        reason,
                        hint_next_offset,
                    } => {
                        // Unified corruption policy across bad record type, bad length, and bad CRC:
                        // scan for any valid committed trailing record before ever truncating, and
                        // fail CLOSED if scan budget is ever exhausted.
                        let is_magic_wal = is_magic_wal_stream(&entries, &raw, cursor);
                        match scan_for_trailing_committed_record(
                            &raw,
                            cursor + 1,
                            hint_next_offset,
                            is_magic_wal,
                            DEFAULT_TRAILING_SCAN_HASH_BUDGET_BYTES,
                        ) {
                            TrailingRecordScan::Found(trailing_offset) => {
                                return Err(StorageError::CorruptedWalHeader {
                                    path: path.display().to_string(),
                                    reason: format!(
                                        "{reason} at byte offset {cursor} with valid committed WAL record(s) still present at byte offset {trailing_offset}; refusing destructive truncation"
                                    ),
                                });
                            }
                            TrailingRecordScan::BudgetExhausted => {
                                return Err(StorageError::CorruptedWalHeader {
                                    path: path.display().to_string(),
                                    reason: format!(
                                        "{reason} at byte offset {cursor} and trailing-record scan budget exhausted; refusing potentially destructive truncation"
                                    ),
                                });
                            }
                            TrailingRecordScan::NoneFound => {
                                // No valid committed records follow -> genuine torn tail from power loss.
                                break;
                            }
                        }
                    }
                };
            let payload_len = payload_slice.len();

            // CRITICAL: Check payload size limits AFTER validating CRC-32!
            // If a previously committed record exceeds a newly lowered `max_frame_bytes` /
            // `max_wal_record_bytes` / `max_wal_snapshot_bytes`, NEVER `set_len` and destroy
            // committed history — return a clear configuration/limit error leaving `.rswal` intact.
            let max_allowed_payload = match kind {
                WalRecordKind::RsopDelta => limits.max_wal_record_bytes,
                WalRecordKind::CompactedSnapshot => limits.max_wal_snapshot_bytes,
            };
            if payload_len > max_allowed_payload {
                let resource = match kind {
                    WalRecordKind::RsopDelta => {
                        "committed WAL record (increase max_frame_bytes / max_wal_record_bytes to recover existing WAL history)"
                    }
                    WalRecordKind::CompactedSnapshot => {
                        "committed WAL compacted snapshot (increase max_wal_snapshot_bytes to recover existing WAL history)"
                    }
                };
                return Err(StorageError::LimitExceeded {
                    resource,
                    requested_bytes: payload_len as u64,
                    max_bytes: max_allowed_payload as u64,
                });
            }

            entries.push(WalEntry {
                kind,
                timestamp_ms,
                payload: payload_slice.to_vec(),
            });
            cursor = record_end;
        }

        let valid_end_offset = cursor as u64;
        let truncated_tail_bytes = initial_len.saturating_sub(valid_end_offset);
        let backup_path = if truncated_tail_bytes > 0 {
            let can_write_corrupt_bak = match path.parent().filter(|p| !p.as_os_str().is_empty()) {
                Some(dir) => compute_managed_dir_bytes(dir, None)
                    .map(|used| used.saturating_add(initial_len) <= limits.max_data_dir_bytes)
                    .unwrap_or(false),
                None => true,
            };
            let bak_opt = if can_write_corrupt_bak {
                let bak = backup_wal_before_truncation(path, &raw, now_ms)?;
                eprintln!(
                    "{}",
                    format_wal_truncation_log(path, &bak, truncated_tail_bytes, valid_end_offset)
                );
                Some(bak)
            } else {
                eprintln!(
                    "[rspreadsheet-server] Truncating {truncated_tail_bytes} trailing corrupt/incomplete byte(s) from WAL {:?} at offset {valid_end_offset} (skipped .corrupt-*.bak copy to stay within max_data_dir_bytes={}).",
                    path, limits.max_data_dir_bytes
                );
                None
            };
            file.set_len(valid_end_offset).map_err(|e| {
                StorageError::io(
                    format!("failed to truncate torn WAL tail on {:?}", path),
                    e,
                )
            })?;
            file.sync_all().map_err(|e| {
                StorageError::io(format!("failed to fsync truncated WAL {:?}", path), e)
            })?;
            bak_opt
        } else {
            None
        };
        file.seek(SeekFrom::Start(valid_end_offset))
            .map_err(|e| StorageError::io("failed to seek WAL to append offset", e))?;

        let wal = Self {
            path: path.to_path_buf(),
            file: Some(file),
            current_len: valid_end_offset,
            created_unix_ms,
            limits,
            fail_next_writes: 0,
            fail_next_compactions: 0,
        };
        let recovery = WalRecovery {
            entries,
            truncated_tail_bytes,
            valid_end_offset,
            backup_path,
        };
        Ok((wal, recovery))
    }

    /// Path of the underlying `.rswal` file on disk.
    #[inline]
    pub fn path(&self) -> &Path {
        &self.path
    }

    /// Returns `true` iff the underlying OS `.rswal` file handle is currently open.
    #[inline]
    pub const fn is_open(&self) -> bool {
        self.file.is_some()
    }

    /// Current byte size of the `.rswal` file on disk.
    #[inline]
    pub const fn current_len(&self) -> u64 {
        self.current_len
    }

    /// Configured storage limits for this WAL.
    #[inline]
    pub const fn limits(&self) -> StorageLimits {
        self.limits
    }

    /// Pre-checks that appending a record of `payload_len` bytes fits within record, WAL file,
    /// and optional `data_dir` storage budgets before mutating in-memory CRDT state.
    pub fn check_can_append(
        &self,
        data_dir: Option<&Path>,
        payload_len: usize,
    ) -> Result<(), StorageError> {
        if payload_len > self.limits.max_wal_record_bytes {
            return Err(StorageError::LimitExceeded {
                resource: "WAL record",
                requested_bytes: payload_len as u64,
                max_bytes: self.limits.max_wal_record_bytes as u64,
            });
        }
        let rec_bytes = (WAL_RECORD_HEADER_BYTES as u64).saturating_add(payload_len as u64);
        let projected_wal = self.current_len.saturating_add(rec_bytes);
        if projected_wal > self.limits.max_wal_file_bytes {
            return Err(StorageError::LimitExceeded {
                resource: "WAL file",
                requested_bytes: projected_wal,
                max_bytes: self.limits.max_wal_file_bytes,
            });
        }
        if let Some(dir) = data_dir {
            let used = compute_managed_dir_bytes(dir, None)?;
            let projected_dir = used.saturating_add(rec_bytes);
            if projected_dir > self.limits.max_data_dir_bytes {
                return Err(StorageError::LimitExceeded {
                    resource: "data directory",
                    requested_bytes: projected_dir,
                    max_bytes: self.limits.max_data_dir_bytes,
                });
            }
        }
        Ok(())
    }

    /// Appends one record with CRC-32 checksum and `fsync`s (`sync_data`) to disk before returning.
    pub fn append_and_sync(
        &mut self,
        kind: WalRecordKind,
        payload: &[u8],
        now_ms: u64,
    ) -> Result<u64, StorageError> {
        self.check_can_append(None, payload.len())?;
        let payload_len_u32 = u32::try_from(payload.len()).map_err(|_| StorageError::LimitExceeded {
            resource: "WAL record",
            requested_bytes: payload.len() as u64,
            max_bytes: u32::MAX as u64,
        })?;
        let kind_tag = kind as u8;
        let crc = compute_record_crc32(kind_tag, now_ms, payload_len_u32, payload);

        let mut hdr = [0u8; WAL_RECORD_HEADER_BYTES];
        hdr[0] = kind_tag;
        hdr[1..9].copy_from_slice(&now_ms.to_le_bytes());
        hdr[9..13].copy_from_slice(&payload_len_u32.to_le_bytes());
        hdr[13..17].copy_from_slice(&crc.to_le_bytes());

        let file = self.file.as_mut().ok_or_else(|| {
            StorageError::io(
                "WAL handle is closed",
                std::io::Error::new(std::io::ErrorKind::BrokenPipe, "WAL file handle unavailable"),
            )
        })?;

        let start_offset = self.current_len;
        if self.fail_next_writes > 0 {
            self.fail_next_writes -= 1;
            let _ = file.set_len(start_offset);
            let _ = file.seek(SeekFrom::Start(start_offset));
            return Err(StorageError::io(
                format!("failed to write/fsync WAL record to {:?}", self.path),
                std::io::Error::other("simulated physical disk I/O failure during WAL append"),
            ));
        }

        if let Err(err) = file.write_all(&hdr).and_then(|()| file.write_all(payload)) {
            // Roll back any partial write so in-memory `current_len` and disk stay aligned.
            let _ = file.set_len(start_offset);
            let _ = file.seek(SeekFrom::Start(start_offset));
            return Err(StorageError::io(
                format!("failed to write WAL record to {:?}", self.path),
                err,
            ));
        }
        if let Err(sync_err) = file.flush().and_then(|()| file.sync_data()) {
            let _ = file.set_len(start_offset);
            let _ = file.seek(SeekFrom::Start(start_offset));
            return Err(StorageError::io(
                format!("failed to fsync WAL {:?}", self.path),
                sync_err,
            ));
        }

        self.current_len = start_offset
            .saturating_add(WAL_RECORD_HEADER_BYTES as u64)
            .saturating_add(payload.len() as u64);
        Ok(self.current_len)
    }

    /// Injects deterministic transient WAL write/fsync failures for durability regression testing.
    #[doc(hidden)]
    pub fn set_simulated_write_failures(&mut self, count: u32) {
        self.fail_next_writes = count;
    }

    /// Injects deterministic transient WAL compaction I/O failures (leaving a partial `.compact.tmp`
    /// file before rename) for crash-recovery regression testing.
    #[doc(hidden)]
    pub fn set_simulated_compaction_failures(&mut self, count: u32) {
        self.fail_next_compactions = count;
    }

    /// Explicitly flushes and syncs all WAL metadata and data to stable storage.
    pub fn flush_and_sync(&mut self) -> Result<(), StorageError> {
        let file = self.file.as_mut().ok_or_else(|| {
            StorageError::io(
                format!("WAL {:?} handle is closed", self.path),
                std::io::Error::new(
                    std::io::ErrorKind::BrokenPipe,
                    "WAL file handle unavailable",
                ),
            )
        })?;
        file.flush()
            .and_then(|()| file.sync_all())
            .map_err(|e| StorageError::io(format!("failed to sync WAL {:?}", self.path), e))?;
        Ok(())
    }

    /// Flushes and closes the underlying OS file handle, releasing the exclusive `.rswal` lock.
    pub fn close(&mut self) -> Result<(), StorageError> {
        if self.file.is_none() {
            return Ok(());
        }
        self.flush_and_sync()?;
        self.file = None;
        Ok(())
    }

    /// Atomically replaces the WAL with a fresh compacted snapshot (`RSSN v1`), keeping disk
    /// footprint bounded across long-lived collaboration sessions while enforcing record, WAL file,
    /// and directory storage budgets.
    pub fn rewrite_compacted(
        &mut self,
        compacted_snapshot_rssn: &[u8],
        now_ms: u64,
    ) -> Result<(), StorageError> {
        let parent_dir = self
            .path
            .parent()
            .filter(|p| !p.as_os_str().is_empty())
            .map(Path::to_path_buf);
        self.rewrite_compacted_in_dir(parent_dir.as_deref(), compacted_snapshot_rssn, now_ms)
    }

    /// Atomically replaces the WAL with a compacted snapshot (`RSSN v2`), checking `data_dir`
    /// storage quota alongside `max_wal_snapshot_bytes` and `max_wal_file_bytes`.
    pub fn rewrite_compacted_in_dir(
        &mut self,
        data_dir: Option<&Path>,
        compacted_snapshot_rssn: &[u8],
        now_ms: u64,
    ) -> Result<(), StorageError> {
        if compacted_snapshot_rssn.len() > self.limits.max_wal_snapshot_bytes {
            return Err(StorageError::LimitExceeded {
                resource: "WAL compacted snapshot",
                requested_bytes: compacted_snapshot_rssn.len() as u64,
                max_bytes: self.limits.max_wal_snapshot_bytes as u64,
            });
        }
        let len_u32 = u32::try_from(compacted_snapshot_rssn.len()).map_err(|_| {
            StorageError::LimitExceeded {
                resource: "WAL compacted snapshot",
                requested_bytes: compacted_snapshot_rssn.len() as u64,
                max_bytes: u32::MAX as u64,
            }
        })?;
        let projected_wal = (WAL_HEADER_BYTES as u64)
            .saturating_add(WAL_RECORD_HEADER_BYTES as u64)
            .saturating_add(compacted_snapshot_rssn.len() as u64);
        if projected_wal > self.limits.max_wal_file_bytes {
            return Err(StorageError::LimitExceeded {
                resource: "WAL file",
                requested_bytes: projected_wal,
                max_bytes: self.limits.max_wal_file_bytes,
            });
        }
        let quota_dir = data_dir.or_else(|| self.path.parent().filter(|p| !p.as_os_str().is_empty()));
        if let Some(dir) = quota_dir {
            let dir_used = compute_managed_dir_bytes(dir, None)?;
            let projected_dir = dir_used
                .saturating_sub(self.current_len)
                .saturating_add(projected_wal);
            if projected_dir > self.limits.max_data_dir_bytes {
                return Err(StorageError::LimitExceeded {
                    resource: "data directory",
                    requested_bytes: projected_dir,
                    max_bytes: self.limits.max_data_dir_bytes,
                });
            }
        }

        let tmp_path = append_file_suffix(&self.path, ".compact.tmp");
        if self.fail_next_compactions > 0 {
            self.fail_next_compactions -= 1;
            // Simulate a mid-compaction disk failure after partially writing `.compact.tmp` and
            // before replacing `.rswal`, leaving the live `.rswal` untouched.
            let _ = fs::write(&tmp_path, RSWAL_MAGIC);
            return Err(StorageError::io(
                format!("failed to compact WAL {:?}", self.path),
                std::io::Error::other("simulated physical disk I/O failure during WAL compaction"),
            ));
        }
        let kind_tag = WalRecordKind::CompactedSnapshot as u8;
        let crc = compute_record_crc32(kind_tag, now_ms, len_u32, compacted_snapshot_rssn);
        let mut hdr = [0u8; WAL_RECORD_HEADER_BYTES];
        hdr[0] = kind_tag;
        hdr[1..9].copy_from_slice(&now_ms.to_le_bytes());
        hdr[9..13].copy_from_slice(&len_u32.to_le_bytes());
        hdr[13..17].copy_from_slice(&crc.to_le_bytes());

        #[cfg(unix)]
        {
            // Zero-window atomic lock handover on POSIX: acquire exclusive flock on the new inode
            // BEFORE renaming over `self.path`, then swap handles seamlessly.
            let mut tmp_file = OpenOptions::new()
                .create(true)
                .read(true)
                .write(true)
                .truncate(true)
                .open(&tmp_path)
                .map_err(|e| {
                    StorageError::io(format!("failed to create compacted WAL {:?}", tmp_path), e)
                })?;
            if let Err(lock_err) = acquire_unix_exclusive_wal_lock(&tmp_file, &tmp_path) {
                drop(tmp_file);
                let _ = fs::remove_file(&tmp_path);
                return Err(lock_err);
            }
            if let Err(err) = write_wal_header(&mut tmp_file, now_ms, &tmp_path).and_then(|()| {
                tmp_file
                    .write_all(&hdr)
                    .and_then(|()| tmp_file.write_all(compacted_snapshot_rssn))
                    .and_then(|()| tmp_file.flush())
                    .and_then(|()| tmp_file.sync_all())
                    .map_err(|e| {
                        StorageError::io(format!("failed to write compacted WAL {:?}", tmp_path), e)
                    })
            }) {
                drop(tmp_file);
                let _ = fs::remove_file(&tmp_path);
                return Err(err);
            }
            if let Err(rename_err) = atomic_rename_with_retry(&tmp_path, &self.path) {
                drop(tmp_file);
                let _ = fs::remove_file(&tmp_path);
                return Err(rename_err);
            }
            let new_len = tmp_file
                .seek(SeekFrom::End(0))
                .map_err(|e| StorageError::io("failed to seek compacted WAL to end", e))?;
            self.file = Some(tmp_file);
            self.current_len = new_len;
            self.created_unix_ms = now_ms;
            Ok(())
        }

        #[cfg(not(unix))]
        {
            {
                let mut tmp_file = OpenOptions::new()
                    .create(true)
                    .write(true)
                    .truncate(true)
                    .open(&tmp_path)
                    .map_err(|e| {
                        StorageError::io(
                            format!("failed to create compacted WAL {:?}", tmp_path),
                            e,
                        )
                    })?;
                if let Err(err) =
                    write_wal_header(&mut tmp_file, now_ms, &tmp_path).and_then(|()| {
                        tmp_file
                            .write_all(&hdr)
                            .and_then(|()| tmp_file.write_all(compacted_snapshot_rssn))
                            .and_then(|()| tmp_file.flush())
                            .and_then(|()| tmp_file.sync_all())
                            .map_err(|e| {
                                StorageError::io(
                                    format!("failed to write compacted WAL {:?}", tmp_path),
                                    e,
                                )
                            })
                    })
                {
                    drop(tmp_file);
                    let _ = fs::remove_file(&tmp_path);
                    return Err(err);
                }
            }

            // Release exclusive Windows handle momentarily before atomic rename, then re-acquire
            // with retry backoff against transient OS indexer/AV sharing locks.
            self.file = None;
            if let Err(rename_err) = atomic_rename_with_retry(&tmp_path, &self.path) {
                if let Ok(mut reopened) = open_wal_exclusive_with_retry(&self.path) {
                    let _ = reopened.seek(SeekFrom::End(0));
                    self.file = Some(reopened);
                }
                let _ = fs::remove_file(&tmp_path);
                return Err(rename_err);
            }

            self.current_len = projected_wal;
            self.created_unix_ms = now_ms;
            let mut reopened = open_wal_exclusive_with_retry(&self.path)?;
            let new_len = reopened
                .seek(SeekFrom::End(0))
                .map_err(|e| StorageError::io("failed to seek compacted WAL to end", e))?;
            self.file = Some(reopened);
            self.current_len = new_len;
            Ok(())
        }
    }
}

/// Result summary of an [`atomic_save_xlsx`] operation.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct AtomicSaveReport {
    /// Final `.xlsx` destination path written.
    pub target_path: PathBuf,
    /// Path to `<file>.xlsx.bak` if a previous valid `.xlsx` existed and was preserved.
    pub backup_path: Option<PathBuf>,
    /// Verified byte size of the saved `.xlsx` file.
    pub bytes_written: u64,
}

/// Atomically persists `wb` to `target_path` following strict durability guarantees:
/// 1. Writes `<file>.xlsx.tmp` + `fsync` (`File::sync_all`).
/// 2. Reads back `<file>.xlsx.tmp` from disk, verifying `size > 0` and full ZIP/CRC-32 + required
///    OpenXML structure via [`OpcArchive::read`].
/// 3. If `target_path` already exists and is a valid non-empty OPC archive, atomically updates
///    `<file>.xlsx.bak` to preserve the last known-good workbook.
/// 4. Atomically renames `<file>.xlsx.tmp` -> `target_path` (Windows destination-exists safe).
pub fn atomic_save_xlsx(
    target_path: &Path,
    wb: &Workbook,
    formulas: &dyn FormulaExportSource,
    limits: &StorageLimits,
) -> Result<AtomicSaveReport, StorageError> {
    atomic_save_xlsx_with_xf0(target_path, wb, formulas, None, limits)
}

/// Atomically persists `wb` to `target_path`, optionally overriding `cellXfs[0]` (`Normal` style)
/// with `xf0_override` so server saves match `export_xlsx_bytes` with 100% fidelity.
pub fn atomic_save_xlsx_with_xf0(
    target_path: &Path,
    wb: &Workbook,
    formulas: &dyn FormulaExportSource,
    xf0_override: Option<&CellStyle>,
    limits: &StorageLimits,
) -> Result<AtomicSaveReport, StorageError> {
    atomic_save_xlsx_for_room(target_path, None, wb, formulas, xf0_override, limits, None)
}

/// Room-aware atomic `.xlsx` persistence enforcing `max_data_dir_bytes` strictly across files
/// managed by the server/room (never counting unrelated foreign files in `target_path.parent()`
/// or `data_dir`), and committing an optional content-addressed `.rscp` checkpoint watermark
/// BEFORE replacing `target_path`.
pub(crate) fn atomic_save_xlsx_for_room(
    target_path: &Path,
    data_dir: Option<&Path>,
    wb: &Workbook,
    formulas: &dyn FormulaExportSource,
    xf0_override: Option<&CellStyle>,
    limits: &StorageLimits,
    checkpoint_draft: Option<crate::checkpoint::RoomCheckpointDraft>,
) -> Result<AtomicSaveReport, StorageError> {
    if wb.sheets.is_empty() {
        return Err(StorageError::VerificationFailed {
            path: target_path.display().to_string(),
            reason: "refusing to save workbook with 0 sheets".to_string(),
        });
    }

    if let Some(parent) = target_path.parent() {
        if !parent.as_os_str().is_empty() {
            fs::create_dir_all(parent).map_err(|e| {
                StorageError::io(
                    format!("failed to create parent directory {:?}", parent),
                    e,
                )
            })?;
        }
    }

    let serialized =
        write_xlsx_bytes_with_xf0(wb, formulas, xf0_override).map_err(StorageError::XlsxSerialize)?;
    if serialized.is_empty() {
        return Err(StorageError::VerificationFailed {
            path: target_path.display().to_string(),
            reason: "serialized .xlsx output was empty (0 bytes)".to_string(),
        });
    }
    let serialized_len = serialized.len() as u64;
    if serialized_len > limits.max_xlsx_file_bytes {
        return Err(StorageError::LimitExceeded {
            resource: ".xlsx file",
            requested_bytes: serialized_len,
            max_bytes: limits.max_xlsx_file_bytes,
        });
    }

    let prepared_rscp = match checkpoint_draft {
        Some(draft) => Some(draft.prepare_for_serialized_xlsx(&serialized)?),
        None => None,
    };

    let tmp_path = append_file_suffix(target_path, ".tmp");
    let bak_path = append_file_suffix(target_path, ".bak");

    let existing_len = fs::metadata(target_path).map(|m| m.len()).unwrap_or(0);
    let existing_bak_len = fs::metadata(&bak_path).map(|m| m.len()).unwrap_or(0);
    // When `existing_len > 0`, Step 3 preserves the prior `target_path` (`existing_len`) as
    // `<file>.xlsx.bak` (replacing `existing_bak_len`), while Step 4 writes `serialized_len` to
    // `target_path`. Accounting only for this workbook family + server-managed `.rswal`/`.rscp`
    // files guarantees foreign files in the same folder never block saves while still keeping
    // managed server storage strictly within `max_data_dir_bytes`.
    let target_family_projected = if existing_len > 0 {
        existing_len.saturating_add(serialized_len)
    } else {
        existing_bak_len.saturating_add(serialized_len)
    };
    let quota_dir = data_dir.or_else(|| target_path.parent().filter(|p| !p.as_os_str().is_empty()));
    let mut other_managed = match quota_dir {
        Some(dir) => compute_managed_dir_bytes(dir, Some(target_path))?,
        None => 0,
    };
    if let Some(ref rscp) = prepared_rscp {
        let existing_rscp_len = fs::metadata(&rscp.path).map(|m| m.len()).unwrap_or(0);
        other_managed = other_managed
            .saturating_sub(existing_rscp_len)
            .saturating_add(rscp.bytes.len() as u64);
    }
    let projected = other_managed.saturating_add(target_family_projected);
    if projected > limits.max_data_dir_bytes {
        return Err(StorageError::LimitExceeded {
            resource: "data directory",
            requested_bytes: projected,
            max_bytes: limits.max_data_dir_bytes,
        });
    }

    // Step 1: Write `<file>.xlsx.tmp` and fsync to physical media.
    {
        let mut tmp_file = OpenOptions::new()
            .create(true)
            .write(true)
            .truncate(true)
            .open(&tmp_path)
            .map_err(|e| {
                StorageError::io(format!("failed to open temporary file {:?}", tmp_path), e)
            })?;
        if let Err(err) = tmp_file
            .write_all(&serialized)
            .and_then(|()| tmp_file.flush())
            .and_then(|()| tmp_file.sync_all())
        {
            drop(tmp_file);
            let _ = fs::remove_file(&tmp_path);
            return Err(StorageError::io(
                format!("failed writing/syncing temporary file {:?}", tmp_path),
                err,
            ));
        }
    }

    // Step 2: Re-read `<file>.xlsx.tmp` from disk and verify via `OpcArchive::read`.
    let disk_bytes = match fs::read(&tmp_path) {
        Ok(b) => b,
        Err(err) => {
            let _ = fs::remove_file(&tmp_path);
            return Err(StorageError::io(
                format!("failed reading back temporary file {:?}", tmp_path),
                err,
            ));
        }
    };
    if disk_bytes.is_empty() || (disk_bytes.len() as u64) != serialized_len {
        let _ = fs::remove_file(&tmp_path);
        return Err(StorageError::VerificationFailed {
            path: tmp_path.display().to_string(),
            reason: format!(
                "on-disk size ({} bytes) did not match expected non-empty size ({} bytes)",
                disk_bytes.len(),
                serialized_len
            ),
        });
    }
    if let Err(verify_err) = verify_valid_xlsx_archive(&disk_bytes, &tmp_path) {
        let _ = fs::remove_file(&tmp_path);
        return Err(verify_err);
    }

    // Step 3: Preserve existing valid `<file>.xlsx` into `<file>.xlsx.bak` atomically (
    // never overwrite a good backup with an empty or broken file!).
    let mut backup_created = None;
    if target_path.exists() {
        if let Ok(existing_bytes) = fs::read(target_path) {
            if !existing_bytes.is_empty()
                && verify_valid_xlsx_archive(&existing_bytes, target_path).is_ok()
            {
                let bak_tmp_path = append_file_suffix(target_path, ".bak.tmp");
                let bak_res = OpenOptions::new()
                    .create(true)
                    .write(true)
                    .truncate(true)
                    .open(&bak_tmp_path)
                    .and_then(|mut f| {
                        f.write_all(&existing_bytes)?;
                        f.flush()?;
                        f.sync_all()
                    });
                match bak_res {
                    Ok(()) => {
                        if let Err(err) = atomic_rename_with_retry(&bak_tmp_path, &bak_path) {
                            let _ = fs::remove_file(&bak_tmp_path);
                            let _ = fs::remove_file(&tmp_path);
                            return Err(err);
                        }
                        backup_created = Some(bak_path.clone());
                    }
                    Err(err) => {
                        let _ = fs::remove_file(&bak_tmp_path);
                        let _ = fs::remove_file(&tmp_path);
                        return Err(StorageError::io(
                            format!("failed creating backup {:?}", bak_path),
                            err,
                        ));
                    }
                }
            }
        } else if bak_path.exists() {
            backup_created = Some(bak_path.clone());
        }
        if backup_created.is_none() && bak_path.exists() {
            backup_created = Some(bak_path);
        }
    }

    // Step 3b: Persist content-addressed `.rscp` checkpoint watermark BEFORE replacing `target_path`
    // so `target_path` can NEVER advance ahead of `.rswal` without a durable recovery watermark.
    if let Some(ref rscp) = prepared_rscp {
        if let Err(err) = rscp.commit() {
            let _ = fs::remove_file(&tmp_path);
            return Err(err);
        }
    }

    // Step 4: Atomically replace `<file>.xlsx.tmp` -> `<file>.xlsx`.
    if let Err(err) = atomic_rename_with_retry(&tmp_path, target_path) {
        let _ = fs::remove_file(&tmp_path);
        return Err(err);
    }

    Ok(AtomicSaveReport {
        target_path: target_path.to_path_buf(),
        backup_path: backup_created,
        bytes_written: serialized_len,
    })
}

fn verify_valid_xlsx_archive(bytes: &[u8], path: &Path) -> Result<(), StorageError> {
    let archive =
        OpcArchive::read(bytes).map_err(|e| StorageError::opc_verify(path.display().to_string(), e))?;
    let has_content_types = archive
        .entries()
        .keys()
        .any(|k| k.eq_ignore_ascii_case("[Content_Types].xml"));
    let has_workbook = archive
        .entries()
        .keys()
        .any(|k| k.eq_ignore_ascii_case("xl/workbook.xml"));
    if !has_content_types || !has_workbook {
        return Err(StorageError::VerificationFailed {
            path: path.display().to_string(),
            reason: "OPC archive is missing required [Content_Types].xml or xl/workbook.xml"
                .to_string(),
        });
    }
    Ok(())
}

fn open_wal_exclusive(path: &Path) -> Result<File, StorageError> {
    let mut opts = OpenOptions::new();
    opts.create(true).read(true).write(true);
    #[cfg(windows)]
    {
        use std::os::windows::fs::OpenOptionsExt;
        // FILE_SHARE_READ (0x00000001) only: allows diagnostics/backup readers while preventing
        // a second server process from concurrently opening the same `.rswal` for writing.
        opts.share_mode(0x0000_0001);
    }
    let file = opts
        .open(path)
        .map_err(|e| StorageError::io(format!("failed to open WAL {:?}", path), e))?;

    #[cfg(unix)]
    acquire_unix_exclusive_wal_lock(&file, path)?;

    Ok(file)
}

#[cfg(unix)]
fn acquire_unix_exclusive_wal_lock(file: &File, path: &Path) -> Result<(), StorageError> {
    use rustix::fs::FlockOperation;

    #[cfg(not(target_os = "solaris"))]
    let lock_res = rustix::fs::flock(file, FlockOperation::NonBlockingLockExclusive);
    #[cfg(target_os = "solaris")]
    let lock_res = rustix::fs::fcntl_lock(file, FlockOperation::NonBlockingLockExclusive);

    lock_res.map_err(|errno| {
        StorageError::io(
            format!(
                "WAL {:?} is already exclusively locked by another server instance",
                path
            ),
            std::io::Error::from(errno),
        )
    })
}

#[cfg(not(unix))]
fn open_wal_exclusive_with_retry(path: &Path) -> Result<File, StorageError> {
    const MAX_ATTEMPTS: usize = 8;
    let mut last_err: Option<StorageError> = None;
    for attempt in 0..MAX_ATTEMPTS {
        match open_wal_exclusive(path) {
            Ok(file) => return Ok(file),
            Err(StorageError::Io { context, source }) => {
                let retryable = is_retryable_fs_lock_error(&source);
                last_err = Some(StorageError::Io { context, source });
                if !retryable || attempt + 1 == MAX_ATTEMPTS {
                    break;
                }
                thread::sleep(Duration::from_millis(15 * (attempt as u64 + 1)));
            }
            Err(other) => return Err(other),
        }
    }
    Err(last_err.unwrap_or_else(|| {
        StorageError::io(
            format!("failed reopening WAL {:?}", path),
            std::io::Error::other("WAL reopen retry loop exhausted"),
        )
    }))
}

const RSOP_V1_MAGIC: [u8; 5] = *b"RSOP\x01";
const RSSN_V1_MAGIC: [u8; 5] = *b"RSSN\x01";
const RSSN_V2_MAGIC: [u8; 5] = *b"RSSN\x02";

/// Generous CRC-32 byte budget (`64 MiB`) for backward trailing-record scans. If exhausted,
/// recovery fails CLOSED (`BudgetExhausted`) rather than truncating potentially valid history.
const DEFAULT_TRAILING_SCAN_HASH_BUDGET_BYTES: usize = 64 * 1024 * 1024;

fn payload_has_known_wal_magic(kind: WalRecordKind, payload: &[u8]) -> bool {
    match kind {
        WalRecordKind::RsopDelta => payload.starts_with(&RSOP_V1_MAGIC),
        WalRecordKind::CompactedSnapshot => {
            payload.starts_with(&RSSN_V2_MAGIC) || payload.starts_with(&RSSN_V1_MAGIC)
        }
    }
}

fn slice_starts_with_any_wal_magic(slice: &[u8]) -> bool {
    slice.starts_with(&RSOP_V1_MAGIC)
        || slice.starts_with(&RSSN_V2_MAGIC)
        || slice.starts_with(&RSSN_V1_MAGIC)
}

fn is_magic_wal_stream(entries: &[WalEntry], raw: &[u8], cursor: usize) -> bool {
    if !entries.is_empty() {
        return entries
            .iter()
            .all(|e| payload_has_known_wal_magic(e.kind, &e.payload));
    }
    raw.get(cursor.saturating_add(WAL_RECORD_HEADER_BYTES)..)
        .is_some_and(slice_starts_with_any_wal_magic)
}

enum WalRecordParse<'a> {
    Valid {
        kind: WalRecordKind,
        timestamp_ms: u64,
        payload: &'a [u8],
        record_end: usize,
    },
    Corrupted {
        reason: &'static str,
        hint_next_offset: Option<usize>,
    },
}

fn parse_wal_record_at(raw: &[u8], offset: usize) -> WalRecordParse<'_> {
    let kind_tag = raw[offset];
    let Ok(ts_bytes) = raw[offset + 1..offset + 9].try_into() else {
        return WalRecordParse::Corrupted {
            reason: "truncated WAL record header",
            hint_next_offset: None,
        };
    };
    let Ok(len_bytes) = raw[offset + 9..offset + 13].try_into() else {
        return WalRecordParse::Corrupted {
            reason: "truncated WAL record header",
            hint_next_offset: None,
        };
    };
    let Ok(crc_bytes) = raw[offset + 13..offset + 17].try_into() else {
        return WalRecordParse::Corrupted {
            reason: "truncated WAL record header",
            hint_next_offset: None,
        };
    };

    let timestamp_ms = u64::from_le_bytes(ts_bytes);
    let payload_len_u32 = u32::from_le_bytes(len_bytes);
    let expected_crc = u32::from_le_bytes(crc_bytes);

    let hint_end = usize::try_from(payload_len_u32)
        .ok()
        .and_then(|plen| {
            offset
                .checked_add(WAL_RECORD_HEADER_BYTES)
                .and_then(|o| o.checked_add(plen))
        })
        .filter(|&end| end <= raw.len());

    let Some(kind) = WalRecordKind::from_tag(kind_tag) else {
        return WalRecordParse::Corrupted {
            reason: "invalid WAL record type tag",
            hint_next_offset: hint_end,
        };
    };

    let Some(record_end) = hint_end else {
        return WalRecordParse::Corrupted {
            reason: "WAL record length exceeds file size",
            hint_next_offset: None,
        };
    };

    let payload = &raw[offset + WAL_RECORD_HEADER_BYTES..record_end];
    let actual_crc = compute_record_crc32(kind_tag, timestamp_ms, payload_len_u32, payload);
    if actual_crc != expected_crc {
        return WalRecordParse::Corrupted {
            reason: "corrupted WAL record CRC-32",
            hint_next_offset: Some(record_end),
        };
    }

    WalRecordParse::Valid {
        kind,
        timestamp_ms,
        payload,
        record_end,
    }
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum CandidateCheck {
    Match,
    NoMatch,
    BudgetExhausted,
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum TrailingRecordScan {
    Found(usize),
    NoneFound,
    BudgetExhausted,
}

fn check_candidate_record_at(
    raw: &[u8],
    offset: usize,
    require_magic: bool,
    require_eof: bool,
    hash_budget: Option<&mut usize>,
) -> CandidateCheck {
    let Some(rem) = raw.len().checked_sub(offset) else {
        return CandidateCheck::NoMatch;
    };
    if rem < WAL_RECORD_HEADER_BYTES {
        return CandidateCheck::NoMatch;
    }
    let kind_tag = raw[offset];
    let Some(kind) = WalRecordKind::from_tag(kind_tag) else {
        return CandidateCheck::NoMatch;
    };
    let Ok(ts_bytes) = raw[offset + 1..offset + 9].try_into() else {
        return CandidateCheck::NoMatch;
    };
    let Ok(len_bytes) = raw[offset + 9..offset + 13].try_into() else {
        return CandidateCheck::NoMatch;
    };
    let Ok(crc_bytes) = raw[offset + 13..offset + 17].try_into() else {
        return CandidateCheck::NoMatch;
    };
    let timestamp_ms = u64::from_le_bytes(ts_bytes);
    let payload_len_u32 = u32::from_le_bytes(len_bytes);
    let expected_crc = u32::from_le_bytes(crc_bytes);
    let Ok(payload_len) = usize::try_from(payload_len_u32) else {
        return CandidateCheck::NoMatch;
    };
    let Some(end) = offset
        .checked_add(WAL_RECORD_HEADER_BYTES)
        .and_then(|o| o.checked_add(payload_len))
    else {
        return CandidateCheck::NoMatch;
    };
    if end > raw.len() {
        return CandidateCheck::NoMatch;
    }
    if require_eof && end != raw.len() {
        return CandidateCheck::NoMatch;
    }
    let payload = &raw[offset + WAL_RECORD_HEADER_BYTES..end];
    if require_magic && !payload_has_known_wal_magic(kind, payload) {
        return CandidateCheck::NoMatch;
    }
    if let Some(budget) = hash_budget {
        let cost = WAL_RECORD_HEADER_BYTES.saturating_add(payload_len);
        let Some(next_budget) = budget.checked_sub(cost) else {
            return CandidateCheck::BudgetExhausted;
        };
        *budget = next_budget;
    }
    let actual_crc = compute_record_crc32(kind_tag, timestamp_ms, payload_len_u32, payload);
    if actual_crc == expected_crc {
        CandidateCheck::Match
    } else {
        CandidateCheck::NoMatch
    }
}

/// Searches `raw[start_offset..]` for any valid CRC-32-committed trailing WAL record using 4
/// fast passes (always failing CLOSED with [`TrailingRecordScan::BudgetExhausted`] if a scan
/// budget is exceeded):
/// 1. Exact `hint_next_offset` (`O(1)` for bad-CRC and bad-kind-tag).
/// 2. Backward `RSOP\x01`/`RSSN\x01`/`RSSN\x02` magic-anchored scan (~0 false hashes on real WALs).
/// 3. Backward EOF-aligned scan (`end == raw.len()`, ~0 false hashes for arbitrary payloads).
/// 4. Backward general scan (for non-magic synthetic WALs with trailing torn bytes after valid records).
fn scan_for_trailing_committed_record(
    raw: &[u8],
    start_offset: usize,
    hint_next_offset: Option<usize>,
    is_magic_wal: bool,
    max_hash_budget: usize,
) -> TrailingRecordScan {
    let Some(last_possible) = raw.len().checked_sub(WAL_RECORD_HEADER_BYTES) else {
        return TrailingRecordScan::NoneFound;
    };
    if start_offset > last_possible {
        return TrailingRecordScan::NoneFound;
    }

    // Pass 1: O(1) direct check at `hint_next_offset` (uncapped; single record check).
    if let Some(hint) = hint_next_offset {
        if hint >= start_offset
            && hint <= last_possible
            && check_candidate_record_at(raw, hint, false, false, None) == CandidateCheck::Match
        {
            return TrailingRecordScan::Found(hint);
        }
    }

    let mut hash_budget = max_hash_budget;

    // Pass 2: Backward magic-filtered scan (`RSOP\x01` / `RSSN\x01` / `RSSN\x02`).
    for offset in (start_offset..=last_possible).rev() {
        match check_candidate_record_at(raw, offset, true, false, Some(&mut hash_budget)) {
            CandidateCheck::Match => return TrailingRecordScan::Found(offset),
            CandidateCheck::BudgetExhausted => return TrailingRecordScan::BudgetExhausted,
            CandidateCheck::NoMatch => {}
        }
    }

    // Pass 3: Backward exact-EOF-aligned scan (arbitrary payloads ending cleanly at EOF).
    for offset in (start_offset..=last_possible).rev() {
        match check_candidate_record_at(raw, offset, false, true, Some(&mut hash_budget)) {
            CandidateCheck::Match => return TrailingRecordScan::Found(offset),
            CandidateCheck::BudgetExhausted => return TrailingRecordScan::BudgetExhausted,
            CandidateCheck::NoMatch => {}
        }
    }

    // Pass 4: General backward fallback for non-magic synthetic WALs that also have trailing garbage.
    if !is_magic_wal {
        for offset in (start_offset..=last_possible).rev() {
            if Some(offset) == hint_next_offset {
                continue;
            }
            match check_candidate_record_at(raw, offset, false, false, Some(&mut hash_budget)) {
                CandidateCheck::Match => return TrailingRecordScan::Found(offset),
                CandidateCheck::BudgetExhausted => return TrailingRecordScan::BudgetExhausted,
                CandidateCheck::NoMatch => {}
            }
        }
    }

    TrailingRecordScan::NoneFound
}

fn backup_wal_before_truncation(
    wal_path: &Path,
    original_raw: &[u8],
    now_ms: u64,
) -> Result<PathBuf, StorageError> {
    for attempt in 0..1_000u32 {
        let suffix = if attempt == 0 {
            format!(".corrupt-{now_ms}.bak")
        } else {
            format!(".corrupt-{now_ms}-{attempt}.bak")
        };
        let candidate = append_file_suffix(wal_path, &suffix);
        match OpenOptions::new()
            .create_new(true)
            .write(true)
            .open(&candidate)
        {
            Ok(mut bak_file) => {
                if let Err(err) = bak_file
                    .write_all(original_raw)
                    .and_then(|()| bak_file.flush())
                    .and_then(|()| bak_file.sync_all())
                {
                    drop(bak_file);
                    let _ = fs::remove_file(&candidate);
                    return Err(StorageError::io(
                        format!("failed writing WAL pre-truncation backup {:?}", candidate),
                        err,
                    ));
                }
                return Ok(candidate);
            }
            Err(err) if err.kind() == std::io::ErrorKind::AlreadyExists => continue,
            Err(err) => {
                return Err(StorageError::io(
                    format!("failed creating WAL pre-truncation backup {:?}", candidate),
                    err,
                ));
            }
        }
    }
    Err(StorageError::io(
        format!("exhausted unique backup filenames for WAL {:?}", wal_path),
        std::io::Error::new(
            std::io::ErrorKind::AlreadyExists,
            "too many pre-truncation WAL backups for the same timestamp",
        ),
    ))
}

fn format_wal_truncation_log(
    wal_path: &Path,
    backup_path: &Path,
    discarded_bytes: u64,
    valid_end_offset: u64,
) -> String {
    format!(
        "[rspreadsheet-server] Truncating {discarded_bytes} trailing corrupt/incomplete byte(s) from WAL {:?} at offset {valid_end_offset} (pre-truncation backup saved to {:?}).",
        wal_path, backup_path
    )
}

fn write_wal_header(file: &mut File, created_unix_ms: u64, path: &Path) -> Result<(), StorageError> {
    let mut header = [0u8; WAL_HEADER_BYTES];
    header[0..6].copy_from_slice(&RSWAL_MAGIC);
    header[6..8].copy_from_slice(&0u16.to_le_bytes());
    header[8..16].copy_from_slice(&created_unix_ms.to_le_bytes());
    let crc = crc32fast::hash(&header[0..16]);
    header[16..20].copy_from_slice(&crc.to_le_bytes());

    file.write_all(&header)
        .and_then(|()| file.flush())
        .and_then(|()| file.sync_all())
        .map_err(|e| StorageError::io(format!("failed to write WAL header {:?}", path), e))
}

fn verify_wal_header(header: &[u8], path: &Path) -> Result<u64, StorageError> {
    if header.len() != WAL_HEADER_BYTES || header[0..6] != RSWAL_MAGIC {
        return Err(StorageError::CorruptedWalHeader {
            path: path.display().to_string(),
            reason: "magic bytes do not match RSWAL\\x01".to_string(),
        });
    }
    let flags = u16::from_le_bytes([header[6], header[7]]);
    if flags != 0 {
        return Err(StorageError::CorruptedWalHeader {
            path: path.display().to_string(),
            reason: format!("unsupported WAL header flags 0x{flags:04x}"),
        });
    }
    let ts_bytes: [u8; 8] = [
        header[8], header[9], header[10], header[11], header[12], header[13], header[14],
        header[15],
    ];
    let expected_crc = u32::from_le_bytes([header[16], header[17], header[18], header[19]]);
    let actual_crc = crc32fast::hash(&header[0..16]);
    if actual_crc != expected_crc {
        return Err(StorageError::CorruptedWalHeader {
            path: path.display().to_string(),
            reason: format!(
                "header CRC-32 mismatch: expected {expected_crc:#010x}, got {actual_crc:#010x}"
            ),
        });
    }
    Ok(u64::from_le_bytes(ts_bytes))
}

fn compute_record_crc32(kind_tag: u8, timestamp_ms: u64, payload_len: u32, payload: &[u8]) -> u32 {
    let mut hasher = Hasher::new();
    hasher.update(&[kind_tag]);
    hasher.update(&timestamp_ms.to_le_bytes());
    hasher.update(&payload_len.to_le_bytes());
    hasher.update(payload);
    hasher.finalize()
}

fn append_file_suffix(path: &Path, suffix: &str) -> PathBuf {
    let mut os: OsString = path.as_os_str().to_os_string();
    os.push(suffix);
    PathBuf::from(os)
}

fn is_retryable_fs_lock_error(err: &std::io::Error) -> bool {
    if err.kind() == std::io::ErrorKind::PermissionDenied {
        return true;
    }
    #[cfg(windows)]
    {
        // ERROR_ACCESS_DENIED (5) or ERROR_SHARING_VIOLATION (32).
        matches!(err.raw_os_error(), Some(5 | 32))
    }
    #[cfg(not(windows))]
    {
        false
    }
}

pub(crate) fn atomic_rename_for_server(from: &Path, to: &Path) -> Result<(), StorageError> {
    atomic_rename_with_retry(from, to)
}

fn atomic_rename_with_retry(from: &Path, to: &Path) -> Result<(), StorageError> {
    const MAX_ATTEMPTS: usize = 8;
    let mut last_err: Option<std::io::Error> = None;
    for attempt in 0..MAX_ATTEMPTS {
        match fs::rename(from, to) {
            Ok(()) => return Ok(()),
            Err(err) => {
                let retryable = is_retryable_fs_lock_error(&err);
                last_err = Some(err);
                if !retryable || attempt + 1 == MAX_ATTEMPTS {
                    break;
                }
                thread::sleep(Duration::from_millis(15 * (attempt as u64 + 1)));
            }
        }
    }
    let err = last_err.unwrap_or_else(|| {
        std::io::Error::other("atomic rename failed without OS error")
    });
    Err(StorageError::io(
        format!("failed atomic rename {:?} -> {:?}", from, to),
        err,
    ))
}

/// Computes total bytes occupied inside `dir` strictly by server/room-managed persistence files:
/// - WAL & checkpoint state files (`<room>.rswal`, `<room>.rswal.compact.tmp`,
///   `<room>.rswal.corrupt-*.bak`, `<room>.rscp`, `<room>.rscp.tmp`) for valid `room_id`s.
/// - Managed room workbook files (`<room>.xlsx`, `<room>.xlsx.bak`, `<room>.xlsx.tmp`,
///   `<room>.xlsx.bak.tmp`) ONLY for `<room>`s that have an authoritative `.rswal`/`.rscp` room
///   artifact in `dir` (ignoring foreign `.mp4`/`.iso` files and unrelated `.xlsx` files).
/// - Optionally excludes `exclude_target_xlsx`'s 4-file `.xlsx` family so `atomic_save_xlsx_for_room`
///   can account for the target workbook's projected `.xlsx` + `.xlsx.bak` footprint without double-counting.
pub(crate) fn compute_managed_dir_bytes(
    dir: &Path,
    exclude_target_xlsx: Option<&Path>,
) -> Result<u64, StorageError> {
    if !dir.exists() {
        return Ok(0);
    }

    let excluded_names: Option<[String; 4]> = exclude_target_xlsx.and_then(|excl| {
        let excl_parent = excl.parent().filter(|p| !p.as_os_str().is_empty());
        let same_dir = match excl_parent {
            Some(parent) => {
                parent == dir
                    || match (fs::canonicalize(parent), fs::canonicalize(dir)) {
                        (Ok(a), Ok(b)) => a == b,
                        _ => false,
                    }
            }
            None => false,
        };
        if !same_dir {
            return None;
        }
        let base = excl.file_name()?.to_str()?;
        Some([
            base.to_owned(),
            format!("{base}.bak"),
            format!("{base}.tmp"),
            format!("{base}.bak.tmp"),
        ])
    });

    let rd = fs::read_dir(dir)
        .map_err(|e| StorageError::io(format!("failed reading directory {:?}", dir), e))?;
    let mut total = 0u64;
    let mut managed_rooms: HashSet<String> = HashSet::new();
    let mut candidate_xlsx_files: Vec<(String, u64)> = Vec::new();

    for entry_res in rd {
        let entry = entry_res
            .map_err(|e| StorageError::io(format!("failed reading entry in {:?}", dir), e))?;
        let Ok(meta) = entry.metadata() else {
            continue;
        };
        if !meta.is_file() {
            continue;
        }
        let raw_name = entry.file_name();
        let Some(name) = raw_name.to_str() else {
            continue;
        };

        if let Some(ref excl_set) = excluded_names {
            let is_excluded = excl_set.iter().any(|cand| {
                if cfg!(windows) {
                    cand.eq_ignore_ascii_case(name)
                } else {
                    cand == name
                }
            });
            if is_excluded {
                continue;
            }
        }

        if let Some(room) = classify_server_state_filename(name) {
            total = total.saturating_add(meta.len());
            managed_rooms.insert(room.to_ascii_lowercase());
        } else if let Some(room) = classify_candidate_xlsx_filename(name) {
            candidate_xlsx_files.push((room.to_ascii_lowercase(), meta.len()));
        }
    }

    for (room_lower, len) in candidate_xlsx_files {
        if managed_rooms.contains(&room_lower) {
            total = total.saturating_add(len);
        }
    }

    Ok(total)
}

fn classify_server_state_filename(name: &str) -> Option<&str> {
    let room = if let Some(r) = name.strip_suffix(".rswal.compact.tmp") {
        Some(r)
    } else if let Some(r) = name.strip_suffix(".rswal") {
        Some(r)
    } else if let Some(r) = name.strip_suffix(".rscp.tmp") {
        Some(r)
    } else if let Some(r) = name.strip_suffix(".rscp") {
        Some(r)
    } else if let Some((r, tail)) = name.split_once(".rswal.corrupt-") {
        (tail.len() > ".bak".len() && tail.ends_with(".bak")).then_some(r)
    } else {
        None
    }?;
    validate_room_id(room).ok().map(|()| room)
}

fn classify_candidate_xlsx_filename(name: &str) -> Option<&str> {
    let room = name
        .strip_suffix(".xlsx.bak.tmp")
        .or_else(|| name.strip_suffix(".xlsx.bak"))
        .or_else(|| name.strip_suffix(".xlsx.tmp"))
        .or_else(|| name.strip_suffix(".xlsx"))?;
    validate_room_id(room).ok().map(|()| room)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn wal_truncation_log_names_discarded_bytes_and_backup_path() {
        let wal = Path::new("/data/budget.rswal");
        let bak = Path::new("/data/budget.rswal.corrupt-1750000000000.bak");
        let line = format_wal_truncation_log(wal, bak, 23, 5520);
        assert!(line.contains("23"));
        assert!(line.contains("budget.rswal"));
        assert!(line.contains("budget.rswal.corrupt-1750000000000.bak"));
        assert!(line.contains("5520"));
    }

    #[test]
    fn trailing_scan_fails_closed_when_hash_budget_exhausted() {
        // Construct a buffer with a candidate record header (`kind=0x01`, `len=10`, bogus CRC)
        // at offset 0 and invoke `scan_for_trailing_committed_record` with a tiny `0`-byte budget:
        // it MUST return `BudgetExhausted` (fail CLOSED), never `NoneFound`!
        let mut buf = vec![0u8; WAL_RECORD_HEADER_BYTES + 10];
        buf[0] = WalRecordKind::RsopDelta as u8;
        buf[9..13].copy_from_slice(&10u32.to_le_bytes());
        buf[WAL_RECORD_HEADER_BYTES..WAL_RECORD_HEADER_BYTES + 5].copy_from_slice(&RSOP_V1_MAGIC);

        let res = scan_for_trailing_committed_record(&buf, 0, None, true, 0);
        assert_eq!(res, TrailingRecordScan::BudgetExhausted);
    }
}
