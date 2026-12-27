//! Regression tests for Bug 4:
//! Mid-file `.rswal` corruption (bad length larger/smaller, bad record type, bad CRC/payload)
//! must NEVER silently truncate valid trailing records; genuine torn tails from power loss
//! must auto-recover after backing up the pre-truncation `.rswal` and logging discarded bytes.

use std::env;
use std::fs::{self, OpenOptions};
use std::io::Write;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::time::Duration;

use rspreadsheet_collab::{CollabReplica, LocalMutation};
use rspreadsheet_model::{CellValue, SheetId, SheetStore, StyleId, Workbook};
use rspreadsheet_server::{
    StorageError, StorageLimits, WAL_HEADER_BYTES, WAL_RECORD_HEADER_BYTES, WalFile, WalRecordKind,
    unix_now_ms,
};

static COUNTER: AtomicU64 = AtomicU64::new(1);

struct TempDirGuard {
    path: PathBuf,
}

impl TempDirGuard {
    fn new(prefix: &str) -> Result<Self, Box<dyn std::error::Error>> {
        let seq = COUNTER.fetch_add(1, Ordering::Relaxed);
        let dir = env::temp_dir().join(format!(
            "rspreadsheet-bug4-{prefix}-{}-{}-{seq}",
            std::process::id(),
            unix_now_ms()
        ));
        fs::create_dir_all(&dir)?;
        Ok(Self { path: dir })
    }

    fn path(&self) -> &Path {
        &self.path
    }
}

impl Drop for TempDirGuard {
    fn drop(&mut self) {
        for attempt in 0..6 {
            if !self.path.exists() || fs::remove_dir_all(&self.path).is_ok() {
                return;
            }
            if attempt < 5 {
                std::thread::sleep(Duration::from_millis(20 * (attempt + 1)));
            }
        }
    }
}

struct SeededWal {
    path: PathBuf,
    offsets: Vec<usize>,
    bytes: Vec<u8>,
}

/// Writes `count` distinct valid WAL records and returns the path, record start offsets, and raw bytes.
fn write_wal_with_records(
    dir: &Path,
    name: &str,
    count: usize,
    base_ts: u64,
) -> Result<SeededWal, Box<dyn std::error::Error>> {
    let wal_path = dir.join(format!("{name}.rswal"));
    let (mut wal, _) = WalFile::open_or_recover(&wal_path, StorageLimits::default(), base_ts)?;
    let mut offsets = Vec::with_capacity(count);
    for i in 0..count {
        offsets.push(usize::try_from(wal.current_len())?);
        let payload = format!("wal-committed-record-{i:04}-payload-data").into_bytes();
        wal.append_and_sync(WalRecordKind::RsopDelta, &payload, base_ts + i as u64 + 1)?;
    }
    wal.close()?;
    let bytes = fs::read(&wal_path)?;
    assert_eq!(offsets[0], WAL_HEADER_BYTES);
    Ok(SeededWal {
        path: wal_path,
        offsets,
        bytes,
    })
}

#[test]
fn test_bug4_mid_file_bad_length_larger_refuses_truncation()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("bad-len-larger")?;
    let t0 = 1_750_000_000_000u64;
    let SeededWal {
        path: wal_path,
        offsets,
        bytes: mut corrupted,
    } = write_wal_with_records(tmp.path(), "len_big", 100, t0)?;

    // Record #6 (0-based index 5): flip high byte of `payload_len` (offset + 12) so length >> file size.
    let rec6 = offsets[5];
    corrupted[rec6 + 12] ^= 0x01;
    fs::write(&wal_path, &corrupted)?;

    let res = WalFile::open_or_recover(&wal_path, StorageLimits::default(), t0 + 10_000);
    let after_bytes = fs::read(&wal_path)?;
    assert!(
        matches!(res, Err(StorageError::CorruptedWalHeader { .. })),
        "bad length (larger) in record #6 with 94 valid trailing records MUST fail cleanly, got {res:?} (disk len {} -> {})",
        corrupted.len(),
        after_bytes.len()
    );
    assert_eq!(
        after_bytes, corrupted,
        "mid-file bad length (larger) MUST NOT truncate .rswal"
    );
    Ok(())
}

#[test]
fn test_bug4_mid_file_bad_length_smaller_refuses_truncation()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("bad-len-smaller")?;
    let t0 = 1_750_000_000_000u64;
    let SeededWal {
        path: wal_path,
        offsets,
        bytes: mut corrupted,
    } = write_wal_with_records(tmp.path(), "len_small", 100, t0)?;

    // Record #6 (0-based index 5): shrink `payload_len` low byte (offset + 9) from 38 to 4 so
    // `record_end` lands mid-payload instead of at record #7's boundary!
    let rec6 = offsets[5];
    corrupted[rec6 + 9] = 4;
    fs::write(&wal_path, &corrupted)?;

    let res = WalFile::open_or_recover(&wal_path, StorageLimits::default(), t0 + 10_000);
    let after_bytes = fs::read(&wal_path)?;
    assert!(
        matches!(res, Err(StorageError::CorruptedWalHeader { .. })),
        "bad length (smaller) in record #6 with 94 valid trailing records MUST fail cleanly, got {res:?} (disk len {} -> {})",
        corrupted.len(),
        after_bytes.len()
    );
    assert_eq!(
        after_bytes, corrupted,
        "mid-file bad length (smaller) MUST NOT truncate .rswal"
    );
    Ok(())
}

#[test]
fn test_bug4_mid_file_bad_record_type_refuses_truncation()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("bad-type")?;
    let t0 = 1_750_000_000_000u64;
    let SeededWal {
        path: wal_path,
        offsets,
        bytes: mut corrupted,
    } = write_wal_with_records(tmp.path(), "bad_type", 100, t0)?;

    // Record #6 (0-based index 5): corrupt 1 byte of record type tag (offset + 0: 0x01 -> 0x7E).
    let rec6 = offsets[5];
    corrupted[rec6] = 0x7E;
    fs::write(&wal_path, &corrupted)?;

    let res = WalFile::open_or_recover(&wal_path, StorageLimits::default(), t0 + 10_000);
    let after_bytes = fs::read(&wal_path)?;
    assert!(
        matches!(res, Err(StorageError::CorruptedWalHeader { .. })),
        "bad record type in record #6 with 94 valid trailing records MUST fail cleanly, got {res:?} (disk len {} -> {})",
        corrupted.len(),
        after_bytes.len()
    );
    assert_eq!(
        after_bytes, corrupted,
        "mid-file bad record type MUST NOT truncate .rswal"
    );
    Ok(())
}

#[test]
fn test_bug4_mid_file_bad_crc_and_payload_refuse_truncation()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("bad-crc")?;
    let t0 = 1_750_000_000_000u64;

    // Case 1: flip 1 byte of CRC-32 in record #6
    {
        let SeededWal {
            path: wal_path,
            offsets,
            bytes: mut corrupted,
        } = write_wal_with_records(tmp.path(), "bad_crc", 100, t0)?;
        let rec6 = offsets[5];
        corrupted[rec6 + 13] ^= 0xFF;
        fs::write(&wal_path, &corrupted)?;

        let res = WalFile::open_or_recover(&wal_path, StorageLimits::default(), t0 + 10_000);
        let after_bytes = fs::read(&wal_path)?;
        assert!(
            matches!(res, Err(StorageError::CorruptedWalHeader { .. })),
            "bad CRC in record #6 MUST fail cleanly, got {res:?}"
        );
        assert_eq!(after_bytes, corrupted, "mid-file bad CRC MUST NOT truncate .rswal");
    }

    // Case 2: flip 1 byte of payload in record #6
    {
        let SeededWal {
            path: wal_path,
            offsets,
            bytes: mut corrupted,
        } = write_wal_with_records(tmp.path(), "bad_payload", 100, t0)?;
        let rec6 = offsets[5];
        corrupted[rec6 + WAL_RECORD_HEADER_BYTES] ^= 0x01;
        fs::write(&wal_path, &corrupted)?;

        let res = WalFile::open_or_recover(&wal_path, StorageLimits::default(), t0 + 10_000);
        let after_bytes = fs::read(&wal_path)?;
        assert!(
            matches!(res, Err(StorageError::CorruptedWalHeader { .. })),
            "bad payload in record #6 MUST fail cleanly, got {res:?}"
        );
        assert_eq!(
            after_bytes, corrupted,
            "mid-file bad payload MUST NOT truncate .rswal"
        );
    }

    Ok(())
}

#[test]
fn test_bug4_genuine_torn_tail_auto_recovers_and_backs_up_original_wal()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("torn-tail-bak")?;
    let t0 = 1_750_000_000_000u64;
    let SeededWal {
        path: wal_path,
        bytes: clean_bytes,
        ..
    } = write_wal_with_records(tmp.path(), "power_loss", 100, t0)?;

    // Append a genuine incomplete trailing record #101 (23 bytes: header claiming 500B payload + 6B).
    let mut torn = Vec::new();
    torn.push(0x01u8);
    torn.extend_from_slice(&(t0 + 200).to_le_bytes());
    torn.extend_from_slice(&500u32.to_le_bytes());
    torn.extend_from_slice(&0xDEAD_BEEFu32.to_le_bytes());
    torn.extend_from_slice(&[0x11, 0x22, 0x33, 0x44, 0x55, 0x66]);
    {
        let mut f = OpenOptions::new().append(true).open(&wal_path)?;
        f.write_all(&torn)?;
        f.sync_all()?;
    }
    let pre_truncation_bytes = fs::read(&wal_path)?;
    assert_eq!(pre_truncation_bytes.len(), clean_bytes.len() + torn.len());

    let (mut wal, rec) = WalFile::open_or_recover(&wal_path, StorageLimits::default(), t0 + 5_000)?;
    assert_eq!(rec.entries.len(), 100);
    assert_eq!(rec.truncated_tail_bytes, torn.len() as u64);
    assert_eq!(rec.valid_end_offset, clean_bytes.len() as u64);
    wal.close()?;

    // Recovered `.rswal` matches clean 100-record prefix.
    assert_eq!(fs::read(&wal_path)?, clean_bytes);

    // Pre-truncation backup file MUST exist in the same directory with exact original bytes!
    let reported_bak = rec
        .backup_path
        .as_ref()
        .ok_or("WalRecovery.backup_path must be Some after tail truncation")?;
    assert!(reported_bak.exists());
    assert_eq!(
        fs::read(reported_bak)?,
        pre_truncation_bytes,
        "backup file must contain exact byte-for-byte pre-truncation .rswal"
    );

    let mut backups = Vec::new();
    for entry in fs::read_dir(tmp.path())? {
        let p = entry?.path();
        if p != wal_path
            && p.file_name()
                .and_then(|n| n.to_str())
                .is_some_and(|n| n.starts_with("power_loss.rswal") && n.ends_with(".bak"))
        {
            backups.push(p);
        }
    }
    assert_eq!(
        backups.len(),
        1,
        "expected exactly 1 pre-truncation .rswal backup file, found {backups:?}"
    );
    assert_eq!(&backups[0], reported_bak);

    // Repeat a second torn tail at the EXACT same `now_ms` (invalid type tag at EOF) ->
    // MUST create a second unique backup without overwriting the first!
    let torn2 = [0xFFu8; 20];
    {
        let mut f = OpenOptions::new().append(true).open(&wal_path)?;
        f.write_all(&torn2)?;
        f.sync_all()?;
    }
    let pre_truncation2 = fs::read(&wal_path)?;
    let (mut wal2, rec2) = WalFile::open_or_recover(&wal_path, StorageLimits::default(), t0 + 5_000)?;
    assert_eq!(rec2.entries.len(), 100);
    assert_eq!(rec2.truncated_tail_bytes, torn2.len() as u64);
    let reported_bak2 = rec2
        .backup_path
        .as_ref()
        .ok_or("second recovery must also record backup_path")?;
    assert_ne!(reported_bak2, reported_bak, "second backup must have unique filename");
    assert_eq!(fs::read(reported_bak2)?, pre_truncation2);
    assert_eq!(fs::read(reported_bak)?, pre_truncation_bytes, "first backup must remain intact");
    wal2.close()?;

    Ok(())
}

#[test]
fn test_bug4_torn_initial_header_backs_up_before_reset()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("torn-init-hdr")?;
    let t0 = 1_750_000_000_000u64;
    let wal_path = tmp.path().join("init_crash.rswal");
    let partial_magic = b"RSWA";
    fs::write(&wal_path, partial_magic)?;

    let (mut wal, rec) = WalFile::open_or_recover(&wal_path, StorageLimits::default(), t0)?;
    assert!(rec.entries.is_empty());
    assert_eq!(rec.truncated_tail_bytes, partial_magic.len() as u64);
    assert_eq!(rec.valid_end_offset, WAL_HEADER_BYTES as u64);
    let bak = rec
        .backup_path
        .as_ref()
        .ok_or("torn initial header reset must back up original bytes before set_len(0)")?;
    assert_eq!(fs::read(bak)?, partial_magic);
    wal.close()?;

    Ok(())
}

struct RealisticWal {
    path: PathBuf,
    first_record_offset: usize,
    raw: Vec<u8>,
}

/// Builds a realistic `.rswal` containing a 1,500-cell `RSSN v2` `CompactedSnapshot` (~86 KB) as
/// record #1 followed by 99 real `RSOP v1` `RsopDelta` records.
fn write_realistic_snapshot_plus_deltas_wal(
    dir: &Path,
    name: &str,
    base_ts: u64,
) -> Result<RealisticWal, Box<dyn std::error::Error>> {
    let mut wb = Workbook::empty();
    let mut sh = SheetStore::with_dimensions(SheetId(0), "Ledger", 150, 10);
    let rids: Vec<_> = sh.rows.iter().map(|(_, id)| id).collect();
    let cids: Vec<_> = sh.cols.iter().map(|(_, id)| id).collect();
    for (r, &rid) in rids.iter().enumerate() {
        for (c, &cid) in cids.iter().enumerate() {
            sh.set_cell(
                rid,
                cid,
                CellValue::Number((r * 10 + c) as f64),
                None,
                StyleId::DEFAULT,
            );
        }
    }
    wb.push_sheet(sh)?;

    let mut rep = CollabReplica::new(1);
    rep.bootstrap_from_workbook(&wb, base_ts);
    let snap_bytes = rep.export_compacted_snapshot(&wb);
    assert!(
        snap_bytes.len() > 70_000,
        "expected ~86 KB RSSN v2 snapshot for 1,500 cells, got {} B",
        snap_bytes.len()
    );

    let wal_path = dir.join(format!("{name}.rswal"));
    let (mut wal, _) = WalFile::open_or_recover(&wal_path, StorageLimits::default(), base_ts)?;
    let rec1_offset = usize::try_from(wal.current_len())?;
    wal.append_and_sync(WalRecordKind::CompactedSnapshot, &snap_bytes, base_ts + 1)?;

    for i in 0..99u64 {
        let sv = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(
                SheetId(0),
                rids[(i as usize) % rids.len()],
                cids[(i as usize) % cids.len()],
                format!("delta-{i:03}"),
            ),
            base_ts + 10 + i,
        )?;
        let delta = rep.export_delta_since(&sv)?;
        wal.append_and_sync(WalRecordKind::RsopDelta, &delta, base_ts + 10 + i)?;
    }
    wal.close()?;
    let raw = fs::read(&wal_path)?;
    Ok(RealisticWal {
        path: wal_path,
        first_record_offset: rec1_offset,
        raw,
    })
}

#[test]
fn test_bug4_realistic_compacted_snapshot_plus_99_deltas_refuses_truncation_on_all_corruption_modes()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("realistic-snap-deltas")?;
    let t0 = 1_750_000_000_000u64;

    type CorruptFn = fn(&mut Vec<u8>, usize);
    let modes: [(&str, CorruptFn); 5] = [
        ("bad_type", |buf, off| {
            buf[off] = 0x7E;
        }),
        ("bad_len_larger", |buf, off| {
            buf[off + 12] ^= 0x01;
        }),
        ("bad_len_smaller", |buf, off| {
            buf[off + 9] = 8;
            buf[off + 10] = 0;
            buf[off + 11] = 0;
            buf[off + 12] = 0;
        }),
        ("bad_crc", |buf, off| {
            buf[off + 13] ^= 0xFF;
        }),
        ("bad_len_larger_plus_torn_eof", |buf, off| {
            buf[off + 12] ^= 0x01;
            buf.extend_from_slice(&[0x01, 0xAA, 0xBB, 0xCC, 0xDD, 0xEE, 0xFF, 0x42]);
        }),
    ];

    for (label, corrupt_fn) in modes {
        let seeded = write_realistic_snapshot_plus_deltas_wal(tmp.path(), label, t0)?;
        let mut corrupted = seeded.raw;
        corrupt_fn(&mut corrupted, seeded.first_record_offset);
        fs::write(&seeded.path, &corrupted)?;

        let res = WalFile::open_or_recover(&seeded.path, StorageLimits::default(), t0 + 10_000);
        let after_bytes = fs::read(&seeded.path)?;
        assert!(
            matches!(res, Err(StorageError::CorruptedWalHeader { .. })),
            "{label}: corrupting 86 KB CompactedSnapshot with 99 trailing RsopDeltas MUST refuse truncation, got {res:?} (len {} -> {})",
            corrupted.len(),
            after_bytes.len()
        );
        assert_eq!(
            after_bytes, corrupted,
            "{label}: .rswal MUST remain byte-for-byte intact when trailing valid deltas exist"
        );
    }

    Ok(())
}

#[test]
fn test_bug4_genuine_large_torn_rsop_delta_tail_auto_recovers_with_backup()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("large-torn-rsop")?;
    let t0 = 1_750_000_000_000u64;

    // Build a valid WAL with 10 committed real `RsopDelta` records.
    let mut wb = Workbook::empty();
    let sh = SheetStore::with_dimensions(SheetId(0), "Sheet1", 200, 10);
    let rids: Vec<_> = sh.rows.iter().map(|(_, id)| id).collect();
    let cids: Vec<_> = sh.cols.iter().map(|(_, id)| id).collect();
    wb.push_sheet(sh)?;

    let mut rep = CollabReplica::new(1);
    rep.bootstrap_from_workbook(&wb, t0);

    let wal_path = tmp.path().join("large_torn.rswal");
    let (mut wal, _) = WalFile::open_or_recover(&wal_path, StorageLimits::default(), t0)?;
    for i in 0..10u64 {
        let sv = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(SheetId(0), rids[i as usize], cids[0], format!("ok-{i}")),
            t0 + 10 + i,
        )?;
        let delta = rep.export_delta_since(&sv)?;
        wal.append_and_sync(WalRecordKind::RsopDelta, &delta, t0 + 10 + i)?;
    }
    wal.close()?;
    let clean_bytes = fs::read(&wal_path)?;

    // Build a large real `RsopDelta` (> 80 KB across 2,000 cells) and append ONLY the first
    // ~60 KB of it at EOF to simulate power loss mid-write of a large batch paste!
    let sv_big = rep.encode_state_vector();
    for (r, &rid) in rids.iter().enumerate() {
        for (c, &cid) in cids.iter().enumerate() {
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::set_cell_value(
                    SheetId(0),
                    rid,
                    cid,
                    format!("paste-r{r:03}-c{c:02}"),
                ),
                t0 + 1_000 + (r * 10 + c) as u64,
            )?;
        }
    }
    let full_big_delta = rep.export_delta_since(&sv_big)?;
    assert!(
        full_big_delta.len() > 80_000,
        "expected >80 KB real RsopDelta, got {} B",
        full_big_delta.len()
    );
    let partial_len = 60_000usize;
    let mut torn_record = Vec::with_capacity(WAL_RECORD_HEADER_BYTES + partial_len);
    torn_record.push(WalRecordKind::RsopDelta as u8);
    torn_record.extend_from_slice(&(t0 + 5_000).to_le_bytes());
    torn_record.extend_from_slice(&(full_big_delta.len() as u32).to_le_bytes());
    torn_record.extend_from_slice(&0x1234_5678u32.to_le_bytes());
    torn_record.extend_from_slice(&full_big_delta[..partial_len]);
    {
        let mut f = OpenOptions::new().append(true).open(&wal_path)?;
        f.write_all(&torn_record)?;
        f.sync_all()?;
    }
    let pre_truncation = fs::read(&wal_path)?;

    let (mut recovered_wal, rec) =
        WalFile::open_or_recover(&wal_path, StorageLimits::default(), t0 + 9_000)?;
    assert_eq!(rec.entries.len(), 10);
    assert_eq!(rec.truncated_tail_bytes, torn_record.len() as u64);
    assert_eq!(rec.valid_end_offset, clean_bytes.len() as u64);
    let bak = rec
        .backup_path
        .as_ref()
        .ok_or("large torn RsopDelta tail recovery must create backup")?;
    assert_eq!(fs::read(bak)?, pre_truncation);
    recovered_wal.close()?;
    assert_eq!(fs::read(&wal_path)?, clean_bytes);

    Ok(())
}

