//! Shared headless test helpers for `apps/desktop/tests/*`.
//!
//! Creates isolated per-test directories OUTSIDE `%TEMP%` (under `target/w2b-desktop/test-appdata/`)
//! so `DocumentManager` and `DesktopLanShare` exercise real `%TEMP%` blocking without any
//! test backdoors, and cleans up ONLY the directory created by each test on `Drop`.

#![allow(dead_code)]

use std::env;
use std::fs;
use std::path::{Path, PathBuf};
use std::process::Command;
use std::sync::atomic::{AtomicU64, Ordering};
use std::time::{Duration, SystemTime, UNIX_EPOCH};

use rspreadsheet_io_xls::OLE2_MAGIC;

static TEST_SEQ: AtomicU64 = AtomicU64::new(1);

/// RAII test directory located under `<workspace>/target/w2b-desktop/test-runs/` (outside `%TEMP%`).
pub struct PersistentTestDir {
    path: PathBuf,
}

impl PersistentTestDir {
    pub fn new(prefix: &str) -> Self {
        let seq = TEST_SEQ.fetch_add(1, Ordering::Relaxed);
        let pid = std::process::id();
        let now = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .map(|d| d.as_millis())
            .unwrap_or(0);

        let base = env::var_os("CARGO_TARGET_DIR")
            .map(PathBuf::from)
            .unwrap_or_else(|| {
                PathBuf::from(env!("CARGO_MANIFEST_DIR"))
                    .parent()
                    .and_then(Path::parent)
                    .expect("repo root")
                    .join("target")
                    .join("w2b-desktop")
            });

        let dir = base
            .join("test-runs")
            .join(format!("{prefix}-{pid}-{now}-{seq}"));
        fs::create_dir_all(&dir).expect("create isolated persistent test dir");
        Self { path: dir }
    }

    pub fn path(&self) -> &Path {
        &self.path
    }
}

impl Drop for PersistentTestDir {
    fn drop(&mut self) {
        for attempt in 0..6 {
            if !self.path.exists() || fs::remove_dir_all(&self.path).is_ok() {
                return;
            }
            if attempt < 5 {
                std::thread::sleep(Duration::from_millis(25 * (attempt + 1)));
            }
        }
    }
}

/// Builds a valid multi-sheet OLE2 CFB v3 + BIFF8 `.xls` binary containing Vietnamese UTF-16LE
/// diacritics (`"Công ty TNHH Đại Việt — ệộữẳ"`), leading-zero code (`"0518431563"`), numbers,
/// formula (`=A2+B2`), and merged cells (`A1:C1`).
pub fn build_valid_vietnamese_biff8_xls() -> Vec<u8> {
    let mut sh1 = Vec::new();
    push_biff_record(&mut sh1, 0x0809, &biff8_bof_payload(0x0010));

    let mut dim1 = [0u8; 14];
    dim1[4..8].copy_from_slice(&5u32.to_le_bytes());
    dim1[10..12].copy_from_slice(&4u16.to_le_bytes());
    push_biff_record(&mut sh1, 0x0200, &dim1);

    // Row 0: A1 -> SST[0], D1 -> SST[1]
    for (col, sst_idx) in [(0u16, 0u32), (3u16, 1u32)] {
        let mut ls = [0u8; 10];
        ls[2..4].copy_from_slice(&col.to_le_bytes());
        ls[6..10].copy_from_slice(&sst_idx.to_le_bytes());
        push_biff_record(&mut sh1, 0x00FD, &ls);
    }

    // Row 1: A2 = 125.5, B2 = 374.5
    for (col, val) in [(0u16, 125.5f64), (1u16, 374.5f64)] {
        let mut num = [0u8; 14];
        num[0..2].copy_from_slice(&1u16.to_le_bytes());
        num[2..4].copy_from_slice(&col.to_le_bytes());
        num[6..14].copy_from_slice(&val.to_le_bytes());
        push_biff_record(&mut sh1, 0x0203, &num);
    }

    // Row 2: Formula A3 = `=A2+B2` with cached `500.0`
    {
        let rgce: [u8; 11] = [
            0x44, 0x01, 0x00, 0x00, 0xC0, // PtgRef A2
            0x44, 0x01, 0x00, 0x01, 0xC0, // PtgRef B2
            0x03,                         // PtgAdd
        ];
        let mut fmla = Vec::with_capacity(22 + rgce.len());
        fmla.extend_from_slice(&2u16.to_le_bytes()); // row 2
        fmla.extend_from_slice(&0u16.to_le_bytes()); // col 0
        fmla.extend_from_slice(&0u16.to_le_bytes()); // ixfe 0
        fmla.extend_from_slice(&500.0f64.to_le_bytes());
        fmla.extend_from_slice(&0u16.to_le_bytes());
        fmla.extend_from_slice(&0u32.to_le_bytes());
        fmla.extend_from_slice(&(rgce.len() as u16).to_le_bytes());
        fmla.extend_from_slice(&rgce);
        push_biff_record(&mut sh1, 0x0006, &fmla);
    }

    // Merge A1:C1
    {
        let mut mc = [0u8; 10];
        mc[0..2].copy_from_slice(&1u16.to_le_bytes());
        mc[8..10].copy_from_slice(&2u16.to_le_bytes());
        push_biff_record(&mut sh1, 0x00E5, &mc);
    }
    push_biff_record(&mut sh1, 0x000A, &[]); // EOF

    let build_globals = |sh1_pos: u32| -> Vec<u8> {
        let mut g = Vec::new();
        push_biff_record(&mut g, 0x0809, &biff8_bof_payload(0x0005));
        push_biff_record(&mut g, 0x0042, &1200u16.to_le_bytes()); // UTF-16LE
        push_biff_record(&mut g, 0x0022, &0u16.to_le_bytes()); // 1900 epoch
        push_biff_record(&mut g, 0x00E0, &[0u8; 20]); // XF[0]

        let mut bs = Vec::new();
        bs.extend_from_slice(&sh1_pos.to_le_bytes());
        bs.push(0x00);
        bs.push(0x00);
        push_biff8_short_unicode_str(&mut bs, "Tổng hợp kế toán");
        push_biff_record(&mut g, 0x0085, &bs);

        let mut sst = Vec::new();
        sst.extend_from_slice(&2u32.to_le_bytes());
        sst.extend_from_slice(&2u32.to_le_bytes());
        push_biff8_sst_unicode_str(&mut sst, "Công ty TNHH Đại Việt — ệộữẳ");
        push_biff8_sst_unicode_str(&mut sst, "0518431563");
        push_biff_record(&mut g, 0x00FC, &sst);

        push_biff_record(&mut g, 0x000A, &[]);
        g
    };

    let sh1_off = build_globals(0).len() as u32;
    let mut wb_stream = build_globals(sh1_off);
    wb_stream.extend_from_slice(&sh1);
    wrap_ole2_v3_single_stream("Workbook", &wb_stream)
}

fn push_biff_record(out: &mut Vec<u8>, rec_type: u16, payload: &[u8]) {
    out.extend_from_slice(&rec_type.to_le_bytes());
    out.extend_from_slice(&(payload.len() as u16).to_le_bytes());
    out.extend_from_slice(payload);
}

fn biff8_bof_payload(substream_dt: u16) -> [u8; 16] {
    let mut b = [0u8; 16];
    b[0..2].copy_from_slice(&0x0600u16.to_le_bytes());
    b[2..4].copy_from_slice(&substream_dt.to_le_bytes());
    b[4..6].copy_from_slice(&0x0DBBu16.to_le_bytes());
    b[6..8].copy_from_slice(&0x07CCu16.to_le_bytes());
    b
}

fn push_biff8_short_unicode_str(out: &mut Vec<u8>, s: &str) {
    let units: Vec<u16> = s.encode_utf16().collect();
    out.push(units.len() as u8);
    out.push(0x01);
    for u in units {
        out.extend_from_slice(&u.to_le_bytes());
    }
}

fn push_biff8_sst_unicode_str(out: &mut Vec<u8>, s: &str) {
    let units: Vec<u16> = s.encode_utf16().collect();
    out.extend_from_slice(&(units.len() as u16).to_le_bytes());
    out.push(0x01);
    for u in units {
        out.extend_from_slice(&u.to_le_bytes());
    }
}

fn wrap_ole2_v3_single_stream(stream_name: &str, raw_stream: &[u8]) -> Vec<u8> {
    const SECTOR_SIZE: usize = 512;
    const FREE_SECT: u32 = 0xFFFF_FFFF;
    const END_OF_CHAIN: u32 = 0xFFFF_FFFE;
    const FAT_SECT: u32 = 0xFFFF_FFFD;
    const NO_STREAM: u32 = 0xFFFF_FFFF;

    let stream_len = raw_stream.len().max(4096);
    let num_stream_sectors = stream_len.div_ceil(SECTOR_SIZE);
    let total_file_bytes = (1 + 2 + num_stream_sectors) * SECTOR_SIZE;
    let mut out = vec![0u8; total_file_bytes];

    out[0..8].copy_from_slice(&OLE2_MAGIC);
    out[24..26].copy_from_slice(&0x003Eu16.to_le_bytes());
    out[26..28].copy_from_slice(&0x0003u16.to_le_bytes());
    out[28..30].copy_from_slice(&0xFFFEu16.to_le_bytes());
    out[30..32].copy_from_slice(&9u16.to_le_bytes());
    out[32..34].copy_from_slice(&6u16.to_le_bytes());
    out[44..48].copy_from_slice(&1u32.to_le_bytes());
    out[48..52].copy_from_slice(&1u32.to_le_bytes());
    out[56..60].copy_from_slice(&4096u32.to_le_bytes());
    out[60..64].copy_from_slice(&END_OF_CHAIN.to_le_bytes());
    out[68..72].copy_from_slice(&END_OF_CHAIN.to_le_bytes());
    out[76..80].copy_from_slice(&0u32.to_le_bytes());
    for i in 1..109usize {
        let off = 76 + i * 4;
        out[off..off + 4].copy_from_slice(&FREE_SECT.to_le_bytes());
    }

    let fat_base = SECTOR_SIZE;
    for i in 0..128usize {
        let val = if i == 0 {
            FAT_SECT
        } else if i == 1 {
            END_OF_CHAIN
        } else if i >= 2 && i < 2 + num_stream_sectors {
            if i + 1 < 2 + num_stream_sectors {
                (i + 1) as u32
            } else {
                END_OF_CHAIN
            }
        } else {
            FREE_SECT
        };
        let off = fat_base + i * 4;
        out[off..off + 4].copy_from_slice(&val.to_le_bytes());
    }

    let dir_base = 2 * SECTOR_SIZE;
    write_dir(&mut out[dir_base..dir_base + 128], "Root Entry", 5, 1, END_OF_CHAIN, 0);
    write_dir(
        &mut out[dir_base + 128..dir_base + 256],
        stream_name,
        2,
        NO_STREAM,
        2,
        stream_len as u64,
    );
    for slot in 2..4usize {
        let e = dir_base + slot * 128;
        out[e + 68..e + 72].copy_from_slice(&NO_STREAM.to_le_bytes());
        out[e + 72..e + 76].copy_from_slice(&NO_STREAM.to_le_bytes());
        out[e + 76..e + 80].copy_from_slice(&NO_STREAM.to_le_bytes());
    }

    let data_base = 3 * SECTOR_SIZE;
    out[data_base..data_base + raw_stream.len()].copy_from_slice(raw_stream);
    out
}

fn write_dir(buf: &mut [u8], name: &str, obj_type: u8, child: u32, start_sector: u32, len: u64) {
    const NO_STREAM: u32 = 0xFFFF_FFFF;
    let units: Vec<u16> = name.encode_utf16().collect();
    for (i, &u) in units.iter().enumerate() {
        buf[i * 2..i * 2 + 2].copy_from_slice(&u.to_le_bytes());
    }
    buf[64..66].copy_from_slice(&(((units.len() + 1) * 2) as u16).to_le_bytes());
    buf[66] = obj_type;
    buf[67] = 1;
    buf[68..72].copy_from_slice(&NO_STREAM.to_le_bytes());
    buf[72..76].copy_from_slice(&NO_STREAM.to_le_bytes());
    buf[76..80].copy_from_slice(&child.to_le_bytes());
    buf[116..120].copy_from_slice(&start_sector.to_le_bytes());
    buf[120..128].copy_from_slice(&len.to_le_bytes());
}

/// Joins `desktop-bridge.js` and its modules into one script for the Node harnesses (`join-bridge.mjs`).
pub fn bundle_bridge(ui_dir: &Path, out_dir: &Path) -> PathBuf {
    let script = out_dir.join("desktop-bridge.bundle.js");
    let joined = Command::new("node")
        .arg(Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/common/join-bridge.mjs"))
        .args([ui_dir, &script])
        .status()
        .expect("run node");
    assert!(joined.success(), "join-bridge.mjs failed");
    script
}
