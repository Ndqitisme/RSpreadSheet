//! Shared RAII temporary directory guard for `rspreadsheet-server` integration tests.
//! Retries transient Windows file-handle locks and emits a visible warning if cleanup fails.

#![allow(dead_code)]

use std::env;
use std::fs;
use std::io;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::time::Duration;

use rspreadsheet_server::unix_now_ms;

static TEMP_DIR_COUNTER: AtomicU64 = AtomicU64::new(1);

/// RAII temporary directory guard that deletes ONLY the directory it created on drop.
pub struct TempDirGuard {
    path: PathBuf,
}

impl TempDirGuard {
    pub fn new(prefix: &str) -> io::Result<Self> {
        let seq = TEMP_DIR_COUNTER.fetch_add(1, Ordering::Relaxed);
        let pid = std::process::id();
        let now = unix_now_ms();
        let dir = env::temp_dir().join(format!("rspreadsheet-test-{prefix}-{pid}-{now}-{seq}"));
        fs::create_dir_all(&dir)?;
        Ok(Self { path: dir })
    }

    pub fn must_new(prefix: &str) -> Self {
        Self::new(prefix).expect("create test temp directory")
    }

    pub fn path(&self) -> &Path {
        &self.path
    }
}

impl Drop for TempDirGuard {
    fn drop(&mut self) {
        if !self.path.exists() {
            return;
        }
        let mut last_err: Option<io::Error> = None;
        for attempt in 0..20u32 {
            match fs::remove_dir_all(&self.path) {
                Ok(()) => return,
                Err(err) if err.kind() == io::ErrorKind::NotFound => return,
                Err(err) => {
                    last_err = Some(err);
                    std::thread::yield_now();
                    if attempt < 19 {
                        let delay_ms = (15 * u64::from(attempt + 1)).min(100);
                        std::thread::sleep(Duration::from_millis(delay_ms));
                    }
                }
            }
        }
        if let Some(err) = last_err {
            eprintln!(
                "[TempDirGuard] failed to remove {:?} after retries: {err}",
                self.path
            );
        }
    }
}
