//! Crash-safe atomic file writer using a sibling temporary file, `sync_all()`, and atomic rename.

use std::fs::{self, OpenOptions};
use std::io::{self, Write};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::thread;
use std::time::{Duration, SystemTime, UNIX_EPOCH};

static TEMP_FILE_COUNTER: AtomicU64 = AtomicU64::new(1);

const MAX_CREATE_ATTEMPTS: u32 = 16;
const MAX_RENAME_ATTEMPTS: usize = 4;

/// Atomically writes `bytes` to `target_path` so power loss, crashes, or sharing violations
/// mid-write never truncate or corrupt an existing destination file:
///
/// 1. Resolves existing symlinks so writing through a symlink updates its target file atomically.
/// 2. Ensures the parent directory exists and checks destination read-only / attribute metadata.
/// 3. Creates a short-named sibling temporary file (`.~rs-<pid>-<nonce>.tmp`) on the same
///    filesystem/volume, writes all bytes, and flushes to stable storage via [`std::fs::File::sync_all`].
/// 4. Atomically replaces the destination via [`std::fs::rename`], always removing the temporary
///    file if any write, sync, or rename step fails.
pub fn atomic_write_file(target_path: impl AsRef<Path>, bytes: &[u8]) -> io::Result<()> {
    atomic_write_file_inner(target_path.as_ref(), bytes, None)
}

type PreRenameHook<'a> = &'a dyn Fn(&Path) -> io::Result<()>;

#[cfg(test)]
pub(crate) fn atomic_write_file_with_pre_rename_hook(
    target_path: &Path,
    bytes: &[u8],
    hook: PreRenameHook<'_>,
) -> io::Result<()> {
    atomic_write_file_inner(target_path, bytes, Some(hook))
}

fn atomic_write_file_inner(
    raw_target: &Path,
    bytes: &[u8],
    pre_rename_hook: Option<PreRenameHook<'_>>,
) -> io::Result<()> {
    if raw_target.as_os_str().is_empty() {
        return Err(io::Error::new(
            io::ErrorKind::InvalidInput,
            "target file path must not be empty",
        ));
    }

    let resolved_target = resolve_symlink_target_if_existing(raw_target)?;
    let parent = resolved_target
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));

    fs::create_dir_all(parent)?;

    let existing_meta = match fs::metadata(&resolved_target) {
        Ok(meta) => {
            if meta.is_dir() {
                return Err(io::Error::new(
                    io::ErrorKind::IsADirectory,
                    "target path refers to a directory",
                ));
            }
            if meta.permissions().readonly() {
                return Err(io::Error::new(
                    io::ErrorKind::PermissionDenied,
                    "destination file is read-only",
                ));
            }
            Some(meta)
        }
        Err(err) if err.kind() == io::ErrorKind::NotFound => None,
        Err(err) => return Err(err),
    };

    let (mut tmp_file, tmp_path) = create_unique_sibling_temp(parent, existing_meta.as_ref())?;

    let write_and_sync = (|| -> io::Result<()> {
        tmp_file.write_all(bytes)?;
        tmp_file.flush()?;
        #[cfg(unix)]
        if let Some(ref meta) = existing_meta {
            let _ = tmp_file.set_permissions(meta.permissions());
        }
        tmp_file.sync_all()?;
        Ok(())
    })();

    drop(tmp_file);

    if let Err(err) = write_and_sync {
        let _ = fs::remove_file(&tmp_path);
        return Err(err);
    }

    if let Some(hook) = pre_rename_hook {
        if let Err(err) = hook(&tmp_path) {
            let _ = fs::remove_file(&tmp_path);
            return Err(err);
        }
    }

    if let Err(err) = rename_with_transient_retry(&tmp_path, &resolved_target) {
        let _ = fs::remove_file(&tmp_path);
        return Err(err);
    }

    #[cfg(unix)]
    if let Ok(dir_handle) = fs::File::open(parent) {
        let _ = dir_handle.sync_all();
    }

    Ok(())
}

fn resolve_symlink_target_if_existing(target: &Path) -> io::Result<PathBuf> {
    match fs::symlink_metadata(target) {
        Ok(meta) if meta.file_type().is_symlink() => fs::canonicalize(target),
        Ok(_) => Ok(target.to_path_buf()),
        Err(err) if err.kind() == io::ErrorKind::NotFound => Ok(target.to_path_buf()),
        Err(err) => Err(err),
    }
}

fn create_unique_sibling_temp(
    parent: &Path,
    existing_meta: Option<&fs::Metadata>,
) -> io::Result<(fs::File, PathBuf)> {
    let pid = std::process::id();
    let nanos = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map_or(0, |d| d.as_nanos() as u64);

    #[cfg(not(windows))]
    let _ = existing_meta;

    for attempt in 0..MAX_CREATE_ATTEMPTS {
        let seq = TEMP_FILE_COUNTER.fetch_add(1, Ordering::Relaxed);
        let token = nanos
            .wrapping_add(seq.wrapping_mul(0x9E37_79B9_7F4A_7C15))
            .wrapping_add(u64::from(attempt));
        // Short 25-char sibling name prevents MAX_PATH / 255-char NTFS component overflow on long filenames.
        let candidate = parent.join(format!(".~rs-{pid:x}-{:08x}.tmp", token as u32));

        let mut opts = OpenOptions::new();
        opts.write(true).create_new(true);

        #[cfg(windows)]
        {
            use std::os::windows::fs::{MetadataExt, OpenOptionsExt};
            const FILE_ATTRIBUTE_HIDDEN: u32 = 0x0000_0002;
            const FILE_ATTRIBUTE_SYSTEM: u32 = 0x0000_0004;
            const FILE_ATTRIBUTE_ARCHIVE: u32 = 0x0000_0020;
            const FILE_ATTRIBUTE_NORMAL: u32 = 0x0000_0080;
            const FILE_ATTRIBUTE_NOT_CONTENT_INDEXED: u32 = 0x0000_2000;
            const PRESERVED_MASK: u32 = FILE_ATTRIBUTE_HIDDEN
                | FILE_ATTRIBUTE_SYSTEM
                | FILE_ATTRIBUTE_ARCHIVE
                | FILE_ATTRIBUTE_NOT_CONTENT_INDEXED;

            let attrs = existing_meta
                .map(|m| m.file_attributes() & PRESERVED_MASK)
                .filter(|&bits| bits != 0)
                .unwrap_or(FILE_ATTRIBUTE_NORMAL);
            opts.attributes(attrs);
        }

        match opts.open(&candidate) {
            Ok(file) => return Ok((file, candidate)),
            Err(err) if err.kind() == io::ErrorKind::AlreadyExists => continue,
            Err(err) => return Err(err),
        }
    }

    Err(io::Error::new(
        io::ErrorKind::AlreadyExists,
        "failed to allocate unique temporary sibling filename for atomic write",
    ))
}

fn is_retryable_rename_error(err: &io::Error) -> bool {
    if err.kind() == io::ErrorKind::PermissionDenied {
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

fn rename_with_transient_retry(from: &Path, to: &Path) -> io::Result<()> {
    let mut last_err: Option<io::Error> = None;
    for attempt in 0..MAX_RENAME_ATTEMPTS {
        match fs::rename(from, to) {
            Ok(()) => return Ok(()),
            Err(err) => {
                let retryable = is_retryable_rename_error(&err);
                last_err = Some(err);
                if !retryable || attempt + 1 == MAX_RENAME_ATTEMPTS {
                    break;
                }
                thread::sleep(Duration::from_millis(15 * (attempt as u64 + 1)));
            }
        }
    }
    Err(last_err.unwrap_or_else(|| io::Error::other("atomic rename failed")))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn pre_rename_failure_cleans_up_temp_file_and_leaves_target_intact() {
        let dir = std::env::temp_dir().join(format!(
            "rspreadsheet_atomic_unit_{}_{}",
            std::process::id(),
            TEMP_FILE_COUNTER.fetch_add(1, Ordering::Relaxed)
        ));
        assert!(fs::create_dir_all(&dir).is_ok());
        let target = dir.join("important.xlsx");
        assert!(fs::write(&target, b"ORIGINAL-BYTES").is_ok());

        let err = atomic_write_file_with_pre_rename_hook(&target, b"NEW-BYTES", &|_tmp| {
            Err(io::Error::other("simulated power loss / pre-rename failure"))
        });
        assert!(err.is_err());
        assert_eq!(fs::read(&target).ok().as_deref(), Some(b"ORIGINAL-BYTES".as_slice()));

        let remaining: Vec<String> = fs::read_dir(&dir)
            .into_iter()
            .flatten()
            .filter_map(Result::ok)
            .map(|e| e.file_name().to_string_lossy().into_owned())
            .collect();
        assert_eq!(remaining, vec!["important.xlsx".to_string()]);
        let _ = fs::remove_dir_all(&dir);
    }
}
