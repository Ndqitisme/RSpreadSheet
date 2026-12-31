//! The user interface compiled into release builds, so `rspreadsheet.exe` runs as a single file.
//! `build.rs` generates the table; debug builds get an empty one and read the workspace instead.

/// `(path below the UI root, DEFLATE data, original size)`, sorted by path.
type Entry = (&'static str, &'static [u8], usize);

include!(concat!(env!("OUT_DIR"), "/embedded_ui.rs"));

/// Whether this executable carries its own user interface.
pub const fn is_available() -> bool {
    !ENTRIES.is_empty()
}

/// Returns the contents of the asset at `path`, such as `assets/core/index.js`.
pub fn read(path: &str) -> Option<Vec<u8>> {
    let index = ENTRIES.binary_search_by(|entry| entry.0.cmp(path)).ok()?;
    let (_, data, size) = ENTRIES[index];
    miniz_oxide::inflate::decompress_to_vec_with_limit(data, size).ok()
}
