//! Pure-Rust Open Packaging Conventions (OPC) ZIP container reader & writer backed by
//! `miniz_oxide` (DEFLATE) and `crc32fast` (CRC-32).
//!
//! Security & compatibility guarantees:
//! - Supports `STORED (0)` and `DEFLATE (8)` methods per ECMA-376 Part 2.
//! - Supports streaming `Data Descriptor` entries (General Purpose Bit 3 = `0x0008`) by resolving
//!   authoritative sizes and CRC-32 checksums from the Central Directory.
//! - Supports `ZIP64` End of Central Directory (`0x06064b50` + Locator `0x07064b50`) and `0x0001`
//!   ZIP64 Extra Fields for large workbooks.
//! - Blocks **ZIP-Slip / Path Traversal** (`..`, leading `/` or `\`, Windows drive letters `C:`, NUL bytes).
//! - Blocks **Zip Bombs / WASM OOM** by bounding both declared and actual decompressed output via
//!   `miniz_oxide::inflate::decompress_to_vec_with_limit` across the entire archive budget.
//! - Detects encrypted ZIP entries (General Purpose Bit 0 = `0x0001`) and returns [`OpcError::EncryptedEntry`].

use std::collections::{BTreeMap, HashSet};
use std::fmt;
use std::io::{self, Read, Write};

#[cfg(target_arch = "wasm32")]
use miniz_oxide::deflate::compress_to_vec;
#[cfg(target_arch = "wasm32")]
use miniz_oxide::deflate::core::{CompressorOxide, create_comp_flags_from_zip_params};
#[cfg(target_arch = "wasm32")]
use miniz_oxide::deflate::stream::deflate as stream_deflate;
#[cfg(target_arch = "wasm32")]
use miniz_oxide::inflate::stream::{InflateState, inflate as stream_inflate};
#[cfg(target_arch = "wasm32")]
use miniz_oxide::inflate::{TINFLStatus, decompress_to_vec_with_limit};
#[cfg(target_arch = "wasm32")]
use miniz_oxide::DataFormat;
#[cfg(target_arch = "wasm32")]
use miniz_oxide::{MZFlush, MZStatus};

#[cfg(not(target_arch = "wasm32"))]
fn compress_raw_deflate_to_vec(data: &[u8], level: u8) -> Option<Vec<u8>> {
    let mut comp = flate2::Compress::new(flate2::Compression::new(u32::from(level).min(9)), false);
    let mut out = Vec::with_capacity((data.len() / 2).max(64));
    let mut pos = 0usize;
    let mut stalled = false;
    loop {
        if out.capacity() - out.len() < 16 * 1024 {
            out.reserve(32 * 1024);
        }
        let in_before = comp.total_in();
        let out_before = comp.total_out();
        let flush = if pos >= data.len() {
            flate2::FlushCompress::Finish
        } else {
            flate2::FlushCompress::None
        };
        match comp.compress_vec(&data[pos..], &mut out, flush) {
            Ok(flate2::Status::StreamEnd) => return Some(out),
            Ok(flate2::Status::Ok | flate2::Status::BufError) => {
                let consumed = (comp.total_in() - in_before) as usize;
                let written = (comp.total_out() - out_before) as usize;
                pos += consumed;
                if consumed == 0 && written == 0 {
                    if stalled {
                        return None;
                    }
                    stalled = true;
                    let extra = (out.capacity() - out.len()).saturating_add(32 * 1024);
                    out.reserve(extra);
                } else {
                    stalled = false;
                }
            }
            Err(_) => return None,
        }
    }
}

#[cfg(target_arch = "wasm32")]
#[inline]
fn compress_raw_deflate_to_vec(data: &[u8], level: u8) -> Option<Vec<u8>> {
    Some(compress_to_vec(data, level))
}

#[cfg(not(target_arch = "wasm32"))]
struct RawInflateEngine(flate2::Decompress);

#[cfg(not(target_arch = "wasm32"))]
impl RawInflateEngine {
    #[inline]
    fn new() -> Self {
        Self(flate2::Decompress::new(false))
    }

    #[inline]
    fn step(&mut self, input: &[u8], output: &mut [u8]) -> Result<(usize, usize, bool), String> {
        let in_before = self.0.total_in();
        let out_before = self.0.total_out();
        match self
            .0
            .decompress(input, output, flate2::FlushDecompress::None)
        {
            Ok(flate2::Status::Ok) => Ok((
                (self.0.total_in() - in_before) as usize,
                (self.0.total_out() - out_before) as usize,
                false,
            )),
            Ok(flate2::Status::StreamEnd) => Ok((
                (self.0.total_in() - in_before) as usize,
                (self.0.total_out() - out_before) as usize,
                true,
            )),
            Ok(flate2::Status::BufError) => {
                let consumed = (self.0.total_in() - in_before) as usize;
                let written = (self.0.total_out() - out_before) as usize;
                if consumed == 0 && written == 0 {
                    Err("truncated or stalled DEFLATE stream".to_string())
                } else {
                    Ok((consumed, written, false))
                }
            }
            Err(err) => Err(err.to_string()),
        }
    }
}

#[cfg(target_arch = "wasm32")]
struct RawInflateEngine(Box<InflateState>);

#[cfg(target_arch = "wasm32")]
impl RawInflateEngine {
    #[inline]
    fn new() -> Self {
        Self(InflateState::new_boxed(DataFormat::Raw))
    }

    #[inline]
    fn step(&mut self, input: &[u8], output: &mut [u8]) -> Result<(usize, usize, bool), String> {
        let res = stream_inflate(&mut self.0, input, output, MZFlush::None);
        match res.status {
            Ok(MZStatus::Ok) => {
                if res.bytes_written == 0 && res.bytes_consumed == 0 {
                    Err("truncated or stalled DEFLATE stream".to_string())
                } else {
                    Ok((res.bytes_consumed, res.bytes_written, false))
                }
            }
            Ok(MZStatus::StreamEnd) => Ok((res.bytes_consumed, res.bytes_written, true)),
            Ok(MZStatus::NeedDict) => {
                Err("unexpected preset dictionary in raw DEFLATE".to_string())
            }
            Err(err) => Err(format!("{err:?}")),
        }
    }
}

#[cfg(not(target_arch = "wasm32"))]
fn decompress_raw_deflate_with_limit(
    entry: &str,
    comp_slice: &[u8],
    max_output: usize,
    limit_bytes: usize,
) -> Result<Vec<u8>, OpcError> {
    let mut engine = RawInflateEngine::new();
    let mut out = Vec::with_capacity(max_output.min(64 * 1024));
    let mut in_pos = 0usize;
    let mut scratch = [0u8; 64 * 1024];
    loop {
        let remaining_cap = max_output.saturating_sub(out.len());
        let chunk_len = if remaining_cap == 0 {
            1
        } else {
            remaining_cap.min(scratch.len())
        };
        let (consumed, written, ended) = engine
            .step(&comp_slice[in_pos..], &mut scratch[..chunk_len])
            .map_err(|detail| OpcError::DecompressionFailed {
                entry: entry.to_string(),
                detail,
            })?;
        in_pos += consumed;
        if remaining_cap == 0 && written > 0 {
            return Err(OpcError::DecompressionLimitExceeded {
                entry: entry.to_string(),
                limit_bytes,
            });
        }
        out.extend_from_slice(&scratch[..written]);
        if ended {
            return Ok(out);
        }
        if consumed == 0 && written == 0 {
            return Err(OpcError::DecompressionFailed {
                entry: entry.to_string(),
                detail: "truncated or stalled DEFLATE stream".to_string(),
            });
        }
    }
}

#[cfg(target_arch = "wasm32")]
fn decompress_raw_deflate_with_limit(
    entry: &str,
    comp_slice: &[u8],
    max_output: usize,
    limit_bytes: usize,
) -> Result<Vec<u8>, OpcError> {
    match decompress_to_vec_with_limit(comp_slice, max_output) {
        Ok(vec) => Ok(vec),
        Err(err) if err.status == TINFLStatus::HasMoreOutput => {
            Err(OpcError::DecompressionLimitExceeded {
                entry: entry.to_string(),
                limit_bytes,
            })
        }
        Err(err) => Err(OpcError::DecompressionFailed {
            entry: entry.to_string(),
            detail: err.to_string(),
        }),
    }
}

/// Default archive-wide decompression ceiling (`256 MiB`) protecting 32-bit WASM linear memory
/// for buffered (non-streamed) OPC entries.
pub const DEFAULT_MAX_UNCOMPRESSED_BYTES: usize = 256 * 1024 * 1024;

/// Default cumulative decompression ceiling (`1.5 GiB` = `1,536 MiB`) for streamed XML entries
/// (`xl/worksheets/*.xml`, `xl/sharedStrings.xml`). Chosen to accommodate real multi-hundred-MB
/// worksheets while staying strictly below `i32::MAX` (`2 GiB`) so `usize` conversions never
/// overflow on `wasm32` targets and oversized multi-GB workbooks are rejected cleanly.
pub const DEFAULT_MAX_STREAMED_UNCOMPRESSED_BYTES: usize = 1_536 * 1024 * 1024;

/// Uncompressed size threshold above which `DEFLATE`-compressed media entries (`xl/media/*`)
/// remain stored as raw compressed DEFLATE streams in memory and are inflated on demand (`256 KiB`).
pub const LAZY_MEDIA_DEFLATE_THRESHOLD: usize = 256 * 1024;

/// Maximum uncompressed size allowed for a single streamed XML entry (`4 GiB`).
pub const MAX_STREAMED_XML_BYTES: u64 = 4 * 1024 * 1024 * 1024;

/// Maximum decompression expansion ratio allowed for streamed XML entries once output exceeds
/// [`XML_RATIO_CHECK_FLOOR_BYTES`] (real `.xlsx` worksheets expand ~10–40x; zip bombs >1000x).
pub const MAX_XML_EXPANSION_RATIO: u64 = 200;

/// Minimum emitted bytes before the streaming expansion-ratio zip-bomb guard activates (`16 MiB`).
pub const XML_RATIO_CHECK_FLOOR_BYTES: u64 = 16 * 1024 * 1024;

/// Maximum number of Central Directory entries accepted in a single OPC package.
pub const MAX_ZIP_ENTRIES: usize = 65_535;

const SIG_LOCAL_FILE_HEADER: u32 = 0x0403_4B50;
const SIG_DATA_DESCRIPTOR: u32 = 0x0807_4B50;
const SIG_CENTRAL_DIR_HEADER: u32 = 0x0201_4B50;
const SIG_ZIP64_EOCD_RECORD: u32 = 0x0606_4B50;
const SIG_ZIP64_EOCD_LOCATOR: u32 = 0x0706_4B50;
const SIG_EOCD: u32 = 0x0605_4B50;

const EXTRA_ID_ZIP64: u16 = 0x0001;

const FLAG_ENCRYPTED: u16 = 0x0001;
const FLAG_DATA_DESCRIPTOR: u16 = 0x0008;
const FLAG_UTF8_NAME: u16 = 0x0800;

const METHOD_STORED: u16 = 0;
const METHOD_DEFLATE: u16 = 8;

/// Valid MS-DOS date (`1980-01-01`) so strict unzip tools and Windows Explorer never flag `0x0000`.
const DOS_DEFAULT_DATE: u16 = 0x0021;
const DOS_DEFAULT_TIME: u16 = 0x0000;

/// Compression method for an OPC ZIP entry.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum ZipCompression {
    Stored,
    Deflate,
}

/// Errors produced when reading or writing an OPC ZIP container.
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum OpcError {
    EmptyArchive,
    NotAZipArchive,
    MissingEndOfCentralDirectory,
    TruncatedHeader(&'static str),
    InvalidSignature {
        context: &'static str,
        found: u32,
    },
    EncryptedEntry(String),
    UnsupportedCompressionMethod {
        entry: String,
        method: u16,
    },
    PathTraversal(String),
    TooManyEntries {
        found: u64,
        max: usize,
    },
    DecompressionLimitExceeded {
        entry: String,
        limit_bytes: usize,
    },
    DecompressionFailed {
        entry: String,
        detail: String,
    },
    SizeMismatch {
        entry: String,
        expected: usize,
        actual: usize,
    },
    Crc32Mismatch {
        entry: String,
        expected: u32,
        actual: u32,
    },
    InvalidUtf8EntryName,
    DuplicateEntry(String),
}

impl fmt::Display for OpcError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::EmptyArchive => f.write_str("ZIP archive is empty (0 bytes)"),
            Self::NotAZipArchive => f.write_str("input is not a valid ZIP/OPC archive"),
            Self::MissingEndOfCentralDirectory => {
                f.write_str("missing ZIP End of Central Directory (EOCD) record")
            }
            Self::TruncatedHeader(ctx) => write!(f, "truncated ZIP structure while reading {ctx}"),
            Self::InvalidSignature { context, found } => {
                write!(f, "invalid ZIP signature in {context}: {found:#010x}")
            }
            Self::EncryptedEntry(name) => {
                write!(f, "ZIP entry {name:?} is password-encrypted")
            }
            Self::UnsupportedCompressionMethod { entry, method } => write!(
                f,
                "unsupported ZIP compression method {method} on entry {entry:?} (only Stored=0 and Deflate=8 are allowed)"
            ),
            Self::PathTraversal(raw) => {
                write!(f, "unsafe or traversal ZIP entry path rejected: {raw:?}")
            }
            Self::TooManyEntries { found, max } => {
                write!(f, "ZIP archive contains {found} entries, exceeding maximum of {max}")
            }
            Self::DecompressionLimitExceeded { entry, limit_bytes } => write!(
                f,
                "ZIP decompression limit ({limit_bytes} bytes) exceeded while unpacking {entry:?}"
            ),
            Self::DecompressionFailed { entry, detail } => {
                write!(f, "DEFLATE decompression failed for {entry:?}: {detail}")
            }
            Self::SizeMismatch {
                entry,
                expected,
                actual,
            } => write!(
                f,
                "uncompressed size mismatch for {entry:?}: header declared {expected} bytes, unpacked {actual} bytes"
            ),
            Self::Crc32Mismatch {
                entry,
                expected,
                actual,
            } => write!(
                f,
                "CRC-32 mismatch for {entry:?}: expected {expected:#010x}, computed {actual:#010x}"
            ),
            Self::InvalidUtf8EntryName => f.write_str("ZIP entry filename is not valid UTF-8"),
            Self::DuplicateEntry(name) => write!(
                f,
                "duplicate OPC ZIP entry path (case-insensitive per ECMA-376 Part 2): {name:?}"
            ),
        }
    }
}

impl std::error::Error for OpcError {}

#[inline]
fn read_u16_le(buf: &[u8], off: usize) -> Option<u16> {
    let slice = buf.get(off..off.checked_add(2)?)?;
    Some(u16::from_le_bytes([slice[0], slice[1]]))
}

#[inline]
fn read_u32_le(buf: &[u8], off: usize) -> Option<u32> {
    let slice = buf.get(off..off.checked_add(4)?)?;
    Some(u32::from_le_bytes([slice[0], slice[1], slice[2], slice[3]]))
}

#[inline]
fn read_u64_le(buf: &[u8], off: usize) -> Option<u64> {
    let slice = buf.get(off..off.checked_add(8)?)?;
    Some(u64::from_le_bytes([
        slice[0], slice[1], slice[2], slice[3], slice[4], slice[5], slice[6], slice[7],
    ]))
}

/// Validates and canonicalizes an OPC ZIP entry path:
/// - Rejects NUL bytes, leading `/` or `\`, Windows drive prefixes (`C:...`), and any `..` segment.
/// - Normalizes `\` separators to `/`.
/// - Returns `Ok(None)` for benign directory entries ending in `/`.
pub fn sanitize_opc_path(raw_name: &str) -> Result<Option<String>, OpcError> {
    if raw_name.is_empty() || raw_name.contains('\0') {
        return Err(OpcError::PathTraversal(raw_name.to_string()));
    }
    if raw_name.starts_with('/') || raw_name.starts_with('\\') || raw_name.contains(':') {
        return Err(OpcError::PathTraversal(raw_name.to_string()));
    }

    let is_dir = raw_name.ends_with('/') || raw_name.ends_with('\\');
    let mut clean_segments: Vec<&str> = Vec::new();
    for seg in raw_name.split(['/', '\\']) {
        if seg.is_empty() || seg == "." {
            continue;
        }
        if seg == ".." {
            return Err(OpcError::PathTraversal(raw_name.to_string()));
        }
        clean_segments.push(seg);
    }

    if is_dir {
        return Ok(None);
    }
    if clean_segments.is_empty() {
        return Err(OpcError::PathTraversal(raw_name.to_string()));
    }
    let joined = clean_segments.join("/");
    if joined.len() > u16::MAX as usize {
        return Err(OpcError::PathTraversal(raw_name.to_string()));
    }
    Ok(Some(joined))
}

/// Decoded in-memory OPC ZIP archive holding validated, decompressed entries.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct OpcArchive {
    entries: BTreeMap<String, Vec<u8>>,
}

impl OpcArchive {
    pub fn new() -> Self {
        Self {
            entries: BTreeMap::new(),
        }
    }

    /// Unpacks an OPC ZIP archive enforcing `DEFAULT_MAX_UNCOMPRESSED_BYTES` (`256 MiB`).
    pub fn read(bytes: &[u8]) -> Result<Self, OpcError> {
        Self::read_with_limit(bytes, DEFAULT_MAX_UNCOMPRESSED_BYTES)
    }

    /// Unpacks an OPC ZIP archive enforcing a custom `max_total_uncompressed` byte ceiling.
    pub fn read_with_limit(bytes: &[u8], max_total_uncompressed: usize) -> Result<Self, OpcError> {
        if bytes.is_empty() {
            return Err(OpcError::EmptyArchive);
        }
        if bytes.len() < 22 {
            return Err(OpcError::NotAZipArchive);
        }

        let eocd_pos = find_eocd(bytes).ok_or(OpcError::MissingEndOfCentralDirectory)?;

        let total_entries_16 =
            read_u16_le(bytes, eocd_pos + 10).ok_or(OpcError::TruncatedHeader("EOCD entries"))?;
        let cd_size_32 =
            read_u32_le(bytes, eocd_pos + 12).ok_or(OpcError::TruncatedHeader("EOCD cd_size"))?;
        let cd_offset_32 =
            read_u32_le(bytes, eocd_pos + 16).ok_or(OpcError::TruncatedHeader("EOCD cd_offset"))?;

        let (total_entries, cd_size, cd_offset) = resolve_zip64_eocd(
            bytes,
            eocd_pos,
            total_entries_16,
            cd_size_32,
            cd_offset_32,
        )?;

        if total_entries > MAX_ZIP_ENTRIES as u64 {
            return Err(OpcError::TooManyEntries {
                found: total_entries,
                max: MAX_ZIP_ENTRIES,
            });
        }

        let cd_start = usize::try_from(cd_offset)
            .map_err(|_| OpcError::TruncatedHeader("Central Directory offset overflow"))?;
        let cd_len = usize::try_from(cd_size)
            .map_err(|_| OpcError::TruncatedHeader("Central Directory size overflow"))?;
        let cd_end = cd_start
            .checked_add(cd_len)
            .filter(|&end| end <= bytes.len())
            .ok_or(OpcError::TruncatedHeader("Central Directory bounds"))?;

        let mut entries = BTreeMap::new();
        let mut seen_paths_lower: HashSet<String> = HashSet::new();
        let mut cursor = cd_start;
        let mut total_uncompressed: usize = 0;

        for _ in 0..total_entries {
            if cursor.saturating_add(46) > cd_end {
                return Err(OpcError::TruncatedHeader("Central Directory entry"));
            }
            let sig = read_u32_le(bytes, cursor)
                .ok_or(OpcError::TruncatedHeader("Central Directory signature"))?;
            if sig != SIG_CENTRAL_DIR_HEADER {
                return Err(OpcError::InvalidSignature {
                    context: "Central Directory File Header",
                    found: sig,
                });
            }

            let flags = read_u16_le(bytes, cursor + 8)
                .ok_or(OpcError::TruncatedHeader("Central Directory flags"))?;
            let method = read_u16_le(bytes, cursor + 10)
                .ok_or(OpcError::TruncatedHeader("Central Directory method"))?;
            let crc32_expected = read_u32_le(bytes, cursor + 16)
                .ok_or(OpcError::TruncatedHeader("Central Directory crc32"))?;
            let comp_32 = read_u32_le(bytes, cursor + 20)
                .ok_or(OpcError::TruncatedHeader("Central Directory comp_size"))?;
            let uncomp_32 = read_u32_le(bytes, cursor + 24)
                .ok_or(OpcError::TruncatedHeader("Central Directory uncomp_size"))?;
            let name_len = read_u16_le(bytes, cursor + 28)
                .ok_or(OpcError::TruncatedHeader("Central Directory name_len"))?
                as usize;
            let extra_len = read_u16_le(bytes, cursor + 30)
                .ok_or(OpcError::TruncatedHeader("Central Directory extra_len"))?
                as usize;
            let comment_len = read_u16_le(bytes, cursor + 32)
                .ok_or(OpcError::TruncatedHeader("Central Directory comment_len"))?
                as usize;
            let local_off_32 = read_u32_le(bytes, cursor + 42)
                .ok_or(OpcError::TruncatedHeader("Central Directory local_offset"))?;

            let name_start = cursor + 46;
            let extra_start = name_start
                .checked_add(name_len)
                .ok_or(OpcError::TruncatedHeader("CD filename"))?;
            let comment_start = extra_start
                .checked_add(extra_len)
                .ok_or(OpcError::TruncatedHeader("CD extra"))?;
            let next_cursor = comment_start
                .checked_add(comment_len)
                .filter(|&end| end <= cd_end)
                .ok_or(OpcError::TruncatedHeader("CD entry tail"))?;

            let raw_name = std::str::from_utf8(&bytes[name_start..extra_start])
                .map_err(|_| OpcError::InvalidUtf8EntryName)?;

            if (flags & FLAG_ENCRYPTED) != 0 {
                return Err(OpcError::EncryptedEntry(raw_name.to_string()));
            }

            let (uncomp_64, comp_64, local_off_64) = parse_zip64_extra(
                &bytes[extra_start..comment_start],
                uncomp_32,
                comp_32,
                local_off_32,
            )?;

            cursor = next_cursor;

            let Some(clean_path) = sanitize_opc_path(raw_name)? else {
                // Benign directory entry (`xl/`, `docProps/`, etc.).
                continue;
            };
            if !seen_paths_lower.insert(clean_path.to_ascii_lowercase()) {
                return Err(OpcError::DuplicateEntry(clean_path));
            }

            let uncomp_size = usize::try_from(uncomp_64).map_err(|_| {
                OpcError::DecompressionLimitExceeded {
                    entry: clean_path.clone(),
                    limit_bytes: max_total_uncompressed,
                }
            })?;
            let comp_size = usize::try_from(comp_64)
                .map_err(|_| OpcError::TruncatedHeader("compressed size overflow"))?;
            let local_off = usize::try_from(local_off_64)
                .map_err(|_| OpcError::TruncatedHeader("local header offset overflow"))?;

            let remaining_budget = max_total_uncompressed
                .checked_sub(total_uncompressed)
                .ok_or_else(|| OpcError::DecompressionLimitExceeded {
                    entry: clean_path.clone(),
                    limit_bytes: max_total_uncompressed,
                })?;

            if uncomp_size > remaining_budget {
                return Err(OpcError::DecompressionLimitExceeded {
                    entry: clean_path,
                    limit_bytes: max_total_uncompressed,
                });
            }

            // Locate compressed payload via Local File Header (`0x04034b50`).
            // Note: When `FLAG_DATA_DESCRIPTOR` (bit 3) is set in the local header, the local
            // header's sizes/CRC may be 0 and a 12/16-byte data descriptor (`0x08074b50`) follows
            // the compressed stream. Because we use `comp_size` and `crc32_expected` from the
            // Central Directory, both standard and bit-3 streaming entries decode identically!
            if local_off.saturating_add(30) > bytes.len() {
                return Err(OpcError::TruncatedHeader("Local File Header"));
            }
            let local_sig = read_u32_le(bytes, local_off)
                .ok_or(OpcError::TruncatedHeader("Local File Header signature"))?;
            if local_sig != SIG_LOCAL_FILE_HEADER {
                return Err(OpcError::InvalidSignature {
                    context: "Local File Header",
                    found: local_sig,
                });
            }
            let local_flags = read_u16_le(bytes, local_off + 6)
                .ok_or(OpcError::TruncatedHeader("Local File Header flags"))?;
            if (local_flags & FLAG_ENCRYPTED) != 0 {
                return Err(OpcError::EncryptedEntry(clean_path));
            }
            let local_name_len = read_u16_le(bytes, local_off + 26)
                .ok_or(OpcError::TruncatedHeader("Local File Header name_len"))?
                as usize;
            let local_extra_len = read_u16_le(bytes, local_off + 28)
                .ok_or(OpcError::TruncatedHeader("Local File Header extra_len"))?
                as usize;

            let data_start = local_off
                .checked_add(30)
                .and_then(|v| v.checked_add(local_name_len))
                .and_then(|v| v.checked_add(local_extra_len))
                .ok_or(OpcError::TruncatedHeader("Local File Header variable fields"))?;
            let data_end = data_start
                .checked_add(comp_size)
                .filter(|&end| end <= bytes.len())
                .ok_or(OpcError::TruncatedHeader("entry compressed data"))?;

            // Optional sanity check when Data Descriptor bit 3 is set and followed by `0x08074b50`.
            if ((flags | local_flags) & FLAG_DATA_DESCRIPTOR) != 0
                && data_end.saturating_add(16) <= bytes.len()
                && read_u32_le(bytes, data_end) == Some(SIG_DATA_DESCRIPTOR)
            {
                let dd_crc = read_u32_le(bytes, data_end + 4).unwrap_or(crc32_expected);
                if dd_crc != crc32_expected {
                    return Err(OpcError::Crc32Mismatch {
                        entry: clean_path,
                        expected: crc32_expected,
                        actual: dd_crc,
                    });
                }
            }

            let comp_slice = &bytes[data_start..data_end];
            let max_output = uncomp_size.min(remaining_budget);
            let decompressed = match method {
                METHOD_STORED => {
                    if comp_size != uncomp_size {
                        return Err(OpcError::SizeMismatch {
                            entry: clean_path,
                            expected: uncomp_size,
                            actual: comp_size,
                        });
                    }
                    comp_slice.to_vec()
                }
                METHOD_DEFLATE => decompress_raw_deflate_with_limit(
                    &clean_path,
                    comp_slice,
                    max_output,
                    max_total_uncompressed,
                )?,
                other => {
                    return Err(OpcError::UnsupportedCompressionMethod {
                        entry: clean_path,
                        method: other,
                    });
                }
            };

            if decompressed.len() != uncomp_size {
                return Err(OpcError::SizeMismatch {
                    entry: clean_path,
                    expected: uncomp_size,
                    actual: decompressed.len(),
                });
            }

            let crc_actual = crc32fast::hash(&decompressed);
            if crc_actual != crc32_expected {
                return Err(OpcError::Crc32Mismatch {
                    entry: clean_path,
                    expected: crc32_expected,
                    actual: crc_actual,
                });
            }

            total_uncompressed = total_uncompressed.saturating_add(decompressed.len());
            entries.insert(clean_path, decompressed);
        }

        Ok(Self { entries })
    }

    #[inline]
    pub fn entries(&self) -> &BTreeMap<String, Vec<u8>> {
        &self.entries
    }

    #[inline]
    pub fn into_entries(self) -> BTreeMap<String, Vec<u8>> {
        self.entries
    }

    #[inline]
    pub fn len(&self) -> usize {
        self.entries.len()
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.entries.is_empty()
    }

    /// Looks up a part by normalized OPC path, falling back to ASCII case-insensitive matching
    /// per ECMA-376 Part 2 §9.1.1.4.
    pub fn get(&self, path: &str) -> Option<&[u8]> {
        let trimmed = path.trim_start_matches('/');
        if let Some(v) = self.entries.get(trimmed) {
            return Some(v.as_slice());
        }
        self.entries
            .iter()
            .find(|(k, _)| k.eq_ignore_ascii_case(trimmed))
            .map(|(_, v)| v.as_slice())
    }

    /// Finds the exact stored key matching `path` (exact or ASCII case-insensitive).
    pub fn resolve_key(&self, path: &str) -> Option<&str> {
        let trimmed = path.trim_start_matches('/');
        if let Some((k, _)) = self.entries.get_key_value(trimmed) {
            return Some(k.as_str());
        }
        self.entries
            .keys()
            .find(|k| k.eq_ignore_ascii_case(trimmed))
            .map(String::as_str)
    }

    pub fn insert(&mut self, path: impl Into<String>, data: Vec<u8>) -> Result<(), OpcError> {
        let raw = path.into();
        let Some(clean) = sanitize_opc_path(&raw)? else {
            return Err(OpcError::PathTraversal(raw));
        };
        if let Some(existing_key) = self
            .entries
            .keys()
            .find(|k| k.as_str() != clean && k.eq_ignore_ascii_case(&clean))
            .cloned()
        {
            self.entries.remove(&existing_key);
        }
        self.entries.insert(clean, data);
        Ok(())
    }
}

/// Validated metadata for a single ZIP entry in a lazy [`OpcPackage`].
#[derive(Clone, Debug)]
struct LazyEntryMeta {
    method: u16,
    crc32_expected: u32,
    uncomp_size: u64,
    data_start: usize,
    data_end: usize,
}

/// Zero-decompression Central Directory index over an in-memory OPC ZIP buffer.
///
/// Allows small parts (`workbook.xml`, `styles.xml`, `.rels`, unknown parts) to be unpacked into
/// `Vec<u8>` under a strict total budget while large XML entries (`xl/worksheets/sheet*.xml`,
/// `xl/sharedStrings.xml`) are streamed incrementally through [`OpcEntryStream`] without ever
/// materializing multi-hundred-megabyte XML buffers in RAM.
pub(crate) struct OpcPackage<B: AsRef<[u8]>> {
    bytes: B,
    entries: BTreeMap<String, LazyEntryMeta>,
}

/// Result of [`OpcPackage::read_entry_lazy_if_large`]: either eagerly unpacked bytes or raw
/// compressed DEFLATE bytes paired with a 64-byte inflated header preview for magic-byte sniffing.
pub(crate) enum OpcLazyEntry {
    Raw(Vec<u8>),
    Deflated {
        compressed: Vec<u8>,
        uncompressed_len: usize,
        crc32: u32,
        header_preview: [u8; 64],
        header_preview_len: usize,
    },
}

/// Archive-wide cumulative decompression budget enforcing separate ceilings for buffered in-RAM
/// parts (default `256 MiB`) and streamed XML entries (`sharedStrings.xml` / `sheet*.xml`, default
/// `1.5 GiB`), plus an archive-wide cumulative `200x` expansion-ratio zip-bomb guard and an
/// optional combined cap when callers specify a strict custom `max_uncompressed_bytes`.
#[derive(Clone, Copy, Debug)]
pub(crate) struct DecompressionBudget {
    pub max_buffered_bytes: u64,
    pub buffered_uncompressed: u64,
    pub max_streamed_bytes: u64,
    pub streamed_uncompressed: u64,
    pub max_combined_bytes: Option<u64>,
    pub total_compressed: u64,
    pub max_ratio: u64,
    pub ratio_floor: u64,
}

impl DecompressionBudget {
    pub(crate) fn new_split(
        max_buffered_bytes: usize,
        max_streamed_bytes: u64,
        max_combined_bytes: Option<u64>,
    ) -> Self {
        Self {
            max_buffered_bytes: max_buffered_bytes as u64,
            buffered_uncompressed: 0,
            max_streamed_bytes: max_streamed_bytes.min(MAX_STREAMED_XML_BYTES),
            streamed_uncompressed: 0,
            max_combined_bytes,
            total_compressed: 0,
            max_ratio: MAX_XML_EXPANSION_RATIO,
            ratio_floor: XML_RATIO_CHECK_FLOOR_BYTES,
        }
    }

    #[inline]
    pub(crate) fn buffered_limit_usize(&self) -> usize {
        usize::try_from(self.max_buffered_bytes).unwrap_or(usize::MAX)
    }

    #[inline]
    pub(crate) fn streamed_limit_usize(&self) -> usize {
        usize::try_from(self.max_streamed_bytes).unwrap_or(usize::MAX)
    }

    #[inline]
    pub(crate) fn remaining_buffered_usize(&self) -> usize {
        let mut rem = self
            .max_buffered_bytes
            .saturating_sub(self.buffered_uncompressed);
        if let Some(comb) = self.max_combined_bytes {
            let used = self
                .buffered_uncompressed
                .saturating_add(self.streamed_uncompressed);
            rem = rem.min(comb.saturating_sub(used));
        }
        usize::try_from(rem).unwrap_or(usize::MAX)
    }

    fn check_ratio(
        &self,
        entry: &str,
        proj_total_uncomp: u64,
        add_comp: u64,
        limit_bytes: usize,
    ) -> Result<(), OpcError> {
        let proj_comp = self.total_compressed.saturating_add(add_comp);
        if proj_total_uncomp > self.ratio_floor
            && proj_total_uncomp > proj_comp.max(1).saturating_mul(self.max_ratio)
        {
            return Err(OpcError::DecompressionLimitExceeded {
                entry: entry.to_string(),
                limit_bytes,
            });
        }
        Ok(())
    }

    /// Checks whether adding `(add_uncomp, add_comp)` bytes to a buffered (in-RAM) entry would
    /// exceed the buffered ceiling, optional combined cap, or archive-wide expansion-ratio guard.
    pub(crate) fn check_projected_buffered(
        &self,
        entry: &str,
        add_uncomp: u64,
        add_comp: u64,
    ) -> Result<(), OpcError> {
        let proj_buf = self.buffered_uncompressed.saturating_add(add_uncomp);
        if proj_buf > self.max_buffered_bytes {
            return Err(OpcError::DecompressionLimitExceeded {
                entry: entry.to_string(),
                limit_bytes: self.buffered_limit_usize(),
            });
        }
        let proj_total = proj_buf.saturating_add(self.streamed_uncompressed);
        if let Some(comb) = self.max_combined_bytes {
            if proj_total > comb {
                return Err(OpcError::DecompressionLimitExceeded {
                    entry: entry.to_string(),
                    limit_bytes: usize::try_from(comb).unwrap_or(usize::MAX),
                });
            }
        }
        self.check_ratio(entry, proj_total, add_comp, self.buffered_limit_usize())
    }

    /// Checks whether adding `(add_uncomp, add_comp)` bytes to a streamed XML entry would exceed
    /// the streamed ceiling, optional combined cap, or archive-wide expansion-ratio guard.
    pub(crate) fn check_projected_streamed(
        &self,
        entry: &str,
        add_uncomp: u64,
        add_comp: u64,
    ) -> Result<(), OpcError> {
        let proj_stream = self.streamed_uncompressed.saturating_add(add_uncomp);
        if proj_stream > self.max_streamed_bytes {
            return Err(OpcError::DecompressionLimitExceeded {
                entry: entry.to_string(),
                limit_bytes: self.streamed_limit_usize(),
            });
        }
        let proj_total = self.buffered_uncompressed.saturating_add(proj_stream);
        if let Some(comb) = self.max_combined_bytes {
            if proj_total > comb {
                return Err(OpcError::DecompressionLimitExceeded {
                    entry: entry.to_string(),
                    limit_bytes: usize::try_from(comb).unwrap_or(usize::MAX),
                });
            }
        }
        self.check_ratio(entry, proj_total, add_comp, self.streamed_limit_usize())
    }

    #[inline]
    pub(crate) fn record_buffered(&mut self, uncomp: u64, comp: u64) {
        self.buffered_uncompressed = self.buffered_uncompressed.saturating_add(uncomp);
        self.total_compressed = self.total_compressed.saturating_add(comp);
    }

    #[inline]
    pub(crate) fn record_streamed(&mut self, uncomp: u64, comp: u64) {
        self.streamed_uncompressed = self.streamed_uncompressed.saturating_add(uncomp);
        self.total_compressed = self.total_compressed.saturating_add(comp);
    }
}

impl<B: AsRef<[u8]>> OpcPackage<B> {
    /// Parses and validates the EOCD, ZIP64 EOCD, Central Directory, and every Local File Header
    /// (blocking ZIP-slip paths, encrypted entries, duplicate case-insensitive entries, and
    /// truncated/corrupt headers) without decompressing any payload bytes.
    pub fn open(bytes_owner: B) -> Result<Self, OpcError> {
        let bytes = bytes_owner.as_ref();
        if bytes.is_empty() {
            return Err(OpcError::EmptyArchive);
        }
        if bytes.len() < 22 {
            return Err(OpcError::NotAZipArchive);
        }

        let eocd_pos = find_eocd(bytes).ok_or(OpcError::MissingEndOfCentralDirectory)?;
        let total_entries_16 =
            read_u16_le(bytes, eocd_pos + 10).ok_or(OpcError::TruncatedHeader("EOCD entries"))?;
        let cd_size_32 =
            read_u32_le(bytes, eocd_pos + 12).ok_or(OpcError::TruncatedHeader("EOCD cd_size"))?;
        let cd_offset_32 =
            read_u32_le(bytes, eocd_pos + 16).ok_or(OpcError::TruncatedHeader("EOCD cd_offset"))?;

        let (total_entries, cd_size, cd_offset) = resolve_zip64_eocd(
            bytes,
            eocd_pos,
            total_entries_16,
            cd_size_32,
            cd_offset_32,
        )?;

        if total_entries > MAX_ZIP_ENTRIES as u64 {
            return Err(OpcError::TooManyEntries {
                found: total_entries,
                max: MAX_ZIP_ENTRIES,
            });
        }

        let cd_start = usize::try_from(cd_offset)
            .map_err(|_| OpcError::TruncatedHeader("Central Directory offset overflow"))?;
        let cd_len = usize::try_from(cd_size)
            .map_err(|_| OpcError::TruncatedHeader("Central Directory size overflow"))?;
        let cd_end = cd_start
            .checked_add(cd_len)
            .filter(|&end| end <= bytes.len())
            .ok_or(OpcError::TruncatedHeader("Central Directory bounds"))?;

        let mut entries = BTreeMap::new();
        let mut seen_paths_lower: HashSet<String> = HashSet::new();
        let mut cursor = cd_start;

        for _ in 0..total_entries {
            if cursor.saturating_add(46) > cd_end {
                return Err(OpcError::TruncatedHeader("Central Directory entry"));
            }
            let sig = read_u32_le(bytes, cursor)
                .ok_or(OpcError::TruncatedHeader("Central Directory signature"))?;
            if sig != SIG_CENTRAL_DIR_HEADER {
                return Err(OpcError::InvalidSignature {
                    context: "Central Directory File Header",
                    found: sig,
                });
            }

            let flags = read_u16_le(bytes, cursor + 8)
                .ok_or(OpcError::TruncatedHeader("Central Directory flags"))?;
            let method = read_u16_le(bytes, cursor + 10)
                .ok_or(OpcError::TruncatedHeader("Central Directory method"))?;
            let crc32_expected = read_u32_le(bytes, cursor + 16)
                .ok_or(OpcError::TruncatedHeader("Central Directory crc32"))?;
            let comp_32 = read_u32_le(bytes, cursor + 20)
                .ok_or(OpcError::TruncatedHeader("Central Directory comp_size"))?;
            let uncomp_32 = read_u32_le(bytes, cursor + 24)
                .ok_or(OpcError::TruncatedHeader("Central Directory uncomp_size"))?;
            let name_len = read_u16_le(bytes, cursor + 28)
                .ok_or(OpcError::TruncatedHeader("Central Directory name_len"))?
                as usize;
            let extra_len = read_u16_le(bytes, cursor + 30)
                .ok_or(OpcError::TruncatedHeader("Central Directory extra_len"))?
                as usize;
            let comment_len = read_u16_le(bytes, cursor + 32)
                .ok_or(OpcError::TruncatedHeader("Central Directory comment_len"))?
                as usize;
            let local_off_32 = read_u32_le(bytes, cursor + 42)
                .ok_or(OpcError::TruncatedHeader("Central Directory local_offset"))?;

            let name_start = cursor + 46;
            let extra_start = name_start
                .checked_add(name_len)
                .ok_or(OpcError::TruncatedHeader("CD filename"))?;
            let comment_start = extra_start
                .checked_add(extra_len)
                .ok_or(OpcError::TruncatedHeader("CD extra"))?;
            let next_cursor = comment_start
                .checked_add(comment_len)
                .filter(|&end| end <= cd_end)
                .ok_or(OpcError::TruncatedHeader("CD entry tail"))?;

            let raw_name = std::str::from_utf8(&bytes[name_start..extra_start])
                .map_err(|_| OpcError::InvalidUtf8EntryName)?;
            if (flags & FLAG_ENCRYPTED) != 0 {
                return Err(OpcError::EncryptedEntry(raw_name.to_string()));
            }

            let (uncomp_64, comp_64, local_off_64) = parse_zip64_extra(
                &bytes[extra_start..comment_start],
                uncomp_32,
                comp_32,
                local_off_32,
            )?;

            cursor = next_cursor;

            let Some(clean_path) = sanitize_opc_path(raw_name)? else {
                continue;
            };
            if !seen_paths_lower.insert(clean_path.to_ascii_lowercase()) {
                return Err(OpcError::DuplicateEntry(clean_path));
            }

            let comp_size = usize::try_from(comp_64)
                .map_err(|_| OpcError::TruncatedHeader("compressed size overflow"))?;
            let local_off = usize::try_from(local_off_64)
                .map_err(|_| OpcError::TruncatedHeader("local header offset overflow"))?;

            if local_off.saturating_add(30) > bytes.len() {
                return Err(OpcError::TruncatedHeader("Local File Header"));
            }
            let local_sig = read_u32_le(bytes, local_off)
                .ok_or(OpcError::TruncatedHeader("Local File Header signature"))?;
            if local_sig != SIG_LOCAL_FILE_HEADER {
                return Err(OpcError::InvalidSignature {
                    context: "Local File Header",
                    found: local_sig,
                });
            }
            let local_flags = read_u16_le(bytes, local_off + 6)
                .ok_or(OpcError::TruncatedHeader("Local File Header flags"))?;
            if (local_flags & FLAG_ENCRYPTED) != 0 {
                return Err(OpcError::EncryptedEntry(clean_path));
            }
            let local_name_len = read_u16_le(bytes, local_off + 26)
                .ok_or(OpcError::TruncatedHeader("Local File Header name_len"))?
                as usize;
            let local_extra_len = read_u16_le(bytes, local_off + 28)
                .ok_or(OpcError::TruncatedHeader("Local File Header extra_len"))?
                as usize;

            let data_start = local_off
                .checked_add(30)
                .and_then(|v| v.checked_add(local_name_len))
                .and_then(|v| v.checked_add(local_extra_len))
                .ok_or(OpcError::TruncatedHeader("Local File Header variable fields"))?;
            let data_end = data_start
                .checked_add(comp_size)
                .filter(|&end| end <= bytes.len())
                .ok_or(OpcError::TruncatedHeader("entry compressed data"))?;

            if ((flags | local_flags) & FLAG_DATA_DESCRIPTOR) != 0
                && data_end.saturating_add(16) <= bytes.len()
                && read_u32_le(bytes, data_end) == Some(SIG_DATA_DESCRIPTOR)
            {
                let dd_crc = read_u32_le(bytes, data_end + 4).unwrap_or(crc32_expected);
                if dd_crc != crc32_expected {
                    return Err(OpcError::Crc32Mismatch {
                        entry: clean_path,
                        expected: crc32_expected,
                        actual: dd_crc,
                    });
                }
            }

            entries.insert(
                clean_path,
                LazyEntryMeta {
                    method,
                    crc32_expected,
                    uncomp_size: uncomp_64,
                    data_start,
                    data_end,
                },
            );
        }

        Ok(Self {
            bytes: bytes_owner,
            entries,
        })
    }

    pub fn declared_uncomp_size(&self, path: &str) -> Option<u64> {
        let key = self.resolve_key(path)?;
        self.entries.get(key).map(|m| m.uncomp_size)
    }

    pub fn resolve_key(&self, path: &str) -> Option<&str> {
        let trimmed = path.trim_start_matches('/');
        if let Some((k, _)) = self.entries.get_key_value(trimmed) {
            return Some(k.as_str());
        }
        self.entries
            .keys()
            .find(|k| k.eq_ignore_ascii_case(trimmed))
            .map(String::as_str)
    }

    pub fn contains(&self, path: &str) -> bool {
        self.resolve_key(path).is_some()
    }

    pub fn keys(&self) -> impl Iterator<Item = &str> {
        self.entries.keys().map(String::as_str)
    }

    /// Validates every entry's compression method and declared uncompressed size against split
    /// buffered (`256 MiB`) vs streamed XML (`streamed_keys_lower`) ceilings and the archive-wide
    /// `200x` expansion-ratio guard without inflating payload bytes (rejects declared zip bombs in `<0.1 ms`).
    pub(crate) fn validate_declared_budget_split(
        &self,
        max_buffered_bytes: usize,
        max_streamed_bytes: u64,
        max_combined_bytes: Option<u64>,
        streamed_keys_lower: &HashSet<String>,
    ) -> Result<(), OpcError> {
        let mut budget = DecompressionBudget::new_split(
            max_buffered_bytes,
            max_streamed_bytes,
            max_combined_bytes,
        );
        for (key, meta) in &self.entries {
            if meta.method != METHOD_STORED && meta.method != METHOD_DEFLATE {
                return Err(OpcError::UnsupportedCompressionMethod {
                    entry: key.clone(),
                    method: meta.method,
                });
            }
            let comp_len = (meta.data_end - meta.data_start) as u64;
            if meta.method == METHOD_STORED && comp_len != meta.uncomp_size {
                return Err(OpcError::SizeMismatch {
                    entry: key.clone(),
                    expected: usize::try_from(meta.uncomp_size).unwrap_or(usize::MAX),
                    actual: usize::try_from(comp_len).unwrap_or(usize::MAX),
                });
            }
            if streamed_keys_lower.contains(&key.to_ascii_lowercase()) {
                if meta.uncomp_size > MAX_STREAMED_XML_BYTES {
                    return Err(OpcError::DecompressionLimitExceeded {
                        entry: key.clone(),
                        limit_bytes: budget.streamed_limit_usize(),
                    });
                }
                budget.check_projected_streamed(key, meta.uncomp_size, comp_len)?;
                budget.record_streamed(meta.uncomp_size, comp_len);
            } else {
                budget.check_projected_buffered(key, meta.uncomp_size, comp_len)?;
                budget.record_buffered(meta.uncomp_size, comp_len);
            }
        }
        Ok(())
    }

    /// Fully unpacks a single buffered entry into `Vec<u8>`, charging `budget` against the
    /// buffered ceiling and archive-wide expansion-ratio guard.
    pub fn read_entry_buffered(
        &self,
        path: &str,
        budget: &mut DecompressionBudget,
    ) -> Result<Option<Vec<u8>>, OpcError> {
        let Some(key) = self.resolve_key(path) else {
            return Ok(None);
        };
        let meta = &self.entries[key];
        let comp_slice = &self.bytes.as_ref()[meta.data_start..meta.data_end];
        let comp_len = comp_slice.len() as u64;
        budget.check_projected_buffered(key, meta.uncomp_size, comp_len)?;
        let remaining_budget = budget.remaining_buffered_usize();
        let uncomp_size = usize::try_from(meta.uncomp_size).map_err(|_| {
            OpcError::DecompressionLimitExceeded {
                entry: key.to_string(),
                limit_bytes: budget.buffered_limit_usize(),
            }
        })?;
        if uncomp_size > remaining_budget {
            return Err(OpcError::DecompressionLimitExceeded {
                entry: key.to_string(),
                limit_bytes: budget.buffered_limit_usize(),
            });
        }
        let max_output = uncomp_size.min(remaining_budget);
        let decompressed = match meta.method {
            METHOD_STORED => {
                if comp_slice.len() != uncomp_size {
                    return Err(OpcError::SizeMismatch {
                        entry: key.to_string(),
                        expected: uncomp_size,
                        actual: comp_slice.len(),
                    });
                }
                comp_slice.to_vec()
            }
            METHOD_DEFLATE => decompress_raw_deflate_with_limit(
                key,
                comp_slice,
                max_output,
                budget.buffered_limit_usize(),
            )?,
            other => {
                return Err(OpcError::UnsupportedCompressionMethod {
                    entry: key.to_string(),
                    method: other,
                });
            }
        };
        if decompressed.len() != uncomp_size {
            return Err(OpcError::SizeMismatch {
                entry: key.to_string(),
                expected: uncomp_size,
                actual: decompressed.len(),
            });
        }
        let crc_actual = crc32fast::hash(&decompressed);
        if crc_actual != meta.crc32_expected {
            return Err(OpcError::Crc32Mismatch {
                entry: key.to_string(),
                expected: meta.crc32_expected,
                actual: crc_actual,
            });
        }
        budget.check_projected_buffered(key, decompressed.len() as u64, comp_len)?;
        budget.record_buffered(decompressed.len() as u64, comp_len);
        Ok(Some(decompressed))
    }

    /// Reads an entry either eagerly (`OpcLazyEntry::Raw`) when `STORED` or `<= threshold`, or
    /// keeps its raw `DEFLATE` bytes intact (`OpcLazyEntry::Deflated`) when larger than `threshold`
    /// while inflating only the first 64 bytes for magic-byte sniffing and charging `budget`.
    pub fn read_entry_lazy_if_large(
        &self,
        path: &str,
        threshold: usize,
        budget: &mut DecompressionBudget,
    ) -> Result<Option<OpcLazyEntry>, OpcError> {
        let Some(key) = self.resolve_key(path) else {
            return Ok(None);
        };
        let meta = &self.entries[key];
        if meta.method != METHOD_DEFLATE || meta.uncomp_size <= threshold as u64 {
            return self
                .read_entry_buffered(key, budget)
                .map(|opt| opt.map(OpcLazyEntry::Raw));
        }
        let comp_slice = &self.bytes.as_ref()[meta.data_start..meta.data_end];
        let comp_len = comp_slice.len() as u64;
        budget.check_projected_buffered(key, meta.uncomp_size, comp_len)?;
        let remaining_budget = budget.remaining_buffered_usize();
        let uncomp_size = usize::try_from(meta.uncomp_size).map_err(|_| {
            OpcError::DecompressionLimitExceeded {
                entry: key.to_string(),
                limit_bytes: budget.buffered_limit_usize(),
            }
        })?;
        if uncomp_size > remaining_budget {
            return Err(OpcError::DecompressionLimitExceeded {
                entry: key.to_string(),
                limit_bytes: budget.buffered_limit_usize(),
            });
        }

        // Inflate ONLY the leading 64 bytes to sniff magic headers (PNG/JPEG/BMP/GIF/WebP/EMF/WMF)
        // without materializing multi-megabyte uncompressed bitmaps during open!
        let mut engine = RawInflateEngine::new();
        let mut header_preview = [0u8; 64];
        let mut out_pos = 0usize;
        let mut in_pos = 0usize;
        while out_pos < header_preview.len() && in_pos <= comp_slice.len() {
            let (consumed, written, ended) = engine
                .step(&comp_slice[in_pos..], &mut header_preview[out_pos..])
                .map_err(|detail| OpcError::DecompressionFailed {
                    entry: key.to_string(),
                    detail,
                })?;
            in_pos += consumed;
            out_pos += written;
            if ended || (consumed == 0 && written == 0) {
                break;
            }
        }

        budget.record_buffered(meta.uncomp_size, comp_len);
        Ok(Some(OpcLazyEntry::Deflated {
            compressed: comp_slice.to_vec(),
            uncompressed_len: uncomp_size,
            crc32: meta.crc32_expected,
            header_preview,
            header_preview_len: out_pos,
        }))
    }

    /// Opens a streaming reader over an entry (such as a large worksheet XML or `sharedStrings.xml`),
    /// enforcing the streamed [`DecompressionBudget`] ceiling, archive-wide cumulative
    /// expansion-ratio zip-bomb guard, per-entry declared-size bounds, and streaming CRC-32 + exact
    /// size verification at EOF.
    pub fn stream_entry(
        &self,
        path: &str,
        budget: &DecompressionBudget,
    ) -> Result<Option<OpcEntryStream<B>>, OpcError>
    where
        B: Clone,
    {
        let Some(key) = self.resolve_key(path) else {
            return Ok(None);
        };
        let meta = &self.entries[key];
        let comp_slice = &self.bytes.as_ref()[meta.data_start..meta.data_end];
        let comp_len = comp_slice.len() as u64;
        if meta.uncomp_size > MAX_STREAMED_XML_BYTES {
            return Err(OpcError::DecompressionLimitExceeded {
                entry: key.to_string(),
                limit_bytes: budget.streamed_limit_usize(),
            });
        }
        budget.check_projected_streamed(key, meta.uncomp_size, comp_len)?;
        let mode = match meta.method {
            METHOD_STORED => {
                if comp_len != meta.uncomp_size {
                    return Err(OpcError::SizeMismatch {
                        entry: key.to_string(),
                        expected: usize::try_from(meta.uncomp_size).unwrap_or(usize::MAX),
                        actual: comp_slice.len(),
                    });
                }
                StreamMode::Stored { pos: 0 }
            }
            METHOD_DEFLATE => StreamMode::Deflate {
                engine: RawInflateEngine::new(),
                in_pos: 0,
            },
            other => {
                return Err(OpcError::UnsupportedCompressionMethod {
                    entry: key.to_string(),
                    method: other,
                });
            }
        };
        Ok(Some(OpcEntryStream {
            entry: key.to_string(),
            bytes: self.bytes.clone(),
            data_start: meta.data_start,
            data_end: meta.data_end,
            mode,
            declared_uncomp: meta.uncomp_size,
            crc32_expected: meta.crc32_expected,
            budget: *budget,
            emitted: 0,
            hasher: crc32fast::Hasher::new(),
            finished: false,
            error: None,
        }))
    }
}

enum StreamMode {
    Stored {
        pos: usize,
    },
    Deflate {
        engine: RawInflateEngine,
        in_pos: usize,
    },
}

/// Streaming `std::io::Read` decompressor for an OPC ZIP entry with cumulative zip-bomb and CRC-32 verification.
pub(crate) struct OpcEntryStream<B: AsRef<[u8]>> {
    entry: String,
    bytes: B,
    data_start: usize,
    data_end: usize,
    mode: StreamMode,
    declared_uncomp: u64,
    crc32_expected: u32,
    budget: DecompressionBudget,
    emitted: u64,
    hasher: crc32fast::Hasher,
    finished: bool,
    error: Option<OpcError>,
}

impl<B: AsRef<[u8]>> OpcEntryStream<B> {
    #[inline]
    pub fn emitted_bytes(&self) -> u64 {
        self.emitted
    }

    #[cfg(not(target_arch = "wasm32"))]
    #[inline]
    pub fn compressed_len(&self) -> usize {
        self.data_end.saturating_sub(self.data_start)
    }

    pub fn take_error(&mut self) -> Option<OpcError> {
        self.error.take()
    }

    /// Returns `(emitted_uncompressed_bytes, compressed_bytes)` for charging the archive budget.
    pub fn byte_counts(&self) -> (u64, u64) {
        (self.emitted, (self.data_end - self.data_start) as u64)
    }

    /// Drains any unread trailing bytes and validates exact uncompressed size and CRC-32 checksum.
    pub fn finish(&mut self) -> Result<(), OpcError> {
        if let Some(err) = self.error.take() {
            return Err(err);
        }
        if !self.finished {
            let mut scratch = [0u8; 8192];
            while !self.finished {
                match self.read(&mut scratch) {
                    Ok(0) => break,
                    Ok(_) => {}
                    Err(_) => {
                        if let Some(err) = self.error.take() {
                            return Err(err);
                        }
                        return Err(OpcError::DecompressionFailed {
                            entry: self.entry.clone(),
                            detail: "unexpected stream read error".to_string(),
                        });
                    }
                }
            }
        }
        if let Some(err) = self.error.take() {
            return Err(err);
        }
        Ok(())
    }

    fn fail(&mut self, err: OpcError) -> io::Error {
        let msg = err.to_string();
        self.finished = true;
        self.error = Some(err);
        io::Error::other(msg)
    }

    fn verify_eof(&mut self) -> Result<(), OpcError> {
        if self.emitted != self.declared_uncomp {
            return Err(OpcError::SizeMismatch {
                entry: self.entry.clone(),
                expected: usize::try_from(self.declared_uncomp).unwrap_or(usize::MAX),
                actual: usize::try_from(self.emitted).unwrap_or(usize::MAX),
            });
        }
        let crc_actual = self.hasher.clone().finalize();
        if crc_actual != self.crc32_expected {
            return Err(OpcError::Crc32Mismatch {
                entry: self.entry.clone(),
                expected: self.crc32_expected,
                actual: crc_actual,
            });
        }
        Ok(())
    }
}

impl<B: AsRef<[u8]>> Read for OpcEntryStream<B> {
    fn read(&mut self, buf: &mut [u8]) -> io::Result<usize> {
        if let Some(ref err) = self.error {
            return Err(io::Error::other(err.to_string()));
        }
        if self.finished || buf.is_empty() {
            return Ok(0);
        }

        let comp_slice = &self.bytes.as_ref()[self.data_start..self.data_end];
        let (written, reached_end) = match &mut self.mode {
            StreamMode::Stored { pos } => {
                let avail = &comp_slice[*pos..];
                let n = avail.len().min(buf.len());
                buf[..n].copy_from_slice(&avail[..n]);
                *pos += n;
                (n, *pos >= comp_slice.len())
            }
            StreamMode::Deflate { engine, in_pos } => {
                let mut total_written = 0usize;
                let mut ended = false;
                while total_written == 0 {
                    match engine.step(&comp_slice[*in_pos..], buf) {
                        Ok((consumed, written, is_end)) => {
                            *in_pos += consumed;
                            total_written += written;
                            if is_end {
                                ended = true;
                                break;
                            }
                            if written == 0 && consumed == 0 {
                                return Err(self.fail(OpcError::DecompressionFailed {
                                    entry: self.entry.clone(),
                                    detail: "truncated or stalled DEFLATE stream".to_string(),
                                }));
                            }
                        }
                        Err(detail) => {
                            return Err(self.fail(OpcError::DecompressionFailed {
                                entry: self.entry.clone(),
                                detail,
                            }));
                        }
                    }
                }
                (total_written, ended)
            }
        };

        if written > 0 {
            self.hasher.update(&buf[..written]);
            self.emitted = self.emitted.saturating_add(written as u64);
            let comp_len = (self.data_end - self.data_start) as u64;
            if self.emitted > self.declared_uncomp {
                return Err(self.fail(OpcError::DecompressionLimitExceeded {
                    entry: self.entry.clone(),
                    limit_bytes: self.budget.streamed_limit_usize(),
                }));
            }
            if let Err(err) = self
                .budget
                .check_projected_streamed(&self.entry, self.emitted, comp_len)
            {
                return Err(self.fail(err));
            }
        }

        if reached_end {
            self.finished = true;
            if let Err(err) = self.verify_eof() {
                return Err(self.fail(err));
            }
        }

        Ok(written)
    }
}

fn find_eocd(bytes: &[u8]) -> Option<usize> {
    if bytes.len() < 22 {
        return None;
    }
    let min_pos = bytes.len().saturating_sub(22 + (u16::MAX as usize));
    let max_pos = bytes.len() - 22;

    // First pass: exact comment-length match at EOF.
    for pos in (min_pos..=max_pos).rev() {
        if read_u32_le(bytes, pos) == Some(SIG_EOCD) {
            let comment_len = read_u16_le(bytes, pos + 20)? as usize;
            if pos + 22 + comment_len == bytes.len() {
                return Some(pos);
            }
        }
    }

    // Second pass: tolerate benign trailing padding bytes after EOCD comment.
    (min_pos..=max_pos)
        .rev()
        .find(|&pos| read_u32_le(bytes, pos) == Some(SIG_EOCD))
}

fn resolve_zip64_eocd(
    bytes: &[u8],
    eocd_pos: usize,
    entries_16: u16,
    cd_size_32: u32,
    cd_offset_32: u32,
) -> Result<(u64, u64, u64), OpcError> {
    let needs_zip64 =
        entries_16 == u16::MAX || cd_size_32 == u32::MAX || cd_offset_32 == u32::MAX;

    if eocd_pos >= 20 {
        let loc_pos = eocd_pos - 20;
        if read_u32_le(bytes, loc_pos) == Some(SIG_ZIP64_EOCD_LOCATOR) {
            let z64_off_u64 = read_u64_le(bytes, loc_pos + 8)
                .ok_or(OpcError::TruncatedHeader("ZIP64 EOCD Locator"))?;
            let z64_pos = usize::try_from(z64_off_u64)
                .map_err(|_| OpcError::TruncatedHeader("ZIP64 EOCD offset overflow"))?;
            if z64_pos.saturating_add(56) > bytes.len() {
                return Err(OpcError::TruncatedHeader("ZIP64 EOCD Record"));
            }
            let sig = read_u32_le(bytes, z64_pos)
                .ok_or(OpcError::TruncatedHeader("ZIP64 EOCD signature"))?;
            if sig != SIG_ZIP64_EOCD_RECORD {
                return Err(OpcError::InvalidSignature {
                    context: "ZIP64 EOCD Record",
                    found: sig,
                });
            }
            let entries = read_u64_le(bytes, z64_pos + 32)
                .ok_or(OpcError::TruncatedHeader("ZIP64 EOCD entries"))?;
            let cd_size = read_u64_le(bytes, z64_pos + 40)
                .ok_or(OpcError::TruncatedHeader("ZIP64 EOCD cd_size"))?;
            let cd_offset = read_u64_le(bytes, z64_pos + 48)
                .ok_or(OpcError::TruncatedHeader("ZIP64 EOCD cd_offset"))?;
            return Ok((entries, cd_size, cd_offset));
        }
    }

    if needs_zip64 {
        return Err(OpcError::TruncatedHeader(
            "ZIP64 sentinel present without ZIP64 EOCD Locator",
        ));
    }

    Ok((entries_16 as u64, cd_size_32 as u64, cd_offset_32 as u64))
}

fn parse_zip64_extra(
    extra: &[u8],
    uncomp_32: u32,
    comp_32: u32,
    local_off_32: u32,
) -> Result<(u64, u64, u64), OpcError> {
    let mut uncomp = uncomp_32 as u64;
    let mut comp = comp_32 as u64;
    let mut local_off = local_off_32 as u64;

    if uncomp_32 != u32::MAX && comp_32 != u32::MAX && local_off_32 != u32::MAX {
        return Ok((uncomp, comp, local_off));
    }

    let mut pos = 0usize;
    while pos.saturating_add(4) <= extra.len() {
        let header_id =
            read_u16_le(extra, pos).ok_or(OpcError::TruncatedHeader("ZIP64 extra header_id"))?;
        let data_size = read_u16_le(extra, pos + 2)
            .ok_or(OpcError::TruncatedHeader("ZIP64 extra data_size"))?
            as usize;
        let block_start = pos + 4;
        let block_end = block_start
            .checked_add(data_size)
            .filter(|&end| end <= extra.len())
            .ok_or(OpcError::TruncatedHeader("ZIP64 extra field"))?;

        if header_id == EXTRA_ID_ZIP64 {
            let block = &extra[block_start..block_end];
            let mut bpos = 0usize;
            if uncomp_32 == u32::MAX {
                uncomp = read_u64_le(block, bpos)
                    .ok_or(OpcError::TruncatedHeader("ZIP64 uncompressed size"))?;
                bpos += 8;
            }
            if comp_32 == u32::MAX {
                comp = read_u64_le(block, bpos)
                    .ok_or(OpcError::TruncatedHeader("ZIP64 compressed size"))?;
                bpos += 8;
            }
            if local_off_32 == u32::MAX {
                local_off = read_u64_le(block, bpos)
                    .ok_or(OpcError::TruncatedHeader("ZIP64 local header offset"))?;
            }
            return Ok((uncomp, comp, local_off));
        }

        pos = block_end;
    }

    Err(OpcError::TruncatedHeader(
        "missing ZIP64 extra field for 0xFFFFFFFF sentinel",
    ))
}

struct WrittenEntryMeta {
    name: String,
    flags: u16,
    method: u16,
    crc32: u32,
    comp_size: u64,
    uncomp_size: u64,
    local_offset: u64,
}

/// In the browser `miniz_oxide` packs worksheets 2.5 times faster at level 5 than at 6 for a file 1%
/// to 2% larger, still smaller than what level 6 of the native `zlib-rs` gives.
const DEFAULT_DEFLATE_LEVEL: u8 = if cfg!(target_arch = "wasm32") { 5 } else { 6 };

/// Deterministic pure-Rust OPC ZIP writer supporting `STORED` & `DEFLATE` and automatic `ZIP64`
/// fallback when archive size or entry count exceeds 32-bit ZIP bounds.
pub struct OpcWriter {
    buf: Vec<u8>,
    cd_entries: Vec<WrittenEntryMeta>,
    written_names_lower: HashSet<String>,
    deflate_level: u8,
}

impl Default for OpcWriter {
    fn default() -> Self {
        Self::new()
    }
}

impl OpcWriter {
    pub fn new() -> Self {
        Self {
            buf: Vec::with_capacity(16 * 1024),
            cd_entries: Vec::new(),
            written_names_lower: HashSet::new(),
            deflate_level: DEFAULT_DEFLATE_LEVEL,
        }
    }

    pub fn with_deflate_level(level: u8) -> Self {
        Self {
            buf: Vec::with_capacity(16 * 1024),
            cd_entries: Vec::new(),
            written_names_lower: HashSet::new(),
            deflate_level: level.min(10),
        }
    }

    /// Chooses `Stored` for pre-compressed media (`png`, `jpg`, `jpeg`, `gif`, `webp`) or tiny
    /// payloads, and `Deflate` for XML/binary parts.
    pub fn add_auto(&mut self, path: &str, data: &[u8]) -> Result<(), OpcError> {
        let lower = path.to_ascii_lowercase();
        let is_precompressed_media = lower.ends_with(".png")
            || lower.ends_with(".jpg")
            || lower.ends_with(".jpeg")
            || lower.ends_with(".gif")
            || lower.ends_with(".webp");
        let mode = if is_precompressed_media || data.len() < 48 {
            ZipCompression::Stored
        } else {
            ZipCompression::Deflate
        };
        self.add_entry(path, data, mode)
    }

    /// Appends a single file entry to the ZIP stream after path-safety validation.
    pub fn add_entry(
        &mut self,
        path: &str,
        data: &[u8],
        compression: ZipCompression,
    ) -> Result<(), OpcError> {
        let Some(clean_name) = sanitize_opc_path(path)? else {
            return Err(OpcError::PathTraversal(path.to_string()));
        };
        if !self
            .written_names_lower
            .insert(clean_name.to_ascii_lowercase())
        {
            return Err(OpcError::DuplicateEntry(clean_name));
        }

        let crc32 = crc32fast::hash(data);
        let uncomp_size = data.len() as u64;

        let (method, compressed_buf);
        let payload: &[u8] = match compression {
            ZipCompression::Stored => {
                method = METHOD_STORED;
                data
            }
            ZipCompression::Deflate => {
                compressed_buf = compress_raw_deflate_to_vec(data, self.deflate_level);
                match &compressed_buf {
                    Some(packed) if packed.len() < data.len() => {
                        method = METHOD_DEFLATE;
                        packed.as_slice()
                    }
                    _ => {
                        method = METHOD_STORED;
                        data
                    }
                }
            }
        };

        let comp_size = payload.len() as u64;
        let local_offset = self.buf.len() as u64;
        let flags = if clean_name.is_ascii() {
            0
        } else {
            FLAG_UTF8_NAME
        };

        let needs_local_z64 = uncomp_size >= u32::MAX as u64 || comp_size >= u32::MAX as u64;
        let version_needed: u16 = if needs_local_z64 { 45 } else { 20 };

        let mut local_extra = Vec::new();
        if needs_local_z64 {
            local_extra.extend_from_slice(&EXTRA_ID_ZIP64.to_le_bytes());
            local_extra.extend_from_slice(&16u16.to_le_bytes());
            local_extra.extend_from_slice(&uncomp_size.to_le_bytes());
            local_extra.extend_from_slice(&comp_size.to_le_bytes());
        }

        // Local File Header (30 bytes + name + extra)
        self.buf
            .extend_from_slice(&SIG_LOCAL_FILE_HEADER.to_le_bytes());
        self.buf.extend_from_slice(&version_needed.to_le_bytes());
        self.buf.extend_from_slice(&flags.to_le_bytes());
        self.buf.extend_from_slice(&method.to_le_bytes());
        self.buf.extend_from_slice(&DOS_DEFAULT_TIME.to_le_bytes());
        self.buf.extend_from_slice(&DOS_DEFAULT_DATE.to_le_bytes());
        self.buf.extend_from_slice(&crc32.to_le_bytes());
        let local_comp_32 = if needs_local_z64 {
            u32::MAX
        } else {
            comp_size as u32
        };
        let local_uncomp_32 = if needs_local_z64 {
            u32::MAX
        } else {
            uncomp_size as u32
        };
        self.buf.extend_from_slice(&local_comp_32.to_le_bytes());
        self.buf.extend_from_slice(&local_uncomp_32.to_le_bytes());
        self.buf
            .extend_from_slice(&(clean_name.len() as u16).to_le_bytes());
        self.buf
            .extend_from_slice(&(local_extra.len() as u16).to_le_bytes());
        self.buf.extend_from_slice(clean_name.as_bytes());
        self.buf.extend_from_slice(&local_extra);
        self.buf.extend_from_slice(payload);

        self.cd_entries.push(WrittenEntryMeta {
            name: clean_name,
            flags,
            method,
            crc32,
            comp_size,
            uncomp_size,
            local_offset,
        });
        Ok(())
    }

    /// Writes an already-`DEFLATE`-compressed entry verbatim with known `uncompressed_len` and
    /// `crc32`, avoiding decompression and recompression on round-trip of large media entries.
    pub fn add_precompressed_deflate(
        &mut self,
        path: &str,
        compressed: &[u8],
        uncompressed_len: u64,
        crc32: u32,
    ) -> Result<(), OpcError> {
        let Some(clean_name) = sanitize_opc_path(path)? else {
            return Err(OpcError::PathTraversal(path.to_string()));
        };
        if !self
            .written_names_lower
            .insert(clean_name.to_ascii_lowercase())
        {
            return Err(OpcError::DuplicateEntry(clean_name));
        }

        let method = METHOD_DEFLATE;
        let comp_size = compressed.len() as u64;
        let uncomp_size = uncompressed_len;
        let local_offset = self.buf.len() as u64;
        let flags = if clean_name.is_ascii() {
            0
        } else {
            FLAG_UTF8_NAME
        };

        let needs_local_z64 = uncomp_size >= u32::MAX as u64 || comp_size >= u32::MAX as u64;
        let version_needed: u16 = if needs_local_z64 { 45 } else { 20 };

        let mut local_extra = Vec::new();
        if needs_local_z64 {
            local_extra.extend_from_slice(&EXTRA_ID_ZIP64.to_le_bytes());
            local_extra.extend_from_slice(&16u16.to_le_bytes());
            local_extra.extend_from_slice(&uncomp_size.to_le_bytes());
            local_extra.extend_from_slice(&comp_size.to_le_bytes());
        }

        self.buf
            .extend_from_slice(&SIG_LOCAL_FILE_HEADER.to_le_bytes());
        self.buf.extend_from_slice(&version_needed.to_le_bytes());
        self.buf.extend_from_slice(&flags.to_le_bytes());
        self.buf.extend_from_slice(&method.to_le_bytes());
        self.buf.extend_from_slice(&DOS_DEFAULT_TIME.to_le_bytes());
        self.buf.extend_from_slice(&DOS_DEFAULT_DATE.to_le_bytes());
        self.buf.extend_from_slice(&crc32.to_le_bytes());
        let local_comp_32 = if needs_local_z64 {
            u32::MAX
        } else {
            comp_size as u32
        };
        let local_uncomp_32 = if needs_local_z64 {
            u32::MAX
        } else {
            uncomp_size as u32
        };
        self.buf.extend_from_slice(&local_comp_32.to_le_bytes());
        self.buf.extend_from_slice(&local_uncomp_32.to_le_bytes());
        self.buf
            .extend_from_slice(&(clean_name.len() as u16).to_le_bytes());
        self.buf
            .extend_from_slice(&(local_extra.len() as u16).to_le_bytes());
        self.buf.extend_from_slice(clean_name.as_bytes());
        self.buf.extend_from_slice(&local_extra);
        self.buf.extend_from_slice(compressed);

        self.cd_entries.push(WrittenEntryMeta {
            name: clean_name,
            flags,
            method,
            crc32,
            comp_size,
            uncomp_size,
            local_offset,
        });
        Ok(())
    }

    /// Opens a streaming entry writer that compresses chunks directly into the underlying ZIP
    /// buffer on the fly without materializing the full uncompressed XML payload in RAM.
    pub fn begin_stream_entry(
        &mut self,
        path: &str,
        compression: ZipCompression,
    ) -> Result<OpcEntryWriter<'_>, OpcError> {
        let Some(clean_name) = sanitize_opc_path(path)? else {
            return Err(OpcError::PathTraversal(path.to_string()));
        };
        if !self
            .written_names_lower
            .insert(clean_name.to_ascii_lowercase())
        {
            return Err(OpcError::DuplicateEntry(clean_name));
        }

        let method = match compression {
            ZipCompression::Stored => METHOD_STORED,
            ZipCompression::Deflate => METHOD_DEFLATE,
        };
        let local_offset = self.buf.len() as u64;
        let flags = if clean_name.is_ascii() {
            0
        } else {
            FLAG_UTF8_NAME
        };

        // Write Local File Header with placeholder crc32/sizes; patched in-place on `finish()`.
        self.buf
            .extend_from_slice(&SIG_LOCAL_FILE_HEADER.to_le_bytes());
        self.buf.extend_from_slice(&20u16.to_le_bytes()); // version needed
        self.buf.extend_from_slice(&flags.to_le_bytes());
        self.buf.extend_from_slice(&method.to_le_bytes());
        self.buf.extend_from_slice(&DOS_DEFAULT_TIME.to_le_bytes());
        self.buf.extend_from_slice(&DOS_DEFAULT_DATE.to_le_bytes());
        self.buf.extend_from_slice(&0u32.to_le_bytes()); // crc32 placeholder
        self.buf.extend_from_slice(&0u32.to_le_bytes()); // comp_size placeholder
        self.buf.extend_from_slice(&0u32.to_le_bytes()); // uncomp_size placeholder
        self.buf
            .extend_from_slice(&(clean_name.len() as u16).to_le_bytes());
        self.buf.extend_from_slice(&0u16.to_le_bytes()); // extra_len = 0
        self.buf.extend_from_slice(clean_name.as_bytes());
        let data_start = self.buf.len();

        let mode = match compression {
            ZipCompression::Stored => StreamWriteMode::Stored,
            #[cfg(not(target_arch = "wasm32"))]
            ZipCompression::Deflate => StreamWriteMode::Deflate {
                compressor: flate2::Compress::new(
                    flate2::Compression::new(u32::from(self.deflate_level).min(9)),
                    false,
                ),
            },
            #[cfg(target_arch = "wasm32")]
            ZipCompression::Deflate => {
                // `window_bits = -15` emits raw DEFLATE (RFC 1951) with no zlib wrapper header.
                let comp_flags =
                    create_comp_flags_from_zip_params(self.deflate_level as i32, -15, 0);
                StreamWriteMode::Deflate {
                    compressor: Box::new(CompressorOxide::new(comp_flags)),
                    scratch: vec![0u8; 32 * 1024],
                }
            }
        };

        Ok(OpcEntryWriter {
            opc: self,
            name: clean_name,
            flags,
            method,
            local_offset,
            data_start,
            hasher: crc32fast::Hasher::new(),
            uncomp_size: 0,
            mode,
            finished: false,
        })
    }

    /// Finalizes the Central Directory (and ZIP64 EOCD if required) and returns the ZIP byte vector.
    pub fn finish(mut self) -> Vec<u8> {
        let cd_offset = self.buf.len() as u64;
        let mut any_z64 = false;

        for entry in &self.cd_entries {
            let uncomp_z64 = entry.uncomp_size >= u32::MAX as u64;
            let comp_z64 = entry.comp_size >= u32::MAX as u64;
            let off_z64 = entry.local_offset >= u32::MAX as u64;
            let entry_z64 = uncomp_z64 || comp_z64 || off_z64;
            any_z64 |= entry_z64;

            let mut cd_extra = Vec::new();
            if entry_z64 {
                let mut z64_payload = Vec::with_capacity(24);
                if uncomp_z64 {
                    z64_payload.extend_from_slice(&entry.uncomp_size.to_le_bytes());
                }
                if comp_z64 {
                    z64_payload.extend_from_slice(&entry.comp_size.to_le_bytes());
                }
                if off_z64 {
                    z64_payload.extend_from_slice(&entry.local_offset.to_le_bytes());
                }
                cd_extra.extend_from_slice(&EXTRA_ID_ZIP64.to_le_bytes());
                cd_extra.extend_from_slice(&(z64_payload.len() as u16).to_le_bytes());
                cd_extra.extend_from_slice(&z64_payload);
            }

            let ver_needed: u16 = if entry_z64 { 45 } else { 20 };
            let comp_32 = if comp_z64 {
                u32::MAX
            } else {
                entry.comp_size as u32
            };
            let uncomp_32 = if uncomp_z64 {
                u32::MAX
            } else {
                entry.uncomp_size as u32
            };
            let off_32 = if off_z64 {
                u32::MAX
            } else {
                entry.local_offset as u32
            };

            self.buf
                .extend_from_slice(&SIG_CENTRAL_DIR_HEADER.to_le_bytes());
            self.buf.extend_from_slice(&ver_needed.to_le_bytes()); // version made by
            self.buf.extend_from_slice(&ver_needed.to_le_bytes()); // version needed
            self.buf.extend_from_slice(&entry.flags.to_le_bytes());
            self.buf.extend_from_slice(&entry.method.to_le_bytes());
            self.buf.extend_from_slice(&DOS_DEFAULT_TIME.to_le_bytes());
            self.buf.extend_from_slice(&DOS_DEFAULT_DATE.to_le_bytes());
            self.buf.extend_from_slice(&entry.crc32.to_le_bytes());
            self.buf.extend_from_slice(&comp_32.to_le_bytes());
            self.buf.extend_from_slice(&uncomp_32.to_le_bytes());
            self.buf
                .extend_from_slice(&(entry.name.len() as u16).to_le_bytes());
            self.buf
                .extend_from_slice(&(cd_extra.len() as u16).to_le_bytes());
            self.buf.extend_from_slice(&0u16.to_le_bytes()); // file comment len
            self.buf.extend_from_slice(&0u16.to_le_bytes()); // disk number start
            self.buf.extend_from_slice(&0u16.to_le_bytes()); // internal attrs
            self.buf.extend_from_slice(&0u32.to_le_bytes()); // external attrs
            self.buf.extend_from_slice(&off_32.to_le_bytes());
            self.buf.extend_from_slice(entry.name.as_bytes());
            self.buf.extend_from_slice(&cd_extra);
        }

        let cd_size = (self.buf.len() as u64) - cd_offset;
        let entry_count = self.cd_entries.len() as u64;
        let needs_eocd64 = any_z64
            || entry_count >= u16::MAX as u64
            || cd_size >= u32::MAX as u64
            || cd_offset >= u32::MAX as u64;

        if needs_eocd64 {
            let z64_eocd_offset = self.buf.len() as u64;
            // ZIP64 End of Central Directory Record (56 bytes total; size of remaining record = 44)
            self.buf
                .extend_from_slice(&SIG_ZIP64_EOCD_RECORD.to_le_bytes());
            self.buf.extend_from_slice(&44u64.to_le_bytes());
            self.buf.extend_from_slice(&45u16.to_le_bytes()); // version made by
            self.buf.extend_from_slice(&45u16.to_le_bytes()); // version needed
            self.buf.extend_from_slice(&0u32.to_le_bytes()); // disk number
            self.buf.extend_from_slice(&0u32.to_le_bytes()); // disk with CD
            self.buf.extend_from_slice(&entry_count.to_le_bytes());
            self.buf.extend_from_slice(&entry_count.to_le_bytes());
            self.buf.extend_from_slice(&cd_size.to_le_bytes());
            self.buf.extend_from_slice(&cd_offset.to_le_bytes());

            // ZIP64 End of Central Directory Locator (20 bytes)
            self.buf
                .extend_from_slice(&SIG_ZIP64_EOCD_LOCATOR.to_le_bytes());
            self.buf.extend_from_slice(&0u32.to_le_bytes()); // disk with ZIP64 EOCD
            self.buf.extend_from_slice(&z64_eocd_offset.to_le_bytes());
            self.buf.extend_from_slice(&1u32.to_le_bytes()); // total disks
        }

        // Standard End of Central Directory Record (22 bytes)
        let entries_16 = if entry_count >= u16::MAX as u64 {
            u16::MAX
        } else {
            entry_count as u16
        };
        let cd_size_32 = if cd_size >= u32::MAX as u64 {
            u32::MAX
        } else {
            cd_size as u32
        };
        let cd_off_32 = if cd_offset >= u32::MAX as u64 {
            u32::MAX
        } else {
            cd_offset as u32
        };

        self.buf.extend_from_slice(&SIG_EOCD.to_le_bytes());
        self.buf.extend_from_slice(&0u16.to_le_bytes()); // disk number
        self.buf.extend_from_slice(&0u16.to_le_bytes()); // disk with CD
        self.buf.extend_from_slice(&entries_16.to_le_bytes());
        self.buf.extend_from_slice(&entries_16.to_le_bytes());
        self.buf.extend_from_slice(&cd_size_32.to_le_bytes());
        self.buf.extend_from_slice(&cd_off_32.to_le_bytes());
        self.buf.extend_from_slice(&0u16.to_le_bytes()); // comment length

        self.buf
    }
}

enum StreamWriteMode {
    Stored,
    #[cfg(not(target_arch = "wasm32"))]
    Deflate {
        compressor: flate2::Compress,
    },
    #[cfg(target_arch = "wasm32")]
    Deflate {
        compressor: Box<CompressorOxide>,
        scratch: Vec<u8>,
    },
}

/// Streaming [`std::io::Write`] handle that compresses and checksums an OPC ZIP entry directly
/// into [`OpcWriter`]'s output buffer without buffering the full uncompressed entry in memory.
pub struct OpcEntryWriter<'a> {
    opc: &'a mut OpcWriter,
    name: String,
    flags: u16,
    method: u16,
    local_offset: u64,
    data_start: usize,
    hasher: crc32fast::Hasher,
    uncomp_size: u64,
    mode: StreamWriteMode,
    finished: bool,
}

impl OpcEntryWriter<'_> {
    /// Finalizes the DEFLATE stream (if compressed), patches the Local File Header with exact
    /// CRC-32 and byte sizes (or writes a ZIP64 Data Descriptor when >= 4 GiB), and registers
    /// the entry in the Central Directory.
    pub fn finish(mut self) -> Result<(), OpcError> {
        self.finish_inner()
    }

    fn finish_inner(&mut self) -> Result<(), OpcError> {
        if self.finished {
            return Ok(());
        }
        self.finished = true;

        #[cfg(not(target_arch = "wasm32"))]
        if let StreamWriteMode::Deflate { compressor } = &mut self.mode {
            let mut stalled = false;
            loop {
                if self.opc.buf.capacity() - self.opc.buf.len() < 16 * 1024 {
                    self.opc.buf.reserve(32 * 1024);
                }
                let out_before = compressor.total_out();
                match compressor.compress_vec(&[], &mut self.opc.buf, flate2::FlushCompress::Finish)
                {
                    Ok(flate2::Status::StreamEnd) => break,
                    Ok(flate2::Status::Ok | flate2::Status::BufError) => {
                        let written = (compressor.total_out() - out_before) as usize;
                        if written == 0 {
                            if stalled {
                                return Err(OpcError::DecompressionFailed {
                                    entry: self.name.clone(),
                                    detail: "streaming DEFLATE finish stalled".to_string(),
                                });
                            }
                            stalled = true;
                            let extra = (self.opc.buf.capacity() - self.opc.buf.len())
                                .saturating_add(32 * 1024);
                            self.opc.buf.reserve(extra);
                        } else {
                            stalled = false;
                        }
                    }
                    Err(err) => {
                        return Err(OpcError::DecompressionFailed {
                            entry: self.name.clone(),
                            detail: format!("streaming DEFLATE finish failed: {err}"),
                        });
                    }
                }
            }
        }

        #[cfg(target_arch = "wasm32")]
        if let StreamWriteMode::Deflate {
            compressor,
            scratch,
        } = &mut self.mode
        {
            loop {
                let res = stream_deflate(compressor, &[], scratch, MZFlush::Finish);
                if res.bytes_written > 0 {
                    self.opc
                        .buf
                        .extend_from_slice(&scratch[..res.bytes_written]);
                }
                match res.status {
                    Ok(MZStatus::StreamEnd) => break,
                    Ok(MZStatus::Ok) => continue,
                    Ok(MZStatus::NeedDict) | Err(_) => {
                        return Err(OpcError::DecompressionFailed {
                            entry: self.name.clone(),
                            detail: "streaming DEFLATE finish failed".to_string(),
                        });
                    }
                }
            }
        }

        let crc32 = self.hasher.clone().finalize();
        let comp_size = (self.opc.buf.len() - self.data_start) as u64;
        let off = self.local_offset as usize;
        let mut final_flags = self.flags;

        if self.uncomp_size < u32::MAX as u64 && comp_size < u32::MAX as u64 {
            self.opc.buf[off + 14..off + 18].copy_from_slice(&crc32.to_le_bytes());
            self.opc.buf[off + 18..off + 22].copy_from_slice(&(comp_size as u32).to_le_bytes());
            self.opc.buf[off + 22..off + 26]
                .copy_from_slice(&(self.uncomp_size as u32).to_le_bytes());
        } else {
            final_flags |= FLAG_DATA_DESCRIPTOR;
            self.opc.buf[off + 4..off + 6].copy_from_slice(&45u16.to_le_bytes());
            self.opc.buf[off + 6..off + 8].copy_from_slice(&final_flags.to_le_bytes());
            self.opc
                .buf
                .extend_from_slice(&SIG_DATA_DESCRIPTOR.to_le_bytes());
            self.opc.buf.extend_from_slice(&crc32.to_le_bytes());
            self.opc.buf.extend_from_slice(&comp_size.to_le_bytes());
            self.opc
                .buf
                .extend_from_slice(&self.uncomp_size.to_le_bytes());
        }

        self.opc.cd_entries.push(WrittenEntryMeta {
            name: std::mem::take(&mut self.name),
            flags: final_flags,
            method: self.method,
            crc32,
            comp_size,
            uncomp_size: self.uncomp_size,
            local_offset: self.local_offset,
        });
        Ok(())
    }
}

impl Write for OpcEntryWriter<'_> {
    fn write(&mut self, buf: &[u8]) -> io::Result<usize> {
        if buf.is_empty() {
            return Ok(0);
        }
        self.hasher.update(buf);
        self.uncomp_size = self.uncomp_size.saturating_add(buf.len() as u64);

        match &mut self.mode {
            StreamWriteMode::Stored => {
                self.opc.buf.extend_from_slice(buf);
            }
            #[cfg(not(target_arch = "wasm32"))]
            StreamWriteMode::Deflate { compressor } => {
                let mut pos = 0usize;
                let mut stalled = false;
                while pos < buf.len() {
                    if self.opc.buf.capacity() - self.opc.buf.len() < 32 * 1024 {
                        self.opc.buf.reserve(64 * 1024);
                    }
                    let in_before = compressor.total_in();
                    let out_before = compressor.total_out();
                    let status = compressor
                        .compress_vec(&buf[pos..], &mut self.opc.buf, flate2::FlushCompress::None)
                        .map_err(|err| {
                            io::Error::other(format!("streaming DEFLATE failed: {err}"))
                        })?;
                    let consumed = (compressor.total_in() - in_before) as usize;
                    let written = (compressor.total_out() - out_before) as usize;
                    pos += consumed;
                    match status {
                        flate2::Status::Ok | flate2::Status::BufError => {
                            if consumed == 0 && written == 0 {
                                if stalled {
                                    return Err(io::Error::other(
                                        "streaming DEFLATE made no progress",
                                    ));
                                }
                                stalled = true;
                                let extra = (self.opc.buf.capacity() - self.opc.buf.len())
                                    .saturating_add(64 * 1024);
                                self.opc.buf.reserve(extra);
                            } else {
                                stalled = false;
                            }
                        }
                        flate2::Status::StreamEnd => break,
                    }
                }
            }
            #[cfg(target_arch = "wasm32")]
            StreamWriteMode::Deflate {
                compressor,
                scratch,
            } => {
                let mut pos = 0usize;
                while pos < buf.len() {
                    let res = stream_deflate(compressor, &buf[pos..], scratch, MZFlush::None);
                    if res.bytes_written > 0 {
                        self.opc
                            .buf
                            .extend_from_slice(&scratch[..res.bytes_written]);
                    }
                    pos += res.bytes_consumed;
                    match res.status {
                        Ok(MZStatus::Ok) => {
                            if res.bytes_consumed == 0 && res.bytes_written == 0 {
                                return Err(io::Error::other(
                                    "streaming DEFLATE made no progress",
                                ));
                            }
                        }
                        Ok(MZStatus::StreamEnd) => break,
                        Ok(MZStatus::NeedDict) => {
                            return Err(io::Error::other(
                                "streaming DEFLATE returned unexpected NeedDict",
                            ));
                        }
                        Err(err) => {
                            return Err(io::Error::other(format!(
                                "streaming DEFLATE failed: {err:?}"
                            )));
                        }
                    }
                }
            }
        }
        Ok(buf.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}
