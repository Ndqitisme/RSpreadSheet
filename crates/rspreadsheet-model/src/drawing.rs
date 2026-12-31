//! Spreadsheet drawings (pictures, shapes/textboxes, connectors, and chart/object placeholders)
//! anchored by CRDT-stable [`RowId`]/[`ColId`] coordinates, plus a zero-copy / lazy-DEFLATE
//! [`MediaStore`] with magic-byte MIME sniffing.

use std::collections::BTreeMap;
use std::sync::Arc;

use crate::ids::{ColId, RowId};
use crate::sheet::SheetStore;

/// OpenXML English Metric Units per CSS pixel at 96 DPI (`914_400 / 96 = 9525`).
pub const EMU_PER_PX: f64 = 9525.0;

/// Stable index identifying a deduplicated media asset inside [`MediaStore`].
#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Debug)]
pub struct MediaId(pub u32);

/// Sniffed media format for embedded workbook images (`xl/media/*`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub enum MediaMime {
    Png,
    Jpeg,
    Bmp,
    Gif,
    Webp,
    Emf,
    Wmf,
    #[default]
    Unknown,
}

impl MediaMime {
    /// Returns the canonical MIME type string for browser Blob / data-URI decoding.
    #[inline]
    pub const fn as_mime_str(self) -> &'static str {
        match self {
            Self::Png => "image/png",
            Self::Jpeg => "image/jpeg",
            Self::Bmp => "image/bmp",
            Self::Gif => "image/gif",
            Self::Webp => "image/webp",
            Self::Emf => "image/x-emf",
            Self::Wmf => "image/x-wmf",
            Self::Unknown => "application/octet-stream",
        }
    }

    /// Short uppercase format badge suitable for placeholder cards (e.g. `"EMF"`, `"WMF"`).
    #[inline]
    pub const fn kind_badge(self) -> &'static str {
        match self {
            Self::Png => "PNG",
            Self::Jpeg => "JPEG",
            Self::Bmp => "BMP",
            Self::Gif => "GIF",
            Self::Webp => "WEBP",
            Self::Emf => "EMF",
            Self::Wmf => "WMF",
            Self::Unknown => "IMAGE",
        }
    }

    /// Returns `true` for formats natively decodable by modern browsers (`createImageBitmap` / `<img>`).
    #[inline]
    pub const fn is_browser_renderable(self) -> bool {
        matches!(
            self,
            Self::Png | Self::Jpeg | Self::Bmp | Self::Gif | Self::Webp
        )
    }

    /// Detects media type purely from leading magic bytes — works even for extensionless
    /// `xl/media/image1` entries or misnamed extensions.
    pub fn detect_magic(bytes: &[u8]) -> Self {
        // PNG: `89 50 4E 47` (full 8-byte signature `89 50 4E 47 0D 0A 1A 0A`, accept 4-byte prefix).
        if bytes.len() >= 4 && bytes[0..4] == [0x89, 0x50, 0x4E, 0x47] {
            return Self::Png;
        }
        // JPEG: `FF D8 FF`
        if bytes.len() >= 3 && bytes[0..3] == [0xFF, 0xD8, 0xFF] {
            return Self::Jpeg;
        }
        // BMP: `42 4D` ("BM")
        if bytes.len() >= 2 && bytes[0..2] == [0x42, 0x4D] {
            return Self::Bmp;
        }
        // GIF: `47 49 46 38` ("GIF8")
        if bytes.len() >= 4 && bytes[0..4] == [0x47, 0x49, 0x46, 0x38] {
            return Self::Gif;
        }
        // WebP: `RIFF....WEBP`
        if bytes.len() >= 12 && &bytes[0..4] == b"RIFF" && &bytes[8..12] == b"WEBP" {
            return Self::Webp;
        }
        // EMF: record type `01 00 00 00` at offset 0 AND signature `20 45 4D 46` (" EMF") at offset 40.
        if bytes.len() >= 44
            && bytes[0..4] == [0x01, 0x00, 0x00, 0x00]
            && bytes[40..44] == [0x20, 0x45, 0x4D, 0x46]
        {
            return Self::Emf;
        }
        // WMF: Aldus placeable header (`D7 CD C6 9A`) or standard WMF header (`01 00 09 00` / `02 00 09 00`).
        if bytes.len() >= 4
            && (bytes[0..4] == [0xD7, 0xCD, 0xC6, 0x9A]
                || bytes[0..4] == [0x01, 0x00, 0x09, 0x00]
                || bytes[0..4] == [0x02, 0x00, 0x09, 0x00])
        {
            return Self::Wmf;
        }
        Self::Unknown
    }

    /// Fallback media detection from an OPC path extension when magic bytes are unavailable or unknown.
    pub fn from_path_extension(path: &str) -> Self {
        let filename = match path.rfind('/') {
            Some(idx) => &path[idx + 1..],
            None => path,
        };
        let ext = match filename.rfind('.') {
            Some(idx) => &filename[idx + 1..],
            None => return Self::Unknown,
        };
        if ext.eq_ignore_ascii_case("png") {
            Self::Png
        } else if ext.eq_ignore_ascii_case("jpg") || ext.eq_ignore_ascii_case("jpeg") {
            Self::Jpeg
        } else if ext.eq_ignore_ascii_case("bmp") || ext.eq_ignore_ascii_case("dib") {
            Self::Bmp
        } else if ext.eq_ignore_ascii_case("gif") {
            Self::Gif
        } else if ext.eq_ignore_ascii_case("webp") {
            Self::Webp
        } else if ext.eq_ignore_ascii_case("emf") {
            Self::Emf
        } else if ext.eq_ignore_ascii_case("wmf") {
            Self::Wmf
        } else {
            Self::Unknown
        }
    }

    /// Sniffs magic bytes first, falling back to path extension only if magic bytes are unrecognized.
    pub fn detect(header_bytes: &[u8], path: &str) -> Self {
        let by_magic = Self::detect_magic(header_bytes);
        if by_magic != Self::Unknown {
            by_magic
        } else {
            Self::from_path_extension(path)
        }
    }
}

/// Shared media payload storage supporting zero-copy cloning (`Arc<[u8]>`) and lazy DEFLATE
/// storage for large uncompressed images (e.g. multi-megabyte `.bmp` files).
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum MediaPayload {
    /// Uncompressed raw image bytes (used for small files or already-compressed formats).
    Raw(Arc<[u8]>),
    /// Raw RFC 1951 DEFLATE stream retained verbatim from the OPC ZIP archive and inflated
    /// on demand when requested (keeping e.g. 68 MB of BMPs at ~4 MB in RAM).
    Deflated {
        compressed: Arc<[u8]>,
        uncompressed_len: usize,
        crc32: u32,
    },
}

impl MediaPayload {
    /// Bytes currently retained in memory for this payload.
    #[inline]
    pub fn in_memory_bytes(&self) -> usize {
        match self {
            Self::Raw(bytes) => bytes.len(),
            Self::Deflated { compressed, .. } => compressed.len(),
        }
    }

    /// Uncompressed byte length of the underlying media file.
    #[inline]
    pub fn uncompressed_len(&self) -> usize {
        match self {
            Self::Raw(bytes) => bytes.len(),
            Self::Deflated {
                uncompressed_len, ..
            } => *uncompressed_len,
        }
    }

    #[inline]
    pub fn is_deflated(&self) -> bool {
        matches!(self, Self::Deflated { .. })
    }

    /// Returns a slice of raw uncompressed bytes if stored uncompressed (`MediaPayload::Raw`).
    #[inline]
    pub fn as_raw(&self) -> Option<&[u8]> {
        match self {
            Self::Raw(bytes) => Some(bytes),
            Self::Deflated { .. } => None,
        }
    }
}

/// Single embedded workbook media part (`xl/media/*`).
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct MediaAsset {
    pub path: String,
    pub mime: MediaMime,
    pub payload: MediaPayload,
}

/// Deduplicated workbook media store keyed by [`MediaId`] and case-insensitive OPC path.
///
/// Cloning [`MediaStore`] only increments `Arc` refcounts on payload buffers (zero deep byte copies).
#[derive(Clone, Default, PartialEq, Eq, Debug)]
pub struct MediaStore {
    assets: Vec<MediaAsset>,
    path_index: BTreeMap<String, MediaId>,
}

impl MediaStore {
    #[inline]
    pub fn new() -> Self {
        Self::default()
    }

    #[inline]
    pub fn len(&self) -> usize {
        self.assets.len()
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.assets.is_empty()
    }

    #[inline]
    pub fn get(&self, id: MediaId) -> Option<&MediaAsset> {
        self.assets.get(id.0 as usize)
    }

    /// Looks up a previously registered media asset by OPC path (ASCII case-insensitive).
    pub fn id_by_path(&self, path: &str) -> Option<MediaId> {
        let key = path.trim_start_matches('/').to_ascii_lowercase();
        self.path_index.get(&key).copied()
    }

    /// Inserts or replaces a [`MediaAsset`], deduplicating by case-insensitive OPC path.
    pub fn insert(&mut self, asset: MediaAsset) -> MediaId {
        let key = asset.path.trim_start_matches('/').to_ascii_lowercase();
        if let Some(&existing_id) = self.path_index.get(&key) {
            if let Some(slot) = self.assets.get_mut(existing_id.0 as usize) {
                *slot = asset;
            }
            return existing_id;
        }
        let id = MediaId(self.assets.len() as u32);
        self.assets.push(asset);
        self.path_index.insert(key, id);
        id
    }

    /// Inserts raw image bytes with automatic magic-byte (plus extension fallback) MIME sniffing.
    pub fn insert_raw(
        &mut self,
        path: impl Into<String>,
        bytes: impl Into<Arc<[u8]>>,
    ) -> MediaId {
        let path = path.into();
        let bytes: Arc<[u8]> = bytes.into();
        let mime = MediaMime::detect(&bytes, &path);
        self.insert(MediaAsset {
            path,
            mime,
            payload: MediaPayload::Raw(bytes),
        })
    }

    /// Inserts a lazy raw-DEFLATE media entry with pre-sniffed [`MediaMime`].
    pub fn insert_deflated(
        &mut self,
        path: impl Into<String>,
        mime: MediaMime,
        compressed: impl Into<Arc<[u8]>>,
        uncompressed_len: usize,
        crc32: u32,
    ) -> MediaId {
        self.insert(MediaAsset {
            path: path.into(),
            mime,
            payload: MediaPayload::Deflated {
                compressed: compressed.into(),
                uncompressed_len,
                crc32,
            },
        })
    }

    /// Iterates over all stored `(MediaId, &MediaAsset)` pairs in registration order.
    pub fn iter(&self) -> impl Iterator<Item = (MediaId, &MediaAsset)> {
        self.assets
            .iter()
            .enumerate()
            .map(|(i, a)| (MediaId(i as u32), a))
    }

    /// Sum of bytes retained in RAM across all media payloads.
    pub fn total_in_memory_bytes(&self) -> usize {
        self.assets
            .iter()
            .map(|a| a.payload.in_memory_bytes())
            .sum()
    }

    /// Sum of uncompressed bytes across all media payloads.
    pub fn total_uncompressed_bytes(&self) -> usize {
        self.assets
            .iter()
            .map(|a| a.payload.uncompressed_len())
            .sum()
    }
}

/// Horizontal text alignment inside a DrawingML shape / textbox (`<a:pPr algn="...">`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub enum DrawingHAlign {
    #[default]
    Left,
    Center,
    Right,
}

impl DrawingHAlign {
    #[inline]
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Left => "left",
            Self::Center => "center",
            Self::Right => "right",
        }
    }
}

/// Vertical text alignment inside a DrawingML shape / textbox (`<a:bodyPr anchor="...">`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub enum DrawingVAlign {
    #[default]
    Top,
    Middle,
    Bottom,
}

impl DrawingVAlign {
    #[inline]
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Top => "top",
            Self::Middle => "middle",
            Self::Bottom => "bottom",
        }
    }
}

/// OpenXML `<xdr:twoCellAnchor editAs="...">` sizing behavior.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub enum DrawingEditAs {
    /// Move and size with cells (Excel default).
    #[default]
    TwoCell,
    /// Move with cells, preserve size.
    OneCell,
    /// Do not move or size with cells.
    Absolute,
}

/// Cell-anchored corner point using CRDT-stable [`RowId`]/[`ColId`] plus EMU offsets.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct AnchorPoint {
    pub col: ColId,
    pub col_off_emu: i64,
    pub row: RowId,
    pub row_off_emu: i64,
}

impl AnchorPoint {
    #[inline]
    pub const fn new(col: ColId, col_off_emu: i64, row: RowId, row_off_emu: i64) -> Self {
        Self {
            col,
            col_off_emu,
            row,
            row_off_emu,
        }
    }
}

/// Worksheet drawing positioning anchor (`twoCellAnchor`, `oneCellAnchor`, or `absoluteAnchor`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum DrawingAnchor {
    TwoCell {
        from: AnchorPoint,
        to: AnchorPoint,
        edit_as: DrawingEditAs,
    },
    OneCell {
        from: AnchorPoint,
        ext_cx_emu: i64,
        ext_cy_emu: i64,
    },
    Absolute {
        x_emu: i64,
        y_emu: i64,
        cx_emu: i64,
        cy_emu: i64,
    },
}

impl DrawingAnchor {
    /// Bottom-right cell the anchor holds on to.
    pub fn last_cell(&self) -> Option<AnchorPoint> {
        match *self {
            Self::TwoCell { to, .. } => Some(to),
            Self::OneCell { from, .. } => Some(from),
            Self::Absolute { .. } => None,
        }
    }
}

/// Visual anchor coordinates captured when loading `xl/drawings/drawing*.xml`, or when the drawing
/// was last put somewhere, for when a row or column of the anchor is deleted. Also used by the `.xlsx` writer to skip touching drawing XML when no anchor shifted and to patch only
/// shifted `<xdr:from>`/`<xdr:to>` coordinates when rows/columns were inserted or deleted.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default)]
pub struct InitialAnchorCoords {
    pub from_row: u32,
    pub from_col: u32,
    pub to_row: Option<u32>,
    pub to_col: Option<u32>,
}

/// Where a drawing was put.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct DrawingPlacement {
    pub anchor: DrawingAnchor,
    /// Where the cells of `anchor` were at that moment.
    pub coords: InitialAnchorCoords,
}

impl DrawingPlacement {
    pub fn new(anchor: DrawingAnchor, sheet: &SheetStore) -> Self {
        let row = |at: AnchorPoint| sheet.rows.index_of(at.row);
        let col = |at: AnchorPoint| sheet.cols.index_of(at.col);
        let (from, to) = match anchor {
            DrawingAnchor::TwoCell { from, to, .. } => (Some(from), Some(to)),
            DrawingAnchor::OneCell { from, .. } => (Some(from), None),
            DrawingAnchor::Absolute { .. } => (None, None),
        };
        Self {
            anchor,
            coords: InitialAnchorCoords {
                from_row: from.and_then(row).unwrap_or(0),
                from_col: from.and_then(col).unwrap_or(0),
                to_row: to.and_then(row),
                to_col: to.and_then(col),
            },
        }
    }
}

/// Rendered drawing payload kind.
#[derive(Clone, PartialEq, Debug)]
pub enum DrawingKind {
    Picture {
        media_id: MediaId,
        /// Optional `<a:srcRect>` crop fractions `[left, top, right, bottom]` in `0.0..1.0`.
        crop_ltrb: Option<[f32; 4]>,
        rot_deg: f32,
        flip_h: bool,
        flip_v: bool,
        name: String,
        descr: String,
    },
    Shape {
        prst_geom: String,
        text: String,
        fill_argb: Option<u32>,
        stroke_argb: Option<u32>,
        stroke_width_px: f32,
        font_argb: Option<u32>,
        font_size_pt: f32,
        bold: bool,
        h_align: DrawingHAlign,
        v_align: DrawingVAlign,
        rot_deg: f32,
        flip_h: bool,
        flip_v: bool,
    },
    Connector {
        prst_geom: String,
        stroke_argb: Option<u32>,
        stroke_width_px: f32,
        rot_deg: f32,
        flip_h: bool,
        flip_v: bool,
    },
    Placeholder {
        kind_label: String,
        title: Option<String>,
    },
}

/// The chart a drawing shows. Its [`DrawingKind`] stays the placeholder shown where charts are not
/// drawn.
#[derive(Clone, PartialEq, Eq, Debug, Default)]
pub struct DrawingChart {
    /// Chart part of the opened file.
    pub part: Option<String>,
    /// The chart as XML once it was made or edited here; `None` while it is as in `part`.
    pub xml: Option<Arc<str>>,
    /// The formulas inside the XML in document order, as they read now: they follow the cells, the
    /// XML does not.
    pub formulas: Vec<String>,
}

/// What was done to a drawing since its workbook was loaded.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default)]
pub enum DrawingEdit {
    #[default]
    None,
    /// Moved or resized: every part of its anchor may differ from the source part.
    Placed,
    /// Deleted: kept, hidden, so that saving can take it out of the source part.
    Deleted,
}

/// Single resolved drawing object on a worksheet, ordered by document `z_order`.
#[derive(Clone, PartialEq, Debug)]
pub struct SheetDrawing {
    pub id: u32,
    pub z_order: u32,
    pub anchor: DrawingAnchor,
    pub kind: DrawingKind,
    /// `true` when marked `hidden="1"` in `<xdr:cNvPr>`.
    pub hidden: bool,
    /// For items flattened out of an `<xdr:grpSp>`, normalized sub-rectangle `[u0, v0, uw, vh]`
    /// inside the group's outer [`Self::anchor`] bounding box so row/column resizes keep group
    /// children proportionally aligned.
    pub group_sub_rect: Option<[f32; 4]>,
    /// Source drawing OPC path (e.g. `"xl/drawings/drawing1.xml"`) for lossless round-trip updates.
    pub source_part: Option<String>,
    /// 0-based anchor ordinal within `source_part` (matching top-level `<xdr:*Anchor>` order).
    pub source_anchor_index: Option<usize>,
    /// Visual coordinates of the top-level XML anchor when loaded or last placed.
    pub initial_anchor_coords: Option<InitialAnchorCoords>,
    pub edit: DrawingEdit,
    pub chart: Option<Box<DrawingChart>>,
}

impl SheetDrawing {
    /// A chart that no opened file has.
    pub fn new_chart(id: u32, placement: DrawingPlacement, chart: DrawingChart) -> Self {
        Self {
            id,
            z_order: id,
            anchor: placement.anchor,
            kind: DrawingKind::Placeholder {
                kind_label: "Chart".to_string(),
                title: None,
            },
            hidden: false,
            group_sub_rect: None,
            source_part: None,
            source_anchor_index: None,
            initial_anchor_coords: Some(placement.coords),
            edit: DrawingEdit::None,
            chart: Some(Box::new(chart)),
        }
    }

    /// Puts the drawing somewhere else, or deletes it.
    pub fn place(&mut self, placement: Option<DrawingPlacement>) {
        match placement {
            Some(DrawingPlacement { anchor, coords }) => {
                self.anchor = anchor;
                self.initial_anchor_coords = Some(coords);
                self.edit = DrawingEdit::Placed;
            }
            None => {
                self.hidden = true;
                self.edit = DrawingEdit::Deleted;
            }
        }
    }

    pub fn placement(&self) -> DrawingPlacement {
        DrawingPlacement {
            anchor: self.anchor,
            coords: self.initial_anchor_coords.unwrap_or_default(),
        }
    }

    /// Row and column of a `OneCell` anchor and the way into them. Where the row or column was
    /// deleted, the one that took its place, from its start.
    pub fn one_cell_origin(&self, from: AnchorPoint, sheet: &SheetStore) -> ((u32, i64), (u32, i64)) {
        let was = self.initial_anchor_coords.unwrap_or_default();
        let row = sheet.rows.index_of(from.row).map(|row| (row, from.row_off_emu));
        let col = sheet.cols.index_of(from.col).map(|col| (col, from.col_off_emu));
        (
            row.unwrap_or_else(|| (was.from_row.min(sheet.rows.len().saturating_sub(1)), 0)),
            col.unwrap_or_else(|| (was.from_col.min(sheet.cols.len().saturating_sub(1)), 0)),
        )
    }

    /// Whether both came out of the same top-level anchor, as the members of a group do.
    pub fn shares_anchor(&self, other: &Self) -> bool {
        self.id == other.id
            || (self.source_part.is_some()
                && self.source_anchor_index.is_some()
                && self.source_anchor_index == other.source_anchor_index
                && self.source_part == other.source_part)
    }

    /// `hidden` and `edit` as one byte: 0 and 1 mean what they did before `edit` existed.
    pub fn state_byte(&self) -> u8 {
        u8::from(self.hidden) | (self.edit as u8) << 1
    }

    pub fn state_from_byte(raw: u8) -> Option<(bool, DrawingEdit)> {
        let edit = match raw >> 1 {
            0 => DrawingEdit::None,
            1 => DrawingEdit::Placed,
            2 => DrawingEdit::Deleted,
            _ => return None,
        };
        Some((raw & 1 != 0, edit))
    }
}

impl SheetStore {
    /// Puts `drawing` in the place of the one with this id, or takes that away, and returns what was
    /// there.
    pub fn swap_drawing(&mut self, id: u32, drawing: Option<Box<SheetDrawing>>) -> Option<Box<SheetDrawing>> {
        let at = self.drawings.iter().position(|d| d.id == id);
        match (at, drawing) {
            (Some(at), Some(new)) => Some(Box::new(std::mem::replace(&mut self.drawings[at], *new))),
            (Some(at), None) => Some(Box::new(self.drawings.remove(at))),
            (None, new) => {
                self.drawings.extend(new.map(|d| *d));
                None
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn magic_byte_sniffing_detects_all_formats_even_without_extension() {
        assert_eq!(
            MediaMime::detect(b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR", "xl/media/image1"),
            MediaMime::Png
        );
        assert_eq!(
            MediaMime::detect(b"\xFF\xD8\xFF\xE0\x00\x10JFIF", "xl/media/image2"),
            MediaMime::Jpeg
        );
        assert_eq!(
            MediaMime::detect(b"BM\x36\x00\x00\x00\x00\x00", "xl/media/image3"),
            MediaMime::Bmp
        );
        assert_eq!(
            MediaMime::detect(b"GIF89a\x01\x00\x01\x00", "xl/media/image4"),
            MediaMime::Gif
        );
        assert_eq!(
            MediaMime::detect(b"RIFF\x24\x00\x00\x00WEBPVP8 ", "xl/media/image5"),
            MediaMime::Webp
        );
        let mut emf = vec![0u8; 48];
        emf[0..4].copy_from_slice(&[0x01, 0x00, 0x00, 0x00]);
        emf[40..44].copy_from_slice(b" EMF");
        assert_eq!(MediaMime::detect(&emf, "xl/media/image6"), MediaMime::Emf);
        assert_eq!(
            MediaMime::detect(&[0xD7, 0xCD, 0xC6, 0x9A, 0x00, 0x00], "xl/media/image7"),
            MediaMime::Wmf
        );
        assert_eq!(
            MediaMime::detect(&[0x01, 0x00, 0x09, 0x00, 0x00, 0x03], "xl/media/image8"),
            MediaMime::Wmf
        );
        // Magic bytes take priority over misleading extension.
        assert_eq!(
            MediaMime::detect(b"\x89PNG\r\n\x1a\n", "xl/media/photo.bin"),
            MediaMime::Png
        );
        assert_eq!(
            MediaMime::detect(b"unknown-bytes", "xl/media/no_ext"),
            MediaMime::Unknown
        );
    }

    #[test]
    fn media_store_dedups_paths_and_clones_zero_copy() {
        let mut store = MediaStore::new();
        let raw_png: Arc<[u8]> = Arc::from(b"\x89PNG\r\n\x1a\nDATA".as_slice());
        let id1 = store.insert_raw("xl/media/Image1.PNG", Arc::clone(&raw_png));
        let id2 = store.insert_raw("xl/media/image1.png", Arc::clone(&raw_png));
        assert_eq!(id1, id2);
        assert_eq!(store.len(), 1);
        assert_eq!(store.id_by_path("/XL/MEDIA/IMAGE1.PNG"), Some(id1));

        let deflated_bytes: Arc<[u8]> = Arc::from(vec![1u8; 1024]);
        let id_bmp = store.insert_deflated(
            "xl/media/big.bmp",
            MediaMime::Bmp,
            Arc::clone(&deflated_bytes),
            1_048_576,
            0x1234_5678,
        );
        assert_eq!(store.len(), 2);
        assert!(store.total_in_memory_bytes() < 2_048);
        assert!(store.total_uncompressed_bytes() > 1_000_000);

        let cloned = store.clone();
        match (
            &store.get(id_bmp).unwrap().payload,
            &cloned.get(id_bmp).unwrap().payload,
        ) {
            (
                MediaPayload::Deflated { compressed: a, .. },
                MediaPayload::Deflated { compressed: b, .. },
            ) => assert!(Arc::ptr_eq(a, b)),
            _ => panic!("expected deflated payload"),
        }
    }
}
