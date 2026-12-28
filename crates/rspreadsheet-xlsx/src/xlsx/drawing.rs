//! OpenXML SpreadsheetDrawing (`xl/drawings/drawing*.xml`) reader, DrawingML color resolver,
//! lazy media payload inflater, and lossless anchor-shifting XML rewriter.

use std::collections::{HashMap, VecDeque};
use std::sync::Arc;

use miniz_oxide::inflate::{TINFLStatus, decompress_to_vec_with_limit};
use quick_xml::Reader;
use quick_xml::events::{BytesStart, BytesText, Event};
use quick_xml::writer::Writer;
use rspreadsheet_model::{
    AnchorPoint, DrawingAnchor, DrawingEditAs, DrawingHAlign, DrawingKind, DrawingVAlign,
    EXCEL_MAX_COLS, EXCEL_MAX_ROWS, InitialAnchorCoords, MediaAsset, MediaId, MediaMime,
    MediaPayload, SheetDrawing, SheetId, SheetStore, Workbook,
};

use crate::IoError;
use crate::opc::OpcError;
use crate::xlsx::metadata::{OpcRelationship, resolve_opc_target};
use crate::xlsx::reader::{ensure_grid_size_budgeted, parent_dir};
use crate::xlsx::styles::{ColorPalette, parse_hex_argb};
use crate::xlsx::xml_util::{attr_local, parse_xml_bool, read_element_text, skip_element};

pub const REL_TYPE_DRAWING: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
pub const REL_TYPE_DRAWING_STRICT: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/drawing";

pub const REL_TYPE_IMAGE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
pub const REL_TYPE_IMAGE_STRICT: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/image";

pub const REL_TYPE_CHART: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
pub const REL_TYPE_CHART_STRICT: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/chart";

const EMU_PER_PX_F64: f64 = 9525.0;

/// Maximum recursive nesting depth for `<xdr:grpSp>` and `<mc:AlternateContent>` drawing elements,
/// preventing stack overflow on maliciously crafted `.xlsx` archives.
pub const MAX_DRAWING_NESTING_DEPTH: usize = 64;

/// Inflates a [`MediaPayload`] into raw uncompressed bytes, verifying exact length and CRC-32
/// when decompressing a lazy [`MediaPayload::Deflated`] entry.
pub fn inflate_media_payload(payload: &MediaPayload) -> Result<Vec<u8>, IoError> {
    match payload {
        MediaPayload::Raw(bytes) => Ok(bytes.to_vec()),
        MediaPayload::Deflated {
            compressed,
            uncompressed_len,
            crc32,
        } => {
            let out = match decompress_to_vec_with_limit(compressed, *uncompressed_len) {
                Ok(vec) => vec,
                Err(err) if err.status == TINFLStatus::HasMoreOutput => {
                    return Err(IoError::Zip(OpcError::DecompressionLimitExceeded {
                        entry: "<media>".to_string(),
                        limit_bytes: *uncompressed_len,
                    }));
                }
                Err(err) => {
                    return Err(IoError::Zip(OpcError::DecompressionFailed {
                        entry: "<media>".to_string(),
                        detail: err.to_string(),
                    }));
                }
            };
            if out.len() != *uncompressed_len {
                return Err(IoError::Zip(OpcError::SizeMismatch {
                    entry: "<media>".to_string(),
                    expected: *uncompressed_len,
                    actual: out.len(),
                }));
            }
            let actual_crc = crc32fast::hash(&out);
            if actual_crc != *crc32 {
                return Err(IoError::Zip(OpcError::Crc32Mismatch {
                    entry: "<media>".to_string(),
                    expected: *crc32,
                    actual: actual_crc,
                }));
            }
            Ok(out)
        }
    }
}

/// Inflates a [`MediaAsset`]'s payload into raw uncompressed bytes on demand.
pub fn inflate_media_asset(asset: &MediaAsset) -> Result<Vec<u8>, IoError> {
    inflate_media_payload(&asset.payload).map_err(|err| match err {
        IoError::Zip(OpcError::DecompressionLimitExceeded { limit_bytes, .. }) => {
            IoError::Zip(OpcError::DecompressionLimitExceeded {
                entry: asset.path.clone(),
                limit_bytes,
            })
        }
        IoError::Zip(OpcError::DecompressionFailed { detail, .. }) => {
            IoError::Zip(OpcError::DecompressionFailed {
                entry: asset.path.clone(),
                detail,
            })
        }
        IoError::Zip(OpcError::SizeMismatch {
            expected, actual, ..
        }) => IoError::Zip(OpcError::SizeMismatch {
            entry: asset.path.clone(),
            expected,
            actual,
        }),
        IoError::Zip(OpcError::Crc32Mismatch {
            expected, actual, ..
        }) => IoError::Zip(OpcError::Crc32Mismatch {
            entry: asset.path.clone(),
            expected,
            actual,
        }),
        other => other,
    })
}

/* ============================================================================
 * DrawingML Parser (`xl/drawings/drawing*.xml`)
 * ============================================================================ */

#[derive(Clone, Copy, Debug, Default)]
struct RawAnchorPt {
    col: u32,
    col_off_emu: i64,
    row: u32,
    row_off_emu: i64,
}

#[derive(Clone, Copy, Debug)]
enum RawAnchor {
    TwoCell {
        from: RawAnchorPt,
        to: RawAnchorPt,
        edit_as: DrawingEditAs,
    },
    OneCell {
        from: RawAnchorPt,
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

#[derive(Clone, Copy, Debug, Default)]
struct XfrmInfo {
    off_x: i64,
    off_y: i64,
    ext_cx: i64,
    ext_cy: i64,
    ch_off_x: i64,
    ch_off_y: i64,
    ch_ext_cx: i64,
    ch_ext_cy: i64,
    rot_deg: f32,
    flip_h: bool,
    flip_v: bool,
    has_off_ext: bool,
    has_ch_off_ext: bool,
}

#[derive(Clone, Copy, Debug)]
struct GroupTransform {
    /// Normalized `[u0, v0, uw, vh]` of this group inside the top-level anchor box.
    rect: [f64; 4],
    ch_off_x: f64,
    ch_off_y: f64,
    ch_ext_cx: f64,
    ch_ext_cy: f64,
    rot_deg: f32,
    flip_h: bool,
    flip_v: bool,
    hidden: bool,
}

impl GroupTransform {
    fn map_child_rect(&self, xfrm: &XfrmInfo) -> [f64; 4] {
        if !xfrm.has_off_ext || self.ch_ext_cx <= 0.0 || self.ch_ext_cy <= 0.0 {
            return self.rect;
        }
        let mut lu0 = (xfrm.off_x as f64 - self.ch_off_x) / self.ch_ext_cx;
        let mut lv0 = (xfrm.off_y as f64 - self.ch_off_y) / self.ch_ext_cy;
        let luw = (xfrm.ext_cx as f64 / self.ch_ext_cx).max(0.0);
        let lvh = (xfrm.ext_cy as f64 / self.ch_ext_cy).max(0.0);
        if self.flip_h {
            lu0 = 1.0 - (lu0 + luw);
        }
        if self.flip_v {
            lv0 = 1.0 - (lv0 + lvh);
        }
        let [pu0, pv0, puw, pvh] = self.rect;
        [pu0 + lu0 * puw, pv0 + lv0 * pvh, luw * puw, lvh * pvh]
    }
}

struct ParsedDrawingItem {
    kind: DrawingKind,
    hidden: bool,
    group_sub_rect: Option<[f32; 4]>,
}

/// Callback interface allowing [`parse_drawing_xml`] to fetch referenced media lazily and inspect
/// chart XML parts through a single mutable borrower of the OPC cache & decompression budget.
pub(crate) trait DrawingPartLoader {
    fn load_media(
        &mut self,
        media_path: &str,
    ) -> Result<Option<(MediaMime, MediaPayload)>, IoError>;
    fn read_part(&mut self, part_path: &str) -> Result<Option<Vec<u8>>, IoError>;
}

struct DrawingParseCtx<'a> {
    drawing_path: &'a str,
    drawing_dir: String,
    rel_by_id: HashMap<&'a str, &'a OpcRelationship>,
    palette: &'a ColorPalette,
    wb: &'a mut Workbook,
    sheet_id: SheetId,
    next_drawing_id: &'a mut u32,
    next_z_order: &'a mut u32,
    anchor_ordinal: usize,
    max_total_axis_slots: u64,
    loader: &'a mut dyn DrawingPartLoader,
}

impl<'a> DrawingParseCtx<'a> {
    fn resolve_media_rel(&mut self, rel_id: &str) -> Result<Option<MediaId>, IoError> {
        let Some(rel) = self.rel_by_id.get(rel_id).copied() else {
            return Ok(None);
        };
        if rel
            .target_mode
            .as_deref()
            .is_some_and(|m| m.eq_ignore_ascii_case("External"))
        {
            return Ok(None);
        }
        let media_path = resolve_opc_target(&self.drawing_dir, &rel.target);
        if let Some(existing) = self.wb.media.id_by_path(&media_path) {
            return Ok(Some(existing));
        }
        let Some((mime, payload)) = self.loader.load_media(&media_path)? else {
            return Ok(None);
        };
        let id = self.wb.media.insert(MediaAsset {
            path: media_path,
            mime,
            payload,
        });
        Ok(Some(id))
    }

    fn try_read_chart_title(&mut self, rel_id: &str) -> Result<Option<String>, IoError> {
        let Some(rel) = self.rel_by_id.get(rel_id).copied() else {
            return Ok(None);
        };
        let chart_path = resolve_opc_target(&self.drawing_dir, &rel.target);
        let Some(raw) = self.loader.read_part(&chart_path)? else {
            return Ok(None);
        };
        Ok(extract_chart_title(&raw))
    }

    fn emit_anchor_items(
        &mut self,
        raw_anchor: RawAnchor,
        anchor_idx: usize,
        items: Vec<ParsedDrawingItem>,
    ) -> Result<(), IoError> {
        if items.is_empty() {
            return Ok(());
        }
        let (anchor, initial_coords) = self.resolve_anchor(raw_anchor)?;
        let Some(sheet) = self.wb.sheet_mut(self.sheet_id) else {
            return Ok(());
        };
        for item in items {
            let id = *self.next_drawing_id;
            *self.next_drawing_id = self.next_drawing_id.saturating_add(1);
            let z_order = *self.next_z_order;
            *self.next_z_order = self.next_z_order.saturating_add(1);
            sheet.drawings.push(SheetDrawing {
                id,
                z_order,
                anchor,
                kind: item.kind,
                hidden: item.hidden,
                group_sub_rect: item.group_sub_rect,
                source_part: Some(self.drawing_path.to_string()),
                source_anchor_index: Some(anchor_idx),
                initial_anchor_coords: initial_coords,
            });
        }
        Ok(())
    }

    fn resolve_anchor(
        &mut self,
        raw: RawAnchor,
    ) -> Result<(DrawingAnchor, Option<InitialAnchorCoords>), IoError> {
        match raw {
            RawAnchor::TwoCell { from, to, edit_as } => {
                let f_row = from.row.min(EXCEL_MAX_ROWS - 1);
                let f_col = from.col.min(EXCEL_MAX_COLS - 1);
                let t_row = to.row.min(EXCEL_MAX_ROWS - 1);
                let t_col = to.col.min(EXCEL_MAX_COLS - 1);
                let need_rows = f_row.max(t_row).saturating_add(1).min(EXCEL_MAX_ROWS);
                let need_cols = f_col.max(t_col).saturating_add(1).min(EXCEL_MAX_COLS);
                ensure_grid_size_budgeted(
                    self.wb,
                    self.sheet_id,
                    need_rows,
                    need_cols,
                    self.max_total_axis_slots,
                )?;
                let Some(sheet) = self.wb.sheet(self.sheet_id) else {
                    return Err(IoError::Model(format!(
                        "worksheet SheetId({}) missing while resolving drawing anchor",
                        self.sheet_id.0
                    )));
                };
                let (f_rid, f_cid) = sheet
                    .cell_ids_at(f_row, f_col)
                    .ok_or_else(|| IoError::Model("failed to allocate drawing from anchor".into()))?;
                let (t_rid, t_cid) = sheet
                    .cell_ids_at(t_row, t_col)
                    .ok_or_else(|| IoError::Model("failed to allocate drawing to anchor".into()))?;
                Ok((
                    DrawingAnchor::TwoCell {
                        from: AnchorPoint::new(f_cid, from.col_off_emu, f_rid, from.row_off_emu),
                        to: AnchorPoint::new(t_cid, to.col_off_emu, t_rid, to.row_off_emu),
                        edit_as,
                    },
                    Some(InitialAnchorCoords {
                        from_row: f_row,
                        from_col: f_col,
                        to_row: Some(t_row),
                        to_col: Some(t_col),
                    }),
                ))
            }
            RawAnchor::OneCell {
                from,
                ext_cx_emu,
                ext_cy_emu,
            } => {
                let f_row = from.row.min(EXCEL_MAX_ROWS - 1);
                let f_col = from.col.min(EXCEL_MAX_COLS - 1);
                let need_rows = f_row.saturating_add(1).min(EXCEL_MAX_ROWS);
                let need_cols = f_col.saturating_add(1).min(EXCEL_MAX_COLS);
                ensure_grid_size_budgeted(
                    self.wb,
                    self.sheet_id,
                    need_rows,
                    need_cols,
                    self.max_total_axis_slots,
                )?;
                let Some(sheet) = self.wb.sheet(self.sheet_id) else {
                    return Err(IoError::Model(format!(
                        "worksheet SheetId({}) missing while resolving drawing anchor",
                        self.sheet_id.0
                    )));
                };
                let (f_rid, f_cid) = sheet
                    .cell_ids_at(f_row, f_col)
                    .ok_or_else(|| IoError::Model("failed to allocate oneCell anchor".into()))?;
                Ok((
                    DrawingAnchor::OneCell {
                        from: AnchorPoint::new(f_cid, from.col_off_emu, f_rid, from.row_off_emu),
                        ext_cx_emu,
                        ext_cy_emu,
                    },
                    Some(InitialAnchorCoords {
                        from_row: f_row,
                        from_col: f_col,
                        to_row: None,
                        to_col: None,
                    }),
                ))
            }
            RawAnchor::Absolute {
                x_emu,
                y_emu,
                cx_emu,
                cy_emu,
            } => Ok((
                DrawingAnchor::Absolute {
                    x_emu,
                    y_emu,
                    cx_emu,
                    cy_emu,
                },
                None,
            )),
        }
    }
}

/// Parses an OpenXML `xl/drawings/drawing*.xml` part and appends all resolved [`SheetDrawing`]s
/// onto `wb.sheet_mut(sheet_id)` while loading referenced media into `wb.media`.
#[allow(clippy::too_many_arguments)]
pub(crate) fn parse_drawing_xml(
    drawing_path: &str,
    drawing_xml: &[u8],
    drawing_rels: &[OpcRelationship],
    palette: &ColorPalette,
    wb: &mut Workbook,
    sheet_id: SheetId,
    next_drawing_id: &mut u32,
    next_z_order: &mut u32,
    max_total_axis_slots: u64,
    loader: &mut dyn DrawingPartLoader,
) -> Result<(), IoError> {
    let rel_by_id: HashMap<&str, &OpcRelationship> =
        drawing_rels.iter().map(|r| (r.id.as_str(), r)).collect();

    let mut ctx = DrawingParseCtx {
        drawing_path,
        drawing_dir: parent_dir(drawing_path),
        rel_by_id,
        palette,
        wb,
        sheet_id,
        next_drawing_id,
        next_z_order,
        anchor_ordinal: 0,
        max_total_axis_slots,
        loader,
    };

    let mut reader = Reader::from_reader(drawing_xml);
    reader.config_mut().trim_text(false);
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "twoCellAnchor" => parse_anchor(&mut reader, &e, AnchorTag::TwoCell, &mut ctx)?,
                "oneCellAnchor" => parse_anchor(&mut reader, &e, AnchorTag::OneCell, &mut ctx)?,
                "absoluteAnchor" => parse_anchor(&mut reader, &e, AnchorTag::Absolute, &mut ctx)?,
                "AlternateContent" => parse_alt_content_top(&mut reader, &e, &mut ctx, 0)?,
                _ => {}
            },
            Event::Empty(e) => {
                if matches!(
                    e.local_name().as_ref(),
                    "twoCellAnchor" | "oneCellAnchor" | "absoluteAnchor"
                ) {
                    ctx.anchor_ordinal += 1;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(())
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum AnchorTag {
    TwoCell,
    OneCell,
    Absolute,
}

fn parse_alt_content_top(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    ctx: &mut DrawingParseCtx<'_>,
    depth: usize,
) -> Result<(), IoError> {
    if depth >= MAX_DRAWING_NESTING_DEPTH {
        return Err(IoError::Xml(format!(
            "drawing XML nesting depth exceeded maximum limit ({MAX_DRAWING_NESTING_DEPTH})"
        )));
    }
    let end_name = start.name();
    let mut choice_yielded = false;
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "Choice" => {
                    let before = ctx
                        .wb
                        .sheet(ctx.sheet_id)
                        .map_or(0, |s| s.drawings.len());
                    parse_alt_branch(reader, &e, true, ctx, depth + 1)?;
                    let after = ctx
                        .wb
                        .sheet(ctx.sheet_id)
                        .map_or(0, |s| s.drawings.len());
                    if after > before {
                        choice_yielded = true;
                    }
                }
                "Fallback" => {
                    parse_alt_branch(reader, &e, !choice_yielded, ctx, depth + 1)?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn parse_alt_branch(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    emit: bool,
    ctx: &mut DrawingParseCtx<'_>,
    depth: usize,
) -> Result<(), IoError> {
    if depth >= MAX_DRAWING_NESTING_DEPTH {
        return Err(IoError::Xml(format!(
            "drawing XML nesting depth exceeded maximum limit ({MAX_DRAWING_NESTING_DEPTH})"
        )));
    }
    let end_name = start.name();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "twoCellAnchor" => {
                    if emit {
                        parse_anchor(reader, &e, AnchorTag::TwoCell, ctx)?;
                    } else {
                        ctx.anchor_ordinal += 1;
                        skip_element(reader, &e)?;
                    }
                }
                "oneCellAnchor" => {
                    if emit {
                        parse_anchor(reader, &e, AnchorTag::OneCell, ctx)?;
                    } else {
                        ctx.anchor_ordinal += 1;
                        skip_element(reader, &e)?;
                    }
                }
                "absoluteAnchor" => {
                    if emit {
                        parse_anchor(reader, &e, AnchorTag::Absolute, ctx)?;
                    } else {
                        ctx.anchor_ordinal += 1;
                        skip_element(reader, &e)?;
                    }
                }
                "AlternateContent" => {
                    if emit {
                        parse_alt_content_top(reader, &e, ctx, depth + 1)?;
                    } else {
                        skip_element(reader, &e)?;
                    }
                }
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) => {
                if matches!(
                    e.local_name().as_ref(),
                    "twoCellAnchor" | "oneCellAnchor" | "absoluteAnchor"
                ) {
                    ctx.anchor_ordinal += 1;
                }
            }
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn parse_anchor(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    tag: AnchorTag,
    ctx: &mut DrawingParseCtx<'_>,
) -> Result<(), IoError> {
    let anchor_idx = ctx.anchor_ordinal;
    ctx.anchor_ordinal += 1;

    let edit_as = match attr_local(start, "editAs")?.as_deref() {
        Some("oneCell") => DrawingEditAs::OneCell,
        Some("absolute") => DrawingEditAs::Absolute,
        _ => DrawingEditAs::TwoCell,
    };

    let mut from_pt = RawAnchorPt::default();
    let mut to_pt = RawAnchorPt::default();
    let mut has_to = false;
    let mut pos_x: i64 = 0;
    let mut pos_y: i64 = 0;
    let mut ext_cx: i64 = 0;
    let mut ext_cy: i64 = 0;
    let mut items: Vec<ParsedDrawingItem> = Vec::new();

    let end_name = start.name();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "from" => from_pt = parse_anchor_point(reader, &e)?,
                "to" => {
                    to_pt = parse_anchor_point(reader, &e)?;
                    has_to = true;
                }
                "pos" => {
                    pos_x = parse_attr_i64(&e, "x")?;
                    pos_y = parse_attr_i64(&e, "y")?;
                    skip_element(reader, &e)?;
                }
                "ext" => {
                    ext_cx = parse_attr_i64(&e, "cx")?;
                    ext_cy = parse_attr_i64(&e, "cy")?;
                    skip_element(reader, &e)?;
                }
                "pic" => {
                    if let Some(item) = parse_pic(reader, &e, None, ctx)? {
                        items.push(item);
                    }
                }
                "sp" => {
                    if let Some(item) = parse_sp(reader, &e, None, ctx)? {
                        items.push(item);
                    }
                }
                "cxnSp" => {
                    if let Some(item) = parse_cxn_sp(reader, &e, None, ctx)? {
                        items.push(item);
                    }
                }
                "graphicFrame" => {
                    if let Some(item) = parse_graphic_frame(reader, &e, None, ctx)? {
                        items.push(item);
                    }
                }
                "grpSp" => {
                    parse_grp_sp(reader, &e, None, ctx, &mut items, 0)?;
                }
                "AlternateContent" => {
                    parse_alt_content_in_anchor(reader, &e, None, ctx, &mut items, 0)?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "pos" => {
                    pos_x = parse_attr_i64(&e, "x")?;
                    pos_y = parse_attr_i64(&e, "y")?;
                }
                "ext" => {
                    ext_cx = parse_attr_i64(&e, "cx")?;
                    ext_cy = parse_attr_i64(&e, "cy")?;
                }
                _ => {}
            },
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }

    let raw_anchor = match tag {
        AnchorTag::TwoCell => {
            if has_to {
                RawAnchor::TwoCell {
                    from: from_pt,
                    to: to_pt,
                    edit_as,
                }
            } else {
                RawAnchor::OneCell {
                    from: from_pt,
                    ext_cx_emu: ext_cx,
                    ext_cy_emu: ext_cy,
                }
            }
        }
        AnchorTag::OneCell => RawAnchor::OneCell {
            from: from_pt,
            ext_cx_emu: ext_cx,
            ext_cy_emu: ext_cy,
        },
        AnchorTag::Absolute => RawAnchor::Absolute {
            x_emu: pos_x,
            y_emu: pos_y,
            cx_emu: ext_cx,
            cy_emu: ext_cy,
        },
    };

    ctx.emit_anchor_items(raw_anchor, anchor_idx, items)
}

fn parse_alt_content_in_anchor(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    group: Option<&GroupTransform>,
    ctx: &mut DrawingParseCtx<'_>,
    out: &mut Vec<ParsedDrawingItem>,
    depth: usize,
) -> Result<(), IoError> {
    if depth >= MAX_DRAWING_NESTING_DEPTH {
        return Err(IoError::Xml(format!(
            "drawing XML nesting depth exceeded maximum limit ({MAX_DRAWING_NESTING_DEPTH})"
        )));
    }
    let end_name = start.name();
    let mut choice_yielded = false;
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "Choice" => {
                    let before = out.len();
                    parse_drawing_children(reader, &e, group, ctx, out, depth + 1)?;
                    if out.len() > before {
                        choice_yielded = true;
                    }
                }
                "Fallback" => {
                    if choice_yielded {
                        skip_element(reader, &e)?;
                    } else {
                        parse_drawing_children(reader, &e, group, ctx, out, depth + 1)?;
                    }
                }
                _ => skip_element(reader, &e)?,
            },
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn parse_drawing_children(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    group: Option<&GroupTransform>,
    ctx: &mut DrawingParseCtx<'_>,
    out: &mut Vec<ParsedDrawingItem>,
    depth: usize,
) -> Result<(), IoError> {
    if depth >= MAX_DRAWING_NESTING_DEPTH {
        return Err(IoError::Xml(format!(
            "drawing XML nesting depth exceeded maximum limit ({MAX_DRAWING_NESTING_DEPTH})"
        )));
    }
    let end_name = start.name();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "pic" => {
                    if let Some(item) = parse_pic(reader, &e, group, ctx)? {
                        out.push(item);
                    }
                }
                "sp" => {
                    if let Some(item) = parse_sp(reader, &e, group, ctx)? {
                        out.push(item);
                    }
                }
                "cxnSp" => {
                    if let Some(item) = parse_cxn_sp(reader, &e, group, ctx)? {
                        out.push(item);
                    }
                }
                "graphicFrame" => {
                    if let Some(item) = parse_graphic_frame(reader, &e, group, ctx)? {
                        out.push(item);
                    }
                }
                "grpSp" => parse_grp_sp(reader, &e, group, ctx, out, depth + 1)?,
                "AlternateContent" => {
                    parse_alt_content_in_anchor(reader, &e, group, ctx, out, depth + 1)?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn parse_anchor_point(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
) -> Result<RawAnchorPt, IoError> {
    let mut pt = RawAnchorPt::default();
    let end_name = start.name();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "col" => {
                    let txt = read_element_text(reader, &e)?;
                    pt.col = txt.trim().parse::<u32>().unwrap_or(0);
                }
                "colOff" => {
                    let txt = read_element_text(reader, &e)?;
                    pt.col_off_emu = txt.trim().parse::<i64>().unwrap_or(0);
                }
                "row" => {
                    let txt = read_element_text(reader, &e)?;
                    pt.row = txt.trim().parse::<u32>().unwrap_or(0);
                }
                "rowOff" => {
                    let txt = read_element_text(reader, &e)?;
                    pt.row_off_emu = txt.trim().parse::<i64>().unwrap_or(0);
                }
                _ => skip_element(reader, &e)?,
            },
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(pt)
}

#[derive(Default)]
struct NvProps {
    name: String,
    descr: String,
    hidden: bool,
    is_textbox: bool,
}

fn parse_nv_props(reader: &mut Reader<&[u8]>, start: &BytesStart<'_>) -> Result<NvProps, IoError> {
    let mut props = NvProps::default();
    let end_name = start.name();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                match e.local_name().as_ref() {
                    "cNvPr" => {
                        read_cnv_pr_attrs(&e, &mut props)?;
                        skip_element(reader, &e)?;
                    }
                    "cNvSpPr" => {
                        if let Some(tb) = attr_local(&e, "txBox")? {
                            props.is_textbox = parse_xml_bool(&tb);
                        }
                        skip_element(reader, &e)?;
                    }
                    _ => skip_element(reader, &e)?,
                }
            }
            Event::Empty(e) => match e.local_name().as_ref() {
                "cNvPr" => read_cnv_pr_attrs(&e, &mut props)?,
                "cNvSpPr" => {
                    if let Some(tb) = attr_local(&e, "txBox")? {
                        props.is_textbox = parse_xml_bool(&tb);
                    }
                }
                _ => {}
            },
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(props)
}

fn read_cnv_pr_attrs(e: &BytesStart<'_>, props: &mut NvProps) -> Result<(), IoError> {
    if let Some(n) = attr_local(e, "name")? {
        props.name = n;
    }
    if let Some(d) = attr_local(e, "descr")? {
        props.descr = d;
    }
    if let Some(h) = attr_local(e, "hidden")? {
        props.hidden = parse_xml_bool(&h);
    }
    Ok(())
}

#[derive(Default)]
struct BlipFillInfo {
    embed_rid: Option<String>,
    crop_ltrb: Option<[f32; 4]>,
}

fn parse_blip_fill(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
) -> Result<BlipFillInfo, IoError> {
    let mut info = BlipFillInfo::default();
    let end_name = start.name();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "blip" => {
                    if info.embed_rid.is_none() {
                        info.embed_rid = attr_local(&e, "embed")?.or(attr_local(&e, "link")?);
                    }
                    skip_element(reader, &e)?;
                }
                "srcRect" => {
                    info.crop_ltrb = parse_src_rect(&e)?;
                    skip_element(reader, &e)?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "blip" => {
                    if info.embed_rid.is_none() {
                        info.embed_rid = attr_local(&e, "embed")?.or(attr_local(&e, "link")?);
                    }
                }
                "srcRect" => {
                    info.crop_ltrb = parse_src_rect(&e)?;
                }
                _ => {}
            },
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(info)
}

fn parse_src_rect(e: &BytesStart<'_>) -> Result<Option<[f32; 4]>, IoError> {
    let parse_frac = |key: &str| -> Result<f32, IoError> {
        let raw = attr_local(e, key)?
            .and_then(|s| s.trim().parse::<i64>().ok())
            .unwrap_or(0);
        Ok((raw as f64 / 100_000.0).clamp(0.0, 0.99) as f32)
    };
    let mut l = parse_frac("l")?;
    let mut t = parse_frac("t")?;
    let mut r = parse_frac("r")?;
    let mut b = parse_frac("b")?;
    if l + r >= 0.995 {
        let scale = 0.99 / (l + r);
        l *= scale;
        r *= scale;
    }
    if t + b >= 0.995 {
        let scale = 0.99 / (t + b);
        t *= scale;
        b *= scale;
    }
    if l > 1e-5 || t > 1e-5 || r > 1e-5 || b > 1e-5 {
        Ok(Some([l, t, r, b]))
    } else {
        Ok(None)
    }
}

fn parse_xfrm(reader: &mut Reader<&[u8]>, start: &BytesStart<'_>) -> Result<XfrmInfo, IoError> {
    let mut info = XfrmInfo::default();
    if let Some(rot_s) = attr_local(start, "rot")? {
        if let Ok(raw) = rot_s.trim().parse::<i64>() {
            info.rot_deg = normalize_deg((raw as f64 / 60_000.0) as f32);
        }
    }
    if let Some(fh) = attr_local(start, "flipH")? {
        info.flip_h = parse_xml_bool(&fh);
    }
    if let Some(fv) = attr_local(start, "flipV")? {
        info.flip_v = parse_xml_bool(&fv);
    }

    let end_name = start.name();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                apply_xfrm_child(&e, &mut info)?;
                skip_element(reader, &e)?;
            }
            Event::Empty(e) => apply_xfrm_child(&e, &mut info)?,
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(info)
}

fn apply_xfrm_child(e: &BytesStart<'_>, info: &mut XfrmInfo) -> Result<(), IoError> {
    match e.local_name().as_ref() {
        "off" => {
            info.off_x = parse_attr_i64(e, "x")?;
            info.off_y = parse_attr_i64(e, "y")?;
            info.has_off_ext = true;
        }
        "ext" => {
            info.ext_cx = parse_attr_i64(e, "cx")?;
            info.ext_cy = parse_attr_i64(e, "cy")?;
            info.has_off_ext = true;
        }
        "chOff" => {
            info.ch_off_x = parse_attr_i64(e, "x")?;
            info.ch_off_y = parse_attr_i64(e, "y")?;
            info.has_ch_off_ext = true;
        }
        "chExt" => {
            info.ch_ext_cx = parse_attr_i64(e, "cx")?;
            info.ch_ext_cy = parse_attr_i64(e, "cy")?;
            info.has_ch_off_ext = true;
        }
        _ => {}
    }
    Ok(())
}

#[derive(Default)]
struct SpPrInfo {
    xfrm: XfrmInfo,
    prst_geom: Option<String>,
    fill_explicit: bool,
    fill_argb: Option<u32>,
    blip_fill: Option<BlipFillInfo>,
    stroke_explicit: bool,
    stroke_argb: Option<u32>,
    stroke_width_px: Option<f32>,
}

fn parse_sp_pr(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    palette: &ColorPalette,
) -> Result<SpPrInfo, IoError> {
    let mut info = SpPrInfo::default();
    let end_name = start.name();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "xfrm" => info.xfrm = parse_xfrm(reader, &e)?,
                "prstGeom" => {
                    info.prst_geom = attr_local(&e, "prst")?;
                    skip_element(reader, &e)?;
                }
                "noFill" => {
                    info.fill_explicit = true;
                    info.fill_argb = None;
                    skip_element(reader, &e)?;
                }
                "solidFill" => {
                    info.fill_explicit = true;
                    info.fill_argb = parse_first_color_in_element(reader, &e, palette)?;
                }
                "gradFill" => {
                    info.fill_explicit = true;
                    info.fill_argb = parse_first_color_deep(reader, &e, palette)?;
                }
                "blipFill" => {
                    info.blip_fill = Some(parse_blip_fill(reader, &e)?);
                }
                "ln" => {
                    parse_ln(reader, &e, palette, &mut info)?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "xfrm" => {
                    if let Some(rot_s) = attr_local(&e, "rot")? {
                        if let Ok(raw) = rot_s.trim().parse::<i64>() {
                            info.xfrm.rot_deg = normalize_deg((raw as f64 / 60_000.0) as f32);
                        }
                    }
                    if let Some(fh) = attr_local(&e, "flipH")? {
                        info.xfrm.flip_h = parse_xml_bool(&fh);
                    }
                    if let Some(fv) = attr_local(&e, "flipV")? {
                        info.xfrm.flip_v = parse_xml_bool(&fv);
                    }
                }
                "prstGeom" => {
                    info.prst_geom = attr_local(&e, "prst")?;
                }
                "noFill" => {
                    info.fill_explicit = true;
                    info.fill_argb = None;
                }
                "ln" => {
                    if let Some(w_s) = attr_local(&e, "w")? {
                        if let Ok(w_emu) = w_s.trim().parse::<i64>() {
                            info.stroke_width_px = Some((w_emu as f64 / EMU_PER_PX_F64) as f32);
                        }
                    }
                }
                _ => {}
            },
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(info)
}

fn parse_ln(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    palette: &ColorPalette,
    info: &mut SpPrInfo,
) -> Result<(), IoError> {
    if let Some(w_s) = attr_local(start, "w")? {
        if let Ok(w_emu) = w_s.trim().parse::<i64>() {
            info.stroke_width_px = Some((w_emu as f64 / EMU_PER_PX_F64).max(0.0) as f32);
        }
    }
    let end_name = start.name();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "noFill" => {
                    info.stroke_explicit = true;
                    info.stroke_argb = None;
                    info.stroke_width_px = Some(0.0);
                    skip_element(reader, &e)?;
                }
                "solidFill" => {
                    info.stroke_explicit = true;
                    info.stroke_argb = parse_first_color_in_element(reader, &e, palette)?;
                }
                "gradFill" => {
                    info.stroke_explicit = true;
                    info.stroke_argb = parse_first_color_deep(reader, &e, palette)?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) => {
                if e.local_name().as_ref() == "noFill" {
                    info.stroke_explicit = true;
                    info.stroke_argb = None;
                    info.stroke_width_px = Some(0.0);
                }
            }
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

#[derive(Default)]
struct ShapeStyleRefs {
    ln_argb: Option<u32>,
    fill_argb: Option<u32>,
    font_argb: Option<u32>,
}

fn parse_shape_style(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    palette: &ColorPalette,
) -> Result<ShapeStyleRefs, IoError> {
    let mut refs = ShapeStyleRefs::default();
    let end_name = start.name();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                let idx_nonzero = attr_local(&e, "idx")?
                    .as_deref()
                    .map(|s| s.trim() != "0")
                    .unwrap_or(true);
                match e.local_name().as_ref() {
                    "lnRef" if idx_nonzero => {
                        refs.ln_argb = parse_first_color_in_element(reader, &e, palette)?;
                    }
                    "fillRef" if idx_nonzero => {
                        refs.fill_argb = parse_first_color_in_element(reader, &e, palette)?;
                    }
                    "fontRef" => {
                        refs.font_argb = parse_first_color_in_element(reader, &e, palette)?;
                    }
                    _ => skip_element(reader, &e)?,
                }
            }
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(refs)
}

#[derive(Default)]
struct TxBodyInfo {
    text: String,
    font_argb: Option<u32>,
    font_size_pt: Option<f32>,
    bold: bool,
    h_align: DrawingHAlign,
    v_align: DrawingVAlign,
}

fn parse_tx_body(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    palette: &ColorPalette,
) -> Result<TxBodyInfo, IoError> {
    let mut info = TxBodyInfo::default();
    let mut para_count = 0usize;
    let mut got_align = false;
    let mut got_run_style = false;
    let end_name = start.name();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "bodyPr" => {
                    if let Some(anc) = attr_local(&e, "anchor")? {
                        info.v_align = parse_v_align(&anc);
                    }
                    skip_element(reader, &e)?;
                }
                "p" => {
                    if para_count > 0 {
                        info.text.push('\n');
                    }
                    para_count += 1;
                    parse_tx_paragraph(
                        reader,
                        &e,
                        palette,
                        &mut info,
                        &mut got_align,
                        &mut got_run_style,
                    )?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) => {
                if e.local_name().as_ref() == "bodyPr" {
                    if let Some(anc) = attr_local(&e, "anchor")? {
                        info.v_align = parse_v_align(&anc);
                    }
                }
            }
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(info)
}

fn parse_tx_paragraph(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    palette: &ColorPalette,
    info: &mut TxBodyInfo,
    got_align: &mut bool,
    got_run_style: &mut bool,
) -> Result<(), IoError> {
    let end_name = start.name();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "pPr" => {
                    if !*got_align {
                        if let Some(algn) = attr_local(&e, "algn")? {
                            info.h_align = parse_h_align(&algn);
                            *got_align = true;
                        }
                    }
                    skip_element(reader, &e)?;
                }
                "r" | "fld" => {
                    parse_tx_run(reader, &e, palette, info, got_run_style)?;
                }
                "br" => {
                    info.text.push('\n');
                    skip_element(reader, &e)?;
                }
                "endParaRPr" => {
                    if !*got_run_style {
                        parse_rpr_attrs_and_children(reader, &e, false, palette, info)?;
                    } else {
                        skip_element(reader, &e)?;
                    }
                }
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "pPr" => {
                    if !*got_align {
                        if let Some(algn) = attr_local(&e, "algn")? {
                            info.h_align = parse_h_align(&algn);
                            *got_align = true;
                        }
                    }
                }
                "br" => info.text.push('\n'),
                "endParaRPr" if !*got_run_style => {
                    parse_rpr_attrs_and_children(reader, &e, true, palette, info)?;
                }
                _ => {}
            },
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn parse_tx_run(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    palette: &ColorPalette,
    info: &mut TxBodyInfo,
    got_run_style: &mut bool,
) -> Result<(), IoError> {
    let end_name = start.name();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "rPr" => {
                    if !*got_run_style {
                        parse_rpr_attrs_and_children(reader, &e, false, palette, info)?;
                        *got_run_style = true;
                    } else {
                        skip_element(reader, &e)?;
                    }
                }
                "t" => {
                    let t = read_element_text(reader, &e)?;
                    info.text.push_str(&t);
                }
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) => {
                if e.local_name().as_ref() == "rPr" && !*got_run_style {
                    parse_rpr_attrs_and_children(reader, &e, true, palette, info)?;
                    *got_run_style = true;
                }
            }
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn parse_rpr_attrs_and_children(
    reader: &mut Reader<&[u8]>,
    e: &BytesStart<'_>,
    is_empty: bool,
    palette: &ColorPalette,
    info: &mut TxBodyInfo,
) -> Result<(), IoError> {
    if let Some(sz_s) = attr_local(e, "sz")? {
        if let Ok(sz_hundredths) = sz_s.trim().parse::<u32>() {
            if sz_hundredths > 0 {
                info.font_size_pt = Some((sz_hundredths as f32) / 100.0);
            }
        }
    }
    if let Some(b_s) = attr_local(e, "b")? {
        info.bold = parse_xml_bool(&b_s);
    }
    if is_empty {
        return Ok(());
    }
    let end_name = e.name();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|err| IoError::Xml(err.to_string()))?
        {
            Event::Start(ch) => {
                if ch.local_name().as_ref() == "solidFill" && info.font_argb.is_none() {
                    info.font_argb = parse_first_color_in_element(reader, &ch, palette)?;
                } else {
                    skip_element(reader, &ch)?;
                }
            }
            Event::End(ch) if ch.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn parse_pic(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    group: Option<&GroupTransform>,
    ctx: &mut DrawingParseCtx<'_>,
) -> Result<Option<ParsedDrawingItem>, IoError> {
    let mut nv = NvProps::default();
    let mut blip = BlipFillInfo::default();
    let mut sp_pr = SpPrInfo::default();

    let end_name = start.name();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "nvPicPr" => nv = parse_nv_props(reader, &e)?,
                "blipFill" => blip = parse_blip_fill(reader, &e)?,
                "spPr" => sp_pr = parse_sp_pr(reader, &e, ctx.palette)?,
                _ => skip_element(reader, &e)?,
            },
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }

    let Some(rid) = blip.embed_rid.as_deref() else {
        return Ok(None);
    };
    let Some(media_id) = ctx.resolve_media_rel(rid)? else {
        return Ok(None);
    };

    let (group_sub_rect, rot_deg, flip_h, flip_v, hidden) = compose_group_props(
        group,
        &sp_pr.xfrm,
        nv.hidden,
    );

    Ok(Some(ParsedDrawingItem {
        kind: DrawingKind::Picture {
            media_id,
            crop_ltrb: blip.crop_ltrb,
            rot_deg,
            flip_h,
            flip_v,
            name: nv.name,
            descr: nv.descr,
        },
        hidden,
        group_sub_rect,
    }))
}

fn parse_sp(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    group: Option<&GroupTransform>,
    ctx: &mut DrawingParseCtx<'_>,
) -> Result<Option<ParsedDrawingItem>, IoError> {
    let mut nv = NvProps::default();
    let mut sp_pr = SpPrInfo::default();
    let mut style = ShapeStyleRefs::default();
    let mut tx = TxBodyInfo::default();

    let end_name = start.name();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "nvSpPr" => nv = parse_nv_props(reader, &e)?,
                "spPr" => sp_pr = parse_sp_pr(reader, &e, ctx.palette)?,
                "style" => style = parse_shape_style(reader, &e, ctx.palette)?,
                "txBody" => tx = parse_tx_body(reader, &e, ctx.palette)?,
                _ => skip_element(reader, &e)?,
            },
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }

    let (group_sub_rect, rot_deg, flip_h, flip_v, hidden) =
        compose_group_props(group, &sp_pr.xfrm, nv.hidden);

    // Picture-filled shape with no text -> render as Picture!
    if tx.text.is_empty() {
        if let Some(ref bf) = sp_pr.blip_fill {
            if let Some(rid) = bf.embed_rid.as_deref() {
                if let Some(media_id) = ctx.resolve_media_rel(rid)? {
                    return Ok(Some(ParsedDrawingItem {
                        kind: DrawingKind::Picture {
                            media_id,
                            crop_ltrb: bf.crop_ltrb,
                            rot_deg,
                            flip_h,
                            flip_v,
                            name: nv.name,
                            descr: nv.descr,
                        },
                        hidden,
                        group_sub_rect,
                    }));
                }
            }
        }
    }

    let fill_argb = if sp_pr.fill_explicit {
        sp_pr.fill_argb
    } else {
        style.fill_argb
    };
    let stroke_argb = if sp_pr.stroke_explicit {
        sp_pr.stroke_argb
    } else {
        style.ln_argb
    };
    let stroke_width_px = match sp_pr.stroke_width_px {
        Some(w) => w,
        None if stroke_argb.is_some() => 1.0,
        None => 0.0,
    };
    let font_argb = tx.font_argb.or(style.font_argb);
    let font_size_pt = tx.font_size_pt.unwrap_or(11.0);
    let prst_geom = match sp_pr.prst_geom {
        Some(g) if !g.is_empty() => g,
        _ if nv.is_textbox => "textBox".to_string(),
        _ => "rect".to_string(),
    };

    Ok(Some(ParsedDrawingItem {
        kind: DrawingKind::Shape {
            prst_geom,
            text: tx.text,
            fill_argb,
            stroke_argb,
            stroke_width_px,
            font_argb,
            font_size_pt,
            bold: tx.bold,
            h_align: tx.h_align,
            v_align: tx.v_align,
            rot_deg,
            flip_h,
            flip_v,
        },
        hidden,
        group_sub_rect,
    }))
}

fn parse_cxn_sp(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    group: Option<&GroupTransform>,
    ctx: &mut DrawingParseCtx<'_>,
) -> Result<Option<ParsedDrawingItem>, IoError> {
    let mut nv = NvProps::default();
    let mut sp_pr = SpPrInfo::default();
    let mut style = ShapeStyleRefs::default();

    let end_name = start.name();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "nvCxnSpPr" => nv = parse_nv_props(reader, &e)?,
                "spPr" => sp_pr = parse_sp_pr(reader, &e, ctx.palette)?,
                "style" => style = parse_shape_style(reader, &e, ctx.palette)?,
                _ => skip_element(reader, &e)?,
            },
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }

    let (group_sub_rect, rot_deg, flip_h, flip_v, hidden) =
        compose_group_props(group, &sp_pr.xfrm, nv.hidden);

    let stroke_argb = if sp_pr.stroke_explicit {
        sp_pr.stroke_argb
    } else {
        style.ln_argb.or(Some(0xFF00_0000))
    };
    let stroke_width_px = match sp_pr.stroke_width_px {
        Some(w) => w,
        None if stroke_argb.is_some() => 1.0,
        None => 0.0,
    };
    let prst_geom = sp_pr
        .prst_geom
        .filter(|g| !g.is_empty())
        .unwrap_or_else(|| "straightConnector1".to_string());

    Ok(Some(ParsedDrawingItem {
        kind: DrawingKind::Connector {
            prst_geom,
            stroke_argb,
            stroke_width_px,
            rot_deg,
            flip_h,
            flip_v,
        },
        hidden,
        group_sub_rect,
    }))
}

fn parse_graphic_frame(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    group: Option<&GroupTransform>,
    ctx: &mut DrawingParseCtx<'_>,
) -> Result<Option<ParsedDrawingItem>, IoError> {
    let mut nv = NvProps::default();
    let mut xfrm = XfrmInfo::default();
    let mut kind_label = "Graphic".to_string();
    let mut chart_rid: Option<String> = None;

    let end_name = start.name();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "nvGraphicFramePr" => nv = parse_nv_props(reader, &e)?,
                "xfrm" => xfrm = parse_xfrm(reader, &e)?,
                "graphic" => {
                    scan_graphic_info(reader, &e, &mut kind_label, &mut chart_rid)?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }

    let chart_title = match chart_rid.as_deref() {
        Some(rid) => ctx.try_read_chart_title(rid)?,
        None => None,
    };
    let title = chart_title
        .filter(|t| !t.trim().is_empty())
        .or_else(|| (!nv.name.trim().is_empty()).then_some(nv.name));

    let (group_sub_rect, _, _, _, hidden) = compose_group_props(group, &xfrm, nv.hidden);

    Ok(Some(ParsedDrawingItem {
        kind: DrawingKind::Placeholder { kind_label, title },
        hidden,
        group_sub_rect,
    }))
}

fn scan_graphic_info(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    kind_label: &mut String,
    chart_rid: &mut Option<String>,
) -> Result<(), IoError> {
    let end_name = start.name();
    let mut depth = 1usize;
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                if e.name() == end_name {
                    depth += 1;
                }
                classify_graphic_node(&e, kind_label, chart_rid)?;
            }
            Event::Empty(e) => {
                classify_graphic_node(&e, kind_label, chart_rid)?;
            }
            Event::End(e) => {
                if e.name() == end_name {
                    depth -= 1;
                    if depth == 0 {
                        break;
                    }
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn classify_graphic_node(
    e: &BytesStart<'_>,
    kind_label: &mut String,
    chart_rid: &mut Option<String>,
) -> Result<(), IoError> {
    match e.local_name().as_ref() {
        "graphicData" => {
            if let Some(uri) = attr_local(e, "uri")? {
                let lower = uri.to_ascii_lowercase();
                if lower.contains("chart") {
                    *kind_label = "Chart".to_string();
                } else if lower.contains("diagram") {
                    *kind_label = "SmartArt".to_string();
                } else if lower.contains("ole") {
                    *kind_label = "Object".to_string();
                }
            }
        }
        "chart" => {
            *kind_label = "Chart".to_string();
            if chart_rid.is_none() {
                *chart_rid = attr_local(e, "id")?;
            }
        }
        _ => {}
    }
    Ok(())
}

fn parse_grp_sp(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    parent_group: Option<&GroupTransform>,
    ctx: &mut DrawingParseCtx<'_>,
    out: &mut Vec<ParsedDrawingItem>,
    depth: usize,
) -> Result<(), IoError> {
    if depth >= MAX_DRAWING_NESTING_DEPTH {
        return Err(IoError::Xml(format!(
            "drawing XML nesting depth exceeded maximum limit ({MAX_DRAWING_NESTING_DEPTH})"
        )));
    }
    let mut nv = NvProps::default();
    let mut grp_xfrm = XfrmInfo::default();
    let mut cur_transform: Option<GroupTransform> = None;

    let end_name = start.name();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "nvGrpSpPr" => nv = parse_nv_props(reader, &e)?,
                "grpSpPr" => {
                    grp_xfrm = parse_grp_sp_pr(reader, &e)?;
                    cur_transform = Some(build_group_transform(parent_group, &grp_xfrm, nv.hidden));
                }
                "pic" => {
                    let tf = cur_transform.unwrap_or_else(|| {
                        build_group_transform(parent_group, &grp_xfrm, nv.hidden)
                    });
                    if let Some(item) = parse_pic(reader, &e, Some(&tf), ctx)? {
                        out.push(item);
                    }
                }
                "sp" => {
                    let tf = cur_transform.unwrap_or_else(|| {
                        build_group_transform(parent_group, &grp_xfrm, nv.hidden)
                    });
                    if let Some(item) = parse_sp(reader, &e, Some(&tf), ctx)? {
                        out.push(item);
                    }
                }
                "cxnSp" => {
                    let tf = cur_transform.unwrap_or_else(|| {
                        build_group_transform(parent_group, &grp_xfrm, nv.hidden)
                    });
                    if let Some(item) = parse_cxn_sp(reader, &e, Some(&tf), ctx)? {
                        out.push(item);
                    }
                }
                "graphicFrame" => {
                    let tf = cur_transform.unwrap_or_else(|| {
                        build_group_transform(parent_group, &grp_xfrm, nv.hidden)
                    });
                    if let Some(item) = parse_graphic_frame(reader, &e, Some(&tf), ctx)? {
                        out.push(item);
                    }
                }
                "grpSp" => {
                    let tf = cur_transform.unwrap_or_else(|| {
                        build_group_transform(parent_group, &grp_xfrm, nv.hidden)
                    });
                    parse_grp_sp(reader, &e, Some(&tf), ctx, out, depth + 1)?;
                }
                "AlternateContent" => {
                    let tf = cur_transform.unwrap_or_else(|| {
                        build_group_transform(parent_group, &grp_xfrm, nv.hidden)
                    });
                    parse_alt_content_in_anchor(reader, &e, Some(&tf), ctx, out, depth + 1)?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn parse_grp_sp_pr(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
) -> Result<XfrmInfo, IoError> {
    let mut xfrm = XfrmInfo::default();
    let end_name = start.name();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                if e.local_name().as_ref() == "xfrm" {
                    xfrm = parse_xfrm(reader, &e)?;
                } else {
                    skip_element(reader, &e)?;
                }
            }
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(xfrm)
}

fn build_group_transform(
    parent: Option<&GroupTransform>,
    grp_xfrm: &XfrmInfo,
    nv_hidden: bool,
) -> GroupTransform {
    let rect = match parent {
        Some(p) => p.map_child_rect(grp_xfrm),
        None => [0.0, 0.0, 1.0, 1.0],
    };
    let (ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy) =
        if grp_xfrm.has_ch_off_ext && grp_xfrm.ch_ext_cx > 0 && grp_xfrm.ch_ext_cy > 0 {
            (
                grp_xfrm.ch_off_x as f64,
                grp_xfrm.ch_off_y as f64,
                grp_xfrm.ch_ext_cx as f64,
                grp_xfrm.ch_ext_cy as f64,
            )
        } else if grp_xfrm.has_off_ext && grp_xfrm.ext_cx > 0 && grp_xfrm.ext_cy > 0 {
            (
                grp_xfrm.off_x as f64,
                grp_xfrm.off_y as f64,
                grp_xfrm.ext_cx as f64,
                grp_xfrm.ext_cy as f64,
            )
        } else {
            (0.0, 0.0, 0.0, 0.0)
        };
    GroupTransform {
        rect,
        ch_off_x,
        ch_off_y,
        ch_ext_cx,
        ch_ext_cy,
        rot_deg: normalize_deg(parent.map_or(0.0, |p| p.rot_deg) + grp_xfrm.rot_deg),
        flip_h: parent.is_some_and(|p| p.flip_h) ^ grp_xfrm.flip_h,
        flip_v: parent.is_some_and(|p| p.flip_v) ^ grp_xfrm.flip_v,
        hidden: parent.is_some_and(|p| p.hidden) || nv_hidden,
    }
}

fn compose_group_props(
    group: Option<&GroupTransform>,
    xfrm: &XfrmInfo,
    nv_hidden: bool,
) -> (Option<[f32; 4]>, f32, bool, bool, bool) {
    match group {
        Some(g) => {
            let [u0, v0, uw, vh] = g.map_child_rect(xfrm);
            let sub = [u0 as f32, v0 as f32, uw as f32, vh as f32];
            let rot = normalize_deg(g.rot_deg + xfrm.rot_deg);
            let fh = g.flip_h ^ xfrm.flip_h;
            let fv = g.flip_v ^ xfrm.flip_v;
            (Some(sub), rot, fh, fv, g.hidden || nv_hidden)
        }
        None => (None, xfrm.rot_deg, xfrm.flip_h, xfrm.flip_v, nv_hidden),
    }
}

fn extract_chart_title(xml: &[u8]) -> Option<String> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut in_title = false;
    let mut title_depth = 0usize;
    let mut out = String::new();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        let Ok(ev) = reader.read_event_into(&mut buf) else {
            break;
        };
        match ev {
            Event::Start(e) => match e.local_name().as_ref() {
                "title" => {
                    in_title = true;
                    title_depth += 1;
                }
                "t" if in_title => {
                    if let Ok(t) = read_element_text(&mut reader, &e) {
                        out.push_str(&t);
                    }
                }
                _ => {}
            },
            Event::End(e) => {
                if e.local_name().as_ref() == "title" && title_depth > 0 {
                    title_depth -= 1;
                    if title_depth == 0 {
                        break;
                    }
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    let trimmed = out.trim();
    if trimmed.is_empty() {
        None
    } else {
        Some(trimmed.to_string())
    }
}

/* ============================================================================
 * DrawingML Color Resolution (`srgbClr`, `schemeClr`, `sysClr`, `prstClr` + modifiers)
 * ============================================================================ */

fn parse_first_color_in_element(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    palette: &ColorPalette,
) -> Result<Option<u32>, IoError> {
    let mut color = None;
    let end_name = start.name();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                if color.is_none() && is_color_tag(e.local_name().as_ref()) {
                    color = parse_color_node(reader, &e, false, palette)?;
                } else {
                    skip_element(reader, &e)?;
                }
            }
            Event::Empty(e) => {
                if color.is_none() && is_color_tag(e.local_name().as_ref()) {
                    color = parse_color_node(reader, &e, true, palette)?;
                }
            }
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(color)
}

fn parse_first_color_deep(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    palette: &ColorPalette,
) -> Result<Option<u32>, IoError> {
    let mut color = None;
    let end_name = start.name();
    let mut depth = 1usize;
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                if e.name() == end_name {
                    depth += 1;
                }
                if color.is_none() && is_color_tag(e.local_name().as_ref()) {
                    color = parse_color_node(reader, &e, false, palette)?;
                }
            }
            Event::Empty(e) => {
                if color.is_none() && is_color_tag(e.local_name().as_ref()) {
                    color = parse_color_node(reader, &e, true, palette)?;
                }
            }
            Event::End(e) => {
                if e.name() == end_name {
                    depth -= 1;
                    if depth == 0 {
                        break;
                    }
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(color)
}

#[inline]
fn is_color_tag(local: &str) -> bool {
    matches!(local, "srgbClr" | "schemeClr" | "sysClr" | "prstClr")
}

fn parse_color_node(
    reader: &mut Reader<&[u8]>,
    e: &BytesStart<'_>,
    is_empty: bool,
    palette: &ColorPalette,
) -> Result<Option<u32>, IoError> {
    let mut argb = match e.local_name().as_ref() {
        "srgbClr" => attr_local(e, "val")?.and_then(|v| parse_hex_argb(&v)),
        "schemeClr" => attr_local(e, "val")?.and_then(|v| resolve_scheme_color(&v, palette)),
        "sysClr" => attr_local(e, "lastClr")?
            .and_then(|v| parse_hex_argb(&v))
            .or_else(|| {
                attr_local(e, "val").ok().flatten().map(|v| {
                    if v.eq_ignore_ascii_case("window") {
                        0xFFFF_FFFF
                    } else {
                        0xFF00_0000
                    }
                })
            }),
        "prstClr" => attr_local(e, "val")?.and_then(|v| resolve_preset_color(&v)),
        _ => None,
    };

    if is_empty {
        return Ok(argb);
    }

    let mut lum_mod: Option<f64> = None;
    let mut lum_off: Option<f64> = None;
    let end_name = e.name();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|err| IoError::Xml(err.to_string()))?
        {
            Event::Start(ch) => {
                apply_color_modifier(&ch, &mut argb, &mut lum_mod, &mut lum_off)?;
                skip_element(reader, &ch)?;
            }
            Event::Empty(ch) => {
                apply_color_modifier(&ch, &mut argb, &mut lum_mod, &mut lum_off)?;
            }
            Event::End(ch) if ch.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }

    if let (Some(base), true) = (argb, lum_mod.is_some() || lum_off.is_some()) {
        argb = Some(apply_lum_mod_off(
            base,
            lum_mod.unwrap_or(1.0),
            lum_off.unwrap_or(0.0),
        ));
    }

    Ok(argb)
}

fn apply_color_modifier(
    e: &BytesStart<'_>,
    argb: &mut Option<u32>,
    lum_mod: &mut Option<f64>,
    lum_off: &mut Option<f64>,
) -> Result<(), IoError> {
    let Some(val_s) = attr_local(e, "val")? else {
        return Ok(());
    };
    let Ok(raw) = val_s.trim().parse::<i64>() else {
        return Ok(());
    };
    let frac = (raw as f64) / 100_000.0;
    match e.local_name().as_ref() {
        "alpha" => {
            if let Some(c) = *argb {
                let a = (frac.clamp(0.0, 1.0) * 255.0).round() as u32;
                *argb = Some((c & 0x00FF_FFFF) | (a << 24));
            }
        }
        "tint" => {
            if let Some(c) = *argb {
                let t = frac.clamp(0.0, 1.0);
                let a = (c >> 24) & 0xFF;
                let r = (((c >> 16) & 0xFF) as f64 * t + 255.0 * (1.0 - t)).round() as u32;
                let g = (((c >> 8) & 0xFF) as f64 * t + 255.0 * (1.0 - t)).round() as u32;
                let b = ((c & 0xFF) as f64 * t + 255.0 * (1.0 - t)).round() as u32;
                *argb = Some((a << 24) | (r.min(255) << 16) | (g.min(255) << 8) | b.min(255));
            }
        }
        "shade" => {
            if let Some(c) = *argb {
                let s = frac.clamp(0.0, 1.0);
                let a = (c >> 24) & 0xFF;
                let r = (((c >> 16) & 0xFF) as f64 * s).round() as u32;
                let g = (((c >> 8) & 0xFF) as f64 * s).round() as u32;
                let b = ((c & 0xFF) as f64 * s).round() as u32;
                *argb = Some((a << 24) | (r.min(255) << 16) | (g.min(255) << 8) | b.min(255));
            }
        }
        "lumMod" => *lum_mod = Some(frac),
        "lumOff" => *lum_off = Some(frac),
        _ => {}
    }
    Ok(())
}

fn resolve_scheme_color(name: &str, palette: &ColorPalette) -> Option<u32> {
    let idx = match name {
        "lt1" | "bg1" => 0,
        "dk1" | "tx1" => 1,
        "lt2" | "bg2" => 2,
        "dk2" | "tx2" => 3,
        "accent1" => 4,
        "accent2" => 5,
        "accent3" => 6,
        "accent4" => 7,
        "accent5" => 8,
        "accent6" => 9,
        "hlink" => 10,
        "folHlink" => 11,
        "phClr" => 4,
        _ => return None,
    };
    palette.theme.get(idx).copied()
}

fn resolve_preset_color(name: &str) -> Option<u32> {
    Some(match name.to_ascii_lowercase().as_str() {
        "black" => 0xFF00_0000,
        "white" => 0xFFFF_FFFF,
        "red" => 0xFFFF_0000,
        "green" => 0xFF00_8000,
        "lime" => 0xFF00_FF00,
        "blue" => 0xFF00_00FF,
        "yellow" => 0xFFFF_FF00,
        "orange" => 0xFFFF_A500,
        "gray" | "grey" => 0xFF80_8080,
        "lightgray" | "lightgrey" => 0xFFD3_D3D3,
        "darkgray" | "darkgrey" => 0xFFA9_A9A9,
        "silver" => 0xFFC0_C0C0,
        "navy" => 0xFF00_0080,
        "teal" => 0xFF00_8080,
        "cyan" | "aqua" => 0xFF00_FFFF,
        "magenta" | "fuchsia" => 0xFFFF_00FF,
        "purple" => 0xFF80_0080,
        "maroon" => 0xFF80_0000,
        "brown" => 0xFFA5_2A2A,
        "gold" => 0xFFFF_D700,
        _ => return None,
    })
}

fn apply_lum_mod_off(argb: u32, lum_mod: f64, lum_off: f64) -> u32 {
    let a = (argb >> 24) & 0xFF;
    let r = ((argb >> 16) & 0xFF) as f64 / 255.0;
    let g = ((argb >> 8) & 0xFF) as f64 / 255.0;
    let b = (argb & 0xFF) as f64 / 255.0;

    let max = r.max(g).max(b);
    let min = r.min(g).min(b);
    let mut l = (max + min) * 0.5;
    let (h, s) = if (max - min).abs() < 1e-12 {
        (0.0, 0.0)
    } else {
        let d = max - min;
        let s = if l > 0.5 {
            d / (2.0 - max - min)
        } else {
            d / (max + min)
        };
        let h = if (max - r).abs() < 1e-12 {
            let mut hh = (g - b) / d;
            if g < b {
                hh += 6.0;
            }
            hh / 6.0
        } else if (max - g).abs() < 1e-12 {
            ((b - r) / d + 2.0) / 6.0
        } else {
            ((r - g) / d + 4.0) / 6.0
        };
        (h, s)
    };

    l = (l * lum_mod + lum_off).clamp(0.0, 1.0);
    let (nr, ng, nb) = if s == 0.0 {
        (l, l, l)
    } else {
        let q = if l < 0.5 { l * (1.0 + s) } else { l + s - l * s };
        let p = 2.0 * l - q;
        (
            hue_to_rgb(p, q, h + 1.0 / 3.0),
            hue_to_rgb(p, q, h),
            hue_to_rgb(p, q, h - 1.0 / 3.0),
        )
    };

    let ri = (nr * 255.0).round().clamp(0.0, 255.0) as u32;
    let gi = (ng * 255.0).round().clamp(0.0, 255.0) as u32;
    let bi = (nb * 255.0).round().clamp(0.0, 255.0) as u32;
    (a << 24) | (ri << 16) | (gi << 8) | bi
}

fn hue_to_rgb(p: f64, q: f64, mut t: f64) -> f64 {
    if t < 0.0 {
        t += 1.0;
    }
    if t > 1.0 {
        t -= 1.0;
    }
    if t < 1.0 / 6.0 {
        p + (q - p) * 6.0 * t
    } else if t < 0.5 {
        q
    } else if t < 2.0 / 3.0 {
        p + (q - p) * (2.0 / 3.0 - t) * 6.0
    } else {
        p
    }
}

#[inline]
fn parse_attr_i64(e: &BytesStart<'_>, key: &str) -> Result<i64, IoError> {
    Ok(attr_local(e, key)?
        .and_then(|s| s.trim().parse::<i64>().ok())
        .unwrap_or(0))
}

#[inline]
fn parse_h_align(s: &str) -> DrawingHAlign {
    match s.trim() {
        "ctr" => DrawingHAlign::Center,
        "r" => DrawingHAlign::Right,
        _ => DrawingHAlign::Left,
    }
}

#[inline]
fn parse_v_align(s: &str) -> DrawingVAlign {
    match s.trim() {
        "ctr" => DrawingVAlign::Middle,
        "b" => DrawingVAlign::Bottom,
        _ => DrawingVAlign::Top,
    }
}

#[inline]
fn normalize_deg(deg: f32) -> f32 {
    if !deg.is_finite() {
        return 0.0;
    }
    let r = deg % 360.0;
    if r < 0.0 { r + 360.0 } else { r }
}

/* ============================================================================
 * Lossless Drawing XML Anchor Shifting (for `.xlsx` save after insert/delete rows/cols)
 * ============================================================================ */

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct ShiftedAnchorCoords {
    pub from_col: u32,
    pub from_row: u32,
    pub to_col: Option<u32>,
    pub to_row: Option<u32>,
}

/// Inspects all drawings on `sheet` and returns `source_part -> (anchor_ordinal -> new coords)`
/// ONLY for drawing parts where at least one anchor actually shifted relative to load time.
pub(crate) fn collect_shifted_drawing_parts(
    sheet: &SheetStore,
) -> HashMap<String, HashMap<usize, ShiftedAnchorCoords>> {
    let mut by_part: HashMap<String, (bool, HashMap<usize, ShiftedAnchorCoords>)> = HashMap::new();

    for d in &sheet.drawings {
        let (Some(ref part), Some(anchor_idx), Some(init)) = (
            &d.source_part,
            d.source_anchor_index,
            d.initial_anchor_coords,
        ) else {
            continue;
        };

        let resolved = match d.anchor {
            DrawingAnchor::TwoCell { from, to, .. } => {
                let fr = sheet.rows.index_of(from.row);
                let fc = sheet.cols.index_of(from.col);
                let tr = sheet.rows.index_of(to.row);
                let tc = sheet.cols.index_of(to.col);
                let (cur_fr, cur_tr) = match (fr, tr) {
                    (Some(a), Some(b)) => (a, b),
                    (None, Some(b)) => (init.from_row.min(b), b),
                    (Some(a), None) => (
                        a,
                        a.saturating_add(1)
                            .min(sheet.rows.len().saturating_sub(1)),
                    ),
                    (None, None) => {
                        let clamped = init.from_row.min(sheet.rows.len().saturating_sub(1));
                        (clamped, clamped)
                    }
                };
                let (cur_fc, cur_tc) = match (fc, tc) {
                    (Some(a), Some(b)) => (a, b),
                    (None, Some(b)) => (init.from_col.min(b), b),
                    (Some(a), None) => (
                        a,
                        a.saturating_add(1)
                            .min(sheet.cols.len().saturating_sub(1)),
                    ),
                    (None, None) => {
                        let clamped = init.from_col.min(sheet.cols.len().saturating_sub(1));
                        (clamped, clamped)
                    }
                };
                Some(ShiftedAnchorCoords {
                    from_col: cur_fc,
                    from_row: cur_fr,
                    to_col: Some(cur_tc),
                    to_row: Some(cur_tr),
                })
            }
            DrawingAnchor::OneCell { from, .. } => {
                let cur_fr = sheet
                    .rows
                    .index_of(from.row)
                    .unwrap_or_else(|| init.from_row.min(sheet.rows.len().saturating_sub(1)));
                let cur_fc = sheet
                    .cols
                    .index_of(from.col)
                    .unwrap_or_else(|| init.from_col.min(sheet.cols.len().saturating_sub(1)));
                Some(ShiftedAnchorCoords {
                    from_col: cur_fc,
                    from_row: cur_fr,
                    to_col: None,
                    to_row: None,
                })
            }
            DrawingAnchor::Absolute { .. } => None,
        };

        let Some(cur) = resolved else {
            continue;
        };

        let changed = cur.from_row != init.from_row
            || cur.from_col != init.from_col
            || cur.to_row != init.to_row
            || cur.to_col != init.to_col;

        let entry = by_part
            .entry(part.clone())
            .or_insert_with(|| (false, HashMap::new()));
        if changed {
            entry.0 = true;
        }
        entry.1.entry(anchor_idx).or_insert(cur);
    }

    by_part
        .into_iter()
        .filter_map(|(part, (any_changed, map))| any_changed.then_some((part, map)))
        .collect()
}

/// Inspects drawings on `sheet` whose `source_part` matches `target_part` (case-insensitively)
/// and returns `Some(anchor_ordinal -> new coords)` when at least one anchor shifted relative to
/// load time (`None` when unshifted).
pub(crate) fn collect_shifted_anchors_for_part(
    sheet: &SheetStore,
    target_part: &str,
) -> Option<HashMap<usize, ShiftedAnchorCoords>> {
    collect_shifted_drawing_parts(sheet)
        .into_iter()
        .find(|(part, _)| part.eq_ignore_ascii_case(target_part))
        .map(|(_, updates)| updates)
}

/// Streams a preserved `xl/drawings/drawing*.xml` part verbatim while patching ONLY `<col>` and
/// `<row>` text inside `<from>` / `<to>` of top-level anchors listed in `updates`.
pub(crate) fn rewrite_drawing_xml_anchors(
    orig_xml: &[u8],
    updates: &HashMap<usize, ShiftedAnchorCoords>,
) -> Result<Vec<u8>, IoError> {
    let mut reader = Reader::from_reader(orig_xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(orig_xml.len() + 64));

    let mut anchor_ordinal: usize = 0;
    let mut active_anchor: Option<(usize, ShiftedAnchorCoords)> = None;
    let mut anchor_depth: usize = 0;
    let mut in_alt_content = false;
    let mut in_choice = false;
    let mut in_fallback = false;
    let mut choice_shifted: VecDeque<Option<ShiftedAnchorCoords>> = VecDeque::new();
    let mut in_from = false;
    let mut in_to = false;
    let mut replace_text: Option<String> = None;
    let mut replaced_already = false;
    let mut buf = Vec::new();

    loop {
        buf.clear();
        let ev = reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?;
        match ev {
            Event::Start(ref e) => {
                let local = e.local_name();
                let name = local.as_ref();
                if anchor_depth == 0 {
                    match name {
                        "AlternateContent" => {
                            in_alt_content = true;
                            in_choice = false;
                            in_fallback = false;
                            choice_shifted.clear();
                        }
                        "Choice" if in_alt_content => {
                            in_choice = true;
                        }
                        "Fallback" if in_alt_content => {
                            in_fallback = true;
                        }
                        "twoCellAnchor" | "oneCellAnchor" | "absoluteAnchor" => {
                            let ord = anchor_ordinal;
                            anchor_ordinal += 1;
                            anchor_depth = 1;
                            if let Some(&coords) = updates.get(&ord) {
                                active_anchor = Some((ord, coords));
                                if in_choice {
                                    choice_shifted.push_back(Some(coords));
                                }
                            } else if in_choice {
                                choice_shifted.push_back(None);
                            } else if in_fallback {
                                if let Some(Some(coords)) = choice_shifted.pop_front() {
                                    active_anchor = Some((ord, coords));
                                }
                            }
                        }
                        _ => {}
                    }
                } else {
                    anchor_depth += 1;
                    if let Some((_, coords)) = active_anchor {
                        if anchor_depth == 2 {
                            if name == "from" {
                                in_from = true;
                            } else if name == "to" {
                                in_to = true;
                            }
                        } else if anchor_depth == 3 {
                            if in_from && name == "col" {
                                replace_text = Some(coords.from_col.to_string());
                                replaced_already = false;
                            } else if in_from && name == "row" {
                                replace_text = Some(coords.from_row.to_string());
                                replaced_already = false;
                            } else if in_to && name == "col" {
                                if let Some(tc) = coords.to_col {
                                    replace_text = Some(tc.to_string());
                                    replaced_already = false;
                                }
                            } else if in_to && name == "row" {
                                if let Some(tr) = coords.to_row {
                                    replace_text = Some(tr.to_string());
                                    replaced_already = false;
                                }
                            }
                        }
                    }
                }
                writer
                    .write_event(ev.borrow())
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
            Event::Empty(ref e) => {
                if anchor_depth == 0
                    && matches!(
                        e.local_name().as_ref(),
                        "twoCellAnchor" | "oneCellAnchor" | "absoluteAnchor"
                    )
                {
                    anchor_ordinal += 1;
                }
                writer
                    .write_event(ev.borrow())
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
            Event::Text(_) => {
                if let Some(ref repl) = replace_text {
                    if !replaced_already {
                        writer
                            .write_event(Event::Text(BytesText::new(repl)))
                            .map_err(|err| IoError::Xml(err.to_string()))?;
                        replaced_already = true;
                    }
                } else {
                    writer
                        .write_event(ev.borrow())
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                }
            }
            Event::End(ref e) => {
                if let Some(repl) = replace_text.take() {
                    if !replaced_already {
                        writer
                            .write_event(Event::Text(BytesText::new(&repl)))
                            .map_err(|err| IoError::Xml(err.to_string()))?;
                    }
                    replaced_already = false;
                }
                if anchor_depth > 0 {
                    if anchor_depth == 2 {
                        let local = e.local_name();
                        if local.as_ref() == "from" {
                            in_from = false;
                        } else if local.as_ref() == "to" {
                            in_to = false;
                        }
                    }
                    anchor_depth -= 1;
                    if anchor_depth == 0 {
                        active_anchor = None;
                        in_from = false;
                        in_to = false;
                    }
                } else if in_alt_content {
                    match e.local_name().as_ref() {
                        "Choice" => in_choice = false,
                        "Fallback" => in_fallback = false,
                        "AlternateContent" => {
                            in_alt_content = false;
                            in_choice = false;
                            in_fallback = false;
                            choice_shifted.clear();
                        }
                        _ => {}
                    }
                }
                writer
                    .write_event(ev.borrow())
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
            Event::Eof => break,
            other => {
                writer
                    .write_event(other.borrow())
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
        }
    }

    Ok(writer.into_inner())
}

/// Helper converting raw `Vec<u8>` into shared `Arc<[u8]>`.
#[inline]
pub(crate) fn arc_bytes(v: Vec<u8>) -> Arc<[u8]> {
    Arc::from(v)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::opc::{OpcArchive, OpcWriter, ZipCompression};
    use crate::{EmptyFormulaSource, LoadOptions, read_xlsx_bytes, write_xlsx_bytes};

    fn build_synthetic_drawing_xlsx(
        drawing_xml: &[u8],
        drawing_rels_xml: &[u8],
        extra_parts: &[(&str, &[u8], ZipCompression)],
    ) -> Vec<u8> {
        let content_types = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="bmp" ContentType="image/bmp"/>
  <Default Extension="emf" ContentType="image/x-emf"/>
  <Default Extension="wmf" ContentType="image/x-wmf"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
</Types>"#;
        let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
        let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
        let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
        let sheet_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>"#;
        let sheet_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
  <drawing r:id="rId1"/>
</worksheet>"#;

        let mut opc = OpcWriter::new();
        opc.add_auto("[Content_Types].xml", content_types).unwrap();
        opc.add_auto("_rels/.rels", root_rels).unwrap();
        opc.add_auto("xl/workbook.xml", wb_xml).unwrap();
        opc.add_auto("xl/_rels/workbook.xml.rels", wb_rels).unwrap();
        opc.add_auto("xl/worksheets/sheet1.xml", sheet_xml).unwrap();
        opc.add_auto("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels)
            .unwrap();
        opc.add_auto("xl/drawings/drawing1.xml", drawing_xml)
            .unwrap();
        opc.add_auto("xl/drawings/_rels/drawing1.xml.rels", drawing_rels_xml)
            .unwrap();
        for &(path, data, mode) in extra_parts {
            opc.add_entry(path, data, mode).unwrap();
        }
        opc.finish()
    }

    #[test]
    fn parses_all_anchors_crop_rot_flip_shapes_connectors_groups_charts_and_alt_content() {
        let png = b"\x89PNG\r\n\x1a\nSYNTHETIC_PNG_DATA";
        let jpeg_no_ext = b"\xFF\xD8\xFF\xE0SYNTHETIC_JPEG_NO_EXT";
        let mut emf = vec![0u8; 48];
        emf[0..4].copy_from_slice(&[0x01, 0x00, 0x00, 0x00]);
        emf[40..44].copy_from_slice(b" EMF");
        let wmf = b"\xD7\xCD\xC6\x9A\x00\x00SYNTHETIC_WMF";
        let chart_xml = br#"<?xml version="1.0" encoding="UTF-8"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Synthetic Sales Chart</a:t></a:r></a:p></c:rich></c:tx></c:title></c:chart>
</c:chartSpace>"#;

        let drawing_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/pic1.png"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image_no_ext"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/vec1.emf"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/vec2.wmf"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>"#;

        let drawing_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
          xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
          xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <xdr:twoCellAnchor editAs="twoCell">
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>9525</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>19050</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="2" name="Logo" descr="Synthetic logo"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill>
        <a:blip r:embed="rId1"/>
        <a:srcRect l="25000" t="10000" r="15000" b="20000"/>
      </xdr:blipFill>
      <xdr:spPr><a:xfrm rot="5400000" flipH="1"><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm></xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="952500" cy="476250"/>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="3" name="ExtlessJpeg"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId2"/></xdr:blipFill>
      <xdr:spPr/>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:oneCellAnchor>
  <xdr:absoluteAnchor>
    <xdr:pos x="95250" y="190500"/>
    <xdr:ext cx="1905000" cy="952500"/>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="4" name="EmfVector"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId3"/></xdr:blipFill>
      <xdr:spPr/>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:absoluteAnchor>
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:sp>
      <xdr:nvSpPr><xdr:cNvPr id="5" name="NoteBox"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>
      <xdr:spPr>
        <a:prstGeom prst="roundRect"/>
        <a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill>
        <a:ln w="19050"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln>
      </xdr:spPr>
      <xdr:txBody>
        <a:bodyPr anchor="ctr"/>
        <a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1400" b="1"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:rPr><a:t>Ghi chú 中文</a:t></a:r></a:p>
        <a:p><a:r><a:t>Line 2</a:t></a:r></a:p>
      </xdr:txBody>
    </xdr:sp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:cxnSp>
      <xdr:nvCxnSpPr><xdr:cNvPr id="6" name="ArrowLine"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>
      <xdr:spPr>
        <a:xfrm flipV="1"/>
        <a:prstGeom prst="straightConnector1"/>
        <a:ln w="28575"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>
      </xdr:spPr>
    </xdr:cxnSp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:grpSp>
      <xdr:nvGrpSpPr><xdr:cNvPr id="7" name="Group1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
      <xdr:grpSpPr>
        <a:xfrm flipH="1">
          <a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/>
          <a:chOff x="100" y="200"/><a:chExt cx="400" cy="200"/>
        </a:xfrm>
      </xdr:grpSpPr>
      <xdr:pic>
        <xdr:nvPicPr><xdr:cNvPr id="8" name="GroupedWmf"/><xdr:cNvPicPr/></xdr:nvPicPr>
        <xdr:blipFill><a:blip r:embed="rId4"/></xdr:blipFill>
        <xdr:spPr><a:xfrm><a:off x="100" y="200"/><a:ext cx="200" cy="100"/></a:xfrm></xdr:spPr>
      </xdr:pic>
      <xdr:sp>
        <xdr:nvSpPr><xdr:cNvPr id="9" name="GroupedRect"/><xdr:cNvSpPr/></xdr:nvSpPr>
        <xdr:spPr><a:xfrm><a:off x="300" y="300"/><a:ext cx="200" cy="100"/></a:xfrm><a:prstGeom prst="ellipse"/></xdr:spPr>
        <xdr:style><a:fillRef idx="1"><a:schemeClr val="accent2"/></a:fillRef><a:lnRef idx="1"><a:schemeClr val="dk1"/></a:lnRef></xdr:style>
      </xdr:sp>
    </xdr:grpSp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>18</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:graphicFrame>
      <xdr:nvGraphicFramePr><xdr:cNvPr id="10" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId5"/></a:graphicData></a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
  <mc:AlternateContent>
    <mc:Choice Requires="a14">
      <xdr:oneCellAnchor>
        <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
        <xdr:ext cx="952500" cy="476250"/>
        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="11" name="ChoiceBox"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="diamond"/></xdr:spPr><xdr:txBody><a:p><a:r><a:t>ChoiceOnly</a:t></a:r></a:p></xdr:txBody></xdr:sp>
        <xdr:clientData/>
      </xdr:oneCellAnchor>
    </mc:Choice>
    <mc:Fallback>
      <xdr:oneCellAnchor>
        <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
        <xdr:ext cx="952500" cy="476250"/>
        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="12" name="FallbackDup"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr><xdr:txBody><a:p><a:r><a:t>ShouldNotDup</a:t></a:r></a:p></xdr:txBody></xdr:sp>
        <xdr:clientData/>
      </xdr:oneCellAnchor>
    </mc:Fallback>
  </mc:AlternateContent>
</xdr:wsDr>"#.as_bytes();

        let xlsx = build_synthetic_drawing_xlsx(
            drawing_xml,
            drawing_rels,
            &[
                ("xl/media/pic1.png", png, ZipCompression::Stored),
                ("xl/media/image_no_ext", jpeg_no_ext, ZipCompression::Stored),
                ("xl/media/vec1.emf", &emf, ZipCompression::Deflate),
                ("xl/media/vec2.wmf", wmf, ZipCompression::Deflate),
                ("xl/charts/chart1.xml", chart_xml, ZipCompression::Deflate),
            ],
        );

        let (wb, _) = read_xlsx_bytes(&xlsx, &LoadOptions::default()).unwrap();
        let sh = &wb.sheets[0];
        // 1 pic + 1 oneCell pic + 1 abs EMF + 1 textbox + 1 connector + 2 grouped children + 1 chart + 1 ChoiceOnly = 9!
        assert_eq!(sh.drawings.len(), 9);
        for (idx, d) in sh.drawings.iter().enumerate() {
            assert_eq!(d.z_order, idx as u32);
        }

        // 0: TwoCell PNG with crop, rot=90, flipH
        match &sh.drawings[0].kind {
            DrawingKind::Picture {
                media_id,
                crop_ltrb,
                rot_deg,
                flip_h,
                flip_v,
                name,
                ..
            } => {
                assert_eq!(wb.media.get(*media_id).unwrap().mime, MediaMime::Png);
                let crop = crop_ltrb.unwrap();
                assert!((crop[0] - 0.25).abs() < 1e-4);
                assert!((crop[1] - 0.10).abs() < 1e-4);
                assert!((crop[2] - 0.15).abs() < 1e-4);
                assert!((crop[3] - 0.20).abs() < 1e-4);
                assert!((*rot_deg - 90.0).abs() < 1e-3);
                assert!(*flip_h);
                assert!(!*flip_v);
                assert_eq!(name, "Logo");
            }
            other => panic!("expected Picture, got {other:?}"),
        }

        // 1: OneCell extensionless JPEG sniffed via magic bytes
        assert!(matches!(sh.drawings[1].anchor, DrawingAnchor::OneCell { .. }));
        match &sh.drawings[1].kind {
            DrawingKind::Picture { media_id, .. } => {
                assert_eq!(wb.media.get(*media_id).unwrap().mime, MediaMime::Jpeg);
            }
            other => panic!("expected Picture, got {other:?}"),
        }

        // 2: Absolute EMF sniffed via magic bytes
        assert!(matches!(sh.drawings[2].anchor, DrawingAnchor::Absolute { .. }));
        match &sh.drawings[2].kind {
            DrawingKind::Picture { media_id, .. } => {
                assert_eq!(wb.media.get(*media_id).unwrap().mime, MediaMime::Emf);
            }
            other => panic!("expected Picture, got {other:?}"),
        }

        // 3: Shape/textbox with CJK + Vietnamese, fill, theme stroke, alignment
        match &sh.drawings[3].kind {
            DrawingKind::Shape {
                prst_geom,
                text,
                fill_argb,
                stroke_argb,
                stroke_width_px,
                font_argb,
                font_size_pt,
                bold,
                h_align,
                v_align,
                ..
            } => {
                assert_eq!(prst_geom, "roundRect");
                assert_eq!(text, "Ghi chú 中文\nLine 2");
                assert_eq!(*fill_argb, Some(0xFFFF_F2CC));
                assert_eq!(*stroke_argb, Some(0xFF44_72C4)); // default Office accent1
                assert!((*stroke_width_px - 2.0).abs() < 0.01);
                assert_eq!(*font_argb, Some(0xFF11_2233));
                assert!((*font_size_pt - 14.0).abs() < 0.01);
                assert!(*bold);
                assert_eq!(*h_align, DrawingHAlign::Center);
                assert_eq!(*v_align, DrawingVAlign::Middle);
            }
            other => panic!("expected Shape, got {other:?}"),
        }

        // 4: Connector
        match &sh.drawings[4].kind {
            DrawingKind::Connector {
                prst_geom,
                stroke_argb,
                stroke_width_px,
                flip_v,
                ..
            } => {
                assert_eq!(prst_geom, "straightConnector1");
                assert_eq!(*stroke_argb, Some(0xFFFF_0000));
                assert!((*stroke_width_px - 3.0).abs() < 0.01);
                assert!(*flip_v);
            }
            other => panic!("expected Connector, got {other:?}"),
        }

        // 5 & 6: Flattened grpSp children with flipH mirrored normalized sub-rects!
        // Child 0 had x=100..300 in chOff=100..500 -> local u=[0.0, 0.5], flipH => [0.5, 0.5], v=[0.0, 0.5]
        let sub0 = sh.drawings[5].group_sub_rect.unwrap();
        assert!((sub0[0] - 0.5).abs() < 1e-4);
        assert!((sub0[1] - 0.0).abs() < 1e-4);
        assert!((sub0[2] - 0.5).abs() < 1e-4);
        assert!((sub0[3] - 0.5).abs() < 1e-4);
        match &sh.drawings[5].kind {
            DrawingKind::Picture {
                media_id, flip_h, ..
            } => {
                assert_eq!(wb.media.get(*media_id).unwrap().mime, MediaMime::Wmf);
                assert!(*flip_h);
            }
            other => panic!("expected grouped Picture, got {other:?}"),
        }
        // Child 1 had x=300..500 -> local u=[0.5, 0.5], flipH => [0.0, 0.5], v=[0.5, 0.5]
        let sub1 = sh.drawings[6].group_sub_rect.unwrap();
        assert!((sub1[0] - 0.0).abs() < 1e-4);
        assert!((sub1[1] - 0.5).abs() < 1e-4);
        assert!((sub1[2] - 0.5).abs() < 1e-4);
        assert!((sub1[3] - 0.5).abs() < 1e-4);
        match &sh.drawings[6].kind {
            DrawingKind::Shape {
                prst_geom,
                fill_argb,
                stroke_argb,
                ..
            } => {
                assert_eq!(prst_geom, "ellipse");
                assert_eq!(*fill_argb, Some(0xFFED_7D31)); // accent2 from <xdr:style><a:fillRef>
                assert_eq!(*stroke_argb, Some(0xFF00_0000)); // dk1 from <xdr:style><a:lnRef>
            }
            other => panic!("expected grouped Shape, got {other:?}"),
        }

        // 7: Chart placeholder with extracted title
        match &sh.drawings[7].kind {
            DrawingKind::Placeholder { kind_label, title } => {
                assert_eq!(kind_label, "Chart");
                assert_eq!(title.as_deref(), Some("Synthetic Sales Chart"));
            }
            other => panic!("expected Placeholder, got {other:?}"),
        }

        // 8: AlternateContent Choice only (Fallback skipped)
        match &sh.drawings[8].kind {
            DrawingKind::Shape {
                prst_geom, text, ..
            } => {
                assert_eq!(prst_geom, "diamond");
                assert_eq!(text, "ChoiceOnly");
            }
            other => panic!("expected Choice shape, got {other:?}"),
        }
    }

    #[test]
    fn lazy_deflate_large_bmp_saves_ram_sniffs_mime_and_roundtrips_without_recompress() {
        // Construct 4 synthetic 1 MiB uncompressed BMPs (= 4 MiB total uncompressed, compresses to < 10 KiB).
        let mut bmp_data = vec![0u8; 1024 * 1024];
        bmp_data[0] = b'B';
        bmp_data[1] = b'M';
        let bmp_len = bmp_data.len() as u32;
        bmp_data[2..6].copy_from_slice(&bmp_len.to_le_bytes());

        let drawing_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/big_bmp_1"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/big_bmp_2.bmp"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/big_bmp_3.bmp"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/big_bmp_4.bmp"/>
</Relationships>"#;
        let drawing_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="952500" cy="952500"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="B1"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>
  <xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="952500" cy="952500"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="B2"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId2"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>
  <xdr:oneCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="952500" cy="952500"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="4" name="B3"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId3"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>
  <xdr:oneCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="952500" cy="952500"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="5" name="B4"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId4"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>
</xdr:wsDr>"#;

        let xlsx = build_synthetic_drawing_xlsx(
            drawing_xml,
            drawing_rels,
            &[
                ("xl/media/big_bmp_1", &bmp_data, ZipCompression::Deflate),
                ("xl/media/big_bmp_2.bmp", &bmp_data, ZipCompression::Deflate),
                ("xl/media/big_bmp_3.bmp", &bmp_data, ZipCompression::Deflate),
                ("xl/media/big_bmp_4.bmp", &bmp_data, ZipCompression::Deflate),
            ],
        );

        let (wb, _) = read_xlsx_bytes(&xlsx, &LoadOptions::default()).unwrap();
        assert_eq!(wb.media.len(), 4);
        assert_eq!(wb.media.total_uncompressed_bytes(), 4 * 1024 * 1024);
        // Stored deflated in RAM — >95% RAM reduction!
        assert!(
            wb.media.total_in_memory_bytes() < 64 * 1024,
            "expected lazy deflated media < 64 KiB, got {}",
            wb.media.total_in_memory_bytes()
        );
        // Not duplicated in `unknown_parts.raw_zip_entries`!
        assert!(!wb.unknown_parts.raw_zip_entries.contains_key("xl/media/big_bmp_1"));

        for (_, asset) in wb.media.iter() {
            assert_eq!(asset.mime, MediaMime::Bmp);
            assert!(asset.payload.is_deflated());
            let inflated = inflate_media_asset(asset).unwrap();
            assert_eq!(inflated, bmp_data);
        }

        // Round-trip save uses precompressed DEFLATE passthrough and unpacks byte-for-byte equal!
        let saved = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
        let archive = OpcArchive::read(&saved).unwrap();
        assert_eq!(archive.get("xl/media/big_bmp_1").unwrap(), bmp_data.as_slice());
        assert_eq!(archive.get("xl/media/big_bmp_4.bmp").unwrap(), bmp_data.as_slice());
    }

    #[test]
    fn row_and_col_insert_delete_shift_anchors_and_roundtrip_xlsx_cleanly() {
        let png = b"\x89PNG\r\n\x1a\nSHIFT_TEST_PNG";
        let drawing_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/img1.png"/>
</Relationships>"#;
        let drawing_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>1000</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>2000</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>3</xdr:col><xdr:colOff>3000</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>4000</xdr:rowOff></xdr:to>
    <xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="P1"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/><a:srcRect l="10000"/></xdr:blipFill><xdr:spPr/></xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="952500" cy="952500"/>
    <xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="P2"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill><xdr:spPr/></xdr:pic>
    <xdr:clientData/>
  </xdr:oneCellAnchor>
</xdr:wsDr>"#;

        let xlsx = build_synthetic_drawing_xlsx(
            drawing_xml,
            drawing_rels,
            &[("xl/media/img1.png", png, ZipCompression::Stored)],
        );

        let (mut wb, _) = read_xlsx_bytes(&xlsx, &LoadOptions::default()).unwrap();

        // Unshifted save keeps `drawing1.xml` 100% byte-for-byte identical!
        let unshifted_out = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
        let unshifted_zip = OpcArchive::read(&unshifted_out).unwrap();
        assert_eq!(
            unshifted_zip.get("xl/drawings/drawing1.xml").unwrap(),
            drawing_xml.as_slice()
        );

        // Insert 3 rows before row 1 and 2 cols before col 0 -> both anchors shift!
        let sh = &mut wb.sheets[0];
        sh.insert_rows_at(1, 3, 0).unwrap();
        sh.insert_cols_at(0, 2, 0).unwrap();

        let shifted_out = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
        let (reloaded, _) = read_xlsx_bytes(&shifted_out, &LoadOptions::default()).unwrap();
        let rsh = &reloaded.sheets[0];
        assert_eq!(rsh.drawings.len(), 2);

        // Anchor 0: TwoCell shifted from (r2,c1)..(r5,c3) -> (r5,c3)..(r8,c5)
        match rsh.drawings[0].anchor {
            DrawingAnchor::TwoCell { from, to, .. } => {
                assert_eq!(rsh.rows.index_of(from.row), Some(5));
                assert_eq!(rsh.cols.index_of(from.col), Some(3));
                assert_eq!(from.col_off_emu, 1000);
                assert_eq!(from.row_off_emu, 2000);
                assert_eq!(rsh.rows.index_of(to.row), Some(8));
                assert_eq!(rsh.cols.index_of(to.col), Some(5));
            }
            other => panic!("expected TwoCell, got {other:?}"),
        }
        // srcRect crop preserved intact!
        match &rsh.drawings[0].kind {
            DrawingKind::Picture { crop_ltrb, .. } => {
                assert!((crop_ltrb.unwrap()[0] - 0.10).abs() < 1e-4);
            }
            other => panic!("expected Picture, got {other:?}"),
        }

        // Anchor 1: OneCell shifted from (r6,c4) -> (r9,c6)
        match rsh.drawings[1].anchor {
            DrawingAnchor::OneCell { from, .. } => {
                assert_eq!(rsh.rows.index_of(from.row), Some(9));
                assert_eq!(rsh.cols.index_of(from.col), Some(6));
            }
            other => panic!("expected OneCell, got {other:?}"),
        }
    }
}
