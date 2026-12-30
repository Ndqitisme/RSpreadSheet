//! Content-space drawing coordinate resolution & JSON serialization for `rspreadsheet-viewer-wasm`.

use std::fmt::Write as _;

use rspreadsheet_layout::ViewportSpatialIndex;
use rspreadsheet_model::{
    DrawingAnchor, DrawingKind, EMU_PER_PX, MediaId, SheetDrawing, SheetStore, Workbook,
};
use rspreadsheet_xlsx::inflate_media_asset;

use crate::json::{push_json_f64, push_json_str};

fn push_opt_css_argb(out: &mut String, argb: Option<u32>) {
    match argb {
        Some(c) if (c >> 24) > 0 => {
            let a = (c >> 24) & 0xFF;
            let r = (c >> 16) & 0xFF;
            let g = (c >> 8) & 0xFF;
            let b = c & 0xFF;
            if a == 255 {
                let _ = write!(out, "\"#{r:02X}{g:02X}{b:02X}\"");
            } else {
                let _ = write!(out, "\"rgba({r},{g},{b},{:.3})\"", f64::from(a) / 255.0);
            }
        }
        _ => out.push_str("null"),
    }
}

struct ResolvedRect {
    x: f64,
    y: f64,
    w: f64,
    h: f64,
    hidden: bool,
    from_row: u32,
    from_col: u32,
    to_row: Option<u32>,
    to_col: Option<u32>,
}

fn resolve_drawing_rect(
    drawing: &SheetDrawing,
    store: &SheetStore,
    sp: &ViewportSpatialIndex,
) -> ResolvedRect {
    let is_connector = matches!(drawing.kind, DrawingKind::Connector { .. });
    let mut res = match drawing.anchor {
        DrawingAnchor::TwoCell { from, to, .. } => {
            let (Some(fr), Some(fc), Some(tr), Some(tc)) = (
                store.rows.index_of(from.row),
                store.cols.index_of(from.col),
                store.rows.index_of(to.row),
                store.cols.index_of(to.col),
            ) else {
                return ResolvedRect {
                    x: 0.0,
                    y: 0.0,
                    w: 0.0,
                    h: 0.0,
                    hidden: true,
                    from_row: 0,
                    from_col: 0,
                    to_row: None,
                    to_col: None,
                };
            };
            let x1 = sp.col_offset_px(fc) as f64
                + if sp.is_col_hidden(fc) {
                    0.0
                } else {
                    (from.col_off_emu as f64 / EMU_PER_PX)
                        .clamp(0.0, f64::from(sp.col_width_px(fc)))
                };
            let y1 = sp.row_offset_px(fr) as f64
                + if sp.is_row_hidden(fr) {
                    0.0
                } else {
                    (from.row_off_emu as f64 / EMU_PER_PX)
                        .clamp(0.0, f64::from(sp.row_height_px(fr)))
                };
            let x2 = sp.col_offset_px(tc) as f64
                + if sp.is_col_hidden(tc) {
                    0.0
                } else {
                    (to.col_off_emu as f64 / EMU_PER_PX).clamp(0.0, f64::from(sp.col_width_px(tc)))
                };
            let y2 = sp.row_offset_px(tr) as f64
                + if sp.is_row_hidden(tr) {
                    0.0
                } else {
                    (to.row_off_emu as f64 / EMU_PER_PX)
                        .clamp(0.0, f64::from(sp.row_height_px(tr)))
                };
            let x = x1.min(x2);
            let y = y1.min(y2);
            let w = (x2 - x1).abs();
            let h = (y2 - y1).abs();
            let lo_r = fr.min(tr);
            let hi_r = fr.max(tr);
            let lo_c = fc.min(tc);
            let hi_c = fc.max(tc);
            let collapsed = if is_connector {
                let all_rows_hidden = (lo_r..=hi_r).all(|r| sp.is_row_hidden(r));
                let all_cols_hidden = (lo_c..=hi_c).all(|c| sp.is_col_hidden(c));
                (w < 0.5 && h < 0.5) || all_rows_hidden || all_cols_hidden
            } else {
                w < 0.5 || h < 0.5
            };
            ResolvedRect {
                x,
                y,
                w,
                h,
                hidden: drawing.hidden || collapsed,
                from_row: lo_r,
                from_col: lo_c,
                to_row: Some(hi_r),
                to_col: Some(hi_c),
            }
        }
        DrawingAnchor::OneCell {
            from,
            ext_cx_emu,
            ext_cy_emu,
        } => {
            let (Some(fr), Some(fc)) = (
                store.rows.index_of(from.row),
                store.cols.index_of(from.col),
            ) else {
                return ResolvedRect {
                    x: 0.0,
                    y: 0.0,
                    w: 0.0,
                    h: 0.0,
                    hidden: true,
                    from_row: 0,
                    from_col: 0,
                    to_row: None,
                    to_col: None,
                };
            };
            let hidden_anchor = sp.is_row_hidden(fr) || sp.is_col_hidden(fc);
            let x = sp.col_offset_px(fc) as f64 + (from.col_off_emu as f64 / EMU_PER_PX).max(0.0);
            let y = sp.row_offset_px(fr) as f64 + (from.row_off_emu as f64 / EMU_PER_PX).max(0.0);
            let w = (ext_cx_emu as f64 / EMU_PER_PX).max(0.0);
            let h = (ext_cy_emu as f64 / EMU_PER_PX).max(0.0);
            let collapsed = if is_connector {
                w < 0.5 && h < 0.5
            } else {
                w < 0.5 || h < 0.5
            };
            ResolvedRect {
                x,
                y,
                w,
                h,
                hidden: drawing.hidden || hidden_anchor || collapsed,
                from_row: fr,
                from_col: fc,
                to_row: None,
                to_col: None,
            }
        }
        DrawingAnchor::Absolute {
            x_emu,
            y_emu,
            cx_emu,
            cy_emu,
        } => {
            let x = (x_emu as f64 / EMU_PER_PX).max(0.0);
            let y = (y_emu as f64 / EMU_PER_PX).max(0.0);
            let w = (cx_emu as f64 / EMU_PER_PX).max(0.0);
            let h = (cy_emu as f64 / EMU_PER_PX).max(0.0);
            let collapsed = if is_connector {
                w < 0.5 && h < 0.5
            } else {
                w < 0.5 || h < 0.5
            };
            ResolvedRect {
                x,
                y,
                w,
                h,
                hidden: drawing.hidden || collapsed,
                from_row: 0,
                from_col: 0,
                to_row: None,
                to_col: None,
            }
        }
    };

    if let Some([u0, v0, uw, vh]) = drawing.group_sub_rect {
        let gx = res.x + f64::from(u0) * res.w;
        let gy = res.y + f64::from(v0) * res.h;
        let gw = (f64::from(uw) * res.w).max(0.0);
        let gh = (f64::from(vh) * res.h).max(0.0);
        res.x = gx;
        res.y = gy;
        res.w = gw;
        res.h = gh;
        if is_connector {
            if gw < 0.5 && gh < 0.5 {
                res.hidden = true;
            }
        } else if gw < 0.5 || gh < 0.5 {
            res.hidden = true;
        }
    }

    res
}

/// Serializes all drawings on `store` as JSON matching `@rspreadsheet/core`'s `SheetDrawingItem[]`.
pub(crate) fn serialize_sheet_drawings_json(
    wb: &Workbook,
    store: &SheetStore,
    sp: &ViewportSpatialIndex,
) -> String {
    if store.drawings.is_empty() {
        return "[]".to_string();
    }
    let mut out = String::with_capacity(store.drawings.len() * 192 + 4);
    out.push('[');
    for (i, d) in store.drawings.iter().enumerate() {
        if i > 0 {
            out.push(',');
        }
        let rect = resolve_drawing_rect(d, store, sp);
        let kind_str = match &d.kind {
            DrawingKind::Picture { .. } => "picture",
            DrawingKind::Shape { .. } => "shape",
            DrawingKind::Connector { .. } => "connector",
            DrawingKind::Placeholder { .. } => "placeholder",
        };
        let _ = write!(
            out,
            "{{\"id\":{},\"zOrder\":{},\"kind\":\"{kind_str}\",\"xPx\":",
            d.id, d.z_order
        );
        push_json_f64(&mut out, rect.x);
        out.push_str(",\"yPx\":");
        push_json_f64(&mut out, rect.y);
        out.push_str(",\"wPx\":");
        push_json_f64(&mut out, rect.w);
        out.push_str(",\"hPx\":");
        push_json_f64(&mut out, rect.h);
        let _ = write!(
            out,
            ",\"hidden\":{},\"fromRow\":{},\"fromCol\":{}",
            rect.hidden, rect.from_row, rect.from_col
        );
        if let (Some(tr), Some(tc)) = (rect.to_row, rect.to_col) {
            let _ = write!(out, ",\"toRow\":{tr},\"toCol\":{tc}");
        }

        match &d.kind {
            DrawingKind::Picture {
                media_id,
                crop_ltrb,
                rot_deg,
                flip_h,
                flip_v,
                name,
                descr,
            } => {
                let mime = wb
                    .media
                    .get(*media_id)
                    .map_or("application/octet-stream", |a| a.mime.as_mime_str());
                let _ = write!(out, ",\"mediaId\":{},\"mime\":", media_id.0);
                push_json_str(&mut out, mime);
                if let Some([l, t, r, b]) = crop_ltrb {
                    out.push_str(",\"crop\":{\"left\":");
                    push_json_f64(&mut out, f64::from(*l));
                    out.push_str(",\"top\":");
                    push_json_f64(&mut out, f64::from(*t));
                    out.push_str(",\"right\":");
                    push_json_f64(&mut out, f64::from(*r));
                    out.push_str(",\"bottom\":");
                    push_json_f64(&mut out, f64::from(*b));
                    out.push('}');
                }
                out.push_str(",\"rotDeg\":");
                push_json_f64(&mut out, f64::from(*rot_deg));
                let _ = write!(out, ",\"flipH\":{flip_h},\"flipV\":{flip_v}");
                let label = if !descr.trim().is_empty() {
                    Some(descr.as_str())
                } else if !name.trim().is_empty() {
                    Some(name.as_str())
                } else {
                    None
                };
                if let Some(lbl) = label {
                    out.push_str(",\"label\":");
                    push_json_str(&mut out, lbl);
                }
            }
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
                rot_deg,
                flip_h,
                flip_v,
            } => {
                out.push_str(",\"rotDeg\":");
                push_json_f64(&mut out, f64::from(*rot_deg));
                let _ = write!(out, ",\"flipH\":{flip_h},\"flipV\":{flip_v}");
                out.push_str(",\"shape\":{\"prstGeom\":");
                push_json_str(&mut out, prst_geom);
                out.push_str(",\"text\":");
                push_json_str(&mut out, text);
                out.push_str(",\"fillCss\":");
                push_opt_css_argb(&mut out, *fill_argb);
                out.push_str(",\"strokeCss\":");
                push_opt_css_argb(&mut out, *stroke_argb);
                out.push_str(",\"strokeWidthPx\":");
                push_json_f64(&mut out, f64::from(*stroke_width_px));
                out.push_str(",\"fontCss\":");
                push_opt_css_argb(&mut out, *font_argb);
                out.push_str(",\"fontSizePt\":");
                push_json_f64(&mut out, f64::from(*font_size_pt));
                let _ = write!(
                    out,
                    ",\"bold\":{bold},\"hAlign\":\"{}\",\"vAlign\":\"{}\"}}",
                    h_align.as_str(),
                    v_align.as_str()
                );
            }
            DrawingKind::Connector {
                prst_geom,
                stroke_argb,
                stroke_width_px,
                rot_deg,
                flip_h,
                flip_v,
            } => {
                out.push_str(",\"rotDeg\":");
                push_json_f64(&mut out, f64::from(*rot_deg));
                let _ = write!(out, ",\"flipH\":{flip_h},\"flipV\":{flip_v}");
                out.push_str(",\"shape\":{\"prstGeom\":");
                push_json_str(&mut out, prst_geom);
                out.push_str(",\"text\":\"\",\"fillCss\":null,\"strokeCss\":");
                push_opt_css_argb(&mut out, *stroke_argb);
                out.push_str(",\"strokeWidthPx\":");
                push_json_f64(&mut out, f64::from(*stroke_width_px));
                out.push_str(",\"fontCss\":null,\"fontSizePt\":11,\"bold\":false,\"hAlign\":\"left\",\"vAlign\":\"top\"}");
            }
            DrawingKind::Placeholder { kind_label, title } => {
                out.push_str(",\"rotDeg\":0,\"flipH\":false,\"flipV\":false,\"label\":");
                let combined = match title.as_deref().map(str::trim).filter(|s| !s.is_empty()) {
                    Some(t) => format!("{kind_label}: {t}"),
                    None => kind_label.clone(),
                };
                push_json_str(&mut out, &combined);
                if d.chart.is_some() {
                    out.push_str(",\"chart\":true");
                }
            }
        }
        out.push('}');
    }
    out.push(']');
    out
}

/// Lazily inflates raw media bytes for `media_id` on demand.
pub(crate) fn load_media_bytes(wb: &Workbook, media_id: u32) -> Option<Vec<u8>> {
    let asset = wb.media.get(MediaId(media_id))?;
    inflate_media_asset(asset).ok()
}

#[cfg(test)]
mod tests {
    use super::*;
    use rspreadsheet_model::{
        AnchorPoint, AxisMetric, DrawingEditAs, DrawingHAlign, DrawingVAlign, SheetId,
    };

    fn connector_kind() -> DrawingKind {
        DrawingKind::Connector {
            prst_geom: "line".to_string(),
            stroke_argb: Some(0xFF00_0000),
            stroke_width_px: 1.5,
            rot_deg: 0.0,
            flip_h: false,
            flip_v: false,
        }
    }

    fn make_drawing(
        id: u32,
        anchor: DrawingAnchor,
        kind: DrawingKind,
        group_sub_rect: Option<[f32; 4]>,
    ) -> SheetDrawing {
        SheetDrawing {
            id,
            z_order: id,
            anchor,
            kind,
            hidden: false,
            group_sub_rect,
            source_part: None,
            source_anchor_index: None,
            initial_anchor_coords: None,
            edit: Default::default(),
            chart: None,
        }
    }

    #[test]
    fn viewer_connectors_preserve_pure_horizontal_vertical_and_grouped_lines() {
        let mut store = SheetStore::with_dimensions(SheetId(0), "Sheet1", 10, 10);
        let r0 = store.rows.id_at(0).expect("r0");
        let r2 = store.rows.id_at(2).expect("r2");
        let r5 = store.rows.id_at(5).expect("r5");
        let c0 = store.cols.id_at(0).expect("c0");
        let c3 = store.cols.id_at(3).expect("c3");
        // Hide row 5 to test `all_rows_hidden` collapse for TwoCell connectors.
        store.rows.set_metric(
            r5,
            AxisMetric {
                hidden: true,
                ..AxisMetric::default()
            },
        );
        let sp = ViewportSpatialIndex::from_sheet(&store);

        // 1. Pure-horizontal TwoCell connector (`h == 0`, `w > 0`) -> NOT hidden.
        let horiz_two = make_drawing(
            1,
            DrawingAnchor::TwoCell {
                from: AnchorPoint {
                    row: r0,
                    col: c0,
                    row_off_emu: 0,
                    col_off_emu: 0,
                },
                to: AnchorPoint {
                    row: r0,
                    col: c3,
                    row_off_emu: 0,
                    col_off_emu: 0,
                },
                edit_as: DrawingEditAs::TwoCell,
            },
            connector_kind(),
            None,
        );
        let r_h = resolve_drawing_rect(&horiz_two, &store, &sp);
        assert!(!r_h.hidden, "pure-horizontal TwoCell connector must be visible");
        assert!(r_h.w > 1.0 && r_h.h < 0.5);

        // 2. Pure-vertical TwoCell connector (`w == 0`, `h > 0`) -> NOT hidden.
        let vert_two = make_drawing(
            2,
            DrawingAnchor::TwoCell {
                from: AnchorPoint {
                    row: r0,
                    col: c0,
                    row_off_emu: 0,
                    col_off_emu: 0,
                },
                to: AnchorPoint {
                    row: r2,
                    col: c0,
                    row_off_emu: 0,
                    col_off_emu: 0,
                },
                edit_as: DrawingEditAs::TwoCell,
            },
            connector_kind(),
            None,
        );
        let r_v = resolve_drawing_rect(&vert_two, &store, &sp);
        assert!(!r_v.hidden, "pure-vertical TwoCell connector must be visible");
        assert!(r_v.w < 0.5 && r_v.h > 1.0);

        // 3. Flattened `<xdr:grpSp>` horizontal connector (`group_sub_rect` vh == 0.0) -> NOT hidden.
        let grp_horiz = make_drawing(
            3,
            DrawingAnchor::TwoCell {
                from: AnchorPoint {
                    row: r0,
                    col: c0,
                    row_off_emu: 0,
                    col_off_emu: 0,
                },
                to: AnchorPoint {
                    row: r2,
                    col: c3,
                    row_off_emu: 0,
                    col_off_emu: 0,
                },
                edit_as: DrawingEditAs::TwoCell,
            },
            connector_kind(),
            Some([0.0, 0.5, 1.0, 0.0]),
        );
        let r_grp = resolve_drawing_rect(&grp_horiz, &store, &sp);
        assert!(!r_grp.hidden, "flattened grouped horizontal connector must be visible");
        assert!(r_grp.w > 1.0 && r_grp.h < 0.5);

        // 4. OneCell & Absolute pure-horizontal/vertical connectors -> NOT hidden.
        let one_h = make_drawing(
            4,
            DrawingAnchor::OneCell {
                from: AnchorPoint {
                    row: r0,
                    col: c0,
                    row_off_emu: 0,
                    col_off_emu: 0,
                },
                ext_cx_emu: 952_500,
                ext_cy_emu: 0,
            },
            connector_kind(),
            None,
        );
        assert!(!resolve_drawing_rect(&one_h, &store, &sp).hidden);

        let abs_v = make_drawing(
            5,
            DrawingAnchor::Absolute {
                x_emu: 95_250,
                y_emu: 95_250,
                cx_emu: 0,
                cy_emu: 952_500,
            },
            connector_kind(),
            None,
        );
        assert!(!resolve_drawing_rect(&abs_v, &store, &sp).hidden);

        // 5. TwoCell connector on hidden row (`all_rows_hidden`) -> hidden.
        let hidden_row_conn = make_drawing(
            6,
            DrawingAnchor::TwoCell {
                from: AnchorPoint {
                    row: r5,
                    col: c0,
                    row_off_emu: 0,
                    col_off_emu: 0,
                },
                to: AnchorPoint {
                    row: r5,
                    col: c3,
                    row_off_emu: 0,
                    col_off_emu: 0,
                },
                edit_as: DrawingEditAs::TwoCell,
            },
            connector_kind(),
            None,
        );
        assert!(resolve_drawing_rect(&hidden_row_conn, &store, &sp).hidden);

        // 6. Degenerate 0x0 connector -> hidden.
        let zero_conn = make_drawing(
            7,
            DrawingAnchor::Absolute {
                x_emu: 0,
                y_emu: 0,
                cx_emu: 0,
                cy_emu: 0,
            },
            connector_kind(),
            None,
        );
        assert!(resolve_drawing_rect(&zero_conn, &store, &sp).hidden);

        // 7. Zero-height non-connector Shape -> still hidden.
        let zero_h_shape = make_drawing(
            8,
            DrawingAnchor::OneCell {
                from: AnchorPoint {
                    row: r0,
                    col: c0,
                    row_off_emu: 0,
                    col_off_emu: 0,
                },
                ext_cx_emu: 952_500,
                ext_cy_emu: 0,
            },
            DrawingKind::Shape {
                prst_geom: "rect".to_string(),
                text: String::new(),
                fill_argb: None,
                stroke_argb: None,
                stroke_width_px: 1.0,
                font_argb: None,
                font_size_pt: 11.0,
                bold: false,
                h_align: DrawingHAlign::Left,
                v_align: DrawingVAlign::Top,
                rot_deg: 0.0,
                flip_h: false,
                flip_v: false,
            },
            None,
        );
        assert!(resolve_drawing_rect(&zero_h_shape, &store, &sp).hidden);
    }
}
