//! Pure-safe JSON style and border parsing helpers for `rspreadsheet-ffi`.

use rspreadsheet::{
    BorderArea, BorderEdge, BorderStyle, HorizontalAlign, LocaleId, SpreadsheetError, StylePatch,
    UnderlineStyle, VerticalAlign, parse_hex_color,
};
use serde::Deserialize;

/// JSON schema accepted by `rs_workbook_set_range_style_json`.
#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct StylePatchJson {
    #[serde(default)]
    pub font_family: Option<String>,
    #[serde(default)]
    pub font_size_pt: Option<f32>,
    #[serde(default)]
    pub bold: Option<bool>,
    #[serde(default)]
    pub italic: Option<bool>,
    #[serde(default)]
    pub underline: Option<bool>,
    #[serde(default)]
    pub strike: Option<bool>,
    #[serde(default)]
    pub fg_color: Option<String>,
    #[serde(default)]
    pub bg_color: Option<String>,
    #[serde(default)]
    pub h_align: Option<String>,
    #[serde(default)]
    pub v_align: Option<String>,
    #[serde(default)]
    pub wrap_text: Option<bool>,
    #[serde(default)]
    pub indent: Option<u8>,
    #[serde(default)]
    pub number_format: Option<String>,
    #[serde(default)]
    pub number_format_preset: Option<String>,
    #[serde(default)]
    pub checkbox: Option<bool>,
}

pub(crate) fn parse_style_patch_json(
    raw: &str,
    locale: LocaleId,
) -> Result<StylePatch, String> {
    let parsed: StylePatchJson =
        serde_json::from_str(raw).map_err(|err| format!("invalid style JSON: {err}"))?;
    let mut patch = StylePatch::new();

    if let Some(font) = parsed.font_family {
        patch = patch.with_font_family(font);
    }
    if let Some(size) = parsed.font_size_pt {
        patch = patch.with_font_size(size);
    }
    if let Some(bold) = parsed.bold {
        patch = patch.with_bold(bold);
    }
    if let Some(italic) = parsed.italic {
        patch = patch.with_italic(italic);
    }
    if let Some(underline) = parsed.underline {
        patch = patch.with_underline(if underline {
            UnderlineStyle::Single
        } else {
            UnderlineStyle::None
        });
    }
    if let Some(strike) = parsed.strike {
        patch = patch.with_strike(strike);
    }
    if let Some(fg) = parsed.fg_color {
        patch = patch
            .with_fg_hex(&fg)
            .map_err(|err: SpreadsheetError| err.to_string())?;
    }
    if let Some(bg) = parsed.bg_color {
        patch = patch
            .with_bg_hex(&bg)
            .map_err(|err: SpreadsheetError| err.to_string())?;
    }
    if let Some(ha) = parsed.h_align {
        let align = match ha.trim().to_ascii_lowercase().as_str() {
            "general" | "" => HorizontalAlign::General,
            "left" => HorizontalAlign::Left,
            "center" => HorizontalAlign::Center,
            "right" => HorizontalAlign::Right,
            "justify" => HorizontalAlign::Justify,
            "fill" => HorizontalAlign::Fill,
            other => return Err(format!("invalid hAlign value {other:?}")),
        };
        patch = patch.with_h_align(align);
    }
    if let Some(va) = parsed.v_align {
        let align = match va.trim().to_ascii_lowercase().as_str() {
            "top" => VerticalAlign::Top,
            "middle" | "center" => VerticalAlign::Middle,
            "bottom" => VerticalAlign::Bottom,
            "justify" => VerticalAlign::Justify,
            other => return Err(format!("invalid vAlign value {other:?}")),
        };
        patch = patch.with_v_align(align);
    }
    if let Some(wrap) = parsed.wrap_text {
        patch = patch.with_wrap_text(wrap);
    }
    if let Some(indent) = parsed.indent {
        patch = patch.with_indent(indent);
    }
    if let Some(preset) = parsed.number_format_preset {
        patch = patch.with_number_format_preset(&preset, locale);
    }
    if let Some(code) = parsed.number_format {
        patch = patch.with_number_format(code);
    }
    if let Some(checkbox) = parsed.checkbox {
        patch = patch.with_checkbox(checkbox);
    }

    Ok(patch)
}

pub(crate) fn parse_border_area(raw: &str) -> Result<BorderArea, String> {
    BorderArea::parse_name(raw).ok_or_else(|| format!("invalid border area {raw:?}"))
}

pub(crate) fn parse_border_edge(
    style_name: &str,
    color_hex: Option<&str>,
) -> Result<BorderEdge, String> {
    let style = match style_name.trim().to_ascii_lowercase().as_str() {
        "" | "none" => BorderStyle::None,
        "thin" => BorderStyle::Thin,
        "medium" => BorderStyle::Medium,
        "thick" => BorderStyle::Thick,
        "dashed" => BorderStyle::Dashed,
        "dotted" => BorderStyle::Dotted,
        "double" => BorderStyle::Double,
        "hair" => BorderStyle::Hair,
        other => return Err(format!("invalid border style {other:?}")),
    };
    let color_argb = match color_hex.map(str::trim).filter(|s| !s.is_empty()) {
        Some(hex) => Some(parse_hex_color(hex).map_err(|err| err.to_string())?),
        None => None,
    };
    Ok(BorderEdge::new(style, color_argb))
}
