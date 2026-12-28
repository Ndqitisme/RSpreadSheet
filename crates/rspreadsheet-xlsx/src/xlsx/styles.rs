//! OpenXML `xl/styles.xml` and `xl/theme/theme1.xml` reader & writer.
//!
//! Covers:
//! - Office Theme 12-slot color palette (`lt1`, `dk1`, `lt2`, `dk2`, `accent1..6`, `hlink`, `folHlink`)
//!   with exact ECMA-376 HSL `tint` luminance modulation.
//! - Legacy 64-entry Excel `indexedColors` palette + custom `<indexedColors><rgbColor/></indexedColors>`.
//! - `<numFmts>`, `<fonts>`, `<fills>` (preserving Excel's mandatory `none` at 0 and `gray125` at 1),
//!   `<borders>` (all 13 `BorderStyle`s + ARGB colors), `<cellXfs>` (alignments, wrap, indent), and
//!   `<dxfs>` (differential styles for conditional formatting).

use std::collections::HashMap;
use std::io::BufRead;

use quick_xml::Reader;
use quick_xml::events::{BytesDecl, BytesEnd, BytesStart, Event};
use quick_xml::writer::Writer;
use rspreadsheet_locale::builtin_num_fmt_code;
use rspreadsheet_model::{
    BorderEdge, BorderStyle, CellBorders, CellProtection, CellStyle, DxfStyle, HorizontalAlign,
    RichTextRun, StyleId, StyleTable, UnderlineStyle, VerticalAlign,
};

use crate::IoError;
use crate::xlsx::xml_util::{
    attr_local, parse_toggle_tag_bool, parse_xml_bool, skip_element,
};

/// Default Office theme 12-color palette (`0xAARRGGBB`) ordered by OpenXML `theme="0..11"` index:
/// `0 = lt1 (window)`, `1 = dk1 (windowText)`, `2 = lt2`, `3 = dk2`, `4..9 = accent1..6`,
/// `10 = hlink`, `11 = folHlink`.
pub const DEFAULT_OFFICE_THEME_COLORS: [u32; 12] = [
    0xFFFF_FFFF, // 0: lt1 (White)
    0xFF00_0000, // 1: dk1 (Black)
    0xFFE7_E6E6, // 2: lt2
    0xFF44_546A, // 3: dk2
    0xFF44_72C4, // 4: accent1
    0xFFED_7D31, // 5: accent2
    0xFFA5_A5A5, // 6: accent3
    0xFFFF_C000, // 7: accent4
    0xFF5B_9BD5, // 8: accent5
    0xFF70_AD47, // 9: accent6
    0xFF05_63C1, // 10: hlink
    0xFF95_4F72, // 11: folHlink
];

/// Standard ECMA-376 Part 1 §18.8.27 64-entry indexed color table (`0xAARRGGBB`).
pub const STANDARD_INDEXED_COLORS: [u32; 64] = [
    0xFF00_0000, 0xFFFF_FFFF, 0xFFFF_0000, 0xFF00_FF00, 0xFF00_00FF, 0xFFFF_FF00, 0xFFFF_00FF,
    0xFF00_FFFF, 0xFF00_0000, 0xFFFF_FFFF, 0xFFFF_0000, 0xFF00_FF00, 0xFF00_00FF, 0xFFFF_FF00,
    0xFFFF_00FF, 0xFF00_FFFF, 0xFF80_0000, 0xFF00_8000, 0xFF00_0080, 0xFF80_8000, 0xFF80_0080,
    0xFF00_8080, 0xFFC0_C0C0, 0xFF80_8080, 0xFF99_99FF, 0xFF99_3366, 0xFFFF_FFCC, 0xFFCC_FFFF,
    0xFF66_0066, 0xFFFF_8080, 0xFF00_66CC, 0xFFCC_CCFF, 0xFF00_0080, 0xFFFF_00FF, 0xFFFF_FF00,
    0xFF00_FFFF, 0xFF80_0080, 0xFF80_0000, 0xFF00_8080, 0xFF00_00FF, 0xFF00_CCFF, 0xFFCC_FFFF,
    0xFFCC_FFCC, 0xFFFF_FF99, 0xFF99_CCFF, 0xFFFF_99CC, 0xFFCC_99FF, 0xFFFF_CC99, 0xFF33_66FF,
    0xFF33_CCCC, 0xFF99_CC00, 0xFFFF_CC00, 0xFFFF_9900, 0xFFFF_6600, 0xFF66_6699, 0xFF96_9696,
    0xFF00_3366, 0xFF33_9966, 0xFF00_3300, 0xFF33_3300, 0xFF99_3300, 0xFF99_3366, 0xFF33_3399,
    0xFF33_3333,
];

/// Palette context combining theme colors and custom indexed colors for resolving `<color .../>`.
#[derive(Clone, Debug)]
pub struct ColorPalette {
    pub theme: [u32; 12],
    pub custom_indexed: Vec<u32>,
}

impl Default for ColorPalette {
    fn default() -> Self {
        Self {
            theme: DEFAULT_OFFICE_THEME_COLORS,
            custom_indexed: Vec::new(),
        }
    }
}

impl ColorPalette {
    /// Parses `xl/theme/theme1.xml` (`<a:clrScheme>`) into the 12 OpenXML theme color slots.
    ///
    /// Note ECMA-376 SpreadsheetML convention: in `clrScheme` XML the children appear as
    /// `dk1`, `lt1`, `dk2`, `lt2`, `accent1..6`, `hlink`, `folHlink`, whereas SpreadsheetML
    /// `theme="0"` maps to `lt1`, `theme="1"` to `dk1`, `theme="2"` to `lt2`, `theme="3"` to `dk2`!
    pub fn from_theme_xml(bytes: &[u8]) -> Self {
        let mut pal = Self::default();
        let mut reader = Reader::from_reader(bytes);
        reader.config_mut().trim_text(true);

        let mut buf = Vec::new();
        let mut in_clr_scheme = false;
        let mut cur_slot: Option<usize> = None;

        loop {
            buf.clear();
            let Ok(ev) = reader.read_event_into(&mut buf) else {
                break;
            };
            match ev {
                Event::Start(e) => {
                    let local = e.local_name();
                    let name = local.as_ref();
                    if name == "clrScheme" {
                        in_clr_scheme = true;
                    } else if in_clr_scheme {
                        if let Some(slot) = map_theme_slot_name(name) {
                            cur_slot = Some(slot);
                        } else if let Some(slot) = cur_slot {
                            if let Some(argb) = extract_drawingml_color(&e) {
                                pal.theme[slot] = argb;
                            }
                        }
                    }
                }
                Event::Empty(e) if in_clr_scheme => {
                    if let Some(slot) = cur_slot {
                        if let Some(argb) = extract_drawingml_color(&e) {
                            pal.theme[slot] = argb;
                        }
                    }
                }
                Event::End(e) => {
                    let local = e.local_name();
                    let name = local.as_ref();
                    if name == "clrScheme" {
                        break;
                    } else if map_theme_slot_name(name).is_some() {
                        cur_slot = None;
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
        pal
    }

    /// Resolves an OpenXML `<color .../>` tag inside a `<font>` / `<rPr>` element.
    ///
    /// Excel writes `<color theme="1"/>` (no tint, `dk1` / windowText) for cells with Automatic
    /// Font Color. Mapping untinted `theme="1"` to `None` preserves automatic font semantics for
    /// AutoFilter (`hasAutoFont` / Filter by Automatic Font Color) and light/dark UI rendering,
    /// while explicit `<color rgb="FF000000"/>` and tinted `theme="1"` colors remain explicit ARGB.
    pub fn resolve_font_color_tag(&self, e: &BytesStart<'_>) -> Result<Option<u32>, IoError> {
        let tint = attr_local(e, "tint")?
            .and_then(|s| s.trim().parse::<f64>().ok())
            .unwrap_or(0.0);

        if attr_local(e, "rgb")?.is_none() {
            if let Some(theme_str) = attr_local(e, "theme")? {
                if theme_str.trim().parse::<usize>() == Ok(1) && tint == 0.0 {
                    return Ok(None);
                }
            }
        }

        self.resolve_color_tag(e)
    }

    /// Resolves an OpenXML `<color rgb="..." theme="..." indexed="..." tint="..." auto="..."/>` tag.
    pub fn resolve_color_tag(&self, e: &BytesStart<'_>) -> Result<Option<u32>, IoError> {
        let tint = attr_local(e, "tint")?
            .and_then(|s| s.trim().parse::<f64>().ok())
            .unwrap_or(0.0);

        if let Some(rgb_str) = attr_local(e, "rgb")? {
            if let Some(base) = parse_hex_argb(&rgb_str) {
                return Ok(Some(if tint != 0.0 {
                    apply_openxml_tint(base, tint)
                } else {
                    base
                }));
            }
        }

        if let Some(theme_str) = attr_local(e, "theme")? {
            if let Ok(idx) = theme_str.trim().parse::<usize>() {
                let base = self.theme.get(idx).copied().unwrap_or(0xFF00_0000);
                return Ok(Some(if tint != 0.0 {
                    apply_openxml_tint(base, tint)
                } else {
                    base
                }));
            }
        }

        if let Some(idx_str) = attr_local(e, "indexed")? {
            if let Ok(idx) = idx_str.trim().parse::<usize>() {
                if idx == 64 {
                    // System foreground (auto ink -> leave None or Black depending on caller; None lets theme decide)
                    return Ok(None);
                }
                if idx == 65 {
                    // System background
                    return Ok(None);
                }
                if let Some(&custom) = self.custom_indexed.get(idx) {
                    return Ok(Some(custom));
                }
                if let Some(&std_col) = STANDARD_INDEXED_COLORS.get(idx) {
                    return Ok(Some(std_col));
                }
            }
        }

        Ok(None)
    }
}

fn map_theme_slot_name(name: &str) -> Option<usize> {
    match name {
        "lt1" => Some(0),
        "dk1" => Some(1),
        "lt2" => Some(2),
        "dk2" => Some(3),
        "accent1" => Some(4),
        "accent2" => Some(5),
        "accent3" => Some(6),
        "accent4" => Some(7),
        "accent5" => Some(8),
        "accent6" => Some(9),
        "hlink" => Some(10),
        "folHlink" => Some(11),
        _ => None,
    }
}

fn extract_drawingml_color(e: &BytesStart<'_>) -> Option<u32> {
    match e.local_name().as_ref() {
        "srgbClr" => attr_local(e, "val").ok().flatten().and_then(|v| parse_hex_argb(&v)),
        "sysClr" => attr_local(e, "lastClr")
            .ok()
            .flatten()
            .and_then(|v| parse_hex_argb(&v))
            .or_else(|| {
                let val = attr_local(e, "val").ok().flatten()?;
                if val.eq_ignore_ascii_case("window") {
                    Some(0xFFFF_FFFF)
                } else {
                    Some(0xFF00_0000)
                }
            }),
        _ => None,
    }
}

pub fn parse_hex_argb(hex: &str) -> Option<u32> {
    let clean = hex.trim().trim_start_matches('#');
    if !clean.bytes().all(|b| b.is_ascii_hexdigit()) {
        return None;
    }
    match clean.len() {
        6 => {
            let rgb = u32::from_str_radix(clean, 16).ok()?;
            Some(0xFF00_0000 | rgb)
        }
        8 => u32::from_str_radix(clean, 16).ok(),
        _ => None,
    }
}

/// Applies ECMA-376 Part 1 §18.8.19 HSL luminance tint (`-1.0 ..= 1.0`) to an `0xAARRGGBB` color.
pub fn apply_openxml_tint(argb: u32, tint: f64) -> u32 {
    if !tint.is_finite() || tint == 0.0 {
        return argb;
    }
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

    let t = tint.clamp(-1.0, 1.0);
    l = if t < 0.0 {
        l * (1.0 + t)
    } else {
        l * (1.0 - t) + t
    };
    l = l.clamp(0.0, 1.0);

    let (nr, ng, nb) = if s == 0.0 {
        (l, l, l)
    } else {
        let q = if l < 0.5 {
            l * (1.0 + s)
        } else {
            l + s - l * s
        };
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

#[derive(Clone, Debug, Default)]
struct ParsedFont {
    family: Option<String>,
    size_pt: Option<f32>,
    bold: bool,
    italic: bool,
    underline: UnderlineStyle,
    strike: bool,
    color_argb: Option<u32>,
}

/// Parsed `styles.xml` result mapping `cellXfs` indices to interned [`StyleId`]s and `<dxfs>` to [`DxfStyle`]s.
pub struct ParsedStylesheet {
    pub xf_to_style_id: Vec<StyleId>,
    pub dxfs: Vec<DxfStyle>,
    pub palette: ColorPalette,
}

impl Default for ParsedStylesheet {
    fn default() -> Self {
        Self {
            xf_to_style_id: vec![StyleId::DEFAULT],
            dxfs: Vec::new(),
            palette: ColorPalette::default(),
        }
    }
}

/// Parses `xl/styles.xml` and interns all resulting [`CellStyle`]s into `style_table`.
pub fn parse_styles_xml(
    bytes: &[u8],
    mut palette: ColorPalette,
    style_table: &mut StyleTable,
) -> Result<ParsedStylesheet, IoError> {
    // First quick pass for custom `<indexedColors><rgbColor rgb="..."/></indexedColors>` if present,
    // because `<colors>` sits near the bottom of `styles.xml` after `<fonts>`/`<fills>`/`<borders>`!
    palette.custom_indexed = scan_custom_indexed_colors(bytes)?;

    let mut reader = Reader::from_reader(bytes);
    reader.config_mut().trim_text(true);

    let mut num_fmts: HashMap<u16, String> = HashMap::new();
    let mut fonts: Vec<ParsedFont> = Vec::new();
    let mut fills: Vec<Option<u32>> = Vec::new();
    let mut borders: Vec<CellBorders> = Vec::new();
    let mut cell_style_xfs_prots: Vec<CellProtection> = Vec::new();
    let mut xf_to_style_id: Vec<StyleId> = Vec::new();
    let mut dxfs: Vec<DxfStyle> = Vec::new();

    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "numFmts" => parse_num_fmts_section(&mut reader, &mut num_fmts)?,
                "fonts" => parse_fonts_section(&mut reader, &palette, &mut fonts)?,
                "fills" => parse_fills_section(&mut reader, &palette, &mut fills)?,
                "borders" => parse_borders_section(&mut reader, &palette, &mut borders)?,
                "cellStyleXfs" => {
                    parse_cell_style_xfs_section(&mut reader, &mut cell_style_xfs_prots)?
                }
                "cellXfs" => parse_cell_xfs_section(
                    &mut reader,
                    &num_fmts,
                    &fonts,
                    &fills,
                    &borders,
                    &cell_style_xfs_prots,
                    style_table,
                    &mut xf_to_style_id,
                )?,
                "dxfs" => parse_dxfs_section(&mut reader, &palette, &mut dxfs)?,
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }

    if xf_to_style_id.is_empty() {
        xf_to_style_id.push(StyleId::DEFAULT);
    }

    Ok(ParsedStylesheet {
        xf_to_style_id,
        dxfs,
        palette,
    })
}

fn scan_custom_indexed_colors(bytes: &[u8]) -> Result<Vec<u32>, IoError> {
    let mut reader = Reader::from_reader(bytes);
    reader.config_mut().trim_text(true);
    let mut out = Vec::new();
    let mut in_indexed = false;
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                if e.local_name().as_ref() == "indexedColors" {
                    in_indexed = true;
                } else if in_indexed && e.local_name().as_ref() == "rgbColor" {
                    if let Some(rgb) = attr_local(&e, "rgb")?.and_then(|s| parse_hex_argb(&s)) {
                        out.push(rgb);
                    }
                }
            }
            Event::Empty(e) if in_indexed && e.local_name().as_ref() == "rgbColor" => {
                if let Some(rgb) = attr_local(&e, "rgb")?.and_then(|s| parse_hex_argb(&s)) {
                    out.push(rgb);
                }
            }
            Event::End(e) if e.local_name().as_ref() == "indexedColors" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(out)
}

fn parse_num_fmts_section(
    reader: &mut Reader<&[u8]>,
    num_fmts: &mut HashMap<u16, String>,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "numFmt" => {
                if let (Some(id_s), Some(code)) =
                    (attr_local(&e, "numFmtId")?, attr_local(&e, "formatCode")?)
                {
                    if let Ok(id) = id_s.trim().parse::<u16>() {
                        num_fmts.insert(id, code);
                    }
                }
                skip_element(reader, &e)?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "numFmt" => {
                if let (Some(id_s), Some(code)) =
                    (attr_local(&e, "numFmtId")?, attr_local(&e, "formatCode")?)
                {
                    if let Ok(id) = id_s.trim().parse::<u16>() {
                        num_fmts.insert(id, code);
                    }
                }
            }
            Event::End(e) if e.local_name().as_ref() == "numFmts" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn parse_fonts_section(
    reader: &mut Reader<&[u8]>,
    palette: &ColorPalette,
    fonts: &mut Vec<ParsedFont>,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "font" => {
                fonts.push(parse_single_font(reader, palette, "font")?);
            }
            Event::Empty(e) if e.local_name().as_ref() == "font" => {
                fonts.push(ParsedFont::default());
            }
            Event::End(e) if e.local_name().as_ref() == "fonts" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn parse_single_font<R: BufRead>(
    reader: &mut Reader<R>,
    palette: &ColorPalette,
    end_tag: &str,
) -> Result<ParsedFont, IoError> {
    let mut f = ParsedFont::default();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                apply_font_prop_tag(&e, palette, &mut f)?;
                skip_element(reader, &e)?;
            }
            Event::Empty(e) => {
                apply_font_prop_tag(&e, palette, &mut f)?;
            }
            Event::End(e) if e.local_name().as_ref() == end_tag => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(f)
}

/// Shared property parser for `<font>` in `styles.xml` AND `<rPr>` in Rich Text runs (`sharedStrings.xml` / `inlineStr`).
///
/// Per ReoGrid `NOTICE.md` (2026-12-22), missing `<sz>` leaves `size_pt: None` cleanly without error!
pub(crate) fn parse_rich_run_props<R: BufRead>(
    reader: &mut Reader<R>,
    palette: &ColorPalette,
    run: &mut RichTextRun,
) -> Result<(), IoError> {
    let parsed = parse_single_font(reader, palette, "rPr")?;
    run.font_family = parsed.family;
    run.font_size_pt = parsed.size_pt;
    run.bold = parsed.bold;
    run.italic = parsed.italic;
    run.underline = parsed.underline;
    run.strike = parsed.strike;
    run.fg_argb = parsed.color_argb;
    Ok(())
}

fn apply_font_prop_tag(
    e: &BytesStart<'_>,
    palette: &ColorPalette,
    f: &mut ParsedFont,
) -> Result<(), IoError> {
    match e.local_name().as_ref() {
        "name" | "rFont" => {
            if let Some(val) = attr_local(e, "val")? {
                if !val.is_empty() {
                    f.family = Some(val);
                }
            }
        }
        "sz" => {
            if let Some(val) = attr_local(e, "val")? {
                if let Ok(sz) = val.trim().parse::<f32>() {
                    if sz.is_finite() && sz > 0.0 {
                        f.size_pt = Some(sz);
                    }
                }
            }
        }
        "b" => f.bold = parse_toggle_tag_bool(e)?,
        "i" => f.italic = parse_toggle_tag_bool(e)?,
        "strike" => f.strike = parse_toggle_tag_bool(e)?,
        "u" => {
            f.underline = match attr_local(e, "val")?.as_deref() {
                None | Some("single") => UnderlineStyle::Single,
                Some("double") => UnderlineStyle::Double,
                Some("singleAccounting") => UnderlineStyle::SingleAccounting,
                Some("doubleAccounting") => UnderlineStyle::DoubleAccounting,
                Some("none") => UnderlineStyle::None,
                Some(_) => UnderlineStyle::Single,
            };
        }
        "color" => {
            f.color_argb = palette.resolve_font_color_tag(e)?;
        }
        _ => {}
    }
    Ok(())
}

fn parse_fills_section(
    reader: &mut Reader<&[u8]>,
    palette: &ColorPalette,
    fills: &mut Vec<Option<u32>>,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "fill" => {
                fills.push(parse_single_fill(reader, palette)?);
            }
            Event::Empty(e) if e.local_name().as_ref() == "fill" => {
                fills.push(None);
            }
            Event::End(e) if e.local_name().as_ref() == "fills" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn parse_single_fill(
    reader: &mut Reader<&[u8]>,
    palette: &ColorPalette,
) -> Result<Option<u32>, IoError> {
    let mut pattern_type: Option<String> = None;
    let mut fg: Option<u32> = None;
    let mut bg: Option<u32> = None;
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "patternFill" => {
                    pattern_type = attr_local(&e, "patternType")?;
                }
                "fgColor" => {
                    fg = palette.resolve_color_tag(&e)?;
                    skip_element(reader, &e)?;
                }
                "bgColor" => {
                    bg = palette.resolve_color_tag(&e)?;
                    skip_element(reader, &e)?;
                }
                _ => {}
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "patternFill" => {
                    pattern_type = attr_local(&e, "patternType")?;
                }
                "fgColor" => {
                    fg = palette.resolve_color_tag(&e)?;
                }
                "bgColor" => {
                    bg = palette.resolve_color_tag(&e)?;
                }
                _ => {}
            },
            Event::End(e) if e.local_name().as_ref() == "fill" => break,
            Event::Eof => break,
            _ => {}
        }
    }

    match pattern_type.as_deref() {
        None | Some("none") | Some("gray125") => Ok(None),
        Some("solid") => Ok(fg.or(bg)),
        Some(_) => Ok(fg.or(bg)),
    }
}

/// Parses `<fill>` inside a differential `<dxf>` record (Conditional Formatting / Color Filter).
///
/// In OpenXML `<dxfs>`:
/// - Conditional Formatting solid fills omit `patternType` and place the fill color in `<bgColor>`.
/// - Excel `<colorFilter>` (and openpyxl/LibreOffice CF) specify `patternType="solid"` with the
///   color in `<fgColor>` and white (`FFFFFFFF`) or `indexed="65"` in `<bgColor>`.
/// - Excel `<colorFilter>` Automatic Font Color specifies `patternType="solid"` with
///   `<fgColor auto="1"/>`, and No Fill specifies `patternType="none"`.
fn parse_single_dxf_fill(
    reader: &mut Reader<&[u8]>,
    palette: &ColorPalette,
) -> Result<Option<u32>, IoError> {
    let mut pattern_type: Option<String> = None;
    let mut fg: Option<u32> = None;
    let mut fg_auto = false;
    let mut bg: Option<u32> = None;
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "patternFill" => {
                    pattern_type = attr_local(&e, "patternType")?;
                }
                "fgColor" => {
                    fg_auto = attr_local(&e, "auto")?
                        .as_deref()
                        .is_some_and(parse_xml_bool);
                    fg = palette.resolve_color_tag(&e)?;
                    skip_element(reader, &e)?;
                }
                "bgColor" => {
                    bg = palette.resolve_color_tag(&e)?;
                    skip_element(reader, &e)?;
                }
                _ => {}
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "patternFill" => {
                    pattern_type = attr_local(&e, "patternType")?;
                }
                "fgColor" => {
                    fg_auto = attr_local(&e, "auto")?
                        .as_deref()
                        .is_some_and(parse_xml_bool);
                    fg = palette.resolve_color_tag(&e)?;
                }
                "bgColor" => {
                    bg = palette.resolve_color_tag(&e)?;
                }
                _ => {}
            },
            Event::End(e) if e.local_name().as_ref() == "fill" => break,
            Event::Eof => break,
            _ => {}
        }
    }

    match pattern_type.as_deref() {
        Some("none") | Some("gray125") => Ok(None),
        None => Ok(bg.or(fg)),
        Some(_) => Ok(if fg_auto { None } else { fg.or(bg) }),
    }
}

fn parse_borders_section(
    reader: &mut Reader<&[u8]>,
    palette: &ColorPalette,
    borders: &mut Vec<CellBorders>,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "border" => {
                borders.push(parse_single_border(reader, palette)?);
            }
            Event::Empty(e) if e.local_name().as_ref() == "border" => {
                borders.push(CellBorders::default());
            }
            Event::End(e) if e.local_name().as_ref() == "borders" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn parse_single_border(
    reader: &mut Reader<&[u8]>,
    palette: &ColorPalette,
) -> Result<CellBorders, IoError> {
    let mut cb = CellBorders::default();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "left" | "start" => cb.left = parse_border_edge(reader, &e, palette)?,
                "right" | "end" => cb.right = parse_border_edge(reader, &e, palette)?,
                "top" => cb.top = parse_border_edge(reader, &e, palette)?,
                "bottom" => cb.bottom = parse_border_edge(reader, &e, palette)?,
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "left" | "start" => cb.left = parse_empty_border_edge(&e)?,
                "right" | "end" => cb.right = parse_empty_border_edge(&e)?,
                "top" => cb.top = parse_empty_border_edge(&e)?,
                "bottom" => cb.bottom = parse_empty_border_edge(&e)?,
                _ => {}
            },
            Event::End(e) if e.local_name().as_ref() == "border" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(cb)
}

fn parse_empty_border_edge(e: &BytesStart<'_>) -> Result<BorderEdge, IoError> {
    let style = attr_local(e, "style")?
        .as_deref()
        .map(parse_border_style)
        .unwrap_or(BorderStyle::None);
    Ok(BorderEdge {
        style,
        color_argb: None,
    })
}

fn parse_border_edge(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    palette: &ColorPalette,
) -> Result<BorderEdge, IoError> {
    let style = attr_local(start, "style")?
        .as_deref()
        .map(parse_border_style)
        .unwrap_or(BorderStyle::None);
    let mut color_argb = None;
    let end_name = start.name();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "color" => {
                color_argb = palette.resolve_color_tag(&e)?;
                skip_element(reader, &e)?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "color" => {
                color_argb = palette.resolve_color_tag(&e)?;
            }
            Event::End(e) if e.name() == end_name => break,
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(BorderEdge { style, color_argb })
}

pub fn parse_border_style(s: &str) -> BorderStyle {
    match s {
        "none" | "" => BorderStyle::None,
        "thin" => BorderStyle::Thin,
        "medium" => BorderStyle::Medium,
        "thick" => BorderStyle::Thick,
        "dashed" => BorderStyle::Dashed,
        "dotted" => BorderStyle::Dotted,
        "double" => BorderStyle::Double,
        "hair" => BorderStyle::Hair,
        "mediumDashed" => BorderStyle::MediumDashed,
        "dashDot" => BorderStyle::DashDot,
        "mediumDashDot" => BorderStyle::MediumDashDot,
        "dashDotDot" => BorderStyle::DashDotDot,
        "mediumDashDotDot" => BorderStyle::MediumDashDotDot,
        "slantDashDot" => BorderStyle::SlantDashDot,
        _ => BorderStyle::Thin,
    }
}

pub fn format_border_style(style: BorderStyle) -> &'static str {
    match style {
        BorderStyle::None => "none",
        BorderStyle::Thin => "thin",
        BorderStyle::Medium => "medium",
        BorderStyle::Thick => "thick",
        BorderStyle::Dashed => "dashed",
        BorderStyle::Dotted => "dotted",
        BorderStyle::Double => "double",
        BorderStyle::Hair => "hair",
        BorderStyle::MediumDashed => "mediumDashed",
        BorderStyle::DashDot => "dashDot",
        BorderStyle::MediumDashDot => "mediumDashDot",
        BorderStyle::DashDotDot => "dashDotDot",
        BorderStyle::MediumDashDotDot => "mediumDashDotDot",
        BorderStyle::SlantDashDot => "slantDashDot",
    }
}

fn parse_cell_style_xfs_section(
    reader: &mut Reader<&[u8]>,
    prots: &mut Vec<CellProtection>,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "xf" => {
                let mut prot = CellProtection::default();
                let mut inner = Vec::new();
                loop {
                    inner.clear();
                    match reader
                        .read_event_into(&mut inner)
                        .map_err(|err| IoError::Xml(err.to_string()))?
                    {
                        Event::Start(p) if p.local_name().as_ref() == "protection" => {
                            prot = parse_protection_attrs(&p)?;
                            skip_element(reader, &p)?;
                        }
                        Event::Empty(p) if p.local_name().as_ref() == "protection" => {
                            prot = parse_protection_attrs(&p)?;
                        }
                        Event::End(end) if end.local_name().as_ref() == "xf" => break,
                        Event::Eof => break,
                        _ => {}
                    }
                }
                prots.push(prot);
            }
            Event::Empty(e) if e.local_name().as_ref() == "xf" => {
                prots.push(CellProtection::default());
            }
            Event::End(e) if e.local_name().as_ref() == "cellStyleXfs" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn parse_cell_xfs_section(
    reader: &mut Reader<&[u8]>,
    num_fmts: &HashMap<u16, String>,
    fonts: &[ParsedFont],
    fills: &[Option<u32>],
    borders: &[CellBorders],
    cell_style_xfs_prots: &[CellProtection],
    style_table: &mut StyleTable,
    xf_to_style_id: &mut Vec<StyleId>,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    let default_font_0 = fonts.first();
    let mut xf0_has_custom_protection = false;

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "xf" => {
                let is_xf_zero = xf_to_style_id.is_empty();
                let xf_id = attr_local(&e, "xfId")?
                    .and_then(|s| s.trim().parse::<usize>().ok())
                    .unwrap_or(0);
                let inherited_prot = cell_style_xfs_prots
                    .get(xf_id)
                    .copied()
                    .unwrap_or_default();
                let apply_prot = attr_local(&e, "applyProtection")?
                    .as_deref()
                    .map(parse_xml_bool);
                let mut cs = build_cell_style_from_xf_attrs(
                    &e,
                    is_xf_zero,
                    default_font_0,
                    num_fmts,
                    fonts,
                    fills,
                    borders,
                )?;
                let mut parsed_prot: Option<CellProtection> = None;
                let mut inner_buf = Vec::new();
                loop {
                    inner_buf.clear();
                    match reader
                        .read_event_into(&mut inner_buf)
                        .map_err(|err| IoError::Xml(err.to_string()))?
                    {
                        Event::Start(a) if a.local_name().as_ref() == "alignment" => {
                            apply_alignment_attrs(&a, &mut cs)?;
                            skip_element(reader, &a)?;
                        }
                        Event::Empty(a) if a.local_name().as_ref() == "alignment" => {
                            apply_alignment_attrs(&a, &mut cs)?;
                        }
                        Event::Start(p) if p.local_name().as_ref() == "protection" => {
                            parsed_prot = Some(parse_protection_attrs(&p)?);
                            skip_element(reader, &p)?;
                        }
                        Event::Empty(p) if p.local_name().as_ref() == "protection" => {
                            parsed_prot = Some(parse_protection_attrs(&p)?);
                        }
                        Event::End(end) if end.local_name().as_ref() == "xf" => break,
                        Event::Eof => break,
                        _ => {}
                    }
                }
                let effective_prot = if apply_prot == Some(false) {
                    inherited_prot
                } else {
                    parsed_prot.unwrap_or(inherited_prot)
                };
                let is_default_prot = effective_prot.locked && !effective_prot.hidden;
                if is_xf_zero {
                    if !is_default_prot {
                        cs.protection = Some(effective_prot);
                        xf0_has_custom_protection = true;
                    }
                } else if !is_default_prot || xf0_has_custom_protection {
                    cs.protection = Some(effective_prot);
                }
                let sid = style_table
                    .try_intern(cs)
                    .map_err(|err| IoError::Model(err.to_string()))?;
                xf_to_style_id.push(sid);
            }
            Event::Empty(e) if e.local_name().as_ref() == "xf" => {
                let is_xf_zero = xf_to_style_id.is_empty();
                let xf_id = attr_local(&e, "xfId")?
                    .and_then(|s| s.trim().parse::<usize>().ok())
                    .unwrap_or(0);
                let inherited_prot = cell_style_xfs_prots
                    .get(xf_id)
                    .copied()
                    .unwrap_or_default();
                let mut cs = build_cell_style_from_xf_attrs(
                    &e,
                    is_xf_zero,
                    default_font_0,
                    num_fmts,
                    fonts,
                    fills,
                    borders,
                )?;
                let is_default_prot = inherited_prot.locked && !inherited_prot.hidden;
                if is_xf_zero {
                    if !is_default_prot {
                        cs.protection = Some(inherited_prot);
                        xf0_has_custom_protection = true;
                    }
                } else if !is_default_prot || xf0_has_custom_protection {
                    cs.protection = Some(inherited_prot);
                }
                let sid = style_table
                    .try_intern(cs)
                    .map_err(|err| IoError::Model(err.to_string()))?;
                xf_to_style_id.push(sid);
            }
            Event::End(e) if e.local_name().as_ref() == "cellXfs" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn build_cell_style_from_xf_attrs(
    e: &BytesStart<'_>,
    is_xf_zero: bool,
    default_font_0: Option<&ParsedFont>,
    num_fmts: &HashMap<u16, String>,
    fonts: &[ParsedFont],
    fills: &[Option<u32>],
    borders: &[CellBorders],
) -> Result<CellStyle, IoError> {
    let mut cs = CellStyle::default();

    let num_fmt_id = attr_local(e, "numFmtId")?
        .and_then(|s| s.trim().parse::<u16>().ok())
        .unwrap_or(0);
    let font_id = attr_local(e, "fontId")?
        .and_then(|s| s.trim().parse::<usize>().ok())
        .unwrap_or(0);
    let fill_id = attr_local(e, "fillId")?
        .and_then(|s| s.trim().parse::<usize>().ok())
        .unwrap_or(0);
    let border_id = attr_local(e, "borderId")?
        .and_then(|s| s.trim().parse::<usize>().ok())
        .unwrap_or(0);

    cs.num_fmt_id = num_fmt_id;
    if let Some(code) = num_fmts.get(&num_fmt_id) {
        cs.num_fmt_code = Some(code.clone());
    }

    if let Some(f) = fonts.get(font_id) {
        // Keep `xf[0]` mapped to `StyleId::DEFAULT` ONLY when `font[0]` is a standard unformatted
        // default font (`Calibri` 11pt, matching the writer's `"Calibri"` default) so unformatted
        // numeric rows take the `DenseNumericRow` fast-path without losing other default fonts like
        // `"Times New Roman"`, `"Arial"`, or `"Aptos Narrow"` (`V4`)!
        let is_plain_default_font = is_xf_zero
            && is_standard_excel_default_font(f.family.as_deref())
            && !f.bold
            && !f.italic
            && !f.strike
            && f.underline == UnderlineStyle::None
            && f.color_argb.is_none()
            && f.size_pt.is_none_or(|sz| (sz - 11.0).abs() < 1e-4);

        if !is_plain_default_font {
            let same_family_as_default = f.family == default_font_0.and_then(|d| d.family.clone())
                && is_standard_excel_default_font(f.family.as_deref());
            if !same_family_as_default {
                cs.font_family = f.family.clone();
            }
            if let Some(sz) = f.size_pt {
                cs.font_size_pt = sz;
            }
            cs.bold = f.bold;
            cs.italic = f.italic;
            cs.underline = f.underline;
            cs.strike = f.strike;
            cs.fg_argb = f.color_argb;
        }
    }

    if let Some(&Some(bg)) = fills.get(fill_id) {
        cs.bg_argb = Some(bg);
    }

    if let Some(&b) = borders.get(border_id) {
        cs.borders = b;
    }

    Ok(cs)
}

fn is_standard_excel_default_font(name: Option<&str>) -> bool {
    match name {
        None => true,
        Some(n) => n.eq_ignore_ascii_case("Calibri"),
    }
}

fn parse_protection_attrs(e: &BytesStart<'_>) -> Result<CellProtection, IoError> {
    let locked = attr_local(e, "locked")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(true);
    let hidden = attr_local(e, "hidden")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);
    Ok(CellProtection { locked, hidden })
}

fn apply_alignment_attrs(e: &BytesStart<'_>, cs: &mut CellStyle) -> Result<(), IoError> {
    if let Some(h) = attr_local(e, "horizontal")? {
        cs.h_align = match h.as_str() {
            "general" => HorizontalAlign::General,
            "left" => HorizontalAlign::Left,
            "center" => HorizontalAlign::Center,
            "right" => HorizontalAlign::Right,
            "fill" => HorizontalAlign::Fill,
            "justify" => HorizontalAlign::Justify,
            "centerContinuous" => HorizontalAlign::CenterContinuous,
            "distributed" => HorizontalAlign::Distributed,
            _ => HorizontalAlign::General,
        };
    }
    if let Some(v) = attr_local(e, "vertical")? {
        cs.v_align = match v.as_str() {
            "top" => VerticalAlign::Top,
            "center" => VerticalAlign::Middle,
            "bottom" => VerticalAlign::Bottom,
            "justify" => VerticalAlign::Justify,
            "distributed" => VerticalAlign::Distributed,
            _ => VerticalAlign::Middle,
        };
    }
    if let Some(w) = attr_local(e, "wrapText")? {
        cs.wrap_text = parse_xml_bool(&w);
    }
    if let Some(ind) = attr_local(e, "indent")? {
        if let Ok(n) = ind.trim().parse::<u16>() {
            cs.indent = n.min(250) as u8;
        }
    }
    Ok(())
}

fn parse_dxfs_section(
    reader: &mut Reader<&[u8]>,
    palette: &ColorPalette,
    dxfs: &mut Vec<DxfStyle>,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "dxf" => {
                dxfs.push(parse_single_dxf(reader, palette)?);
            }
            Event::Empty(e) if e.local_name().as_ref() == "dxf" => {
                dxfs.push(DxfStyle::default());
            }
            Event::End(e) if e.local_name().as_ref() == "dxfs" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn parse_single_dxf(
    reader: &mut Reader<&[u8]>,
    palette: &ColorPalette,
) -> Result<DxfStyle, IoError> {
    let mut dxf = DxfStyle::default();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "font" => {
                    let f = parse_single_font(reader, palette, "font")?;
                    if f.bold {
                        dxf.bold = Some(true);
                    }
                    if f.italic {
                        dxf.italic = Some(true);
                    }
                    if f.underline != UnderlineStyle::None {
                        dxf.underline = Some(f.underline);
                    }
                    if f.strike {
                        dxf.strike = Some(true);
                    }
                    if f.color_argb.is_some() {
                        dxf.fg_argb = f.color_argb;
                    }
                }
                "fill" => {
                    dxf.bg_argb = parse_single_dxf_fill(reader, palette)?;
                }
                "border" => {
                    let b = parse_single_border(reader, palette)?;
                    if !b.is_empty() {
                        dxf.borders = Some(b);
                    }
                }
                "numFmt" => {
                    dxf.num_fmt_code = attr_local(&e, "formatCode")?;
                    skip_element(reader, &e)?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) if e.local_name().as_ref() == "numFmt" => {
                dxf.num_fmt_code = attr_local(&e, "formatCode")?;
            }
            Event::End(e) if e.local_name().as_ref() == "dxf" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(dxf)
}

#[derive(Clone, PartialEq, Eq, Hash)]
struct ExportFontKey {
    family: String,
    size_hundredths: u32,
    bold: bool,
    italic: bool,
    underline: UnderlineStyle,
    strike: bool,
    fg_argb: Option<u32>,
}

/// Differential `<dxf>` entry serialized into `xl/styles.xml`.
///
/// Excel requires different `<fill><patternFill>` representations for Conditional Formatting vs
/// AutoFilter `<colorFilter>` entries:
/// - Conditional Formatting uses `<patternFill><bgColor rgb="..."/></patternFill>` (omitting
///   `patternType`) so Excel paints the exact interior fill color.
/// - AutoFilter `<colorFilter>` stores BOTH cell color and font color (`cellColor="0"`) inside
///   `<fill><patternFill patternType="solid"><fgColor rgb="FFRRGGBB"/><bgColor rgb="FFFFFFFF"/></patternFill></fill>`,
///   No Fill as `patternType="none"` with `indexed="64"`/`indexed="65"`, and Automatic Font Color
///   as `patternType="solid"` with `fgColor auto="1"` and `bgColor indexed="65"`.
#[derive(Clone, PartialEq, Eq, Debug)]
pub(crate) enum ExportDxf {
    ConditionalFormat(DxfStyle),
    ColorFilterSolid(u32),
    ColorFilterNoFill,
    ColorFilterAutoFont,
    /// Preserves a 0-based `<dxf/>` slot referenced by preserved Unknown Parts (`xl/tables/*.xml`
    /// `dataDxfId`, `headerRowDxfId`, `totalsRowDxfId`, pivot/slicer `dxfId`) so Excel never
    /// rejects saved workbooks for out-of-range differential style indices.
    EmptyPlaceholder,
}

/// Serializes `style_table` and differential `dxfs` into a valid ECMA-376 `xl/styles.xml` stream,
/// returning `(xml_bytes, style_id_to_xf_idx_map)`.
pub fn write_styles_xml(
    style_table: &StyleTable,
    dxfs: &[DxfStyle],
) -> Result<(Vec<u8>, Vec<u32>), IoError> {
    let wrapped: Vec<ExportDxf> = dxfs
        .iter()
        .cloned()
        .map(ExportDxf::ConditionalFormat)
        .collect();
    write_styles_xml_with_export_dxfs(style_table, &wrapped, None, None)
}

/// Serializes `style_table` and typed [`ExportDxf`] entries into `xl/styles.xml`, placing
/// `xf0_style_override` (or `xf0_style_id` when present, e.g. `"Times New Roman"` 11pt from an
/// imported workbook's `cellXfs[0]`) at `xf[0]` / `font[0]` so the workbook-wide default font
/// survives round-trips losslessly even after CRDT `StyleTable` re-indexing.
pub(crate) fn write_styles_xml_with_export_dxfs(
    style_table: &StyleTable,
    dxfs: &[ExportDxf],
    xf0_style_id: Option<StyleId>,
    xf0_style_override: Option<&CellStyle>,
) -> Result<(Vec<u8>, Vec<u32>), IoError> {
    let mut custom_num_fmts: Vec<(u16, String)> = Vec::new();
    let mut custom_fmt_by_code: HashMap<String, u16> = HashMap::new();
    let mut used_fmt_ids: HashMap<u16, String> = HashMap::new();
    let mut next_custom_fmt_id: u16 = 164;

    // Reserve custom numFmtIds already explicitly declared >= 164.
    for cs in style_table
        .iter()
        .map(|(_, cs)| cs)
        .chain(xf0_style_override)
    {
        if let Some(ref code) = cs.num_fmt_code {
            let id = if cs.num_fmt_id >= 164 && !used_fmt_ids.contains_key(&cs.num_fmt_id) {
                cs.num_fmt_id
            } else if let Some(&existing_id) = custom_fmt_by_code.get(code) {
                existing_id
            } else if builtin_num_fmt_code(cs.num_fmt_id) == Some(code.as_str()) {
                cs.num_fmt_id
            } else {
                while used_fmt_ids.contains_key(&next_custom_fmt_id) {
                    next_custom_fmt_id = next_custom_fmt_id.saturating_add(1);
                }
                let allocated = next_custom_fmt_id;
                next_custom_fmt_id = next_custom_fmt_id.saturating_add(1);
                allocated
            };
            if id >= 164 && !used_fmt_ids.contains_key(&id) {
                used_fmt_ids.insert(id, code.clone());
                custom_fmt_by_code.insert(code.clone(), id);
                custom_num_fmts.push((id, code.clone()));
            }
        }
    }

    let effective_xf0_sid = if xf0_style_override.is_some() {
        None
    } else {
        Some(
            xf0_style_id
                .filter(|&sid| style_table.resolve(sid).is_some())
                .unwrap_or(StyleId::DEFAULT),
        )
    };
    let base_xf0_style = xf0_style_override
        .unwrap_or_else(|| style_table.get(effective_xf0_sid.unwrap_or(StyleId::DEFAULT)));
    let default_font_family = base_xf0_style
        .font_family
        .as_deref()
        .unwrap_or("Calibri")
        .to_string();

    // Deduplicate fonts (index 0 = workbook default font from `effective_xf0_sid`).
    let mut fonts: Vec<ExportFontKey> = Vec::new();
    let mut font_map: HashMap<ExportFontKey, u32> = HashMap::new();
    let default_font_key = font_key_of_with_default(base_xf0_style, &default_font_family);
    font_map.insert(default_font_key.clone(), 0);
    fonts.push(default_font_key);

    // Deduplicate fills: Excel MANDATES index 0 = `none` and index 1 = `gray125`!
    let mut solid_fills: Vec<u32> = Vec::new();
    let mut fill_map: HashMap<u32, u32> = HashMap::new();

    // Deduplicate borders: index 0 = empty border.
    let mut borders: Vec<CellBorders> = vec![CellBorders::default()];
    let mut border_map: HashMap<CellBorders, u32> = HashMap::new();
    border_map.insert(CellBorders::default(), 0);

    struct XfEntry {
        num_fmt_id: u16,
        font_id: u32,
        fill_id: u32,
        border_id: u32,
        h_align: HorizontalAlign,
        v_align: VerticalAlign,
        wrap_text: bool,
        indent: u8,
        protection: Option<CellProtection>,
    }

    let mut xfs: Vec<XfEntry> = Vec::with_capacity(style_table.len());
    let mut style_to_xf: Vec<u32> = vec![0; style_table.len()];

    let mut build_xf_entry = |cs: &CellStyle| -> XfEntry {
        let fkey = font_key_of_with_default(cs, &default_font_family);
        let font_id = match font_map.get(&fkey) {
            Some(&id) => id,
            None => {
                let id = fonts.len() as u32;
                fonts.push(fkey.clone());
                font_map.insert(fkey, id);
                id
            }
        };

        let fill_id = match cs.bg_argb {
            None => 0,
            Some(argb) => match fill_map.get(&argb) {
                Some(&id) => id,
                None => {
                    let id = (2 + solid_fills.len()) as u32;
                    solid_fills.push(argb);
                    fill_map.insert(argb, id);
                    id
                }
            },
        };

        let border_id = match border_map.get(&cs.borders) {
            Some(&id) => id,
            None => {
                let id = borders.len() as u32;
                borders.push(cs.borders);
                border_map.insert(cs.borders, id);
                id
            }
        };

        let num_fmt_id = match cs.num_fmt_code {
            Some(ref code) => custom_fmt_by_code
                .get(code)
                .copied()
                .unwrap_or(cs.num_fmt_id),
            None => cs.num_fmt_id,
        };

        XfEntry {
            num_fmt_id,
            font_id,
            fill_id,
            border_id,
            h_align: cs.h_align,
            v_align: cs.v_align,
            wrap_text: cs.wrap_text,
            indent: cs.indent,
            protection: cs.protection,
        }
    };

    // Emit `base_xf0_style` at `cellXfs[0]` first!
    xfs.push(build_xf_entry(base_xf0_style));
    if let Some(sid) = effective_xf0_sid {
        style_to_xf[sid.0 as usize] = 0;
    }

    let xf0_is_plain_font_default = !base_xf0_style.bold
        && !base_xf0_style.italic
        && !base_xf0_style.strike
        && base_xf0_style.underline == UnderlineStyle::None
        && base_xf0_style.fg_argb.is_none()
        && base_xf0_style.bg_argb.is_none()
        && base_xf0_style.borders.is_empty()
        && base_xf0_style.num_fmt_id == 0
        && base_xf0_style.num_fmt_code.is_none()
        && base_xf0_style.h_align == HorizontalAlign::General
        && base_xf0_style.v_align == VerticalAlign::Middle
        && !base_xf0_style.wrap_text
        && base_xf0_style.indent == 0;

    for (sid, cs) in style_table.iter() {
        if Some(sid) == effective_xf0_sid {
            continue;
        }
        if xf0_style_override.is_some() && cs == base_xf0_style {
            style_to_xf[sid.0 as usize] = 0;
            continue;
        }
        if sid == StyleId::DEFAULT && xf0_is_plain_font_default {
            style_to_xf[0] = 0;
            continue;
        }
        let xf_idx = xfs.len() as u32;
        xfs.push(build_xf_entry(cs));
        style_to_xf[sid.0 as usize] = xf_idx;
    }

    let mut writer = Writer::new(Vec::with_capacity(2048));
    writer
        .write_event(Event::Decl(BytesDecl::new("1.0", Some("UTF-8"), Some("yes"))))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let mut root = BytesStart::new("styleSheet");
    root.push_attribute((
        "xmlns",
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    ));
    writer
        .write_event(Event::Start(root))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // 1. `<numFmts>`
    if !custom_num_fmts.is_empty() {
        let mut nf_root = BytesStart::new("numFmts");
        let cnt = custom_num_fmts.len().to_string();
        nf_root.push_attribute(("count", cnt.as_str()));
        writer
            .write_event(Event::Start(nf_root))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        for (id, code) in &custom_num_fmts {
            let mut nf = BytesStart::new("numFmt");
            let id_s = id.to_string();
            let clean_code = crate::xlsx::xml_util::strip_illegal_xml10_chars(code);
            nf.extend_attributes([
                ("numFmtId", id_s.as_str()),
                ("formatCode", clean_code.as_ref()),
            ]);
            writer
                .write_event(Event::Empty(nf))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("numFmts")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    // 2. `<fonts>`
    let mut fonts_root = BytesStart::new("fonts");
    let f_cnt = fonts.len().to_string();
    fonts_root.push_attribute(("count", f_cnt.as_str()));
    writer
        .write_event(Event::Start(fonts_root))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    for f in &fonts {
        writer
            .write_event(Event::Start(BytesStart::new("font")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        if f.bold {
            writer
                .write_event(Event::Empty(BytesStart::new("b")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        if f.italic {
            writer
                .write_event(Event::Empty(BytesStart::new("i")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        if f.strike {
            writer
                .write_event(Event::Empty(BytesStart::new("strike")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        write_underline_tag(&mut writer, f.underline)?;

        let mut sz = BytesStart::new("sz");
        let sz_val = format!("{}", (f.size_hundredths as f64) / 100.0);
        sz.push_attribute(("val", sz_val.as_str()));
        writer
            .write_event(Event::Empty(sz))
            .map_err(|e| IoError::Xml(e.to_string()))?;

        if let Some(argb) = f.fg_argb {
            let mut col = BytesStart::new("color");
            let hex = format!("{argb:08X}");
            col.push_attribute(("rgb", hex.as_str()));
            writer
                .write_event(Event::Empty(col))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }

        let mut nm = BytesStart::new("name");
        let clean_fam = crate::xlsx::xml_util::strip_illegal_xml10_chars(&f.family);
        nm.push_attribute(("val", clean_fam.as_ref()));
        writer
            .write_event(Event::Empty(nm))
            .map_err(|e| IoError::Xml(e.to_string()))?;

        writer
            .write_event(Event::End(BytesEnd::new("font")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }
    writer
        .write_event(Event::End(BytesEnd::new("fonts")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // 3. `<fills>` (0 = none, 1 = gray125, 2.. = solid fills)
    let mut fills_root = BytesStart::new("fills");
    let fill_cnt = (2 + solid_fills.len()).to_string();
    fills_root.push_attribute(("count", fill_cnt.as_str()));
    writer
        .write_event(Event::Start(fills_root))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    for builtin_pat in ["none", "gray125"] {
        writer
            .write_event(Event::Start(BytesStart::new("fill")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        let mut pf = BytesStart::new("patternFill");
        pf.push_attribute(("patternType", builtin_pat));
        writer
            .write_event(Event::Empty(pf))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        writer
            .write_event(Event::End(BytesEnd::new("fill")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }
    for &argb in &solid_fills {
        write_solid_fill(&mut writer, argb)?;
    }
    writer
        .write_event(Event::End(BytesEnd::new("fills")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // 4. `<borders>`
    let mut borders_root = BytesStart::new("borders");
    let b_cnt = borders.len().to_string();
    borders_root.push_attribute(("count", b_cnt.as_str()));
    writer
        .write_event(Event::Start(borders_root))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    for b in &borders {
        write_border_element(&mut writer, b)?;
    }
    writer
        .write_event(Event::End(BytesEnd::new("borders")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // 5. `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0">...</xf></cellStyleXfs>`
    let mut csx = BytesStart::new("cellStyleXfs");
    csx.push_attribute(("count", "1"));
    writer
        .write_event(Event::Start(csx))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    let mut base_xf = BytesStart::new("xf");
    base_xf.extend_attributes([
        ("numFmtId", "0"),
        ("fontId", "0"),
        ("fillId", "0"),
        ("borderId", "0"),
    ]);
    if let Some(prot) = base_xf0_style.protection {
        writer
            .write_event(Event::Start(base_xf))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        let mut pr = BytesStart::new("protection");
        if !prot.locked {
            pr.push_attribute(("locked", "0"));
        } else if !prot.hidden {
            pr.push_attribute(("locked", "1"));
        }
        if prot.hidden {
            pr.push_attribute(("hidden", "1"));
        }
        writer
            .write_event(Event::Empty(pr))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        writer
            .write_event(Event::End(BytesEnd::new("xf")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    } else {
        writer
            .write_event(Event::Empty(base_xf))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }
    writer
        .write_event(Event::End(BytesEnd::new("cellStyleXfs")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // 6. `<cellXfs>`
    let mut cx_root = BytesStart::new("cellXfs");
    let xf_cnt = xfs.len().to_string();
    cx_root.push_attribute(("count", xf_cnt.as_str()));
    writer
        .write_event(Event::Start(cx_root))
        .map_err(|e| IoError::Xml(e.to_string()))?;

        for xf in &xfs {
        let mut elem = BytesStart::new("xf");
        let nf_s = xf.num_fmt_id.to_string();
        let fn_s = xf.font_id.to_string();
        let fl_s = xf.fill_id.to_string();
        let bd_s = xf.border_id.to_string();
        elem.extend_attributes([
            ("numFmtId", nf_s.as_str()),
            ("fontId", fn_s.as_str()),
            ("fillId", fl_s.as_str()),
            ("borderId", bd_s.as_str()),
            ("xfId", "0"),
        ]);
        if xf.num_fmt_id != 0 {
            elem.push_attribute(("applyNumberFormat", "1"));
        }
        if xf.font_id != 0 {
            elem.push_attribute(("applyFont", "1"));
        }
        if xf.fill_id != 0 {
            elem.push_attribute(("applyFill", "1"));
        }
        if xf.border_id != 0 {
            elem.push_attribute(("applyBorder", "1"));
        }

        let has_custom_align = xf.h_align != HorizontalAlign::General
            || xf.v_align != VerticalAlign::Middle
            || xf.wrap_text
            || xf.indent > 0;
        let effective_prot = xf.protection.or(base_xf0_style.protection);

        if has_custom_align {
            elem.push_attribute(("applyAlignment", "1"));
        }
        if effective_prot.is_some() {
            elem.push_attribute(("applyProtection", "1"));
        }

        if has_custom_align || effective_prot.is_some() {
            writer
                .write_event(Event::Start(elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            if has_custom_align {
                let mut al = BytesStart::new("alignment");
                if xf.h_align != HorizontalAlign::General {
                    al.push_attribute(("horizontal", format_h_align(xf.h_align)));
                }
                al.push_attribute(("vertical", format_v_align(xf.v_align)));
                if xf.wrap_text {
                    al.push_attribute(("wrapText", "1"));
                }
                if xf.indent > 0 {
                    let ind_s = xf.indent.to_string();
                    al.push_attribute(("indent", ind_s.as_str()));
                }
                writer
                    .write_event(Event::Empty(al))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
            }
            if let Some(prot) = effective_prot {
                let mut pr = BytesStart::new("protection");
                if !prot.locked {
                    pr.push_attribute(("locked", "0"));
                } else if !prot.hidden {
                    pr.push_attribute(("locked", "1"));
                }
                if prot.hidden {
                    pr.push_attribute(("hidden", "1"));
                }
                writer
                    .write_event(Event::Empty(pr))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
            }
            writer
                .write_event(Event::End(BytesEnd::new("xf")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        } else {
            writer
                .write_event(Event::Empty(elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
    }
    writer
        .write_event(Event::End(BytesEnd::new("cellXfs")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // 7. `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>`
    let mut cs_root = BytesStart::new("cellStyles");
    cs_root.push_attribute(("count", "1"));
    writer
        .write_event(Event::Start(cs_root))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    let mut cs_norm = BytesStart::new("cellStyle");
    cs_norm.extend_attributes([("name", "Normal"), ("xfId", "0"), ("builtinId", "0")]);
    writer
        .write_event(Event::Empty(cs_norm))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("cellStyles")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // 8. `<dxfs>`
    let mut dxfs_root = BytesStart::new("dxfs");
    let dxf_cnt = dxfs.len().to_string();
    dxfs_root.push_attribute(("count", dxf_cnt.as_str()));
    if dxfs.is_empty() {
        writer
            .write_event(Event::Empty(dxfs_root))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    } else {
        writer
            .write_event(Event::Start(dxfs_root))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        for d in dxfs {
            write_export_dxf_element(&mut writer, d)?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("dxfs")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    writer
        .write_event(Event::End(BytesEnd::new("styleSheet")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    Ok((writer.into_inner(), style_to_xf))
}

fn font_key_of_with_default(cs: &CellStyle, default_family: &str) -> ExportFontKey {
    let sz = if cs.font_size_pt.is_finite() && cs.font_size_pt > 0.0 {
        (cs.font_size_pt * 100.0).round() as u32
    } else {
        1100
    };
    ExportFontKey {
        family: cs
            .font_family
            .clone()
            .unwrap_or_else(|| default_family.to_string()),
        size_hundredths: sz,
        bold: cs.bold,
        italic: cs.italic,
        underline: cs.underline,
        strike: cs.strike,
        fg_argb: cs.fg_argb,
    }
}

pub(crate) fn write_underline_tag<W: std::io::Write>(
    writer: &mut Writer<W>,
    u: UnderlineStyle,
) -> Result<(), IoError> {
    match u {
        UnderlineStyle::None => Ok(()),
        UnderlineStyle::Single => writer
            .write_event(Event::Empty(BytesStart::new("u")))
            .map_err(|e| IoError::Xml(e.to_string())),
        other => {
            let mut elem = BytesStart::new("u");
            let val = match other {
                UnderlineStyle::Double => "double",
                UnderlineStyle::SingleAccounting => "singleAccounting",
                UnderlineStyle::DoubleAccounting => "doubleAccounting",
                _ => "single",
            };
            elem.push_attribute(("val", val));
            writer
                .write_event(Event::Empty(elem))
                .map_err(|e| IoError::Xml(e.to_string()))
        }
    }
}

fn write_solid_fill(writer: &mut Writer<Vec<u8>>, argb: u32) -> Result<(), IoError> {
    writer
        .write_event(Event::Start(BytesStart::new("fill")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    let mut pf = BytesStart::new("patternFill");
    pf.push_attribute(("patternType", "solid"));
    writer
        .write_event(Event::Start(pf))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    let mut fg = BytesStart::new("fgColor");
    let hex = format!("{argb:08X}");
    fg.push_attribute(("rgb", hex.as_str()));
    writer
        .write_event(Event::Empty(fg))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    let mut bg = BytesStart::new("bgColor");
    bg.push_attribute(("indexed", "64"));
    writer
        .write_event(Event::Empty(bg))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("patternFill")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("fill")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

fn write_border_element(writer: &mut Writer<Vec<u8>>, b: &CellBorders) -> Result<(), IoError> {
    writer
        .write_event(Event::Start(BytesStart::new("border")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    // OpenXML strict schema sequence: left, right, top, bottom, diagonal!
    write_single_border_edge(writer, "left", b.left)?;
    write_single_border_edge(writer, "right", b.right)?;
    write_single_border_edge(writer, "top", b.top)?;
    write_single_border_edge(writer, "bottom", b.bottom)?;
    writer
        .write_event(Event::Empty(BytesStart::new("diagonal")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("border")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

fn write_single_border_edge(
    writer: &mut Writer<Vec<u8>>,
    side: &str,
    edge: BorderEdge,
) -> Result<(), IoError> {
    if edge.is_none() {
        return writer
            .write_event(Event::Empty(BytesStart::new(side)))
            .map_err(|e| IoError::Xml(e.to_string()));
    }
    let mut elem = BytesStart::new(side);
    elem.push_attribute(("style", format_border_style(edge.style)));
    if let Some(argb) = edge.color_argb {
        writer
            .write_event(Event::Start(elem))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        let mut col = BytesStart::new("color");
        let hex = format!("{argb:08X}");
        col.push_attribute(("rgb", hex.as_str()));
        writer
            .write_event(Event::Empty(col))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        writer
            .write_event(Event::End(BytesEnd::new(side)))
            .map_err(|e| IoError::Xml(e.to_string()))
    } else {
        writer
            .write_event(Event::Start(elem))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        let mut col = BytesStart::new("color");
        col.push_attribute(("auto", "1"));
        writer
            .write_event(Event::Empty(col))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        writer
            .write_event(Event::End(BytesEnd::new(side)))
            .map_err(|e| IoError::Xml(e.to_string()))
    }
}

fn write_dxf_fill(writer: &mut Writer<Vec<u8>>, argb: u32) -> Result<(), IoError> {
    writer
        .write_event(Event::Start(BytesStart::new("fill")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::Start(BytesStart::new("patternFill")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    let mut bg = BytesStart::new("bgColor");
    let hex = format!("{argb:08X}");
    bg.push_attribute(("rgb", hex.as_str()));
    writer
        .write_event(Event::Empty(bg))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("patternFill")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("fill")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

fn write_export_dxf_element(
    writer: &mut Writer<Vec<u8>>,
    entry: &ExportDxf,
) -> Result<(), IoError> {
    match entry {
        ExportDxf::ConditionalFormat(d) => write_dxf_element(writer, d),
        ExportDxf::ColorFilterSolid(argb) => {
            writer
                .write_event(Event::Start(BytesStart::new("dxf")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::Start(BytesStart::new("fill")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let mut pf = BytesStart::new("patternFill");
            pf.push_attribute(("patternType", "solid"));
            writer
                .write_event(Event::Start(pf))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let mut fg = BytesStart::new("fgColor");
            let hex = format!("{:08X}", 0xFF00_0000 | (argb & 0x00FF_FFFF));
            fg.push_attribute(("rgb", hex.as_str()));
            writer
                .write_event(Event::Empty(fg))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let mut bg = BytesStart::new("bgColor");
            bg.push_attribute(("rgb", "FFFFFFFF"));
            writer
                .write_event(Event::Empty(bg))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("patternFill")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("fill")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("dxf")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            Ok(())
        }
        ExportDxf::ColorFilterNoFill => {
            writer
                .write_event(Event::Start(BytesStart::new("dxf")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::Start(BytesStart::new("fill")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let mut pf = BytesStart::new("patternFill");
            pf.push_attribute(("patternType", "none"));
            writer
                .write_event(Event::Start(pf))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let mut fg = BytesStart::new("fgColor");
            fg.push_attribute(("indexed", "64"));
            writer
                .write_event(Event::Empty(fg))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let mut bg = BytesStart::new("bgColor");
            bg.push_attribute(("indexed", "65"));
            writer
                .write_event(Event::Empty(bg))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("patternFill")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("fill")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("dxf")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            Ok(())
        }
        ExportDxf::ColorFilterAutoFont => {
            writer
                .write_event(Event::Start(BytesStart::new("dxf")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::Start(BytesStart::new("fill")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let mut pf = BytesStart::new("patternFill");
            pf.push_attribute(("patternType", "solid"));
            writer
                .write_event(Event::Start(pf))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let mut fg = BytesStart::new("fgColor");
            fg.push_attribute(("auto", "1"));
            writer
                .write_event(Event::Empty(fg))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let mut bg = BytesStart::new("bgColor");
            bg.push_attribute(("indexed", "65"));
            writer
                .write_event(Event::Empty(bg))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("patternFill")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("fill")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("dxf")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            Ok(())
        }
        ExportDxf::EmptyPlaceholder => {
            writer
                .write_event(Event::Empty(BytesStart::new("dxf")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            Ok(())
        }
    }
}

fn write_dxf_element(writer: &mut Writer<Vec<u8>>, d: &DxfStyle) -> Result<(), IoError> {
    writer
        .write_event(Event::Start(BytesStart::new("dxf")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    if d.bold.is_some()
        || d.italic.is_some()
        || d.underline.is_some()
        || d.strike.is_some()
        || d.fg_argb.is_some()
    {
        writer
            .write_event(Event::Start(BytesStart::new("font")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        if d.bold == Some(true) {
            writer
                .write_event(Event::Empty(BytesStart::new("b")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        if d.italic == Some(true) {
            writer
                .write_event(Event::Empty(BytesStart::new("i")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        if d.strike == Some(true) {
            writer
                .write_event(Event::Empty(BytesStart::new("strike")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        if let Some(u) = d.underline {
            write_underline_tag(writer, u)?;
        }
        if let Some(argb) = d.fg_argb {
            let mut col = BytesStart::new("color");
            let hex = format!("{argb:08X}");
            col.push_attribute(("rgb", hex.as_str()));
            writer
                .write_event(Event::Empty(col))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("font")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }
    if let Some(ref code) = d.num_fmt_code {
        let mut nf = BytesStart::new("numFmt");
        nf.extend_attributes([("numFmtId", "164"), ("formatCode", code.as_str())]);
        writer
            .write_event(Event::Empty(nf))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }
    if let Some(bg) = d.bg_argb {
        write_dxf_fill(writer, bg)?;
    }
    if let Some(ref b) = d.borders {
        write_border_element(writer, b)?;
    }
    writer
        .write_event(Event::End(BytesEnd::new("dxf")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

fn format_h_align(h: HorizontalAlign) -> &'static str {
    match h {
        HorizontalAlign::General => "general",
        HorizontalAlign::Left => "left",
        HorizontalAlign::Center => "center",
        HorizontalAlign::Right => "right",
        HorizontalAlign::Fill => "fill",
        HorizontalAlign::Justify => "justify",
        HorizontalAlign::CenterContinuous => "centerContinuous",
        HorizontalAlign::Distributed => "distributed",
    }
}

fn format_v_align(v: VerticalAlign) -> &'static str {
    match v {
        VerticalAlign::Top => "top",
        VerticalAlign::Middle => "center",
        VerticalAlign::Bottom => "bottom",
        VerticalAlign::Justify => "justify",
        VerticalAlign::Distributed => "distributed",
    }
}
