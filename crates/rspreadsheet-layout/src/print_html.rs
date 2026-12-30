//! Compact Vector HTML/CSS/SVG Print Page-Range Renderer (`rspreadsheet-layout`).
//!
//! Renders an arbitrary 1-based page slice (`start_page..=end_page`) of a [`PrintPlan`] directly
//! to standalone Light-Paper (`#FFFFFF` paper, `#22252A` default ink) vector HTML/SVG without
//! allocating or serializing cells outside the requested page range.
//!
//! Marked `#[cold]` throughout so `rspreadsheet-layout`'s `opt-level = 3` profile (tuned for 60 FPS
//! `RSF1` viewport encoding) optimizes print HTML emission for binary size (`optsize`) rather than
//! unrolling cold string-formatting loops.

use std::borrow::Cow;
use std::collections::{HashMap, HashSet};

use rspreadsheet_locale::NumberCulture;
use rspreadsheet_model::{
    col_index_to_letters, BorderEdge, BorderStyle, CellValue, DrawingAnchor, DrawingKind, MediaId,
    MediaMime, PageMargins, SheetDrawing, SheetId, SheetStore, Workbook, EMU_PER_PX,
};

use crate::encoder::{
    Rsf1HAlign, Rsf1VAlign, STYLE_FLAG_BOLD, STYLE_FLAG_H_ALIGN_MASK, STYLE_FLAG_INDENT_MASK,
    STYLE_FLAG_INDENT_SHIFT, STYLE_FLAG_ITALIC, STYLE_FLAG_STRIKE, STYLE_FLAG_UNDERLINE,
    STYLE_FLAG_V_ALIGN_MASK, STYLE_FLAG_V_ALIGN_SHIFT, STYLE_FLAG_WRAP,
};
use crate::ink_map::unpack_argb;
use crate::look::RuleContext;
use crate::print::{
    col_size_px, expand_print_tokens_full, layout_print_page_range, row_size_px,
    select_header_footer_templates, PageSlice, PrintCellLayout, PrintPlan,
    PRINT_COL_HEADING_HEIGHT_PX, PRINT_ROW_HEADING_WIDTH_PX,
};
use crate::spatial::ViewportSpatialIndex;

pub type MediaBytesResolver<'a> = dyn Fn(MediaId) -> Option<(MediaMime, Vec<u8>)> + 'a;

pub struct PrintHtmlRenderOptions<'a> {
    pub html_lang: &'a str,
    pub workbook_title: &'a str,
    pub date_text: &'a str,
    pub default_header: Option<&'a str>,
    pub default_footer: Option<&'a str>,
    pub global_page_offset: u32,
    pub global_total_pages: Option<u32>,
    pub emit_blank_page_when_empty: bool,
    pub spatial: Option<&'a ViewportSpatialIndex>,
    pub media_resolver: Option<&'a MediaBytesResolver<'a>>,
}

impl<'a> Default for PrintHtmlRenderOptions<'a> {
    fn default() -> Self {
        Self {
            html_lang: "vi",
            workbook_title: "RSpreadsheet",
            date_text: "",
            default_header: None,
            default_footer: None,
            global_page_offset: 0,
            global_total_pages: None,
            emit_blank_page_when_empty: true,
            spatial: None,
            media_resolver: None,
        }
    }
}

/* ============================================================================
 * Zero-fmt Compact Numeric & HTML Writers (eliminates core::fmt::float bloat)
 * ============================================================================ */

#[cold]
#[inline(never)]
pub fn escape_print_html(raw: &str) -> String {
    let mut out = String::with_capacity(raw.len() + 8);
    push_esc(&mut out, raw);
    out
}

#[cold]
#[inline(never)]
fn push_esc(out: &mut String, raw: &str) {
    for ch in raw.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&#39;"),
            _ => out.push(ch),
        }
    }
}

#[cold]
#[inline(never)]
fn push_u64(out: &mut String, mut n: u64) {
    let mut buf = [0u8; 20];
    let mut i = 20;
    loop {
        i -= 1;
        buf[i] = b'0' + (n % 10) as u8;
        n /= 10;
        if n == 0 {
            break;
        }
    }
    for &b in &buf[i..] {
        out.push(b as char);
    }
}

#[inline]
fn push_u32(out: &mut String, n: u32) {
    push_u64(out, u64::from(n));
}

#[cold]
#[inline(never)]
fn push_f2(out: &mut String, val: f64) {
    if !val.is_finite() {
        out.push('0');
        return;
    }
    let scaled = (val * 100.0).round() as i64;
    if scaled < 0 {
        out.push('-');
    }
    let abs = scaled.unsigned_abs();
    push_u64(out, abs / 100);
    let rem = (abs % 100) as u8;
    if rem != 0 {
        out.push('.');
        out.push((b'0' + rem / 10) as char);
        let d2 = rem % 10;
        if d2 != 0 {
            out.push((b'0' + d2) as char);
        }
    }
}

#[cold]
#[inline(never)]
fn push_argb_hex(out: &mut String, argb: u32, fallback: &str) {
    const HEX: &[u8; 16] = b"0123456789ABCDEF";
    let (a, r, g, b) = unpack_argb(argb);
    if a == 0 {
        out.push_str(fallback);
    } else {
        out.push('#');
        for byte in [r, g, b] {
            out.push(HEX[(byte >> 4) as usize] as char);
            out.push(HEX[(byte & 0x0F) as usize] as char);
        }
    }
}

#[inline]
fn safe_mm(mm: f64) -> f64 {
    if mm.is_finite() && mm >= 0.0 {
        mm
    } else {
        0.0
    }
}

/* ============================================================================
 * Public Entry Points
 * ============================================================================ */

#[cold]
#[inline(never)]
pub fn render_print_plan_to_html(
    wb: &Workbook,
    plan: &PrintPlan,
    culture: &NumberCulture,
    start_page: u32,
    end_page: u32,
    rules: Option<RuleContext<'_>>,
    opts: &PrintHtmlRenderOptions<'_>,
) -> String {
    let mut sections = String::new();
    append_print_plan_sections_html(
        &mut sections,
        wb,
        plan,
        culture,
        start_page,
        end_page,
        rules,
        opts,
        true,
    );
    let mut doc_title = String::from(opts.workbook_title);
    if !plan.sheet_name.is_empty() {
        doc_title.push_str(" — ");
        doc_title.push_str(&plan.sheet_name);
    }
    wrap_print_document_html(
        opts.html_lang,
        &doc_title,
        plan.paper_width_mm,
        plan.paper_height_mm,
        &sections,
    )
}

#[cold]
#[inline(never)]
pub fn wrap_print_document_html(
    html_lang: &str,
    doc_title: &str,
    paper_width_mm: f32,
    paper_height_mm: f32,
    sections_html: &str,
) -> String {
    let mut out = String::with_capacity(sections_html.len() + 1350);
    out.push_str("<!DOCTYPE html><html lang=\"");
    push_esc(&mut out, html_lang);
    out.push_str("\" data-rs-print=\"light-only\"><head><meta charset=\"utf-8\"><title>");
    push_esc(&mut out, doc_title);
    out.push_str("</title><style>@page{size:");
    push_f2(&mut out, f64::from(paper_width_mm));
    out.push_str("mm ");
    push_f2(&mut out, f64::from(paper_height_mm));
    out.push_str(
        "mm;margin:0;}:root{color-scheme:light only !important;--rs-print-font:'Inter','Be Vietnam Pro','Segoe UI',system-ui,-apple-system,'Microsoft YaHei UI','PingFang SC','Noto Sans SC',sans-serif;}*,*::before,*::after{box-sizing:border-box;-webkit-print-color-adjust:exact !important;print-color-adjust:exact !important;}html,body{margin:0;padding:0;background:#FFFFFF !important;color:#22252A !important;font-family:var(--rs-print-font);}.rs-tabular-nums{font-variant-numeric:tabular-nums;font-feature-settings:\"tnum\" 1;}.rs-print-page{position:relative;display:flex;flex-direction:column;background:#FFFFFF !important;color:#22252A !important;overflow:hidden;break-inside:avoid;}.rs-print-body{flex:1 1 auto;display:flex;flex-direction:column;min-height:0;overflow:hidden;}.rs-print-hf{position:absolute;left:var(--ml,17.78mm);right:var(--mr,17.78mm);font-size:10px;line-height:14px;color:#565B62 !important;display:flex;justify-content:space-between;gap:8px;}.rs-print-hf-l{text-align:left;flex:1 1 0;}.rs-print-hf-c{text-align:center;flex:1 1 0;}.rs-print-hf-r{text-align:right;flex:1 1 0;}.rs-print-header{top:var(--hy,7.62mm);}.rs-print-footer{bottom:var(--fy,7.62mm);justify-content:flex-end;}.rs-print-table{border-collapse:collapse;table-layout:fixed;background:#FFFFFF !important;}.rs-print-table tr,.rs-print-table td,.rs-print-table th{break-inside:avoid;page-break-inside:avoid;}.rs-print-heading{background:#F6F3EF !important;color:#4A4F56 !important;font-size:10px;font-weight:600;line-height:1.2;text-align:center;border:0.75px solid #D8D2C9;padding:0 2px;overflow:hidden;}</style></head><body>",
    );
    out.push_str(sections_html);
    out.push_str("</body></html>");
    out
}

#[cold]
#[inline(never)]
fn push_page_section_open(
    out: &mut String,
    disp_page: u32,
    sheet_page: Option<u32>,
    pw_mm: f32,
    ph_mm: f32,
    margins_mm: [f64; 6],
    is_last: bool,
) {
    let [top_m, right_m, bot_m, left_m, hdr_m, ftr_m] = margins_mm;
    let hy = hdr_m.min((top_m - 4.2).max(1.2));
    let fy = ftr_m.min((bot_m - 4.2).max(1.2));
    out.push_str("<section class=\"rs-print-page\" data-page=\"");
    push_u32(out, disp_page);
    if let Some(sp) = sheet_page {
        out.push_str("\" data-sheet-page=\"");
        push_u32(out, sp);
    }
    out.push_str("\" style=\"width:");
    push_f2(out, f64::from(pw_mm));
    out.push_str("mm;height:");
    push_f2(out, f64::from(ph_mm));
    out.push_str("mm;padding:");
    for (i, &m) in [top_m, right_m, bot_m, left_m].iter().enumerate() {
        if i > 0 {
            out.push(' ');
        }
        push_f2(out, m);
        out.push_str("mm");
    }
    out.push_str(";--ml:");
    push_f2(out, left_m);
    out.push_str("mm;--mr:");
    push_f2(out, right_m);
    out.push_str("mm;--hy:");
    push_f2(out, hy);
    out.push_str("mm;--fy:");
    push_f2(out, fy);
    out.push_str("mm");
    out.push_str(if is_last {
        ";break-after:auto;page-break-after:auto;\">"
    } else {
        ";break-after:page;page-break-after:always;\">"
    });
}

#[cold]
#[inline(never)]
#[allow(clippy::too_many_arguments)]
pub fn append_print_plan_sections_html(
    out: &mut String,
    wb: &Workbook,
    plan: &PrintPlan,
    culture: &NumberCulture,
    start_page: u32,
    end_page: u32,
    rules: Option<RuleContext<'_>>,
    opts: &PrintHtmlRenderOptions<'_>,
    is_final_section_group: bool,
) {
    let m = &plan.setup.margins;
    let margins_mm = [
        safe_mm(m.top_mm()),
        safe_mm(m.right_mm()),
        safe_mm(m.bottom_mm()),
        safe_mm(m.left_mm()),
        safe_mm(m.header_in * PageMargins::MM_PER_INCH),
        safe_mm(m.footer_in * PageMargins::MM_PER_INCH),
    ];
    let hf = &plan.setup.header_footer;
    let has_non_empty =
        |opt: &Option<String>| opt.as_deref().is_some_and(|s| !s.trim().is_empty());
    let has_exp_hdr = has_non_empty(&hf.odd_header)
        || has_non_empty(&hf.even_header)
        || has_non_empty(&hf.first_header);
    let has_exp_ftr = has_non_empty(&hf.odd_footer)
        || has_non_empty(&hf.even_footer)
        || has_non_empty(&hf.first_footer);

    if plan.total_pages == 0 {
        if !opts.emit_blank_page_when_empty {
            return;
        }
        let disp_page = opts.global_page_offset + 1;
        let disp_total = opts.global_total_pages.unwrap_or(1).max(1);
        let (raw_hdr, raw_ftr) = select_header_footer_templates(&plan.setup, 1);
        let hdr_tpl = if has_exp_hdr { raw_hdr.unwrap_or("") } else { opts.default_header.unwrap_or("") };
        let ftr_tpl = if has_exp_ftr { raw_ftr.unwrap_or("") } else { opts.default_footer.unwrap_or("") };
        push_page_section_open(out, disp_page, None, plan.paper_width_mm, plan.paper_height_mm, margins_mm, is_final_section_group);
        append_hf_tag(out, true, hdr_tpl, disp_page, disp_total, &plan.sheet_name, opts.workbook_title, opts.date_text);
        out.push_str("<div class=\"rs-print-body\"></div>");
        append_hf_tag(out, false, ftr_tpl, disp_page, disp_total, &plan.sheet_name, opts.workbook_title, opts.date_text);
        out.push_str("</section>");
        return;
    }

    let Some(sheet) = wb.sheet(plan.sheet_id) else {
        return;
    };
    let slices = layout_print_page_range(wb, plan, culture, start_page, end_page, rules, opts.workbook_title, opts.date_text);
    if slices.is_empty() {
        return;
    }

    let resolved_drawings = if !sheet.drawings.is_empty() {
        let sp: Cow<'_, ViewportSpatialIndex> = match opts.spatial {
            Some(s) => Cow::Borrowed(s),
            None => Cow::Owned(ViewportSpatialIndex::from_sheet(sheet)),
        };
        let list = resolve_print_drawings(sheet, &sp);
        Some((sp, list))
    } else {
        None
    };
    let mut media_uri_cache: HashMap<MediaId, Option<String>> = HashMap::new();

    for (slice_idx, page) in slices.iter().enumerate() {
        let is_last = is_final_section_group && (slice_idx + 1 == slices.len());
        let disp_page = opts.global_page_offset + page.page_number;
        let disp_total = opts.global_total_pages.unwrap_or(plan.total_pages);
        push_page_section_open(out, disp_page, Some(page.page_number), page.paper_width_mm, page.paper_height_mm, margins_mm, is_last);

        let (raw_hdr, raw_ftr) = select_header_footer_templates(&plan.setup, page.page_number);
        let hdr_tpl = if has_exp_hdr { raw_hdr.unwrap_or("") } else { opts.default_header.unwrap_or("") };
        let ftr_tpl = if has_exp_ftr { raw_ftr.unwrap_or("") } else { opts.default_footer.unwrap_or("") };
        append_hf_tag(out, true, hdr_tpl, disp_page, disp_total, &sheet.name, opts.workbook_title, opts.date_text);

        if page.center_horizontally || page.center_vertically {
            out.push_str("<div class=\"rs-print-body\" style=\"align-items:");
            out.push_str(if page.center_horizontally { "center" } else { "flex-start" });
            out.push_str(";justify-content:");
            out.push_str(if page.center_vertically { "center" } else { "flex-start" });
            out.push_str(";\">");
        } else {
            out.push_str("<div class=\"rs-print-body\">");
        }

        let mut drawings_html = String::new();
        if let Some((ref sp, ref list)) = resolved_drawings {
            if !list.is_empty() {
                render_page_drawings_html(&mut drawings_html, sp, list, page, plan.setup.black_and_white, opts.media_resolver, &mut media_uri_cache);
            }
        }

        if !drawings_html.is_empty() {
            out.push_str("<div class=\"rs-print-sheet-wrap\" style=\"position:relative;display:inline-block;width:");
            push_f2(out, f64::from(page.content_width_px));
            out.push_str("px;height:");
            push_f2(out, f64::from(page.content_height_px));
            out.push_str("px;\">");
            render_page_table_html(out, wb, sheet, page);
            out.push_str(&drawings_html);
            out.push_str("</div>");
        } else {
            render_page_table_html(out, wb, sheet, page);
        }

        out.push_str("</div>");
        append_hf_tag(out, false, ftr_tpl, disp_page, disp_total, &sheet.name, opts.workbook_title, opts.date_text);
        out.push_str("</section>");
    }
}

#[cold]
#[inline(never)]
#[allow(clippy::too_many_arguments)]
fn append_hf_tag(
    out: &mut String,
    is_header: bool,
    tpl: &str,
    page_num: u32,
    total_pages: u32,
    sheet_name: &str,
    workbook_title: &str,
    date_text: &str,
) {
    if tpl.is_empty() {
        return;
    }
    let tag = if is_header { "header" } else { "footer" };
    let cls = if is_header {
        "rs-print-hf rs-print-header"
    } else {
        "rs-print-hf rs-print-footer rs-tabular-nums"
    };

    let has_sec = tpl.as_bytes().windows(2).any(|w| w[0] == b'&' && matches!(w[1], b'L' | b'C' | b'R' | b'l' | b'c' | b'r'));
    if has_sec {
        let [l_raw, c_raw, r_raw] = split_excel_hf_sections(tpl);
        let l = expand_print_tokens_full(&l_raw, page_num, total_pages, sheet_name, workbook_title, date_text);
        let c = expand_print_tokens_full(&c_raw, page_num, total_pages, sheet_name, workbook_title, date_text);
        let r = expand_print_tokens_full(&r_raw, page_num, total_pages, sheet_name, workbook_title, date_text);
        if l.is_empty() && c.is_empty() && r.is_empty() {
            return;
        }
        out.push('<');
        out.push_str(tag);
        out.push_str(" class=\"");
        out.push_str(cls);
        out.push_str("\"><span class=\"rs-print-hf-l\">");
        push_esc(out, &l);
        out.push_str("</span><span class=\"rs-print-hf-c\">");
        push_esc(out, &c);
        out.push_str("</span><span class=\"rs-print-hf-r\">");
        push_esc(out, &r);
        out.push_str("</span></");
        out.push_str(tag);
        out.push('>');
        return;
    }

    let expanded = expand_print_tokens_full(tpl, page_num, total_pages, sheet_name, workbook_title, date_text);
    if expanded.is_empty() {
        return;
    }
    out.push('<');
    out.push_str(tag);
    out.push_str(" class=\"");
    out.push_str(cls);
    out.push_str("\">");
    push_esc(out, &expanded);
    out.push_str("</");
    out.push_str(tag);
    out.push('>');
}

#[cold]
#[inline(never)]
fn split_excel_hf_sections(tpl: &str) -> [String; 3] {
    let mut parts = [String::new(), String::new(), String::new()];
    let mut target = 1usize;
    let mut chars = tpl.chars().peekable();
    while let Some(ch) = chars.next() {
        if ch == '&' {
            match chars.peek().copied() {
                Some('L' | 'l') => { let _ = chars.next(); target = 0; continue; }
                Some('C' | 'c') => { let _ = chars.next(); target = 1; continue; }
                Some('R' | 'r') => { let _ = chars.next(); target = 2; continue; }
                Some('&') => { let _ = chars.next(); parts[target].push_str("&&"); continue; }
                _ => {}
            }
        }
        parts[target].push(ch);
    }
    parts
}

#[cold]
#[inline(never)]
fn render_page_table_html(out: &mut String, wb: &Workbook, sheet: &SheetStore, page: &PageSlice) {
    let all_rows = page.all_rows();
    let all_cols = page.all_cols();
    let scale = f64::from(page.scale);

    let mut row_pos: HashMap<u32, usize> = HashMap::with_capacity(all_rows.len());
    for (ri, &r) in all_rows.iter().enumerate() {
        row_pos.insert(r, ri);
    }
    let mut col_pos: HashMap<u32, usize> = HashMap::with_capacity(all_cols.len());
    for (ci, &c) in all_cols.iter().enumerate() {
        col_pos.insert(c, ci);
    }

    let mut cell_map: HashMap<(u32, u32), &PrintCellLayout> = HashMap::with_capacity(page.cells.len());
    let mut covered: HashSet<(usize, usize)> = HashSet::new();
    for cell in &page.cells {
        cell_map.insert((cell.visual_row, cell.visual_col), cell);
        if cell.row_span > 1 || cell.col_span > 1 {
            if let (Some(&r0), Some(&c0)) = (row_pos.get(&cell.visual_row), col_pos.get(&cell.visual_col)) {
                let r_end = (r0 + cell.row_span as usize).min(all_rows.len());
                let c_end = (c0 + cell.col_span as usize).min(all_cols.len());
                for ri in r0..r_end {
                    for ci in c0..c_end {
                        if ri != r0 || ci != c0 {
                            covered.insert((ri, ci));
                        }
                    }
                }
            }
        }
    }

    out.push_str("<table class=\"rs-print-table\"><colgroup>");
    if page.print_headings {
        out.push_str("<col style=\"width:");
        push_f2(out, f64::from(PRINT_ROW_HEADING_WIDTH_PX) * scale);
        out.push_str("px\">");
    }
    for &c in &all_cols {
        out.push_str("<col style=\"width:");
        push_f2(out, f64::from(col_size_px(sheet, c)) * scale);
        out.push_str("px\">");
    }
    out.push_str("</colgroup><tbody>");

    if page.print_headings {
        let head_h = f64::from(PRINT_COL_HEADING_HEIGHT_PX) * scale;
        let head_fs = (10.0 * scale).max(3.5);
        out.push_str("<tr><th class=\"rs-print-heading\" style=\"height:");
        push_f2(out, head_h);
        out.push_str("px\"></th>");
        for &c in &all_cols {
            out.push_str("<th class=\"rs-print-heading\" style=\"height:");
            push_f2(out, head_h);
            out.push_str("px;font-size:");
            push_f2(out, head_fs);
            out.push_str("px\">");
            out.push_str(&col_index_to_letters(c));
            out.push_str("</th>");
        }
        out.push_str("</tr>");
    }

    let grid_border = if page.print_gridlines { "0.75px solid #D8D2C9" } else { "none" };
    let mut css_buf = String::with_capacity(256);

    for (ri, &r) in all_rows.iter().enumerate() {
        let row_h = f64::from(row_size_px(sheet, r)) * scale;
        out.push_str("<tr data-print-row=\"");
        push_u32(out, r);
        out.push_str("\">");
        if page.print_headings {
            let head_fs = (10.0 * scale).max(3.5);
            out.push_str("<th class=\"rs-print-heading rs-tabular-nums\" style=\"height:");
            push_f2(out, row_h);
            out.push_str("px;font-size:");
            push_f2(out, head_fs);
            out.push_str("px\">");
            push_u32(out, r + 1);
            out.push_str("</th>");
        }

        for (ci, &c) in all_cols.iter().enumerate() {
            if covered.contains(&(ri, ci)) {
                continue;
            }
            if let Some(cell) = cell_map.get(&(r, c)) {
                let (font_family, font_size_pt, is_num) = sheet
                    .cell_ids_at(r, c)
                    .map(|(rid, cid)| {
                        let view = sheet.get_cell(rid, cid);
                        let st = wb.styles.get(view.style);
                        (st.font_family.as_deref(), st.font_size_pt, matches!(view.value, CellValue::Number(_)))
                    })
                    .unwrap_or((None, 11.0, false));

                css_buf.clear();
                build_laid_out_cell_css(&mut css_buf, cell, font_family, font_size_pt, page.scale, grid_border);

                out.push_str("<td");
                if cell.row_span > 1 {
                    out.push_str(" rowspan=\"");
                    push_u32(out, cell.row_span);
                    out.push('"');
                }
                if cell.col_span > 1 {
                    out.push_str(" colspan=\"");
                    push_u32(out, cell.col_span);
                    out.push('"');
                }
                if is_num {
                    out.push_str(" class=\"rs-tabular-nums\"");
                }
                out.push_str(" data-row=\"");
                push_u32(out, r);
                out.push_str("\" data-col=\"");
                push_u32(out, c);
                out.push_str("\" style=\"");
                push_esc(out, &css_buf);
                out.push_str("\">");
                if let Some(checked) = cell.checkbox {
                    append_checkbox_svg(out, checked, page.scale);
                } else if let Some((left, right)) = cell.text_room {
                    out.push_str("<div style=\"overflow:hidden;margin:0 -");
                    push_f2(out, f64::from(right));
                    out.push_str("px 0 -");
                    push_f2(out, f64::from(left));
                    // Keeps centred text on the middle of its cell when one side has more room.
                    out.push_str("px;text-indent:");
                    let centred = cell.style_flags & STYLE_FLAG_H_ALIGN_MASK == Rsf1HAlign::Center as u16;
                    push_f2(out, f64::from(if centred { left - right } else { 0.0 }));
                    out.push_str("px\">");
                    push_esc(out, &cell.text);
                    out.push_str("</div>");
                } else {
                    push_esc(out, &cell.text);
                }
                out.push_str("</td>");
            } else {
                let col_w = f64::from(col_size_px(sheet, c)) * scale;
                out.push_str("<td data-row=\"");
                push_u32(out, r);
                out.push_str("\" data-col=\"");
                push_u32(out, c);
                out.push_str("\" style=\"width:");
                push_f2(out, col_w);
                out.push_str("px;height:");
                push_f2(out, row_h);
                out.push_str("px;max-width:");
                push_f2(out, col_w);
                out.push_str("px;background-color:#FFFFFF;color:#22252A;border:");
                out.push_str(grid_border);
                out.push_str(";\"></td>");
            }
        }
        out.push_str("</tr>");
    }
    out.push_str("</tbody></table>");
}

#[cold]
#[inline(never)]
fn build_laid_out_cell_css(
    css: &mut String,
    cell: &PrintCellLayout,
    font_family: Option<&str>,
    font_size_pt: f32,
    scale: f32,
    grid_border: &str,
) {
    let eff_pt = (if font_size_pt.is_finite() && font_size_pt > 0.0 { font_size_pt } else { 11.0 }) * scale;
    let font_px = f64::from(((eff_pt * 96.0) / 72.0).max(3.5));
    let pad_x = f64::from((5.0 * scale).max(1.0));
    let indent = f64::from((cell.style_flags & STYLE_FLAG_INDENT_MASK) >> STYLE_FLAG_INDENT_SHIFT);
    let pad_left = pad_x + indent * 10.0 * f64::from(scale);

    let h_raw = cell.style_flags & STYLE_FLAG_H_ALIGN_MASK;
    let h_align = if h_raw == (Rsf1HAlign::Center as u16) {
        "center"
    } else if h_raw == (Rsf1HAlign::Right as u16) {
        "right"
    } else {
        "left"
    };
    let v_raw = (cell.style_flags & STYLE_FLAG_V_ALIGN_MASK) >> STYLE_FLAG_V_ALIGN_SHIFT;
    let v_align = if v_raw == (Rsf1VAlign::Top as u16) {
        "top"
    } else if v_raw == (Rsf1VAlign::Bottom as u16) {
        "bottom"
    } else {
        "middle"
    };

    let w = f64::from(cell.w_px);
    let h = f64::from(cell.h_px);
    css.push_str("width:");
    push_f2(css, w);
    css.push_str("px;height:");
    push_f2(css, h);
    css.push_str("px;max-width:");
    push_f2(css, w);
    css.push_str("px;background-color:");
    push_argb_hex(css, cell.bg_argb, "#FFFFFF");
    css.push_str(";color:");
    push_argb_hex(css, cell.fg_argb, "#22252A");
    css.push_str(";font-size:");
    push_f2(css, font_px);
    css.push_str("px;line-height:1.45;padding:0 ");
    push_f2(css, pad_x);
    css.push_str("px 0 ");
    push_f2(css, pad_left);
    css.push_str("px;text-align:");
    css.push_str(h_align);
    css.push_str(";vertical-align:");
    css.push_str(v_align);
    css.push_str(if (cell.style_flags & STYLE_FLAG_WRAP) != 0 {
        ";white-space:pre-wrap;overflow-wrap:anywhere"
    } else if cell.text_room.is_some() {
        ";white-space:nowrap;overflow:visible"
    } else {
        ";white-space:nowrap;overflow-wrap:normal;overflow:hidden;text-overflow:clip"
    });

    if let Some(fam) = font_family {
        let mut clean = String::new();
        for c in fam.chars() {
            if !matches!(c, '"' | '\'' | ';' | '<' | '>' | '\\') && !c.is_control() {
                clean.push(c);
            }
        }
        let trimmed = clean.trim();
        if !trimmed.is_empty() {
            css.push_str(";font-family:'");
            css.push_str(trimmed);
            css.push_str("',var(--rs-print-font)");
        }
    }
    if (cell.style_flags & STYLE_FLAG_BOLD) != 0 {
        css.push_str(";font-weight:700");
    }
    if (cell.style_flags & STYLE_FLAG_ITALIC) != 0 {
        css.push_str(";font-style:italic");
    }
    let ul = (cell.style_flags & STYLE_FLAG_UNDERLINE) != 0;
    let st = (cell.style_flags & STYLE_FLAG_STRIKE) != 0;
    if ul && st {
        css.push_str(";text-decoration:underline line-through");
    } else if ul {
        css.push_str(";text-decoration:underline");
    } else if st {
        css.push_str(";text-decoration:line-through");
    }

    for (prop, edge) in [
        (";border-top:", cell.borders.top),
        (";border-right:", cell.borders.right),
        (";border-bottom:", cell.borders.bottom),
        (";border-left:", cell.borders.left),
    ] {
        css.push_str(prop);
        push_border_edge_css(css, edge, grid_border);
    }
}

#[cold]
#[inline(never)]
fn push_border_edge_css(out: &mut String, edge: BorderEdge, fallback: &str) {
    if edge.is_none() || edge.style == BorderStyle::None {
        out.push_str(fallback);
        return;
    }
    out.push_str(match edge.style {
        BorderStyle::Medium => "1.5px solid ",
        BorderStyle::Thick => "2.5px solid ",
        BorderStyle::Dashed | BorderStyle::MediumDashed => "1px dashed ",
        BorderStyle::Dotted | BorderStyle::Hair => "1px dotted ",
        BorderStyle::Double => "3px double ",
        _ => "1px solid ",
    });
    match edge.color_argb.filter(|&c| (c >> 24) != 0) {
        Some(c) => push_argb_hex(out, c, "#22252A"),
        None => out.push_str("#22252A"),
    }
}

#[cold]
#[inline(never)]
fn append_checkbox_svg(out: &mut String, checked: bool, scale: f32) {
    let box_px = (14.0 * scale).round().max(10.0) as u32;
    out.push_str("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"");
    push_u32(out, box_px);
    out.push_str("\" height=\"");
    push_u32(out, box_px);
    if checked {
        out.push_str("\" viewBox=\"0 0 16 16\" aria-label=\"TRUE\"><rect x=\"1\" y=\"1\" width=\"14\" height=\"14\" rx=\"3\" fill=\"#1D6AD0\" stroke=\"#1D6AD0\" stroke-width=\"1\"/><path d=\"M4.2 8.3 6.8 11 11.8 5.2\" fill=\"none\" stroke=\"#FFFFFF\" stroke-width=\"1.8\" stroke-linecap=\"round\" stroke-linejoin=\"round\"/></svg>");
    } else {
        out.push_str("\" viewBox=\"0 0 16 16\" aria-label=\"FALSE\"><rect x=\"1\" y=\"1\" width=\"14\" height=\"14\" rx=\"3\" fill=\"#FFFFFF\" stroke=\"#8F8980\" stroke-width=\"1.2\"/></svg>");
    }
}

/* ============================================================================
 * Vector Drawings Overlay (Pictures, OOXML Shapes, Connectors, Placeholders)
 * ============================================================================ */

struct ResolvedPrintDrawing<'a> {
    sheet: SheetId,
    drawing: &'a SheetDrawing,
    x_px: f64,
    y_px: f64,
    w_px: f64,
    h_px: f64,
    from_row: u32,
    from_col: u32,
    to_row: Option<u32>,
    to_col: Option<u32>,
}

struct DrawingPrintBand {
    left_px: f64,
    top_px: f64,
    width_px: f64,
    height_px: f64,
    content_x1: f64,
    content_y1: f64,
    content_x2: f64,
    content_y2: f64,
    is_repeated_x: bool,
    is_repeated_y: bool,
    max_rep_col: i64,
    max_rep_row: i64,
}

#[cold]
#[inline(never)]
fn resolve_print_drawings<'a>(
    sheet: &'a SheetStore,
    spatial: &ViewportSpatialIndex,
) -> Vec<ResolvedPrintDrawing<'a>> {
    let mut order: Vec<usize> = (0..sheet.drawings.len()).collect();
    for k in 1..order.len() {
        let cur = order[k];
        let cur_key = (sheet.drawings[cur].z_order, cur);
        let mut j = k;
        while j > 0 && (sheet.drawings[order[j - 1]].z_order, order[j - 1]) > cur_key {
            order[j] = order[j - 1];
            j -= 1;
        }
        order[j] = cur;
    }
    let mut out = Vec::with_capacity(order.len());
    for i in order {
        let d = &sheet.drawings[i];
        if d.hidden {
            continue;
        }
        let is_conn = matches!(d.kind, DrawingKind::Connector { .. });
        let Some((mut x_px, mut y_px, mut w_px, mut h_px, from_row, from_col, to_row, to_col)) =
            resolve_anchor_geom(sheet, spatial, d, is_conn)
        else {
            continue;
        };
        if let Some([u0, v0, uw, vh]) = d.group_sub_rect {
            let (gx, gy, gw, gh) = (x_px, y_px, w_px, h_px);
            x_px = gx + f64::from(u0) * gw;
            y_px = gy + f64::from(v0) * gh;
            w_px = (f64::from(uw) * gw).max(0.0);
            h_px = (f64::from(vh) * gh).max(0.0);
            if (is_conn && w_px < 0.5 && h_px < 0.5) || (!is_conn && (w_px < 0.5 || h_px < 0.5)) {
                continue;
            }
        }
        out.push(ResolvedPrintDrawing { sheet: sheet.id, drawing: d, x_px, y_px, w_px, h_px, from_row, from_col, to_row, to_col });
    }
    out
}

#[cold]
#[inline(never)]
#[allow(clippy::type_complexity)]
fn resolve_anchor_geom(
    sheet: &SheetStore,
    spatial: &ViewportSpatialIndex,
    d: &SheetDrawing,
    is_conn: bool,
) -> Option<(f64, f64, f64, f64, u32, u32, Option<u32>, Option<u32>)> {
    let col_off = |c: u32| -> f64 {
        let len = sheet.cols.len();
        if c <= len {
            spatial.col_offset_px(c) as f64
        } else {
            (spatial.col_offset_px(len) as f64) + f64::from(c - len) * f64::from(sheet.cols.default_size_px())
        }
    };
    let row_off = |r: u32| -> f64 {
        let len = sheet.rows.len();
        if r <= len {
            spatial.row_offset_px(r) as f64
        } else {
            (spatial.row_offset_px(len) as f64) + f64::from(r - len) * f64::from(sheet.rows.default_size_px())
        }
    };
    let col_w = |c: u32| -> f64 {
        if c < sheet.cols.len() { f64::from(spatial.col_width_px(c)) } else { f64::from(sheet.cols.default_size_px()) }
    };
    let row_h = |r: u32| -> f64 {
        if r < sheet.rows.len() { f64::from(spatial.row_height_px(r)) } else { f64::from(sheet.rows.default_size_px()) }
    };
    let clamp_emu = |emu: i64, span: f64| -> f64 {
        if span <= 0.0 { 0.0 } else { (emu as f64 / EMU_PER_PX).clamp(0.0, span) }
    };
    let valid_dim = |w: f64, h: f64| if is_conn { w >= 0.5 || h >= 0.5 } else { w >= 0.5 && h >= 0.5 };

    match d.anchor {
        DrawingAnchor::TwoCell { from, to, .. } => {
            let (fr, tr, fc, tc) = (sheet.rows.index_of(from.row), sheet.rows.index_of(to.row), sheet.cols.index_of(from.col), sheet.cols.index_of(to.col));
            let (r1, or1, r2, or2) = match (fr, tr) {
                (Some(a), Some(b)) => (a, from.row_off_emu, b, to.row_off_emu),
                (None, Some(b)) => (d.initial_anchor_coords.map_or(0, |i| i.from_row).min(b), 0, b, to.row_off_emu),
                (Some(a), None) => (a, from.row_off_emu, a.saturating_add(1).min(sheet.rows.len()), 0),
                (None, None) => return None,
            };
            let (c1, oc1, c2, oc2) = match (fc, tc) {
                (Some(a), Some(b)) => (a, from.col_off_emu, b, to.col_off_emu),
                (None, Some(b)) => (d.initial_anchor_coords.map_or(0, |i| i.from_col).min(b), 0, b, to.col_off_emu),
                (Some(a), None) => (a, from.col_off_emu, a.saturating_add(1).min(sheet.cols.len()), 0),
                (None, None) => return None,
            };
            let (x1, y1) = (col_off(c1) + clamp_emu(oc1, col_w(c1)), row_off(r1) + clamp_emu(or1, row_h(r1)));
            let (x2, y2) = (col_off(c2) + clamp_emu(oc2, col_w(c2)), row_off(r2) + clamp_emu(or2, row_h(r2)));
            let (w_px, h_px) = ((x2 - x1).abs(), (y2 - y1).abs());
            let (lo_r, hi_r, lo_c, hi_c) = (r1.min(r2), r1.max(r2), c1.min(c2), c1.max(c2));
            if !valid_dim(w_px, h_px)
                || (is_conn && ((lo_r..=hi_r).all(|r| spatial.is_row_hidden(r)) || (lo_c..=hi_c).all(|c| spatial.is_col_hidden(c))))
            {
                return None;
            }
            Some((x1.min(x2), y1.min(y2), w_px, h_px, lo_r, lo_c, Some(hi_r), Some(hi_c)))
        }
        DrawingAnchor::OneCell { from, ext_cx_emu, ext_cy_emu } => {
            let ((fr, off_r), (fc, off_c)) = d.one_cell_origin(from, sheet);
            if spatial.is_row_hidden(fr) || spatial.is_col_hidden(fc) {
                return None;
            }
            let (w_px, h_px) = ((ext_cx_emu as f64 / EMU_PER_PX).max(0.0), (ext_cy_emu as f64 / EMU_PER_PX).max(0.0));
            if !valid_dim(w_px, h_px) {
                return None;
            }
            Some((col_off(fc) + clamp_emu(off_c, col_w(fc)), row_off(fr) + clamp_emu(off_r, row_h(fr)), w_px, h_px, fr, fc, None, None))
        }
        DrawingAnchor::Absolute { x_emu, y_emu, cx_emu, cy_emu } => {
            let (x_px, y_px) = ((x_emu as f64 / EMU_PER_PX).max(0.0), (y_emu as f64 / EMU_PER_PX).max(0.0));
            let (w_px, h_px) = ((cx_emu as f64 / EMU_PER_PX).max(0.0), (cy_emu as f64 / EMU_PER_PX).max(0.0));
            if !valid_dim(w_px, h_px) {
                return None;
            }
            Some((x_px, y_px, w_px, h_px, spatial.row_at_y(y_px).0, spatial.col_at_x(x_px).0, None, None))
        }
    }
}

#[cold]
#[inline(never)]
fn render_page_drawings_html(
    out: &mut String,
    spatial: &ViewportSpatialIndex,
    drawings: &[ResolvedPrintDrawing<'_>],
    page: &PageSlice,
    black_and_white: bool,
    media_resolver: Option<&MediaBytesResolver<'_>>,
    media_uri_cache: &mut HashMap<MediaId, Option<String>>,
) {
    let scale = f64::from(page.scale);
    let col_span = |cols: &[u32]| -> Option<(f64, f64, f64)> {
        let (&first, &last) = (cols.first()?, cols.last()?);
        let start = spatial.col_offset_px(first) as f64;
        let end = (spatial.col_offset_px(last) + u64::from(spatial.col_width_px(last))) as f64;
        Some((start, end, cols.iter().map(|&c| f64::from(spatial.col_width_px(c))).sum()))
    };
    let row_span = |rows: &[u32]| -> Option<(f64, f64, f64)> {
        let (&first, &last) = (rows.first()?, rows.last()?);
        let start = spatial.row_offset_px(first) as f64;
        let end = (spatial.row_offset_px(last) + u64::from(spatial.row_height_px(last))) as f64;
        Some((start, end, rows.iter().map(|&r| f64::from(spatial.row_height_px(r))).sum()))
    };

    let (rep_x, body_x) = (col_span(&page.repeated_cols), col_span(&page.body_cols));
    let (rep_y, body_y) = (row_span(&page.repeated_rows), row_span(&page.body_rows));
    let head_w = if page.print_headings { f64::from(PRINT_ROW_HEADING_WIDTH_PX) * scale } else { 0.0 };
    let head_h = if page.print_headings { f64::from(PRINT_COL_HEADING_HEIGHT_PX) * scale } else { 0.0 };
    let (rep_w, rep_h) = (rep_x.map_or(0.0, |(_, _, t)| t * scale), rep_y.map_or(0.0, |(_, _, t)| t * scale));
    let max_rep_col = page.repeated_cols.last().map_or(-1_i64, |&c| i64::from(c));
    let max_rep_row = page.repeated_rows.last().map_or(-1_i64, |&r| i64::from(r));

    let mut bands = Vec::with_capacity(4);
    for (is_rx, x_opt, lx) in [(true, rep_x, head_w), (false, body_x, head_w + rep_w)] {
        for (is_ry, y_opt, ty) in [(true, rep_y, head_h), (false, body_y, head_h + rep_h)] {
            if let (Some((x1, x2, tx)), Some((y1, y2, ty_sum))) = (x_opt, y_opt) {
                bands.push(DrawingPrintBand {
                    left_px: lx,
                    top_px: ty,
                    width_px: tx * scale,
                    height_px: ty_sum * scale,
                    content_x1: x1,
                    content_y1: y1,
                    content_x2: x2,
                    content_y2: y2,
                    is_repeated_x: is_rx,
                    is_repeated_y: is_ry,
                    max_rep_col,
                    max_rep_row,
                });
            }
        }
    }

    for band in &bands {
        if band.width_px <= 0.0 || band.height_px <= 0.0 {
            continue;
        }
        let mut band_items = String::new();
        for (idx, item) in drawings.iter().enumerate() {
            if (band.is_repeated_y && item.y_px >= band.content_y2 && i64::from(item.from_row) > band.max_rep_row)
                || (!band.is_repeated_y && band.max_rep_row >= 0 && item.y_px + item.h_px <= band.content_y1 && i64::from(item.to_row.unwrap_or(item.from_row)) <= band.max_rep_row)
                || (band.is_repeated_x && item.x_px >= band.content_x2 && i64::from(item.from_col) > band.max_rep_col)
                || (!band.is_repeated_x && band.max_rep_col >= 0 && item.x_px + item.w_px <= band.content_x1 && i64::from(item.to_col.unwrap_or(item.from_col)) <= band.max_rep_col)
            {
                continue;
            }
            let (rot_deg, pad) = match &item.drawing.kind {
                DrawingKind::Picture { rot_deg, .. } | DrawingKind::Shape { rot_deg, .. } => (f64::from(*rot_deg), 0.0),
                DrawingKind::Connector { rot_deg, stroke_width_px, .. } => (f64::from(*rot_deg), (f64::from(*stroke_width_px) * 2.0).max(4.0)),
                DrawingKind::Placeholder { .. } => (0.0, 0.0),
            };
            let (ax1, ay1, ax2, ay2) = rotated_aabb(item.x_px, item.y_px, item.w_px, item.h_px, rot_deg);
            if ax2 + pad <= band.content_x1 || ax1 - pad >= band.content_x2 || ay2 + pad <= band.content_y1 || ay1 - pad >= band.content_y2 {
                continue;
            }
            render_single_drawing_html(&mut band_items, item, band, scale, idx + 1, black_and_white, media_resolver, media_uri_cache);
        }
        if !band_items.is_empty() {
            out.push_str("<div class=\"rs-print-drawings\" style=\"position:absolute;left:");
            push_f2(out, band.left_px);
            out.push_str("px;top:");
            push_f2(out, band.top_px);
            out.push_str("px;width:");
            push_f2(out, band.width_px);
            out.push_str("px;height:");
            push_f2(out, band.height_px);
            out.push_str("px;overflow:hidden;pointer-events:none;\">");
            out.push_str(&band_items);
            out.push_str("</div>");
        }
    }
}

#[cold]
#[inline(never)]
fn rotated_aabb(x: f64, y: f64, w: f64, h: f64, rot_deg: f64) -> (f64, f64, f64, f64) {
    let rem = rot_deg % 360.0;
    if rem.abs() < 1e-3 {
        return (x, y, x + w, y + h);
    }
    let rad = rem.to_radians();
    let (cos, sin) = (rad.cos().abs(), rad.sin().abs());
    let (nw, nh) = (w * cos + h * sin, w * sin + h * cos);
    let (cx, cy) = (x + w * 0.5, y + h * 0.5);
    (cx - nw * 0.5, cy - nh * 0.5, cx + nw * 0.5, cy + nh * 0.5)
}

#[cold]
#[inline(never)]
fn push_abs_box_style(out: &mut String, left: f64, top: f64, w: f64, h: f64, z_index: usize) {
    out.push_str("position:absolute;left:");
    push_f2(out, left);
    out.push_str("px;top:");
    push_f2(out, top);
    out.push_str("px;width:");
    push_f2(out, w);
    out.push_str("px;height:");
    push_f2(out, h);
    out.push_str("px;z-index:");
    push_u32(out, z_index as u32);
    out.push(';');
}

#[cold]
#[inline(never)]
fn push_transform_css(out: &mut String, rot_deg: f64, flip_h: bool, flip_v: bool) {
    let has_rot = (rot_deg % 360.0).abs() > 1e-3;
    if !has_rot && !flip_h && !flip_v {
        return;
    }
    out.push_str("transform:");
    let mut sp = false;
    if has_rot {
        out.push_str("rotate(");
        push_f2(out, rot_deg);
        out.push_str("deg)");
        sp = true;
    }
    if flip_h {
        if sp { out.push(' '); }
        out.push_str("scaleX(-1)");
        sp = true;
    }
    if flip_v {
        if sp { out.push(' '); }
        out.push_str("scaleY(-1)");
    }
    out.push_str(";transform-origin:center center;");
}

#[cold]
#[inline(never)]
#[allow(clippy::too_many_arguments)]
fn render_single_drawing_html(
    out: &mut String,
    item: &ResolvedPrintDrawing<'_>,
    band: &DrawingPrintBand,
    scale: f64,
    z_index: usize,
    black_and_white: bool,
    media_resolver: Option<&MediaBytesResolver<'_>>,
    media_uri_cache: &mut HashMap<MediaId, Option<String>>,
) {
    let left_px = (item.x_px - band.content_x1) * scale;
    let top_px = (item.y_px - band.content_y1) * scale;
    let w_px = item.w_px * scale;
    let h_px = item.h_px * scale;
    let id = item.drawing.id;

    match &item.drawing.kind {
        DrawingKind::Picture { media_id, crop_ltrb, rot_deg, flip_h, flip_v, name, .. } => {
            let uri_opt = media_uri_cache.entry(*media_id).or_insert_with(|| {
                let (mime, bytes) = media_resolver?(*media_id)?;
                if bytes.is_empty() { return None; }
                let eff_mime = if mime == MediaMime::Unknown { MediaMime::detect_magic(&bytes) } else { mime };
                if !eff_mime.is_browser_renderable() { return None; }
                let mut uri = String::from("data:");
                uri.push_str(eff_mime.as_mime_str());
                uri.push_str(";base64,");
                encode_base64_into(&mut uri, &bytes);
                Some(uri)
            });
            if let Some(ref data_uri) = *uri_opt {
                out.push_str("<div class=\"rs-print-drawing rs-print-picture\" data-drawing-id=\"");
                push_u32(out, id);
                out.push_str("\" data-media-id=\"");
                push_u32(out, media_id.0);
                out.push_str("\" style=\"");
                push_abs_box_style(out, left_px, top_px, w_px, h_px, z_index);
                out.push_str("overflow:hidden;");
                if black_and_white {
                    out.push_str("filter:grayscale(100%);");
                }
                push_transform_css(out, f64::from(*rot_deg), *flip_h, *flip_v);
                out.push_str("\"><img src=\"");
                out.push_str(data_uri);
                out.push_str("\" alt=\"");
                push_esc(out, name.trim());
                out.push_str("\" style=\"");
                push_picture_crop_css(out, *crop_ltrb);
                out.push_str("\"/></div>");
            } else {
                append_placeholder_html(out, id, "picture", left_px, top_px, w_px, h_px, z_index, f64::from(*rot_deg), "IMAGE", Some(name.trim()).filter(|s| !s.is_empty()), scale);
            }
        }
        DrawingKind::Connector { prst_geom, stroke_argb, stroke_width_px, rot_deg, flip_h, flip_v } => {
            append_connector_html(out, id, prst_geom, *stroke_argb, f64::from(*stroke_width_px), f64::from(*rot_deg), *flip_h, *flip_v, left_px, top_px, w_px, h_px, z_index, scale, black_and_white);
        }
        DrawingKind::Shape { prst_geom, text, fill_argb, stroke_argb, stroke_width_px, font_argb, font_size_pt, bold, h_align, v_align, rot_deg, flip_h, flip_v } => {
            let geom = prst_geom.trim().to_ascii_lowercase();
            if geom == "line" || geom == "straightconnector1" {
                append_connector_html(out, id, &geom, *stroke_argb, f64::from(*stroke_width_px), f64::from(*rot_deg), *flip_h, *flip_v, left_px, top_px, w_px, h_px, z_index, scale, black_and_white);
                return;
            }
            out.push_str("<div class=\"rs-print-drawing rs-print-shape\" data-drawing-id=\"");
            push_u32(out, id);
            out.push_str("\" data-shape-geom=\"");
            push_esc(out, &geom);
            out.push_str("\" style=\"");
            push_abs_box_style(out, left_px, top_px, w_px, h_px, z_index);
            push_transform_css(out, f64::from(*rot_deg), false, false);
            out.push_str("\">");
            push_svg_open(out, w_px, h_px, true);
            if *flip_h || *flip_v {
                out.push_str("<g transform=\"translate(");
                push_f2(out, w_px * 0.5);
                out.push(' ');
                push_f2(out, h_px * 0.5);
                out.push_str(") scale(");
                out.push_str(if *flip_h { "-1 " } else { "1 " });
                out.push_str(if *flip_v { "-1" } else { "1" });
                out.push_str(") translate(");
                push_f2(out, -w_px * 0.5);
                out.push(' ');
                push_f2(out, -h_px * 0.5);
                out.push_str(")\">");
            }
            let sw = if stroke_argb.is_some_and(|c| (c >> 24) != 0) { (f64::from(*stroke_width_px) * scale).max(0.75) } else { 0.0 };
            append_shape_svg_primitive(out, &geom, w_px, h_px, *fill_argb, *stroke_argb, sw, black_and_white);
            if *flip_h || *flip_v {
                out.push_str("</g>");
            }
            out.push_str("</svg>");

            if !text.is_empty() {
                let ha = h_align.as_str();
                let justify = match ha { "center" => "center", "right" => "flex-end", _ => "flex-start" };
                let align_items = match v_align.as_str() { "top" => "flex-start", "bottom" => "flex-end", _ => "center" };
                let font_px = ((f64::from(*font_size_pt) * scale * 96.0) / 72.0).max(7.0);
                let pad_x = (6.0 * scale).min(w_px * 0.08).max(2.0);
                let pad_y = (4.0 * scale).min(h_px * 0.08).max(1.0);
                out.push_str("<div class=\"rs-print-shape-text\" style=\"position:absolute;inset:0;display:flex;justify-content:");
                out.push_str(justify);
                out.push_str(";align-items:");
                out.push_str(align_items);
                out.push_str(";padding:");
                push_f2(out, pad_y);
                out.push_str("px ");
                push_f2(out, pad_x);
                out.push_str("px;color:");
                if black_and_white {
                    out.push_str("#000000");
                } else if let Some(fc) = font_argb.filter(|&c| (c >> 24) != 0) {
                    push_argb_hex(out, fc, "#22252A");
                } else if let Some(bg) = fill_argb.filter(|&c| (c >> 24) != 0) {
                    let (_, r, g, b) = unpack_argb(bg);
                    let lum = (0.2126 * f64::from(r) + 0.7152 * f64::from(g) + 0.0722 * f64::from(b)) / 255.0;
                    out.push_str(if lum > 0.52 { "#22252A" } else { "#FFFFFF" });
                } else {
                    out.push_str("#22252A");
                }
                out.push_str(";font-size:");
                push_f2(out, font_px);
                out.push_str("px;font-weight:");
                out.push_str(if *bold { "700" } else { "400" });
                out.push_str(";line-height:1.45;text-align:");
                out.push_str(ha);
                out.push_str(";white-space:pre-wrap;overflow-wrap:break-word;overflow:hidden;\"><span>");
                push_esc(out, text);
                out.push_str("</span></div>");
            }
            out.push_str("</div>");
        }
        DrawingKind::Placeholder { kind_label, title } => {
            // The user interface finds charts by this and draws them in place of the frame.
            let kind = match &item.drawing.chart {
                Some(_) => format!("chart-{}", item.sheet.0),
                None => "placeholder".to_string(),
            };
            append_placeholder_html(out, id, &kind, left_px, top_px, w_px, h_px, z_index, 0.0, kind_label, title.as_deref(), scale);
        }
    }
}

#[cold]
#[inline(never)]
fn push_svg_open(out: &mut String, w: f64, h: f64, abs_inset: bool) {
    out.push_str("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"");
    push_f2(out, w);
    out.push_str("\" height=\"");
    push_f2(out, h);
    out.push_str("\" viewBox=\"0 0 ");
    push_f2(out, w);
    out.push(' ');
    push_f2(out, h);
    out.push_str(if abs_inset {
        "\" style=\"position:absolute;inset:0;display:block;overflow:visible;\">"
    } else {
        "\" style=\"display:block;overflow:visible;\">"
    });
}

#[cold]
#[inline(never)]
fn push_points_list(out: &mut String, pts: &[(f64, f64)]) {
    for (i, &(x, y)) in pts.iter().enumerate() {
        if i > 0 { out.push(' '); }
        push_f2(out, x);
        out.push(',');
        push_f2(out, y);
    }
}

#[cold]
#[inline(never)]
#[allow(clippy::too_many_arguments)]
fn append_connector_html(
    out: &mut String,
    id: u32,
    prst_geom: &str,
    stroke_argb: Option<u32>,
    stroke_width_px: f64,
    rot_deg: f64,
    flip_h: bool,
    flip_v: bool,
    left_px: f64,
    top_px: f64,
    w_px: f64,
    h_px: f64,
    z_index: usize,
    scale: f64,
    black_and_white: bool,
) {
    let geom = prst_geom.trim().to_ascii_lowercase();
    let sw = (stroke_width_px.max(1.0) * scale).max(0.75);
    let pad = (sw * 2.0).max(4.0);
    let svg_w = (w_px + pad * 2.0).max(pad * 2.0);
    let svg_h = (h_px + pad * 2.0).max(pad * 2.0);
    let (x1, y1, x2, y2) = (pad, pad, pad + w_px, pad + h_px);

    out.push_str("<div class=\"rs-print-drawing rs-print-connector\" data-drawing-id=\"");
    push_u32(out, id);
    out.push_str("\" style=\"");
    push_abs_box_style(out, left_px - pad, top_px - pad, svg_w, svg_h, z_index);
    push_transform_css(out, rot_deg, flip_h, flip_v);
    out.push_str("\">");
    push_svg_open(out, svg_w, svg_h, false);

    let (mx, my) = ((x1 + x2) * 0.5, (y1 + y2) * 0.5);
    if geom.starts_with("curvedconnector") {
        out.push_str("<path d=\"M ");
        push_f2(out, x1); out.push(' '); push_f2(out, y1);
        out.push_str(" Q ");
        push_f2(out, mx); out.push(' '); push_f2(out, y1); out.push(' '); push_f2(out, mx); out.push(' '); push_f2(out, my);
        out.push_str(" Q ");
        push_f2(out, mx); out.push(' '); push_f2(out, y2); out.push(' '); push_f2(out, x2); out.push(' '); push_f2(out, y2);
        out.push_str("\" fill=\"none\"");
    } else if geom.starts_with("bentconnector") {
        out.push_str("<polyline points=\"");
        if geom == "bentconnector2" {
            push_points_list(out, &[(x1, y1), (x2, y1), (x2, y2)]);
        } else if w_px >= h_px {
            push_points_list(out, &[(x1, y1), (mx, y1), (mx, y2), (x2, y2)]);
        } else {
            push_points_list(out, &[(x1, y1), (x1, my), (x2, my), (x2, y2)]);
        }
        out.push_str("\" fill=\"none\"");
    } else {
        out.push_str("<line x1=\"");
        push_f2(out, x1); out.push_str("\" y1=\""); push_f2(out, y1);
        out.push_str("\" x2=\""); push_f2(out, x2); out.push_str("\" y2=\""); push_f2(out, y2);
        out.push('"');
    }
    out.push_str(" stroke=\"");
    if black_and_white {
        out.push_str("#000000");
    } else if let Some(c) = stroke_argb.filter(|&c| (c >> 24) != 0) {
        push_argb_hex(out, c, "#22252A");
    } else {
        out.push_str("#22252A");
    }
    out.push_str("\" stroke-width=\"");
    push_f2(out, sw);
    out.push_str("\" stroke-linecap=\"round\" stroke-linejoin=\"round\"/></svg></div>");
}

#[cold]
#[inline(never)]
#[allow(clippy::too_many_arguments)]
fn append_placeholder_html(
    out: &mut String,
    id: u32,
    kind: &str,
    left_px: f64,
    top_px: f64,
    w_px: f64,
    h_px: f64,
    z_index: usize,
    rot_deg: f64,
    badge: &str,
    title: Option<&str>,
    scale: f64,
) {
    let compact = w_px < 56.0 || h_px < 30.0;
    let badge_font = ((if compact { 8.0 } else { 10.0 }) * scale).max(7.0);
    out.push_str("<div class=\"rs-print-drawing rs-print-placeholder\" data-drawing-id=\"");
    push_u32(out, id);
    out.push_str("\" data-drawing-kind=\"");
    out.push_str(kind);
    out.push_str("\" style=\"");
    push_abs_box_style(out, left_px, top_px, w_px, h_px, z_index);
    out.push_str("background:#F6F3EF;border:1px dashed #8F8980;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px;overflow:hidden;padding:2px;");
    push_transform_css(out, rot_deg, false, false);
    out.push_str("\"><span class=\"rs-print-badge\" style=\"display:inline-block;padding:");
    out.push_str(if compact { "1px 4px" } else { "2px 7px" });
    out.push_str(";background:#FFFFFF;border:0.75px solid #D8D2C9;border-radius:4px;font-size:");
    push_f2(out, badge_font);
    out.push_str("px;font-weight:600;color:#4A4F56;line-height:1.2;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;\">");
    push_esc(out, badge);
    out.push_str("</span>");
    if let Some(t) = title.map(str::trim).filter(|s| !s.is_empty()) {
        if !compact && h_px >= 42.0 && w_px >= 56.0 {
            out.push_str("<span style=\"font-size:");
            push_f2(out, (9.5 * scale).max(7.0));
            out.push_str("px;color:#565B62;line-height:1.25;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;\">");
            push_esc(out, t);
            out.push_str("</span>");
        }
    }
    out.push_str("</div>");
}

#[cold]
#[inline(never)]
fn push_picture_crop_css(out: &mut String, crop: Option<[f32; 4]>) {
    let Some([l, t, r, b]) = crop else {
        out.push_str("position:absolute;left:0;top:0;width:100%;height:100%;display:block;object-fit:fill;");
        return;
    };
    let (l, t, r, b) = (f64::from(l), f64::from(t), f64::from(r), f64::from(b));
    if l == 0.0 && t == 0.0 && r == 0.0 && b == 0.0 {
        out.push_str("position:absolute;left:0;top:0;width:100%;height:100%;display:block;object-fit:fill;");
        return;
    }
    let (vis_w, vis_h) = (1.0 - l - r, 1.0 - t - b);
    if vis_w <= 0.001 || vis_h <= 0.001 {
        out.push_str("display:none;");
        return;
    }
    out.push_str("position:absolute;max-width:none;width:");
    push_f2(out, 100.0 / vis_w);
    out.push_str("%;height:");
    push_f2(out, 100.0 / vis_h);
    out.push_str("%;left:");
    push_f2(out, (-l / vis_w) * 100.0);
    out.push_str("%;top:");
    push_f2(out, (-t / vis_h) * 100.0);
    out.push_str("%;display:block;");
}

#[cold]
#[inline(never)]
#[allow(clippy::too_many_arguments)]
fn append_shape_svg_primitive(
    out: &mut String,
    geom: &str,
    w: f64,
    h: f64,
    fill_argb: Option<u32>,
    stroke_argb: Option<u32>,
    sw: f64,
    black_and_white: bool,
) {
    let push_attrs = |o: &mut String| {
        o.push_str(" fill=\"");
        if let Some(fc) = fill_argb.filter(|&c| (c >> 24) != 0) {
            if black_and_white { o.push_str("#FFFFFF"); } else { push_argb_hex(o, fc, "none"); }
        } else {
            o.push_str("none");
        }
        o.push('"');
        if let Some(sc) = stroke_argb.filter(|&c| (c >> 24) != 0) {
            if sw > 0.0 {
                o.push_str(" stroke=\"");
                if black_and_white { o.push_str("#000000"); } else { push_argb_hex(o, sc, "none"); }
                o.push_str("\" stroke-width=\"");
                push_f2(o, sw);
                o.push_str("\" stroke-linejoin=\"round\"");
            }
        }
        o.push_str("/>");
    };

    let (hx, hy) = (w * 0.5, h * 0.5);
    match geom {
        "ellipse" | "oval" | "circle" => {
            out.push_str("<ellipse cx=\""); push_f2(out, hx);
            out.push_str("\" cy=\""); push_f2(out, hy);
            out.push_str("\" rx=\""); push_f2(out, hx);
            out.push_str("\" ry=\""); push_f2(out, hy);
            out.push('"');
            push_attrs(out);
        }
        "roundrect" | "round1rect" | "round2samerect" | "round2diagrect" | "wedgeroundrectcallout" => {
            let r = (w.min(h) * 0.16).min(18.0);
            out.push_str("<rect x=\"0\" y=\"0\" width=\""); push_f2(out, w);
            out.push_str("\" height=\""); push_f2(out, h);
            out.push_str("\" rx=\""); push_f2(out, r);
            out.push_str("\" ry=\""); push_f2(out, r);
            out.push('"');
            push_attrs(out);
        }
        "diamond" | "flowchartdecision"
        | "triangle" | "isoscelestriangle"
        | "rttriangle"
        | "parallelogram" | "flowchartinputoutput"
        | "trapezoid"
        | "pentagon" | "homeplate"
        | "chevron"
        | "hexagon"
        | "octagon"
        | "rightarrow"
        | "leftarrow" => {
            out.push_str("<polygon points=\"");
            match geom {
                "diamond" | "flowchartdecision" => push_points_list(out, &[(hx, 0.0), (w, hy), (hx, h), (0.0, hy)]),
                "triangle" | "isoscelestriangle" => push_points_list(out, &[(hx, 0.0), (w, h), (0.0, h)]),
                "rttriangle" => push_points_list(out, &[(0.0, 0.0), (w, h), (0.0, h)]),
                "parallelogram" | "flowchartinputoutput" => {
                    let sk = (w * 0.2).min(h * 0.35);
                    push_points_list(out, &[(sk, 0.0), (w, 0.0), (w - sk, h), (0.0, h)]);
                }
                "trapezoid" => {
                    let ins = (w * 0.2).min(h * 0.35);
                    push_points_list(out, &[(ins, 0.0), (w - ins, 0.0), (w, h), (0.0, h)]);
                }
                "pentagon" | "homeplate" => {
                    let xt = w - (w * 0.25).min(hy);
                    push_points_list(out, &[(0.0, 0.0), (xt, 0.0), (w, hy), (xt, h), (0.0, h)]);
                }
                "chevron" => {
                    let tip = (w * 0.25).min(hy);
                    push_points_list(out, &[(0.0, 0.0), (w - tip, 0.0), (w, hy), (w - tip, h), (0.0, h), (tip, hy)]);
                }
                "hexagon" => {
                    let d = w * 0.25;
                    push_points_list(out, &[(d, 0.0), (w - d, 0.0), (w, hy), (w - d, h), (d, h), (0.0, hy)]);
                }
                "octagon" => {
                    let d = w.min(h) * 0.29;
                    push_points_list(out, &[(d, 0.0), (w - d, 0.0), (w, d), (w, h - d), (w - d, h), (d, h), (0.0, h - d), (0.0, d)]);
                }
                "rightarrow" => {
                    let (xh, si) = (w - (w * 0.42).min(h * 0.65), h * 0.25);
                    push_points_list(out, &[(0.0, si), (xh, si), (xh, 0.0), (w, hy), (xh, h), (xh, h - si), (0.0, h - si)]);
                }
                _ => {
                    let (hw, si) = ((w * 0.42).min(h * 0.65), h * 0.25);
                    push_points_list(out, &[(0.0, hy), (hw, 0.0), (hw, si), (w, si), (w, h - si), (hw, h - si), (hw, h)]);
                }
            }
            out.push('"');
            push_attrs(out);
        }
        _ => {
            out.push_str("<rect x=\"0\" y=\"0\" width=\""); push_f2(out, w);
            out.push_str("\" height=\""); push_f2(out, h);
            out.push('"');
            push_attrs(out);
        }
    }
}

#[cold]
#[inline(never)]
fn encode_base64_into(out: &mut String, bytes: &[u8]) {
    const TABLE: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    out.reserve(bytes.len().div_ceil(3) * 4);
    for chunk in bytes.chunks(3) {
        let b0 = u32::from(chunk[0]);
        let b1 = if chunk.len() > 1 { u32::from(chunk[1]) } else { 0 };
        let b2 = if chunk.len() > 2 { u32::from(chunk[2]) } else { 0 };
        let triple = (b0 << 16) | (b1 << 8) | b2;
        out.push(TABLE[((triple >> 18) & 0x3F) as usize] as char);
        out.push(TABLE[((triple >> 12) & 0x3F) as usize] as char);
        out.push(if chunk.len() > 1 { TABLE[((triple >> 6) & 0x3F) as usize] as char } else { '=' });
        out.push(if chunk.len() > 2 { TABLE[(triple & 0x3F) as usize] as char } else { '=' });
    }
}
