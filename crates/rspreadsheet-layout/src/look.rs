//! Render-only cell look overrides (`CellLook` & `CellLookProvider`, port of ReoGrid `ICellLookProvider.cs`)
//! and fast zero-mutation evaluator for worksheet `ConditionalFormatRule`s (`ColorScale`, `DataBar`,
//! `IconSet`, and `CellValue` highlights).

use std::cmp::Ordering;

use rspreadsheet_locale::{NumberCulture, excel_float_cmp, excel_float_eq};
use rspreadsheet_model::{
    CellBorders, CellValue, CfValueObject, ComparisonOperator, ConditionalFormatKind,
    ConditionalFormatRule, DxfStyle, IconSetKind, SheetStore, VisualRect, Workbook,
    excel_names_eq_ignore_case, parse_a1_cell, resolve_stable_range, unquote_sheet_name,
};

use crate::ink_map::{pack_argb, unpack_argb};

/// Bitflags representing additive font styles applied by a [`CellLook`] (`CellLook.AddStyles` in C#).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub struct AddedFontStyles(pub u8);

impl AddedFontStyles {
    pub const NONE: Self = Self(0);
    pub const BOLD: u8 = 1 << 0;
    pub const ITALIC: u8 = 1 << 1;
    pub const UNDERLINE: u8 = 1 << 2;
    pub const STRIKE: u8 = 1 << 3;

    #[inline]
    pub const fn new(bold: bool, italic: bool, underline: bool, strike: bool) -> Self {
        let mut bits = 0u8;
        if bold {
            bits |= Self::BOLD;
        }
        if italic {
            bits |= Self::ITALIC;
        }
        if underline {
            bits |= Self::UNDERLINE;
        }
        if strike {
            bits |= Self::STRIKE;
        }
        Self(bits)
    }

    #[inline]
    pub const fn bold(self) -> bool {
        (self.0 & Self::BOLD) != 0
    }

    #[inline]
    pub const fn italic(self) -> bool {
        (self.0 & Self::ITALIC) != 0
    }

    #[inline]
    pub const fn underline(self) -> bool {
        (self.0 & Self::UNDERLINE) != 0
    }

    #[inline]
    pub const fn strike(self) -> bool {
        (self.0 & Self::STRIKE) != 0
    }

    #[inline]
    pub const fn union(self, other: Self) -> Self {
        Self(self.0 | other.0)
    }
}

/// Render-only in-cell Data Bar decoration produced by conditional formatting.
#[derive(Clone, Copy, PartialEq, Debug, Default)]
pub struct DataBarLook {
    /// Normalized fill width ratio in `[0.0, 1.0]`.
    pub ratio: f32,
    /// Normalized zero-axis baseline position in `[0.0, 1.0]` within the cell's usable bar track
    /// (`0.0` = left edge for non-negative ranges, `1.0` = right edge for all-negative ranges,
    /// `|lo| / (hi - lo)` for mixed negative/positive ranges).
    pub axis_pos: f32,
    /// Bar fill color (`0xAARRGGBB`).
    pub fill_argb: u32,
    /// Optional bar border color (`0xAARRGGBB`).
    pub border_argb: Option<u32>,
    /// `true` when representing a negative value below the zero baseline.
    pub is_negative: bool,
}

/// Render-only Icon Set badge indicator produced by conditional formatting.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct IconSetBadge {
    pub kind: IconSetKind,
    /// Zero-based icon index within `kind` (`0..3`, `0..4`, or `0..5`).
    pub icon_index: u8,
}

/// Stack-allocated (`Copy`, 0 heap allocations) render-only appearance override for one cell.
///
/// Mirrors `unvell.ReoGrid.Rendering.CellLook` (`ICellLookProvider.cs`):
/// - `back_argb`: replaces the cell's fill color when alpha `> 0`.
/// - `text_argb`: replaces the cell's foreground ink when alpha `> 0`.
/// - `add_styles`: additive font flags OR'ed onto the cell's base style.
/// - `borders`: optional differential border overrides.
/// - `has_decoration`: `true` when `data_bar` or `icon` should be painted over background and under text.
/// - `text_indent_left_px`: pixels at 100% zoom reserved on the cell's left for an icon badge.
/// - `hide_text`: hides the cell's formatted value string (e.g. `show_value == false` DataBar/IconSet).
#[derive(Clone, Copy, PartialEq, Debug, Default)]
pub struct CellLook {
    pub back_argb: u32,
    pub text_argb: u32,
    pub add_styles: AddedFontStyles,
    pub borders: Option<CellBorders>,
    pub has_decoration: bool,
    pub text_indent_left_px: f32,
    pub hide_text: bool,
    pub data_bar: Option<DataBarLook>,
    pub icon: Option<IconSetBadge>,
}

impl CellLook {
    /// Width in logical pixels reserved on the left of a cell when an [`IconSetBadge`] is shown.
    pub const DEFAULT_ICON_INDENT_PX: f32 = 20.0;

    #[inline]
    pub const fn has_back_override(&self) -> bool {
        (self.back_argb >> 24) > 0
    }

    #[inline]
    pub const fn has_text_override(&self) -> bool {
        (self.text_argb >> 24) > 0
    }

    /// Layers a lower-priority [`CellLook`] underneath `self` without overwriting higher-priority overrides.
    pub fn merge_lower_priority(&mut self, lower: &Self) {
        if !self.has_back_override() && lower.has_back_override() {
            self.back_argb = lower.back_argb;
        }
        if !self.has_text_override() && lower.has_text_override() {
            self.text_argb = lower.text_argb;
        }
        self.add_styles = self.add_styles.union(lower.add_styles);
        match (&mut self.borders, lower.borders) {
            (Some(hi), Some(lo)) => {
                if hi.top.is_none() && !lo.top.is_none() {
                    hi.top = lo.top;
                }
                if hi.right.is_none() && !lo.right.is_none() {
                    hi.right = lo.right;
                }
                if hi.bottom.is_none() && !lo.bottom.is_none() {
                    hi.bottom = lo.bottom;
                }
                if hi.left.is_none() && !lo.left.is_none() {
                    hi.left = lo.left;
                }
            }
            (None, Some(lo)) => {
                self.borders = Some(lo);
            }
            _ => {}
        }
        if self.data_bar.is_none() && lower.data_bar.is_some() {
            self.data_bar = lower.data_bar;
            self.has_decoration = true;
        }
        if self.icon.is_none() && lower.icon.is_some() {
            self.icon = lower.icon;
            self.has_decoration = true;
            if lower.text_indent_left_px > self.text_indent_left_px {
                self.text_indent_left_px = lower.text_indent_left_px;
            }
        }
        if lower.has_decoration {
            self.has_decoration = true;
        }
        if lower.text_indent_left_px > self.text_indent_left_px {
            self.text_indent_left_px = lower.text_indent_left_px;
        }
        if lower.hide_text {
            self.hide_text = true;
        }
    }
}

/// View-only cell look provider trait (port of ReoGrid `ICellLookProvider`).
///
/// Called per visible cell (for merged regions: the merge's top-left anchor `(visual_row, visual_col)`).
/// Implementations must be pure and never mutate stored cell styles, values, or undo history.
pub trait CellLookProvider {
    fn try_get_look(&self, visual_row: u32, visual_col: u32) -> Option<CellLook>;
}

#[derive(Clone, Debug)]
enum PreparedOperand {
    Empty,
    Number(f64),
    Bool(bool),
    Text(String),
    Invalid,
}

#[derive(Clone, Debug)]
enum PreparedRuleKind {
    CellValue {
        operator: ComparisonOperator,
        op1: PreparedOperand,
        op2: Option<PreparedOperand>,
        dxf: DxfStyle,
    },
    ColorScale2 {
        min_val: f64,
        min_argb: u32,
        max_val: f64,
        max_argb: u32,
    },
    ColorScale3 {
        min_val: f64,
        min_argb: u32,
        mid_val: f64,
        mid_argb: u32,
        max_val: f64,
        max_argb: u32,
    },
    DataBar {
        min_val: f64,
        max_val: f64,
        fill_argb: u32,
        border_argb: Option<u32>,
        negative_fill_argb: Option<u32>,
        show_value: bool,
    },
    IconSet {
        kind: IconSetKind,
        /// Thresholds in ascending order `(cutoff_value, inclusive_gte)` for icons `1..count`.
        thresholds: Vec<(f64, bool)>,
        icon_count: u8,
        reverse: bool,
        show_value: bool,
    },
}

#[derive(Clone, Debug)]
struct PreparedCfRule {
    rects: Vec<VisualRect>,
    stop_if_true: bool,
    kind: PreparedRuleKind,
}

/// Precomputed per-frame evaluator for built-in [`ConditionalFormatRule`]s on a worksheet.
///
/// Pre-aggregates range min/max/percentiles once in `O(populated_cells_in_rules)` on construction,
/// enabling `O(matching_rules)` zero-allocation [`CellLookProvider::try_get_look`] queries per visible cell.
pub struct SheetConditionalLookEvaluator<'a> {
    wb: &'a Workbook,
    sheet: &'a SheetStore,
    rules: Vec<PreparedCfRule>,
}

impl<'a> SheetConditionalLookEvaluator<'a> {
    /// Builds a frame-scoped conditional formatting evaluator without mutating `wb` or `sheet`.
    pub fn new(wb: &'a Workbook, sheet: &'a SheetStore) -> Self {
        if sheet.conditional_formats.is_empty() {
            return Self {
                wb,
                sheet,
                rules: Vec::new(),
            };
        }

        // Order rules by ascending OpenXML priority (`priority = 1` wins first), preserving slice order on ties.
        let mut ordered: Vec<(usize, &ConditionalFormatRule)> =
            sheet.conditional_formats.iter().enumerate().collect();
        ordered.sort_by_key(|&(idx, r)| (r.priority, idx));

        let mut prepared = Vec::with_capacity(ordered.len());
        for (_, rule) in ordered {
            let rects: Vec<VisualRect> = rule
                .ranges
                .iter()
                .filter_map(|sr| resolve_stable_range(sr, &sheet.rows, &sheet.cols))
                .collect();
            if rects.is_empty() {
                continue;
            }

            if let Some(kind) = prepare_rule_kind(wb, sheet, &rects, &rule.kind) {
                prepared.push(PreparedCfRule {
                    rects,
                    stop_if_true: rule.stop_if_true,
                    kind,
                });
            }
        }

        Self {
            wb,
            sheet,
            rules: prepared,
        }
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.rules.is_empty()
    }
}

impl CellLookProvider for SheetConditionalLookEvaluator<'_> {
    fn try_get_look(&self, visual_row: u32, visual_col: u32) -> Option<CellLook> {
        if self.rules.is_empty() {
            return None;
        }
        let cell_val = self.sheet.get_value_at(visual_row, visual_col);
        let mut acc: Option<CellLook> = None;

        for rule in &self.rules {
            if !rule.rects.iter().any(|r| r.contains(visual_row, visual_col)) {
                continue;
            }
            let Some(step_look) = evaluate_prepared_kind(self.wb, &cell_val, &rule.kind) else {
                continue;
            };
            match &mut acc {
                Some(existing) => existing.merge_lower_priority(&step_look),
                None => acc = Some(step_look),
            }
            if rule.stop_if_true {
                break;
            }
        }

        acc
    }
}

struct RangeNumericStats {
    min: f64,
    max: f64,
    sorted: Vec<f64>,
}

impl RangeNumericStats {
    fn collect(sheet: &SheetStore, rects: &[VisualRect], need_sorted: bool) -> Option<Self> {
        let mut min = f64::INFINITY;
        let mut max = f64::NEG_INFINITY;
        let mut count = 0usize;
        let mut sorted = Vec::new();

        for (r_idx, &rect) in rects.iter().enumerate() {
            sheet.for_each_cell_in_visual_rect(rect, |vr, vc, _, _, view| {
                // Avoid double-counting if a rule has overlapping target ranges.
                if rects[..r_idx].iter().any(|prev| prev.contains(vr, vc)) {
                    return;
                }
                if let CellValue::Number(n) = view.value {
                    if n.is_finite() {
                        if n < min {
                            min = n;
                        }
                        if n > max {
                            max = n;
                        }
                        count += 1;
                        if need_sorted {
                            sorted.push(n);
                        }
                    }
                }
            });
        }

        if count == 0 {
            return None;
        }
        if need_sorted {
            sorted.sort_by(|a, b| a.partial_cmp(b).unwrap_or(Ordering::Equal));
        }
        Some(Self { min, max, sorted })
    }

    fn percentile_inc(&self, p_0_to_100: f64) -> Option<f64> {
        if !p_0_to_100.is_finite() {
            return None;
        }
        if self.sorted.is_empty() {
            return Some(self.min);
        }
        if self.sorted.len() == 1 {
            return Some(self.sorted[0]);
        }
        let frac = (p_0_to_100.clamp(0.0, 100.0)) / 100.0;
        let pos = frac * ((self.sorted.len() - 1) as f64);
        let lo = pos.floor() as usize;
        let hi = pos.ceil() as usize;
        let val = if lo == hi || hi >= self.sorted.len() {
            self.sorted[lo.min(self.sorted.len() - 1)]
        } else {
            let t = pos - (lo as f64);
            self.sorted[lo] + (self.sorted[hi] - self.sorted[lo]) * t
        };
        Some(val)
    }

    fn resolve_cfvo(
        &self,
        wb: &Workbook,
        sheet: &SheetStore,
        cfvo: &CfValueObject,
        default_bound: f64,
    ) -> f64 {
        let resolved = match cfvo {
            CfValueObject::Min => self.min,
            CfValueObject::Max => self.max,
            CfValueObject::Number(v) => {
                if v.is_finite() {
                    *v
                } else {
                    default_bound
                }
            }
            CfValueObject::Percent(p) => {
                if p.is_finite() {
                    let t = (p.clamp(0.0, 100.0)) / 100.0;
                    self.min + t * (self.max - self.min)
                } else {
                    default_bound
                }
            }
            CfValueObject::Percentile(p) => self.percentile_inc(*p).unwrap_or(default_bound),
            CfValueObject::Formula(expr) => {
                match parse_formula_or_literal_operand(wb, sheet, expr) {
                    PreparedOperand::Number(n) if n.is_finite() => n,
                    _ => default_bound,
                }
            }
        };
        if resolved.is_finite() {
            resolved
        } else {
            default_bound
        }
    }
}

fn cfvo_needs_percentile(cfvo: &CfValueObject) -> bool {
    matches!(cfvo, CfValueObject::Percentile(_))
}

fn icon_set_count(kind: IconSetKind) -> u8 {
    match kind {
        IconSetKind::Arrows3
        | IconSetKind::TrafficLights3
        | IconSetKind::Flags3
        | IconSetKind::Symbols3 => 3,
        IconSetKind::Arrows4 | IconSetKind::Ratings4 | IconSetKind::TrafficLights4 => 4,
        IconSetKind::Arrows5 | IconSetKind::Quarters5 | IconSetKind::Ratings5 => 5,
    }
}

fn prepare_rule_kind(
    wb: &Workbook,
    sheet: &SheetStore,
    rects: &[VisualRect],
    kind: &ConditionalFormatKind,
) -> Option<PreparedRuleKind> {
    match kind {
        ConditionalFormatKind::CellValue {
            operator,
            formula1,
            formula2,
            style,
        } => {
            let op1 = parse_formula_or_literal_operand(wb, sheet, formula1);
            let op2 = formula2
                .as_deref()
                .map(|f2| parse_formula_or_literal_operand(wb, sheet, f2));
            Some(PreparedRuleKind::CellValue {
                operator: *operator,
                op1,
                op2,
                dxf: style.clone(),
            })
        }
        ConditionalFormatKind::Formula { .. } => {
            // Arbitrary expression rules require the formula engine (`rspreadsheet-calc`);
            // handled seamlessly via external `CellLookProvider` hooks if needed.
            None
        }
        ConditionalFormatKind::ColorScale { min, mid, max } => {
            let need_sorted = cfvo_needs_percentile(&min.0)
                || mid.as_ref().is_some_and(|m| cfvo_needs_percentile(&m.0))
                || cfvo_needs_percentile(&max.0);
            let stats = RangeNumericStats::collect(sheet, rects, need_sorted)?;
            let min_val = stats.resolve_cfvo(wb, sheet, &min.0, stats.min);
            let max_val = stats.resolve_cfvo(wb, sheet, &max.0, stats.max);
            if let Some((ref mid_vo, mid_argb)) = *mid {
                let default_mid = stats.min + 0.5 * (stats.max - stats.min);
                let mid_val = stats.resolve_cfvo(wb, sheet, mid_vo, default_mid);
                Some(PreparedRuleKind::ColorScale3 {
                    min_val,
                    min_argb: opaque_if_alpha_zero(min.1),
                    mid_val,
                    mid_argb: opaque_if_alpha_zero(mid_argb),
                    max_val,
                    max_argb: opaque_if_alpha_zero(max.1),
                })
            } else {
                Some(PreparedRuleKind::ColorScale2 {
                    min_val,
                    min_argb: opaque_if_alpha_zero(min.1),
                    max_val,
                    max_argb: opaque_if_alpha_zero(max.1),
                })
            }
        }
        ConditionalFormatKind::DataBar {
            min,
            max,
            fill_argb,
            border_argb,
            negative_fill_argb,
            show_value,
        } => {
            let need_sorted = cfvo_needs_percentile(min) || cfvo_needs_percentile(max);
            let stats = RangeNumericStats::collect(sheet, rects, need_sorted)?;
            let min_val = stats.resolve_cfvo(wb, sheet, min, stats.min);
            let max_val = stats.resolve_cfvo(wb, sheet, max, stats.max);
            Some(PreparedRuleKind::DataBar {
                min_val,
                max_val,
                fill_argb: opaque_if_alpha_zero(*fill_argb),
                border_argb: border_argb.map(opaque_if_alpha_zero),
                negative_fill_argb: negative_fill_argb.map(opaque_if_alpha_zero),
                show_value: *show_value,
            })
        }
        ConditionalFormatKind::IconSet {
            kind: icon_kind,
            thresholds,
            reverse,
            show_value,
        } => {
            let need_sorted = thresholds.iter().any(|(vo, _)| cfvo_needs_percentile(vo));
            let stats = RangeNumericStats::collect(sheet, rects, need_sorted)?;
            let count = icon_set_count(*icon_kind);
            let resolved_thresholds: Vec<(f64, bool)> = if thresholds.is_empty() {
                // Default Excel equal-percent splits (`33%/67%`, `25%/50%/75%`, `20%/40%/60%/80%`).
                (1..count)
                    .map(|step| {
                        let pct = ((step as f64) * 100.0) / (count as f64);
                        let fallback = stats.min + (pct / 100.0) * (stats.max - stats.min);
                        (
                            stats.resolve_cfvo(wb, sheet, &CfValueObject::Percent(pct), fallback),
                            true,
                        )
                    })
                    .collect()
            } else {
                // OpenXML `<cfvo>` in `<iconSet>` often includes `count` entries where index 0 is the
                // implicit lower bound (0%) and `1..count` are the `count - 1` active step cutoffs.
                let slice = if thresholds.len() >= count as usize {
                    &thresholds[thresholds.len() - ((count - 1) as usize)..]
                } else {
                    thresholds.as_slice()
                };
                slice
                    .iter()
                    .enumerate()
                    .map(|(step_idx, (vo, gte))| {
                        let frac = ((step_idx + 1) as f64) / (count.max(1) as f64);
                        let fallback = stats.min + frac * (stats.max - stats.min);
                        (stats.resolve_cfvo(wb, sheet, vo, fallback), *gte)
                    })
                    .collect()
            };

            Some(PreparedRuleKind::IconSet {
                kind: *icon_kind,
                thresholds: resolved_thresholds,
                icon_count: count,
                reverse: *reverse,
                show_value: *show_value,
            })
        }
    }
}

#[inline]
const fn opaque_if_alpha_zero(argb: u32) -> u32 {
    if (argb >> 24) == 0 {
        0xFF00_0000 | argb
    } else {
        argb
    }
}

fn is_excel_error_literal(token: &str) -> bool {
    let t = token.trim();
    t.eq_ignore_ascii_case("#NULL!")
        || t.eq_ignore_ascii_case("#DIV/0!")
        || t.eq_ignore_ascii_case("#VALUE!")
        || t.eq_ignore_ascii_case("#REF!")
        || t.eq_ignore_ascii_case("#NAME?")
        || t.eq_ignore_ascii_case("#NUM!")
        || t.eq_ignore_ascii_case("#N/A")
        || t.eq_ignore_ascii_case("#SPILL!")
        || t.eq_ignore_ascii_case("#CALC!")
        || t.eq_ignore_ascii_case("#GETTING_DATA")
}

fn cell_value_to_operand(wb: &Workbook, val: CellValue) -> PreparedOperand {
    match val {
        CellValue::Empty => PreparedOperand::Empty,
        CellValue::Number(n) => {
            if n.is_finite() {
                PreparedOperand::Number(n)
            } else {
                PreparedOperand::Invalid
            }
        }
        CellValue::Bool(b) => PreparedOperand::Bool(b),
        CellValue::Text(sid) => PreparedOperand::Text(wb.strings.get(sid).to_string()),
        CellValue::Error(_) => PreparedOperand::Invalid,
    }
}

fn parse_formula_or_literal_operand(
    wb: &Workbook,
    sheet: &SheetStore,
    raw: &str,
) -> PreparedOperand {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return PreparedOperand::Empty;
    }

    let has_leading_eq = trimmed.starts_with('=');
    let expr = trimmed.strip_prefix('=').map(str::trim).unwrap_or(trimmed);
    if expr.is_empty() {
        return PreparedOperand::Invalid;
    }

    // Quoted string literal: `"Hoàn thành"` -> `Hoàn thành`
    if expr.len() >= 2 && expr.starts_with('"') && expr.ends_with('"') {
        let inner = &expr[1..expr.len() - 1];
        return PreparedOperand::Text(inner.replace("\"\"", "\""));
    }

    if expr.eq_ignore_ascii_case("TRUE") {
        return PreparedOperand::Bool(true);
    }
    if expr.eq_ignore_ascii_case("FALSE") {
        return PreparedOperand::Bool(false);
    }

    if is_excel_error_literal(expr) {
        return PreparedOperand::Invalid;
    }

    // Standard invariant float (`1234.5`, `-10`) or pinned `vi-VN` number (`1.234,5`).
    // Guard against Rust `f64::from_str` accepting `"NaN"` / `"inf"` / `"infinity"`.
    if let Ok(n) = expr.parse::<f64>() {
        return if n.is_finite() {
            PreparedOperand::Number(n)
        } else {
            PreparedOperand::Invalid
        };
    }
    if let Some((n, is_pct)) = NumberCulture::try_parse_pinned_input(expr) {
        let v = if is_pct { n / 100.0 } else { n };
        return if v.is_finite() {
            PreparedOperand::Number(v)
        } else {
            PreparedOperand::Invalid
        };
    }

    // Sheet-qualified cell/error reference (`'Kho hàng'!C3`, `Sheet2!A1`, `MissingSheet!A1`, `Sheet2!#REF!`).
    if let Some((raw_sheet, cell_part)) = split_sheet_bang(expr) {
        let rhs = cell_part.trim();
        if is_excel_error_literal(rhs) {
            return PreparedOperand::Invalid;
        }
        if has_leading_eq || parse_a1_cell(rhs).is_some() {
            let Some(clean_name) = unquote_sheet_name(raw_sheet) else {
                return PreparedOperand::Invalid;
            };
            let Some(target_sheet) = wb.sheet_by_name(&clean_name) else {
                return PreparedOperand::Invalid;
            };
            let Some((vr, vc, _, _)) = parse_a1_cell(rhs) else {
                return PreparedOperand::Invalid;
            };
            return cell_value_to_operand(wb, target_sheet.get_value_at(vr, vc));
        }
    }

    // Local direct cell reference (`A1`, `$B$2`).
    if let Some((vr, vc, _, _)) = parse_a1_cell(expr) {
        return cell_value_to_operand(wb, sheet.get_value_at(vr, vc));
    }

    // Any remaining `=...` formula expression that is not a literal or resolvable cell reference
    // must not degrade into a plain text string (which would falsely match `NotEqual`).
    if has_leading_eq {
        return PreparedOperand::Invalid;
    }

    PreparedOperand::Text(expr.to_string())
}

fn split_sheet_bang(token: &str) -> Option<(&str, &str)> {
    let mut in_quotes = false;
    for (idx, ch) in token.char_indices() {
        if ch == '\'' {
            in_quotes = !in_quotes;
        } else if ch == '!' && !in_quotes {
            return Some((&token[..idx], &token[idx + 1..]));
        }
    }
    None
}

fn evaluate_prepared_kind(
    wb: &Workbook,
    cell_val: &CellValue,
    kind: &PreparedRuleKind,
) -> Option<CellLook> {
    match kind {
        PreparedRuleKind::CellValue {
            operator,
            op1,
            op2,
            dxf,
        } => {
            if matches_comparison(wb, cell_val, *operator, op1, op2.as_ref()) {
                Some(dxf_to_cell_look(dxf))
            } else {
                None
            }
        }
        PreparedRuleKind::ColorScale2 {
            min_val,
            min_argb,
            max_val,
            max_argb,
        } => {
            let CellValue::Number(v) = *cell_val else {
                return None;
            };
            if !v.is_finite() {
                return None;
            }
            let t = normalize_ratio(v, *min_val, *max_val);
            let bg = lerp_argb(*min_argb, *max_argb, t);
            Some(CellLook {
                back_argb: bg,
                ..CellLook::default()
            })
        }
        PreparedRuleKind::ColorScale3 {
            min_val,
            min_argb,
            mid_val,
            mid_argb,
            max_val,
            max_argb,
        } => {
            let CellValue::Number(v) = *cell_val else {
                return None;
            };
            if !v.is_finite() {
                return None;
            }
            let bg = if v <= *mid_val {
                let t = normalize_ratio(v, *min_val, *mid_val);
                lerp_argb(*min_argb, *mid_argb, t)
            } else {
                let t = normalize_ratio(v, *mid_val, *max_val);
                lerp_argb(*mid_argb, *max_argb, t)
            };
            Some(CellLook {
                back_argb: bg,
                ..CellLook::default()
            })
        }
        PreparedRuleKind::DataBar {
            min_val,
            max_val,
            fill_argb,
            border_argb,
            negative_fill_argb,
            show_value,
        } => {
            let CellValue::Number(v) = *cell_val else {
                return None;
            };
            if !v.is_finite() {
                return None;
            }
            let (ratio, axis_pos, is_negative, bar_color) = if *min_val < 0.0 {
                let lo = min_val.min(0.0);
                let hi = max_val.max(0.0);
                let span = hi - lo;
                let zero_axis = if span > f64::EPSILON {
                    ((-lo) / span).clamp(0.0, 1.0) as f32
                } else {
                    0.0
                };
                if excel_float_eq(v, 0.0) {
                    (0.0, zero_axis, false, *fill_argb)
                } else {
                    let vc = v.clamp(lo, hi);
                    if vc < 0.0 {
                        let r = if span > f64::EPSILON {
                            ((-vc) / span).clamp(0.0, 1.0)
                        } else {
                            0.0
                        };
                        (
                            r as f32,
                            zero_axis,
                            true,
                            negative_fill_argb.unwrap_or(*fill_argb),
                        )
                    } else {
                        let r = if span > f64::EPSILON {
                            (vc / span).clamp(0.0, 1.0)
                        } else {
                            0.0
                        };
                        (r as f32, zero_axis, false, *fill_argb)
                    }
                }
            } else if excel_float_eq(v, 0.0) || v <= 0.0 {
                // Zero (including an all-zero column `min == max == 0.0`) or sub-zero value on a
                // non-negative DataBar range renders a 0-width bar on the left baseline.
                (0.0, 0.0, false, *fill_argb)
            } else {
                let r = normalize_ratio(v, *min_val, *max_val) as f32;
                (r, 0.0, false, *fill_argb)
            };

            Some(CellLook {
                has_decoration: true,
                hide_text: !*show_value,
                data_bar: Some(DataBarLook {
                    ratio,
                    axis_pos,
                    fill_argb: bar_color,
                    border_argb: *border_argb,
                    is_negative,
                }),
                ..CellLook::default()
            })
        }
        PreparedRuleKind::IconSet {
            kind: icon_kind,
            thresholds,
            icon_count,
            reverse,
            show_value,
        } => {
            let CellValue::Number(v) = *cell_val else {
                return None;
            };
            if !v.is_finite() {
                return None;
            }
            let mut idx: u8 = 0;
            for &(cutoff, gte) in thresholds {
                let passes = if gte {
                    excel_float_eq(v, cutoff) || v > cutoff
                } else {
                    !excel_float_eq(v, cutoff) && v > cutoff
                };
                if passes {
                    idx = idx.saturating_add(1);
                }
            }
            let clamped = idx.min(icon_count.saturating_sub(1));
            let final_idx = if *reverse {
                icon_count.saturating_sub(1).saturating_sub(clamped)
            } else {
                clamped
            };
            Some(CellLook {
                has_decoration: true,
                text_indent_left_px: CellLook::DEFAULT_ICON_INDENT_PX,
                hide_text: !*show_value,
                icon: Some(IconSetBadge {
                    kind: *icon_kind,
                    icon_index: final_idx,
                }),
                ..CellLook::default()
            })
        }
    }
}

fn dxf_to_cell_look(dxf: &DxfStyle) -> CellLook {
    CellLook {
        back_argb: dxf.bg_argb.map_or(0, opaque_if_alpha_zero),
        text_argb: dxf.fg_argb.map_or(0, opaque_if_alpha_zero),
        add_styles: AddedFontStyles::new(
            dxf.bold == Some(true),
            dxf.italic == Some(true),
            dxf.underline.is_some_and(|u| u.is_underlined()),
            dxf.strike == Some(true),
        ),
        borders: dxf.borders,
        ..CellLook::default()
    }
}

#[inline]
fn normalize_ratio(v: f64, lo: f64, hi: f64) -> f64 {
    if !v.is_finite() || !lo.is_finite() || !hi.is_finite() {
        return 0.0;
    }
    if hi <= lo + f64::EPSILON {
        if v >= hi { 1.0 } else { 0.0 }
    } else {
        ((v - lo) / (hi - lo)).clamp(0.0, 1.0)
    }
}

/// Linearly interpolates two `0xAARRGGBB` colors at `t` in `[0.0, 1.0]`.
#[inline]
pub fn lerp_argb(c0: u32, c1: u32, t: f64) -> u32 {
    let t = if t.is_finite() {
        t.clamp(0.0, 1.0)
    } else {
        0.0
    };
    let (a0, r0, g0, b0) = unpack_argb(c0);
    let (a1, r1, g1, b1) = unpack_argb(c1);
    let lerp_u8 = |u: u8, v: u8| -> u8 {
        ((u as f64) + ((v as f64) - (u as f64)) * t)
            .round()
            .clamp(0.0, 255.0) as u8
    };
    pack_argb(
        lerp_u8(a0, a1),
        lerp_u8(r0, r1),
        lerp_u8(g0, g1),
        lerp_u8(b0, b1),
    )
}

fn compare_cell_to_operand(
    wb: &Workbook,
    cell: &CellValue,
    operand: &PreparedOperand,
) -> Option<Ordering> {
    match (cell, operand) {
        (CellValue::Number(a), PreparedOperand::Number(b)) => Some(excel_float_cmp(*a, *b)),
        (CellValue::Bool(a), PreparedOperand::Bool(b)) => Some(a.cmp(b)),
        (CellValue::Text(sid), PreparedOperand::Text(b)) => {
            let a = wb.strings.get(*sid);
            if excel_names_eq_ignore_case(a, b) {
                Some(Ordering::Equal)
            } else {
                Some(
                    a.chars()
                        .flat_map(char::to_lowercase)
                        .cmp(b.chars().flat_map(char::to_lowercase)),
                )
            }
        }
        (CellValue::Empty, PreparedOperand::Empty) => Some(Ordering::Equal),
        (CellValue::Empty, PreparedOperand::Text(s)) if s.is_empty() => Some(Ordering::Equal),
        _ => None,
    }
}

fn matches_comparison(
    wb: &Workbook,
    cell: &CellValue,
    operator: ComparisonOperator,
    op1: &PreparedOperand,
    op2: Option<&PreparedOperand>,
) -> bool {
    // Error cells and rules with invalid/error operands (`#REF!`, `=MissingSheet!A1`, etc.) never match.
    if matches!(cell, CellValue::Error(_)) || matches!(op1, PreparedOperand::Invalid) {
        return false;
    }

    // Blank cells never match numeric/non-blank conditional highlight rules unless explicitly testing empty.
    if matches!(cell, CellValue::Empty)
        && !matches!(op1, PreparedOperand::Empty)
        && !matches!(op1, PreparedOperand::Text(s) if s.is_empty())
    {
        return false;
    }

    match operator {
        ComparisonOperator::Equal => {
            compare_cell_to_operand(wb, cell, op1) == Some(Ordering::Equal)
        }
        ComparisonOperator::NotEqual => match compare_cell_to_operand(wb, cell, op1) {
            Some(ord) => ord != Ordering::Equal,
            None => !matches!(cell, CellValue::Empty | CellValue::Error(_)),
        },
        ComparisonOperator::GreaterThan => {
            compare_cell_to_operand(wb, cell, op1) == Some(Ordering::Greater)
        }
        ComparisonOperator::LessThan => {
            compare_cell_to_operand(wb, cell, op1) == Some(Ordering::Less)
        }
        ComparisonOperator::GreaterOrEqual => matches!(
            compare_cell_to_operand(wb, cell, op1),
            Some(Ordering::Greater | Ordering::Equal)
        ),
        ComparisonOperator::LessOrEqual => matches!(
            compare_cell_to_operand(wb, cell, op1),
            Some(Ordering::Less | Ordering::Equal)
        ),
        ComparisonOperator::Between | ComparisonOperator::NotBetween => {
            let Some(second) = op2 else {
                return false;
            };
            if matches!(second, PreparedOperand::Invalid) {
                return false;
            }
            let Some(c1) = compare_cell_to_operand(wb, cell, op1) else {
                return false;
            };
            let Some(c2) = compare_cell_to_operand(wb, cell, second) else {
                return false;
            };
            // Excel `Between` automatically normalizes `(op1, op2)` even if `op1 > op2`!
            let in_bounds = (matches!(c1, Ordering::Greater | Ordering::Equal)
                && matches!(c2, Ordering::Less | Ordering::Equal))
                || (matches!(c2, Ordering::Greater | Ordering::Equal)
                    && matches!(c1, Ordering::Less | Ordering::Equal));
            if matches!(operator, ComparisonOperator::Between) {
                in_bounds
            } else {
                !in_bounds
            }
        }
    }
}
