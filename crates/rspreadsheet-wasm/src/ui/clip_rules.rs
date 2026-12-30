//! Validation and conditional formats of copied cells: they go where the cells are pasted or filled.

use std::ops::RangeInclusive;

use rspreadsheet_model::CompactSort;
use rspreadsheet_model::rule_base_cell;

use rspreadsheet_xlsx::xlsx::transpose_formula;

use super::super::rules::{CellPos, move_formulas};
use super::*;

#[derive(Clone)]
enum Rule {
    Validation(DataValidationRule),
    Format(ConditionalFormatRule),
}

impl Rule {
    fn ranges_mut(&mut self) -> &mut Vec<StableRange> {
        match self {
            Self::Validation(rule) => &mut rule.ranges,
            Self::Format(rule) => &mut rule.ranges,
        }
    }

    fn ranges(&self) -> &[StableRange] {
        match self {
            Self::Validation(rule) => &rule.ranges,
            Self::Format(rule) => &rule.ranges,
        }
    }

    fn formulas_mut(&mut self) -> Vec<&mut String> {
        match self {
            Self::Validation(rule) => rule.kind.formulas_mut(),
            Self::Format(rule) => rule.kind.formulas_mut(),
        }
    }

    /// Whether both do the same, wherever they apply.
    fn does_the_same(&self, other: &Self) -> bool {
        match (self, other) {
            (Self::Validation(a), Self::Validation(b)) => {
                let a = DataValidationRule {
                    id: b.id,
                    ranges: b.ranges.clone(),
                    ..a.clone()
                };
                a == *b
            }
            (Self::Format(a), Self::Format(b)) => {
                a.kind == b.kind && a.stop_if_true == b.stop_if_true
            }
            _ => false,
        }
    }

    /// The edit that stores this rule, or removes it when it applies nowhere.
    fn into_edit(self, sheet: SheetId) -> SheetEdit {
        let applies = !self.ranges().is_empty();
        match self {
            Self::Validation(rule) => {
                SheetEdit::Validation(sheet, rule.id, applies.then_some(rule))
            }
            Self::Format(rule) => {
                SheetEdit::ConditionalFormat(sheet, rule.id, applies.then_some(rule))
            }
        }
    }
}

/// A rule of the copied cells.
pub(super) struct ClipRule {
    rule: Rule,
    /// Cell its formulas are written for, on the sheet it was copied from.
    base: CellPos,
    /// The copied part of its ranges, on that sheet.
    rects: Vec<VisualRect>,
}

/// Which rules a paste brings along.
#[derive(Clone, Copy)]
pub(super) struct RuleKinds {
    pub validations: bool,
    pub formats: bool,
}

/// Rows or columns written to, each with the row or column of the copied sheet it repeats.
pub(super) type Lines = Vec<(u32, u32)>;

/// Unbroken runs of target lines that repeat a line inside `sources`.
fn runs(lines: &[(u32, u32)], sources: RangeInclusive<u32>) -> Vec<(u32, u32)> {
    let mut targets: Vec<u32> = lines
        .iter()
        .filter(|(_, from)| sources.contains(from))
        .map(|&(to, _)| to)
        .collect();
    targets.compact_sort();
    let mut out: Vec<(u32, u32)> = Vec::new();
    for to in targets {
        match out.last_mut() {
            Some(run) if run.1 + 1 == to => run.1 = to,
            _ => out.push((to, to)),
        }
    }
    out
}

/// Joins ranges that lie end to end.
fn joined(mut rects: Vec<VisualRect>) -> Vec<VisualRect> {
    let mut join = |key: fn(&VisualRect) -> [u32; 3], extend: fn(&mut VisualRect, VisualRect) -> bool| {
        rects.compact_sort_by_key(key);
        let mut out: Vec<VisualRect> = Vec::with_capacity(rects.len());
        for &rect in &rects {
            if !out.last_mut().is_some_and(|last| extend(last, rect)) {
                out.push(rect);
            }
        }
        rects = out;
    };
    join(
        |r| [r.left_col, r.right_col, r.top_row],
        |last, r| {
            let joins = (last.left_col, last.right_col, last.bottom_row + 1)
                == (r.left_col, r.right_col, r.top_row);
            if joins {
                last.bottom_row = r.bottom_row;
            }
            joins
        },
    );
    join(
        |r| [r.top_row, r.bottom_row, r.left_col],
        |last, r| {
            let joins = (last.top_row, last.bottom_row, last.right_col + 1)
                == (r.top_row, r.bottom_row, r.left_col);
            if joins {
                last.right_col = r.right_col;
            }
            joins
        },
    );
    rects
}

fn rules_of(store: &SheetStore, kinds: RuleKinds) -> impl Iterator<Item = Rule> + '_ {
    let validations = store.data_validations.iter().filter(move |_| kinds.validations);
    let formats = store.conditional_formats.iter().filter(move |_| kinds.formats);
    validations
        .cloned()
        .map(Rule::Validation)
        .chain(formats.cloned().map(Rule::Format))
}

fn rects_of(store: &SheetStore, ranges: &[StableRange]) -> Vec<VisualRect> {
    ranges
        .iter()
        .filter_map(|r| resolve_stable_range(r, &store.rows, &store.cols))
        .collect()
}

impl WorkbookEngine {
    pub(super) fn copied_rules(&self, store: &SheetStore, copied: VisualRect) -> Vec<ClipRule> {
        let all = RuleKinds {
            validations: true,
            formats: true,
        };
        rules_of(store, all)
            .filter_map(|rule| {
                let rects: Vec<VisualRect> = rects_of(store, rule.ranges())
                    .into_iter()
                    .filter(|r| r.intersects(copied))
                    .collect();
                let base = rule_base_cell(rule.ranges(), store)?;
                (!rects.is_empty()).then_some(ClipRule { rule, base, rects })
            })
            .collect()
    }

    /// Takes the cells of `areas` out of the rules of a sheet.
    pub(super) fn cut_rules(
        &mut self,
        sheet: u16,
        areas: &[VisualRect],
        kinds: RuleKinds,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        self.sync_edit_group();
        let store = &self.wb.sheets[sheet as usize];
        let edits = rules_of(store, kinds)
            .filter_map(|mut rule| {
                let left = self.cut(store, rule.ranges(), areas)?;
                let bases = rule_base_cell(rule.ranges(), store).zip(rule_base_cell(&left, store));
                if let Some((from, to)) = bases {
                    move_formulas(rule.formulas_mut(), from, to);
                }
                *rule.ranges_mut() = left;
                Some(rule.into_edit(sheet_id))
            })
            .collect();
        self.apply_edits(edits, now_ms)
    }

    /// Applies copied rules to the cells that repeat them. `rows` and `cols` are the lines written
    /// to; with `transpose`, `rows` repeat copied columns and `cols` copied rows.
    pub(super) fn paste_rules(
        &mut self,
        rules: &[ClipRule],
        sheet: u16,
        (rows, cols): (&Lines, &Lines),
        kinds: RuleKinds,
        transpose: bool,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        // Formats are applied from the first to the last. Each new one goes on top.
        for copied in rules.iter().rev() {
            let wanted = match copied.rule {
                Rule::Validation(_) => kinds.validations,
                Rule::Format(_) => kinds.formats,
            };
            let pieces: Vec<VisualRect> = copied
                .rects
                .iter()
                .filter(|_| wanted)
                .flat_map(|r| {
                    let (down, across) = (r.top_row..=r.bottom_row, r.left_col..=r.right_col);
                    let (rows, cols) = if transpose {
                        (runs(rows, across), runs(cols, down))
                    } else {
                        (runs(rows, down), runs(cols, across))
                    };
                    rows.into_iter().flat_map(move |(top, bottom)| {
                        cols.clone()
                            .into_iter()
                            .map(move |(l, r)| VisualRect::normalized(top, l, bottom, r))
                    })
                })
                .collect();
            if pieces.is_empty() {
                continue;
            }
            self.sync_edit_group();
            let new_ranges = self.rule_ranges(sheet, &joined(pieces))?;
            let store = &self.wb.sheets[sheet as usize];
            let written_for = |base: CellPos| {
                let mut rule = copied.rule.clone();
                if transpose {
                    let from = |lines: &Lines, line| {
                        lines.iter().find(|&&(to, _)| to == line).map(|&(_, from)| from)
                    };
                    let source = from(cols, base.1).zip(from(rows, base.0)).unwrap_or(copied.base);
                    move_formulas(rule.formulas_mut(), copied.base, source);
                    for formula in rule.formulas_mut() {
                        *formula = transpose_formula(formula, source, base);
                    }
                } else {
                    move_formulas(rule.formulas_mut(), copied.base, base);
                }
                rule
            };
            let same = rules_of(store, kinds).find(|rule| {
                rule_base_cell(rule.ranges(), store)
                    .is_some_and(|base| written_for(base).does_the_same(rule))
            });
            let rule = if let Some(mut rule) = same {
                let mut rects = rects_of(store, rule.ranges());
                rects.extend(rects_of(store, &new_ranges));
                let ranges: Vec<StableRange> = joined(rects)
                    .into_iter()
                    .filter_map(|r| store.stable_range(r))
                    .collect();
                let bases = rule_base_cell(rule.ranges(), store).zip(rule_base_cell(&ranges, store));
                if let Some((from, to)) = bases {
                    move_formulas(rule.formulas_mut(), from, to);
                }
                *rule.ranges_mut() = ranges;
                rule
            } else {
                let Some(base) = rule_base_cell(&new_ranges, store) else {
                    continue;
                };
                let mut rule = written_for(base);
                *rule.ranges_mut() = new_ranges;
                let new_id = self.next_rule_id(store);
                let mut edits = Vec::new();
                match &mut rule {
                    Rule::Validation(rule) => rule.id = new_id,
                    Rule::Format(rule) => {
                        rule.id = new_id;
                        let mut existing_rules: Vec<_> =
                            store.conditional_formats.iter().collect();
                        existing_rules.compact_sort_by_key(|r| (r.priority, r.id.0));
                        for (idx, existing) in existing_rules.into_iter().enumerate() {
                            let target_priority = (idx as i32).saturating_add(2);
                            if existing.priority != target_priority {
                                let mut bumped = existing.clone();
                                bumped.priority = target_priority;
                                edits.push(SheetEdit::ConditionalFormat(
                                    sheet_id,
                                    bumped.id,
                                    Some(bumped),
                                ));
                            }
                        }
                        rule.priority = 1;
                    }
                }
                edits.push(rule.into_edit(sheet_id));
                self.apply_edits(edits, now_ms)?;
                continue;
            };
            self.apply_edits(vec![rule.into_edit(sheet_id)], now_ms)?;
        }
        Ok(())
    }
}
