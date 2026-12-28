//! Records attached to the workbook or a worksheet: conditional formats, data validations, cell
//! hyperlinks and defined names. Each one is a last-writer-wins register under its [`RecordKey`],
//! so two people adding different rules both keep theirs; removing a record sets it to `None`.
//!
//! Records follow the grid through stable row and column ids. Their ranges already use them; the
//! references inside their formulas are stored as *anchors*, `\x1f`-delimited tokens in the formula
//! text, and written back as A1 references by `project_rules`. A deleted row or column at the end
//! of a range therefore shrinks the range, and restoring it restores the range, without any
//! operation on the record itself.

use std::cmp::Ordering;
use std::collections::BTreeMap;

use rspreadsheet_model::formula_refs::{split_formula_refs, AxisRef, FormulaPiece};
use rspreadsheet_model::{
    quote_sheet_name, resolve_stable_range, rule_base_cell, AxisIndex, CellCoord, ColId,
    ConditionalFormatRule, DataValidationRule, DefinedName, Hyperlink, RowId, RuleId, SheetId,
    SheetStore, StableAxisId, StableRange, VisualRect, Workbook, EXCEL_MAX_COLS, EXCEL_MAX_ROWS,
};

use crate::error::CollabError;
use crate::hlc::Hlc;
use crate::oplog::{decode_coord, encode_coord, VarReader, VarWriter};
use crate::replica::{AxisEntry, LwwReg, SheetCrdt};
use crate::snapshot::{
    decode_conditional_format, decode_data_validation, decode_defined_name, decode_hyperlink,
    encode_conditional_format, encode_data_validation, encode_defined_name, encode_hyperlink,
};

/// What a [`Record`] is attached to.
#[derive(Clone, PartialEq, Eq, PartialOrd, Ord, Hash, Debug)]
pub enum RecordKey {
    ConditionalFormat(SheetId, RuleId),
    DataValidation(SheetId, RuleId),
    Hyperlink(CellCoord),
    /// Scope and lowercase name.
    DefinedName(Option<SheetId>, String),
}

impl RecordKey {
    /// Key of a defined name, whose case Excel ignores.
    pub fn defined_name(scope: Option<SheetId>, name: &str) -> Self {
        Self::DefinedName(scope, name.to_lowercase())
    }

    /// Worksheet the record lives on; `None` for a workbook-wide name.
    pub fn sheet(&self) -> Option<SheetId> {
        match *self {
            Self::ConditionalFormat(sheet, _) | Self::DataValidation(sheet, _) => Some(sheet),
            Self::Hyperlink(coord) => Some(coord.sheet),
            Self::DefinedName(scope, _) => scope,
        }
    }
}

#[derive(Clone, PartialEq, Debug)]
pub enum Record {
    ConditionalFormat(ConditionalFormatRule),
    DataValidation(DataValidationRule),
    Hyperlink(Hyperlink),
    DefinedName(DefinedName),
}

pub type Records = BTreeMap<RecordKey, LwwReg<Option<Record>>>;

/// Row and column ids a record refers to, with their sheet.
pub(crate) type UsedAxes = Vec<(SheetId, Option<RowId>, Option<ColId>)>;

/* ============================================================================
 * Binary encoding
 * ============================================================================ */

pub(crate) fn encode_record_key(w: &mut VarWriter, key: &RecordKey) {
    match key {
        RecordKey::ConditionalFormat(sheet, id) => {
            w.write_u8(0);
            w.write_u16_le(sheet.0);
            w.write_u64_le(id.0);
        }
        RecordKey::DataValidation(sheet, id) => {
            w.write_u8(1);
            w.write_u16_le(sheet.0);
            w.write_u64_le(id.0);
        }
        RecordKey::Hyperlink(coord) => {
            w.write_u8(2);
            encode_coord(w, *coord);
        }
        RecordKey::DefinedName(None, name) => {
            w.write_u8(3);
            w.write_str(name);
        }
        RecordKey::DefinedName(Some(sheet), name) => {
            w.write_u8(4);
            w.write_u16_le(sheet.0);
            w.write_str(name);
        }
    }
}

pub(crate) fn decode_record_key(r: &mut VarReader<'_>) -> Result<RecordKey, CollabError> {
    let tag = r.read_u8("RecordKey.tag")?;
    let mut rule = || -> Result<_, CollabError> {
        Ok((
            SheetId(r.read_u16_le("RecordKey.sheet")?),
            RuleId(r.read_u64_le("RecordKey.rule")?),
        ))
    };
    Ok(match tag {
        0 => rule().map(|(sheet, id)| RecordKey::ConditionalFormat(sheet, id))?,
        1 => rule().map(|(sheet, id)| RecordKey::DataValidation(sheet, id))?,
        2 => RecordKey::Hyperlink(decode_coord(r)?),
        3 => RecordKey::DefinedName(None, r.read_str("RecordKey.name")?),
        4 => RecordKey::DefinedName(
            Some(SheetId(r.read_u16_le("RecordKey.sheet")?)),
            r.read_str("RecordKey.name")?,
        ),
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "RecordKey.tag",
            });
        }
    })
}

pub(crate) fn encode_opt_record(w: &mut VarWriter, record: Option<&Record>) {
    w.write_bool(record.is_some());
    match record {
        None => {}
        Some(Record::ConditionalFormat(rule)) => encode_conditional_format(w, rule),
        Some(Record::DataValidation(rule)) => encode_data_validation(w, rule),
        Some(Record::Hyperlink(link)) => encode_hyperlink(w, link),
        Some(Record::DefinedName(name)) => encode_defined_name(w, name),
    }
}

/// The kind of record follows from its key.
pub(crate) fn decode_opt_record(
    r: &mut VarReader<'_>,
    key: &RecordKey,
) -> Result<Option<Record>, CollabError> {
    if !r.read_bool("Record.present")? {
        return Ok(None);
    }
    Ok(Some(match *key {
        RecordKey::ConditionalFormat(_, id) => {
            Record::ConditionalFormat(decode_conditional_format(r, id)?)
        }
        RecordKey::DataValidation(_, id) => Record::DataValidation(decode_data_validation(r, id)?),
        RecordKey::Hyperlink(_) => Record::Hyperlink(decode_hyperlink(r)?),
        RecordKey::DefinedName(..) => Record::DefinedName(decode_defined_name(r)?),
    }))
}

/* ============================================================================
 * Anchoring
 * ============================================================================ */

const MARK: char = '\u{1f}';

/// Replaces the A1 references of `record` with anchors on the rows and columns `wb` shows now, and
/// collects every row and column the record then depends on.
pub(crate) fn anchor_record(
    wb: &Workbook,
    key: &RecordKey,
    mut record: Record,
    used: &mut UsedAxes,
) -> Record {
    let sheet = key.sheet().and_then(|id| wb.sheet(id));
    let (ranges, formulas) = match &mut record {
        Record::ConditionalFormat(rule) => (Some(&rule.ranges), rule.kind.formulas_mut()),
        Record::DataValidation(rule) => (Some(&rule.ranges), rule.kind.formulas_mut()),
        Record::DefinedName(name) => (None, vec![&mut name.formula]),
        Record::Hyperlink(_) => {
            if let RecordKey::Hyperlink(at) = key {
                used.push((at.sheet, Some(at.row), Some(at.col)));
            }
            return record;
        }
    };
    let mut base = None;
    if let (Some(ranges), Some(sheet)) = (ranges, sheet) {
        base = rule_base_cell(ranges, sheet);
        for range in ranges {
            for row in [range.start_row, range.end_row] {
                if row != RowId::FIRST && row != RowId::LAST {
                    used.push((sheet.id, Some(row), None));
                }
            }
            for col in [range.start_col, range.end_col] {
                if col != ColId::FIRST && col != ColId::LAST {
                    used.push((sheet.id, None, Some(col)));
                }
            }
        }
    }
    for formula in formulas {
        *formula = anchor_formula(wb, sheet, base, formula, used);
    }
    record
}

/// Retargets anchored references to `from` inside a copied sheet's record so they point to `to`.
pub(crate) fn retarget_record_sheet(record: &mut Record, from: SheetId, to: SheetId) {
    let formulas = match record {
        Record::ConditionalFormat(rule) => rule.kind.formulas_mut(),
        Record::DataValidation(rule) => rule.kind.formulas_mut(),
        Record::DefinedName(name) => {
            if name.scope == Some(from) {
                name.scope = Some(to);
            }
            vec![&mut name.formula]
        }
        Record::Hyperlink(_) => return,
    };
    for formula in formulas {
        *formula = retarget_anchored_formula(formula, from, to);
    }
}

fn retarget_anchored_formula(formula: &str, from: SheetId, to: SheetId) -> String {
    if !formula.contains(MARK) {
        return formula.to_owned();
    }
    let from_str = from.0.to_string();
    let to_str = to.0.to_string();
    let mut out = String::with_capacity(formula.len());
    let mut parts = formula.split(MARK);
    while let Some(plain) = parts.next() {
        out.push_str(plain);
        if let Some(anchor) = parts.next() {
            out.push(MARK);
            if let (Some(prefix), Some(rest)) = (anchor.get(..2), anchor.get(2..)) {
                if let Some((sheet_part, tail)) = rest.split_once(',') {
                    if sheet_part == from_str {
                        out.push_str(prefix);
                        out.push_str(&to_str);
                        out.push(',');
                        out.push_str(tail);
                        out.push(MARK);
                        continue;
                    }
                }
            }
            out.push_str(anchor);
            out.push(MARK);
        }
    }
    out
}

/// Anchors `formula`, written for the cell `base` of `home`. Relative references without a base
/// (in a defined name) stay as they are, as in Excel.
fn anchor_formula(
    wb: &Workbook,
    home: Option<&SheetStore>,
    base: Option<(u32, u32)>,
    formula: &str,
    used: &mut UsedAxes,
) -> String {
    let pieces = split_formula_refs(formula);
    let mut out = String::with_capacity(formula.len());
    let mut i = 0;
    let mut ext_ref_active = false;
    let mut prev_was_ext_colon = false;
    while i < pieces.len() {
        let (prefix, first) = match &pieces[i] {
            FormulaPiece::Sheet(name) => (*name, i + 1),
            _ => ("", i),
        };
        let is_external = (!prefix.is_empty()
            && rspreadsheet_model::formula_refs::is_external_sheet_piece(prefix))
            || (!prefix.is_empty() && prev_was_ext_colon);
        let sheet = if is_external {
            None
        } else {
            match prefix.strip_suffix('!') {
                Some(name) => wb.sheet_by_name(name),
                None => home,
            }
        };
        let area = match pieces.get(first..first + 3) {
            Some(
                [FormulaPiece::Cell { row: r1, col: c1 }, FormulaPiece::Text(":"), FormulaPiece::Cell { row: r2, col: c2 }],
            ) => Some((vec![*r1, *r2], vec![*c1, *c2])),
            _ => None,
        };
        let (kind, rows, cols, op, len) = match (area, pieces.get(first)) {
            (Some((rows, cols)), _) => ('A', rows, cols, ":", 3),
            (_, Some(FormulaPiece::Cell { row, col })) => ('C', vec![*row], vec![*col], "", 1),
            (_, Some(FormulaPiece::Rows { from, op, to })) => {
                ('R', vec![*from, *to], vec![], *op, 1)
            }
            (_, Some(FormulaPiece::Cols { from, op, to })) => {
                ('K', vec![], vec![*from, *to], *op, 1)
            }
            _ => {
                prev_was_ext_colon = pieces[i] == FormulaPiece::Text(":") && ext_ref_active;
                ext_ref_active = false;
                out.push_str(&pieces[i].to_string());
                i += 1;
                continue;
            }
        };
        ext_ref_active = is_external;
        prev_was_ext_colon = false;
        let end = first + len;
        let anchors = sheet.and_then(|sheet| {
            let local = home.is_some_and(|h| h.id == sheet.id);
            let mut fields = Vec::new();
            for at in &rows {
                let (field, ids) = anchor_axis(&sheet.rows, *at, base.map(|b| b.0), local)?;
                used.extend(ids.into_iter().map(|id| (sheet.id, Some(id), None)));
                fields.push(field);
            }
            for at in &cols {
                let (field, ids) = anchor_axis(&sheet.cols, *at, base.map(|b| b.1), local)?;
                used.extend(ids.into_iter().map(|id| (sheet.id, None, Some(id))));
                fields.push(field);
            }
            Some((sheet.id, fields))
        });
        match anchors {
            Some((id, fields)) => {
                let own = if prefix.is_empty() { '-' } else { '!' };
                out.push_str(&format!(
                    "{MARK}{kind}{own}{},{},{op}{MARK}",
                    id.0,
                    fields.join(",")
                ));
            }
            None => pieces[i..end]
                .iter()
                .for_each(|p| out.push_str(&p.to_string())),
        }
        i = end;
    }
    out
}

/// One axis of an anchor: `=id` for a pinned row or column, `~base>id` for one relative to the base
/// cell, and plain numbers (`@index`, `+offset`) where there is no id to hold on to: beyond the end
/// of the sheet, or relative to a cell of another sheet.
fn anchor_axis<Id: StableAxisId>(
    axis: &AxisIndex<Id>,
    (index, pinned): AxisRef,
    base: Option<u32>,
    local: bool,
) -> Option<(String, Vec<Id>)> {
    if pinned {
        return Some(match axis.id_at(index) {
            Some(id) => (format!("={}", id.raw()), vec![id]),
            None => (format!("@{index}"), vec![]),
        });
    }
    let base = base?;
    Some(match (axis.id_at(base), axis.id_at(index)) {
        (Some(from), Some(to)) if local => {
            (format!("~{}>{}", from.raw(), to.raw()), vec![from, to])
        }
        _ => (format!("{:+}", i64::from(index) - i64::from(base)), vec![]),
    })
}

/* ============================================================================
 * Projection
 * ============================================================================ */

/// Live rows or columns of a sheet together with the deleted ones, whose place is remembered.
struct Axis<'a, Id: StableAxisId> {
    entries: &'a BTreeMap<Id, AxisEntry<Id>>,
    live: &'a AxisIndex<Id>,
    max: u32,
}

impl<Id: StableAxisId> Axis<'_, Id> {
    fn cmp(&self, a: Id, b: Id) -> Ordering {
        match (self.entries.get(&a), self.entries.get(&b)) {
            (Some(x), Some(y)) => x.pos.value.cmp_with_id(a, &y.pos.value, b),
            // Rows and columns of the blank tail that are not shared yet.
            (Some(_), None) => Ordering::Less,
            (None, Some(_)) => Ordering::Greater,
            (None, None) => self.live.index_of(a).cmp(&self.live.index_of(b)),
        }
    }

    /// Index of `id` and `true`, or for a deleted one the index of the next live one and `false`.
    fn place(&self, id: Id) -> Option<(u32, bool)> {
        if let Some(index) = self.live.index_of(id) {
            return Some((index, true));
        }
        self.entries.get(&id)?;
        let next = self
            .live
            .as_slice()
            .partition_point(|&other| self.cmp(other, id) == Ordering::Less);
        Some((next as u32, false))
    }

    /// Live indices from `a` to `b`, given in either order; `None` when everything between them is
    /// deleted.
    fn span(&self, a: Id, b: Id) -> Option<(u32, u32)> {
        let (a, b) = if self.cmp(a, b) == Ordering::Greater {
            (b, a)
        } else {
            (a, b)
        };
        let (start, _) = self.place(a)?;
        let (end, alive) = self.place(b)?;
        let end = if alive { end } else { end.checked_sub(1)? };
        (start <= end).then_some((start, end))
    }

    /// How far `to` lies from `from`, not counting deleted neighbours in between.
    fn offset(&self, from: Id, to: Id) -> Option<i64> {
        let ((a, a_live), (b, b_live)) = (self.place(from)?, self.place(to)?);
        Some(match self.cmp(from, to) {
            Ordering::Equal => 0,
            Ordering::Less => i64::from(b) - i64::from(a) - i64::from(a_live) + 1,
            Ordering::Greater => i64::from(b) - i64::from(a) + i64::from(b_live) - 1,
        })
    }

    /// Resolves the fields written by [`anchor_axis`]: one, or the two ends of a range.
    fn resolve(&self, fields: &[&str], base: Option<u32>) -> Option<Vec<AxisRef>> {
        let id = |text: &str| text.parse().ok().map(Id::from_raw);
        if let [a, b] = fields {
            if let (Some(a), Some(b)) = (a.strip_prefix('='), b.strip_prefix('=')) {
                let (start, end) = self.span(id(a)?, id(b)?)?;
                return Some(vec![(start, true), (end, true)]);
            }
        }
        fields
            .iter()
            .enumerate()
            .map(|(nth, field)| {
                let (kind, text) = (field.get(..1)?, field.get(1..)?);
                match kind {
                    "=" => match self.place(id(text)?)? {
                        (index, true) => Some((index, true)),
                        _ if fields.len() == 1 => None,
                        (next, _) => Some((next.checked_sub(nth as u32)?, true)),
                    },
                    "@" => Some((text.parse().ok()?, true)),
                    _ => {
                        let offset = match (kind, text.split_once('>')) {
                            ("~", Some((from, to))) => self.offset(id(from)?, id(to)?)?,
                            _ => field.parse().ok()?,
                        };
                        let index = i64::from(base?).checked_add(offset)?;
                        Some((u32::try_from(index).ok()?, false))
                    }
                }
            })
            .collect::<Option<Vec<_>>>()
            .filter(|refs| refs.iter().all(|&(index, _)| index < self.max))
    }
}

fn axes<'a>(state: &'a SheetCrdt, sheet: &'a SheetStore) -> (Axis<'a, RowId>, Axis<'a, ColId>) {
    (
        Axis {
            entries: &state.rows,
            live: &sheet.rows,
            max: EXCEL_MAX_ROWS,
        },
        Axis {
            entries: &state.cols,
            live: &sheet.cols,
            max: EXCEL_MAX_COLS,
        },
    )
}

/// Writes the anchors of `formula` as A1 references for the cell `base`.
fn project_formula(
    sheets: &BTreeMap<SheetId, SheetCrdt>,
    wb: &Workbook,
    base: Option<(u32, u32)>,
    formula: &str,
) -> String {
    let mut out = String::with_capacity(formula.len());
    for (nth, part) in formula.split(MARK).enumerate() {
        if nth % 2 == 0 {
            out.push_str(part);
        } else {
            match project_anchor(sheets, wb, base, part) {
                Some(reference) => out.push_str(&reference),
                None => out.push_str("#REF!"),
            }
        }
    }
    out
}

fn project_anchor(
    sheets: &BTreeMap<SheetId, SheetCrdt>,
    wb: &Workbook,
    base: Option<(u32, u32)>,
    anchor: &str,
) -> Option<String> {
    let (kind, rest) = (anchor.get(..1)?, anchor.get(1..)?);
    let (own, rest) = (rest.get(..1)?, rest.get(1..)?);
    let mut fields: Vec<&str> = rest.split(',').collect();
    let op = fields.pop()?;
    let id = SheetId(fields.first()?.parse().ok()?);
    let sheet = wb.sheet(id)?;
    let (row_axis, col_axis) = axes(sheets.get(&id)?, sheet);
    let (row_fields, col_fields) = match (kind, &fields[1..]) {
        ("R", ends) => (ends, &[][..]),
        ("K", ends) => (&[][..], ends),
        (_, both) => both.split_at(both.len() / 2),
    };
    let rows = row_axis.resolve(row_fields, base.map(|b| b.0))?;
    let cols = col_axis.resolve(col_fields, base.map(|b| b.1))?;
    let reference = match (rows.as_slice(), cols.as_slice()) {
        (&[row], &[col]) => FormulaPiece::Cell { row, col }.to_string(),
        (&[from, to], &[]) => FormulaPiece::Rows { from, op, to }.to_string(),
        (&[], &[from, to]) => FormulaPiece::Cols { from, op, to }.to_string(),
        (&[r1, r2], &[c1, c2]) => format!(
            "{}{op}{}",
            FormulaPiece::Cell { row: r1, col: c1 },
            FormulaPiece::Cell { row: r2, col: c2 }
        ),
        _ => return None,
    };
    Some(if own == "!" {
        format!("{}!{reference}", quote_sheet_name(&sheet.name))
    } else {
        reference
    })
}

/// `ranges` with deleted ends moved to the nearest row or column still inside.
fn project_ranges(
    state: &SheetCrdt,
    sheet: &SheetStore,
    ranges: &[StableRange],
) -> Vec<StableRange> {
    let (rows, cols) = axes(state, sheet);
    ranges
        .iter()
        .filter_map(|range| {
            let mut out = *range;
            if range.end_row != RowId::LAST {
                let (start, end) = rows.span(range.start_row, range.end_row)?;
                out.start_row = sheet.rows.id_at(start)?;
                out.end_row = sheet.rows.id_at(end)?;
            } else if range.start_row != RowId::FIRST {
                out.start_row = sheet.rows.id_at(rows.place(range.start_row)?.0)?;
            }
            if range.end_col != ColId::LAST {
                let (start, end) = cols.span(range.start_col, range.end_col)?;
                out.start_col = sheet.cols.id_at(start)?;
                out.end_col = sheet.cols.id_at(end)?;
            } else if range.start_col != ColId::FIRST {
                out.start_col = sheet.cols.id_at(cols.place(range.start_col)?.0)?;
            }
            Some(out)
        })
        .collect()
}

/// Rebuilds the conditional formats, data validations and defined names of `wb`.
pub(crate) fn project_rules(
    records: &Records,
    sheets: &BTreeMap<SheetId, SheetCrdt>,
    wb: &mut Workbook,
) {
    let mut names = Vec::new();
    let mut formats: BTreeMap<SheetId, Vec<ConditionalFormatRule>> = BTreeMap::new();
    let mut validations: BTreeMap<SheetId, Vec<(Hlc, DataValidationRule)>> = BTreeMap::new();
    for (key, reg) in records {
        let Some(record) = &reg.value else { continue };
        let home = key
            .sheet()
            .and_then(|id| Some((sheets.get(&id)?, wb.sheet(id)?)));
        match (record, home) {
            (Record::ConditionalFormat(rule), Some((state, sheet))) => {
                let mut rule = rule.clone();
                rule.ranges = project_ranges(state, sheet, &rule.ranges);
                let base = rule_base_cell(&rule.ranges, sheet);
                if base.is_some() {
                    for formula in rule.kind.formulas_mut() {
                        *formula = project_formula(sheets, wb, base, formula);
                    }
                    formats.entry(sheet.id).or_default().push(rule);
                }
            }
            (Record::DataValidation(rule), Some((state, sheet))) => {
                let mut rule = rule.clone();
                rule.ranges = project_ranges(state, sheet, &rule.ranges);
                validations
                    .entry(sheet.id)
                    .or_default()
                    .push((reg.hlc, rule));
            }
            (Record::DefinedName(name), home) if name.scope.is_none() || home.is_some() => {
                let mut name = name.clone();
                name.formula = project_formula(sheets, wb, None, &name.formula);
                names.push(name);
            }
            _ => {}
        }
    }

    let mut ready: BTreeMap<SheetId, Vec<DataValidationRule>> = BTreeMap::new();
    for (id, rules) in validations {
        let Some(sheet) = wb.sheet(id) else { continue };
        let ready = ready.entry(id).or_default();
        for (hlc, rule) in &rules {
            // A cell has one validation: where two people set different ones at once, the later wins.
            let newer = rules
                .iter()
                .filter(|(other, _)| other > hlc)
                .flat_map(|(_, rule)| &rule.ranges);
            let mut rule = rule.clone();
            rule.ranges = cut_ranges(sheet, rule.ranges, newer);
            let base = rule_base_cell(&rule.ranges, sheet);
            if base.is_some() {
                for formula in rule.kind.formulas_mut() {
                    *formula = project_formula(sheets, wb, base, formula);
                }
                ready.push(rule);
            }
        }
    }

    wb.defined_names = names;
    for sheet in &mut wb.sheets {
        sheet.conditional_formats = formats.remove(&sheet.id).unwrap_or_default();
        sheet.data_validations = ready.remove(&sheet.id).unwrap_or_default();
    }
}

fn cut_ranges<'a>(
    sheet: &SheetStore,
    ranges: Vec<StableRange>,
    cuts: impl Iterator<Item = &'a StableRange>,
) -> Vec<StableRange> {
    let rect = |range: &StableRange| resolve_stable_range(range, &sheet.rows, &sheet.cols);
    let before: Vec<VisualRect> = ranges.iter().filter_map(rect).collect();
    let mut after = before.clone();
    for cut in cuts.filter_map(rect) {
        after = after.into_iter().flat_map(|r| r.minus(cut)).collect();
    }
    if after == before {
        return ranges;
    }
    after
        .into_iter()
        .filter_map(|rect| sheet.stable_range(rect))
        .collect()
}

#[cfg(test)]
mod utf8_tests {
    use super::*;

    #[test]
    fn retarget_anchored_formula_never_panics_on_multibyte_utf8_anchor_payloads() {
        let samples = [
            "中文名称测试",
            "表格区域",
            "Đơn hàng nhãn mác",
            "📊🚀🎯🔥",
            "a中文,0,1",
            "aĐơn,0,1",
            "a📊,0,1",
        ];

        for sample in samples {
            let bounds: Vec<usize> = sample
                .char_indices()
                .map(|(i, _)| i)
                .chain(std::iter::once(sample.len()))
                .filter(|&len| len > 0)
                .collect();
            for &end in &bounds {
                let payload = &sample[..end];
                let crafted = format!("SUM({MARK}{payload}{MARK})");
                // Previously panicked at `&anchor[..2]` when byte 2 split a multi-byte char!
                let out = retarget_anchored_formula(&crafted, SheetId(0), SheetId(1));
                assert_eq!(out, crafted);
            }
        }

        // Valid ASCII anchor still retargets properly
        let valid = format!("SUM({MARK}C!0,r1,c1,{MARK})");
        assert_eq!(
            retarget_anchored_formula(&valid, SheetId(0), SheetId(7)),
            format!("SUM({MARK}C!7,r1,c1,{MARK})")
        );
    }
}
