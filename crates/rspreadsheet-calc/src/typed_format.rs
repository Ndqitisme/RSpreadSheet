//! Number format that a typed formula brings to a cell still formatted as General.

use rspreadsheet_locale::{LocaleId, NumberCulture, is_date_num_fmt};
use rspreadsheet_model::{ColId, RowId, SheetId, Workbook};

use crate::ast::{BinaryOp, BoundAxis, BoundSheet, BuiltinOrLambda, ExprAst, UnaryOp};

/// Built-in number format id and custom code.
pub type NumberFormat = (u16, Option<String>);

#[derive(Clone, Copy, PartialEq)]
enum Kind {
    Date,
    Percent,
    Number,
}

/// How deep an expression is searched for the reference that decides its format.
const MAX_DEPTH: u32 = 16;

/// The format a typed date (`with_time`: a date and time) gets in the workbook's language.
#[must_use]
pub fn typed_date_format(culture: &NumberCulture, with_time: bool) -> (u16, Option<&'static str>) {
    match (culture.decimal_sep == ',', with_time) {
        // Built-in formats 14 and 22 follow the language: `yyyy/m/d` in Chinese.
        (false, false) if culture.locale == LocaleId::ZhCn => (14, None),
        (false, true) if culture.locale == LocaleId::ZhCn => (22, None),
        (true, false) => (14, None),
        (true, true) => (164, Some("dd/mm/yyyy hh:mm")),
        (false, false) => (164, Some("mm/dd/yyyy")),
        (false, true) => (164, Some("mm/dd/yyyy hh:mm")),
    }
}

/// The format Excel gives a General cell when `ast` is typed into it on `sheet`: a date for
/// `TODAY` and `DATE`, else the format of the first formatted cell the result is made from.
#[must_use]
pub fn typed_formula_format(
    wb: &Workbook,
    culture: &NumberCulture,
    sheet: SheetId,
    ast: &ExprAst,
) -> Option<NumberFormat> {
    find(wb, culture, sheet, ast, 0).map(|(format, _)| format)
}

fn find(
    wb: &Workbook,
    culture: &NumberCulture,
    sheet: SheetId,
    ast: &ExprAst,
    depth: u32,
) -> Option<(NumberFormat, Kind)> {
    if depth > MAX_DEPTH {
        return None;
    }
    let within = |ast: &ExprAst| find(wb, culture, sheet, ast, depth + 1);
    match ast {
        ExprAst::CellRef(cell) => cell_format(wb, sheet, &cell.sheet, &cell.row, &cell.col),
        ExprAst::RangeRef(area) => cell_format(wb, sheet, &area.sheet, &area.r1, &area.c1),
        ExprAst::UnaryOp { op: UnaryOp::Percent, .. } => None,
        ExprAst::UnaryOp { expr, .. } => within(expr),
        ExprAst::BinaryOp { op, lhs, rhs } => match op {
            BinaryOp::Add | BinaryOp::Sub => match (within(lhs), within(rhs)) {
                // The days between two dates are a plain number.
                (Some((_, Kind::Date)), Some((_, Kind::Date))) => None,
                (left, right) => left.or(right),
            },
            BinaryOp::Mul | BinaryOp::Div => {
                let left = within(lhs).filter(|(_, kind)| *kind == Kind::Number);
                match op {
                    BinaryOp::Mul => {
                        left.or_else(|| within(rhs).filter(|(_, kind)| *kind == Kind::Number))
                    }
                    // Money over money is a ratio.
                    _ => left.filter(|_| within(rhs).is_none()),
                }
            }
            _ => None,
        },
        ExprAst::FuncCall { func: BuiltinOrLambda::Named(name), args } => {
            let is = |other: &str| name.eq_ignore_ascii_case(other);
            if is("TODAY") || is("DATE") || is("NOW") {
                let (id, code) = typed_date_format(culture, is("NOW"));
                Some(((id, code.map(str::to_string)), Kind::Date))
            } else if is("TIME") {
                Some(((18, None), Kind::Date))
            } else if is("SUM") || is("AVERAGE") || is("MIN") || is("MAX") {
                within(args.first()?)
            } else {
                None
            }
        }
        _ => None,
    }
}

fn cell_format(
    wb: &Workbook,
    own_sheet: SheetId,
    sheet: &BoundSheet,
    row: &BoundAxis<RowId>,
    col: &BoundAxis<ColId>,
) -> Option<(NumberFormat, Kind)> {
    let sheet = match sheet {
        BoundSheet::Current => own_sheet,
        BoundSheet::Local(id) => *id,
        _ => return None,
    };
    let (BoundAxis::Live { id: row, .. }, BoundAxis::Live { id: col, .. }) = (row, col) else {
        return None;
    };
    let style = wb.styles.get(wb.sheet(sheet)?.get_style(*row, *col));
    let (id, code) = (style.num_fmt_id, style.num_fmt_code.as_deref());
    let kind = match code {
        _ if is_date_num_fmt(id, code) => Kind::Date,
        None if matches!(id, 0 | 49) => return None,
        Some(code) if code == "@" || code.eq_ignore_ascii_case("general") => return None,
        _ if matches!(id, 9 | 10) || code.is_some_and(|code| code.contains('%')) => Kind::Percent,
        _ => Kind::Number,
    };
    Some(((id, code.map(str::to_string)), kind))
}
