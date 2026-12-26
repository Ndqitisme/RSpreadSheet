//! Shared formula coordinate translator (`<f t="shared" si="...">`).

use rspreadsheet_model::formula_refs::{AxisRef, FormulaPiece, split_formula_refs};
use rspreadsheet_model::{EXCEL_MAX_COLS, EXCEL_MAX_ROWS};

/// Moves the relative references of a shared formula template from
/// `master_pos = (row_0based, col_0based)` to `target_pos = (row_0based, col_0based)`. References
/// that leave the sheet become `#REF!`.
pub fn translate_shared_formula(
    master_formula: &str,
    master_pos: (u32, u32),
    target_pos: (u32, u32),
) -> String {
    if master_pos == target_pos || master_formula.is_empty() {
        return master_formula.to_string();
    }
    map_references(master_formula, |piece| shift_piece(piece, master_pos, target_pos))
}

/// Rewrites a formula copied from `master_pos` to `target_pos` with rows and columns swapped: a
/// relative reference two rows below its formula ends up two columns to the right of it.
///
/// References with an absolute part (`$A1`) have no swapped form and shift as in a plain copy.
pub fn transpose_formula(
    master_formula: &str,
    master_pos: (u32, u32),
    target_pos: (u32, u32),
) -> String {
    let row_from = shift(master_pos.1, target_pos.0, EXCEL_MAX_ROWS);
    let col_from = shift(master_pos.0, target_pos.1, EXCEL_MAX_COLS);
    map_references(master_formula, |piece| match piece {
        FormulaPiece::Cell {
            row: row @ (_, false),
            col: col @ (_, false),
        } => row_from(col)
            .zip(col_from(row))
            .map(|(row, col)| FormulaPiece::Cell { row, col }),
        FormulaPiece::Rows {
            from: from @ (_, false),
            op,
            to: to @ (_, false),
        } => col_from(from)
            .zip(col_from(to))
            .map(|(from, to)| FormulaPiece::Cols { from, op, to }),
        FormulaPiece::Cols {
            from: from @ (_, false),
            op,
            to: to @ (_, false),
        } => row_from(from)
            .zip(row_from(to))
            .map(|(from, to)| FormulaPiece::Rows { from, op, to }),
        other => shift_piece(other, master_pos, target_pos),
    })
}

fn shift_piece(piece: FormulaPiece<'_>, from: (u32, u32), to: (u32, u32)) -> Option<FormulaPiece<'_>> {
    let row_at = shift(from.0, to.0, EXCEL_MAX_ROWS);
    let col_at = shift(from.1, to.1, EXCEL_MAX_COLS);
    match piece {
        FormulaPiece::Cell { row, col } => row_at(row)
            .zip(col_at(col))
            .map(|(row, col)| FormulaPiece::Cell { row, col }),
        FormulaPiece::Rows { from, op, to } => row_at(from)
            .zip(row_at(to))
            .map(|(from, to)| FormulaPiece::Rows { from, op, to }),
        FormulaPiece::Cols { from, op, to } => col_at(from)
            .zip(col_at(to))
            .map(|(from, to)| FormulaPiece::Cols { from, op, to }),
        other => Some(other),
    }
}

/// Moves an index as far as `from` is from `to`; absolute ones stay.
fn shift(from: u32, to: u32, limit: u32) -> impl Fn(AxisRef) -> Option<AxisRef> {
    move |(idx, abs)| {
        if abs {
            return Some((idx, abs));
        }
        let moved = i64::from(idx) + i64::from(to) - i64::from(from);
        u32::try_from(moved).ok().filter(|&i| i < limit).map(|i| (i, abs))
    }
}

/// Rewrites every reference with `change`; one it gives nothing for becomes `#REF!`.
fn map_references<'a>(
    formula: &'a str,
    change: impl Fn(FormulaPiece<'a>) -> Option<FormulaPiece<'a>>,
) -> String {
    split_formula_refs(formula)
        .into_iter()
        .map(|piece| change(piece).unwrap_or(FormulaPiece::Text("#REF!")).to_string())
        .collect()
}
