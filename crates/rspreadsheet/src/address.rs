//! A1 cell and range address parsing and formatting (`"Sheet1!B2"`, `"'Kho hàng'!A1:D10"`).

use std::fmt;

pub use rspreadsheet_model::{
    VisualRect, col_index_to_letters, col_letters_to_index, format_a1, quote_sheet_name,
    unquote_sheet_name,
};
use rspreadsheet_model::parse_a1_cell;

use crate::error::SpreadsheetError;

/// Parsed A1 single-cell reference with optional worksheet qualifier.
#[derive(Clone, PartialEq, Eq, Hash, Debug)]
pub struct CellAddress {
    /// Unquoted worksheet name when specified (`"Sheet1!B2"` -> `Some("Sheet1")`).
    pub sheet: Option<String>,
    /// Zero-based row index (`0` = row `1`).
    pub row: u32,
    /// Zero-based column index (`0` = column `A`).
    pub col: u32,
}

impl CellAddress {
    /// Formats this cell address as an Excel A1 reference (`"B2"` or `"'Kho hàng'!B2"`).
    #[must_use]
    pub fn to_a1(&self) -> String {
        let cell = format_a1(self.row, self.col, false, false);
        match &self.sheet {
            Some(sheet) => format!("{}!{cell}", quote_sheet_name(sheet)),
            None => cell,
        }
    }
}

impl fmt::Display for CellAddress {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&self.to_a1())
    }
}

/// Parsed A1 rectangular cell range with optional worksheet qualifier.
#[derive(Clone, PartialEq, Eq, Hash, Debug)]
pub struct RangeAddress {
    /// Unquoted worksheet name when specified (`"Sheet1!A1:C10"` -> `Some("Sheet1")`).
    pub sheet: Option<String>,
    /// Normalized zero-based rectangle (`top_row <= bottom_row`, `left_col <= right_col`).
    pub rect: VisualRect,
}

impl RangeAddress {
    /// Formats this range address as an Excel A1 reference (`"A1:C10"` or `"Sheet1!A1:C10"`).
    #[must_use]
    pub fn to_a1(&self) -> String {
        let start = format_a1(self.rect.top_row, self.rect.left_col, false, false);
        let body = if self.rect.is_single_cell() {
            start
        } else {
            let end = format_a1(self.rect.bottom_row, self.rect.right_col, false, false);
            format!("{start}:{end}")
        };
        match &self.sheet {
            Some(sheet) => format!("{}!{body}", quote_sheet_name(sheet)),
            None => body,
        }
    }
}

impl fmt::Display for RangeAddress {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&self.to_a1())
    }
}

/// Splits an optional `"Sheet!"` or `"'Quoted Sheet'!"` prefix from an A1 cell or range reference,
/// properly respecting escaped doubled apostrophes (`''`) and `!` inside quoted sheet names.
fn split_sheet_prefix(raw: &str) -> Result<(Option<String>, &str), SpreadsheetError> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return Err(SpreadsheetError::InvalidAddress {
            input: raw.to_string(),
            reason: "address is empty".to_string(),
        });
    }

    if let Some(after_quote) = trimmed.strip_prefix('\'') {
        let mut idx = 0usize;
        let bytes = after_quote.as_bytes();
        while idx < bytes.len() {
            if bytes[idx] == b'\'' {
                if idx + 1 < bytes.len() && bytes[idx + 1] == b'\'' {
                    idx += 2;
                    continue;
                }
                let quoted_token = &trimmed[..idx + 2];
                let rest = &after_quote[idx + 1..];
                let Some(ref_part) = rest.strip_prefix('!') else {
                    return Err(SpreadsheetError::InvalidAddress {
                        input: raw.to_string(),
                        reason: "expected '!' immediately after quoted worksheet name".to_string(),
                    });
                };
                let Some(sheet_name) = unquote_sheet_name(quoted_token) else {
                    return Err(SpreadsheetError::InvalidAddress {
                        input: raw.to_string(),
                        reason: "malformed quoted worksheet name".to_string(),
                    });
                };
                return Ok((Some(sheet_name), ref_part.trim()));
            }
            idx += 1;
        }
        return Err(SpreadsheetError::InvalidAddress {
            input: raw.to_string(),
            reason: "unterminated single quote in worksheet name".to_string(),
        });
    }

    if let Some((sheet_part, ref_part)) = trimmed.split_once('!') {
        let sheet_name = sheet_part.trim();
        if sheet_name.is_empty() {
            return Err(SpreadsheetError::InvalidAddress {
                input: raw.to_string(),
                reason: "empty worksheet name before '!'".to_string(),
            });
        }
        return Ok((Some(sheet_name.to_string()), ref_part.trim()));
    }

    Ok((None, trimmed))
}

/// Parses an A1 single-cell address such as `"B2"`, `"$A$1"`, `"Sheet1!C10"`, or `"'Kho hàng'!B2"`.
pub fn parse_cell_address(address: &str) -> Result<CellAddress, SpreadsheetError> {
    let (sheet, cell_part) = split_sheet_prefix(address)?;
    let Some((row, col, _, _)) = parse_a1_cell(cell_part) else {
        return Err(SpreadsheetError::InvalidAddress {
            input: address.to_string(),
            reason: format!("expected A1 cell reference, got {cell_part:?}"),
        });
    };
    Ok(CellAddress { sheet, row, col })
}

/// Parses an A1 rectangular range address such as `"A1:C10"`, `"Sheet1!B2:D5"`,
/// `"'Kho hàng'!$A$1:$B$2"`, or a single cell `"B2"` (normalized to `B2:B2`).
///
/// Reversed ranges like `"C10:A1"` are normalized so `top_row <= bottom_row` and
/// `left_col <= right_col`.
pub fn parse_range_address(address: &str) -> Result<RangeAddress, SpreadsheetError> {
    let (sheet, range_part) = split_sheet_prefix(address)?;
    if let Some((left, right)) = range_part.split_once(':') {
        let left_trim = left.trim();
        let right_trim = right.trim();
        let Some((r1, c1, _, _)) = parse_a1_cell(left_trim) else {
            return Err(SpreadsheetError::InvalidAddress {
                input: address.to_string(),
                reason: format!("invalid range start cell {left_trim:?}"),
            });
        };
        let Some((r2, c2, _, _)) = parse_a1_cell(right_trim) else {
            return Err(SpreadsheetError::InvalidAddress {
                input: address.to_string(),
                reason: format!("invalid range end cell {right_trim:?}"),
            });
        };
        Ok(RangeAddress {
            sheet,
            rect: VisualRect::normalized(r1, c1, r2, c2),
        })
    } else {
        let Some((row, col, _, _)) = parse_a1_cell(range_part) else {
            return Err(SpreadsheetError::InvalidAddress {
                input: address.to_string(),
                reason: format!("expected A1 range or cell reference, got {range_part:?}"),
            });
        };
        Ok(RangeAddress {
            sheet,
            rect: VisualRect::normalized(row, col, row, col),
        })
    }
}
