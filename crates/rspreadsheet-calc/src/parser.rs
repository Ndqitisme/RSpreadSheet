//! Full Excel & Excel 365 formula lexer and Pratt precedence-climbing parser with bounded
//! nesting depth (`MAX_PARSE_DEPTH`), lexical `LET`/`LAMBDA` parameter disambiguation,
//! cross-sheet range validation, and automatic `_xlfn.`/`_xlws.`/`_xlpm.` stripping.

use std::fmt;

use rspreadsheet_locale::NumberCulture;
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::utf8::strip_ascii_prefix_ignore_case;
use rspreadsheet_model::{
    CellError, CellValue, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, SheetId, SheetStore, Workbook,
    col_letters_to_index, excel_names_eq_ignore_case, parse_a1_cell,
};

use crate::ast::{
    ArrayLiteralItem, AxisSpanWitness, BinaryOp, BoundAxis, BoundSheet, BuiltinOrLambda, ExprAst,
    StructuredItemSpec, UnaryOp, find_table_column_by_name, is_external_workbook_sheet_ref,
    resolve_table_visual_rect,
};
use crate::xlfn::strip_openxml_prefix;

/// Maximum nested parenthesis / function-call / operator / lexical-scope depth accepted by the
/// iterative parser (`1,024` levels — handles `500`-level nested parens, operators, `LET`, and `LAMBDA`
/// on `1 MiB` WASM stacks in `O(1)` call stack, while rejecting pathological multi-thousand-level bombs
/// with a clean [`ParseError`]).
pub const MAX_PARSE_DEPTH: usize = 1024;

/// Formula syntax or coordinate binding error with byte offset and human-readable reason.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct ParseError {
    pub offset: usize,
    pub message: String,
}

impl ParseError {
    pub fn new(offset: usize, message: impl Into<String>) -> Self {
        Self {
            offset,
            message: message.into(),
        }
    }
}

impl fmt::Display for ParseError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(
            f,
            "formula parse error at byte {}: {}",
            self.offset, self.message
        )
    }
}

impl std::error::Error for ParseError {}

#[derive(Clone, PartialEq, Debug)]
enum TokenKind {
    Number(f64),
    String(String),
    Error(CellError),
    /// Quoted sheet prefix immediately followed by `'!'` (`'Kho hàng'!` -> `"Kho hàng"`).
    QuotedSheetPrefix(String),
    /// Unquoted external workbook prefix immediately followed by `'!'` (`[1]Sheet1!` -> `"[1]Sheet1"`, `[1]!` -> `"[1]"`).
    ExternalSheetPrefix(String),
    /// Unquoted identifier, A1 coordinate (`$A$1`, `C2`, `$D`, `$5`), or function name (`_xlfn.XLOOKUP`).
    Ident(String),
    /// Balanced structured-reference bracket payload `[...]` (contents inside outermost brackets).
    StructuredBracket(String),
    Plus,
    Minus,
    Star,
    Slash,
    Caret,
    Percent,
    Amp,
    At,
    Hash,
    Colon,
    /// Trim-reference range operators (`.:.`, `:.`, `.:`) in Excel 365 (`A1.:.E10`).
    TrimColon { trim_lead: bool, trim_trail: bool },
    Bang,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
    LParen,
    RParen,
    LBrace,
    RBrace,
    /// Function argument separator (`,` in `en-US`/OpenXML, `;` in `vi-VN`).
    ArgSep,
    /// Array literal column separator (`,` in `en-US`, `\` in comma-decimal locales).
    ArrayColSep,
    /// Array literal row separator (`;`).
    Semicolon,
    Eof,
}

#[derive(Clone, Debug)]
struct Token {
    kind: TokenKind,
    offset: usize,
    had_leading_space: bool,
}

struct Lexer<'a> {
    src: &'a str,
    bytes: &'a [u8],
    pos: usize,
    culture: NumberCulture,
    brace_depth: u32,
    prev_ends_expr: bool,
    prev_was_comma_sep: bool,
    in_range_rhs_after_colon: bool,
    comma_arg_paren_stack: Vec<bool>,
    comma_arg_by_lparen: Vec<(usize, bool)>,
}

impl<'a> Lexer<'a> {
    fn new(src: &'a str, culture: NumberCulture) -> Self {
        let mut pos = 0;
        let bytes = src.as_bytes();
        // Skip optional leading whitespace + single leading '='
        while pos < bytes.len() && bytes[pos].is_ascii_whitespace() {
            pos += 1;
        }
        if pos < bytes.len() && bytes[pos] == b'=' {
            pos += 1;
        }
        let comma_arg_by_lparen = if culture.decimal_sep == ',' && src[pos..].contains(',') {
            precompute_vi_comma_arg_parens(src, pos)
        } else {
            Vec::new()
        };
        Self {
            src,
            bytes,
            pos,
            culture,
            brace_depth: 0,
            prev_ends_expr: false,
            prev_was_comma_sep: false,
            in_range_rhs_after_colon: false,
            comma_arg_paren_stack: Vec::new(),
            comma_arg_by_lparen,
        }
    }

    fn tokenize_all(&mut self) -> Result<Vec<Token>, ParseError> {
        let mut tokens = Vec::with_capacity(16);
        loop {
            let tok = self.next_token()?;
            let is_eof = tok.kind == TokenKind::Eof;
            self.prev_was_comma_sep = matches!(
                tok.kind,
                TokenKind::ArgSep | TokenKind::ArrayColSep
            ) && self.bytes.get(tok.offset) == Some(&b',');
            self.prev_ends_expr = matches!(
                tok.kind,
                TokenKind::Number(_)
                    | TokenKind::String(_)
                    | TokenKind::Error(_)
                    | TokenKind::Ident(_)
                    | TokenKind::StructuredBracket(_)
                    | TokenKind::RParen
                    | TokenKind::RBrace
                    | TokenKind::Percent
                    | TokenKind::Hash
            );
            if matches!(
                tok.kind,
                TokenKind::Colon | TokenKind::TrimColon { .. }
            ) {
                self.in_range_rhs_after_colon = true;
            } else if self.in_range_rhs_after_colon {
                // Keep `in_range_rhs_after_colon` active across optional sheet qualification
                // (`Sheet1!1:Sheet1!10,2` or `'Kho'!1:'Kho'!10,2`), clearing once the RHS
                // endpoint token itself has been consumed.
                let next_is_bang = matches!(tok.kind, TokenKind::Ident(_))
                    && self.pos < self.bytes.len()
                    && self.bytes[self.pos] == b'!';
                let keep = matches!(
                    tok.kind,
                    TokenKind::QuotedSheetPrefix(_)
                        | TokenKind::ExternalSheetPrefix(_)
                        | TokenKind::Bang
                ) || next_is_bang;
                if !keep {
                    self.in_range_rhs_after_colon = false;
                }
            }
            tokens.push(tok);
            if is_eof {
                break;
            }
        }
        Ok(tokens)
    }

    fn next_token(&mut self) -> Result<Token, ParseError> {
        let mut had_leading_space = false;
        while self.pos < self.bytes.len() && self.bytes[self.pos].is_ascii_whitespace() {
            had_leading_space = true;
            self.pos += 1;
        }

        let start = self.pos;
        if start >= self.bytes.len() {
            return Ok(Token {
                kind: TokenKind::Eof,
                offset: start,
                had_leading_space,
            });
        }

        let b = self.bytes[start];
        match b {
            b'"' => {
                self.pos += 1;
                let mut s = String::new();
                let mut closed = false;
                while self.pos < self.src.len() {
                    let ch = self.src[self.pos..].chars().next().unwrap();
                    self.pos += ch.len_utf8();
                    if ch == '"' {
                        if self.pos < self.bytes.len() && self.bytes[self.pos] == b'"' {
                            self.pos += 1;
                            s.push('"');
                        } else {
                            closed = true;
                            break;
                        }
                    } else {
                        s.push(ch);
                    }
                }
                if !closed {
                    return Err(ParseError::new(start, "unterminated string literal"));
                }
                Ok(Token {
                    kind: TokenKind::String(s),
                    offset: start,
                    had_leading_space,
                })
            }
            b'\'' => {
                self.pos += 1;
                let mut sheet_name = String::new();
                let mut closed = false;
                while self.pos < self.src.len() {
                    let ch = self.src[self.pos..].chars().next().unwrap();
                    self.pos += ch.len_utf8();
                    if ch == '\'' {
                        if self.pos < self.bytes.len() && self.bytes[self.pos] == b'\'' {
                            self.pos += 1;
                            sheet_name.push('\'');
                        } else {
                            closed = true;
                            break;
                        }
                    } else {
                        sheet_name.push(ch);
                    }
                }
                if !closed {
                    return Err(ParseError::new(start, "unterminated quoted sheet name"));
                }
                if self.pos >= self.bytes.len() || self.bytes[self.pos] != b'!' {
                    return Err(ParseError::new(
                        self.pos,
                        "expected '!' after quoted sheet name",
                    ));
                }
                self.pos += 1; // consume '!'
                if sheet_name.is_empty() {
                    return Err(ParseError::new(start, "empty sheet name in reference"));
                }
                Ok(Token {
                    kind: TokenKind::QuotedSheetPrefix(sheet_name),
                    offset: start,
                    had_leading_space,
                })
            }
            b'[' => {
                // 1. Recognize unquoted OpenXML external workbook prefix `[n]Sheet!` or `[n]!`
                // (e.g. `[1]Sheet1!A1`, `[1]Price!$A:$B`, `[1]!GlobalRate`).
                let mut i = start + 1;
                let digits_start = i;
                while i < self.bytes.len() && self.bytes[i].is_ascii_digit() {
                    i += 1;
                }
                if i > digits_start && i < self.bytes.len() && self.bytes[i] == b']' {
                    i += 1;
                    while i < self.src.len() {
                        let ch = self.src[i..].chars().next().unwrap_or('\0');
                        if ch == '!' {
                            let raw = self.src[start..i].to_string();
                            self.pos = i + 1;
                            return Ok(Token {
                                kind: TokenKind::ExternalSheetPrefix(raw),
                                offset: start,
                                had_leading_space,
                            });
                        }
                        if ch == '_' || ch == '.' || ch == '\\' || ch.is_alphanumeric() {
                            i += ch.len_utf8();
                        } else {
                            break;
                        }
                    }
                }

                // 2. Otherwise lex a balanced Excel structured table reference bracket `[...]`
                // respecting single-quote escapes (`'[`, `']`, `''`, `'#`, `'@`).
                let mut j = start + 1;
                let mut depth = 1usize;
                while j < self.bytes.len() {
                    let cur = self.bytes[j];
                    if cur == b'\'' {
                        if j + 1 < self.bytes.len()
                            && matches!(self.bytes[j + 1], b'\'' | b'[' | b']' | b'#' | b'@')
                        {
                            j += 2;
                            continue;
                        }
                        j += 1;
                        continue;
                    }
                    if cur == b'[' {
                        depth += 1;
                        if depth > 8 {
                            return Err(ParseError::new(
                                j,
                                "structured reference bracket nesting too deep",
                            ));
                        }
                        j += 1;
                    } else if cur == b']' {
                        depth -= 1;
                        if depth == 0 {
                            let inner = self.src[start + 1..j].to_string();
                            self.pos = j + 1;
                            return Ok(Token {
                                kind: TokenKind::StructuredBracket(inner),
                                offset: start,
                                had_leading_space,
                            });
                        }
                        j += 1;
                    } else {
                        let ch_len = self.src[j..].chars().next().map_or(1, char::len_utf8);
                        j += ch_len;
                    }
                }
                Err(ParseError::new(start, "unterminated '[' in structured reference"))
            }
            b'#' => {
                if let Some((err, consumed)) = try_lex_error_literal(&self.src[start..]) {
                    self.pos += consumed;
                    Ok(Token {
                        kind: TokenKind::Error(err),
                        offset: start,
                        had_leading_space,
                    })
                } else {
                    self.pos += 1;
                    Ok(Token {
                        kind: TokenKind::Hash,
                        offset: start,
                        had_leading_space,
                    })
                }
            }
            b'+' => {
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::Plus,
                    offset: start,
                    had_leading_space,
                })
            }
            b'-' => {
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::Minus,
                    offset: start,
                    had_leading_space,
                })
            }
            b'*' => {
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::Star,
                    offset: start,
                    had_leading_space,
                })
            }
            b'/' => {
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::Slash,
                    offset: start,
                    had_leading_space,
                })
            }
            b'^' => {
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::Caret,
                    offset: start,
                    had_leading_space,
                })
            }
            b'%' => {
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::Percent,
                    offset: start,
                    had_leading_space,
                })
            }
            b'&' => {
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::Amp,
                    offset: start,
                    had_leading_space,
                })
            }
            b'@' => {
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::At,
                    offset: start,
                    had_leading_space,
                })
            }
            b':' => {
                if self.pos + 1 < self.bytes.len() && self.bytes[self.pos + 1] == b'.' {
                    self.pos += 2;
                    Ok(Token {
                        kind: TokenKind::TrimColon {
                            trim_lead: false,
                            trim_trail: true,
                        },
                        offset: start,
                        had_leading_space,
                    })
                } else {
                    self.pos += 1;
                    Ok(Token {
                        kind: TokenKind::Colon,
                        offset: start,
                        had_leading_space,
                    })
                }
            }
            b'.' if self.pos + 1 < self.bytes.len() && self.bytes[self.pos + 1] == b':' => {
                if self.pos + 2 < self.bytes.len() && self.bytes[self.pos + 2] == b'.' {
                    self.pos += 3;
                    Ok(Token {
                        kind: TokenKind::TrimColon {
                            trim_lead: true,
                            trim_trail: true,
                        },
                        offset: start,
                        had_leading_space,
                    })
                } else {
                    self.pos += 2;
                    Ok(Token {
                        kind: TokenKind::TrimColon {
                            trim_lead: true,
                            trim_trail: false,
                        },
                        offset: start,
                        had_leading_space,
                    })
                }
            }
            b'!' => {
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::Bang,
                    offset: start,
                    had_leading_space,
                })
            }
            b'=' => {
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::Eq,
                    offset: start,
                    had_leading_space,
                })
            }
            b'<' => {
                if self.pos + 1 < self.bytes.len() && self.bytes[self.pos + 1] == b'>' {
                    self.pos += 2;
                    Ok(Token {
                        kind: TokenKind::Ne,
                        offset: start,
                        had_leading_space,
                    })
                } else if self.pos + 1 < self.bytes.len() && self.bytes[self.pos + 1] == b'=' {
                    self.pos += 2;
                    Ok(Token {
                        kind: TokenKind::Le,
                        offset: start,
                        had_leading_space,
                    })
                } else {
                    self.pos += 1;
                    Ok(Token {
                        kind: TokenKind::Lt,
                        offset: start,
                        had_leading_space,
                    })
                }
            }
            b'>' => {
                if self.pos + 1 < self.bytes.len() && self.bytes[self.pos + 1] == b'=' {
                    self.pos += 2;
                    Ok(Token {
                        kind: TokenKind::Ge,
                        offset: start,
                        had_leading_space,
                    })
                } else {
                    self.pos += 1;
                    Ok(Token {
                        kind: TokenKind::Gt,
                        offset: start,
                        had_leading_space,
                    })
                }
            }
            b'(' => {
                if self.brace_depth == 0 && self.culture.decimal_sep == ',' {
                    let treat_as_arg_sep = self
                        .comma_arg_by_lparen
                        .binary_search_by_key(&start, |&(off, _)| off)
                        .ok()
                        .is_some_and(|idx| self.comma_arg_by_lparen[idx].1);
                    self.comma_arg_paren_stack.push(treat_as_arg_sep);
                }
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::LParen,
                    offset: start,
                    had_leading_space,
                })
            }
            b')' => {
                if self.brace_depth == 0 && self.culture.decimal_sep == ',' {
                    let _ = self.comma_arg_paren_stack.pop();
                }
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::RParen,
                    offset: start,
                    had_leading_space,
                })
            }
            b'{' => {
                self.brace_depth += 1;
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::LBrace,
                    offset: start,
                    had_leading_space,
                })
            }
            b'}' => {
                self.brace_depth = self.brace_depth.saturating_sub(1);
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::RBrace,
                    offset: start,
                    had_leading_space,
                })
            }
            b'\\' if self.brace_depth > 0 => {
                self.pos += 1;
                Ok(Token {
                    kind: TokenKind::ArrayColSep,
                    offset: start,
                    had_leading_space,
                })
            }
            b';' => {
                self.pos += 1;
                let kind = if self.brace_depth > 0 {
                    TokenKind::Semicolon
                } else if self.culture.list_sep == ';' {
                    TokenKind::ArgSep
                } else {
                    TokenKind::Semicolon
                };
                Ok(Token {
                    kind,
                    offset: start,
                    had_leading_space,
                })
            }
            b',' if self.culture.decimal_sep != ',' => {
                self.pos += 1;
                let kind = if self.brace_depth > 0 {
                    TokenKind::ArrayColSep
                } else {
                    TokenKind::ArgSep
                };
                Ok(Token {
                    kind,
                    offset: start,
                    had_leading_space,
                })
            }
            b',' if self.culture.decimal_sep == ',' => {
                if !self.prev_ends_expr
                    && !self.prev_was_comma_sep
                    && self.pos + 1 < self.bytes.len()
                    && self.bytes[self.pos + 1].is_ascii_digit()
                {
                    self.lex_number(start, had_leading_space)
                } else {
                    self.pos += 1;
                    let kind = if self.brace_depth > 0 {
                        TokenKind::ArrayColSep
                    } else {
                        TokenKind::ArgSep
                    };
                    Ok(Token {
                        kind,
                        offset: start,
                        had_leading_space,
                    })
                }
            }
            b'.' if self.culture.decimal_sep == '.'
                && self.pos + 1 < self.bytes.len()
                && self.bytes[self.pos + 1].is_ascii_digit() =>
            {
                self.lex_number(start, had_leading_space)
            }
            b'0'..=b'9' => {
                let mut d_end = start;
                while d_end < self.bytes.len() && self.bytes[d_end].is_ascii_digit() {
                    d_end += 1;
                }
                let next_is_range_colon = d_end < self.bytes.len()
                    && (self.bytes[d_end] == b':'
                        || (self.bytes[d_end] == b'.'
                            && d_end + 1 < self.bytes.len()
                            && self.bytes[d_end + 1] == b':'));
                if next_is_range_colon {
                    self.pos = d_end;
                    return Ok(Token {
                        kind: TokenKind::Ident(self.src[start..d_end].to_string()),
                        offset: start,
                        had_leading_space,
                    });
                }
                self.lex_number(start, had_leading_space)
            }
            _ => {
                let ch = self.src[start..].chars().next().unwrap();
                if is_ident_start(ch) {
                    self.pos += ch.len_utf8();
                    while self.pos < self.src.len() {
                        let c = self.src[self.pos..].chars().next().unwrap();
                        if c == '.'
                            && self.pos + 1 < self.bytes.len()
                            && self.bytes[self.pos + 1] == b':'
                        {
                            break;
                        }
                        if is_ident_continue(c) {
                            self.pos += c.len_utf8();
                        } else {
                            break;
                        }
                    }
                    Ok(Token {
                        kind: TokenKind::Ident(self.src[start..self.pos].to_string()),
                        offset: start,
                        had_leading_space,
                    })
                } else {
                    Err(ParseError::new(
                        start,
                        format!("unexpected character {ch:?}"),
                    ))
                }
            }
        }
    }

    fn lex_number(&mut self, start: usize, had_leading_space: bool) -> Result<Token, ParseError> {
        let dec = self.culture.decimal_sep as u8;
        while self.pos < self.bytes.len() && self.bytes[self.pos].is_ascii_digit() {
            self.pos += 1;
        }
        let comma_splits_args_here = dec == b','
            && start < self.pos
            && (self.in_range_rhs_after_colon
                || (self.brace_depth == 0
                    && self
                        .comma_arg_paren_stack
                        .last()
                        .copied()
                        .unwrap_or(false)));
        if !comma_splits_args_here
            && self.pos < self.bytes.len()
            && self.bytes[self.pos] == dec
            && !(dec == b'.'
                && self.pos + 1 < self.bytes.len()
                && self.bytes[self.pos + 1] == b':')
            && (dec != b','
                || (self.pos + 1 < self.bytes.len()
                    && self.bytes[self.pos + 1].is_ascii_digit()))
        {
            self.pos += 1;
            while self.pos < self.bytes.len() && self.bytes[self.pos].is_ascii_digit() {
                self.pos += 1;
            }
            if dec == b','
                && self.pos + 1 < self.bytes.len()
                && self.bytes[self.pos] == b','
                && self.bytes[self.pos + 1].is_ascii_digit()
            {
                return Err(ParseError::new(
                    self.pos,
                    "ambiguous unspaced comma-separated digit list in vi-VN formula mode",
                ));
            }
        }
        if self.pos < self.bytes.len() && matches!(self.bytes[self.pos], b'e' | b'E') {
            let save = self.pos;
            self.pos += 1;
            if self.pos < self.bytes.len() && matches!(self.bytes[self.pos], b'+' | b'-') {
                self.pos += 1;
            }
            let exp_digits_start = self.pos;
            while self.pos < self.bytes.len() && self.bytes[self.pos].is_ascii_digit() {
                self.pos += 1;
            }
            if self.pos == exp_digits_start {
                self.pos = save;
            }
        }

        let raw = &self.src[start..self.pos];
        let normalized = if dec != b'.' {
            raw.replace(self.culture.decimal_sep, ".")
        } else {
            raw.to_string()
        };
        let val: f64 = normalized
            .parse()
            .map_err(|_| ParseError::new(start, format!("invalid numeric literal {raw:?}")))?;
        if !val.is_finite() {
            return Err(ParseError::new(
                start,
                format!("numeric literal {raw:?} overflows IEEE 754 f64"),
            ));
        }
        Ok(Token {
            kind: TokenKind::Number(if val == 0.0 { 0.0 } else { val }),
            offset: start,
            had_leading_space,
        })
    }
}

fn is_ident_start(ch: char) -> bool {
    ch == '$' || ch == '_' || ch == '\\' || ch.is_alphabetic()
}

fn is_ident_continue(ch: char) -> bool {
    ch == '$' || ch == '_' || ch == '.' || ch == '\\' || ch.is_alphanumeric()
}

/// Finds the calls of a `vi-VN` formula whose `,` separates arguments although Vietnamese writes `;`
/// (`=VLOOKUP(A1,B1:C3,2,0)`), by the byte offset of their `(`.
///
/// `digits,digits` alone is a decimal, always: the app itself shows `1.5` as `1,5`, so `=SUM(A1*0,08)`
/// must keep its value when it is entered again. A call is read with `,` separators only when one of
/// its commas cannot be a decimal one.
fn precompute_vi_comma_arg_parens(src: &str, start_pos: usize) -> Vec<(usize, bool)> {
    #[derive(Clone, Copy)]
    struct ScanFrame {
        open_offset: usize,
        is_call_paren: bool,
        has_decimal_then_spaced_comma: bool,
        has_spaced_arg_sep: bool,
        has_unspaced_arg_sep: bool,
    }

    let bytes = src.as_bytes();
    let mut i = start_pos;
    let mut brace_depth = 0u32;
    let mut has_top_semicolon = false;
    // Whether a `(` here opens a call.
    let mut follows_callee = false;
    let mut stack: Vec<ScanFrame> = Vec::new();
    let mut closed: Vec<ScanFrame> = Vec::new();

    while i < bytes.len() {
        let b = bytes[i];
        if b.is_ascii_whitespace() {
            follows_callee = false;
            i += 1;
            continue;
        }
        match b {
            b'"' => {
                follows_callee = false;
                i += 1;
                while i < bytes.len() {
                    if bytes[i] == b'"' {
                        i += 1;
                        if i < bytes.len() && bytes[i] == b'"' {
                            i += 1;
                        } else {
                            break;
                        }
                    } else {
                        i += 1;
                    }
                }
            }
            b'\'' => {
                follows_callee = false;
                i += 1;
                while i < bytes.len() {
                    if bytes[i] == b'\'' {
                        i += 1;
                        if i < bytes.len() && bytes[i] == b'\'' {
                            i += 1;
                        } else {
                            break;
                        }
                    } else {
                        i += 1;
                    }
                }
            }
            b'[' => {
                follows_callee = false;
                i += 1;
                let mut depth = 1usize;
                while i < bytes.len() && depth > 0 {
                    if bytes[i] == b'\''
                        && i + 1 < bytes.len()
                        && matches!(bytes[i + 1], b'\'' | b'[' | b']' | b'#' | b'@')
                    {
                        i += 2;
                        continue;
                    }
                    if bytes[i] == b'[' {
                        depth += 1;
                    } else if bytes[i] == b']' {
                        depth -= 1;
                    }
                    i += 1;
                }
            }
            b'{' => {
                follows_callee = false;
                brace_depth = brace_depth.saturating_add(1);
                i += 1;
            }
            b'}' => {
                follows_callee = false;
                brace_depth = brace_depth.saturating_sub(1);
                i += 1;
            }
            b';' => {
                follows_callee = false;
                if brace_depth == 0 {
                    has_top_semicolon = true;
                }
                i += 1;
            }
            b'(' if brace_depth == 0 => {
                stack.push(ScanFrame {
                    open_offset: i,
                    is_call_paren: follows_callee,
                    has_decimal_then_spaced_comma: false,
                    has_spaced_arg_sep: false,
                    has_unspaced_arg_sep: false,
                });
                follows_callee = false;
                i += 1;
            }
            b')' if brace_depth == 0 => {
                if let Some(frame) = stack.pop() {
                    closed.push(frame);
                }
                follows_callee = true;
                i += 1;
            }
            b',' if brace_depth == 0 => {
                follows_callee = false;
                if let Some(top) = stack.last_mut() {
                    let prev_digit = i > start_pos && bytes[i - 1].is_ascii_digit();
                    let next_digit = i + 1 < bytes.len() && bytes[i + 1].is_ascii_digit();
                    let next_space = i + 1 < bytes.len() && bytes[i + 1].is_ascii_whitespace();
                    if prev_digit && next_digit {
                        let mut k = i - 1;
                        while k > start_pos && bytes[k - 1].is_ascii_digit() {
                            k -= 1;
                        }
                        let attached_prefix = k > start_pos
                            && (bytes[k - 1].is_ascii_alphabetic()
                                || matches!(bytes[k - 1], b'_' | b'$' | b'.' | b':'));
                        let prev_chained = k >= start_pos + 2
                            && bytes[k - 1] == b','
                            && bytes[k - 2].is_ascii_digit();
                        let mut m = i + 1;
                        while m < bytes.len() && bytes[m].is_ascii_digit() {
                            m += 1;
                        }
                        let next_unspaced_comma = m < bytes.len()
                            && bytes[m] == b','
                            && (m + 1 >= bytes.len() || !bytes[m + 1].is_ascii_whitespace());
                        if attached_prefix || prev_chained || next_unspaced_comma {
                            top.has_unspaced_arg_sep = true;
                        } else if m < bytes.len() && bytes[m] == b',' {
                            top.has_decimal_then_spaced_comma = true;
                        }
                    } else if next_space {
                        top.has_spaced_arg_sep = true;
                    } else {
                        // Ignore leading unary decimal `,<digits>` (e.g. `=,5`, `+,5`, `(,5`).
                        let is_leading_decimal = next_digit
                            && (i == start_pos
                                || matches!(
                                    bytes[i - 1],
                                    b'(' | b'+' | b'-' | b'*' | b'/' | b'^' | b'=' | b'<' | b'>' | b'&'
                                ));
                        if !is_leading_decimal {
                            top.has_unspaced_arg_sep = true;
                        }
                    }
                }
                i += 1;
            }
            _ => {
                let ch = src[i..].chars().next().unwrap_or('\0');
                if is_ident_start(ch) {
                    i += ch.len_utf8();
                    while i < src.len() {
                        let c = src[i..].chars().next().unwrap_or('\0');
                        if c == '.' && i + 1 < bytes.len() && bytes[i + 1] == b':' {
                            break;
                        }
                        if is_ident_continue(c) {
                            i += c.len_utf8();
                        } else {
                            break;
                        }
                    }
                    follows_callee = true;
                } else {
                    follows_callee = false;
                    i += ch.len_utf8().max(1);
                }
            }
        }
    }

    closed.extend(stack);
    let mut out: Vec<(usize, bool)> = closed
        .into_iter()
        .map(|f| {
            let treat_as_arg_sep = !has_top_semicolon
                && f.is_call_paren
                && (f.has_unspaced_arg_sep
                    || (f.has_spaced_arg_sep && !f.has_decimal_then_spaced_comma));
            (f.open_offset, treat_as_arg_sep)
        })
        .collect();
    out.compact_sort_by_key(|&(off, _)| off);
    out
}

fn try_lex_error_literal(s: &str) -> Option<(CellError, usize)> {
    const TABLE: &[(&str, CellError)] = &[
        ("#DIV/0!", CellError::Div0),
        ("#VALUE!", CellError::Value),
        ("#SPILL!", CellError::Spill),
        ("#NULL!", CellError::Null),
        ("#NAME?", CellError::Name),
        ("#CALC!", CellError::Calc),
        ("#REF!", CellError::Ref),
        ("#NUM!", CellError::Num),
        ("#N/A", CellError::NA),
    ];
    for &(lit, err) in TABLE {
        if let Some(rest) = strip_ascii_prefix_ignore_case(s, lit) {
            if lit == "#N/A" {
                if let Some(next_ch) = rest.chars().next() {
                    if next_ch.is_alphanumeric() || next_ch == '?' || next_ch == '!' {
                        continue;
                    }
                }
            }
            return Some((err, lit.len()));
        }
    }
    None
}

/// Parses `formula_src` using standard Excel / OpenXML invariant syntax (`.` decimal, `,` separator)
/// and binds all cell/range/sheet coordinates to stable IDs on `wb`.
pub fn parse_formula(
    wb: &Workbook,
    owner_sheet: SheetId,
    formula_src: &str,
) -> Result<ExprAst, ParseError> {
    parse_formula_with_culture(wb, owner_sheet, formula_src, &NumberCulture::EN_US)
}

/// Parses `formula_src` using the specified `culture` (e.g. `NumberCulture::VI_VN_PINNED` with `,` decimal and `;` arg separator)
/// and binds coordinates to stable IDs on `wb`.
pub fn parse_formula_with_culture(
    wb: &Workbook,
    owner_sheet: SheetId,
    formula_src: &str,
    culture: &NumberCulture,
) -> Result<ExprAst, ParseError> {
    let trimmed = formula_src.trim();
    if trimmed.is_empty() || trimmed == "=" {
        return Err(ParseError::new(0, "empty formula"));
    }
    let mut lexer = Lexer::new(formula_src, *culture);
    let tokens = lexer.tokenize_all()?;
    let mut parser = Parser {
        wb,
        owner_sheet,
        tokens,
        idx: 0,
        lexical_params: Vec::new(),
    };
    let expr = parser.parse_expr_iterative()?;
    if parser.peek().kind != TokenKind::Eof {
        let tok = parser.peek();
        return Err(ParseError::new(
            tok.offset,
            format!("unexpected trailing token {:?}", tok.kind),
        ));
    }
    Ok(expr)
}

#[derive(Clone, Copy)]
enum EndpointKind {
    Cell {
        row: u32,
        col: u32,
        abs_row: bool,
        abs_col: bool,
    },
    Col {
        col: u32,
        abs_col: bool,
    },
    Row {
        row: u32,
        abs_row: bool,
    },
}

struct SecondEndpointPeek {
    rhs_sheet: Option<String>,
    rhs_sheet_offset: usize,
    ep: EndpointKind,
    consumed: usize,
}

enum PendingInfix {
    Binary(BinaryOp),
    TrimRange { trim_lead: bool, trim_trail: bool },
}

enum ParseCont {
    PrefixUnary {
        ops: Vec<UnaryOp>,
    },
    InfixRhs {
        lhs: ExprAst,
        op: PendingInfix,
        r_bp: u8,
        op_offset: usize,
    },
    ParenGroup {
        union_lhs: Option<ExprAst>,
    },
    FuncArgs {
        stripped_name: String,
        had_xlpm: bool,
        fn_offset: usize,
        args: Vec<ExprAst>,
    },
    LetArgs {
        base_scope_len: usize,
        args: Vec<ExprAst>,
        pending_param: Option<String>,
    },
    LambdaBody {
        base_scope_len: usize,
        args: Vec<ExprAst>,
    },
    CalleeArgs {
        callee: ExprAst,
        args: Vec<ExprAst>,
    },
}

enum ParseState {
    ExpectOperand,
    HaveExpr(Box<ExprAst>),
}

struct Parser<'a> {
    wb: &'a Workbook,
    owner_sheet: SheetId,
    tokens: Vec<Token>,
    idx: usize,
    lexical_params: Vec<String>,
}

impl<'a> Parser<'a> {
    #[inline]
    fn peek(&self) -> &Token {
        &self.tokens[self.idx.min(self.tokens.len() - 1)]
    }

    #[inline]
    fn peek_n(&self, n: usize) -> &Token {
        &self.tokens[(self.idx + n).min(self.tokens.len() - 1)]
    }

    #[inline]
    fn bump(&mut self) -> Token {
        let tok = self.tokens[self.idx].clone();
        if self.idx + 1 < self.tokens.len() {
            self.idx += 1;
        }
        tok
    }

    fn is_lexical_param(&self, ident: &str) -> bool {
        self.lexical_params
            .iter()
            .any(|p| excel_names_eq_ignore_case(p, ident))
    }

    fn schedule_let_slot(
        &mut self,
        base_scope_len: usize,
        mut args: Vec<ExprAst>,
        frames: &mut Vec<ParseCont>,
    ) -> ParseState {
        let is_param_slot = if let TokenKind::Ident(ref raw_id) = self.peek().kind {
            self.peek_n(1).kind == TokenKind::ArgSep
                && self.has_arg_sep_after_next_expr()
                && is_valid_param_name(raw_id)
        } else {
            false
        };
        let pending_param = if is_param_slot {
            let id_tok = self.bump();
            let TokenKind::Ident(raw_id) = id_tok.kind else {
                unreachable!()
            };
            let (clean_param, _) = strip_openxml_prefix(&raw_id);
            let param_str = clean_param.to_string();
            args.push(ExprAst::NameRef(param_str.clone().into_boxed_str()));
            self.bump(); // ','
            Some(param_str)
        } else {
            None
        };
        frames.push(ParseCont::LetArgs {
            base_scope_len,
            args,
            pending_param,
        });
        if matches!(self.peek().kind, TokenKind::ArgSep | TokenKind::RParen) {
            ParseState::HaveExpr(Box::new(ExprAst::OmittedArg))
        } else {
            ParseState::ExpectOperand
        }
    }

    /// 100% heap-stack iterative Pratt expression parser (`O(1)` Rust call-stack usage regardless of
    /// parenthesis, unary, binary, `LET`, `LAMBDA`, or function-argument nesting depth up to [`MAX_PARSE_DEPTH`]).
    fn parse_expr_iterative(&mut self) -> Result<ExprAst, ParseError> {
        let mut frames: Vec<ParseCont> = Vec::new();
        let mut state = ParseState::ExpectOperand;

        loop {
            match state {
                ParseState::ExpectOperand => {
                    let mut prefix_ops: Vec<UnaryOp> = Vec::new();
                    loop {
                        let op = match self.peek().kind {
                            TokenKind::Plus => UnaryOp::Plus,
                            TokenKind::Minus => UnaryOp::Minus,
                            TokenKind::At => UnaryOp::ImplicitIntersection,
                            _ => break,
                        };
                        let off = self.peek().offset;
                        if frames.len() + prefix_ops.len() >= MAX_PARSE_DEPTH {
                            return Err(ParseError::new(
                                off,
                                format!(
                                    "formula nesting exceeds MAX_PARSE_DEPTH ({MAX_PARSE_DEPTH})"
                                ),
                            ));
                        }
                        self.bump();
                        prefix_ops.push(op);
                    }
                    if !prefix_ops.is_empty() {
                        frames.push(ParseCont::PrefixUnary { ops: prefix_ops });
                    }

                    // 1. Parenthesized sub-expression / union `(a)` or `(A1:B2, C3:D4)` -> push onto heap `frames`!
                    if self.peek().kind == TokenKind::LParen {
                        let off = self.peek().offset;
                        if frames.len() >= MAX_PARSE_DEPTH {
                            return Err(ParseError::new(
                                off,
                                format!(
                                    "formula nesting exceeds MAX_PARSE_DEPTH ({MAX_PARSE_DEPTH})"
                                ),
                            ));
                        }
                        self.bump();
                        frames.push(ParseCont::ParenGroup { union_lhs: None });
                        state = ParseState::ExpectOperand;
                        continue;
                    }

                    // 2. Function call `FUNC(a, b, ...)`, including heap-stack lexical `LET(...)` & `LAMBDA(...)`!
                    if let TokenKind::Ident(ref raw_ident) = self.peek().kind {
                        if self.peek_n(1).kind == TokenKind::LParen
                            && !self.peek_n(1).had_leading_space
                        {
                            let fn_offset = self.peek().offset;
                            if frames.len() >= MAX_PARSE_DEPTH {
                                return Err(ParseError::new(
                                    fn_offset,
                                    format!(
                                        "formula nesting exceeds MAX_PARSE_DEPTH ({MAX_PARSE_DEPTH})"
                                    ),
                                ));
                            }
                            let (stripped_peek, had_xlpm) = strip_openxml_prefix(raw_ident);
                            let upper_peek = stripped_peek.to_ascii_uppercase();
                            let is_lexical_param_name = self.is_lexical_param(stripped_peek);

                            if !had_xlpm && upper_peek == "LET" && !is_lexical_param_name {
                                self.bump(); // `LET`
                                self.bump(); // `'('`
                                if self.peek().kind == TokenKind::RParen {
                                    return Err(ParseError::new(
                                        fn_offset,
                                        "LET requires at least 3 arguments (name1, value1, calculation)",
                                    ));
                                }
                                let base_scope_len = self.lexical_params.len();
                                state = self.schedule_let_slot(
                                    base_scope_len,
                                    Vec::new(),
                                    &mut frames,
                                );
                                continue;
                            }

                            if !had_xlpm && upper_peek == "LAMBDA" && !is_lexical_param_name {
                                self.bump(); // `LAMBDA`
                                self.bump(); // `'('`
                                if self.peek().kind == TokenKind::RParen {
                                    return Err(ParseError::new(
                                        fn_offset,
                                        "LAMBDA requires at least a body expression",
                                    ));
                                }
                                let base_scope_len = self.lexical_params.len();
                                let mut args = Vec::new();
                                loop {
                                    // An optional parameter is `[name]` on screen and `_xlop.name` in files.
                                    let param = match &self.peek().kind {
                                        TokenKind::Ident(raw_id) => {
                                            match strip_ascii_prefix_ignore_case(raw_id, "_xlop.") {
                                                Some(name) => Some((name, true)),
                                                None => Some((strip_openxml_prefix(raw_id).0, false)),
                                            }
                                        }
                                        TokenKind::StructuredBracket(name) => Some((name.trim(), true)),
                                        _ => None,
                                    };
                                    let Some((name, optional)) = param.filter(|(name, _)| {
                                        self.peek_n(1).kind == TokenKind::ArgSep
                                            && is_valid_param_name(name)
                                    }) else {
                                        break;
                                    };
                                    let name = name.to_string();
                                    let declared =
                                        if optional { format!("[{name}]") } else { name.clone() };
                                    args.push(ExprAst::NameRef(declared.into_boxed_str()));
                                    self.lexical_params.push(name);
                                    self.bump(); // parameter
                                    self.bump(); // `','`
                                }
                                frames.push(ParseCont::LambdaBody {
                                    base_scope_len,
                                    args,
                                });
                                state = ParseState::ExpectOperand;
                                continue;
                            }

                            let stripped_owned = stripped_peek.to_string();
                            self.bump(); // ident
                            self.bump(); // '('
                            if self.peek().kind == TokenKind::RParen {
                                self.bump();
                                let call_ast = self.finalize_named_function_call(
                                    &stripped_owned,
                                    had_xlpm,
                                    fn_offset,
                                    Vec::new(),
                                )?;
                                state = ParseState::HaveExpr(Box::new(call_ast));
                                continue;
                            }
                            frames.push(ParseCont::FuncArgs {
                                stripped_name: stripped_owned,
                                had_xlpm,
                                fn_offset,
                                args: Vec::new(),
                            });
                            if matches!(self.peek().kind, TokenKind::ArgSep | TokenKind::RParen) {
                                state = ParseState::HaveExpr(Box::new(ExprAst::OmittedArg));
                            } else {
                                state = ParseState::ExpectOperand;
                            }
                            continue;
                        }
                    }

                    // 3. Leaf atom
                    let atom = self.parse_atom_only()?;
                    state = ParseState::HaveExpr(Box::new(atom));
                }

                ParseState::HaveExpr(expr_box) => {
                    let mut expr = *expr_box;
                    // Tightest atom suffixes: `#` spill operator and chained `(...)(args)` callee invocation!
                    loop {
                        if self.peek().kind == TokenKind::Hash {
                            self.bump();
                            if let ExprAst::CellRef(ref mut cr) = expr {
                                cr.spill_range = true;
                            } else {
                                expr = ExprAst::FuncCall {
                                    func: BuiltinOrLambda::Named("ANCHORARRAY".into()),
                                    args: vec![expr],
                                };
                            }
                        } else {
                            break;
                        }
                    }
                    if self.peek().kind == TokenKind::LParen && !self.peek().had_leading_space {
                        let off = self.peek().offset;
                        if frames.len() >= MAX_PARSE_DEPTH {
                            return Err(ParseError::new(
                                off,
                                format!(
                                    "formula nesting exceeds MAX_PARSE_DEPTH ({MAX_PARSE_DEPTH})"
                                ),
                            ));
                        }
                        self.bump(); // '('
                        if self.peek().kind == TokenKind::RParen {
                            self.bump();
                            state = ParseState::HaveExpr(Box::new(ExprAst::FuncCall {
                                func: BuiltinOrLambda::Callee(Box::new(expr)),
                                args: Vec::new(),
                            }));
                            continue;
                        }
                        frames.push(ParseCont::CalleeArgs {
                            callee: expr,
                            args: Vec::new(),
                        });
                        if matches!(self.peek().kind, TokenKind::ArgSep | TokenKind::RParen) {
                            state = ParseState::HaveExpr(Box::new(ExprAst::OmittedArg));
                        } else {
                            state = ParseState::ExpectOperand;
                        }
                        continue;
                    }

                    let frame_min_bp: u8 = match frames.last() {
                        Some(ParseCont::PrefixUnary { .. }) => 60,
                        Some(ParseCont::InfixRhs { r_bp, .. }) => *r_bp,
                        _ => 0,
                    };

                    // Postfix `%` (`l_bp = 65`)
                    if self.peek().kind == TokenKind::Percent && 65 >= frame_min_bp {
                        let off = self.peek().offset;
                        if frames.len() >= MAX_PARSE_DEPTH {
                            return Err(ParseError::new(
                                off,
                                format!(
                                    "formula nesting exceeds MAX_PARSE_DEPTH ({MAX_PARSE_DEPTH})"
                                ),
                            ));
                        }
                        self.bump();
                        state = ParseState::HaveExpr(Box::new(ExprAst::UnaryOp {
                            op: UnaryOp::Percent,
                            expr: Box::new(expr),
                        }));
                        continue;
                    }

                    // Whitespace range intersection (`l_bp = 75, r_bp = 76`)
                    if 75 >= frame_min_bp
                        && self.peek().had_leading_space
                        && is_ref_expr(&expr)
                        && self.can_start_ref_atom()
                    {
                        let off = self.peek().offset;
                        if frames.len() >= MAX_PARSE_DEPTH {
                            return Err(ParseError::new(
                                off,
                                format!(
                                    "formula nesting exceeds MAX_PARSE_DEPTH ({MAX_PARSE_DEPTH})"
                                ),
                            ));
                        }
                        frames.push(ParseCont::InfixRhs {
                            lhs: expr,
                            op: PendingInfix::Binary(BinaryOp::Intersect),
                            r_bp: 76,
                            op_offset: off,
                        });
                        state = ParseState::ExpectOperand;
                        continue;
                    }

                    // Dynamic range `:` & `TrimColon` (`l_bp = 80, r_bp = 81`)
                    if 80 >= frame_min_bp {
                        match self.peek().kind {
                            TokenKind::Colon => {
                                let off = self.bump().offset;
                                if frames.len() >= MAX_PARSE_DEPTH {
                                    return Err(ParseError::new(
                                        off,
                                        format!(
                                            "formula nesting exceeds MAX_PARSE_DEPTH ({MAX_PARSE_DEPTH})"
                                        ),
                                    ));
                                }
                                frames.push(ParseCont::InfixRhs {
                                    lhs: expr,
                                    op: PendingInfix::Binary(BinaryOp::Range),
                                    r_bp: 81,
                                    op_offset: off,
                                });
                                state = ParseState::ExpectOperand;
                                continue;
                            }
                            TokenKind::TrimColon {
                                trim_lead,
                                trim_trail,
                            } => {
                                let off = self.bump().offset;
                                if frames.len() >= MAX_PARSE_DEPTH {
                                    return Err(ParseError::new(
                                        off,
                                        format!(
                                            "formula nesting exceeds MAX_PARSE_DEPTH ({MAX_PARSE_DEPTH})"
                                        ),
                                    ));
                                }
                                frames.push(ParseCont::InfixRhs {
                                    lhs: expr,
                                    op: PendingInfix::TrimRange {
                                        trim_lead,
                                        trim_trail,
                                    },
                                    r_bp: 81,
                                    op_offset: off,
                                });
                                state = ParseState::ExpectOperand;
                                continue;
                            }
                            _ => {}
                        }
                    }

                    // Standard binary operators (`^`, `*`, `/`, `+`, `-`, `&`, `=`, `<>`, `<`, `<=`, `>`, `>=`)
                    if let Some((bop, l_bp, r_bp)) = infix_binding_power(&self.peek().kind) {
                        if l_bp >= frame_min_bp {
                            let off = self.bump().offset;
                            if frames.len() >= MAX_PARSE_DEPTH {
                                return Err(ParseError::new(
                                    off,
                                    format!(
                                        "formula nesting exceeds MAX_PARSE_DEPTH ({MAX_PARSE_DEPTH})"
                                    ),
                                ));
                            }
                            frames.push(ParseCont::InfixRhs {
                                lhs: expr,
                                op: PendingInfix::Binary(bop),
                                r_bp,
                                op_offset: off,
                            });
                            state = ParseState::ExpectOperand;
                            continue;
                        }
                    }

                    // Unwind top continuation frame!
                    let Some(top) = frames.pop() else {
                        return Ok(expr);
                    };
                    match top {
                        ParseCont::PrefixUnary { ops } => {
                            let mut acc = expr;
                            for op in ops.into_iter().rev() {
                                acc = ExprAst::UnaryOp {
                                    op,
                                    expr: Box::new(acc),
                                };
                            }
                            state = ParseState::HaveExpr(Box::new(acc));
                        }
                        ParseCont::InfixRhs {
                            lhs,
                            op,
                            op_offset,
                            ..
                        } => {
                            let combined = match op {
                                PendingInfix::Binary(bop) => ExprAst::BinaryOp {
                                    op: bop,
                                    lhs: Box::new(lhs),
                                    rhs: Box::new(expr),
                                },
                                PendingInfix::TrimRange {
                                    trim_lead,
                                    trim_trail,
                                } => {
                                    let range_expr =
                                        self.merge_or_range_op(lhs, expr, op_offset)?;
                                    let mode_num = match (trim_lead, trim_trail) {
                                        (true, true) => 3.0,
                                        (true, false) => 1.0,
                                        (false, true) => 2.0,
                                        (false, false) => 0.0,
                                    };
                                    ExprAst::FuncCall {
                                        func: BuiltinOrLambda::Named("TRIMRANGE".into()),
                                        args: vec![
                                            range_expr,
                                            ExprAst::Literal(CellValue::Number(mode_num)),
                                            ExprAst::Literal(CellValue::Number(mode_num)),
                                        ],
                                    }
                                }
                            };
                            state = ParseState::HaveExpr(Box::new(combined));
                        }
                        ParseCont::ParenGroup { union_lhs } => {
                            let acc = match union_lhs {
                                Some(prev) => ExprAst::BinaryOp {
                                    op: BinaryOp::Union,
                                    lhs: Box::new(prev),
                                    rhs: Box::new(expr),
                                },
                                None => expr,
                            };
                            if self.peek().kind == TokenKind::ArgSep {
                                self.bump();
                                frames.push(ParseCont::ParenGroup {
                                    union_lhs: Some(acc),
                                });
                                state = ParseState::ExpectOperand;
                            } else if self.peek().kind == TokenKind::RParen {
                                self.bump();
                                state = ParseState::HaveExpr(Box::new(acc));
                            } else {
                                return Err(ParseError::new(
                                    self.peek().offset,
                                    "expected closing ')'",
                                ));
                            }
                        }
                        ParseCont::FuncArgs {
                            stripped_name,
                            had_xlpm,
                            fn_offset,
                            mut args,
                        } => {
                            args.push(expr);
                            if self.peek().kind == TokenKind::ArgSep {
                                self.bump();
                                if self.peek().kind == TokenKind::RParen {
                                    self.bump();
                                    args.push(ExprAst::OmittedArg);
                                    let call_ast = self.finalize_named_function_call(
                                        &stripped_name,
                                        had_xlpm,
                                        fn_offset,
                                        args,
                                    )?;
                                    state = ParseState::HaveExpr(Box::new(call_ast));
                                } else {
                                    frames.push(ParseCont::FuncArgs {
                                        stripped_name,
                                        had_xlpm,
                                        fn_offset,
                                        args,
                                    });
                                    if matches!(
                                        self.peek().kind,
                                        TokenKind::ArgSep | TokenKind::RParen
                                    ) {
                                        state = ParseState::HaveExpr(Box::new(ExprAst::OmittedArg));
                                    } else {
                                        state = ParseState::ExpectOperand;
                                    }
                                }
                            } else if self.peek().kind == TokenKind::RParen {
                                self.bump();
                                let call_ast = self.finalize_named_function_call(
                                    &stripped_name,
                                    had_xlpm,
                                    fn_offset,
                                    args,
                                )?;
                                state = ParseState::HaveExpr(Box::new(call_ast));
                            } else {
                                return Err(ParseError::new(
                                    self.peek().offset,
                                    format!(
                                        "expected ',' or ')' in argument list, found {:?}",
                                        self.peek().kind
                                    ),
                                ));
                            }
                        }
                        ParseCont::LetArgs {
                            base_scope_len,
                            mut args,
                            pending_param,
                        } => {
                            args.push(expr);
                            if let Some(param_str) = pending_param {
                                self.lexical_params.push(param_str);
                            }
                            if self.peek().kind == TokenKind::ArgSep {
                                self.bump();
                                state = self.schedule_let_slot(
                                    base_scope_len,
                                    args,
                                    &mut frames,
                                );
                            } else if self.peek().kind == TokenKind::RParen {
                                self.bump();
                                self.lexical_params.truncate(base_scope_len);
                                state = ParseState::HaveExpr(Box::new(ExprAst::FuncCall {
                                    func: BuiltinOrLambda::Named("LET".into()),
                                    args,
                                }));
                            } else {
                                self.lexical_params.truncate(base_scope_len);
                                return Err(ParseError::new(
                                    self.peek().offset,
                                    "expected ',' or ')' in LET",
                                ));
                            }
                        }
                        ParseCont::LambdaBody {
                            base_scope_len,
                            mut args,
                        } => {
                            self.lexical_params.truncate(base_scope_len);
                            if self.peek().kind != TokenKind::RParen {
                                return Err(ParseError::new(
                                    self.peek().offset,
                                    "expected ')' after LAMBDA body (LAMBDA parameters before body must be valid identifiers)",
                                ));
                            }
                            self.bump();
                            args.push(expr);
                            state = ParseState::HaveExpr(Box::new(ExprAst::FuncCall {
                                func: BuiltinOrLambda::Named("LAMBDA".into()),
                                args,
                            }));
                        }
                        ParseCont::CalleeArgs {
                            callee,
                            mut args,
                        } => {
                            args.push(expr);
                            if self.peek().kind == TokenKind::ArgSep {
                                self.bump();
                                if self.peek().kind == TokenKind::RParen {
                                    self.bump();
                                    args.push(ExprAst::OmittedArg);
                                    state = ParseState::HaveExpr(Box::new(ExprAst::FuncCall {
                                        func: BuiltinOrLambda::Callee(Box::new(callee)),
                                        args,
                                    }));
                                } else {
                                    frames.push(ParseCont::CalleeArgs { callee, args });
                                    if matches!(
                                        self.peek().kind,
                                        TokenKind::ArgSep | TokenKind::RParen
                                    ) {
                                        state = ParseState::HaveExpr(Box::new(ExprAst::OmittedArg));
                                    } else {
                                        state = ParseState::ExpectOperand;
                                    }
                                }
                            } else if self.peek().kind == TokenKind::RParen {
                                self.bump();
                                state = ParseState::HaveExpr(Box::new(ExprAst::FuncCall {
                                    func: BuiltinOrLambda::Callee(Box::new(callee)),
                                    args,
                                }));
                            } else {
                                return Err(ParseError::new(
                                    self.peek().offset,
                                    format!(
                                        "expected ',' or ')' in argument list, found {:?}",
                                        self.peek().kind
                                    ),
                                ));
                            }
                        }
                    }
                }
            }
        }
    }

    fn finalize_named_function_call(
        &self,
        stripped_name: &str,
        had_xlpm: bool,
        fn_offset: usize,
        mut args: Vec<ExprAst>,
    ) -> Result<ExprAst, ParseError> {
        let upper = stripped_name.to_ascii_uppercase();
        if !had_xlpm && upper == "SINGLE" {
            if args.len() != 1 {
                return Err(ParseError::new(
                    fn_offset,
                    "SINGLE (@) expects exactly 1 argument",
                ));
            }
            return Ok(ExprAst::UnaryOp {
                op: UnaryOp::ImplicitIntersection,
                expr: Box::new(args.pop().unwrap()),
            });
        }
        if !had_xlpm && upper == "ANCHORARRAY" {
            if args.len() != 1 {
                return Err(ParseError::new(
                    fn_offset,
                    "ANCHORARRAY (#) expects exactly 1 argument",
                ));
            }
            let mut target = args.pop().unwrap();
            if let ExprAst::CellRef(ref mut cr) = target {
                cr.spill_range = true;
                return Ok(target);
            }
            return Ok(ExprAst::FuncCall {
                func: BuiltinOrLambda::Named("ANCHORARRAY".into()),
                args: vec![target],
            });
        }
        let callee_name = if had_xlpm || self.is_lexical_param(stripped_name) {
            stripped_name.to_string()
        } else {
            upper
        };
        Ok(ExprAst::FuncCall {
            func: BuiltinOrLambda::Named(callee_name.into_boxed_str()),
            args,
        })
    }

    #[inline]
    fn can_start_ref_atom(&self) -> bool {
        matches!(
            self.peek().kind,
            TokenKind::Ident(_)
                | TokenKind::StructuredBracket(_)
                | TokenKind::QuotedSheetPrefix(_)
                | TokenKind::ExternalSheetPrefix(_)
                | TokenKind::LParen
        )
    }

    fn parse_atom_only(&mut self) -> Result<ExprAst, ParseError> {
        let tok = self.peek().clone();
        match tok.kind {
            TokenKind::Number(n) => {
                self.bump();
                Ok(ExprAst::Literal(CellValue::Number(n)))
            }
            TokenKind::String(s) => {
                self.bump();
                Ok(ExprAst::TextLiteral(s.into_boxed_str()))
            }
            TokenKind::Error(e) => {
                self.bump();
                Ok(ExprAst::Literal(CellValue::Error(e)))
            }
            TokenKind::LBrace => self.parse_array_literal(),
            TokenKind::QuotedSheetPrefix(sheet_name) => {
                if !is_external_workbook_sheet_ref(&sheet_name)
                    && sheet_name.contains(':')
                    && self.wb.sheet_by_name(&sheet_name).is_none()
                {
                    return Err(ParseError::new(
                        tok.offset,
                        "3D multi-sheet references are not supported",
                    ));
                }
                self.bump();
                let bound_sheet = self.bind_sheet_name(&sheet_name);
                self.parse_after_sheet_prefix(bound_sheet, &sheet_name, tok.offset)
            }
            TokenKind::ExternalSheetPrefix(raw) => {
                self.bump();
                let bound_sheet = BoundSheet::External(raw.clone().into_boxed_str());
                self.parse_after_sheet_prefix(bound_sheet, &raw, tok.offset)
            }
            TokenKind::StructuredBracket(inner) => {
                self.bump();
                self.parse_structured_ref(None, &inner, tok.offset)
            }
            TokenKind::Ident(raw_ident) => {
                if self.peek_n(1).kind == TokenKind::Bang && !self.peek_n(1).had_leading_space {
                    self.bump();
                    self.bump();
                    let bound_sheet = self.bind_sheet_name(&raw_ident);
                    return self.parse_after_sheet_prefix(bound_sheet, &raw_ident, tok.offset);
                }

                if matches!(self.peek_n(1).kind, TokenKind::StructuredBracket(_))
                    && !self.peek_n(1).had_leading_space
                    && !raw_ident.contains('$')
                {
                    self.bump(); // table name
                    let bracket_tok = self.bump();
                    if let TokenKind::StructuredBracket(inner) = bracket_tok.kind {
                        return self.parse_structured_ref(Some(&raw_ident), &inner, tok.offset);
                    }
                }

                self.bump(); // consume identifier
                let (stripped, had_xlpm) = strip_openxml_prefix(&raw_ident);

                if had_xlpm || (!raw_ident.contains('$') && self.is_lexical_param(stripped)) {
                    return Ok(ExprAst::NameRef(stripped.into()));
                }

                // Case 3: Static range starting on current sheet (`A1:B10`, `D:D`, `5:5`, `A1.:.E10`)
                // OR 3D / cross-sheet range attempt (`Sheet1:Sheet2!A1`, `A1:Sheet2!B5`)!
                if matches!(
                    self.peek().kind,
                    TokenKind::Colon | TokenKind::TrimColon { .. }
                ) {
                    if let Some(peek2) = self.try_peek_second_endpoint() {
                        if let Some(ref rhs_sheet) = peek2.rhs_sheet {
                            // If LHS had no `!` and RHS has `rhs_sheet!`:
                            // 1. Reject 3D sheet-range syntax `Sheet1:Sheet2!A1` (`ep1` invalid or `raw_ident` names a different sheet)
                            // 2. Reject `A1:Sheet2!B5` unless `rhs_sheet` matches `self.owner_sheet`'s actual name!
                            let owner_matches = self
                                .wb
                                .sheet(self.owner_sheet)
                                .is_some_and(|s| excel_names_eq_ignore_case(&s.name, rhs_sheet));
                            let lhs_names_other_sheet = self.wb.sheets.iter().any(|s| {
                                excel_names_eq_ignore_case(&s.name, &raw_ident)
                                    && !excel_names_eq_ignore_case(&s.name, rhs_sheet)
                            });
                            if !owner_matches
                                || lhs_names_other_sheet
                                || parse_endpoint_token(&raw_ident).is_none()
                            {
                                return Err(ParseError::new(
                                    peek2.rhs_sheet_offset,
                                    format!(
                                        "3D or mismatched cross-sheet range endpoint '{rhs_sheet}!'"
                                    ),
                                ));
                            }
                        }

                        if let Some(ep1) = parse_endpoint_token(&raw_ident) {
                            let colon_tok = self.bump().kind;
                            for _ in 0..peek2.consumed {
                                self.bump();
                            }
                            let range_ast = self.build_bound_range(
                                BoundSheet::Current,
                                ep1,
                                peek2.ep,
                                tok.offset,
                            )?;
                            return Ok(wrap_trim_colon_if_needed(colon_tok, range_ast));
                        }
                    }
                }

                // Case 4: Boolean literals `TRUE` / `FALSE`
                if stripped.eq_ignore_ascii_case("TRUE") {
                    return Ok(ExprAst::Literal(CellValue::Bool(true)));
                }
                if stripped.eq_ignore_ascii_case("FALSE") {
                    return Ok(ExprAst::Literal(CellValue::Bool(false)));
                }

                // Case 5: Single cell reference (`A1`, `$C$10`, `XFD1048576`)
                if let Some((vr, vc, abs_r, abs_c)) = parse_a1_cell(&raw_ident) {
                    let target_sheet = self.wb.sheet(self.owner_sheet);
                    let row = BoundAxis::bind_on_axis(
                        target_sheet.map(|s| &s.rows),
                        vr,
                        abs_r,
                        EXCEL_MAX_ROWS,
                    );
                    let col = BoundAxis::bind_on_axis(
                        target_sheet.map(|s| &s.cols),
                        vc,
                        abs_c,
                        EXCEL_MAX_COLS,
                    );
                    let spill_range = if self.peek().kind == TokenKind::Hash {
                        self.bump();
                        true
                    } else {
                        false
                    };
                    return Ok(ExprAst::CellRef(Box::new(crate::ast::CellRefNode {
                        sheet: BoundSheet::Current,
                        row,
                        col,
                        spill_range,
                    })));
                }

                // Case 6: Defined name or eta-reduced function name
                Ok(ExprAst::NameRef(stripped.into()))
            }
            other => Err(ParseError::new(
                tok.offset,
                format!("unexpected token {other:?} in expression"),
            )),
        }
    }

    #[inline(never)]
    fn parse_after_sheet_prefix(
        &mut self,
        bound_sheet: BoundSheet,
        lhs_sheet_name: &str,
        prefix_offset: usize,
    ) -> Result<ExprAst, ParseError> {
        let next = self.peek().clone();
        // Reject external workbook structured table refs like `[1]!Bang[Gia]` cleanly so they
        // remain preserved verbatim instead of misbinding as local table refs.
        match next.kind {
            TokenKind::Error(CellError::Ref) => {
                self.bump();
                Ok(ExprAst::CellRef(Box::new(crate::ast::CellRefNode {
                    sheet: bound_sheet,
                    row: BoundAxis::Deleted,
                    col: BoundAxis::Deleted,
                    spill_range: false,
                })))
            }
            TokenKind::Error(err) => {
                self.bump();
                Ok(ExprAst::Literal(CellValue::Error(err)))
            }
            TokenKind::Number(n)
                if matches!(
                    self.peek_n(1).kind,
                    TokenKind::Colon | TokenKind::TrimColon { .. }
                ) =>
            {
                self.bump();
                let r_str = format!("{}", n as u64);
                let Some(ep1) = parse_endpoint_token(&r_str) else {
                    return Err(ParseError::new(next.offset, "invalid row reference"));
                };
                self.finish_sheet_qualified_range(bound_sheet, lhs_sheet_name, ep1, prefix_offset)
            }
            TokenKind::Ident(ident) => {
                self.bump();
                // Workbook-scoped external defined name `[1]!GlobalRate` / `'[Book.xlsx]'!TaxRate`:
                // prefix ends with `]` (no worksheet name after the workbook bracket).
                if matches!(&bound_sheet, BoundSheet::External(raw) if raw.ends_with(']'))
                    && !ident.contains('$')
                    && !matches!(self.peek().kind, TokenKind::StructuredBracket(_))
                {
                    return Ok(ExprAst::ExternalName {
                        sheet: bound_sheet,
                        name: ident.into_boxed_str(),
                    });
                }
                if matches!(
                    self.peek().kind,
                    TokenKind::Colon | TokenKind::TrimColon { .. }
                ) {
                    if let Some(ep1) = parse_endpoint_token(&ident) {
                        if self.try_peek_second_endpoint().is_some() {
                            return self.finish_sheet_qualified_range(
                                bound_sheet,
                                lhs_sheet_name,
                                ep1,
                                prefix_offset,
                            );
                        }
                    }
                }
                if let Some((vr, vc, abs_r, abs_c)) = parse_a1_cell(&ident) {
                    let target_sheet = self.resolve_sheet_store(&bound_sheet);
                    let row = BoundAxis::bind_on_axis(
                        target_sheet.map(|s| &s.rows),
                        vr,
                        abs_r,
                        EXCEL_MAX_ROWS,
                    );
                    let col = BoundAxis::bind_on_axis(
                        target_sheet.map(|s| &s.cols),
                        vc,
                        abs_c,
                        EXCEL_MAX_COLS,
                    );
                    let spill_range = if self.peek().kind == TokenKind::Hash {
                        self.bump();
                        true
                    } else {
                        false
                    };
                    return Ok(ExprAst::CellRef(Box::new(crate::ast::CellRefNode {
                        sheet: bound_sheet,
                        row,
                        col,
                        spill_range,
                    })));
                }
                // Sheet-scoped external defined name (`[1]Sheet1!ExtPrice`, `'[2]Sheet 1'!RateTable`).
                if matches!(bound_sheet, BoundSheet::External(_))
                    && !ident.contains('$')
                    && !matches!(self.peek().kind, TokenKind::StructuredBracket(_))
                {
                    return Ok(ExprAst::ExternalName {
                        sheet: bound_sheet,
                        name: ident.into_boxed_str(),
                    });
                }
                Err(ParseError::new(
                    next.offset,
                    format!("invalid cell or range coordinate {ident:?} after sheet '!'"),
                ))
            }
            _ => Err(ParseError::new(
                next.offset,
                "expected cell, range, or #REF! after sheet '!'",
            )),
        }
    }

    fn finish_sheet_qualified_range(
        &mut self,
        bound_sheet: BoundSheet,
        lhs_sheet_name: &str,
        ep1: EndpointKind,
        offset: usize,
    ) -> Result<ExprAst, ParseError> {
        let colon_tok = self.bump().kind;
        let Some(peek2) = self.try_peek_second_endpoint_at(0) else {
            return Err(ParseError::new(
                self.peek().offset,
                "expected valid range endpoint after ':'",
            ));
        };
        if let Some(ref rhs_sheet) = peek2.rhs_sheet {
            if !excel_names_eq_ignore_case(lhs_sheet_name, rhs_sheet) {
                return Err(ParseError::new(
                    peek2.rhs_sheet_offset,
                    format!(
                        "mismatched worksheet names in range: '{lhs_sheet_name}!' vs '{rhs_sheet}!'"
                    ),
                ));
            }
        }
        for _ in 0..peek2.consumed {
            self.bump();
        }
        let range_ast = self.build_bound_range(bound_sheet, ep1, peek2.ep, offset)?;
        Ok(wrap_trim_colon_if_needed(colon_tok, range_ast))
    }

    /// Peeks past `:` (at `peek_n(1..)`) to check if the RHS is a static range endpoint
    /// (capturing any explicit second sheet prefix `'Sheet'!B10` or `Sheet!B10` so mismatched sheets are caught).
    fn try_peek_second_endpoint(&self) -> Option<SecondEndpointPeek> {
        self.try_peek_second_endpoint_at(1)
    }

    fn try_peek_second_endpoint_at(&self, base_offset: usize) -> Option<SecondEndpointPeek> {
        let t0 = &self.tokens[(self.idx + base_offset).min(self.tokens.len() - 1)];
        match &t0.kind {
            TokenKind::QuotedSheetPrefix(s) | TokenKind::ExternalSheetPrefix(s) => {
                let t1 = &self.tokens[(self.idx + base_offset + 1).min(self.tokens.len() - 1)];
                let ep = token_as_endpoint(t1)?;
                Some(SecondEndpointPeek {
                    rhs_sheet: Some(s.clone()),
                    rhs_sheet_offset: t0.offset,
                    ep,
                    consumed: 2,
                })
            }
            TokenKind::Ident(s) => {
                let t1 = &self.tokens[(self.idx + base_offset + 1).min(self.tokens.len() - 1)];
                if t1.kind == TokenKind::Bang && !t1.had_leading_space {
                    let t2 = &self.tokens[(self.idx + base_offset + 2).min(self.tokens.len() - 1)];
                    let ep = token_as_endpoint(t2)?;
                    return Some(SecondEndpointPeek {
                        rhs_sheet: Some(s.clone()),
                        rhs_sheet_offset: t0.offset,
                        ep,
                        consumed: 3,
                    });
                }
                if t1.kind == TokenKind::LParen && !t1.had_leading_space {
                    return None;
                }
                let ep = token_as_endpoint(t0)?;
                Some(SecondEndpointPeek {
                    rhs_sheet: None,
                    rhs_sheet_offset: t0.offset,
                    ep,
                    consumed: 1,
                })
            }
            TokenKind::Number(_) => {
                let ep = token_as_endpoint(t0)?;
                Some(SecondEndpointPeek {
                    rhs_sheet: None,
                    rhs_sheet_offset: t0.offset,
                    ep,
                    consumed: 1,
                })
            }
            _ => None,
        }
    }

    #[inline(never)]
    fn build_bound_range(
        &self,
        sheet: BoundSheet,
        ep1: EndpointKind,
        ep2: EndpointKind,
        offset: usize,
    ) -> Result<ExprAst, ParseError> {
        let st = self.resolve_sheet_store(&sheet);
        let r_ax = st.map(|s| &s.rows);
        let c_ax = st.map(|s| &s.cols);

        match (ep1, ep2) {
            (
                EndpointKind::Cell {
                    row: r1,
                    col: c1,
                    abs_row: ar1,
                    abs_col: ac1,
                },
                EndpointKind::Cell {
                    row: r2,
                    col: c2,
                    abs_row: ar2,
                    abs_col: ac2,
                },
            ) => Ok(ExprAst::RangeRef(Box::new(crate::ast::RangeRefNode {
                sheet,
                r1: BoundAxis::bind_on_axis(r_ax, r1, ar1, EXCEL_MAX_ROWS),
                c1: BoundAxis::bind_on_axis(c_ax, c1, ac1, EXCEL_MAX_COLS),
                r2: BoundAxis::bind_on_axis(r_ax, r2, ar2, EXCEL_MAX_ROWS),
                c2: BoundAxis::bind_on_axis(c_ax, c2, ac2, EXCEL_MAX_COLS),
                row_witness: AxisSpanWitness::capture(r_ax, r1, r2),
                col_witness: AxisSpanWitness::capture(c_ax, c1, c2),
            }))),
            (
                EndpointKind::Col {
                    col: c1,
                    abs_col: ac1,
                },
                EndpointKind::Col {
                    col: c2,
                    abs_col: ac2,
                },
            ) => Ok(ExprAst::RangeRef(Box::new(crate::ast::RangeRefNode {
                sheet,
                r1: BoundAxis::WholeAxis,
                c1: BoundAxis::bind_on_axis(c_ax, c1, ac1, EXCEL_MAX_COLS),
                r2: BoundAxis::WholeAxis,
                c2: BoundAxis::bind_on_axis(c_ax, c2, ac2, EXCEL_MAX_COLS),
                row_witness: AxisSpanWitness::default(),
                col_witness: AxisSpanWitness::capture(c_ax, c1, c2),
            }))),
            (
                EndpointKind::Row {
                    row: r1,
                    abs_row: ar1,
                },
                EndpointKind::Row {
                    row: r2,
                    abs_row: ar2,
                },
            ) => Ok(ExprAst::RangeRef(Box::new(crate::ast::RangeRefNode {
                sheet,
                r1: BoundAxis::bind_on_axis(r_ax, r1, ar1, EXCEL_MAX_ROWS),
                c1: BoundAxis::WholeAxis,
                r2: BoundAxis::bind_on_axis(r_ax, r2, ar2, EXCEL_MAX_ROWS),
                c2: BoundAxis::WholeAxis,
                row_witness: AxisSpanWitness::capture(r_ax, r1, r2),
                col_witness: AxisSpanWitness::default(),
            }))),
            _ => Err(ParseError::new(
                offset,
                "mismatched range endpoints (must be Cell:Cell, Col:Col, or Row:Row)",
            )),
        }
    }

    fn merge_or_range_op(
        &self,
        lhs: ExprAst,
        rhs: ExprAst,
        colon_offset: usize,
    ) -> Result<ExprAst, ParseError> {
        if let (ExprAst::CellRef(cr1), ExprAst::CellRef(cr2)) = (&lhs, &rhs) {
            if !cr1.spill_range && !cr2.spill_range {
                let s1 = &cr1.sheet;
                let s2 = &cr2.sheet;
                let r1 = &cr1.row;
                let c1 = &cr1.col;
                let r2 = &cr2.row;
                let c2 = &cr2.col;
                if !self.bound_sheets_compatible(s1, s2) {
                    return Err(ParseError::new(
                        colon_offset,
                        "cross-sheet range endpoints must belong to the same worksheet",
                    ));
                }
                let st = self.resolve_sheet_store(s1);
                let r_ax = st.map(|s| &s.rows);
                let c_ax = st.map(|s| &s.cols);
                let row_witness = match (
                    r1.resolve_index(r_ax, EXCEL_MAX_ROWS),
                    r2.resolve_index(r_ax, EXCEL_MAX_ROWS),
                ) {
                    (Some((vr1, _)), Some((vr2, _))) => AxisSpanWitness::capture(r_ax, vr1, vr2),
                    _ => AxisSpanWitness::default(),
                };
                let col_witness = match (
                    c1.resolve_index(c_ax, EXCEL_MAX_COLS),
                    c2.resolve_index(c_ax, EXCEL_MAX_COLS),
                ) {
                    (Some((vc1, _)), Some((vc2, _))) => AxisSpanWitness::capture(c_ax, vc1, vc2),
                    _ => AxisSpanWitness::default(),
                };
                return Ok(ExprAst::RangeRef(Box::new(crate::ast::RangeRefNode {
                    sheet: s1.clone(),
                    r1: r1.clone(),
                    c1: c1.clone(),
                    r2: r2.clone(),
                    c2: c2.clone(),
                    row_witness,
                    col_witness,
                })));
            }
        }
        Ok(ExprAst::BinaryOp {
            op: BinaryOp::Range,
            lhs: Box::new(lhs),
            rhs: Box::new(rhs),
        })
    }

    fn parse_structured_ref(
        &self,
        table_name_opt: Option<&str>,
        raw_inner: &str,
        offset: usize,
    ) -> Result<ExprAst, ParseError> {
        let (item_spec, col_start_name, col_end_name) =
            parse_structured_bracket_inner(raw_inner, offset)?;

        if let Some(tname) = table_name_opt {
            let mut found = None;
            'outer: for sh in &self.wb.sheets {
                for tbl in &sh.tables {
                    if excel_names_eq_ignore_case(&tbl.name, tname)
                        || excel_names_eq_ignore_case(&tbl.display_name, tname)
                    {
                        found = Some((sh, tbl));
                        break 'outer;
                    }
                }
            }
            let Some((sh, tbl)) = found else {
                return Err(ParseError::new(
                    offset,
                    format!("unknown table {tname:?} in structured reference"),
                ));
            };
            let Some((rect, _)) = resolve_table_visual_rect(sh, tbl) else {
                return Err(ParseError::new(
                    offset,
                    format!("table {tname:?} has no live range"),
                ));
            };
            let col_start_id = match col_start_name.as_deref() {
                Some(cname) => {
                    let (_, cid) = find_table_column_by_name(self.wb, sh, tbl, rect, cname)
                        .ok_or_else(|| {
                            ParseError::new(
                                offset,
                                format!("unknown column {cname:?} in table {tname:?}"),
                            )
                        })?;
                    Some(cid)
                }
                None => None,
            };
            let col_end_id = match col_end_name.as_deref() {
                Some(cname) => {
                    let (_, cid) = find_table_column_by_name(self.wb, sh, tbl, rect, cname)
                        .ok_or_else(|| {
                            ParseError::new(
                                offset,
                                format!("unknown column {cname:?} in table {tname:?}"),
                            )
                        })?;
                    Some(cid)
                }
                None => None,
            };
            return Ok(ExprAst::StructuredRef(Box::new(
                crate::ast::StructuredRefNode {
                    table_name: tbl.name.clone().into_boxed_str(),
                    table_sheet: Some(sh.id),
                    table_id: Some(tbl.id),
                    item_spec,
                    col_start_name: col_start_name.map(String::into_boxed_str),
                    col_start_id,
                    col_end_name: col_end_name.map(String::into_boxed_str),
                    col_end_id,
                },
            )));
        }

        // Unqualified structured reference (`[@Gia]`, `[[#This Row],[Gia]]`, `[Gia]`, ...):
        // validate at least one table on `owner_sheet` matches the requested column(s).
        let Some(sh) = self.wb.sheet(self.owner_sheet) else {
            return Err(ParseError::new(
                offset,
                "unqualified structured reference requires an active worksheet with a table",
            ));
        };
        let mut matches_on_sheet = Vec::new();
        for tbl in &sh.tables {
            let Some((rect, _)) = resolve_table_visual_rect(sh, tbl) else {
                continue;
            };
            let c1 = match col_start_name.as_deref() {
                Some(cname) => match find_table_column_by_name(self.wb, sh, tbl, rect, cname) {
                    Some((_, cid)) => Some(cid),
                    None => continue,
                },
                None => None,
            };
            let c2 = match col_end_name.as_deref() {
                Some(cname) => match find_table_column_by_name(self.wb, sh, tbl, rect, cname) {
                    Some((_, cid)) => Some(cid),
                    None => continue,
                },
                None => None,
            };
            matches_on_sheet.push((tbl.id, c1, c2));
        }
        if matches_on_sheet.is_empty() {
            return Err(ParseError::new(
                offset,
                "unqualified structured reference does not match any table on this worksheet",
            ));
        }
        let (table_id, col_start_id, col_end_id) = if matches_on_sheet.len() == 1 {
            let (tid, c1, c2) = matches_on_sheet[0];
            (Some(tid), c1, c2)
        } else {
            (None, None, None)
        };
        Ok(ExprAst::StructuredRef(Box::new(
            crate::ast::StructuredRefNode {
                table_name: Box::from(""),
                table_sheet: Some(sh.id),
                table_id,
                item_spec,
                col_start_name: col_start_name.map(String::into_boxed_str),
                col_start_id,
                col_end_name: col_end_name.map(String::into_boxed_str),
                col_end_id,
            },
        )))
    }

    fn bound_sheets_compatible(&self, s1: &BoundSheet, s2: &BoundSheet) -> bool {
        if s1 == s2 || *s2 == BoundSheet::Current {
            return true;
        }
        if let (BoundSheet::External(a), BoundSheet::External(b)) = (s1, s2) {
            return excel_names_eq_ignore_case(a, b);
        }
        let id1 = match s1 {
            BoundSheet::Current => Some(self.owner_sheet),
            BoundSheet::Local(sid) => Some(*sid),
            BoundSheet::Named(n) => self.wb.sheet_id_by_name(n),
            BoundSheet::External(_) => None,
        };
        let id2 = match s2 {
            BoundSheet::Current => Some(self.owner_sheet),
            BoundSheet::Local(sid) => Some(*sid),
            BoundSheet::Named(n) => self.wb.sheet_id_by_name(n),
            BoundSheet::External(_) => None,
        };
        matches!((id1, id2), (Some(a), Some(b)) if a == b)
    }

    fn bind_sheet_name(&self, raw_unquoted: &str) -> BoundSheet {
        if is_external_workbook_sheet_ref(raw_unquoted) {
            BoundSheet::External(raw_unquoted.into())
        } else if let Some(sid) = self.wb.sheet_id_by_name(raw_unquoted) {
            BoundSheet::Local(sid)
        } else {
            BoundSheet::Named(raw_unquoted.into())
        }
    }

    fn resolve_sheet_store(&self, sheet: &BoundSheet) -> Option<&'a SheetStore> {
        match sheet {
            BoundSheet::Current => self.wb.sheet(self.owner_sheet),
            BoundSheet::Local(sid) => self.wb.sheet(*sid),
            BoundSheet::Named(name) => self.wb.sheet_by_name(name),
            BoundSheet::External(_) => None,
        }
    }

    fn has_arg_sep_after_next_expr(&self) -> bool {
        let mut i = self.idx + 2;
        let mut paren_depth = 0i32;
        let mut brace_depth = 0i32;
        while i < self.tokens.len() {
            match self.tokens[i].kind {
                TokenKind::LParen => paren_depth += 1,
                TokenKind::RParen => {
                    if paren_depth == 0 {
                        return false;
                    }
                    paren_depth -= 1;
                }
                TokenKind::LBrace => brace_depth += 1,
                TokenKind::RBrace => brace_depth = (brace_depth - 1).max(0),
                TokenKind::ArgSep if paren_depth == 0 && brace_depth == 0 => return true,
                TokenKind::Eof => return false,
                _ => {}
            }
            i += 1;
        }
        false
    }

    #[inline(never)]
    fn parse_array_literal(&mut self) -> Result<ExprAst, ParseError> {
        let brace_offset = self.peek().offset;
        self.bump(); // '{'
        if self.peek().kind == TokenKind::RBrace {
            return Err(ParseError::new(
                brace_offset,
                "array literal '{}' cannot be empty",
            ));
        }

        let mut rows: Vec<Vec<ArrayLiteralItem>> = Vec::new();
        let mut current_row: Vec<ArrayLiteralItem> = Vec::new();
        let mut expected_cols: Option<usize> = None;

        loop {
            let item = self.parse_array_item()?;
            current_row.push(item);

            match self.peek().kind {
                TokenKind::ArrayColSep | TokenKind::ArgSep => {
                    self.bump();
                }
                TokenKind::Semicolon => {
                    self.bump();
                    if let Some(cols) = expected_cols {
                        if current_row.len() != cols {
                            return Err(ParseError::new(
                                self.peek().offset,
                                "inconsistent column count across rows in array constant",
                            ));
                        }
                    } else {
                        expected_cols = Some(current_row.len());
                    }
                    rows.push(std::mem::take(&mut current_row));
                }
                TokenKind::RBrace => {
                    self.bump();
                    if let Some(cols) = expected_cols {
                        if current_row.len() != cols {
                            return Err(ParseError::new(
                                self.peek().offset,
                                "inconsistent column count across rows in array constant",
                            ));
                        }
                    }
                    rows.push(current_row);
                    break;
                }
                _ => {
                    return Err(ParseError::new(
                        self.peek().offset,
                        "expected ',', ';', or '}' in array constant",
                    ));
                }
            }
        }

        Ok(ExprAst::ArrayLiteral(rows))
    }

    fn parse_array_item(&mut self) -> Result<ArrayLiteralItem, ParseError> {
        let mut sign = 1.0f64;
        let mut had_sign = false;
        while matches!(self.peek().kind, TokenKind::Plus | TokenKind::Minus) {
            if self.bump().kind == TokenKind::Minus {
                sign = -sign;
            }
            had_sign = true;
        }

        let tok = self.peek().clone();
        match tok.kind {
            TokenKind::Number(n) => {
                self.bump();
                let mut v = n * sign;
                while self.peek().kind == TokenKind::Percent {
                    self.bump();
                    v /= 100.0;
                }
                Ok(ArrayLiteralItem::Number(if v == 0.0 { 0.0 } else { v }))
            }
            TokenKind::String(s) if !had_sign => {
                self.bump();
                Ok(ArrayLiteralItem::Text(s.into_boxed_str()))
            }
            TokenKind::Error(e) if !had_sign => {
                self.bump();
                Ok(ArrayLiteralItem::Error(e))
            }
            TokenKind::Ident(id) if !had_sign => {
                if id.eq_ignore_ascii_case("TRUE") {
                    self.bump();
                    Ok(ArrayLiteralItem::Bool(true))
                } else if id.eq_ignore_ascii_case("FALSE") {
                    self.bump();
                    Ok(ArrayLiteralItem::Bool(false))
                } else {
                    Err(ParseError::new(
                        tok.offset,
                        format!("array constants can only contain literals, found {id:?}"),
                    ))
                }
            }
            _ => Err(ParseError::new(
                tok.offset,
                "invalid element in array constant",
            )),
        }
    }
}

#[inline]
const fn infix_binding_power(kind: &TokenKind) -> Option<(BinaryOp, u8, u8)> {
    match *kind {
        TokenKind::Eq => Some((BinaryOp::Eq, 10, 11)),
        TokenKind::Ne => Some((BinaryOp::Ne, 10, 11)),
        TokenKind::Lt => Some((BinaryOp::Lt, 10, 11)),
        TokenKind::Le => Some((BinaryOp::Le, 10, 11)),
        TokenKind::Gt => Some((BinaryOp::Gt, 10, 11)),
        TokenKind::Ge => Some((BinaryOp::Ge, 10, 11)),
        TokenKind::Amp => Some((BinaryOp::Concat, 20, 21)),
        TokenKind::Plus => Some((BinaryOp::Add, 30, 31)),
        TokenKind::Minus => Some((BinaryOp::Sub, 30, 31)),
        TokenKind::Star => Some((BinaryOp::Mul, 40, 41)),
        TokenKind::Slash => Some((BinaryOp::Div, 40, 41)),
        // Excel `^` is LEFT-associative (`2^3^2 == (2^3)^2 == 64`).
        TokenKind::Caret => Some((BinaryOp::Pow, 50, 51)),
        _ => None,
    }
}

fn wrap_trim_colon_if_needed(colon_tok: TokenKind, range_ast: ExprAst) -> ExprAst {
    if let TokenKind::TrimColon {
        trim_lead,
        trim_trail,
    } = colon_tok
    {
        let mode_num = match (trim_lead, trim_trail) {
            (true, true) => 3.0,
            (true, false) => 1.0,
            (false, true) => 2.0,
            (false, false) => 0.0,
        };
        ExprAst::FuncCall {
            func: BuiltinOrLambda::Named("TRIMRANGE".into()),
            args: vec![
                range_ast,
                ExprAst::Literal(CellValue::Number(mode_num)),
                ExprAst::Literal(CellValue::Number(mode_num)),
            ],
        }
    } else {
        range_ast
    }
}

fn is_valid_param_name(raw: &str) -> bool {
    let (clean, _) = strip_openxml_prefix(raw);
    !clean.is_empty()
        && !clean.contains(['$', '[', ']', '#', '@', ' '])
        && !clean.eq_ignore_ascii_case("TRUE")
        && !clean.eq_ignore_ascii_case("FALSE")
}

fn is_ref_expr(expr: &ExprAst) -> bool {
    matches!(
        expr,
        ExprAst::CellRef(_)
            | ExprAst::RangeRef(_)
            | ExprAst::StructuredRef(_)
            | ExprAst::NameRef(_)
            | ExprAst::ExternalName { .. }
            | ExprAst::FuncCall { .. }
            | ExprAst::BinaryOp {
                op: BinaryOp::Range | BinaryOp::Intersect | BinaryOp::Union,
                ..
            }
    )
}

fn token_as_endpoint(tok: &Token) -> Option<EndpointKind> {
    match &tok.kind {
        TokenKind::Ident(s) => parse_endpoint_token(s),
        TokenKind::Number(n) => {
            if *n >= 1.0 && *n <= EXCEL_MAX_ROWS as f64 && n.fract() == 0.0 {
                Some(EndpointKind::Row {
                    row: (*n as u32) - 1,
                    abs_row: false,
                })
            } else {
                None
            }
        }
        _ => None,
    }
}

fn parse_endpoint_token(s: &str) -> Option<EndpointKind> {
    if let Some((row, col, abs_row, abs_col)) = parse_a1_cell(s) {
        return Some(EndpointKind::Cell {
            row,
            col,
            abs_row,
            abs_col,
        });
    }

    let (abs, rest) = match s.strip_prefix('$') {
        Some(r) => (true, r),
        None => (false, s),
    };
    if !rest.is_empty() && rest.bytes().all(|b| b.is_ascii_alphabetic()) {
        let col = col_letters_to_index(rest)?;
        if col < EXCEL_MAX_COLS {
            return Some(EndpointKind::Col { col, abs_col: abs });
        }
    }

    if !rest.is_empty() && rest.as_bytes()[0] != b'0' && rest.bytes().all(|b| b.is_ascii_digit()) {
        let row_1based: u32 = rest.parse().ok()?;
        let row = row_1based.checked_sub(1)?;
        if row < EXCEL_MAX_ROWS {
            return Some(EndpointKind::Row { row, abs_row: abs });
        }
    }

    None
}

fn unescape_structured_name(raw: &str, offset: usize) -> Result<String, ParseError> {
    let mut out = String::with_capacity(raw.len());
    let mut chars = raw.chars().peekable();
    while let Some(ch) = chars.next() {
        if ch == '\'' {
            if let Some(&next) = chars.peek() {
                if matches!(next, '\'' | '[' | ']' | '#' | '@') {
                    chars.next();
                    out.push(next);
                    continue;
                }
            }
            return Err(ParseError::new(
                offset,
                "unescaped single quote in structured reference column name",
            ));
        }
        if matches!(ch, '[' | ']' | '#' | '@') {
            return Err(ParseError::new(
                offset,
                format!("unescaped '{ch}' in structured reference column name"),
            ));
        }
        out.push(ch);
    }
    if out.is_empty() {
        return Err(ParseError::new(
            offset,
            "empty column name in structured reference",
        ));
    }
    Ok(out)
}

fn parse_structured_specifier(raw: &str) -> Option<StructuredItemSpec> {
    let trimmed = raw.trim();
    if trimmed.eq_ignore_ascii_case("#All") {
        Some(StructuredItemSpec::ALL)
    } else if trimmed.eq_ignore_ascii_case("#Headers") {
        Some(StructuredItemSpec::HEADERS)
    } else if trimmed.eq_ignore_ascii_case("#Data") {
        Some(StructuredItemSpec::DATA)
    } else if trimmed.eq_ignore_ascii_case("#Totals") {
        Some(StructuredItemSpec::TOTALS)
    } else if trimmed.eq_ignore_ascii_case("#This Row") {
        Some(StructuredItemSpec::THIS_ROW.union(StructuredItemSpec::EXPLICIT_THIS_ROW))
    } else {
        None
    }
}

fn extract_one_bracket_segment(s: &str, offset: usize) -> Result<(&str, &str), ParseError> {
    let bytes = s.as_bytes();
    if bytes.first().copied() != Some(b'[') {
        return Err(ParseError::new(
            offset,
            "expected '[' in structured reference segment",
        ));
    }
    let mut i = 1usize;
    let mut depth = 1usize;
    while i < bytes.len() {
        let b = bytes[i];
        if b == b'\'' {
            if i + 1 < bytes.len() && matches!(bytes[i + 1], b'\'' | b'[' | b']' | b'#' | b'@') {
                i += 2;
                continue;
            }
            i += 1;
            continue;
        }
        if b == b'[' {
            depth += 1;
            i += 1;
        } else if b == b']' {
            depth -= 1;
            if depth == 0 {
                return Ok((&s[1..i], &s[i + 1..]));
            }
            i += 1;
        } else {
            let ch_len = s[i..].chars().next().map_or(1, char::len_utf8);
            i += ch_len;
        }
    }
    Err(ParseError::new(
        offset,
        "unterminated inner '[' in structured reference",
    ))
}

fn parse_bracketed_col_or_span(
    s: &str,
    offset: usize,
) -> Result<(String, Option<String>, &str), ParseError> {
    let (seg1, rest1) = extract_one_bracket_segment(s, offset)?;
    let c1 = unescape_structured_name(seg1, offset)?;
    let rest_trim = rest1.trim_start();
    if let Some(after_colon) = rest_trim.strip_prefix(':') {
        let after_colon = after_colon.trim_start();
        let (seg2, rest2) = extract_one_bracket_segment(after_colon, offset)?;
        let c2 = unescape_structured_name(seg2, offset)?;
        Ok((c1, Some(c2), rest2))
    } else {
        Ok((c1, None, rest1))
    }
}

fn validate_structured_spec_combo(spec: StructuredItemSpec, offset: usize) -> Result<(), ParseError> {
    let sem = spec.semantic_bits();
    let valid = matches!(
        sem,
        0x00 // NONE
        | 0x01 // ALL
        | 0x02 // HEADERS
        | 0x04 // DATA
        | 0x08 // TOTALS
        | 0x10 // THIS_ROW
        | 0x06 // HEADERS | DATA
        | 0x0C // DATA | TOTALS
    );
    if !valid {
        return Err(ParseError::new(
            offset,
            "invalid combination of structured reference item specifiers",
        ));
    }
    Ok(())
}

fn parse_structured_bracket_inner(
    raw_inner: &str,
    offset: usize,
) -> Result<(StructuredItemSpec, Option<String>, Option<String>), ParseError> {
    let trimmed = raw_inner.trim();
    if trimmed.is_empty() {
        return Ok((StructuredItemSpec::NONE, None, None));
    }

    // Form 1: `@` shorthand (`[@]`, `[@Col]`, `[@[Col Name]]`, `[@[Col1]:[Col2]]`)
    if let Some(after_at) = trimmed.strip_prefix('@') {
        let rest = after_at.trim();
        if rest.is_empty() {
            return Ok((StructuredItemSpec::THIS_ROW, None, None));
        }
        if rest.starts_with('[') {
            let (c1, c2, rem) = parse_bracketed_col_or_span(rest, offset)?;
            if !rem.trim().is_empty() {
                return Err(ParseError::new(
                    offset,
                    "unexpected trailing tokens in '@' structured reference",
                ));
            }
            return Ok((StructuredItemSpec::THIS_ROW, Some(c1), c2));
        }
        let col_name = unescape_structured_name(rest, offset)?;
        return Ok((StructuredItemSpec::THIS_ROW, Some(col_name), None));
    }

    // Form 2: Nested bracket list (`[[#This Row],[Gia]]`, `[[Cot1]:[Cot2]]`, `[[#Headers],[#Data],[Gia]]`, `[[Gia]]`)
    if trimmed.starts_with('[') {
        let mut cur = trimmed;
        let mut spec = StructuredItemSpec::NONE;
        let mut col_start: Option<String> = None;
        let mut col_end: Option<String> = None;

        loop {
            cur = cur.trim_start();
            if cur.is_empty() {
                return Err(ParseError::new(
                    offset,
                    "trailing separator in structured reference",
                ));
            }
            if col_start.is_some() {
                return Err(ParseError::new(
                    offset,
                    "unexpected segment after column specification in structured reference",
                ));
            }
            let (seg, after_seg) = extract_one_bracket_segment(cur, offset)?;
            let seg_trim = seg.trim();
            if seg_trim.starts_with('#') {
                let parsed = parse_structured_specifier(seg_trim).ok_or_else(|| {
                    ParseError::new(
                        offset,
                        format!("unknown structured reference specifier {seg_trim:?}"),
                    )
                })?;
                if (spec.semantic_bits() & parsed.semantic_bits()) != 0 {
                    return Err(ParseError::new(
                        offset,
                        "duplicate specifier in structured reference",
                    ));
                }
                spec = spec.union(parsed);
                cur = after_seg.trim_start();
            } else {
                let (c1, c2, rem) = parse_bracketed_col_or_span(cur, offset)?;
                col_start = Some(c1);
                col_end = c2;
                cur = rem.trim_start();
            }

            if cur.is_empty() {
                break;
            }
            if let Some(next) = cur.strip_prefix(',').or_else(|| cur.strip_prefix(';')) {
                cur = next;
            } else {
                return Err(ParseError::new(
                    offset,
                    "expected ',' between structured reference segments",
                ));
            }
        }
        validate_structured_spec_combo(spec, offset)?;
        return Ok((spec, col_start, col_end));
    }

    // Form 3: Single item inside outer brackets (`[#Headers]`, `[#Totals]`, `[#All]`, `[#Data]`, `[#This Row]`, `[Gia]`)
    if trimmed.starts_with('#') {
        let parsed = parse_structured_specifier(trimmed).ok_or_else(|| {
            ParseError::new(
                offset,
                format!("unknown structured reference specifier {trimmed:?}"),
            )
        })?;
        return Ok((parsed, None, None));
    }

    let col_name = unescape_structured_name(trimmed, offset)?;
    Ok((StructuredItemSpec::NONE, Some(col_name), None))
}

#[cfg(test)]
mod utf8_tests {
    use super::*;

    #[test]
    fn try_lex_error_literal_and_parser_never_panic_on_multibyte_utf8() {
        let payloads = [
            "中文名称测试",
            "表格区域",
            "Đơn hàng nhãn mác",
            "📊🚀🎯🔥",
            "a中文名称测试",
            "aĐơn hàng",
            "a📊🚀🎯",
        ];

        let wb = Workbook::new();
        for sample in payloads {
            let bounds: Vec<usize> = sample
                .char_indices()
                .map(|(i, _)| i)
                .chain(std::iter::once(sample.len()))
                .filter(|&len| len > 0)
                .collect();
            for &end in &bounds {
                let sub = &sample[..end];
                // Previously panicked in `try_lex_error_literal` when `s[..lit.len()]` split a multi-byte char!
                let hash_expr = format!("#{sub}");
                assert_eq!(try_lex_error_literal(&hash_expr), None);
                let _ = parse_formula(&wb, SheetId(0), &format!("={hash_expr}"));

                // Also test CJK/Vietnamese/emoji defined-name identifiers around 6/12 byte boundaries
                let _ = parse_formula(&wb, SheetId(0), &format!("=SUM({sub})"));
                let _ = parse_formula(&wb, SheetId(0), &format!("=_xlfn.{sub}(1)"));
            }
        }

        // Standard error literals still lex accurately
        assert_eq!(try_lex_error_literal("#DIV/0!"), Some((CellError::Div0, 7)));
        assert_eq!(try_lex_error_literal("#n/a+1"), Some((CellError::NA, 4)));
        assert_eq!(try_lex_error_literal("#N/A中文"), None);
    }
}
