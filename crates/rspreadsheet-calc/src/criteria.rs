//! Excel criteria & wildcard (`*`, `?`, `~*`, `~?`, `~~`) pattern compiler used by
//! `SUMIF`, `SUMIFS`, `COUNTIF`, `COUNTIFS`, `AVERAGEIF`, `AVERAGEIFS`, `MINIFS`, `MAXIFS`,
//! `VLOOKUP`, `HLOOKUP`, `MATCH`, `XLOOKUP` (`match_mode = 2`), `XMATCH` (`match_mode = 2`), and `SEARCH`.

use std::cmp::Ordering;

use rspreadsheet_locale::{NumberCulture, excel_float_cmp, excel_float_eq};

use crate::value::{EvalScalar, parse_scalar_text_to_number, unicode_cmp_ignore_case, unicode_eq_ignore_case};

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum WildToken {
    /// `*` — matches 0 or more arbitrary Unicode characters.
    AnyMany,
    /// `?` — matches any single Unicode character.
    AnyOne,
    /// Literal lowercase-folded character sequence (actually stored per `char` folded).
    Char(char),
}

/// Compiled Excel wildcard pattern (`*`, `?`, `~*`, `~?`, `~~`).
#[derive(Clone, Debug)]
pub struct WildcardMatcher {
    tokens: Vec<WildToken>,
    has_wildcards: bool,
}

impl WildcardMatcher {
    /// Compiles an Excel wildcard pattern (case-insensitive by default; `case_sensitive = true` if needed).
    pub fn compile(pattern: &str, case_sensitive: bool) -> Self {
        let mut tokens = Vec::with_capacity(pattern.len());
        let mut has_wildcards = false;
        let mut chars = pattern.chars().peekable();
        while let Some(ch) = chars.next() {
            match ch {
                '~' => {
                    if let Some(escaped) = chars.next() {
                        push_folded(&mut tokens, escaped, case_sensitive);
                    } else {
                        push_folded(&mut tokens, '~', case_sensitive);
                    }
                }
                '*' => {
                    has_wildcards = true;
                    if tokens.last() != Some(&WildToken::AnyMany) {
                        tokens.push(WildToken::AnyMany);
                    }
                }
                '?' => {
                    has_wildcards = true;
                    tokens.push(WildToken::AnyOne);
                }
                other => push_folded(&mut tokens, other, case_sensitive),
            }
        }
        Self {
            tokens,
            has_wildcards,
        }
    }

    #[inline]
    pub const fn has_wildcards(&self) -> bool {
        self.has_wildcards
    }

    /// Tests whether the entire string `candidate` matches this wildcard pattern.
    pub fn matches_full(&self, candidate: &str, case_sensitive: bool) -> bool {
        let hay: Vec<char> = if case_sensitive {
            candidate.chars().collect()
        } else {
            candidate.chars().flat_map(char::to_lowercase).collect()
        };
        wildcard_match_slice(&self.tokens, &hay)
    }

    /// Finds the 0-based character index (in original `haystack` `char` count!) of the first
    /// substring matching this wildcard pattern starting at 0-based char offset `start_char_idx`
    /// (implementing Excel's `SEARCH(find_text, within_text, [start_num])`).
    pub fn find_substring_char_pos(
        &self,
        haystack: &str,
        start_char_idx: usize,
        case_sensitive: bool,
    ) -> Option<usize> {
        let orig_chars: Vec<char> = haystack.chars().collect();
        if start_char_idx > orig_chars.len() {
            return None;
        }
        if self.tokens.is_empty() {
            return Some(start_char_idx);
        }

        // Map each original character to its folded chars so returned index is exact original char index!
        let mut folded_hay: Vec<char> = Vec::with_capacity(orig_chars.len());
        let mut orig_to_folded_pos: Vec<usize> = Vec::with_capacity(orig_chars.len() + 1);
        for &ch in &orig_chars {
            orig_to_folded_pos.push(folded_hay.len());
            if case_sensitive {
                folded_hay.push(ch);
            } else {
                folded_hay.extend(ch.to_lowercase());
            }
        }
        orig_to_folded_pos.push(folded_hay.len());

        // Pattern matches a prefix starting at `orig_idx` if `pattern ++ '*'` matches `&folded_hay[f_pos..]`.
        let mut prefix_tokens = self.tokens.clone();
        if prefix_tokens.last() != Some(&WildToken::AnyMany) {
            prefix_tokens.push(WildToken::AnyMany);
        }

        for (orig_idx, &f_pos) in orig_to_folded_pos
            .iter()
            .enumerate()
            .take(orig_chars.len() + 1)
            .skip(start_char_idx)
        {
            if wildcard_match_slice(&prefix_tokens, &folded_hay[f_pos..]) {
                return Some(orig_idx);
            }
        }
        None
    }
}

fn push_folded(tokens: &mut Vec<WildToken>, ch: char, case_sensitive: bool) {
    if case_sensitive {
        tokens.push(WildToken::Char(ch));
    } else {
        for lc in ch.to_lowercase() {
            tokens.push(WildToken::Char(lc));
        }
    }
}

/// Iterative linear-time two-pointer glob matcher (`O(|pat| * |hay|)` worst-case, zero recursion stack risk).
fn wildcard_match_slice(pat: &[WildToken], hay: &[char]) -> bool {
    let mut p = 0usize;
    let mut h = 0usize;
    let mut star_p: Option<usize> = None;
    let mut star_h = 0usize;

    while h < hay.len() {
        if p < pat.len() {
            match pat[p] {
                WildToken::AnyOne => {
                    p += 1;
                    h += 1;
                    continue;
                }
                WildToken::Char(c) if c == hay[h] => {
                    p += 1;
                    h += 1;
                    continue;
                }
                WildToken::AnyMany => {
                    star_p = Some(p);
                    star_h = h;
                    p += 1;
                    continue;
                }
                _ => {}
            }
        }
        if let Some(sp) = star_p {
            p = sp + 1;
            star_h += 1;
            h = star_h;
        } else {
            return false;
        }
    }

    while p < pat.len() && pat[p] == WildToken::AnyMany {
        p += 1;
    }
    p == pat.len()
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum CmpOp {
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
}

/// Compiled Excel `SUMIF`/`COUNTIF`/`*IFS` predicate.
#[derive(Clone, Debug)]
pub enum CompiledCriteria {
    /// `""`: matches `Empty` cells AND cells containing `""`.
    EmptyOrEmptyString,
    /// `">"`, `"<"`, `">="` or `"<="` with nothing after it: matches no cell.
    Nothing,
    /// `"="`: matches strictly `Empty` cells only.
    StrictlyEmpty,
    /// `"<>"`: matches any non-`Empty` cell (including `""` formula results).
    NotStrictlyEmpty,
    /// Numeric comparison (`10`, `">10"`, `"<=3.5"`, `"<>0"`).
    Numeric { op: CmpOp, target: f64 },
    /// Boolean comparison (`TRUE`, `"=FALSE"`, `"<>TRUE"`).
    Boolean { op: CmpOp, target: bool },
    /// Error comparison (`"#N/A"`, `"<>#N/A"`).
    Error {
        op: CmpOp,
        target: rspreadsheet_model::CellError,
    },
    /// Text / wildcard comparison (`"apple"`, `"a*b?"`, `"<>foo*"`, `">banana"`).
    Text {
        op: CmpOp,
        raw: String,
        matcher: WildcardMatcher,
    },
}

impl CompiledCriteria {
    /// Compiles a criteria argument (`EvalScalar`) following Excel `COUNTIF` / `SUMIFS` rules.
    pub fn compile(crit: &EvalScalar, date1904: bool) -> Self {
        match crit {
            // A blank criteria cell stands for zero.
            EvalScalar::Empty => Self::Numeric {
                op: CmpOp::Eq,
                target: 0.0,
            },
            EvalScalar::Number(n) => Self::Numeric {
                op: CmpOp::Eq,
                target: *n,
            },
            EvalScalar::Bool(b) => Self::Boolean {
                op: CmpOp::Eq,
                target: *b,
            },
            EvalScalar::Error(e) => Self::Error {
                op: CmpOp::Eq,
                target: *e,
            },
            EvalScalar::Text(s) => Self::compile_from_str(s, date1904),
        }
    }

    fn compile_from_str(s: &str, date1904: bool) -> Self {
        if s.is_empty() {
            return Self::EmptyOrEmptyString;
        }
        let (op, rest, had_explicit_op) = if let Some(r) = s.strip_prefix("<>") {
            (CmpOp::Ne, r, true)
        } else if let Some(r) = s.strip_prefix("<=") {
            (CmpOp::Le, r, true)
        } else if let Some(r) = s.strip_prefix(">=") {
            (CmpOp::Ge, r, true)
        } else if let Some(r) = s.strip_prefix('<') {
            (CmpOp::Lt, r, true)
        } else if let Some(r) = s.strip_prefix('>') {
            (CmpOp::Gt, r, true)
        } else if let Some(r) = s.strip_prefix('=') {
            (CmpOp::Eq, r, true)
        } else {
            (CmpOp::Eq, s, false)
        };

        if had_explicit_op && rest.is_empty() {
            return match op {
                CmpOp::Eq => Self::StrictlyEmpty,
                CmpOp::Ne => Self::NotStrictlyEmpty,
                _ => Self::Nothing,
            };
        }

        let trimmed = rest.trim();
        if trimmed.eq_ignore_ascii_case("TRUE") {
            return Self::Boolean { op, target: true };
        }
        if trimmed.eq_ignore_ascii_case("FALSE") {
            return Self::Boolean { op, target: false };
        }
        if let Some(err) = rspreadsheet_model::CellError::parse(trimmed) {
            return Self::Error { op, target: err };
        }

        // Check wildcard BEFORE numeric parsing (though `*`/`?` wouldn't parse as number anyway)
        let matcher = WildcardMatcher::compile(rest, false);
        if !matcher.has_wildcards() {
            if let Some(num) = parse_scalar_text_to_number(trimmed, date1904) {
                return Self::Numeric { op, target: num };
            }
        }

        Self::Text {
            op,
            raw: unescape_tilde(rest),
            matcher,
        }
    }

    /// Returns `true` if this predicate can match `EvalScalar::Empty` cells!
    ///
    /// Crucial optimization for sparse `1,048,576`-row `COUNTIFS(A:A, ...)` / `SUMIFS(B:B, A:A, ...)`:
    /// When `matches_empty() == false`, we ONLY need to visit populated cells via
    /// `SheetStore::for_each_cell_in_visual_rect` instead of scanning unpopulated blank cells!
    pub fn matches_empty(&self) -> bool {
        self.matches(&EvalScalar::Empty, false)
    }

    /// Evaluates whether a cell value `cell` satisfies this Excel criteria.
    pub fn matches(&self, cell: &EvalScalar, date1904: bool) -> bool {
        match self {
            Self::EmptyOrEmptyString => match cell {
                EvalScalar::Empty => true,
                EvalScalar::Text(s) => s.is_empty(),
                _ => false,
            },
            Self::Nothing => false,
            Self::StrictlyEmpty => cell.is_empty(),
            Self::NotStrictlyEmpty => !cell.is_empty(),
            Self::Numeric { op, target } => {
                // In Excel COUNTIF/SUMIF:
                // - `<>` against non-numeric/empty cells returns TRUE!
                // - `=`, `<`, `<=`, `>`, `>=` only match numeric cells, but `=` also reads numeric text.
                let cell_num_opt = match cell {
                    EvalScalar::Number(n) => Some(*n),
                    EvalScalar::Text(s) if *op == CmpOp::Eq => {
                        parse_scalar_text_to_number(s, date1904)
                    }
                    _ => None,
                };
                match cell_num_opt {
                    Some(cn) => match op {
                        CmpOp::Eq => excel_float_eq(cn, *target),
                        CmpOp::Ne => !excel_float_eq(cn, *target),
                        CmpOp::Lt => excel_float_cmp(cn, *target) == Ordering::Less,
                        CmpOp::Le => excel_float_cmp(cn, *target) != Ordering::Greater,
                        CmpOp::Gt => excel_float_cmp(cn, *target) == Ordering::Greater,
                        CmpOp::Ge => excel_float_cmp(cn, *target) != Ordering::Less,
                    },
                    None => *op == CmpOp::Ne,
                }
            }
            Self::Boolean { op, target } => match cell {
                EvalScalar::Bool(b) => match op {
                    CmpOp::Eq => b == target,
                    CmpOp::Ne => b != target,
                    CmpOp::Lt => !(*b) && *target,
                    CmpOp::Le => (*b) <= *target,
                    CmpOp::Gt => (*b) && !*target,
                    CmpOp::Ge => (*b) >= *target,
                },
                _ => *op == CmpOp::Ne,
            },
            Self::Error { op, target } => match cell {
                EvalScalar::Error(e) => match op {
                    CmpOp::Eq => e == target,
                    CmpOp::Ne => e != target,
                    _ => false,
                },
                _ => *op == CmpOp::Ne,
            },
            Self::Text { op, raw, matcher } => match cell {
                EvalScalar::Text(s) => match op {
                    CmpOp::Eq => {
                        if matcher.has_wildcards() {
                            matcher.matches_full(s, false)
                        } else {
                            unicode_eq_ignore_case(s, raw)
                        }
                    }
                    CmpOp::Ne => {
                        if matcher.has_wildcards() {
                            !matcher.matches_full(s, false)
                        } else {
                            !unicode_eq_ignore_case(s, raw)
                        }
                    }
                    CmpOp::Lt => unicode_cmp_ignore_case(s, raw) == Ordering::Less,
                    CmpOp::Le => unicode_cmp_ignore_case(s, raw) != Ordering::Greater,
                    CmpOp::Gt => unicode_cmp_ignore_case(s, raw) == Ordering::Greater,
                    CmpOp::Ge => unicode_cmp_ignore_case(s, raw) != Ordering::Less,
                },
                EvalScalar::Number(n) if *op == CmpOp::Eq && matcher.has_wildcards() => {
                    // Wait: in Excel COUNTIF, wildcard `"1*"` only matches text cells, NOT numbers!
                    let _ = (n, NumberCulture::EN_US);
                    false
                }
                _ => *op == CmpOp::Ne,
            },
        }
    }
}

pub(crate) fn unescape_tilde(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut chars = s.chars();
    while let Some(c) = chars.next() {
        if c == '~' {
            if let Some(next) = chars.next() {
                out.push(next);
            } else {
                out.push('~');
            }
        } else {
            out.push(c);
        }
    }
    out
}
