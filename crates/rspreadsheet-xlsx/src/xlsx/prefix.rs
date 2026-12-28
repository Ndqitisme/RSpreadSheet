//! `[MS-XLSX]` OpenXML formula prefix normalizer (`_xlfn.`, `_xlws.`, `_xlpm.`) and stripper.
//!
//! Synchronized 100% 1-to-1 with `rspreadsheet-calc::xlfn::openxml_function_prefix`:
//! - On `.xlsx` import, `_xlfn.`, `_xlws.`, and `_xlpm.` prefixes are cleanly removed outside
//!   string literals (`"..."`), quoted sheet names (`'...'`), and structured table references (`[...]`)
//!   so users always see clean formulas like `=FILTER(A2:B10, LET(x, B2:B10, x > 5))`.
//! - On `.xlsx` export, modern Excel 2010–365 functions automatically receive their mandated
//!   `_xlfn.` or `_xlfn._xlws.` (`FILTER`, `SORT`, `PY`) prefix (deduplicating any stacked prefixes),
//!   and `LET` / `LAMBDA` lexical parameters automatically receive `_xlpm.` at declaration sites,
//!   value reference sites (including range endpoints `a:b` / `a.:.b`), and callable invocation sites
//!   (`fn(5)`) without touching structured table names (`t[Col]`) or `[A)B]` column brackets.

use std::collections::HashSet;

use rspreadsheet_model::formula_refs::skip_structured_ref_brackets;
use rspreadsheet_model::utf8::strip_ascii_prefix_ignore_case;

#[inline]
fn is_ident_start(ch: char) -> bool {
    ch.is_alphabetic() || ch == '_' || ch == '\\'
}

#[inline]
fn is_ident_continue(ch: char) -> bool {
    ch.is_alphanumeric() || matches!(ch, '_' | '.' | '\\')
}

/// Scans an identifier starting at `start` (where `src[start..]` begins with `is_ident_start`),
/// stopping before any `.` that starts an Excel 365 `TRIMRANGE` operator (`.:` or `.:.`).
fn scan_formula_ident(src: &str, start: usize) -> usize {
    let bytes = src.as_bytes();
    let Some(first) = src[start..].chars().next() else {
        return start;
    };
    let mut i = start + first.len_utf8();
    while i < bytes.len() {
        let Some(c2) = src[i..].chars().next() else {
            break;
        };
        if c2 == '.' && bytes.get(i + 1) == Some(&b':') {
            break;
        }
        if is_ident_continue(c2) {
            i += c2.len_utf8();
        } else {
            break;
        }
    }
    i
}

/// Functions mandated by `[MS-XLSX]` §2.3.2.1 to carry the compound `_xlfn._xlws.` prefix.
/// Synchronized 1-to-1 with `rspreadsheet-calc::xlfn::openxml_function_prefix`.
fn needs_xlfn_xlws_prefix(upper_name: &str) -> bool {
    matches!(upper_name, "FILTER" | "SORT" | "PY")
}

/// Functions mandated by `[MS-XLSX]` §2.3.2 to carry the `_xlfn.` prefix.
/// Synchronized 1-to-1 with `rspreadsheet-calc::xlfn::openxml_function_prefix` (`153` functions).
fn needs_xlfn_prefix(upper_name: &str) -> bool {
    matches!(
        upper_name,
        "XLOOKUP"
            | "XMATCH"
            | "SORTBY"
            | "UNIQUE"
            | "SEQUENCE"
            | "RANDARRAY"
            | "VSTACK"
            | "HSTACK"
            | "TOCOL"
            | "TOROW"
            | "WRAPROWS"
            | "WRAPCOLS"
            | "TAKE"
            | "DROP"
            | "CHOOSEROWS"
            | "CHOOSECOLS"
            | "EXPAND"
            | "TRIMRANGE"
            | "SINGLE"
            | "ANCHORARRAY"
            | "FORMULATEXT"
            | "SHEET"
            | "SHEETS"
            | "LET"
            | "LAMBDA"
            | "MAP"
            | "REDUCE"
            | "SCAN"
            | "MAKEARRAY"
            | "BYROW"
            | "BYCOL"
            | "ISOMITTED"
            | "GROUPBY"
            | "PIVOTBY"
            | "PERCENTOF"
            | "TEXTSPLIT"
            | "TEXTJOIN"
            | "TEXTBEFORE"
            | "TEXTAFTER"
            | "CONCAT"
            | "NUMBERVALUE"
            | "UNICHAR"
            | "UNICODE"
            | "ARRAYTOTEXT"
            | "VALUETOTEXT"
            | "ENCODEURL"
            | "REGEXTEST"
            | "REGEXEXTRACT"
            | "REGEXREPLACE"
            | "IFS"
            | "SWITCH"
            | "XOR"
            | "IFNA"
            | "ISFORMULA"
            | "MINIFS"
            | "MAXIFS"
            | "MODE.SNGL"
            | "MODE.MULT"
            | "PERCENTILE.INC"
            | "PERCENTILE.EXC"
            | "QUARTILE.INC"
            | "QUARTILE.EXC"
            | "RANK.EQ"
            | "RANK.AVG"
            | "STDEV.S"
            | "STDEV.P"
            | "VAR.S"
            | "VAR.P"
            | "COVARIANCE.P"
            | "COVARIANCE.S"
            | "AGGREGATE"
            | "CEILING.MATH"
            | "CEILING.PRECISE"
            | "FLOOR.MATH"
            | "FLOOR.PRECISE"
            | "COT"
            | "COTH"
            | "CSC"
            | "CSCH"
            | "SEC"
            | "SECH"
            | "ACOT"
            | "ACOTH"
            | "COMBINA"
            | "PERMUTATIONA"
            | "BASE"
            | "DECIMAL"
            | "BITAND"
            | "BITOR"
            | "BITXOR"
            | "BITLSHIFT"
            | "BITRSHIFT"
            | "MUNIT"
            | "ARABIC"
            | "FORECAST.LINEAR"
            | "NORM.S.DIST"
            | "NORM.S.INV"
            | "NORM.DIST"
            | "NORM.INV"
            | "BETA.DIST"
            | "BETA.INV"
            | "BINOM.DIST"
            | "BINOM.DIST.RANGE"
            | "BINOM.INV"
            | "CHISQ.DIST"
            | "CHISQ.DIST.RT"
            | "CHISQ.INV"
            | "CHISQ.INV.RT"
            | "CHISQ.TEST"
            | "CONFIDENCE.NORM"
            | "CONFIDENCE.T"
            | "EXPON.DIST"
            | "F.DIST"
            | "F.DIST.RT"
            | "F.INV"
            | "F.INV.RT"
            | "F.TEST"
            | "GAMMA"
            | "GAMMA.DIST"
            | "GAMMA.INV"
            | "GAMMALN.PRECISE"
            | "GAUSS"
            | "HYPGEOM.DIST"
            | "LOGNORM.DIST"
            | "LOGNORM.INV"
            | "NEGBINOM.DIST"
            | "PERCENTRANK.EXC"
            | "PERCENTRANK.INC"
            | "PHI"
            | "POISSON.DIST"
            | "SKEW.P"
            | "T.DIST"
            | "T.DIST.2T"
            | "T.DIST.RT"
            | "T.INV"
            | "T.INV.2T"
            | "T.TEST"
            | "WEIBULL.DIST"
            | "Z.TEST"
            | "DAYS"
            | "ISOWEEKNUM"
            | "PDURATION"
            | "RRI"
            | "ERF.PRECISE"
            | "ERFC.PRECISE"
            | "IMCOSH"
            | "IMCOT"
            | "IMCSC"
            | "IMCSCH"
            | "IMSEC"
            | "IMSECH"
            | "IMSINH"
            | "IMTAN"
    )
}

/// Strips leading `'='` and removes `_xlfn.`, `_xlws.`, and `_xlpm.` identifier prefixes outside
/// string literals (`"..."`), single-quoted sheet names (`'...'`), and structured references (`[...]`).
pub fn strip_openxml_formula_prefixes(raw_xml_formula: &str) -> String {
    let src = raw_xml_formula.strip_prefix('=').unwrap_or(raw_xml_formula);
    let mut out = String::with_capacity(src.len());
    let mut i = 0usize;
    let bytes = src.as_bytes();

    while i < bytes.len() {
        let Some(ch) = src[i..].chars().next() else {
            break;
        };
        if ch == '"' {
            let start = i;
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'"' {
                    i += 1;
                    if i < bytes.len() && bytes[i] == b'"' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += src[i..].chars().next().map_or(1, char::len_utf8);
            }
            out.push_str(&src[start..i]);
            continue;
        }
        if ch == '\'' {
            let start = i;
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'\'' {
                    i += 1;
                    if i < bytes.len() && bytes[i] == b'\'' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += src[i..].chars().next().map_or(1, char::len_utf8);
            }
            out.push_str(&src[start..i]);
            continue;
        }
        if ch == '[' {
            let end = skip_structured_ref_brackets(src, i);
            out.push_str(&src[i..end]);
            i = end;
            continue;
        }

        if is_ident_start(ch) {
            let start = i;
            i = scan_formula_ident(src, start);
            let ident = &src[start..i];
            out.push_str(strip_ident_prefixes(ident));
            continue;
        }

        out.push(ch);
        i += ch.len_utf8();
    }

    out
}

fn strip_ident_prefixes(mut ident: &str) -> &str {
    loop {
        if let Some(rest) =
            strip_ascii_prefix_ignore_case(ident, "_xleta.").filter(|r| !r.is_empty())
        {
            ident = rest;
        } else if let Some(rest) = strip_ascii_prefix_ignore_case(ident, "_xlfn.")
            .or_else(|| strip_ascii_prefix_ignore_case(ident, "_xlws."))
            .or_else(|| strip_ascii_prefix_ignore_case(ident, "_xlpm."))
            .filter(|r| !r.is_empty())
        {
            ident = rest;
        } else {
            break;
        }
    }
    ident
}

/// Built-in functions that Excel 365 serializes with the `_xleta.` eta-reduced lambda prefix when
/// passed bare (without `LAMBDA(...)`) as a callable argument to `GROUPBY`, `PIVOTBY`, `BYROW`,
/// `BYCOL`, `MAP`, `SCAN`, or `REDUCE`.
fn is_eta_reducible_builtin(upper: &str) -> bool {
    matches!(
        upper,
        "SUM"
            | "AVERAGE"
            | "MEDIAN"
            | "COUNT"
            | "COUNTA"
            | "MAX"
            | "MIN"
            | "PRODUCT"
            | "STDEV.S"
            | "STDEV.P"
            | "VAR.S"
            | "VAR.P"
            | "PERCENTOF"
            | "ARRAYTOTEXT"
            | "CONCAT"
            | "AND"
            | "OR"
            | "XOR"
            | "MODE.SNGL"
            | "SINGLE"
            | "GEOMEAN"
            | "HARMEAN"
            | "AVEDEV"
            | "DEVSQ"
            | "SUMSQ"
            | "KURT"
            | "SKEW"
            | "STDEVA"
            | "STDEVPA"
            | "VARA"
            | "VARPA"
            | "ISBLANK"
            | "ISNUMBER"
            | "ISTEXT"
            | "ISLOGICAL"
            | "ISERROR"
            | "ISERR"
            | "ISNA"
            | "ISFORMULA"
            | "ABS"
            | "SQRT"
            | "LEN"
            | "LOWER"
            | "UPPER"
            | "TRIM"
            | "CLEAN"
            | "SIGN"
            | "EVEN"
            | "ODD"
            | "INT"
            | "EXP"
            | "LN"
            | "LOG10"
            | "SIN"
            | "COS"
            | "TAN"
            | "NOT"
    )
}

/// Argument index carrying the callable/lambda parameter for higher-order Excel 365 functions.
fn eta_callable_arg_index(func_upper: &str, arg_count: usize) -> Option<usize> {
    match func_upper {
        "GROUPBY" | "SCAN" | "REDUCE" if arg_count >= 3 => Some(2),
        "PIVOTBY" if arg_count >= 4 => Some(3),
        "BYROW" | "BYCOL" if arg_count >= 2 => Some(1),
        "MAP" if arg_count >= 2 => Some(arg_count - 1),
        _ => None,
    }
}

fn rewrite_eta_callable_arg(raw_arg: &str, scope_params: &HashSet<String>) -> String {
    let trimmed = raw_arg.trim();
    if trimmed.is_empty() {
        return raw_arg.to_string();
    }
    let bare = strip_ident_prefixes(trimmed);
    let mut chars = bare.chars();
    let is_plain_ident = chars
        .next()
        .is_some_and(|first| is_ident_start(first) && chars.all(is_ident_continue));
    if is_plain_ident {
        let upper = bare.to_ascii_uppercase();
        if !scope_params.contains(&upper) && is_eta_reducible_builtin(&upper) {
            let leading_ws_len = raw_arg.len() - raw_arg.trim_start().len();
            let trailing_ws_len = raw_arg.len() - raw_arg.trim_end().len();
            let leading = &raw_arg[..leading_ws_len];
            let trailing = &raw_arg[raw_arg.len() - trailing_ws_len..];
            return format!("{leading}_xleta.{bare}{trailing}");
        }
    }
    rewrite_expr_with_scope(raw_arg, scope_params)
}

fn strip_xlpm_prefixes(mut ident: &str) -> (&str, bool) {
    let mut stripped = false;
    while let Some(rest) =
        strip_ascii_prefix_ignore_case(ident, "_xlpm.").filter(|r| !r.is_empty())
    {
        ident = rest;
        stripped = true;
    }
    (ident, stripped)
}

/// Ensures an OpenXML `<f>` formula string:
/// 1. Has NO leading `'='` (which would cause Excel to display a File Repair dialog).
/// 2. Prefixes modern Excel functions with `_xlfn.` or `_xlfn._xlws.` (deduplicating stacked prefixes).
/// 3. Prefixes `LET(...)` and `LAMBDA(...)` parameter declarations, value references (including `a:b`
///    and `a.:.b`), and callable parameter invocations (`fn(5)`) with `_xlpm.`.
pub fn ensure_openxml_formula_prefixes(formula_src: &str) -> String {
    let trimmed = formula_src.trim_start();
    let core = trimmed.strip_prefix('=').unwrap_or(trimmed);
    let active_params: HashSet<String> = HashSet::new();
    rewrite_expr_with_scope(core, &active_params)
}

fn rewrite_expr_with_scope(src: &str, scope_params: &HashSet<String>) -> String {
    let mut out = String::with_capacity(src.len() + 16);
    let bytes = src.as_bytes();
    let mut i = 0usize;

    while i < bytes.len() {
        let Some(ch) = src[i..].chars().next() else {
            break;
        };

        if ch == '"' {
            let start = i;
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'"' {
                    i += 1;
                    if i < bytes.len() && bytes[i] == b'"' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += src[i..].chars().next().map_or(1, char::len_utf8);
            }
            out.push_str(&src[start..i]);
            continue;
        }

        if ch == '\'' {
            let start = i;
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'\'' {
                    i += 1;
                    if i < bytes.len() && bytes[i] == b'\'' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += src[i..].chars().next().map_or(1, char::len_utf8);
            }
            out.push_str(&src[start..i]);
            continue;
        }

        if ch == '[' {
            let end = skip_structured_ref_brackets(src, i);
            out.push_str(&src[i..end]);
            i = end;
            continue;
        }

        if is_ident_start(ch) {
            let prev_byte = if i > 0 { Some(bytes[i - 1]) } else { None };
            let start = i;
            i = scan_formula_ident(src, start);
            let ident = &src[start..i];
            let next_non_ws = src[i..].bytes().find(|b| !b.is_ascii_whitespace());

            // Check if this identifier is a callable invocation `NAME(...)`.
            if next_non_ws == Some(b'(') && prev_byte != Some(b'!') {
                let bare = strip_ident_prefixes(ident);
                let bare_upper = bare.to_ascii_uppercase();

                // Special lexical scoping for `LET(...)` and `LAMBDA(...)` (`_xlpm.`).
                if bare_upper == "LET" || bare_upper == "LAMBDA" {
                    if let Some((open_idx, close_idx)) = find_matching_call_parens(src, i) {
                        let inner = &src[open_idx + 1..close_idx];
                        let rewritten_call =
                            rewrite_let_or_lambda(&bare_upper, inner, scope_params);
                        out.push_str(&rewritten_call);
                        i = close_idx + 1;
                        continue;
                    }
                }

                // Higher-order Excel 365 functions accepting bare eta-reduced builtins (`_xleta.SUM`).
                if matches!(
                    bare_upper.as_str(),
                    "GROUPBY" | "PIVOTBY" | "BYROW" | "BYCOL" | "MAP" | "SCAN" | "REDUCE"
                ) {
                    if let Some((open_idx, close_idx)) = find_matching_call_parens(src, i) {
                        let inner = &src[open_idx + 1..close_idx];
                        let args = split_top_level_args(inner);
                        let eta_idx = eta_callable_arg_index(&bare_upper, args.len());
                        let mut rewritten_args = Vec::with_capacity(args.len());
                        for (idx, arg) in args.iter().enumerate() {
                            if Some(idx) == eta_idx {
                                rewritten_args.push(rewrite_eta_callable_arg(arg, scope_params));
                            } else {
                                rewritten_args.push(rewrite_expr_with_scope(arg, scope_params));
                            }
                        }
                        let prefix_name = prefix_function_ident(ident, bare, &bare_upper);
                        out.push_str(&prefix_name);
                        out.push('(');
                        out.push_str(&rewritten_args.join(","));
                        out.push(')');
                        i = close_idx + 1;
                        continue;
                    }
                }

                // Scoped `LET`/`LAMBDA` callable variable invocation (e.g. `LET(fn, LAMBDA(v, v*2), fn(5))`).
                if scope_params.contains(&bare_upper)
                    || strip_ascii_prefix_ignore_case(ident, "_xlpm.")
                        .is_some_and(|r| !r.is_empty())
                {
                    out.push_str("_xlpm.");
                    out.push_str(bare);
                    continue;
                }

                out.push_str(&prefix_function_ident(ident, bare, &bare_upper));
                continue;
            }

            // Otherwise, check if `ident` is a scoped `LET`/`LAMBDA` parameter reference.
            // Must NOT touch:
            // - Sheet-qualified reference RHS (`Sheet1!x` -> `prev_byte == Some(b'!')`)
            // - Explicit `$`-anchored cell/column (`$X:$Y` -> `prev_byte == Some(b'$')`)
            // - Unquoted sheet prefix (`x!A1` -> `next_non_ws == Some(b'!')`)
            // - 3D sheet span start (`Sheet1:Sheet3!A1` -> `next_non_ws == Some(b':') && is_3d_sheet_colon(...)`)
            // - Structured table name (`t[Col]` -> `next_non_ws == Some(b'[')`)
            let is_non_param_syntax = prev_byte == Some(b'!')
                || prev_byte == Some(b'$')
                || next_non_ws == Some(b'!')
                || next_non_ws == Some(b'[')
                || (next_non_ws == Some(b':') && is_3d_sheet_colon(&src[i..]));

            if !is_non_param_syntax {
                let (bare_param, had_xlpm) = strip_xlpm_prefixes(ident);
                let upper = bare_param.to_ascii_uppercase();
                if had_xlpm || scope_params.contains(&upper) {
                    out.push_str("_xlpm.");
                    out.push_str(bare_param);
                    continue;
                }
            }

            out.push_str(ident);
            continue;
        }

        out.push(ch);
        i += ch.len_utf8();
    }

    out
}

/// Checks if `rest` (starting right after the first identifier, where the next non-whitespace byte
/// is `':'`) forms a 3D sheet span `:SheetEnd!`.
fn is_3d_sheet_colon(rest: &str) -> bool {
    let trimmed = rest.trim_start();
    let Some(after_colon) = trimmed.strip_prefix(':') else {
        return false;
    };
    let after_ws = after_colon.trim_start();
    let Some(first) = after_ws.chars().next() else {
        return false;
    };
    if !is_ident_start(first) {
        return false;
    }
    let end = scan_formula_ident(after_ws, 0);
    after_ws[end..].trim_start().starts_with('!')
}

fn prefix_function_ident(raw_ident: &str, bare: &str, bare_upper: &str) -> String {
    if needs_xlfn_xlws_prefix(bare_upper) {
        format!("_xlfn._xlws.{bare}")
    } else if needs_xlfn_prefix(bare_upper) {
        format!("_xlfn.{bare}")
    } else {
        // Deduplicate any stacked `_xlfn.` / `_xlws.` prefixes on unrecognized future functions
        // while keeping standard ECMA-376 functions (`SUM`, `WORKDAY.INTL`, etc.) unprefixed.
        let mut cur = raw_ident;
        let mut saw_xlfn = false;
        let mut saw_xlws = false;
        loop {
            if let Some(rest) =
                strip_ascii_prefix_ignore_case(cur, "_xlfn.").filter(|r| !r.is_empty())
            {
                saw_xlfn = true;
                cur = rest;
            } else if let Some(rest) =
                strip_ascii_prefix_ignore_case(cur, "_xlws.").filter(|r| !r.is_empty())
            {
                saw_xlws = true;
                cur = rest;
            } else {
                break;
            }
        }
        if saw_xlws {
            format!("_xlfn._xlws.{cur}")
        } else if saw_xlfn {
            format!("_xlfn.{cur}")
        } else {
            raw_ident.to_string()
        }
    }
}

fn find_matching_call_parens(src: &str, after_ident: usize) -> Option<(usize, usize)> {
    let bytes = src.as_bytes();
    let mut i = after_ident;
    while i < bytes.len() && bytes[i].is_ascii_whitespace() {
        i += 1;
    }
    if i >= bytes.len() || bytes[i] != b'(' {
        return None;
    }
    let open_idx = i;
    i += 1;
    let mut depth = 1usize;

    while i < bytes.len() {
        match bytes[i] {
            b'"' => {
                i += 1;
                while i < bytes.len() {
                    if bytes[i] == b'"' {
                        i += 1;
                        if i < bytes.len() && bytes[i] == b'"' {
                            i += 1;
                            continue;
                        }
                        break;
                    }
                    i += 1;
                }
            }
            b'\'' => {
                i += 1;
                while i < bytes.len() {
                    if bytes[i] == b'\'' {
                        i += 1;
                        if i < bytes.len() && bytes[i] == b'\'' {
                            i += 1;
                            continue;
                        }
                        break;
                    }
                    i += 1;
                }
            }
            b'[' => {
                // Skip structured table reference `[A)B]` so embedded `(` or `)` never corrupts call depth!
                i = skip_structured_ref_brackets(src, i);
            }
            b'(' => {
                depth += 1;
                i += 1;
            }
            b')' => {
                depth -= 1;
                if depth == 0 {
                    return Some((open_idx, i));
                }
                i += 1;
            }
            _ => {
                i += 1;
            }
        }
    }
    None
}

pub(crate) fn split_top_level_args(inner: &str) -> Vec<&str> {
    let bytes = inner.as_bytes();
    let mut args = Vec::new();
    let mut start = 0usize;
    let mut i = 0usize;
    let mut paren_depth = 0usize;
    let mut brace_depth = 0usize;

    while i < bytes.len() {
        match bytes[i] {
            b'"' => {
                i += 1;
                while i < bytes.len() {
                    if bytes[i] == b'"' {
                        i += 1;
                        if i < bytes.len() && bytes[i] == b'"' {
                            i += 1;
                            continue;
                        }
                        break;
                    }
                    i += 1;
                }
            }
            b'\'' => {
                i += 1;
                while i < bytes.len() {
                    if bytes[i] == b'\'' {
                        i += 1;
                        if i < bytes.len() && bytes[i] == b'\'' {
                            i += 1;
                            continue;
                        }
                        break;
                    }
                    i += 1;
                }
            }
            b'[' => {
                i = skip_structured_ref_brackets(inner, i);
            }
            b'(' => {
                paren_depth += 1;
                i += 1;
            }
            b')' => {
                paren_depth = paren_depth.saturating_sub(1);
                i += 1;
            }
            b'{' => {
                brace_depth += 1;
                i += 1;
            }
            b'}' => {
                brace_depth = brace_depth.saturating_sub(1);
                i += 1;
            }
            b',' if paren_depth == 0 && brace_depth == 0 => {
                args.push(&inner[start..i]);
                i += 1;
                start = i;
            }
            _ => {
                i += 1;
            }
        }
    }
    args.push(&inner[start..]);
    args
}

fn extract_clean_param_name(arg: &str) -> Option<(&str, String)> {
    let trimmed = arg.trim();
    if trimmed.is_empty() {
        return None;
    }
    let (bare, _) = strip_xlpm_prefixes(trimmed);
    let mut chars = bare.chars();
    let first = chars.next()?;
    if !is_ident_start(first) {
        return None;
    }
    if !chars.all(is_ident_continue) {
        return None;
    }
    Some((bare, bare.to_ascii_uppercase()))
}

fn format_param_decl(raw_arg: &str, bare_name: &str) -> String {
    let leading_ws_len = raw_arg.len() - raw_arg.trim_start().len();
    let trailing_ws_len = raw_arg.len() - raw_arg.trim_end().len();
    let leading = &raw_arg[..leading_ws_len];
    let trailing = &raw_arg[raw_arg.len() - trailing_ws_len..];
    format!("{leading}_xlpm.{bare_name}{trailing}")
}

fn rewrite_let_or_lambda(
    func_upper: &str,
    inner: &str,
    outer_params: &HashSet<String>,
) -> String {
    let args = split_top_level_args(inner);
    let mut local_scope = outer_params.clone();
    let mut rewritten_args = Vec::with_capacity(args.len());

    if func_upper == "LET" && args.len() >= 3 && args.len() % 2 == 1 {
        let pair_count = (args.len() - 1) / 2;
        for p in 0..pair_count {
            let name_arg = args[2 * p];
            let val_arg = args[2 * p + 1];
            // Value expression for `p` sees outer params + previously bound LET variables `0..p`.
            let rewritten_val = rewrite_expr_with_scope(val_arg, &local_scope);
            if let Some((bare, upper)) = extract_clean_param_name(name_arg) {
                rewritten_args.push(format_param_decl(name_arg, bare));
                rewritten_args.push(rewritten_val);
                local_scope.insert(upper);
            } else {
                rewritten_args.push(rewrite_expr_with_scope(name_arg, &local_scope));
                rewritten_args.push(rewritten_val);
            }
        }
        let body_arg = args[args.len() - 1];
        rewritten_args.push(rewrite_expr_with_scope(body_arg, &local_scope));
        return format!("_xlfn.LET({})", rewritten_args.join(","));
    }

    if func_upper == "LAMBDA" && !args.is_empty() {
        for &param_arg in &args[..args.len() - 1] {
            if let Some((bare, upper)) = extract_clean_param_name(param_arg) {
                rewritten_args.push(format_param_decl(param_arg, bare));
                local_scope.insert(upper);
            } else {
                rewritten_args.push(rewrite_expr_with_scope(param_arg, &local_scope));
            }
        }
        let body_arg = args[args.len() - 1];
        rewritten_args.push(rewrite_expr_with_scope(body_arg, &local_scope));
        return format!("_xlfn.LAMBDA({})", rewritten_args.join(","));
    }

    // Fallback for malformed arity: still prefix `_xlfn.LET`/`_xlfn.LAMBDA` and rewrite inner args.
    for arg in args {
        rewritten_args.push(rewrite_expr_with_scope(arg, &local_scope));
    }
    format!("_xlfn.{func_upper}({})", rewritten_args.join(","))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn strip_and_ensure_prefixes_never_panic_on_multibyte_utf8_identifiers() {
        // Synthetic CJK, Vietnamese, and 4-byte emoji identifiers spanning byte lengths 1..20
        // around the 6-byte (`_xlfn.`) and 7-byte (`_xleta.`) prefix boundaries.
        let samples = [
            "中文名称测试",
            "表格区域",
            "Đơn_hàng_nhãn_mác",
            "a中文名称测试",
            "ab表格区域",
            "abcĐơn_hàng",
            "📊🚀🎯🔥✅",
            "a📊🚀🎯🔥",
            "ab📊🚀🎯",
        ];

        for sample in samples {
            let bounds: Vec<usize> = sample
                .char_indices()
                .map(|(idx, _)| idx)
                .chain(std::iter::once(sample.len()))
                .filter(|&len| len > 0)
                .collect();

            for &end in &bounds {
                let ident = &sample[..end];
                // Direct `strip_ident_prefixes` / `strip_xlpm_prefixes` (panicked on old `&ident[..7]`)
                assert_eq!(strip_ident_prefixes(ident), ident);
                assert_eq!(strip_xlpm_prefixes(ident), (ident, false));

                // Prefixed variants must strip cleanly
                let xlfn = format!("_XlFn.{ident}");
                assert_eq!(strip_ident_prefixes(&xlfn), ident);
                let xleta = format!("_XlEtA.{ident}");
                assert_eq!(strip_ident_prefixes(&xleta), ident);
                let xlpm = format!("_XlPm.{ident}");
                assert_eq!(strip_xlpm_prefixes(&xlpm), (ident, true));

                // Full formula import & export round-trip with CJK/Vietnamese/emoji definedName & call
                let dn_formula = format!("=SUM({ident}, 表格区域!$A$1:$B$10)");
                assert_eq!(
                    strip_openxml_formula_prefixes(&dn_formula),
                    format!("SUM({ident}, 表格区域!$A$1:$B$10)")
                );
                assert_eq!(
                    ensure_openxml_formula_prefixes(&dn_formula),
                    format!("SUM({ident}, 表格区域!$A$1:$B$10)")
                );

                // Custom non-ASCII function call goes through `rewrite_expr_with_scope` + `prefix_function_ident`
                let call_formula = format!("={ident}(A1)");
                assert_eq!(strip_openxml_formula_prefixes(&call_formula), format!("{ident}(A1)"));
                assert_eq!(ensure_openxml_formula_prefixes(&call_formula), format!("{ident}(A1)"));
            }
        }

        // Bare prefixes without trailing identifier characters stay intact
        assert_eq!(strip_ident_prefixes("_xlfn."), "_xlfn.");
        assert_eq!(strip_ident_prefixes("_xleta."), "_xleta.");
        assert_eq!(strip_xlpm_prefixes("_xlpm."), ("_xlpm.", false));
    }

    #[test]
    fn xlsx_roundtrip_with_multibyte_utf8_defined_names_never_panics() {
        use rspreadsheet_model::{CellCoord, CellValue, DefinedName, FormulaId, SheetId, StyleId, Workbook};

        let mut wb = Workbook::new();
        let (r0, c0) = {
            let sh = wb.sheet_mut(SheetId(0)).expect("sheet 0");
            sh.name = "表格区域".to_string();
            let (r0, c0) = sh.ensure_cell_ids(0, 0).expect("cell (0, 0)");
            sh.set_cell(r0, c0, CellValue::Number(42.0), Some(FormulaId(1)), StyleId::DEFAULT);
            (r0, c0)
        };

        // Defined names whose formulas reference multi-byte CJK, Vietnamese, and emoji identifiers
        // spanning lengths 1..20 around the 6/7-byte prefix boundaries (exact real-world crash trigger!).
        let dn_specs = [
            ("中文名称测试", "中文名称测试+1"),
            ("表格区域", "'表格区域'!$A$1:$B$10"),
            ("Đơn_hàng_nhãn_mác", "SUM(Đơn_hàng_nhãn_mác, 表格区域)"),
            ("Nhãn_📊🚀", "_xlfn.XLOOKUP(中文名称测试, 表格区域, Đơn_hàng_nhãn_mác)"),
        ];
        for (name, formula) in dn_specs {
            wb.defined_names.push(DefinedName::new(name, None, formula));
        }

        let mut formulas = crate::MapFormulaSource::default();
        formulas.insert_coord(
            CellCoord::new(SheetId(0), r0, c0),
            crate::FormulaExport {
                xml_formula: "=SUM(中文名称测试, Đơn_hàng_nhãn_mác)".to_string(),
                is_dynamic_array: false,
                spill_ref: None,
            },
        );

        let xlsx_bytes = crate::write_xlsx_bytes(&wb, &formulas).expect("write synthetic xlsx");
        let (reloaded, deferred) =
            crate::read_xlsx_bytes(&xlsx_bytes, &crate::LoadOptions::default())
                .expect("read synthetic xlsx with CJK/Vietnamese/emoji definedNames");

        assert_eq!(reloaded.defined_names.len(), dn_specs.len());
        assert!(reloaded.defined_names.iter().any(|d| d.name == "中文名称测试" && d.formula == "中文名称测试+1"));
        assert!(reloaded.defined_names.iter().any(|d| d.name == "Nhãn_📊🚀" && d.formula == "XLOOKUP(中文名称测试, 表格区域, Đơn_hàng_nhãn_mác)"));
        assert!(deferred.iter().any(|f| f.formula == "SUM(中文名称测试, Đơn_hàng_nhãn_mác)"));
    }
}
