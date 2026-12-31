//! `[MS-XLSX]` OpenXML future-function (`_xlfn.`, `_xlfn._xlws.`) and parameter (`_xlpm.`) prefix mapping.
//!
//! Single source of truth shared between `rspreadsheet-calc`, `rspreadsheet-xlsx`, and `rspreadsheet-io-xls`.

use crate::formula_refs::{skip_quoted, skip_structured_ref_brackets};
use crate::utf8::strip_ascii_prefix_ignore_case;

/// Strips OpenXML formula prefixes (`_xlpm.`, `_xlfn._xlws.`, `_xlfn.`, `_xlws.`) case-insensitively.
///
/// Returns `(stripped_name, had_xlpm)`.
pub fn strip_openxml_prefix(raw: &str) -> (&str, bool) {
    if let Some(rest) = strip_ascii_prefix_ignore_case(raw, "_xlpm.").filter(|r| !r.is_empty()) {
        return (rest, true);
    }
    if let Some(rest) =
        strip_ascii_prefix_ignore_case(raw, "_xlfn._xlws.").filter(|r| !r.is_empty())
    {
        return (rest, false);
    }
    if let Some(rest) = strip_ascii_prefix_ignore_case(raw, "_xlfn.").filter(|r| !r.is_empty()) {
        if let Some(inner) =
            strip_ascii_prefix_ignore_case(rest, "_xlws.").filter(|r| !r.is_empty())
        {
            return (inner, false);
        }
        return (rest, false);
    }
    if let Some(rest) = strip_ascii_prefix_ignore_case(raw, "_xlws.").filter(|r| !r.is_empty()) {
        return (rest, false);
    }
    (raw, false)
}

/// Whether `ch` can start a formula identifier (function, defined name, or `LET` parameter).
#[inline]
pub fn is_ident_start(ch: char) -> bool {
    ch.is_alphabetic() || ch == '_' || ch == '\\'
}

/// Whether `ch` can follow the first character of a formula identifier.
#[inline]
pub fn is_ident_continue(ch: char) -> bool {
    ch.is_alphanumeric() || matches!(ch, '_' | '.' | '\\')
}

/// Scans an identifier starting at `start` (where `src[start..]` begins with `is_ident_start`),
/// stopping before any `.` that starts an Excel 365 `TRIMRANGE` operator (`.:` or `.:.`).
pub fn scan_formula_ident(src: &str, start: usize) -> usize {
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

/// End of the string literal, quoted sheet name or structured reference that starts at `i`, where no
/// function or parameter name can stand.
pub fn opaque_part_end(src: &str, i: usize) -> Option<usize> {
    match src.as_bytes()[i] {
        quote @ (b'"' | b'\'') => Some(skip_quoted(src.as_bytes(), i, quote)),
        b'[' => Some(skip_structured_ref_brackets(src, i)),
        _ => None,
    }
}

/// Strips leading `'='` and removes `_xlfn.`, `_xlws.`, and `_xlpm.` identifier prefixes outside
/// string literals (`"..."`), single-quoted sheet names (`'...'`), and structured references (`[...]`).
pub fn strip_openxml_formula_prefixes(raw_xml_formula: &str) -> String {
    let src = raw_xml_formula.strip_prefix('=').unwrap_or(raw_xml_formula);
    // Every prefix starts with `_x`, and most formulas have none.
    if !src.as_bytes().windows(2).any(|w| w == b"_x" || w == b"_X") {
        return src.to_string();
    }
    let mut out = String::with_capacity(src.len());
    let mut i = 0usize;
    let bytes = src.as_bytes();

    while i < bytes.len() {
        let Some(ch) = src[i..].chars().next() else {
            break;
        };
        if let Some(end) = opaque_part_end(src, i) {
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

/// Removes every stacked `_xlfn.`, `_xlws.`, `_xlpm.`, and `_xleta.` prefix from one identifier.
pub fn strip_ident_prefixes(mut ident: &str) -> &str {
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

/// Returns the required `[MS-XLSX]` prefix (`"_xlfn._xlws."`, `"_xlfn."`, or `""`)
/// for a canonical uppercase Excel function name when serializing to OpenXML `<f>`.
pub fn openxml_function_prefix(upper_name: &str) -> &'static str {
    match upper_name {
        // Functions serialized under `_xlfn._xlws.` per [MS-XLSX] §2.3.2.1
        "FILTER" | "SORT" | "PY" => "_xlfn._xlws.",
        _ => {
            // Functions added after ECMA-376 (Excel 2010 to 365), in byte order for the search.
            const FUTURE_FUNCTIONS: [&str; 153] = [
                "ACOT", "ACOTH", "AGGREGATE", "ANCHORARRAY", "ARABIC", "ARRAYTOTEXT", "BASE",
                "BETA.DIST", "BETA.INV", "BINOM.DIST", "BINOM.DIST.RANGE", "BINOM.INV", "BITAND",
                "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR", "BYCOL", "BYROW", "CEILING.MATH",
                "CEILING.PRECISE", "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT",
                "CHISQ.TEST", "CHOOSECOLS", "CHOOSEROWS", "COMBINA", "CONCAT", "CONFIDENCE.NORM",
                "CONFIDENCE.T", "COT", "COTH", "COVARIANCE.P", "COVARIANCE.S", "CSC", "CSCH",
                "DAYS", "DECIMAL", "DROP", "ENCODEURL", "ERF.PRECISE", "ERFC.PRECISE", "EXPAND",
                "EXPON.DIST", "F.DIST", "F.DIST.RT", "F.INV", "F.INV.RT", "F.TEST", "FLOOR.MATH",
                "FLOOR.PRECISE", "FORECAST.LINEAR", "FORMULATEXT", "GAMMA", "GAMMA.DIST",
                "GAMMA.INV", "GAMMALN.PRECISE", "GAUSS", "GROUPBY", "HSTACK", "HYPGEOM.DIST",
                "IFNA", "IFS", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMSEC", "IMSECH", "IMSINH",
                "IMTAN", "ISFORMULA", "ISOMITTED", "ISOWEEKNUM", "LAMBDA", "LET", "LOGNORM.DIST",
                "LOGNORM.INV", "MAKEARRAY", "MAP", "MAXIFS", "MINIFS", "MODE.MULT", "MODE.SNGL",
                "MUNIT", "NEGBINOM.DIST", "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV",
                "NUMBERVALUE", "PDURATION", "PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTOF",
                "PERCENTRANK.EXC", "PERCENTRANK.INC", "PERMUTATIONA", "PHI", "PIVOTBY",
                "POISSON.DIST", "QUARTILE.EXC", "QUARTILE.INC", "RANDARRAY", "RANK.AVG", "RANK.EQ",
                "REDUCE", "REGEXEXTRACT", "REGEXREPLACE", "REGEXTEST", "RRI", "SCAN", "SEC", "SECH",
                "SEQUENCE", "SHEET", "SHEETS", "SINGLE", "SKEW.P", "SORTBY", "STDEV.P", "STDEV.S",
                "SWITCH", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T", "T.TEST", "TAKE",
                "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT", "TOCOL", "TOROW", "TRIMRANGE",
                "UNICHAR", "UNICODE", "UNIQUE", "VALUETOTEXT", "VAR.P", "VAR.S", "VSTACK",
                "WEIBULL.DIST", "WRAPCOLS", "WRAPROWS", "XLOOKUP", "XMATCH", "XOR", "Z.TEST",
            ];
            if FUTURE_FUNCTIONS.binary_search(&upper_name).is_ok() {
                "_xlfn."
            } else {
                ""
            }
        }
    }
}
