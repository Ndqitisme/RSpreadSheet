//! `[MS-XLSX]` OpenXML future-function (`_xlfn.`, `_xlfn._xlws.`) and parameter (`_xlpm.`) prefix mapping.
//!
//! Single source of truth shared between `rspreadsheet-calc` and `rspreadsheet-xlsx`.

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
