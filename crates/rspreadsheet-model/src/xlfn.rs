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

        // Post-ECMA-376 (Excel 2010 / 2013 / 2016 / 2019 / 2021 / 2024 / 365) `_xlfn.` functions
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
        | "IMTAN" => "_xlfn.",

        _ => "",
    }
}
