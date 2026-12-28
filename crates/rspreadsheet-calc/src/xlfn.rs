//! `[MS-XLSX]` OpenXML future-function (`_xlfn.`, `_xlfn._xlws.`) and parameter (`_xlpm.`) prefix mapping.

use rspreadsheet_model::utf8::strip_ascii_prefix_ignore_case;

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
        | "DAYS"
        | "ISOWEEKNUM"
        | "PDURATION"
        | "RRI" => "_xlfn.",

        _ => "",
    }
}

/// Returns `true` if `upper_name` is a volatile Excel function requiring recalculation on every cycle.
#[inline]
pub fn is_volatile_function_name(upper_name: &str) -> bool {
    matches!(
        upper_name,
        "NOW" | "TODAY" | "RAND" | "RANDBETWEEN" | "RANDARRAY" | "INDIRECT" | "OFFSET"
    )
}

/// Returns `true` if `upper_name` inherently produces a dynamic array (`XLDAPR` `cm` metadata in OpenXML).
#[inline]
pub fn is_dynamic_array_function_name(upper_name: &str) -> bool {
    matches!(
        upper_name,
        "ANCHORARRAY"
            | "ARRAYFORMULA"
            | "BYCOL"
            | "BYROW"
            | "CHOOSECOLS"
            | "CHOOSEROWS"
            | "DROP"
            | "EXPAND"
            | "FILTER"
            | "FLATTEN"
            | "FREQUENCY"
            | "GROUPBY"
            | "HSTACK"
            | "MAKEARRAY"
            | "MAP"
            | "MINVERSE"
            | "MMULT"
            | "MODE.MULT"
            | "MUNIT"
            | "PIVOTBY"
            | "RANDARRAY"
            | "REGEXEXTRACT"
            | "SCAN"
            | "SEQUENCE"
            | "SORT"
            | "SORTBY"
            | "SORTN"
            | "SPLIT"
            | "TAKE"
            | "TEXTSPLIT"
            | "TOCOL"
            | "TOROW"
            | "TRANSPOSE"
            | "TRIMRANGE"
            | "UNIQUE"
            | "VSTACK"
            | "WRAPCOLS"
            | "WRAPROWS"
            | "XLOOKUP"
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn strip_openxml_prefix_utf8_adversarial_never_panics() {
        let samples = [
            "中文名称测试表格区域",
            "Đơn hàng nhãn mác",
            "📊🚀🎯🔥✅🌟",
            "a中文名称测试表格",
            "abĐơn_hàng_nhãn",
            "abc📊🚀🎯🔥",
        ];

        for sample in samples {
            let bounds: Vec<usize> = sample
                .char_indices()
                .map(|(idx, _)| idx)
                .chain(std::iter::once(sample.len()))
                .filter(|&len| len > 0)
                .collect();
            for &end in &bounds {
                let s = &sample[..end];
                assert_eq!(strip_openxml_prefix(s), (s, false));
                assert_eq!(strip_openxml_prefix(&format!("_XlPm.{s}")), (s, true));
                assert_eq!(strip_openxml_prefix(&format!("_XlFn.{s}")), (s, false));
                assert_eq!(strip_openxml_prefix(&format!("_XlWs.{s}")), (s, false));
                assert_eq!(strip_openxml_prefix(&format!("_XlFn._XlWs.{s}")), (s, false));
            }
        }

        // Bare prefixes without trailing identifier characters must not strip to empty
        assert_eq!(strip_openxml_prefix("_xlpm."), ("_xlpm.", false));
        assert_eq!(strip_openxml_prefix("_xlfn."), ("_xlfn.", false));
        assert_eq!(strip_openxml_prefix("_xlws."), ("_xlws.", false));
        assert_eq!(strip_openxml_prefix("_xlfn._xlws."), ("_xlws.", false));
    }
}
