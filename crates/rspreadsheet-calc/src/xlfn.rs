//! `[MS-XLSX]` OpenXML future-function (`_xlfn.`, `_xlfn._xlws.`) and parameter (`_xlpm.`) prefix mapping.

pub use rspreadsheet_model::xlfn::{openxml_function_prefix, strip_openxml_prefix};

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
            | "GROWTH"
            | "HSTACK"
            | "LINEST"
            | "LOGEST"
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
            | "TREND"
            | "TRIMRANGE"
            | "UNIQUE"
            | "VSTACK"
            | "WRAPCOLS"
            | "WRAPROWS"
            | "XLOOKUP"
    )
}

/// Returns `true` for the functions of [`is_dynamic_array_function_name`] that Excel had before dynamic
/// arrays. Without Ctrl+Shift+Enter they showed only the first value of their array.
#[inline]
pub(crate) fn is_classic_array_function_name(upper_name: &str) -> bool {
    matches!(
        upper_name,
        "FREQUENCY"
            | "GROWTH"
            | "LINEST"
            | "LOGEST"
            | "MINVERSE"
            | "MMULT"
            | "MODE.MULT"
            | "MUNIT"
            | "TRANSPOSE"
            | "TREND"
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
