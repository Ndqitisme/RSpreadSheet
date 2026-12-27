//! UTF-8-safe ASCII prefix/suffix matching and byte-budget truncation helpers.
//!
//! All helpers operate on byte slices and UTF-8 character boundaries so callers inspecting
//! untrusted spreadsheet formulas, defined names, format codes, or authentication headers can
//! never panic on multi-byte CJK, Vietnamese, or emoji sequences.

/// Strips `prefix` from the start of `s` using ASCII case-insensitive comparison.
///
/// Returns `Some(remainder)` when `s` starts with an ASCII case-insensitive match for `prefix`
/// ending on a valid UTF-8 character boundary, or `None` otherwise. Never panics on multi-byte
/// UTF-8 inputs of any length.
#[inline]
pub fn strip_ascii_prefix_ignore_case<'a>(s: &'a str, prefix: &str) -> Option<&'a str> {
    let plen = prefix.len();
    let head = s.as_bytes().get(..plen)?;
    if head.eq_ignore_ascii_case(prefix.as_bytes()) {
        s.get(plen..)
    } else {
        None
    }
}

/// Strips `suffix` from the end of `s` using ASCII case-insensitive comparison.
///
/// Returns `Some(remainder)` when `s` ends with an ASCII case-insensitive match for `suffix`
/// starting on a valid UTF-8 character boundary, or `None` otherwise. Never panics on multi-byte
/// UTF-8 inputs of any length.
#[inline]
pub fn strip_ascii_suffix_ignore_case<'a>(s: &'a str, suffix: &str) -> Option<&'a str> {
    let slen = suffix.len();
    let start = s.len().checked_sub(slen)?;
    let tail = s.as_bytes().get(start..)?;
    if tail.eq_ignore_ascii_case(suffix.as_bytes()) {
        s.get(..start)
    } else {
        None
    }
}

/// Returns `true` if `s` starts with an ASCII case-insensitive match for `prefix`.
///
/// Never panics on multi-byte UTF-8 inputs of any length.
#[inline]
pub fn starts_with_ascii_ignore_case(s: &str, prefix: &str) -> bool {
    strip_ascii_prefix_ignore_case(s, prefix).is_some()
}

/// Returns the longest prefix of `s` whose UTF-8 byte length is at most `max_bytes`,
/// backing off to a valid UTF-8 character boundary when necessary.
///
/// Never panics for any `s` or `max_bytes`.
#[inline]
pub fn prefix_at_most_bytes(s: &str, max_bytes: usize) -> &str {
    if s.len() <= max_bytes {
        return s;
    }
    let mut cut = max_bytes;
    while cut > 0 && !s.is_char_boundary(cut) {
        cut -= 1;
    }
    &s[..cut]
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn strip_prefix_matches_ascii_case_insensitively() {
        assert_eq!(
            strip_ascii_prefix_ignore_case("_XlFn.XLOOKUP", "_xlfn."),
            Some("XLOOKUP")
        );
        assert_eq!(
            strip_ascii_prefix_ignore_case("BeArEr secret-token", "bearer "),
            Some("secret-token")
        );
        assert_eq!(
            strip_ascii_prefix_ignore_case("_xlfn.中文名称", "_xlfn."),
            Some("中文名称")
        );
        assert_eq!(
            strip_ascii_prefix_ignore_case("_xlfn.", "_xlfn."),
            Some("")
        );
        assert_eq!(strip_ascii_prefix_ignore_case("abc", ""), Some("abc"));
        assert_eq!(strip_ascii_prefix_ignore_case("abc", "_xlfn."), None);
    }

    #[test]
    fn strip_suffix_matches_ascii_case_insensitively() {
        assert_eq!(
            strip_ascii_suffix_ignore_case("09:30 am", "AM"),
            Some("09:30 ")
        );
        assert_eq!(
            strip_ascii_suffix_ignore_case("中文名称PM", "pm"),
            Some("中文名称")
        );
        assert_eq!(
            strip_ascii_suffix_ignore_case("Đơn hàng.XLSX", ".xlsx"),
            Some("Đơn hàng")
        );
        assert_eq!(strip_ascii_suffix_ignore_case("abc", ""), Some("abc"));
        assert_eq!(strip_ascii_suffix_ignore_case("a", "long_suffix"), None);
    }

    #[test]
    fn adversarial_multibyte_utf8_never_panics_at_any_length() {
        let samples = [
            "中文名称测试表格区域",
            "Đơn hàng nhãn mác xuất xưởng",
            "📊🚀🎯🔥✅🌟🎉💡",
            "_中a文📊Đơn",
            "a中文名称测试",
            "ab中文名称测试",
            "abc中文名称测试",
            "abcd中文名称测试",
            "abcde中文名称测试",
            "abcdef中文名称测试",
        ];
        let needles = [
            "", "a", "pin ", "Color", "_xlfn.", "_xleta.", "bearer ", "_xlfn._xlws.",
        ];

        for sample in samples {
            let char_bounds: Vec<usize> = sample
                .char_indices()
                .map(|(i, _)| i)
                .chain(std::iter::once(sample.len()))
                .collect();
            for &end in &char_bounds {
                let sub = &sample[..end];
                for needle in needles {
                    let _ = strip_ascii_prefix_ignore_case(sub, needle);
                    let _ = strip_ascii_suffix_ignore_case(sub, needle);
                    let _ = starts_with_ascii_ignore_case(sub, needle);
                }
            }
            for max_bytes in 0..=sample.len() + 4 {
                let truncated = prefix_at_most_bytes(sample, max_bytes);
                assert!(truncated.len() <= max_bytes);
                assert!(sample.starts_with(truncated));
                if max_bytes < sample.len() {
                    // Adding the next char would exceed `max_bytes`.
                    let next_char = sample[truncated.len()..].chars().next().unwrap();
                    assert!(truncated.len() + next_char.len_utf8() > max_bytes);
                } else {
                    assert_eq!(truncated, sample);
                }
            }
        }
    }
}
