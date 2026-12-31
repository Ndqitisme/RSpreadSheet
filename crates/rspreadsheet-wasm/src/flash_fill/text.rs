//! Text primitives of Flash Fill: letter case, Vietnamese accents, and the cached splits of a cell.

use std::borrow::Cow;
use std::cell::OnceCell;

use super::value::{find_date, find_numbers, Date, Number};
use crate::smart_data::{to_sentence_case, to_title_case};

/// Byte range inside a cell's text.
pub(super) type Span = (usize, usize);

/// Letter case and accent changes applied to an extracted piece, as bit positions of a mask.
/// `0..5` keep accents, `5..10` drop them.
pub(super) const LOOKS: u8 = 10;
pub(super) const LOOK_FOLD: u8 = 5;

pub(super) fn dress(raw: &str, look: u8) -> String {
    let folded;
    let s = if look >= LOOK_FOLD {
        folded = fold_accents(raw);
        folded.as_str()
    } else {
        raw
    };
    match look % LOOK_FOLD {
        1 => s.to_uppercase(),
        2 => s.to_lowercase(),
        3 => to_title_case(s),
        4 => to_sentence_case(s),
        _ => s.to_string(),
    }
}

/// Lower case without accents: two texts that differ only in look have the same key.
pub(super) fn fold_key(s: &str) -> String {
    fold_accents(s).to_lowercase()
}

/// Replaces Vietnamese and common Latin accented letters with plain ASCII letters.
pub(super) fn fold_accents(s: &str) -> String {
    s.chars()
        .filter(|&c| !is_combining_mark(c))
        .map(|c| if c.is_ascii() { c } else { fold_char(c) })
        .collect()
}

/// Characters of `s` in lower case without accents, one for each character of `s`.
pub(super) fn key_chars(s: &str) -> Vec<char> {
    s.chars()
        .map(|c| {
            let c = fold_char(c);
            c.to_lowercase().next().unwrap_or(c)
        })
        .collect()
}

fn fold_char(ch: char) -> char {
    match ch {
        'á' | 'à' | 'ả' | 'ã' | 'ạ' | 'ă' | 'ắ' | 'ằ' | 'ẳ' | 'ẵ' | 'ặ' | 'â' | 'ấ' | 'ầ' | 'ẩ'
        | 'ẫ' | 'ậ' | 'ä' | 'å' => 'a',
        'Á' | 'À' | 'Ả' | 'Ã' | 'Ạ' | 'Ă' | 'Ắ' | 'Ằ' | 'Ẳ' | 'Ẵ' | 'Ặ' | 'Â' | 'Ấ' | 'Ầ' | 'Ẩ'
        | 'Ẫ' | 'Ậ' | 'Ä' | 'Å' => 'A',
        'é' | 'è' | 'ẻ' | 'ẽ' | 'ẹ' | 'ê' | 'ế' | 'ề' | 'ể' | 'ễ' | 'ệ' | 'ë' => {
            'e'
        }
        'É' | 'È' | 'Ẻ' | 'Ẽ' | 'Ẹ' | 'Ê' | 'Ế' | 'Ề' | 'Ể' | 'Ễ' | 'Ệ' | 'Ë' => {
            'E'
        }
        'í' | 'ì' | 'ỉ' | 'ĩ' | 'ị' | 'î' | 'ï' => 'i',
        'Í' | 'Ì' | 'Ỉ' | 'Ĩ' | 'Ị' | 'Î' | 'Ï' => 'I',
        'ó' | 'ò' | 'ỏ' | 'õ' | 'ọ' | 'ô' | 'ố' | 'ồ' | 'ổ' | 'ỗ' | 'ộ' | 'ơ' | 'ớ' | 'ờ' | 'ở'
        | 'ỡ' | 'ợ' | 'ö' | 'ø' => 'o',
        'Ó' | 'Ò' | 'Ỏ' | 'Õ' | 'Ọ' | 'Ô' | 'Ố' | 'Ồ' | 'Ổ' | 'Ỗ' | 'Ộ' | 'Ơ' | 'Ớ' | 'Ờ' | 'Ở'
        | 'Ỡ' | 'Ợ' | 'Ö' | 'Ø' => 'O',
        'ú' | 'ù' | 'ủ' | 'ũ' | 'ụ' | 'ư' | 'ứ' | 'ừ' | 'ử' | 'ữ' | 'ự' | 'û' | 'ü' => {
            'u'
        }
        'Ú' | 'Ù' | 'Ủ' | 'Ũ' | 'Ụ' | 'Ư' | 'Ứ' | 'Ừ' | 'Ử' | 'Ữ' | 'Ự' | 'Û' | 'Ü' => {
            'U'
        }
        'ý' | 'ỳ' | 'ỷ' | 'ỹ' | 'ỵ' | 'ÿ' => 'y',
        'Ý' | 'Ỳ' | 'Ỷ' | 'Ỹ' | 'Ỵ' => 'Y',
        'đ' => 'd',
        'Đ' => 'D',
        'ç' => 'c',
        'Ç' => 'C',
        'ñ' => 'n',
        'Ñ' => 'N',
        other => other,
    }
}

fn is_combining_mark(c: char) -> bool {
    ('\u{0300}'..='\u{036F}').contains(&c)
}

/// Each vowel followed by its grave, acute, hook, tilde and dot-below forms.
const TONES: [&str; 12] = [
    "aàáảãạ",
    "ăằắẳẵặ",
    "âầấẩẫậ",
    "eèéẻẽẹ",
    "êềếểễệ",
    "iìíỉĩị",
    "oòóỏõọ",
    "ôồốổỗộ",
    "ơờớởỡợ",
    "uùúủũụ",
    "ưừứửữự",
    "yỳýỷỹỵ",
];

/// Joins letters and separate accent marks (text from macOS file names, some PDFs) into the
/// single characters that people type, so that an example matches its source.
pub(super) fn compose(s: &str) -> Cow<'_, str> {
    if !s.chars().any(is_combining_mark) {
        return Cow::Borrowed(s);
    }
    let mut out = String::with_capacity(s.len());
    for c in s.chars() {
        if is_combining_mark(c) {
            if let Some(joined) = out.chars().next_back().and_then(|last| join_mark(last, c)) {
                out.pop();
                out.push(joined);
                continue;
            }
        }
        out.push(c);
    }
    Cow::Owned(out)
}

fn join_mark(letter: char, mark: char) -> Option<char> {
    let lower = letter.to_lowercase().next()?;
    let (mut row, mut tone) = TONES
        .iter()
        .enumerate()
        .find_map(|(row, set)| set.chars().position(|c| c == lower).map(|tone| (row, tone)))?;
    match (mark, row) {
        ('\u{0300}', _) => tone = 1,
        ('\u{0301}', _) => tone = 2,
        ('\u{0309}', _) => tone = 3,
        ('\u{0303}', _) => tone = 4,
        ('\u{0323}', _) => tone = 5,
        ('\u{0306}', 0) => row = 1,
        ('\u{0302}', 0) => row = 2,
        ('\u{0302}', 3) => row = 4,
        ('\u{0302}', 6) => row = 7,
        ('\u{031B}', 6) => row = 8,
        ('\u{031B}', 9) => row = 10,
        _ => return None,
    }
    let joined = TONES[row].chars().nth(tone)?;
    if letter.is_uppercase() {
        joined.to_uppercase().next()
    } else {
        Some(joined)
    }
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Class {
    Digit,
    Letter,
    Alnum,
    /// Digits with the separators inside them (`6.4.9`, `1.250,5`).
    Numeric,
    NotSpace,
}

impl Class {
    pub(super) fn has(self, c: char) -> bool {
        match self {
            Self::Digit => c.is_ascii_digit(),
            Self::Letter => c.is_alphabetic(),
            Self::Alnum => c.is_alphanumeric(),
            Self::Numeric => c.is_ascii_digit() || c == '.' || c == ',',
            Self::NotSpace => !c.is_whitespace(),
        }
    }
}

/// The text of one source cell with the splits already computed for it.
#[derive(Default)]
pub(super) struct Cell {
    pub(super) text: String,
    words: OnceCell<Vec<Span>>,
    alnum: OnceCell<Vec<Span>>,
    digits: OnceCell<Vec<Span>>,
    letters: OnceCell<Vec<Span>>,
    dates: [OnceCell<Option<Date>>; 2],
    numbers: [OnceCell<Vec<Number>>; 2],
}

impl Cell {
    pub(super) fn new(text: &str) -> Self {
        Self {
            text: compose(text).into_owned(),
            ..Self::default()
        }
    }

    pub(super) fn runs(&self, class: Class) -> &[Span] {
        let slot = match class {
            Class::Digit => &self.digits,
            Class::Letter => &self.letters,
            Class::Alnum => &self.alnum,
            Class::Numeric | Class::NotSpace => &self.words,
        };
        slot.get_or_init(|| class_runs(&self.text, class))
    }

    pub(super) fn words(&self) -> &[Span] {
        self.runs(Class::NotSpace)
    }

    pub(super) fn date(&self, month_first: bool) -> Option<&Date> {
        self.dates[usize::from(month_first)]
            .get_or_init(|| find_date(&self.text, month_first))
            .as_ref()
    }

    pub(super) fn numbers(&self, comma_decimal: bool) -> &[Number] {
        self.numbers[usize::from(comma_decimal)]
            .get_or_init(|| find_numbers(&self.text, comma_decimal))
    }
}

pub(super) fn class_runs(text: &str, class: Class) -> Vec<Span> {
    let mut runs = Vec::new();
    let mut start = None;
    for (at, c) in text.char_indices() {
        if class.has(c) {
            start.get_or_insert(at);
        } else if let Some(from) = start.take() {
            runs.push((from, at));
        }
    }
    if let Some(from) = start {
        runs.push((from, text.len()));
    }
    runs
}

/// Parts of `text` between `delim`, each without the spaces around it.
pub(super) fn split_on(text: &str, delim: &str) -> Vec<Span> {
    let mut parts = Vec::new();
    let mut from = 0;
    loop {
        let to = text[from..].find(delim).map_or(text.len(), |at| from + at);
        parts.push(trim_span(text, (from, to)));
        if to == text.len() || delim.is_empty() {
            return parts;
        }
        from = to + delim.len();
        if from == text.len() {
            parts.push((from, from));
            return parts;
        }
    }
}

pub(super) fn trim_span(text: &str, (from, to): Span) -> Span {
    let part = &text[from..to];
    let start = from + (part.len() - part.trim_start().len());
    (start, start + part.trim().len())
}

/// Index counted from the start (`0`, `1`, ...) or from the end (`-1`, `-2`, ...).
pub(super) fn at_index(len: usize, index: i8) -> Option<usize> {
    let from = usize::from(index.unsigned_abs());
    if index >= 0 {
        (from < len).then_some(from)
    } else {
        len.checked_sub(from)
    }
}

/// Whether two neighbouring characters belong to one word or one number.
pub(super) fn same_class(a: Option<char>, b: Option<char>) -> bool {
    match (a, b) {
        (Some(a), Some(b)) => {
            (a.is_alphabetic() && b.is_alphabetic()) || (a.is_ascii_digit() && b.is_ascii_digit())
        }
        _ => false,
    }
}

/// Words for the legal form of a company, which come first in Vietnamese and last in English.
const FIRM_FIRST: [&str; 14] = [
    "tong cong ty",
    "cong ty",
    "cty",
    "ctcp",
    "tap doan",
    "doanh nghiep tu nhan",
    "dntn",
    "trach nhiem huu han",
    "tnhh",
    "co phan",
    "cp",
    "mot thanh vien",
    "mtv",
    "hop danh",
];
const FIRM_LAST: [&str; 14] = [
    "incorporated",
    "inc",
    "corporation",
    "corp",
    "company",
    "co",
    "limited",
    "ltd",
    "llc",
    "llp",
    "plc",
    "gmbh",
    "jsc",
    "&",
];

/// Where the name of a company stands in `text`, without its legal form.
pub(super) fn firm_name(text: &str) -> Option<Span> {
    let words = class_runs(text, Class::NotSpace);
    let keys: Vec<String> = words
        .iter()
        .map(|&(from, to)| {
            let word = text[from..to].trim_matches(|c: char| matches!(c, '.' | ','));
            fold_key(word)
        })
        .collect();
    let (mut first, mut end) = (0, words.len());
    // The number of words of a legal form at the start of `keys`.
    let form = |keys: &[String]| {
        FIRM_FIRST.iter().find_map(|form| {
            let len = form.split(' ').count();
            let same = keys.len() > len && form.split(' ').zip(keys).all(|(a, b)| a == b);
            same.then_some(len)
        })
    };
    while let Some(len) = form(&keys[first..end]) {
        first += len;
    }
    while end > first + 1 && FIRM_LAST.contains(&keys[end - 1].as_str()) {
        end -= 1;
    }
    let (from, to) = (words.get(first)?.0, words.get(end.checked_sub(1)?)?.1);
    Some((from, from + text[from..to].trim_end_matches(',').len()))
}

/// Digits of a Vietnamese phone number without `0`, `84` or `+84` in front.
pub(super) fn phone_core(text: &str) -> Option<String> {
    if text.len() > 40 || text.chars().any(char::is_alphabetic) {
        return None;
    }
    let digits: String = text.chars().filter(char::is_ascii_digit).collect();
    let core = digits
        .strip_prefix("0084")
        .or_else(|| digits.strip_prefix("84").filter(|core| core.len() >= 9))
        .or_else(|| digits.strip_prefix('0'))?;
    ((9..=10).contains(&core.len()) && !core.starts_with('0')).then(|| core.to_string())
}

/// How a text is written, with the length of its words and numbers left out: `W (N)` for both
/// `Green Bay (2)` and `Hà Nội (15)`. `X` is a word with letters and digits in it, and `C` one in
/// capitals, like a code.
pub(super) fn form(text: &str) -> String {
    let text = text.trim();
    let mut form: Vec<char> = Vec::new();
    let mut end = 0;
    let marks = |text: &str| -> Vec<char> {
        text.chars()
            .map(|c| if c.is_whitespace() { ' ' } else { c })
            .collect()
    };
    for (from, to) in class_runs(text, Class::Alnum) {
        let run = &text[from..to];
        let digits = run.bytes().filter(u8::is_ascii_digit).count();
        let mark = match digits {
            0 => 'W',
            n if n == run.len() => 'N',
            _ if run.chars().any(char::is_lowercase) => 'X',
            _ => 'C',
        };
        let between = &text[end..from];
        end = to;
        // `1.500` and `1.500.000`.
        let grouped = mark == 'N'
            && form.last() == Some(&'N')
            && matches!(between, "." | ",")
            && run.len() == 3;
        // `An` and `Văn An`.
        let same_words = mark == 'W' && form.last() == Some(&'W') && between == " ";
        if grouped || same_words {
            continue;
        }
        form.extend(marks(between));
        form.push(mark);
        // `a-b` and `a-b-c`.
        if let [.., 'W', a, 'W', b, 'W'] = form[..] {
            if a == b {
                form.truncate(form.len() - 2);
            }
        }
    }
    form.extend(marks(&text[end..]));
    form.into_iter().collect()
}

/// Whether a text of the form `b` can stand among texts of the form `a`. The next code after `39V`
/// and `AI7` can be `VDB` or `264`.
pub(super) fn same_form(a: &str, b: &str) -> bool {
    a.chars().count() == b.chars().count()
        && a.chars()
            .zip(b.chars())
            .all(|(a, b)| a == b || a == 'C' && matches!(b, 'W' | 'N'))
}

/// Kind of value a text is, for noticing outputs that are not like the examples.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Shape {
    Email,
    Date,
    /// With its length and the number of groups its digits are written in.
    Phone(usize, usize),
    Number(usize),
    Other,
}

impl Shape {
    pub(super) fn of(text: &str) -> Self {
        if text.contains('@') && !text.contains(' ') {
            Self::Email
        } else if find_date(text, false)
            .or_else(|| find_date(text, true))
            .is_some()
        {
            Self::Date
        } else if let Some(core) = phone_core(text) {
            Self::Phone(core.len(), class_runs(text, Class::Digit).len())
        } else if text.bytes().any(|b| b.is_ascii_digit()) && !text.chars().any(char::is_alphabetic)
        {
            // In one of the two conventions a well written number is a single one.
            let counts = [false, true].map(|comma| find_numbers(text, comma).len());
            Self::Number(counts.into_iter().filter(|n| *n > 0).min().unwrap_or(0))
        } else {
            Self::Other
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn separate_accent_marks_are_joined() {
        assert_eq!(
            compose("Nguye\u{0302}\u{0303}n Va\u{0306}n Du\u{0303}ng"),
            "Nguyễn Văn Dũng"
        );
        assert_eq!(
            compose("Va\u{0323}\u{0302}n U\u{031B}\u{0301}ng"),
            "Vận Ứng"
        );
        assert_eq!(compose("Đặng"), "Đặng");
        assert_eq!(fold_accents("Đặng Thị Ứng"), "Dang Thi Ung");
    }

    #[test]
    fn legal_forms_are_left_out() {
        for (text, name) in [
            ("Công ty TNHH MTV Thép Miền Nam", "Thép Miền Nam"),
            ("CÔNG TY CỔ PHẦN SỮA VIỆT NAM", "SỮA VIỆT NAM"),
            ("Tổng công ty Điện lực", "Điện lực"),
            ("Acme Trading Co., Ltd.", "Acme Trading"),
            ("Microsoft", "Microsoft"),
            ("Công ty", "Công ty"),
        ] {
            let (from, to) = firm_name(text).unwrap();
            assert_eq!(&text[from..to], name);
        }
    }

    #[test]
    fn form_leaves_out_lengths() {
        for (a, b) in [
            ("Nguyễn Văn An", "Lê Bình"),
            ("Green Bay (2)", "Hà Nội (15)"),
            ("850.000 đ", "1.500.000 đ"),
            ("giay-the-thao", "ao-thun"),
        ] {
            assert_eq!(form(a), form(b));
        }
        for (a, b) in [
            ("6/28/2137", "15.3.1902"),
            ("18", "5.2"),
            ("531gm", "g"),
            ("525-949-2246", "014-2967"),
        ] {
            assert_ne!(form(a), form(b));
        }
    }

    #[test]
    fn splits_keep_empty_parts() {
        let parts = |s: &str, d: &str| -> Vec<String> {
            split_on(s, d)
                .iter()
                .map(|&(a, b)| s[a..b].to_string())
                .collect()
        };
        assert_eq!(parts("a, b,,", ","), ["a", "b", "", ""]);
        assert_eq!(parts("SP - x", " - "), ["SP", "x"]);
        assert_eq!(parts("", ","), [""]);
    }
}
