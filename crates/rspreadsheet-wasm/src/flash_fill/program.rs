//! The programs Flash Fill can learn and how they run on a row.

use std::borrow::Cow;

use super::linear::{operand, Linear};
use super::moment::Shift;
use super::text::{at_index, dress, firm_name, phone_core, split_on, trim_span, Cell, Class, Span};
use super::value::{DatePart, NumberFormat};

/// Ways to cut a cell into numbered parts.
#[derive(Clone, PartialEq, Eq, Debug)]
pub(super) enum Split {
    /// Words between spaces.
    Space,
    /// Runs of letters and digits, whatever stands between them.
    Alnum,
    On(String),
}

impl Split {
    pub(super) fn parts<'c>(&self, cell: &'c Cell) -> Cow<'c, [Span]> {
        match self {
            Self::Space => Cow::Borrowed(cell.words()),
            Self::Alnum => Cow::Borrowed(cell.runs(Class::Alnum)),
            Self::On(delim) => {
                let parts = split_on(&cell.text, delim);
                // Without the separator there are no parts to number.
                Cow::Owned(if parts.len() > 1 { parts } else { Vec::new() })
            }
        }
    }
}

#[derive(Clone, PartialEq, Eq, Debug)]
pub(super) enum Left {
    Start,
    /// Just after the n-th occurrence of a text.
    After(String, u8),
    /// Where the n-th run of a class starts.
    Run(Class, u8),
}

impl Left {
    /// Where a piece that starts at an opening bracket has to end at the latest.
    fn closing_bracket(&self) -> Option<char> {
        match self {
            Self::After(mark, _) => match mark.chars().next_back()? {
                '(' => Some(')'),
                '[' => Some(']'),
                '{' => Some('}'),
                '<' => Some('>'),
                _ => None,
            },
            _ => None,
        }
    }
}

#[derive(Clone, PartialEq, Eq, Debug)]
pub(super) enum Right {
    End,
    /// As long as the characters are of one class.
    While(Class),
    /// Up to the next occurrence of a text, or to the end when there is none.
    Until(String),
    /// Up to the last occurrence of a text, which must be there.
    Before(String),
}

/// Something recognisable wherever it stands in the cell.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Thing {
    Email,
    Url,
    Date,
    Number,
}

#[derive(Clone, PartialEq, Eq, Debug)]
pub(super) enum Base {
    Whole,
    /// The cell without outer spaces, and with single spaces inside.
    Clean,
    Field(Split, i8),
    /// Parts `from..=to`, as written or joined with another text.
    Fields(Split, i8, i8, Option<String>),
    Run(Class, i8),
    /// Every digit of the cell.
    Digits,
    /// Digits of a Vietnamese phone number without `0`, `84` or `+84` in front.
    Phone,
    /// The same with `0` in front.
    LocalPhone,
    Between(char, char),
    Find(Thing),
    /// A company name without its legal form.
    Firm,
    Slice(Left, Right),
}

/// The characters kept from what a [`Base`] selects.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Take {
    All,
    First(u16),
    Last(u16),
    From(u16),
    Mid(u16, u16),
    DropLast(u16),
}

#[derive(Clone, PartialEq, Eq, Debug)]
pub(super) enum Kind {
    Text(Base, Take),
    /// First letters of the words `from..=to`.
    Initials {
        from: i8,
        to: i8,
        join: &'static str,
        ending: bool,
        /// Leaves out the words for the legal form of a company.
        firm: bool,
    },
    /// The words in one, each with a capital: `activeRecord`, or `ActiveRecord` when set.
    Camel(bool),
    Date {
        month_first: bool,
        part: DatePart,
        /// How the moment is moved, before the part is taken.
        shift: Option<Shift>,
    },
    /// A run of digits written with at least this many digits.
    Padded(i8, u8),
    Number {
        index: i8,
        comma_decimal: bool,
        format: NumberFormat,
    },
    /// The first number of the cell, calculated with.
    Linear {
        comma_decimal: bool,
        map: Linear,
    },
}

/// One piece of the output computed from one source column.
#[derive(Clone, PartialEq, Eq, Debug)]
pub(super) struct Atom {
    pub(super) col: usize,
    pub(super) kind: Kind,
    /// For text, an index for [`dress`]; for a date part, `1` drops the leading zero.
    pub(super) look: u8,
}

impl Atom {
    pub(super) fn eval(&self, row: &[Cell]) -> Option<String> {
        let raw = self.kind.raw(row.get(self.col)?)?;
        let out = self.kind.dressed(&raw, self.look);
        (!out.is_empty()).then_some(out)
    }
}

impl Base {
    fn select<'c>(&self, cell: &'c Cell) -> Option<Cow<'c, str>> {
        let text = cell.text.as_str();
        let slice = |(from, to): Span| Some(Cow::Borrowed(&text[from..to]));
        match self {
            Self::Whole => slice((0, text.len())),
            Self::Clean => {
                let words = cell.words();
                let (first, last) = (words.first()?, words.last()?);
                let tidy = words.windows(2).all(|w| text[w[0].1..w[1].0] == *" ");
                if tidy {
                    return slice((first.0, last.1));
                }
                Some(Cow::Owned(join(text, words, " ")))
            }
            Self::Field(split, index) => {
                let parts = split.parts(cell);
                slice(*parts.get(at_index(parts.len(), *index)?)?)
            }
            Self::Fields(split, from, to, joined) => {
                let parts = split.parts(cell);
                let (from, to) = (at_index(parts.len(), *from)?, at_index(parts.len(), *to)?);
                let picked = parts.get(from..=to)?;
                match joined {
                    None => slice((picked.first()?.0, picked.last()?.1)),
                    Some(with) => Some(Cow::Owned(join(text, picked, with))),
                }
            }
            Self::Run(class, index) => {
                let runs = cell.runs(*class);
                slice(*runs.get(at_index(runs.len(), *index)?)?)
            }
            Self::Digits => {
                if let [only] = cell.runs(Class::Digit) {
                    return slice(*only);
                }
                Some(Cow::Owned(
                    text.chars().filter(char::is_ascii_digit).collect(),
                ))
            }
            Self::Phone => phone_core(text).map(Cow::Owned),
            Self::LocalPhone => phone_core(text).map(|core| Cow::Owned(format!("0{core}"))),
            Self::Between(open, close) => {
                let from = text.find(*open)? + open.len_utf8();
                let to = from + text[from..].find(*close)?;
                slice(trim_span(text, (from, to)))
            }
            Self::Find(thing) => slice(thing.find(cell)?),
            Self::Firm => slice(firm_name(text)?),
            Self::Slice(left, right) => {
                let from = match left {
                    Left::Start => 0,
                    Left::After(mark, nth) => {
                        let (at, found) =
                            text.match_indices(mark.as_str()).nth(usize::from(*nth))?;
                        at + found.len()
                    }
                    Left::Run(class, nth) => cell.runs(*class).get(usize::from(*nth))?.0,
                };
                let rest = &text[from..];
                let len = match right {
                    Right::End => rest.len(),
                    Right::While(class) => {
                        let len = rest.find(|c| !class.has(c)).unwrap_or(rest.len());
                        match class {
                            // A full stop or comma after a number ends the sentence.
                            Class::Numeric => rest[..len].trim_end_matches(['.', ',']).len(),
                            _ => len,
                        }
                    }
                    Right::Until(mark) => rest
                        .find(mark.as_str())
                        .or_else(|| rest.find(left.closing_bracket()?))
                        .unwrap_or(rest.len()),
                    Right::Before(mark) => rest.rfind(mark.as_str())?,
                };
                slice(trim_span(text, (from, from + len)))
            }
        }
    }
}

fn join(text: &str, parts: &[Span], with: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for &(from, to) in parts.iter().filter(|(from, to)| from < to) {
        if !out.is_empty() {
            out.push_str(with);
        }
        out.push_str(&text[from..to]);
    }
    out
}

impl Thing {
    fn find(self, cell: &Cell) -> Option<Span> {
        let text = cell.text.as_str();
        let word = |test: &dyn Fn(&str) -> bool| {
            cell.words().iter().find_map(|&(from, to)| {
                let word = &text[from..to];
                let edge = |c: char| !c.is_alphanumeric() && c != '/';
                let start = from + word.len() - word.trim_start_matches(edge).len();
                let end = start + text[start..to].trim_end_matches(edge).len();
                test(&text[start..end]).then_some((start, end))
            })
        };
        match self {
            Self::Email => word(&|w| {
                w.split_once('@')
                    .is_some_and(|(user, host)| !user.is_empty() && host.contains('.'))
            }),
            Self::Url => word(&|w| w.contains("://") || w.starts_with("www.")),
            Self::Date => cell
                .date(false)
                .or_else(|| cell.date(true))
                .map(|d| d.span)
                .filter(|(from, to)| from < to),
            Self::Number => cell.numbers(false).first().map(|n| n.span),
        }
    }
}

impl Take {
    pub(super) fn apply(self, s: &str) -> Option<&str> {
        // Byte offset of the n-th character; the end of the text counts as one.
        let at = |n: usize| {
            if s.is_ascii() {
                return (n <= s.len()).then_some(n);
            }
            s.char_indices()
                .map(|(at, _)| at)
                .chain(std::iter::once(s.len()))
                .nth(n)
        };
        let from_end = |n: usize| {
            let count = if s.is_ascii() {
                s.len()
            } else {
                s.chars().count()
            };
            count.checked_sub(n).and_then(at)
        };
        match self {
            Self::All => Some(s),
            Self::First(n) => Some(&s[..at(usize::from(n))?]),
            Self::Last(n) => Some(&s[from_end(usize::from(n))?..]),
            Self::From(n) => Some(&s[at(usize::from(n))?..]),
            Self::Mid(from, len) => {
                Some(&s[at(usize::from(from))?..at(usize::from(from) + usize::from(len))?])
            }
            Self::DropLast(n) => Some(&s[..from_end(usize::from(n))?]),
        }
    }
}

impl Kind {
    /// The piece before letter case and accents are changed.
    pub(super) fn raw<'c>(&self, cell: &'c Cell) -> Option<Cow<'c, str>> {
        match self {
            Self::Text(base, take) => match (base.select(cell)?, take) {
                (whole, Take::All) => Some(whole),
                (Cow::Borrowed(s), take) => take.apply(s).map(Cow::Borrowed),
                (Cow::Owned(s), take) => take.apply(&s).map(|s| Cow::Owned(s.to_string())),
            },
            Self::Initials {
                from,
                to,
                join,
                ending,
                firm,
            } => {
                let mut words = cell.words();
                if *firm {
                    let (start, end) = firm_name(&cell.text)?;
                    let first = words.iter().position(|w| w.0 >= start)?;
                    let last = words.iter().rposition(|w| w.0 < end)?;
                    words = words.get(first..=last)?;
                }
                let picked =
                    words.get(at_index(words.len(), *from)?..=at_index(words.len(), *to)?)?;
                let mut out = String::new();
                for &(a, b) in picked {
                    let Some(first) = cell.text[a..b].chars().find(|c| c.is_alphanumeric()) else {
                        continue;
                    };
                    if !out.is_empty() {
                        out.push_str(join);
                    }
                    out.push(first);
                }
                if *ending {
                    out.push_str(join.trim_end());
                }
                Some(Cow::Owned(out))
            }
            Self::Camel(pascal) => {
                let mut out = String::with_capacity(cell.text.len());
                for &(from, to) in cell.runs(Class::Alnum) {
                    let lower = out.is_empty() && !pascal;
                    let word = &cell.text[from..to];
                    // `userID` keeps the capitals that it has.
                    let mixed = cell.text.chars().any(char::is_lowercase);
                    out.push_str(&match word.chars().next() {
                        _ if lower => word.to_lowercase(),
                        Some(first) => {
                            let rest = &word[first.len_utf8()..];
                            let rest = if mixed {
                                rest.to_string()
                            } else {
                                rest.to_lowercase()
                            };
                            first.to_uppercase().collect::<String>() + &rest
                        }
                        None => String::new(),
                    });
                }
                Some(Cow::Owned(out))
            }
            Self::Date {
                month_first,
                part,
                shift,
            } => {
                let date = cell.date(*month_first)?;
                match shift {
                    None => date.part(*part),
                    Some(shift) => shift.apply(date)?.part(*part),
                }
                .map(Cow::Owned)
            }
            Self::Linear { comma_decimal, map } => operand(cell, *comma_decimal)
                .and_then(|n| map.write(n))
                .map(Cow::Owned),
            Self::Padded(index, width) => {
                let runs = cell.runs(Class::Digit);
                let (from, to) = *runs.get(at_index(runs.len(), *index)?)?;
                let digits = cell.text[from..to].trim_start_matches('0');
                let digits = if digits.is_empty() { "0" } else { digits };
                Some(Cow::Owned(format!(
                    "{digits:0>width$}",
                    width = usize::from(*width)
                )))
            }
            Self::Number {
                index,
                comma_decimal,
                format,
            } => {
                let numbers = cell.numbers(*comma_decimal);
                numbers
                    .get(at_index(numbers.len(), *index)?)?
                    .write(format)
                    .map(Cow::Owned)
            }
        }
    }

    /// Whether the piece is a number out of something longer, like `45` out of `45/7`.
    pub(super) fn cuts_number(&self, cell: &Cell) -> bool {
        if !matches!(self, Self::Text(..) | Self::Padded(..)) {
            return false;
        }
        let Some(piece) = self.raw(cell) else {
            return false;
        };
        if !piece.bytes().all(|b| b.is_ascii_digit()) {
            return false;
        }
        let mut glued = false;
        for &(from, to) in cell.words() {
            let word = cell.text[from..to].trim_matches(|c: char| !c.is_alphanumeric());
            if word == piece {
                return false;
            }
            glued |= word.match_indices(&*piece).any(|(at, _)| {
                let joins = |c: char| c.is_alphanumeric() || c == '/';
                word[..at].ends_with(joins) || word[at + piece.len()..].starts_with(joins)
            });
        }
        glued
    }

    pub(super) fn dressed(&self, raw: &str, look: u8) -> String {
        match self {
            Self::Date { part, .. } if part.has_zero() => {
                if look == 1 {
                    raw.strip_prefix('0').unwrap_or(raw).to_string()
                } else {
                    raw.to_string()
                }
            }
            Self::Camel(_) => raw.to_string(),
            _ => dress(raw, look),
        }
    }
}

#[derive(Clone, PartialEq, Eq, Debug)]
pub(super) enum Part {
    Text(String),
    Atom(Atom),
}

/// A question about a row that chooses between two programs.
#[derive(Clone, PartialEq, Eq, Debug)]
pub(super) enum Guard {
    Blank(usize),
    Contains(usize, String),
    StartsWithDigit(usize),
    Words(usize, usize),
    /// How many times a character stands in the cell.
    Count(usize, char, usize),
}

impl Guard {
    pub(super) fn test(&self, row: &[Cell]) -> bool {
        let cell = |col: &usize| row.get(*col);
        match self {
            Self::Blank(col) => cell(col).is_none_or(|c| c.text.trim().is_empty()),
            Self::Contains(col, mark) => cell(col).is_some_and(|c| c.text.contains(mark.as_str())),
            Self::StartsWithDigit(col) => cell(col).is_some_and(|c| {
                c.text
                    .trim_start()
                    .starts_with(|c: char| c.is_ascii_digit())
            }),
            Self::Words(col, n) => cell(col).is_some_and(|c| c.words().len() == *n),
            Self::Count(col, mark, n) => {
                cell(col).is_some_and(|c| c.text.matches(*mark).count() == *n)
            }
        }
    }

    const fn col(&self) -> usize {
        match *self {
            Self::Blank(col)
            | Self::Contains(col, _)
            | Self::StartsWithDigit(col)
            | Self::Words(col, _)
            | Self::Count(col, _, _) => col,
        }
    }
}

#[derive(Clone, PartialEq, Eq, Debug)]
pub(super) enum Program {
    Join(Vec<Part>),
    If(Guard, Box<Program>, Box<Program>),
    /// One side of a condition that a single example shows.
    Weak(Box<Program>),
    /// One program per value of a column; other values give nothing.
    Match(usize, Vec<(String, Program)>),
}

impl Program {
    /// The output for a row, or `None` when the row does not have what the program needs.
    pub(super) fn run(&self, row: &[Cell]) -> Option<String> {
        match self {
            Self::Join(parts) => {
                let mut out = String::new();
                for part in parts {
                    match part {
                        Part::Text(text) => out.push_str(text),
                        Part::Atom(atom) => out.push_str(&atom.eval(row)?),
                    }
                }
                Some(out)
            }
            Self::If(guard, yes, no) => if guard.test(row) { yes } else { no }.run(row),
            Self::Weak(program) => program.run(row),
            Self::Match(col, arms) => {
                let key = row.get(*col)?.text.trim();
                arms.iter().find(|(value, _)| value == key)?.1.run(row)
            }
        }
    }

    /// Whether the row takes a side that a single example shows.
    pub(super) fn is_weak(&self, row: &[Cell]) -> bool {
        match self {
            Self::If(guard, yes, no) => if guard.test(row) { yes } else { no }.is_weak(row),
            Self::Weak(_) => true,
            Self::Join(_) | Self::Match(..) => false,
        }
    }

    /// Whether a piece is cut out of a longer word or number.
    pub(super) fn cuts_number(&self, row: &[Cell]) -> bool {
        match self {
            Self::Join(parts) => parts.iter().any(|part| match part {
                Part::Atom(atom) => row.get(atom.col).is_some_and(|c| atom.kind.cuts_number(c)),
                Part::Text(_) => false,
            }),
            Self::If(guard, yes, no) => if guard.test(row) { yes } else { no }.cuts_number(row),
            Self::Weak(program) => program.cuts_number(row),
            Self::Match(..) => false,
        }
    }

    pub(super) fn columns(&self, out: &mut Vec<usize>) {
        let mut add = |col: usize| {
            if !out.contains(&col) {
                out.push(col);
            }
        };
        match self {
            Self::Join(parts) => {
                for part in parts {
                    if let Part::Atom(atom) = part {
                        add(atom.col);
                    }
                }
            }
            Self::Weak(program) => program.columns(out),
            Self::If(guard, yes, no) => {
                add(guard.col());
                yes.columns(out);
                no.columns(out);
            }
            Self::Match(col, arms) => {
                add(*col);
                for (_, arm) in arms {
                    arm.columns(out);
                }
            }
        }
    }

    /// Whether a number is calculated or a moment moved.
    pub(super) fn calculates(&self) -> bool {
        let Self::Join(parts) = self else {
            return false;
        };
        parts.iter().any(|part| match part {
            Part::Atom(atom) => match &atom.kind {
                Kind::Linear { .. } => true,
                Kind::Number { format, .. } => format.step.is_some(),
                Kind::Date { shift, .. } => shift.is_some(),
                _ => false,
            },
            Part::Text(_) => false,
        })
    }

    /// Identifier of the kind of pattern, named for people by `localizeFlashFillPattern`.
    pub(super) fn label(&self) -> &'static str {
        let parts = match self {
            Self::Join(parts) => parts,
            Self::If(..) | Self::Weak(_) | Self::Match(..) => return "conditional",
        };
        let mut atoms = parts.iter().filter_map(|part| match part {
            Part::Atom(atom) => Some(atom),
            Part::Text(_) => None,
        });
        let Some(first) = atoms.next() else {
            return "";
        };
        if matches!(first.kind, Kind::Date { .. })
            && atoms.clone().all(|a| matches!(a.kind, Kind::Date { .. }))
        {
            return "date-reformat";
        }
        if parts.len() > 1 {
            return "combine";
        }
        match &first.kind {
            Kind::Initials { .. } => "initials",
            Kind::Date { .. } => "date-reformat",
            Kind::Padded(..) | Kind::Number { .. } | Kind::Linear { .. } => "number-format",
            Kind::Camel(_) => "case",
            Kind::Text(_, Take::First(1)) => "initials",
            Kind::Text(base, take) if *take == Take::All => match base {
                Base::Whole | Base::Clean if first.look > 0 => "case",
                Base::Whole => "copy",
                Base::Clean => "trim",
                Base::Field(Split::On(at), 0) if at == "@" => "email-user",
                Base::Field(Split::On(at), _) if at == "@" => "email-domain",
                Base::Field(..) | Base::Fields(..) => "split",
                Base::Run(Class::Letter, _) => "letters",
                Base::Run(..) | Base::Digits | Base::Phone | Base::LocalPhone => "digits",
                Base::Between(..) => "between",
                Base::Find(_) | Base::Firm | Base::Slice(..) => "extract",
            },
            Kind::Text(Base::Run(Class::Digit, _) | Base::Digits, _) => "digits",
            Kind::Text(..) => "extract",
        }
    }
}
