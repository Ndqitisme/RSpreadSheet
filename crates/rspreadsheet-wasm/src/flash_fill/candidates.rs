//! Every piece of a source cell that could be a piece of the examples' outputs.
//!
//! The outputs drive the search, as in FlashFill++: a piece is kept only when its value, in some
//! letter case, is part of every active example's output. The rows still to fill decide between
//! pieces that agree on the examples, as in BlinkFill: one that finds nothing in them costs more.

use rspreadsheet_model::CompactSort;
use std::collections::hash_map::DefaultHasher;
use std::collections::HashMap;
use std::hash::{Hash, Hasher};

use super::linear;
use super::moment::shifts_between;
use super::program::{Atom, Base, Kind, Left, Right, Split, Take, Thing};
use super::text::{class_runs, fold_key, key_chars, same_class, Cell, Class, LOOKS, LOOK_FOLD};
use super::value::{find_numbers, Date, DatePart, Number, Rounding};
use super::{Effort, Hints, MAX_OUTPUT_BYTES};

/// All looks: the value of a piece without letters.
const ANY_LOOK: u16 = (1 << LOOKS) - 1;
const MAX_PARTS: usize = 24;
const MAX_BEHAVIOURS: usize = 9;
const MAX_SLICED_CHARS: usize = 1_000;
const JOINS: [&str; 7] = ["", "-", "_", ".", " ", "/", ", "];
const BRACKETS: [(char, char); 7] = [
    ('(', ')'),
    ('[', ']'),
    ('<', '>'),
    ('{', '}'),
    ('"', '"'),
    ('\'', '\''),
    ('“', '”'),
];

/// A piece, and its value in every active example.
pub(super) struct Edge {
    pub(super) atom: Atom,
    pub(super) values: Vec<String>,
    /// Looks that give `values`, one bit each.
    pub(super) looks: u16,
    pub(super) cost: u32,
}

struct Found {
    behaviour: u64,
    edge: Edge,
}

struct Collector<'a> {
    rows: &'a [&'a [Cell]],
    outs: &'a [&'a str],
    out_keys: Vec<String>,
    samples: &'a [Vec<Cell>],
    effort: &'a Effort,
    found: HashMap<Vec<String>, Vec<Found>>,
}

pub(super) fn collect(
    rows: &[&[Cell]],
    outs: &[&str],
    samples: &[Vec<Cell>],
    hints: Hints<'_>,
) -> Vec<Edge> {
    let mut c = Collector {
        rows,
        outs,
        out_keys: outs.iter().map(|out| fold_key(out)).collect(),
        samples,
        effort: hints.effort,
        found: HashMap::new(),
    };
    let chunks = Chunks::of(outs[0]);
    for (col, cell) in rows[0].iter().enumerate() {
        if rows.iter().all(|row| !row[col].text.trim().is_empty()) {
            c.collect_column(col, cell, &chunks, hints);
        }
    }
    let mut edges: Vec<Edge> = Vec::new();
    for mut group in c.found.into_values() {
        group.compact_sort_by_key(|f| (f.edge.cost, f.behaviour));
        group.truncate(MAX_BEHAVIOURS);
        edges.extend(group.into_iter().map(|f| f.edge));
    }
    // A fixed order, so that equal costs give the same program every time.
    edges.compact_sort_by(|a, b| {
        (a.cost, a.atom.col, &a.values)
            .cmp(&(b.cost, b.atom.col, &b.values))
            .then_with(|| a.looks.cmp(&b.looks))
    });
    edges
}

/// Pieces of the first example's output that may come from one place of a source.
struct Chunks {
    /// Runs of digits, of letters, and of both.
    runs: Vec<Vec<char>>,
    /// Longer pieces, from the start of a word to the end of another.
    spans: Vec<Vec<char>>,
    digit_lengths: Vec<usize>,
}

impl Chunks {
    fn of(out: &str) -> Self {
        let mut runs: Vec<Vec<char>> = Vec::new();
        let mut spans: Vec<Vec<char>> = Vec::new();
        let add = |list: &mut Vec<Vec<char>>, piece: &str| {
            let key = key_chars(piece);
            if !key.is_empty() && list.len() < 48 && !list.contains(&key) {
                list.push(key);
            }
        };
        for class in [Class::Alnum, Class::Digit, Class::Letter] {
            for (from, to) in class_runs(out, class) {
                add(&mut runs, &out[from..to]);
            }
        }
        add(&mut spans, out);
        let words = class_runs(out, Class::Alnum);
        for (i, &(from, _)) in words.iter().enumerate() {
            for &(_, to) in words.iter().skip(i).take(12).rev() {
                add(&mut spans, &out[from..to]);
            }
        }
        for (from, to) in class_runs(out, Class::NotSpace) {
            add(&mut spans, &out[from..to]);
        }
        let digit_lengths = class_runs(out, Class::Digit)
            .iter()
            .map(|(from, to)| to - from)
            .collect();
        Self {
            runs,
            spans,
            digit_lengths,
        }
    }
}

/// Cost of all of a base, and of the base when only some of its characters are taken.
#[derive(Clone, Copy)]
struct Cost(u32, u32);

fn index_cost(index: i8) -> u32 {
    match index {
        0 | -1 => 0,
        i if i > 0 => (2 + 2 * u32::from(i.unsigned_abs())).min(20),
        i => (1 + 2 * u32::from(i.unsigned_abs())).min(20),
    }
}

/// Every index of a list, counted from both ends.
fn indexes(len: usize) -> impl Iterator<Item = i8> {
    let shown = len.min(MAX_PARTS) as i8;
    (0..shown).chain((1..=shown).map(|i| -i))
}

fn occurrences(text: &[char], piece: &[char]) -> Vec<usize> {
    if piece.is_empty() || piece.len() > text.len() {
        return Vec::new();
    }
    (0..=text.len() - piece.len())
        .filter(|&at| text[at..].starts_with(piece))
        .take(3)
        .collect()
}

impl Collector<'_> {
    fn add(&mut self, col: usize, kind: Kind, cost: u32) {
        if !self.effort.spend(1) {
            return;
        }
        let has_zero = matches!(kind, Kind::Date { part, .. } if part.has_zero());
        let mut raws = Vec::with_capacity(self.rows.len());
        for (row, key) in self.rows.iter().zip(&self.out_keys) {
            match kind.raw(&row[col]) {
                Some(raw)
                    if !raw.is_empty()
                        && raw.len() <= 2 * MAX_OUTPUT_BYTES
                        && (has_zero || key.contains(&fold_key(&raw))) =>
                {
                    raws.push(raw);
                }
                _ => return,
            }
        }
        let looks = if has_zero {
            2
        } else if raws.iter().any(|raw| raw.chars().any(char::is_alphabetic)) {
            LOOKS
        } else {
            1
        };
        let mut groups: Vec<(Vec<String>, u16)> = Vec::new();
        for look in 0..looks {
            let values: Vec<String> = raws.iter().map(|raw| kind.dressed(raw, look)).collect();
            if values
                .iter()
                .zip(self.outs)
                .any(|(v, out)| !out.contains(v.as_str()))
            {
                continue;
            }
            match groups.iter_mut().find(|(seen, _)| *seen == values) {
                Some((_, mask)) => *mask |= 1 << look,
                None => groups.push((values, 1 << look)),
            }
        }
        if groups.is_empty() {
            return;
        }

        self.effort.spend(self.samples.len() as u32);
        let mut hasher = DefaultHasher::new();
        let (mut missing, mut blank) = (0, 0);
        for row in self.samples {
            let raw = kind.raw(&row[col]).filter(|raw| !raw.is_empty());
            if raw.is_none() {
                if row[col].text.trim().is_empty() {
                    blank += 1;
                } else {
                    missing += 1;
                }
            }
            raw.hash(&mut hasher);
        }
        let behaviour = hasher.finish();
        let total = self.samples.len().max(1) as u32;
        let lost = 2 * missing + blank;
        let cost = cost
            + (col as u32).min(4)
            + 6 * lost / total
            + if missing > 0 && missing + blank == total {
                25
            } else {
                0
            };

        for (values, looks) in groups {
            let looks = if raws_are_plain(&values) && !has_zero {
                ANY_LOOK
            } else {
                looks
            };
            let edge = Edge {
                cost: cost + look_cost(looks, has_zero),
                atom: Atom {
                    col,
                    kind: kind.clone(),
                    look: 0,
                },
                values: values.clone(),
                looks,
            };
            let slot = self.found.entry(values).or_default();
            match slot
                .iter_mut()
                .find(|f| f.behaviour == behaviour && f.edge.looks == looks)
            {
                Some(same) if same.edge.cost <= edge.cost => {}
                Some(same) => same.edge = edge,
                None => slot.push(Found { behaviour, edge }),
            }
        }
    }

    fn text(&mut self, col: usize, base: &Base, take: Take, cost: u32) {
        self.add(col, Kind::Text(base.clone(), take), cost);
    }

    fn collect_column(&mut self, col: usize, cell: &Cell, chunks: &Chunks, hints: Hints<'_>) {
        let text = cell.text.as_str();
        // Pieces of these can be cut further by position.
        let mut cuttable: Vec<(Base, Cost)> = Vec::new();
        let digits = cell.runs(Class::Digit);
        let all_digits = matches!(digits, [(0, end)] if *end == text.len());

        // Counting characters suits codes; in a text with spaces it cuts through words.
        let is_code =
            !text.contains(' ') || digits.len() > 1 && cell.runs(Class::Letter).is_empty();
        cuttable.push((Base::Whole, Cost(8, if is_code { 9 } else { 15 })));
        self.text(col, &Base::Clean, Take::All, 9);
        if !digits.is_empty() {
            cuttable.push((Base::LocalPhone, Cost(9, 5)));
            cuttable.push((Base::Phone, Cost(9, 5)));
            cuttable.push((Base::Digits, Cost(14, if all_digits { 7 } else { 14 })));
        }
        for class in [Class::Digit, Class::Letter] {
            for index in indexes(cell.runs(class).len()) {
                let cost = 13 + 4 * u32::from(class == Class::Letter) + index_cost(index);
                cuttable.push((Base::Run(class, index), Cost(cost, cost)));
            }
        }

        let mut splits = vec![(Split::Space, 10), (Split::Alnum, 15)];
        let mut marks: Vec<char> = Vec::new();
        for c in text.chars() {
            let splits_here = !c.is_alphanumeric() && (!c.is_whitespace() || c == '\n');
            if splits_here && marks.len() < 12 && !marks.contains(&c) {
                marks.push(c);
            }
        }
        // Separators of lists, paths and addresses say more about a cell than the spaces in it.
        splits.extend(marks.iter().map(|c| {
            let strong = matches!(c, ',' | ';' | '|' | '\n' | '@' | '/' | '\\');
            (Split::On(c.to_string()), if strong { 9 } else { 11 })
        }));
        for mark in [" - ", " – ", "--"] {
            if text.contains(mark) {
                splits.push((Split::On(mark.to_string()), 9));
            }
        }
        for (split, cost) in splits {
            self.collect_split(col, cell, &split, cost, &mut cuttable);
        }

        for (open, close) in BRACKETS {
            if text.contains(open) {
                self.text(col, &Base::Between(open, close), Take::All, 11);
            }
        }
        for thing in [Thing::Email, Thing::Url, Thing::Date, Thing::Number] {
            self.text(col, &Base::Find(thing), Take::All, 12);
        }

        for (from, to) in [(0, -1), (0, -2), (1, -1), (1, -2)] {
            for join in ["", ".", "-", " ", ". "] {
                for ending in [false, true] {
                    if ending && join.trim().is_empty() {
                        continue;
                    }
                    let cost = 13
                        + 2 * u32::from((from, to) != (0, -1))
                        + u32::from(!join.is_empty())
                        + u32::from(ending);
                    let kind = |firm| Kind::Initials {
                        from,
                        to,
                        join,
                        ending,
                        firm,
                    };
                    self.add(col, kind(false), cost);
                    if (from, to) == (0, -1) {
                        self.add(col, kind(true), cost + 2);
                    }
                }
            }
        }

        self.text(col, &Base::Firm, Take::All, 15);
        if cell.runs(Class::Alnum).len() > 1 {
            self.add(col, Kind::Camel(false), 14);
            self.add(col, Kind::Camel(true), 14);
        }

        self.collect_dates(col, cell, hints);
        self.collect_numbers(col, cell, chunks, hints);

        let text_key = key_chars(text);
        for (base, cost) in cuttable {
            self.collect_cuts(col, cell, &base, cost, chunks);
        }
        if text_key.len() <= MAX_SLICED_CHARS {
            self.collect_slices(col, cell, &text_key, chunks);
        }
    }

    fn collect_split(
        &mut self,
        col: usize,
        cell: &Cell,
        split: &Split,
        cost: u32,
        cuttable: &mut Vec<(Base, Cost)>,
    ) {
        let count = split.parts(cell).len();
        // `code - the rest` and `label: the rest` name the first part only; in lists and paths
        // the last part is what counts. After a full stop comes a file extension.
        let (rest_first, stem_first) = match split {
            Split::On(mark) => (
                matches!(mark.as_str(), " - " | " – " | ":" | "="),
                mark == ".",
            ),
            _ => (false, false),
        };
        if count < 2 {
            return;
        }
        for index in indexes(count) {
            let cost = cost
                + index_cost(index)
                // The only part in the middle is also "everything between the first and the last".
                + 3 * u32::from(count == 3 && matches!(index, 1 | -2) && *split == Split::Space)
                + 2 * u32::from(rest_first && index == -1)
                + 2 * u32::from(stem_first && index == 0);
            cuttable.push((Base::Field(split.clone(), index), Cost(cost, cost)));
        }
        let last = -1;
        let mut ranges = vec![(0, last, 1u32), (0, -2, 1), (1, last, 1), (1, -2, 2)];
        if count > 3 {
            ranges.extend([
                (0, 1, 5),
                (-2, last, 10),
                (2, last, 6),
                (0, -3, 6),
                (0, 2, 7),
                (-3, last, 11),
                (1, 2, 8),
            ]);
        }
        for (from, to, extra) in ranges {
            let whole = (from, to) == (0, last);
            if !whole {
                let extra = if rest_first && from == 1 { 0 } else { extra };
                let base = Base::Fields(split.clone(), from, to, None);
                self.text(col, &base, Take::All, cost + extra);
            }
            for join in JOINS {
                let base = Base::Fields(split.clone(), from, to, Some(join.to_string()));
                self.text(
                    col,
                    &base,
                    Take::All,
                    cost + extra + if whole { 2 } else { 5 },
                );
            }
        }
    }

    fn collect_dates(&mut self, col: usize, cell: &Cell, hints: Hints<'_>) {
        for month_first in [hints.month_first, !hints.month_first] {
            if cell.date(month_first).is_none() {
                continue;
            }
            for part in DatePart::ALL {
                let cost = match part {
                    DatePart::Day | DatePart::Month | DatePart::Year => 7,
                    DatePart::Quarter => 9,
                    // Small numbers that are easily something else.
                    DatePart::WeekOfMonth | DatePart::DayOfYear | DatePart::Week => 14,
                    _ => 8,
                };
                let cost = cost + 3 * u32::from(month_first != hints.month_first);
                let kind = Kind::Date {
                    month_first,
                    part,
                    shift: None,
                };
                self.add(col, kind, cost);
            }
            let sources: Option<Vec<&Date>> = self
                .rows
                .iter()
                .map(|row| row[col].date(month_first))
                .collect();
            let Some(sources) = sources else {
                continue;
            };
            for shift in shifts_between(&sources, self.outs, hints.month_first) {
                for part in DatePart::ALL {
                    let kind = Kind::Date {
                        month_first,
                        part,
                        shift: Some(shift),
                    };
                    let cost = 9
                        + u32::from(shift.cost) / 3
                        + 3 * u32::from(month_first != hints.month_first);
                    self.add(col, kind, cost);
                }
            }
        }
    }

    /// The first number of the cell, multiplied or added to.
    fn collect_calculations(&mut self, col: usize, comma_decimal: bool, hints: Hints<'_>) {
        let sources: Option<Vec<&Number>> = self
            .rows
            .iter()
            .map(|row| linear::operand(&row[col], comma_decimal))
            .collect();
        let Some(sources) = sources else {
            return;
        };
        for out_comma in [hints.comma_decimal, !hints.comma_decimal] {
            let written: Vec<Vec<Number>> = self
                .outs
                .iter()
                .map(|out| find_numbers(out, out_comma))
                .collect();
            let count = written.iter().map(Vec::len).min().unwrap_or(0).min(3);
            for at in 0..count {
                let pairs: Vec<(&Number, &Number)> = sources
                    .iter()
                    .copied()
                    .zip(written.iter().map(|numbers| &numbers[at]))
                    .collect();
                for (map, cost) in linear::between(&pairs, out_comma) {
                    let unusual = u32::from(comma_decimal != hints.comma_decimal)
                        + u32::from(out_comma != hints.comma_decimal);
                    let kind = Kind::Linear { comma_decimal, map };
                    self.add(col, kind, cost + unusual);
                }
            }
        }
    }

    fn collect_numbers(&mut self, col: usize, cell: &Cell, chunks: &Chunks, hints: Hints<'_>) {
        let runs = cell.runs(Class::Digit);
        let ends = |len: usize| indexes(len).filter(|i| matches!(i, -1..=1));
        for index in ends(runs.len()) {
            self.add(col, Kind::Padded(index, 1), 15 + index_cost(index));
            for &width in &chunks.digit_lengths {
                if (2..=20).contains(&width) {
                    let kind = Kind::Padded(index, width as u8);
                    self.add(col, kind, 15 + index_cost(index));
                }
            }
        }
        // One example cannot tell a multiple from a coincidence.
        let steps = self.outs.len() > 1;
        for comma_decimal in [hints.comma_decimal, !hints.comma_decimal] {
            self.collect_calculations(col, comma_decimal, hints);
            let numbers = cell.numbers(comma_decimal);
            for index in ends(numbers.len()) {
                let at = super::text::at_index(numbers.len(), index).unwrap_or(0);
                for out_comma in [hints.comma_decimal, !hints.comma_decimal] {
                    for written in find_numbers(self.outs[0], out_comma) {
                        if steps && !self.effort.spend(100) {
                            return;
                        }
                        for format in written.formats_from(&numbers[at], out_comma, steps) {
                            let cost = match format.step {
                                Some((mantissa, _, rounding)) => {
                                    26 + 2 * u32::from(rounding != Rounding::Nearest)
                                        + 2 * u32::from(format.offset != 0)
                                        + 2 * u32::from(!matches!(mantissa, 1 | 5))
                                }
                                None => {
                                    14 + 2 * u32::from(format.decimals.is_some())
                                        + 4 * u32::from(format.min_int > 0)
                                        + u32::from(format.trim_zeros)
                                }
                            };
                            let kind = Kind::Number {
                                index,
                                comma_decimal,
                                format,
                            };
                            let unusual = u32::from(comma_decimal != hints.comma_decimal);
                            self.add(col, kind, cost + index_cost(index) + unusual);
                        }
                    }
                }
            }
        }
    }

    /// The first or last characters of `base`, or a fixed place inside it.
    fn collect_cuts(
        &mut self,
        col: usize,
        cell: &Cell,
        base: &Base,
        Cost(whole, cost): Cost,
        chunks: &Chunks,
    ) {
        self.text(col, base, Take::All, whole);
        let Some(value) = Kind::Text(base.clone(), Take::All).raw(cell) else {
            return;
        };
        let key = key_chars(&value);
        let far = matches!(base, Base::Field(_, i) | Base::Run(_, i) if !(-2..=1).contains(i));
        if key.len() < 2 || key.len() > MAX_SLICED_CHARS || far {
            return;
        }
        // A number of characters is a rule for codes, not for text that has separators.
        let is_unit = key.iter().all(|c| c.is_alphanumeric());
        let cost = cost + 3 * u32::from(!is_unit);
        for n in 1..=4u16.min(key.len() as u16 - 1) {
            self.text(col, base, Take::First(n), cost + 9);
            self.text(
                col,
                base,
                Take::Last(n),
                cost + if n == 1 { 15 } else { 10 },
            );
        }
        for chunk in &chunks.runs {
            if chunk.len() >= key.len() {
                continue;
            }
            // Nobody means "the first seven letters".
            let cost = cost + 4 * u32::from(chunk.len() > 4 && !chunk[0].is_ascii_digit());
            for at in occurrences(&key, chunk) {
                let (from, len) = (at as u16, chunk.len() as u16);
                let after = key.len() as u16 - from - len;
                if from == 0 {
                    self.text(col, base, Take::First(len), cost + 9);
                    // `1500000` written `1500k`.
                    let zeros = after.is_multiple_of(3)
                        && key[usize::from(len)..].iter().all(|c| *c == '0');
                    let cost = cost + if zeros { 6 } else { 13 };
                    self.text(col, base, Take::DropLast(after), cost);
                } else if after == 0 {
                    self.text(col, base, Take::Last(len), cost + 9);
                    self.text(col, base, Take::From(from), cost + 9);
                } else {
                    self.text(
                        col,
                        base,
                        Take::Mid(from, len),
                        cost + if len == 1 { 17 } else { 11 },
                    );
                }
            }
        }
    }

    /// Pieces between two landmarks: a separator, a word, or a change of character class.
    fn collect_slices(&mut self, col: usize, cell: &Cell, key: &[char], chunks: &Chunks) {
        let text = cell.text.as_str();
        let bytes: Vec<usize> = text
            .char_indices()
            .map(|(at, _)| at)
            .chain(std::iter::once(text.len()))
            .collect();
        for chunk in chunks.spans.iter().chain(&chunks.runs) {
            for at in occurrences(key, chunk) {
                let (from, to) = (bytes[at], bytes[at + chunk.len()]);
                let lefts = lefts_of(cell, from);
                let rights = rights_of(text, from, to);
                for (left, left_cost) in &lefts {
                    for (right, right_cost) in &rights {
                        let base = Base::Slice(left.clone(), right.clone());
                        self.text(col, &base, Take::All, 16 + left_cost + right_cost);
                    }
                }
            }
        }
    }
}

fn raws_are_plain(values: &[String]) -> bool {
    values.iter().all(|v| !v.chars().any(char::is_alphabetic))
}

fn look_cost(looks: u16, has_zero: bool) -> u32 {
    if has_zero || looks & 1 != 0 {
        return 0;
    }
    let keeps_accents = looks & ((1 << LOOK_FOLD) - 1) != 0;
    let keeps_case = looks & (1 << LOOK_FOLD) != 0;
    match (keeps_accents, keeps_case) {
        (true, _) => 4,
        (false, true) => 5,
        (false, false) => 8,
    }
}

fn lefts_of(cell: &Cell, from: usize) -> Vec<(Left, u32)> {
    let text = cell.text.as_str();
    let before = &text[..from];
    let mut out = Vec::new();
    if same_class(before.chars().next_back(), text[from..].chars().next()) {
        return out;
    }
    if before.trim().is_empty() {
        out.push((Left::Start, 0));
    } else {
        let mut after = |mark: &str, cost: u32| {
            let nth = before.matches(mark).count().saturating_sub(1).min(20);
            out.push((
                Left::After(mark.to_string(), nth as u8),
                cost + 2 * nth as u32,
            ));
        };
        let gap = before
            .trim_end_matches(|c: char| !c.is_alphanumeric())
            .len();
        if let Some(c) = before.trim_end().chars().next_back() {
            if !c.is_alphanumeric() {
                after(c.encode_utf8(&mut [0; 4]), 1);
            } else if before.ends_with(' ') {
                after(" ", 3);
            }
        }
        if from - gap > 1 {
            after(before[gap..].trim_start(), 1);
        }
        let word = before[..gap].trim_end_matches(char::is_alphanumeric).len();
        if gap > 0 && from - word <= 32 {
            after(&before[word..], 3);
        }
        if word > 0 && from <= 48 {
            after(before, 5);
        }
    }
    for class in [Class::Digit, Class::Letter] {
        if let Some(nth) = cell.runs(class).iter().position(|run| run.0 == from) {
            if nth < 8 {
                out.push((Left::Run(class, nth as u8), 3 + 2 * nth as u32));
            }
        }
    }
    out
}

fn rights_of(text: &str, from: usize, to: usize) -> Vec<(Right, u32)> {
    let (piece, after) = (&text[from..to], &text[to..]);
    let mut out = Vec::new();
    if same_class(piece.chars().next_back(), after.chars().next()) {
        return out;
    }
    if after.trim().is_empty() {
        out.push((Right::End, 0));
    }
    let next = after.chars().next();
    for class in [
        Class::Digit,
        Class::Letter,
        Class::Alnum,
        Class::Numeric,
        Class::NotSpace,
    ] {
        if piece.chars().all(|c| class.has(c)) && next.is_none_or(|c| !class.has(c)) {
            out.push((Right::While(class), 2));
        }
    }
    let Some(next) = next else {
        return out;
    };
    if !next.is_alphanumeric() {
        let mark = next.to_string();
        out.push((Right::Before(mark.clone()), 3));
        out.push((Right::Until(mark), 2));
    }
    if let Some(c) = after.trim_start().chars().next().filter(|_| next == ' ') {
        if !c.is_alphanumeric() {
            out.push((Right::Before(c.to_string()), 3));
            out.push((Right::Until(c.to_string()), 1));
        }
    }
    let word = after.len()
        - after
            .trim_start_matches(|c: char| !c.is_alphanumeric())
            .trim_start_matches(char::is_alphanumeric)
            .len();
    if (2..=32).contains(&word) {
        out.push((Right::Until(after[..word].to_string()), 4));
    }
    let gap = after.len()
        - after
            .trim_start_matches(|c: char| !c.is_alphanumeric())
            .len();
    if gap > 1 && gap < after.len() {
        out.push((Right::Until(after[..gap].to_string()), 2));
    }
    if after.len() <= 48 {
        out.push((Right::Before(after.to_string()), 4));
    }
    out
}
