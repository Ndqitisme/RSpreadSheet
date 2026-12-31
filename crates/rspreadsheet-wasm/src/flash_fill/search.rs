//! Joins pieces and fixed text into the cheapest programs that write every example.

use rspreadsheet_model::CompactSort;
use std::cmp::Reverse;
use std::collections::{BinaryHeap, HashMap};

use super::candidates::{collect, Edge};
use super::linear::operand;
use super::moment::Shift;
use super::program::{Atom, Base, Kind, Part, Program};
use super::text::{same_class, Cell, Shape, LOOKS, LOOK_FOLD};
use super::value::{is_date_name, DatePart, NumberFormat, Rounding};
use super::{Example, Hints, Learned, MAX_OUTPUT_BYTES};

/// Examples followed at once; the others only have to agree with the result.
const MAX_ACTIVE: usize = 5;
/// Ways kept to reach the same place in the outputs.
const WAYS: u8 = 6;
const MAX_PROGRAMS: usize = 48;
const MAX_NODES: usize = 40_000;
/// Programs this close in cost to the best one are real alternatives.
pub(super) const RIVAL_COST: u32 = 4;
const MAX_RIVALS: usize = 3;

/// Learns one program without conditions from all `examples`.
pub(super) fn learn_join(
    examples: &[&Example],
    samples: &[Vec<Cell>],
    hints: Hints<'_>,
) -> Option<Learned> {
    let first = examples.first()?;
    if examples
        .iter()
        .any(|e| e.out.is_empty() || e.out.len() > MAX_OUTPUT_BYTES)
    {
        return None;
    }
    let mut active = vec![*first];
    if let Some(other) = examples.iter().rev().find(|e| e.out != first.out) {
        active.push(other);
    }
    loop {
        if hints.effort.is_spent() {
            return None;
        }
        let rows: Vec<&[Cell]> = active.iter().map(|e| e.row.as_slice()).collect();
        let outs: Vec<&str> = active.iter().map(|e| e.out.as_str()).collect();
        let edges = collect(&rows, &outs, samples, hints);
        let programs = cheapest_programs(&outs, &edges, |parts| {
            finish(parts, examples, samples, hints)
        });
        let wrong = |program: &Program| {
            examples
                .iter()
                .find(|e| program.run(&e.row).as_deref() != Some(e.out.as_str()))
        };
        let counterexample = wrong(&programs.first()?.0);
        let right: Vec<(Program, u32)> = programs
            .into_iter()
            .filter(|(program, _)| wrong(program).is_none())
            .collect();
        if !right.is_empty() {
            return rank(right, examples, samples);
        }
        if active.len() == MAX_ACTIVE {
            return None;
        }
        active.push(counterexample?);
    }
}

#[derive(Clone, Copy)]
enum Step {
    Start,
    Char(char),
    Edge(usize),
}

struct Node {
    at: [u16; MAX_ACTIVE],
    tail: Tail,
    parent: usize,
    step: Step,
}

/// What stands just before a place in the output.
#[derive(Clone, Copy, PartialEq, Eq, Hash)]
enum Tail {
    Gap,
    FixedWord,
    /// A piece of the source, with its length up to 4.
    Piece(u8),
}

/// Cost of a short piece touching a fixed word: `an` inside `company` is a coincidence.
const fn touch_cost(len: u8) -> u32 {
    match len {
        0 | 1 => 30,
        2 => 18,
        3 => 8,
        _ => 3,
    }
}

/// Shortest paths over places in all the outputs at once, so that every path is a program that
/// writes all of them. The cheapest come first.
fn cheapest_programs(
    outs: &[&str],
    edges: &[Edge],
    mut finish: impl FnMut(&[PathPart<'_>]) -> Option<(Program, u32)>,
) -> Vec<(Program, u32)> {
    let mut by_char: HashMap<char, Vec<usize>> = HashMap::new();
    for (i, edge) in edges.iter().enumerate() {
        if let Some(c) = edge.values[0].chars().next() {
            by_char.entry(c).or_default().push(i);
        }
    }
    // Text shared by several different outputs is likely to be fixed.
    let percent = match outs.len() {
        1 => 100,
        2 => 75,
        _ => 55,
    };
    let mut nodes = vec![Node {
        at: [0; MAX_ACTIVE],
        tail: Tail::Gap,
        parent: 0,
        step: Step::Start,
    }];
    let mut heap = BinaryHeap::from([Reverse((0u32, 0usize))]);
    let mut visits: HashMap<([u16; MAX_ACTIVE], Tail), u8> = HashMap::new();
    let mut found: Vec<(Program, u32)> = Vec::new();

    while let Some(Reverse((cost, id))) = heap.pop() {
        let (at, tail) = (nodes[id].at, nodes[id].tail);
        let done = outs
            .iter()
            .zip(at)
            .all(|(out, at)| usize::from(at) == out.len());
        if done {
            let path = path_to(&nodes, id, edges);
            if !path.iter().any(|part| matches!(part, PathPart::Edge(_))) {
                // Writing the same text everywhere explains the examples better.
                break;
            }
            if let Some((program, extra)) = finish(&path) {
                if !found.iter().any(|(seen, _)| *seen == program) {
                    found.push((program, cost + extra));
                }
            }
            if found.len() >= MAX_PROGRAMS {
                break;
            }
            continue;
        }
        let visit = visits.entry((at, tail)).or_insert(0);
        if *visit >= WAYS {
            continue;
        }
        *visit += 1;
        if nodes.len() >= MAX_NODES {
            break;
        }
        let rest = |i: usize| &outs[i][usize::from(at[i])..];
        let before = |i: usize| outs[i][..usize::from(at[i])].chars().next_back();
        let Some(next) = rest(0).chars().next() else {
            continue;
        };
        let mut push = |step: Step, tail: Tail, len: &dyn Fn(usize) -> usize, cost: u32| {
            let mut to = at;
            for (i, place) in to.iter_mut().enumerate().take(outs.len()) {
                *place += len(i) as u16;
            }
            nodes.push(Node {
                at: to,
                tail,
                parent: id,
                step,
            });
            heap.push(Reverse((cost, nodes.len() - 1)));
        };

        if let Some(candidates) = by_char.get(&next) {
            for &e in candidates {
                let edge = &edges[e];
                if !(0..outs.len()).all(|i| rest(i).starts_with(edge.values[i].as_str())) {
                    continue;
                }
                let len = edge
                    .values
                    .iter()
                    .map(|v| v.chars().take(4).count())
                    .min()
                    .unwrap_or(0) as u8;
                let touch = match tail {
                    _ if !same_class(before(0), Some(next)) => 0,
                    Tail::FixedWord => touch_cost(len),
                    // `JSmith`: an initial and a name.
                    Tail::Piece(1)
                        if next.is_uppercase() && before(0).is_some_and(char::is_uppercase) =>
                    {
                        6
                    }
                    Tail::Piece(before) => touch_cost(len.min(before)) / 2 + 2,
                    Tail::Gap => 0,
                };
                push(
                    Step::Edge(e),
                    Tail::Piece(len),
                    &|i| edge.values[i].len(),
                    cost + edge.cost + touch,
                );
            }
        }
        if (1..outs.len()).all(|i| rest(i).starts_with(next)) {
            let (tail, price) = if next.is_alphanumeric() {
                let start = match tail {
                    Tail::FixedWord if same_class(before(0), Some(next)) => 0,
                    Tail::FixedWord => 12,
                    Tail::Piece(len) if same_class(before(0), Some(next)) => 26 + touch_cost(len),
                    _ => 26,
                };
                (Tail::FixedWord, (start + 8) * percent / 100)
            } else {
                (Tail::Gap, if tail == Tail::Gap { 2 } else { 5 })
            };
            push(Step::Char(next), tail, &|_| next.len_utf8(), cost + price);
        }
    }
    found
}

enum PathPart<'e> {
    Text(String),
    Edge(&'e Edge),
}

fn path_to<'e>(nodes: &[Node], mut id: usize, edges: &'e [Edge]) -> Vec<PathPart<'e>> {
    let mut steps = Vec::new();
    while id != 0 {
        steps.push(nodes[id].step);
        id = nodes[id].parent;
    }
    let mut path: Vec<PathPart<'e>> = Vec::new();
    for step in steps.into_iter().rev() {
        match (step, path.last_mut()) {
            (Step::Char(c), Some(PathPart::Text(text))) => text.push(c),
            (Step::Char(c), _) => path.push(PathPart::Text(c.to_string())),
            (Step::Edge(e), _) => path.push(PathPart::Edge(&edges[e])),
            (Step::Start, _) => {}
        }
    }
    path
}

const fn is_day_or_month(part: DatePart) -> bool {
    matches!(part, DatePart::Day | DatePart::Month)
}

/// Cost of combinations of pieces that people do not mean.
fn mixing_cost(atoms: &[&Atom], hints: Hints<'_>) -> u32 {
    let mut cost = 0;
    for (i, atom) in atoms.iter().enumerate() {
        cost += 6 * u32::from(atoms[..i].contains(atom));
    }
    let calculates = |a: &Atom| match &a.kind {
        Kind::Linear { .. } => true,
        Kind::Number { format, .. } => format.step.is_some(),
        _ => false,
    };
    let is_date: fn(&Atom) -> bool = |a| matches!(a.kind, Kind::Date { .. });
    if atoms.iter().any(|a| calculates(a)) && atoms.iter().any(|a| is_date(a)) {
        cost += 20;
    }
    // A phone number or a date is cut as what it is or as plain text, not both ways.
    let mixes = |is_kind: fn(&Atom) -> bool| {
        atoms
            .iter()
            .filter(|a| is_kind(a))
            .any(|a| atoms.iter().any(|b| b.col == a.col && !is_kind(b)))
    };
    let is_phone = |a: &Atom| matches!(a.kind, Kind::Text(Base::Phone | Base::LocalPhone, _));
    cost += 20 * u32::from(mixes(is_phone));
    cost += 8 * u32::from(mixes(is_date));
    // Text beside a time that moves would keep yesterday's date.
    let moves = |a: &Atom| matches!(a.kind, Kind::Date { shift: Some(_), .. });
    cost += 16 * u32::from(mixes(moves) && atoms.iter().any(|a| !is_date(a)));
    // Between columns that hold the same text, the order on the sheet is the likely one.
    let position = |atom: &Atom| hints.positions.get(atom.col);
    cost + u32::from(atoms.windows(2).any(|w| position(w[0]) > position(w[1])))
}

/// Cost of orders and clocks in which nobody writes a date.
fn date_order_cost(order: &[DatePart], hints: Hints<'_>) -> u32 {
    use DatePart::{AmPm, Day, Hour, Hour12, Month, Year};
    let mut cost = 0;
    // `01/01/2026` does not show which number is the day.
    let unusual = if hints.month_first {
        [Day, Month]
    } else {
        [Month, Day]
    };
    cost += 3 * u32::from(order.starts_with(&unusual));
    cost += 25 * u32::from(order.starts_with(&[Year, Day]));
    let wrong_hour = if order.contains(&AmPm) { Hour } else { Hour12 };
    cost + 20 * u32::from(order.contains(&wrong_hour))
}

/// Chooses the look of every piece of text: what the piece itself needs, or else what the other
/// pieces of the program need.
fn word_look(edges: &[&Edge], examples: &[&Example]) -> impl Fn(u16) -> u8 {
    const LOWER: u8 = 2;
    let has = |looks: u16, look: u8| looks & (1 << look) != 0;
    let words = || {
        edges
            .iter()
            .filter(|e| !matches!(e.atom.kind, Kind::Date { part, .. } if part.has_zero()))
    };
    // Letter case that some piece cannot do without: `an` beside `NGUYEN`.
    let needed_case = words()
        .filter(|e| !has(e.looks, 0) && !has(e.looks, LOOK_FOLD))
        .find_map(|e| (1..LOOK_FOLD).find(|c| has(e.looks, *c) || has(e.looks, c + LOOK_FOLD)));
    // `annv` and `an@fpt.com` are written without accents even when no accent was lost in them.
    let is_id = |out: &str| {
        out.is_ascii() && !out.contains(|c: char| c.is_whitespace() || c.is_uppercase())
    };
    let folds = needed_case == Some(LOWER)
        && (edges.len() > 1 || examples[0].out.contains('@'))
        && examples.iter().all(|e| is_id(&e.out))
        || words().any(|e| !(0..LOOK_FOLD).any(|look| has(e.looks, look)));
    let accents = if folds {
        [LOOK_FOLD, 0]
    } else {
        [0, LOOK_FOLD]
    };
    move |looks| {
        needed_case
            .into_iter()
            .chain(0..LOOK_FOLD)
            .flat_map(|case| accents.map(|fold| fold + case))
            .find(|look| *look < LOOKS && looks & (1 << look) != 0)
            .unwrap_or(0)
    }
}

/// Settles what single pieces left open (letter case, accents, leading zeros) by what the other
/// pieces of the same program need, and prices combinations that people do not write.
fn finish(
    path: &[PathPart<'_>],
    examples: &[&Example],
    samples: &[Vec<Cell>],
    hints: Hints<'_>,
) -> Option<(Program, u32)> {
    /// Looks of a date part whose value is the same with and without the leading zero.
    const OPEN: u16 = 3;

    let edges: Vec<&Edge> = path
        .iter()
        .filter_map(|part| match part {
            PathPart::Edge(edge) => Some(*edge),
            PathPart::Text(_) => None,
        })
        .collect();
    let atoms: Vec<&Atom> = edges.iter().map(|e| &e.atom).collect();
    let dates: Vec<(DatePart, bool, u16)> = edges
        .iter()
        .filter_map(|e| match e.atom.kind {
            Kind::Date {
                month_first, part, ..
            } => Some((part, month_first, e.looks)),
            _ => None,
        })
        .collect();
    let order: Vec<DatePart> = dates.iter().map(|d| d.0).collect();
    let mut extra = mixing_cost(&atoms, hints) + date_order_cost(&order, hints);
    if dates.windows(2).any(|w| w[0].1 != w[1].1) {
        extra += 40;
    }

    let year_first = matches!(order.first(), Some(DatePart::Year | DatePart::ShortYear));
    // `January 5, 2026` is not written with a zero.
    let month_name_first = order
        .windows(2)
        .any(|w| matches!(w, [DatePart::MonthLong, DatePart::Day]));
    let source_drops_zero = || {
        let source = atoms.iter().find_map(|atom| match atom.kind {
            Kind::Date { month_first, .. } => Some((atom.col, month_first)),
            _ => None,
        });
        let rows = || examples.iter().map(|e| &e.row).chain(samples);
        source.is_some_and(|(col, month_first)| {
            rows().any(|row| {
                row[col]
                    .date(month_first)
                    .is_some_and(|d| d.is_written_without_zeros(&row[col].text))
            })
        })
    };
    let drops_zero = |group: fn(DatePart) -> bool, default: bool| {
        dates
            .iter()
            .find(|(part, _, looks)| part.has_zero() && group(*part) && *looks != OPEN)
            .map_or(default, |(_, _, looks)| *looks == 2)
    };
    let is_hour = |part: DatePart| matches!(part, DatePart::Hour | DatePart::Hour12);
    // `7:00:20` rounded is `7:00`, but a time beside a date is written in full.
    let source_hours_drop_zero = || {
        let short = |text: &str| {
            let mut chars = text.trim_start().chars();
            chars.next().is_some_and(|c| c.is_ascii_digit()) && chars.next() == Some(':')
        };
        let rows = || examples.iter().map(|e| &e.row).chain(samples);
        let col = edges.first().map_or(0, |e| e.atom.col);
        let has_half = |text: &str| text.trim_end().ends_with(char::is_alphabetic);
        !order.iter().any(|part| is_day_or_month(*part))
            && rows().any(|row| short(&row[col].text) && !has_half(&row[col].text))
    };
    let hours = drops_zero(is_hour, source_hours_drop_zero());
    let days = drops_zero(
        is_day_or_month,
        month_name_first || !year_first && source_drops_zero(),
    );
    let date_look = |part: DatePart, looks: u16| match looks {
        OPEN => u8::from(is_day_or_month(part) && days || is_hour(part) && hours),
        _ => u8::from(looks == 2),
    };

    let word_look = word_look(&edges, examples);
    let mut parts: Vec<Part> = path
        .iter()
        .map(|part| match part {
            PathPart::Text(text) => Part::Text(text.clone()),
            PathPart::Edge(edge) => Part::Atom(Atom {
                look: match edge.atom.kind {
                    Kind::Date { part, .. } if part.has_zero() => date_look(part, edge.looks),
                    _ => word_look(edge.looks),
                },
                ..edge.atom.clone()
            }),
        })
        .collect();
    extra += 25 * settle_steps(&mut parts, examples) + grid_cost(&parts);
    let program = Program::Join(parts);
    if finishes_a_number(&program, &examples[0].row) {
        return None;
    }
    if proof(&program, examples) == Some(0) {
        return None;
    }
    has_evidence(&program, examples).then_some((program, extra))
}

/// Cost of ranges whose two ends are not cut from the same steps.
fn grid_cost(parts: &[Part]) -> u32 {
    let mut shifts: Vec<Shift> = Vec::new();
    for part in parts {
        if let Part::Atom(Atom {
            kind: Kind::Date {
                shift: Some(shift), ..
            },
            ..
        }) = part
        {
            if !shifts.contains(shift) {
                shifts.push(*shift);
            }
        }
    }
    let dearest = shifts.iter().map(|shift| u32::from(shift.cost)).max();
    let mut cost = dearest.unwrap_or(0) * 2 / 3 + 4 * (shifts.len() as u32).saturating_sub(1);
    let mut hours: Vec<Option<Shift>> = Vec::new();
    let mut steps: Vec<NumberFormat> = Vec::new();
    for part in parts {
        match part {
            Part::Atom(Atom {
                kind:
                    Kind::Date {
                        part: DatePart::Hour | DatePart::Hour12,
                        shift,
                        ..
                    },
                ..
            }) => hours.push(*shift),
            Part::Atom(Atom {
                kind: Kind::Number { format, .. },
                ..
            }) if format.step.is_some() => steps.push(*format),
            _ => {}
        }
    }
    // An hour alone is the start of that hour.
    let grid = |shift: Option<Shift>| match shift {
        Some(Shift {
            step: Some(step), ..
        }) => step,
        _ => (60, 0, Rounding::Down),
    };
    if hours.iter().flatten().any(|s| s.step.is_some()) {
        let apart = |w: &[Option<Shift>]| grid(w[0]) != grid(w[1]);
        cost += 20 * u32::from(hours.windows(2).any(apart));
    }
    // A number lies between the ends of its range.
    let is_range = steps.windows(2).any(|w| w[0].offset != w[1].offset);
    let holds = |f: &NumberFormat| matches!(f.step, Some((_, _, Rounding::Down)));
    cost += 25 * u32::from(is_range && !steps.iter().all(holds));
    cost += 20 * u32::from(steps.windows(2).any(|w| w[0].step != w[1].step));
    cost
}

/// Pieces that belong together, such as an hour with its minutes or the two ends of a range, have
/// to be rounded and moved the same way. Gives the number of groups for which none of the ways
/// found writes the examples.
fn settle_steps(parts: &mut [Part], examples: &[&Example]) -> u32 {
    let mut groups: Vec<Vec<usize>> = Vec::new();
    let mut kinds: Vec<u8> = Vec::new();
    let mut numbers: Vec<usize> = Vec::new();
    for (at, part) in parts.iter().enumerate() {
        let Part::Atom(atom) = part else {
            continue;
        };
        match &atom.kind {
            Kind::Date { part, .. } => {
                let kind = match part {
                    DatePart::Hour | DatePart::Hour12 => 0,
                    DatePart::Minute => 1,
                    DatePart::AmPm => 2,
                    DatePart::Day => 3,
                    DatePart::Month | DatePart::MonthShort | DatePart::MonthLong => 4,
                    DatePart::Year | DatePart::ShortYear => 5,
                    other => 6 + *other as u8,
                };
                // The same part again starts the next moment.
                if groups.is_empty() || kinds.contains(&kind) {
                    groups.push(Vec::new());
                    kinds.clear();
                }
                kinds.push(kind);
                if let Some(group) = groups.last_mut() {
                    group.push(at);
                }
            }
            Kind::Number { format, .. } if format.step.is_some() => numbers.push(at),
            _ => {}
        }
    }
    groups.push(numbers);
    let mut unsettled = 0;
    for group in groups {
        let atoms: Vec<Atom> = group
            .iter()
            .filter_map(|&at| match &parts[at] {
                Part::Atom(atom) => Some(atom.clone()),
                Part::Text(_) => None,
            })
            .collect();
        let as_one = |lead: &Atom| -> Vec<Atom> {
            let mut all = atoms.clone();
            for atom in &mut all {
                match (&mut atom.kind, &lead.kind) {
                    (Kind::Date { shift, .. }, Kind::Date { shift: lead, .. }) => *shift = *lead,
                    (Kind::Number { format, .. }, Kind::Number { format: lead, .. })
                        if format.offset == 0
                            || lead
                                .width()
                                .is_some_and(|w| (w - 1..=w).contains(&format.offset)) =>
                    {
                        format.step = lead.step;
                    }
                    _ => {}
                }
            }
            all
        };
        if atoms.iter().all(|atom| as_one(atom)[0] == atoms[0]) {
            continue;
        }
        let same = |new: &[Atom]| {
            let agrees = |(a, b): (&Atom, &Atom)| {
                a == b || examples.iter().all(|e| a.eval(&e.row) == b.eval(&e.row))
            };
            new.iter().zip(&atoms).all(agrees)
        };
        let is_moved = |a: &&Atom| !matches!(a.kind, Kind::Date { shift: None, .. });
        match atoms
            .iter()
            .filter(is_moved)
            .map(as_one)
            .find(|new| same(new))
        {
            Some(new) => {
                for (at, atom) in group.into_iter().zip(new) {
                    parts[at] = Part::Atom(atom);
                }
            }
            None => unsettled += 1,
        }
    }
    unsettled
}

/// How sure the examples make a calculation: the digits that they show beyond those that any two
/// numbers would agree on. `None` without a calculation.
fn proof(program: &Program, examples: &[&Example]) -> Option<usize> {
    let Program::Join(parts) = program else {
        return None;
    };
    let of = |atom: &Atom| {
        let Kind::Linear { comma_decimal, map } = &atom.kind else {
            return None;
        };
        if map.is_scale() {
            return Some(9);
        }
        let mut seen: Vec<String> = examples.iter().filter_map(|e| atom.eval(&e.row)).collect();
        seen.compact_sort();
        seen.dedup();
        let mut digits: Vec<usize> = seen
            .iter()
            .map(|text| {
                let digits: String = text.chars().filter(char::is_ascii_digit).collect();
                digits.trim_matches('0').len()
            })
            .collect();
        digits.compact_sort();
        digits.truncate(digits.len().saturating_sub(map.unknowns()));
        let digits: usize = digits.iter().sum();
        let is_exact = examples
            .iter()
            .all(|e| operand(&e.row[atom.col], *comma_decimal).is_some_and(|n| map.is_exact(n)));
        // Rounded results agree by chance much more often.
        Some(if is_exact || digits > 2 { digits } else { 0 })
    };
    let atoms = parts.iter().filter_map(|part| match part {
        Part::Atom(atom) => of(atom),
        Part::Text(_) => None,
    });
    atoms.min()
}

/// `169` from `163` is not `16` and a fixed `9`: it is a calculation that we do not know. Fixed
/// zeros are allowed, as in `25` thousand written `25000`.
fn finishes_a_number(program: &Program, row: &[Cell]) -> bool {
    let Program::Join(parts) = program else {
        return false;
    };
    let digit = |c: Option<char>| c.is_some_and(|c| c.is_ascii_digit());
    let calculated = |a: &Atom| match &a.kind {
        Kind::Linear { .. } => true,
        Kind::Number { format, .. } => format.step.is_some(),
        _ => false,
    };
    parts.windows(2).any(|pair| match pair {
        [Part::Text(text), Part::Atom(atom)] => digit(text.chars().next_back()) && calculated(atom),
        [Part::Atom(atom), Part::Text(text)] => {
            let fixed = text.trim_end_matches(|c: char| !c.is_ascii_digit());
            let fixed = &fixed[..fixed
                .find(|c: char| !c.is_ascii_digit())
                .unwrap_or(fixed.len())];
            fixed.bytes().any(|b| b != b'0')
                && atom.eval(row).is_some_and(|v| digit(v.chars().next_back()))
        }
        _ => false,
    })
}

/// Signs that the only example (or several with one output) hides what was meant:
/// - a number, a month or a day of the week written the same way everywhere, when the source has
///   numbers too: it may be one of those, changed in a way that we do not know;
/// - the same piece of the source twice: two different ones may just have the same value here.
fn is_guess(program: &Program, examples: &[&Example]) -> bool {
    let Program::Join(parts) = program else {
        return false;
    };
    if examples.iter().any(|e| e.out != examples[0].out) {
        return false;
    }
    let has_digit = |s: &str| s.bytes().any(|b| b.is_ascii_digit());
    // `0` and `84` in front of a phone number are fixed.
    let is_prefix = |at: usize, text: &str| {
        at == 0 && ["0", "84", "+"].iter().any(|start| text.starts_with(start))
    };
    let has_date_name = |text: &str| text.split(|c: char| !c.is_alphabetic()).any(is_date_name);
    let from_digits = parts.iter().any(|p| match p {
        Part::Atom(atom) => has_digit(&examples[0].row[atom.col].text),
        Part::Text(_) => false,
    });
    let fixed = |(at, part): (usize, &Part)| match part {
        Part::Text(text) => has_digit(text) && !is_prefix(at, text) || has_date_name(text),
        Part::Atom(_) => false,
    };
    from_digits && parts.iter().enumerate().any(fixed)
        || parts
            .iter()
            .enumerate()
            .any(|(i, p)| matches!(p, Part::Atom(_)) && parts[..i].contains(p))
}

/// One example whose output has fixed words needs more than a letter from the source, unless the
/// source is no longer than that.
fn has_evidence(program: &Program, examples: &[&Example]) -> bool {
    let Program::Join(parts) = program else {
        return true;
    };
    let fixed_word = parts
        .iter()
        .any(|p| matches!(p, Part::Text(t) if t.chars().any(char::is_alphanumeric)));
    if !fixed_word || examples.iter().any(|e| e.out != examples[0].out) {
        return true;
    }
    let row = &examples[0].row;
    let mut letters = 0;
    for part in parts {
        let Part::Atom(atom) = part else {
            continue;
        };
        let Some(value) = atom.eval(row) else {
            continue;
        };
        if value == row[atom.col].text.trim() {
            return true;
        }
        letters += value.chars().filter(|c| c.is_alphanumeric()).count();
    }
    letters >= 2
}

/// `12` out of `12 Lê Lợi` was a whole word. When the best program finds only a part of a word in
/// other rows, as `45` in `45/7 Nguyễn Huệ`, the program that finds the word is the better one, if
/// they give the same everywhere else.
fn whole_words(
    programs: &[(Program, u32)],
    outputs: &[Vec<Option<String>>],
    best: usize,
    examples: &[&Example],
    samples: &[Vec<Cell>],
) -> Option<usize> {
    const FARTHEST: u32 = 14;

    let cuts = |i: usize, row: &[Cell]| programs[i].0.cuts_number(row);
    if !samples.iter().any(|row| cuts(best, row)) || examples.iter().any(|e| cuts(best, &e.row)) {
        return None;
    }
    (0..programs.len())
        .filter(|&i| programs[i].1 <= programs[best].1 + FARTHEST)
        .filter(|&i| {
            samples.iter().enumerate().all(|(at, row)| {
                if cuts(best, row) {
                    outputs[i][at].is_some() && !cuts(i, row)
                } else {
                    outputs[i][at] == outputs[best][at]
                }
            })
        })
        .min_by_key(|&i| (programs[i].1, i))
}

/// Orders the programs, and keeps beside the best one those that would fill a row differently.
fn rank(
    mut programs: Vec<(Program, u32)>,
    examples: &[&Example],
    samples: &[Vec<Cell>],
) -> Option<Learned> {
    let shape =
        examples
            .iter()
            .map(|e| Shape::of(&e.out))
            .reduce(|a, b| if a == b { a } else { Shape::Other })?;
    let mut outputs: Vec<Vec<Option<String>>> = Vec::with_capacity(programs.len());
    for (program, cost) in &mut programs {
        let out: Vec<Option<String>> = samples.iter().map(|row| program.run(row)).collect();
        if !out.is_empty() {
            let weight = match shape {
                Shape::Other => 0,
                Shape::Number(_) => 12,
                _ => 40,
            };
            let odd = out
                .iter()
                .flatten()
                .filter(|o| weight > 0 && Shape::of(o) != shape);
            let none = out.iter().filter(|o| o.is_none());
            *cost += ((weight * odd.count() + 3 * none.count()) / out.len()) as u32;
        }
        outputs.push(out);
    }
    let cheapest = (0..programs.len()).min_by_key(|&i| (programs[i].1, i))?;
    let best = whole_words(&programs, &outputs, cheapest, examples, samples).unwrap_or(cheapest);
    let cost = programs[best].1;
    let differs = |i: usize| {
        outputs[i]
            .iter()
            .zip(&outputs[best])
            .any(|(a, b)| a.is_some() && b.is_some() && a != b)
    };
    let within = match examples.len() {
        1 => 4,
        2 => 6,
        _ => 4,
    };
    let mut rivals: Vec<usize> = (0..programs.len())
        .filter(|&i| i != best && (programs[i].1 <= cost + within || i == cheapest) && differs(i))
        .collect();
    rivals.compact_sort_by_key(|&i| (programs[i].1, i));
    let rivals = rivals
        .into_iter()
        .take(MAX_RIVALS)
        .map(|i| programs[i].0.clone())
        .collect();
    Some(Learned {
        guess: is_guess(&programs[best].0, examples)
            || proof(&programs[best].0, examples).is_some_and(|digits| digits < 2),
        program: programs.swap_remove(best).0,
        rivals,
        cost,
        forms: Vec::new(),
        whole_numbers: false,
    })
}
