//! Programs with conditions, for examples that no single join explains.

use rspreadsheet_model::CompactSort;
use std::collections::HashMap;

use super::program::{Guard, Part, Program};
use super::search::{learn_join, RIVAL_COST};
use super::text::{Cell, Class};
use super::{Example, Hints, Learned};

const MAX_PARTITIONS: usize = 16;
const MAX_KEYS: usize = 64;
const MAX_KEY_BYTES: usize = 64;

fn text_program(text: &str) -> Learned {
    Learned {
        program: Program::Join(vec![Part::Text(text.to_string())]),
        rivals: Vec::new(),
        guess: false,
        cost: 40,
        forms: Vec::new(),
        whole_numbers: false,
    }
}

fn has_fixed_digit(program: &Program) -> bool {
    match program {
        Program::Join(parts) => parts
            .iter()
            .any(|p| matches!(p, Part::Text(t) if t.bytes().any(|b| b.is_ascii_digit()))),
        _ => false,
    }
}

/// Splits the examples in two by something visible in their rows, and learns each side.
pub(super) fn learn_if(
    examples: &[&Example],
    samples: &[Vec<Cell>],
    hints: Hints<'_>,
    depth: u8,
) -> Option<Learned> {
    if !(2..=64).contains(&examples.len()) || depth == 0 {
        return None;
    }
    let everyone = u64::MAX >> (64 - examples.len());
    // Guards that divide the examples the same way, the simplest first.
    let mut partitions: Vec<(u64, Vec<(Guard, u32)>)> = Vec::new();
    for (guard, cost) in guards(examples) {
        let mask = examples
            .iter()
            .enumerate()
            .filter(|(_, e)| guard.test(&e.row))
            .fold(0u64, |mask, (i, _)| mask | 1 << i);
        if mask == 0 || mask == everyone {
            continue;
        }
        match partitions.iter_mut().find(|(seen, _)| *seen == mask) {
            Some((_, same)) => same.push((guard, cost)),
            None => partitions.push((mask, vec![(guard, cost)])),
        }
    }
    for (_, same) in &mut partitions {
        same.compact_sort_by_key(|(_, cost)| *cost);
    }
    partitions.compact_sort_by_key(|(_, same)| same[0].1);
    partitions.truncate(MAX_PARTITIONS);

    let mut memo: HashMap<u64, Option<Learned>> = HashMap::new();
    let mut side = |mask: u64, blank: bool| -> Option<Learned> {
        memo.entry(mask)
            .or_insert_with(|| {
                let own: Vec<&Example> = examples
                    .iter()
                    .enumerate()
                    .filter(|(i, _)| mask & (1 << i) != 0)
                    .map(|(_, e)| *e)
                    .collect();
                learn_join(&own, samples, hints)
                    .or_else(|| {
                        let same = own.iter().all(|e| e.out == own[0].out);
                        (same && (own.len() > 1 || blank)).then(|| text_program(&own[0].out))
                    })
                    .or_else(|| learn_if(&own, samples, hints, depth - 1))
            })
            .clone()
    };
    // An answer that one example shows, on one side of a condition that we chose ourselves.
    let trusted = |mask: u64, learned: Learned| {
        if mask.count_ones() > 1 {
            return learned;
        }
        Learned {
            program: Program::Weak(Box::new(learned.program)),
            ..learned
        }
    };
    let mut best: Option<Learned> = None;
    for (mask, same) in &partitions {
        let (guard, guard_cost) = &same[0];
        let blank = matches!(guard, Guard::Blank(_));
        let Some(yes) = side(*mask, blank) else {
            continue;
        };
        let Some(no) = side(everyone & !mask, false) else {
            continue;
        };
        // A number that is the same in one example only is more likely one we failed to explain.
        let guessed =
            |mask: u64, side: &Learned| mask.count_ones() == 1 && has_fixed_digit(&side.program);
        if guessed(*mask, &yes) || guessed(everyone & !mask, &no) {
            continue;
        }
        let cost = yes.cost + no.cost + guard_cost + 12;
        let yes = if blank { yes } else { trusted(*mask, yes) };
        let no = trusted(everyone & !mask, no);
        if best.as_ref().is_some_and(|b| b.cost <= cost) {
            continue;
        }
        let when = |guard: &Guard, yes: &Program, no: &Program| {
            Program::If(guard.clone(), Box::new(yes.clone()), Box::new(no.clone()))
        };
        let program = when(guard, &yes.program, &no.program);
        // The examples do not say which of two guards was meant; the rows may show a difference.
        let rivals = same[1..]
            .iter()
            .take_while(|(_, cost)| *cost <= guard_cost + RIVAL_COST)
            .take(4)
            .map(|(other, _)| when(other, &yes.program, &no.program))
            .chain(yes.rivals.iter().map(|y| when(guard, y, &no.program)))
            .chain(no.rivals.iter().map(|n| when(guard, &yes.program, n)))
            .filter(|rival| {
                samples.iter().any(|row| {
                    let other = rival.run(row);
                    other.is_some() && other != program.run(row)
                })
            })
            .take(3)
            .collect();
        best = Some(Learned {
            program,
            rivals,
            guess: yes.guess || no.guess,
            cost,
            forms: Vec::new(),
            whole_numbers: false,
        });
    }
    best
}

fn guards(examples: &[&Example]) -> Vec<(Guard, u32)> {
    let mut out: Vec<(Guard, u32)> = Vec::new();
    let mut add = |guard: Guard, cost: u32| {
        if !out.iter().any(|(seen, _)| *seen == guard) {
            out.push((guard, cost));
        }
    };
    for example in examples.iter().take(8) {
        for (col, cell) in example.row.iter().enumerate() {
            let far = (col as u32).min(4);
            add(Guard::Blank(col), far);
            if cell.text.trim().is_empty() {
                continue;
            }
            add(Guard::StartsWithDigit(col), 3 + far);
            add(Guard::Words(col, cell.words().len()), 4 + far);
            for c in cell.text.chars().take(200) {
                if !c.is_alphanumeric() && !c.is_whitespace() {
                    add(Guard::Contains(col, c.to_string()), 2 + far);
                    let count = cell.text.matches(c).count();
                    add(Guard::Count(col, c, count), 9 + far);
                }
            }
            for &(from, to) in cell.runs(Class::Alnum).iter().take(12) {
                let word = &cell.text[from..to];
                if word.chars().any(char::is_alphabetic) {
                    add(Guard::Contains(col, word.to_string()), 6 + far);
                }
            }
        }
    }
    out
}

/// One program, or one fixed text, for each value of a column that repeats in the rows to fill.
/// Rows with a value that no example shows stay blank.
pub(super) fn learn_match(
    examples: &[&Example],
    samples: &[Vec<Cell>],
    hints: Hints<'_>,
) -> Option<Learned> {
    let columns = examples.first()?.row.len();
    (0..columns)
        .filter_map(|col| match_on(col, examples, samples, hints))
        .min_by_key(|learned| learned.cost)
}

fn match_on(
    col: usize,
    examples: &[&Example],
    samples: &[Vec<Cell>],
    hints: Hints<'_>,
) -> Option<Learned> {
    let key = |row: &[Cell]| row[col].text.trim().to_string();
    let mut groups: Vec<(String, Vec<&Example>)> = Vec::new();
    for example in examples {
        let value = key(&example.row);
        match groups.iter_mut().find(|(seen, _)| *seen == value) {
            Some((_, group)) => group.push(example),
            None => groups.push((value, vec![example])),
        }
    }
    let known = |row: &&Vec<Cell>| {
        groups
            .iter()
            .any(|(value, _)| *value == row[col].text.trim())
    };
    if !(2..=MAX_KEYS).contains(&groups.len())
        || groups
            .iter()
            .any(|(value, _)| value.is_empty() || value.len() > MAX_KEY_BYTES)
        || 2 * samples.iter().filter(known).count() < samples.len()
    {
        return None;
    }
    let mut arms = Vec::with_capacity(groups.len());
    let mut cost = 10 + (col as u32).min(4);
    for (value, group) in &groups {
        let own: Vec<Vec<Cell>> = samples
            .iter()
            .filter(|row| row[col].text.trim() == value)
            .map(|row| row.iter().map(|cell| Cell::new(&cell.text)).collect())
            .collect();
        let arm = match group.iter().all(|e| e.out == group[0].out) {
            // The value alone decides, unless the rest of the row is in the output as well.
            true => learn_join(group, &own, hints)
                .filter(|arm| {
                    let mut used = Vec::new();
                    arm.program.columns(&mut used);
                    used.iter().any(|c| *c != col)
                })
                .unwrap_or_else(|| text_program(&group[0].out)),
            false => learn_join(group, &own, hints)?,
        };
        cost += arm.cost;
        arms.push((value.clone(), arm.program));
    }
    Some(Learned {
        program: Program::Match(col, arms),
        rivals: Vec::new(),
        guess: false,
        cost,
        forms: Vec::new(),
        whole_numbers: false,
    })
}
