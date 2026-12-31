//! Learning engine of Flash Fill (`Ctrl+E`): finds the program that turns the source cells of a
//! row into the text typed beside them.
//!
//! The design follows the published work on programming by example for strings:
//! - FlashFill (Gulwani, POPL 2011): the output is a join of fixed text and pieces of the
//!   sources, found by walking the outputs of all examples at once, with conditions when one join
//!   is not enough.
//! - BlinkFill (Singh, VLDB 2016): the rows still to fill take part in choosing the program.
//! - FlashFill++ (Cambronero et al., POPL 2023): dates, numbers and roundings are read from the
//!   sources and only the forms seen in the output are tried.
//!
//! A row that lacks what the program needs gets no value, and programs that fit the examples
//! almost as well are kept as rivals, so that the rows on which they disagree can be reported.

mod branches;
mod candidates;
mod linear;
mod moment;
mod program;
mod search;
mod text;
mod value;

use std::cell::Cell as StdCell;

use program::{Part, Program};
use text::Cell;

/// Longest output that is learned from; longer cells are notes, not patterns.
const MAX_OUTPUT_BYTES: usize = 1_024;

/// Work left for one `Ctrl+E`, counted in pieces of cells looked at, so that wide sheets with
/// examples that nothing explains do not freeze the page.
#[derive(Debug)]
pub(crate) struct Effort(StdCell<u32>);

/// About half a second of work. Filling an ordinary table takes a few hundredths of it.
const EFFORT_LIMIT: u32 = 1_500_000;

impl Default for Effort {
    fn default() -> Self {
        Self(StdCell::new(EFFORT_LIMIT))
    }
}

impl Effort {
    /// Takes `n` from what is left, and tells whether there was anything.
    fn spend(&self, n: u32) -> bool {
        let left = self.0.get();
        self.0.set(left.saturating_sub(n));
        left > 0
    }

    fn is_spent(&self) -> bool {
        self.0.get() == 0
    }
}

/// Conventions of the workbook's locale, tried before the others.
#[derive(Clone, Copy, Debug)]
pub(crate) struct Hints<'a> {
    /// `03/05/2026` is March 5.
    pub(crate) month_first: bool,
    /// `1.234,5` rather than `1,234.5`.
    pub(crate) comma_decimal: bool,
    /// Place on the sheet of each source column.
    pub(crate) positions: &'a [u32],
    pub(crate) effort: &'a Effort,
}

struct Example {
    row: Vec<Cell>,
    out: String,
}

#[derive(Clone)]
pub(crate) struct Learned {
    program: Program,
    rivals: Vec<Program>,
    /// Part of the output is a guess in every row.
    guess: bool,
    cost: u32,
    /// The examples take whole numbers, never a part of `45/7`.
    whole_numbers: bool,
    /// The ways in which the outputs of the examples are written.
    forms: Vec<String>,
}

/// What a program gives for a row.
pub(crate) struct Filled {
    pub(crate) text: String,
    /// Another program that fits the examples gives something else, or the text is not written
    /// like the only example.
    pub(crate) uncertain: bool,
}

impl Learned {
    pub(crate) fn fill(&self, sources: &[String]) -> Option<Filled> {
        let row = cells(sources);
        let text = self.program.run(&row).filter(|text| !text.is_empty())?;
        let uncertain = self.guess
            || !self.is_like_examples(&text)
            || self.program.is_weak(&row)
            || self.whole_numbers && self.program.cuts_number(&row)
            || self
                .rivals
                .iter()
                .any(|rival| rival.run(&row).is_some_and(|other| other != text));
        Some(Filled { text, uncertain })
    }

    fn is_like_examples(&self, text: &str) -> bool {
        let form = text::form(text);
        self.forms.is_empty() || self.forms.iter().any(|seen| text::same_form(seen, &form))
    }

    pub(crate) fn run(&self, sources: &[String]) -> Option<String> {
        self.program
            .run(&cells(sources))
            .filter(|text| !text.is_empty())
    }

    /// Source columns that are read.
    pub(crate) fn columns(&self) -> Vec<usize> {
        let mut out = Vec::new();
        self.program.columns(&mut out);
        for rival in &self.rivals {
            rival.columns(&mut out);
        }
        out
    }

    pub(crate) fn label(&self) -> &'static str {
        self.program.label()
    }

    /// Whether the output is only pieces of the source, with no fixed words.
    fn is_pure(&self) -> bool {
        match &self.program {
            Program::Join(parts) => !parts
                .iter()
                .any(|p| matches!(p, Part::Text(t) if t.chars().any(char::is_alphanumeric))),
            _ => false,
        }
    }
}

fn cells(sources: &[String]) -> Vec<Cell> {
    sources.iter().map(|text| Cell::new(text)).collect()
}

fn parse(examples: &[(Vec<String>, String)]) -> Vec<Example> {
    examples
        .iter()
        .map(|(sources, out)| Example {
            row: cells(sources),
            out: text::compose(out).into_owned(),
        })
        .collect()
}

/// Learns from every example a program without conditions.
pub(crate) fn learn_simple(
    examples: &[(Vec<String>, String)],
    samples: &[Vec<String>],
    hints: Hints<'_>,
) -> Option<Learned> {
    let examples = parse(examples);
    let samples: Vec<Vec<Cell>> = samples.iter().map(|row| cells(row)).collect();
    let refs: Vec<&Example> = examples.iter().collect();
    let learned = search::learn_join(&refs, &samples, hints)?;
    fills_any(&learned, &samples).then(|| note_forms(learned, &examples, &samples))
}

/// Learns from the examples, with conditions if they need them. When `may_have_header` is set the
/// first example can turn out to be a column title.
pub(crate) fn learn(
    examples: &[(Vec<String>, String)],
    samples: &[Vec<String>],
    hints: Hints<'_>,
    may_have_header: bool,
) -> Option<Learned> {
    let examples = parse(examples);
    let samples: Vec<Vec<Cell>> = samples.iter().map(|row| cells(row)).collect();
    let learned = choose(&examples, &samples, hints, may_have_header)?;
    Some(note_forms(learned, &examples, &samples))
}

/// Keeps the ways in which the outputs of the examples are written. A result unlike them stands
/// out only when most results are like them, or when there is a single example to go by.
fn note_forms(mut learned: Learned, examples: &[Example], samples: &[Vec<Cell>]) -> Learned {
    learned.whole_numbers = !examples.iter().any(|e| learned.program.cuts_number(&e.row));
    learned.forms = examples.iter().map(|e| text::form(&e.out)).collect();
    let outs = samples.iter().filter_map(|row| learned.program.run(row));
    let (mut like, mut unlike) = (0, 0);
    for text in outs {
        if learned.is_like_examples(&text) {
            like += 1;
        } else {
            unlike += 1;
        }
    }
    if examples.len() > 1 && unlike > 3 * like {
        learned.forms.clear();
    }
    learned
}

fn choose(
    examples: &[Example],
    samples: &[Vec<Cell>],
    hints: Hints<'_>,
    may_have_header: bool,
) -> Option<Learned> {
    /// A title is worth ignoring when the rest is explained this much more simply.
    const HEADER_COST: u32 = 20;
    const MAX_DEPTH: u8 = 2;

    let all: Vec<&Example> = examples.iter().collect();
    let join =
        |of: &[&Example]| search::learn_join(of, samples, hints).filter(|l| fills_any(l, samples));
    let simple = join(&all);
    let contradicts = all.iter().enumerate().any(|(i, a)| {
        all[..i]
            .iter()
            .any(|b| a.out != b.out && a.row.iter().zip(&b.row).all(|(x, y)| x.text == y.text))
    });
    if contradicts {
        return None;
    }
    // A title does not look like the values under it.
    let alike = |a: &str, b: &str| {
        let shape = text::Shape::of(a);
        shape != text::Shape::Other && shape == text::Shape::of(b)
    };
    let title = may_have_header
        && all.len() > 1
        && !alike(&all[0].out, &all[1].out)
        && !all[0]
            .row
            .iter()
            .zip(&all[1].row)
            .any(|(a, b)| alike(&a.text, &b.text))
        && !search::learn_join(&all[..1], &[], hints).is_some_and(|l| l.is_pure());
    let rest = if title { join(&all[1..]) } else { None };
    if let Some(simple) = simple {
        // `1` and `17` in a table of codes are a lookup, not a sum.
        if simple.program.calculates() {
            let by_value = branches::learn_match(&all, samples, hints)
                .filter(|l| l.cost < simple.cost && fills_any(l, samples));
            if by_value.is_some() {
                return by_value;
            }
        }
        return match rest {
            Some(rest) if rest.cost + HEADER_COST < simple.cost => Some(rest),
            _ => Some(simple),
        };
    }
    let keep = |l: &Learned| fills_any(l, samples);
    let by_value = |of: &[&Example]| branches::learn_match(of, samples, hints).filter(keep);
    let by_shape = |of: &[&Example]| branches::learn_if(of, samples, hints, MAX_DEPTH).filter(keep);
    let conditional = |of: &[&Example]| match (by_value(of), by_shape(of)) {
        (Some(a), Some(b)) => Some(if a.cost <= b.cost { a } else { b }),
        (a, b) => a.or(b),
    };
    if title {
        by_value(&all)
            .or(rest)
            .or_else(|| by_shape(&all))
            .or_else(|| conditional(&all[1..]))
    } else {
        conditional(&all)
    }
}

fn fills_any(learned: &Learned, samples: &[Vec<Cell>]) -> bool {
    samples.is_empty()
        || samples.iter().any(|row| {
            learned
                .program
                .run(row)
                .is_some_and(|text| !text.is_empty())
        })
}
