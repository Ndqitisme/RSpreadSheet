//! Database functions (`DAVERAGE`, `DCOUNT`, `DCOUNTA`, `DGET`, `DMAX`, `DMIN`,
//! `DPRODUCT`, `DSTDEV`, `DSTDEVP`, `DSUM`, `DVAR`, `DVARP`).

use rspreadsheet_locale::{excel_float_eq, excel_snap_add};
use rspreadsheet_model::CellError;

use crate::criteria::{CompiledCriteria, WildcardMatcher};
use crate::eval::EvalSession;
use crate::value::{
    Array2D, EvalScalar, EvalValue, fold_unicode_lowercase, parse_scalar_text_to_number,
    unicode_eq_ignore_case,
};

#[inline(never)]
pub fn try_eval_eager(
    session: &mut EvalSession<'_>,
    upper_name: &str,
    args: &[EvalValue],
) -> Option<EvalValue> {
    let op = match upper_name {
        "DAVERAGE" => DbOp::Average,
        "DCOUNT" => DbOp::Count,
        "DCOUNTA" => DbOp::CountA,
        "DGET" => DbOp::Get,
        "DMAX" => DbOp::Max,
        "DMIN" => DbOp::Min,
        "DPRODUCT" => DbOp::Product,
        "DSTDEV" => DbOp::Stdev,
        "DSTDEVP" => DbOp::StdevP,
        "DSUM" => DbOp::Sum,
        "DVAR" => DbOp::Var,
        "DVARP" => DbOp::VarP,
        _ => return None,
    };
    Some(eval_database_fn(session, args, op))
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum DbOp {
    Average,
    Count,
    CountA,
    Get,
    Max,
    Min,
    Product,
    Stdev,
    StdevP,
    Sum,
    Var,
    VarP,
}

impl DbOp {
    #[inline]
    const fn allows_omitted_field(self) -> bool {
        matches!(self, Self::Count | Self::CountA)
    }
}

/// Compiled predicate for a single non-empty cell in a Database criteria table.
enum DbCellPredicate {
    /// Standard Excel criteria (`>`, `<`, `>=`, `<=`, `<>`, `=`, number, bool, error, or exact `=text`).
    Standard(CompiledCriteria),
    /// Excel Database plain-text rule: `"App"` without a leading operator matches text starting with `"App"`
    /// (case-insensitive); wildcard patterns without `"="` match as `pattern*`.
    TextPrefix {
        folded_prefix: String,
        prefix_matcher: Option<WildcardMatcher>,
    },
    /// Computed criteria column (header does not match any database column): passes iff `bool_val` is `true`.
    Computed(bool),
}

impl DbCellPredicate {
    fn compile_for_column(crit: &EvalScalar, date1904: bool) -> Option<Self> {
        match crit {
            EvalScalar::Empty => None,
            EvalScalar::Text(s) if s.is_empty() => None,
            EvalScalar::Number(_) | EvalScalar::Bool(_) | EvalScalar::Error(_) => {
                Some(Self::Standard(CompiledCriteria::compile(crit, date1904)))
            }
            EvalScalar::Text(s) => {
                let has_explicit_op = s.starts_with("<>")
                    || s.starts_with("<=")
                    || s.starts_with(">=")
                    || s.starts_with('<')
                    || s.starts_with('>')
                    || s.starts_with('=');
                if has_explicit_op {
                    return Some(Self::Standard(CompiledCriteria::compile(crit, date1904)));
                }
                let trimmed = s.trim();
                if trimmed.eq_ignore_ascii_case("TRUE")
                    || trimmed.eq_ignore_ascii_case("FALSE")
                    || CellError::parse(trimmed).is_some()
                {
                    return Some(Self::Standard(CompiledCriteria::compile(crit, date1904)));
                }
                let raw_matcher = WildcardMatcher::compile(s, false);
                if !raw_matcher.has_wildcards()
                    && parse_scalar_text_to_number(trimmed, date1904).is_some()
                {
                    return Some(Self::Standard(CompiledCriteria::compile(crit, date1904)));
                }
                if raw_matcher.has_wildcards() {
                    let mut prefix_pat = String::with_capacity(s.len() + 1);
                    prefix_pat.push_str(s);
                    prefix_pat.push('*');
                    Some(Self::TextPrefix {
                        folded_prefix: String::new(),
                        prefix_matcher: Some(WildcardMatcher::compile(&prefix_pat, false)),
                    })
                } else {
                    let unescaped = unescape_tilde_db(s);
                    Some(Self::TextPrefix {
                        folded_prefix: fold_unicode_lowercase(&unescaped),
                        prefix_matcher: None,
                    })
                }
            }
        }
    }

    fn matches(&self, cell: &EvalScalar, date1904: bool) -> bool {
        match self {
            Self::Standard(compiled) => compiled.matches(cell, date1904),
            Self::TextPrefix {
                folded_prefix,
                prefix_matcher,
            } => match cell {
                EvalScalar::Text(s) => match prefix_matcher {
                    Some(matcher) => matcher.matches_full(s, false),
                    None => fold_unicode_lowercase(s).starts_with(folded_prefix.as_str()),
                },
                _ => false,
            },
            Self::Computed(ok) => *ok,
        }
    }
}

fn unescape_tilde_db(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut chars = s.chars();
    while let Some(c) = chars.next() {
        if c == '~' {
            if let Some(next) = chars.next() {
                out.push(next);
            } else {
                out.push('~');
            }
        } else {
            out.push(c);
        }
    }
    out
}

fn check_reference_cycles(session: &EvalSession<'_>, arg: &EvalValue) -> Result<(), CellError> {
    if let EvalValue::Reference(rref) = arg {
        for area in &rref.areas {
            if session.record_active_cycles_in_area(&area.target, area.rect) {
                return Err(CellError::Calc);
            }
        }
    }
    Ok(())
}

fn resolve_db_field_col(
    session: &mut EvalSession<'_>,
    db: &Array2D,
    field_arg: &EvalValue,
    op: DbOp,
) -> Result<Option<usize>, CellError> {
    if field_arg.is_omitted() {
        return if op.allows_omitted_field() {
            Ok(None)
        } else {
            Err(CellError::Value)
        };
    }

    let field_sc = session.to_scalar(field_arg);
    match &field_sc {
        EvalScalar::Error(e) => Err(*e),
        EvalScalar::Empty => {
            if op.allows_omitted_field() {
                Ok(None)
            } else {
                Err(CellError::Value)
            }
        }
        EvalScalar::Number(n) => {
            let idx = n.trunc() as i64;
            if idx < 1 || (idx as usize) > db.cols {
                Err(CellError::Value)
            } else {
                Ok(Some((idx - 1) as usize))
            }
        }
        EvalScalar::Bool(b) => {
            if *b && db.cols >= 1 {
                Ok(Some(0))
            } else {
                Err(CellError::Value)
            }
        }
        EvalScalar::Text(wanted) => {
            let culture = *session.culture;
            for (c, header) in db.values.iter().enumerate().take(db.cols) {
                if let Ok(header_text) = header.to_text(&culture) {
                    if !header_text.is_empty() && unicode_eq_ignore_case(&header_text, wanted) {
                        return Ok(Some(c));
                    }
                }
            }
            Err(CellError::Value)
        }
    }
}

struct CriteriaRow {
    /// Pairs of `(Option<db_col_idx>, predicate)`. `None` db_col_idx is a computed criteria predicate.
    terms: Vec<(Option<usize>, DbCellPredicate)>,
}

impl CriteriaRow {
    fn matches_db_row(&self, db: &Array2D, row: usize, date1904: bool) -> bool {
        let row_offset = row * db.cols;
        for (col_opt, pred) in &self.terms {
            match col_opt {
                Some(db_c) => {
                    if !pred.matches(&db.values[row_offset + *db_c], date1904) {
                        return false;
                    }
                }
                None => {
                    if !pred.matches(&EvalScalar::Empty, date1904) {
                        return false;
                    }
                }
            }
        }
        true
    }
}

fn compile_criteria_rows(
    session: &EvalSession<'_>,
    db: &Array2D,
    crit: &Array2D,
) -> Vec<CriteriaRow> {
    let culture = *session.culture;
    let date1904 = session.date1904();

    // Map each criteria column header to its matching database column index, if any.
    let mut col_map: Vec<Option<usize>> = Vec::with_capacity(crit.cols);
    for crit_header in crit.values.iter().take(crit.cols) {
        let matched = match crit_header {
            EvalScalar::Empty | EvalScalar::Error(_) => None,
            other => other.to_text(&culture).ok().and_then(|wanted| {
                if wanted.is_empty() {
                    return None;
                }
                (0..db.cols).find(|&dc| {
                    db.values[dc]
                        .to_text(&culture)
                        .ok()
                        .is_some_and(|h| !h.is_empty() && unicode_eq_ignore_case(&h, &wanted))
                })
            }),
        };
        col_map.push(matched);
    }

    let mut rows = Vec::with_capacity(crit.rows.saturating_sub(1));
    for cr in 1..crit.rows {
        let mut terms = Vec::new();
        for (cc, &db_col_opt) in col_map.iter().enumerate() {
            let cell = &crit.values[cr * crit.cols + cc];
            if cell.is_empty() || matches!(cell, EvalScalar::Text(s) if s.is_empty()) {
                continue;
            }
            match db_col_opt {
                Some(db_c) => {
                    if let Some(pred) = DbCellPredicate::compile_for_column(cell, date1904) {
                        terms.push((Some(db_c), pred));
                    }
                }
                None => {
                    // Header does not match any database column: accept boolean computed criteria,
                    // otherwise this criteria row cannot match.
                    let ok = matches!(cell, EvalScalar::Bool(true));
                    terms.push((None, DbCellPredicate::Computed(ok)));
                }
            }
        }
        rows.push(CriteriaRow { terms });
    }
    rows
}

fn eval_database_fn(session: &mut EvalSession<'_>, args: &[EvalValue], op: DbOp) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    if let Err(e) = check_reference_cycles(session, &args[0]) {
        return EvalValue::error(e);
    }
    if let Err(e) = check_reference_cycles(session, &args[2]) {
        return EvalValue::error(e);
    }

    let db = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    if db.rows < 2 || db.cols == 0 {
        return EvalValue::error(CellError::Value);
    }

    let field_col = match resolve_db_field_col(session, &db, &args[1], op) {
        Ok(c) => c,
        Err(e) => return EvalValue::error(e),
    };

    let crit = match session.to_array(&args[2]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    if crit.rows < 2 || crit.cols == 0 {
        return EvalValue::error(CellError::Value);
    }

    let criteria_rows = compile_criteria_rows(session, &db, &crit);
    let date1904 = session.date1904();

    // Fast path for DGET (needs exact match count across rows, returns raw scalar).
    if op == DbOp::Get {
        let Some(fc) = field_col else {
            return EvalValue::error(CellError::Value);
        };
        let mut found: Option<EvalScalar> = None;
        for row in 1..db.rows {
            if criteria_rows
                .iter()
                .any(|cr| cr.matches_db_row(&db, row, date1904))
            {
                if found.is_some() {
                    return EvalValue::error(CellError::Num);
                }
                found = Some(db.values[row * db.cols + fc].clone());
            }
        }
        return match found {
            Some(sc) => EvalValue::Scalar(sc),
            None => EvalValue::error(CellError::Value),
        };
    }

    // DCOUNT / DCOUNTA allow omitted field (counting all matching records).
    if matches!(op, DbOp::Count | DbOp::CountA) {
        let mut count = 0usize;
        for row in 1..db.rows {
            if criteria_rows
                .iter()
                .any(|cr| cr.matches_db_row(&db, row, date1904))
            {
                match field_col {
                    None => count += 1,
                    Some(fc) => {
                        let cell = &db.values[row * db.cols + fc];
                        let include = match op {
                            DbOp::Count => matches!(cell, EvalScalar::Number(_)),
                            DbOp::CountA => !cell.is_empty(),
                            _ => false,
                        };
                        if include {
                            count += 1;
                        }
                    }
                }
            }
        }
        return EvalValue::number(count as f64);
    }

    // Numeric aggregators: DSUM, DAVERAGE, DMAX, DMIN, DPRODUCT, DSTDEV, DSTDEVP, DVAR, DVARP.
    let Some(fc) = field_col else {
        return EvalValue::error(CellError::Value);
    };
    let mut nums: Vec<f64> = Vec::new();
    for row in 1..db.rows {
        if criteria_rows
            .iter()
            .any(|cr| cr.matches_db_row(&db, row, date1904))
        {
            match &db.values[row * db.cols + fc] {
                EvalScalar::Error(e) => return EvalValue::error(*e),
                EvalScalar::Number(n) if n.is_finite() => nums.push(*n),
                _ => {}
            }
        }
    }

    match op {
        DbOp::Sum => {
            let sum = nums.iter().copied().fold(0.0, excel_snap_add);
            EvalValue::Scalar(EvalScalar::from_f64(sum))
        }
        DbOp::Average => {
            if nums.is_empty() {
                EvalValue::error(CellError::Div0)
            } else {
                let sum = nums.iter().copied().fold(0.0, excel_snap_add);
                EvalValue::Scalar(EvalScalar::from_f64(sum / (nums.len() as f64)))
            }
        }
        DbOp::Max => {
            let res = nums.into_iter().reduce(f64::max).unwrap_or(0.0);
            EvalValue::Scalar(EvalScalar::from_f64(res))
        }
        DbOp::Min => {
            let res = nums.into_iter().reduce(f64::min).unwrap_or(0.0);
            EvalValue::Scalar(EvalScalar::from_f64(res))
        }
        DbOp::Product => {
            if nums.is_empty() {
                EvalValue::number(0.0)
            } else {
                let prod = nums.into_iter().fold(1.0, |a, b| a * b);
                EvalValue::Scalar(EvalScalar::from_f64(prod))
            }
        }
        DbOp::Var | DbOp::Stdev => compute_db_dispersion(&nums, true, op == DbOp::Stdev),
        DbOp::VarP | DbOp::StdevP => compute_db_dispersion(&nums, false, op == DbOp::StdevP),
        DbOp::Count | DbOp::CountA | DbOp::Get => EvalValue::error(CellError::Value),
    }
}

/// Two-pass centered variance/standard deviation to avoid catastrophic cancellation on large offsets.
fn compute_db_dispersion(nums: &[f64], is_sample: bool, take_sqrt: bool) -> EvalValue {
    let min_n = if is_sample { 2 } else { 1 };
    if nums.len() < min_n {
        return EvalValue::error(CellError::Div0);
    }
    let nf = nums.len() as f64;
    let mean = nums.iter().copied().sum::<f64>() / nf;
    let mut ss = 0.0f64;
    let mut comp = 0.0f64;
    for &x in nums {
        let d = x - mean;
        ss += d * d;
        comp += d;
    }
    // Compensated two-pass correction for rounding drift in `mean`.
    let corrected_ss = (ss - (comp * comp) / nf).max(0.0);
    let denom = if is_sample {
        (nums.len() - 1) as f64
    } else {
        nf
    };
    let var = if excel_float_eq(corrected_ss, 0.0) {
        0.0
    } else {
        corrected_ss / denom
    };
    let out = if take_sqrt { var.sqrt() } else { var };
    EvalValue::Scalar(EvalScalar::from_f64(out))
}
