//! Excel 365 & Classic Function Registry split into 7 clean domain modules:
//! 1. [`lookup_ref`] — Lookup & Reference (`XLOOKUP`, `XMATCH`, `VLOOKUP`, `INDEX`, `MATCH`, `INDIRECT`, `OFFSET`, ...)
//! 2. [`dynamic_array`] — Dynamic Array Manipulation (`FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`, `TRIMRANGE`, ...)
//! 3. [`lambda_agg`] — Functional & Relational Aggregation (`LET`, `LAMBDA`, `MAP`, `REDUCE`, `SCAN`, `GROUPBY`, `PIVOTBY`, ...)
//! 4. [`text_regex`] — Text & PCRE-compatible Regex (`TEXTSPLIT`, `TEXTJOIN`, `TEXT`, `REGEXTEST`, `REGEXEXTRACT`, `REGEXREPLACE`, ...)
//! 5. [`logical_cond`] — Logical & Information (`IF`, `IFS`, `SWITCH`, `IFERROR`, `IFNA`, `AND`, `OR`, `XOR`, `IS*`, ...)
//! 6. [`math_stat`] — Math, Trigonometry, Matrix & Statistics (`SUM`, `SUMIFS`, `COUNTIFS`, `SUBTOTAL`, `AGGREGATE`, `MMULT`, ...)
//! 7. [`date_fin`] — Date/Time (1900/1904) & Financial (`DATE`, `WORKDAY.INTL`, `NETWORKDAYS.INTL`, `DATEDIF`, `PMT`, `IRR`, `XIRR`, ...)

pub mod database;
pub mod date_fin;
pub mod dynamic_array;
pub mod engineering;
pub mod fin_bonds;
pub mod lambda_agg;
pub mod logical_cond;
pub mod lookup_ref;
pub mod math_stat;
pub mod matrix_math;
pub(crate) mod special_math;
pub mod stat_dist;
pub mod stat_regress;
pub mod text_regex;

use rspreadsheet_model::{CellError, SheetId};

use crate::eval::EvalSession;
use crate::value::{Array2D, EvalScalar, EvalValue, SheetTarget};

/// Coerces an argument to `f64`, allowing Excel boolean coercion (`TRUE` = 1, `FALSE` = 0).
#[inline]
pub(super) fn arg_num(session: &mut EvalSession<'_>, arg: &EvalValue) -> Result<f64, CellError> {
    session.to_scalar(arg).to_number(session.date1904())
}

/// Coerces an argument to `f64`, rejecting booleans with `#VALUE!` (standard for statistical,
/// bond, and engineering functions).
#[inline]
pub(super) fn arg_num_no_bool(
    session: &mut EvalSession<'_>,
    arg: &EvalValue,
) -> Result<f64, CellError> {
    let sc = session.to_scalar(arg);
    if matches!(sc, EvalScalar::Bool(_)) {
        return Err(CellError::Value);
    }
    sc.to_number(session.date1904())
}

/// Returns `EvalValue::Scalar(EvalScalar::from_f64(val))` if finite (normalizing `-0.0`), else `#NUM!`.
#[inline]
pub(super) fn finite_or_num(val: f64) -> EvalValue {
    if val.is_finite() {
        EvalValue::Scalar(EvalScalar::from_f64(val))
    } else {
        EvalValue::error(CellError::Num)
    }
}

/// Checks that the first `count` arguments are given. The functions that came from the Analysis
/// ToolPak answer `#N/A` for an argument left out between commas (`EDATE(,1)`), where other
/// functions read a zero; an error in an earlier argument still wins.
pub(super) fn require_args(args: &[EvalValue], count: usize) -> Result<(), CellError> {
    for arg in args.iter().take(count) {
        match arg {
            EvalValue::Omitted => return Err(CellError::NA),
            EvalValue::Scalar(EvalScalar::Error(e)) => return Err(*e),
            _ => {}
        }
    }
    Ok(())
}

/// Calls `f` once for every element when any of the first `lifted` arguments is an array or a range,
/// so that a function written for single values spills. The arguments after those pass through whole.
pub(super) fn lift_leading_args<F>(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    lifted: usize,
    mut f: F,
) -> EvalValue
where
    F: FnMut(&mut EvalSession<'_>, &[EvalValue]) -> EvalValue,
{
    lift_leading_args_dyn(session, args, lifted, &mut f)
}

fn lift_leading_args_dyn(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    lifted: usize,
    f: &mut dyn FnMut(&mut EvalSession<'_>, &[EvalValue]) -> EvalValue,
) -> EvalValue {
    let lifted = lifted.min(args.len());
    let legacy = session.legacy_implicit_intersection;
    let is_plural = |arg: &EvalValue| match arg {
        EvalValue::Array(arr) => !arr.is_single(),
        EvalValue::Reference(rref) => {
            !legacy && !(rref.areas.len() == 1 && rref.areas[0].rect.is_single_cell())
        }
        _ => false,
    };
    if !args[..lifted].iter().any(is_plural) {
        return f(session, args);
    }
    let mut arrays = Vec::with_capacity(lifted);
    let (mut rows, mut cols) = (1usize, 1usize);
    for arg in &args[..lifted] {
        // An omitted argument stays omitted for every element.
        if arg.is_omitted() {
            arrays.push(None);
            continue;
        }
        match session.to_array(arg) {
            Ok(arr) => {
                rows = rows.max(arr.rows);
                cols = cols.max(arr.cols);
                arrays.push(Some(arr));
            }
            Err(e) => return EvalValue::error(e),
        }
    }
    let Some(total) = rows
        .checked_mul(cols)
        .filter(|&t| t <= crate::MAX_ARRAY_CELLS)
    else {
        return EvalValue::error(CellError::Num);
    };
    let mut call = args.to_vec();
    let mut values = Vec::with_capacity(total);
    for r in 0..rows {
        for c in 0..cols {
            for (slot, arr) in call.iter_mut().zip(&arrays) {
                if let Some(arr) = arr {
                    *slot = EvalValue::Scalar(arr.get_broadcast(r, c));
                }
            }
            let result = f(session, &call);
            values.push(session.to_scalar(&result));
        }
    }
    EvalValue::Array(Array2D::new(rows, cols, values))
}

/// Complete globally-sorted catalog of built-in uppercase Excel & Excel 365 functions implemented in `rspreadsheet-calc`.
pub const SUPPORTED_FUNCTIONS: &[&str] = &[
    "ABS",
    "ACCRINT",
    "ACCRINTM",
    "ACOS",
    "ACOSH",
    "ACOT",
    "ACOTH",
    "ADDRESS",
    "AGGREGATE",
    "AMORDEGRC",
    "AMORLINC",
    "ANCHORARRAY",
    "AND",
    "ARABIC",
    "AREAS",
    "ARRAYFORMULA",
    "ARRAYTOTEXT",
    "ASC",
    "ASIN",
    "ASINH",
    "ATAN",
    "ATAN2",
    "ATANH",
    "AVEDEV",
    "AVERAGE",
    "AVERAGEA",
    "AVERAGEIF",
    "AVERAGEIFS",
    "BASE",
    "BESSELI",
    "BESSELJ",
    "BESSELK",
    "BESSELY",
    "BETA.DIST",
    "BETA.INV",
    "BETADIST",
    "BETAINV",
    "BIN2DEC",
    "BIN2HEX",
    "BIN2OCT",
    "BINOM.DIST",
    "BINOM.DIST.RANGE",
    "BINOM.INV",
    "BINOMDIST",
    "BITAND",
    "BITLSHIFT",
    "BITOR",
    "BITRSHIFT",
    "BITXOR",
    "BYCOL",
    "BYROW",
    "CEILING",
    "CEILING.MATH",
    "CEILING.PRECISE",
    "CELL",
    "CHAR",
    "CHIDIST",
    "CHIINV",
    "CHISQ.DIST",
    "CHISQ.DIST.RT",
    "CHISQ.INV",
    "CHISQ.INV.RT",
    "CHISQ.TEST",
    "CHITEST",
    "CHOOSE",
    "CHOOSECOLS",
    "CHOOSEROWS",
    "CLEAN",
    "CODE",
    "COLUMN",
    "COLUMNS",
    "COMBIN",
    "COMBINA",
    "COMPLEX",
    "CONCAT",
    "CONCATENATE",
    "CONFIDENCE",
    "CONFIDENCE.NORM",
    "CONFIDENCE.T",
    "CONVERT",
    "CORREL",
    "COS",
    "COSH",
    "COT",
    "COTH",
    "COUNT",
    "COUNTA",
    "COUNTBLANK",
    "COUNTIF",
    "COUNTIFS",
    "COUNTUNIQUE",
    "COUNTUNIQUEIFS",
    "COUPDAYBS",
    "COUPDAYS",
    "COUPDAYSNC",
    "COUPNCD",
    "COUPNUM",
    "COUPPCD",
    "COVAR",
    "COVARIANCE.P",
    "COVARIANCE.S",
    "CRITBINOM",
    "CSC",
    "CSCH",
    "CUMIPMT",
    "CUMPRINC",
    "DATE",
    "DATEDIF",
    "DATEVALUE",
    "DAVERAGE",
    "DAY",
    "DAYS",
    "DAYS360",
    "DB",
    "DCOUNT",
    "DCOUNTA",
    "DDB",
    "DEC2BIN",
    "DEC2HEX",
    "DEC2OCT",
    "DECIMAL",
    "DEGREES",
    "DELTA",
    "DEVSQ",
    "DGET",
    "DISC",
    "DMAX",
    "DMIN",
    "DOLLAR",
    "DOLLARDE",
    "DOLLARFR",
    "DPRODUCT",
    "DROP",
    "DSTDEV",
    "DSTDEVP",
    "DSUM",
    "DURATION",
    "DVAR",
    "DVARP",
    "ECMA.CEILING",
    "EDATE",
    "EFFECT",
    "ENCODEURL",
    "EOMONTH",
    "ERF",
    "ERF.PRECISE",
    "ERFC",
    "ERFC.PRECISE",
    "ERROR.TYPE",
    "EVEN",
    "EXACT",
    "EXP",
    "EXPAND",
    "EXPON.DIST",
    "EXPONDIST",
    "F.DIST",
    "F.DIST.RT",
    "F.INV",
    "F.INV.RT",
    "F.TEST",
    "FACT",
    "FACTDOUBLE",
    "FALSE",
    "FDIST",
    "FILTER",
    "FIND",
    "FINDB",
    "FINV",
    "FISHER",
    "FISHERINV",
    "FIXED",
    "FLATTEN",
    "FLOOR",
    "FLOOR.MATH",
    "FLOOR.PRECISE",
    "FORECAST",
    "FORECAST.LINEAR",
    "FORMULATEXT",
    "FREQUENCY",
    "FTEST",
    "FV",
    "FVSCHEDULE",
    "GAMMA",
    "GAMMA.DIST",
    "GAMMA.INV",
    "GAMMADIST",
    "GAMMAINV",
    "GAMMALN",
    "GAMMALN.PRECISE",
    "GAUSS",
    "GCD",
    "GEOMEAN",
    "GESTEP",
    "GROUPBY",
    "GROWTH",
    "HARMEAN",
    "HEX2BIN",
    "HEX2DEC",
    "HEX2OCT",
    "HLOOKUP",
    "HOUR",
    "HSTACK",
    "HYPERLINK",
    "HYPGEOM.DIST",
    "HYPGEOMDIST",
    "IF",
    "IFERROR",
    "IFNA",
    "IFS",
    "IMABS",
    "IMAGINARY",
    "IMARGUMENT",
    "IMCONJUGATE",
    "IMCOS",
    "IMCOSH",
    "IMCOT",
    "IMCSC",
    "IMCSCH",
    "IMDIV",
    "IMEXP",
    "IMLN",
    "IMLOG10",
    "IMLOG2",
    "IMPOWER",
    "IMPRODUCT",
    "IMREAL",
    "IMSEC",
    "IMSECH",
    "IMSIN",
    "IMSINH",
    "IMSQRT",
    "IMSUB",
    "IMSUM",
    "IMTAN",
    "INDEX",
    "INDIRECT",
    "INFO",
    "INT",
    "INTERCEPT",
    "INTRATE",
    "IPMT",
    "IRR",
    "ISBLANK",
    "ISERR",
    "ISERROR",
    "ISEVEN",
    "ISFORMULA",
    "ISLOGICAL",
    "ISNA",
    "ISNONTEXT",
    "ISNUMBER",
    "ISO.CEILING",
    "ISODD",
    "ISOMITTED",
    "ISOWEEKNUM",
    "ISPMT",
    "ISREF",
    "ISTEXT",
    "JOIN",
    "KURT",
    "LAMBDA",
    "LARGE",
    "LCM",
    "LEFT",
    "LEFTB",
    "LEN",
    "LENB",
    "LET",
    "LINEST",
    "LN",
    "LOG",
    "LOG10",
    "LOGEST",
    "LOGINV",
    "LOGNORM.DIST",
    "LOGNORM.INV",
    "LOGNORMDIST",
    "LOOKUP",
    "LOWER",
    "MAKEARRAY",
    "MAP",
    "MATCH",
    "MAX",
    "MAXA",
    "MAXIFS",
    "MDETERM",
    "MDURATION",
    "MEDIAN",
    "MID",
    "MIDB",
    "MIN",
    "MINA",
    "MINIFS",
    "MINUTE",
    "MINVERSE",
    "MIRR",
    "MMULT",
    "MOD",
    "MODE",
    "MODE.MULT",
    "MODE.SNGL",
    "MONTH",
    "MROUND",
    "MULTINOMIAL",
    "MUNIT",
    "N",
    "NA",
    "NEGBINOM.DIST",
    "NEGBINOMDIST",
    "NETWORKDAYS",
    "NETWORKDAYS.INTL",
    "NOMINAL",
    "NORM.DIST",
    "NORM.INV",
    "NORM.S.DIST",
    "NORM.S.INV",
    "NORMDIST",
    "NORMINV",
    "NORMSDIST",
    "NORMSINV",
    "NOT",
    "NOW",
    "NPER",
    "NPV",
    "NUMBERVALUE",
    "OCT2BIN",
    "OCT2DEC",
    "OCT2HEX",
    "ODD",
    "ODDFPRICE",
    "ODDFYIELD",
    "ODDLPRICE",
    "ODDLYIELD",
    "OFFSET",
    "OR",
    "PDURATION",
    "PEARSON",
    "PERCENTILE",
    "PERCENTILE.EXC",
    "PERCENTILE.INC",
    "PERCENTOF",
    "PERCENTRANK",
    "PERCENTRANK.EXC",
    "PERCENTRANK.INC",
    "PERMUT",
    "PERMUTATIONA",
    "PHI",
    "PI",
    "PIVOTBY",
    "PMT",
    "POISSON",
    "POISSON.DIST",
    "POWER",
    "PPMT",
    "PRICE",
    "PRICEDISC",
    "PRICEMAT",
    "PROB",
    "PRODUCT",
    "PROPER",
    "PV",
    "QUARTILE",
    "QUARTILE.EXC",
    "QUARTILE.INC",
    "QUOTIENT",
    "RADIANS",
    "RAND",
    "RANDARRAY",
    "RANDBETWEEN",
    "RANK",
    "RANK.AVG",
    "RANK.EQ",
    "RATE",
    "RECEIVED",
    "REDUCE",
    "REGEXEXTRACT",
    "REGEXMATCH",
    "REGEXREPLACE",
    "REGEXTEST",
    "REPLACE",
    "REPLACEB",
    "REPT",
    "RIGHT",
    "RIGHTB",
    "ROMAN",
    "ROUND",
    "ROUNDDOWN",
    "ROUNDUP",
    "ROW",
    "ROWS",
    "RRI",
    "RSQ",
    "SCAN",
    "SEARCH",
    "SEARCHB",
    "SEC",
    "SECH",
    "SECOND",
    "SEQUENCE",
    "SERIESSUM",
    "SHEET",
    "SHEETS",
    "SIGN",
    "SIN",
    "SINGLE",
    "SINH",
    "SKEW",
    "SKEW.P",
    "SLN",
    "SLOPE",
    "SMALL",
    "SORT",
    "SORTBY",
    "SORTN",
    "SPLIT",
    "SQRT",
    "SQRTPI",
    "STANDARDIZE",
    "STDEV",
    "STDEV.P",
    "STDEV.S",
    "STDEVA",
    "STDEVP",
    "STDEVPA",
    "STEYX",
    "SUBSTITUTE",
    "SUBTOTAL",
    "SUM",
    "SUMIF",
    "SUMIFS",
    "SUMPRODUCT",
    "SUMSQ",
    "SUMX2MY2",
    "SUMX2PY2",
    "SUMXMY2",
    "SWITCH",
    "SYD",
    "T",
    "T.DIST",
    "T.DIST.2T",
    "T.DIST.RT",
    "T.INV",
    "T.INV.2T",
    "T.TEST",
    "TAKE",
    "TAN",
    "TANH",
    "TBILLEQ",
    "TBILLPRICE",
    "TBILLYIELD",
    "TDIST",
    "TEXT",
    "TEXTAFTER",
    "TEXTBEFORE",
    "TEXTJOIN",
    "TEXTSPLIT",
    "TIME",
    "TIMEVALUE",
    "TINV",
    "TOCOL",
    "TODAY",
    "TOROW",
    "TRANSPOSE",
    "TREND",
    "TRIM",
    "TRIMMEAN",
    "TRIMRANGE",
    "TRUE",
    "TRUNC",
    "TTEST",
    "TYPE",
    "UNICHAR",
    "UNICODE",
    "UNIQUE",
    "UPPER",
    "VALUE",
    "VALUETOTEXT",
    "VAR",
    "VAR.P",
    "VAR.S",
    "VARA",
    "VARP",
    "VARPA",
    "VDB",
    "VLOOKUP",
    "VSTACK",
    "WEEKDAY",
    "WEEKNUM",
    "WEIBULL",
    "WEIBULL.DIST",
    "WORKDAY",
    "WORKDAY.INTL",
    "WRAPCOLS",
    "WRAPROWS",
    "XIRR",
    "XLOOKUP",
    "XMATCH",
    "XNPV",
    "XOR",
    "YEAR",
    "YEARFRAC",
    "YIELD",
    "YIELDDISC",
    "YIELDMAT",
    "Z.TEST",
    "ZTEST",
];

/// Returns the total number of built-in Excel functions implemented in `rspreadsheet-calc`.
#[inline]
pub const fn builtin_function_count() -> usize {
    SUPPORTED_FUNCTIONS.len()
}

/// Returns `true` in `O(log N)` if `upper_name` is a built-in Excel function in `rspreadsheet-calc`.
#[inline]
pub fn is_known_builtin(upper_name: &str) -> bool {
    SUPPORTED_FUNCTIONS.binary_search(&upper_name).is_ok()
}

/// `ROW(INDIRECT(…))` looks at where a reference points and not at its cells, so the formula does not
/// depend on them and may even sit among them.
fn forget_position_only_reads(session: &mut EvalSession<'_>, args: &[EvalValue]) {
    if let [EvalValue::Reference(rref)] = args {
        for area in rref.areas.iter().rev() {
            if session.dynamic_deps.last().is_some_and(|dep| {
                dep.rect == area.rect && area.target == SheetTarget::Local(dep.sheet)
            }) {
                session.dynamic_deps.pop();
            }
        }
    }
}

/// A blank that another function returned (`VLOOKUP` landing on an empty cell), not a reference to one.
fn is_blank_value(arg: &EvalValue) -> bool {
    matches!(arg, EvalValue::Scalar(EvalScalar::Empty))
}

/// Functions that skip the blank cells of a reference but take a blank value as `0` / `FALSE`:
/// `AND(TRUE, VLOOKUP(…))` is `FALSE` when the lookup finds an empty cell.
fn counts_blank_value_as_zero(upper_name: &str) -> bool {
    matches!(
        upper_name,
        "AND"
            | "OR"
            | "XOR"
            | "AVERAGE"
            | "AVERAGEA"
            | "COUNT"
            | "COUNTA"
            | "MAX"
            | "MAXA"
            | "MEDIAN"
            | "MIN"
            | "MINA"
            | "PRODUCT"
    )
}

/// Dispatches an eagerly-evaluated function call across all 7 domain modules.
#[inline(never)]
pub fn eval_eager_builtin(
    session: &mut EvalSession<'_>,
    owner_sheet: SheetId,
    upper_name: &str,
    args: &[EvalValue],
) -> EvalValue {
    if matches!(upper_name, "ROW" | "COLUMN" | "ROWS" | "COLUMNS" | "AREAS" | "ISREF" | "ISFORMULA" | "FORMULATEXT") {
        forget_position_only_reads(session, args);
    }
    let blank_as_zero;
    let args = if args.iter().any(is_blank_value) && counts_blank_value_as_zero(upper_name) {
        blank_as_zero = args
            .iter()
            .map(|a| if is_blank_value(a) { EvalValue::number(0.0) } else { a.clone() })
            .collect::<Vec<_>>();
        &blank_as_zero
    } else {
        args
    };
    if let Some(res) = logical_cond::try_eval_eager(session, upper_name, args) {
        return res;
    }
    if let Some(res) = lookup_ref::try_eval_eager(session, owner_sheet, upper_name, args) {
        return res;
    }
    if let Some(res) = dynamic_array::try_eval_eager(session, upper_name, args) {
        return res;
    }
    if let Some(res) = lambda_agg::try_eval_eager(session, upper_name, args) {
        return res;
    }
    if let Some(res) = text_regex::try_eval_eager(session, upper_name, args) {
        return res;
    }
    if let Some(res) = math_stat::try_eval_eager(session, upper_name, args) {
        return res;
    }
    if let Some(res) = matrix_math::try_eval_eager(session, upper_name, args) {
        return res;
    }
    if let Some(res) = stat_dist::try_eval_eager(session, upper_name, args) {
        return res;
    }
    if let Some(res) = stat_regress::try_eval_eager(session, upper_name, args) {
        return res;
    }
    if let Some(res) = database::try_eval_eager(session, upper_name, args) {
        return res;
    }
    if let Some(res) = date_fin::try_eval_eager(session, upper_name, args) {
        return res;
    }
    if let Some(res) = fin_bonds::try_eval_eager(session, upper_name, args) {
        return res;
    }
    if let Some(res) = engineering::try_eval_eager(session, upper_name, args) {
        return res;
    }
    EvalValue::error(CellError::Name)
}
