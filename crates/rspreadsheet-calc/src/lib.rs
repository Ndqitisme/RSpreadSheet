//! `rspreadsheet-calc` — Pure-Rust Excel & Excel 365 formula lexer/parser, CRDT-ready `StableId`
//! AST, incremental dirty-subgraph DAG evaluator with value-equality propagation pruning,
//! dynamic dependency tracking (`INDIRECT`/`OFFSET`), cycle safety (`#CALC!`), dynamic array spill
//! manager (`#SPILL!`, `A1#`, `XLDAPR` OpenXML export), `CustomFunction` plugin SDK, and 506
//! built-in Excel functions across modular domain registries.

#![forbid(unsafe_code)]

/// The value of a `Result<_, CellError>`; the calling function returns the error as the cell's result.
macro_rules! or_error {
    ($result:expr) => {
        match $result {
            Ok(value) => value,
            Err(error) => return $crate::value::EvalValue::error(error),
        }
    };
}

pub mod ast;
mod column_index;
pub mod criteria;
pub mod diagnostics;
pub mod eval;
pub mod formula_codec;
pub mod functions;
pub mod graph;
pub mod parser;
mod spread_index;
pub mod typed_format;
pub mod typed_input;
pub mod value;
mod watchers;
pub mod xlfn;

pub use ast::{
    ArrayLiteralItem, AxisSpanWitness, BinaryOp, BoundAxis, BoundSheet, BuiltinOrLambda,
    CellRefNode, ExprAst, FormulaDialect, FormulaExport, PendingTailAxis, RangeRefNode,
    SheetReferenceResolver, StructuredItemSpec, StructuredRefNode, TrimRefMode, UnaryOp,
    find_table_column_by_name, find_table_for_structured_ref, format_expr_ast,
    live_table_header_text, parse_external_workbook_index, resolve_structured_ref_rect,
    resolve_table_column_live_name, resolve_table_visual_rect, scan_raw_external_workbook_indices,
};
pub use criteria::{CompiledCriteria, WildcardMatcher};
pub use diagnostics::{ErrorDiagnostic, ErrorDiagnosticMap, diagnose_cell_error};
pub use eval::{DynamicDep, EvalSession, MAX_ARRAY_CELLS, MAX_EVAL_DEPTH};
pub use functions::{SUPPORTED_FUNCTIONS, builtin_function_count, is_known_builtin};
pub use graph::{CalcGraph, RecalcReport};
pub use parser::{MAX_PARSE_DEPTH, ParseError, parse_formula, parse_formula_with_culture};
pub use typed_format::{NumberFormat, typed_date_format, typed_formula_format};
pub use value::{
    Array2D, CustomEvalContext, CustomFunction, EvalScalar, EvalValue, LambdaCallable, LexicalEnv,
    MAX_EXCEL_TEXT_CHARS, ResolvedArea, ResolvedRef, SheetTarget, excel_scalar_cmp,
    excel_scalar_eq, excel_sort_cmp,
};
pub use xlfn::{
    is_dynamic_array_function_name, is_volatile_function_name, openxml_function_prefix,
    strip_openxml_prefix,
};
