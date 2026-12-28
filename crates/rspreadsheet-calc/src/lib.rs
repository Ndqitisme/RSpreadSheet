//! `rspreadsheet-calc` — Pure-Rust Excel & Excel 365 formula lexer/parser, CRDT-ready `StableId`
//! AST, incremental dirty-subgraph DAG evaluator with value-equality propagation pruning,
//! dynamic dependency tracking (`INDIRECT`/`OFFSET`), cycle safety (`#CALC!`), dynamic array spill
//! manager (`#SPILL!`, `A1#`, `XLDAPR` OpenXML export), `CustomFunction` plugin SDK, and 506
//! built-in Excel functions across modular domain registries.

#![forbid(unsafe_code)]

pub mod ast;
pub mod criteria;
pub mod diagnostics;
pub mod eval;
pub mod functions;
pub mod graph;
pub mod parser;
pub mod value;
pub mod xlfn;

pub use ast::{
    ArrayLiteralItem, AxisSpanWitness, BinaryOp, BoundAxis, BoundSheet, BuiltinOrLambda, ExprAst,
    FormulaDialect, FormulaExport, SheetReferenceResolver, TrimRefMode, UnaryOp, format_expr_ast,
    parse_external_workbook_index, scan_raw_external_workbook_indices,
};
pub use criteria::{CompiledCriteria, WildcardMatcher};
pub use diagnostics::{ErrorDiagnostic, ErrorDiagnosticMap, diagnose_cell_error};
pub use eval::{DynamicDep, EvalSession, MAX_ARRAY_CELLS, MAX_EVAL_DEPTH};
pub use functions::{SUPPORTED_FUNCTIONS, builtin_function_count, is_known_builtin};
pub use graph::{CalcGraph, RecalcReport};
pub use parser::{MAX_PARSE_DEPTH, ParseError, parse_formula, parse_formula_with_culture};
pub use value::{
    Array2D, CustomEvalContext, CustomFunction, EvalScalar, EvalValue, LambdaCallable, LexicalEnv,
    ResolvedArea, ResolvedRef, SheetTarget, excel_scalar_cmp, excel_scalar_eq, excel_sort_cmp,
};
pub use xlfn::{
    is_dynamic_array_function_name, is_volatile_function_name, openxml_function_prefix,
    strip_openxml_prefix,
};
