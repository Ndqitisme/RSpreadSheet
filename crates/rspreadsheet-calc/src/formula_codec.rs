//! Deterministic `StableId`-anchored CRDT formula AST codec (`\x1fRSF1:...`) and
//! `(FracKey, StableAxisId)` range projection onto materialized [`Workbook`] instances.
//!
//! Ensures 100% commutative CRDT convergence across concurrent formula edits and structural
//! row/column insertions or deletions, as well as lossless formula restoration when
//! `delete_rows` / `delete_cols` / `delete_sheet` are undone via `undo()` / `redo()`.
//!
//! All traversals use explicit heap worklists (zero call-stack recursion, zero unsafe code,
//! and zero fallible unwraps or panics).

#[cfg(feature = "collab")]
use std::collections::HashMap;
use std::fmt::Write as _;

use crate::ast::walk_from;
use crate::xlfn::strip_openxml_prefix;
use crate::{
    ArrayLiteralItem, AxisSpanWitness, BinaryOp, BoundAxis, BoundSheet, BuiltinOrLambda, ExprAst,
    FormulaDialect, StructuredItemSpec, UnaryOp, format_expr_ast,
};
#[cfg(feature = "collab")]
use rspreadsheet_collab::{
    AxisEntry, BOOTSTRAP_PEER_ID, CollabReplica, CompactedState, decode_compacted_state,
};
use rspreadsheet_locale::NumberCulture;
#[cfg(feature = "collab")]
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::SheetStore;
use rspreadsheet_model::{
    CellError, CellValue, ColId, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, RowId, SheetId, StableAxisId,
    Workbook,
};

/// Internal prefix distinguishing `StableId`-anchored CRDT formula payloads from plain A1 strings
/// sent by external peers (`0x1F` ASCII Unit Separator cannot start a user-typed `'='` formula).
pub const CRDT_FORMULA_PREFIX: &str = "\x1fRSF1:";

/// Maximum unified task & array-element allocation budget permitted when decoding an incoming
/// CRDT formula payload, preventing `O(K * arity)` amplification and `wasm32` OOM traps.
const MAX_DECODE_STEPS: usize = 65_536;

/// Maximum encoded byte length accepted for a single [`CRDT_FORMULA_PREFIX`] payload (`1 MiB`).
const MAX_ENCODED_FORMULA_BYTES: usize = 1024 * 1024;

/// Maximum cumulative string byte budget copied during a single [`decode_anchored_formula`] call (`256 KiB`).
const MAX_DECODE_STRING_BYTES: usize = 256 * 1024;

/// Maximum row count eagerly pre-materialized on a worksheet when binding a formula containing
/// `BoundAxis::PendingTail` references so common tail endpoints immediately anchor to `BoundAxis::Live`
/// while far-tail references (`> 2,048`) upgrade lazily without large CRDT axis bursts.
pub const MAX_EAGER_FORMULA_TAIL_ROWS: u32 = 2_048;

/// Maximum column count eagerly pre-materialized on a worksheet when binding a formula containing
/// `BoundAxis::PendingTail` column references (`A..SR`).
pub const MAX_EAGER_FORMULA_TAIL_COLS: u32 = 512;

/// Returns `true` when `src` carries the internal [`CRDT_FORMULA_PREFIX`].
#[inline]
#[must_use]
pub fn is_encoded_crdt_formula(src: &str) -> bool {
    src.starts_with(CRDT_FORMULA_PREFIX)
}

enum MapTask<'a> {
    Visit(&'a ExprAst),
    BuildUnary(UnaryOp),
    BuildBinary(BinaryOp),
    BuildNamedCall(&'a str, usize),
    BuildCalleeCall(usize),
}

/// Clones `root` iteratively while detaching any interned `CellValue::Text(StringId)` literals
/// into self-contained `ExprAst::TextLiteral(Box<str>)` nodes so the retained AST never depends
/// on a specific `Workbook::strings` table across CRDT rematerializations.
#[must_use]
pub fn detach_ast_strings(wb: &Workbook, root: &ExprAst) -> ExprAst {
    detach_ast_strings_inner(wb, root, false)
}

/// Clones `root` iteratively for CRDT storage: detaches interned `StringId` literals and clears
/// local `row_witness` / `col_witness` caches so the retained `anchored_ast` is 100% identical to
/// `decode_anchored_formula(&encode_anchored_formula(wb, root))` across all peers.
#[cfg(feature = "collab")]
#[must_use]
pub fn detach_ast_for_collab(wb: &Workbook, root: &ExprAst) -> ExprAst {
    detach_ast_strings_inner(wb, root, true)
}

fn detach_ast_strings_inner(wb: &Workbook, root: &ExprAst, clear_witnesses: bool) -> ExprAst {
    let mut tasks = walk_from(MapTask::Visit(root));
    let mut vals: Vec<ExprAst> = Vec::new();

    while let Some(task) = tasks.pop() {
        match task {
            MapTask::Visit(node) => match node {
                ExprAst::Literal(CellValue::Text(sid)) => {
                    vals.push(ExprAst::TextLiteral(wb.strings.get(*sid).into()));
                }
                ExprAst::Literal(v) => vals.push(ExprAst::Literal(v.clone())),
                ExprAst::TextLiteral(s) => vals.push(ExprAst::TextLiteral(s.clone())),
                ExprAst::OmittedArg => vals.push(ExprAst::OmittedArg),
                ExprAst::ArrayLiteral(rows) => vals.push(ExprAst::ArrayLiteral(rows.clone())),
                ExprAst::CellRef(cr) => vals.push(ExprAst::CellRef(cr.clone())),
                ExprAst::RangeRef(rr) => vals.push(ExprAst::RangeRef(Box::new(
                    crate::ast::RangeRefNode {
                        sheet: rr.sheet.clone(),
                        r1: rr.r1.clone(),
                        c1: rr.c1.clone(),
                        r2: rr.r2.clone(),
                        c2: rr.c2.clone(),
                        row_witness: if clear_witnesses {
                            AxisSpanWitness::default()
                        } else {
                            rr.row_witness.clone()
                        },
                        col_witness: if clear_witnesses {
                            AxisSpanWitness::default()
                        } else {
                            rr.col_witness.clone()
                        },
                    },
                ))),
                ExprAst::NameRef(s) => vals.push(ExprAst::NameRef(s.clone())),
                ExprAst::ExternalName { sheet, name } => vals.push(ExprAst::ExternalName {
                    sheet: sheet.clone(),
                    name: name.clone(),
                }),
                ExprAst::StructuredRef(sr) => vals.push(ExprAst::StructuredRef(sr.clone())),
                ExprAst::UnaryOp { op, expr } => {
                    tasks.push(MapTask::BuildUnary(*op));
                    tasks.push(MapTask::Visit(expr));
                }
                ExprAst::BinaryOp { op, lhs, rhs } => {
                    tasks.push(MapTask::BuildBinary(*op));
                    tasks.push(MapTask::Visit(rhs));
                    tasks.push(MapTask::Visit(lhs));
                }
                ExprAst::FuncCall { func, args } => match func {
                    BuiltinOrLambda::Named(name) => {
                        tasks.push(MapTask::BuildNamedCall(name, args.len()));
                        for arg in args.iter().rev() {
                            tasks.push(MapTask::Visit(arg));
                        }
                    }
                    BuiltinOrLambda::Callee(callee) => {
                        tasks.push(MapTask::BuildCalleeCall(args.len()));
                        for arg in args.iter().rev() {
                            tasks.push(MapTask::Visit(arg));
                        }
                        tasks.push(MapTask::Visit(callee));
                    }
                },
            },
            MapTask::BuildUnary(op) => {
                let expr = vals.pop().unwrap_or(ExprAst::OmittedArg);
                vals.push(ExprAst::UnaryOp {
                    op,
                    expr: Box::new(expr),
                });
            }
            MapTask::BuildBinary(op) => {
                let rhs = vals.pop().unwrap_or(ExprAst::OmittedArg);
                let lhs = vals.pop().unwrap_or(ExprAst::OmittedArg);
                vals.push(ExprAst::BinaryOp {
                    op,
                    lhs: Box::new(lhs),
                    rhs: Box::new(rhs),
                });
            }
            MapTask::BuildNamedCall(name, arity) => {
                let split_at = vals.len().saturating_sub(arity);
                let args = vals.split_off(split_at);
                vals.push(ExprAst::FuncCall {
                    func: BuiltinOrLambda::Named(name.into()),
                    args,
                });
            }
            MapTask::BuildCalleeCall(arity) => {
                let split_at = vals.len().saturating_sub(arity);
                let args = vals.split_off(split_at);
                let callee = vals.pop().unwrap_or(ExprAst::OmittedArg);
                vals.push(ExprAst::FuncCall {
                    func: BuiltinOrLambda::Callee(Box::new(callee)),
                    args,
                });
            }
        }
    }

    vals.pop().unwrap_or(ExprAst::OmittedArg)
}

/* ============================================================================
 * 1. Iterative Encoder (`ExprAst` -> `\x1fRSF1:...`)
 * ============================================================================ */

/// Serializes `root` into a compact, deterministic `StableId`-anchored CRDT formula string.
#[must_use]
pub fn encode_anchored_formula(wb: &Workbook, root: &ExprAst) -> String {
    let mut out = String::with_capacity(64);
    out.push_str(CRDT_FORMULA_PREFIX);

    let mut stack: Vec<&ExprAst> = walk_from(root);
    while let Some(node) = stack.pop() {
        match node {
            ExprAst::Literal(val) => match val {
                CellValue::Empty => out.push('E'),
                CellValue::Number(n) => {
                    out.push('N');
                    push_hex_u64(&mut out, n.to_bits());
                    out.push(';');
                }
                CellValue::Bool(b) => out.push_str(if *b { "B1" } else { "B0" }),
                CellValue::Text(sid) => {
                    let s = wb.strings.get(*sid);
                    push_len_prefixed_str(&mut out, 'S', s);
                }
                CellValue::Error(err) => {
                    out.push('X');
                    out.push_str(err.as_str());
                    out.push(';');
                }
            },
            ExprAst::TextLiteral(s) => push_len_prefixed_str(&mut out, 'S', s),
            ExprAst::OmittedArg => out.push('O'),
            ExprAst::ArrayLiteral(rows) => {
                let r_cnt = rows.len();
                let c_cnt = rows.first().map_or(0, Vec::len);
                out.push('A');
                push_dec_usize(&mut out, r_cnt);
                out.push(',');
                push_dec_usize(&mut out, c_cnt);
                out.push(';');
                for row in rows {
                    for c_idx in 0..c_cnt {
                        match row.get(c_idx) {
                            None | Some(ArrayLiteralItem::Empty) => out.push('E'),
                            Some(ArrayLiteralItem::Number(n)) => {
                                out.push('N');
                                push_hex_u64(&mut out, n.to_bits());
                                out.push(';');
                            }
                            Some(ArrayLiteralItem::Bool(b)) => {
                                out.push_str(if *b { "B1" } else { "B0" });
                            }
                            Some(ArrayLiteralItem::Text(s)) => {
                                push_len_prefixed_str(&mut out, 'S', s);
                            }
                            Some(ArrayLiteralItem::Error(err)) => {
                                out.push('X');
                                out.push_str(err.as_str());
                                out.push(';');
                            }
                        }
                    }
                }
            }
            ExprAst::CellRef(cr) => {
                out.push('C');
                encode_bound_sheet(&mut out, &cr.sheet);
                encode_bound_axis(&mut out, &cr.row);
                encode_bound_axis(&mut out, &cr.col);
                out.push(if cr.spill_range { '1' } else { '0' });
            }
            ExprAst::RangeRef(rr) => {
                out.push('R');
                encode_bound_sheet(&mut out, &rr.sheet);
                encode_bound_axis(&mut out, &rr.r1);
                encode_bound_axis(&mut out, &rr.c1);
                encode_bound_axis(&mut out, &rr.r2);
                encode_bound_axis(&mut out, &rr.c2);
            }
            ExprAst::NameRef(name) => push_len_prefixed_str(&mut out, 'M', name),
            ExprAst::ExternalName { sheet, name } => {
                out.push('Q');
                encode_bound_sheet(&mut out, sheet);
                push_dec_usize(&mut out, name.len());
                out.push(':');
                out.push_str(name);
            }
            ExprAst::StructuredRef(sr) => {
                push_len_prefixed_str(&mut out, 'T', &sr.table_name);
                match sr.table_sheet {
                    Some(sid) => {
                        out.push('1');
                        push_hex_u64(&mut out, sid.0 as u64);
                        out.push(';');
                    }
                    None => out.push('0'),
                }
                match sr.table_id {
                    Some(tid) => {
                        out.push('1');
                        push_hex_u64(&mut out, tid as u64);
                        out.push(';');
                    }
                    None => out.push('0'),
                }
                push_hex_u64(&mut out, sr.item_spec.0 as u64);
                out.push(';');
                match sr.col_start_name.as_deref() {
                    Some(s) => {
                        out.push('1');
                        push_dec_usize(&mut out, s.len());
                        out.push(':');
                        out.push_str(s);
                    }
                    None => out.push('0'),
                }
                match sr.col_start_id {
                    Some(cid) => {
                        out.push('1');
                        push_hex_u64(&mut out, cid.raw());
                        out.push(';');
                    }
                    None => out.push('0'),
                }
                match sr.col_end_name.as_deref() {
                    Some(s) => {
                        out.push('1');
                        push_dec_usize(&mut out, s.len());
                        out.push(':');
                        out.push_str(s);
                    }
                    None => out.push('0'),
                }
                match sr.col_end_id {
                    Some(cid) => {
                        out.push('1');
                        push_hex_u64(&mut out, cid.raw());
                        out.push(';');
                    }
                    None => out.push('0'),
                }
            }
            ExprAst::UnaryOp { op, expr } => {
                out.push('U');
                out.push(encode_unary_op(*op));
                stack.push(expr);
            }
            ExprAst::BinaryOp { op, lhs, rhs } => {
                out.push('K');
                out.push(encode_binary_op(*op));
                stack.push(rhs);
                stack.push(lhs);
            }
            ExprAst::FuncCall { func, args } => match func {
                BuiltinOrLambda::Named(name) => {
                    push_len_prefixed_str(&mut out, 'F', name);
                    push_dec_usize(&mut out, args.len());
                    out.push(';');
                    for arg in args.iter().rev() {
                        stack.push(arg);
                    }
                }
                BuiltinOrLambda::Callee(callee) => {
                    out.push('L');
                    push_dec_usize(&mut out, args.len());
                    out.push(';');
                    for arg in args.iter().rev() {
                        stack.push(arg);
                    }
                    stack.push(callee);
                }
            },
        }
    }

    out
}

fn push_len_prefixed_str(out: &mut String, tag: char, s: &str) {
    out.push(tag);
    push_dec_usize(out, s.len());
    out.push(':');
    out.push_str(s);
}

fn push_dec_usize(out: &mut String, val: usize) {
    let _ = write!(out, "{val}");
}

fn push_hex_u64(out: &mut String, val: u64) {
    let digits = (64 - (val | 1).leading_zeros()).div_ceil(4);
    for shift in (0..digits).rev() {
        out.push(char::from(b"0123456789abcdef"[(val >> (shift * 4) & 0xf) as usize]));
    }
}

fn encode_bound_sheet(out: &mut String, sheet: &BoundSheet) {
    match sheet {
        BoundSheet::Current => out.push('c'),
        BoundSheet::Local(sid) => {
            out.push('l');
            push_hex_u64(out, sid.0 as u64);
            out.push(';');
        }
        BoundSheet::Named(name) => push_len_prefixed_str(out, 'n', name),
        BoundSheet::External(raw) => push_len_prefixed_str(out, 'e', raw),
    }
}

fn encode_bound_axis<Id: StableAxisId>(out: &mut String, axis: &BoundAxis<Id>) {
    match axis {
        BoundAxis::Live { id, absolute } => {
            out.push('i');
            out.push(if *absolute { '1' } else { '0' });
            push_hex_u64(out, id.raw());
            out.push(';');
        }
        BoundAxis::PendingTail(pt) => {
            out.push('p');
            out.push(if pt.absolute { '1' } else { '0' });
            push_hex_u64(out, pt.visual_idx as u64);
            out.push(';');
            match pt.anchor_before {
                Some((aid, aidx)) => {
                    out.push('1');
                    push_hex_u64(out, aid.raw());
                    out.push(';');
                    push_hex_u64(out, aidx as u64);
                    out.push(';');
                }
                None => out.push('0'),
            }
            push_hex_u64(out, pt.base_p0_seq);
            out.push(';');
            push_hex_u64(out, pt.base_epoch);
            out.push(';');
            push_hex_u64(out, pt.base_live_p0 as u64);
            out.push(';');
            push_hex_u64(out, pt.base_other_dead as u64);
            out.push(';');
        }
        BoundAxis::WholeAxis => out.push('w'),
        BoundAxis::Deleted => out.push('d'),
    }
}

const fn encode_unary_op(op: UnaryOp) -> char {
    match op {
        UnaryOp::Plus => '+',
        UnaryOp::Minus => '-',
        UnaryOp::Percent => '%',
        UnaryOp::ImplicitIntersection => '@',
    }
}

const fn decode_unary_op(b: u8) -> Option<UnaryOp> {
    match b {
        b'+' => Some(UnaryOp::Plus),
        b'-' => Some(UnaryOp::Minus),
        b'%' => Some(UnaryOp::Percent),
        b'@' => Some(UnaryOp::ImplicitIntersection),
        _ => None,
    }
}

const fn encode_binary_op(op: BinaryOp) -> char {
    match op {
        BinaryOp::Range => ':',
        BinaryOp::Intersect => 'i',
        BinaryOp::Union => 'u',
        BinaryOp::Pow => '^',
        BinaryOp::Mul => '*',
        BinaryOp::Div => '/',
        BinaryOp::Add => '+',
        BinaryOp::Sub => '-',
        BinaryOp::Concat => '&',
        BinaryOp::Eq => '=',
        BinaryOp::Ne => 'n',
        BinaryOp::Lt => '<',
        BinaryOp::Le => 'l',
        BinaryOp::Gt => '>',
        BinaryOp::Ge => 'g',
    }
}

const fn decode_binary_op(b: u8) -> Option<BinaryOp> {
    match b {
        b':' => Some(BinaryOp::Range),
        b'i' => Some(BinaryOp::Intersect),
        b'u' => Some(BinaryOp::Union),
        b'^' => Some(BinaryOp::Pow),
        b'*' => Some(BinaryOp::Mul),
        b'/' => Some(BinaryOp::Div),
        b'+' => Some(BinaryOp::Add),
        b'-' => Some(BinaryOp::Sub),
        b'&' => Some(BinaryOp::Concat),
        b'=' => Some(BinaryOp::Eq),
        b'n' => Some(BinaryOp::Ne),
        b'<' => Some(BinaryOp::Lt),
        b'l' => Some(BinaryOp::Le),
        b'>' => Some(BinaryOp::Gt),
        b'g' => Some(BinaryOp::Ge),
        _ => None,
    }
}

/* ============================================================================
 * 2. Iterative Decoder (`\x1fRSF1:...` -> `Option<ExprAst>`)
 * ============================================================================ */

enum DecTask {
    ParseNode,
    BuildUnary(UnaryOp),
    BuildBinary(BinaryOp),
    BuildNamedCall(Box<str>, usize),
    BuildCalleeCall(usize),
}

struct Decoder<'a> {
    src: &'a str,
    bytes: &'a [u8],
    pos: usize,
}

impl<'a> Decoder<'a> {
    fn new(src: &'a str) -> Self {
        Self {
            src,
            bytes: src.as_bytes(),
            pos: 0,
        }
    }

    #[inline]
    fn remaining(&self) -> usize {
        self.bytes.len().saturating_sub(self.pos)
    }

    #[inline]
    fn next_byte(&mut self) -> Option<u8> {
        let b = *self.bytes.get(self.pos)?;
        self.pos += 1;
        Some(b)
    }

    fn read_bool_flag(&mut self) -> Option<bool> {
        match self.next_byte()? {
            b'0' => Some(false),
            b'1' => Some(true),
            _ => None,
        }
    }

    fn read_dec_usize_until(&mut self, term: u8) -> Option<usize> {
        let start = self.pos;
        let mut acc: usize = 0;
        while let Some(&b) = self.bytes.get(self.pos) {
            if b == term {
                if self.pos == start {
                    return None;
                }
                self.pos += 1;
                return Some(acc);
            }
            if !b.is_ascii_digit() {
                return None;
            }
            acc = acc.checked_mul(10)?.checked_add((b - b'0') as usize)?;
            self.pos += 1;
        }
        None
    }

    fn read_hex_u64_until(&mut self, term: u8) -> Option<u64> {
        let start = self.pos;
        let mut acc: u64 = 0;
        while let Some(&b) = self.bytes.get(self.pos) {
            if b == term {
                if self.pos == start {
                    return None;
                }
                self.pos += 1;
                return Some(acc);
            }
            let digit = match b {
                b'0'..=b'9' => (b - b'0') as u64,
                b'a'..=b'f' => (b - b'a' + 10) as u64,
                b'A'..=b'F' => (b - b'A' + 10) as u64,
                _ => return None,
            };
            acc = acc.checked_shl(4)?.checked_add(digit)?;
            self.pos += 1;
        }
        None
    }

    fn read_len_prefixed_str(&mut self) -> Option<&'a str> {
        let byte_len = self.read_dec_usize_until(b':')?;
        let end = self.pos.checked_add(byte_len)?;
        if end > self.bytes.len() {
            return None;
        }
        let sub = self.src.get(self.pos..end)?;
        self.pos = end;
        Some(sub)
    }

    fn read_error_until_semi(&mut self) -> Option<CellError> {
        let start = self.pos;
        while let Some(&b) = self.bytes.get(self.pos) {
            if b == b';' {
                let slice = self.src.get(start..self.pos)?;
                self.pos += 1;
                return CellError::parse(slice);
            }
            self.pos += 1;
        }
        None
    }

    fn read_bound_sheet(&mut self, remaining_str_bytes: &mut usize) -> Option<BoundSheet> {
        match self.next_byte()? {
            b'c' => Some(BoundSheet::Current),
            b'l' => {
                let raw = self.read_hex_u64_until(b';')?;
                let id = u16::try_from(raw).ok()?;
                Some(BoundSheet::Local(SheetId(id)))
            }
            b'n' => {
                let name = self.read_len_prefixed_str()?;
                consume_budget(remaining_str_bytes, name.len())?;
                Some(BoundSheet::Named(name.into()))
            }
            b'e' => {
                let raw = self.read_len_prefixed_str()?;
                consume_budget(remaining_str_bytes, raw.len())?;
                Some(BoundSheet::External(raw.into()))
            }
            _ => None,
        }
    }

    fn read_bound_axis<Id: StableAxisId>(&mut self) -> Option<BoundAxis<Id>> {
        match self.next_byte()? {
            b'i' => {
                let absolute = self.read_bool_flag()?;
                let raw = self.read_hex_u64_until(b';')?;
                let p24 = ((raw >> 40) & 0x00FF_FFFF) as u32;
                let seq40 = raw & 0x0000_00FF_FFFF_FFFF;
                Some(BoundAxis::Live {
                    id: Id::from_peer_seq(p24, seq40),
                    absolute,
                })
            }
            b'p' => {
                let absolute = self.read_bool_flag()?;
                let visual_idx = u32::try_from(self.read_hex_u64_until(b';')?).ok()?;
                let has_anchor = self.read_bool_flag()?;
                let anchor_before = if has_anchor {
                    let raw = self.read_hex_u64_until(b';')?;
                    let p24 = ((raw >> 40) & 0x00FF_FFFF) as u32;
                    let seq40 = raw & 0x0000_00FF_FFFF_FFFF;
                    let old_idx = u32::try_from(self.read_hex_u64_until(b';')?).ok()?;
                    Some((Id::from_peer_seq(p24, seq40), old_idx))
                } else {
                    None
                };
                let base_p0_seq = self.read_hex_u64_until(b';')?;
                let base_epoch = self.read_hex_u64_until(b';')?;
                let base_live_p0 = u32::try_from(self.read_hex_u64_until(b';')?).ok()?;
                let base_other_dead = u32::try_from(self.read_hex_u64_until(b';')?).ok()?;
                Some(BoundAxis::pending_tail(
                    visual_idx,
                    anchor_before,
                    base_p0_seq,
                    base_epoch,
                    base_live_p0,
                    base_other_dead,
                    absolute,
                ))
            }
            b'w' => Some(BoundAxis::WholeAxis),
            b'd' => Some(BoundAxis::Deleted),
            _ => None,
        }
    }

    fn read_array_item(&mut self, remaining_str_bytes: &mut usize) -> Option<ArrayLiteralItem> {
        match self.next_byte()? {
            b'E' => Some(ArrayLiteralItem::Empty),
            b'N' => {
                let bits = self.read_hex_u64_until(b';')?;
                Some(ArrayLiteralItem::Number(f64::from_bits(bits)))
            }
            b'B' => Some(ArrayLiteralItem::Bool(self.read_bool_flag()?)),
            b'S' => {
                let s = self.read_len_prefixed_str()?;
                consume_budget(remaining_str_bytes, s.len())?;
                Some(ArrayLiteralItem::Text(s.into()))
            }
            b'X' => Some(ArrayLiteralItem::Error(self.read_error_until_semi()?)),
            _ => None,
        }
    }
}

#[inline]
fn consume_budget(budget: &mut usize, cost: usize) -> Option<()> {
    *budget = budget.checked_sub(cost)?;
    Some(())
}

/// Decodes a [`CRDT_FORMULA_PREFIX`]-tagged string back into a `StableId`-anchored [`ExprAst`].
///
/// Enforces a unified pre-allocation step/element budget (`MAX_DECODE_STEPS`), exact remaining-byte
/// floor invariants across pending parse tasks, non-empty array dimensions (`r_cnt > 0 && c_cnt > 0`),
/// and bounded payload/string sizes so malicious CRDT deltas never amplify memory or trap on `wasm32`.
#[must_use]
pub fn decode_anchored_formula(encoded: &str) -> Option<ExprAst> {
    if encoded.len() > MAX_ENCODED_FORMULA_BYTES {
        return None;
    }
    let body = encoded.strip_prefix(CRDT_FORMULA_PREFIX)?;
    if body.is_empty() {
        return None;
    }
    let mut dec = Decoder::new(body);
    let mut remaining_budget = MAX_DECODE_STEPS;
    let mut remaining_str_bytes = MAX_DECODE_STRING_BYTES;
    consume_budget(&mut remaining_budget, 1)?;
    let mut tasks = Vec::with_capacity(16);
    tasks.push(DecTask::ParseNode);
    let mut pending_parse_nodes = 1usize;
    let mut vals: Vec<ExprAst> = Vec::with_capacity(16);

    while let Some(task) = tasks.pop() {
        match task {
            DecTask::ParseNode => {
                pending_parse_nodes = pending_parse_nodes.checked_sub(1)?;
                match dec.next_byte()? {
                    b'E' => vals.push(ExprAst::Literal(CellValue::Empty)),
                    b'N' => {
                        let bits = dec.read_hex_u64_until(b';')?;
                        vals.push(ExprAst::Literal(CellValue::Number(f64::from_bits(bits))));
                    }
                    b'B' => {
                        let b = dec.read_bool_flag()?;
                        vals.push(ExprAst::Literal(CellValue::Bool(b)));
                    }
                    b'X' => {
                        let err = dec.read_error_until_semi()?;
                        vals.push(ExprAst::Literal(CellValue::Error(err)));
                    }
                    b'S' => {
                        let s = dec.read_len_prefixed_str()?;
                        consume_budget(&mut remaining_str_bytes, s.len())?;
                        vals.push(ExprAst::TextLiteral(s.into()));
                    }
                    b'O' => vals.push(ExprAst::OmittedArg),
                    b'A' => {
                        let r_cnt = dec.read_dec_usize_until(b',')?;
                        let c_cnt = dec.read_dec_usize_until(b';')?;
                        if r_cnt == 0 || c_cnt == 0 {
                            return None;
                        }
                        let total = r_cnt.checked_mul(c_cnt)?;
                        if total.checked_add(pending_parse_nodes)? > dec.remaining() {
                            return None;
                        }
                        let alloc_cost = total.checked_add(r_cnt)?;
                        consume_budget(&mut remaining_budget, alloc_cost)?;
                        let mut rows = Vec::with_capacity(r_cnt);
                        for _ in 0..r_cnt {
                            let mut row = Vec::with_capacity(c_cnt);
                            for _ in 0..c_cnt {
                                row.push(dec.read_array_item(&mut remaining_str_bytes)?);
                            }
                            rows.push(row);
                        }
                        vals.push(ExprAst::ArrayLiteral(rows));
                    }
                    b'C' => {
                        let sheet = dec.read_bound_sheet(&mut remaining_str_bytes)?;
                        let row = dec.read_bound_axis::<RowId>()?;
                        let col = dec.read_bound_axis::<ColId>()?;
                        let spill_range = dec.read_bool_flag()?;
                        vals.push(ExprAst::CellRef(Box::new(crate::ast::CellRefNode {
                            sheet,
                            row,
                            col,
                            spill_range,
                        })));
                    }
                    b'R' => {
                        let sheet = dec.read_bound_sheet(&mut remaining_str_bytes)?;
                        let r1 = dec.read_bound_axis::<RowId>()?;
                        let c1 = dec.read_bound_axis::<ColId>()?;
                        let r2 = dec.read_bound_axis::<RowId>()?;
                        let c2 = dec.read_bound_axis::<ColId>()?;
                        vals.push(ExprAst::RangeRef(Box::new(crate::ast::RangeRefNode {
                            sheet,
                            r1,
                            c1,
                            r2,
                            c2,
                            row_witness: AxisSpanWitness::default(),
                            col_witness: AxisSpanWitness::default(),
                        })));
                    }
                    b'M' => {
                        let name = dec.read_len_prefixed_str()?;
                        consume_budget(&mut remaining_str_bytes, name.len())?;
                        vals.push(ExprAst::NameRef(name.into()));
                    }
                    b'Q' => {
                        let sheet = dec.read_bound_sheet(&mut remaining_str_bytes)?;
                        let name = dec.read_len_prefixed_str()?;
                        consume_budget(&mut remaining_str_bytes, name.len())?;
                        vals.push(ExprAst::ExternalName {
                            sheet,
                            name: name.into(),
                        });
                    }
                    b'T' => {
                        let table_name = dec.read_len_prefixed_str()?;
                        consume_budget(&mut remaining_str_bytes, table_name.len())?;
                        let table_sheet = if dec.read_bool_flag()? {
                            let raw = dec.read_hex_u64_until(b';')?;
                            Some(SheetId(u16::try_from(raw).ok()?))
                        } else {
                            None
                        };
                        let table_id = if dec.read_bool_flag()? {
                            let raw = dec.read_hex_u64_until(b';')?;
                            Some(u32::try_from(raw).ok()?)
                        } else {
                            None
                        };
                        let item_spec_raw = dec.read_hex_u64_until(b';')?;
                        let item_spec = StructuredItemSpec(u8::try_from(item_spec_raw).ok()?);
                        let col_start_name = if dec.read_bool_flag()? {
                            let s = dec.read_len_prefixed_str()?;
                            consume_budget(&mut remaining_str_bytes, s.len())?;
                            Some(s.into())
                        } else {
                            None
                        };
                        let col_start_id = if dec.read_bool_flag()? {
                            Some(ColId(dec.read_hex_u64_until(b';')?))
                        } else {
                            None
                        };
                        let col_end_name = if dec.read_bool_flag()? {
                            let s = dec.read_len_prefixed_str()?;
                            consume_budget(&mut remaining_str_bytes, s.len())?;
                            Some(s.into())
                        } else {
                            None
                        };
                        let col_end_id = if dec.read_bool_flag()? {
                            Some(ColId(dec.read_hex_u64_until(b';')?))
                        } else {
                            None
                        };
                        vals.push(ExprAst::StructuredRef(Box::new(
                            crate::ast::StructuredRefNode {
                                table_name: table_name.into(),
                                table_sheet,
                                table_id,
                                item_spec,
                                col_start_name,
                                col_start_id,
                                col_end_name,
                                col_end_id,
                            },
                        )));
                    }
                    b'U' => {
                        let op = decode_unary_op(dec.next_byte()?)?;
                        let next_pending = pending_parse_nodes.checked_add(1)?;
                        if next_pending > dec.remaining() {
                            return None;
                        }
                        consume_budget(&mut remaining_budget, 2)?;
                        pending_parse_nodes = next_pending;
                        tasks.push(DecTask::BuildUnary(op));
                        tasks.push(DecTask::ParseNode);
                    }
                    b'K' => {
                        let op = decode_binary_op(dec.next_byte()?)?;
                        let next_pending = pending_parse_nodes.checked_add(2)?;
                        if next_pending > dec.remaining() {
                            return None;
                        }
                        consume_budget(&mut remaining_budget, 3)?;
                        pending_parse_nodes = next_pending;
                        tasks.push(DecTask::BuildBinary(op));
                        tasks.push(DecTask::ParseNode);
                        tasks.push(DecTask::ParseNode);
                    }
                    b'F' => {
                        let raw_name = dec.read_len_prefixed_str()?;
                        consume_budget(&mut remaining_str_bytes, raw_name.len())?;
                        let arity = dec.read_dec_usize_until(b';')?;
                        let next_pending = pending_parse_nodes.checked_add(arity)?;
                        if next_pending > dec.remaining() {
                            return None;
                        }
                        let task_cost = arity.checked_add(1)?;
                        consume_budget(&mut remaining_budget, task_cost)?;
                        pending_parse_nodes = next_pending;
                        let name: Box<str> = raw_name.into();
                        tasks.push(DecTask::BuildNamedCall(name, arity));
                        for _ in 0..arity {
                            tasks.push(DecTask::ParseNode);
                        }
                    }
                    b'L' => {
                        let arity = dec.read_dec_usize_until(b';')?;
                        let child_nodes = arity.checked_add(1)?;
                        let next_pending = pending_parse_nodes.checked_add(child_nodes)?;
                        if next_pending > dec.remaining() {
                            return None;
                        }
                        let task_cost = child_nodes.checked_add(1)?;
                        consume_budget(&mut remaining_budget, task_cost)?;
                        pending_parse_nodes = next_pending;
                        tasks.push(DecTask::BuildCalleeCall(arity));
                        for _ in 0..arity {
                            tasks.push(DecTask::ParseNode);
                        }
                        tasks.push(DecTask::ParseNode);
                    }
                    _ => return None,
                }
            }
            DecTask::BuildUnary(op) => {
                let expr = vals.pop()?;
                vals.push(ExprAst::UnaryOp {
                    op,
                    expr: Box::new(expr),
                });
            }
            DecTask::BuildBinary(op) => {
                let rhs = vals.pop()?;
                let lhs = vals.pop()?;
                vals.push(ExprAst::BinaryOp {
                    op,
                    lhs: Box::new(lhs),
                    rhs: Box::new(rhs),
                });
            }
            DecTask::BuildNamedCall(name, arity) => {
                if vals.len() < arity {
                    return None;
                }
                let args = vals.split_off(vals.len() - arity);
                vals.push(ExprAst::FuncCall {
                    func: BuiltinOrLambda::Named(name),
                    args,
                });
            }
            DecTask::BuildCalleeCall(arity) => {
                if vals.len() < arity.checked_add(1)? {
                    return None;
                }
                let args = vals.split_off(vals.len() - arity);
                let callee = vals.pop()?;
                vals.push(ExprAst::FuncCall {
                    func: BuiltinOrLambda::Callee(Box::new(callee)),
                    args,
                });
            }
        }
    }

    if pending_parse_nodes == 0 && dec.pos == dec.bytes.len() && vals.len() == 1 {
        vals.pop()
    } else {
        None
    }
}

/* ============================================================================
 * 3. Causal `(FracKey, StableAxisId)` Projection & `PendingTail` Upgrade
 * ============================================================================ */

fn resolve_target_sheet_id(wb: &Workbook, owner_sheet: SheetId, sheet: &BoundSheet) -> Option<SheetId> {
    match sheet {
        BoundSheet::Current => Some(owner_sheet),
        BoundSheet::Local(sid) => wb.sheet(*sid).map(|s| s.id),
        BoundSheet::Named(name) => wb.sheet_id_by_name(name),
        BoundSheet::External(_) => None,
    }
}

/// Iteratively collects `(SheetId, min_rows, min_cols)` needed to pre-materialize any
/// `BoundAxis::PendingTail` coordinates in `root` within `(MAX_EAGER_FORMULA_TAIL_ROWS, EXCEL_MAX_COLS)`.
#[must_use]
pub fn collect_pending_tail_grid_expansion(
    wb: &Workbook,
    owner_sheet: SheetId,
    root: &ExprAst,
) -> Vec<(SheetId, u32, u32)> {
    let mut out: Vec<(SheetId, u32, u32)> = Vec::new();
    let mut record = |sid: SheetId, need_r: u32, need_c: u32| {
        if need_r == 0 && need_c == 0 {
            return;
        }
        if let Some(entry) = out.iter_mut().find(|(s, _, _)| *s == sid) {
            entry.1 = entry.1.max(need_r);
            entry.2 = entry.2.max(need_c);
        } else {
            out.push((sid, need_r, need_c));
        }
    };

    let mut stack = walk_from(root);
    while let Some(node) = stack.pop() {
        match node {
            ExprAst::CellRef(cr) => {
                let Some(sid) = resolve_target_sheet_id(wb, owner_sheet, &cr.sheet) else {
                    continue;
                };
                let Some(st) = wb.sheet(sid) else {
                    continue;
                };
                let mut need_r = 0u32;
                let mut need_c = 0u32;
                if matches!(cr.row, BoundAxis::PendingTail(_)) {
                    if let Some((vr, _)) = cr.row.resolve_index(Some(&st.rows), EXCEL_MAX_ROWS) {
                        if vr < MAX_EAGER_FORMULA_TAIL_ROWS && vr + 1 > st.rows.len() {
                            need_r = vr + 1;
                        }
                    }
                }
                if matches!(cr.col, BoundAxis::PendingTail(_)) {
                    if let Some((vc, _)) = cr.col.resolve_index(Some(&st.cols), EXCEL_MAX_COLS) {
                        if vc < MAX_EAGER_FORMULA_TAIL_COLS && vc + 1 > st.cols.len() {
                            need_c = vc + 1;
                        }
                    }
                }
                record(sid, need_r, need_c);
            }
            ExprAst::RangeRef(rr) => {
                let Some(sid) = resolve_target_sheet_id(wb, owner_sheet, &rr.sheet) else {
                    continue;
                };
                let Some(st) = wb.sheet(sid) else {
                    continue;
                };
                let mut need_r = 0u32;
                let mut need_c = 0u32;
                for r in [&rr.r1, &rr.r2] {
                    if matches!(r, BoundAxis::PendingTail(_)) {
                        if let Some((vr, _)) = r.resolve_index(Some(&st.rows), EXCEL_MAX_ROWS) {
                            if vr < MAX_EAGER_FORMULA_TAIL_ROWS && vr + 1 > st.rows.len() {
                                need_r = need_r.max(vr + 1);
                            }
                        }
                    }
                }
                for c in [&rr.c1, &rr.c2] {
                    if matches!(c, BoundAxis::PendingTail(_)) {
                        if let Some((vc, _)) = c.resolve_index(Some(&st.cols), EXCEL_MAX_COLS) {
                            if vc < MAX_EAGER_FORMULA_TAIL_COLS && vc + 1 > st.cols.len() {
                                need_c = need_c.max(vc + 1);
                            }
                        }
                    }
                }
                record(sid, need_r, need_c);
            }
            ExprAst::UnaryOp { expr, .. } => stack.push(expr),
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                stack.push(rhs);
                stack.push(lhs);
            }
            ExprAst::FuncCall { func, args } => {
                if let BuiltinOrLambda::Callee(c) = func {
                    stack.push(c);
                }
                for arg in args {
                    stack.push(arg);
                }
            }
            _ => {}
        }
    }
    out
}

/// Helper upgrading or re-anchoring a single `BoundAxis` on `axis`:
/// - When `just_attached_named_sheet` is `true` and `bound` was captured against a non-existent
///   sheet (`anchor_before: None, base_p0_seq: 0`), binds its literal `visual_idx` directly
///   against the newly created sheet's axis (either upgrading immediately to `Live` if registered,
///   or capturing `anchor_before` at the end of the new sheet's initial grid so initial viewport
///   rows/cols are never mistaken for pre-formula insertions).
/// - Otherwise upgrades `PendingTail` to `BoundAxis::Live { id, absolute }` once `axis` covers
///   the resolved visual index and `id` is registered.
fn try_upgrade_axis_with_reg<Id: StableAxisId>(
    bound: &mut BoundAxis<Id>,
    axis: &rspreadsheet_model::AxisIndex<Id>,
    max_limit: u32,
    just_attached_named_sheet: bool,
    is_registered: impl Fn(Id) -> bool,
) -> bool {
    if just_attached_named_sheet {
        if let BoundAxis::PendingTail(pt) = bound {
            if pt.anchor_before.is_none() && pt.base_p0_seq == 0 {
                let visual_idx = pt.visual_idx;
                let absolute = pt.absolute;
                if let Some(id) = axis.id_at(visual_idx) {
                    if is_registered(id) {
                        *bound = BoundAxis::Live { id, absolute };
                        return true;
                    }
                }
                let rebound = BoundAxis::bind_on_axis(Some(axis), visual_idx, absolute, max_limit);
                if *bound != rebound {
                    *bound = rebound;
                    return true;
                }
                return false;
            }
        }
    }

    if matches!(bound, BoundAxis::PendingTail(_)) {
        if let Some((v_idx, absolute)) = bound.resolve_index(Some(axis), max_limit) {
            if let Some(id) = axis.id_at(v_idx) {
                if is_registered(id) {
                    *bound = BoundAxis::Live { id, absolute };
                    return true;
                }
            }
        }
    }
    false
}

/// Iteratively upgrades any `BoundAxis::PendingTail` (and `BoundSheet::Named` whose target sheet
/// now exists) in `root` to `BoundAxis::Live { id, absolute }` once the target sheet's live axis
/// covers the resolved index (and, when `collab` is `Some`, once `id` is registered in `collab`).
///
/// Returns `true` if at least one coordinate or sheet binding in `root` was upgraded.
pub fn upgrade_anchored_ast_pending_tails(
    wb: &Workbook,
    #[cfg(feature = "collab")] collab: Option<&CollabReplica>,
    owner_sheet: SheetId,
    root: &mut ExprAst,
) -> bool {
    let mut changed = false;
    let mut stack = walk_from(root);
    while let Some(node) = stack.pop() {
        match node {
            ExprAst::CellRef(cr) => {
                let mut attached_named = false;
                if let BoundSheet::Named(ref name) = cr.sheet {
                    if let Some(sid) = wb.sheet_id_by_name(name) {
                        cr.sheet = BoundSheet::Local(sid);
                        attached_named = true;
                        changed = true;
                    }
                }
                if let Some(sid) = resolve_target_sheet_id(wb, owner_sheet, &cr.sheet) {
                    if let Some(st) = wb.sheet(sid) {
                        if try_upgrade_axis_with_reg(
                            &mut cr.row,
                            &st.rows,
                            EXCEL_MAX_ROWS,
                            attached_named,
                            |id| {
                                #[cfg(feature = "collab")]
                                {
                                    collab.map_or(true, |rep| rep.row_frackey(sid, id).is_some())
                                }
                                #[cfg(not(feature = "collab"))]
                                {
                                    let _ = id;
                                    true
                                }
                            },
                        ) {
                            changed = true;
                        }
                        if try_upgrade_axis_with_reg(
                            &mut cr.col,
                            &st.cols,
                            EXCEL_MAX_COLS,
                            attached_named,
                            |id| {
                                #[cfg(feature = "collab")]
                                {
                                    collab.map_or(true, |rep| rep.col_frackey(sid, id).is_some())
                                }
                                #[cfg(not(feature = "collab"))]
                                {
                                    let _ = id;
                                    true
                                }
                            },
                        ) {
                            changed = true;
                        }
                    }
                }
            }
            ExprAst::RangeRef(rr) => {
                let mut attached_named = false;
                if let BoundSheet::Named(ref name) = rr.sheet {
                    if let Some(sid) = wb.sheet_id_by_name(name) {
                        rr.sheet = BoundSheet::Local(sid);
                        attached_named = true;
                        changed = true;
                    }
                }
                if let Some(sid) = resolve_target_sheet_id(wb, owner_sheet, &rr.sheet) {
                    if let Some(st) = wb.sheet(sid) {
                        for r in [&mut rr.r1, &mut rr.r2] {
                            if try_upgrade_axis_with_reg(
                                r,
                                &st.rows,
                                EXCEL_MAX_ROWS,
                                attached_named,
                                |id| {
                                    #[cfg(feature = "collab")]
                                    {
                                        collab
                                            .map_or(true, |rep| rep.row_frackey(sid, id).is_some())
                                    }
                                    #[cfg(not(feature = "collab"))]
                                    {
                                        let _ = id;
                                        true
                                    }
                                },
                            ) {
                                changed = true;
                            }
                        }
                        for c in [&mut rr.c1, &mut rr.c2] {
                            if try_upgrade_axis_with_reg(
                                c,
                                &st.cols,
                                EXCEL_MAX_COLS,
                                attached_named,
                                |id| {
                                    #[cfg(feature = "collab")]
                                    {
                                        collab
                                            .map_or(true, |rep| rep.col_frackey(sid, id).is_some())
                                    }
                                    #[cfg(not(feature = "collab"))]
                                    {
                                        let _ = id;
                                        true
                                    }
                                },
                            ) {
                                changed = true;
                            }
                        }
                    }
                }
            }
            ExprAst::UnaryOp { expr, .. } => stack.push(expr),
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                stack.push(rhs);
                stack.push(lhs);
            }
            ExprAst::FuncCall { func, args } => {
                if let BuiltinOrLambda::Callee(c) = func {
                    stack.push(c);
                }
                for arg in args {
                    stack.push(arg);
                }
            }
            _ => {}
        }
    }
    changed
}

/// Collects any `(SheetId, Option<RowId>, Option<ColId>)` referenced via `BoundAxis::Live` in `root`
/// that exist on `wb` (e.g. from local `ensure_grid_size`) but have not yet been registered in `collab`,
/// so the caller can register those tail axes before exporting deltas.
#[cfg(feature = "collab")]
#[must_use]
pub fn find_unregistered_live_axes(
    wb: &Workbook,
    collab: &CollabReplica,
    owner_sheet: SheetId,
    root: &ExprAst,
) -> Vec<(SheetId, Option<RowId>, Option<ColId>)> {
    let mut out: Vec<(SheetId, Option<RowId>, Option<ColId>)> = Vec::new();
    let mut record = |sid: SheetId, r_opt: Option<RowId>, c_opt: Option<ColId>| {
        if r_opt.is_none() && c_opt.is_none() {
            return;
        }
        if let Some(entry) = out.iter_mut().find(|(s, _, _)| *s == sid) {
            if r_opt.is_some() {
                entry.1 = r_opt;
            }
            if c_opt.is_some() {
                entry.2 = c_opt;
            }
        } else {
            out.push((sid, r_opt, c_opt));
        }
    };

    let mut stack = walk_from(root);
    while let Some(node) = stack.pop() {
        match node {
            ExprAst::CellRef(cr) => {
                if let Some(sid) = resolve_target_sheet_id(wb, owner_sheet, &cr.sheet) {
                    if let Some(st) = wb.sheet(sid) {
                        let miss_r = match &cr.row {
                            BoundAxis::Live { id, .. }
                                if st.rows.contains(*id)
                                    && collab.row_frackey(sid, *id).is_none() =>
                            {
                                Some(*id)
                            }
                            _ => None,
                        };
                        let miss_c = match &cr.col {
                            BoundAxis::Live { id, .. }
                                if st.cols.contains(*id)
                                    && collab.col_frackey(sid, *id).is_none() =>
                            {
                                Some(*id)
                            }
                            _ => None,
                        };
                        record(sid, miss_r, miss_c);
                    }
                }
            }
            ExprAst::RangeRef(rr) => {
                if let Some(sid) = resolve_target_sheet_id(wb, owner_sheet, &rr.sheet) {
                    if let Some(st) = wb.sheet(sid) {
                        for r in [&rr.r1, &rr.r2] {
                            if let BoundAxis::Live { id, .. } = r {
                                if st.rows.contains(*id) && collab.row_frackey(sid, *id).is_none() {
                                    record(sid, Some(*id), None);
                                }
                            }
                        }
                        for c in [&rr.c1, &rr.c2] {
                            if let BoundAxis::Live { id, .. } = c {
                                if st.cols.contains(*id) && collab.col_frackey(sid, *id).is_none() {
                                    record(sid, None, Some(*id));
                                }
                            }
                        }
                    }
                }
            }
            ExprAst::UnaryOp { expr, .. } => stack.push(expr),
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                stack.push(rhs);
                stack.push(lhs);
            }
            ExprAst::FuncCall { func, args } => {
                if let BuiltinOrLambda::Callee(c) = func {
                    stack.push(c);
                }
                for arg in args {
                    stack.push(arg);
                }
            }
            _ => {}
        }
    }
    out
}

/// Initial row count minted by `WorkbookEngine::add_sheet` when creating a new worksheet in CRDT mode.
#[cfg(feature = "collab")]
const INITIAL_ADDED_SHEET_ROWS: usize = 100;
/// Initial column count minted by `WorkbookEngine::add_sheet` when creating a new worksheet in CRDT mode.
#[cfg(feature = "collab")]
const INITIAL_ADDED_SHEET_COLS: usize = 26;

#[cfg(feature = "collab")]
#[inline]
fn axis_owner_peer32<Id: StableAxisId>(id: Id) -> (u32, u64) {
    let p24 = id.peer_id() & 0x00FF_FFFF;
    let seq40 = id.seq();
    let hi8 = ((seq40 >> 32) & 0xFF) as u32;
    let owner_peer32 = p24 | (hi8 << 24);
    let seq32 = seq40 & 0xFFFF_FFFF;
    (owner_peer32, seq32)
}

#[cfg(feature = "collab")]
fn probe_max_registered_peer0_seq<Id: StableAxisId>(
    live_prefix: &[Id],
    max_limit: u32,
    is_registered: impl Fn(Id) -> bool,
) -> (u64, u64) {
    let mut max_live_p0 = 0u64;
    for &id in live_prefix {
        if id.peer_id() == 0 {
            let s = id.seq();
            if s > max_live_p0 {
                max_live_p0 = s;
            }
        }
    }

    let bound = max_limit as u64;
    let next_cand = max_live_p0.saturating_add(1);
    if next_cand > bound || !is_registered(Id::from_peer_seq(0, next_cand)) {
        return (max_live_p0, max_live_p0);
    }

    let mut lo = next_cand;
    let mut step = 1u64;
    let mut hi_excl = loop {
        let probe = lo.saturating_add(step);
        if probe > bound {
            break bound.saturating_add(1);
        }
        if is_registered(Id::from_peer_seq(0, probe)) {
            lo = probe;
            step = step.saturating_mul(2);
        } else {
            break probe;
        }
    };

    while lo.saturating_add(1) < hi_excl {
        let mid = lo + (hi_excl - lo) / 2;
        if mid <= bound && is_registered(Id::from_peer_seq(0, mid)) {
            lo = mid;
        } else {
            hi_excl = mid;
        }
    }
    (max_live_p0, lo)
}

/// Synchronizes every live worksheet's `peer_id == 0` sequence watermark on `wb` past all
/// tombstoned `peer_id == 0` `RowId`/`ColId` entries retained in `collab`, ensuring subsequent
/// `ensure_cell_ids` / `ensure_grid_size` expansions never reuse a tombstoned CRDT axis ID and
/// ensuring new `PendingTail` captures record the exact `base_p0_seq` watermark.
#[cfg(feature = "collab")]
pub fn sync_wb_axis_watermarks_with_collab(wb: &mut Workbook, collab: &CollabReplica) {
    for sheet in &mut wb.sheets {
        let sid = sheet.id;
        let row_reg_len = sheet
            .rows
            .as_slice()
            .partition_point(|&rid| collab.row_frackey(sid, rid).is_some());
        let (max_live_r, max_reg_r) = probe_max_registered_peer0_seq(
            &sheet.rows.as_slice()[..row_reg_len],
            EXCEL_MAX_ROWS,
            |rid| collab.row_frackey(sid, rid).is_some(),
        );
        if max_reg_r > max_live_r {
            let sentinel = RowId::new(0, max_reg_r);
            if !sheet.rows.contains(sentinel) {
                let end = sheet.rows.len();
                sheet.rows.insert_with_id(end, sentinel);
                let _ = sheet.rows.remove_id(sentinel);
            }
        }

        let col_reg_len = sheet
            .cols
            .as_slice()
            .partition_point(|&cid| collab.col_frackey(sid, cid).is_some());
        let (max_live_c, max_reg_c) = probe_max_registered_peer0_seq(
            &sheet.cols.as_slice()[..col_reg_len],
            EXCEL_MAX_COLS,
            |cid| collab.col_frackey(sid, cid).is_some(),
        );
        if max_reg_c > max_live_c {
            let sentinel = ColId::new(0, max_reg_c);
            if !sheet.cols.contains(sentinel) {
                let end = sheet.cols.len();
                sheet.cols.insert_with_id(end, sentinel);
                let _ = sheet.cols.remove_id(sentinel);
            }
        }
    }
}

#[cfg(feature = "collab")]
fn pin_projected_axis_at<Id: StableAxisId>(
    axis: &rspreadsheet_model::AxisIndex<Id>,
    visual_idx: u32,
    absolute: bool,
    max_limit: u32,
) -> BoundAxis<Id> {
    if visual_idx >= max_limit {
        return BoundAxis::Deleted;
    }
    if let Some(id) = axis.id_at(visual_idx) {
        return BoundAxis::Live { id, absolute };
    }
    let anchor_before = if axis.is_empty() {
        None
    } else {
        let last_idx = axis.len() - 1;
        axis.id_at(last_idx).map(|id| (id, last_idx))
    };
    BoundAxis::pending_tail(
        visual_idx,
        anchor_before,
        u64::MAX,
        axis.layout_epoch(),
        0,
        0,
        absolute,
    )
}

#[cfg(feature = "collab")]
type NamedSheetInitialAxesMap = HashMap<SheetId, (Vec<RowId>, Vec<ColId>)>;

#[cfg(feature = "collab")]
fn extract_all_named_sheet_initial_axes_from_snap(
    snap: &CompactedState,
) -> NamedSheetInitialAxesMap {
    let mut map = HashMap::new();

    for (&sid, sc) in &snap.sheets {
        let creator_peer32 = sc.created_by().0.peer_id;
        if creator_peer32 == BOOTSTRAP_PEER_ID {
            map.insert(sid, (Vec::new(), Vec::new()));
            continue;
        }

        let mut creator_cols: Vec<(u64, ColId)> = sc
            .cols
            .keys()
            .filter_map(|&cid| {
                let (owner, seq32) = axis_owner_peer32(cid);
                (owner == creator_peer32).then_some((seq32, cid))
            })
            .collect();
        creator_cols.compact_sort_by_key(|&(seq32, _)| seq32);
        let first_col_seq32 = creator_cols.first().map(|&(seq32, _)| seq32);

        let mut creator_rows: Vec<(u64, RowId)> = sc
            .rows
            .keys()
            .filter_map(|&rid| {
                let (owner, seq32) = axis_owner_peer32(rid);
                (owner == creator_peer32).then_some((seq32, rid))
            })
            .collect();
        creator_rows.compact_sort_by_key(|&(seq32, _)| seq32);
        let first_row_seq32 = creator_rows.first().map(|&(seq32, _)| seq32);

        let rows_minted_before_cols = match (first_row_seq32, first_col_seq32) {
            (Some(r0), Some(c0)) => r0 < c0,
            _ => false,
        };
        let cols_minted_before_rows = match (first_col_seq32, first_row_seq32) {
            (Some(c0), Some(r0)) => c0 < r0,
            _ => false,
        };

        let init_rows: Vec<RowId> = creator_rows
            .into_iter()
            .filter(|&(seq32, _)| {
                !rows_minted_before_cols || first_col_seq32.map_or(true, |c0| seq32 < c0)
            })
            .take(INITIAL_ADDED_SHEET_ROWS)
            .map(|(_, rid)| rid)
            .collect();
        let init_cols: Vec<ColId> = creator_cols
            .into_iter()
            .filter(|&(seq32, _)| {
                !cols_minted_before_rows || first_row_seq32.map_or(true, |r0| seq32 < r0)
            })
            .take(INITIAL_ADDED_SHEET_COLS)
            .map(|(_, cid)| cid)
            .collect();
        map.insert(sid, (init_rows, init_cols));
    }

    map
}

/// Pure [`CompactedState`] causal predicate for live candidates after a tombstoned lower
/// range boundary `lo_id`:
/// - `cand.alive.hlc <= lo.alive.hlc`: existed at or before `lo`'s deletion.
/// - Initial worksheet grid axes (natural `peer_id == 0` axes or the initial grid axes of an
///   `add_sheet` worksheet) exist since worksheet creation even when lazily materialized or
///   restored via `Undo` after `t_lo`, provided their natural/initial index lies in
///   `(lo_bound, hi_bound]`.
#[cfg(feature = "collab")]
fn is_valid_after_dead_lo<Id: StableAxisId>(
    cand_id: Id,
    cand_entry: Option<&AxisEntry<Id>>,
    lo_id: Id,
    lo_entry: Option<&AxisEntry<Id>>,
    hi_p0_bound: Option<u64>,
    init_axes: Option<&[Id]>,
    hi_init_bound: Option<usize>,
) -> bool {
    let (Some(cand_e), Some(lo_e)) = (cand_entry, lo_entry) else {
        return false;
    };
    if cand_e.alive.hlc <= lo_e.alive.hlc {
        return true;
    }
    let (cand_owner, cand_seq) = axis_owner_peer32(cand_id);
    if cand_owner == BOOTSTRAP_PEER_ID {
        let Some(max_p0_seq) = hi_p0_bound else {
            return false;
        };
        if cand_seq > max_p0_seq {
            return false;
        }
        let (lo_owner, lo_seq) = axis_owner_peer32(lo_id);
        return !(lo_owner == BOOTSTRAP_PEER_ID && cand_seq <= lo_seq);
    }
    if let (Some(axes), Some(max_init_idx)) = (init_axes, hi_init_bound) {
        if let Some(cand_idx) = axes.iter().position(|&x| x == cand_id) {
            if cand_idx > max_init_idx {
                return false;
            }
            let lo_init_idx = axes.iter().position(|&x| x == lo_id);
            return lo_init_idx.map_or(true, |li| cand_idx > li);
        }
    }
    false
}

/// Pure [`CompactedState`] causal predicate for live candidates before a tombstoned upper
/// range boundary `hi_id`:
/// - `cand.alive.hlc <= hi.alive.hlc` (excluding unmoved lazy `peer_id == 0` axes strictly beyond
///   `hi_id`), OR
/// - An initial worksheet grid axis (natural `peer_id == 0` axis or initial grid axis of an
///   `add_sheet` worksheet) lying strictly inside `(lo_bound, hi_bound)` that was deleted after
///   `hi_id` and subsequently restored via `Undo`.
#[cfg(feature = "collab")]
fn is_valid_before_dead_hi<Id: StableAxisId>(
    cand_id: Id,
    cand_entry: Option<&AxisEntry<Id>>,
    hi_id: Id,
    hi_entry: Option<&AxisEntry<Id>>,
    lo_p0_bound: Option<u64>,
    init_axes: Option<&[Id]>,
    lo_init_bound: Option<usize>,
) -> bool {
    let (Some(cand_e), Some(hi_e)) = (cand_entry, hi_entry) else {
        return false;
    };
    let (cand_owner, cand_seq) = axis_owner_peer32(cand_id);
    let (hi_owner, hi_seq) = axis_owner_peer32(hi_id);
    if cand_e.alive.hlc <= hi_e.alive.hlc {
        return !(cand_owner == BOOTSTRAP_PEER_ID
            && hi_owner == BOOTSTRAP_PEER_ID
            && cand_e.pos.hlc == cand_e.alive.hlc
            && cand_seq > hi_seq);
    }
    if cand_owner == BOOTSTRAP_PEER_ID {
        if hi_owner != BOOTSTRAP_PEER_ID || cand_seq >= hi_seq {
            return false;
        }
        return lo_p0_bound.map_or(true, |min_p0| cand_seq > min_p0);
    }
    if let Some(axes) = init_axes {
        if let (Some(cand_idx), Some(hi_idx)) = (
            axes.iter().position(|&x| x == cand_id),
            axes.iter().position(|&x| x == hi_id),
        ) {
            if cand_idx >= hi_idx {
                return false;
            }
            return lo_init_bound.map_or(true, |min_idx| cand_idx > min_idx);
        }
    }
    false
}

#[cfg(feature = "collab")]
#[allow(clippy::too_many_arguments)]
fn shrink_dead_row_range_via_collab(
    collab: &CollabReplica,
    snap: Option<&CompactedState>,
    init_rows: Option<&[RowId]>,
    st: &SheetStore,
    sheet_id: SheetId,
    reg_live_len: usize,
    r1: &BoundAxis<RowId>,
    r2: &BoundAxis<RowId>,
) -> Option<(BoundAxis<RowId>, BoundAxis<RowId>)> {
    let slice = st.rows.as_slice();
    let prefix = slice.get(..reg_live_len)?;
    let sheet_crdt = snap.and_then(|s| s.sheets.get(&sheet_id));

    match (r1, r2) {
        (
            &BoundAxis::Live {
                id: id1,
                absolute: abs1,
            },
            &BoundAxis::Live {
                id: id2,
                absolute: abs2,
            },
        ) if collab.row_frackey(sheet_id, id1).is_some()
            && collab.row_frackey(sheet_id, id2).is_some() =>
        {
            let k1 = collab.row_frackey(sheet_id, id1)?;
            let k2 = collab.row_frackey(sheet_id, id2)?;
            let ((lo_k, lo_id, lo_abs), (hi_k, hi_id, hi_abs)) =
                if k1.cmp_with_id(id1, k2, id2).is_le() {
                    ((k1, id1, abs1), (k2, id2, abs2))
                } else {
                    ((k2, id2, abs2), (k1, id1, abs1))
                };
            let start = prefix.partition_point(|&rid| {
                collab
                    .row_frackey(sheet_id, rid)
                    .is_some_and(|k| k.cmp_with_id(rid, lo_k, lo_id).is_lt())
            });
            let end_excl = prefix.partition_point(|&rid| {
                collab
                    .row_frackey(sheet_id, rid)
                    .is_some_and(|k| k.cmp_with_id(rid, hi_k, hi_id).is_le())
            });
            if start >= end_excl {
                return Some((BoundAxis::Deleted, BoundAxis::Deleted));
            }
            let candidates = prefix.get(start..end_excl)?;
            let lo_alive = st.rows.contains(lo_id);
            let hi_alive = st.rows.contains(hi_id);
            let lo_entry = sheet_crdt.and_then(|sc| sc.rows.get(&lo_id));
            let hi_entry = sheet_crdt.and_then(|sc| sc.rows.get(&hi_id));
            let (lo_owner, lo_seq) = axis_owner_peer32(lo_id);
            let lo_p0_bound = (lo_owner == BOOTSTRAP_PEER_ID).then_some(lo_seq);
            let (hi_owner, hi_seq) = axis_owner_peer32(hi_id);
            let hi_p0_bound = (hi_owner == BOOTSTRAP_PEER_ID).then_some(hi_seq);
            let lo_init_bound = init_rows.and_then(|axes| axes.iter().position(|&x| x == lo_id));
            let hi_init_bound = init_rows.and_then(|axes| axes.iter().position(|&x| x == hi_id));

            let is_valid_survivor = |rid: RowId| -> bool {
                if (lo_alive && rid == lo_id) || (hi_alive && rid == hi_id) {
                    return true;
                }
                let cand_entry = sheet_crdt.and_then(|sc| sc.rows.get(&rid));
                if !lo_alive
                    && !is_valid_after_dead_lo(
                        rid,
                        cand_entry,
                        lo_id,
                        lo_entry,
                        hi_p0_bound,
                        init_rows,
                        hi_init_bound,
                    )
                {
                    return false;
                }
                hi_alive
                    || is_valid_before_dead_hi(
                        rid,
                        cand_entry,
                        hi_id,
                        hi_entry,
                        lo_p0_bound,
                        init_rows,
                        lo_init_bound,
                    )
            };

            let first_pos = candidates.iter().position(|&rid| is_valid_survivor(rid));
            let last_pos = candidates.iter().rposition(|&rid| is_valid_survivor(rid));
            match (first_pos, last_pos) {
                (Some(fp), Some(lp)) if fp <= lp => {
                    let first_id = *candidates.get(fp)?;
                    let last_id = *candidates.get(lp)?;
                    Some((
                        BoundAxis::Live {
                            id: first_id,
                            absolute: lo_abs,
                        },
                        BoundAxis::Live {
                            id: last_id,
                            absolute: hi_abs,
                        },
                    ))
                }
                _ => Some((BoundAxis::Deleted, BoundAxis::Deleted)),
            }
        }
        (
            &BoundAxis::Live {
                id: dead_id,
                absolute: dead_abs,
            },
            other,
        )
        | (
            other,
            &BoundAxis::Live {
                id: dead_id,
                absolute: dead_abs,
            },
        ) if !st.rows.contains(dead_id) => {
            let (v_other, other_abs) = other.resolve_index(Some(&st.rows), EXCEL_MAX_ROWS)?;
            let k_dead = collab.row_frackey(sheet_id, dead_id)?;
            let start = prefix.partition_point(|&rid| {
                collab
                    .row_frackey(sheet_id, rid)
                    .is_some_and(|k| k.cmp_with_id(rid, k_dead, dead_id).is_lt())
            });
            let dead_entry = sheet_crdt.and_then(|sc| sc.rows.get(&dead_id));
            let mut chosen_idx = reg_live_len;
            if let Some(tail_candidates) = prefix.get(start..) {
                for (offset, &rid) in tail_candidates.iter().enumerate() {
                    let cand_entry = sheet_crdt.and_then(|sc| sc.rows.get(&rid));
                    if is_valid_after_dead_lo(
                        rid,
                        cand_entry,
                        dead_id,
                        dead_entry,
                        Some(u64::MAX),
                        init_rows,
                        Some(usize::MAX),
                    ) {
                        chosen_idx = start + offset;
                        break;
                    }
                }
            }
            let start_u32 = u32::try_from(chosen_idx).ok()?;
            if start_u32 <= v_other {
                let shrunk = pin_projected_axis_at(&st.rows, start_u32, dead_abs, EXCEL_MAX_ROWS);
                let alive = pin_projected_axis_at(&st.rows, v_other, other_abs, EXCEL_MAX_ROWS);
                Some((shrunk, alive))
            } else {
                Some((BoundAxis::Deleted, BoundAxis::Deleted))
            }
        }
        _ => None,
    }
}

#[cfg(feature = "collab")]
#[allow(clippy::too_many_arguments)]
fn shrink_dead_col_range_via_collab(
    collab: &CollabReplica,
    snap: Option<&CompactedState>,
    init_cols: Option<&[ColId]>,
    st: &SheetStore,
    sheet_id: SheetId,
    reg_live_len: usize,
    c1: &BoundAxis<ColId>,
    c2: &BoundAxis<ColId>,
) -> Option<(BoundAxis<ColId>, BoundAxis<ColId>)> {
    let slice = st.cols.as_slice();
    let prefix = slice.get(..reg_live_len)?;
    let sheet_crdt = snap.and_then(|s| s.sheets.get(&sheet_id));

    match (c1, c2) {
        (
            &BoundAxis::Live {
                id: id1,
                absolute: abs1,
            },
            &BoundAxis::Live {
                id: id2,
                absolute: abs2,
            },
        ) if collab.col_frackey(sheet_id, id1).is_some()
            && collab.col_frackey(sheet_id, id2).is_some() =>
        {
            let k1 = collab.col_frackey(sheet_id, id1)?;
            let k2 = collab.col_frackey(sheet_id, id2)?;
            let ((lo_k, lo_id, lo_abs), (hi_k, hi_id, hi_abs)) =
                if k1.cmp_with_id(id1, k2, id2).is_le() {
                    ((k1, id1, abs1), (k2, id2, abs2))
                } else {
                    ((k2, id2, abs2), (k1, id1, abs1))
                };
            let start = prefix.partition_point(|&cid| {
                collab
                    .col_frackey(sheet_id, cid)
                    .is_some_and(|k| k.cmp_with_id(cid, lo_k, lo_id).is_lt())
            });
            let end_excl = prefix.partition_point(|&cid| {
                collab
                    .col_frackey(sheet_id, cid)
                    .is_some_and(|k| k.cmp_with_id(cid, hi_k, hi_id).is_le())
            });
            if start >= end_excl {
                return Some((BoundAxis::Deleted, BoundAxis::Deleted));
            }
            let candidates = prefix.get(start..end_excl)?;
            let lo_alive = st.cols.contains(lo_id);
            let hi_alive = st.cols.contains(hi_id);
            let lo_entry = sheet_crdt.and_then(|sc| sc.cols.get(&lo_id));
            let hi_entry = sheet_crdt.and_then(|sc| sc.cols.get(&hi_id));
            let (lo_owner, lo_seq) = axis_owner_peer32(lo_id);
            let lo_p0_bound = (lo_owner == BOOTSTRAP_PEER_ID).then_some(lo_seq);
            let (hi_owner, hi_seq) = axis_owner_peer32(hi_id);
            let hi_p0_bound = (hi_owner == BOOTSTRAP_PEER_ID).then_some(hi_seq);
            let lo_init_bound = init_cols.and_then(|axes| axes.iter().position(|&x| x == lo_id));
            let hi_init_bound = init_cols.and_then(|axes| axes.iter().position(|&x| x == hi_id));

            let is_valid_survivor = |cid: ColId| -> bool {
                if (lo_alive && cid == lo_id) || (hi_alive && cid == hi_id) {
                    return true;
                }
                let cand_entry = sheet_crdt.and_then(|sc| sc.cols.get(&cid));
                if !lo_alive
                    && !is_valid_after_dead_lo(
                        cid,
                        cand_entry,
                        lo_id,
                        lo_entry,
                        hi_p0_bound,
                        init_cols,
                        hi_init_bound,
                    )
                {
                    return false;
                }
                hi_alive
                    || is_valid_before_dead_hi(
                        cid,
                        cand_entry,
                        hi_id,
                        hi_entry,
                        lo_p0_bound,
                        init_cols,
                        lo_init_bound,
                    )
            };

            let first_pos = candidates.iter().position(|&cid| is_valid_survivor(cid));
            let last_pos = candidates.iter().rposition(|&cid| is_valid_survivor(cid));
            match (first_pos, last_pos) {
                (Some(fp), Some(lp)) if fp <= lp => {
                    let first_id = *candidates.get(fp)?;
                    let last_id = *candidates.get(lp)?;
                    Some((
                        BoundAxis::Live {
                            id: first_id,
                            absolute: lo_abs,
                        },
                        BoundAxis::Live {
                            id: last_id,
                            absolute: hi_abs,
                        },
                    ))
                }
                _ => Some((BoundAxis::Deleted, BoundAxis::Deleted)),
            }
        }
        (
            &BoundAxis::Live {
                id: dead_id,
                absolute: dead_abs,
            },
            other,
        )
        | (
            other,
            &BoundAxis::Live {
                id: dead_id,
                absolute: dead_abs,
            },
        ) if !st.cols.contains(dead_id) => {
            let (v_other, other_abs) = other.resolve_index(Some(&st.cols), EXCEL_MAX_COLS)?;
            let k_dead = collab.col_frackey(sheet_id, dead_id)?;
            let start = prefix.partition_point(|&cid| {
                collab
                    .col_frackey(sheet_id, cid)
                    .is_some_and(|k| k.cmp_with_id(cid, k_dead, dead_id).is_lt())
            });
            let dead_entry = sheet_crdt.and_then(|sc| sc.cols.get(&dead_id));
            let mut chosen_idx = reg_live_len;
            if let Some(tail_candidates) = prefix.get(start..) {
                for (offset, &cid) in tail_candidates.iter().enumerate() {
                    let cand_entry = sheet_crdt.and_then(|sc| sc.cols.get(&cid));
                    if is_valid_after_dead_lo(
                        cid,
                        cand_entry,
                        dead_id,
                        dead_entry,
                        Some(u64::MAX),
                        init_cols,
                        Some(usize::MAX),
                    ) {
                        chosen_idx = start + offset;
                        break;
                    }
                }
            }
            let start_u32 = u32::try_from(chosen_idx).ok()?;
            if start_u32 <= v_other {
                let shrunk = pin_projected_axis_at(&st.cols, start_u32, dead_abs, EXCEL_MAX_COLS);
                let alive = pin_projected_axis_at(&st.cols, v_other, other_abs, EXCEL_MAX_COLS);
                Some((shrunk, alive))
            } else {
                Some((BoundAxis::Deleted, BoundAxis::Deleted))
            }
        }
        _ => None,
    }
}

/// Pure deterministic CRDT formula projection context caching per-sheet `(reg_live_len, max_p0_seq)`
/// watermarks and lazily decoding [`CompactedState`] (shared across tombstoned range-shrinking
/// causal checks and forward-referenced `BoundSheet::Named` initial axes; `0` cost on the hot path)
/// across multiple formulas in a single projection pass.
///
/// Projection depends **100% purely on converged [`CompactedState`]**, guaranteeing absolute
/// invariance across `set_collab_peer_id` / `compact_oplog` / `import_compacted_snapshot`.
#[cfg(feature = "collab")]
pub struct CollabProjectionCtx<'a> {
    wb: &'a Workbook,
    collab: Option<&'a CollabReplica>,
    row_meta: HashMap<SheetId, (usize, u64)>,
    col_meta: HashMap<SheetId, (usize, u64)>,
    compacted_state: Option<CompactedState>,
    named_initial_axes: Option<NamedSheetInitialAxesMap>,
}

#[cfg(feature = "collab")]
impl<'a> CollabProjectionCtx<'a> {
    /// Creates a new projection context over `(wb, collab)`.
    #[must_use]
    pub fn new(wb: &'a Workbook, collab: Option<&'a CollabReplica>) -> Self {
        Self {
            wb,
            collab,
            row_meta: HashMap::new(),
            col_meta: HashMap::new(),
            compacted_state: None,
            named_initial_axes: None,
        }
    }

    fn sheet_row_meta(&mut self, rep: &CollabReplica, st: &SheetStore, sid: SheetId) -> (usize, u64) {
        if let Some(&cached) = self.row_meta.get(&sid) {
            return cached;
        }
        let slice = st.rows.as_slice();
        let reg_len = slice.partition_point(|&rid| rep.row_frackey(sid, rid).is_some());
        let (_, max_p0) = probe_max_registered_peer0_seq(&slice[..reg_len], EXCEL_MAX_ROWS, |rid| {
            rep.row_frackey(sid, rid).is_some()
        });
        let meta = (reg_len, max_p0);
        self.row_meta.insert(sid, meta);
        meta
    }

    fn sheet_col_meta(&mut self, rep: &CollabReplica, st: &SheetStore, sid: SheetId) -> (usize, u64) {
        if let Some(&cached) = self.col_meta.get(&sid) {
            return cached;
        }
        let slice = st.cols.as_slice();
        let reg_len = slice.partition_point(|&cid| rep.col_frackey(sid, cid).is_some());
        let (_, max_p0) = probe_max_registered_peer0_seq(&slice[..reg_len], EXCEL_MAX_COLS, |cid| {
            rep.col_frackey(sid, cid).is_some()
        });
        let meta = (reg_len, max_p0);
        self.col_meta.insert(sid, meta);
        meta
    }

    fn ensure_named_initial_axes(&mut self, rep: &CollabReplica) -> &NamedSheetInitialAxesMap {
        if self.compacted_state.is_none() {
            let snap_bytes = rep.export_compacted_snapshot(self.wb);
            self.compacted_state = decode_compacted_state(&snap_bytes).ok();
        }
        let snap_ref = self.compacted_state.as_ref();
        self.named_initial_axes.get_or_insert_with(|| match snap_ref {
            Some(snap) => extract_all_named_sheet_initial_axes_from_snap(snap),
            None => HashMap::new(),
        })
    }

    fn project_row_axis(
        &mut self,
        rep: &CollabReplica,
        st: &SheetStore,
        sid: SheetId,
        is_named_sheet: bool,
        bound: BoundAxis<RowId>,
    ) -> BoundAxis<RowId> {
        let BoundAxis::PendingTail(pt) = bound else {
            return bound;
        };
        let crate::ast::PendingTailAxis {
            visual_idx,
            anchor_before,
            base_p0_seq,
            absolute,
            ..
        } = *pt;

        let target_p0_seq = if is_named_sheet && anchor_before.is_none() && base_p0_seq == 0 {
            let init_map = self.ensure_named_initial_axes(rep);
            if let Some((init_rows, _)) = init_map.get(&sid) {
                if let Some(&init_rid) = init_rows.get(visual_idx as usize) {
                    return BoundAxis::Live {
                        id: init_rid,
                        absolute,
                    };
                }
                ((visual_idx as u64).saturating_sub(init_rows.len() as u64)).saturating_add(1)
            } else {
                (visual_idx as u64).saturating_add(1)
            }
        } else {
            let old_prefix_len = anchor_before.map_or(0u64, |(_, old_idx)| (old_idx as u64) + 1);
            base_p0_seq
                .saturating_add((visual_idx as u64).saturating_sub(old_prefix_len))
                .saturating_add(1)
        };

        let target_id = RowId::new(0, target_p0_seq);
        if rep.row_frackey(sid, target_id).is_some() {
            return BoundAxis::Live {
                id: target_id,
                absolute,
            };
        }

        let (reg_live_len, max_p0) = self.sheet_row_meta(rep, st, sid);
        let tail_beyond_reg = target_p0_seq.saturating_sub(max_p0).saturating_sub(1);
        let v_exact = (reg_live_len as u64).saturating_add(tail_beyond_reg);
        match u32::try_from(v_exact) {
            Ok(v_u32) if v_u32 < EXCEL_MAX_ROWS => {
                pin_projected_axis_at(&st.rows, v_u32, absolute, EXCEL_MAX_ROWS)
            }
            _ => BoundAxis::Deleted,
        }
    }

    fn project_col_axis(
        &mut self,
        rep: &CollabReplica,
        st: &SheetStore,
        sid: SheetId,
        is_named_sheet: bool,
        bound: BoundAxis<ColId>,
    ) -> BoundAxis<ColId> {
        let BoundAxis::PendingTail(pt) = bound else {
            return bound;
        };
        let crate::ast::PendingTailAxis {
            visual_idx,
            anchor_before,
            base_p0_seq,
            absolute,
            ..
        } = *pt;

        let target_p0_seq = if is_named_sheet && anchor_before.is_none() && base_p0_seq == 0 {
            let init_map = self.ensure_named_initial_axes(rep);
            if let Some((_, init_cols)) = init_map.get(&sid) {
                if let Some(&init_cid) = init_cols.get(visual_idx as usize) {
                    return BoundAxis::Live {
                        id: init_cid,
                        absolute,
                    };
                }
                ((visual_idx as u64).saturating_sub(init_cols.len() as u64)).saturating_add(1)
            } else {
                (visual_idx as u64).saturating_add(1)
            }
        } else {
            let old_prefix_len = anchor_before.map_or(0u64, |(_, old_idx)| (old_idx as u64) + 1);
            base_p0_seq
                .saturating_add((visual_idx as u64).saturating_sub(old_prefix_len))
                .saturating_add(1)
        };

        let target_id = ColId::new(0, target_p0_seq);
        if rep.col_frackey(sid, target_id).is_some() {
            return BoundAxis::Live {
                id: target_id,
                absolute,
            };
        }

        let (reg_live_len, max_p0) = self.sheet_col_meta(rep, st, sid);
        let tail_beyond_reg = target_p0_seq.saturating_sub(max_p0).saturating_sub(1);
        let v_exact = (reg_live_len as u64).saturating_add(tail_beyond_reg);
        match u32::try_from(v_exact) {
            Ok(v_u32) if v_u32 < EXCEL_MAX_COLS => {
                pin_projected_axis_at(&st.cols, v_u32, absolute, EXCEL_MAX_COLS)
            }
            _ => BoundAxis::Deleted,
        }
    }

    /// Deterministically projects `anchored` onto `(self.wb, self.collab)` as an invariant `en-US`
    /// A1 formula string, dependent purely on converged CRDT state.
    #[must_use]
    pub fn project(&mut self, owner_sheet: SheetId, anchored: &ExprAst) -> String {
        let wb = self.wb;
        let collab = self.collab;
        let mut tasks = walk_from(MapTask::Visit(anchored));
        let mut vals: Vec<ExprAst> = Vec::new();

        while let Some(task) = tasks.pop() {
            match task {
                MapTask::Visit(node) => match node {
                    ExprAst::Literal(CellValue::Text(sid)) => {
                        vals.push(ExprAst::TextLiteral(wb.strings.get(*sid).into()));
                    }
                    ExprAst::Literal(v) => vals.push(ExprAst::Literal(v.clone())),
                    ExprAst::TextLiteral(s) => vals.push(ExprAst::TextLiteral(s.clone())),
                    ExprAst::OmittedArg => vals.push(ExprAst::OmittedArg),
                    ExprAst::ArrayLiteral(rows) => vals.push(ExprAst::ArrayLiteral(rows.clone())),
                    ExprAst::CellRef(cr) => {
                        let mut proj_row = cr.row.clone();
                        let mut proj_col = cr.col.clone();
                        if let (Some(rep), Some(target_sid)) =
                            (collab, resolve_target_sheet_id(wb, owner_sheet, &cr.sheet))
                        {
                            if let Some(st) = wb.sheet(target_sid) {
                                let is_named = matches!(cr.sheet, BoundSheet::Named(_));
                                proj_row =
                                    self.project_row_axis(rep, st, target_sid, is_named, proj_row);
                                proj_col =
                                    self.project_col_axis(rep, st, target_sid, is_named, proj_col);
                            }
                        }
                        vals.push(ExprAst::CellRef(Box::new(crate::ast::CellRefNode {
                            sheet: cr.sheet.clone(),
                            row: proj_row,
                            col: proj_col,
                            spill_range: cr.spill_range,
                        })));
                    }
                    ExprAst::RangeRef(rr) => {
                        let mut pr1 = rr.r1.clone();
                        let mut pr2 = rr.r2.clone();
                        let mut pc1 = rr.c1.clone();
                        let mut pc2 = rr.c2.clone();
                        if let (Some(rep), Some(target_sid)) =
                            (collab, resolve_target_sheet_id(wb, owner_sheet, &rr.sheet))
                        {
                            if let Some(st) = wb.sheet(target_sid) {
                                let is_named = matches!(rr.sheet, BoundSheet::Named(_));
                                pr1 = self.project_row_axis(rep, st, target_sid, is_named, pr1);
                                pr2 = self.project_row_axis(rep, st, target_sid, is_named, pr2);
                                pc1 = self.project_col_axis(rep, st, target_sid, is_named, pc1);
                                pc2 = self.project_col_axis(rep, st, target_sid, is_named, pc2);

                                if !pr1.is_whole_axis()
                                    && !pr2.is_whole_axis()
                                    && !pr1.is_deleted()
                                    && !pr2.is_deleted()
                                    && (pr1.resolve_index(Some(&st.rows), EXCEL_MAX_ROWS).is_none()
                                        || pr2
                                            .resolve_index(Some(&st.rows), EXCEL_MAX_ROWS)
                                            .is_none())
                                {
                                    let (reg_r_len, _) = self.sheet_row_meta(rep, st, target_sid);
                                    let _ = self.ensure_named_initial_axes(rep);
                                    let init_rows = self
                                        .named_initial_axes
                                        .as_ref()
                                        .and_then(|m| m.get(&target_sid))
                                        .map(|(r, _)| r.as_slice())
                                        .filter(|s| !s.is_empty());
                                    if let Some((sr1, sr2)) = shrink_dead_row_range_via_collab(
                                        rep,
                                        self.compacted_state.as_ref(),
                                        init_rows,
                                        st,
                                        target_sid,
                                        reg_r_len,
                                        &pr1,
                                        &pr2,
                                    ) {
                                        pr1 = sr1;
                                        pr2 = sr2;
                                    }
                                }
                                if !pc1.is_whole_axis()
                                    && !pc2.is_whole_axis()
                                    && !pc1.is_deleted()
                                    && !pc2.is_deleted()
                                    && (pc1.resolve_index(Some(&st.cols), EXCEL_MAX_COLS).is_none()
                                        || pc2
                                            .resolve_index(Some(&st.cols), EXCEL_MAX_COLS)
                                            .is_none())
                                {
                                    let (reg_c_len, _) = self.sheet_col_meta(rep, st, target_sid);
                                    let _ = self.ensure_named_initial_axes(rep);
                                    let init_cols = self
                                        .named_initial_axes
                                        .as_ref()
                                        .and_then(|m| m.get(&target_sid))
                                        .map(|(_, c)| c.as_slice())
                                        .filter(|s| !s.is_empty());
                                    if let Some((sc1, sc2)) = shrink_dead_col_range_via_collab(
                                        rep,
                                        self.compacted_state.as_ref(),
                                        init_cols,
                                        st,
                                        target_sid,
                                        reg_c_len,
                                        &pc1,
                                        &pc2,
                                    ) {
                                        pc1 = sc1;
                                        pc2 = sc2;
                                    }
                                }
                            }
                        }
                        vals.push(ExprAst::RangeRef(Box::new(crate::ast::RangeRefNode {
                            sheet: rr.sheet.clone(),
                            r1: pr1,
                            c1: pc1,
                            r2: pr2,
                            c2: pc2,
                            row_witness: AxisSpanWitness::default(),
                            col_witness: AxisSpanWitness::default(),
                        })));
                    }
                    ExprAst::NameRef(s) => vals.push(ExprAst::NameRef(s.clone())),
                    ExprAst::ExternalName { sheet, name } => vals.push(ExprAst::ExternalName {
                        sheet: sheet.clone(),
                        name: name.clone(),
                    }),
                    ExprAst::StructuredRef(sr) => vals.push(ExprAst::StructuredRef(sr.clone())),
                    ExprAst::UnaryOp { op, expr } => {
                        tasks.push(MapTask::BuildUnary(*op));
                        tasks.push(MapTask::Visit(expr));
                    }
                    ExprAst::BinaryOp { op, lhs, rhs } => {
                        tasks.push(MapTask::BuildBinary(*op));
                        tasks.push(MapTask::Visit(rhs));
                        tasks.push(MapTask::Visit(lhs));
                    }
                    ExprAst::FuncCall { func, args } => match func {
                        BuiltinOrLambda::Named(name) => {
                            tasks.push(MapTask::BuildNamedCall(name, args.len()));
                            for arg in args.iter().rev() {
                                tasks.push(MapTask::Visit(arg));
                            }
                        }
                        BuiltinOrLambda::Callee(callee) => {
                            tasks.push(MapTask::BuildCalleeCall(args.len()));
                            for arg in args.iter().rev() {
                                tasks.push(MapTask::Visit(arg));
                            }
                            tasks.push(MapTask::Visit(callee));
                        }
                    },
                },
                MapTask::BuildUnary(op) => {
                    let expr = vals.pop().unwrap_or(ExprAst::OmittedArg);
                    vals.push(ExprAst::UnaryOp {
                        op,
                        expr: Box::new(expr),
                    });
                }
                MapTask::BuildBinary(op) => {
                    let rhs = vals.pop().unwrap_or(ExprAst::OmittedArg);
                    let lhs = vals.pop().unwrap_or(ExprAst::OmittedArg);
                    vals.push(ExprAst::BinaryOp {
                        op,
                        lhs: Box::new(lhs),
                        rhs: Box::new(rhs),
                    });
                }
                MapTask::BuildNamedCall(name, arity) => {
                    let split_at = vals.len().saturating_sub(arity);
                    let args = vals.split_off(split_at);
                    vals.push(ExprAst::FuncCall {
                        func: BuiltinOrLambda::Named(name.into()),
                        args,
                    });
                }
                MapTask::BuildCalleeCall(arity) => {
                    let split_at = vals.len().saturating_sub(arity);
                    let args = vals.split_off(split_at);
                    let callee = vals.pop().unwrap_or(ExprAst::OmittedArg);
                    vals.push(ExprAst::FuncCall {
                        func: BuiltinOrLambda::Callee(Box::new(callee)),
                        args,
                    });
                }
            }
        }

        let projected = vals.pop().unwrap_or(ExprAst::OmittedArg);
        format_expr_ast(
            wb,
            owner_sheet,
            &projected,
            FormulaDialect::DisplayWithCulture(NumberCulture::EN_US),
            &NumberCulture::EN_US,
        )
    }
}

/// Whether `bound`, an AST already bound on `wb`, is what projecting `anchored` and parsing the
/// result would give again: both have the same shape and every reference points at the same rows and
/// columns, all still there. Anything that has to be looked up by name or resolved in another way
/// answers `false`. The witnesses of ranges are not compared; `ranges` says whether a formula with
/// ranges may be kept at all.
#[must_use]
pub fn is_bound_as_anchored(
    wb: &Workbook,
    owner_sheet: SheetId,
    bound: &ExprAst,
    anchored: &ExprAst,
    ranges: bool,
) -> bool {
    fn at<Id: StableAxisId>(axis: &rspreadsheet_model::AxisIndex<Id>, a: &BoundAxis<Id>) -> Option<u32> {
        match a {
            BoundAxis::Live { id, .. } => axis.index_of(*id),
            _ => None,
        }
    }
    fn in_order<Id: StableAxisId>(
        axis: &rspreadsheet_model::AxisIndex<Id>,
        first: &BoundAxis<Id>,
        last: &BoundAxis<Id>,
    ) -> bool {
        match (at(axis, first), at(axis, last)) {
            (Some(first), Some(last)) => first <= last,
            _ => first.is_whole_axis() && last.is_whole_axis(),
        }
    }
    let store = |sheet: &BoundSheet| match sheet {
        BoundSheet::Current => wb.sheet(owner_sheet),
        BoundSheet::Local(sid) => wb.sheet(*sid),
        BoundSheet::Named(_) | BoundSheet::External(_) => None,
    };
    let mut stack = walk_from((bound, anchored));
    while let Some(pair) = stack.pop() {
        let same = match pair {
            (ExprAst::Literal(CellValue::Text(_)), _) | (_, ExprAst::Literal(CellValue::Text(_))) => {
                false
            }
            (ExprAst::Literal(a), ExprAst::Literal(b)) => a == b,
            (ExprAst::TextLiteral(a), ExprAst::TextLiteral(b)) => a == b,
            (ExprAst::OmittedArg, ExprAst::OmittedArg) => true,
            (ExprAst::CellRef(a), ExprAst::CellRef(b)) => {
                a == b
                    && store(&a.sheet).is_some_and(|st| {
                        at(&st.rows, &a.row).is_some() && at(&st.cols, &a.col).is_some()
                    })
            }
            (ExprAst::RangeRef(a), ExprAst::RangeRef(b)) => {
                ranges
                    && a == b
                    && store(&a.sheet).is_some_and(|st| {
                        in_order(&st.rows, &a.r1, &a.r2) && in_order(&st.cols, &a.c1, &a.c2)
                    })
            }
            (ExprAst::UnaryOp { op: a, expr: x }, ExprAst::UnaryOp { op: b, expr: y }) => {
                stack.push((x, y));
                a == b
            }
            (
                ExprAst::BinaryOp { op: a, lhs: l1, rhs: r1 },
                ExprAst::BinaryOp { op: b, lhs: l2, rhs: r2 },
            ) => {
                stack.push((l1, l2));
                stack.push((r1, r2));
                a == b
            }
            (
                ExprAst::FuncCall { func: BuiltinOrLambda::Named(a), args: xs },
                ExprAst::FuncCall { func: BuiltinOrLambda::Named(b), args: ys },
            ) => {
                stack.extend(xs.iter().zip(ys));
                a == b && xs.len() == ys.len()
            }
            _ => false,
        };
        if !same {
            return false;
        }
    }
    true
}

/// Projects a `StableId`-anchored [`ExprAst`] onto `wb` (deterministically resolving `PendingTail`
/// and tombstoned endpoints purely from converged `collab` CRDT state when `collab` is enabled)
/// into an invariant `en-US` A1 formula string ready for `CalcGraph::parse_and_bind`.
#[must_use]
pub fn project_anchored_ast(
    wb: &Workbook,
    #[cfg(feature = "collab")] collab: Option<&CollabReplica>,
    owner_sheet: SheetId,
    anchored: &ExprAst,
) -> String {
    #[cfg(feature = "collab")]
    {
        CollabProjectionCtx::new(wb, collab).project(owner_sheet, anchored)
    }

    #[cfg(not(feature = "collab"))]
    {
        let mut tasks = walk_from(MapTask::Visit(anchored));
        let mut vals: Vec<ExprAst> = Vec::new();

        while let Some(task) = tasks.pop() {
            match task {
                MapTask::Visit(node) => match node {
                    ExprAst::Literal(CellValue::Text(sid)) => {
                        vals.push(ExprAst::TextLiteral(wb.strings.get(*sid).into()));
                    }
                    ExprAst::Literal(v) => vals.push(ExprAst::Literal(v.clone())),
                    ExprAst::TextLiteral(s) => vals.push(ExprAst::TextLiteral(s.clone())),
                    ExprAst::OmittedArg => vals.push(ExprAst::OmittedArg),
                    ExprAst::ArrayLiteral(rows) => vals.push(ExprAst::ArrayLiteral(rows.clone())),
                    ExprAst::CellRef(cr) => vals.push(ExprAst::CellRef(cr.clone())),
                    ExprAst::RangeRef(rr) => vals.push(ExprAst::RangeRef(rr.clone())),
                    ExprAst::NameRef(s) => vals.push(ExprAst::NameRef(s.clone())),
                    ExprAst::ExternalName { sheet, name } => vals.push(ExprAst::ExternalName {
                        sheet: sheet.clone(),
                        name: name.clone(),
                    }),
                    ExprAst::StructuredRef(sr) => vals.push(ExprAst::StructuredRef(sr.clone())),
                    ExprAst::UnaryOp { op, expr } => {
                        tasks.push(MapTask::BuildUnary(*op));
                        tasks.push(MapTask::Visit(expr));
                    }
                    ExprAst::BinaryOp { op, lhs, rhs } => {
                        tasks.push(MapTask::BuildBinary(*op));
                        tasks.push(MapTask::Visit(rhs));
                        tasks.push(MapTask::Visit(lhs));
                    }
                    ExprAst::FuncCall { func, args } => match func {
                        BuiltinOrLambda::Named(name) => {
                            tasks.push(MapTask::BuildNamedCall(name, args.len()));
                            for arg in args.iter().rev() {
                                tasks.push(MapTask::Visit(arg));
                            }
                        }
                        BuiltinOrLambda::Callee(callee) => {
                            tasks.push(MapTask::BuildCalleeCall(args.len()));
                            for arg in args.iter().rev() {
                                tasks.push(MapTask::Visit(arg));
                            }
                            tasks.push(MapTask::Visit(callee));
                        }
                    },
                },
                MapTask::BuildUnary(op) => {
                    let expr = vals.pop().unwrap_or(ExprAst::OmittedArg);
                    vals.push(ExprAst::UnaryOp {
                        op,
                        expr: Box::new(expr),
                    });
                }
                MapTask::BuildBinary(op) => {
                    let rhs = vals.pop().unwrap_or(ExprAst::OmittedArg);
                    let lhs = vals.pop().unwrap_or(ExprAst::OmittedArg);
                    vals.push(ExprAst::BinaryOp {
                        op,
                        lhs: Box::new(lhs),
                        rhs: Box::new(rhs),
                    });
                }
                MapTask::BuildNamedCall(name, arity) => {
                    let split_at = vals.len().saturating_sub(arity);
                    let args = vals.split_off(split_at);
                    vals.push(ExprAst::FuncCall {
                        func: BuiltinOrLambda::Named(name.into()),
                        args,
                    });
                }
                MapTask::BuildCalleeCall(arity) => {
                    let split_at = vals.len().saturating_sub(arity);
                    let args = vals.split_off(split_at);
                    let callee = vals.pop().unwrap_or(ExprAst::OmittedArg);
                    vals.push(ExprAst::FuncCall {
                        func: BuiltinOrLambda::Callee(Box::new(callee)),
                        args,
                    });
                }
            }
        }

        let projected = vals.pop().unwrap_or(ExprAst::OmittedArg);
        format_expr_ast(
            wb,
            owner_sheet,
            &projected,
            FormulaDialect::DisplayWithCulture(NumberCulture::EN_US),
            &NumberCulture::EN_US,
        )
    }
}

/// Checks whether an encoded `\x1fRSF1:...` formula AST uses Excel 365 Dynamic Array semantics
/// (`XLDAPR`), honoring `@` / `SINGLE(...)` implicit-intersection suppression without needing a [`Workbook`].
#[must_use]
pub fn is_encoded_crdt_dynamic_array_formula(encoded: &str) -> bool {
    let Some(root) = decode_anchored_formula(encoded) else {
        return false;
    };
    ast_is_dynamic_array(&root)
}

fn ast_is_dynamic_array(root: &ExprAst) -> bool {
    let mut stack = walk_from(root);
    while let Some(node) = stack.pop() {
        match node {
            ExprAst::UnaryOp {
                op: UnaryOp::ImplicitIntersection,
                ..
            } => {
                // `@expr` suppresses dynamic-array spilling for `expr`.
            }
            ExprAst::UnaryOp { expr, .. } => stack.push(expr),
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                stack.push(rhs);
                stack.push(lhs);
            }
            ExprAst::CellRef(cr) => {
                if cr.spill_range {
                    return true;
                }
            }
            ExprAst::FuncCall { func, args } => match func {
                BuiltinOrLambda::Named(name) => {
                    let (clean, _) = strip_openxml_prefix(name);
                    if clean.eq_ignore_ascii_case("SINGLE") {
                        continue;
                    }
                    if matches!(
                        clean.to_ascii_uppercase().as_str(),
                        "FILTER"
                            | "SORT"
                            | "SORTBY"
                            | "UNIQUE"
                            | "SEQUENCE"
                            | "RANDARRAY"
                            | "VSTACK"
                            | "HSTACK"
                            | "TOCOL"
                            | "TOROW"
                            | "WRAPROWS"
                            | "WRAPCOLS"
                            | "TAKE"
                            | "DROP"
                            | "CHOOSEROWS"
                            | "CHOOSECOLS"
                            | "EXPAND"
                            | "TEXTSPLIT"
                            | "GROUPBY"
                            | "PIVOTBY"
                            | "XLOOKUP"
                            | "REGEXEXTRACT"
                            | "ANCHORARRAY"
                            | "MODE.MULT"
                    ) {
                        return true;
                    }
                    for arg in args {
                        stack.push(arg);
                    }
                }
                BuiltinOrLambda::Callee(callee) => {
                    stack.push(callee);
                    for arg in args {
                        stack.push(arg);
                    }
                }
            },
            _ => {}
        }
    }
    false
}

/// Reusable server-side projector caching per-sheet axis metadata across all formulas during
/// `.xlsx` export and recalculation. Delegates directly to [`CollabProjectionCtx`].
#[cfg(feature = "collab")]
pub struct ServerFormulaProjector<'a> {
    ctx: CollabProjectionCtx<'a>,
}

#[cfg(feature = "collab")]
impl<'a> ServerFormulaProjector<'a> {
    #[must_use]
    pub fn new(wb: &'a Workbook, collab: &'a CollabReplica) -> Self {
        Self {
            ctx: CollabProjectionCtx::new(wb, Some(collab)),
        }
    }

    /// Projects an `\x1fRSF1:...` encoded formula string onto `(wb, collab)` as an invariant
    /// `en-US` A1 formula string (with leading `'='`).
    #[must_use]
    pub fn project_encoded(&mut self, owner_sheet: SheetId, encoded: &str) -> Option<String> {
        let anchored = decode_anchored_formula(encoded)?;
        Some(self.ctx.project(owner_sheet, &anchored))
    }

    /// Projects a decoded `StableId`-anchored [`ExprAst`] onto `(wb, collab)`.
    #[must_use]
    pub fn project(&mut self, owner_sheet: SheetId, anchored: &ExprAst) -> String {
        self.ctx.project(owner_sheet, anchored)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn hex_digits_match_the_standard_ones() {
        for shift in 0..64 {
            for val in [1u64 << shift, (1u64 << shift) - 1, 0x0123_4567_89ab_cdef >> shift, u64::MAX >> shift] {
                let mut out = String::new();
                push_hex_u64(&mut out, val);
                assert_eq!(out, format!("{val:x}"));
            }
        }
    }

    #[test]
    fn shared_formula_codec_dynamic_array_check_never_panics_on_utf8() {
        let samples = [
            "中文名称测试",
            "表格区域",
            "Đơn_hàng_nhãn_mác",
            "📊🚀🎯🔥",
            "a中文名称测试",
            "aĐơn_hàng",
            "a📊🚀🎯",
        ];

        for sample in samples {
            let bounds: Vec<usize> = sample
                .char_indices()
                .map(|(i, _)| i)
                .chain(std::iter::once(sample.len()))
                .filter(|&len| len > 0)
                .collect();
            for &end in &bounds {
                let name = &sample[..end];
                let encoded = format!("{CRDT_FORMULA_PREFIX}F{}:{name}0;", name.len());
                assert!(!is_encoded_crdt_dynamic_array_formula(&encoded));
            }
        }

        let filter_encoded = format!("{CRDT_FORMULA_PREFIX}F18:_xlfn._xlws.FILTER0;");
        assert!(is_encoded_crdt_dynamic_array_formula(&filter_encoded));
    }

    #[cfg(feature = "collab")]
    #[test]
    fn shared_formula_codec_roundtrips_and_projects_consistently_for_server_and_wasm() {
        let mut wb = Workbook::empty();
        let s0 = SheetId(0);
        assert!(
            wb.push_sheet(rspreadsheet_model::SheetStore::with_dimensions(
                s0, "Main", 8, 8,
            ))
            .is_ok()
        );
        let mut rep = CollabReplica::new(1);
        rep.bootstrap_from_workbook(&wb, 100);

        let encoded = format!(
            "{CRDT_FORMULA_PREFIX}K+Ce9:[1]Sheet1p01;00;1;0;0;p01;00;1;0;0;0Qe3:[1]10:GlobalRate"
        );
        let Some(ast) = decode_anchored_formula(&encoded) else {
            panic!("failed to decode external ref + name");
        };
        assert!(ast.contains_external_workbook_ref());
        let mut server_proj = ServerFormulaProjector::new(&wb, &rep);
        let from_server = server_proj.project(s0, &ast);
        let from_wasm = project_anchored_ast(&wb, Some(&rep), s0, &ast);
        assert_eq!(from_server, "=[1]Sheet1!B2+[1]!GlobalRate");
        assert_eq!(from_server, from_wasm);
    }
}
