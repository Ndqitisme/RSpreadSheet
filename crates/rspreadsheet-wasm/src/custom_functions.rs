//! Bridges spreadsheet functions implemented in JavaScript into the formula engine.

use std::cell::RefCell;
use std::collections::HashMap;

use js_sys::{Array, Function, Object, Reflect};
use rspreadsheet_calc::{
    Array2D, CustomEvalContext, EvalScalar, EvalValue, ResolvedArea, SheetTarget,
};
use rspreadsheet_model::{CellError, VisualRect};
use wasm_bindgen::prelude::*;

use super::WorkbookEngine;

thread_local! {
    /// `CustomFunction` handlers must be `Send + Sync`, which JavaScript values are not, so handlers
    /// hold a key into this table instead.
    static CALLBACKS: RefCell<HashMap<u32, Function>> = RefCell::new(HashMap::new());
}

#[wasm_bindgen]
impl WorkbookEngine {
    /// Makes `name` callable from formulas. `callback(args, sheet_index, row, col)` receives each
    /// argument as a scalar or a 2D array and returns a scalar, a 2D array or `{ error: "#N/A" }`.
    pub fn register_function(&mut self, name: &str, callback: Function) {
        let id = CALLBACKS.with_borrow_mut(|table| {
            let id = table.keys().max().map_or(0, |last| last + 1);
            table.insert(id, callback);
            id
        });
        self.js_callbacks.0.push(id);
        self.calc.register_custom_function(
            name,
            Box::new(move |args: &[EvalValue], ctx: &CustomEvalContext<'_>| call(id, args, ctx)),
        );
    }
}

/// Callback table entries owned by one engine, released together with it.
#[derive(Default)]
pub(crate) struct CallbackHandles(Vec<u32>);

impl Drop for CallbackHandles {
    fn drop(&mut self) {
        if !self.0.is_empty() {
            CALLBACKS.with_borrow_mut(|table| {
                for id in &self.0 {
                    table.remove(id);
                }
            });
        }
    }
}

fn call(id: u32, args: &[EvalValue], ctx: &CustomEvalContext<'_>) -> EvalValue {
    let Some(callback) = CALLBACKS.with_borrow(|table| table.get(&id).cloned()) else {
        return EvalValue::Scalar(EvalScalar::Error(CellError::Name));
    };
    let js_args: Array = args.iter().map(|arg| to_js(arg, ctx)).collect();
    let caller = ctx.caller;
    let sheet = ctx.workbook.sheets.iter().position(|s| s.id == caller.sheet);
    let (row, col) = sheet
        .map(|i| &ctx.workbook.sheets[i])
        .and_then(|s| Some((s.rows.index_of(caller.row)?, s.cols.index_of(caller.col)?)))
        .unwrap_or_default();
    let params = Array::of4(
        &js_args,
        &JsValue::from(sheet.unwrap_or_default() as u32),
        &JsValue::from(row),
        &JsValue::from(col),
    );
    match callback.apply(&JsValue::NULL, &params) {
        Ok(value) => from_js(&value),
        Err(_) => EvalValue::Scalar(EvalScalar::Error(CellError::Value)),
    }
}

fn scalar_to_js(value: &EvalScalar) -> JsValue {
    match value {
        EvalScalar::Empty => JsValue::NULL,
        EvalScalar::Number(n) => JsValue::from_f64(*n),
        EvalScalar::Bool(b) => JsValue::from_bool(*b),
        EvalScalar::Text(t) => JsValue::from_str(t),
        EvalScalar::Error(err) => {
            let out = Object::new();
            let _ = Reflect::set(&out, &"error".into(), &err.as_str().into());
            out.into()
        }
    }
}

fn array_to_js(values: &Array2D) -> JsValue {
    (0..values.rows)
        .map(|r| {
            (0..values.cols)
                .map(|c| scalar_to_js(values.get(r, c)))
                .collect::<Array>()
        })
        .collect::<Array>()
        .into()
}

fn area_to_js(area: &ResolvedArea, ctx: &CustomEvalContext<'_>) -> JsValue {
    let SheetTarget::Local(sheet_id) = area.target else {
        return scalar_to_js(&EvalScalar::Error(CellError::Ref));
    };
    let Some(sheet) = ctx.workbook.sheet(sheet_id) else {
        return scalar_to_js(&EvalScalar::Error(CellError::Ref));
    };
    let mut rect: VisualRect = area.rect;
    if area.whole_col_span || area.whole_row_span {
        let used = sheet.used_visual_bounds();
        if area.whole_col_span {
            let last = used.map_or(0, |u| u.bottom_row);
            rect.bottom_row = rect.bottom_row.min(last.max(rect.top_row));
        }
        if area.whole_row_span {
            let last = used.map_or(0, |u| u.right_col);
            rect.right_col = rect.right_col.min(last.max(rect.left_col));
        }
    }
    if rect.is_single_cell() {
        scalar_to_js(&ctx.read_cell(sheet_id, rect.top_row, rect.left_col))
    } else {
        array_to_js(&ctx.materialize_local_area(sheet, rect))
    }
}

fn to_js(value: &EvalValue, ctx: &CustomEvalContext<'_>) -> JsValue {
    match value {
        EvalValue::Omitted => JsValue::NULL,
        EvalValue::Scalar(s) => scalar_to_js(s),
        EvalValue::Array(a) => array_to_js(a),
        EvalValue::Reference(r) => match r.areas.first() {
            Some(area) => area_to_js(area, ctx),
            None => scalar_to_js(&EvalScalar::Error(CellError::Ref)),
        },
        EvalValue::Callable(_) => scalar_to_js(&EvalScalar::Error(CellError::Value)),
    }
}

fn scalar_from_js(value: &JsValue) -> EvalScalar {
    if value.is_null() || value.is_undefined() {
        return EvalScalar::Empty;
    }
    if let Some(n) = value.as_f64() {
        return if n.is_finite() {
            EvalScalar::Number(n)
        } else {
            EvalScalar::Error(CellError::Num)
        };
    }
    if let Some(b) = value.as_bool() {
        return EvalScalar::Bool(b);
    }
    if let Some(s) = value.as_string() {
        return EvalScalar::Text(s.into());
    }
    let error = Reflect::get(value, &"error".into())
        .ok()
        .and_then(|e| e.as_string())
        .and_then(|e| CellError::parse(&e));
    EvalScalar::Error(error.unwrap_or(CellError::Value))
}

fn from_js(value: &JsValue) -> EvalValue {
    if !Array::is_array(value) {
        return EvalValue::Scalar(scalar_from_js(value));
    }
    let rows: Vec<Vec<EvalScalar>> = Array::from(value)
        .iter()
        .map(|row| {
            if Array::is_array(&row) {
                Array::from(&row).iter().map(|v| scalar_from_js(&v)).collect()
            } else {
                vec![scalar_from_js(&row)]
            }
        })
        .collect();
    let cols = rows.iter().map(Vec::len).max().unwrap_or(0);
    if cols == 0 {
        return EvalValue::Scalar(EvalScalar::Empty);
    }
    let mut out = Array2D::filled(rows.len(), cols, EvalScalar::Error(CellError::NA));
    for (r, row) in rows.into_iter().enumerate() {
        for (c, v) in row.into_iter().enumerate() {
            out.set(r, c, v);
        }
    }
    EvalValue::Array(out)
}
