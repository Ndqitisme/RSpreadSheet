use std::mem::size_of;

use rspreadsheet_calc::{
    CalcGraph, ErrorDiagnosticMap, diagnose_cell_error,
};
use rspreadsheet_model::{CellCoord, CellError, CellValue, CompactCell, Workbook};

#[test]
fn error_diagnostics_add_zero_bytes_to_compact_cell_and_cell_value() {
    assert_eq!(size_of::<CellValue>(), 16);
    assert_eq!(size_of::<CompactCell>(), 24);
}

#[test]
fn diagnostics_trace_multi_hop_propagation_and_respect_iferror_masking() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    let mut graph = CalcGraph::new();

    let (r0, c0) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 0).unwrap(); // A1 = 1/0
    let (r1, c0b) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(1, 0).unwrap(); // A2 = A1 * 2
    let (r2, c0c) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(2, 0).unwrap(); // A3 = SUM(A1:A2)
    let (r3, c0d) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(3, 0).unwrap(); // A4 = IFERROR(A1, 10) / 0
    let (r4, c0e) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(4, 0).unwrap(); // A5 = 42

    let a1 = CellCoord::new(sid, r0, c0);
    let a2 = CellCoord::new(sid, r1, c0b);
    let a3 = CellCoord::new(sid, r2, c0c);
    let a4 = CellCoord::new(sid, r3, c0d);
    let a5 = CellCoord::new(sid, r4, c0e);

    wb.sheet_mut(sid)
        .unwrap()
        .set_value_at(4, 0, CellValue::Number(42.0))
        .unwrap();
    graph.parse_and_bind(&wb, (sid, r0, c0), "=1/0").unwrap();
    graph.parse_and_bind(&wb, (sid, r1, c0b), "=A1*2").unwrap();
    graph
        .parse_and_bind(&wb, (sid, r2, c0c), "=SUM(A2:A2)")
        .unwrap();
    graph
        .parse_and_bind(&wb, (sid, r3, c0d), "=IFERROR(A1, 10)/0")
        .unwrap();
    graph.recalculate_all(&mut wb);

    // Non-error cell returns None.
    assert!(diagnose_cell_error(&wb, &graph, a5).is_none());

    // Direct origin at A1.
    let d1 = diagnose_cell_error(&wb, &graph, a1).expect("A1 diagnostic");
    assert_eq!(d1.origin, a1);
    assert_eq!(d1.error, CellError::Div0);
    assert_eq!(d1.trace, vec![a1]);
    assert!(d1.message.contains("Division by zero"));

    // Multi-hop propagation A1 -> A2 -> A3 pinpoints origin == A1.
    let d3 = diagnose_cell_error(&wb, &graph, a3).expect("A3 diagnostic");
    assert_eq!(d3.cell, a3);
    assert_eq!(d3.origin, a1);
    assert_eq!(d3.error, CellError::Div0);
    assert_eq!(d3.trace, vec![a1, a2, a3]);

    // IFERROR(A1, 10)/0 masks A1's error and generates a fresh #DIV/0! at A4.
    let d4 = diagnose_cell_error(&wb, &graph, a4).expect("A4 diagnostic");
    assert_eq!(d4.origin, a4);
    assert_eq!(d4.trace, vec![a4]);

    // Side-map collection captures all 4 error cells and omits A5.
    let map = ErrorDiagnosticMap::collect_workbook(&wb, &graph);
    assert_eq!(map.len(), 4);
    assert!(map.get(a5).is_none());
    assert_eq!(map.get(a3).unwrap().origin, a1);

    // Of several missing sheets, the message names the first one in the formula.
    graph
        .parse_and_bind(&wb, (sid, r4, c0e), "=SUM(Missing1!A1, Missing2!A1)")
        .unwrap();
    graph.recalculate_all(&mut wb);
    let d5 = diagnose_cell_error(&wb, &graph, a5).expect("A5 diagnostic");
    assert!(d5.message.contains("Missing1"), "{}", d5.message);
}

#[test]
fn diagnostics_explain_spill_obstruction_unknown_name_lookup_na_and_cycles() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    let mut graph = CalcGraph::new();

    // Blocking value at A2 causes A1 = SEQUENCE(3) to #SPILL!
    let (r0, c0) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 0).unwrap(); // A1
    let (r1, _c0b) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(1, 0).unwrap(); // A2 blocker
    let (_, c1) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 1).unwrap(); // B1 #NAME?
    let (_, c2) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 2).unwrap(); // C1 #N/A
    let (_, c3) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 3).unwrap(); // D1 circular
    let (_, c3b) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(1, 3).unwrap(); // D2 circular
    let (_, c4) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 4).unwrap(); // E1 literal #REF!
    let (_, c5) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 5).unwrap(); // F1 spill anchor with error in F2

    wb.sheet_mut(sid)
        .unwrap()
        .set_value_at(1, 0, CellValue::Number(99.0))
        .unwrap();
    wb.sheet_mut(sid)
        .unwrap()
        .set_value_at(0, 4, CellValue::Error(CellError::Ref))
        .unwrap();

    graph.parse_and_bind(&wb, (sid, r0, c0), "=SEQUENCE(3)").unwrap();
    graph
        .parse_and_bind(&wb, (sid, r0, c1), "=NO_SUCH_FUNC(1)")
        .unwrap();
    graph
        .parse_and_bind(&wb, (sid, r0, c2), "=MATCH(999, A2:A2, 0)")
        .unwrap();
    graph.parse_and_bind(&wb, (sid, r0, c3), "=D2+1").unwrap();
    graph.parse_and_bind(&wb, (sid, r1, c3b), "=D1+1").unwrap();
    graph
        .parse_and_bind(&wb, (sid, r0, c5), "={1;0}/0")
        .unwrap();
    graph.recalculate_all(&mut wb);

    let d_spill = diagnose_cell_error(&wb, &graph, CellCoord::new(sid, r0, c0)).unwrap();
    assert_eq!(d_spill.error, CellError::Spill);
    assert!(
        d_spill.message.contains("A2"),
        "expected blocker A2 in message, got: {}",
        d_spill.message
    );

    let d_name = diagnose_cell_error(&wb, &graph, CellCoord::new(sid, r0, c1)).unwrap();
    assert_eq!(d_name.error, CellError::Name);
    assert!(
        d_name.message.contains("NO_SUCH_FUNC"),
        "expected unknown name in message, got: {}",
        d_name.message
    );

    let d_na = diagnose_cell_error(&wb, &graph, CellCoord::new(sid, r0, c2)).unwrap();
    assert_eq!(d_na.error, CellError::NA);
    assert!(d_na.message.contains("MATCH"));

    let d_cycle = diagnose_cell_error(&wb, &graph, CellCoord::new(sid, r0, c3)).unwrap();
    assert_eq!(d_cycle.error, CellError::Calc);
    assert!(d_cycle.message.contains("Circular reference"));

    let d_lit = diagnose_cell_error(&wb, &graph, CellCoord::new(sid, r0, c4)).unwrap();
    assert_eq!(d_lit.error, CellError::Ref);
    assert!(d_lit.message.contains("Literal error"));

    // Ghost spill cell F2 inherits #DIV/0! and traces origin back to spill anchor F1.
    let (r1_f, c5_f) = wb.sheet(sid).unwrap().cell_ids_at(1, 5).unwrap();
    let f1 = CellCoord::new(sid, r0, c5);
    let f2 = CellCoord::new(sid, r1_f, c5_f);
    let d_ghost = diagnose_cell_error(&wb, &graph, f2).expect("ghost cell F2 diagnostic");
    assert_eq!(d_ghost.error, CellError::Div0);
    assert_eq!(d_ghost.origin, f1);
    assert_eq!(d_ghost.trace, vec![f1, f2]);
}

#[test]
fn diagnostics_handle_mutually_recursive_defined_names_without_stack_overflow() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    wb.defined_names.push(rspreadsheet_model::DefinedName {
        name: "CycleA".to_string(),
        formula: "=CycleB".to_string(),
        scope: None,
        comment: None,
        hidden: false,
    });
    wb.defined_names.push(rspreadsheet_model::DefinedName {
        name: "CycleB".to_string(),
        formula: "=CycleA".to_string(),
        scope: None,
        comment: None,
        hidden: false,
    });

    let mut graph = CalcGraph::new();
    let (r0, c0) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 0).unwrap();
    let a1 = CellCoord::new(sid, r0, c0);
    graph
        .parse_and_bind(&wb, (sid, r0, c0), "=1/0+CycleA")
        .unwrap();
    graph.recalculate_all(&mut wb);

    let diag = diagnose_cell_error(&wb, &graph, a1).expect("A1 diagnostic");
    assert_eq!(diag.origin, a1);
    assert_eq!(diag.error, CellError::Div0);
}
