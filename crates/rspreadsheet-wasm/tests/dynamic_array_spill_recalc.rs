//! Regression tests for dynamic array spill cleanup waking dependent formulas on overwrite,
//! clear, formula replacement, undo, and remote collaboration deltas.

use rspreadsheet_wasm::WorkbookEngine;

fn setup_spilled_workbook() -> WorkbookEngine {
    let mut engine = WorkbookEngine::new("vi-VN");
    engine.set_cell_input_native(0, 0, 0, "5", 1000.0).unwrap();
    engine.set_cell_input_native(0, 1, 0, "6", 1000.0).unwrap();
    engine.set_cell_input_native(0, 2, 0, "7", 1000.0).unwrap();
    engine
        .set_cell_input_native(0, 0, 2, "=SORT(A1:A3)", 1000.0)
        .unwrap();
    engine
        .set_cell_input_native(0, 0, 4, "=C3*10", 1000.0)
        .unwrap();
    engine
        .set_cell_input_native(0, 1, 4, "=SUM(C2:C3)", 1000.0)
        .unwrap();

    assert_eq!(engine.get_cell_display(0, 0, 2), "5");
    assert_eq!(engine.get_cell_display(0, 1, 2), "6");
    assert_eq!(engine.get_cell_display(0, 2, 2), "7");
    assert_eq!(engine.get_cell_display(0, 0, 4), "70");
    assert_eq!(engine.get_cell_display(0, 1, 4), "13");
    engine
}

#[test]
fn overwrite_spill_anchor_with_constant_recalcs_dependents() {
    let mut engine = setup_spilled_workbook();

    engine.set_cell_input_native(0, 0, 2, "1", 2000.0).unwrap();

    assert_eq!(engine.get_cell_display(0, 0, 2), "1");
    assert_eq!(engine.get_cell_display(0, 1, 2), "");
    assert_eq!(engine.get_cell_display(0, 2, 2), "");
    assert_eq!(
        (
            engine.get_cell_display(0, 0, 4),
            engine.get_cell_display(0, 1, 4),
        ),
        ("0".to_string(), "0".to_string())
    );
}

#[test]
fn clear_spill_anchor_recalcs_dependents() {
    let mut engine = setup_spilled_workbook();

    engine.set_cell_input_native(0, 0, 2, "", 2000.0).unwrap();

    assert_eq!(engine.get_cell_display(0, 0, 2), "");
    assert_eq!(engine.get_cell_display(0, 1, 2), "");
    assert_eq!(engine.get_cell_display(0, 2, 2), "");
    assert_eq!(
        (
            engine.get_cell_display(0, 0, 4),
            engine.get_cell_display(0, 1, 4),
        ),
        ("0".to_string(), "0".to_string())
    );
}

#[test]
fn overwrite_spill_anchor_with_scalar_formula_recalcs_dependents() {
    let mut engine = setup_spilled_workbook();

    engine
        .set_cell_input_native(0, 0, 2, "=A1", 2000.0)
        .unwrap();

    assert_eq!(engine.get_cell_display(0, 0, 2), "5");
    assert_eq!(engine.get_cell_display(0, 1, 2), "");
    assert_eq!(engine.get_cell_display(0, 2, 2), "");
    assert_eq!(
        (
            engine.get_cell_display(0, 0, 4),
            engine.get_cell_display(0, 1, 4),
        ),
        ("0".to_string(), "0".to_string())
    );
}

#[test]
fn undo_spill_anchor_recalcs_dependents() {
    let mut engine = WorkbookEngine::new("vi-VN");
    engine.set_cell_input_native(0, 0, 0, "5", 1000.0).unwrap();
    engine.set_cell_input_native(0, 1, 0, "6", 1000.0).unwrap();
    engine.set_cell_input_native(0, 2, 0, "7", 1000.0).unwrap();
    engine
        .set_cell_input_native(0, 0, 4, "=C3*10", 1000.0)
        .unwrap();
    engine
        .set_cell_input_native(0, 1, 4, "=SUM(C2:C3)", 1000.0)
        .unwrap();

    assert_eq!(
        (
            engine.get_cell_display(0, 0, 4),
            engine.get_cell_display(0, 1, 4),
        ),
        ("0".to_string(), "0".to_string())
    );

    engine
        .set_cell_input_native(0, 0, 2, "=SORT(A1:A3)", 5000.0)
        .unwrap();

    assert_eq!(engine.get_cell_display(0, 0, 2), "5");
    assert_eq!(engine.get_cell_display(0, 1, 2), "6");
    assert_eq!(engine.get_cell_display(0, 2, 2), "7");
    assert_eq!(engine.get_cell_display(0, 0, 4), "70");
    assert_eq!(engine.get_cell_display(0, 1, 4), "13");

    assert!(engine.undo(9000.0));

    assert_eq!(engine.get_cell_display(0, 0, 0), "5");
    assert_eq!(engine.get_cell_display(0, 1, 0), "6");
    assert_eq!(engine.get_cell_display(0, 2, 0), "7");
    assert_eq!(engine.get_cell_display(0, 0, 2), "");
    assert_eq!(engine.get_cell_display(0, 1, 2), "");
    assert_eq!(engine.get_cell_display(0, 2, 2), "");
    assert_eq!(
        (
            engine.get_cell_display(0, 0, 4),
            engine.get_cell_display(0, 1, 4),
        ),
        ("0".to_string(), "0".to_string())
    );

    assert!(engine.redo(13000.0));
    assert_eq!(engine.get_cell_display(0, 0, 4), "70");
    assert_eq!(engine.get_cell_display(0, 1, 4), "13");

    assert!(engine.undo(17000.0));
    assert_eq!(
        (
            engine.get_cell_display(0, 0, 4),
            engine.get_cell_display(0, 1, 4),
        ),
        ("0".to_string(), "0".to_string())
    );
}

#[test]
fn clear_spill_anchor_wakes_transitive_dynamic_and_spill_ref_dependents() {
    let mut engine = setup_spilled_workbook();
    engine
        .set_cell_input_native(0, 0, 5, "=E1+1", 1000.0)
        .unwrap();
    engine
        .set_cell_input_native(0, 0, 6, "=SUMIF(C1:C3;\">5\")", 1000.0)
        .unwrap();
    engine
        .set_cell_input_native(0, 0, 7, "=SUM(C1#)", 1000.0)
        .unwrap();

    assert_eq!(engine.get_cell_display(0, 0, 5), "71");
    assert_eq!(engine.get_cell_display(0, 0, 6), "13");
    assert_eq!(engine.get_cell_display(0, 0, 7), "18");

    engine.set_cell_input_native(0, 0, 2, "", 2000.0).unwrap();

    assert_eq!(
        (
            engine.get_cell_display(0, 0, 4),
            engine.get_cell_display(0, 1, 4),
        ),
        ("0".to_string(), "0".to_string())
    );
    assert_eq!(engine.get_cell_display(0, 0, 5), "1");
    assert_eq!(engine.get_cell_display(0, 0, 6), "0");
    assert_eq!(engine.get_cell_display(0, 0, 7), "#REF!");
}

#[cfg(feature = "collab")]
mod collab_remote_spill_recalc {
    use rspreadsheet_collab::StateVector;
    use rspreadsheet_wasm::WorkbookEngine;

    fn setup_synced_spilled_peers() -> (WorkbookEngine, WorkbookEngine) {
        let seed = WorkbookEngine::new("vi-VN");
        let init_delta = seed
            .collab_export_delta_native(&StateVector::new().encode())
            .unwrap();
        let mut peer_a = WorkbookEngine::join_room_native("vi-VN", 11, &init_delta, 1000.0).unwrap();
        let mut peer_b = WorkbookEngine::join_room_native("vi-VN", 12, &init_delta, 1000.0).unwrap();

        peer_a.set_cell_input_native(0, 0, 0, "5", 1000.0).unwrap();
        peer_a.set_cell_input_native(0, 1, 0, "6", 1000.0).unwrap();
        peer_a.set_cell_input_native(0, 2, 0, "7", 1000.0).unwrap();
        peer_a
            .set_cell_input_native(0, 0, 4, "=C3*10", 1000.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 1, 4, "=SUM(C2:C3)", 1000.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 0, 2, "=SORT(A1:A3)", 5000.0)
            .unwrap();

        sync_a_to_b(&peer_a, &mut peer_b, 6000.0);

        for peer in [&peer_a, &peer_b] {
            assert_eq!(peer.get_cell_display(0, 0, 2), "5");
            assert_eq!(peer.get_cell_display(0, 1, 2), "6");
            assert_eq!(peer.get_cell_display(0, 2, 2), "7");
            assert_eq!(peer.get_cell_display(0, 0, 4), "70");
            assert_eq!(peer.get_cell_display(0, 1, 4), "13");
        }

        (peer_a, peer_b)
    }

    fn sync_a_to_b(peer_a: &WorkbookEngine, peer_b: &mut WorkbookEngine, now_ms: f64) {
        let delta = peer_a
            .collab_export_delta_native(&peer_b.collab_state_vector())
            .unwrap();
        peer_b.collab_import_delta_native(&delta, now_ms).unwrap();
    }

    #[test]
    fn remote_delta_overwrite_spill_anchor_with_constant_recalcs_dependents() {
        let (mut peer_a, mut peer_b) = setup_synced_spilled_peers();

        peer_a.set_cell_input_native(0, 0, 2, "1", 9000.0).unwrap();
        sync_a_to_b(&peer_a, &mut peer_b, 9500.0);

        assert_eq!(peer_b.get_cell_display(0, 0, 2), "1");
        assert_eq!(peer_b.get_cell_display(0, 1, 2), "");
        assert_eq!(peer_b.get_cell_display(0, 2, 2), "");
        assert_eq!(
            (
                peer_b.get_cell_display(0, 0, 4),
                peer_b.get_cell_display(0, 1, 4),
            ),
            ("0".to_string(), "0".to_string())
        );
    }

    #[test]
    fn remote_delta_clear_spill_anchor_recalcs_dependents() {
        let (mut peer_a, mut peer_b) = setup_synced_spilled_peers();

        peer_a.set_cell_input_native(0, 0, 2, "", 9000.0).unwrap();
        sync_a_to_b(&peer_a, &mut peer_b, 9500.0);

        assert_eq!(peer_b.get_cell_display(0, 0, 2), "");
        assert_eq!(peer_b.get_cell_display(0, 1, 2), "");
        assert_eq!(peer_b.get_cell_display(0, 2, 2), "");
        assert_eq!(
            (
                peer_b.get_cell_display(0, 0, 4),
                peer_b.get_cell_display(0, 1, 4),
            ),
            ("0".to_string(), "0".to_string())
        );
    }

    #[test]
    fn remote_delta_replace_spill_anchor_with_scalar_formula_recalcs_dependents() {
        let (mut peer_a, mut peer_b) = setup_synced_spilled_peers();

        peer_a
            .set_cell_input_native(0, 0, 2, "=A1", 9000.0)
            .unwrap();
        sync_a_to_b(&peer_a, &mut peer_b, 9500.0);

        assert_eq!(peer_b.get_cell_display(0, 0, 2), "5");
        assert_eq!(peer_b.get_cell_display(0, 1, 2), "");
        assert_eq!(peer_b.get_cell_display(0, 2, 2), "");
        assert_eq!(
            (
                peer_b.get_cell_display(0, 0, 4),
                peer_b.get_cell_display(0, 1, 4),
            ),
            ("0".to_string(), "0".to_string())
        );
    }

    #[test]
    fn remote_delta_undo_spill_anchor_recalcs_dependents() {
        let (mut peer_a, mut peer_b) = setup_synced_spilled_peers();

        assert!(peer_a.undo(9000.0));
        sync_a_to_b(&peer_a, &mut peer_b, 9500.0);

        assert_eq!(peer_b.get_cell_display(0, 0, 2), "");
        assert_eq!(peer_b.get_cell_display(0, 1, 2), "");
        assert_eq!(peer_b.get_cell_display(0, 2, 2), "");
        assert_eq!(
            (
                peer_b.get_cell_display(0, 0, 4),
                peer_b.get_cell_display(0, 1, 4),
            ),
            ("0".to_string(), "0".to_string())
        );
    }
}
