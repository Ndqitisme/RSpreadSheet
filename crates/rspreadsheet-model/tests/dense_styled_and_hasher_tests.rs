use rspreadsheet_model::{
    CellCoord, CellValue, ColId, CoordHashMap, CoordHashSet, RowId, SheetId, SheetStore, StyleId,
    VisualRect,
};

#[test]
fn styled_dense_numeric_row_boyer_moore_mutations_and_crdt_column_ops() {
    let mut sh = SheetStore::with_dimensions(SheetId(0), "Finance", 4, 20);
    let r0 = sh.rows.id_at(0).unwrap();
    let r1 = sh.rows.id_at(1).unwrap();

    let s_curr = StyleId(1);
    let s_total = StyleId(2);
    let s_pct = StyleId(3);

    // Row 0: 20 contiguous styled numbers (17 currency, 2 total, 1 pct) -> Boyer-Moore picks s_curr.
    let nums: Vec<f64> = (0..20).map(|i| (i as f64 + 1.0) * 100.0).collect();
    let mut styles = vec![s_curr; 20];
    styles[5] = s_pct;
    styles[18] = s_total;
    styles[19] = s_total;

    sh.try_bulk_load_row_numbers_with_styles(r0, 0, &nums, &styles)
        .unwrap();
    assert!(sh.is_row_dense_numeric(r0));
    let dense0 = sh.dense_numeric_row(r0).unwrap();
    assert_eq!(dense0.default_style(), s_curr);
    assert_eq!(dense0.other_styles().len(), 3);
    // 20 cells * 32 B sparse = 640 B vs ~192 B dense (> 3x reduction).
    assert!(
        dense0.heap_bytes_estimate() * 3 < 20 * 32,
        "heap_bytes={}",
        dense0.heap_bytes_estimate()
    );

    // Verify get_style / get_cell / RowView / iterators all return exact styles.
    let rv = sh.row_view(r0);
    for c in 0..20u32 {
        let cid = sh.cols.id_at(c).unwrap();
        assert_eq!(sh.get_style(r0, cid), styles[c as usize]);
        assert_eq!(sh.get_cell(r0, cid).style, styles[c as usize]);
        assert_eq!(rv.get_cell(cid).style, styles[c as usize]);
    }

    // In-place set_style keeps the row dense!
    let c2 = sh.cols.id_at(2).unwrap();
    sh.set_style(r0, c2, s_pct);
    assert!(sh.is_row_dense_numeric(r0));
    assert_eq!(sh.get_style(r0, c2), s_pct);
    assert_eq!(sh.get_value(r0, c2), CellValue::Number(300.0));

    // In-place set_cell with new number & StyleId::DEFAULT updates BOTH value and style!
    let c5 = sh.cols.id_at(5).unwrap();
    sh.set_cell(r0, c5, CellValue::Number(777.0), None, StyleId::DEFAULT);
    assert!(sh.is_row_dense_numeric(r0));
    assert_eq!(sh.get_value(r0, c5), CellValue::Number(777.0));
    assert_eq!(sh.get_style(r0, c5), StyleId::DEFAULT);

    // clear_cell clears BOTH value and style without promoting to Sparse!
    let c18 = sh.cols.id_at(18).unwrap();
    sh.clear_cell(r0, c18);
    assert!(sh.is_row_dense_numeric(r0));
    assert_eq!(sh.get_value(r0, c18), CellValue::Empty);
    assert_eq!(sh.get_style(r0, c18), StyleId::DEFAULT);

    // Row 1: optional numbers with blank gaps -> empty slots must have StyleId::DEFAULT,
    // and writing a number into an empty slot via set_value preserves StyleId::DEFAULT!
    let opt_nums = vec![Some(10.0), None, Some(30.0), None, Some(50.0)];
    let opt_styles = vec![s_curr, StyleId::DEFAULT, s_total, StyleId::DEFAULT, s_curr];
    sh.try_bulk_load_row_optional_numbers_with_styles(r1, 0, &opt_nums, &opt_styles)
        .unwrap();
    assert!(sh.is_row_dense_numeric(r1));
    let c1 = sh.cols.id_at(1).unwrap();
    assert_eq!(sh.get_style(r1, c1), StyleId::DEFAULT);
    sh.set_value(r1, c1, CellValue::Number(20.0));
    assert!(sh.is_row_dense_numeric(r1));
    assert_eq!(sh.get_value(r1, c1), CellValue::Number(20.0));
    assert_eq!(sh.get_style(r1, c1), StyleId::DEFAULT);

    // Clearing ONLY value via set_value(Empty) on a styled cell promotes and preserves its style!
    let c0 = sh.cols.id_at(0).unwrap();
    sh.set_value(r1, c0, CellValue::Empty);
    assert_eq!(sh.get_value(r1, c0), CellValue::Empty);
    assert_eq!(sh.get_style(r1, c0), s_curr);

    // CRDT column insert in the middle & column deletion must never shift styles on Row 0!
    let c19 = sh.cols.id_at(19).unwrap();
    let inserted = sh.insert_cols_at(3, 2, 1).unwrap();
    assert!(sh.is_row_dense_numeric(r0));
    assert_eq!(sh.get_style(r0, c2), s_pct);
    assert_eq!(sh.get_style(r0, c5), StyleId::DEFAULT);
    assert_eq!(sh.get_style(r0, c19), s_total);
    assert_eq!(sh.get_style(r0, inserted[0]), StyleId::DEFAULT);

    // Delete original col 2 (s_pct) and verify col 19 still retains s_total and value 2000.0!
    let removed = sh.remove_col_at(2);
    assert_eq!(removed, Some(c2));
    assert!(sh.is_row_dense_numeric(r0));
    assert_eq!(sh.get_value(r0, c19), CellValue::Number(2000.0));
    assert_eq!(sh.get_style(r0, c19), s_total);

    // Verify visual-rect iteration yields exact styles after layout epoch change.
    let mut visited = Vec::new();
    sh.for_each_cell_in_visual_rect(
        VisualRect::normalized(0, 0, 0, sh.cols.len() - 1),
        |_, _, _, cid, view| {
            visited.push((cid, view.value, view.style));
        },
    );
    assert!(visited.iter().any(|&(cid, ref v, st)| {
        cid == c19 && *v == CellValue::Number(2000.0) && st == s_total
    }));
}

#[test]
fn coord_hasher_maps_and_sets_preserve_exact_keys() {
    let mut map: CoordHashMap<CellCoord, u64> = CoordHashMap::default();
    let mut set: CoordHashSet<RowId> = CoordHashSet::default();

    for r in 0..500u64 {
        let rid = RowId(r * 7 + 3);
        set.insert(rid);
        for c in 0..8u64 {
            let coord = CellCoord::new(SheetId((r % 3) as u16), rid, ColId(c * 13 + 1));
            map.insert(coord, r * 100 + c);
        }
    }
    assert_eq!(set.len(), 500);
    assert_eq!(map.len(), 4000);
    for r in 0..500u64 {
        let rid = RowId(r * 7 + 3);
        assert!(set.contains(&rid));
        for c in 0..8u64 {
            let coord = CellCoord::new(SheetId((r % 3) as u16), rid, ColId(c * 13 + 1));
            assert_eq!(map.get(&coord), Some(&(r * 100 + c)));
        }
    }
}
