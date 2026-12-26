//! Conditional formats, data validations, hyperlinks and defined names as shared records.

use rspreadsheet_collab::{CollabReplica, LocalMutation, Record, RecordKey};
use rspreadsheet_model::{
    parse_a1_cell, resolve_stable_range, CellCoord, ComparisonOperator, ConditionalFormatKind,
    ConditionalFormatRule, DataValidationKind, DataValidationRule, DefinedName, DxfStyle,
    Hyperlink, RowId, RuleId, SheetId, ValidationErrorStyle, VisualRect, Workbook,
};

const S: SheetId = SheetId(0);

struct User {
    replica: CollabReplica,
    wb: Workbook,
    now: u64,
}

impl User {
    fn new(peer: u32, wb: &Workbook) -> Self {
        let mut replica = CollabReplica::new(peer);
        replica.bootstrap_from_workbook(wb, 1);
        Self {
            replica,
            wb: wb.clone(),
            now: 1000,
        }
    }

    fn apply(&mut self, edit: LocalMutation) {
        self.now += 1;
        self.replica
            .try_apply_local_mutation(&mut self.wb, edit, self.now)
            .unwrap();
        // The in-place update must read like a full rebuild.
        let mut fresh = Workbook::empty();
        let mut copy = CollabReplica::new(999);
        copy.import_remote_delta(
            &mut fresh,
            &self.replica.export_delta_since(&[]).unwrap(),
            self.now,
        )
        .unwrap();
        assert_eq!(rules(&fresh), rules(&self.wb));
    }

    fn set(&mut self, key: RecordKey, record: Option<Record>) {
        self.apply(LocalMutation::SetRecord { key, record });
    }

    fn add_validation(&mut self, area: &str, source: &str) -> RecordKey {
        let rule = validation(&self.wb, self.replica.next_rule_id(), area, source);
        let key = RecordKey::DataValidation(S, rule.id);
        self.set(key.clone(), Some(Record::DataValidation(rule)));
        key
    }

    fn add_format(&mut self, area: &str, formula: &str) -> RecordKey {
        let rule = format(&self.wb, self.replica.next_rule_id(), area, formula);
        let key = RecordKey::ConditionalFormat(S, rule.id);
        self.set(key.clone(), Some(Record::ConditionalFormat(rule)));
        key
    }

    fn insert_rows(&mut self, at: u32, count: u32) {
        self.apply(LocalMutation::InsertRows {
            sheet: S,
            at_visual_idx: at,
            count,
        });
    }

    fn delete_rows(&mut self, rows: std::ops::Range<u32>) {
        let axis = &self.wb.sheet(S).unwrap().rows;
        let rows = rows.map(|i| axis.id_at(i).unwrap()).collect();
        self.apply(LocalMutation::DeleteRows { sheet: S, rows });
    }

    fn delta(&self, seen: &[u8]) -> Vec<u8> {
        self.replica.export_delta_since(seen).unwrap()
    }

    fn receive(&mut self, delta: &[u8]) {
        self.now += 1;
        self.replica
            .import_remote_delta(&mut self.wb, delta, self.now)
            .unwrap();
    }

    fn undo(&mut self) {
        self.now += 1;
        self.replica.undo(&mut self.wb, self.now);
    }

    fn redo(&mut self) {
        self.now += 1;
        self.replica.redo(&mut self.wb, self.now);
    }
}

fn sync(a: &mut User, b: &mut User) {
    let to_b = a.delta(&b.replica.encode_state_vector());
    let to_a = b.delta(&a.replica.encode_state_vector());
    b.receive(&to_b);
    a.receive(&to_a);
    assert_eq!(a.wb, b.wb);
}

fn grid() -> Workbook {
    let mut wb = Workbook::new();
    wb.sheets[0].ensure_grid_size(20, 8).unwrap();
    wb.add_sheet("Kho hàng").unwrap();
    wb.sheets[1].ensure_grid_size(20, 8).unwrap();
    wb
}

fn rect(area: &str) -> VisualRect {
    let (a, b) = area.split_once(':').unwrap_or((area, area));
    let (r1, c1, ..) = parse_a1_cell(a).unwrap();
    let (r2, c2, ..) = parse_a1_cell(b).unwrap();
    VisualRect::normalized(r1, c1, r2, c2)
}

fn validation(wb: &Workbook, id: RuleId, area: &str, source: &str) -> DataValidationRule {
    let sheet = wb.sheet(S).unwrap();
    DataValidationRule {
        id,
        ranges: area
            .split(' ')
            .map(|a| sheet.stable_range(rect(a)).unwrap())
            .collect(),
        kind: DataValidationKind::List {
            source: source.into(),
            show_dropdown: true,
        },
        allow_blank: true,
        show_input_message: false,
        prompt_title: None,
        prompt_message: None,
        show_error_message: true,
        error_style: ValidationErrorStyle::Stop,
        error_title: None,
        error_message: None,
    }
}

fn format(wb: &Workbook, id: RuleId, area: &str, formula: &str) -> ConditionalFormatRule {
    let sheet = wb.sheet(S).unwrap();
    ConditionalFormatRule {
        id,
        ranges: area
            .split(' ')
            .map(|a| sheet.stable_range(rect(a)).unwrap())
            .collect(),
        priority: -1,
        stop_if_true: false,
        kind: ConditionalFormatKind::CellValue {
            operator: ComparisonOperator::Between,
            formula1: formula.into(),
            formula2: Some("10".into()),
            style: DxfStyle::default(),
        },
    }
}

/// Every rule and name as `area | formula`.
fn rules(wb: &Workbook) -> Vec<String> {
    let mut out = Vec::new();
    for sheet in &wb.sheets {
        let area = |ranges: &[_]| {
            let parts: Vec<String> = ranges
                .iter()
                .map(|r| {
                    let r = resolve_stable_range(r, &sheet.rows, &sheet.cols).unwrap();
                    let end =
                        rspreadsheet_model::format_a1(r.bottom_row, r.right_col, false, false);
                    let start = rspreadsheet_model::format_a1(r.top_row, r.left_col, false, false);
                    if start == end {
                        start
                    } else {
                        format!("{start}:{end}")
                    }
                })
                .collect();
            parts.join(" ")
        };
        for rule in &sheet.conditional_formats {
            let formulas = rule.kind.clone().formulas_mut()[0].clone();
            out.push(format!("{} | {formulas}", area(&rule.ranges)));
        }
        for rule in &sheet.data_validations {
            let formulas = rule.kind.clone().formulas_mut()[0].clone();
            out.push(format!("{} | {formulas}", area(&rule.ranges)));
        }
    }
    out.extend(
        wb.defined_names
            .iter()
            .map(|n| format!("{} | {}", n.name, n.formula)),
    );
    out
}

#[test]
fn ranges_and_formulas_follow_rows_and_columns() {
    // (area, formula, edit, expected). `+r@n` inserts n rows at r, `-a..b` deletes rows a..b.
    let cases = [
        // Absolute references keep their cells, relative ones their distance.
        ("B3:B6", "$D$3:$D$6", "+0@2", "B5:B8 | $D$5:$D$8"),
        ("B3:B6", "$D$3:$D$6", "+4@1", "B3:B7 | $D$3:$D$7"),
        ("B3:B6", "$D$3:$D$6", "-5..6", "B3:B5 | $D$3:$D$5"),
        ("B3:B6", "$D$3:$D$6", "-2..3", "B3:B5 | $D$3:$D$5"),
        ("B3:B6", "$D$3:$D$6", "-0..3", "B1:B3 | $D$1:$D$3"),
        ("B3:B6", "$D$8", "-7..8", "B3:B6 | #REF!"),
        ("B3:B6", "$D$8:$D$9", "-7..9", "B3:B6 | #REF!"),
        ("B3:B6", "D3", "-2..3", "B3:B5 | D3"),
        ("B3:B6", "D3", "-2..4", "B3:B4 | D3"),
        ("B3:B6", "D2", "-2..3", "B3:B5 | D2"),
        ("B3:B6", "D4", "-3..4", "B3:B5 | D4"),
        ("B3:B6", "D5", "+0@3", "B6:B9 | D8"),
        (
            "B3:B6",
            "COUNTIF($B$3:$B3,B3)>1",
            "-2..3",
            "B3:B5 | COUNTIF($B$3:$B3,B3)>1",
        ),
        // Another sheet does not move with this one.
        (
            "B3:B6",
            "'Kho hàng'!$A$3:$A$6",
            "+0@2",
            "B5:B8 | 'Kho hàng'!$A$3:$A$6",
        ),
        ("B3:B6", "'Kho hàng'!A3", "+0@2", "B5:B8 | 'Kho hàng'!A5"),
        // Beyond the grid, whole columns, whole rows, text that looks like a reference.
        ("B3:B6", "$D$900", "+0@2", "B5:B8 | $D$900"),
        ("B1:B1048576", "$D:$D", "+0@2", "B1:B1048576 | $D:$D"),
        ("B3:B1048576", "$3:$4", "+0@2", "B5:B1048576 | $5:$6"),
        ("B3:B6", "\"A1,$B$2\"", "+0@2", "B5:B8 | \"A1,$B$2\""),
        // Separate areas: the base cell is the corner of the area enclosing them.
        ("C5:C6 B3", "A3", "-2..3", "C4:C5 | B4"),
    ];
    for (area, formula, edit, expected) in cases {
        let mut user = User::new(1, &grid());
        user.add_format(area, formula);
        assert_eq!(rules(&user.wb), [format!("{area} | {formula}")]);
        let before = user.wb.clone();
        if let Some((at, count)) = edit.strip_prefix('+').and_then(|e| e.split_once('@')) {
            user.insert_rows(at.parse().unwrap(), count.parse().unwrap());
        } else {
            let (from, to) = edit[1..].split_once("..").unwrap();
            user.delete_rows(from.parse().unwrap()..to.parse().unwrap());
        }
        assert_eq!(rules(&user.wb), [expected], "{area} {formula} {edit}");
        user.undo();
        assert_eq!(user.wb, before, "{area} {formula} {edit}");
        user.redo();
        assert_eq!(rules(&user.wb), [expected]);
    }
}

#[test]
fn a_rule_without_rows_left_comes_back_with_them() {
    let mut user = User::new(1, &grid());
    user.add_validation("A3:A4", "\"x,y\"");
    user.delete_rows(2..4);
    assert!(rules(&user.wb).is_empty());
    user.undo();
    assert_eq!(rules(&user.wb), ["A3:A4 | \"x,y\""]);
}

#[test]
fn moving_a_row_keeps_every_cell_of_a_range() {
    let moved = |from: u32, to: u32| {
        let mut user = User::new(1, &grid());
        user.add_validation("A3:B6", "\"x\"");
        let row = user.wb.sheet(S).unwrap().rows.id_at(from).unwrap();
        user.apply(LocalMutation::MoveRow {
            sheet: S,
            row,
            target_visual_idx: to,
        });
        let after = rules(&user.wb);
        user.undo();
        assert_eq!(rules(&user.wb), ["A3:B6 | \"x\""]);
        after
    };
    assert_eq!(moved(2, 5), ["A3:B6 | \"x\""]);
    assert_eq!(moved(2, 9), ["A3:B5 A10:B10 | \"x\""]);
    assert_eq!(moved(9, 3), ["A3:B3 A5:B7 | \"x\""]);
    assert_eq!(moved(9, 0), ["A4:B7 | \"x\""]);
}

#[test]
fn names_follow_their_cells_and_sheet() {
    let mut user = User::new(1, &grid());
    let name = |name: &str, formula: &str| {
        Some(Record::DefinedName(DefinedName::new(name, None, formula)))
    };
    user.set(
        RecordKey::defined_name(None, "Đơn_Giá"),
        name("Đơn_Giá", "'Kho hàng'!$B$2:$B$9*2"),
    );
    user.set(
        RecordKey::defined_name(None, "ĐƠN_GIÁ"),
        name("ĐƠN_GIÁ", "'Kho hàng'!$B$2:$B$9"),
    );
    assert_eq!(rules(&user.wb), ["ĐƠN_GIÁ | 'Kho hàng'!$B$2:$B$9"]);
    let other = user.wb.sheets[1].id;
    user.apply(LocalMutation::InsertRows {
        sheet: other,
        at_visual_idx: 0,
        count: 1,
    });
    user.apply(LocalMutation::RenameSheet {
        sheet: other,
        new_name: "Kho".into(),
    });
    assert_eq!(rules(&user.wb), ["ĐƠN_GIÁ | Kho!$B$3:$B$10"]);
    user.apply(LocalMutation::RemoveSheet { sheet: other });
    assert_eq!(rules(&user.wb), ["ĐƠN_GIÁ | #REF!"]);
}

#[test]
fn concurrent_edits_converge() {
    let wb = grid();
    let (mut a, mut b) = (User::new(1, &wb), User::new(2, &wb));
    // Different rules at the same moment: both stay.
    let of_a = a.add_format("A1:A5", "1");
    b.add_format("B1:B5", "2");
    sync(&mut a, &mut b);
    assert_eq!(rules(&a.wb), ["A1:A5 | 1", "B1:B5 | 2"]);

    // The same rule: one of the two edits wins, whole.
    let RecordKey::ConditionalFormat(_, id) = of_a else {
        unreachable!()
    };
    a.set(
        of_a.clone(),
        Some(Record::ConditionalFormat(format(&a.wb, id, "A1:A9", "3"))),
    );
    b.set(
        of_a.clone(),
        Some(Record::ConditionalFormat(format(&b.wb, id, "A2:A3", "4"))),
    );
    sync(&mut a, &mut b);
    assert_eq!(rules(&a.wb).len(), 2);
    assert!(["A1:A9 | 3", "A2:A3 | 4"].contains(&rules(&a.wb)[0].as_str()));

    // Undo leaves alone what the other person changed since.
    let winner = if rules(&a.wb)[0] == "A1:A9 | 3" {
        &mut b
    } else {
        &mut a
    };
    let before = rules(&winner.wb);
    winner.undo();
    assert_eq!(rules(&winner.wb), before);
}

#[test]
fn the_later_of_two_overlapping_validations_wins_its_cells() {
    let wb = grid();
    let (mut a, mut b) = (User::new(1, &wb), User::new(2, &wb));
    a.add_validation("A1:C5", "$E1");
    b.now += 50;
    b.add_validation("B2:B3", "\"b\"");
    sync(&mut a, &mut b);
    assert_eq!(
        rules(&a.wb),
        ["A1:C1 A2:A3 C2:C3 A4:C5 | $E1", "B2:B3 | \"b\""]
    );

    // Cutting off the corner moves the base cell, and the relative reference with it.
    b.now += 50;
    b.add_validation("A1:C1", "\"c\"");
    sync(&mut a, &mut b);
    assert_eq!(
        rules(&a.wb),
        ["A2:A3 C2:C3 A4:C5 | $E2", "B2:B3 | \"b\"", "A1:C1 | \"c\""]
    );
}

#[test]
fn undoing_an_insert_keeps_a_link_someone_else_put_there() {
    let wb = grid();
    let (mut a, mut b) = (User::new(1, &wb), User::new(2, &wb));
    a.insert_rows(3, 1);
    sync(&mut a, &mut b);
    let sheet = b.wb.sheet(S).unwrap();
    let at = CellCoord::new(
        S,
        sheet.rows.id_at(3).unwrap(),
        sheet.cols.id_at(0).unwrap(),
    );
    let link = Hyperlink {
        target: "https://example.com".into(),
        location: None,
        tooltip: None,
        display: None,
    };
    b.set(
        RecordKey::Hyperlink(at),
        Some(Record::Hyperlink(link.clone())),
    );
    sync(&mut a, &mut b);
    a.undo();
    let shown =
        a.wb.sheet(S)
            .unwrap()
            .get_extra(at.row, at.col)
            .and_then(|e| e.hyperlink.clone());
    assert_eq!(shown, Some(link));
    b.undo();
    assert!(b
        .wb
        .sheet(S)
        .unwrap()
        .get_extra(at.row, at.col)
        .map_or(true, |e| e.hyperlink.is_none()));
}

#[test]
fn snapshots_and_late_joiners_get_every_record() {
    let mut wb = grid();
    let rule = validation(&wb, RuleId(1), "A1:A3", "$C$1:$C$3");
    wb.sheets[0].data_validations.push(rule);
    wb.defined_names
        .push(DefinedName::new("Bảng", Some(S), "$A$1"));
    let mut a = User::new(1, &wb);
    assert_eq!(rules(&a.wb), rules(&wb));
    a.add_format("B1:B2", "$C$1");
    let removed = a.add_format("B5", "7");
    a.set(removed, None);

    let mut joined = User {
        replica: CollabReplica::new(3),
        wb: Workbook::empty(),
        now: 5000,
    };
    let snapshot = a.replica.export_compacted_snapshot(&a.wb);
    joined
        .replica
        .import_compacted_snapshot(&mut joined.wb, &snapshot)
        .unwrap();
    assert_eq!(joined.wb, a.wb);

    a.replica.compact_oplog();
    let mut late = User {
        replica: CollabReplica::new(4),
        wb: Workbook::empty(),
        now: 5000,
    };
    let delta = a.delta(&late.replica.encode_state_vector());
    late.receive(&delta);
    assert_eq!(late.wb, a.wb);
    late.insert_rows(0, 1);
    assert_eq!(
        rules(&late.wb),
        ["B2:B3 | $C$2", "A2:A4 | $C$2:$C$4", "Bảng | $A$2"]
    );
}

/// xorshift, so a failing seed can be repeated.
struct Random(u64);

impl Random {
    fn below(&mut self, n: u32) -> u32 {
        self.0 ^= self.0 << 13;
        self.0 ^= self.0 >> 7;
        self.0 ^= self.0 << 17;
        (self.0 % u64::from(n)) as u32
    }
}

#[test]
fn any_delivery_order_converges() {
    for seed in 1..=60u64 {
        let mut random = Random(seed * 7919);
        let wb = grid();
        let mut users: Vec<User> = (1..=3).map(|peer| User::new(peer, &wb)).collect();
        for _round in 0..3 {
            let mut deltas = Vec::new();
            for user in &mut users {
                for _ in 0..3 {
                    let before = user.replica.encode_state_vector();
                    let top = random.below(10) + 1;
                    let area = format!("A{top}:C{}", top + random.below(5));
                    match random.below(7) {
                        0 => drop(user.add_format(&area, &format!("$D${top}+A{top}"))),
                        1 => drop(user.add_validation(&area, "$D$2:$D$8")),
                        2 => user.insert_rows(random.below(12), 1 + random.below(2)),
                        3 => user.delete_rows(top..top + 1 + random.below(3)),
                        4 => user.undo(),
                        5 => {
                            let row: RowId = user.wb.sheet(S).unwrap().rows.id_at(top).unwrap();
                            let target_visual_idx = random.below(12);
                            user.apply(LocalMutation::MoveRow {
                                sheet: S,
                                row,
                                target_visual_idx,
                            });
                        }
                        _ => {
                            let first = user.wb.sheet(S).unwrap().conditional_formats.first();
                            if let Some(id) = first.map(|r| r.id) {
                                let edited = format(&user.wb, id, &area, "$E$3");
                                let record = (random.below(3) > 0)
                                    .then_some(Record::ConditionalFormat(edited));
                                user.set(RecordKey::ConditionalFormat(S, id), record);
                            }
                        }
                    }
                    deltas.push(user.delta(&before));
                }
            }
            for user in &mut users {
                let mut order: Vec<usize> = (0..deltas.len()).collect();
                for i in (1..order.len()).rev() {
                    order.swap(i, random.below(i as u32 + 1) as usize);
                }
                for i in order {
                    user.receive(&deltas[i]);
                }
            }
            assert_eq!(users[0].wb, users[1].wb, "seed {seed}");
            assert_eq!(users[1].wb, users[2].wb, "seed {seed}");
        }
    }
}
