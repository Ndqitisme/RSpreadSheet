//! Moving, hiding and colouring sheets by two users at once.

use rspreadsheet_collab::{CollabReplica, LocalMutation};
use rspreadsheet_model::{SheetId, SheetVisibility, Workbook};

struct Peer {
    wb: Workbook,
    rep: CollabReplica,
}

impl Peer {
    fn new(id: u32, base: &Workbook) -> Self {
        let mut rep = CollabReplica::new(id);
        rep.bootstrap_from_workbook(base, 100);
        Self {
            wb: base.clone(),
            rep,
        }
    }

    fn apply(&mut self, mutation: LocalMutation, now: u64) {
        self.rep
            .try_apply_local_mutation(&mut self.wb, mutation, now)
            .unwrap();
    }

    fn names(&self) -> Vec<&str> {
        self.wb.sheets.iter().map(|s| &*s.name).collect()
    }
}

fn exchange(a: &mut Peer, b: &mut Peer, now: u64) {
    let to_b = a.rep.export_delta_since(&b.rep.encode_state_vector());
    let to_a = b.rep.export_delta_since(&a.rep.encode_state_vector());
    a.rep
        .import_remote_delta(&mut a.wb, &to_a.unwrap(), now)
        .unwrap();
    b.rep
        .import_remote_delta(&mut b.wb, &to_b.unwrap(), now)
        .unwrap();
    assert_eq!(a.wb, b.wb);
}

fn two_peers() -> (Peer, Peer, Vec<SheetId>) {
    let mut base = Workbook::new();
    for name in ["Sheet2", "Sheet3", "Sheet4"] {
        base.add_sheet(name).unwrap();
    }
    let ids = base.sheets.iter().map(|s| s.id).collect();
    (Peer::new(1, &base), Peer::new(2, &base), ids)
}

fn visible(sheet: SheetId, visible: SheetVisibility) -> LocalMutation {
    LocalMutation::SetSheetVisible { sheet, visible }
}

#[test]
fn a_move_a_hide_a_colour_and_a_rename_made_at_once_all_survive() {
    let (mut a, mut b, ids) = two_peers();
    let sheet = ids[0];
    a.apply(
        LocalMutation::MoveSheet {
            sheet,
            target_idx: 2,
        },
        200,
    );
    a.apply(visible(sheet, SheetVisibility::Hidden), 201);
    b.apply(
        LocalMutation::SetSheetTabColor {
            sheet,
            argb: Some(0xFF00_AA00),
        },
        300,
    );
    b.apply(
        LocalMutation::RenameSheet {
            sheet,
            new_name: "Kho".to_owned(),
        },
        301,
    );
    exchange(&mut a, &mut b, 400);
    assert_eq!(a.names(), ["Sheet2", "Sheet3", "Kho", "Sheet4"]);
    let moved = a.wb.sheet(sheet).unwrap();
    assert_eq!(moved.visible, SheetVisibility::Hidden);
    assert_eq!(moved.tab_color_argb, Some(0xFF00_AA00));

    // The one who hid the sheet takes back only that and the move.
    a.rep.undo(&mut a.wb, 500);
    a.rep.undo(&mut a.wb, 501);
    exchange(&mut a, &mut b, 600);
    assert_eq!(b.names(), ["Kho", "Sheet2", "Sheet3", "Sheet4"]);
    let back = b.wb.sheet(sheet).unwrap();
    assert_eq!(back.visible, SheetVisibility::Visible);
    assert_eq!(back.tab_color_argb, Some(0xFF00_AA00));
}

#[test]
fn hiding_a_sheet_someone_deleted_does_not_bring_it_back() {
    let (mut a, mut b, ids) = two_peers();
    a.apply(LocalMutation::RemoveSheet { sheet: ids[1] }, 200);
    b.apply(visible(ids[1], SheetVisibility::Hidden), 300);
    exchange(&mut a, &mut b, 400);
    assert_eq!(a.names(), ["Sheet1", "Sheet3", "Sheet4"]);
}

#[test]
fn two_users_hiding_the_last_sheets_leave_one_visible() {
    let (mut a, mut b, ids) = two_peers();
    for &id in &ids[..3] {
        a.apply(visible(id, SheetVisibility::Hidden), 200);
    }
    let last = visible(ids[3], SheetVisibility::Hidden);
    assert!(a
        .rep
        .try_apply_local_mutation(&mut a.wb, last.clone(), 201)
        .is_err());
    b.apply(last, 300);
    exchange(&mut a, &mut b, 400);
    let shown: Vec<_> = a
        .wb
        .sheets
        .iter()
        .filter(|s| s.visible == SheetVisibility::Visible)
        .collect();
    assert_eq!(shown.len(), 1);
}

#[test]
fn sheets_added_at_once_can_be_moved_apart() {
    let (mut a, mut b, _) = two_peers();
    for (peer, name) in [(&mut a, "A"), (&mut b, "B")] {
        peer.apply(
            LocalMutation::AddSheet {
                name: name.to_owned(),
            },
            200,
        );
    }
    exchange(&mut a, &mut b, 300);
    let order = a.wb.sheets.iter().map(|s| s.id).collect::<Vec<_>>();
    a.apply(
        LocalMutation::MoveSheet {
            sheet: order[0],
            target_idx: 4,
        },
        400,
    );
    exchange(&mut a, &mut b, 500);
    assert_eq!(b.wb.sheets[4].id, order[0]);
    a.rep.undo(&mut a.wb, 600);
    exchange(&mut a, &mut b, 700);
    let undone: Vec<_> = b.wb.sheets.iter().map(|s| s.id).collect();
    assert_eq!(undone, order);
}

#[test]
fn a_newcomer_after_compaction_sees_order_visibility_and_colour() {
    let (mut a, _, _) = two_peers();
    a.apply(
        LocalMutation::AddSheet {
            name: "Mới".to_owned(),
        },
        200,
    );
    let sheet = a.wb.sheets[4].id;
    a.apply(
        LocalMutation::MoveSheet {
            sheet,
            target_idx: 0,
        },
        201,
    );
    a.apply(visible(sheet, SheetVisibility::Hidden), 202);
    let argb = Some(0xFFFF_0000);
    a.apply(LocalMutation::SetSheetTabColor { sheet, argb }, 203);
    a.rep.compact_oplog();
    let mut late = Peer {
        wb: Workbook::empty(),
        rep: CollabReplica::new(9),
    };
    let delta = a.rep.export_delta_since(&late.rep.encode_state_vector());
    late.rep
        .import_remote_delta(&mut late.wb, &delta.unwrap(), 300)
        .unwrap();
    assert!(a.names().starts_with(&["Mới"]), "{:?}", a.names());
    let first = &late.wb.sheets[0];
    assert_eq!((&*first.name, first.visible), ("Mới", SheetVisibility::Hidden));
    assert_eq!(first.tab_color_argb, argb);
}
