//! Whole-line edits in frozen and split worksheet windows.
use super::{BatchItem, BatchMode, File, open_owner, text};
use litchi_xls::view::{PaneType::LowerRight, Range};
use litchi_xls::writer::view::{Pane, Selection, View};

fn source(pane: Pane) -> Vec<u8> {
    let mut builder = litchi_xls::Builder::new();
    let data = builder.add_worksheet("Data").unwrap();
    builder.write_number(data, 11, 9, 123.0).unwrap();
    let selection = Selection::new(
        LowerRight,
        11,
        9,
        0,
        vec![Range::new(11, 12, 9, 10).unwrap()],
    )
    .unwrap();
    let mut view = View::default();
    view.put_pane(pane, vec![selection]).unwrap();
    builder.put_view(data, view).unwrap();
    builder.build().unwrap().to_bytes().unwrap()
}

fn lines(insert: bool) -> [BatchItem<'static>; 2] {
    [("row", "/Data/row[2]"), ("column", "/Data/col[B]")].map(|(kind, path)| {
        let mut item = BatchItem::new(if insert { "add" } else { "remove" });
        if insert {
            item.parent = Some("/Data".into());
            item.kind = Some(kind.into());
            item.index = Some(1);
        } else {
            item.path = Some(path.into());
        }
        item
    })
}

fn view(file: &File) -> litchi_xls::view::View {
    let bytes = file.to_bytes().unwrap();
    let reader = litchi_xls::raw::Reader::new(std::io::Cursor::new(bytes)).unwrap();
    reader
        .xls_worksheet(0)
        .unwrap()
        .worksheet_view()
        .unwrap()
        .clone()
}

#[test]
fn a_split_stays_in_twips_and_a_freeze_counts_lines() {
    for pane in [
        Pane::frozen(3, 2).unwrap(),
        Pane::split(2500, 2000, 9, 8, LowerRight).unwrap(),
    ] {
        let original = source(pane);
        let book = open_owner(&original, false);
        for (insert, row, col) in [(true, 12, 10), (false, 10, 8)] {
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let step = book.batch(lines(insert), mode).unwrap();
                let window = view(step.file());
                let pane = window.pane().unwrap();
                let geometry = (
                    pane.horizontal_split(),
                    pane.vertical_split(),
                    pane.bottom_pane_top_row(),
                    pane.right_pane_left_column(),
                );
                assert_eq!(
                    geometry,
                    match (window.has_frozen_panes(), insert) {
                        (true, true) => (3, 4, 4, 3),
                        (true, false) => (1, 2, 2, 1),
                        (false, true) => (2500, 2000, 10, 9),
                        (false, false) => (2500, 2000, 8, 7),
                    }
                );
                let sel = &window.selections()[0];
                assert_eq!((sel.active_row(), sel.active_column()), (row, col));
                assert_eq!(
                    sel.ranges(),
                    [Range::new(row, row + 1, col, col + 1).unwrap()]
                );
                assert_eq!(
                    text(step.file(), if insert { "/Data/K13" } else { "/Data/I11" }),
                    "123"
                );
                assert!(
                    step.patch()
                        .inverse()
                        .apply(step.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == original
                );
            }
        }
    }
}

#[test]
fn excel_frozen_headings_change_only_above_and_left_of_the_boundary() {
    let original = include_bytes!(
        "../../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xls"
    );
    let book = open_owner(original, true);
    for (at, expected) in [(0, "C3"), (1, "B2")] {
        let mut edits = lines(true);
        for edit in &mut edits {
            edit.parent = Some("/Sheet1".into());
            edit.index = Some(at);
        }
        // Column B is in an Excel table, but row 2 can be inserted.
        let count = if at == 0 { 2 } else { 1 };
        let commit = book.batch(&edits[..count], BatchMode::Atomic).unwrap();
        assert_eq!(
            super::cell_moves::property(commit.file(), "/Sheet1", "freeze").as_deref(),
            Some(expected)
        );
        assert!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == original
        );
    }
}
