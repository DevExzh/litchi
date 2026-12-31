//! Stored Excel results and defined names across tab edits.
use litchi_core::{Position, sheet::WorkbookTrait};
use litchi_xlsb::{Package, sheet::State};

fn source() -> Package {
    let wire = include_bytes!("../../../test-data/ooxml/xlsb/patches/rename-with-readers.patch");
    let len = u64::from_le_bytes(wire[8..16].try_into().unwrap()) as usize;
    Package::from_bytes(&wire[32..32 + len]).unwrap()
}

#[test]
fn changed_tab_spans_invalidate_direct_and_named_readers() {
    let book = source();
    for op in ["move", "remove", "inside", "outside"] {
        let mut e = book.edit().unwrap();
        match op {
            "move" => {
                e.move_sheet(Position::new(1), Position::new(3)).unwrap();
            },
            "remove" => {
                e.remove_sheet("Sb").unwrap();
            },
            _ => {
                e.insert_sheet(
                    Position::new(usize::from(op == "inside")),
                    "New".to_owned(),
                    State::Visible,
                )
                .unwrap();
            },
        }
        let change = e.commit().unwrap();
        let retained = |book: &Package, row: u32| {
            let ws = book.workbook().unwrap().worksheet_by_name("Calc").unwrap();
            ws.get_cell(row - 1, 0).unwrap().cached_value().is_some()
        };
        for (row, keep) in [
            (1, op == "outside"),                     // SUM(Sa:Sc!A1)
            (9, op != "remove"),                      // Sb!A1+1
            (13, true),                               // Sa!A1+1
            (14, op == "outside"),                    // SUM(N3D)
            (18, matches!(op, "inside" | "outside")), // SUM(Sb:Sc!A1)
            (22, op == "outside"),                    // A1*2
            (23, op == "outside"),                    // SUM(NN) via N3D
        ] {
            assert!(retained(&book, row));
            assert_eq!(retained(change.package(), row), keep, "{op} A{row}");
        }
        let undo = change.package().apply(&change.patch().inverse()).unwrap();
        assert_eq!(undo.package().to_bytes().unwrap(), book.to_bytes().unwrap());
    }
}
