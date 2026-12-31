use super::*;
use litchi_core::Position;
use litchi_core::sheet::WorkbookTrait;
use std::path::Path;

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/ole/xls")
            .join(name),
    )
    .expect("XLS fixture")
}

fn three_sheets() -> Vec<u8> {
    let mut builder = crate::Builder::new();
    let first = builder.add_worksheet("First").unwrap();
    let second = builder.add_worksheet("Second").unwrap();
    let third = builder.add_worksheet("Third").unwrap();
    builder.write_number(first, 0, 0, 1.0).unwrap();
    builder.write_string(second, 1, 1, "two").unwrap();
    builder.write_number(third, 2, 2, 3.0).unwrap();
    builder.write_formula(first, 3, 0, "A1*2").unwrap();
    builder.build().unwrap().to_bytes().unwrap()
}

/// Every tab's name and cell projection (value and rendered formula), by
/// name, from the complete reader.
fn contents(bytes: &[u8]) -> Vec<(String, Vec<String>)> {
    let reader = Reader::new(Cursor::new(bytes.to_vec())).unwrap();
    let mut out = Vec::new();
    for (index, name) in reader.worksheet_names().iter().enumerate() {
        let worksheet = reader.xls_worksheet(index).unwrap();
        let cells = worksheet
            .stored_cells()
            .map(|cell| {
                format!(
                    "{}:{}={:?}{}",
                    cell.row(),
                    cell.column(),
                    cell.value(),
                    cell.formula()
                        .map(|formula| format!(" ={formula}"))
                        .unwrap_or_default()
                )
            })
            .collect();
        out.push((name.clone(), cells));
    }
    out
}

fn names(snapshot: &Snapshot) -> Vec<String> {
    tabs::catalog(snapshot.workbook_stream())
        .unwrap()
        .into_iter()
        .map(|tab| tab.name)
        .collect()
}

fn values_only(value: Vec<(String, Vec<String>)>) -> Vec<(String, Vec<String>)> {
    value
        .into_iter()
        .map(|(name, cells)| {
            let cells = cells
                .into_iter()
                .map(|cell| match cell.find(" =") {
                    Some(at) => format!("{} (formula)", &cell[..at]),
                    None => cell,
                })
                .collect();
            (name, cells)
        })
        .collect()
}

fn sorted(mut value: Vec<(String, Vec<String>)>) -> Vec<(String, Vec<String>)> {
    value.sort();
    value
}

#[test]
fn reorder_moves_tabs_and_keeps_every_cell_and_reference() {
    let bytes = three_sheets();
    let source = Snapshot::from_bytes(bytes.clone(), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.reorder_sheets(&[
        Selector::Name("third"),
        Selector::Position(Position::new(0)),
        Selector::Name("SECOND"),
    ])
    .unwrap();
    let (target, patch) = edit.commit().unwrap().into_parts();
    assert_eq!(names(&target), ["Third", "First", "Second"]);
    assert_eq!(sorted(contents(&bytes)), sorted(contents(target.bytes())));
    // Exact and semantic inverses restore the source tab order.
    assert_eq!(patch.inverse().apply(&target).unwrap().bytes(), &bytes[..]);
    let restored = patch.semantic().inverse().apply(&target).unwrap();
    assert_eq!(
        names(&restored.into_parts().0),
        ["First", "Second", "Third"]
    );
    // The semantic patch replays against the source and round-trips JSON.
    let json = patch.semantic().to_deterministic_json().unwrap();
    let replayed = SemanticPatch::from_deterministic_json(&json)
        .unwrap()
        .apply(&source)
        .unwrap();
    assert_eq!(replayed.into_parts().0.bytes(), target.bytes());
}

#[test]
fn identity_reorder_is_an_exact_noop() {
    let bytes = three_sheets();
    let source = Snapshot::from_bytes(bytes.clone(), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.reorder_sheets(&[
        Selector::Position(Position::new(0)),
        Selector::Position(Position::new(1)),
        Selector::Position(Position::new(2)),
    ])
    .unwrap();
    let commit = edit.commit().unwrap();
    assert!(!commit.diagnostics().changed());
    let (target, patch) = commit.into_parts();
    assert!(patch.is_noop());
    assert_eq!(target.bytes(), &bytes[..]);
}

#[test]
fn reorder_refuses_incomplete_repeated_and_unknown_orders() {
    let source = Snapshot::from_bytes(three_sheets(), Limits::default()).unwrap();
    for order in [
        vec![
            Selector::Position(Position::new(0)),
            Selector::Position(Position::new(1)),
        ],
        vec![
            Selector::Position(Position::new(0)),
            Selector::Position(Position::new(0)),
            Selector::Position(Position::new(1)),
        ],
        vec![
            Selector::Name("Nope"),
            Selector::Position(Position::new(0)),
            Selector::Position(Position::new(1)),
        ],
        vec![
            Selector::Position(Position::new(3)),
            Selector::Position(Position::new(0)),
            Selector::Position(Position::new(1)),
        ],
    ] {
        let mut edit = source.edit();
        assert!(edit.reorder_sheets(&order).is_err());
        assert!(edit.tab_change.is_none(), "refusal left a staged change");
    }
}

#[test]
fn insert_adds_an_empty_unselected_worksheet() {
    let bytes = three_sheets();
    let source = Snapshot::from_bytes(bytes.clone(), Limits::default()).unwrap();
    for position in 0..=3 {
        let mut edit = source.edit();
        edit.insert_sheet(Position::new(position), "Added").unwrap();
        let (target, patch) = edit.commit().unwrap().into_parts();
        let mut expected = vec!["First", "Second", "Third"];
        expected.insert(position, "Added");
        assert_eq!(names(&target), expected);
        let after = contents(target.bytes());
        let added = after.iter().find(|(name, _)| name == "Added").unwrap();
        assert!(added.1.is_empty());
        let mut before = contents(&bytes);
        before.push(("Added".into(), Vec::new()));
        assert_eq!(sorted(before), sorted(after));
        assert_eq!(patch.inverse().apply(&target).unwrap().bytes(), &bytes[..]);
        // The semantic inverse removes the still-empty inserted worksheet.
        let restored = patch.semantic().inverse().apply(&target).unwrap();
        assert_eq!(
            names(&restored.into_parts().0),
            ["First", "Second", "Third"]
        );
        // A later edit can write into the inserted worksheet.
        let mut edit = target.edit();
        edit.insert_cell(
            Selector::Name("added"),
            Reference::new(4, 4).unwrap(),
            Value::Number(9.0),
        )
        .unwrap();
        let written = edit.commit().unwrap().into_parts().0;
        let added = contents(written.bytes())
            .into_iter()
            .find(|(name, _)| name == "Added")
            .unwrap();
        assert_eq!(added.1, ["4:4=Float(9.0)"]);
    }
}

#[test]
fn insert_refuses_invalid_and_caseless_duplicate_names() {
    let source = Snapshot::from_bytes(three_sheets(), Limits::default()).unwrap();
    for name in [
        "",
        "first",
        "FIRST",
        "bad/name",
        "'quoted'",
        &"x".repeat(32),
    ] {
        let mut edit = source.edit();
        assert!(
            edit.insert_sheet(Position::new(0), name).is_err(),
            "{name:?} was admitted"
        );
    }
    let mut edit = source.edit();
    assert!(edit.insert_sheet(Position::new(4), "Late").is_err());
}

#[test]
fn remove_drops_a_tab_and_restores_exactly() {
    let mut builder = crate::Builder::new();
    let keep = builder.add_worksheet("Keep").unwrap();
    let drop = builder.add_worksheet("Drop").unwrap();
    builder.write_number(keep, 0, 0, 1.0).unwrap();
    builder.write_string(drop, 0, 0, "gone").unwrap();
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let source = Snapshot::from_bytes(bytes.clone(), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.remove_sheet(Selector::Name("DROP")).unwrap();
    let (target, patch) = edit.commit().unwrap().into_parts();
    assert_eq!(names(&target), ["Keep"]);
    assert!(target.inner.shared_strings.is_empty());
    assert_eq!(
        contents(target.bytes()),
        [("Keep".into(), vec!["0:0=Float(1.0)".to_string()])]
    );
    assert_eq!(patch.inverse().apply(&target).unwrap().bytes(), &bytes[..]);
    // The removed content is not semantically restorable without the
    // exact artifact patch.
    assert!(matches!(
        patch.semantic().inverse().apply(&target),
        Err(Error::UnsupportedFeature(_))
    ));
    // The forward semantic patch replays on the same source.
    let replayed = patch.semantic().apply(&source).unwrap().into_parts().0;
    assert_eq!(replayed.bytes(), target.bytes());
}

#[test]
fn removal_keeps_shared_strings_and_remaps_later_slots_across_continue_records() {
    let mut builder = crate::Builder::new();
    let drop = builder.add_worksheet("Drop").unwrap();
    let keep = builder.add_worksheet("Keep").unwrap();
    builder
        .write_string(drop, 0, 0, &"gone".repeat(3000))
        .unwrap();
    builder.write_string(drop, 1, 0, "both").unwrap();
    builder.write_string(keep, 0, 0, "both").unwrap();
    builder
        .write_string(keep, 1, 0, &"漢".repeat(5000))
        .unwrap();
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let source = Snapshot::from_bytes(bytes.clone(), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.remove_sheet(0.into()).unwrap();
    let (target, patch) = edit.commit().unwrap().into_parts();
    assert_eq!(contents(target.bytes()), contents(&bytes)[1..]);
    assert_eq!(target.inner.shared_strings.len(), 2);
    assert_eq!(patch.inverse().apply(&target).unwrap().bytes(), &bytes[..]);
}

#[test]
fn removal_requires_a_tab_and_drops_unreferenced_local_names() {
    let source = Snapshot::from_bytes(
        crate::Package::new().unwrap().to_bytes().unwrap(),
        Limits::default(),
    )
    .unwrap();
    let mut edit = source.edit();
    assert!(
        edit.remove_sheet(Selector::Position(Position::new(0)))
            .is_err()
    );

    // Sheet1 owns the sheet-scoped Print_Area name.
    let source =
        Snapshot::from_bytes(fixture("SimpleWithPrintArea.xls"), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.remove_sheet(Selector::Name("Sheet1")).unwrap();
    let (target, patch) = edit.commit().unwrap().into_parts();
    assert_eq!(names(&target), ["Sheet2", "Sheet3"]);
    assert!(
        Reader::new(Cursor::new(target.bytes().to_vec()))
            .unwrap()
            .defined_names()
            .is_empty()
    );
    assert_eq!(
        patch.inverse().apply(&target).unwrap().bytes(),
        source.bytes()
    );
    // Sheet2 is unreferenced; the name keeps its scope and target.
    let mut edit = source.edit();
    edit.remove_sheet(Selector::Name("Sheet2")).unwrap();
    let target = edit.commit().unwrap().into_parts().0;
    assert_eq!(names(&target), ["Sheet1", "Sheet3"]);
    let reader = Reader::new(Cursor::new(target.bytes().to_vec())).unwrap();
    let name = &reader.defined_names()[0];
    assert_eq!(name.scope, crate::NameScope::Worksheet(0));
    assert_eq!(name.formula.as_deref(), Some("='Sheet1'!$A$1:$C$5"));
}

/// `FormulaSheetRange.xls` holds 3-D references over a tab range.
#[test]
fn three_dimensional_ranges_follow_surviving_endpoints() {
    let bytes = fixture("FormulaSheetRange.xls");
    let source = Snapshot::from_bytes(bytes.clone(), Limits::default()).unwrap();
    let catalog = names(&source);
    let formulas = |bytes: &[u8]| -> Vec<String> {
        contents(bytes)
            .into_iter()
            .flat_map(|(_, cells)| cells)
            .filter(|cell| cell.contains(" ="))
            .collect()
    };
    let before = formulas(&bytes);
    assert!(
        before
            .iter()
            .any(|cell| cell.contains(':') && cell.contains('!'))
    );
    // Moving the first tab (outside every 3-D range) to the end keeps every
    // range contiguous and its rendered formula unchanged.
    let mut order: Vec<_> = (1..catalog.len()).map(Selector::from).collect();
    order.push(Selector::Position(Position::new(0)));
    let mut edit = source.edit();
    edit.reorder_sheets(&order).unwrap();
    let target = edit.commit().unwrap().into_parts().0;
    assert_eq!(formulas(target.bytes()).len(), before.len());
    assert_eq!(sorted(contents(&bytes)), sorted(contents(target.bytes())));
    for (removed, expected) in [
        (1, "Sheet3:Sheet5"),
        (2, "Sheet2:Sheet5"),
        (4, "Sheet2:Sheet4"),
    ] {
        let mut edit = source.edit();
        edit.remove_sheet(Selector::from(removed)).unwrap();
        let (target, patch) = edit.commit().unwrap().into_parts();
        let cells = formulas(target.bytes());
        assert_eq!(cells.len(), 2);
        assert!(
            !cells.iter().any(|cell| cell.contains("Float(")),
            "stale results: {cells:?}"
        );
        assert!(
            cells.iter().all(|cell| cell.contains(expected)),
            "{cells:?}"
        );
        assert_eq!(
            patch.inverse().apply(&target).unwrap().bytes(),
            source.bytes()
        );
        assert_eq!(
            patch
                .semantic()
                .apply(&source)
                .unwrap()
                .into_parts()
                .0
                .bytes(),
            target.bytes()
        );
    }
    let mut edit = source.edit();
    edit.insert_sheet(Position::new(2), "Inside").unwrap();
    let added = edit.commit().unwrap().into_parts().0;
    assert!(
        formulas(added.bytes())
            .iter()
            .all(|cell| cell.contains("Sheet2:Sheet5"))
    );
}

#[test]
fn crossing_a_neighbouring_endpoint_is_not_a_swap() {
    let source = Snapshot::from_bytes(fixture("FormulaSheetRange.xls"), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.remove_sheet(2.into()).unwrap();
    let source = edit.commit().unwrap().into_parts().0;
    let mut edit = source.edit();
    edit.remove_sheet(2.into()).unwrap();
    let source = edit.commit().unwrap().into_parts().0;
    for (from, to, span) in [
        (1, 2, "'Sheet5'!"),
        (2, 1, "'Sheet2'!"),
        (0, 0, "'Sheet5:Sheet2'!"),
    ] {
        let mut edit = source.edit();
        if from == to {
            edit.reorder_sheets(&[0.into(), 2.into(), 1.into()])
                .unwrap();
        } else {
            edit.move_sheet(from, to).unwrap();
        }
        let (target, patch) = edit.commit().unwrap().into_parts();
        let cells = &contents(target.bytes())[0].1;
        assert!(cells.iter().any(|cell| cell.contains(span)), "{cells:?}");
        let json = patch.semantic().to_deterministic_json().unwrap();
        let semantic = SemanticPatch::from_deterministic_json(&json).unwrap();
        assert_eq!(
            semantic.apply(&source).unwrap().into_parts().0.bytes(),
            target.bytes()
        );
        let restored = semantic.inverse().apply(&target).unwrap().into_parts().0;
        assert_eq!(contents(restored.bytes()), contents(source.bytes()));
        assert_eq!(
            patch.inverse().apply(&target).unwrap().bytes(),
            source.bytes()
        );
    }
}

#[test]
fn swapping_endpoints_invalidates_order_sensitive_consumers() {
    let mut bytes = fixture("FormulaSheetRange.xls");
    // Change the first formula's optimized SUM to CONCATENATE, preserving
    // the original 3-D operand and the size of the Formula record.
    let formula = [0x3a, 0, 0, 10, 0, 0, 0xc0, 0x19, 0x10, 0, 0];
    let at = bytes
        .windows(formula.len())
        .position(|w| w == formula)
        .unwrap();
    bytes[at + 7..at + 11].copy_from_slice(&[0x42, 1, 0x50, 1]);
    let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.reorder_sheets(&[0.into(), 4.into(), 2.into(), 3.into(), 1.into()])
        .unwrap();
    let (target, patch) = edit.commit().unwrap().into_parts();
    let cells = &contents(target.bytes())[0].1;
    assert!(
        cells
            .iter()
            .any(|s| s.contains("CONCATENATE") && !s.contains("Float("))
    );
    assert!(
        cells
            .iter()
            .any(|s| s.contains("SUM(") && s.contains("Float(60.0)"))
    );
    assert_eq!(
        patch.inverse().apply(&target).unwrap().bytes(),
        source.bytes()
    );
}

#[test]
fn removing_chart_hosts_and_sources_keeps_the_other_drawings() {
    for (file, tab) in [
        ("WithChart.xls", "Sheet1"),
        ("WithThreeCharts.xls", "Sheet2"),
        ("SimpleScatterChart.xls", "Chart1"),
        ("SimpleWithImages.xls", "Sheet1"),
    ] {
        let source = Snapshot::from_bytes(fixture(file), Limits::default()).unwrap();
        let mut edit = source.edit();
        edit.remove_sheet(Selector::Name(tab)).unwrap();
        let (target, patch) = edit.commit().unwrap().into_parts();
        assert!(!names(&target).iter().any(|name| name == tab));
        assert_eq!(
            patch.inverse().apply(&target).unwrap().bytes(),
            source.bytes()
        );
        if file == "SimpleWithImages.xls" {
            assert!(!source.workbook_stream().is_empty());
            assert!(target.workbook_stream().len() < source.workbook_stream().len() / 2);
        }
    }
}

#[test]
fn a_tab_change_is_exclusive_within_its_edit() {
    let source = Snapshot::from_bytes(three_sheets(), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.set_value(
        Selector::Position(Position::new(0)),
        Reference::new(0, 0).unwrap(),
        Value::Number(5.0),
    )
    .unwrap();
    assert!(
        edit.reorder_sheets(&[
            Selector::Position(Position::new(2)),
            Selector::Position(Position::new(1)),
            Selector::Position(Position::new(0))
        ])
        .is_err()
    );
    let mut edit = source.edit();
    edit.insert_sheet(Position::new(0), "New").unwrap();
    assert!(
        edit.set_value(
            Selector::Name("First"),
            Reference::new(0, 0).unwrap(),
            Value::Number(5.0)
        )
        .is_err()
    );
    assert!(edit.insert_sheet(Position::new(0), "Other").is_err());
    let mut other = source.edit();
    other
        .set_value(
            Selector::Name("First"),
            Reference::new(0, 0).unwrap(),
            Value::Number(5.0),
        )
        .unwrap();
    assert!(matches!(
        edit.join(other),
        Err(JoinError::StructuralConflicts(_))
    ));
}

/// Every corpus workbook either accepts or refuses each tab-structure
/// change with a typed error; an accepted change reopens under the complete
/// reader, keeps every tab's cells, and inverts exactly.
#[test]
fn corpus_tab_changes_reopen_or_refuse() {
    let directory = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/ole/xls");
    let mut accepted = 0_usize;
    let mut names_seen = 0_usize;
    for entry in std::fs::read_dir(directory).unwrap() {
        let path = entry.unwrap().path();
        if path.extension().and_then(|value| value.to_str()) != Some("xls") {
            continue;
        }
        let bytes = std::fs::read(&path).unwrap();
        let Ok(source) = Snapshot::from_bytes(bytes.clone(), Limits::default()) else {
            continue;
        };
        let count = names(&source).len();
        names_seen += count;
        let before = sorted(contents(&bytes));
        let mut attempts: Vec<Box<dyn Fn(&mut Edit) -> Result<()>>> = Vec::new();
        attempts.push(Box::new(move |edit| {
            let order: Vec<_> = (0..count).rev().map(Selector::from).collect();
            edit.reorder_sheets(&order)
        }));
        attempts.push(Box::new(|edit| {
            edit.insert_sheet(Position::new(0), "Inserted Tab")
        }));
        for position in 0..count {
            attempts.push(Box::new(move |edit| {
                edit.remove_sheet(Selector::Position(Position::new(position)))
            }));
        }
        for (index, attempt) in attempts.iter().enumerate() {
            let mut edit = source.edit();
            if attempt(&mut edit).is_err() {
                continue;
            }
            let (target, patch) = edit
                .commit()
                .unwrap_or_else(|error| {
                    panic!(
                        "{}: staged change {index} failed to commit: {error}",
                        path.display()
                    )
                })
                .into_parts();
            accepted += 1;
            assert_eq!(
                patch.inverse().apply(&target).unwrap().bytes(),
                &bytes[..],
                "{}",
                path.display()
            );
            if index == 0 {
                // A reversed catalog renders a 3-D range from its new first
                // tab, so compare the cell values and formula presence.
                assert_eq!(
                    values_only(sorted(contents(target.bytes()))),
                    values_only(before.clone()),
                    "{}",
                    path.display()
                );
            }
        }
    }
    assert!(names_seen > 40, "too few corpus tabs: {names_seen}");
    assert!(
        accepted > 40,
        "too few accepted corpus tab changes: {accepted}"
    );
}

#[test]
fn fixture_with_chart_tab_reorders_complete_catalog() {
    let bytes = fixture("WithChart.xls");
    let Ok(source) = Snapshot::from_bytes(bytes, Limits::default()) else {
        return;
    };
    let catalog = tabs::catalog(source.workbook_stream()).unwrap();
    if !catalog.iter().any(|tab| tab.kind == 2) {
        return;
    }
    let order: Vec<_> = (0..catalog.len()).rev().map(Selector::from).collect();
    let mut edit = source.edit();
    edit.reorder_sheets(&order).unwrap();
    let target = edit.commit().unwrap().into_parts().0;
    let mut expected: Vec<_> = catalog.into_iter().map(|tab| tab.name).collect();
    expected.reverse();
    assert_eq!(names(&target), expected);
}

#[test]
fn saved_reorder_without_a_move_keeps_all_original_tabs_in_the_span() {
    // A saved reorder of FormulaSheetRange.xls from before moves and
    // swaps had separate rules. The last tab moves to the front of the sum.
    let json = br#"{"format":"litchi-xls.cell-values","forward_blobs":[],"operations":[{"forward":{"op":"sheet.reorder","preconditions":{"tab_names":["test","Sheet2","Sheet3","Sheet4","Sheet5"]},"target":"workbook/sheets","value":[0,4,1,2,3]},"inverse":{"op":"sheet.reorder","preconditions":{"tab_names":["test","Sheet5","Sheet2","Sheet3","Sheet4"]},"target":"workbook/sheets","value":[0,2,3,4,1]}}],"reverse_blobs":[],"version":1}"#;
    let old = SemanticPatch::from_deterministic_json(json).unwrap();
    let source = Snapshot::from_bytes(fixture("FormulaSheetRange.xls"), Limits::default()).unwrap();
    let moved = old.apply(&source).unwrap().into_parts().0;
    let formulas = contents(moved.bytes());
    assert!(
        formulas[0]
            .1
            .iter()
            .any(|cell| cell.contains("'Sheet5:Sheet4'!"))
    );
    let restored = old.inverse().apply(&moved).unwrap().into_parts().0;
    assert_eq!(restored.bytes(), source.bytes());

    let mut edit = source.edit();
    edit.reorder_sheets(&[0.into(), 4.into(), 1.into(), 2.into(), 3.into()])
        .unwrap();
    let (swapped, patch) = edit.commit().unwrap().into_parts();
    assert!(
        contents(swapped.bytes())[0]
            .1
            .iter()
            .any(|cell| cell.contains("'Sheet5:Sheet2'!"))
    );
    let saved = patch.semantic().to_deterministic_json().unwrap();
    let replay = SemanticPatch::from_deterministic_json(&saved).unwrap();
    assert_eq!(
        replay.apply(&source).unwrap().into_parts().0.bytes(),
        swapped.bytes()
    );
    assert_eq!(
        replay
            .inverse()
            .apply(&swapped)
            .unwrap()
            .into_parts()
            .0
            .bytes(),
        source.bytes()
    );
}

#[test]
fn revision_history_blocks_removal_but_allows_inserting_and_reordering() {
    for path in [
        "../../microsoft-office/excel/excel-revisions.xls",
        "../../govdocs1/xls/216485.xls",
    ] {
        let source = Snapshot::from_bytes(fixture(path), Limits::default()).unwrap();
        let mut edit = source.edit();
        let error = edit.remove_sheet(0.into()).unwrap_err();
        assert!(error.to_string().contains("stop sharing"), "{error}");
        assert!(edit.tab_change.is_none());
        edit.insert_sheet(Position::new(1), "New").unwrap();
        edit.commit().unwrap();
        let mut edit = source.edit();
        edit.move_sheet(0, 1).unwrap();
        edit.commit().unwrap();
    }
    let source = Snapshot::from_bytes(fixture("WithCustomViews.xls"), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.remove_sheet(0.into()).unwrap();
    edit.commit().unwrap();
}

fn check_window(hide_first: bool, selected_pair: bool, removed: usize, active: u16) {
    // Give the first sheet a hidden predecessor, or select a second tab.

    let source = Snapshot::from_bytes(fixture("FormulaSheetRange.xls"), Limits::default()).unwrap();
    let mut stream = source.workbook_stream().to_vec();
    let offsets = |bytes: &[u8], kind| {
        Records::new(bytes, litchi_biff::Limits::default())
            .unwrap()
            .map_while(std::result::Result::ok)
            .filter(|r| r.kind().get() == kind)
            .map(|r| r.offset() + 4)
            .collect::<Vec<_>>()
    };
    let window = offsets(&stream, 0x3d)[0];
    let flags = offsets(&stream, 0x23e);
    if hide_first || !selected_pair {
        let first = offsets(&stream, 0x85)[0];
        stream[first + 4] = u8::from(hide_first);
        stream[window + 10] = 1;
        stream[window + 12] = u8::from(hide_first);
        stream[flags[0] + 1] &= !6;
        stream[flags[1] + 1] |= 6;
    } else {
        stream[window + 14] = 2;
        stream[flags[1] + 1] |= 2;
    }
    let bytes = tests::rerendered_artifact(&source, &stream);
    let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.remove_sheet(Selector::from(removed)).unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    let window = offsets(after.workbook_stream(), 0x3d)[0];
    assert_eq!(after.workbook_stream()[window + 14], 1);
    let reader = Reader::new(Cursor::new(after.bytes())).unwrap();
    let window = reader.workbook_view().primary_window().unwrap();
    assert_eq!(window.active_sheet_index(), active);
    assert_eq!(window.first_visible_sheet_index(), u16::from(hide_first));
    assert_eq!(window.selected_sheet_count(), 1);
    assert_eq!(
        patch.inverse().apply(&after).unwrap().bytes(),
        source.bytes()
    );
}

#[test]
fn a_hidden_first_tab_stays_hidden_when_the_active_sheet_is_removed() {
    check_window(true, false, 1, 1);
}
#[test]
fn removing_a_selected_tab_updates_the_group_count() {
    check_window(false, true, 1, 0);
    check_window(false, true, 0, 0);
}

#[test]
fn removing_the_active_middle_tab_selects_its_right_neighbour() {
    check_window(false, false, 1, 1);
}

#[test]
fn removing_a_chart_keeps_the_picture_store_of_the_other_tab() {
    let source = Snapshot::from_bytes(
        fixture("../../microsoft-office/excel/excel-chart-families.xls"),
        Limits::default(),
    )
    .unwrap();
    let mut edit = source.edit();
    edit.remove_sheet(0.into()).unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    let store = |bytes: &[u8]| {
        let mut data = Vec::new();
        for r in Records::new(bytes, litchi_biff::Limits::default()).unwrap() {
            let r = r.unwrap();
            match r.kind().get() {
                0xeb => data.extend_from_slice(r.payload()),
                0x3c if !data.is_empty() => data.extend_from_slice(r.payload()),
                _ if !data.is_empty() => break,
                _ => {},
            }
        }
        let start = data.windows(2).position(|p| p == [1, 0xf0]).unwrap();
        data[start..].to_vec()
    };
    assert_eq!(
        store(after.workbook_stream()),
        store(source.workbook_stream())
    );
    assert_eq!(
        patch.inverse().apply(&after).unwrap().bytes(),
        source.bytes()
    );
}

#[test]
fn surviving_charts_forget_deleted_values_categories_and_linked_text() {
    for (name, removed, expected) in [
        ("WithChart.xls", 0, 2),
        ("WithTwoCharts.xls", 0, 4),
        ("WithThreeCharts.xls", 0, 5),
        (
            "../../microsoft-office/excel/excel-values-formulas-chart.xls",
            1,
            6,
        ),
    ] {
        let source = Snapshot::from_bytes(fixture(name), Limits::default()).unwrap();
        let mut edit = source.edit();
        edit.remove_sheet(Selector::from(removed)).unwrap();
        let (after, patch) = edit.commit().unwrap().into_parts();
        let mut cache = false;
        let mut count = 0;
        let mut names = Vec::new();
        for r in Records::new(after.workbook_stream(), litchi_biff::Limits::default())
            .unwrap()
            .map_while(std::result::Result::ok)
        {
            use crate::chart::wire::*;
            let p = r.payload();
            match r.kind().get() {
                SERIES_TEXT => names.push(parse_short_text(p).unwrap()),
                SERIES => assert_eq!(&p[4..8], &[1, 0, 1, 0], "{name}"),
                SI_INDEX => cache = true,
                EOF => cache = false,
                NUMBER | BLANK | LABEL if cache => {
                    assert_eq!(r.kind().get(), NUMBER);
                    assert_eq!(&p[6..], &1f64.to_le_bytes());
                    count += 1;
                },
                _ => {},
            }
        }
        assert_eq!(count, expected, "{name}");
        if removed == 1 {
            assert_eq!(names, ["#REF!", "#REF!", "#REF!"]);
        } else {
            assert!(names.iter().any(|s| s == "1st Column"));
        }
        assert_eq!(
            patch.inverse().apply(&after).unwrap().bytes(),
            source.bytes()
        );
    }
}

#[test]
fn an_inactive_revision_log_can_store_a_unicode_user_without_blocking_removal() {
    let bytes = fixture("WithCustomViews.xls");
    let mut ole = litchi_cfb::OleFile::open_slice(&bytes, OleFileLimits::default()).unwrap();
    let mut log = ole.open_stream(&[crate::REVISION_LOG_STREAM_NAME]).unwrap();
    // Expand the fixed 147-character field of UsrExcl without moving
    // the end of the padded stream.
    assert_eq!(&log[220..224], &[0x94, 1, 162, 0]);
    log[222..224].copy_from_slice(&309u16.to_le_bytes());
    log[238] = 1;
    let wide: Vec<_> = log[239..386].iter().flat_map(|&v| [v, 0]).collect();
    log[239..533].copy_from_slice(&wide);
    log[533..537].copy_from_slice(&[10, 0, 0, 0]);
    let mut writer = litchi_cfb::OleWriter::new();
    writer
        .create_stream(&["Workbook"], &ole.open_stream(&["Workbook"]).unwrap())
        .unwrap();
    writer
        .create_stream(&[crate::REVISION_LOG_STREAM_NAME], &log)
        .unwrap();
    let mut file = Cursor::new(Vec::new());
    writer.write_to(&mut file).unwrap();
    let source = Snapshot::from_bytes(file.into_inner(), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.remove_sheet(0.into()).unwrap();
    edit.commit().unwrap();
}

#[test]
fn copied_sheet_patches_replay_with_the_same_tab_kind_and_references() {
    for (file, index) in [
        ("FormulaSheetRange.xls", 0),
        ("SimpleWithComments.xls", 0),
        ("../../poi/test-data/spreadsheet/DrawingAndComments.xls", 0),
        ("WithChart.xls", 1),
        (
            "../../microsoft-office/excel/excel-values-formulas-chart.xls",
            0,
        ),
    ] {
        let source = Snapshot::from_bytes(fixture(file), Limits::default()).unwrap();
        let mut edit = source.edit();
        edit.insert_tab(Position::new(0), "Duplicate", Some(index))
            .unwrap();
        let (copy, patch) = edit.commit().unwrap().into_parts();
        let tabs = tabs::catalog(copy.workbook_stream()).unwrap();
        assert_eq!(tabs[0].kind, tabs[index + 1].kind);
        assert_eq!(tabs[0].name, "Duplicate");
        if file == "FormulaSheetRange.xls" {
            let cells = contents(copy.bytes());
            assert_eq!(cells[0].1, cells[1].1);
        }
        let json = patch.semantic().to_deterministic_json().unwrap();
        let replayed = SemanticPatch::from_deterministic_json(&json)
            .unwrap()
            .apply(&source)
            .unwrap();
        assert_eq!(replayed.into_parts().0.bytes(), copy.bytes());
        assert_eq!(
            patch.inverse().apply(&copy).unwrap().bytes(),
            source.bytes()
        );
    }
}

#[test]
fn copied_sheet_precedes_the_workbook_padding() {
    let source =
        Snapshot::from_bytes(fixture("SimpleWithPrintArea.xls"), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.insert_tab(Position::new(3), "Copy", Some(0)).unwrap();
    let (copy, _) = edit.commit().unwrap().into_parts();
    let book = copy.workbook_stream();
    let tabs = tabs::catalog(book).unwrap();
    assert_eq!(&book[tabs[3].start - 4..tabs[3].start], &[10, 0, 0, 0]);
    assert!(book.ends_with(&[0; 1000]));
}
