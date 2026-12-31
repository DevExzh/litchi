//! Cache decisions at original coordinates, including worksheet boundaries.

use super::support::two_sheet_workbook;
use crate::workbook::settings::{
    Update,
    grid::{Change, NewRow},
};
use crate::{Cell, EditOptions, Package, WorksheetKind};

fn book(first: &str, second: &str) -> Package {
    let source = if second.is_empty() {
        Package::new().unwrap()
    } else {
        two_sheet_workbook(WorksheetKind::Worksheet)
    };
    let mut opc = source.inner.package.clone();
    for (sheet, rows) in source.inner.sheets.iter().zip([first, second]) {
        opc.get_part_mut(&sheet.part_uri).unwrap().set_blob(format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{rows}</sheetData></worksheet>"#
        ).into_bytes());
    }
    Package::from_opc(opc).unwrap()
}

fn cached(book: &Package, sheet: usize, at: &str) -> bool {
    let sheet = book.sheet(sheet).unwrap().unwrap();
    let Some(Cell::Formula(f)) = sheet.cell(at).unwrap().stored() else {
        panic!("lost formula at {at}")
    };
    f.cached().is_some()
}

#[test]
fn tracking_sort_keys_preserves_snapshot_size_and_limits() {
    let plain = Package::new().unwrap();
    let limits =
        crate::SemanticLimits::default().survey(crate::survey::Limits::new().with_max_surveys(4));
    let limited = plain.with_semantic_limits(limits);
    for source in [plain, limited] {
        let batch = source.clone().track_sort_keys(true);
        assert!(size_of_val(batch.workbook_ref()) <= 2 * size_of::<usize>());
        assert_eq!(batch.retained_bytes(), source.retained_bytes());
        let done = batch.track_sort_keys(false);
        assert_eq!(done.semantic_limits(), source.semantic_limits());
        assert_eq!(done.retained_bytes(), source.retained_bytes());
        assert_eq!(
            done.workbook_ref().policy.is_some(),
            source.workbook_ref().policy.is_some()
        );
    }
}

#[test]
fn change_follows_uncached_links_ranges_and_array_followers_in_both_orders() {
    let source = book(
        r#"<row r="1"><c r="A1"><v>4</v></c><c r="B1"><f>Sheet2!A2</f><v>8</v></c>
        <c r="C1"><f>SUM(D:D)</f><v>3</v></c><c r="D1"><f>1+2</f><v>3</v></c>
        <c r="E1"><f>SUM(A:A)</f><v>4</v></c><c r="F1"><f>Opaque()</f><v>6</v></c>
        <c r="G1"><f>NOW()</f><v>6</v></c><c r="H1"><f>UnknownName</f><v>6</v></c></row>"#,
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A2">B1*2</f><v>8</v></c>
        <c r="B1"><f>Sheet1!A1</f></c></row><row r="2"><c r="A2"><v>8</v></c></row>"#,
    );
    let bytes = source.to_bytes().unwrap();
    for (a, b) in [("A1", "Z9"), ("Z9", "A1")] {
        let mut edit = source.edit().unwrap();
        let mut sheet = edit.sheet(0usize).unwrap().unwrap();
        sheet.set(a, 5).unwrap().set(b, 5).unwrap();
        let commit = edit.commit().unwrap();
        let after = commit.package();
        for at in ["B1", "E1", "G1", "H1"] {
            assert!(!cached(after, 0, at), "{at}");
        }
        for at in ["C1", "D1", "F1"] {
            assert!(cached(after, 0, at), "{at}");
        }
        assert!(!cached(after, 1, "A1"));
        assert!(matches!(
            after
                .sheet(1usize)
                .unwrap()
                .unwrap()
                .cell("A2")
                .unwrap()
                .stored(),
            Some(Cell::Empty)
        ));
        assert_eq!(
            after
                .apply(&commit.patch().inverse())
                .unwrap()
                .package()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
    let mut edit = source.edit().unwrap();
    edit.sheet(0usize).unwrap().unwrap().set("A1", 4).unwrap();
    assert_eq!(edit.commit().unwrap().package().to_bytes().unwrap(), bytes);
}

#[test]
fn position_changes_but_a_reference_translated_with_its_input_keeps_the_result() {
    let source = book(
        r#"<row r="2"><c r="A2"><v>4</v></c><c r="B2"><f>ROW()</f><v>2</v></c>
      <c r="C2"><f>A2+2</f><v>6</v></c><c r="D2"><f>COLUMN()</f><v>4</v></c></row>"#,
        r#"<row r="1"><c r="A1"><f>ROW(Sheet1!A2)</f><v>2</v></c><c r="B1"><f>Sheet1!B2</f><v>2</v></c></row>"#,
    );
    let (after, patch) = source
        .edit_grid(
            0,
            Change::Rows(1, &[NewRow::default()]),
            EditOptions::default(),
        )
        .unwrap()
        .into_parts();
    assert!(!cached(&after, 0, "B3"));
    assert!(cached(&after, 0, "C3"));
    assert!(cached(&after, 0, "D3"));
    assert!(!cached(&after, 1, "A1"));
    assert!(!cached(&after, 1, "B1"));
    assert!(
        after
            .apply_opc(&patch.inverse())
            .unwrap()
            .package()
            .same_content(&source)
            .unwrap()
    );
    let after = source
        .edit_grid(0, Change::Column(0, None, false), EditOptions::default())
        .unwrap()
        .into_package();
    assert!(!cached(&after, 0, "E2"));
    assert!(cached(&after, 0, "C2"));
}

#[test]
fn changing_a_refresh_cache_or_row_visibility_invalidates_only_its_readers() {
    let source = book(
        r#"<row r="1"><c r="A1"><f>3+4</f><v>5</v></c>
      <c r="B1"><f t="array" ref="B1:B2">A1*2</f><v>10</v></c>
      <c r="C1"><f>SUBTOTAL(109,D1:D2)</f><v>9</v></c><c r="D1"><v>3</v></c></row>
      <row r="2"><c r="B2"><v>10</v></c><c r="D2"><v>6</v></c></row>"#,
        "",
    );
    for refresh in [false, true] {
        let mut edit = source.edit().unwrap();
        let mut sheet = edit.sheet(0usize).unwrap().unwrap();
        if refresh {
            sheet.set_cached("A1", 7).unwrap();
        } else {
            sheet.row(1u32).unwrap().hide();
        }
        let after = edit.commit().unwrap().into_package();
        assert!(cached(&after, 0, "A1"));
        assert_eq!(cached(&after, 0, "B1"), !refresh);
        assert_eq!(cached(&after, 0, "C1"), refresh);
    }
}

#[test]
fn date_system_reaches_dependents_and_settings_undo_restores_every_part() {
    let source = book(
        r#"<row r="1"><c r="A1"><f>DATE(2024,2,29)</f><v>45351</v></c>
        <c r="B1"><f>A1+1</f><v>45352</v></c><c r="C1"><f>1+2</f><v>3</v></c></row>"#,
        "",
    );
    let commit = source
        .set_workbook_settings(
            Update {
                date_1904: Some(true),
                ..Update::default()
            },
            EditOptions::default(),
        )
        .unwrap();
    let after = commit.package();
    assert!(!cached(after, 0, "A1"));
    assert!(!cached(after, 0, "B1"));
    assert!(cached(after, 0, "C1"));
    let restored = after
        .apply_workbook_settings(&commit.patch().inverse())
        .unwrap();
    assert!(restored.same_content(&source).unwrap());
}

#[test]
fn source_editors_clear_scalar_and_array_results() {
    use crate::{Address, SourceBackedWorkbook, cell_values::SheetChange};
    let source = book(
        r#"<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>A1*2</f><v>6</v></c>
        <c r="C1"><f t="array" ref="C1:C2">B1</f><v>6</v></c></row>
        <row r="2"><c r="C2"><v>6</v></c></row>"#,
        "",
    );
    let bytes = source.to_bytes().unwrap();
    let source = SourceBackedWorkbook::from_reader(bytes.as_slice()).unwrap();
    let a = Address::from_a1("A1").unwrap();
    let mut one = source.edit_sheet_values("Sheet1").unwrap();
    one.set(a, 4).unwrap();
    let mut many = source.edit_cell_values(["Sheet1".into()]).unwrap();
    many.set("Sheet1", a, 4).unwrap();
    let batch = source
        .edit_cell_values_batch([SheetChange::set("Sheet1", a, 4)])
        .unwrap();
    for bytes in [
        one.commit().unwrap().package().to_bytes().unwrap(),
        many.commit().unwrap().package().to_bytes().unwrap(),
        batch.commit().unwrap().package().to_bytes().unwrap(),
    ] {
        let after = Package::from_bytes(&bytes).unwrap();
        assert!(!cached(&after, 0, "B1"));
        assert!(!cached(&after, 0, "C1"));
        assert!(matches!(
            after
                .sheet(0usize)
                .unwrap()
                .unwrap()
                .cell("C2")
                .unwrap()
                .stored(),
            Some(Cell::Empty)
        ));
    }
}

#[test]
fn source_batch_includes_a_dependent_sheet_in_the_patch() {
    use crate::{Address, SourceBackedWorkbook, cell_values::SheetChange};
    let source = book(
        r#"<row r="1"><c r="A1"><v>3</v></c></row>"#,
        r#"<row r="1"><c r="A1"><f>Sheet1!A1</f><v>3</v></c><c r="B1"><f>3+1</f><v>4</v></c></row>"#,
    );
    let bytes = source.to_bytes().unwrap();
    let input = SourceBackedWorkbook::from_reader(bytes.as_slice()).unwrap();
    let batch = input
        .edit_cell_values_batch([SheetChange::set(
            "Sheet1",
            Address::from_a1("A1").unwrap(),
            5,
        )])
        .unwrap();
    let change = batch.commit().unwrap();
    let after = Package::from_bytes(&change.package().to_bytes().unwrap()).unwrap();
    assert!(!cached(&after, 1, "A1"));
    assert!(cached(&after, 1, "B1"));
}

#[test]
fn a_whole_array_shift_discards_its_old_row_number() {
    let source = book(
        r#"<row r="3"><c r="B3"><f t="array" ref="B3">ROW()</f><v>3</v></c></row>"#,
        "",
    );
    let after = source
        .edit_grid(
            0,
            Change::Cells {
                area: crate::Rect::from_a1("B1").unwrap(),
                up: true,
            },
            EditOptions::default(),
        )
        .unwrap()
        .into_package();
    assert!(!cached(&after, 0, "B2"));
}

#[test]
fn a_structured_column_uses_its_own_cells() {
    let source = Package::from_bytes(include_bytes!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsx"
    )))
    .unwrap();
    for (cell, changed) in [("C2", false), ("B2", true)] {
        let mut edit = source.edit().unwrap();
        edit.sheet("Sheet1")
            .unwrap()
            .unwrap()
            .set(cell, 12)
            .unwrap();
        let after = edit.commit().unwrap().into_package();
        assert_eq!(cached(&after, 2, "B4"), !changed);
        assert!(!cached(&after, 2, "B3"));
    }
}

#[test]
fn source_edits_track_the_formula_text_not_its_cached_value() {
    use crate::{Address, SourceBackedWorkbook, cell_values::SheetChange, formula::Formula};
    let source = book(
        r#"<row r="1"><c r="A1"><f>2+1</f><v>3</v></c>
        <c r="B1" t="str"><f>_xlfn.FORMULATEXT(A1)</f><v>=2+1</v></c>
        <c r="C1" t="str"><f>_xlfn.FORMULATEXT(B1)</f><v>=_xlfn.FORMULATEXT(A1)</v></c></row>"#,
        "",
    );
    let bytes = source.to_bytes().unwrap();
    let src = SourceBackedWorkbook::from_reader(bytes.as_slice()).unwrap();
    let a = Address::from_a1("A1").unwrap();
    let replacement = Formula::new("1+2").unwrap();
    let mut sheet = src.edit_sheet_values("Sheet1").unwrap();
    sheet.set_formula(a, replacement.clone()).unwrap();
    let batch = src
        .edit_cell_values_batch([SheetChange::set_formula("Sheet1", a, replacement)])
        .unwrap();
    for bytes in [
        sheet.commit().unwrap().package().to_bytes().unwrap(),
        batch.commit().unwrap().package().to_bytes().unwrap(),
    ] {
        let after = Package::from_bytes(&bytes).unwrap();
        assert!(!cached(&after, 0, "B1"));
        assert!(cached(&after, 0, "C1"));
    }
}

#[test]
fn what_if_tables_follow_their_headers_and_the_formula_under_test() {
    let workbook = Package::from_bytes(include_bytes!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-formula-owners.xlsx"
    )))
    .unwrap();
    for (at, one, two) in [
        ("AZX900", true, true),
        ("I4", false, true),
        ("M3", true, false),
        ("H5", false, false),
    ] {
        let mut edit = workbook.edit().unwrap();
        edit.sheet(0usize).unwrap().unwrap().set(at, 42).unwrap();
        let after = edit.commit().unwrap().into_package();
        assert_eq!(cached(&after, 0, "J4"), one, "{at}");
        assert_eq!(cached(&after, 0, "M4"), two, "{at}");
        for (cell, keep) in [("J5", one), ("N4", two)] {
            assert_eq!(
                matches!(
                    after
                        .sheet(0usize)
                        .unwrap()
                        .unwrap()
                        .cell(cell)
                        .unwrap()
                        .stored(),
                    Some(Cell::Value(_))
                ),
                keep,
                "{at} {cell}"
            );
        }
    }
}

#[test]
fn editing_notes_leaves_the_other_formula_store_unloaded() {
    for formula in ["A1*2", "SUM(A1:A5)", "Sheet1!Z5*2"] {
        let source = book(
            r#"<row r="1"><c r="A1"><v>3</v></c></row>"#,
            &format!(
                r#"<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>{formula}</f><v>4</v></c></row>"#
            ),
        );
        let other = source.sheet(1usize).unwrap().unwrap();
        assert!(other.data.cells.get().is_none());
        let mut edit = source.edit().unwrap();
        edit.sheet(0usize).unwrap().unwrap().set("A1", 4).unwrap();
        let result = edit.commit().unwrap();
        assert!(other.data.cells.get().is_none(), "{formula}");
        assert!(cached(result.package(), 1, "B1"));
    }
}

#[test]
fn tab_ranges_distinguish_membership_changes_from_formula_rewrites() {
    use super::support::part_text;
    let package = Package::new().unwrap();
    let mut create = package.edit().unwrap();
    for name in ["One", "Two", "Three"] {
        create.add(name).unwrap();
    }
    let book = create.commit().unwrap().into_package();
    let mut opc = book.inner.package.clone();
    let uri = &book.inner.sheets[0].part_uri;
    opc.get_part_mut(uri).unwrap().set_blob(br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
    <row r="1"><c r="A1"><f>SUM(One:Two!$A$1)</f><v>3</v></c></row>
    <row r="2"><c r="A2" t="str"><f>_xlfn.FORMULATEXT(A1)</f><v>=SUM(One:Two!$A$1)</v></c></row>
    <row r="3"><c r="A3"><f>A1*2</f><v>6</v></c></row>
    </sheetData></worksheet>"#.to_vec());
    let source = Package::from_opc(opc).unwrap();
    let mut actual = Vec::new();
    for case in 0..6 {
        let mut edit = source.edit().unwrap();
        match case {
            0 => {
                edit.move_after("One", "Two").unwrap().unwrap();
            },
            1 => {
                edit.move_before("Three", "One").unwrap().unwrap();
            },
            2 => {
                edit.add_before("New", "Two").unwrap().unwrap();
            },
            3 => {
                edit.swap_tabs(1, 2).unwrap().unwrap();
            },
            4 => {
                edit.remove("Three").unwrap().unwrap();
            },
            _ => {
                edit.remove("One").unwrap().unwrap();
            },
        }
        let commit = edit.commit().unwrap();
        let after = commit.package();
        actual.push((
            cached(after, 0, "A1"),
            cached(after, 0, "A2"),
            cached(after, 0, "A3"),
        ));
        let restored = after.apply(&commit.patch().inverse()).unwrap();
        assert_eq!(
            restored.package().to_bytes().unwrap(),
            source.to_bytes().unwrap()
        );
        if case == 1 {
            assert_eq!(
                part_text(after, uri.as_str()),
                part_text(&source, uri.as_str())
            );
            assert!(!part_text(after, "/xl/workbook.xml").contains("fullCalcOnLoad=\"1\""));
        }
    }
    let kept = (true, true, true);
    let cleared = (false, false, false);
    assert_eq!(
        actual,
        [cleared, kept, (false, true, false), cleared, kept, cleared]
    );
}
