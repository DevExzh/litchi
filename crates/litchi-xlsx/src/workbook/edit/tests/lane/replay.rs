//! The sheet and its shared-string dependencies form one reversible edit.

use super::{MAIN, PackURI, with_shared_table};
use crate::{Cell, Error, Package, Value};
use std::fmt::Write as _;

fn book() -> Package {
    let mut xml = format!(r#"<worksheet xmlns="{MAIN}"><sheetData>"#);
    for n in 1..=4200 {
        write!(
            xml,
            r#"<row r="{n}"><c r="A{n}" t="s"><v>0</v></c><c r="B{n}"><v>{n}</v></c></row>"#
        )
        .unwrap();
    }
    xml.push_str("</sheetData></worksheet>");
    let source = with_shared_table(&xml);
    let mut edit = source.edit().unwrap();
    edit.add("Other")
        .unwrap()
        .set("A1", "Sales")
        .unwrap()
        .set("B1", 7)
        .unwrap();
    let mut opc = edit.commit().unwrap().into_package().into_plain_opc();
    let table = opc
        .get_part_mut(&PackURI::new("/xl/sharedStrings.xml").unwrap())
        .unwrap();
    let items = format!(
        r#"<sst xmlns="{MAIN}" count="4201" uniqueCount="4"><si><t>Sales</t></si><si><t>Spare</t></si><si><t>Existing</t></si><si><t>Last</t></si></sst>"#
    );
    table.set_blob(items.into_bytes());
    Package::from_opc(opc).unwrap()
}

fn replace_xml(book: &Package, uri: &PackURI, from: &str, to: &str) -> Package {
    let mut opc = book.inner.package.clone();
    let part = opc.get_part_mut(uri).unwrap();
    let old = std::str::from_utf8(part.blob()).unwrap();
    let edited = old.replacen(from, to, 1);
    assert_ne!(old, edited);
    part.set_blob(edited.into_bytes());
    Package::from_opc(opc).unwrap()
}

fn set(book: &Package, sheet: &str, at: &str, text: &str) -> crate::workbook::Commit {
    let mut edit = book.edit().unwrap();
    edit.sheet(sheet).unwrap().unwrap().set(at, text).unwrap();
    edit.commit().unwrap()
}

fn assert_conflict(book: &Package, patch: &crate::workbook::Patch) {
    let original = book.to_bytes().unwrap();
    assert!(matches!(
        book.apply(patch),
        Err(Error::PatchConflict { .. })
    ));
    assert_eq!(book.to_bytes().unwrap(), original);
}

fn check_text(book: &Package, sheet: &str, at: &str, expected: &str) {
    let cell = book.sheet(sheet).unwrap().unwrap().owned_cell(at).unwrap();
    assert_eq!(cell.stored(), Some(&Cell::Value(Value::text(expected))));
}

#[test]
fn append_replay_cannot_resolve_a_dangling_index_on_another_sheet() {
    let original = book();
    let append = set(&original, "Sheet1", "B1", "Published");
    let other = original.sheet("Other").unwrap().unwrap();
    let changed = replace_xml(&original, &other.data.part_uri, "<v>0</v>", "<v>4</v>");
    check_text(&changed, "Other", "A1", "");
    assert_conflict(&changed, append.patch());
    check_text(&changed, "Other", "A1", "");

    // Appending a dangling reference can keep the count of resolved cells
    // identical. Only the boundary of the original vocabulary distinguishes it.
    let extra = replace_xml(
        &original,
        &other.data.part_uri,
        "</row>",
        r#"<c r="C1" t="s"><v>4</v></c></row>"#,
    );
    assert_conflict(&extra, &append.patch().inverse().inverse());
    check_text(&extra, "Other", "C1", "");
}

#[test]
fn inverse_preserves_a_later_reuse_even_when_the_reference_count_is_unchanged() {
    let original = book();
    let append = set(&original, "Sheet1", "B1", "Published");
    let branch = set(append.package(), "Other", "A1", "Published");
    let inverse = append.patch().inverse();
    let reopened = Package::from_bytes(&branch.package().to_bytes().unwrap()).unwrap();
    for endpoint in [branch.package(), &reopened] {
        check_text(endpoint, "Other", "A1", "Published");
        let undo = endpoint.apply(&inverse).unwrap();
        check_text(undo.package(), "Other", "A1", "Published");
        let redo = undo.package().apply(&undo.patch().inverse()).unwrap();
        assert_eq!(
            redo.package().to_bytes().unwrap(),
            endpoint.to_bytes().unwrap()
        );
    }
    let restored = append.package().apply(&inverse).unwrap();
    assert_eq!(
        restored.package().to_bytes().unwrap(),
        original.to_bytes().unwrap()
    );
}

#[test]
fn reuse_replay_rejects_replaced_shifted_and_reformatted_items_without_a_table_delta() {
    let original = book();
    let reuse = set(&original, "Sheet1", "A1", "Existing");
    let table = original.inner.shared_strings_uri.as_ref().unwrap();
    assert_eq!(
        original.inner.package.get_part(table).unwrap().blob(),
        reuse
            .package()
            .inner
            .package
            .get_part(table)
            .unwrap()
            .blob()
    );
    for (from, to) in [
        ("Existing", "Different"),
        (
            "<si><t>Spare</t></si><si><t>Existing</t></si>",
            "<si><t>Existing</t></si><si><t>Spare</t></si>",
        ),
        (
            "<si><t>Existing</t></si>",
            "<si><r><t>Existing</t></r></si>",
        ),
    ] {
        let foreign = replace_xml(&original, table, from, to);
        assert_conflict(&foreign, reuse.patch());
    }
    let extended = replace_xml(
        &original,
        table,
        "<sst ",
        r#"<sst xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a="urn:extra" mc:Ignorable="a" "#,
    );
    for (label, required) in [("Spare", false), ("Existing", true)] {
        let foreign = replace_xml(
            &extended,
            table,
            &format!("{label}</t>"),
            &format!("{label}</t><a:extra/>"),
        );
        if required {
            assert_conflict(&foreign, reuse.patch());
        } else {
            let replay = foreign.apply(reuse.patch()).unwrap();
            check_text(replay.package(), "Sheet1", "A1", "Existing");
        }
    }
    let other = replace_xml(reuse.package(), table, "Sales", "Different");
    assert_conflict(&other, &reuse.patch().inverse());
}

#[test]
fn matching_reuse_replays_like_the_ordinary_writer_and_keeps_disjoint_changes() {
    let original = book();
    let reuse = set(&original, "Sheet1", "A1", "Existing");
    assert!(
        reuse.package().inner.sheets[0]
            .scalar_rows
            .get()
            .is_some_and(Option::is_some)
    );
    let mut edit = original.edit().unwrap();
    edit.sheet("Other").unwrap().unwrap().set("B1", 99).unwrap();
    let branch = edit.commit().unwrap().into_package();
    for source in [&original, &branch] {
        let input = source.to_bytes().unwrap();
        let matching = Package::from_bytes(&input).unwrap();
        let ordinary = Package::from_bytes(&input).unwrap();
        ordinary.inner.sheets[0].scalar_rows.set(None).unwrap();
        let expected = set(&ordinary, "Sheet1", "A1", "Existing");
        let applied = matching.apply(reuse.patch()).unwrap();
        check_text(applied.package(), "Sheet1", "A1", "Existing");
        assert_eq!(
            applied.package().to_bytes().unwrap(),
            expected.package().to_bytes().unwrap()
        );
        let undone = applied.package().apply(&applied.patch().inverse()).unwrap();
        assert_eq!(undone.package().to_bytes().unwrap(), input);
        assert_eq!(
            applied
                .patch()
                .durable()
                .unwrap()
                .apply(&matching)
                .unwrap()
                .to_bytes()
                .unwrap(),
            expected.package().to_bytes().unwrap()
        );
    }
}

#[test]
fn indexed_numeric_edit_does_not_depend_on_an_unchanged_neighbor() {
    let original = book();
    let mut edit = original.edit().unwrap();
    edit.sheet("Sheet1")
        .unwrap()
        .unwrap()
        .set("B1", 42)
        .unwrap();
    let changed = edit.commit().unwrap();
    let table = original.inner.shared_strings_uri.as_ref().unwrap();
    let foreign = replace_xml(&original, table, "Sales", "Different");
    let applied = foreign.apply(changed.patch()).unwrap();
    check_text(applied.package(), "Sheet1", "A1", "Different");
    assert_eq!(
        applied
            .package()
            .apply(&applied.patch().inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        foreign.to_bytes().unwrap()
    );
    let matching = Package::from_bytes(&original.to_bytes().unwrap()).unwrap();
    let replay = matching.apply(changed.patch()).unwrap();
    assert_eq!(
        replay.package().to_bytes().unwrap(),
        changed.package().to_bytes().unwrap()
    );
}

#[test]
fn replayed_append_keeps_consumers_created_before_undo() {
    let original = book();
    let append = set(&original, "Sheet1", "B1", "Published");
    let disjoint = set(&original, "Other", "A1", "Last").into_package();
    let replay = disjoint.apply(append.patch()).unwrap();
    check_text(replay.package(), "Other", "A1", "Last");
    check_text(replay.package(), "Sheet1", "B1", "Published");
    let inverse = replay.patch().inverse();
    assert_eq!(
        replay
            .package()
            .apply(&inverse)
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        disjoint.to_bytes().unwrap()
    );
    let consumer = set(replay.package(), "Other", "A1", "Published");
    let restored = consumer.package().apply(&inverse).unwrap();
    check_text(restored.package(), "Other", "A1", "Published");
    let items = restored.package().inner.shared_strings().unwrap().unwrap();
    assert_eq!(items[4].as_str(), "Published");
}

#[test]
fn a_shared_dependency_conflict_rejects_all_actions_of_a_transaction() {
    let original = book();
    let mut edit = original.edit().unwrap();
    edit.sheet("Sheet1")
        .unwrap()
        .unwrap()
        .set("B8", 8_000)
        .unwrap()
        .set("A7", "Existing")
        .unwrap();
    edit.sheet("Other")
        .unwrap()
        .unwrap()
        .set("B1", 123)
        .unwrap();
    let commit = edit.commit().unwrap();
    let different = replace_xml(
        &original,
        original.inner.shared_strings_uri.as_ref().unwrap(),
        "Existing",
        "Other item",
    );
    assert_conflict(&different, commit.patch());
    assert_eq!(commit.patch().changes().len(), 3);
    assert_eq!(
        original
            .apply(commit.patch())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        commit.package().to_bytes().unwrap()
    );
}

fn other_grid(body: &str) -> Package {
    let source = book();
    let mut opc = source.inner.package.clone();
    let uri = &source.sheet("Other").unwrap().unwrap().data.part_uri;
    opc.get_part_mut(uri).unwrap().set_blob(format!(r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1">{body}</row></sheetData></worksheet>"#).into_bytes());
    Package::from_opc(opc).unwrap()
}

#[test]
fn restored_sheet_must_keep_all_its_unresolved_indices() {
    let source = other_grid(r#"<c r="A1" t="s"><v>4</v></c><c r="B1" t="s"><v>8</v></c>"#);
    let mut edit = source.edit().unwrap();
    edit.remove("Other").unwrap().unwrap();
    let removed = edit.commit().unwrap();
    let restore = removed.patch().inverse();
    let restored = removed.package().apply(&restore).unwrap();
    check_text(restored.package(), "Other", "A1", "");
    let branch = set(removed.package(), "Sheet1", "C1", "NewLabel");
    let recipient = branch.package().to_bytes().unwrap();
    for book in [
        branch.package().clone(),
        Package::from_bytes(&recipient).unwrap(),
    ] {
        let result = book.apply(&restore).unwrap();
        let reopened = Package::from_bytes(&result.package().to_bytes().unwrap()).unwrap();
        check_text(&reopened, "Sheet1", "C1", "NewLabel");
        check_text(&reopened, "Other", "A1", "");
        check_text(&reopened, "Other", "B1", "");
        let undo = reopened.apply(&result.patch().inverse()).unwrap();
        assert_eq!(undo.package().to_bytes().unwrap(), recipient);
        assert_eq!(book.to_bytes().unwrap(), recipient);
    }
}

#[test]
fn restoring_a_mixed_sheet_moves_missing_indices_and_keeps_item_checks() {
    let source = other_grid(r#"<c r="A1" t="s"><v>4</v></c><c r="B1" t="s"><v>2</v></c>"#);
    let mut edit = source.edit().unwrap();
    edit.remove("Other").unwrap().unwrap();
    let removed = edit.commit().unwrap();
    let sibling = set(removed.package(), "Sheet1", "C1", "NewLabel");
    let restore = removed.patch().inverse();
    let result = sibling.package().apply(&restore).unwrap();
    check_text(result.package(), "Other", "A1", "");
    check_text(result.package(), "Other", "B1", "Existing");
    let table = source.inner.shared_strings_uri.as_ref().unwrap();
    let xml = result
        .package()
        .inner
        .package
        .get_part(table)
        .unwrap()
        .blob();
    assert!(crate::raw::strings::edit::counts_match(xml, 4202, 5).unwrap());
    let foreign = replace_xml(sibling.package(), table, "Existing", "Different");
    assert_conflict(&foreign, &restore);
}

#[test]
fn removing_a_sheet_allows_unrelated_growth_before_the_first_missing_index() {
    let original = other_grid(r#"<c r="A1" t="s"><v>6</v></c><c r="B1" t="s"><v>2</v></c>"#);
    let mut edit = original.edit().unwrap();
    edit.remove("Other").unwrap().unwrap();
    let removed = edit.commit().unwrap();
    let branch = set(removed.package(), "Sheet1", "C1", "NewLabel");
    let restored = branch.package().apply(&removed.patch().inverse()).unwrap();
    check_text(restored.package(), "Other", "A1", "");
    check_text(restored.package(), "Other", "B1", "Existing");
    check_text(restored.package(), "Sheet1", "C1", "NewLabel");
    let previous = restored
        .package()
        .apply(&restored.patch().inverse())
        .unwrap();
    assert_eq!(
        previous.package().to_bytes().unwrap(),
        branch.package().to_bytes().unwrap()
    );
}

#[test]
fn numeric_only_replay_and_inverse_allow_a_sibling_string_edit() {
    let original = other_grid(r#"<c r="D1"><v>44</v></c>"#);
    let mut edit = original.edit().unwrap();
    edit.sheet("Other").unwrap().unwrap().set("D1", 42).unwrap();
    let numeric = edit.commit().unwrap();
    assert!(numeric.patch().string_guard.is_none());
    for label in ["Sales", "NewLabel"] {
        let sibling = set(&original, "Sheet1", "C1", label);
        let applied = sibling.package().apply(numeric.patch()).unwrap();
        let later = set(numeric.package(), "Sheet1", "C1", label);
        assert_eq!(
            applied.package().to_bytes().unwrap(),
            later.package().to_bytes().unwrap()
        );
        let undone = later.package().apply(&numeric.patch().inverse()).unwrap();
        assert_eq!(
            undone.package().to_bytes().unwrap(),
            sibling.package().to_bytes().unwrap()
        );
    }
}

#[test]
fn additional_empty_sheet_is_independent_of_an_append_in_both_directions() {
    let original = book();
    let add_blank = |book: &Package| {
        let mut edit = book.edit().unwrap();
        edit.add("Third").unwrap();
        edit.commit().unwrap().into_package()
    };
    let append = set(&original, "Sheet1", "B1", "NewLabel");
    let sibling = add_blank(&original);
    let result = sibling.apply(append.patch()).unwrap();
    check_text(result.package(), "Sheet1", "B1", "NewLabel");
    assert!(result.package().sheet("Third").unwrap().is_some());
    let later = add_blank(append.package());
    let restored = later.apply(&append.patch().inverse()).unwrap();
    assert_eq!(
        restored.package().to_bytes().unwrap(),
        sibling.to_bytes().unwrap()
    );
}

#[test]
fn replay_rewrites_only_its_items_and_refreshes_the_recipient_counts() {
    let original = book();
    let table = original.inner.shared_strings_uri.as_ref().unwrap();
    let unrelated = replace_xml(&original, table, "Spare", "Unrelated");
    for label in ["Existing", "NewLabel"] {
        let edit = set(&original, "Sheet1", "B1", label);
        let sibling = set(&unrelated, "Other", "B1", "Sales");
        let applied = sibling.package().apply(edit.patch()).unwrap();
        let expected = set(sibling.package(), "Sheet1", "B1", label);
        assert_eq!(
            applied.package().to_bytes().unwrap(),
            expected.package().to_bytes().unwrap()
        );
        let undo = applied.package().apply(&applied.patch().inverse()).unwrap();
        assert_eq!(
            undo.package().to_bytes().unwrap(),
            sibling.package().to_bytes().unwrap()
        );
        let later = set(edit.package(), "Other", "B1", "Sales");
        let inverse = later.package().apply(&edit.patch().inverse()).unwrap();
        let before = set(&original, "Other", "B1", "Sales");
        assert_eq!(
            inverse.package().to_bytes().unwrap(),
            before.package().to_bytes().unwrap()
        );
    }
}

#[test]
fn append_guard_distinguishes_equal_minima_at_different_coordinates() {
    let original = other_grid(r#"<c r="A1" t="s"><v>6</v></c><c r="B1" t="s"><v>8</v></c>"#);
    let append = set(&original, "Sheet1", "B1", "NewLabel");
    let sheet = original.sheet("Other").unwrap().unwrap();
    let moved = replace_xml(&original, &sheet.data.part_uri, "B1", "C1");
    let shifted = replace_xml(&original, &sheet.data.part_uri, "<v>8</v>", "<v>7</v>");
    assert_conflict(&moved, append.patch());
    assert_conflict(&shifted, append.patch());
}

#[test]
fn undo_keeps_an_independent_tail_at_its_original_index() {
    let original = book();
    let append = set(&original, "Sheet1", "B1", "NewLabel");
    let used = set(append.package(), "Other", "B1", "Later");
    let retained = used.package().apply(&append.patch().inverse()).unwrap();
    check_text(retained.package(), "Other", "B1", "Later");
    let table = retained
        .package()
        .inner
        .shared_strings_uri
        .as_ref()
        .unwrap();
    let xml = retained
        .package()
        .inner
        .package
        .get_part(table)
        .unwrap()
        .blob();
    assert!(crate::raw::strings::edit::counts_match(xml, 4202, 6).unwrap());
    let unused = set(used.package(), "Other", "B1", "Sales");
    let undo = unused.package().apply(&append.patch().inverse()).unwrap();
    check_text(undo.package(), "Other", "B1", "Sales");
    let items = undo.package().inner.shared_strings().unwrap().unwrap();
    assert_eq!(items[5].as_str(), "Later");
    let redo = undo.package().apply(&undo.patch().inverse()).unwrap();
    assert_eq!(
        redo.package().to_bytes().unwrap(),
        unused.package().to_bytes().unwrap()
    );
}

#[test]
fn replay_moves_only_the_new_slots_in_a_multi_sheet_patch() {
    let original = book();
    let mut tx = original.edit().unwrap();
    tx.sheet("Sheet1")
        .unwrap()
        .unwrap()
        .set("A2", "Spare")
        .unwrap()
        .set("B1", "First")
        .unwrap()
        .set("B2", "Second")
        .unwrap()
        .set("B3", 4)
        .unwrap();
    tx.add("Third")
        .unwrap()
        .set("D1", "Second")
        .unwrap()
        .set("E1", "First")
        .unwrap();
    let patch = tx.commit().unwrap();
    let sibling = set(&original, "Other", "B1", "Sibling");
    let replay = sibling.package().apply(patch.patch()).unwrap();
    let saved = Package::from_bytes(&replay.package().to_bytes().unwrap()).unwrap();
    for (sheet, at, label) in [
        ("Sheet1", "A2", "Spare"),
        ("Sheet1", "B1", "First"),
        ("Sheet1", "B2", "Second"),
        ("Third", "D1", "Second"),
        ("Third", "E1", "First"),
        ("Other", "B1", "Sibling"),
    ] {
        check_text(&saved, sheet, at, label);
    }
    let items = saved.inner.shared_strings().unwrap().unwrap();
    assert_eq!(items[4].as_str(), "Sibling");
    assert_eq!(items.len(), 7);
    for (_, _, new) in replay
        .patch()
        .changes()
        .iter()
        .filter_map(crate::workbook::Change::cell)
    {
        if let crate::workbook::State::Cell {
            content: Cell::Value(Value::Text(text)),
            shared_string: Some(key),
            ..
        } = new
        {
            assert_eq!(&items[key.raw()], text);
        }
    }
    let undo = saved.apply(&replay.patch().inverse()).unwrap();
    assert_eq!(
        undo.package().to_bytes().unwrap(),
        sibling.package().to_bytes().unwrap()
    );
}

#[test]
fn replay_after_an_earlier_undo_recreates_only_the_plain_outputs_it_needs() {
    let original = book();
    let mut tx = original.edit().unwrap();
    tx.sheet("Sheet1")
        .unwrap()
        .unwrap()
        .set("C1", "Skipped")
        .unwrap()
        .set("C2", "Required")
        .unwrap()
        .set("C3", "Unused")
        .unwrap();
    let labels = tx.commit().unwrap();
    let mut tx = labels.package().edit().unwrap();
    tx.sheet("Other")
        .unwrap()
        .unwrap()
        .set("C1", "Required")
        .unwrap()
        .set("D1", "New")
        .unwrap();
    let combined = tx.commit().unwrap();
    let earlier = labels.package().apply(&labels.patch().inverse()).unwrap();
    let replay = earlier.package().apply(combined.patch()).unwrap();
    let reopened = Package::from_bytes(&replay.package().to_bytes().unwrap()).unwrap();
    check_text(&reopened, "Other", "C1", "Required");
    check_text(&reopened, "Other", "D1", "New");
    let items = reopened.inner.shared_strings().unwrap().unwrap();
    assert_eq!(items.len(), 6);
    assert_eq!(items[4].as_str(), "Required");
    assert_eq!(items[5].as_str(), "New");
    let undone = reopened.apply(&replay.patch().inverse()).unwrap();
    assert_eq!(
        undone.package().to_bytes().unwrap(),
        earlier.package().to_bytes().unwrap()
    );

    let foreign = replace_xml(
        labels.package(),
        original.inner.shared_strings_uri.as_ref().unwrap(),
        "Required",
        "Different",
    );
    assert_conflict(&foreign, combined.patch());
}

#[test]
fn redo_from_an_independent_undo_can_recreate_the_original_item() {
    let original = book();
    let first = set(&original, "Sheet1", "B1", "First");
    let later = set(first.package(), "Other", "B1", "Second");
    let undo = later.package().apply(&first.patch().inverse()).unwrap();
    let redo = original.apply(&undo.patch().inverse()).unwrap();
    check_text(redo.package(), "Sheet1", "B1", "First");
    assert_eq!(
        redo.package()
            .inner
            .shared_strings()
            .unwrap()
            .unwrap()
            .len(),
        5
    );
    let back = redo.package().apply(&redo.patch().inverse()).unwrap();
    assert_eq!(
        back.package().to_bytes().unwrap(),
        original.to_bytes().unwrap()
    );
}

#[test]
fn appended_plain_lookup_is_branch_local_and_matches_cold_replay() {
    let source = book();
    let uri = source.inner.shared_strings_uri.as_ref().unwrap();
    let large = replace_xml(&source, uri, "Last", &"L".repeat(20000));
    let left = set(&large, "Other", "A1", "left & _x0041_").into_package();
    let right = set(&large, "Other", "A1", "right").into_package();
    for (branch, own, sibling) in [
        (&left, "left & _x0041_", "right"),
        (&right, "right", "left & _x0041_"),
    ] {
        let values = branch.inner.shared_strings.get().expect("verified append");
        let index = branch
            .inner
            .plain_shared_strings
            .get()
            .expect("plain lookup");
        assert_eq!(index.get(&values[4]), Some(&4));
        assert_eq!(values[4].as_str(), own);
        let cold = Package::from_opc(branch.inner.package.clone()).unwrap();
        assert_eq!(
            cold.inner.shared_strings().unwrap().unwrap(),
            values.as_slice()
        );
        for text in [own, sibling, "Sales"] {
            let warm = set(branch, "Other", "B1", text);
            let fresh = set(&cold, "Other", "B1", text);
            assert_eq!(
                warm.package().to_bytes().unwrap(),
                fresh.package().to_bytes().unwrap()
            );
            let undone = warm.package().apply(&warm.patch().inverse()).unwrap();
            assert_eq!(
                undone.package().to_bytes().unwrap(),
                branch.to_bytes().unwrap()
            );
        }
    }
}
