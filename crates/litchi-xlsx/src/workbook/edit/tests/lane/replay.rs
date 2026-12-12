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
fn inverse_rejects_a_later_reuse_even_when_the_reference_count_is_unchanged() {
    let original = book();
    let append = set(&original, "Sheet1", "B1", "Published");
    let branch = set(append.package(), "Other", "A1", "Published");
    let inverse = append.patch().inverse();
    let reopened = Package::from_bytes(&branch.package().to_bytes().unwrap()).unwrap();
    for endpoint in [branch.package(), &reopened] {
        check_text(endpoint, "Other", "A1", "Published");
        assert_conflict(endpoint, &inverse);
        check_text(endpoint, "Other", "A1", "Published");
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
fn indexed_numeric_edit_still_guards_the_table_used_to_resolve_its_row() {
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
    assert_conflict(&foreign, changed.patch());
    let matching = Package::from_bytes(&original.to_bytes().unwrap()).unwrap();
    let replay = matching.apply(changed.patch()).unwrap();
    assert_eq!(
        replay.package().to_bytes().unwrap(),
        changed.package().to_bytes().unwrap()
    );
}

#[test]
fn replayed_append_guards_its_inverse_against_new_consumers() {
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
    assert_conflict(consumer.package(), &inverse);
    check_text(consumer.package(), "Other", "A1", "Published");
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
