//! Named definitions stand behind the tables and rows. Excel calls a
//! workbook corrupt that has them first, as older versions wrote them.
use super::structure::input;
use super::{Must, NewNode, part, props};
use litchi_ops::Key;

const ROWS: &str = "<table:table-row><table:table-cell/></table:table-row>";
const GLOBAL: &str = r#"<table:named-expressions><table:named-range table:name="All" table:cell-range-address="$S.$A$1"/></table:named-expressions>"#;
const LOCAL: &str = r#"<table:named-expressions><table:named-range table:name="Here" table:cell-range-address="$S.$A$1"/></table:named-expressions>"#;
const FILTER: &str = r#"<table:database-ranges><table:database-range table:name="Sales" table:target-range-address="S.A1:S.D6"/></table:database-ranges>"#;

/// Whether the parts occur in this order.
fn ordered(xml: &str, parts: &[&str]) -> bool {
    let mut rest = xml;
    parts.iter().all(|part| {
        let Some((_, after)) = rest.split_once(part) else {
            return false;
        };
        rest = after;
        true
    })
}

#[test]
fn added_names_follow_the_tables_and_rows() {
    let file = input("", "", ROWS, "", FILTER);
    let name = |name: &'static str| {
        NewNode::wire("namedrange")
            .prop(Key::wire("name"), name)
            .prop(Key::wire("ref"), "S!$A$1:$B$2")
    };
    let first = file.add("/", name("All")).must();
    assert_eq!(first.path.to_string(), "/namedrange[1]");
    // The names of a sheet come before those of the workbook.
    let second = first
        .file
        .add("/", name("Here").prop(Key::wire("scope"), "S"))
        .must();
    assert_eq!(second.path.to_string(), "/namedrange[1]");
    let third = second.file.add("/", name("More")).must();
    assert_eq!(third.path.to_string(), "/namedrange[3]");
    let xml = part(&third.file, "content.xml");
    assert!(
        ordered(
            &xml,
            &[
                "</table:table-row><table:named-expressions",
                "\"Here\"",
                "</table:named-expressions></table:table><table:table table:name=\"Other\">",
                "</table:table><table:named-expressions",
                "\"All\"",
                "\"More\"",
                "</table:named-expressions><table:database-ranges>",
            ]
        ),
        "{xml}"
    );
}

#[test]
fn every_edit_repairs_the_old_order_and_can_be_undone() {
    let old = input("", GLOBAL, &format!("{LOCAL}{ROWS}"), "", FILTER);
    for (path, change) in [
        ("/S/A1", props! {Key::wire("value") => "x"}),
        ("/Other", props! {Key::wire("name") => "New"}),
        ("/namedrange[All]", props! {Key::wire("ref") => "S!$B$1"}),
    ] {
        let new = old.edit(|tx| tx.set(path, change)).must();
        let xml = part(new.file(), "content.xml");
        assert!(
            ordered(
                &xml,
                &[
                    "<office:spreadsheet><table:table ",
                    "</table:table-row><table:named-expressions",
                    "\"Here\"",
                    "</table:table><table:named-expressions",
                    "\"All\"",
                    "<table:database-ranges>",
                ]
            ),
            "{path}: {xml}"
        );
        let undone = new.patch().inverse().apply(new.file()).must();
        assert_eq!(undone.to_bytes().must(), old.to_bytes().must());
    }
    // An edit that changes nothing leaves the file as it is.
    let same = old.set("/S", props! {Key::wire("name") => "S"}).must();
    assert_eq!(part(&same, "content.xml"), part(&old, "content.xml"));
}

#[test]
fn a_new_sheet_goes_between_the_last_one_and_the_names() {
    for extra in [
        GLOBAL.to_owned(),
        format!("{GLOBAL}{FILTER}"),
        FILTER.to_owned(),
    ] {
        let file = input("", "", ROWS, "", &extra);
        let mut edit = litchi_ods::Package::from_bytes(&file.to_bytes().must())
            .unwrap()
            .edit()
            .unwrap();
        edit.append_sheet(&litchi_ods::Sheet::new("New").unwrap())
            .unwrap();
        edit.order_named_definitions().unwrap();
        let commit = edit.commit().unwrap();
        // Nothing was left to repair.
        assert_eq!(commit.diagnostics().operation_count(), 1);
        let new = file.add("/", NewNode::wire("sheet").prop(Key::wire("name"), "New"));
        let xml = part(&new.must().file, "content.xml");
        assert!(
            ordered(&xml, &["\"Other\"", "\"New\"", "</table:table>", &extra]),
            "{xml}"
        );
    }
    // In a file with the old order the sheet is the last one as well.
    let old = input("", GLOBAL, ROWS, "", "");
    let new = old.add("/", NewNode::wire("sheet").prop(Key::wire("name"), "New"));
    let xml = part(&new.must().file, "content.xml");
    assert!(ordered(&xml, &["\"Other\"", "\"New\"", GLOBAL]), "{xml}");
}
