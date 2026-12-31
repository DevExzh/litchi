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
        // Nothing is left to repair.
        assert!(edit.with_ordered_definitions().is_none());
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

#[test]
fn local_and_workbook_expressions_keep_their_owner_and_base() {
    use super::prop;
    use litchi_ops::BatchMode;
    for file in [super::workbook(), super::calc()] {
        let sheet = prop(&file, "/sheet[1]", "name").unwrap();
        let base = format!("${sheet}.$D$4");
        let file = file
            .add(
                "/",
                NewNode::wire("namedrange")
                    .prop(Key::wire("name"), "Rate")
                    .prop(Key::wire("ref"), "=1+2")
                    .prop(Key::wire("baseCell"), base.clone()),
            )
            .must()
            .file;
        let path = "/namedrange[Rate]";
        let change = props! {Key::wire("scope")=>sheet.clone(),Key::wire("ref")=>"=3+4"};
        let edit = file.edit(|tx| tx.set(path, change.clone())).must();
        let scoped = edit.file();
        for (key, want) in [("ref", "of:=3+4"), ("scope", &sheet), ("baseCell", &base)] {
            assert_eq!(prop(scoped, path, key).as_deref(), Some(want));
        }
        assert_eq!(
            scoped.set(path, change).must().to_bytes().must(),
            scoped.to_bytes().must()
        );
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(scoped)
                .must()
                .to_bytes()
                .must(),
            file.to_bytes().must()
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let dump = scoped.dump().must();
            let replay = super::workbook().batch(dump.items(), mode).must();
            assert_eq!(prop(replay.file(), path, "baseCell"), Some(base.clone()));
            assert_eq!(prop(replay.file(), path, "scope"), Some(sheet.clone()));
        }
        let global = scoped
            .set(
                path,
                props! {Key::wire("name")=>"Cost",Key::wire("scope")=>"workbook"},
            )
            .must();
        assert_eq!(
            prop(&global, "/namedrange[Cost]", "scope").as_deref(),
            Some("workbook")
        );
        assert_eq!(
            global
                .remove("/namedrange[Cost]")
                .must()
                .query("namedrange")
                .must()
                .count(),
            0
        );
    }
}

#[test]
fn renaming_local_references_respects_shadowing_literals_and_functions() {
    let rows = r#"<table:table-row><table:table-cell table:formula="of:=$$Rate+Rate+LEN(&quot;Rate&quot;)+RATE (1;2;3)" office:value-type="float" office:value="30"/></table:table-row>"#;
    let other = r#"<table:table-row><table:table-cell table:formula="of:=Rate" office:value-type="float" office:value="2"/></table:table-row>"#;
    let local = r#"<table:named-expressions><table:named-expression table:name="Rate" table:expression="1+1"/></table:named-expressions>"#;
    let file = input("", "", rows, local, local);
    let file =
        super::structure::packed(&part(&file, "content.xml").replace("<table:table-row/>", other))
            .must();
    let changed = file
        .set("/namedrange[1]", props! {Key::wire("name")=>"Cost"})
        .must();
    let xml = part(&changed, "content.xml");
    assert!(
        xml.contains("$$Cost+Cost+LEN(&quot;Rate&quot;)+RATE (1;2;3)"),
        "{xml}"
    );
    assert!(xml.contains("table:formula=\"of:=Rate\""));
    assert!(!xml.contains("office:value=\"30\""));
    assert!(xml.contains("office:value=\"2\""));
}

#[test]
fn qualified_references_follow_the_local_name_only() {
    let local = r#"<table:named-expressions><table:named-range table:name="Rate" table:cell-range-address="$S.$B$1"/></table:named-expressions>"#;
    let global = local.replace("$B$1", "$A$1");
    let other = r#"<table:table-row><table:table-cell table:formula="of:=$'S'.Rate+$$Rate"/></table:table-row>"#;
    let book = input("", "", ROWS, local, &global);
    let book =
        super::structure::packed(&part(&book, "content.xml").replace("<table:table-row/>", other))
            .must();
    let moved = book
        .set(
            "/namedrange[1]",
            props! {Key::wire("scope")=>"Other",Key::wire("name")=>"Cost"},
        )
        .must();
    assert_eq!(
        super::prop(&moved, "/Other/A1", "formula").as_deref(),
        Some("of:=$Other.Cost+$$Rate")
    );
    for (index, expected) in [(1, "of:=$'S'.Cost+$$Rate"), (2, "of:=$'S'.Rate+$$Cost")] {
        let file = book
            .set(
                &format!("/namedrange[{index}]"),
                props! {Key::wire("name")=>"Cost"},
            )
            .must();
        assert_eq!(
            super::prop(&file, "/Other/A1", "formula").as_deref(),
            Some(expected)
        );
    }
}

#[test]
fn malformed_named_expressions_are_rejected_on_add_and_set() {
    let add = |text: &'static str| {
        NewNode::wire("namedrange")
            .prop(Key::wire("name"), "Rate")
            .prop(Key::wire("ReF"), text)
    };
    let original = super::workbook();
    let book = original.add("/", add("=1+2")).must().file;
    for text in [
        "=1+",
        "=FOO(1",
        "=\"x",
        "={1;2",
        "=1)",
        "=([.B2]) +  ",
        "of:=1*",
        "=([.A1)",
        "=SUM({1;2)}",
        "=1:",
    ] {
        for error in [
            original.add("/", add(text)).err(),
            book.set("/namedrange[Rate]", props! {Key::wire("ReF")=>text})
                .err(),
        ] {
            let e = error.unwrap_or_else(|| panic!("accepted {text}"));
            assert_eq!(e.code(), litchi_ops::Code::InvalidValue, "{text}");
            assert_eq!(e.property_wire(), Some("ReF"));
        }
    }
    for valid in [
        "=SUM({1;2})",
        "=SUM([.A1:.B1])",
        "=10%",
        "=\"(}\"\"x\"",
        "=[\u{0024}'A]B'.A1]",
        "=IF(1;2;)",
    ] {
        original.add("/", add(valid)).must();
    }
}

#[test]
fn an_incomplete_producer_expression_does_not_break_replay() {
    let names = r#"<table:named-expressions><table:named-expression table:name="Unfinished" table:expression="of:=1+"/><table:named-expression table:name="Valid" table:expression="of:=1+2"/></table:named-expressions>"#;
    let file = input("", "", ROWS, "", names);
    let dump = file.dump().must();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("expressions"))
    );
    for mode in [
        litchi_ops::BatchMode::Atomic,
        litchi_ops::BatchMode::BestEffort,
    ] {
        let copy = super::workbook().batch(dump.items(), mode).must();
        assert_eq!(copy.file().query("namedrange").must().count(), 1);
        assert_eq!(
            super::prop(copy.file(), "/namedrange[Valid]", "ref").as_deref(),
            Some("of:=1+2")
        );
    }
}
