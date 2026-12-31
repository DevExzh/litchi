use super::{
    BatchMode, File, NewNode, Placement, fixture, names, open_owner, reopen, test_data, text,
};
use litchi_ops::{Key, Props};

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

#[test]
fn copy_keeps_formats_and_rebinds_the_local_name_and_self_reference() {
    for eager in [false, true] {
        let file = open_owner(&fixture(), eager)
            .add(
                "/",
                NewNode::wire("namedrange")
                    .prop(Key::wire("name"), "Rate")
                    .prop(Key::wire("ref"), "Data!$B$2")
                    .prop(Key::wire("scope"), "Data")
                    .prop(Key::wire("comment"), "local"),
            )
            .unwrap()
            .file
            .set("/Data/A1", Props::from_wire([("font.bold", true)]))
            .unwrap()
            .set(
                "/Data/C1",
                Props::from_wire([("formula", "Rate+Data!B2+Archive!A1")]),
            )
            .unwrap();
        let bytes = file.to_bytes().unwrap();
        let commit = file
            .edit(|tx| {
                tx.add(
                    "/",
                    NewNode::copy_from("/Data")
                        .prop(Key::wire("name"), "Budget")
                        .at(Placement::Start),
                )?;
                Ok::<_, litchi_ops::Error>(())
            })
            .unwrap();
        let copy = reopen(commit.file());
        assert_eq!(names(&copy), ["Budget", "Data", "Archive", "Notes"]);
        assert_eq!(text(&copy, "/Budget/A1"), "seed");
        assert_eq!(
            property(&copy, "/Budget/A1", "font.bold").as_deref(),
            Some("true")
        );
        assert_eq!(
            property(&copy, "/Budget/C1", "formula").as_deref(),
            Some("Rate+Budget!B2+Archive!A1")
        );
        assert_eq!(
            property(&copy, "/namedrange[2]", "ref").as_deref(),
            Some("'Budget'!$B$2")
        );
        assert_eq!(
            property(&copy, "/namedrange[2]", "comment").as_deref(),
            Some("local")
        );
        let changed = copy
            .set("/Budget/A1", Props::from_wire([("value", "new")]))
            .unwrap();
        assert_eq!(text(&changed, "/Data/A1"), "seed");
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&copy)
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn copy_drawings_in_both_batch_modes() {
    for (file, kind, n) in [
        ("SimpleWithImages.xls", "picture", 4),
        ("SimpleWithComments.xls", "comment", 3),
    ] {
        let book = open_owner(&test_data(file), false);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let items=litchi_ops::batch::from_bytes(br#"[{"command":"add","parent":"/","from":"/Sheet1","props":{"name":"Copy"}},{"command":"add","parent":"/","from":"/Copy","props":{"name":"Again"}}]"#,&Default::default()).unwrap();
            let batch = book.batch(items, mode).unwrap();
            let reopened = reopen(batch.file());
            assert_eq!(reopened.query(kind).unwrap().count(), 3 * n);
            if kind == "comment" {
                assert_eq!(
                    text(&reopened, "/Again/comment[1]"),
                    text(&book, "/Sheet1/comment[1]")
                );
            }
        }
    }
}

#[test]
fn ordinary_tables_get_independent_names_and_column_records() {
    let file = open_owner(
        &test_data("../../microsoft-office/excel/excel-values-formulas-chart.xls"),
        true,
    );
    let added = file
        .add(
            "/",
            NewNode::copy_from("/Sheet1").prop(Key::wire("name"), "Budget"),
        )
        .unwrap()
        .file;
    let names = |path| property(&added, path, "name").unwrap();
    assert_ne!(names("/Sheet1/table[1]"), names("/Budget/table[1]"));
    let edited = added
        .set("/Budget/A1", Props::from_wire([("value", "New item")]))
        .unwrap();
    assert_eq!(text(&edited, "/Sheet1/A1"), "Item");
    assert_eq!(text(&edited, "/Budget/A1"), "New item");
    assert!(
        property(&edited, "/Budget/table[1]", "columns")
            .unwrap()
            .starts_with("New item,")
    );
}

fn defined(book: &File, name: &str, formula: &str) -> File {
    book.add(
        "/",
        NewNode::wire("namedrange")
            .prop(Key::wire("name"), name)
            .prop(Key::wire("ref"), formula),
    )
    .unwrap()
    .file
}

#[test]
fn copy_localizes_only_workbook_names_bound_to_the_source() {
    let book = defined(&open_owner(&fixture(), true), "Rate", "Data!$B$2");
    let book = defined(&book, "Both", "Data!$B$2+Archive!$A$1");
    let book = defined(&book, "Constant", "12");
    let book = book
        .set("/Data/C1", Props::from_wire([("formula", "Rate+Constant")]))
        .unwrap();
    let bytes = book.to_bytes().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let items = litchi_ops::batch::from_bytes(
            br#"[
            {"command":"add","parent":"/","from":"/Data","props":{"name":"Budget"},"index":0},
            {"command":"set","path":"/Budget/B2","props":{"value":1000}},
            {"command":"remove","path":"/Data"}
        ]"#,
            &Default::default(),
        )
        .unwrap();
        let commit = book.batch(items, mode).unwrap();
        let result = reopen(commit.file());
        assert_eq!(result.query("namedrange").unwrap().count(), 4);
        assert_eq!(
            property(&result, "/namedrange[4]", "scope").as_deref(),
            Some("Budget")
        );
        assert_eq!(
            property(&result, "/namedrange[4]", "ref").as_deref(),
            Some("'Budget'!$B$2")
        );
        assert_eq!(text(&result, "/Budget/B2"), "1000");
        assert_eq!(
            property(&result, "/Budget/C1", "formula").as_deref(),
            Some("Rate+Constant")
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&result)
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn copy_rebinds_names_in_rules_and_validations_and_respects_shadowing() {
    let original = open_owner(&test_data("../../biff8/unordered-rule-ranges.xls"), true)
        .set("/namedrange[1]", Props::from_wire([("ref", "Data!$A$1")]))
        .unwrap();
    let copy = original.add("/", NewNode::copy_from("/Data")).unwrap().file;
    let source = litchi_xls::Package::from_bytes(&copy.to_bytes().unwrap())
        .unwrap()
        .cell_values()
        .unwrap();
    let mut owners = Vec::new();
    for r in litchi_biff::Records::new(source.workbook_stream(), Default::default())
        .unwrap()
        .flatten()
    {
        if matches!(r.kind().get(), 0x1b1 | 0x1be)
            && let Some(name) = r
                .payload()
                .windows(5)
                .find(|w| w[0] == 0x43 && w[2..] == [0; 3])
        {
            owners.push(name[1]);
        }
    }
    assert_eq!(owners, [1, 1, 2, 2]);

    let shadowed = original
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "RATE")
                .prop(Key::wire("ref"), "99")
                .prop(Key::wire("scope"), "Data"),
        )
        .unwrap()
        .file;
    let duplicate = shadowed.add("/", NewNode::copy_from("/Data")).unwrap().file;
    assert_eq!(duplicate.query("namedrange").unwrap().count(), 3);
    assert_eq!(
        property(&duplicate, "/namedrange[3]", "ref").as_deref(),
        Some("99")
    );
}

#[test]
fn copies_filter_arrows_with_empty_list_formulas() {
    let source = open_owner(&test_data("../../biff8/filter-criteria.xls"), true);
    let copy = source
        .add(
            "/",
            NewNode::copy_from("/Orders").prop(Key::wire("name"), "Duplicate"),
        )
        .unwrap()
        .file;
    assert_eq!(
        property(&copy, "/Duplicate", "autoFilter").as_deref(),
        Some("A1:C10")
    );
}

#[test]
fn linked_table_copy_names_the_connection_only_on_its_own_sheet() {
    let source = open_owner(
        &test_data("../../microsoft-office/excel/excel-connections.xls"),
        true,
    );
    let error = source
        .add("/", NewNode::copy_from("/sheet[1]"))
        .err()
        .unwrap();
    assert!(error.message().contains("linked table"));
    assert!(error.message().contains("Excel"));
    source.add("/", NewNode::copy_from("/sheet[2]")).unwrap();
}

#[test]
fn explicitly_clearing_the_copied_color_keeps_the_source_color() {
    let book = open_owner(&fixture(), true)
        .set("/Data", Props::from_wire([("tabColor", "FF0000")]))
        .unwrap();
    let bytes = book.to_bytes().unwrap();
    let items = litchi_ops::batch::from_bytes(
        br#"[{"command":"add","parent":"/","from":"/Data","props":{"name":"Copy","tabColor":null}}]"#,
        &Default::default(),
    ).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = book.batch(&items, mode).unwrap();
        let result = reopen(commit.file());
        assert_eq!(property(&result, "/Copy", "tabColor"), None);
        assert_eq!(
            property(&result, "/Data", "tabColor").as_deref(),
            Some("#FF0000")
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&result)
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}
