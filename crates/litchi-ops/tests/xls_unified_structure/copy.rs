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
