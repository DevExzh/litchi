//! Cell and worksheet edits around BIFF8 ListObjects.
#![cfg(feature = "xls")]
use litchi_core::FileFormat;
use litchi_ops::{Code, File, Key, NewNode, Props, create};

const TABLE: &str = "/Sheet1/table[1]";

fn book() -> File {
    create(FileFormat::Xls)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("table")
                .prop(Key::wire("ref"), "A1:B4")
                .prop(Key::wire("name"), "Sales")
                .prop(Key::wire("columns"), "Item,Qty"),
        )
        .unwrap()
        .file
}

fn read(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

#[test]
fn a_defined_name_cannot_shadow_a_table() {
    let file = book();
    assert_eq!(read(&file, TABLE, "name"), "Sales");
    let name = |s: &'static str| {
        NewNode::wire("namedrange")
            .prop(Key::wire("NaMe"), s)
            .prop(Key::wire("ref"), "Sheet1!$A$1")
    };
    let e = file.add("/", name("sales")).unwrap_err();
    assert_eq!(e.code(), Code::UnsupportedProperty);
    assert_eq!(e.property_wire(), Some("NaMe"));
    let file = file.add("/", name("Other")).unwrap();
    let e = file
        .set("/namedrange[1]", Props::from_wire([("NaMe", "SALES")]))
        .unwrap_err();
    assert_eq!(e.property_wire(), Some("NaMe"));
}

#[test]
fn numeric_cells_become_text_when_the_table_is_created() {
    let file = create(FileFormat::Xls)
        .unwrap()
        .import(
            "/Sheet1",
            b"2020,2021\n",
            &litchi_ops::import::Options::csv(),
        )
        .unwrap();
    for explicit in [false, true] {
        let mut add = NewNode::wire("table").prop(Key::wire("ref"), "A1:B3");
        if explicit {
            add = add.prop(Key::wire("columns"), "2020,2021");
        }
        let result = file.file().add("/Sheet1", add).unwrap();
        assert_eq!(read(&result, TABLE, "columns"), "2020,2021");
        assert_eq!(read(&result, "/Sheet1/B1", "type"), "SharedString");
    }
}
