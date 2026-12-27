use super::{fixture, open_owner, property};
use litchi_ops::{Code, Key, NewNode, props};

#[test]
fn hidden_sheet_creation_and_dropdown_polarity() {
    let book = open_owner(&fixture(), true);
    let hidden = book
        .add(
            "/",
            NewNode::wire("sheet")
                .prop(Key::wire("hidden"), true)
                .prop(Key::wire("name"), "Secret"),
        )
        .unwrap();
    assert_eq!(
        property(&hidden.file, "/Secret", "hidden").as_deref(),
        Some("true")
    );
    let dv = hidden
        .file
        .add(
            "/Data",
            NewNode::wire("validation")
                .prop(Key::wire("ref"), "D4")
                .prop(Key::wire("type"), "list")
                .prop(Key::wire("formula1"), "Tea,Coffee")
                .prop(Key::wire("showDropDown"), true),
        )
        .unwrap();
    let path = "/Data/validation[1]";
    let bytes = dv.file.to_bytes().unwrap();
    let reopened = open_owner(&bytes, false);
    assert_eq!(
        property(&reopened, path, "inCellDropdown").as_deref(),
        Some("false")
    );
    let same = reopened
        .set(path, props! {Key::wire("showDropDown")=>true})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), bytes);
    for props in [
        props! {Key::wire("inCellDropdown")=>true,Key::wire("ShowDropDown")=>true},
        props! {Key::wire("ShowDropDown")=>true,Key::wire("inCellDropdown")=>true},
    ] {
        let err = reopened.set(path, props).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("ShowDropDown"));
    }
}

#[test]
fn dump_warns_once_for_each_omitted_kind() {
    let mut file = litchi_ops::open_bytes(fixture()).unwrap();
    for address in ["D3", "E4"] {
        file = file
            .add(
                "/Data",
                NewNode::wire("cell")
                    .prop(Key::wire("ref"), address)
                    .prop(Key::wire("value"), "link")
                    .prop(Key::wire("link"), "https://example.org/"),
            )
            .unwrap()
            .file;
        file = file
            .add(
                "/Data",
                NewNode::wire("validation")
                    .prop(Key::wire("ref"), address)
                    .prop(Key::wire("type"), "list")
                    .prop(Key::wire("formula1"), "X,Y")
                    .prop(Key::wire("showDropDown"), false),
            )
            .unwrap()
            .file;
    }
    let added = file
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Budget")
                .prop(Key::wire("comment"), "info")
                .prop(Key::wire("ref"), "Data!$A$1"),
        )
        .unwrap();
    let dump = added.file.dump().unwrap();
    for what in ["hyperlinks", "data validation", "defined names"] {
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|e| e.message().contains(what))
                .count(),
            1,
            "{what}"
        );
    }
}
