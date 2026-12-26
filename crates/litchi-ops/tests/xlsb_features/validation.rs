use super::{NewNode, prop, reopen, workbook};
use litchi_ops::{Code, Key, props};

#[test]
fn list_references_remain_formulas_when_reapplying_displayed_text() {
    let path = "/Sheet1/dataValidation[1]";
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("validation")
                .prop(Key::wire("type"), "list")
                .prop(Key::wire("ref"), "I10")
                .prop(Key::wire("formula1"), "=A1:A4"),
        )
        .unwrap()
        .file;
    let shown = prop(&file, path, "formula1").unwrap();
    assert_eq!(shown, "A1:A4");
    let unchanged = file
        .set(path, props! { Key::wire("formula1") => shown.as_str() })
        .unwrap();
    assert_eq!(unchanged.to_bytes().unwrap(), file.to_bytes().unwrap());
    let moved = file
        .set(path, props! { Key::wire("ref") => "J20" })
        .unwrap();
    assert_eq!(prop(&moved, path, "formula1").as_deref(), Some("A1:A4"));
    assert_eq!(prop(&moved, path, "ref").as_deref(), Some("J20"));
    for props in [
        props! { Key::wire("ref") => "J20", Key::wire("formula1") => shown.as_str() },
        props! { Key::wire("formula1") => shown.as_str(), Key::wire("ref") => "J20" },
    ] {
        let moved = file.set(path, props).unwrap();
        assert_eq!(prop(&moved, path, "formula1").as_deref(), Some("A1:A4"));
        assert_eq!(prop(&moved, path, "ref").as_deref(), Some("J20"));
    }
}

#[test]
fn the_raw_dropdown_flag_hides_the_arrow() {
    let path = "/Sheet1/validation[1]";
    let added = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("validation")
                .prop(Key::wire("type"), "list")
                .prop(Key::wire("ref"), "A1:A20")
                .prop(Key::wire("formula1"), "Yes,No")
                .prop(Key::wire("showDropDown"), true),
        )
        .unwrap()
        .file;
    let bytes = added.to_bytes().unwrap();
    for eager in [true, false] {
        let file = reopen(&added, eager);
        assert_eq!(
            prop(&file, path, "inCellDropdown").as_deref(),
            Some("false")
        );
        let same = file
            .set(path, props! {Key::wire("showDropDown") => true})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), bytes);
        for both in [
            props! {Key::wire("inCellDropdown") => true, Key::wire("showDropDown") => true},
            props! {Key::wire("showDropDown") => true, Key::wire("inCellDropdown") => true},
        ] {
            let error = file.set(path, both).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some("showDropDown"));
        }
        let shown = file
            .set(path, props! {Key::wire("showDropDown") => false})
            .unwrap();
        assert_ne!(
            prop(&shown, path, "inCellDropdown").as_deref(),
            Some("false")
        );
        assert_eq!(
            shown
                .set(path, props! {Key::wire("showDropDown") => true})
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
    let protected = added
        .set("/Sheet1", props! {Key::wire("protect") => true})
        .unwrap();
    let error = protected
        .set(path, props! {Key::wire("ShowDropdown") => false})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("ShowDropdown"));
}
