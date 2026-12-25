use super::{NewNode, prop, workbook};
use litchi_ops::{Key, props};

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
