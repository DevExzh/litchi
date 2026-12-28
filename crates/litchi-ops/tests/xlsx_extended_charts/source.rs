//! Edits to markup from another producer.
use super::*;
use litchi_opc::{OpcPackage, PackURI};

pub(super) const PART: &str = "/xl/charts/chartEx1.xml";

pub(super) fn example() -> File {
    create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("chart")
                .prop(Key::wire("chartType"), "funnel")
                .prop(Key::wire("data"), "A:3,2,1")
                .prop(Key::wire("title"), "Sales")
                .prop(Key::wire("title.color"), "tx1")
                .prop(Key::wire("chartFill"), "FF0000")
                .prop(Key::wire("chartborder"), "tx1:0.75")
                .prop(Key::wire("plotFill"), "112233-445566:45"),
        )
        .unwrap()
        .file
}

pub(super) fn alter(file: &File, name: &str, edit: impl FnOnce(&str) -> String) -> File {
    let mut package =
        OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = package.get_part_mut(&PackURI::new(name).unwrap()).unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap();
    let next = edit(xml);
    assert_ne!(next, xml);
    part.set_blob(next.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    open_bytes(bytes).unwrap()
}

fn xml(file: &File) -> String {
    let package = OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    String::from_utf8(
        package
            .get_part(&PackURI::new(PART).unwrap())
            .unwrap()
            .blob()
            .to_vec(),
    )
    .unwrap()
}

#[test]
fn plain_paints_replace_modified_colors_and_uneven_gradients() {
    let original = example();
    for (key, value, from, to) in [
        (
            "chartFill",
            "FF0000",
            r#"<a:srgbClr val="FF0000"/>"#,
            r#"<a:srgbClr val="FF0000"><a:alpha val="20000"/></a:srgbClr>"#,
        ),
        (
            "title.color",
            "tx1",
            r#"<a:schemeClr val="tx1"/>"#,
            r#"<a:schemeClr val="tx1"><a:lumMod val="50000"/></a:schemeClr>"#,
        ),
        (
            "chartborder",
            "tx1:0.75",
            r#"<a:schemeClr val="tx1"/>"#,
            r#"<a:schemeClr val="tx1"><a:lumOff val="50000"/></a:schemeClr>"#,
        ),
        (
            "plotFill",
            "112233-445566:45",
            r#"pos="100000""#,
            r#"pos="90000""#,
        ),
        (
            "plotFill",
            "112233-445566:45",
            r#"scaled="1""#,
            r#"scaled="0""#,
        ),
    ] {
        let file = alter(&original, PART, |s| s.replace(from, to));
        if key == "title.color" {
            assert!(
                !file
                    .get(PATH)
                    .unwrap()
                    .view()
                    .format()
                    .unwrap()
                    .any(|p| p.key() == "title.color")
            );
        }
        let change = set(Props::from_wire([(key, value)]));
        let edited = file.apply(&change).unwrap();
        assert!(edited.value().changed, "{key} {to}");
        let after = xml(edited.file());
        let tag = match key {
            "chartborder" => after.rsplit_once("<a:ln").unwrap().1,
            "title.color" => after.split_once("</cx:title>").unwrap().0,
            _ => &after,
        };
        assert!(!tag.contains(to), "{key}");
        assert_eq!(
            edited
                .file()
                .apply(&change)
                .unwrap()
                .file()
                .to_bytes()
                .unwrap(),
            edited.file().to_bytes().unwrap()
        );
        assert_eq!(
            edited
                .patch()
                .inverse()
                .apply(edited.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}
