use super::{File, Must, NewNode, PNG, part, prop, workbook};
use litchi_ops::{BatchMode, Key};

fn replay(source: &File) -> File {
    let dump = source.dump().must();
    litchi_ops::create(litchi_core::FileFormat::Ods)
        .must()
        .batch(dump.items(), BatchMode::Atomic)
        .must()
        .into_file()
}

#[test]
fn picture_dump_shares_one_payload_across_sheets() {
    let mut file = workbook()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .must()
        .file;
    for (sheet, name) in [
        ("/Sheet1", "Page"),
        ("/Sheet1", "Cell"),
        ("/Other", "Again"),
    ] {
        let mut node = NewNode::wire("picture")
            .prop(Key::wire("src"), PNG)
            .prop(Key::wire("name"), name)
            .prop(Key::wire("alt"), "Alt")
            .prop(Key::wire("title"), "Title")
            .prop(Key::wire("rotation"), 45)
            .prop(Key::wire("contrast"), 15)
            .prop(Key::wire("cropLeft"), 20);
        if name == "Cell" {
            node = node.prop(Key::wire("anchor"), "C2:F7");
        }
        file = file.add(sheet, node).must().file;
    }
    let dump = file.dump().must();
    let json = serde_json::to_string(dump.items()).unwrap();
    assert_eq!(json.matches("base64,").count(), 1, "{json}");
    assert_eq!(json.matches("cid:").count(), 2, "{json}");
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|w| w.to_string().contains("drawings"))
    );
    let other = replay(&file);
    assert_eq!(
        part(&other, "META-INF/manifest.xml")
            .matches("image/png")
            .count(),
        1
    );
    for path in [
        "/Sheet1/picture[1]",
        "/Sheet1/picture[2]",
        "/Other/picture[1]",
    ] {
        for key in [
            "name",
            "alt",
            "title",
            "x",
            "y",
            "width",
            "height",
            "anchorMode",
            "contrast",
            "rotation",
            "crop",
        ] {
            assert_eq!(
                prop(&file, path, key),
                prop(&other, path, key),
                "{path} {key}"
            );
        }
    }
    assert_eq!(dump.items(), other.dump().must().items());
}

#[test]
fn missing_picture_data_is_omitted_without_hiding_the_next_image() {
    let file=super::structure::input("","",r#"<table:shapes><draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" draw:name="Broken"><draw:image/></draw:frame></table:shapes>"#,"","")
    .add("/S",NewNode::wire("picture").prop(Key::wire("src"),PNG).prop(Key::wire("name"),"Good")).must().file;
    assert_eq!(
        file.dump()
            .must()
            .warnings()
            .iter()
            .filter(|w| w.to_string().contains("pictures"))
            .count(),
        1
    );
    assert_eq!(
        prop(&replay(&file), "/S/picture[1]", "name").as_deref(),
        Some("Good")
    );
}
