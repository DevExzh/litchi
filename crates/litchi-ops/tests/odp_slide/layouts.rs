//! Slide insertion and assignment resolve the same layout identifiers.
use super::{FIRST, FLAT, check, presentations};
use litchi_ops::{
    BatchItem, BatchMode, Code, ItemResult, Key, NewNode, Props,
    batch::{Options, Unsupported},
};

#[test]
fn layout_names_match_slide_insertion_and_typos_never_define_layouts() {
    let data = FLAT.replace(
        "<office:automatic-styles>",
        r#"<office:styles>
    <style:presentation-page-layout style:name="AL1T0" style:display-name="Titelfolie"/>
    <style:presentation-page-layout style:name="Other" style:display-name="AL1T0"/>
    </office:styles><office:automatic-styles>"#,
    );
    for file in presentations(&data) {
        for name in ["Titelfolie", "al1t0", "AL1T0", "1"] {
            let add = file
                .add("/", NewNode::wire("slide").prop(Key::wire("layout"), name))
                .unwrap();
            check(&add.file, "/slide[3]", "layout", "AL1T0");
            let props = Props::from_wire([("layout", name)]);
            let set = file.set(FIRST, props.clone()).unwrap();
            check(&set, FIRST, "layout", "AL1T0");
            assert_eq!(
                set.to_bytes().unwrap(),
                set.set(FIRST, props).unwrap().to_bytes().unwrap()
            );
        }
        for (path, key, value) in [
            (FIRST, "LaYout", "Title Slide"),
            (FIRST, "LaYout", "Typo"),
            (FIRST, "LaYout", "99"),
            ("/slide[1]/shape[1]", "PlaCeHolderType", "sldNum"),
            ("/slide[1]/shape[1]", "PlaCeHolderType", "ctrTitle"),
        ] {
            for assignments in [
                [(key, value), ("name", "Kept")],
                [("name", "Kept"), (key, value)],
            ] {
                let mut item = BatchItem::new("set");
                item.path = Some(path.into());
                item.props = Some(Props::from_wire(assignments));
                let e = file.apply(&item).unwrap_err();
                assert_eq!(
                    (e.code(), e.property_wire()),
                    (Code::UnsupportedProperty, Some(key))
                );
                let warn = Options::new().unsupported(Unsupported::Warn);
                let single = file.apply_with(&item, &warn).unwrap();
                check(single.file(), path, "name", "Kept");
                assert_eq!(single.value().warnings[0].property_wire(), Some(key));
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let batch = file.batch_with([&item], &warn.mode(mode)).unwrap();
                    assert!(
                        matches!(&batch.value()[0],ItemResult::Applied(a) if a.warnings[0].property_wire()==Some(key))
                    );
                    check(batch.file(), path, "name", "Kept");
                    check(batch.file(), FIRST, "layout", "Layout");
                    assert!(batch.file().get("/slidelayout[3]").is_err());
                }
            }
        }
    }
}

#[test]
fn a_titled_slide_uses_the_master_styles_behind_a_byte_order_mark() {
    use std::io::Read;

    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/odf/odp/tdf169979.odp");
    let deck = litchi_ops::open_bytes(std::fs::read(path).unwrap()).unwrap();
    let added = deck
        .add(
            "/",
            NewNode::wire("slide")
                .prop(Key::wire("title"), "Route")
                .prop(Key::wire("text"), "North"),
        )
        .unwrap();
    check(&added.file, &added.path.to_string(), "title", "Route");
    let bytes = added.file.to_bytes().unwrap();
    let mut package = zip::ZipArchive::new(std::io::Cursor::new(bytes.as_slice())).unwrap();
    let mut content = String::new();
    package
        .by_name("content.xml")
        .unwrap()
        .read_to_string(&mut content)
        .unwrap();
    for role in ["title", "outline1"] {
        let style = format!("slideMaster1-{role}");
        assert!(content.contains(&format!(r#"presentation:style-name="{style}""#)));
        // The master's own style serves the slide, so no second one appears.
        assert!(!content.contains(&format!(r#"style:name="{style}""#)));
    }
}

#[test]
fn a_comment_can_be_added_behind_a_byte_order_mark() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/odf/odp/tdf169979.odp");
    let deck = litchi_ops::open_bytes(std::fs::read(path).unwrap()).unwrap();
    let added = deck
        .add(
            "/slide[1]",
            NewNode::wire("comment")
                .prop(Key::wire("author"), "Ann")
                .prop(Key::wire("text"), "North"),
        )
        .unwrap();
    check(&added.file, &added.path.to_string(), "text", "North");
}
