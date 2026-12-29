//! The slide stores a drawing's position in the order of its XML elements.
use super::*;
use litchi_ops::{BatchItem, BatchMode, Props};

const CONNECTIONS: &str = "ooxml/pptx/connectorConnection.pptx";
const CONNECTOR: &str = "/slide[1]/connector[1]";
const SECOND: &str = "/slide[1]/shape[2]";

#[test]
fn alternate_content_moves_whole_and_the_inverse_restores_the_source() {
    let bytes = edit_part(&fixture(CONNECTIONS), SLIDE, |xml| {
        let start = xml.find("<p:sp>").unwrap();
        let end = xml.find("</p:sp>").unwrap() + "</p:sp>".len();
        let shape = &xml[start..end];
        replace(
            xml,
            shape,
            &format!(
                r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a">{shape}</mc:Choice><mc:Fallback><!--opaque-->{shape}</mc:Fallback></mc:AlternateContent>"#
            ),
        )
    });
    for file in owners(&bytes) {
        let mut item = BatchItem::new("set");
        item.path = Some(CONNECTOR.into());
        item.props = Some(Props::from_wire([("Z-Order", "front"), ("From", "clear")]));
        let warn =
            litchi_ops::batch::Options::new().unsupported(litchi_ops::batch::Unsupported::Warn);
        let moved = file.apply_with(&item, &warn).unwrap();
        assert_eq!(moved.value().warnings[0].property_wire(), Some("From"));
        assert_eq!(
            value(moved.file(), CONNECTOR, "zorder").as_deref(),
            Some("3")
        );
        assert_eq!(
            value(moved.file(), CONNECTOR, "startShape").as_deref(),
            Some("8")
        );
        let before = slide_xml(&file);
        let start = before.find("<mc:AlternateContent").unwrap();
        let end = before.find("</mc:AlternateContent>").unwrap() + "</mc:AlternateContent>".len();
        let last = before.find("</p:spTree>").unwrap();
        let expected = [
            &before[..start],
            &before[end..last],
            &before[start..end],
            &before[last..],
        ]
        .concat();
        let edit = file
            .edit(|e| e.set(SHAPE, props! { Key::wire("zorder") => "forward" }))
            .unwrap();
        assert_eq!(slide_xml(edit.file()), expected);
        assert_eq!(value(edit.file(), SECOND, "id").as_deref(), Some("8"));
        assert_eq!(
            value(edit.file(), CONNECTOR, "startShape").as_deref(),
            Some("8")
        );
        assert!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
    }
}

#[test]
fn each_batch_item_uses_the_current_order() {
    let bytes = fixture(CONNECTIONS);
    for file in owners(&bytes) {
        let items = [("name", "first"), ("zorder", "front"), ("name", "second")].map(|field| {
            let mut item = BatchItem::new("set");
            item.path = Some(SHAPE.into());
            item.props = Some(Props::from_wire([field]));
            item
        });
        let changed = file.batch(&items, BatchMode::Atomic).unwrap();
        let moved = changed.file();
        assert_eq!(value(moved, SHAPE, "name").as_deref(), Some("second"));
        assert_eq!(value(moved, SECOND, "name").as_deref(), Some("first"));
        for position in ["front", "3", "forward"] {
            let same = moved
                .set(SECOND, props! {Key::wire("zorder")=>position})
                .unwrap();
            assert!(same.to_bytes().unwrap() == moved.to_bytes().unwrap());
        }
        for fields in [
            [("name", "renamed"), ("zorder", "back")],
            [("zorder", "back"), ("name", "renamed")],
        ] {
            let changed = moved.set(SECOND, Props::from_wire(fields)).unwrap();
            assert_eq!(value(&changed, SHAPE, "name").as_deref(), Some("renamed"));
            assert_eq!(value(&changed, SHAPE, "zorder").as_deref(), Some("1"));
        }
        for fields in [
            [("zorder", "1"), ("order", "2")],
            [("id", "4"), ("zorder", "1")],
        ] {
            assert!(file.set(SHAPE, Props::from_wire(fields)).is_err());
        }
    }
}

#[test]
fn adding_at_the_back_returns_the_new_path_and_the_dump_uses_final_order() {
    let blank = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
    let mut file = blank
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file;
    for (text, order) in [("last", "top"), ("middle", "backward"), ("first", "1")] {
        let added = file
            .add(
                "/slide[1]",
                NewNode::wire("textbox")
                    .prop(Key::wire("width"), "2cm")
                    .prop(Key::wire("height"), "1cm")
                    .prop(Key::wire("text"), text)
                    .prop(Key::wire("zorder"), order),
            )
            .unwrap();
        assert_eq!(added.path.to_string(), SHAPE);
        file = added.file;
    }
    let mut add = BatchItem::new("add");
    add.kind = Some("textbox".into());
    add.path = Some("/slide[1]".into());
    add.props = Some(Props::from_wire([
        ("width", "2cm"),
        ("height", "1cm"),
        ("text", "new"),
        ("zorder", "back"),
    ]));
    let mut append = add.clone();
    append.props = Some(Props::from_wire([
        ("width", "1cm"),
        ("height", "1cm"),
        ("text", "appended"),
    ]));
    let batch = file
        .batch(
            &[append.clone(), append.clone(), add, append.clone(), append],
            BatchMode::Atomic,
        )
        .unwrap();
    assert_eq!(
        batch
            .file()
            .get(SHAPE)
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("new")
    );
    let dump = file.dump().unwrap();
    assert!(!serde_json::to_string(&dump).unwrap().contains("zorder"));
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    for (i, text) in ["first", "middle", "last"].iter().enumerate() {
        let path = format!("/slide[1]/shape[{}]", i + 1);
        assert_eq!(
            replay
                .file()
                .get(path.as_str())
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some(*text)
        );
    }
}

#[test]
fn drawing_order_is_local_to_a_group() {
    let bytes = fixture("microsoft-office/powerpoint/powerpoint-visual-objects.pptx");
    let group = "/slide[5]/group[1]";
    let child = "/slide[5]/group[1]/shape[1]";
    for file in owners(&bytes) {
        let changed = file.set(child, props! {Key::wire("zorder")=>3}).unwrap();
        assert_eq!(value(&changed, child, "id").as_deref(), Some("5"));
        assert_eq!(
            value(&changed, group, "zorder"),
            value(&file, group, "zorder")
        );
        let moved = changed
            .set(group, props! {Key::wire("zorder")=>"back"})
            .unwrap();
        assert_eq!(value(&moved, group, "zorder").as_deref(), Some("1"));
        assert_eq!(value(&moved, child, "id").as_deref(), Some("5"));
    }
}

#[test]
fn named_sides_follow_preset_sites_and_clearing_detaches_only_one_end() {
    let bytes = fixture(CONNECTIONS);
    for file in owners(&bytes) {
        let file = file
            .set(SECOND, props! {Key::wire("geometry")=>"ellipse"})
            .unwrap();
        let added = file
            .add(
                "/slide[1]",
                NewNode::wire("connector")
                    .prop(Key::wire("fromSide"), "bottom")
                    .prop(Key::wire("from"), SHAPE)
                    .prop(Key::wire("to"), SECOND)
                    .prop(Key::wire("toSide"), "left")
                    .prop(Key::wire("zorder"), "back"),
            )
            .unwrap();
        assert_eq!(added.path.to_string(), CONNECTOR);
        let drawn = added.file;
        assert_eq!(value(&drawn, CONNECTOR, "startIdx").as_deref(), Some("2"));
        assert_eq!(value(&drawn, CONNECTOR, "endIdx").as_deref(), Some("2"));
        assert_eq!(value(&drawn, CONNECTOR, "y").as_deref(), Some("3080551emu"));
        let retarget = drawn
            .set(
                CONNECTOR,
                Props::from_wire([
                    ("from", "9"),
                    ("to", "8"),
                    ("fromSide", "right"),
                    ("toSide", "top"),
                ]),
            )
            .unwrap();
        assert_eq!(
            value(&retarget, CONNECTOR, "y").as_deref(),
            Some("2095130emu")
        );
        for (key, want) in [
            ("startShape", "9"),
            ("startIdx", "6"),
            ("endShape", "8"),
            ("endIdx", "0"),
            ("flipH", "true"),
        ] {
            assert_eq!(
                value(&retarget, CONNECTOR, key).as_deref(),
                Some(want),
                "{key}"
            );
        }
        let again = retarget
            .set(
                CONNECTOR,
                Props::from_wire([
                    ("toSide", "top"),
                    ("fromSide", "right"),
                    ("to", "8"),
                    ("from", "9"),
                ]),
            )
            .unwrap();
        assert!(again.to_bytes().unwrap() == retarget.to_bytes().unwrap());
        for keys in [
            [("toIdx", "0"), ("toSide", "top")],
            [("toSide", "top"), ("toIdx", "0")],
        ] {
            assert!(retarget.set(CONNECTOR, Props::from_wire(keys)).is_err());
        }
        let cleared = retarget
            .set(
                CONNECTOR,
                props! {Key::wire("from")=>litchi_ops::PropValue::Null},
            )
            .unwrap();
        assert_eq!(value(&cleared, CONNECTOR, "startShape"), None);
        assert_eq!(value(&cleared, CONNECTOR, "endShape").as_deref(), Some("8"));
        assert_eq!(
            value(&cleared, "/slide[1]/connector[2]", "startShape").as_deref(),
            Some("8")
        );
    }
}

#[test]
fn warning_mode_only_skips_the_unavailable_drawing_assignment() {
    use litchi_ops::batch::{Options, Unsupported};
    let bytes = fixture(CONNECTIONS);
    let warn = Options::new().unsupported(Unsupported::Warn);
    for file in owners(&bytes) {
        for (path, key, input, companion) in [
            (CONNECTOR, "TeXt", "label", ("fromSide", "right")),
            (CONNECTOR, "StartSide", "left", ("fromIdx", "3")),
            (CONNECTOR, "toSIDE", "bottom", ("to", "clear")),
            (SHAPE, "ID", "50", ("zorder", "back")),
        ] {
            for fields in [
                [(key, input), companion, ("name", "kept")],
                [("name", "kept"), companion, (key, input)],
            ] {
                let mut item = BatchItem::new("set");
                item.path = Some(path.into());
                item.props = Some(Props::from_wire(fields));
                let err = file.apply(&item).unwrap_err();
                assert_eq!(
                    (err.code(), err.property_wire()),
                    (Code::UnsupportedProperty, Some(key))
                );
                let edit = file.apply_with(&item, &warn).unwrap();
                assert_eq!(edit.value().warnings.len(), 1);
                assert_eq!(edit.value().warnings[0].property_wire(), Some(key));
                let after = edit.file();
                assert_eq!(value(after, path, "name").as_deref(), Some("kept"));
                match companion.0 {
                    "to" => assert_eq!(value(after, path, "endShape"), None),
                    "zorder" => assert_eq!(value(after, path, "zorder").as_deref(), Some("1")),
                    _ => assert_eq!(value(after, path, "startIdx").as_deref(), Some("3")),
                }
            }
        }
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn after_the_last_numbered_drawing_precedes_trailing_ink() {
    let bytes = edit_part(&fixture(CONNECTIONS), SLIDE, |s| {
        replace(
            s,
            "</p:spTree>",
            r#"<p:contentPart r:id="rId9"/></p:spTree>"#,
        )
    });
    for file in owners(&bytes) {
        let added = file
            .add(
                "/slide[1]",
                NewNode::wire("connector")
                    .prop(Key::wire("name"), "Last line")
                    .at(litchi_ops::Placement::after(SECOND).unwrap()),
            )
            .unwrap();
        let xml = slide_xml(&added.file);
        let line = xml.find("Last line").unwrap();
        assert!(xml.find("Rectangle 8").unwrap() < line);
        assert!(line < xml.find("contentPart").unwrap());
    }
}

#[test]
fn moves_pass_ink_and_a_later_edit_preserves_xml_trivia() {
    let bytes = edit_part(&fixture(CONNECTIONS), SLIDE, |s| {
        replace(
            s,
            "</p:spTree>",
            r#"
   <p:contentPart r:id="rId9"/>  </p:spTree>"#,
        )
    });
    for (mode, file) in owners(&bytes).enumerate() {
        let mut order = BatchItem::new("set");
        order.path = Some(SHAPE.into());
        order.props = Some(Props::from_wire([("zorder", "front")]));
        let first = file.apply(&order).unwrap();
        let xml = slide_xml(first.file());
        assert!(xml.find("contentPart").unwrap() < xml.find("Rectangle 7").unwrap());
        let mut change = BatchItem::new("set");
        change.path = Some(SHAPE.into());
        change.props = Some(Props::from_wire([("fill", "FF0000")]));
        let expected = owners(&first.file().to_bytes().unwrap())
            .nth(mode)
            .unwrap()
            .apply(&change)
            .unwrap();
        let together = file.batch(&[order, change], BatchMode::Atomic).unwrap();
        assert_eq!(slide_xml(together.file()), slide_xml(expected.file()));
        if mode == 0 {
            assert!(slide_xml(together.file()).contains("\n   <p:contentPart"));
        }
        let back = together
            .file()
            .set(SECOND, props! {Key::wire("zorder")=>"back"})
            .unwrap();
        assert!(
            slide_xml(&back).find("Rectangle 7").unwrap()
                < slide_xml(&back).find("contentPart").unwrap()
        );
    }
}
