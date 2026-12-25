//! Outline resources on shared ODP drawing styles.
use super::{FLAT, check, presentations, xml};
use litchi_ops::{
    BatchItem, BatchMode, Code, Key, NewNode, Props,
    batch::{Options, Unsupported},
    props,
};

const A: &str = "/slide[1]/shape[1]";
const B: &str = "/slide[1]/shape[2]";

#[test]
fn preset_names_come_from_the_definition_and_edits_isolate_one_shape() {
    let source = FLAT.replace("<office:automatic-styles>",r##"<office:styles><d:stroke-dash d:name="Dot" d:style="rect" d:dots1="1" d:dots1-length="400%" d:distance="300%"/><d:marker d:name="Arrow" svg:viewBox="0 0 20 30" svg:d="M10 0l-10 30h20z"/></office:styles>
        <office:automatic-styles><style:style style:name="g" style:family="graphic"><style:graphic-properties d:stroke="dash" d:stroke-dash="Dot" d:marker-start="Arrow" svg:stroke-width="0.254cm" svg:stroke-color="#ababab" svg:stroke-opacity="0.5" d:shadow="hidden"/></style:style>"##)
        .replace(r#"<d:frame p:class="title">"#,r#"<d:rect d:style-name="g"/><d:frame d:style-name="g">"#);
    for file in presentations(&source) {
        check(&file, A, "lineDash", "dash");
        check(&file, A, "headEnd", "triangle");
        let same=file.set(A, props!{Key::wire("lineDash")=>"dash",Key::wire("lineColor")=>"#ABABAB",Key::wire("lineOpacity")=>0.5,Key::wire("headEnd")=>"triangle",Key::wire("lineWidth")=>"7.2pt"}).unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
        let edit=file.edit(|tx| {
            tx.set(A,props!{Key::wire("lineDash")=>"lgDashDot",Key::wire("headEnd")=>"diamond",Key::wire("tailEnd")=>"stealth",Key::wire("line")=>"#334455"})?;
            Ok(())
        }).unwrap();
        let next = edit.file();
        check(next, A, "lineDash", "lgDashDot");
        check(next, A, "line", "#334455");
        check(next, A, "headEnd", "diamond");
        check(next, A, "tailEnd", "stealth");
        check(next, B, "lineDash", "dash");
        check(next, B, "headEnd", "triangle");
        check(next, B, "line", "#ABABAB");
        assert_eq!(xml(next).matches("d:shadow=\"hidden\"").count(), 2);
        let again=next.set(A,props!{Key::wire("line")=>"#334455", Key::wire("headEnd")=>"diamond",Key::wire("tailEnd")=>"stealth", Key::wire("lineDash")=>"lgDashDot"}).unwrap();
        assert_eq!(again.to_bytes().unwrap(), next.to_bytes().unwrap());
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(next)
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn added_shape_and_picture_share_presets_and_observe_staged_reversals() {
    let source = FLAT.replace(
        "<office:automatic-styles>",
        "<office:styles/><office:automatic-styles>",
    );
    for file in presentations(&source) {
        for picture in [false, true] {
            let (path, node) = if picture {
                (
                    "/slide[2]/picture[1]",
                    NewNode::wire("picture").prop(Key::wire("src"), super::pictures::PNG),
                )
            } else {
                ("/slide[2]/shape[1]", NewNode::wire("shape"))
            };
            let original = [
                ("lineColor", "#114477"),
                ("lineDash", "sysDashDot"),
                ("headEnd", "arrow"),
                ("tailEnd", "oval"),
                ("lineCap", "square"),
                ("lineJoin", "bevel"),
                ("lineWidth", "2pt"),
                ("lineOpacity", "0.5"),
            ];
            let mut node = node
                .prop(Key::wire("width"), "2cm")
                .prop(Key::wire("height"), "1cm");
            for (key, value) in original {
                node = node.prop(Key::wire(key), value);
            }
            let added = file.add(super::SECOND, node).unwrap().file;
            let changed = [
                ("line", "#112233"),
                ("lineDash", "solid"),
                ("headEnd", "none"),
                ("tailEnd", "none"),
                ("lineCap", "round"),
                ("lineJoin", "miter"),
                ("lineWidth", "3pt"),
                ("lineOpacity", "0.7"),
            ];
            let items = [changed, original].map(|props| {
                let mut cmd = BatchItem::new("set");
                cmd.path = Some(path.into());
                cmd.props = Some(Props::from_wire(props));
                cmd
            });
            let batch = added.batch(&items, BatchMode::Atomic).unwrap();
            for f in [&added, batch.file()] {
                for (key, value) in original {
                    check(
                        f,
                        path,
                        if key == "lineColor" { "line" } else { key },
                        value,
                    );
                }
            }
        }
    }
}

#[test]
fn line_conflicts_name_the_skippable_key_in_either_order() {
    let source = FLAT.replace(
        "<office:automatic-styles>",
        "<office:styles/><office:automatic-styles>",
    );
    for file in presentations(&source) {
        for (first, second) in [
            (("line", "none"), ("LineDash", "dot")),
            (("lineColor", "#12345680"), ("LineOpacity", "0.4")),
        ] {
            for fields in [[first, second], [second, first]] {
                let mut cmd = BatchItem::new("set");
                cmd.path = Some(A.into());
                cmd.props = Some(Props::from_wire(fields));
                let err = file.apply(&cmd).unwrap_err();
                assert_eq!(err.code(), Code::UnsupportedProperty);
                assert_eq!(err.property_wire(), Some(second.0));
                let warn = Options::new().unsupported(Unsupported::Warn);
                let edit = file.apply_with(&cmd, &warn).unwrap();
                check(
                    edit.file(),
                    A,
                    "line",
                    if first.1 == "none" { "none" } else { "#123456" },
                );
            }
        }
        assert!(
            file.set(
                A,
                props! {Key::wire("line")=>"red",Key::wire("lineColor")=>"blue"}
            )
            .is_err()
        );
    }
}

#[test]
fn mixed_boxes_replay_in_order_with_only_active_presets() {
    let mut deck = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for i in 1..=6 {
        let mut shape = NewNode::wire("shape")
            .prop(Key::wire("width"), "6cm")
            .prop(Key::wire("height"), "2cm")
            .prop(Key::wire("name"), format!("Box{i}"));
        if i % 2 == 0 {
            shape = shape
                .prop(Key::wire("lineDash"), "dashDot")
                .prop(Key::wire("headEnd"), "diamond")
                .prop(Key::wire("lineWidth"), "2pt")
                .prop(Key::wire("lineColor"), "#123456");
        }
        deck = deck.add(super::FIRST, shape).unwrap().file;
    }
    let deck = deck.set(B, props! {Key::wire("line")=>"none"}).unwrap();
    let dump = deck.dump().unwrap();
    let replay = litchi_ops::create(litchi_core::FileFormat::Odp)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    for i in 1..=6 {
        let path = format!("/slide[1]/shape[{i}]");
        check(replay.file(), &path, "name", &format!("Box{i}"));
        if i == 2 {
            check(replay.file(), &path, "line", "none");
        } else if i % 2 == 0 {
            check(replay.file(), &path, "line", "#123456");
            check(replay.file(), &path, "lineDash", "dashDot");
            check(replay.file(), &path, "headEnd", "diamond");
        }
    }
    assert_eq!(replay.file().dump().unwrap().items(), dump.items());
}
