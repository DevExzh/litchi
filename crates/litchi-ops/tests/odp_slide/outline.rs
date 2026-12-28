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
fn colour_and_width_changes_carry_opacity_and_arrowheads_along() {
    let source = FLAT
        .replace("<office:automatic-styles>", r##"<office:styles/><office:automatic-styles><style:style style:name="own" style:family="graphic"><style:graphic-properties d:stroke="solid" svg:stroke-color="#ababab" svg:stroke-width="0.1cm" d:marker-start="Custom" d:marker-start-width="0.9cm"/></style:style>"##)
        .replace(r#"<d:frame p:class="title">"#, r#"<d:rect d:style-name="own"/><d:frame p:class="title">"#);
    let set = |file: &litchi_ops::File, path: &str, props: &[(&str, &str)]| {
        let mut cmd = BatchItem::new("set");
        cmd.path = Some(path.to_owned().into());
        cmd.props = Some(Props::from_wire(props.iter().copied()));
        file.apply(&cmd).unwrap().file().clone()
    };
    for file in presentations(&source) {
        let clear = set(&file, B, &[("line", "#11223344")]);
        assert!(xml(&clear).contains(r#"stroke-opacity="26.6667%""#));
        // The reported colour changes nothing, another one is opaque.
        let same = set(&clear, B, &[("line", "#112233")]);
        assert_eq!(same.to_bytes().unwrap(), clear.to_bytes().unwrap());
        check(
            &set(&clear, B, &[("line", "#00FF00")]),
            B,
            "lineOpacity",
            "1",
        );
        for props in [
            [("line", "#00FF00"), ("lineOpacity", "0.5")],
            [("lineOpacity", "0.5"), ("line", "#00FF00")],
        ] {
            check(&set(&clear, B, &props), B, "lineOpacity", "0.5");
        }

        let wide = |file: &litchi_ops::File, width: &str| {
            let raw = xml(file);
            assert!(
                raw.contains(&format!("marker-start-width=\"{width}\"")),
                "{raw}"
            );
        };
        let marked = set(&file, B, &[("headEnd", "arrow"), ("lineWidth", "5pt")]);
        wide(&marked, "15pt");
        wide(&set(&marked, B, &[("lineWidth", "1pt")]), "3pt");
        // The marker takes the size of a line set before it.
        let line = set(&file, B, &[("lineWidth", "5pt")]);
        wide(&set(&line, B, &[("headEnd", "arrow")]), "15pt");
        // This size was chosen in Impress.
        wide(&set(&file, A, &[("lineWidth", "1pt")]), "0.9cm");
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

#[test]
fn custom_dashes_and_marker_sizes_replay_for_shapes_and_connectors() {
    let source = FLAT.replace(
        "<office:automatic-styles>",
        "<office:styles/><office:automatic-styles>",
    );
    for file in presentations(&source) {
        for (kind, color) in [("shape", "line"), ("connector", "color")] {
            let path = format!("/slide[2]/{kind}[1]");
            let assignments = [
                (color, "#336699"),
                ("lineWidth", "2pt"),
                ("lineJoin", "round"),
                ("lineCap", "square"),
                ("lineOpacity", "0.5"),
                ("lineDashPattern", "650%,150%,125%,150%"),
                ("headEnd", "arrow"),
                ("headEndWidth", "6pt"),
                ("tailEnd", "diamond"),
                ("tailEndWidth", "11pt"),
                ("zorder", "2"),
            ];
            let new = NewNode::wire(kind)
                .with_props(Props::from_wire(assignments))
                .unwrap()
                .prop(Key::wire("width"), "6cm")
                .prop(Key::wire("height"), "2cm");
            let added = file.add(super::SECOND, new).unwrap().file;
            let dump = added.dump().unwrap();
            let replay = litchi_ops::create(litchi_core::FileFormat::Odp)
                .unwrap()
                .batch(dump.items(), BatchMode::Atomic)
                .unwrap();
            for doc in [&added, replay.file()] {
                for (key, value) in assignments {
                    check(doc, &path, key, value);
                }
                let same = doc
                    .set(path.as_str(), Props::from_wire(assignments))
                    .unwrap();
                assert_eq!(doc.to_bytes().unwrap(), same.to_bytes().unwrap());
                assert_eq!(
                    doc.query(format!("{kind}[headEnd=arrow]").as_str())
                        .unwrap()
                        .map(Result::unwrap)
                        .count(),
                    1
                );
                for pair in [
                    [("headEndWidth", "6pt"), ("lineWidth", "3pt")],
                    [("lineWidth", "3pt"), ("headEndWidth", "6pt")],
                ] {
                    let resized = doc.set(path.as_str(), Props::from_wire(pair)).unwrap();
                    check(&resized, &path, "headEndWidth", "6pt");
                    check(&resized, &path, "tailEndWidth", "11pt");
                }
                let mut item = BatchItem::new("set");
                item.path = Some(path.as_str().into());
                item.props = Some(Props::from_wire([
                    (color, "#003399:3pt:dot"),
                    ("headEnd", "none"),
                    ("tailEnd", "oval"),
                    ("lineOpacity", "30%"),
                    ("lineCap", "flat"),
                    ("lineJoin", "miter"),
                ]));
                let edited = doc.apply(&item).unwrap();
                check(edited.file(), &path, "lineDash", "dot");
                check(edited.file(), &path, "lineWidth", "3pt");
                check(edited.file(), &path, "lineOpacity", "0.3");
                let mut undo = item.clone();
                undo.props = Some(Props::from_wire(assignments));
                let changed = doc.batch([item, undo], BatchMode::Atomic).unwrap();
                for (key, value) in assignments {
                    check(changed.file(), &path, key, value);
                }
                assert_eq!(
                    changed
                        .patch()
                        .inverse()
                        .apply(changed.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    doc.to_bytes().unwrap()
                );
            }
        }
    }
}

#[test]
fn power_point_fixed_dashes_keep_their_units_when_the_line_changes() {
    let input = FLAT.replace("<office:automatic-styles>",r#"<office:styles><d:stroke-dash d:name="a5" d:style="rect" d:dots1="1" d:dots1-length="0.27083in" d:dots2="1" d:dots2-length="0.05208in" d:distance="0.0625in"/></office:styles><office:automatic-styles><style:style style:name="G" style:family="graphic"><style:graphic-properties d:stroke="dash" d:stroke-dash="a5" svg:stroke-width="0.04167in"/></style:style>"#)
    .replace(r#"<d:frame p:class="title">"#,r#"<d:frame d:style-name="G" svg:width="4cm" svg:height="2cm">"#);
    let pattern = "0.27083in,0.0625in,0.05208in,0.0625in";
    for file in presentations(&input) {
        check(&file, A, "lineDashPattern", pattern);
        let wider = file
            .set(A, Props::from_wire([("lineWidth", "6pt")]))
            .unwrap();
        let dump = wider.dump().unwrap();
        let replay = litchi_ops::create(litchi_core::FileFormat::Odp)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        check(replay.file(), A, "lineDashPattern", pattern);
    }
}

#[test]
fn separate_dash_refusal_keeps_compound_width_and_color() {
    let input = FLAT.replace(
        "<p:notes>",
        r#"<d:line svg:x1="1cm" svg:y1="1cm" svg:x2="4cm" svg:y2="2cm"/><p:notes>"#,
    );
    for file in presentations(&input) {
        for (path, key, read) in [
            (A, "LiNe", "line"),
            ("/slide[1]/connector[1]", "cOlor", "color"),
        ] {
            for dash in ["lineDash", "LiNeDaSh"] {
                for order in [
                    [(key, "#331177:3pt"), (dash, "dash")],
                    [(dash, "dash"), (key, "#331177:3pt")],
                ] {
                    let mut item = BatchItem::new("set");
                    item.path = Some(path.into());
                    item.props = Some(Props::from_wire(order));
                    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
                        let result = file.batch_with([item.clone()], &options).unwrap();
                        check(result.file(), path, read, "#331177");
                        check(result.file(), path, "lineWidth", "3pt");
                        let litchi_ops::ItemResult::Applied(ok) = &result.value()[0] else {
                            panic!("expected successful independent edit")
                        };
                        assert_eq!(ok.warnings.len(), 1);
                        assert_eq!(ok.warnings[0].property_wire(), Some(dash));
                    }
                }
            }
        }
    }
}

#[test]
fn clearing_an_inactive_pattern_does_not_enable_the_stroke() {
    let input = FLAT.replace("</office:automatic-styles>", r##"<style:style style:name="G" style:family="graphic"><style:graphic-properties d:stroke="none" svg:stroke-color="#BB1111" d:stroke-dash="Dormant"/></style:style></office:automatic-styles>"##)
        .replace(r#"<d:frame p:class="title">"#,r#"<d:line d:style-name="G" svg:x1="1cm" svg:y1="1cm" svg:x2="4cm" svg:y2="2cm"/><d:frame d:style-name="G">"#);
    for file in presentations(&input) {
        for (path, key) in [(A, "line"), ("/slide[1]/connector[1]", "color")] {
            for dash in ["lineDashPattern", "lineDash"] {
                let same = file.set(path, Props::from_wire([(dash, "none")])).unwrap();
                check(&same, path, key, "none");
                assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
                for fields in [
                    [(key, "#123456"), (dash, "none")],
                    [(dash, "none"), (key, "#123456")],
                ] {
                    let next = file.set(path, Props::from_wire(fields)).unwrap();
                    check(&next, path, key, "#123456");
                    check(&next, path, "lineDash", "solid");
                }
            }
        }
    }
}
