//! Connector edits in packages and flat presentations.
#[path = "connectors/automatic.rs"]
mod automatic;
#[path = "connectors/geometry.rs"]
mod geometry;
use super::{FIRST, FLAT, check, presentations, xml};
use litchi_ops::{
    BatchItem, BatchMode, Code, NewNode, Props,
    batch::{Options, Unsupported},
};

const PATH: &str = "/slide[1]/connector[1]";
const SHAPES: &str = r#"<d:rect d:name="A" svg:x="1cm" svg:y="1cm" svg:width="2cm" svg:height="2cm"/>
<d:rect d:name="B" xml:id="b" svg:x="8cm" svg:y="5cm" svg:width="2cm" svg:height="2cm"/>"#;

fn set<'a>(key: &'a str, value: &'a str) -> BatchItem<'a> {
    let mut item = BatchItem::new("set");
    item.path = Some(PATH.into());
    item.props = Some(Props::from_wire([(key, value)]));
    item
}

#[test]
fn attach_swap_reopen_and_undo() {
    for file in presentations(&FLAT.replace("<p:notes>", &format!("{SHAPES}<p:notes>"))) {
        let props = Props::from_wire([
            ("from", "/slide[1]/shape[@name=A]"),
            ("to", "/slide[1]/shape[@id=b]"),
            ("color", "#123456"),
            ("lineWidth", "2pt"),
            ("text", "a & b"),
            ("shape", "straightConnector1"),
        ]);
        let result = file
            .edit(|tx| tx.add(FIRST, NewNode::wire("connector").with_props(props)?))
            .unwrap();
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        let file = litchi_ops::open_bytes(result.file().to_bytes().unwrap()).unwrap();
        let raw = xml(&file);
        assert!(raw.contains("M3000 2000L8000 6000"), "{raw}");
        assert!(raw.contains(r#"xml:id="lc0_2""#));
        for (key, val) in [
            ("from", "lc0_2"),
            ("startShape", "lc0_2"),
            ("to", "b"),
            ("fromIdx", "3"),
            ("endIdx", "1"),
            ("shape", "straight"),
            ("color", "#123456"),
            ("lineWidth", "2pt"),
            ("x", "3cm"),
            ("y", "2cm"),
            ("width", "5cm"),
            ("height", "4cm"),
        ] {
            check(&file, PATH, key, val);
            if key != "startShape" && key != "endIdx" {
                let same = file.apply(set(key, val)).unwrap();
                assert_eq!(
                    same.file().to_bytes().unwrap(),
                    file.to_bytes().unwrap(),
                    "{key}"
                );
            }
        }
        for (key, a, b) in [
            ("shape", "straight", "curve"),
            ("fromIdx", "3", "0"),
            ("toIdx", "1", "0"),
            ("x", "3cm", "1cm"),
            ("y", "2cm", "4cm"),
            ("width", "5cm", "6cm"),
            ("height", "4cm", "0cm"),
            ("lineWidth", "2pt", "1pt"),
            ("color", "#123456", "#000000"),
        ] {
            let batch = file
                .batch([set(key, b), set(key, a)], BatchMode::Atomic)
                .unwrap();
            check(batch.file(), PATH, key, a);
        }
        let swapped = file
            .set(PATH, Props::from_wire([("to", "lc0_2"), ("from", "b")]))
            .unwrap();
        check(&swapped, PATH, "from", "b");
        check(&swapped, PATH, "to", "lc0_2");
        let mut remove = BatchItem::new("remove");
        remove.path = Some("/slide[1]/shape[2]".into());
        let detached = swapped.apply(&remove).unwrap();
        assert_eq!(detached.value().warnings.len(), 1);
        assert!(detached.value().warnings[0].message().contains("connector"));
        let reopened = litchi_ops::open_bytes(detached.file().to_bytes().unwrap()).unwrap();
        check(&reopened, PATH, "from", "b");
        let raw = xml(&reopened);
        assert!(!raw.contains("end-shape") && !raw.contains("end-glue-point"));
        assert!(raw.contains("start-glue-point"));
        assert_eq!(
            detached
                .patch()
                .inverse()
                .apply(detached.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            swapped.to_bytes().unwrap()
        );
        let renamed = swapped
            .set("/slide[1]/shape[2]", Props::from_wire([("name", "New")]))
            .unwrap();
        check(&renamed, PATH, "to", "lc0_2");
        let removed = renamed.remove(PATH).unwrap();
        assert!(removed.get(PATH).is_err());
        assert!(removed.remove("/slide[1]/shape[2]").is_ok());
    }
}

#[test]
fn reversed_lines_keep_direction_and_shared_style() {
    let lines=r#"<d:line d:style-name="stroke" svg:x1="5cm" svg:y1="2cm" svg:x2="1cm" svg:y2="2cm" d:layer="layout"/>"#.repeat(2);
    let src=FLAT.replace("<p:notes>",&format!("{lines}<p:notes>")).replace("</office:automatic-styles>",r##"<style:style style:name="stroke" style:family="graphic"><style:graphic-properties d:stroke="solid" svg:stroke-color="#abcdef" svg:stroke-width="0.07cm"/></style:style></office:automatic-styles>"##);
    for file in presentations(&src) {
        check(&file, PATH, "lineWidth", "1.98pt");
        let same = file.apply(set("lineWidth", "1.98pt")).unwrap();
        assert_eq!(same.file().to_bytes().unwrap(), file.to_bytes().unwrap());
        let props = [
            ("text", "label"),
            ("width", "6cm"),
            ("shape", "curve"),
            ("color", "#FABB11"),
            ("x", "2cm"),
        ];
        for ordered in [
            Props::from_wire(props),
            Props::from_wire(props.into_iter().rev()),
        ] {
            let changed = file.set(PATH, ordered).unwrap();
            let raw = xml(&changed);
            assert!(
                raw.contains("M8000 2000C") && raw.contains("layout") && raw.contains("label"),
                "{raw}"
            );
            check(&changed, PATH, "color", "#FABB11");
            check(&changed, "/slide[1]/connector[2]", "color", "#ABCDEF");
            assert!(
                changed
                    .set(PATH, Props::from_wire([("x", "1cm"), ("X", "2cm")]))
                    .is_err()
            );
        }
        for (key, value, expected) in [
            ("fromIDX", "1", Code::UnsupportedProperty),
            ("FromSide", "top", Code::UnsupportedProperty),
            ("ToSide", "center", Code::UnsupportedProperty),
            ("LineJoin", "junk", Code::InvalidValue),
            ("HeadEnd", "triangle", Code::UnsupportedProperty),
            ("lineDash", "dash", Code::UnsupportedProperty),
            ("Shape", "bad", Code::InvalidValue),
            ("width", "-1cm", Code::InvalidValue),
        ] {
            let mut item = set(key, value);
            item.props
                .as_mut()
                .unwrap()
                .push(litchi_ops::Key::wire("name"), "ok");
            let err = file.apply(&item).unwrap_err();
            assert_eq!(err.code(), expected);
            assert_eq!(err.property_wire(), Some(key));
            let warn = Options::new().unsupported(Unsupported::Warn);
            let single = file.apply_with(&item, &warn);
            if expected == Code::UnsupportedProperty {
                let commit = single.unwrap();
                check(commit.file(), PATH, "name", "ok");
                assert_eq!(commit.value().warnings[0].property_wire(), Some(key));
            } else {
                assert_eq!(single.unwrap_err().code(), expected);
            }
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = file.batch_with([set("name", "old"), item.clone()], &warn.mode(mode));
                if expected == Code::UnsupportedProperty {
                    check(batch.unwrap().file(), PATH, "name", "ok");
                } else if mode == BatchMode::Atomic {
                    assert_eq!(batch.unwrap_err().item(), Some(1));
                } else {
                    check(batch.unwrap().file(), PATH, "name", "old");
                }
            }
        }
    }
}

#[test]
fn dump_remaps_targets_and_replays_attachments_in_order() {
    let input = FLAT.replace("<p:notes>", &format!("{SHAPES}<p:notes>"));
    for file in presentations(&input) {
        let mut batch = Vec::new();
        for shape in ["curve", "straight", "elbow"] {
            let mut item = BatchItem::new("add");
            item.kind = Some("connector".into());
            item.parent = Some(FIRST.into());
            let mut props = Props::from_wire([
                ("from", "3"),
                ("to", "4"),
                ("shape", shape),
                (
                    "text",
                    if shape == "elbow" {
                        "two\nlines"
                    } else {
                        shape
                    },
                ),
            ]);
            if shape != "straight" {
                props.push(litchi_ops::Key::wire("color"), "#334455");
            }
            item.props = Some(props);
            batch.push(item);
        }
        batch.push(set("text", "curve"));
        let written = file.batch(batch, BatchMode::Atomic).unwrap();
        assert_eq!(
            written
                .patch()
                .inverse()
                .apply(written.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        let dump = written.file().dump().unwrap();
        let replay = litchi_ops::create(litchi_core::FileFormat::Odp)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        for (i, kind) in ["curve", "straight", "elbow"].iter().enumerate() {
            let path = format!("{FIRST}/connector[{}]", i + 1);
            check(replay.file(), &path, "shape", kind);
            check(replay.file(), &path, "fromIdx", "3");
            check(replay.file(), &path, "toIdx", "1");
            assert_eq!(
                replay
                    .file()
                    .get(&path)
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some(if *kind == "elbow" {
                    "two\nlines"
                } else {
                    *kind
                })
            );
        }
        assert_eq!(replay.file().dump().unwrap().items(), dump.items());
    }
}

#[test]
fn changing_a_target_reapplies_the_requested_site_in_either_order() {
    let data=FLAT.replace("<p:notes>",&format!(r#"{SHAPES}
        <d:rect xml:id="other" d:name="Other" svg:x="4cm" svg:y="1cm" svg:width="1cm" svg:height="1cm"/>
        <d:connector d:type="line" d:start-shape="other" d:start-glue-point="2" d:end-shape="b" d:end-glue-point="3" svg:x1="4.5cm" svg:y1="2cm" svg:x2="8cm" svg:y2="6cm"/>
        <p:notes>"#));
    for file in presentations(&data) {
        let props = [("fromIdx", "2"), ("from", "/slide[1]/shape[@name=A]")];
        for values in [
            Props::from_wire(props),
            Props::from_wire(props.into_iter().rev()),
        ] {
            let edited = file.set(PATH, values).unwrap();
            check(&edited, PATH, "fromIdx", "2");
            check(&edited, PATH, "x", "2cm");
            check(&edited, PATH, "y", "3cm");
        }
        for (key, other, original) in [
            ("from", "3", "other"),
            ("to", "3", "b"),
            ("text", "hello", ""),
        ] {
            let batch = file
                .batch([set(key, other), set(key, original)], BatchMode::Atomic)
                .unwrap();
            if key == "text" {
                assert!(
                    batch
                        .file()
                        .get(PATH)
                        .unwrap()
                        .view()
                        .text()
                        .unwrap()
                        .is_none()
                );
            } else {
                check(batch.file(), PATH, key, original);
            }
        }
    }
}

#[test]
fn ambiguous_target_does_not_hide_valid_properties() {
    for ids in [r#"d:id="other" xml:id="conflict""#, r#"xml:id="b""#] {
        let shapes = SHAPES.replace("d:name=\"A\"", &format!(r#"{ids} d:name="A""#));
        let data = FLAT.replace(
            "<p:notes>",
            &format!(
                r#"{shapes}
            <d:line svg:x1="1cm" svg:y1="2cm" svg:x2="5cm" svg:y2="4cm"/><p:notes>"#
            ),
        );
        for file in presentations(&data) {
            let mut item = set("FrOm", "3");
            item.props
                .as_mut()
                .unwrap()
                .push(litchi_ops::Key::wire("name"), "Link");
            let error = file.apply(&item).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some("FrOm"));
            let warn = Options::new().unsupported(Unsupported::Warn);
            let saved = file.apply_with(&item, &warn).unwrap();
            check(saved.file(), PATH, "name", "Link");
            assert!(!xml(saved.file()).contains("start-shape"));
        }
    }
}

#[test]
fn line_promotion_splices_around_opaque_children_and_respects_decoded_references() {
    let extra = r#"<svg:desc xml:lang="en" />"#;
    let source=FLAT.replace("<p:notes>",&format!(r#"{SHAPES}
        <d:line svg:x1="1cm" svg:y1="2cm" svg:x2="3cm" svg:y2="4cm">{extra}<text:p>Original</text:p></d:line>
        <d:connector d:end-shape='&#98;' svg:x1="1cm" svg:y1="1cm" svg:x2="2cm" svg:y2="2cm"/><p:notes>"#));
    for file in presentations(&source) {
        let detached = file.remove("/slide[1]/shape[3]").unwrap();
        let raw = xml(&detached);
        assert!(!raw.contains("end-shape"));
        assert!(
            raw.contains(r#"<d:connector svg:x1="1cm" svg:y1="1cm" svg:x2="2cm" svg:y2="2cm"/>"#)
        );
        assert!(raw.contains(extra));
        let result = file
            .set(
                PATH,
                Props::from_wire([("shape", "elbow"), ("text", "Label")]),
            )
            .unwrap();
        assert!(xml(&result).contains(extra));
        check(&result, PATH, "shape", "elbow");
        assert_eq!(
            result.get(PATH).unwrap().view().text().unwrap().as_deref(),
            Some("Label")
        );
    }
}

#[test]
fn independent_labels_and_strokes_share_a_commit_but_a_repeated_target_reads_the_edit() {
    let line = r#"<d:line svg:x1="0cm" svg:y1="1cm" svg:x2="2cm" svg:y2="3cm"/>"#;
    for file in presentations(&FLAT.replace("<p:notes>", &format!("{}<p:notes>", line.repeat(4)))) {
        let mut invalid = set("tExT", "\0");
        invalid.path = Some("/slide[1]/connector[2]".into());
        let refused = file
            .batch([set("text", "first"), invalid], BatchMode::Atomic)
            .unwrap_err();
        assert_eq!(refused.item(), Some(1));
        assert_eq!(refused.property_wire(), Some("tExT"));
        let written = file
            .edit(|tx| {
                for (n, (key, value)) in [
                    ("text", "one"),
                    ("text", "two"),
                    ("color", "#123456"),
                    ("lineWidth", "4pt"),
                ]
                .into_iter()
                .enumerate()
                {
                    tx.set(
                        format!("{FIRST}/connector[{}]", n + 1).as_str(),
                        Props::from_wire([(key, value)]),
                    )?;
                }
                Ok(())
            })
            .unwrap();
        assert_eq!(written.diagnostics().commits(), 1);
        assert!(xml(written.file()).contains("one"));
        check(written.file(), "/slide[1]/connector[3]", "color", "#123456");
        check(written.file(), "/slide[1]/connector[4]", "lineWidth", "4pt");
        assert_eq!(
            written
                .patch()
                .inverse()
                .apply(written.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        let repeat = written
            .file()
            .batch([set("text", "new"), set("text", "new")], BatchMode::Atomic)
            .unwrap();
        assert!(
            matches!(&repeat.value()[1],litchi_ops::ItemResult::Applied(item) if !item.changed)
        );
        let back = written
            .file()
            .batch([set("text", "new"), set("text", "one")], BatchMode::Atomic)
            .unwrap();
        assert_eq!(
            back.file()
                .get(PATH)
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("one")
        );
    }
}

#[test]
fn a_repeated_lowercase_connector_color_reports_no_change() {
    for file in presentations(FLAT) {
        let line = file.add(FIRST, NewNode::wire("line")).unwrap().file;
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = line
                .batch([set("color", "#ff0000"), set("color", "ff0000")], mode)
                .unwrap();
            let [
                litchi_ops::ItemResult::Applied(first),
                litchi_ops::ItemResult::Applied(second),
            ] = result.value()
            else {
                panic!("expected two successful color assignments")
            };
            assert!(first.changed);
            assert!(!second.changed);
            check(result.file(), PATH, "color", "#FF0000");
        }
    }
}

#[test]
fn named_sides_and_line_presets_survive_replay() {
    let input = FLAT
        .replace("<p:notes>", &format!("{SHAPES}<p:notes>"))
        .replace(
            "<office:automatic-styles>",
            "<office:styles/><office:automatic-styles>",
        );
    for file in presentations(&input) {
        let props = Props::from_wire([
            ("from", "/slide[1]/shape[@name=A]"),
            ("to", "/slide[1]/shape[@name=B]"),
            ("fromSide", "right"),
            ("toSide", "left"),
            ("headEnd", "oval"),
            ("tailEnd", "triangle"),
            ("lineDash", "dashDot"),
            ("lineJoin", "bevel"),
            ("zorder", "3"),
        ]);
        let file = file
            .add(FIRST, NewNode::wire("connector").with_props(props).unwrap())
            .unwrap()
            .file;
        let dump = file.dump().unwrap();
        let replay = litchi_ops::create(litchi_core::FileFormat::Odp)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        for doc in [&file, replay.file()] {
            for (key, value) in [
                ("fromIdx", "3"),
                ("toIdx", "1"),
                ("headEnd", "oval"),
                ("tailEnd", "triangle"),
                ("lineDash", "dashDot"),
                ("lineJoin", "bevel"),
                ("zorder", "3"),
            ] {
                check(doc, PATH, key, value);
                let same = doc.apply(set(key, value)).unwrap();
                assert_eq!(same.file().to_bytes().unwrap(), doc.to_bytes().unwrap());
            }
        }
        for (key, a, b) in [
            ("fromSide", "right", "left"),
            ("toSide", "left", "top"),
            ("lineDash", "dashDot", "solid"),
            ("headEnd", "oval", "diamond"),
            ("tailEnd", "triangle", "none"),
            ("lineJoin", "bevel", "miter"),
            ("zorder", "3", "4"),
        ] {
            let result = file
                .batch(&[set(key, b), set(key, a)], BatchMode::Atomic)
                .unwrap();
            assert_eq!(
                file.dump().unwrap().items(),
                result.file().dump().unwrap().items(),
                "{key}"
            );
        }
    }
}

#[test]
fn detached_or_conflicting_sides_are_named_in_both_orders() {
    for file in presentations(&FLAT.replace("<p:notes>", &format!("{SHAPES}<p:notes>"))) {
        let line = file.add(FIRST, NewNode::wire("connector")).unwrap().file;
        let side = ("FrOmSide", "top");
        for other in [("from", "none"), ("fromIdx", "0")] {
            for keys in [[side, other], [other, side]] {
                let mut cmd = set("name", "Kept");
                let mut props = Props::from_wire(keys);
                props.push(litchi_ops::Key::wire("name"), "Kept");
                cmd.props = Some(props);
                let err = line.apply(&cmd).unwrap_err();
                assert_eq!(err.property_wire(), Some(side.0));
                let options = Options::new().unsupported(Unsupported::Warn);
                let result = line.apply_with(&cmd, &options).unwrap();
                check(result.file(), PATH, "name", "Kept");
                assert_eq!(result.value().warnings[0].property_wire(), Some(side.0));
            }
        }
    }
}

#[test]
fn free_line_replay_keeps_marker_kind_and_width_at_the_physical_ends() {
    for (x, y) in [(9, 2), (2, 9), (9, 9)] {
        let input = FLAT
            .replace(
                "<office:automatic-styles>",
                "<office:styles/><office:automatic-styles>",
            )
            .replace(
                "<p:notes>",
                &format!(
                    r#"<d:line svg:x1="{x}cm" svg:y1="{y}cm" svg:x2="2cm" svg:y2="2cm"/><p:notes>"#
                ),
            );
        for file in presentations(&input) {
            let arrows = file
                .set(
                    PATH,
                    Props::from_wire([
                        ("headEnd", "oval"),
                        ("headEndWidth", "7pt"),
                        ("tailEnd", "triangle"),
                        ("tailEndWidth", "12pt"),
                    ]),
                )
                .unwrap();
            let dump = arrows.dump().unwrap();
            let result = litchi_ops::create(litchi_core::FileFormat::Odp)
                .unwrap()
                .batch(dump.items(), BatchMode::Atomic)
                .unwrap();
            check(result.file(), PATH, "headEnd", "triangle");
            check(result.file(), PATH, "headEndWidth", "12pt");
            check(result.file(), PATH, "tailEnd", "oval");
            check(result.file(), PATH, "tailEndWidth", "7pt");
        }
    }
}

#[test]
fn side_edits_follow_existing_targets_into_groups() {
    for f in presentations(&FLAT.replace("<p:notes>", &format!("{SHAPES}<p:notes>"))) {
        let linked = f
            .add(
                FIRST,
                NewNode::wire("connector")
                    .with_props(Props::from_wire([
                        ("from", "3"),
                        ("to", "4"),
                        ("fromSide", "right"),
                        ("toSide", "left"),
                    ]))
                    .unwrap(),
            )
            .unwrap()
            .file;
        let grouped = linked
            .add(
                FIRST,
                NewNode::wire("group")
                    .with_props(Props::from_wire([("shapes", "3,4")]))
                    .unwrap(),
            )
            .unwrap()
            .file;
        for (side, idx) in [("fRomSiDe", "fromIdx"), ("ToSide", "toIdx")] {
            let next = grouped
                .set(PATH, Props::from_wire([(side, "top")]))
                .unwrap();
            check(&next, PATH, idx, "0");
            let same = next.set(PATH, Props::from_wire([(side, "top")])).unwrap();
            assert_eq!(same.to_bytes().unwrap(), next.to_bytes().unwrap());
        }
    }
}

#[test]
fn transformed_member_side_refusals_preserve_the_independent_name() {
    let markup = r#"<d:g d:transform="rotate (1)"><d:g><d:rect d:id="A" svg:x="2cm" svg:y="1cm" svg:width="3cm" svg:height="3cm"/></d:g></d:g><d:connector d:start-shape="A" d:start-glue-point="2" svg:x1="0cm" svg:y1="1cm" svg:x2="9cm" svg:y2="2cm"/>"#;
    for file in presentations(&FLAT.replace("<p:notes>", &format!("{markup}<p:notes>"))) {
        let props = Props::from_wire([("fRomSiDe", "top"), ("name", "Kept")]);
        let mut cmd = set("name", "Kept");
        cmd.props = Some(props);
        let err = file.apply(&cmd).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("fRomSiDe"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let next = file.batch_with([cmd.clone()], &opts).unwrap();
            check(next.file(), PATH, "name", "Kept");
            check(next.file(), PATH, "fromSide", "bottom");
        }
    }
}
