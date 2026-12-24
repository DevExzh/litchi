//! Compare actual directed endpoints, including the opposite corner on replay.
use super::{FIRST, FLAT, PATH, presentations, xml};
use litchi_ops::{BatchItem, BatchMode, File, NewNode, Props};

fn deck() -> String {
    let (start, rest) = FLAT.split_once("<d:frame").unwrap();
    let (_, end) = rest.split_once("</d:page>").unwrap();
    format!(
        r#"{start}<d:rect d:name="A" svg:x="2cm" svg:y="2cm" svg:width="4cm" svg:height="2cm"/></d:page>{end}"#
    )
}

fn points(file: &File) -> [String; 4] {
    let raw = xml(file);
    let scene = litchi_odp::scene::Scene::parse(&raw).unwrap();
    scene
        .connector_points(&raw, &scene.pages()[0].objects()[1])
        .unwrap()
        .map(|s| s.into_owned())
}

fn replay(file: &File) -> File {
    litchi_ops::create(litchi_core::FileFormat::Odp)
        .unwrap()
        .batch(file.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap()
        .into_file()
}

#[test]
fn one_end_is_the_nearest_corner_and_the_free_end_is_opposite() {
    for file in presentations(&deck()) {
        for (target, index) in [("from", "fromIdx"), ("to", "toIdx")] {
            for (x, y, free_x, free_y) in [
                ("6cm", "3cm", "12cm", "7cm"),
                ("0cm", "3cm", "0cm", "7cm"),
                ("6cm", "-1cm", "12cm", "-1cm"),
                ("0cm", "-1cm", "0cm", "-1cm"),
            ] {
                let axes = [("x", x), ("y", y), ("width", "6cm"), ("height", "4cm")];
                let link = [(target, "1"), (index, "3")];
                let expected = if target == "from" {
                    ["6cm", "3cm", free_x, free_y]
                } else {
                    [free_x, free_y, "6cm", "3cm"]
                };
                let props = Props::from_wire(link.into_iter().chain(axes));
                let added = file
                    .add(
                        FIRST,
                        NewNode::wire("connector")
                            .with_props(props.clone())
                            .unwrap(),
                    )
                    .unwrap()
                    .file;
                assert_eq!(points(&added), expected, "{target} {x} {y}");
                assert_eq!(points(&replay(&added)), points(&added));
                let line = file
                    .add(
                        FIRST,
                        NewNode::wire("line")
                            .with_props(Props::from_wire(axes))
                            .unwrap(),
                    )
                    .unwrap()
                    .file;
                let before = line.set(PATH, Props::from_wire(link)).unwrap();
                assert_eq!(points(&before), expected);
                let mut batch = BatchItem::new("set");
                batch.path = Some(PATH.into());
                batch.props = Some(Props::from_wire(axes.into_iter().chain(link)));
                let changed = line.batch([batch], BatchMode::Atomic).unwrap();
                assert_eq!(points(changed.file()), expected);
                assert_eq!(
                    changed.file().set(PATH, props).unwrap().to_bytes().unwrap(),
                    changed.file().to_bytes().unwrap()
                );
            }
        }
    }
}

#[test]
fn detach_preserves_the_route_and_removes_the_site() {
    for file in presentations(&deck()) {
        for (target, idx, attr) in [("from", "fromIdx", "start"), ("to", "toIdx", "end")] {
            let props = Props::from_wire([
                (target, "1"),
                (idx, "3"),
                ("shape", "elbow"),
                ("x", "6cm"),
                ("y", "3cm"),
                ("width", "6cm"),
                ("height", "4cm"),
            ]);
            let added = file
                .add(FIRST, NewNode::wire("connector").with_props(props).unwrap())
                .unwrap()
                .file;
            for clear in ["none", ""] {
                let edit = added
                    .edit(|tx| tx.set(PATH, Props::from_wire([(target, clear)])))
                    .unwrap();
                let detached = edit.file();
                let raw = xml(detached);
                assert!(
                    !raw.contains(&format!("{attr}-shape="))
                        && !raw.contains(&format!("{attr}-glue-point="))
                );
                assert_eq!(points(detached), points(&added));
                assert_eq!(
                    detached
                        .apply(super::set(target, clear))
                        .unwrap()
                        .file()
                        .to_bytes()
                        .unwrap(),
                    detached.to_bytes().unwrap()
                );
                assert_eq!(
                    edit.patch()
                        .inverse()
                        .apply(detached)
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    added.to_bytes().unwrap()
                );
                assert!(detached.remove("/slide[1]/shape[1]").is_ok());
                let batch = added
                    .batch(
                        [super::set(target, clear), super::set(target, "1")],
                        BatchMode::Atomic,
                    )
                    .unwrap();
                assert!(xml(batch.file()).contains(&format!("{attr}-shape=")));
            }
        }
    }
}

#[test]
fn an_existing_single_attachment_follows_new_bounds_and_replays_the_same_diagonal() {
    for (side, key) in [("start", "from"), ("end", "to")] {
        let data=deck().replace("d:name=\"A\"",r#"d:name="A" xml:id="box""#).replace("</d:page>",&format!(r#"<d:connector d:type="line" d:{side}-shape="box" d:{side}-glue-point="1" svg:x1="6cm" svg:y1="3cm" svg:x2="12cm" svg:y2="7cm"/></d:page>"#));
        for file in presentations(&data) {
            if side == "start" {
                assert_eq!(points(&file), points(&replay(&file)));
            }
            let args = Props::from_wire([
                ("y", "3cm"),
                ("width", "5cm"),
                ("x", "1cm"),
                ("height", "4cm"),
            ]);
            let changed = file.set(PATH, args).unwrap();
            let expected = if key == "from" {
                ["6cm", "3cm", "1cm", "7cm"]
            } else {
                ["1cm", "7cm", "6cm", "3cm"]
            };
            assert_eq!(points(&changed), expected);
            assert_eq!(points(&replay(&changed)), expected);
        }
    }
}

#[test]
fn clearing_an_end_and_setting_its_index_is_a_named_conflict() {
    use litchi_ops::{
        Code,
        batch::{Options, Unsupported},
    };
    for file in presentations(&deck()) {
        let line = file.add(FIRST, NewNode::wire("line")).unwrap().file;
        for (target, site) in [("from", "startIDX"), ("to", "ToIdx")] {
            for keys in [
                [(target, "none"), (site, "1")],
                [(site, "1"), (target, "none")],
            ] {
                let mut cmd = super::set("color", "#112233");
                for (key, value) in keys {
                    cmd.props
                        .as_mut()
                        .unwrap()
                        .push(litchi_ops::Key::wire(key), value);
                }
                let error = line.apply(&cmd).unwrap_err();
                assert_eq!(error.code(), Code::UnsupportedProperty);
                assert_eq!(error.property_wire(), Some(site));
                let result = line
                    .apply_with(&cmd, &Options::new().unsupported(Unsupported::Warn))
                    .unwrap();
                super::check(result.file(), PATH, "color", "#112233");
                assert_eq!(result.value().warnings[0].property_wire(), Some(site));
            }
        }
    }
}

#[test]
fn dump_names_each_omitted_decoration_or_route_once_on_an_unstyled_slide() {
    let styles = r#"<style:style style:name="S" style:family="graphic"><style:graphic-properties d:stroke="dash" d:marker-end="Arrow"/></style:style>"#;
    let line = r#"<d:connector d:style-name="S" d:type="lines" d:line-skew="1cm" svg:x1="5cm" svg:y1="1cm" svg:x2="1cm" svg:y2="5cm"/>"#;
    let source = deck()
        .replace(" d:style-name=\"dp\"", "")
        .replace(
            "</office:automatic-styles>",
            &format!("{styles}</office:automatic-styles>"),
        )
        .replace("</d:page>", &format!("{line}{line}</d:page>"));
    for file in presentations(&source) {
        let dump = file.dump().unwrap();
        for loss in ["dash", "arrowhead", "direction", "type=lines", "line-skew"] {
            assert_eq!(
                dump.warnings()
                    .iter()
                    .filter(|e| e.message().contains(loss))
                    .count(),
                1,
                "{loss}"
            );
        }
    }
}

#[test]
fn replay_uses_the_moved_glue_point_and_keeps_the_free_end() {
    for file in presentations(&deck()) {
        for (target, site) in [("from", "fromIdx"), ("to", "toIdx")] {
            let args = Props::from_wire([
                (target, "1"),
                (site, "3"),
                ("x", "6cm"),
                ("y", "3cm"),
                ("width", "6cm"),
                ("height", "4cm"),
            ]);
            let line = file
                .add(FIRST, NewNode::wire("connector").with_props(args).unwrap())
                .unwrap()
                .file;
            let moved = line
                .set(
                    "/slide[1]/shape[1]",
                    Props::from_wire([("x", "14cm"), ("y", "9cm")]),
                )
                .unwrap();
            assert_eq!(points(&moved), points(&line));
            let expected = if target == "from" {
                ["18cm", "10cm", "12cm", "7cm"]
            } else {
                ["12cm", "7cm", "18cm", "10cm"]
            };
            assert_eq!(points(&replay(&moved)), expected);
        }
    }
}

#[test]
fn replay_updates_each_still_attached_end_independently() {
    let source = deck().replace("</d:page>", r#"<d:rect d:name="B" svg:x="12cm" svg:y="6cm" svg:width="4cm" svg:height="2cm"/></d:page>"#);
    for file in presentations(&source) {
        let args = Props::from_wire([("from", "1"), ("fromIdx", "3"), ("to", "2"), ("toIdx", "1")]);
        let line = file
            .add(FIRST, NewNode::wire("connector").with_props(args).unwrap())
            .unwrap()
            .file;
        let moved = line
            .set(
                "/slide[1]/shape[1]",
                Props::from_wire([("x", "14cm"), ("y", "9cm")]),
            )
            .unwrap()
            .set(
                "/slide[1]/shape[2]",
                Props::from_wire([("x", "1cm"), ("y", "0cm")]),
            )
            .unwrap();
        for (detach, expected) in [
            (None, ["18cm", "10cm", "1cm", "1cm"]),
            (Some("from"), ["6cm", "3cm", "1cm", "1cm"]),
            (Some("to"), ["18cm", "10cm", "12cm", "7cm"]),
        ] {
            let result = match detach {
                Some(end) => replay(&moved.set(PATH, Props::from_wire([(end, "none")])).unwrap()),
                None => replay(&moved),
            };
            let raw = xml(&result);
            let scene = litchi_odp::scene::Scene::parse(&raw).unwrap();
            assert_eq!(
                scene
                    .connector_points(&raw, &scene.pages()[0].objects()[2])
                    .unwrap(),
                expected
            );
        }
    }
}

#[test]
fn dump_warns_for_shadow_and_stroke_opacity_unless_overridden() {
    let graphic = r#"<style:style style:name="Base" style:family="graphic"><style:graphic-properties d:shadow="visible" svg:stroke-opacity="35%"/></style:style>"#;
    for (overrides, shadow, opacity) in [
        ("", 1, 1),
        (r#"d:shadow="hidden" svg:stroke-opacity="100%""#, 0, 0),
        (r#"svg:stroke-opacity="1""#, 1, 0),
        (r#"d:shadow="hidden" svg:stroke-opacity="0.5""#, 0, 1),
    ] {
        let style = format!(
            r#"{graphic}<style:style style:name="S" style:family="graphic" style:parent-style-name="Base"><style:graphic-properties {overrides}/></style:style>"#
        );
        let line =
            r#"<d:line d:style-name="S" svg:x1="1cm" svg:y1="2cm" svg:x2="4cm" svg:y2="4cm"/>"#;
        let source = deck()
            .replace(" d:style-name=\"dp\"", "")
            .replace(
                "</office:automatic-styles>",
                &format!("{style}</office:automatic-styles>"),
            )
            .replace("</d:page>", &format!("{line}{line}</d:page>"));
        for file in presentations(&source) {
            let dump = file.dump().unwrap();
            for (name, count) in [("shadow", shadow), ("stroke opacity", opacity)] {
                assert_eq!(
                    dump.warnings()
                        .iter()
                        .filter(|e| e.message().contains(name))
                        .count(),
                    count,
                    "{overrides} {name}"
                );
            }
        }
    }
}

fn automatic_line(side: &str, [x, y, u, v]: [&str; 4]) -> String {
    let line = format!(
        r#"<d:connector d:type="line" d:{side}-shape="a" svg:x1="{x}" svg:y1="{y}" svg:x2="{u}" svg:y2="{v}"/>"#
    );
    deck()
        .replace("d:name=\"A\"", r#"d:name="A" xml:id="a""#)
        .replace("</d:page>", &format!("{line}</d:page>"))
}

#[test]
fn moving_or_resizing_one_automatic_target_keeps_the_free_corner() {
    let moved = [("x", "14cm"), ("y", "9cm")];
    let resized = [("width", "20cm"), ("height", "8cm")];
    for (edit, [fx, fy], [x, y]) in [
        (moved, ["12cm", "7cm"], ["14cm", "10cm"]),
        (moved, ["20cm", "7cm"], ["18cm", "10cm"]),
        (moved, ["16cm", "5cm"], ["16cm", "9cm"]),
        (moved, ["16cm", "14cm"], ["16cm", "11cm"]),
        (resized, ["12cm", "7cm"], ["12cm", "10cm"]),
        (resized, ["0cm", "6cm"], ["2cm", "6cm"]),
        (resized, ["24cm", "6cm"], ["22cm", "6cm"]),
        (resized, ["12cm", "0cm"], ["12cm", "2cm"]),
        (resized, ["12cm", "14cm"], ["12cm", "10cm"]),
    ] {
        for side in ["start", "end"] {
            let directed = |a, b| {
                if side == "start" {
                    [a, b, fx, fy]
                } else {
                    [fx, fy, a, b]
                }
            };
            let stored = directed("6cm", "3cm");
            for file in presentations(&automatic_line(side, stored)) {
                assert_eq!(points(&replay(&file)), stored);
                let changed = file
                    .set("/slide[1]/shape[1]", Props::from_wire(edit))
                    .unwrap();
                assert_eq!(points(&changed), stored);
                let rebuilt = replay(&changed);
                assert_eq!(points(&rebuilt), directed(x, y));
                assert!(!xml(&rebuilt).contains("-glue-point="));
                assert_eq!(
                    changed.dump().unwrap().items(),
                    rebuilt.dump().unwrap().items()
                );
            }
        }
    }
}

#[test]
fn an_automatic_site_within_length_tolerance_keeps_the_original_box() {
    // The free end is nearer the left side. The stored right site is exact,
    // then rounded by 500 EMU, then just outside the tolerance.
    for (stored, expected) in [
        ("6cm", ["6cm", "3cm"]),
        ("6.001388cm", ["6.001388cm", "3cm"]),
        ("6.001391cm", ["2cm", "3cm"]),
    ] {
        for file in presentations(&automatic_line("start", [stored, "3cm", "1cm", "1cm"])) {
            assert_eq!(
                points(&replay(&file)),
                [expected[0], expected[1], "1cm", "1cm"]
            );
        }
    }
}
