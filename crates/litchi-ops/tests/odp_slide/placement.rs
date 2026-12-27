//! Rotation and mirroring of ODP shapes and pictures.
use super::{FIRST, FLAT, check, presentations, xml};
use litchi_ops::{
    BatchItem, BatchMode, Code, File, Key, NewNode, Props,
    batch::{Options, Unsupported},
    props,
};

const SHAPE: &str = "/slide[1]/shape[1]";
const PICTURE: &str = "/slide[1]/picture[1]";

/// What Impress writes for an arrow of 4 by 2 cm at 1 cm, turned by 30
/// degrees, the same arrow mirrored first, and mirrored without a turn.
const TURNED: &str = r#"<d:custom-shape svg:width="3.999cm" svg:height="1.999cm" d:transform="rotate (-0.523598775598299) translate (1.768cm 0.134cm)"><text:p>A</text:p><d:enhanced-geometry d:mirror-horizontal="false" d:mirror-vertical="false" d:type="ooxml-rightArrow"/></d:custom-shape>"#;
const MIRRORED: &str = r#"<d:custom-shape svg:width="3.999cm" svg:height="1.999cm" d:transform="rotate (0.523598775598299) translate (0.768cm 2.134cm)"><text:p>A</text:p><d:enhanced-geometry d:mirror-horizontal="true" d:mirror-vertical="false" d:type="ooxml-rightArrow"/></d:custom-shape>"#;

fn with(shape: &str) -> String {
    FLAT.replacen(
        r#"<d:frame p:class="title">"#,
        &format!(r#"{shape}<d:frame p:class="title">"#),
        1,
    )
}

fn has(file: &File, path: &str, key: &str) -> bool {
    let node = file.get(path).unwrap();
    node.view().format().unwrap().any(|p| p.key() == key)
}

fn set(path: &str, props: &[(&str, &str)]) -> BatchItem<'static> {
    let mut cmd = BatchItem::new("set");
    cmd.path = Some(path.to_owned().into());
    cmd.props = Some(Props::from_wire(
        props
            .iter()
            .map(|(k, v)| ((*k).to_owned(), (*v).to_owned()))
            .collect::<Vec<_>>(),
    ));
    cmd
}

#[test]
fn impress_transforms_read_as_the_box_before_the_turn() {
    for (source, flipped) in [(TURNED, false), (MIRRORED, true)] {
        for file in presentations(&with(source)) {
            check(&file, SHAPE, "rotation", "30");
            check(&file, SHAPE, "x", "1cm");
            check(&file, SHAPE, "y", "1cm");
            assert_eq!(has(&file, SHAPE, "flipH"), flipped);
            assert!(!has(&file, SHAPE, "flipV"));
            for order in [["rotation", "x"], ["x", "rotation"]] {
                let same = order.map(|k| (k, if k == "x" { "1cm" } else { "30" }));
                let same = file.apply(set(SHAPE, &same)).unwrap();
                assert_eq!(same.file().to_bytes().unwrap(), file.to_bytes().unwrap());
            }
        }
    }
}

#[test]
fn turned_shapes_move_resize_and_mirror_about_their_own_box() {
    for file in presentations(&with(TURNED)) {
        let edit = file
            .edit(|tx| {
                tx.set(
                    SHAPE,
                    props! {Key::wire("x") => "3cm", Key::wire("width") => "6cm"},
                )?;
                Ok(())
            })
            .unwrap();
        let next = edit.file();
        for (key, value) in [
            ("x", "3cm"),
            ("y", "1cm"),
            ("width", "6cm"),
            ("rotation", "30"),
        ] {
            check(next, SHAPE, key, value);
        }
        let undone = edit.patch().inverse().apply(next).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());

        // One mirror reverses the stored angle, two do not.
        let one = next
            .set(SHAPE, props! {Key::wire("flipH") => true})
            .unwrap();
        check(&one, SHAPE, "rotation", "30");
        assert!(xml(&one).contains("rotate (0.523598"), "{}", xml(&one));
        assert!(xml(&one).contains(r#"d:mirror-horizontal="true""#));
        let two = one.set(SHAPE, props! {Key::wire("flipV") => true}).unwrap();
        check(&two, SHAPE, "rotation", "30");
        check(&two, SHAPE, "x", "3cm");
        assert!(xml(&two).contains("rotate (-0.523598"), "{}", xml(&two));

        // Without a turn the position is stored as such again.
        let upright = two.set(SHAPE, props! {Key::wire("rotation") => 0}).unwrap();
        check(&upright, SHAPE, "x", "3cm");
        assert!(!xml(&upright).contains("transform"));
        assert!(!has(&upright, SHAPE, "rotation"));
    }
}

/// A box of 8 by 3 cm at 5 and 4 cm that LibreOffice saved after a turn by
/// 135 degrees. The skew is what its arithmetic left over.
#[test]
fn turns_with_the_rounding_noise_of_libreoffice_are_turns() {
    let place = r#"svg:width="8cm" svg:height="3cm" d:transform="skewX (6.37524820311468E-017) rotate (-2.35619449019235) translate (12.889cm 3.732cm)""#;
    let shape = format!(
        r#"<d:custom-shape {place}><text:p>A</text:p><d:enhanced-geometry d:type="rectangle"/></d:custom-shape>"#
    );
    let text = format!("<d:frame {place}><d:text-box><text:p>A</text:p></d:text-box></d:frame>");
    let picture = format!(r#"<d:frame {place}><d:image xlink:href="Pictures/a.png"/></d:frame>"#);
    for (source, path, mirrors) in [
        (shape, SHAPE, true),
        (text, SHAPE, false),
        (picture, PICTURE, true),
    ] {
        for file in presentations(&with(&source)) {
            let expect = |file: &File, changed: &[(&str, &str)]| {
                for (key, value) in [
                    ("x", "5cm"),
                    ("y", "4cm"),
                    ("width", "8cm"),
                    ("height", "3cm"),
                    ("rotation", "135"),
                ] {
                    let new = changed.iter().find(|(k, _)| *k == key);
                    check(file, path, key, new.map_or(value, |(_, v)| v));
                }
            };
            expect(&file, &[]);
            for change in [("x", "6cm"), ("width", "10cm"), ("rotation", "10")] {
                let next = file.apply(set(path, &[change])).unwrap();
                expect(next.file(), &[change]);
            }
            // The corner of a box moved by 1 cm moves by as much.
            let next = file.apply(set(path, &[("x", "6cm")])).unwrap();
            let raw = xml(next.file());
            assert!(raw.contains("translate (13.889"), "{raw}");
            if mirrors {
                let next = file.apply(set(path, &[("flipH", "true")])).unwrap();
                expect(next.file(), &[]);
                check(next.file(), path, "flipH", "true");
            }
            if path == SHAPE {
                let dump = file.dump().unwrap();
                let turned = |item: &BatchItem<'_>| {
                    let props = item.props.iter().flat_map(|p| p.iter());
                    props.into_iter().any(|(k, _)| k.as_str() == "rotation")
                };
                assert!(dump.items().iter().any(turned));
            }
        }
    }
}

#[test]
fn a_skew_stays_as_it_is() {
    let skewed = TURNED.replace("rotate (", "skewX (0.2) rotate (");
    let bare = r#"<d:custom-shape svg:x="1cm" svg:y="1cm" svg:width="4cm" svg:height="2cm"/>"#;
    let unsized_shape = r#"<d:custom-shape><d:enhanced-geometry/></d:custom-shape>"#;
    for (source, key, value, reason) in [
        (skewed.as_str(), "rotation", "10", "skewed"),
        (skewed.as_str(), "flipH", "true", "skewed"),
        (unsized_shape, "rotation", "10", "no width"),
        (bare, "flipV", "true", "with a geometry"),
    ] {
        for file in presentations(&with(source)) {
            assert!(!has(&file, SHAPE, "rotation"));
            let error = file.apply(set(SHAPE, &[(key, value)])).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert!(error.to_string().contains(reason), "{error}");
        }
    }
}

#[test]
fn pictures_store_the_mirror_and_half_turn_impress_reads() {
    for file in presentations(FLAT) {
        let node = NewNode::wire("picture")
            .prop(Key::wire("src"), super::pictures::PNG)
            .prop(Key::wire("x"), "2cm")
            .prop(Key::wire("y"), "3cm")
            .prop(Key::wire("width"), "4cm")
            .prop(Key::wire("height"), "2cm")
            .prop(Key::wire("rotation"), 30)
            .prop(Key::wire("flipV"), true);
        let file = file.add(FIRST, node).unwrap().file;
        for (key, value) in [
            ("x", "2cm"),
            ("y", "3cm"),
            ("rotation", "30"),
            ("flipV", "true"),
        ] {
            check(&file, PICTURE, key, value);
        }
        assert!(xml(&file).contains(r#"mirror="horizontal""#));
        assert!(xml(&file).contains("rotate (2.6179"), "{}", xml(&file));
        let plain = file
            .set(
                PICTURE,
                props! {Key::wire("flipV") => false, Key::wire("rotation") => -90},
            )
            .unwrap();
        check(&plain, PICTURE, "rotation", "270");
        check(&plain, PICTURE, "x", "2cm");
        assert!(!has(&plain, PICTURE, "flipV"));
    }
}

#[test]
fn pictures_report_the_turn_and_mirrors_they_were_given() {
    for file in presentations(FLAT) {
        let node = NewNode::wire("picture")
            .prop(Key::wire("src"), super::pictures::PNG)
            .prop(Key::wire("width"), "4cm")
            .prop(Key::wire("height"), "2cm");
        let file = file.add(FIRST, node).unwrap().file;
        for turn in [0, 30, 90, 180, 210, 300] {
            for (h, v) in [(false, false), (true, false), (false, true), (true, true)] {
                let turn = turn.to_string();
                let mirror = [h, v].map(|m| m.to_string());
                let cmd = set(
                    PICTURE,
                    &[
                        ("rotation", &turn),
                        ("flipH", &mirror[0]),
                        ("flipV", &mirror[1]),
                    ],
                );
                let edit = file.apply(&cmd).unwrap();
                let next = edit.file();
                if turn == "0" {
                    assert!(!has(next, PICTURE, "rotation"));
                } else {
                    check(next, PICTURE, "rotation", &turn);
                }
                assert_eq!([h, v], ["flipH", "flipV"].map(|k| has(next, PICTURE, k)));
                let again = next.apply(&cmd).unwrap();
                assert!(again.file().to_bytes().unwrap() == next.to_bytes().unwrap());
            }
        }
    }
}

#[test]
fn placement_edits_of_one_batch_see_each_other() {
    let edits: [&[(&str, &str)]; 9] = [
        &[("rotation", "45")],
        &[("rotation", "30")],
        &[("x", "5cm")],
        &[("rotation", "0")],
        &[("x", "1cm")],
        &[("flipH", "true"), ("text", "B")],
        &[("rotation", "30"), ("line", "#112233")],
        &[("flipH", "false")],
        &[("height", "4cm"), ("fill", "#445566")],
    ];
    for file in presentations(&with(TURNED)) {
        let items = edits.map(|p| set(SHAPE, p));
        let batch = file.batch(&items, BatchMode::Atomic).unwrap();
        let mut single = file.clone();
        for item in &items {
            single = single.apply(item).unwrap().file().clone();
        }
        for file in [batch.file(), &single] {
            for (key, value) in [
                ("rotation", "30"),
                ("x", "1cm"),
                ("y", "1cm"),
                ("height", "4cm"),
                ("line", "#112233"),
                ("fill", "#445566"),
            ] {
                check(file, SHAPE, key, value);
            }
            assert!(!has(file, SHAPE, "flipH"));
            assert!(xml(file).contains(">B</text:p>"));
        }
    }
}

#[test]
fn a_batch_can_return_to_the_first_position() {
    for file in presentations(&with(TURNED)) {
        for path in [SHAPE, "/slide[1]/shape[2]"] {
            let first = [
                ("x", "1cm"),
                ("y", "2cm"),
                ("width", "3cm"),
                ("height", "4cm"),
            ];
            let file = file.apply(set(path, &first)).unwrap();
            for (key, value) in first {
                let steps = [set(path, &[(key, "9cm")]), set(path, &[(key, value)])];
                let done = file.file().batch(&steps, BatchMode::Atomic).unwrap();
                check(done.file(), path, key, value);
            }
        }
    }
}

#[test]
fn a_mirror_or_turn_odf_cannot_hold_is_skipped_by_name() {
    let skewed = TURNED.replace("rotate (-0.523598775598299)", "skewX (0.2)");
    let frame = "/slide[1]/shape[2]";
    for (source, path, key, value) in [
        (TURNED, frame, "FlipV", "true"),
        (skewed.as_str(), SHAPE, "Rotation", "15"),
    ] {
        for file in presentations(&with(source)) {
            let cmd = set(path, &[(key, value), ("name", "Kept")]);
            let error = file.apply(&cmd).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some(key));
            let warn = Options::new().unsupported(Unsupported::Warn);
            let edit = file.apply_with(&cmd, &warn).unwrap();
            assert_eq!(edit.value().warnings[0].property_wire(), Some(key));
            check(edit.file(), path, "name", "Kept");
        }
    }
    let file = &presentations(FLAT)[0];
    let node = || {
        NewNode::wire("shape")
            .prop(Key::wire("width"), "4cm")
            .prop(Key::wire("height"), "2cm")
    };
    let error = file
        .add(FIRST, node().prop(Key::wire("FlipH"), true))
        .err()
        .unwrap();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("FlipH"));
    assert!(
        file.add(FIRST, node().prop(Key::wire("flipH"), false))
            .is_ok()
    );
}

#[test]
fn turned_boxes_replay() {
    let mut deck = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for i in 0..6 {
        let shape = NewNode::wire("shape")
            .prop(Key::wire("x"), format!("{i}cm"))
            .prop(Key::wire("y"), "3.5cm")
            .prop(Key::wire("width"), "6cm")
            .prop(Key::wire("height"), "72pt")
            .prop(Key::wire("rotation"), 61 * i);
        deck = deck.add(FIRST, shape).unwrap().file;
    }
    let dump = deck.dump().unwrap();
    let replay = litchi_ops::create(litchi_core::FileFormat::Odp)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    for i in 1..6 {
        let path = format!("/slide[1]/shape[{}]", i + 1);
        check(replay.file(), &path, "x", &format!("{i}cm"));
        check(replay.file(), &path, "rotation", &(61 * i).to_string());
    }
    assert_eq!(replay.file().dump().unwrap().items(), dump.items());
}

#[test]
fn moving_a_shape_resynchronizes_explicit_stacking_order() {
    use litchi_ops::Placement;
    let frames = (0..3)
        .map(|i| format!(r#"<d:rect d:name="Box{i}" d:z-index="{i}"/>"#))
        .collect::<String>();
    let src = FLAT.replace("<d:g><d:rect><text:p>Body</text:p></d:rect></d:g>", &frames);
    for file in presentations(&src) {
        let path = "/slide[1]/shape[2]";
        for (placement, ordinal) in [
            (Placement::Start, 1),
            (Placement::End, 4),
            // The unindexed title follows all three indexed boxes in Impress.
            (Placement::before("/slide[1]/shape[4]").unwrap(), 2),
            (Placement::after("/slide[1]/shape[4]").unwrap(), 3),
        ] {
            let moved = file.move_to(path, placement).unwrap();
            check(
                &moved,
                &format!("/slide[1]/shape[{ordinal}]"),
                "name",
                "Box0",
            );
            for i in 1..=4 {
                check(
                    &moved,
                    &format!("/slide[1]/shape[{i}]"),
                    "zorder",
                    &(i - 1).to_string(),
                );
            }
        }
    }
}

#[test]
fn groups_replay_in_drawing_order_and_ungroup_without_rewriting_members() {
    use litchi_ops::Placement;
    let mut deck = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for i in 1..=6 {
        deck = deck
            .add(
                FIRST,
                NewNode::wire("shape")
                    .prop(Key::wire("name"), format!("B{i}"))
                    .prop(Key::wire("line"), "#ab1122:2pt:dash")
                    .prop(Key::wire("width"), "3cm")
                    .prop(Key::wire("height"), "2cm"),
            )
            .unwrap()
            .file;
    }
    let group = |name: &'static str, members: &'static str| {
        NewNode::wire("group")
            .prop(Key::wire("name"), name)
            .prop(Key::wire("shapes"), members)
    };
    let first = deck
        .add(
            FIRST,
            group("Pair", "/slide[1]/shape[3],/slide[1]/shape[1]"),
        )
        .unwrap()
        .file;
    let second = first
        .add(
            FIRST,
            NewNode::wire("group")
                .prop(Key::wire("name"), "Second")
                .prop(Key::wire("shapes"), vec!["3", "4"]),
        )
        .unwrap()
        .file;
    let dump = second.dump().unwrap();
    let replay = litchi_ops::create(litchi_core::FileFormat::Odp)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let path = "/slide[1]/group[1]";
    for file in [&second, replay.file()] {
        check(file, path, "name", "Pair");
        check(file, "/slide[1]/group[1]/shape[2]", "name", "B3");
        check(file, "/slide[1]/group[2]/shape[1]", "lineDash", "dash");
        let moved = file.move_to(path, Placement::End).unwrap();
        check(&moved, "/slide[1]/group[2]", "name", "Pair");
        let loose = file
            .set(path, Props::from_wire([("ungroup", "true")]))
            .unwrap();
        check(&loose, "/slide[1]/shape[3]", "name", "B3");
        check(&loose, path, "name", "Second");
    }
}

#[test]
fn ungroup_promotes_at_the_explicit_group_position() {
    let input = FLAT.replace("<d:g>", r#"<d:g d:z-index="5">"#);
    for file in presentations(&input) {
        let path = "/slide[1]/group[1]";
        let loose = file
            .set(path, Props::from_wire([("UnGroup", "true")]))
            .unwrap();
        assert!(!xml(&loose).contains("z-index="));
        assert_eq!(
            loose
                .get("/slide[1]/shape[2]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("Body")
        );
        let dump = file.dump().unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("other unsupported content"))
        );
    }
}

#[test]
fn grouping_relocates_producer_markup_without_rewriting_it() {
    let members =
        r#"<d:rect d:name = 'First' /><d:rect d:name="Last" ><text:p>old</text:p></d:rect>"#;
    let source = FLAT.replace("<d:g><d:rect><text:p>Body</text:p></d:rect></d:g>", members);
    for file in presentations(&source) {
        let group = file
            .add(
                FIRST,
                NewNode::wire("group").prop(Key::wire("shapes"), "2,3"),
            )
            .unwrap()
            .file;
        assert!(xml(&group).contains(members));
        let loose = group
            .set(
                "/slide[1]/group[1]",
                Props::from_wire([("ungroup", "true")]),
            )
            .unwrap();
        assert_eq!(xml(&loose), xml(&file));
    }
}

#[test]
fn numeric_stacking_equality_preserves_spelling_and_observes_staged_changes() {
    for z in ["003", "+3", " 3 "] {
        let input = FLAT.replace("<p:notes>", &format!(r#"<d:line d:z-index="{z}" svg:x1="1cm" svg:y1="1cm" svg:x2="4cm" svg:y2="2cm"/><d:rect d:z-index="{z}"/><p:notes>"#));
        for file in presentations(&input) {
            for path in ["/slide[1]/connector[1]", "/slide[1]/shape[2]"] {
                let same = file.set(path, Props::from_wire([("zorder", "3")])).unwrap();
                assert_eq!(xml(&file), xml(&same), "{path} {z}");
                let commands = ["8", "3"].map(|n| {
                    let mut cmd = BatchItem::new("set");
                    cmd.path = Some(path.into());
                    cmd.props = Some(Props::from_wire([("zorder", n), ("name", "New")]));
                    cmd
                });
                let back = file.batch(commands, BatchMode::Atomic).unwrap();
                check(back.file(), path, "zorder", "3");
            }
        }
    }
}

#[test]
fn grouping_a_wrapped_link_names_the_unsafe_key() {
    for position in [0, 1] {
        let linked = r#"<d:a xlink:type="simple" xlink:href="https://example.net/"><d:rect d:name="Linked"/></d:a>"#;
        let plain = r#"<d:rect d:name="Plain"/>"#;
        let mut members = [linked, plain];
        members.swap(0, position);
        let input = FLAT.replace("<p:notes>", &format!("{}<p:notes>", members.concat()));
        for file in presentations(&input) {
            let original = file.to_bytes().unwrap();
            let err = file
                .add(
                    FIRST,
                    NewNode::wire("group").prop(Key::wire("sHaPes"), "3,4"),
                )
                .unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some("sHaPes"));
            assert_eq!(file.to_bytes().unwrap(), original);
            check(
                &file,
                &format!("/slide[1]/shape[{}]", position + 2),
                "link",
                "https://example.net/",
            );
        }
    }
}

#[test]
fn group_refuses_animated_members_before_editing() {
    for markup in [
        r#"<d:rect d:id="a"/><d:rect/><p:animations><p:show-shape d:shape-id="a"/></p:animations>"#,
        r#"<d:rect xml:id="a"/><d:rect/><m:set m:targetElement="&#97;"/>"#,
    ] {
        for f in presentations(&FLAT.replace("<p:notes>", &format!("{markup}<p:notes>"))) {
            let err = f
                .add(
                    FIRST,
                    NewNode::wire("group").prop(Key::wire("sHaPes"), "3,4"),
                )
                .unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some("sHaPes"));
        }
    }
}

#[test]
fn ungroup_checks_every_direct_child_and_enclosing_link() {
    for extra in [
        "<svg:title>Important</svg:title>",
        "<svg:desc>Keep this</svg:desc>",
        "<d:glue-point d:id=\"9\"/>",
        "<office:event-listeners/>",
        "<p:animations/>",
        "<text:p>caption</text:p>",
        "wrapped",
    ] {
        let group = if extra == "wrapped" {
            r#"<d:a xlink:type="simple" xlink:href="https://example.org"><d:g><d:rect/><d:rect/></d:g></d:a>"#.into()
        } else {
            format!("<d:g><d:rect/>{extra}<d:rect/></d:g>")
        };
        let input = FLAT.replace("<p:notes>", &format!("{group}<p:notes>"));
        for file in presentations(&input) {
            let err = file
                .set(
                    "/slide[1]/group[2]",
                    Props::from_wire([("UnGroup", "true")]),
                )
                .unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty, "{extra}");
            assert_eq!(err.property_wire(), Some("UnGroup"));
        }
    }
}

#[test]
fn moving_in_a_shuffled_stack_uses_the_visible_positions_and_anchor_identities() {
    use litchi_ops::Placement;
    let frames = [2, 0, 1]
        .iter()
        .enumerate()
        .map(|(i, z)| format!(r#"<d:rect d:name="Box{i}" d:z-index="{z}"/>"#))
        .collect::<String>();
    let source = FLAT.replace(
        "<d:page d:name=\"Two\" d:style-name=\"dp\" d:master-page-name=\"Default\"/>",
        &format!("<d:page d:name=\"Two\">{frames}</d:page>"),
    );
    for file in presentations(&source) {
        for (who, placement, order) in [
            (1, Placement::Start, [0, 1, 2]),
            (2, Placement::End, [2, 0, 1]),
            (
                3,
                Placement::before("/slide[2]/shape[2]").unwrap(),
                [2, 1, 0],
            ),
            (
                2,
                Placement::after("/slide[2]/shape[3]").unwrap(),
                [2, 1, 0],
            ),
        ] {
            let path = format!("/slide[2]/shape[{who}]");
            let moved = file.move_to(path.as_str(), placement).unwrap();
            for (pos, id) in order.into_iter().enumerate() {
                let path = format!("/slide[2]/shape[{}]", pos + 1);
                check(&moved, &path, "name", &format!("Box{id}"));
                check(&moved, &path, "zorder", &pos.to_string());
            }
        }
    }
}

#[path = "placement/stack.rs"]
mod stack;
