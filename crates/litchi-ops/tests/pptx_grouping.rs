//! Grouping drawings of a slide, and putting the members of a group back.
#![cfg(feature = "pptx")]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, OpenOptions, Props, SourceMode,
};

const SHAPES: &[u8] = include_bytes!("../../../test-data/ooxml/pptx/shapes.pptx");
const SCALED: &[u8] =
    include_bytes!("../../../test-data/libreoffice-core/oox/qa/unit/data/tdf131082.pptx");

fn owners(bytes: &[u8]) -> [File; 2] {
    [SourceMode::Auto, SourceMode::Eager].map(|mode| {
        litchi_ops::open_bytes_with(bytes.to_vec(), &OpenOptions::new().source_mode(mode)).unwrap()
    })
}

fn node(kind: &'static str, props: &[(&'static str, &'static str)]) -> NewNode<'static> {
    props
        .iter()
        .fold(NewNode::wire(kind), |node, &(key, value)| {
            node.prop(Key::wire(key), value)
        })
}

fn props(props: &[(&'static str, &'static str)]) -> Props<'static> {
    props.iter().fold(Props::new(), |all, &(key, value)| {
        all.with(Key::wire(key), value)
    })
}

/// The values of `keys` at `path`, joined by blanks; `-` for a missing one.
fn read(file: &File, path: &str, keys: &str) -> String {
    let node = file.get(path).unwrap();
    let values: Vec<_> = node
        .view()
        .format()
        .unwrap()
        .map(|prop| (prop.key().to_owned(), prop.value().to_string()))
        .collect();
    keys.split(' ')
        .map(|key| {
            values
                .iter()
                .find(|(name, _)| name == key)
                .map_or("-", |(_, value)| value)
        })
        .collect::<Vec<_>>()
        .join(" ")
}

/// A deck with five rectangles, `A` to `E`, from the back to the front.
fn deck() -> Vec<u8> {
    let mut file = litchi_ops::create(FileFormat::Pptx).unwrap();
    file = file
        .add("/", node("slide", &[("layout", "Blank")]))
        .unwrap()
        .file;
    for (name, x) in [
        ("A", "1in"),
        ("B", "2in"),
        ("C", "3in"),
        ("D", "4in"),
        ("E", "5in"),
    ] {
        file = file
            .add(
                "/slide[1]",
                node(
                    "shape",
                    &[
                        ("name", name),
                        ("x", x),
                        ("y", "1in"),
                        ("width", "2in"),
                        ("height", "1in"),
                    ],
                ),
            )
            .unwrap()
            .file;
    }
    file.to_bytes().unwrap()
}

fn code(file: &File, props: &[(&'static str, &'static str)]) -> (Code, Option<String>) {
    let error = file.add("/slide[1]", node("group", props)).unwrap_err();
    (error.code(), error.property_wire().map(str::to_owned))
}

#[test]
fn a_group_takes_the_place_of_its_topmost_member_and_moves_nothing() {
    let bytes = deck();
    for file in owners(&bytes) {
        let added = file
            .add(
                "/slide[1]",
                node(
                    "group",
                    &[("shapes", "/slide[1]/shape[4], 1"), ("name", "Pair")],
                ),
            )
            .unwrap();
        assert_eq!(added.path.to_string(), "/slide[1]/group[1]");
        let file = &added.file;
        assert_eq!(
            read(
                file,
                "/slide[1]/group[1]",
                "name x y width height zorder rotation"
            ),
            "Pair 2.54cm 2.54cm 12.7cm 2.54cm 3 -"
        );
        // The members keep their order, place and identity.
        assert_eq!(
            read(file, "/slide[1]/group[1]/shape[1]", "name x id zorder"),
            "A 2.54cm 2 1"
        );
        assert_eq!(
            read(file, "/slide[1]/group[1]/shape[2]", "name x id zorder"),
            "D 10.16cm 5 2"
        );
        assert_eq!(read(file, "/slide[1]/shape[3]", "name zorder"), "E 4");
        // Back to two neighbours of the others, at the place of the group.
        let file = file
            .set("/slide[1]/group[1]", props(&[("ungroup", "true")]))
            .unwrap();
        let names: Vec<_> = (1..=5)
            .map(|n| read(&file, &format!("/slide[1]/shape[{n}]"), "name x"))
            .collect();
        assert_eq!(
            names,
            ["B 5.08cm", "C 7.62cm", "A 2.54cm", "D 10.16cm", "E 12.7cm"]
        );
    }
}

#[test]
fn neighbours_come_back_exactly_as_they_were() {
    let bytes = deck();
    for file in owners(&bytes) {
        let group = file
            .add("/slide[1]", node("group", &[("shapes", "2,3,4")]))
            .unwrap()
            .file;
        let back = group
            .set("/slide[1]/group[1]", props(&[("ungroup", "true")]))
            .unwrap();
        assert_eq!(back.to_bytes().unwrap(), bytes);
        let same = group
            .set("/slide[1]/group[1]", props(&[("ungroup", "false")]))
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), group.to_bytes().unwrap());
    }
}

#[test]
fn a_new_group_takes_the_properties_that_set_knows() {
    let bytes = deck();
    for file in owners(&bytes) {
        let added = file
            .add(
                "/slide[1]",
                node(
                    "group",
                    &[
                        ("shapes", "1,2"),
                        ("name", "Pair"),
                        ("alt", "Two boxes"),
                        ("x", "3in"),
                        ("rotation", "90"),
                        ("flipH", "true"),
                        ("link", "https://example.com/"),
                        ("tooltip", "Open"),
                        ("zorder", "front"),
                    ],
                ),
            )
            .unwrap();
        assert_eq!(
            read(
                &added.file,
                &added.path.to_string(),
                "name alt x width rotation flipH link zorder"
            ),
            "Pair Two boxes 7.62cm 7.62cm 90 true https://example.com/ 4"
        );
        // A group of groups, inside a group.
        let file = added.file;
        let nested = file
            .add(
                "/slide[1]/group[1]",
                node("group", &[("shapes", "1,2"), ("name", "Inner")]),
            )
            .unwrap();
        assert_eq!(nested.path.to_string(), "/slide[1]/group[1]/group[1]");
        assert_eq!(
            read(&nested.file, "/slide[1]/group[1]/group[1]/shape[2]", "name"),
            "B"
        );
    }
}

#[test]
fn members_that_cannot_be_grouped_are_refused() {
    let bytes = deck();
    for file in owners(&bytes) {
        let shapes = Some("shapes".to_owned());
        for value in ["1", "1,1", "1,6", "0,1", "1,/slide[1]", ""] {
            assert_eq!(
                code(&file, &[("shapes", value)]),
                (Code::InvalidValue, shapes.clone()),
                "{value}"
            );
        }
        assert_eq!(code(&file, &[("name", "A")]).0, Code::InvalidValue);
        assert_eq!(
            code(&file, &[("shapes", "1,/slide[1]/shape[9]")]),
            (Code::PathNotFound, shapes.clone())
        );
        for key in ["ungroup", "color", "id"] {
            assert_eq!(
                code(&file, &[("shapes", "1,2"), (key, "1")]),
                (Code::UnsupportedProperty, Some(key.to_owned()))
            );
        }
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
    // A table and a placeholder.
    for file in owners(SHAPES) {
        let error = file
            .add(
                "/slide[1]",
                node("group", &[("shapes", "/slide[1]/table[1],1")]),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.to_string().contains("table"), "{error}");
    }
    let titled = litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .add("/", node("slide", &[("title", "T")]))
        .unwrap()
        .file
        .add(
            "/slide[1]",
            node(
                "shape",
                &[("text", "S"), ("width", "1in"), ("height", "1in")],
            ),
        )
        .unwrap()
        .file;
    let error = titled
        .add(
            "/slide[1]",
            node("group", &[("shapes", "1,/slide[1]/placeholder[1]")]),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert!(error.to_string().contains("placeholder"), "{error}");
}

#[test]
fn members_keep_their_animations_and_connectors() {
    let file = litchi_ops::open_bytes(deck()).unwrap();
    let mut file = file
        .add(
            "/slide[1]/shape[1]",
            node("animation", &[("effect", "fade"), ("trigger", "onClick")]),
        )
        .unwrap()
        .file;
    file = file
        .add(
            "/slide[1]",
            node(
                "connector",
                &[("from", "/slide[1]/shape[1]"), ("to", "/slide[1]/shape[2]")],
            ),
        )
        .unwrap()
        .file;
    let group = file
        .add("/slide[1]", node("group", &[("shapes", "1,2")]))
        .unwrap()
        .file;
    let ends = "startShape endShape";
    assert_eq!(read(&group, "/slide[1]/connector[1]", ends), "2 3");
    let effect = group.get("/slide[1]/group[1]/shape[1]/animation[1]");
    assert!(effect.is_ok(), "{:?}", effect.err());
    let back = group
        .set("/slide[1]/group[1]", props(&[("ungroup", "true")]))
        .unwrap();
    assert_eq!(read(&back, "/slide[1]/connector[1]", ends), "2 3");
    assert!(back.get("/slide[1]/shape[1]/animation[1]").is_ok());
}

#[test]
fn an_ungrouped_shape_looks_as_it_did_in_a_scaled_group() {
    for file in owners(SCALED) {
        let back = file
            .set("/slide[1]/group[1]", props(&[("ungroup", "true")]))
            .unwrap();
        // The nested group and the shapes take the fill of the group.
        let texts: Vec<_> = back
            .query("shape")
            .unwrap()
            .map(|node| {
                read(
                    &back,
                    &node.unwrap().view().path().to_string(),
                    "x y width height rotation fill",
                )
            })
            .collect();
        assert_eq!(texts, SCALED_SHAPES);
    }
}

// The nested group keeps its members, which read in slide coordinates.
const SCALED_SHAPES: [&str; 7] = [
    "7034650emu 1057351emu 723215emu 4130599emu 270 -",
    "3754616emu 3120640emu 1578854emu 517635emu - none",
    "3397194emu 3557798emu 458705emu 456192emu - -",
    "5956048emu 3421550emu 3214290emu 461665emu - #90C74B",
    "884354emu 6704023emu 2892783emu 30.25pt - -",
    "4259789emu 6704023emu 4339173emu 30.25pt - -",
    "9081627emu 6704023emu 2892783emu 30.25pt - -",
];

#[test]
fn ungroup_stands_alone() {
    let file = litchi_ops::open_bytes(deck())
        .unwrap()
        .add("/slide[1]", node("group", &[("shapes", "1,2")]))
        .unwrap()
        .file;
    let error = file
        .set(
            "/slide[1]/group[1]",
            props(&[("name", "N"), ("ungroup", "true")]),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("name"));
    let error = file
        .set("/slide[1]/group[1]", props(&[("ungroup", "maybe")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn a_batch_uses_the_paths_after_each_change_and_can_be_undone() {
    let bytes = deck();
    let add = |shapes: &'static str| {
        let mut item = BatchItem::new("add");
        item.parent = Some("/slide[1]".into());
        item.kind = Some("group".into());
        item.props = Some(props(&[("shapes", shapes)]));
        item
    };
    let set = |path: &'static str, key: &'static str, value: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(props(&[(key, value)]));
        item
    };
    let items = [
        add("1,2"),
        set("/slide[1]/shape[1]", "name", "Third"),
        add("2,3"),
        set("/slide[1]/group[1]/shape[1]", "name", "First"),
        set("/slide[1]/group[1]", "ungroup", "true"),
        set("/slide[1]/group[1]/shape[1]", "name", "Third again"),
    ];
    for file in owners(&bytes) {
        let batch = file.batch(&items, BatchMode::Atomic).unwrap();
        let steps = file.batch(&items, BatchMode::BestEffort).unwrap();
        assert!(
            batch
                .value()
                .iter()
                .all(|item| matches!(item, ItemResult::Applied(_)))
        );
        assert_eq!(
            batch.file().to_bytes().unwrap(),
            steps.file().to_bytes().unwrap()
        );
        assert_eq!(read(batch.file(), "/slide[1]/shape[1]", "name"), "First");
        let undone = batch.patch().inverse().apply(batch.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), bytes);
        let mut bad = items.to_vec();
        bad.push(add("1,9"));
        let error = file.batch(&bad, BatchMode::Atomic).unwrap_err();
        assert_eq!(error.item(), Some(6));
    }
}

#[test]
fn a_new_group_takes_frame_keys_in_any_letter_case() {
    let warn = Options::new().unsupported(Unsupported::Warn);
    let mut item = BatchItem::new("add");
    item.parent = Some("/slide[1]".into());
    item.kind = Some("group".into());
    item.props = Some(props(&[
        ("Shapes", "1,2"),
        ("NAME", "Pair"),
        ("Alt", "Two boxes"),
        ("X", "3in"),
        ("Width", "6in"),
        ("Rotation", "45"),
        ("FlipH", "true"),
        ("Fill", "FF0000"),
    ]));
    for file in owners(&deck()) {
        // Only the fill is a key that a group does not have.
        let error = file.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("Fill"));
        let added = file.apply_with(&item, &warn).unwrap();
        let skipped: Vec<_> = added.value().warnings.iter().collect();
        assert_eq!(skipped.len(), 1);
        assert_eq!(skipped[0].property_wire(), Some("Fill"));
        assert_eq!(
            read(
                added.file(),
                "/slide[1]/group[1]",
                "name alt x width rotation flipH"
            ),
            "Pair Two boxes 7.62cm 15.24cm 45 true"
        );
    }
}

/// PowerPoint's own Ungroup decides by the angle on the slide, which one
/// flip turns the other way round, whether a member lies on its side.
#[test]
fn a_flipped_member_at_an_odd_eighth_of_a_turn_takes_the_scale_of_powerpoint() {
    const UPRIGHT: &str = "2.54cm 2.54cm";
    const SIDEWAYS: &str = "5.08cm 1.27cm";
    let flips = [
        ("false", "false"),
        ("true", "false"),
        ("false", "true"),
        ("true", "true"),
    ];
    for (angle, plain, mirrored) in [
        ("45", SIDEWAYS, UPRIGHT),
        ("135", UPRIGHT, SIDEWAYS),
        ("225", SIDEWAYS, UPRIGHT),
        ("315", UPRIGHT, SIDEWAYS),
    ] {
        let mut file = litchi_ops::open_bytes(deck()).unwrap();
        for (n, (h, v)) in flips.iter().enumerate() {
            file = file
                .set(
                    format!("/slide[1]/shape[{}]", n + 1).as_str(),
                    props(&[("rotation", angle), ("flipH", h), ("flipV", v)]),
                )
                .unwrap();
        }
        file = file
            .add("/slide[1]", node("group", &[("shapes", "1,2,3,4")]))
            .unwrap()
            .file;
        // Half as wide, as high as before.
        let bytes = edit_slide(&file.to_bytes().unwrap(), |xml| {
            let at = xml.rfind("<p:grpSpPr").unwrap();
            let from = at + xml[at..].find("cx=\"").unwrap() + 4;
            let to = from + xml[from..].find('"').unwrap();
            let width: i64 = xml[from..to].parse().unwrap();
            format!("{}{}{}", &xml[..from], width / 2, &xml[to..])
        });
        for file in owners(&bytes) {
            let back = file
                .set("/slide[1]/group[1]", props(&[("ungroup", "true")]))
                .unwrap();
            for (n, expected) in [plain, mirrored, mirrored, plain].iter().enumerate() {
                let path = format!("/slide[1]/shape[{}]", n + 1);
                assert_eq!(
                    &read(&back, &path, "width height"),
                    expected,
                    "{angle} {:?}",
                    flips[n]
                );
            }
        }
    }
}

#[test]
fn a_group_whose_box_leaves_the_coordinate_range_is_refused() {
    // The box of a rotated member at the edge of the range lies outside it.
    let bytes = edit_slide(&deck(), |xml| {
        let xml = xml.replacen(
            "<a:off x=\"914400\" y=\"914400\"/>",
            "<a:off x=\"914400\" y=\"-27273042316900\"/>",
            1,
        );
        assert!(xml.contains("-27273042316900"));
        xml.replacen(
            "<a:xfrm><a:off x=\"914400\"",
            "<a:xfrm rot=\"5400000\"><a:off x=\"914400\"",
            1,
        )
    });
    for file in owners(&bytes) {
        let result = file.add("/slide[1]", node("group", &[("shapes", "1,2")]));
        let error = result.map(|added| added.path.to_string()).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert_eq!(error.property_wire(), Some("shapes"));
        assert!(error.to_string().contains("range"), "{error}");
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

/// `bytes` with another XML of the first slide.
fn edit_slide(bytes: &[u8], edit: impl FnOnce(&str) -> String) -> Vec<u8> {
    let mut package = litchi_opc::OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let part = package
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    let xml = edit(std::str::from_utf8(part.blob()).unwrap());
    part.set_blob(xml.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    bytes
}

#[test]
fn dump_keeps_nested_groups_in_place_and_connects_to_reallocated_ids() {
    let slide = "/slide[1]";
    let connector = "/slide[1]/connector[1]";
    for file in owners(&deck()) {
        let file = file
            .add(
                slide,
                node("group", &[("shapes", "2,3"), ("name", "Inner")]),
            )
            .unwrap()
            .file
            .add(
                slide,
                node("group", &[("shapes", "2,3"), ("name", "Outer")]),
            )
            .unwrap()
            .file
            .add(
                slide,
                node(
                    "connector",
                    &[
                        ("from", "/slide[1]/shape[1]"),
                        ("fromIdx", "3"),
                        ("to", "/slide[1]/shape[2]"),
                        ("toIdx", "1"),
                        ("tailEnd", "triangle"),
                    ],
                ),
            )
            .unwrap()
            .file
            .set(connector, props(&[("zorder", "back")]))
            .unwrap();
        let blank = litchi_ops::create(FileFormat::Pptx).unwrap();
        let dump = file.dump().unwrap();
        let replay = blank
            .batch(dump.items().iter().cloned(), BatchMode::Atomic)
            .unwrap_or_else(|e| panic!("{e}: {}", serde_json::to_string(&dump).unwrap()));
        let target = replay.file();
        for path in [
            "/slide[1]/shape[1]",
            "/slide[1]/shape[2]",
            "/slide[1]/group[1]",
            "/slide[1]/group[1]/group[1]",
            "/slide[1]/group[1]/group[1]/shape[1]",
        ] {
            assert_eq!(
                read(target, path, "name x y width height zorder"),
                read(&file, path, "name x y width height zorder"),
                "{path}"
            );
        }
        assert_eq!(
            read(target, connector, "startShape"),
            read(target, "/slide[1]/shape[1]", "id")
        );
        assert_eq!(
            read(target, connector, "endShape"),
            read(target, "/slide[1]/shape[2]", "id")
        );
        assert_eq!(
            read(target, connector, "zorder startIdx endIdx tailEnd"),
            "1 3 1 triangle"
        );
    }
}

#[test]
fn localized_layout_names_replay_by_type() {
    for source in owners(SCALED) {
        let blank = litchi_ops::create(FileFormat::Pptx).unwrap();
        let replay = blank
            .batch(source.dump().unwrap().into_items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(read(replay.file(), "/slide[1]", "layoutType"), "blank");
        assert_eq!(
            read(replay.file(), "/slide[1]/group[1]/group[1]", "name"),
            read(&source, "/slide[1]/group[1]/group[1]", "name")
        );
    }
}

#[test]
fn a_freeform_has_its_own_dump_warning() {
    let source = litchi_ops::open_bytes(SHAPES.to_vec()).unwrap();
    let dump = source.dump().unwrap();
    let mut geometry = dump.warnings().iter().filter(|warning| {
        warning.property_wire() == Some("geometry") && warning.message().contains("/slide[1]")
    });
    assert!(geometry.next().is_some());
    assert!(geometry.next().is_none());
}

#[test]
fn inserted_members_keep_child_coordinates_and_refit_both_groups() {
    const GROUP: &str = "/slide[1]/group[1]/group[1]";
    for file in owners(&deck()) {
        let file = file
            .add(
                "/slide[1]",
                node("group", &[("shapes", "1,2,3"), ("width", "8in")]),
            )
            .unwrap()
            .file
            .add("/slide[1]/group[1]", node("group", &[("shapes", "1,2")]))
            .unwrap()
            .file;
        let bytes = file.to_bytes().unwrap();
        let member = "/slide[1]/group[1]/group[1]/shape[2]";
        let old = read(&file, member, "id x width");
        let mut add = BatchItem::new("add");
        add.kind = Some("textbox".into());
        add.parent = Some(GROUP.into());
        add.before = Some(member.into());
        add.props = Some(props(&[
            ("x", "6in"),
            ("y", "1in"),
            ("width", "1in"),
            ("height", "1in"),
            ("name", "New"),
        ]));
        let mut line = BatchItem::new("add");
        line.kind = Some("connector".into());
        line.parent = Some(GROUP.into());
        line.props = Some(props(&[
            ("from", member),
            ("to", "/slide[1]/group[1]/group[1]/shape[3]"),
        ]));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let added = file.batch(&[add.clone(), line.clone()], mode).unwrap();
            let reopened = litchi_ops::open_bytes(added.file().to_bytes().unwrap()).unwrap();
            assert_eq!(read(&reopened, member, "name zorder"), "New 2");
            assert_eq!(
                read(
                    &reopened,
                    "/slide[1]/group[1]/group[1]/shape[3]",
                    "id x width"
                ),
                old
            );
            assert_eq!(read(&reopened, "/slide[1]/group[1]", "width"), "30.48cm");
            let line = "/slide[1]/group[1]/group[1]/connector[1]";
            assert_eq!(
                read(&reopened, line, "startShape"),
                read(&reopened, member, "id")
            );
            assert!(
                added
                    .patch()
                    .inverse()
                    .apply(&reopened)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
        }
        add.before = Some("/slide[1]/shape[1]".into());
        assert_eq!(file.apply(&add).unwrap_err().code(), Code::UnsupportedType);
    }
}

#[test]
fn adding_to_an_empty_group_reports_the_add_operation() {
    let bytes = edit_slide(&deck(), |xml| {
        xml.replace("</p:spTree>", r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="30" name="Empty"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:grpSp></p:spTree>"#)
    });
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let error = file
        .add(
            "/slide[1]/group[1]",
            node("table", &[("rows", "2"), ("cols", "2")]),
        )
        .unwrap_err();
    assert!(error.message().contains("add_drawing"), "{error}");
    assert!(file.to_bytes().unwrap() == bytes);
}
