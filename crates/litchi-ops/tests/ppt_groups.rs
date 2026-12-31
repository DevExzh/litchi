//! Drawing identities and geometry through an OfficeArt group boundary.
#![cfg(feature = "ppt")]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, Props};

const REAL: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-visual-objects.ppt");
const GROUP: &str = "/slide[5]/group[1]";
const SLIDE: &str = "/slide[1]";

fn property(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|v| v.key() == key)
        .unwrap_or_else(|| panic!("{path} lacks {key}"))
        .to_string()
}

fn blank() -> File {
    litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
}

fn add(kind: &'static str, props: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some(SLIDE.into());
    item.kind = Some(kind.into());
    item.props = Some(Props::from_wire(props.iter().copied()));
    item
}

fn group() -> BatchItem<'static> {
    add(
        "group",
        &[("name", "Pair"), ("shapes", "3,/slide[1]/shape[1]")],
    )
}

fn drawings() -> [BatchItem<'static>; 3] {
    [("First", "1in"), ("Middle", "3in"), ("Last", "5in")].map(|(name, x)| {
        add(
            "shape",
            &[
                ("name", name),
                ("text", name),
                ("x", x),
                ("width", "1in"),
                ("height", "1in"),
            ],
        )
    })
}

#[test]
fn group_uses_the_frontmost_slot_and_keeps_each_id() {
    let file = blank()
        .batch(drawings(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    let first = property(&file, "/slide[1]/shape[1]", "id");
    let last = property(&file, "/slide[1]/shape[3]", "id");
    let mut ungroup = BatchItem::new("set");
    ungroup.path = Some("/slide[1]/group[1]".into());
    ungroup.props = Some(Props::from_wire([("ungroup", "true")]));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let grouped = file.batch([group()], mode).unwrap();
        let page = grouped.file();
        let path = "/slide[1]/group[1]";
        assert_eq!(property(page, path, "name"), "Pair");
        assert_eq!(property(page, path, "zorder"), "2");
        assert_eq!(property(page, "/slide[1]/group[1]/shape[1]", "id"), first);
        assert_eq!(property(page, "/slide[1]/group[1]/shape[2]", "id"), last);
        assert_eq!(property(page, "/slide[1]/shape[1]", "name"), "Middle");
        let moved = page
            .set(
                "/slide[1]/group[1]/shape[2]",
                Props::from_wire([("zorder", "1"), ("name", "Moved")]),
            )
            .unwrap();
        assert_eq!(property(&moved, "/slide[1]/group[1]/shape[1]", "id"), last);
        assert_eq!(
            property(&moved, "/slide[1]/group[1]/shape[1]", "name"),
            "Moved"
        );
        assert!(page.remove(path).unwrap().get(path).is_err());
        let result = file.batch([group(), ungroup.clone()], mode).unwrap();
        assert!(
            result
                .value()
                .iter()
                .all(|i| matches!(i, ItemResult::Applied(_)))
        );
        let reopened = litchi_ops::open_bytes(result.file().to_bytes().unwrap()).unwrap();
        assert_eq!(property(&reopened, "/slide[1]/shape[2]", "id"), first);
        assert_eq!(property(&reopened, "/slide[1]/shape[3]", "id"), last);
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(&reopened)
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn turned_and_mirrored_office_group_promotes_members_at_their_slide_positions() {
    let file = litchi_ops::open_bytes(REAL.to_vec()).unwrap();
    let file = file
        .set(GROUP, Props::from_wire([("rotation", "90")]))
        .unwrap();
    let file = file
        .set(GROUP, Props::from_wire([("flipH", "true")]))
        .unwrap();
    let before = file.to_bytes().unwrap();
    let mut item = BatchItem::new("set");
    item.path = Some(GROUP.into());
    item.props = Some(Props::from_wire([("ungroup", "true")]));
    let result = file.batch([item], BatchMode::Atomic).unwrap();
    let page = litchi_ops::open_bytes(result.file().to_bytes().unwrap()).unwrap();
    for (item, left, top) in [
        ("shape[2]", 306, 18),
        ("shape[3]", 414, 522),
        ("connector[1]", 324, 252),
    ] {
        let path = format!("/slide[5]/{item}");
        let frame = page.get(&path).unwrap();
        for (key, n) in [("x", left), ("y", top)] {
            let value = frame
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == key)
                .unwrap();
            assert!(
                matches!(value.value(),litchi_ops::node::Value::Length(l) if l.emu()==n*12700),
                "{path} {key} = {value}"
            );
        }
        assert_eq!(property(&page, &path, "rotation"), "90");
        assert_eq!(property(&page, &path, "flipH"), "true");
    }
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(&page)
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    let grouped = page
        .add(
            "/slide[5]",
            NewNode::wire("group").prop(Key::wire("shapes"), "1,2,3"),
        )
        .unwrap();
    assert!(grouped.file.get("/slide[5]/group[1]/connector[1]").is_ok());
}

#[test]
fn ungroup_validates_the_full_request_before_dissolving() {
    let file = litchi_ops::open_bytes(REAL.to_vec()).unwrap();
    assert_eq!(
        file.set(GROUP, Props::from_wire([("ungroup", "false")]))
            .unwrap()
            .to_bytes()
            .unwrap(),
        REAL
    );
    for mut pairs in [
        [("UnGroup", "true"), ("name", "Kept")],
        [("name", "Kept"), ("UnGroup", "true")],
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(GROUP.into());
        item.props = Some(Props::from_wire(pairs));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let result = file.batch_with([item.clone()], &options).unwrap();
            assert_eq!(property(result.file(), GROUP, "name"), "Kept");
        }
        for (key, value) in &mut pairs {
            if *key == "UnGroup" {
                *value = "maybe";
            }
        }
        let error = file.set(GROUP, Props::from_wire(pairs)).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some("UnGroup"));
    }
    let file = blank()
        .batch(drawings(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    for shapes in ["1,1", "1,2,1", "1,4"] {
        assert_eq!(
            file.add(
                SLIDE,
                NewNode::wire("group").prop(Key::wire("shapes"), shapes)
            )
            .unwrap_err()
            .code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn dump_regroups_members_in_place_and_keeps_connector_ends() {
    let source = litchi_ops::open_bytes(REAL.to_vec()).unwrap();
    let file = blank()
        .batch(
            [
                drawings()[0].clone(),
                drawings()[1].clone(),
                add(
                    "connector",
                    &[("from", "/slide[1]/shape[1]"), ("to", "/slide[1]/shape[2]")],
                ),
                add("group", &[("shapes", "1,2,3"), ("name", "Back")]),
                drawings()[2].clone(),
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for (s, path) in [(&source, GROUP), (&file, "/slide[1]/group[1]")] {
            let replay = litchi_ops::create(FileFormat::Ppt)
                .unwrap()
                .batch(s.dump().unwrap().into_items(), mode)
                .unwrap();
            assert!(
                replay
                    .value()
                    .iter()
                    .all(|r| matches!(r, ItemResult::Applied(_)))
            );
            for key in ["zorder", "name", "x", "width"] {
                assert_eq!(
                    property(s, path, key),
                    property(replay.file(), path, key),
                    "{path} {key}"
                );
            }
            if path != GROUP {
                for (key, member) in [("startShape", 1), ("endShape", 2)] {
                    let child = format!("{path}/shape[{member}]");
                    let connector = format!("{path}/connector[1]");
                    assert_eq!(
                        property(replay.file(), &connector, key),
                        property(replay.file(), &child, "id")
                    );
                }
            }
        }
    }
}

#[test]
fn grouped_pictures_survive_ungroup_and_are_discarded_on_removal() {
    let picture = add(
        "picture",
        &[(
            "src",
            concat!(
                env!("CARGO_MANIFEST_DIR"),
                "/../../test-data/equations/x-squared.png"
            ),
        )],
    );
    let table = add("table", &[("rows", "2"), ("cols", "2")]);
    let file = blank()
        .batch([table, picture, drawings()[0].clone()], BatchMode::Atomic)
        .unwrap()
        .into_file();
    let error = file
        .add(
            SLIDE,
            NewNode::wire("group").prop(Key::wire("ShApEs"), "1,2"),
        )
        .unwrap_err();
    assert!(error.to_string().contains("tables"), "{error}");
    assert_eq!(error.property_wire(), Some("ShApEs"));
    let path = "/slide[1]/group[1]";
    let file = file
        .add(
            SLIDE,
            NewNode::wire("group").prop(Key::wire("shapes"), "2,3"),
        )
        .unwrap()
        .file;
    file.get("/slide[1]/group[1]/picture[1]").unwrap();
    let ungrouped = file
        .set(path, Props::from_wire([("ungroup", "true")]))
        .unwrap();
    ungrouped.get("/slide[1]/picture[1]").unwrap();
    let removed = file.remove(path).unwrap();
    let data = include_bytes!("../../../test-data/equations/x-squared.png");
    assert!(
        !removed
            .to_bytes()
            .unwrap()
            .windows(data.len())
            .any(|bytes| bytes == data)
    );
}

#[test]
fn older_groups_can_have_compact_client_anchors_on_their_members() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../test-data/poi/test-data/slideshow/44770.ppt").to_vec(),
    )
    .unwrap();
    let path = "/slide[16]/group[1]";
    let before = property(&file, "/slide[16]/group[1]/shape[1]", "id");
    let ungrouped = file
        .set(path, Props::from_wire([("ungroup", "true")]))
        .unwrap();
    assert_eq!(property(&ungrouped, "/slide[16]/shape[3]", "id"), before);
}

#[test]
fn member_renames_and_missing_drawing_numbers() {
    let file = litchi_ops::open_bytes(REAL.to_vec()).unwrap();
    let member = "/slide[5]/group[1]/shape[1]";
    let renamed = file
        .set(member, Props::from_wire([("name", "New")]))
        .unwrap();
    assert_eq!(property(&renamed, member, "name"), "New");
    let e = file
        .add(
            "/slide[5]",
            NewNode::wire("group").prop(Key::wire("shapes"), "1,45"),
        )
        .unwrap_err();
    assert!(e.message().contains("no drawing with this number"), "{e}");
}

#[test]
fn a_turned_member_reports_the_logical_box_after_group_scaling() {
    let items = [
        add(
            "shape",
            &[
                ("width", "180pt"),
                ("height", "60pt"),
                ("x", "100pt"),
                ("y", "100pt"),
                ("rotation", "90"),
                ("geometry", "rightArrow"),
            ],
        ),
        add(
            "shape",
            &[
                ("width", "180pt"),
                ("height", "60pt"),
                ("x", "300pt"),
                ("y", "100pt"),
            ],
        ),
        add("group", &[("shapes", "1,2")]),
    ];
    let file = blank().batch(items, BatchMode::Atomic).unwrap().into_file();
    let child = "/slide[1]/group[1]/shape[1]";
    for (deck, expected) in [
        (file.clone(), [100, 100, 180, 60]),
        (
            file.set("/slide[1]/group[1]", Props::from_wire([("width", "160pt")]))
                .unwrap(),
            [85, 115, 180, 30],
        ),
    ] {
        for source in [
            &deck,
            &litchi_ops::create(FileFormat::Ppt)
                .unwrap()
                .batch(deck.dump().unwrap().items(), BatchMode::Atomic)
                .unwrap()
                .into_file(),
        ] {
            let node = source.get(child).unwrap();
            for (axis, points) in ["x", "y", "width", "height"].into_iter().zip(expected) {
                let val = node
                    .view()
                    .format()
                    .unwrap()
                    .find(|p| p.key() == axis)
                    .unwrap();
                assert!(
                    matches!(val.value(),litchi_ops::node::Value::Length(l) if l.emu()==points*12700),
                    "{axis}: {val}"
                );
            }
        }
    }
}

#[test]
fn grouping_does_not_disable_animations_or_media_playback() {
    let animated = include_bytes!("../../../test-data/unified-ops/ppt-lazy-native-fixture.ppt");
    let sound = include_bytes!(
        "../../../test-data/microsoft-office/powerpoint/powerpoint-media-objects.ppt"
    );
    for (raw, path) in [
        (animated.as_slice(), SLIDE),
        (sound.as_slice(), "/slide[3]"),
    ] {
        let mut source = litchi_ops::open_bytes(raw.to_vec()).unwrap();
        if path != SLIDE {
            source = source
                .add(
                    path,
                    NewNode::wire("shape")
                        .prop(Key::wire("width"), "1in")
                        .prop(Key::wire("height"), "1in"),
                )
                .unwrap()
                .file;
        }
        let error = source
            .add(
                path,
                NewNode::wire("group").prop(Key::wire("ShApEs"), "1,2"),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{error}");
        assert_eq!(error.property_wire(), Some("ShApEs"));
        assert!(
            error.message().contains("animation") || error.message().contains("playback"),
            "{error}"
        );
    }
}

#[test]
fn group_click_is_not_silently_dropped() {
    use litchi_ppt::writer::{Builder, Hyperlink, shape_options::GroupFrame};
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    let id = writer.add_hyperlink(Hyperlink::url("https://example.org"));
    let mut frame = GroupFrame::default();
    frame.click = writer.hyperlink_interaction(id);
    writer
        .begin_group(slide, 0, 0, 200, 150, 0, 0, 2540000, 1905000)
        .unwrap();
    writer.set_group_frame(frame).unwrap();
    writer.add_textbox(slide, 10, 20, 80, 40, "One").unwrap();
    writer.add_textbox(slide, 100, 20, 80, 40, "Two").unwrap();
    writer.end_group(slide).unwrap();
    let mut output = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
    let file = litchi_ops::open_bytes(output.into_inner()).unwrap();
    let result = file
        .set(
            "/slide[1]/group[1]",
            Props::from_wire([("UnGroup", "true")]),
        )
        .unwrap_err();
    assert_eq!(result.code(), Code::UnsupportedProperty);
    assert_eq!(result.property_wire(), Some("UnGroup"));
    assert!(result.message().contains("link"), "{result}");
}

#[test]
fn group_and_picture_batches_discard_interleaved_shape_revisions() {
    let source = litchi_ops::open_bytes(REAL.to_vec()).unwrap();
    let pic = add(
        "picture",
        &[(
            "src",
            concat!(
                env!("CARGO_MANIFEST_DIR"),
                "/../../test-data/equations/x-squared.png"
            ),
        )],
    );
    let one = drawings()[0].clone();
    let group = add("group", &[("shapes", "1,2")]);
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_snapshot_bytes(12 * REAL.len())
        .unwrap()
        .build()
        .unwrap();
    for items in [
        vec![one.clone(), pic],
        vec![one.clone(), one.clone(), group.clone()],
        vec![one.clone(), one.clone(), one, group],
    ] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = source
                .batch_with_options(
                    items.iter().cycle().take(items.len() * 10),
                    mode,
                    litchi_ops::EditOptions::new().semantic_limits(limits),
                )
                .unwrap_or_else(|e| {
                    panic!(
                        "items {} mode {mode:?} index {:?} {e}",
                        items.len(),
                        e.item()
                    )
                });
            assert!(
                result
                    .value()
                    .iter()
                    .all(|r| matches!(r, ItemResult::Applied(_)))
            );
            assert_eq!(
                result
                    .patch()
                    .inverse()
                    .apply(result.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                REAL
            );
        }
    }
}

#[test]
fn repeated_group_revisions_fit_the_replay_budget() {
    let mut writer = litchi_ppt::writer::Builder::new();
    let text = "G".repeat(2900);
    for _ in 0..24 {
        let s = writer.add_slide().unwrap();
        for y in 0..5 {
            writer
                .begin_group(s, 0, y * 50, 200, 40, 0, 0, 2540000, 508000)
                .unwrap();
            writer.add_textbox(s, 0, 0, 100, 40, &text).unwrap();
            writer.add_textbox(s, 100, 0, 100, 40, &text).unwrap();
            writer.end_group(s).unwrap();
        }
    }
    let mut output = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
    let file = litchi_ops::open_bytes(output.into_inner()).unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some("group"))
            .count(),
        120
    );
}

#[test]
fn replay_counts_a_group_once_beside_an_object_a_picture_and_a_table() {
    let ole = add("ole", &[("src", "data:text/plain;base64,TGl0Y2hp")]);
    let table = add("table", &[("rows", "2"), ("cols", "2")]);
    let picture = add(
        "picture",
        &[(
            "src",
            concat!(
                env!("CARGO_MANIFEST_DIR"),
                "/../../test-data/equations/x-squared.png"
            ),
        )],
    );
    for (back, front) in [(ole.clone(), table.clone()), (table, ole)] {
        let file = blank()
            .batch(
                [
                    back,
                    drawings()[0].clone(),
                    drawings()[1].clone(),
                    add("group", &[("shapes", "2,3")]),
                    front,
                    picture.clone(),
                ],
                BatchMode::Atomic,
            )
            .unwrap()
            .into_file();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = litchi_ops::create(FileFormat::Ppt)
                .unwrap()
                .batch(file.dump().unwrap().items(), mode)
                .unwrap()
                .into_file();
            // The object preview occupies the first physical picture slot.
            for kind in ["group[1]", "picture[2]", "ole[1]", "table[1]"] {
                let path = format!("{SLIDE}/{kind}");
                assert_eq!(
                    property(&file, &path, "zorder"),
                    property(&replay, &path, "zorder"),
                    "{kind}"
                );
            }
        }
    }
}

#[test]
fn replay_keeps_groups_beside_plain_and_merged_tables() {
    let mut merge = BatchItem::new("set");
    merge.path = Some(format!("{SLIDE}/table[2]/row[1]/cell[1]").into());
    merge.props = Some(Props::from_wire([("colspan", "2")]));
    let table = |data: &'static str| add("table", &[("rows", "2"), ("cols", "2"), ("data", data)]);
    let file = blank()
        .batch(
            [
                table("a,b;c,d"),
                drawings()[0].clone(),
                drawings()[1].clone(),
                add("group", &[("shapes", "2,3"), ("name", "Pair")]),
                table("e,;g,h"),
                merge,
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    assert_eq!(property(&file, &format!("{SLIDE}/group[1]"), "zorder"), "2");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = litchi_ops::create(FileFormat::Ppt)
            .unwrap()
            .batch(file.dump().unwrap().items(), mode)
            .unwrap()
            .into_file();
        for (path, key) in [
            ("group[1]", "name"),
            ("group[1]", "zorder"),
            ("table[1]", "zorder"),
            ("table[2]", "zorder"),
            ("table[2]/row[1]/cell[1]", "colspan"),
        ] {
            let path = format!("{SLIDE}/{path}");
            assert_eq!(
                property(&file, &path, key),
                property(&replay, &path, key),
                "{path} {key}"
            );
        }
    }
}

#[path = "ppt_groups/adjustments.rs"]
mod adjustments;

#[test]
fn replay_reserves_plain_and_merged_tables_before_group_revisions() {
    let mut merge = BatchItem::new("set");
    merge.path = Some("/slide[1]/table[2]/row[1]/cell[1]".into());
    merge.props = Some(Props::from_wire([("colspan", "2")]));
    let file = blank()
        .batch(
            [
                drawings()[0].clone(),
                drawings()[1].clone(),
                add("group", &[("shapes", "1,2"), ("name", "Pair")]),
                add("table", &[("data", "a,b;c,d")]),
                add("table", &[("data", "e,;g,h")]),
                merge,
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    let dump = file.dump().unwrap();
    // The group is independent of the later tables. At a history cutoff
    // those grids and spans must already be part of the required prefix.
    let kinds: Vec<_> = dump
        .items()
        .iter()
        .filter_map(|item| item.kind.as_deref())
        .filter(|k| matches!(*k, "group" | "table"))
        .collect();
    assert_eq!(kinds, ["table", "table", "group"]);
    assert_eq!(dump.items().last().unwrap().kind.as_deref(), Some("group"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = litchi_ops::create(FileFormat::Ppt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(property(copy.file(), "/slide[1]/group[1]", "zorder"), "1");
        assert_eq!(
            property(copy.file(), "/slide[1]/table[2]/row[1]/cell[1]", "colspan"),
            "2"
        );
    }
}

#[test]
fn group_members_do_not_displace_earlier_tables_at_the_history_limit() {
    use litchi_ppt::writer::{Builder, Table};
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    for _ in 0..48 {
        writer
            .add_table(slide, 5, 20, Table::new(2, 2).unwrap())
            .unwrap();
    }
    writer
        .begin_group(slide, 0, 0, 120, 30, 0, 0, 1524000, 381000)
        .unwrap();
    let text = "R".repeat(30000);
    for i in 0..6 {
        writer.add_textbox(slide, 20 * i, 0, 20, 30, &text).unwrap();
    }
    writer.end_group(slide).unwrap();
    let file = litchi_ops::open_bytes(writer.build().unwrap().to_bytes().unwrap()).unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some("table"))
            .count(),
        48
    );
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("leaves out 1 group "))
    );
}

#[test]
fn a_new_clip_with_playback_cannot_be_grouped() {
    let page = blank()
        .batch(
            [
                add("video", &[("src", "first.avi"), ("autoStart", "true")]),
                drawings()[0].clone(),
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    let before = page.to_bytes().unwrap();
    let error = page
        .add(
            SLIDE,
            NewNode::wire("group").prop(Key::wire("ShApEs"), "1,2"),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("ShApEs"));
    assert!(error.message().contains("playback"), "{error}");
    assert_eq!(before, page.to_bytes().unwrap());
}

#[test]
fn replay_interleaves_clips_and_attachments_around_a_group() {
    let clip = add("video", &[("src", "first.avi"), ("autoStart", "true")]);
    let other = add("audio", &[("src", "music.mid")]);
    let attachment = add("ole", &[("src", "data:text/plain;base64,TGl0Y2hp")]);
    for at in 0..=3 {
        let mut stack = vec![clip.clone(), attachment.clone(), other.clone()];
        let refs = ["1,2", "2,3", "3,4", "4,5"][at];
        stack.splice(
            at..at,
            [
                drawings()[0].clone(),
                drawings()[1].clone(),
                add("group", &[("shapes", refs)]),
            ],
        );
        let source = blank().batch(stack, BatchMode::Atomic).unwrap().into_file();
        let dump = source.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = litchi_ops::create(FileFormat::Ppt)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap()
                .into_file();
            for object in ["video[1]", "ole[1]", "audio[1]", "group[1]"] {
                let path = format!("{SLIDE}/{object}");
                assert_eq!(
                    property(&source, &path, "zorder"),
                    property(&replay, &path, "zorder"),
                    "group position {at}, {object}"
                );
            }
        }
    }
}

#[test]
fn duplicated_groups_and_playback_use_independent_drawing_ids() {
    let file = blank()
        .batch(
            drawings().into_iter().chain([
                group(),
                add("video", &[("src", "first.avi"), ("autoStart", "true")]),
            ]),
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    let copy = file
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("duplicateFrom"), 1),
        )
        .unwrap()
        .file;
    for item in ["group[1]", "group[1]/shape[1]", "video[1]"] {
        let id = |n| {
            copy.get(format!("/slide[{n}]/{item}").as_str())
                .unwrap()
                .as_ppt()
                .unwrap()
                .shape()
                .unwrap()
                .id()
        };
        assert_ne!(id(1), id(2));
    }
    for n in [1, 2] {
        assert_eq!(
            property(&copy, &format!("/slide[{n}]/video[1]"), "autoPlay"),
            "true"
        );
    }
}

#[path = "ppt_groups/members.rs"]
mod members;
