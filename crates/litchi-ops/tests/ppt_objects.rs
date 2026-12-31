//! Structural edits of binary PowerPoint drawings and paragraph contents.
#![cfg(feature = "ppt")]

use base64::Engine as _;
use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, File, ItemResult, Key, NewNode, Placement, Props};

const SLIDE: &str = "/slide[1]";
const FRAME: &str = "/slide[1]/picture[1]";
const PARA: &str = "/slide[1]/shape[1]/paragraph[1]";
const PNG: &[u8] = include_bytes!("../../../test-data/equations/x-squared.png");
const REAL: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt");

fn blank() -> File {
    litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
}

fn batch(file: &File, items: &[BatchItem<'_>], check: impl Fn(&File)) {
    let before = file.to_bytes().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch(items, mode).unwrap();
        assert!(
            commit
                .value()
                .iter()
                .all(|r| matches!(r, ItemResult::Applied(_))),
            "{:?}",
            commit.value()
        );
        let reopened = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        check(&reopened);
        assert!(
            commit
                .patch()
                .inverse()
                .apply(&reopened)
                .unwrap()
                .to_bytes()
                .unwrap()
                == before
        );
    }
}

fn property(file: &File, path: &str, key: &str) -> String {
    let node = file.get(path).unwrap();
    node.view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

#[test]
fn picture_source_is_shared_across_frames_and_replay() {
    let src = format!(
        "data:image/png;base64,{}",
        base64::engine::general_purpose::STANDARD.encode(PNG)
    );
    let mut add = BatchItem::new("add");
    add.parent = Some(SLIDE.into());
    add.kind = Some("picture".into());
    add.props = Some(Props::from_wire([
        ("src", src.as_str()),
        ("width", "2in"),
        ("height", "1in"),
        ("x", "1in"),
        ("cropLeft", "12.5"),
        ("alt", "Tea 🍵"),
    ]));
    let mut same = BatchItem::new("set");
    same.path = Some(FRAME.into());
    same.props = Some(Props::from_wire([("cropLeft", "12.5"), ("alt", "Tea 🍵")]));
    let check = |file: &File| {
        let bytes = file.to_bytes().unwrap();
        assert_eq!(bytes.windows(PNG.len()).filter(|b| *b == PNG).count(), 1);
        for path in [FRAME, "/slide[1]/picture[2]"] {
            assert_eq!(property(file, path, "alt"), "Tea 🍵");
            assert_eq!(property(file, path, "cropLeft"), "12.5");
            assert_eq!(property(file, path, "width"), "5.08cm");
        }
    };
    for file in [blank(), litchi_ops::open_bytes(REAL.to_vec()).unwrap()] {
        let items = [add.clone(), same.clone(), add.clone()];
        batch(&file, &items, |file| {
            check(file);
            let dump = file.dump().unwrap();
            assert_eq!(
                serde_json::to_string(&dump)
                    .unwrap()
                    .matches("base64,")
                    .count(),
                1
            );
            batch(
                &litchi_ops::create(FileFormat::Ppt).unwrap(),
                dump.items(),
                check,
            );
        });
    }
}

#[test]
fn invalid_and_conflicting_sources_leave_no_frame() {
    for pair in [
        [
            ("src", "data:image/png;base64,iVBORw0KGgo="),
            ("alt", "Bad"),
        ],
        [("path", "one"), ("src", "two")],
        [("crop", "1,2,3,4"), ("cropTop", "5")],
    ] {
        for order in [pair, [pair[1], pair[0]]] {
            let request = NewNode::wire("picture")
                .with_props(Props::from_wire(order))
                .unwrap();
            assert!(blank().add(SLIDE, request).is_err());
        }
    }
}

#[test]
fn warning_preserves_picture_and_names_the_requested_property() {
    use litchi_ops::batch::{Options, Unsupported};
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/equations/x-squared.png"
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let mut item = BatchItem::new("add");
        item.parent = Some(SLIDE.into());
        item.kind = Some("picture".into());
        item.props = Some(Props::from_wire([
            ("OpAcItY", "30%"),
            ("path", path),
            ("alt", "Badge"),
        ]));
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let result = blank().batch_with([&item], &options).unwrap();
        let ItemResult::Applied(applied) = &result.value()[0] else {
            panic!("expected a picture")
        };
        assert_eq!(applied.warnings[0].property_wire(), Some("OpAcItY"));
        assert_eq!(property(result.file(), FRAME, "alt"), "Badge");
    }
}

fn remove(file: &File, path: &str) {
    let mut item = BatchItem::new("remove");
    item.path = Some(path.into());
    batch(file, &[item], |after| assert!(after.get(path).is_err()));
}

#[test]
fn removal_releases_only_the_last_reference_and_relocates_following_images() {
    let path = format!(
        "{}/../../test-data/equations/x-squared.png",
        env!("CARGO_MANIFEST_DIR")
    );
    let other = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";
    let mut file = blank();
    for src in [&*path, other, &*path] {
        file = file
            .add(SLIDE, NewNode::wire("picture").prop(Key::wire("src"), src))
            .unwrap()
            .file;
    }
    let file = file.remove(FRAME).unwrap();
    assert!(
        file.to_bytes()
            .unwrap()
            .windows(PNG.len())
            .any(|b| b == PNG)
    );
    let last = "/slide[1]/picture[2]";
    remove(&file, last);
    let file = file.remove(last).unwrap();
    let bytes = file.to_bytes().unwrap();
    assert!(!bytes.windows(PNG.len()).any(|b| b == PNG));
    let deck = litchi_ppt::Package::from_bytes(&bytes)
        .unwrap()
        .presentation()
        .unwrap();
    assert_eq!(deck.images().unwrap().len(), 1);
    let mut first = BatchItem::new("remove");
    first.path = Some(FRAME.into());
    let mut next = BatchItem::new("add");
    next.parent = Some(SLIDE.into());
    next.kind = Some("picture".into());
    next.props = Some(Props::from_wire([("path", path.as_str()), ("name", "New")]));
    batch(&file, &[first, next], |after| {
        assert_eq!(property(after, FRAME, "name"), "New");
    });
    remove(&file, FRAME);
}

#[test]
fn whole_tables_and_groups_in_office_files() {
    let real = litchi_ops::open_bytes(REAL.to_vec()).unwrap();
    remove(&real, "/slide[3]/table[1]");
    let file = litchi_ops::open_bytes(
        include_bytes!(
            "../../../test-data/microsoft-office/powerpoint/powerpoint-visual-objects.ppt"
        )
        .to_vec(),
    )
    .unwrap();
    remove(&file, "/slide[5]/group[1]");
    remove(&file, "/slide[2]/picture[1]");
    let table = blank()
        .add(
            SLIDE,
            NewNode::wire("table").prop(Key::wire("data"), "a,b;c,d"),
        )
        .unwrap()
        .file;
    remove(&table, "/slide[1]/table[1]");
}
#[test]
fn remove_a_run_and_insert_a_break_at_an_exact_utf16_boundary() {
    let file = blank()
        .add(
            SLIDE,
            NewNode::wire("shape")
                .with_props(Props::from_wire([
                    ("text", "A🍵"),
                    ("width", "2in"),
                    ("height", "1in"),
                ]))
                .unwrap(),
        )
        .unwrap()
        .file;
    let file = file
        .add(
            PARA,
            NewNode::wire("run")
                .with_props(Props::from_wire([("text", "B"), ("bold", "true")]))
                .unwrap(),
        )
        .unwrap()
        .file;
    let run = format!("{PARA}/run[2]");
    let before = Placement::before(run.as_str()).unwrap();
    let added = file.add(PARA, NewNode::wire("br").at(before)).unwrap();
    let line = format!("{PARA}/linebreak[1]");
    assert_eq!(added.path.to_string(), line);
    let file = added.file;
    assert_eq!(property(&file, &run, "bold"), "true");
    remove(&file, &line);
    remove(&file, &run);
    let file = file.remove(run.as_str()).unwrap();
    assert_eq!(
        file.get(PARA).unwrap().view().text().unwrap().as_deref(),
        Some("A🍵\u{b}")
    );
}

#[test]
fn line_breaks_preserve_the_surrounding_link_on_an_office_paragraph() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../test-data/poi/test-data/slideshow/WithLinks.ppt").to_vec(),
    )
    .unwrap();
    let paragraph = "/slide[1]/shape[2]/paragraph[2]";
    let first = format!("{paragraph}/run[1]");
    let link = property(&file, &first, "link");
    let mut add = BatchItem::new("add");
    add.kind = Some("linebreak".into());
    add.parent = Some(paragraph.into());
    add.before = Some(first.clone().into());
    batch(&file, &[add], |after| {
        assert_eq!(property(after, &first, "link"), link);
        remove(after, &format!("{paragraph}/linebreak[1]"));
    });
    let real = litchi_ops::open_bytes(REAL.to_vec()).unwrap();
    let mut delete = BatchItem::new("remove");
    delete.path = Some(format!("{paragraph}/run[2]").into());
    batch(&real, &[delete], |after| {
        assert_eq!(
            after
                .get(paragraph)
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("Unicode: café العربية 😀")
        );
    });
}

#[cfg(feature = "images")]
#[test]
fn quickdraw_picture_has_a_renderable_png_and_keeps_filename_alt_text() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/metafiles/pict/govdocs1-217637-pps-5f48f116bf.pict"
    );
    let file = blank()
        .add(
            SLIDE,
            NewNode::wire("picture")
                .prop(Key::wire("src"), path)
                .prop(Key::wire("alt"), "diagram.pict"),
        )
        .unwrap()
        .file;
    let bytes = file.to_bytes().unwrap();
    let reader = litchi_ppt::Package::from_bytes(&bytes)
        .unwrap()
        .presentation()
        .unwrap();
    assert_eq!(
        reader.image_at(1).unwrap().unwrap().kind(),
        litchi_ppt::writer::PictureKind::Png
    );
    assert_eq!(property(&file, FRAME, "alt"), "diagram.pict");
    assert!(!property(&file, FRAME, "name").is_empty());
}

#[test]
fn conservative_history_estimates_do_not_truncate_a_replayable_picture_sequence() {
    let mut slide = BatchItem::new("add");
    slide.parent = Some("/".into());
    slide.kind = Some("slide".into());
    let body = "line\n".repeat(700) + "End";
    slide.props = Some(Props::from_wire([("text", body.as_str())]));
    let mut picture = BatchItem::new("add");
    picture.parent = Some(SLIDE.into());
    picture.kind = Some("picture".into());
    picture.props = Some(Props::from_wire([
        (
            "src",
            concat!(
                env!("CARGO_MANIFEST_DIR"),
                "/../../test-data/equations/x-squared.png"
            ),
        ),
        ("alt", "Example"),
    ]));
    let items = std::iter::once(&slide).chain(std::iter::repeat_n(&picture, 72));
    let deck = litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .batch(items, BatchMode::Atomic)
        .unwrap()
        .into_file();
    let dump = deck.dump().unwrap();
    assert_eq!(
        dump.items()
            .iter()
            .filter(|item| item.kind.as_deref() == Some("picture"))
            .count(),
        72
    );
}

#[test]
fn replay_keeps_picture_orientation_and_tone() {
    let src = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/equations/x-squared.png"
    );
    let mut file = blank();
    for modifiers in [
        &[("rotation", "90"), ("flipH", "true")][..],
        &[("flipV", "true"), ("rotation", "-27.5")],
        &[
            ("contrast", "35"),
            ("brightness", "-25"),
            ("shadow", "#123456-0-45-4-50"),
        ],
        &[("hidden", "true")],
    ] {
        let mut props = Props::from_wire([
            ("src", src),
            ("width", "3in"),
            ("height", "1in"),
            ("x", "2in"),
        ]);
        for &(k, v) in modifiers {
            props.push(Key::wire(k), v);
        }
        file = file
            .add(SLIDE, NewNode::wire("picture").with_props(props).unwrap())
            .unwrap()
            .file;
    }
    assert_eq!(
        property(&file, &format!("{SLIDE}/picture[4]"), "hidden"),
        "true"
    );
    let dump = file.dump().unwrap();
    batch(
        &litchi_ops::create(FileFormat::Ppt).unwrap(),
        dump.items(),
        |copy| {
            for (n, keys) in [
                (1, &["rotation", "flipH", "width", "height", "x"][..]),
                (2, &["flipV", "rotation"]),
                (3, &["brightness", "contrast", "shadow", "hidden"]),
                (4, &["hidden"]),
            ] {
                let path = format!("{SLIDE}/picture[{n}]");
                for key in keys {
                    assert_eq!(
                        property(copy, &path, key),
                        property(&file, &path, key),
                        "{path} {key}"
                    );
                }
            }
        },
    );
}

#[test]
fn an_unrepresentable_picture_does_not_hide_a_later_user_of_its_image() {
    let src = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/equations/x-squared.png"
    );
    let mut file = blank();
    for light in ["25", "50"] {
        let node = NewNode::wire("picture")
            .prop(Key::wire("src"), src)
            .prop(Key::wire("brightness"), light);
        file = file.add(SLIDE, node).unwrap().file;
    }
    // Set the first picture's OfficeArt brightness to twice the maximum.
    let mut bytes = file.to_bytes().unwrap();
    let field = [9, 1, 0, 32, 0, 0];
    for at in bytes
        .windows(field.len())
        .enumerate()
        .filter_map(|(i, w)| (w == field).then_some(i))
        .collect::<Vec<_>>()
    {
        bytes[at + 2..at + 6].copy_from_slice(&65536i32.to_le_bytes());
    }
    let dump = litchi_ops::open_bytes(bytes).unwrap().dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|warning| warning.message().contains(FRAME))
    );
    batch(
        &litchi_ops::create(FileFormat::Ppt).unwrap(),
        dump.items(),
        |copy| {
            assert_eq!(property(copy, FRAME, "brightness"), "50");
            assert!(copy.get("/slide[1]/picture[2]").is_err());
        },
    );
}

#[test]
fn replay_keeps_a_picture_behind_a_shape() {
    let src = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/equations/x-squared.png"
    );
    let file = blank()
        .add(SLIDE, NewNode::wire("picture").prop(Key::wire("src"), src))
        .unwrap()
        .file
        .add(
            SLIDE,
            NewNode::wire("shape")
                .with_props(Props::from_wire([("width", "1in"), ("height", "1in")]))
                .unwrap(),
        )
        .unwrap()
        .file
        .add(SLIDE, NewNode::wire("picture").prop(Key::wire("src"), src))
        .unwrap()
        .file
        .add(
            SLIDE,
            NewNode::wire("table").prop(Key::wire("data"), "One,Two"),
        )
        .unwrap()
        .file;
    batch(
        &litchi_ops::create(FileFormat::Ppt).unwrap(),
        file.dump().unwrap().items(),
        |copy| {
            assert_eq!(property(copy, FRAME, "zorder"), "1");
            assert_eq!(property(copy, "/slide[1]/picture[2]", "zorder"), "3");
            assert_eq!(property(copy, "/slide[1]/table[1]", "zorder"), "4");
        },
    );
}

#[test]
fn removal_reports_inconsistent_drawing_ids() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../test-data/poi/test-data/slideshow/42520.ppt").to_vec(),
    )
    .unwrap();
    for path in [
        "/slide[2]/picture[1]",
        "/slide[12]/group[1]",
        "/slide[14]/table[1]",
    ] {
        let msg = file.remove(path).unwrap_err().message().to_owned();
        assert!(
            msg.contains("inconsistent") && msg.contains("PowerPoint"),
            "{msg}"
        );
        assert!(
            !msg.contains("available") && !msg.contains("table edit"),
            "{msg}"
        );
    }
}

#[test]
fn removal_explains_where_to_clear_animations() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../test-data/unified-ops/ppt-lazy-native-fixture.ppt").to_vec(),
    )
    .unwrap();
    let msg = file
        .remove("/slide[1]/shape[2]")
        .unwrap_err()
        .message()
        .to_owned();
    assert!(
        msg.contains("animation") && msg.contains("PowerPoint"),
        "{msg}"
    );
}

#[test]
fn picture_without_a_source_names_the_missing_property() {
    for kind in ["picture", "image", "pic", "img"] {
        let error = blank().add(SLIDE, NewNode::wire(kind)).unwrap_err();
        assert_eq!(error.property_wire(), Some("src"));
        assert_eq!(error.code(), litchi_ops::Code::MissingProperty);
    }
}

#[test]
fn wmf_header_is_independent_of_the_frame_size() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/metafiles/wmf/govdocs1-946494-wp-66afa99562.wmf"
    );
    let uri = |doc: &File| {
        let dump = doc.dump().unwrap();
        let pic = dump
            .items()
            .iter()
            .find(|i| i.kind.as_deref() == Some("picture"))
            .unwrap();
        pic.props
            .as_ref()
            .unwrap()
            .get(Key::wire("src"))
            .unwrap()
            .as_text()
            .unwrap()
            .to_owned()
    };
    let source = |width: &str| {
        let doc = blank()
            .add(
                SLIDE,
                NewNode::wire("picture")
                    .prop(Key::wire("src"), path)
                    .prop(Key::wire("width"), width),
            )
            .unwrap()
            .file;
        let dump = doc.dump().unwrap();
        let copy = litchi_ops::create(FileFormat::Ppt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap()
            .into_file();
        let src = uri(&doc);
        assert!(uri(&copy) == src);
        src
    };
    assert!(source("1in") == source("3in"));
}

#[test]
fn picture_batches_keep_only_live_history_endpoints() {
    let original = litchi_ops::open_bytes(REAL.to_vec()).unwrap();
    let mut picture = BatchItem::new("add");
    picture.parent = Some(SLIDE.into());
    picture.kind = Some("picture".into());
    picture.props = Some(Props::from_wire([(
        "src",
        concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../test-data/equations/x-squared.png"
        ),
    )]));
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_snapshot_bytes(12 * REAL.len())
        .unwrap()
        .build()
        .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let items = std::iter::repeat_n(&picture, 10);
        let result = original
            .batch_with_options(
                items,
                mode,
                litchi_ops::EditOptions::new().semantic_limits(limits),
            )
            .unwrap();
        assert!(result.file().get("/slide[1]/picture[10]").is_ok());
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
