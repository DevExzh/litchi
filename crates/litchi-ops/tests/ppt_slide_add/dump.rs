//! A replayed dump restores what the write verbs can set, and the dump warns
//! about the rest, once for each kind of content.

use super::{BatchItem, BatchMode, File, fixture};
use litchi_core::FileFormat;
use litchi_ops::{Code, Key, Props};

fn created() -> File {
    litchi_ops::create(FileFormat::Ppt).expect("create PPT")
}

fn slide(props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/".into());
    item.kind = Some("slide".into());
    item.props = Some(props);
    item
}

fn set(path: &str, props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.to_owned().into());
    item.props = Some(props);
    item
}

fn deck(changes: Vec<BatchItem<'static>>) -> File {
    let mut items = vec![
        slide(
            Props::new()
                .with(Key::wire("title"), "Head")
                .with(Key::wire("text"), "One\nTwo "),
        ),
        slide(
            Props::new()
                .with(Key::wire("title"), "Next")
                .with(Key::wire("text"), "Three"),
        ),
    ];
    items.extend(changes);
    created()
        .batch(&items, BatchMode::Atomic)
        .expect("build deck")
        .into_file()
}

fn value(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).expect("node");
    node.view()
        .format()
        .expect("format")
        .find(|prop| prop.key() == key)
        .map(|prop| prop.to_string())
}

/// Replays the dump of a deck that it must describe completely.
fn replayed(file: &File) -> File {
    let dump = file.dump().expect("dump");
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    let copy = created()
        .batch(dump.items(), BatchMode::Atomic)
        .expect("replay")
        .into_file();
    let again = copy.dump().expect("second dump");
    assert_eq!(again.items(), dump.items());
    copy
}

fn warnings(file: &File) -> Vec<String> {
    let dump = file.dump().expect("dump");
    dump.warnings()
        .iter()
        .inspect(|warning| assert_eq!(warning.code(), Code::UnsupportedElement))
        .map(|warning| warning.message().to_string())
        .collect()
}

#[test]
fn backgrounds_formats_positions_and_the_slide_size_replay() {
    let cases = [
        (
            "/slide[2]",
            Props::new().with(Key::wire("background"), "FF0000"),
            [("background", "#FF0000")].as_slice(),
        ),
        (
            "/slide[1]/shape[2]",
            Props::new()
                .with(Key::wire("bold"), "true")
                .with(Key::wire("size"), "40")
                .with(Key::wire("color"), "FF0000"),
            &[("bold", "true"), ("size", "40pt"), ("color", "#FF0000")],
        ),
        (
            "/slide[2]/shape[1]",
            Props::new()
                .with(Key::wire("x"), "72pt")
                .with(Key::wire("y"), "36pt")
                .with(Key::wire("width"), "144pt")
                .with(Key::wire("height"), "72pt"),
            &[
                ("x", "2.54cm"),
                ("y", "1.27cm"),
                ("width", "5.08cm"),
                ("height", "2.54cm"),
            ],
        ),
        (
            "/",
            Props::new().with(Key::wire("slideSize"), "widescreen"),
            &[("slideSize", "widescreen")],
        ),
        (
            "/",
            Props::new()
                .with(Key::wire("slideWidth"), "600pt")
                .with(Key::wire("slideHeight"), "300pt"),
            &[("slideWidth", "600pt"), ("slideHeight", "300pt")],
        ),
    ];
    for (path, props, expected) in cases {
        let source = deck(vec![set(path, props)]);
        let copy = replayed(&source);
        for (key, expected) in expected {
            let source = value(&source, path, key);
            assert_eq!(value(&copy, path, key), source, "{path} {key}");
            if *key != "slideWidth" && *key != "slideHeight" {
                assert_eq!(source.as_deref(), Some(*expected), "{path} {key}");
            }
        }
    }
}

#[test]
fn a_plain_deck_dumps_only_its_slides_and_keeps_trailing_spaces() {
    let dump = deck(Vec::new()).dump().expect("dump");
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    // The `meta` item and two slides.
    assert_eq!(dump.items().len(), 3);
    let text = dump.items()[1]
        .props
        .as_ref()
        .and_then(|props| props.iter().find(|(key, _)| *key == "text"))
        .and_then(|(_, value)| value.as_text());
    assert_eq!(text, Some("One\nTwo "));
}

#[test]
fn content_that_no_command_restores_warns_once_for_each_kind() {
    let filled = deck(vec![
        set(
            "/slide[1]/shape[1]",
            Props::new().with(Key::wire("fill"), "00FF00"),
        ),
        set(
            "/slide[2]/shape[1]",
            Props::new().with(Key::wire("fill"), "00FF00"),
        ),
    ]);
    assert_eq!(
        warnings(&filled),
        ["PPT dump leaves out fills, lines, margins and rotations of placeholders"]
    );
    let partly = deck(vec![set(
        "/slide[1]/shape[2]/paragraph[1]/run[1]",
        Props::new().with(Key::wire("bold"), "true"),
    )]);
    assert_eq!(
        warnings(&partly),
        [
            "PPT dump leaves out paragraph formats and character formats that vary within a placeholder"
        ]
    );
}

#[test]
fn comments_masters_and_shapes_of_a_presentation_warn() {
    for (path, kinds) in [
        (
            "ole/ppt/graph-freeform.ppt",
            ["shapes, pictures", "slide masters"],
        ),
        (
            "poi/test-data/slideshow/WithComments.ppt",
            ["comments", "slide masters"],
        ),
    ] {
        let found = warnings(&super::eager(&fixture(path)));
        for kind in kinds {
            let count = found.iter().filter(|text| text.contains(kind)).count();
            assert_eq!(count, 1, "{path} {kind}: {found:?}");
        }
        let mut unique = found.clone();
        unique.dedup();
        assert_eq!(unique, found);
    }
}

#[test]
fn hundreds_of_moved_placeholders_replay() {
    let mut items: Vec<_> = (0..300)
        .map(|_| {
            slide(
                Props::new()
                    .with(Key::wire("title"), "Head")
                    .with(Key::wire("text"), "Body"),
            )
        })
        .collect();
    items.extend((1..=300).map(|n| {
        set(
            &format!("/slide[{n}]/shape[2]"),
            Props::new()
                .with(Key::wire("x"), "72pt")
                .with(Key::wire("y"), "144pt"),
        )
    }));
    let source = created()
        .batch(&items, BatchMode::Atomic)
        .expect("build deck")
        .into_file();
    let copy = replayed(&source);
    assert_eq!(
        value(&copy, "/slide[300]/shape[2]", "x").as_deref(),
        Some("2.54cm")
    );
}

#[test]
fn later_formats_that_exceed_the_replay_history_warn_and_the_rest_replays() {
    let mut items: Vec<_> = (0..200)
        .map(|n| {
            slide(
                Props::new()
                    .with(Key::wire("title"), "Head")
                    .with(Key::wire("text"), format!("Body {n}")),
            )
        })
        .collect();
    let base = created()
        .batch(&items, BatchMode::Atomic)
        .expect("build deck")
        .into_file();
    // Several batches: one history cannot hold this many formats.
    items = (1..=125)
        .map(|n| {
            set(
                &format!("/slide[{n}]/shape[2]"),
                Props::new().with(Key::wire("bold"), "true"),
            )
        })
        .collect();
    let mut file = base;
    for part in items.chunks(25) {
        file = file
            .batch(part, BatchMode::Atomic)
            .expect("format")
            .into_file();
    }
    let dump = file.dump().expect("dump");
    assert_eq!(dump.warnings().len(), 1, "{:?}", dump.warnings());
    let copy = created()
        .batch(dump.items(), BatchMode::Atomic)
        .expect("replay")
        .into_file();
    assert_eq!(super::previews(&copy).len(), 200);
}
