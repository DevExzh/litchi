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
        .inspect(|warning| {
            assert!(matches!(
                warning.code(),
                Code::UnsupportedElement | Code::LimitExceeded
            ));
        })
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
        [
            "PPT dump leaves out fills, lines, margins, rotations and the stacking order of placeholders"
        ]
    );
    let partly = deck(vec![set(
        "/slide[1]/shape[2]/paragraph[1]/run[1]",
        Props::new().with(Key::wire("bold"), "true"),
    )]);
    assert_eq!(
        warnings(&partly),
        [
            "PPT dump leaves out paragraph formats, text languages and character formats that vary within a placeholder or shape"
        ]
    );
}

#[test]
fn comments_masters_and_shapes_of_a_presentation_warn() {
    for (path, kinds) in [
        (
            "ole/ppt/graph-freeform.ppt",
            ["/slide[1]/picture[1]", "slide masters"],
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
    let formats = dump.items().len() - 201;
    assert!((80..125).contains(&formats), "{formats}");
    let [warning] = dump.warnings() else {
        panic!("{:?}", dump.warnings());
    };
    assert_eq!(warning.code(), Code::LimitExceeded);
    let message = warning.message().to_string();
    assert!(
        message.contains(&format!("{} commands for the text formats", 125 - formats)),
        "{message}"
    );
    let copy = created()
        .batch(dump.items(), BatchMode::Atomic)
        .expect("replay")
        .into_file();
    assert_eq!(super::previews(&copy).len(), 200);
}

/// Every property that `get` reports for these elements either has a value
/// here, which the dump must restore or name, or a reason to be absent. A
/// new property without an entry fails.
#[test]
fn every_property_of_a_slide_and_a_placeholder_is_dumped_or_named() {
    const DERIVED: &str = "";
    let placeholder: &[(&str, &str)] = &[
        // A new placeholder gets its own.
        ("id", DERIVED),
        ("name", "Foo"),
        ("alt", "Hello"),
        // It follows from the layout.
        ("placeholderType", DERIVED),
        ("x", "72pt"),
        ("y", "72pt"),
        ("width", "72pt"),
        ("height", "72pt"),
        ("rotation", "10"),
        // Not writable on a placeholder.
        ("flipH", DERIVED),
        ("flipV", "true"),
        ("hidden", "true"),
        ("list", "none"),
        ("font.latin", "Arial"),
        ("size", "20"),
        ("bold", "true"),
        ("italic", "true"),
        ("underline", "single"),
        ("color", "FF0000"),
        ("fill", "FF0000"),
        ("line", "FF0000"),
        ("lineWidth", "3pt"),
        ("valign", "bottom"),
        ("wrap", "false"),
        ("textDirection", "vertical90"),
        ("opacity", "50"),
        ("margin", "5pt"),
        ("align", "center"),
        ("direction", "rtl"),
        ("lineSpacing", "150%"),
        ("spaceBefore", "50%"),
        ("spaceAfter", "50%"),
        ("indent", "1cm"),
        ("marginLeft", "1cm"),
        ("font", "Arial"),
        ("font.ea", "Arial"),
        ("lang", "ja-JP"),
        ("link", "http://x.y/"),
        // It needs a link: another test sets both.
        ("tooltip", DERIVED),
        ("zorder", "1"),
    ];
    let slide: &[(&str, &str)] = &[
        ("name", "Foo"),
        ("slideNumber", DERIVED),
        ("hidden", "true"),
        ("background", "FF0000"),
        // They change a background that exists.
        ("background.alpha", DERIVED),
        ("background.mode", DERIVED),
        ("transition", "fade"),
        ("advanceTime", "2000"),
        ("advanceClick", "false"),
        // It changes a transition that exists.
        ("transitionSpeed", DERIVED),
        // `set` cannot create notes: a fixture shows their warning.
        ("notes", DERIVED),
        ("layout", "Two Content"),
        ("layoutType", "twoColumns"),
        // A new deck has one master.
        ("masterId", DERIVED),
        ("title", "Other"),
    ];
    let schema = litchi_ops::schema(FileFormat::Ppt);
    for (element, path, values) in [
        ("placeholder", "/slide[1]/shape[2]", placeholder),
        ("slide", "/slide[1]", slide),
    ] {
        let mut listed: Vec<&str> = values.iter().map(|(key, _)| *key).collect();
        let element = schema.element_named(element).expect("element");
        let mut known: Vec<&str> = element
            .properties()
            .filter(|property| property.get())
            .map(|property| property.name())
            .collect();
        listed.sort_unstable();
        known.sort_unstable();
        assert_eq!(known, listed, "{path}");
        for &(key, wanted) in values.iter().filter(|(_, wanted)| *wanted != DERIVED) {
            let file = deck(vec![set(path, Props::new().with(Key::wire(key), wanted))]);
            let before = value(&deck(Vec::new()), path, key);
            let after = value(&file, path, key);
            let dump = file.dump().expect("dump");
            if !dump.warnings().is_empty() {
                continue;
            }
            let copy = created()
                .batch(dump.items(), BatchMode::Atomic)
                .expect("replay")
                .into_file();
            assert_eq!(value(&copy, path, key), after, "{path} {key} is lost");
            assert!(
                before != after || matches!(key, "font" | "font.latin" | "text"),
                "{path} {key}: the value changes nothing"
            );
        }
    }
}

#[test]
fn hidden_text_stays_hidden_and_links_keep_their_tips() {
    let link = Props::new()
        .with(Key::wire("link"), "https://example.invalid/a")
        .with(Key::wire("tooltip"), "Tip");
    let copy = replayed(&deck(vec![
        set(
            "/slide[1]/shape[2]",
            Props::new().with(Key::wire("hidden"), "true"),
        ),
        set("/slide[1]/shape[1]", link),
        set(
            "/slide[2]/shape[1]",
            Props::new().with(Key::wire("link"), "slide[1]"),
        ),
    ]));
    for (path, key, expected) in [
        ("/slide[1]/shape[2]", "hidden", "true"),
        ("/slide[2]/shape[2]", "hidden", "false"),
        ("/slide[1]/shape[1]", "link", "https://example.invalid/a"),
        ("/slide[1]/shape[1]", "tooltip", "Tip"),
        ("/slide[2]/shape[1]", "link", "slide[1]"),
    ] {
        assert_eq!(value(&copy, path, key).as_deref(), Some(expected), "{path}");
    }
}

#[test]
fn the_footer_of_a_presentation_warns() {
    let shown = "poi/test-data/slideshow/bug58144-headers-footers-2003.ppt";
    let found = warnings(&super::eager(&fixture(shown)));
    assert!(
        found
            .iter()
            .any(|text| text.contains("headers and footers")),
        "{found:?}"
    );
    // This one holds a date format, but shows nothing.
    let unshown = "poi/test-data/slideshow/WithComments.ppt";
    let found = warnings(&super::eager(&fixture(unshown)));
    assert!(
        !found
            .iter()
            .any(|text| text.contains("headers and footers")),
        "{found:?}"
    );
}

#[test]
fn text_that_cannot_be_hidden_again_is_left_out() {
    // Long names make every revision large.
    let name = "n".repeat(8000);
    let slides: Vec<_> = (1..=100)
        .map(|n| {
            slide(
                Props::new()
                    .with(Key::wire("name"), name.clone())
                    .with(Key::wire("title"), format!("Title {n}"))
                    .with(Key::wire("text"), format!("Secret {n}")),
            )
        })
        .collect();
    let mut file = created()
        .batch(&slides, BatchMode::Atomic)
        .expect("slides")
        .into_file();
    let hide: Vec<_> = (1..=100)
        .map(|n| {
            set(
                &format!("/slide[{n}]/shape[2]"),
                Props::new().with(Key::wire("hidden"), "true"),
            )
        })
        .collect();
    for part in hide.chunks(25) {
        file = file
            .batch(part, BatchMode::Atomic)
            .expect("hide")
            .into_file();
    }
    let dump = file.dump().expect("dump");
    let found = warnings(&file);
    assert!(
        found.iter().any(|text| text.contains("hidden text")),
        "{found:?}"
    );
    let copy = created()
        .batch(dump.items(), BatchMode::Atomic)
        .expect("replay")
        .into_file();
    let all = format!("{}\n", copy.text().expect("text"));
    assert!(
        all.contains("Title 100\n") && all.contains("Secret 1\n"),
        "{all}"
    );
    let (mut hidden, mut missing) = (0, 0);
    for n in 1..=100 {
        let path = format!("/slide[{n}]/shape[2]");
        if value(&copy, &path, "hidden").as_deref() == Some("true") {
            hidden += 1;
        } else {
            assert!(!all.contains(&format!("Secret {n}\n")), "{path} is visible");
            missing += 1;
        }
    }
    assert!(
        hidden > 0 && missing > 0,
        "{hidden} hidden, {missing} missing"
    );
}

#[test]
fn speaker_notes_warn() {
    let noted = "office-interop/libreoffice-resaved/45543-transition-litchi.ppt";
    let found = warnings(&super::eager(&fixture(noted)));
    assert!(
        found.iter().any(|text| text.contains("speaker notes")),
        "{found:?}"
    );
}

#[test]
fn a_format_without_text_warns() {
    let file = deck(vec![
        set(
            "/slide[1]/shape[2]",
            Props::new().with(Key::wire("text"), ""),
        ),
        set(
            "/slide[1]/shape[2]",
            Props::new().with(Key::wire("underline"), "single"),
        ),
    ]);
    let found = warnings(&file);
    assert!(
        matches!(&found[..], [text] if text.contains("character formats")),
        "{found:?}"
    );
}

#[test]
fn a_jump_tip_is_readable_but_only_the_jump_can_be_replayed() {
    use litchi_ppt::writer::{Builder, Hyperlink};
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_slide().unwrap();
    writer.add_textbox(slide, 16, 28, 630, 26, "Link").unwrap();
    let id = writer.add_hyperlink_with_tip(Hyperlink::next_slide(), Some("Next".into()));
    writer.set_last_shape_hyperlink(slide, id).unwrap();
    let bytes = writer.build().unwrap().to_bytes().unwrap();
    let file = litchi_ops::open_bytes(bytes).unwrap();
    let path = "/slide[1]/shape[1]";
    assert_eq!(value(&file, path, "tooltip").as_deref(), Some("Next"));
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("screen tips"))
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = created().batch(dump.items(), mode).unwrap();
        assert_eq!(
            value(replay.file(), path, "link").as_deref(),
            Some("nextslide")
        );
    }
}
