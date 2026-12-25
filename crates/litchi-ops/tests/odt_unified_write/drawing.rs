use super::{Code, File, FileFormat, NewNode, prop, regressions::document, reopen, text};
use litchi_ops::{
    BatchItem, BatchMode, ItemResult, Key, Props,
    batch::{Options, Unsupported},
};

const P: &str = "/body/p[1]";
const IMAGE: &str = "/body/p[1]/frame[1]/picture[1]";
const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";

fn blank() -> File {
    litchi_ops::create(FileFormat::Odt).unwrap()
}

fn picture(file: File) -> File {
    file.add(
        P,
        NewNode::wire("picture")
            .prop(Key::wire("src"), PNG)
            .prop(Key::wire("width"), "4cm")
            .prop(Key::wire("alt"), "X & Y")
            .prop(Key::wire("anchor"), true)
            .prop(Key::wire("hPosition"), "1cm")
            .prop(Key::wire("vAlign"), "center")
            .prop(Key::wire("wrap"), "square"),
    )
    .unwrap()
    .file
}

fn sample() -> File {
    picture(blank().add("/body", NewNode::wire("p")).unwrap().file)
}

#[test]
fn picture_frames_replay_and_equal_values_leave_original_bytes() {
    for file in [sample(), picture(document("", "<text:p>caption</text:p>"))] {
        let file = reopen(&file);
        let dump = file.dump().unwrap();
        let replay = blank().batch(dump.items(), BatchMode::Atomic).unwrap();
        for doc in [&file, replay.file()] {
            for (key, expected) in [
                ("width", "4cm"),
                ("height", "2cm"),
                ("alt", "X & Y"),
                ("anchor", "true"),
                ("hPosition", "28.35pt"),
                ("vAlign", "center"),
                ("wrap", "square"),
            ] {
                assert_eq!(prop(doc, IMAGE, key).as_deref(), Some(expected), "{key}");
                let set = doc.set(IMAGE, Props::from_wire([(key, expected)])).unwrap();
                assert_eq!(doc.to_bytes().unwrap(), set.to_bytes().unwrap(), "{key}");
            }
            assert_eq!(text(doc, P), text(&file, P));
            let set = doc.set(IMAGE, Props::from_wire([("src", PNG)])).unwrap();
            assert_eq!(doc.to_bytes().unwrap(), set.to_bytes().unwrap());
        }
    }
}

#[test]
fn image_resource_survives_until_the_last_use() {
    let file = sample()
        .add(
            P,
            NewNode::wire("picture").prop(Key::wire("src"), "odf:Pictures/image1.png"),
        )
        .unwrap()
        .file;
    let dump = file.dump().unwrap();
    assert_eq!(
        serde_json::to_string(&dump)
            .unwrap()
            .matches("data:image/")
            .count(),
        1
    );
    let replay = blank().batch(dump.items(), BatchMode::Atomic).unwrap();
    let one = replay.file().remove(IMAGE).unwrap();
    assert_eq!(
        prop(&one, IMAGE, "src").as_deref(),
        Some("Pictures/image1.png")
    );
    let none = one.remove(IMAGE).unwrap();
    let bytes = none.to_bytes().unwrap();
    let archive = litchi_odf_common::core::OwnedPackage::from_bytes(bytes).unwrap();
    assert!(!archive.has_file("Pictures/image1.png").unwrap());
    let manifest = String::from_utf8(archive.get_file("META-INF/manifest.xml").unwrap()).unwrap();
    assert!(!manifest.contains("Pictures/image1.png"));
    assert_eq!(reopen(&none).query("frame").unwrap().count(), 0);
}

#[test]
fn changes_to_an_automatic_style_are_local_and_batch_sets_see_prior_writes() {
    let file = sample();
    let file = file
        .add(
            P,
            NewNode::wire("textbox")
                .prop(Key::wire("text"), "a  b")
                .prop(Key::wire("anchor"), true)
                .prop(Key::wire("wrap"), "square"),
        )
        .unwrap()
        .file;
    let path = "/body/p[1]/frame[2]/textbox[1]";
    let updated = file
        .set(
            path,
            Props::from_wire([("text", "new  text"), ("wrap", "none")]),
        )
        .unwrap();
    assert_eq!(text(&updated, path), "new  text");
    let dump = updated.dump().unwrap();
    let replay = blank().batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(text(replay.file(), path), "new  text");
    assert_eq!(prop(&updated, IMAGE, "wrap").as_deref(), Some("square"));
    for (key, first, last) in [
        ("wrap", "none", "square"),
        ("hPosition", "2cm", "28.35pt"),
        ("vPosition", "12pt", "3pt"),
        ("hRelative", "margin", "page"),
        ("vRelative", "paragraph", "page"),
        ("hAlign", "center", "left"),
        ("vAlign", "bottom", "center"),
        ("anchor", "false", "true"),
        ("relativeHeight", "7", "4"),
        ("behindText", "true", "false"),
        ("width", "1cm", "4cm"),
        ("height", "1cm", "2cm"),
        ("alt", "changed", "X & Y"),
    ] {
        let file = file.set(IMAGE, Props::from_wire([(key, last)])).unwrap();
        let items = [first, last].map(|value| {
            let mut item = BatchItem::new("set");
            item.path = Some(IMAGE.into());
            item.props = Some(Props::from_wire([(key, value)]));
            item
        });
        let batch = file.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(prop(batch.file(), IMAGE, key).as_deref(), Some(last));
    }
}

#[test]
fn warnings_keep_valid_assignments_and_invalid_values_fail() {
    let src = sample();
    for (name, value) in [
        ("WrAp", "tight"),
        ("hAlign", "outside"),
        ("vRelative", "topMargin"),
        ("link", "https://example.org/"),
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(IMAGE.into());
        item.props = Some(Props::from_wire([(name, value), ("alt", "other")]));
        let error = src.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some(name));
        let warn = Options::new().unsupported(Unsupported::Warn);
        let edit = src.apply_with(&item, &warn).unwrap();
        assert_eq!(prop(edit.file(), IMAGE, "alt").as_deref(), Some("other"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edit = src
                .batch_with(
                    [&item],
                    &Options::new().mode(mode).unsupported(Unsupported::Warn),
                )
                .unwrap();
            let ItemResult::Applied(result) = &edit.value()[0] else {
                panic!("batch refused {name}")
            };
            assert_eq!(result.warnings[0].property_wire(), Some(name));
            assert_eq!(prop(edit.file(), IMAGE, "alt").as_deref(), Some("other"));
        }
    }
    for (args, code) in [
        (
            [("hPosition", "28.35pt"), ("hAlign", "left")],
            Code::UnsupportedProperty,
        ),
        (
            [("hAlign", "left"), ("hPosition", "28.35pt")],
            Code::UnsupportedProperty,
        ),
        ([("wrap", "garbage"), ("alt", "other")], Code::InvalidValue),
    ] {
        assert_eq!(
            src.set(IMAGE, Props::from_wire(args)).unwrap_err().code(),
            code
        );
    }
}

#[test]
fn frame_changes_keep_alternatives_and_neighbouring_styles() {
    let style = r#"<style:style style:name="Pic" style:family="graphic"><style:graphic-properties style:wrap="parallel" style:mirror="horizontal"/></style:style>"#;
    let image = r#"<draw:image xlink:href="Pictures/backup.png" xlink:show="embed"/>"#;
    let frame = format!(
        r#"<draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" draw:style-name="Pic" text:anchor-type="paragraph" svg:width="3cm"><draw:image xlink:href="Pictures/source.svg"/>{image}<svg:desc>old</svg:desc></draw:frame>"#
    );
    let file = document(
        style,
        &format!("<text:p>{frame}caption</text:p><text:p>{frame}</text:p>"),
    );
    let edited = file
        .set(
            IMAGE,
            Props::from_wire([("wrap", "topAndBottom"), ("alt", "other")]),
        )
        .unwrap();
    assert_eq!(
        prop(&edited, IMAGE, "wrap").as_deref(),
        Some("topAndBottom")
    );
    assert_eq!(
        prop(&edited, "/body/p[2]/frame[1]/picture[1]", "wrap").as_deref(),
        Some("square")
    );
    let removed = edited.remove(IMAGE).unwrap();
    let raw = String::from_utf8(removed.to_bytes().unwrap()).unwrap();
    assert_eq!(raw.matches(image).count(), 2);
    assert!(raw.contains(&frame));
    assert_eq!(text(&removed, P), "caption");
    assert_eq!(prop(&removed, IMAGE, "alt").as_deref(), Some("other"));
}
