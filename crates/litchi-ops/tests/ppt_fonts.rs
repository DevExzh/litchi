//! Typefaces that a PPT presentation gains with the text that uses them.

#![cfg(feature = "ppt")]

use litchi_ops::{BatchItem, BatchMode, Code, File, Key, NewNode, Props};

fn sample() -> File {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ole/ppt/SampleShow.ppt"
    );
    litchi_ops::open_bytes(std::fs::read(path).unwrap()).unwrap()
}

fn font(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    let view = node.view();
    let mut format = view.format().unwrap();
    format
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
}

/// The names in the font list of the presentation.
fn list(file: &File) -> Vec<String> {
    let bytes = file.to_bytes().unwrap();
    let package = litchi_ppt::Package::from_bytes(&bytes).unwrap();
    let presentation = package.presentation().unwrap();
    let base = presentation.base_fonts().unwrap().unwrap();
    base.fonts.into_iter().map(|font| font.name).collect()
}

fn text_box(props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/slide[1]".into());
    item.kind = Some("textbox".into());
    item.props = Some(
        props
            .with(Key::wire("text"), "Words")
            .with(Key::wire("width"), "2in")
            .with(Key::wire("height"), "1in"),
    );
    item
}

#[test]
fn a_new_typeface_joins_the_font_list_once() {
    let source = sample();
    let before = list(&source);
    let commit = source
        .edit(|edit| {
            let path = edit.add(
                "/slide[1]",
                NewNode::wire("textbox")
                    .prop(Key::wire("text"), "One\nTwo")
                    .prop(Key::wire("width"), "2in")
                    .prop(Key::wire("height"), "1in")
                    .prop(Key::wire("font"), "Noto Serif")
                    .prop(Key::wire("font.ea"), "Noto Sans CJK JP"),
            )?;
            Ok(path.to_string())
        })
        .unwrap();
    let path = commit.value().clone();
    let file = commit.file();
    assert_eq!(font(file, &path, "font").as_deref(), Some("Noto Serif"));
    let mut expected = before.clone();
    expected.extend(["Noto Serif".to_owned(), "Noto Sans CJK JP".to_owned()]);
    assert_eq!(list(file), expected);
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(file)
            .unwrap()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );

    // The case of the name does not matter, and a known typeface stays alone.
    let named = file
        .set(
            &*format!("{path}/paragraph[2]"),
            Props::new().with(Key::wire("font"), "noto serif"),
        )
        .unwrap();
    assert_eq!(list(&named), expected);
    let replaced = named
        .set(
            &*format!("{path}/paragraph[2]/run[1]"),
            Props::new().with(Key::wire("font"), "Lora"),
        )
        .unwrap();
    expected.push("Lora".to_owned());
    assert_eq!(list(&replaced), expected);
    let run = format!("{path}/paragraph[2]/run[1]");
    assert_eq!(font(&replaced, &run, "font").as_deref(), Some("Lora"));
}

#[test]
fn groups_of_text_boxes_share_new_typefaces() {
    let source = sample();
    let before = list(&source).len();
    let names = ["Lora", "Inter", "Lora", "Inter", "Lora"];
    let items = names.map(|name| text_box(Props::new().with(Key::wire("font"), name)));
    let added = source.batch(&items, BatchMode::Atomic).unwrap();
    assert_eq!(list(added.file())[before..], ["Lora", "Inter"]);
    let mut shown = Vec::new();
    for result in added.value() {
        let litchi_ops::batch::ItemResult::Applied(applied) = result else {
            panic!("every text box is added");
        };
        let path = applied.path.as_ref().unwrap().to_string();
        shown.extend(font(added.file(), &path, "font"));
    }
    assert_eq!(shown, names);
}

#[test]
fn a_name_that_the_format_cannot_hold_is_refused() {
    let source = sample();
    for (name, code) in [
        ("", Code::InvalidValue),
        (" Arial ", Code::InvalidValue),
        ("+mn-lt", Code::InvalidValue),
        ("+mj-ea", Code::InvalidValue),
        (
            "A typeface name of more than thirty-one units",
            Code::UnsupportedProperty,
        ),
    ] {
        let error = source
            .batch(
                [text_box(Props::new().with(Key::wire("font"), name))],
                BatchMode::Atomic,
            )
            .unwrap_err();
        assert_eq!(error.code(), code, "{name:?}");
    }
}

#[test]
fn a_replayed_dump_keeps_the_typefaces() {
    let mut slide = BatchItem::new("add");
    slide.parent = Some("/".into());
    slide.kind = Some("slide".into());
    slide.props = Some(
        Props::new()
            .with(Key::wire("title"), "Head")
            .with(Key::wire("text"), "Body"),
    );
    let mut title = BatchItem::new("set");
    title.path = Some("/slide[1]/shape[1]".into());
    title.props = Some(Props::new().with(Key::wire("font"), "Lora"));
    let fonts = |names: [&'static str; 2]| {
        let [latin, asian] = names.map(str::to_owned);
        let props = Props::new().with(Key::wire("font"), latin);
        text_box(props.with(Key::wire("font.ea"), asian))
    };
    let items = [
        slide,
        title,
        fonts(["Inter", "Yu Mincho"]),
        fonts(["Lora", "Yu Gothic"]),
    ];
    let new = || litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    let source = new().batch(&items, BatchMode::Atomic).unwrap();
    let dump = source.file().dump().unwrap();
    let replay = new().batch(dump.items(), BatchMode::Atomic).unwrap();
    for (path, key) in [
        ("/slide[1]/shape[1]", "font"),
        ("/slide[1]/shape[3]", "font"),
        ("/slide[1]/shape[3]", "font.ea"),
        ("/slide[1]/shape[4]", "font"),
        ("/slide[1]/shape[4]", "font.ea"),
    ] {
        let expected = font(source.file(), path, key);
        assert!(expected.is_some(), "{path} {key}");
        assert_eq!(font(replay.file(), path, key), expected, "{path} {key}");
    }
}

#[test]
fn a_dump_leaves_out_a_typeface_without_a_name() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/slideshow/bug61881.ppt"
    );
    let source = litchi_ops::open_bytes(std::fs::read(path).unwrap()).unwrap();
    let dump = source.dump().unwrap();
    let kept = dump.items().iter().any(|item| {
        let props = item.props.as_ref();
        let text = props.and_then(|props| props.get(Key::wire("text")));
        text.and_then(|text| text.as_text())
            .is_some_and(|text| text.contains("Highly probable"))
    });
    assert!(kept, "the text box stays without its font");
}
