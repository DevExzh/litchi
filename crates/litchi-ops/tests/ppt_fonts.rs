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
    for name in ["", "A typeface name of more than thirty-one units"] {
        let error = source
            .batch(
                [text_box(Props::new().with(Key::wire("font"), name))],
                BatchMode::Atomic,
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{name:?}");
    }
}
