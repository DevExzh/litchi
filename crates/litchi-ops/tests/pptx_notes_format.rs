//! The reading direction and language of PPTX speaker notes.
#![cfg(feature = "pptx")]

use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, Props, create};

const NOTES: &str = "/slide[1]/notes";

fn add(props: &[(&'static str, &'static str)]) -> File {
    try_add(props).unwrap()
}

fn try_add(props: &[(&'static str, &'static str)]) -> litchi_ops::Result<File> {
    let mut file = create(litchi_core::FileFormat::Pptx).unwrap();
    if file.query("slide").unwrap().count() == 0 {
        file = file.add("/", NewNode::wire("slide")).unwrap().file;
    }
    let mut node = NewNode::wire("notes");
    for (key, value) in props {
        node = node.prop(Key::wire(*key), *value);
    }
    Ok(file.add("/slide[1]", node)?.file)
}

fn set(file: &File, props: &[(&'static str, &'static str)]) -> litchi_ops::Result<File> {
    file.set(NOTES, Props::from_wire(props.iter().copied()))
}

fn value(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    let mut format = node.view().format().unwrap();
    format.find(|p| p.key() == key).map(|p| p.to_string())
}

fn item(props: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(NOTES.into());
    item.props = Some(Props::from_wire(props.iter().copied()));
    item
}

#[test]
fn notes_take_a_direction_and_a_language() {
    let file = add(&[
        ("text", "one\ntwo"),
        ("direction", "rtl"),
        ("lang", "ar-SA"),
    ]);
    for paragraph in ["paragraph[1]", "paragraph[2]"] {
        let paragraph = format!("{NOTES}/{paragraph}");
        assert_eq!(
            value(&file, &paragraph, "direction").as_deref(),
            Some("rtl")
        );
        let run = format!("{paragraph}/run[1]");
        assert_eq!(value(&file, &run, "lang").as_deref(), Some("ar-SA"));
    }
    assert_eq!(value(&file, NOTES, "text").as_deref(), Some("one\ntwo"));

    let same = set(&file, &[("dir", "rtl"), ("lang", "ar-SA")]).unwrap();
    assert!(same.to_bytes().unwrap() == file.to_bytes().unwrap());
    let first = format!("{NOTES}/paragraph[1]");
    let next = set(&file, &[("direction", "ltr"), ("text", "three")]).unwrap();
    assert_eq!(value(&next, NOTES, "text").as_deref(), Some("three"));
    assert_ne!(value(&next, &first, "direction").as_deref(), Some("rtl"));
}

#[test]
fn a_direction_there_and_back_in_one_batch_ends_where_it_began() {
    let file = add(&[("text", "one"), ("direction", "rtl"), ("lang", "he-IL")]);
    let items = [
        item(&[("direction", "ltr"), ("lang", "en-US")]),
        item(&[("direction", "rtl"), ("lang", "he-IL")]),
    ];
    let commit = file
        .batch([&items[0], &items[1]], BatchMode::Atomic)
        .unwrap();
    assert!(commit.file().to_bytes().unwrap() == file.to_bytes().unwrap());

    let commit = file.batch([&items[0]], BatchMode::Atomic).unwrap();
    let back = commit.patch().inverse().apply(commit.file()).unwrap();
    assert!(back.to_bytes().unwrap() == file.to_bytes().unwrap());
}

#[test]
fn what_notes_do_not_take_is_named_and_can_be_skipped() {
    let file = add(&[("text", "one")]);
    let error = set(&file, &[("direction", "up")]).unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.property_wire(), Some("direction"));
    let error = set(&file, &[("direction", "rtl"), ("dir", "ltr")]).unwrap_err();
    assert_eq!(error.code(), Code::InvalidArgument);
    // Notes without text are no notes, so there is nothing to format.
    let error = try_add(&[("Direction", "rtl")]).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("Direction"));
    let error = try_add(&[]).unwrap_err();
    assert_eq!(error.code(), Code::PathNotFound);
    assert!(error.to_string().contains("give their `text`"), "{error}");

    let item = item(&[("Bevel", "circle"), ("lang", "fr-FR")]);
    let warn = Options::new().unsupported(Unsupported::Warn);
    let run = format!("{NOTES}/paragraph[1]/run[1]");
    let saved = file.apply_with(&item, &warn).unwrap();
    assert_eq!(saved.value().warnings[0].property_wire(), Some("Bevel"));
    assert_eq!(value(saved.file(), &run, "lang").as_deref(), Some("fr-FR"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let saved = file.batch_with([&item], &warn.mode(mode)).unwrap();
        let ItemResult::Applied(applied) = &saved.value()[0] else {
            panic!("the language is supported");
        };
        assert_eq!(applied.warnings.len(), 1);
        assert_eq!(value(saved.file(), &run, "lang").as_deref(), Some("fr-FR"));
    }
}
