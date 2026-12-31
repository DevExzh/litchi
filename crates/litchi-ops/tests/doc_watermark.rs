//! Word keeps a separate drawing in each header, with a shared picture store.
#![cfg(feature = "doc")]

use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Props,
    batch::{Options, Unsupported},
    open_bytes,
};

const TEXT: &[u8] = include_bytes!("../../../test-data/word/watermarks/text.doc");
const PICTURE: &[u8] = include_bytes!("../../../test-data/word/watermarks/picture.doc");
const PATH: &str = "/watermark";

fn read(file: &File, key: &str) -> Option<String> {
    file.get(PATH)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

fn set(props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(PATH.into());
    item.props = Some(props);
    item
}

fn batch(source: &File, items: &[BatchItem<'_>]) -> File {
    let mut result = None;
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = source.batch(items, mode).unwrap();
        assert!(
            commit
                .value()
                .iter()
                .all(|i| matches!(i, ItemResult::Applied(_)))
        );
        let restored = commit.patch().inverse().apply(commit.file()).unwrap();
        assert!(restored.to_bytes().unwrap() == source.to_bytes().unwrap());
        let bytes = commit.file().to_bytes().unwrap();
        assert!(result.replace(bytes.clone()).is_none_or(|old| old == bytes));
    }
    open_bytes(result.unwrap()).unwrap()
}

#[test]
fn word_header_copies_are_one_mark() {
    let file = open_bytes(TEXT.to_vec()).unwrap();
    assert_eq!(file.query("watermark").unwrap().count(), 1);
    for (key, value) in [
        ("text", "PRIVATE"),
        ("font", "Arial"),
        ("color", "#A1B2C3"),
        ("rotation", "315"),
        ("opacity", "0.5"),
        ("size", "1pt"),
        ("width", "439.9pt"),
        ("height", "219.95pt"),
    ] {
        assert_eq!(read(&file, key).as_deref(), Some(value), "{key}");
    }
    let picture = open_bytes(PICTURE.to_vec()).unwrap();
    assert_eq!(read(&picture, "text"), None);
    assert_eq!(read(&picture, "width").as_deref(), Some("300pt"));
    let other =
        open_bytes(include_bytes!("../../../test-data/ole/doc/watermark.doc").to_vec()).unwrap();
    assert_eq!(read(&other, "text").as_deref(), Some("DRAFT CONTRACT"));
}

#[test]
fn remove_every_copy_and_undo_exactly() {
    for bytes in [
        TEXT,
        PICTURE,
        include_bytes!("../../../test-data/ole/doc/watermark.doc"),
    ] {
        let file = open_bytes(bytes.to_vec()).unwrap();
        let mut remove = BatchItem::new("remove");
        remove.path = Some(PATH.into());
        let after = batch(&file, &[remove]);
        assert_eq!(after.query("watermark").unwrap().count(), 0);
        assert_eq!(after.query("picture").unwrap().count(), 0);
        assert_eq!(
            file.text().unwrap().replace('\x08', ""),
            after.text().unwrap()
        );
        assert!(file.remove(PATH).unwrap().to_bytes().unwrap() == after.to_bytes().unwrap());
    }
}

#[test]
fn change_all_headers_and_observe_staged_values() {
    let file = open_bytes(TEXT.to_vec()).unwrap();
    let original = Props::from_wire([
        ("text", "PRIVATE"),
        ("color", "#A1B2C3"),
        ("font", "Arial"),
        ("rotation", "315"),
    ]);
    let changes = Props::from_wire([
        ("rotation", "25"),
        ("font", "Calibri"),
        ("color", "#102030FF"),
        ("text", "Résumé 📌"),
    ]);
    assert!(
        file.set(PATH, original.clone())
            .unwrap()
            .to_bytes()
            .unwrap()
            == TEXT
    );
    let after = batch(&file, &[set(changes.clone())]);
    assert_eq!(read(&after, "text").as_deref(), Some("Résumé 📌"));
    assert_eq!(read(&after, "color").as_deref(), Some("#102030"));
    let bytes = after.to_bytes().unwrap();
    assert!(
        after
            .set(PATH, changes.clone())
            .unwrap()
            .to_bytes()
            .unwrap()
            == bytes
    );
    let restored = batch(&file, &[set(changes), set(original)]);
    for key in ["text", "color", "font", "rotation"] {
        assert_eq!(read(&file, key), read(&restored, key));
    }
}

#[test]
fn picture_warns_by_original_key_but_turns_in_both_orders() {
    let file = open_bytes(PICTURE.to_vec()).unwrap();
    for key in ["TeXt", "FoNt", "CoLoR"] {
        let mut pairs = [(key, "#112233"), ("rotation", "30")];
        for _ in 0..2 {
            pairs.reverse();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
                let commit = file
                    .batch_with(&[set(Props::from_wire(pairs))], &options)
                    .unwrap();
                let ItemResult::Applied(item) = &commit.value()[0] else {
                    panic!("expected a warning")
                };
                assert_eq!(item.warnings[0].code(), Code::UnsupportedProperty);
                assert_eq!(item.warnings[0].property_wire(), Some(key));
                assert_eq!(read(commit.file(), "rotation").as_deref(), Some("30"));
            }
        }
    }
}

#[test]
fn equal_first_copy_still_updates_the_others_without_resizing() {
    let mixed = open_bytes(include_bytes!("../../../test-data/word/watermarks/mixed.doc").to_vec())
        .unwrap();
    let props = Props::from_wire([
        ("text", "PRIVATE"),
        ("color", "FFA1B2C3"),
        ("font", "Arial"),
        ("rotation", "-45"),
    ]);
    assert_eq!(read(&mixed, "text").as_deref(), Some("PRIVATE"));
    let after = batch(&mixed, &[set(props)]);
    let package = litchi_doc::Package::from_bytes(&after.to_bytes().unwrap()).unwrap();
    let marks = package.document().watermarks().unwrap();
    assert_eq!(marks.len(), 3);
    for mark in marks {
        assert_eq!(mark.text.as_deref(), Some("PRIVATE"));
        assert_eq!(mark.color, Some((161, 178, 195)));
        assert_eq!(mark.font.as_deref(), Some("Arial"));
        assert_eq!(mark.rotation, 315 << 16);
        assert_eq!(mark.extent(), Some((8798, 4399)));
    }
    let turned = after
        .set(PATH, Props::from_wire([("rotation", "45")]))
        .unwrap();
    assert_eq!(read(&turned, "width").as_deref(), Some("439.9pt"));
    assert_eq!(read(&turned, "height").as_deref(), Some("219.95pt"));
}

#[test]
fn adjacent_wordart_is_not_a_watermark() {
    let bytes = include_bytes!("../../../test-data/word/watermarks/neighbors.doc");
    let source = open_bytes(bytes.to_vec()).unwrap();
    let removed = source.remove(PATH).unwrap();
    let package = litchi_doc::Package::from_bytes(&removed.to_bytes().unwrap()).unwrap();
    assert_eq!(package.document().header_shape_positions().len(), 3);
    assert!(package.document().watermarks().unwrap().is_empty());
}

#[test]
fn invalid_and_duplicate_keys_cannot_partially_apply() {
    let file = open_bytes(TEXT.to_vec()).unwrap();
    for pair in [
        ("TeXt", ""),
        ("CoLoR", "garbage"),
        ("ROTATION", "nan"),
        ("Opacity", "101%"),
        ("opacity", "-1"),
        ("width", "0pt"),
        ("height", "-2cm"),
        ("size", "NaN"),
        ("font", "\0"),
        ("TEXT", "other"),
    ] {
        let mut keys = [("text", "different"), pair];
        for _ in 0..2 {
            let err = file.set(PATH, Props::from_wire(keys)).unwrap_err();
            assert_eq!(err.code(), Code::InvalidValue);
            keys.reverse();
        }
    }
    assert!(file.to_bytes().unwrap() == TEXT);
}

#[test]
fn a_refused_fill_still_applies_the_other_property() {
    let file = open_bytes(TEXT.to_vec()).unwrap();
    for color in ["#33445580", "80334455", "auto"] {
        let props = Props::from_wire([("CoLoR", color), ("text", "New")]);
        let err = file.set(PATH, props.clone()).unwrap_err();
        assert_eq!(err.property_wire(), Some("CoLoR"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let commit = file.batch_with(&[set(props.clone())], &options).unwrap();
            assert_eq!(read(commit.file(), "text").as_deref(), Some("New"));
            assert_eq!(read(commit.file(), "color").as_deref(), Some("#A1B2C3"));
        }
    }
}

#[test]
fn text_fill_font_and_frame_are_independent_of_rotation() {
    let source = open_bytes(TEXT.to_vec()).unwrap();
    let mut changes = [
        ("opacity", "25%"),
        ("width", "350pt"),
        ("height", "121pt"),
        ("size", "24pt"),
        ("rotation", "90"),
    ];
    let original = Props::from_wire([
        ("opacity", "0.5"),
        ("width", "439.9pt"),
        ("height", "219.95pt"),
        ("size", "1pt"),
        ("rotation", "315"),
    ]);
    assert!(
        source
            .set(PATH, original.clone())
            .unwrap()
            .to_bytes()
            .unwrap()
            == TEXT
    );
    for _ in 0..2 {
        changes.reverse();
        let props = Props::from_wire(changes);
        let result = batch(&source, &[set(props.clone())]);
        let bytes = result.to_bytes().unwrap();
        let marks = litchi_doc::Package::from_bytes(&bytes)
            .unwrap()
            .document()
            .watermarks()
            .unwrap();
        assert_eq!(marks.len(), 3);
        for mark in marks {
            assert_eq!(mark.size, Some(24 << 16));
            assert_eq!(mark.opacity, Some(1 << 14));
            assert_eq!(mark.extent(), Some((7000, 2420)));
            assert_eq!(mark.rotation, 90 << 16);
        }
        assert!(result.set(PATH, props.clone()).unwrap().to_bytes().unwrap() == bytes);
        let back = batch(&source, &[set(props), set(original.clone())]);
        for (key, _) in changes {
            assert_eq!(read(&back, key), read(&source, key));
        }
    }
}

#[test]
fn frame_only_edits_keep_the_other_dimension_and_the_image() {
    let picture = open_bytes(PICTURE.to_vec()).unwrap();
    let props = Props::from_wire([("width", "275pt")]);
    let updated = picture.set(PATH, props.clone()).unwrap();
    assert_eq!(read(&updated, "width").as_deref(), Some("275pt"));
    assert_eq!(read(&updated, "height"), read(&picture, "height"));
    assert!(updated.set(PATH, props).unwrap().to_bytes().unwrap() == updated.to_bytes().unwrap());
    for (key, value) in [("SiZe", "12pt"), ("OpAcItY", "0.25")] {
        let mut pairs = [(key, value), ("height", "140pt")];
        for _ in 0..2 {
            pairs.reverse();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
                let commit = picture
                    .batch_with(&[set(Props::from_wire(pairs))], &options)
                    .unwrap();
                let ItemResult::Applied(item) = &commit.value()[0] else {
                    panic!("expected a warning")
                };
                assert_eq!(item.warnings[0].property_wire(), Some(key));
                assert_eq!(read(commit.file(), "height").as_deref(), Some("140pt"));
            }
        }
    }
}

#[test]
fn create_replay_and_undo_text_watermarks() {
    use litchi_ops::{NewNode, create};
    let blank = create(litchi_core::FileFormat::Doc).unwrap();
    for file in [
        blank.clone(),
        open_bytes(include_bytes!("../../../test-data/ole/doc/DiffFirstPageHeadFoot.doc").to_vec())
            .unwrap(),
        open_bytes(include_bytes!("../../../test-data/ole/doc/objects/graph.doc").to_vec())
            .unwrap(),
        open_bytes(
            include_bytes!("../../../test-data/microsoft-office/word/word-visual-objects.doc")
                .to_vec(),
        )
        .unwrap(),
    ] {
        let props = Props::from_wire([
            ("text", "Report"),
            ("color", "#A1B2C3"),
            ("font", "Arial"),
            ("rotation", "90"),
            ("opacity", "25%"),
            ("size", "24pt"),
            ("width", "350pt"),
            ("height", "121pt"),
        ]);
        let single = file
            .add(
                "/",
                NewNode::wire("watermark")
                    .with_props(props.clone())
                    .unwrap(),
            )
            .unwrap();
        let mut add = BatchItem::new("add");
        add.kind = Some("watermark".into());
        add.parent = Some("/".into());
        add.props = Some(props.clone());
        let after = batch(&file, &[add, set(props)]);
        assert!(single.file.to_bytes().unwrap() == after.to_bytes().unwrap());
        let owner = litchi_doc::Package::from_bytes(&after.to_bytes().unwrap()).unwrap();
        let copies = owner.document().watermarks().unwrap();
        assert!(copies.len() >= 3);
        for mark in copies {
            assert_eq!(mark.text.as_deref(), Some("Report"));
            assert_eq!(mark.extent(), Some((7000, 2420)));
            assert_eq!(mark.opacity, Some(16384));
        }
        assert_eq!(
            file.query("ole").unwrap().count(),
            after.query("ole").unwrap().count()
        );
        let dump = after.dump().unwrap();
        assert_eq!(
            dump.items()
                .iter()
                .filter(|i| i.kind.as_deref() == Some("watermark"))
                .count(),
            1,
            "{:?}",
            dump.warnings()
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = blank.batch(dump.items(), mode).unwrap();
            assert_eq!(read(replay.file(), "text").as_deref(), Some("Report"));
        }
        let removed = after.remove(PATH).unwrap();
        assert_eq!(removed.query("watermark").unwrap().count(), 0);
    }
}
