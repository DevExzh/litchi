//! Keynote slide frames, independent of the object's position in stacking order.

#![cfg(feature = "keynote")]

use litchi_ops::{BatchItem, BatchMode, File, ItemResult, Key, NewNode, Props, open_bytes};

fn fixture(name: &str) -> File {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/keynote")
        .join(name);
    open_bytes(std::fs::read(path).unwrap()).unwrap()
}

fn frame(file: &File, path: &str) -> Vec<String> {
    let node = file.get(path).unwrap();
    node.view()
        .format()
        .unwrap()
        .filter(|p| matches!(p.key(), "x" | "y" | "width" | "height" | "rotation"))
        .map(|p| p.to_string())
        .collect()
}

fn values() -> Props<'static> {
    Props::new()
        .with(Key::wire("x"), "23pt")
        .with(Key::wire("y"), "-31pt")
        .with(Key::wire("width"), "456pt")
        .with(Key::wire("height"), "215pt")
        .with(Key::wire("rotation"), 12.5)
}

#[test]
fn slide_frames_reopen_and_undo_exactly() {
    for (source, kind) in [
        ("slide-table-read-native.key", "table"),
        ("chart-data-native.key", "chart"),
        ("slide-movie-geometry-source-native.key", "video"),
        ("../../unified-ops/acceptance-fixtures/shapes.key", "group"),
        (
            "../../unified-ops/acceptance-fixtures/shapes.key",
            "connector",
        ),
    ] {
        let file = fixture(source);
        let path = format!("/slide[1]/{kind}[1]");
        let before = file.to_bytes().unwrap();
        let commit = file.edit(|tx| tx.set(path.as_str(), values())).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let result = open_bytes(bytes.clone()).unwrap();
        assert_eq!(
            frame(&result, &path),
            ["23pt", "-31pt", "456pt", "215pt", "12.5"],
            "{path}"
        );
        assert_eq!(
            result
                .set(path.as_str(), values())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
    }
}

#[test]
fn added_table_and_staged_frame_values() {
    let original = fixture("slide-table-read-native.key");
    let file = original
        .add(
            "/slide[1]",
            NewNode::wire("table").prop(Key::wire("data"), "A,B;C,D"),
        )
        .unwrap()
        .file;
    let path = "/slide[1]/table[2]";
    let keys = ["x", "y", "width", "height", "rotation"];
    let initial = frame(&file, path);
    let mut restore = Props::new();
    for (key, value) in keys.into_iter().zip(&initial) {
        restore = restore.with(Key::wire(key), value.as_str());
    }
    let mut first = BatchItem::new("set");
    first.path = Some(path.into());
    first.props = Some(values());
    let mut last = first.clone();
    last.props = Some(restore);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch([first.clone(), last.clone()], mode).unwrap();
        assert!(
            commit
                .value()
                .iter()
                .all(|result| matches!(result, ItemResult::Applied(_))),
            "{:?} {initial:?}",
            commit.value()
        );
        let reopened = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        assert_eq!(frame(&reopened, path), initial);
        assert_eq!(
            frame(&reopened, "/slide[1]/table[1]"),
            frame(&original, "/slide[1]/table[1]")
        );
    }
}

#[test]
fn width_resizes_only_the_columns() {
    use litchi_keynote::slide::table::dimension::{Dimension, Size};
    let file = fixture("slide-table-read-native.key");
    let edited = file
        .set(
            "/slide[1]/table[1]",
            Props::new().with(Key::wire("width"), "800pt"),
        )
        .unwrap();
    let deck = litchi_keynote::Package::from_bytes(&edited.to_bytes().unwrap()).unwrap();
    let size = |axis| {
        deck.slide_table_dimension_size(litchi_keynote::SlideSelector::index(0), 0usize, axis)
            .unwrap()
    };
    assert_eq!(size(Dimension::Row(0)), Size::points(129.8).unwrap());
    for column in 0..4 {
        assert_eq!(
            size(Dimension::Column(column)),
            Size::points(200.0).unwrap()
        );
    }
}

#[test]
fn audio_moves_without_resizing_or_moving_its_neighbor() {
    let path = "/slide[1]/audio[1]";
    let neighbor = "/slide[1]/audio[2]";
    let source = fixture("media-comments-baseline-native.key");
    let reference = fixture("media-audio-position-focused-native.key");
    let result = source
        .set(
            path,
            Props::new()
                .with(Key::wire("y"), "456.5pt")
                .with(Key::wire("x"), "123.25pt"),
        )
        .unwrap();
    let reopened = open_bytes(result.to_bytes().unwrap()).unwrap();
    assert_eq!(frame(&reopened, path), frame(&reference, path));
    assert_eq!(frame(&reopened, neighbor), frame(&source, neighbor));
    let expected = source.to_bytes().unwrap();
    for order in [true, false] {
        let mut props = Props::new();
        if order {
            props = props.with(Key::wire("x"), "10pt");
        }
        let spelling = if order { "Width" } else { "width" };
        props = props.with(Key::wire(spelling), "30pt");
        if !order {
            props = props.with(Key::wire("x"), "10pt");
        }
        let error = source.set(path, &props).unwrap_err();
        assert_eq!(error.code(), litchi_ops::Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some(spelling));
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(props);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            use litchi_ops::batch::{Options, Unsupported};
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let commit = source.batch_with([&item], &options).unwrap();
            let ItemResult::Applied(applied) = &commit.value()[0] else {
                panic!("the valid position should apply");
            };
            assert_eq!(applied.warnings[0].property_wire(), Some(spelling));
            assert_eq!(frame(commit.file(), path)[0], "10pt");
        }
        assert_eq!(source.to_bytes().unwrap(), expected);
    }
}

/// Apply `edit` to each object on the slide of the shapes deck.
fn shapes_with(edit: impl Fn(&mut litchi_iwa_archive::iwa::ArchiveObject)) -> File {
    use litchi_iwa_archive::{Limits, SourceCatalog, iwa::SnappyStream, package::EntryEdit};
    let member = "Index/Slide-2652150.iwa";
    let limits = Limits::default();
    let source = fixture("../../unified-ops/acceptance-fixtures/shapes.key");
    let catalog = SourceCatalog::from_bytes(&source.to_bytes().unwrap(), limits).unwrap();
    let mut archive = catalog.components().get(member).unwrap().archive().clone();
    archive.objects.iter_mut().for_each(edit);
    let bytes = archive
        .to_bytes(limits.effective_archive_limits().unwrap())
        .unwrap();
    let data = SnappyStream::compress(&bytes, limits.snappy_limits().unwrap()).unwrap();
    let package = catalog
        .package()
        .reassemble_to_bytes(&[EntryEdit::new(member, &data)], limits)
        .unwrap();
    open_bytes(package).unwrap()
}

/// `key` is refused alone, and skipped beside a valid position.
fn refused(file: &File, path: &str, key: &'static str, value: &str) {
    use litchi_ops::batch::{Options, Unsupported};
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(
        Props::new()
            .with(Key::wire("x"), "10pt")
            .with(Key::wire(key), value),
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let commit = file.batch_with([&item], &options).unwrap();
        let ItemResult::Applied(applied) = &commit.value()[0] else {
            panic!("the valid position should apply");
        };
        assert!(applied.changed);
        assert_eq!(applied.warnings[0].property_wire(), Some(key));
        assert_eq!(frame(commit.file(), path)[0], "10pt");
    }
    let error = file
        .set(path, Props::new().with(Key::wire(key), value))
        .unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some(key));
}

#[test]
fn a_group_with_objects_moves_and_turns_but_keeps_its_size() {
    // Move the text box from the slide (its objects, field 7, and their
    // order, field 42) into the group (its children, field 2). Message
    // headers list the same references.
    const SLIDE: u64 = 2_652_150;
    const GROUP: u64 = 2_652_571;
    const TEXT_BOX: u64 = 2_652_567;
    const REFERENCE: [u8; 6] = [0x05, 0x08, 0x97, 0xf3, 0xa1, 0x01];
    let file = shapes_with(|object| {
        let data = &mut object.messages[0].data;
        let listed = &mut object.archive_info.message_infos[0].object_references;
        match object.archive_info.identifier {
            Some(SLIDE) => {
                for tag in [&[0x3a][..], &[0xd2, 0x02]] {
                    let entry = [tag, &REFERENCE].concat();
                    let at = data.windows(entry.len()).position(|w| w == entry).unwrap();
                    data.drain(at..at + entry.len());
                }
                listed.retain(|&id| id != TEXT_BOX);
            },
            Some(GROUP) => {
                data.extend([&[0x12][..], &REFERENCE].concat());
                listed.push(TEXT_BOX);
            },
            Some(TEXT_BOX) => {
                // The parent, field 2 of the drawable.
                let parent = [0x12, 0x05, 0x08, 0xf6, 0xef, 0xa1, 0x01];
                let at = data.windows(7).position(|w| w == parent).unwrap();
                data[at + 3..at + 7].copy_from_slice(&[0x9b, 0xf3, 0xa1, 0x01]);
                for id in listed.iter_mut().filter(|id| **id == SLIDE) {
                    *id = GROUP;
                }
            },
            _ => {},
        }
    });
    let path = "/slide[1]/group[1]";
    refused(&file, path, "width", "456pt");
    refused(&file, path, "height", "215pt");
    let moved = file
        .set(
            path,
            Props::new()
                .with(Key::wire("x"), "23pt")
                .with(Key::wire("width"), "64pt")
                .with(Key::wire("rotation"), 12.5),
        )
        .unwrap();
    assert_eq!(
        frame(&moved, path),
        ["23pt", "400pt", "64pt", "32pt", "12.5"]
    );
}

#[test]
fn a_line_without_height_changes_its_length_only() {
    let height = 2_f32.to_le_bytes();
    let file = shapes_with(|object| {
        let message = &mut object.messages[0];
        if message.type_ != 2_011 {
            return;
        }
        let data = &mut message.data;
        let found: Vec<_> = (0..data.len().saturating_sub(4))
            .filter(|&at| data[at] == 0x15 && data[at + 1..at + 5] == height)
            .collect();
        for at in found {
            data[at + 1..at + 5].fill(0);
        }
    });
    let path = "/slide[1]/connector[1]";
    refused(&file, path, "height", "5pt");
    let longer = file
        .set(path, Props::new().with(Key::wire("width"), "456pt"))
        .unwrap();
    assert_eq!(frame(&longer, path)[2], "456pt");
    assert!(longer.validate().unwrap().is_valid());
}
