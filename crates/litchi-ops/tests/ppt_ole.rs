//! PowerPoint file objects remain distinct from their picture previews.
#![cfg(feature = "ppt")]

use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, Props,
    batch::{Options, Unsupported},
};

const REAL: &[u8] =
    include_bytes!("../../../test-data/poi/test-data/slideshow/testPPT_oleWorkbook.ppt");
const FRAME: &str = "/slide[1]/ole[1]";
const SOURCE: &str = "data:text/plain;base64,TGl0Y2hp";
const PREVIEW: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";
const MODES: [BatchMode; 2] = [BatchMode::Atomic, BatchMode::BestEffort];

fn blank() -> File {
    litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
}

fn read(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .value()
        .to_string()
}

fn storage(file: &File) -> (u32, Vec<u8>) {
    let package = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let reader = package.presentation().unwrap();
    let objects = reader.ole_objects().unwrap().unwrap();
    let id = objects.objects.last().unwrap().persist_id();
    (
        id,
        reader
            .ole_storage(id)
            .unwrap()
            .unwrap()
            .decompressed_bytes(1 << 24)
            .unwrap(),
    )
}

#[test]
fn embedded_file_round_trips_on_new_and_office_slides() {
    for source in [blank(), litchi_ops::open_bytes(REAL.to_vec()).unwrap()] {
        let original = source.to_bytes().unwrap();
        let mut add = BatchItem::new("add");
        add.parent = Some("/slide[1]".into());
        add.kind = Some("ole".into());
        add.props = Some(Props::from_wire([
            ("src", SOURCE),
            ("preview", PREVIEW),
            ("name", "Attachment"),
            ("alt", "Read me"),
            ("x", "1in"),
        ]));
        let first = source.apply(&add).unwrap();
        let file = first.file();
        let (id, bytes) = storage(file);
        assert!(bytes.windows(6).any(|w| w == b"Litchi"));
        assert_eq!(read(file, FRAME, "progId"), "Package");
        let mut set = BatchItem::new("set");
        set.path = Some(FRAME.into());
        set.props = add.props.clone();
        let dump = file.dump().unwrap();
        for mode in MODES {
            let batch = source.batch([&add, &set], mode).unwrap();
            assert!(
                matches!(batch.value(),[ItemResult::Applied(a),ItemResult::Applied(b)] if a.changed && !b.changed)
            );
            assert_eq!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                original
            );
            let replay = litchi_ops::create(FileFormat::Ppt)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert!(
                replay
                    .value()
                    .iter()
                    .all(|i| matches!(i, ItemResult::Applied(_)))
            );
            let copy = replay.file();
            for key in ["name", "alt", "x", "width", "progId"] {
                assert_eq!(read(copy, FRAME, key), read(file, FRAME, key));
            }
            let mut remove = BatchItem::new("remove");
            remove.path = Some(FRAME.into());
            let deleted = file.batch([&remove], mode).unwrap();
            assert!(deleted.file().get(FRAME).is_err());
            let package =
                litchi_ppt::Package::from_bytes(&deleted.file().to_bytes().unwrap()).unwrap();
            assert!(
                package
                    .presentation()
                    .unwrap()
                    .ole_storage(id)
                    .unwrap()
                    .is_none()
            );
            assert_eq!(
                deleted
                    .patch()
                    .inverse()
                    .apply(deleted.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
#[cfg(feature = "xlsx")]
fn detected_workbook_wins_in_either_order_and_replacement_keeps_the_frame() {
    let book = litchi_ops::create(FileFormat::Xlsx)
        .unwrap()
        .to_bytes()
        .unwrap();
    let uri = format!("data:application/msword;base64,{}", STANDARD.encode(&book));
    let pairs = [("src", uri.as_str()), ("progId", "Word.Document.8")];
    let path = "/slide[2]/ole[1]";
    let source = litchi_ops::open_bytes(REAL.to_vec()).unwrap();
    let mut change = BatchItem::new("set");
    change.path = Some(path.into());
    change.props = Some(Props::from_wire([("src", SOURCE), ("name", "New")]));
    for order in [pairs, [pairs[1], pairs[0]]] {
        let mut back = BatchItem::new("set");
        back.path = Some(path.into());
        back.props = Some(Props::from_wire(order));
        for mode in MODES {
            let result = source.batch([&change, &back, &back], mode).unwrap();
            assert!(
                matches!(result.value(),[ItemResult::Applied(a),ItemResult::Applied(b),ItemResult::Applied(c)] if a.changed&&b.changed&&!c.changed),
                "{:?}",
                result.value()
            );
            let file = result.file();
            assert_eq!(read(file, path, "name"), "New");
            assert_eq!(read(file, path, "progId"), "Excel.Sheet.12");
            assert_eq!(read(file, path, "x"), read(&source, path, "x"));
            let (_, bytes) = storage(file);
            let mut ole = litchi_cfb::OleFile::open_slice(&bytes, Default::default()).unwrap();
            assert_eq!(ole.open_stream(&["Package"]).unwrap(), book);
            assert_eq!(
                result
                    .patch()
                    .inverse()
                    .apply(file)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                REAL
            );
        }
    }
}

#[test]
fn rejected_inputs_are_named_and_warning_mode_keeps_valid_properties() {
    let file = blank()
        .add(
            "/slide[1]",
            NewNode::wire("ole").prop(Key::wire("src"), SOURCE),
        )
        .unwrap()
        .file;
    for (key, value) in [
        ("PrEVieW", "data:image/svg+xml;base64,PHN2Zy8+"),
        ("PrOgID", "Excel.Sheet.8"),
        ("SrC", "https://example.org/sales.xls"),
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(FRAME.into());
        item.props = Some(Props::from_wire([(key, value), ("name", "Kept")]));
        let err = file.apply(&item).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(key));
        for mode in MODES {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let batch = file.batch_with([&item], &options).unwrap();
            assert!(
                matches!(batch.value(),[ItemResult::Applied(c)] if c.warnings[0].property_wire()==Some(key))
            );
            assert_eq!(read(batch.file(), FRAME, "name"), "Kept");
        }
    }
    for (key, value) in [("Width", "0pt"), ("HEight", "1000in"), ("X", "1000in")] {
        let input = NewNode::wire("ole")
            .with_props(Props::from_wire([("src", SOURCE), (key, value)]))
            .unwrap();
        let error = file.add("/slide[1]", input).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some(key));
    }
    for bad in [
        [("src", SOURCE), ("SrC", SOURCE)],
        [("preview", PREVIEW), ("PreView", PREVIEW)],
        [
            ("preview", "data:image/png;base64,iVBORw0KGgo="),
            ("name", "Bad"),
        ],
    ] {
        for order in [bad, [bad[1], bad[0]]] {
            assert!(file.set(FRAME, Props::from_wire(order)).is_err());
        }
    }
}

#[test]
fn duplicated_frames_share_dump_payloads_and_change_independently() {
    use litchi_ops::Key;

    let object = || {
        NewNode::wire("ole")
            .prop(Key::wire("src"), SOURCE)
            .prop(Key::wire("preview"), PREVIEW)
    };
    let first = blank().add("/slide[1]", object()).unwrap().file;
    let same = first
        .set(FRAME, Props::from_wire([("src", SOURCE)]))
        .unwrap();
    assert_eq!(first.to_bytes().unwrap(), same.to_bytes().unwrap());
    // Model two frames for the same object by changing the second frame's
    // ExObjRefAtom and pictureId. Their previews already share one slot.
    let mut bytes = first
        .add("/slide[1]", object())
        .unwrap()
        .file
        .to_bytes()
        .unwrap();
    for prefix in [
        &[0, 0, 0xc1, 0x0b, 4, 0, 0, 0][..],
        &[0x04, 0x41, 1, 0, 0, 0, 0x0b, 1],
    ] {
        let pattern = [prefix, &2u32.to_le_bytes()].concat();
        let at = bytes
            .windows(pattern.len())
            .rposition(|s| s == pattern)
            .unwrap();
        bytes[at + prefix.len()] = 1;
    }
    let both = litchi_ops::open_bytes(bytes).unwrap();
    let dump = both.dump().unwrap();
    let items: Vec<_> = dump
        .items()
        .iter()
        .filter(|i| i.kind.as_deref() == Some("ole"))
        .collect();
    assert_eq!(items.len(), 2);
    for key in ["src", "preview"] {
        assert_eq!(
            items[1]
                .props
                .as_ref()
                .unwrap()
                .get(Key::wire(key))
                .unwrap()
                .as_text(),
            Some("ppt:/slide[1]/ole[1]")
        );
    }
    for mode in MODES {
        let replay = litchi_ops::create(FileFormat::Ppt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(replay.file().query("ole").unwrap().count(), 2);
    }
    let other = both
        .set(
            FRAME,
            Props::from_wire([("src", "data:text/plain;base64,T3RoZXI=")]),
        )
        .unwrap();
    let clean = other.remove(FRAME).unwrap();
    let pkg = litchi_ppt::Package::from_bytes(&clean.to_bytes().unwrap()).unwrap();
    let reader = pkg.presentation().unwrap();
    let (id, expected) = storage(&first);
    assert_eq!(
        reader
            .ole_storage(id)
            .unwrap()
            .unwrap()
            .decompressed_bytes(1 << 20)
            .unwrap(),
        expected
    );
}

#[test]
fn an_unknown_class_with_a_package_stream_keeps_its_program() {
    let mut writer = litchi_cfb::OleWriter::new();
    writer.set_root_clsid([42; 16]);
    writer
        .create_stream_owned(&["Package"], b"custom data".to_vec())
        .unwrap();
    let mut out = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    let storage_bytes = out.into_inner();
    let src = format!(
        "data:application/octet-stream;base64,{}",
        STANDARD.encode(&storage_bytes)
    );
    let props = Props::from_wire([("src", src.as_str()), ("progId", "Example.Diagram")]);
    let file = blank()
        .add("/slide[1]", NewNode::wire("ole").with_props(props).unwrap())
        .unwrap()
        .file;
    assert_eq!(read(&file, FRAME, "progId"), "Example.Diagram");
    assert_eq!(storage(&file).1, storage_bytes);
    let replay = litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .batch(file.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(storage(replay.file()).1, storage_bytes);
}

#[test]
fn a_stored_bitmap_regains_its_file_header_on_replay() {
    let bitmap = "data:image/bmp;base64,Qk06AAAAAAAAADYAAAAoAAAAAQAAAAEAAAABABgAAAAAAAQAAAAAAAAAAAAAAAAAAAAAAAAAAQIDAA==";
    let object = NewNode::wire("ole")
        .with_props(Props::from_wire([("src", SOURCE), ("preview", bitmap)]))
        .unwrap();
    let file = blank().add("/slide[1]", object).unwrap().file;
    let dump = file.dump().unwrap();
    let copy = litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let bytes = copy.file().to_bytes().unwrap();
    let same = copy
        .file()
        .set(FRAME, Props::from_wire([("preview", bitmap)]))
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), bytes);
}

#[test]
fn a_shared_preview_replays_between_print_settings_and_metadata() {
    use litchi_ops::Key;
    let picture = NewNode::wire("picture").prop(Key::wire("src"), PREVIEW);
    let file = blank().add("/slide[1]", picture).unwrap().file;
    let props = Props::from_wire([("src", SOURCE), ("preview", PREVIEW)]);
    let file = file
        .add("/slide[1]", NewNode::wire("ole").with_props(props).unwrap())
        .unwrap()
        .file;
    let file = file
        .set(
            "/",
            Props::from_wire([("title", "Minutes"), ("print.what", "notes")]),
        )
        .unwrap();
    for order in [
        [("zorder", "1"), ("src", "data:text/plain;base64,T3RoZXI=")],
        [("src", "data:text/plain;base64,T3RoZXI="), ("zorder", "1")],
    ] {
        let edited = file.set(FRAME, Props::from_wire(order)).unwrap();
        assert_eq!(read(&edited, FRAME, "zorder"), "1");
        let dump = edited.dump().unwrap();
        assert_eq!(
            dump.items().last().unwrap().path.as_deref(),
            Some("/metadata")
        );
        let item = dump
            .items()
            .iter()
            .find(|i| i.kind.as_deref() == Some("ole"))
            .unwrap();
        assert_eq!(
            item.props
                .as_ref()
                .unwrap()
                .get(Key::wire("preview"))
                .unwrap()
                .as_text(),
            Some("ppt:/slide[1]/picture[1]")
        );
        for mode in MODES {
            let replay = litchi_ops::create(FileFormat::Ppt)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            let copy = replay.file();
            assert_eq!(read(copy, "/", "print.what"), "notes");
            assert_eq!(read(copy, "/", "title"), "Minutes");
            assert!(storage(copy).1.windows(5).any(|s| s == b"Other"));
        }
    }
}

#[test]
fn the_file_of_an_object_is_also_named_path() {
    let source = blank();
    let node = |file: &'static str| {
        NewNode::wire("ole")
            .prop(Key::wire(file), SOURCE)
            .prop(Key::wire("preview"), PREVIEW)
    };
    let added = source.add("/slide[1]", node("path")).unwrap().file;
    let bytes = added.to_bytes().unwrap();
    assert_eq!(
        bytes,
        source
            .add("/slide[1]", node("src"))
            .unwrap()
            .file
            .to_bytes()
            .unwrap()
    );
    let other = "data:text/plain;base64,T3RoZXI=";
    for program in [None, Some("Package")] {
        let set = |file: &str, data: &str| {
            let mut set = BatchItem::new("set");
            set.path = Some(FRAME.into());
            let program = program.map(|program| ("progId", program));
            set.props = Some(Props::from_wire(
                program
                    .into_iter()
                    .chain([(file, data)])
                    .collect::<Vec<_>>(),
            ));
            added.apply(&set).unwrap().file().to_bytes().unwrap()
        };
        assert_eq!(set("path", SOURCE), bytes);
        assert_eq!(set("path", other), set("src", other));
        assert_ne!(set("path", other), bytes);
    }
}
