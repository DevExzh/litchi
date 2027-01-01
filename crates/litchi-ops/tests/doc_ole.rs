//! Word object fields, their previews and the storage they share.
#![cfg(feature = "doc")]

use litchi_ops::{
    BatchItem, BatchMode, File, ItemResult, NewNode, Overwrite, open_bytes, view::Mode,
};

const WORD: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-visual-objects.doc");
const BOOK: &str = "/body/p[7]/ole[1]";
const CHART: &str = "/body/p[9]/ole[1]";

fn property(file: &File, path: &str, key: &str) -> String {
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

fn stream(bytes: &[u8], path: &[&str]) -> Vec<u8> {
    litchi_cfb::OleFile::open_slice(bytes, Default::default())
        .unwrap()
        .open_stream(path)
        .unwrap()
}

fn remove(file: &File, path: &'static str) -> File {
    let mut item = BatchItem::new("remove");
    item.path = Some(path.into());
    let single = file.remove(path).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch(std::slice::from_ref(&item), mode).unwrap();
        assert!(matches!(commit.value()[0], ItemResult::Applied(_)));
        assert!(commit.file().to_bytes().unwrap() == single.to_bytes().unwrap());
        let undone = commit.patch().inverse().apply(commit.file()).unwrap();
        assert!(undone.to_bytes().unwrap() == file.to_bytes().unwrap());
    }
    open_bytes(single.to_bytes().unwrap()).unwrap()
}

#[test]
fn a_package_and_a_binary_chart_are_extracted_independently() {
    let file = open_bytes(WORD.to_vec()).unwrap();
    assert_eq!(file.query("object").unwrap().count(), 2);
    assert_eq!(property(&file, BOOK, "progId"), "Excel.Sheet.12");
    assert_eq!(property(&file, BOOK, "name"), "Microsoft Excel Worksheet");
    assert_eq!(property(&file, BOOK, "display"), "content");
    assert_eq!(property(&file, BOOK, "fileSize"), "18372");
    assert_eq!(property(&file, BOOK, "linked"), "false");
    assert_eq!(property(&file, BOOK, "height"), "81pt");
    assert_eq!(property(&file, CHART, "progId"), "Excel.Chart.8");
    assert!(
        file.view(Mode::Annotated)
            .unwrap()
            .contains("[/body/p[9]/ole[1]] Excel.Chart.8")
    );
    assert_eq!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .filter(|w| w.message().contains("OLE objects"))
            .count(),
        1
    );
    assert_eq!(property(&file, CHART, "fileSize"), "30785");
    let dir = tempfile::tempdir().unwrap();
    let report = file.extract("ole", dir.path(), Overwrite::Refuse).unwrap();
    assert_eq!(report.saved.len(), 2, "{report:?}");
    let saved = |n: usize| std::fs::read(&report.saved[n].path).unwrap();
    assert!(saved(0) == stream(WORD, &["ObjectPool", "_1853584064", "Package"]));
    assert!(
        stream(&saved(1), &["Workbook"])
            == stream(WORD, &["ObjectPool", "_1853584157", "Workbook"])
    );
    assert!(file.to_bytes().unwrap() == WORD);
}

#[test]
fn remove_only_the_selected_owner_and_release_the_last_storage() {
    let file = open_bytes(WORD.to_vec()).unwrap();
    let copy = file
        .add("/body", NewNode::copy_from("/body/p[7]"))
        .unwrap()
        .file;
    let one = remove(&copy, BOOK);
    let path = "/body/p[10]/ole[1]";
    assert_eq!(property(&one, path, "fileSize"), "18372");
    let gone = remove(&one, path);
    let bytes = gone.to_bytes().unwrap();
    let ole = litchi_cfb::OleFile::open_slice(&bytes, Default::default()).unwrap();
    assert!(!ole.directory_exists(&["ObjectPool", "_1853584064"]));
    assert_eq!(gone.query("picture").unwrap().count(), 3);
    assert_eq!(gone.query("ole").unwrap().count(), 1);
    assert_eq!(property(&gone, CHART, "progId"), "Excel.Chart.8");
    for name in ["Workbook", "\x01Ole", "\x01CompObj", "\x03ObjInfo"] {
        let path = ["ObjectPool", "_1853584157", name];
        assert!(stream(&bytes, &path) == stream(WORD, &path));
    }
}

#[cfg(feature = "equation")]
#[test]
fn an_equation_in_a_new_doc_is_also_an_object() {
    let file = litchi_ops::create(litchi_core::FileFormat::Doc)
        .unwrap()
        .add(
            "/body/p[1]",
            NewNode::wire("equation").prop(litchi_ops::Key::wire("latex"), "x+1"),
        )
        .unwrap()
        .file;
    let path = "/body/p[1]/ole[1]";
    assert_eq!(property(&file, path, "progId"), "Equation.DSMT4");
    let empty = remove(&file, path);
    for kind in ["ole", "equation", "picture", "field"] {
        assert_eq!(empty.query(kind).unwrap().count(), 0, "{kind}");
    }
}

#[test]
fn linked_objects_are_never_extracted() {
    let mut ole = litchi_cfb::OleFile::open_slice(WORD, Default::default()).unwrap();
    let mut writer = litchi_cfb::OleWriter::new();
    for path in ole.list_streams() {
        let names: Vec<_> = path.iter().map(String::as_str).collect();
        let mut bytes = ole.open_stream(&names).unwrap();
        if names == ["ObjectPool", "_1853584064", "\x03ObjInfo"] {
            bytes[0] |= 0x50; // fLink and fIcon
        }
        writer.create_stream(&names, &bytes).unwrap();
    }
    // A stream inside the other object's private storage must be
    // exported with its directory metadata intact.
    let nested = ["ObjectPool", "_1853584157", "Other", "Unknown"];
    writer.create_stream(&nested, b"payload").unwrap();
    writer.set_stream_metadata(&nested, 5, 17, 31).unwrap();
    let mut out = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    let mut bytes = out.into_inner();
    let file = open_bytes(bytes.clone()).unwrap();
    assert_eq!(property(&file, BOOK, "linked"), "true");
    // Word takes the display mode from the field even if ObjInfo disagrees.
    assert_eq!(property(&file, BOOK, "display"), "content");
    set_book_display(&mut bytes, 0xff);
    assert_eq!(
        property(&open_bytes(bytes).unwrap(), BOOK, "display"),
        "icon"
    );
    let dir = tempfile::tempdir().unwrap();
    let report = file.extract("ole", dir.path(), Overwrite::Refuse).unwrap();
    assert_eq!(report.skipped[0].node, BOOK);
    assert_eq!(report.saved[0].node, CHART);
    let exported = std::fs::read(&report.saved[0].path).unwrap();
    assert_eq!(stream(&exported, &nested[2..]), b"payload");
    let compound = litchi_cfb::OleFile::open_slice(&exported, Default::default()).unwrap();
    let entry = compound.list_directory_entries(&["Other"]).unwrap()[0];
    assert_eq!(
        (entry.state_bits, entry.creation_time, entry.modified_time),
        (5, 17, 31)
    );
}

#[test]
fn an_object_separator_can_hold_a_point_bookmark() {
    let file = open_bytes(
        include_bytes!("../../../test-data/poi/test-data/document/word_with_embeded.doc").to_vec(),
    )
    .unwrap();
    let gone = remove(&file, "/body/p[5]/ole[1]");
    assert_eq!(gone.query("ole").unwrap().count(), 3);
    assert_eq!(property(&gone, "/bookmark[1]", "name"), "_1269427300");
}

#[test]
fn a_zero_padded_storage_is_identified_by_the_separator() {
    let mut bytes = WORD.to_vec();
    let id = [3, 0x6a]
        .into_iter()
        .chain(1853584064u32.to_le_bytes())
        .collect::<Vec<_>>();
    let at = bytes.windows(id.len()).position(|s| s == id).unwrap();
    bytes[at + 2..at + 6].copy_from_slice(&42u32.to_le_bytes());
    let name = |s: &str| {
        s.encode_utf16()
            .flat_map(u16::to_le_bytes)
            .collect::<Vec<_>>()
    };
    let original = name("_1853584064");
    let at = bytes
        .windows(original.len())
        .position(|s| s == original)
        .unwrap();
    bytes[at..at + original.len()].copy_from_slice(&name("_0000000042"));
    let file = open_bytes(bytes).unwrap();
    assert_eq!(property(&file, BOOK, "fileSize"), "18372");
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("a.xlsx");
    file.extract(BOOK, &path, Overwrite::Refuse).unwrap();
    assert!(
        std::fs::read(path).unwrap() == stream(WORD, &["ObjectPool", "_1853584064", "Package"])
    );
    let gone = remove(&file, BOOK).to_bytes().unwrap();
    let ole = litchi_cfb::OleFile::open_slice(&gone, Default::default()).unwrap();
    assert!(!ole.directory_exists(&["ObjectPool", "_0000000042"]));
}

#[test]
fn a_read_only_property_warns_without_hiding_the_next_removal() {
    use litchi_ops::{
        Code, Props,
        batch::{Options, Unsupported},
    };
    let file = open_bytes(WORD.to_vec()).unwrap();
    let mut set = BatchItem::new("set");
    set.path = Some(BOOK.into());
    set.props = Some(Props::from_wire([("PrOgId", "Excel.Chart.8")]));
    let mut remove = BatchItem::new("remove");
    remove.path = Some(CHART.into());
    let items = [set, remove];
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let commit = file.batch_with(&items, &options).unwrap();
        let ItemResult::Applied(item) = &commit.value()[0] else {
            panic!("expected a warning");
        };
        assert_eq!(item.warnings[0].code(), Code::UnsupportedProperty);
        assert_eq!(item.warnings[0].property_wire(), Some("PrOgId"));
        assert_eq!(property(commit.file(), BOOK, "progId"), "Excel.Sheet.12");
        assert_eq!(commit.file().query("ole").unwrap().count(), 1);
    }
}

#[test]
fn word_background_can_share_an_anchored_shape_id() {
    // Word can reuse the ID of a picture or text box for the drawing background.
    let mut bytes = WORD.to_vec();
    let background = [0x12, 0, 0x0a, 0xf0, 8, 0, 0, 0, 1, 4, 0, 0, 0, 14, 0, 0];
    let at = bytes
        .windows(background.len())
        .position(|s| s == background)
        .unwrap();
    let path = "/body/p[4]/picture[1]";
    for id in [2, 3] {
        bytes[at + 8] = id;
        let file = open_bytes(bytes.clone()).unwrap();
        assert_eq!(file.query("picture").unwrap().count(), 4);
        assert_eq!(file.query("ole").unwrap().count(), 2);
        assert_eq!(file.query("textbox").unwrap().count(), 1);
        assert!(property(&file, path, "alt").starts_with("FLOATING_ALT"));
        let props = litchi_ops::Props::from_wire([("alt", "New caption")]);
        let edited = file.set(path, &props).unwrap();
        assert_eq!(property(&edited, path, "alt"), "New caption");
        assert_eq!(property(&edited, BOOK, "fileSize"), "18372");
        let same = edited.set(path, &props).unwrap();
        assert!(same.to_bytes().unwrap() == edited.to_bytes().unwrap());
        let mut set = BatchItem::new("set");
        set.path = Some(path.into());
        set.props = Some(props);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = file.batch(std::slice::from_ref(&set), mode).unwrap();
            assert!(result.file().to_bytes().unwrap() == edited.to_bytes().unwrap());
            let undone = result.patch().inverse().apply(result.file()).unwrap();
            assert!(undone.to_bytes().unwrap() == bytes);
        }
    }
}

const BOXES: &[u8] = include_bytes!("../../../test-data/ole/doc/objects/boxes.doc");

#[test]
fn text_box_objects_are_numbered_within_their_own_box() {
    let file = open_bytes(BOXES.to_vec()).unwrap();
    let boxes = [
        ("/body/textbox[1]/ole[1]", "30pt"),
        ("/body/textbox[1]/ole[2]", "40pt"),
        ("/body/textbox[2]/ole[1]", "50pt"),
    ];
    let paths: Vec<_> = file
        .query("ole")
        .unwrap()
        .map(|n| n.unwrap().path().to_string())
        .collect();
    assert_eq!(paths.len(), 5);
    let annotated = file.view(Mode::Annotated).unwrap();
    for (path, width) in boxes {
        assert!(paths.iter().any(|v| v == path));
        assert_eq!(property(&file, path, "width"), width);
        assert!(annotated.contains(&format!("[{path}] Excel.Sheet.12")));
        let error = file.remove(path).unwrap_err();
        assert!(error.message().contains("DOC text boxes"), "{error}");
    }
    let first = file.get("/body/textbox[1]").unwrap();
    assert_eq!(first.view().child_count().unwrap(), Some(2));
    assert_eq!(first.view().children().count(), 2);
    assert!(file.get("/body/textbox[2]/ole[2]").is_err());
    let dir = tempfile::tempdir().unwrap();
    let report = file.extract("ole", dir.path(), Overwrite::Refuse).unwrap();
    assert_eq!(report.saved.len(), 5, "{report:?}");
    let last = report.saved.iter().find(|f| f.node == boxes[2].0).unwrap();
    assert!(
        std::fs::read(&last.path).unwrap()
            == stream(BOXES, &["ObjectPool", "_1860247804", "Package"])
    );
    let workbook = dir.path().join("second.xlsx");
    file.extract(boxes[1].0, &workbook, Overwrite::Refuse)
        .unwrap();
    assert!(
        std::fs::read(workbook).unwrap()
            == stream(BOXES, &["ObjectPool", "_1860247803", "Package"])
    );
    assert!(file.to_bytes().unwrap() == BOXES);
}

#[test]
fn word_supplies_the_display_mode_even_without_object_info() {
    let file = open_bytes(BOXES.to_vec()).unwrap();
    assert_eq!(
        property(&file, "/body/textbox[1]/ole[1]", "display"),
        "content"
    );
    assert_eq!(
        property(&file, "/body/textbox[1]/ole[2]", "display"),
        "icon"
    );
    assert_eq!(
        property(&file, "/body/textbox[2]/ole[1]", "display"),
        "content"
    );
}

fn set_book_display(bytes: &mut [u8], mode: u8) {
    let field = [0x13, 0x3a, 0x14, 0, 0x15, 0x8c];
    let at = bytes.windows(field.len()).position(|s| s == field).unwrap();
    bytes[at + 3] = mode;
}

#[test]
fn only_an_unset_separator_uses_the_object_storage_default() {
    for (mode, display) in [(0x81, "icon"), (0x80, "content"), (0xff, "content")] {
        let mut bytes = WORD.to_vec();
        set_book_display(&mut bytes, mode);
        let file = open_bytes(bytes).unwrap();
        assert_eq!(property(&file, BOOK, "display"), display);
        assert_eq!(property(&file, CHART, "display"), "content");
    }
}

#[test]
fn tracked_object_removal_identifies_the_overlapping_revision() {
    let file = open_bytes(BOXES.to_vec()).unwrap();
    for (path, change) in [
        ("/body/p[1]/ole[1]", "tracked insertion /revision[1]"),
        ("/body/p[1]/ole[2]", "tracked deletion /revision[3]"),
    ] {
        let err = file.remove(path).unwrap_err();
        assert!(err.message().contains(change), "{err}");
        assert!(err.message().contains("Accept or reject"), "{err}");
        let mut bad = BatchItem::new("remove");
        bad.path = Some(path.into());
        let mut good = BatchItem::new("set");
        good.path = Some("/body/p[4]".into());
        good.props = Some(litchi_ops::Props::from_wire([("text", "Edited")]));
        let items = [good, bad];
        let atomic = file.batch(&items, BatchMode::Atomic).unwrap_err();
        assert_eq!(atomic.item(), Some(1));
        assert_eq!(atomic.message(), err.message());
        let best = file.batch(&items, BatchMode::BestEffort).unwrap();
        assert!(matches!(best.value()[0], ItemResult::Applied(_)));
        assert!(matches!(&best.value()[1], ItemResult::Failed(e) if e.message() == err.message()));
        assert_eq!(best.file().query("ole").unwrap().count(), 5);
        let undone = best.patch().inverse().apply(best.file()).unwrap();
        assert!(undone.to_bytes().unwrap() == BOXES);
    }
}

#[test]
fn remove_story_objects_without_disturbing_the_table_or_header_text_box() {
    const SOURCE: &[u8] = include_bytes!("../../../test-data/ole/doc/objects/graph.doc");
    let paths = [
        "/header[2]/p[1]/ole[1]",
        "/footer[2]/p[1]/ole[1]",
        "/footnote[1]/p[1]/ole[1]",
        "/endnote[1]/p[1]/ole[1]",
        "/comments/comment[1]/p[1]/ole[1]",
    ];
    let source = open_bytes(SOURCE.to_vec()).unwrap();
    let mut file = source.clone();
    for (i, path) in paths.iter().enumerate() {
        assert_eq!(property(&file, path, "progId"), "MSGraph.Chart.8");
        file = remove(&file, path);
        assert!(file.get(*path).is_err());
        let bytes = file.to_bytes().unwrap();
        let ole = litchi_cfb::OleFile::open_slice(&bytes, Default::default()).unwrap();
        assert_eq!(
            ole.list_directory_entries(&["ObjectPool"]).unwrap().len(),
            6 - i
        );
        assert_eq!(
            property(
                &file,
                "/body/tbl[1]/tr[1]/tc[1]/p[1]/ole[1]/chart[1]",
                "title"
            ),
            "Territory sales"
        );
    }
    let items = paths.map(|path| {
        let mut item = BatchItem::new("remove");
        item.path = Some(path.into());
        item
    });
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = source.batch(&items, mode).unwrap();
        assert!(
            batch
                .value()
                .iter()
                .all(|r| matches!(r, ItemResult::Applied(_)))
        );
        assert!(batch.file().to_bytes().unwrap() == file.to_bytes().unwrap());
        assert!(
            batch
                .patch()
                .inverse()
                .apply(batch.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == SOURCE
        );
    }
}

#[test]
fn a_header_object_whose_picture_holds_a_point_bookmark_is_removed() {
    // Word marks the picture of most objects it makes with a hidden bookmark.
    let plain = open_bytes(include_bytes!("../../../test-data/ole/doc/objects/graph.doc").to_vec())
        .unwrap();
    let marked = plain
        .add(
            "/body/p[1]",
            NewNode::new(litchi_ops::ElementKind::Bookmark)
                .prop(litchi_ops::keys::bookmark::NAME, "_1860262971"),
        )
        .unwrap();
    let bytes = marked.file.to_bytes().unwrap();
    let mut ole = litchi_cfb::OleFile::open_slice(&bytes, Default::default()).unwrap();
    let mut writer = litchi_cfb::OleWriter::new();
    let word = ole.open_stream(&["WordDocument"]).unwrap();
    let long = |data: &[u8], at: usize| u32::from_le_bytes(data[at..at + 4].try_into().unwrap());
    let table = |index: usize| long(&word, 0x9A + 8 * index) as usize;
    for entry in ole.list_streams() {
        let names: Vec<_> = entry.iter().map(String::as_str).collect();
        let mut data = ole.open_stream(&names).unwrap();
        if names == ["1Table"] {
            // The second header field character is the separator of the object.
            let picture = long(&word, 0x4C) + long(&word, 0x50) + long(&data, table(17) + 4);
            for bookmark in [22, 23] {
                let at = table(bookmark);
                data[at..at + 4].copy_from_slice(&picture.to_le_bytes());
                data[at + 4..at + 8].copy_from_slice(&(picture + 200).to_le_bytes());
            }
        }
        writer.create_stream(&names, &data).unwrap();
    }
    let mut out = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    let source = open_bytes(out.into_inner()).unwrap();
    let gone = remove(&source, "/header[2]/p[1]/ole[1]");
    assert!(gone.get("/header[2]/p[1]/ole[1]").is_err());
    assert_eq!(property(&gone, "/bookmark[1]", "name"), "_1860262971");
}

#[test]
fn a_header_box_uses_its_own_story_for_extraction() {
    let source = include_bytes!("../../../test-data/ole/doc/objects/graph.doc");
    // Only this box's workbook differs, so another field cannot satisfy the check.
    let mut writer = litchi_cfb::OleWriter::new();
    let mut ole = litchi_cfb::OleFile::open_slice(source, Default::default()).unwrap();
    let mut wanted = Vec::new();
    for entry in ole.list_streams() {
        let names: Vec<_> = entry.iter().map(String::as_str).collect();
        let mut data = ole.open_stream(&names).unwrap();
        if names == ["ObjectPool", "_1860262976", "Workbook"] {
            let at = data
                .windows(8)
                .position(|w| w == 5.5f64.to_le_bytes())
                .unwrap();
            data[at..at + 8].copy_from_slice(&6.5f64.to_le_bytes());
            wanted = data.clone();
        }
        writer.create_stream(&names, &data).unwrap();
    }
    let mut out = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    let file = open_bytes(out.into_inner()).unwrap();
    let path = "/header[2]/textbox[1]/ole[1]";
    assert_eq!(property(&file, path, "progId"), "MSGraph.Chart.8");
    assert!(file.get("/header[1]/textbox[1]").is_err());
    assert!(file.get("/footer[2]/textbox[1]").is_err());
    let dir = tempfile::tempdir().unwrap();
    let report = file.extract("ole", dir.path(), Overwrite::Refuse).unwrap();
    assert_eq!(report.saved.len(), 7);
    let saved = report.saved.iter().find(|p| p.node == path).unwrap();
    let bytes = std::fs::read(&saved.path).unwrap();
    let book = stream(&bytes, &["Workbook"]);
    assert_eq!(book, wanted);
    assert_eq!(
        property(&file, &format!("{path}/chart[1]/series[1]"), "values"),
        "6.5,3,7.25"
    );
}
