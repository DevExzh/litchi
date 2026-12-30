//! Worksheet markup and part ownership regressions.
use super::*;
use std::io::{Cursor, Read as _, Write as _};

const SHEET: &str = "xl/worksheets/sheet1.xml";

pub(super) fn change_part(file: &File, name: &str, change: impl Fn(&str) -> String) -> File {
    let mut src = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..src.len() {
        let mut part = src.by_index(i).unwrap();
        if part.name().unwrap() == name {
            let mut s = String::new();
            part.read_to_string(&mut s).unwrap();
            let edited = change(&s);
            assert!(edited != s);
            out.start_file(name, zip::write::SimpleFileOptions::default())
                .unwrap();
            out.write_all(edited.as_bytes()).unwrap();
        } else {
            out.raw_copy_file(part).unwrap();
        }
    }
    litchi_ops::open_bytes(out.finish().unwrap().into_inner()).unwrap()
}

#[test]
fn attachments_on_a_hundred_thousand_cells() {
    use std::fmt::Write as _;
    let mut grid = String::from("<sheetData>");
    for row in 1..=10000 {
        write!(grid, r#"<row r="{row}">"#).unwrap();
        for col in 'A'..='J' {
            write!(grid, r#"<c r="{col}{row}"><v>{row}</v></c>"#).unwrap();
        }
        grid.push_str("</row>");
    }
    grid.push_str("</sheetData>");
    let file = change_part(&blank(), SHEET, |s| s.replace("<sheetData/>", &grid));
    let added = file
        .add("/Sheet1", NewNode::wire("ole").prop(Key::wire("src"), DATA))
        .unwrap()
        .file;
    let changed = added
        .set(
            PATH,
            props! {Key::wire("anchor")=>"L2:P9",Key::wire("progId")=>"Package2"},
        )
        .unwrap();
    assert_eq!(changed.query("ole").unwrap().count(), 1);
    assert_eq!(prop(&changed, PATH, "anchor"), "L2:P9");
    let removed = changed.remove(PATH).unwrap();
    assert!(xml(&removed, "/xl/worksheets/sheet1.xml").contains(&grid));
    assert_eq!(removed.query("ole").unwrap().count(), 0);
    let dump = changed.dump().unwrap();
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("ole")),
        "{:?}",
        dump.warnings()
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = blank().batch(dump.items(), mode).unwrap();
        assert_eq!(prop(copy.file(), PATH, "progId"), "Package2");
        assert_eq!(content(copy.file()), content(&changed));
        assert_eq!(
            copy.file()
                .get("/Sheet1/J10000")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("10000")
        );
    }
}

#[test]
fn protected_ooxml_is_a_named_package_while_legacy_files_remain_native() {
    for name in [
        "excel/excel-encrypted.xlsx",
        "word/word-encrypted.docx",
        "excel/excel-encrypted.xlsb",
        "excel/excel-encrypted.xls",
        "word/word-encrypted.doc",
    ] {
        let path = format!(
            "{}/../../test-data/microsoft-office/{name}",
            env!("CARGO_MANIFEST_DIR")
        );
        let original = std::fs::read(&path).unwrap();
        let added = blank()
            .add(
                "/Sheet1",
                NewNode::wire("ole").prop(Key::wire("src"), path.as_str()),
            )
            .unwrap()
            .file;
        let replaced = run(&blank(), &format!("[{ADD}]"), BatchMode::Atomic)
            .set(PATH, props! {Key::wire("src")=>path.as_str()})
            .unwrap();
        for book in [&added, &replaced] {
            assert_eq!(prop(book, PATH, "oleKind"), "object");
            let bytes = content(book);
            if name.ends_with(".doc") || name.ends_with(".xls") {
                assert_eq!(bytes, original);
                continue;
            }
            assert_eq!(prop(book, PATH, "progId"), "Package", "{name}");
            assert_eq!(prop(book, PATH, "embedExt"), "bin");
            let mut ole = litchi_cfb::OleFile::open_slice(&bytes, Default::default()).unwrap();
            let stream = ole.open_stream(&["\u{1}Ole10Native"]).unwrap();
            let filename = name.split_once('/').unwrap().1.as_bytes();
            assert!(stream.windows(filename.len()).any(|b| b == filename));
            assert!(stream.windows(original.len()).any(|b| b == original));
            let dump = book.dump().unwrap();
            let replay = blank().batch(dump.items(), BatchMode::Atomic).unwrap();
            assert!(content(replay.file()) == bytes);
        }
    }
}

#[test]
fn dump_identifies_unrepresentable_object_attributes() {
    let book = run(&blank(), &format!("[{ADD},{ADD}]"), BatchMode::Atomic);
    for (tag, attr) in [
        ("oleObject ", r#"dvAspect="DVASPECT_ICON""#),
        ("objectPr ", r#"macro="Button""#),
        ("objectPr ", r#"altText="Attachment""#),
        ("objectPr ", r#"print="0""#),
        ("objectPr ", r#"disabled="1""#),
    ] {
        let file = change_part(&book, SHEET, |s| {
            s.replacen(tag, &format!("{tag}{attr} "), 1)
        });
        let dump = file.dump().unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("/sheet[1]/ole[1]")
                    && w.message().contains(attr.split_once('=').unwrap().0)),
            "{attr}: {:?}",
            dump.warnings()
        );
        assert_eq!(
            dump.items()
                .iter()
                .filter(|i| i.kind.as_deref() == Some("ole"))
                .count(),
            2
        );
    }
}

#[test]
fn add_and_replace_leave_dangling_targets_unresolved() {
    let source = run(&blank(), &format!("[{ADD}]"), BatchMode::Atomic);
    let rels = "xl/worksheets/_rels/sheet1.xml.rels";
    let damaged = change_part(&source, rels, |s| {
        s.replace("oleObject1.bin", "oleObject2.bin")
            .replace("image1.png", "image2.png")
    });
    let added = damaged
        .add("/Sheet1", NewNode::wire("ole").prop(Key::wire("src"), DATA))
        .unwrap()
        .file;
    for file in [
        &added,
        &added
            .set(
                "/Sheet1/ole[2]",
                props! {Key::wire("src")=>"data:text/plain;base64,WA=="},
            )
            .unwrap(),
    ] {
        let item = file.get(PATH).unwrap();
        assert!(
            !item
                .view()
                .format()
                .unwrap()
                .any(|p| matches!(p.key(), "partName" | "previewPart"))
        );
        assert_eq!(file.query("ole").unwrap().count(), 2);
        assert_ne!(
            prop(file, "/Sheet1/ole[2]", "partName"),
            "/xl/embeddings/oleObject2.bin"
        );
    }
}

#[test]
fn shared_preview_keeps_both_payloads() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/poi/test-data/spreadsheet/bug64512_embed.xlsx")
            .to_vec(),
    )
    .unwrap();
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|warning| warning.message().contains("shared preview")
                && warning.message().contains("/sheet[1]/ole[2]"))
    );
    assert_eq!(
        dump.items()
            .iter()
            .filter_map(|i| i.props.as_ref()?.get(Key::wire("preview")))
            .count(),
        1
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank().batch(dump.items(), mode).unwrap();
        assert_eq!(
            replay.file().query("ole").unwrap().count(),
            2,
            "{:?}",
            dump.warnings()
        );
        for path in [PATH, "/Sheet1/ole[2]"] {
            let payload = |file: &File| {
                file.raw_wire(&prop(file, path, "partName"))
                    .unwrap()
                    .bytes()
                    .to_vec()
            };
            assert_eq!(payload(replay.file()), payload(&file));
        }
    }
}

#[test]
fn refusals_explain_the_obstacle_and_dump_counts_omissions() {
    let book = run(&blank(), &format!("[{ADD},{ADD}]"), BatchMode::Atomic);
    let locked = change_part(&book, SHEET, |s| {
        s.replace(
            "<sheetData/>",
            r#"<sheetData/><sheetProtection sheet="1"/>"#,
        )
    });
    let missing = change_part(&book, "xl/worksheets/_rels/sheet1.xml.rels", |s| {
        s.replace("embeddings/oleObject", "embeddings/absent")
    });
    let drawing = change_part(&book, SHEET, |s| s.replace("legacyDrawing", "otherDrawing"));
    for (file, key, value, reason) in [
        (&locked, "progId", "Package2", "protected"),
        (&missing, "path", DATA, "payload"),
        (&drawing, "ref", "B2:F7", "VML"),
    ] {
        let err = file
            .set(PATH, props! {Key::wire(key)=>value})
            .err()
            .unwrap();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(key));
        assert!(err.message().contains(reason), "{err}");
    }
    let dump = missing.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("embedded object") && w.message().contains("2")),
        "{:?}",
        dump.warnings()
    );
}

#[test]
fn renamed_workbook_uses_the_office_main_part() {
    let dir = tempfile::tempdir().unwrap();
    let file = dir.path().join("renamed.dat");
    let bytes = blank().to_bytes().unwrap();
    std::fs::write(&file, &bytes).unwrap();
    let book = blank()
        .add(
            "/Sheet1",
            NewNode::wire("ole").prop(Key::wire("src"), file.to_str().unwrap()),
        )
        .unwrap()
        .file;
    assert_eq!(prop(&book, PATH, "progId"), "Excel.Sheet.12");
    assert_eq!(prop(&book, PATH, "embedExt"), "xlsx");
    assert_eq!(prop(&book, PATH, "oleKind"), "package");
    let copy = blank()
        .batch(book.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(content(copy.file()), bytes);
}

#[test]
fn dumps_of_native_encrypted_workbooks_select_the_package_handler() {
    use litchi_opc::{OpcPackage, PackURI, constants::relationship_type::OLE_OBJECT};
    let file = blank()
        .add(
            "/Sheet1",
            NewNode::wire("ole").prop(
                Key::wire("src"),
                concat!(
                    env!("CARGO_MANIFEST_DIR"),
                    "/../../test-data/microsoft-office/excel/excel-links-objects.xlsx"
                ),
            ),
        )
        .unwrap()
        .file;
    let mut package =
        OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let name = PackURI::new(prop(&file, PATH, "partName")).unwrap();
    let encrypted =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-encrypted.xlsx");
    package
        .get_part_mut(&name)
        .unwrap()
        .set_blob(encrypted.to_vec());
    let rels = package
        .get_part_mut(&PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap()
        .rels_mut();
    let id = prop(&file, PATH, "relId");
    let old = rels.remove(&id).unwrap();
    rels.add_relationship(
        OLE_OBJECT.to_owned(),
        old.target_ref().to_owned(),
        id,
        false,
    );
    let mut bytes = Vec::new();
    package.write_to(Cursor::new(&mut bytes)).unwrap();
    let old = litchi_ops::open_bytes(bytes).unwrap();
    let dump = old.dump().unwrap();
    let replay = blank().batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(prop(replay.file(), PATH, "progId"), "Package");
    let data = content(replay.file());
    assert!(data.windows(encrypted.len()).any(|b| b == encrypted));
}
