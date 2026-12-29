//! Excel worksheet objects, their drawing representations and the embedded files.
#![cfg(feature = "xlsx")]

use litchi_core::FileFormat;
use litchi_ops::{
    BatchMode, Code, File, ItemResult, Key, NewNode, OpenOptions, SourceMode, batch, props,
};

#[path = "xlsx_ole/worksheet.rs"]
mod worksheet;

const PATH: &str = "/Sheet1/ole[1]";
const DATA: &str = "data:text/plain;base64,SGVsbG8=";
const ADD: &str = r#"{"command":"add","parent":"/Sheet1","type":"embed","props":{"path":"data:text/plain;base64,SGVsbG8=","ref":"B2:F7"}}"#;

fn prop(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("missing {key}"))
        .value()
        .to_string()
}

fn run(file: &File, text: &str, mode: BatchMode) -> File {
    let items = batch::from_bytes(text.as_bytes(), &Default::default()).unwrap();
    file.batch(&items, mode).unwrap().into_file()
}

fn blank() -> File {
    litchi_ops::create(FileFormat::Xlsx).unwrap()
}

fn xml(file: &File, name: &str) -> String {
    file.raw_wire(name).unwrap().text().unwrap().to_string()
}

fn content(file: &File) -> Vec<u8> {
    file.raw_wire(&prop(file, PATH, "partName"))
        .unwrap()
        .bytes()
        .to_vec()
}

#[test]
fn office_attachments_and_shared_preview() {
    for (fixture, count, prog) in [
        (
            "microsoft-office/excel/excel-links-objects.xlsx",
            1,
            "Document",
        ),
        ("poi/test-data/spreadsheet/WithEmbeded.xlsx", 2, "Worksheet"),
        (
            "poi/test-data/spreadsheet/bug64512_embed.xlsx",
            2,
            "Package",
        ),
    ] {
        let bytes = std::fs::read(format!(
            "{}/../../test-data/{fixture}",
            env!("CARGO_MANIFEST_DIR")
        ))
        .unwrap();
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let file =
                litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                    .unwrap();
            assert_eq!(file.query("ole").unwrap().count(), count);
            assert_eq!(prop(&file, PATH, "progId"), prog);
            assert_eq!(
                prop(&file, PATH, "fileSize"),
                content(&file).len().to_string()
            );
            assert!(prop(&file, PATH, "previewPart").starts_with("/xl/media/"));
            let at = prop(&file, PATH, "anchor");
            let same = file
                .set(
                    PATH,
                    props! {Key::wire("anchor")=>at.as_str(),Key::wire("progId")=>prog},
                )
                .unwrap();
            assert!(same.to_bytes().unwrap() == bytes, "{fixture}");
            if fixture.contains("64512") {
                let preview = prop(&file, PATH, "previewPart");
                let other = file.remove(PATH).unwrap();
                assert_eq!(prop(&other, PATH, "progId"), "Package2");
                assert_eq!(
                    other.raw_wire(&preview).unwrap().bytes(),
                    file.raw_wire(&preview).unwrap().bytes()
                );
            }
        }
    }
}

#[test]
fn frames_content_replacement_and_undo() {
    let added = blank()
        .add(
            "/Sheet1",
            NewNode::wire("oleobject")
                .prop(Key::wire("path"), DATA)
                .prop(Key::wire("anchor"), "B2:F7"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/sheet[1]/ole[1]");
    let before = added.file.to_bytes().unwrap();
    let file = litchi_ops::open_bytes(before.clone()).unwrap();
    assert_eq!(prop(&file, PATH, "objectType"), "ole");
    assert_eq!(prop(&file, PATH, "progId"), "Package");
    assert_eq!(prop(&file, PATH, "anchor"), "B2:F7");
    assert_eq!(prop(&file, PATH, "oleKind"), "object");
    assert!(content(&file).windows(5).any(|b| b == b"Hello"));
    let data = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-links-objects.xlsx"
    );
    for args in [
        props! {Key::wire("src")=>data,Key::wire("progId")=>"Package",Key::wire("anchor")=>"C5:G9"},
        props! {Key::wire("anchor")=>"C5:G9",Key::wire("progId")=>"Package",Key::wire("src")=>data},
    ] {
        let edit = file.edit(|tx| tx.set(PATH, args)).unwrap();
        let after = edit.file();
        assert_eq!(content(after), std::fs::read(data).unwrap());
        assert_eq!(prop(after, PATH, "oleKind"), "package");
        assert_eq!(prop(after, PATH, "progId"), "Package");
        assert_eq!(prop(after, PATH, "anchor"), "C5:G9");
        for part in ["/xl/worksheets/sheet1.xml", "/xl/drawings/drawing1.xml"] {
            let xml = xml(after, part);
            assert!(
                xml.contains("<xdr:col>2</xdr:col>") && xml.contains("<xdr:row>9</xdr:row>"),
                "{xml}"
            );
        }
        assert!(xml(after, "/xl/drawings/vmlDrawing1.vml").contains("2, 0, 4, 0, 7, 0, 9, 0"));
        assert!(
            edit.patch()
                .inverse()
                .apply(after)
                .unwrap()
                .to_bytes()
                .unwrap()
                == before
        );
    }
    let edit = file.edit(|tx| tx.remove(PATH)).unwrap();
    assert_eq!(edit.file().query("ole").unwrap().count(), 0);
    assert!(!edit.file().parts().unwrap().iter().any(|p| {
        ["/embeddings/", "/drawings/", "/media/"]
            .iter()
            .any(|s| p.name().contains(s))
    }));
    assert!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == before
    );
}

#[test]
fn staged_values_and_replay() {
    let equal = format!(
        r#"{{"command":"set","path":"{PATH}","props":{{"src":"{DATA}","anchor":"B2:F7","progId":"Package"}}}}"#
    );
    let change = format!(
        r#"{{"command":"set","path":"{PATH}","props":{{"path":"data:text/plain;base64,YQ==","x":3,"y":4,"width":5,"height":6,"progId":"Package2"}}}}"#
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let file = run(&blank(), &format!("[{ADD},{equal}]"), mode);
        let before = file.to_bytes().unwrap();
        assert!(
            run(&file, &format!("[{equal},{equal}]"), mode)
                .to_bytes()
                .unwrap()
                == before
        );
        let result = run(&file, &format!("[{change},{equal}]"), mode);
        assert_eq!(content(&result), content(&file));
        let dump = result.dump().unwrap();
        assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
        let replay = blank().batch(dump.items(), mode).unwrap().into_file();
        assert_eq!(content(&replay), content(&file));
        for key in ["anchor", "progId", "contentType", "embedExt"] {
            assert_eq!(prop(&replay, PATH, key), prop(&file, PATH, key));
        }
    }
}

#[test]
fn warnings_preserve_input_spelling_and_the_other_key() {
    let file = run(&blank(), &format!("[{ADD}]"), BatchMode::Atomic);
    for (key, value) in [
        ("PreView", "unused"),
        ("pAtH", "https://example.invalid/file"),
        ("SHAPEID", "1"),
        ("oleKind", "object"),
        ("embedExt", "bin"),
        ("progID", "App_Test"),
    ] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let text = format!(
                r#"[{{"command":"set","path":"{PATH}","props":{{"{key}":"{value}","ref":"C2:H8"}}}}]"#
            );
            let items = batch::from_bytes(text.as_bytes(), &Default::default()).unwrap();
            let err = file.apply(&items[0]).err().unwrap();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some(key));
            let options = batch::Options::new()
                .mode(mode)
                .unsupported(batch::Unsupported::Warn);
            let result = file.batch_with(&items, &options).unwrap();
            let ItemResult::Applied(item) = &result.value()[0] else {
                panic!("{text}")
            };
            assert_eq!(item.warnings[0].property_wire(), Some(key));
            assert_eq!(prop(result.file(), PATH, "anchor"), "C2:H8");
        }
    }
    assert!(
        file.set(
            PATH,
            props! {Key::wire("anchor")=>"A1:B2",Key::wire("ref")=>"B2:C3"}
        )
        .is_err()
    );
    assert_eq!(
        file.set(
            PATH,
            props! {Key::wire("anchor")=>"21",Key::wire("progId")=>"Good"}
        )
        .err()
        .unwrap()
        .code(),
        Code::InvalidValue
    );
}

#[test]
fn dump_skips_unresolved_or_misdirected_parts() {
    use std::io::{Cursor, Read as _, Write as _};
    let file = run(&blank(), &format!("[{ADD}]"), BatchMode::Atomic);
    for target in ["embeddings/oleObject1.bin", "media/image1.png"] {
        let mut src = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
        let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for i in 0..src.len() {
            let mut part = src.by_index(i).unwrap();
            let name = part.name().unwrap();
            if name == "xl/worksheets/_rels/sheet1.xml.rels" {
                out.start_file(name, zip::write::SimpleFileOptions::default())
                    .unwrap();
                let mut xml = String::new();
                part.read_to_string(&mut xml).unwrap();
                assert!(xml.contains(target), "{xml}");
                out.write_all(xml.replace(target, "workbook.xml").as_bytes())
                    .unwrap();
            } else {
                out.raw_copy_file(part).unwrap();
            }
        }
        let damaged = litchi_ops::open_bytes(out.finish().unwrap().into_inner()).unwrap();
        let dump = damaged.dump().unwrap();
        assert!(
            !dump
                .items()
                .iter()
                .any(|i| i.kind.as_deref() == Some("ole"))
        );
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("embedded object"))
        );
        if target.contains("oleObject") {
            assert_eq!(
                damaged
                    .set(PATH, props! {Key::wire("src")=>DATA})
                    .err()
                    .unwrap()
                    .code(),
                Code::UnsupportedProperty
            );
        }
    }
}

#[test]
fn archive_is_wrapped_and_protected_office_bytes_stay_native() {
    use base64::Engine as _;
    use std::io::{Cursor, Write as _};
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    out.start_file("memo.txt", zip::write::SimpleFileOptions::default())
        .unwrap();
    out.write_all(b"hello").unwrap();
    let archive = out.finish().unwrap().into_inner();
    let uri = format!(
        "data:application/zip;base64,{}",
        base64::engine::general_purpose::STANDARD.encode(&archive)
    );
    let file = blank()
        .add(
            "/Sheet1",
            NewNode::wire("object")
                .prop(Key::wire("src"), uri)
                .prop(Key::wire("embedExt"), "zip")
                .prop(Key::wire("oleKind"), "package"),
        )
        .unwrap()
        .file;
    assert_eq!(prop(&file, PATH, "progId"), "Package");
    assert_eq!(prop(&file, PATH, "oleKind"), "object");
    let wrapped = content(&file);
    assert!(wrapped.windows(archive.len()).any(|b| b == archive));
    assert!(wrapped.windows(12).any(|b| b == b"embedded.zip"));
    for name in ["excel/excel-encrypted.xlsx", "word/word-encrypted.docx"] {
        let path = format!(
            "{}/../../test-data/microsoft-office/{name}",
            env!("CARGO_MANIFEST_DIR")
        );
        let native = file
            .set(PATH, props! {Key::wire("src")=>path.as_str()})
            .unwrap();
        assert_eq!(prop(&native, PATH, "oleKind"), "object");
        assert_eq!(content(&native), std::fs::read(&path).unwrap());
    }
}

#[test]
fn replay_retains_arrays_beside_an_attachment() {
    let file = blank()
        .set("/Sheet1/A1", props! {Key::wire("value")=>2})
        .unwrap()
        .set(
            "/Sheet1/B1:B2",
            props! {Key::wire("arrayformula")=>"A1:A2*2"},
        )
        .unwrap();
    let file = run(&file, &format!("[{ADD}]"), BatchMode::Atomic);
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank().batch(dump.items(), mode).unwrap();
        assert_eq!(prop(replay.file(), "/Sheet1/B1", "arrayref"), "B1:B2");
        assert_eq!(content(replay.file()), content(&file));
    }
}
