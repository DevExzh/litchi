#![cfg(feature = "docx")]
//! Embedded objects of DOCX paragraphs: a file added, changed and removed
//! with the parts that hold it.

use std::io::{Cursor, Read as _, Write as _};

use base64::Engine as _;
use litchi_ops::{BatchMode, Code, File, Key, NewNode, Props};

const SHEET: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const OBJECT: &str = "application/vnd.openxmlformats-officedocument.oleObject";

/// What stands for a workbook: a package is stored as it is.
fn workbook() -> Vec<u8> {
    package("xl/workbook.xml")
}

fn package(part: &str) -> Vec<u8> {
    use litchi_opc::constants::{content_type as ct, relationship_type as rt};

    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    let main = if part.starts_with("xl/") {
        ct::SML_SHEET_MAIN
    } else {
        ct::WML_DOCUMENT_MAIN
    };
    writer.start_file("[Content_Types].xml", options).unwrap();
    write!(writer, r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="{}"/><Override PartName="/{part}" ContentType="{main}"/></Types>"#, ct::OPC_RELATIONSHIPS).unwrap();
    writer.start_file("_rels/.rels", options).unwrap();
    write!(writer, r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{}" Target="{part}"/></Relationships>"#, rt::OFFICE_DOCUMENT).unwrap();
    writer.start_file(part, options).unwrap();
    writer.write_all(b"<x/>").unwrap();
    writer.finish().unwrap().into_inner()
}

fn compound() -> Vec<u8> {
    let mut writer = litchi_cfb::OleWriter::new();
    writer.create_stream(&["Workbook"], &[1; 5000]).unwrap();
    let mut out = Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    out.into_inner()
}

/// A document whose edits replace it.
struct Document(File);

impl Document {
    fn add(&mut self, parent: &str, node: NewNode<'_>) -> litchi_ops::Result<String> {
        let added = self.0.add(parent, node)?;
        let path = added.path.to_string();
        self.0 = added.into_file();
        Ok(path)
    }

    fn set(&mut self, path: &str, pairs: &[(&'static str, &str)]) -> litchi_ops::Result<()> {
        self.0 = self.0.set(path, props(pairs))?;
        Ok(())
    }

    fn remove(&mut self, path: &str) {
        self.0 = self.0.remove(path).unwrap();
    }

    fn reopen(&self) -> Self {
        Self(litchi_ops::open_bytes(self.0.to_bytes().unwrap()).unwrap())
    }

    fn objects(&self) -> usize {
        self.0.query("ole").unwrap().count()
    }
}

fn blank() -> Document {
    let mut file = Document(litchi_ops::create(litchi_core::FileFormat::Docx).unwrap());
    file.add("/body", element("p", &[("text", "Before ")]))
        .unwrap();
    file
}

fn data(media_type: &str, bytes: &[u8]) -> String {
    let text = base64::engine::general_purpose::STANDARD.encode(bytes);
    format!("data:{media_type};base64,{text}")
}

fn props(pairs: &[(&'static str, &str)]) -> Props<'static> {
    pairs.iter().fold(Props::new(), |props, (key, value)| {
        props.with(Key::wire(*key), (*value).to_owned())
    })
}

fn element(kind: &'static str, pairs: &[(&'static str, &str)]) -> NewNode<'static> {
    NewNode::wire(kind).with_props(props(pairs)).unwrap()
}

fn object(pairs: &[(&'static str, &str)]) -> NewNode<'static> {
    element("ole", pairs)
}

fn property(file: &Document, path: &str, key: &str) -> Option<String> {
    let node = file.0.get(path).unwrap();
    let view = node.view();
    let mut format = view.format().unwrap();
    format
        .find(|property| property.key() == key)
        .map(|property| property.to_string())
}

fn parts(file: &Document) -> Vec<(String, Vec<u8>)> {
    let mut archive = zip::ZipArchive::new(Cursor::new(file.0.to_bytes().unwrap())).unwrap();
    (0..archive.len())
        .map(|index| {
            let mut entry = archive.by_index(index).unwrap();
            let name = entry.name().unwrap().into_owned();
            let mut bytes = Vec::new();
            entry.read_to_end(&mut bytes).unwrap();
            (name, bytes)
        })
        .collect()
}

fn part(file: &Document, name: &str) -> String {
    let found = parts(file).into_iter().find(|(part, _)| part == name);
    String::from_utf8(found.unwrap().1).unwrap()
}

fn embedded(file: &Document) -> Vec<String> {
    let mut names: Vec<String> = parts(file)
        .into_iter()
        .map(|(name, _)| name)
        .filter(|name| name.contains("/embeddings/") || name.contains("/media/"))
        .collect();
    names.sort();
    names
}

#[test]
fn a_workbook_is_added_to_the_body_and_reads_back() {
    let mut file = blank();
    let source = data(SHEET, &workbook());
    let path = file
        .add(
            "/body",
            object(&[("src", &source), ("width", "5cm"), ("height", "2cm")]),
        )
        .unwrap();
    assert_eq!(path, "/body/p[2]/ole[1]");
    let expected = [
        ("objectType", "ole"),
        ("display", "icon"),
        ("progId", "Excel.Sheet.12"),
        ("contentType", SHEET),
        ("fileSize", &*workbook().len().to_string()),
        ("width", "5cm"),
        ("height", "2cm"),
    ];
    for file in [&file, &file.reopen()] {
        for (key, value) in expected {
            assert_eq!(property(file, &path, key).as_deref(), Some(value), "{key}");
        }
        assert!(property(file, &path, "relId").is_some());
        assert_eq!(property(file, &path, "src"), None);
        assert_eq!(file.objects(), 1);
    }
    assert_eq!(
        embedded(&file),
        [
            "word/embeddings/Microsoft_Excel_Worksheet.xlsx",
            "word/media/image1.png"
        ]
    );
    let stored = parts(&file)
        .into_iter()
        .find(|(name, _)| name.ends_with("Worksheet.xlsx"))
        .unwrap();
    assert_eq!(stored.1, workbook());
}

#[test]
fn an_object_goes_beside_the_runs_of_a_paragraph() {
    let mut file = blank();
    file.add(
        "/body/p[1]",
        object(&[("src", &data("application/msword", &compound()))])
            .at(litchi_ops::Placement::Start),
    )
    .unwrap();
    let path = "/body/p[1]/ole[1]";
    assert_eq!(
        property(&file, path, "progId").as_deref(),
        Some("Word.Document.8")
    );
    let xml = part(&file, "word/document.xml");
    assert!(xml.find("OLEObject").unwrap() < xml.find("Before").unwrap());
    let relationships = part(&file, "word/_rels/document.xml.rels");
    assert!(relationships.contains("relationships/oleObject\""));
    assert!(relationships.contains("Microsoft_Word_97-2003_Document.doc\""));
}

/// Word opens a file of another kind from a compound file with its name.
#[test]
fn another_file_is_packaged_with_its_name() {
    let folder = tempfile::tempdir().unwrap();
    let source = folder.path().join("Zahlen für März.txt");
    std::fs::write(&source, "one\ntwo\n").unwrap();
    let mut file = blank();
    let path = file
        .add("/body", object(&[("path", source.to_str().unwrap())]))
        .unwrap();
    assert_eq!(property(&file, &path, "progId").as_deref(), Some("Package"));
    assert_eq!(
        property(&file, &path, "contentType").as_deref(),
        Some(OBJECT)
    );
    let bytes = parts(&file)
        .into_iter()
        .find(|(name, _)| name == "word/embeddings/oleObject1.bin")
        .unwrap()
        .1;
    let mut compound =
        litchi_cfb::OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default())
            .unwrap();
    let stream = compound.open_stream(&["\u{1}Ole10Native"]).unwrap();
    assert_eq!(
        u32::from_le_bytes(stream[..4].try_into().unwrap()) as usize,
        stream.len() - 4
    );
    assert!(stream[6..].starts_with(b"Zahlen f_r M_rz.txt\0"));
    assert!(
        stream
            .windows(12)
            .any(|window| window == b"\x08\0\0\0one\ntwo\n")
    );
    let wide: Vec<u8> = "Zahlen für März.txt"
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect();
    assert!(stream.ends_with(&wide));
}

#[test]
fn the_size_the_program_and_the_file_change() {
    let mut file = blank();
    let source = data(SHEET, &workbook());
    let path = file.add("/body", object(&[("src", &source)])).unwrap();
    let before = file.0.to_bytes().unwrap();
    // What `get` reports changes nothing, and neither does the same file.
    let shown = [
        ("width", property(&file, &path, "width").unwrap()),
        ("height", property(&file, &path, "height").unwrap()),
        ("progId", property(&file, &path, "progId").unwrap()),
        ("src", source),
    ];
    for (key, value) in &shown {
        file.set(&path, &[(key, value)]).unwrap();
        assert_eq!(file.0.to_bytes().unwrap(), before, "{key}");
    }
    file.set(&path, &[("width", "4cm")]).unwrap();
    assert_eq!(property(&file, &path, "width").as_deref(), Some("4cm"));
    assert_eq!(property(&file, &path, "height"), Some(shown[1].1.clone()));
    file.set(&path, &[("progId", "Excel.Sheet.8")]).unwrap();
    check_package(&file, &path, "embedded.xlsx", &workbook());
    // A new file brings its program, its type and its name, and the old one
    // goes.
    let document = data(
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        &package("word/document.xml"),
    );
    file.set(&path, &[("src", &document)]).unwrap();
    assert_eq!(
        property(&file, &path, "progId").as_deref(),
        Some("Word.Document.12")
    );
    assert_eq!(
        embedded(&file),
        [
            "word/embeddings/Microsoft_Word_Document.docx",
            "word/media/image1.png"
        ]
    );
    assert!(!part(&file, "word/_rels/document.xml.rels").contains("Worksheet"));
    // The embedded document is no part of this one's text.
    file.add("/body", object(&[("src", &document)])).unwrap();
    assert_eq!(file.objects(), 2);
    let _ = file.reopen();
}

#[test]
fn a_removed_object_leaves_no_part() {
    let mut file = blank();
    let empty = parts(&file);
    let source = data(SHEET, &workbook());
    for _ in 0..3 {
        file.add("/body/p[1]", object(&[("src", &source)])).unwrap();
    }
    assert_eq!(embedded(&file).len(), 6);
    file.remove("/body/p[1]/ole[2]");
    assert_eq!(embedded(&file).len(), 4);
    assert_eq!(file.objects(), 2);
    let saved = file.reopen();
    for mut file in [file, saved] {
        file.remove("/body/p[1]/ole[2]");
        file.remove("/body/p[1]/ole[1]");
        assert!(embedded(&file).is_empty());
        let text = |parts: &[(String, Vec<u8>)], name: &str| {
            parts
                .iter()
                .find(|(part, _)| part == name)
                .unwrap()
                .1
                .clone()
        };
        let left = parts(&file);
        for name in ["word/document.xml", "word/_rels/document.xml.rels"] {
            assert_eq!(text(&left, name), text(&empty, name), "{name}");
        }
    }
}

/// An object of a header is related from the header's part.
#[test]
fn an_object_of_a_header_has_the_parts_of_the_header() {
    let mut file = blank();
    file.add("/", element("header", &[("text", "Top")]))
        .unwrap();
    let source = data(SHEET, &workbook());
    let path = file
        .add("/header[1]/p[1]", object(&[("src", &source)]))
        .unwrap();
    assert_eq!(path, "/header[1]/p[1]/ole[1]");
    assert_eq!(
        property(&file, &path, "contentType").as_deref(),
        Some(SHEET)
    );
    let relationships = |file: &Document| {
        parts(file)
            .into_iter()
            .find(|(name, _)| name.starts_with("word/_rels/header"))
            .map(|(_, bytes)| String::from_utf8(bytes).unwrap())
    };
    assert!(relationships(&file).unwrap().contains("Worksheet.xlsx"));
    assert!(!part(&file, "word/_rels/document.xml.rels").contains("Worksheet"));
    file.set(&path, &[("height", "3cm")]).unwrap();
    assert_eq!(property(&file, &path, "height").as_deref(), Some("3cm"));
    file.remove(&path);
    assert!(embedded(&file).is_empty());
}

#[test]
fn the_caller_can_say_what_the_file_is() {
    let mut file = blank();
    let source = data("application/octet-stream", &compound());
    let path = file
        .add(
            "/body",
            object(&[
                ("src", &source),
                ("oleKind", "object"),
                ("contentType", "application/vnd.ms-excel"),
                ("embedExt", "xls"),
                ("progId", "Excel.Sheet.8"),
            ]),
        )
        .unwrap();
    assert_eq!(
        property(&file, &path, "contentType").as_deref(),
        Some("application/vnd.ms-excel")
    );
    assert!(embedded(&file)[0].ends_with(".xls"));
    let stored = parts(&file)
        .into_iter()
        .find(|(name, _)| name.ends_with(".xls"))
        .unwrap();
    assert_eq!(stored.1, compound());
}

#[test]
fn values_that_make_no_object_are_refused_by_name() {
    let source = data(SHEET, &workbook());
    let text = data(SHEET, b"not a workbook");
    let cases: [(&[(&str, &str)], Code, &str); 10] = [
        (
            &[("progId", "Excel.Sheet.12")],
            Code::MissingProperty,
            "src",
        ),
        (&[("src", &text)], Code::InvalidValue, "src"),
        (&[("src", "data:;base64,")], Code::InvalidValue, "src"),
        (
            &[("src", &source), ("progId", "1 2")],
            Code::InvalidValue,
            "progId",
        ),
        (
            &[("src", &source), ("embedExt", "../x")],
            Code::InvalidValue,
            "embedExt",
        ),
        (
            &[("src", &source), ("contentType", "sheet")],
            Code::InvalidValue,
            "contentType",
        ),
        (
            &[("src", &source), ("oleKind", "link")],
            Code::InvalidValue,
            "oleKind",
        ),
        (
            &[("src", &source), ("preview", &text)],
            Code::InvalidValue,
            "preview",
        ),
        (
            &[("src", &source), ("width", "0")],
            Code::InvalidValue,
            "width",
        ),
        (
            &[("src", &source), ("display", "content")],
            Code::UnsupportedProperty,
            "display",
        ),
    ];
    let mut file = blank();
    let before = file.0.to_bytes().unwrap();
    for (pairs, code, key) in cases {
        let error = file.add("/body", object(pairs)).unwrap_err();
        assert_eq!(error.code(), code, "{key}: {error}");
        assert_eq!(
            error.property().map(|name| name.to_string()).as_deref(),
            Some(key)
        );
        assert_eq!(file.0.to_bytes().unwrap(), before);
    }
    for (first, second) in [("src", "path"), ("path", "src")] {
        let error = file
            .add("/body", object(&[(first, &source), (second, &text)]))
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(
            error.property().map(|name| name.to_string()).as_deref(),
            Some(second)
        );
    }
    let path = file.add("/body", object(&[("src", &source)])).unwrap();
    for key in ["preview", "contentType", "embedExt", "oleKind"] {
        let error = file.set(&path, &[(key, "object")]).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{key}");
    }
}

/// `file` with its main part changed by `change`.
fn with_markup(file: &Document, change: impl Fn(&str) -> String) -> Document {
    with_xml(file, "word/document.xml", change)
}

fn with_xml(file: &Document, part: &str, change: impl Fn(&str) -> String) -> Document {
    with_part(file, part, |bytes| {
        change(std::str::from_utf8(bytes).unwrap()).into_bytes()
    })
}

fn with_part(file: &Document, part: &str, change: impl Fn(&[u8]) -> Vec<u8>) -> Document {
    let mut target = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, mut bytes) in parts(file) {
        if name == part {
            bytes = change(&bytes);
        }
        target
            .start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        target.write_all(&bytes).unwrap();
    }
    Document(litchi_ops::open_bytes(target.finish().unwrap().into_inner()).unwrap())
}

/// A linked object has no file here, and one without a picture no size. A
/// caller that warns gets the rest of its command.
#[test]
fn what_an_object_cannot_take_is_left_out_with_a_warning() {
    use litchi_ops::batch::{Options, Unsupported};
    let source = data(SHEET, &workbook());
    let mut file = blank();
    let path = file.add("/body/p[1]", object(&[("src", &source)])).unwrap();
    let linked = with_markup(&file, |xml| {
        xml.replace(r#"Type="Embed""#, r#"Type="Link""#)
    });
    let bare = with_markup(&file, |xml| {
        let start = xml.find("<v:shape ").unwrap();
        let end = xml.find("</v:shape>").unwrap() + "</v:shape>".len();
        format!("{}{}", &xml[..start], &xml[end..])
    });
    for (file, key, value) in [
        (&linked, "src", source.as_str()),
        (&linked, "path", source.as_str()),
        (&bare, "width", "3cm"),
        (&bare, "height", "3cm"),
    ] {
        let mut pairs = [(key, value), ("progId", "Other.Program")];
        for _ in 0..2 {
            let mut item = litchi_ops::BatchItem::new("set");
            item.path = Some(path.clone().into());
            item.props = Some(props(&pairs));
            let error = file.0.set(&path, props(&pairs)).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty, "{error}");
            assert_eq!(error.property_wire(), Some(key));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
                let commit = file.0.batch_with([item.clone()], &options).unwrap();
                let changed = Document(commit.file().clone());
                let program = property(&changed, &path, "progId");
                assert_eq!(program.as_deref(), Some("Other.Program"), "{key}");
            }
            let options = Options::new().unsupported(Unsupported::Warn);
            let commit = file.0.apply_with(&item, &options).unwrap();
            let [warning] = &*commit.value().warnings else {
                panic!("one skipped property");
            };
            assert_eq!(warning.property_wire(), Some(key));
            pairs.reverse();
        }
    }
}

/// An object in a compatibility branch has a second form that would stay.
#[test]
fn an_object_with_a_fallback_is_not_changed() {
    let source = data(SHEET, &workbook());
    let mut file = blank();
    let path = file.add("/body/p[1]", object(&[("src", &source)])).unwrap();
    let file = with_markup(&file, |xml| {
        let start = xml.find("<w:object").unwrap();
        let end = xml.find("</w:object>").unwrap() + "</w:object>".len();
        format!(
            r#"{}<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="v">{}</mc:Choice><mc:Fallback><w:t>object</w:t></mc:Fallback></mc:AlternateContent>{}"#,
            &xml[..start],
            &xml[start..end],
            &xml[end..]
        )
    });
    assert!(property(&file, &path, "progId").is_some());
    let error = file.0.set(&path, props(&[("width", "3cm")])).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
    let error = file.0.remove(&path).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
}

/// Word shows only the picture of an object whose file it cannot open.
#[test]
fn a_damaged_file_is_refused() {
    const DOCUMENT: &str = "application/msword";
    let mut header = compound();
    header.truncate(8);
    header.resize(4096, 0);
    let whole = workbook();
    for (media_type, bytes) in [
        (SHEET, &b"PK\x03\x04junk"[..]),
        (SHEET, &whole[..whole.len() - 30]),
        (DOCUMENT, &header),
        (OBJECT, &header),
    ] {
        let mut file = blank();
        let source = data(media_type, bytes);
        let error = file
            .add("/body", object(&[("src", &source)]))
            .expect_err(media_type);
        assert_eq!(error.code(), Code::InvalidValue);
        assert!(error.message().contains("damaged"), "{error}");
        let path = file
            .add("/body", object(&[("src", &data(SHEET, &whole))]))
            .unwrap();
        assert!(file.set(&path, &[("src", &source)]).is_err());
    }
    // Windows stores every other file as it is, whatever its first bytes say.
    let mut file = blank();
    let source = data("application/zip", b"PK\x03\x04junk");
    file.add("/body", object(&[("src", &source)])).unwrap();
}

#[test]
fn office_containers_determine_the_relationship_on_add_and_replacement() {
    let mut file = blank();
    let zip = data(SHEET, &workbook());
    let binary = data(SHEET, &compound());
    let path = file.add("/body/p[1]", object(&[("src", &zip)])).unwrap();
    let check = |file: &Document, kind: &str, bytes: &[u8]| {
        assert!(
            part(file, "word/_rels/document.xml.rels").contains(&format!("relationships/{kind}\""))
        );
        assert_eq!(
            property(file, &path, "progId").as_deref(),
            Some("Excel.Sheet.12")
        );
        assert_eq!(property(file, &path, "contentType").as_deref(), Some(SHEET));
        let payloads: Vec<_> = parts(file)
            .into_iter()
            .filter(|(n, _)| n.starts_with("word/embeddings/"))
            .collect();
        assert_eq!(payloads.len(), 1);
        assert!(payloads[0].0.ends_with(".xlsx"));
        assert_eq!(payloads[0].1, bytes);
    };
    check(&file, "package", &workbook());
    // An older writer attached the raw compound file as a ZIP package.
    let old = with_part(
        &file,
        "word/embeddings/Microsoft_Excel_Worksheet.xlsx",
        |_| compound(),
    );
    check(&old, "package", &compound());
    file.set(&path, &[("src", &binary)]).unwrap();
    check_package(&file.reopen(), &path, "embedded.xlsx", &compound());
    let before = old.0.to_bytes().unwrap();
    let command = |src: &str| {
        let mut item = litchi_ops::BatchItem::new("set");
        item.path = Some(path.clone().into());
        item.props = Some(props(&[("src", src)]));
        item
    };
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for sources in [vec![&binary], vec![&binary, &zip, &binary, &binary]] {
            let steps: Vec<_> = sources.into_iter().map(|s| command(s)).collect();
            let edit = old.0.batch(&steps, mode).unwrap();
            let mut changed = Document(edit.file().clone());
            check_package(&changed, &path, "embedded.xlsx", &compound());
            assert!(
                edit.patch()
                    .inverse()
                    .apply(&changed.0)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == before
            );
            let saved = changed.0.to_bytes().unwrap();
            changed.set(&path, &[("src", &binary)]).unwrap();
            assert!(changed.0.to_bytes().unwrap() == saved);
        }
    }
}

#[test]
fn ordinary_archives_keep_their_names_unless_explicitly_stored_as_packages() {
    let dir = tempfile::tempdir().unwrap();
    let bytes =
        include_bytes!("../../../test-data/zip/python-zip64/zip32-signed-store-deflate.zip");
    for name in ["notes.zip", "notes.xlsx", "notes"] {
        let path = dir.path().join(name);
        std::fs::write(&path, bytes).unwrap();
        let src = path.to_str().unwrap();
        let mut file = blank();
        let path = file.add("/body", object(&[("src", src)])).unwrap();
        assert_eq!(property(&file, &path, "progId").as_deref(), Some("Package"));
        let payload = parts(&file)
            .into_iter()
            .find(|(name, _)| name.ends_with("oleObject1.bin"))
            .unwrap()
            .1;
        let mut ole = litchi_cfb::OleFile::open_slice(&payload, Default::default()).unwrap();
        let stream = ole.open_stream(&["\u{1}Ole10Native"]).unwrap();
        assert!(stream[6..].starts_with(format!("{name}\0").as_bytes()));
        assert!(stream.windows(bytes.len()).any(|w| w == bytes));
        let before = file.0.to_bytes().unwrap();
        file.set(&path, &[("src", src)]).unwrap();
        assert!(file.0.to_bytes().unwrap() == before);
    }
    let mut file = blank();
    file.add(
        "/body",
        object(&[
            ("src", &data("application/zip", bytes)),
            ("oleKind", "package"),
        ]),
    )
    .unwrap();
    assert!(part(&file, "word/_rels/document.xml.rels").contains("relationships/package\""));
    assert!(parts(&file).iter().any(|(_, data)| data == bytes));
}

#[test]
fn each_story_owns_its_embedded_file_relationship() {
    let mut file = blank();
    let protected = data(SHEET, &compound());
    let zip = data(SHEET, &workbook());
    for (kind, parent, owner, path) in [
        ("header", "/", "header1", "/header[1]/p[1]"),
        ("footer", "/", "footer1", "/footer[1]/p[1]"),
        ("footnote", "/body/p[1]", "footnotes", "/footnote[1]/p[1]"),
        ("endnote", "/body/p[1]", "endnotes", "/endnote[1]/p[1]"),
        (
            "table",
            "/body",
            "document",
            "/body/tbl[1]/tr[1]/tc[1]/p[1]",
        ),
    ] {
        let new = if kind == "table" {
            element(kind, &[("rows", "1"), ("cols", "1")])
        } else {
            element(kind, &[("text", kind)])
        };
        file.add(parent, new).unwrap();
        let target = file.add(path, object(&[("src", &protected)])).unwrap();
        let name = format!("word/_rels/{owner}.xml.rels");
        assert!(
            part(&file, &name).contains("relationships/oleObject\""),
            "{kind}"
        );
        file = file.reopen();
        let before = file.0.to_bytes().unwrap();
        file.set(&target, &[("src", &protected)]).unwrap();
        assert!(file.0.to_bytes().unwrap() == before, "{kind}");
        file.set(&target, &[("src", &zip)]).unwrap();
        let xml = part(&file, &name);
        assert!(xml.contains("relationships/package\""), "{kind}");
        assert!(!xml.contains("relationships/oleObject\""), "{kind}");
    }
}

#[test]
fn word_keeps_protected_office_files_in_named_packages() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-encrypted.xlsx"
    );
    let bytes = std::fs::read(path).unwrap();
    let uri = data(SHEET, &bytes);
    let folder = tempfile::tempdir().unwrap();
    let renamed = folder.path().join("attachment.bin");
    std::fs::write(&renamed, &bytes).unwrap();
    for (src, name) in [
        (path, "excel-encrypted.xlsx"),
        (renamed.to_str().unwrap(), "attachment.bin"),
        (uri.as_str(), "embedded.xlsx"),
    ] {
        let mut file = blank();
        let target = file.add("/body/p[1]", object(&[("src", src)])).unwrap();
        for replace in [false, true] {
            if replace {
                file.set(&target, &[("src", &data(SHEET, &workbook()))])
                    .unwrap();
                file.set(&target, &[("src", src)]).unwrap();
            }
            file = file.reopen();
            check_package(&file, &target, name, &bytes);
            let before = file.0.to_bytes().unwrap();
            file.set(&target, &[("src", src)]).unwrap();
            assert!(file.0.to_bytes().unwrap() == before);
        }
    }
}

fn check_package(file: &Document, target: &str, name: &str, bytes: &[u8]) {
    assert!(part(file, "word/_rels/document.xml.rels").contains("relationships/oleObject\""));
    assert_eq!(property(file, target, "progId").as_deref(), Some("Package"));
    assert_eq!(
        property(file, target, "contentType").as_deref(),
        Some(OBJECT)
    );
    let payload = parts(file)
        .into_iter()
        .find(|(n, _)| n.starts_with("word/embeddings/"))
        .unwrap()
        .1;
    let mut ole = litchi_cfb::OleFile::open_slice(&payload, Default::default()).unwrap();
    let stream = ole.open_stream(&["\u{1}Ole10Native"]).unwrap();
    assert!(stream[6..].starts_with(format!("{name}\0").as_bytes()));
    let start = 6 + 3 * (name.len() + 1) + 12;
    assert!(stream[start..start + bytes.len()] == *bytes);
}

#[test]
fn word_packages_mistyped_and_rights_managed_workbooks() {
    let dir = tempfile::tempdir().unwrap();
    let mut rights = litchi_cfb::OleWriter::new();
    rights
        .create_stream(&["EncryptedPackage"], &[0; 5000])
        .unwrap();
    let mut output = Cursor::new(Vec::new());
    rights.write_to(&mut output).unwrap();
    for (name, bytes) in [
        ("old.xlsx", compound()),
        ("rights.XLSX", output.into_inner()),
        ("broken.xlsx", compound()[..16].to_vec()),
    ] {
        let path = dir.path().join(name);
        std::fs::write(&path, &bytes).unwrap();
        let src = path.to_str().unwrap();
        let mut file = blank();
        let target = file.add("/body", object(&[("src", src)])).unwrap();
        check_package(&file, &target, name, &bytes);
        file.set(&target, &[("src", &data(SHEET, &workbook()))])
            .unwrap();
        file.set(&target, &[("src", src)]).unwrap();
        check_package(&file.reopen(), &target, name, &bytes);
    }
}

#[test]
fn office_type_hints_do_not_label_a_package_as_a_native_workbook() {
    let bytes = compound();
    let src = data("application/vnd.ms-excel", &bytes);
    for (key, value) in [
        ("contentType", SHEET),
        ("embedExt", "xlsx"),
        ("progId", "Excel.Sheet.12"),
    ] {
        let mut pairs = [("src", src.as_str()), (key, value)];
        for _ in 0..2 {
            let mut file = blank();
            let target = file.add("/body", object(&pairs)).unwrap();
            check_package(&file, &target, "embedded.xlsx", &bytes);
            pairs.reverse();
        }
    }
    let mut file = blank();
    let target = file
        .add("/body", object(&[("src", &src), ("oleKind", "package")]))
        .unwrap();
    assert_eq!(
        property(&file, &target, "progId").as_deref(),
        Some("Excel.Sheet.8")
    );
    for props in [
        [("progId", "Excel.Sheet.12"), ("src", src.as_str())],
        [("src", src.as_str()), ("progId", "Excel.Sheet.12")],
    ] {
        file.set(&target, &props).unwrap();
        check_package(&file, &target, "embedded.xlsx", &bytes);
    }
}

#[test]
fn renamed_office_archives_keep_their_native_program_and_bytes() {
    let dir = tempfile::tempdir().unwrap();
    let docx = package("word/document.xml");
    let pptx =
        include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.pptx");
    let xlsx = workbook();
    for (bytes, ext, program, media) in [
        (xlsx.as_slice(), "xls", "Excel.Sheet.12", SHEET),
        (
            docx.as_slice(),
            "doc",
            "Word.Document.12",
            litchi_opc::constants::content_type::WML_DOCUMENT,
        ),
        (
            pptx.as_slice(),
            "ppt",
            "PowerPoint.Show.12",
            "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        ),
    ] {
        for suffix in [
            ".zip",
            ".tmp",
            ".pdf",
            "",
            &format!(".{ext}"),
            ".docx",
            "octets",
            "zip-uri",
        ] {
            let path = dir.path().join(format!("book{suffix}"));
            let source = match suffix {
                "octets" => data("application/octet-stream", bytes),
                "zip-uri" => data("application/zip", bytes),
                _ => {
                    std::fs::write(&path, bytes).unwrap();
                    path.to_str().unwrap().to_owned()
                },
            };
            let mut file = blank();
            let target = file.add("/body/p[1]", object(&[("src", &source)])).unwrap();
            for replace in [false, true] {
                if replace {
                    file.set(&target, &[("src", "data:text/plain;base64,QQ==")])
                        .unwrap();
                    file.set(&target, &[("src", &source)]).unwrap();
                }
                file = file.reopen();
                assert_eq!(
                    property(&file, &target, "progId").as_deref(),
                    Some(program),
                    "{ext} {suffix}"
                );
                assert_eq!(
                    property(&file, &target, "contentType").as_deref(),
                    Some(media)
                );
                assert!(
                    part(&file, "word/_rels/document.xml.rels").contains("relationships/package\"")
                );
                let payloads: Vec<_> = parts(&file)
                    .into_iter()
                    .filter(|(n, _)| n.starts_with("word/embeddings/"))
                    .collect();
                assert_eq!(payloads.len(), 1);
                assert!(payloads[0].0.ends_with(&format!(".{ext}x")));
                assert!(payloads[0].1 == bytes);
                let before = file.0.to_bytes().unwrap();
                file.set(&target, &[("src", &source)]).unwrap();
                assert!(file.0.to_bytes().unwrap() == before);
            }
        }
    }
}

#[test]
fn detected_archive_type_overrides_conflicting_word_hints() {
    let dir = tempfile::tempdir().unwrap();
    let bytes = workbook();
    let wrong = litchi_opc::constants::content_type::WML_DOCUMENT;
    for name in ["book.zip", "book.xlsx"] {
        let path = dir.path().join(name);
        std::fs::write(&path, &bytes).unwrap();
        let src = ("src", path.to_str().unwrap());
        let mime = ("contentType", wrong);
        let ext = ("embedExt", "docx");
        for pairs in [
            &[src, mime][..],
            &[src, ext],
            &[src, mime, ext],
            &[ext, mime, src],
        ] {
            let mut file = blank();
            let target = file.add("/body", object(pairs)).unwrap();
            let file = file.reopen();
            assert_eq!(
                property(&file, &target, "contentType").as_deref(),
                Some(SHEET)
            );
            assert_eq!(
                property(&file, &target, "progId").as_deref(),
                Some("Excel.Sheet.12")
            );
            let (part, payload) = parts(&file)
                .into_iter()
                .find(|(n, _)| n.starts_with("word/embeddings/"))
                .unwrap();
            assert!(part.ends_with(".xlsx"), "{part}");
            assert!(payload == bytes);
        }
    }
}

#[test]
fn forced_objects_keep_the_archive_in_a_named_package() {
    let dir = tempfile::tempdir().unwrap();
    let archive = workbook();
    for bytes in [archive.as_slice(), &archive[..16]] {
        let path = dir.path().join("record.xlsx");
        std::fs::write(&path, bytes).unwrap();
        let mut file = blank();
        let target = file
            .add(
                "/body",
                object(&[("src", path.to_str().unwrap()), ("oleKind", "object")]),
            )
            .unwrap();
        check_package(&file, &target, "record.xlsx", bytes);
    }
}

#[test]
fn a_wrapped_attachment_retains_the_package_program() {
    let bytes = compound();
    let src = data(SHEET, &bytes);
    for prog in ["Excel.Sheet.8", "Other.Program"] {
        let mut file = blank();
        let mut pairs = [("src", src.as_str()), ("progId", prog)];
        let path = file.add("/body", object(&pairs)).unwrap();
        check_package(&file, &path, "embedded.xlsx", &bytes);
        pairs.reverse();
        let before = file.0.to_bytes().unwrap();
        file.set(&path, &pairs).unwrap();
        assert!(file.0.to_bytes().unwrap() == before);
        file.set(&path, &[("progId", prog)]).unwrap();
        assert!(file.0.to_bytes().unwrap() == before);
    }
}

#[test]
fn a_legacy_program_cannot_be_paired_with_a_bare_office_zip() {
    let bytes = workbook();
    for program in ["Excel.Sheet.8", "Package"] {
        let mut file = blank();
        let target = file
            .add(
                "/body",
                object(&[("src", &data(SHEET, &bytes)), ("progId", program)]),
            )
            .unwrap();
        check_package(&file, &target, "embedded.xlsx", &bytes);
    }
}
