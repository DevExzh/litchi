//! Embedded files in PowerPoint graphic frames.
#![cfg(feature = "pptx")]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, OpenOptions, Props, SourceMode,
    create,
};

const OBJECT: &str = "/slide[1]/ole[1]";
const TEXT: &str = "data:text/plain;base64,aGVsbG8=";
const XLSX: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const PREVIEW: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../test-data/officecli/examples/ppt/ole/thumb-xlsx.png"
);

fn value(file: &File, key: &str) -> String {
    file.get(OBJECT)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .value()
        .to_string()
}

fn slide() -> File {
    create(FileFormat::Pptx)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
}

fn add(file: &File, src: &str) -> File {
    file.add(
        "/slide[1]",
        NewNode::wire("embed")
            .prop(Key::wire("path"), src)
            .prop(Key::wire("name"), "Costs & revenue")
            .prop(Key::wire("preview"), PREVIEW)
            .prop(Key::wire("width"), "3cm")
            .prop(Key::wire("height"), "2cm")
            .prop(Key::wire("x"), "1cm")
            .prop(Key::wire("y"), "2cm"),
    )
    .unwrap_or_else(|e| panic!("{e} {:?}", std::error::Error::source(&e)))
    .file
}

fn workbook() -> (String, Vec<u8>) {
    use base64::Engine as _;
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-date1904-breaks.xlsx")
            .to_vec();
    let data = base64::engine::general_purpose::STANDARD.encode(&bytes);
    (format!("data:{XLSX};base64,{data}"), bytes)
}

fn item(props: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(OBJECT.into());
    item.props = Some(Props::from_wire(props.iter().copied()));
    item
}

#[test]
fn package_bytes_and_frame_survive_reopening_and_equal_assignments() {
    let (uri, bytes) = workbook();
    let deck = add(&slide(), &uri).to_bytes().unwrap();
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = litchi_ops::open_bytes_with(deck.clone(), &OpenOptions::new().source_mode(mode))
            .unwrap();
        assert_eq!(file.query("ole[progId=Excel.Sheet.12]").unwrap().count(), 1);
        assert_eq!(value(&file, "objectType"), "ole");
        assert_eq!(value(&file, "fileSize"), bytes.len().to_string());
        assert_eq!(value(&file, "contentType"), XLSX);
        assert_eq!(value(&file, "name"), "Costs & revenue");
        let rel = value(&file, "relId");
        let package = litchi_pptx::Package::from_bytes(&deck).unwrap();
        let presentation = package.presentation().unwrap();
        let slide = presentation.slide(0).unwrap().unwrap();
        assert_eq!(slide.embedded_part(&rel).unwrap().blob(), bytes);
        let mut assignments = [
            ("src", uri.as_str()),
            ("progId", "Excel.Sheet.12"),
            ("preview", PREVIEW),
            ("x", "1cm"),
            ("height", "2cm"),
        ];
        for _ in 0..2 {
            let same = file
                .set(OBJECT, Props::from_wire(assignments.iter().copied()))
                .unwrap();
            assert!(same.to_bytes().unwrap() == deck);
            assignments.reverse();
        }
        let replaced = file
            .set(
                OBJECT,
                Props::from_wire([("src", TEXT), ("name", "Readme")]),
            )
            .unwrap();
        assert_eq!(value(&replaced, "progId"), "Package");
        assert_eq!(value(&replaced, "name"), "Readme");
        let saved = replaced.to_bytes().unwrap();
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(saved)).unwrap();
        assert!(
            archive
                .by_name("ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx")
                .is_err()
        );
        let removed = replaced.remove(OBJECT).unwrap();
        let saved = removed.to_bytes().unwrap();
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(saved)).unwrap();
        for i in 0..archive.len() {
            let part = archive.by_index(i).unwrap();
            let name = part.name().unwrap();
            assert!(
                !name.starts_with("ppt/embeddings/") && !name.starts_with("ppt/media/"),
                "{name}"
            );
        }
    }
}

#[test]
fn staged_changes_use_the_current_embedding_and_undo_exactly() {
    let file = add(&slide(), TEXT);
    let before = file.to_bytes().unwrap();
    let change = item(&[
        ("src", "data:text/plain;base64,Ynll"),
        ("progid", "Example.File"),
        ("x", "5cm"),
    ]);
    let back = item(&[
        ("progId", "Package"),
        ("path", TEXT),
        ("x", "1cm"),
        ("preview", PREVIEW),
    ]);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let one = file.batch([&change], mode).unwrap();
        assert_eq!(value(one.file(), "progId"), "Example.File");
        assert!(
            one.patch()
                .inverse()
                .apply(one.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == before
        );
        let both = file.batch([&change, &back], mode).unwrap();
        assert_eq!(value(both.file(), "progId"), "Package");
        assert_eq!(value(both.file(), "x"), value(&file, "x"));
        assert!(
            both.patch()
                .inverse()
                .apply(both.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == before
        );
    }
}

#[test]
fn warnings_retain_the_callers_key_and_apply_the_other_property() {
    let file = add(&slide(), TEXT);
    let warn = Options::new().unsupported(Unsupported::Warn);
    let linked = edit_slide(&file, |xml| *xml = xml.replace("<p:embed/>", "<p:link/>"));
    for (target, key, raw) in [
        (&file, "EmbedExt", "object"),
        (&file, "oleKind", "object"),
        (&file, "FileSize", "object"),
        (&file, "ContentType", "object"),
        (&file, "ObjectType", "object"),
        (&file, "RelId", "object"),
        (&file, "Path", "https://example.invalid/a.docx"),
        (&file, "Preview", "https://example.invalid/a.jpg"),
        (&linked, "Path", TEXT),
        (&linked, "ProgId", "Example.File"),
        (&linked, "Preview", PREVIEW),
    ] {
        let command = item(&[(key, raw), ("name", "Renamed")]);
        let commit = target.apply_with(&command, &warn).unwrap();
        assert_eq!(commit.value().warnings[0].property_wire(), Some(key));
        assert_eq!(value(commit.file(), "name"), "Renamed");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = target.batch_with([&command], &warn.mode(mode)).unwrap();
            let ItemResult::Applied(applied) = &result.value()[0] else {
                panic!("expected a rename")
            };
            assert_eq!(applied.warnings[0].property_wire(), Some(key));
            assert_eq!(value(result.file(), "name"), "Renamed");
        }
    }
    let invalid = item(&[("PROGID", "!"), ("name", "Renamed")]);
    let err = file.apply_with(&invalid, &warn).unwrap_err();
    assert_eq!(err.code(), Code::InvalidValue);
    assert_eq!(err.property_wire(), Some("PROGID"));
    assert!(
        file.set(OBJECT, Props::from_wire([("src", TEXT), ("Path", TEXT)]))
            .is_err()
    );
}

#[test]
fn a_powerpoint_choice_and_fallback_are_replaced_together() {
    let bytes = include_bytes!("../../../test-data/libreoffice-core/sd/qa/unit/data/pptx/ole.pptx");
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    assert_eq!(value(&file, "progId"), "Word.Document.12");
    let new = file
        .set(OBJECT, Props::from_wire([("src", TEXT)]))
        .unwrap_or_else(|e| panic!("{e} {:?}", std::error::Error::source(&e)));
    let reopened = litchi_ops::open_bytes(new.to_bytes().unwrap()).unwrap();
    assert_eq!(value(&reopened, "progId"), "Package");
    assert!(reopened.get("/slide[1]/shape[1]").is_ok());
}

fn edit_slide(file: &File, rewrite: impl FnOnce(&mut String)) -> File {
    let mut package =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = package
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    let mut xml = String::from_utf8(part.blob().to_vec()).unwrap();
    rewrite(&mut xml);
    part.set_blob(xml.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    litchi_ops::open_bytes(bytes).unwrap()
}

#[test]
fn replacing_a_file_without_a_picture_supplies_one() {
    let file = edit_slide(&add(&slide(), TEXT), |xml| {
        let start = xml.find("<p:pic>").unwrap();
        let end = xml.find("</p:pic>").unwrap() + "</p:pic>".len();
        xml.replace_range(start..end, "");
    });
    let (uri, _) = workbook();
    let changed = file
        .set(OBJECT, Props::from_wire([("src", uri.as_str())]))
        .unwrap();
    let reopened = litchi_ops::open_bytes(changed.to_bytes().unwrap()).unwrap();
    assert_eq!(value(&reopened, "progId"), "Excel.Sheet.12");
    edit_slide(&reopened, |xml| assert!(xml.contains("<p:pic ")));
}

#[test]
fn shared_parts_survive_replacement_and_removal() {
    let file = edit_slide(&add(&slide(), TEXT), |xml| {
        let start = xml.find("<p:graphicFrame ").unwrap();
        let end = xml.find("</p:graphicFrame>").unwrap() + "</p:graphicFrame>".len();
        let mut twin = xml[start..end].to_owned();
        let pos = twin.find("id=\"").unwrap() + 4;
        let len = twin[pos..].find('"').unwrap();
        twin.replace_range(pos..pos + len, "42");
        let pos = twin.rfind("cNvPr id=\"").unwrap() + "cNvPr id=\"".len();
        let len = twin[pos..].find('"').unwrap();
        twin.replace_range(pos..pos + len, "43");
        xml.insert_str(end, &twin);
    });
    let (uri, _) = workbook();
    let changed = file
        .set(OBJECT, Props::from_wire([("src", uri.as_str())]))
        .unwrap();
    let restored = changed
        .remove(OBJECT)
        .unwrap_or_else(|e| panic!("{e} {:?}", std::error::Error::source(&e)));
    assert_eq!(value(&restored, "progId"), "Package");
    assert_eq!(value(&restored, "fileSize"), value(&file, "fileSize"));
}

#[test]
fn an_explicit_program_survives_the_source_in_both_key_orders() {
    let file = add(&slide(), TEXT)
        .set(OBJECT, Props::from_wire([("progId", "Example.File")]))
        .unwrap();
    let (uri, _) = workbook();
    let mut changes = [("progId", "Example.File"), ("path", uri.as_str())];
    for _ in 0..2 {
        let changed = file.set(OBJECT, Props::from_wire(changes)).unwrap();
        assert_eq!(value(&changed, "progId"), "Example.File");
        assert_eq!(value(&changed, "contentType"), XLSX);
        changes.reverse();
    }
}

#[test]
fn relationship_edits_preserve_vendor_attributes_with_the_same_local_name() {
    let file = edit_slide(&add(&slide(), TEXT), |xml| {
        *xml = xml
            .replace(
                "<p:oleObj ",
                r#"<p:oleObj xmlns:vnd="urn:vendor" vnd:id="keep-id" "#,
            )
            .replace("<a:blip ", r#"<a:blip vnd:embed="keep-embed" "#);
    });
    let (uri, bytes) = workbook();
    let changed = file
        .set(OBJECT, Props::from_wire([("src", uri.as_str())]))
        .unwrap();
    let reopened = litchi_ops::open_bytes(changed.to_bytes().unwrap()).unwrap();
    assert_eq!(value(&reopened, "fileSize"), bytes.len().to_string());
    assert_eq!(value(&reopened, "contentType"), XLSX);
    edit_slide(&reopened, |xml| {
        assert!(xml.contains(r#"vnd:id="keep-id""#));
        assert!(xml.contains(r#"vnd:embed="keep-embed""#));
    });
}

const XLS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../test-data/ole/xls/SimpleWithColours.xls"
);

fn embedding<'a>(
    package: &'a litchi_pptx::Package,
    slide: usize,
    id: &str,
) -> &'a dyn litchi_opc::Part {
    package
        .presentation()
        .unwrap()
        .slide(slide)
        .unwrap()
        .unwrap()
        .embedded_part(id)
        .unwrap()
}

#[test]
fn office_files_keep_their_native_types_and_bytes_on_add_and_set() {
    for (path, id, mime) in [
        (
            "ole/xls/SimpleWithColours.xls",
            "Excel.Sheet.8",
            "application/vnd.ms-excel",
        ),
        (
            "ole/doc/documentProperties.doc",
            "Word.Document.8",
            "application/msword",
        ),
        (
            "ole/ppt/empty.ppt",
            "PowerPoint.Show.8",
            "application/vnd.ms-powerpoint",
        ),
        (
            "microsoft-office/excel/excel-recorded-macro.xlsm",
            "Excel.SheetMacroEnabled.12",
            "application/vnd.ms-excel.sheet.macroEnabled.12",
        ),
        (
            "ooxml/xlsb/date.xlsb",
            "Excel.SheetBinaryMacroEnabled.12",
            "application/vnd.ms-excel.sheet.binary.macroEnabled.12",
        ),
        (
            "microsoft-office/word/word-recorded-macro.dotm",
            "Word.DocumentMacroEnabled.12",
            "application/vnd.ms-word.template.macroEnabled.12",
        ),
        (
            "microsoft-office/powerpoint/powerpoint-passive-macro.pptm",
            "PowerPoint.ShowMacroEnabled.12",
            "application/vnd.ms-powerpoint.presentation.macroEnabled.12",
        ),
    ] {
        let src = format!("{}/../../test-data/{path}", env!("CARGO_MANIFEST_DIR"));
        let payload = std::fs::read(&src).unwrap();
        let extension = path.rsplit_once('.').unwrap().1;
        let props = || Props::from_wire([("src", src.as_str())]);
        for file in [
            add(&slide(), &src),
            add(&slide(), TEXT).set(OBJECT, props()).unwrap(),
        ] {
            assert_eq!(value(&file, "progId"), id, "{path}");
            assert_eq!(value(&file, "contentType"), mime);
            let bytes = file.to_bytes().unwrap();
            let package = litchi_pptx::Package::from_bytes(&bytes).unwrap();
            let part = embedding(&package, 0, &value(&file, "relId"));
            assert_eq!(
                part.partname().as_str().rsplit_once('.').unwrap().1,
                extension
            );
            assert!(part.blob() == payload);
            assert!(file.set(OBJECT, props()).unwrap().to_bytes().unwrap() == bytes);
        }
    }
}

fn assert_embedding(
    file: &File,
    bytes: &[u8],
    extension: &str,
    id: &str,
    mime: &str,
    relation: &str,
) {
    let rid = value(file, "relId");
    let package = litchi_pptx::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let slide = package.presentation().unwrap().slide(0).unwrap().unwrap();
    let rel = slide.part().part().rels().get(&rid).unwrap();
    assert_eq!(rel.reltype(), relation, "{extension} {id}");
    let part = embedding(&package, 0, &rid);
    assert_eq!(
        part.partname().as_str().rsplit_once('.').unwrap().1,
        extension
    );
    assert_eq!(part.content_type(), mime);
    assert!(part.blob() == bytes);
    assert_eq!(value(file, "progId"), id);
    assert_eq!(value(file, "contentType"), mime);
    assert_eq!(value(file, "fileSize"), bytes.len().to_string());
}

#[test]
fn a_compound_attachment_keeps_its_name_when_the_part_extension_changes() {
    let bytes = include_bytes!("../../../test-data/microsoft-office/excel/excel-encrypted.xlsx");
    let dir = tempfile::tempdir().unwrap();
    for (name, key, hint) in [
        ("protected.xls", "embedExt", "xlsx"),
        ("protected.zip", "oleKind", "package"),
    ] {
        let path = dir.path().join(name);
        std::fs::write(&path, bytes).unwrap();
        let file = slide()
            .add(
                "/slide[1]",
                NewNode::wire("ole")
                    .prop(Key::wire("src"), path.to_str().unwrap())
                    .prop(Key::wire(key), hint),
            )
            .unwrap()
            .file;
        assert_eq!(value(&file, "name"), name);
        if key == "embedExt" {
            assert_embedding(
                &file,
                bytes,
                "xlsx",
                "Excel.Sheet.12",
                XLSX,
                litchi_opc::constants::relationship_type::OLE_OBJECT,
            );
        }
    }
}

#[test]
fn a_protected_office_file_uses_an_object_relationship_on_add_and_set() {
    use litchi_opc::constants::relationship_type::OLE_OBJECT;
    for (path, id, mime) in [
        ("excel/excel-encrypted.xlsx", "Excel.Sheet.12", XLSX),
        (
            "word/word-encrypted.docx",
            "Word.Document.12",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ),
        (
            "powerpoint/powerpoint-encrypted.pptx",
            "PowerPoint.Show.12",
            "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        ),
        (
            "excel/excel-encrypted.xlsb",
            "Excel.SheetBinaryMacroEnabled.12",
            "application/vnd.ms-excel.sheet.binary.macroEnabled.12",
        ),
    ] {
        let src = format!(
            "{}/../../test-data/microsoft-office/{path}",
            env!("CARGO_MANIFEST_DIR")
        );
        let bytes = std::fs::read(&src).unwrap();
        let ext = path.rsplit_once('.').unwrap().1;
        let replace = |file: &File| {
            file.set(OBJECT, Props::from_wire([("src", src.as_str())]))
                .unwrap()
        };
        for file in [add(&slide(), &src), replace(&add(&slide(), &workbook().0))] {
            assert_embedding(&file, &bytes, ext, id, mime, OLE_OBJECT);
            assert!(replace(&file).to_bytes().unwrap() == file.to_bytes().unwrap());
        }
    }
}

#[test]
fn a_data_uri_keeps_its_part_metadata_but_the_container_decides_the_relationship() {
    use base64::Engine as _;
    use litchi_opc::constants::relationship_type::{OLE_OBJECT, PACKAGE};
    let xls = std::fs::read(XLS).unwrap();
    let doc = include_bytes!("../../../test-data/ole/doc/documentProperties.doc");
    let (_, xlsx) = workbook();
    for (bytes, ext, mime, id, kind, rel) in [
        (
            xls.as_slice(),
            "xls",
            "application/vnd.ms-excel",
            "Excel.Sheet.8",
            "package",
            OLE_OBJECT,
        ),
        (
            doc.as_slice(),
            "doc",
            "application/msword",
            "Word.Document.8",
            "package",
            OLE_OBJECT,
        ),
        (
            xlsx.as_slice(),
            "xlsx",
            XLSX,
            "Excel.Sheet.12",
            "object",
            PACKAGE,
        ),
        (
            xlsx.as_slice(),
            "xls",
            "application/vnd.ms-excel",
            "Excel.Sheet.8",
            "object",
            PACKAGE,
        ),
    ] {
        let uri = format!(
            "data:application/octet-stream;base64,{}",
            base64::engine::general_purpose::STANDARD.encode(bytes)
        );
        let file = slide()
            .add(
                "/slide[1]",
                NewNode::wire("ole")
                    .prop(Key::wire("oleKind"), kind)
                    .prop(Key::wire("contentType"), mime)
                    .prop(Key::wire("embedExt"), ext)
                    .prop(Key::wire("src"), uri.as_str()),
            )
            .unwrap()
            .file;
        assert_embedding(&file, bytes, ext, id, mime, rel);
    }
}

#[test]
fn a_zip_workbook_keeps_its_bytes_even_with_a_binary_extension() {
    use litchi_opc::constants::relationship_type::PACKAGE;
    let folder = tempfile::tempdir().unwrap();
    let (_, bytes) = workbook();
    for ext in ["xlsx", "xls", "docx"] {
        let path = folder.path().join(format!("data.{ext}"));
        std::fs::write(&path, &bytes).unwrap();
        let src = path.to_str().unwrap();
        let changed = add(&slide(), XLS)
            .set(OBJECT, Props::from_wire([("src", src)]))
            .unwrap();
        for file in [add(&slide(), src), changed] {
            assert_embedding(&file, &bytes, "xlsx", "Excel.Sheet.12", XLSX, PACKAGE);
        }
    }
}

#[test]
fn copying_a_slide_gives_its_native_workbook_an_independent_part() {
    let file = add(&slide(), XLS)
        .add("/", NewNode::copy_from("/slide[1]"))
        .unwrap()
        .file;
    let package = litchi_pptx::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let copy = "/slide[2]/ole[1]";
    let rid = file
        .get(copy)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == "relId")
        .unwrap()
        .value()
        .to_string();
    let first = embedding(&package, 0, &value(&file, "relId"));
    let second = embedding(&package, 1, &rid);
    assert_ne!(first.partname(), second.partname());
    assert!(first.blob() == second.blob());
    assert!(second.blob() == std::fs::read(XLS).unwrap());
    let changed = file.set(copy, Props::from_wire([("src", TEXT)])).unwrap();
    let reopened = litchi_ops::open_bytes(changed.to_bytes().unwrap()).unwrap();
    assert_eq!(value(&reopened, "progId"), "Excel.Sheet.8");
    assert_eq!(reopened.query("ole[progId=Package]").unwrap().count(), 1);
}

#[test]
fn exhausted_ids_refuse_only_the_change_that_needs_a_new_preview() {
    let file = edit_slide(&add(&slide(), TEXT), |xml| {
        let start = xml.find("<p:pic>").unwrap();
        let end = xml.find("</p:pic>").unwrap() + "</p:pic>".len();
        xml.replace_range(start..end, "");
        *xml = xml.replacen(r#"<p:cNvPr id="1""#, r#"<p:cNvPr id="4294967295""#, 1);
    });
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (key, data) in [
        ("PrEview", PREVIEW),
        ("PaTh", "data:text/plain;base64,YQ=="),
    ] {
        let mut props = [("progId", "Example.File"), (key, data)];
        for _ in 0..2 {
            let command = item(&props);
            let error = file.apply(&command).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty, "{error}");
            assert!(error.message().contains("drawing ID"));
            assert_eq!(error.property_wire(), Some(key));
            let one = file.apply_with(&command, &warn).unwrap();
            assert_eq!(one.value().warnings.len(), 1);
            assert_eq!(one.value().warnings[0].property_wire(), Some(key));
            assert_eq!(value(one.file(), "progId"), "Example.File");
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = file.batch_with([&command], &warn.mode(mode)).unwrap();
                let ItemResult::Applied(item) = &batch.value()[0] else {
                    panic!("the program change must apply")
                };
                assert_eq!(item.warnings.len(), 1);
                assert_eq!(item.warnings[0].property_wire(), Some(key));
                assert!(batch.file().to_bytes().unwrap() == one.file().to_bytes().unwrap());
            }
            props.reverse();
        }
    }
}

#[test]
fn restored_previews_do_not_reuse_an_existing_drawing_id() {
    let file = edit_slide(&add(&add(&slide(), TEXT), TEXT), |xml| {
        let start = xml.find("<p:pic>").unwrap();
        let end = xml.find("</p:pic>").unwrap() + "</p:pic>".len();
        xml.replace_range(start..end, "");
        let start = xml.find("<p:pic>").unwrap();
        let pos = start + xml[start..].find("cNvPr id=\"").unwrap() + "cNvPr id=\"".len();
        let len = xml[pos..].find('"').unwrap();
        xml.replace_range(pos..pos + len, "0");
    });
    let next = file
        .set(
            OBJECT,
            Props::from_wire([("src", "data:text/plain;base64,YQ==")]),
        )
        .unwrap();
    let other = next.remove(OBJECT).unwrap();
    assert_eq!(value(&other, "progId"), "Package");
}

#[test]
fn only_the_relationship_owning_object_supplies_the_program() {
    let file = edit_slide(&add(&slide(), TEXT), |xml| {
        *xml = xml.replacen(
            "<p:oleObj ",
            r#"<v:oleObj xmlns:v="urn:vendor" progId="Vendor.Info"/><p:oleObj "#,
            1,
        );
    });
    assert_eq!(value(&file, "progId"), "Package");
}

#[test]
fn moving_and_replacing_an_office_frame_in_one_step_preserves_both_branches() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../test-data/libreoffice-core/sd/qa/unit/data/pptx/ole.pptx")
            .to_vec(),
    )
    .unwrap();
    let before = file.to_bytes().unwrap();
    let mut changes = [
        ("src", TEXT),
        ("x", "3cm"),
        ("height", "2cm"),
        ("name", "R & D"),
        ("alt", "Notes"),
    ];
    for _ in 0..2 {
        let command = item(&changes);
        for unsupported in [Unsupported::Refuse, Unsupported::Warn] {
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = file
                    .batch_with(
                        [&command],
                        &Options::new().unsupported(unsupported).mode(mode),
                    )
                    .unwrap();
                let ItemResult::Applied(applied) = &result.value()[0] else {
                    panic!("the entire edit must apply")
                };
                assert!(applied.warnings.is_empty());
                let changed = result.file();
                assert_eq!(value(changed, "progId"), "Package");
                assert_eq!(value(changed, "name"), "R & D");
                assert_eq!(value(changed, "alt"), "Notes");
                edit_slide(changed, |xml| {
                    assert_eq!(xml.matches("progId=\"Package\"").count(), 2);
                    assert_eq!(xml.matches("imgH=\"903258\"").count(), 2);
                    assert_eq!(xml.matches("x=\"1080000\"").count(), 2);
                    assert_eq!(xml.matches("cy=\"720000\"").count(), 2);
                    assert!(xml.contains("mc:AlternateContent"));
                });
                assert!(
                    result
                        .patch()
                        .inverse()
                        .apply(changed)
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == before
                );
            }
        }
        changes.reverse();
    }
}

#[test]
fn a_plain_preview_tracks_the_frame_even_when_only_the_preview_was_stale() {
    let file = edit_slide(&add(&slide(), TEXT), |xml| {
        let (frame, pic) = xml.split_once("<p:pic>").unwrap();
        *xml = format!(
            "{frame}<p:pic>{}",
            pic.replace("x=\"360000\"", "x=\"12345\"")
        );
    });
    let changed = file
        .set(OBJECT, Props::from_wire([("x", "1cm"), ("height", "5cm")]))
        .unwrap();
    edit_slide(&changed, |xml| {
        assert_eq!(xml.matches(" x=\"360000\"").count(), 2);
        assert_eq!(xml.matches(" cy=\"1800000\"").count(), 2);
        assert!(xml.contains("imgH=\"720000\""));
    });
}

#[test]
fn a_missing_transform_names_the_axis_and_still_allows_other_edits() {
    let file = edit_slide(&add(&slide(), TEXT), |xml| {
        let start = xml.find("<p:xfrm>").unwrap();
        let end = xml.find("</p:xfrm>").unwrap() + "</p:xfrm>".len();
        xml.replace_range(start..end, "");
    });
    let command = item(&[("WiDth", "1cm"), ("name", "Label"), ("path", XLS)]);
    let warn = Options::new().unsupported(Unsupported::Warn);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch_with([&command], &warn.mode(mode)).unwrap();
        let ItemResult::Applied(applied) = &result.value()[0] else {
            panic!("the file and name must apply")
        };
        assert_eq!(applied.warnings.len(), 1);
        assert_eq!(applied.warnings[0].property_wire(), Some("WiDth"));
        assert_eq!(value(result.file(), "progId"), "Excel.Sheet.8");
        assert_eq!(value(result.file(), "name"), "Label");
    }
}

#[test]
fn a_damaged_preview_refuses_only_the_missing_coordinate() {
    let file = edit_slide(&add(&slide(), TEXT), |xml| {
        let (frame, picture) = xml.split_once("<p:pic>").unwrap();
        *xml = format!("{frame}<p:pic>{}", picture.replace(" cx=\"1080000\"", ""));
    });
    let command = item(&[("X", "2cm"), ("Width", "6cm"), ("name", "Renamed")]);
    let result = file
        .apply_with(&command, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    assert_eq!(result.value().warnings.len(), 1);
    assert_eq!(result.value().warnings[0].property_wire(), Some("Width"));
    assert_eq!(value(result.file(), "x"), "2cm");
    assert_eq!(value(result.file(), "name"), "Renamed");
}

#[test]
fn replacing_the_same_file_repairs_a_forced_package_relationship() {
    use litchi_opc::constants::relationship_type::{OLE_OBJECT, PACKAGE};
    let doc = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ole/doc/documentProperties.doc"
    );
    for (src, ext, id, mime) in [
        (XLS, "xls", "Excel.Sheet.8", "application/vnd.ms-excel"),
        (doc, "doc", "Word.Document.8", "application/msword"),
    ] {
        let file = add(&slide(), src);
        let rid = value(&file, "relId");
        let mut package =
            litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default())
                .unwrap();
        let part = package
            .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
            .unwrap();
        let previous = part.rels_mut().remove(&rid).unwrap();
        part.rels_mut()
            .add_relationship(PACKAGE.into(), previous.target_ref().into(), rid, false);
        let mut bytes = Vec::new();
        package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
        let broken = litchi_ops::open_bytes(bytes).unwrap();
        let repaired = broken
            .set(OBJECT, Props::from_wire([("src", src)]))
            .unwrap();
        assert_embedding(
            &repaired,
            &std::fs::read(src).unwrap(),
            ext,
            id,
            mime,
            OLE_OBJECT,
        );
    }
}

const ZIP: &[u8] =
    include_bytes!("../../../test-data/zip/python-zip64/zip32-signed-store-deflate.zip");

fn archive_uri(mime: &str, bytes: &[u8]) -> String {
    use base64::Engine as _;
    let encoded = base64::engine::general_purpose::STANDARD.encode(bytes);
    format!("data:{mime};base64,{encoded}")
}

fn check_wrapped(file: &File, name: &str, bytes: &[u8]) {
    let package = litchi_pptx::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let part = embedding(&package, 0, &value(file, "relId"));
    assert!(
        part.partname()
            .as_str()
            .starts_with("/ppt/embeddings/oleObject"),
        "{name}"
    );
    assert_embedding(
        file,
        part.blob(),
        "bin",
        "Package",
        "application/vnd.openxmlformats-officedocument.oleObject",
        litchi_opc::constants::relationship_type::OLE_OBJECT,
    );
    let mut compound = litchi_cfb::OleFile::open_slice(part.blob(), Default::default()).unwrap();
    let stream = compound.open_stream(&["\u{1}Ole10Native"]).unwrap();
    assert!(stream[6..].starts_with(format!("{name}\0").as_bytes()));
    let size = 6 + 3 * (name.len() + 1) + 8;
    assert_eq!(&stream[size..size + 4], &(bytes.len() as u32).to_le_bytes());
    assert_eq!(&stream[size + 4..size + 4 + bytes.len()], bytes);
}

fn check_archive(name: &str, mime: &str, bytes: &[u8]) {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join(name);
    std::fs::write(&path, bytes).unwrap();
    let uri = archive_uri(mime, bytes);
    for (src, stored) in [
        (path.to_str().unwrap(), name),
        (uri.as_str(), "embedded.bin"),
    ] {
        let replace = |f: &File| f.set(OBJECT, Props::from_wire([("src", src)])).unwrap();
        for file in [add(&slide(), src), replace(&add(&slide(), &workbook().0))] {
            check_wrapped(&file, stored, bytes);
            assert!(replace(&file).to_bytes().unwrap() == file.to_bytes().unwrap());
        }
    }
}

#[test]
fn ordinary_zips_keep_their_names_and_bytes_on_add_and_set() {
    for name in ["files.zip", "archive", "archive.txt", "archive.xlsx"] {
        check_archive(name, "application/zip", ZIP);
    }
    for (name, typ, fixture) in [
        ("s.odt", "text", "unified-ops/acceptance-fixtures/parts.odt"),
        ("s.ods", "spreadsheet", "odf/corpus/calc-formulas.ods"),
        (
            "s.odp",
            "presentation",
            "unified-ops/acceptance-fixtures/parts.odp",
        ),
    ] {
        let path = format!("{}/../../test-data/{fixture}", env!("CARGO_MANIFEST_DIR"));
        check_archive(
            name,
            &format!("application/vnd.oasis.opendocument.{typ}"),
            &std::fs::read(path).unwrap(),
        );
    }
}

#[test]
fn a_truncated_zip_is_an_opaque_attachment() {
    check_archive("broken.zip", "application/zip", &ZIP[..12]);
    let src = archive_uri(XLSX, &ZIP[..12]);
    let err = add(&slide(), TEXT)
        .set(OBJECT, Props::from_wire([("src", src.as_str())]))
        .expect_err("a damaged Office file must still be refused");
    assert_eq!(err.code(), Code::InvalidValue);
}

#[test]
fn only_an_explicit_package_hint_stores_an_ordinary_zip_directly() {
    let src = archive_uri("application/zip", ZIP);
    let insert = |kind| {
        slide()
            .add(
                "/slide[1]",
                NewNode::wire("ole")
                    .prop(Key::wire("src"), src.as_str())
                    .prop(Key::wire("oleKind"), kind)
                    .prop(Key::wire("embedExt"), "zip")
                    .prop(Key::wire("contentType"), "application/zip"),
            )
            .unwrap()
            .file
    };
    check_wrapped(&insert("object"), "embedded.zip", ZIP);
    assert_embedding(
        &insert("package"),
        ZIP,
        "zip",
        "Package",
        "application/zip",
        litchi_opc::constants::relationship_type::PACKAGE,
    );
}

#[test]
fn office_packages_are_recognized_under_an_unrelated_name() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("book.zip");
    let (_, bytes) = workbook();
    std::fs::write(&path, &bytes).unwrap();
    let uri = archive_uri("application/zip", &bytes);
    let unnamed = slide()
        .add(
            "/slide[1]",
            NewNode::wire("ole").prop(Key::wire("src"), path.to_str().unwrap()),
        )
        .unwrap()
        .file;
    assert_eq!(value(&unnamed, "name"), "book.zip");
    for src in [path.to_str().unwrap(), uri.as_str()] {
        let changed = add(&slide(), TEXT)
            .set(OBJECT, Props::from_wire([("src", src)]))
            .unwrap();
        for file in [add(&slide(), src), changed] {
            assert_eq!(value(&file, "name"), "Costs & revenue");
            assert_embedding(
                &file,
                &bytes,
                "xlsx",
                "Excel.Sheet.12",
                XLSX,
                litchi_opc::constants::relationship_type::PACKAGE,
            );
        }
    }
}

#[test]
fn an_unrelated_office_content_type_does_not_make_a_zip_an_office_file() {
    let mut package =
        litchi_opc::OpcPackage::from_bytes(&workbook().1, Default::default()).unwrap();
    let id = package
        .rels()
        .part_with_reltype(litchi_opc::constants::relationship_type::OFFICE_DOCUMENT)
        .unwrap()
        .r_id()
        .to_owned();
    // The ZIP still contains a worksheet and a workbook with their original
    // content types, but the workbook is not the main document.
    package.rels_mut().remove(&id).unwrap();
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    check_archive("collection.zip", "application/zip", &bytes);
}
