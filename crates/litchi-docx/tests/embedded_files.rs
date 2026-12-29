//! Native and wrapped Office files through the Word object APIs.

use litchi_core::Position;
use litchi_docx::builder::OleObject;
use litchi_docx::document::{
    ElementPath, ElementStep, EmbeddedObjectChange, NewEmbeddedObject, ObjectContent,
};
use litchi_docx::{Builder, Package};
use litchi_ooxml_common::embedded::{Kind, Target};
use litchi_opc::constants::content_type as ct;

const ENCRYPTED: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/excel/excel-encrypted.xlsx");
const XLS: &[u8] = include_bytes!("../../../test-data/ole/xls/SimpleWithColours.xls");
const EXCEL: &str = "Excel.Sheet.12";
fn assert_package(package: &Package, expected: &[u8]) -> Vec<u8> {
    let file = Package::from_bytes(&package.to_bytes().unwrap()).unwrap();
    let objects = file.document().unwrap().paragraphs().unwrap()[0]
        .embedded_objects()
        .unwrap();
    assert_eq!(objects[0].prog_id(), Some("Package"));
    let entries = file.embedded().unwrap();
    assert_eq!(entries.len(), 1);
    assert_eq!(entries[0].kind(), Kind::Object);
    let Target::Internal(part) = entries[0].target() else {
        panic!("expected an embedded file")
    };
    assert!(part.part().as_str().ends_with(".bin"));
    assert_eq!(part.content_type(), ct::OFC_OLE_OBJECT);
    let mut ole = litchi_cfb::OleFile::open_slice(part.bytes(), Default::default()).unwrap();
    let stream = ole.open_stream(&["\u{1}Ole10Native"]).unwrap();
    let name = b"embedded.xlsx\0";
    assert!(stream[6..].starts_with(name));
    let start = 18 + 3 * name.len();
    assert_eq!(&stream[start..start + expected.len()], expected);
    part.bytes().to_vec()
}
fn build(bytes: &[u8]) -> Package {
    let mut b = Builder::new().unwrap();
    b.document()
        .unwrap()
        .add_ole_object(OleObject::new(EXCEL, bytes.to_vec()).unwrap())
        .unwrap();
    b.build().unwrap()
}
#[test]
fn builder_wraps_compound_workbooks_once() {
    let wrapped = assert_package(&build(ENCRYPTED), ENCRYPTED);
    assert_eq!(assert_package(&build(&wrapped), ENCRYPTED), wrapped);
    assert_package(&build(XLS), XLS);
}
#[test]
fn public_edits_use_the_effective_type_and_the_staged_payload() {
    let mut draft = Builder::new().unwrap();
    draft.document().unwrap().add_paragraph_with_text("Test");
    let doc = draft.build().unwrap();
    let first = Position::new(0);
    let paragraph = ElementPath::new([ElementStep::Paragraph(first)]);
    let mut edit = doc.edit().unwrap();
    let content = ObjectContent::package(ENCRYPTED.to_vec(), ct::SML_SHEET, "xlsx");
    edit.insert_embedded_object_at(
        None,
        &paragraph,
        None,
        &NewEmbeddedObject::new(EXCEL, content.clone()),
    )
    .unwrap();
    let same = EmbeddedObjectChange::new().with_content(content);
    assert!(
        !edit
            .set_embedded_object_at(None, &paragraph, first, &same)
            .unwrap()
    );
    let saved = edit.commit().unwrap().into_package();
    assert_package(&saved, ENCRYPTED);
    let mut edit = saved.edit().unwrap();
    let change = EmbeddedObjectChange::new()
        .with_content(ObjectContent::compound_file(
            XLS.to_vec(),
            ct::OFC_OLE_OBJECT,
            "bin",
        ))
        .with_prog_id(EXCEL);
    assert!(
        edit.set_embedded_object_at(None, &paragraph, first, &change)
            .unwrap()
    );
    assert!(
        !edit
            .set_embedded_object_at(None, &paragraph, first, &change)
            .unwrap()
    );
    assert_package(&edit.commit().unwrap().into_package(), XLS);
}

#[test]
fn changing_only_the_program_cannot_leave_bare_compound_data() {
    let mut b = Builder::new().unwrap();
    b.document()
        .unwrap()
        .add_ole_object(OleObject::new("Excel.Sheet.8", XLS.to_vec()).unwrap())
        .unwrap();
    let doc = b.build().unwrap();
    let first = Position::new(0);
    let path = ElementPath::new([ElementStep::Paragraph(first)]);
    let mut edit = doc.edit().unwrap();
    let change = EmbeddedObjectChange::new().with_prog_id(EXCEL);
    assert!(
        edit.set_embedded_object_at(None, &path, first, &change)
            .unwrap()
    );
    assert_package(&edit.commit().unwrap().into_package(), XLS);
}

#[test]
fn a_native_stream_name_alone_does_not_identify_a_package() {
    let mut storage = litchi_cfb::OleWriter::new();
    storage
        .create_stream(&["\u{1}Ole10Native"], b"another program")
        .unwrap();
    let mut out = std::io::Cursor::new(Vec::new());
    storage.write_to(&mut out).unwrap();
    let bytes = out.into_inner();
    assert_package(&build(&bytes), &bytes);
}

#[test]
fn generic_package_builds_a_native_stream_for_bare_compound_files() {
    let object = OleObject::new("Package", XLS.to_vec()).unwrap();
    let mut ole = litchi_cfb::OleFile::open_slice(object.payload(), Default::default()).unwrap();
    let stream = ole.open_stream(&["\u{1}Ole10Native"]).unwrap();
    assert!(stream[6..].starts_with(b"embedded.bin\0"));
    let start = 18 + 3 * b"embedded.bin\0".len();
    assert_eq!(&stream[start..start + XLS.len()], XLS);
}

#[test]
fn replacing_a_packaged_file_uses_the_supplied_extension() {
    let saved = build(ENCRYPTED);
    let mut edit = saved.edit().unwrap();
    let first = Position::new(0);
    let path = ElementPath::new([ElementStep::Paragraph(first)]);
    let change = EmbeddedObjectChange::new().with_content(ObjectContent::compound_file(
        XLS.to_vec(),
        "application/vnd.ms-excel",
        "xls",
    ));
    assert!(
        edit.set_embedded_object_at(None, &path, first, &change)
            .unwrap()
    );
    let file = edit.commit().unwrap().into_package();
    let entries = file.embedded().unwrap();
    let Target::Internal(part) = entries[0].target() else {
        panic!("expected an internal part")
    };
    let mut ole = litchi_cfb::OleFile::open_slice(part.bytes(), Default::default()).unwrap();
    let stream = ole.open_stream(&["\u{1}Ole10Native"]).unwrap();
    assert!(stream[6..].starts_with(b"embedded.xls\0"));
}

#[test]
fn a_zip_workbook_cannot_be_stored_as_a_legacy_object() {
    let zip =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-date1904-breaks.xlsx");
    for program in ["Excel.Sheet.8", "Package"] {
        let object = OleObject::new(program, zip.to_vec()).unwrap();
        assert_eq!(object.prog_id(), "Package");
        let mut ole =
            litchi_cfb::OleFile::open_slice(object.payload(), Default::default()).unwrap();
        let stream = ole.open_stream(&["\u{1}Ole10Native"]).unwrap();
        assert!(stream.windows(zip.len()).any(|b| b == zip));
    }
}
