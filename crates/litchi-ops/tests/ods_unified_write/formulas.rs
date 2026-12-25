//! Formula text that LibreOffice can read.
use super::{Must, content_xml, reopen};
use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, File, Key, Props, props};

const PREFIX: &str = r#" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2""#;

fn formula(file: &File, text: &'static str) -> File {
    file.set("/Sheet1/B1", props! {Key::wire("formula") => text})
        .must()
}

#[test]
fn a_new_formula_has_its_prefix_declared() {
    let new = litchi_ops::create(FileFormat::Ods).must();
    let saved = content_xml(&formula(&new, "[.A2]*2"));
    assert_eq!(saved.matches(PREFIX).count(), 1, "{saved}");
    // A document that has not used the prefix so far.
    let xml = content_xml(&new).replace(PREFIX, "");
    let mut writer = litchi_odf_common::core::PackageWriter::new(Default::default());
    writer
        .set_mimetype("application/vnd.oasis.opendocument.spreadsheet")
        .unwrap();
    writer.add_file("content.xml", xml.as_bytes()).unwrap();
    let old = litchi_ops::open_bytes(writer.finish_to_bytes().unwrap()).must();
    let saved = content_xml(&reopen(&formula(&old, "[.A2]*2")));
    assert_eq!(saved.matches(PREFIX).count(), 1, "{saved}");
    let value = old
        .set("/Sheet1/B1", props! {Key::wire("value") => 1})
        .must();
    assert!(!content_xml(&value).contains(PREFIX));
}

#[test]
fn a_reference_with_an_exclamation_mark_is_stored_as_open_formula() {
    let new = litchi_ops::create(FileFormat::Ods).must();
    let file = formula(&new, "Sheet1!A2+SUM('Sheet1'!A2:A3)");
    let saved = content_xml(&file);
    assert!(
        saved.contains(r#""of:=[$Sheet1.A2]+SUM([$&apos;Sheet1&apos;.A2:.A3])""#)
            || saved.contains(r#""of:=[$Sheet1.A2]+SUM([$'Sheet1'.A2:.A3])""#),
        "{saved}"
    );
    let mut item = BatchItem::new("set");
    item.path = Some("/Sheet1/B2".into());
    item.props = Some(Props::from_wire([
        ("Formula", "Sheet1!Total"),
        ("font.bold", "true"),
    ]));
    let error = file.apply(&item).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("Formula"));
    let options = Options::new().unsupported(Unsupported::Warn);
    let single = file.apply_with(&item, &options).must();
    assert_eq!(single.value().warnings[0].property_wire(), Some("Formula"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch_with([&item], &options.mode(mode)).must();
        let cell = super::json(commit.file(), "/Sheet1/B2").to_string();
        assert!(cell.contains("bold"), "{cell}");
    }
}

#[test]
fn a_formula_in_a_flat_document_declares_its_prefix() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/odf/ods/rich-text-hyperlinks.fods");
    let source = std::fs::read_to_string(path).unwrap();
    let file = litchi_ops::open_bytes(source.into_bytes()).must();
    let edited = file
        .set("/sheet[1]/B9", props! {Key::wire("formula") => "[.A1]*2"})
        .must();
    let again = edited
        .set("/sheet[1]/B8", props! {Key::wire("formula") => "[.A1]*3"})
        .must();
    let saved = String::from_utf8(again.to_bytes().must()).unwrap();
    assert!(saved.contains(r#"table:formula="of:=[.A1]*2""#));
    assert_eq!(saved.matches(PREFIX).count(), 1, "{saved}");
}
