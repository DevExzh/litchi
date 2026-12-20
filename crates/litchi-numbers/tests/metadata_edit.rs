//! Numbers document properties round trip through the independent workbook reader.
use litchi_iwa_archive::{
    Limits,
    package::{Catalog, EntryEdit},
};
use litchi_numbers::{Package, Workbook, metadata::Error};

const SOURCE: &[u8] = include_bytes!("../../../test-data/iwork/numbers/basic.numbers");
const PROPERTIES: &str = "Metadata/Properties.plist";

#[test]
fn edit_and_clear_workbook_metadata() -> Result<(), Box<dyn std::error::Error>> {
    let package = Package::from_bytes(SOURCE)?;
    let mut edit = package.edit_metadata();
    edit.set_title(Some("Budget"))?
        .set_author(Some("Lee"))?
        .set_keywords(&["Q4".into(), "Plan".into()])?
        .set_description(Some("Year end"))?;
    let commit = edit.commit()?;
    let bytes = commit.package().to_bytes()?;
    let workbook = Workbook::from_bytes(&bytes)?;
    let metadata = workbook.metadata().unwrap();
    assert_eq!(metadata.title.as_deref(), Some("Budget"));
    assert_eq!(metadata.author.as_deref(), Some("Lee"));
    assert_eq!(metadata.keywords, ["Q4", "Plan"]);
    assert_eq!(metadata.description.as_deref(), Some("Year end"));
    let before = Catalog::from_bytes(SOURCE, Limits::default())?;
    let after = Catalog::from_bytes(&bytes, Limits::default())?;
    assert_eq!(before.len(), after.len());
    for (a, b) in before.iter().zip(after.iter()) {
        assert_eq!(a.name(), b.name());
        if a.name() != PROPERTIES {
            assert_eq!(a.raw_record().local_record(), b.raw_record().local_record());
        }
    }
    let mut same = commit.package().edit_metadata();
    same.set_keywords(&metadata.keywords)?;
    assert_eq!(same.commit()?.package().to_bytes()?, bytes);
    let mut clear = commit.package().edit_metadata();
    clear
        .set_title(None)?
        .set_author(None)?
        .set_keywords(&[])?
        .set_description(None)?;
    let cleared = Workbook::from_bytes(&clear.commit()?.package().to_bytes()?)?;
    assert_eq!(cleared.metadata(), Workbook::from_bytes(SOURCE)?.metadata());
    assert_eq!(
        commit
            .package()
            .apply_metadata(&commit.patch().inverse())?
            .package()
            .to_bytes()?,
        SOURCE
    );
    Ok(())
}

#[test]
fn malformed_properties_cannot_be_replaced() -> Result<(), Box<dyn std::error::Error>> {
    let limits = Limits::default();
    let bytes = Catalog::from_bytes(SOURCE, limits)?.reassemble_to_bytes(
        &[EntryEdit::new(PROPERTIES, b"<plist><array/></plist>")],
        limits,
    )?;
    let package = Package::from_bytes(&bytes)?;
    let mut edit = package.edit_metadata();
    edit.set_author(Some("Lee"))?;
    assert!(matches!(edit.commit(), Err(Error::InvalidSource)));
    assert_eq!(package.to_bytes()?, bytes);
    Ok(())
}

#[test]
fn xml_fallbacks_and_unknown_values() -> Result<(), Box<dyn std::error::Error>> {
    let xml = br#"<?xml version="1.0" encoding="UTF-8"?>
        <plist version="1.0"><dict>
        <key>kDocumentTitleKey</key><string>Old title</string>
        <key>kSFWPAuthorPropertyKey</key><string>Old name</string>
        <key>Keywords</key><string>one; two</string>
        <key>Extra</key><array><true/><integer>12</integer></array>
        </dict></plist>"#;
    let limits = Limits::default();
    let bytes = Catalog::from_bytes(SOURCE, limits)?
        .reassemble_to_bytes(&[EntryEdit::new(PROPERTIES, xml)], limits)?;
    let package = Package::from_bytes(&bytes)?;
    let mut edit = package.edit_metadata();
    edit.set_title(None)?
        .set_author(None)?
        .set_keywords(&["one".into(), "two".into()])?;
    let saved = edit.commit()?.package().to_bytes()?;
    let catalog = Catalog::from_bytes(&saved, limits)?;
    let data = catalog
        .iter()
        .find(|entry| entry.name() == PROPERTIES)
        .unwrap()
        .data();
    let parse = |bytes: &[u8]| plist::Value::from_reader(std::io::Cursor::new(bytes));
    let mut expected = parse(xml)?.into_dictionary().unwrap();
    expected.remove("kDocumentTitleKey");
    expected.remove("kSFWPAuthorPropertyKey");
    assert_eq!(parse(data)?, plist::Value::Dictionary(expected));
    Ok(())
}

#[test]
fn scalar_budget_is_a_limit_on_the_requested_value() -> Result<(), Box<dyn std::error::Error>> {
    let package = Package::from_bytes(SOURCE)?;
    let mut edit = package.edit_metadata();
    edit.set_title(Some(&"é".repeat(10_000)))?;
    assert_eq!(format!("{edit:?}"), "Edit { staged: 1, .. }");
    let error = edit.commit().unwrap_err();
    assert!(error.to_string().contains("Numbers"));
    assert!(matches!(
        error,
        Error::Limit {
            kind: litchi_numbers::metadata::LimitKind::PropertyValueBytes,
            observed: 20_000,
            maximum: 16_384,
        }
    ));
    let mut valid = package.edit_metadata();
    valid.set_title(Some(&"é".repeat(8_192)))?;
    let commit = valid.commit()?;
    assert!(commit.diagnostics().changed());
    assert_eq!(
        format!("{:?}", commit.patch()),
        "Patch { is_noop: false, .. }"
    );
    Ok(())
}
