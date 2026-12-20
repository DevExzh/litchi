//! A separately identified copy keeps its content, version and history.
use litchi_iwa_archive::{Limits, package::Catalog};
use litchi_pages::Package;

const SOURCE: &[u8] = include_bytes!("../../../test-data/iwork/pages/basic.pages");

#[test]
fn separate_copy_changes_only_the_document_uuid() -> Result<(), Box<dyn std::error::Error>> {
    let package = Package::from_bytes(SOURCE)?;
    let mut edit = package.edit_metadata();
    edit.regenerate_document_identifier();
    let commit = edit.commit()?;
    let saved = commit.package().to_bytes()?;
    let copy = Package::from_bytes(&saved)?;
    let id = copy.metadata().identifier.unwrap();
    assert_ne!(package.metadata().identifier, Some(id.clone()));
    let before = Catalog::from_bytes(SOURCE, Limits::default())?;
    let after = Catalog::from_bytes(&saved, Limits::default())?;
    assert_eq!(before.len(), after.len());
    for (a, b) in before.iter().zip(after.iter()) {
        assert_eq!(a.name(), b.name());
        match a.name() {
            "Metadata/Properties.plist" => {
                let parse = |data: &[u8]| plist::Value::from_reader(std::io::Cursor::new(data));
                let mut expected = parse(a.data())?;
                for key in ["documentUUID", "stableDocumentUUID", "shareUUID"] {
                    expected
                        .as_dictionary_mut()
                        .unwrap()
                        .insert(key.into(), id.clone().into());
                }
                assert_eq!(parse(b.data())?, expected);
            },
            "Metadata/DocumentIdentifier" => assert_eq!(b.data(), id.as_bytes()),
            _ => assert_eq!(a.raw_record().local_record(), b.raw_record().local_record()),
        }
    }
    assert_eq!(
        copy.apply_metadata(&commit.patch().inverse())?
            .package()
            .to_bytes()?,
        SOURCE
    );
    Ok(())
}

const PROPERTIES: &str = "Metadata/Properties.plist";

#[test]
fn pages_uses_the_directory_name_and_preserves_untouched_headers()
-> Result<(), Box<dyn std::error::Error>> {
    let offset = |name: &str, central: bool| {
        let mut matches = SOURCE
            .windows(name.len())
            .enumerate()
            .filter(|(_, bytes)| *bytes == name.as_bytes());
        if central {
            matches.next_back()
        } else {
            matches.next()
        }
        .unwrap()
        .0
    };
    let mut identifier_flag = SOURCE.to_vec();
    // The central filename follows the 46-byte header. Bit 11 is UTF-8.
    identifier_flag[offset("Metadata/DocumentIdentifier", true) - 46 + 9] ^= 8;
    let mut local_name = SOURCE.to_vec();
    local_name[offset(PROPERTIES, false)] = b'm';
    let mut properties_flag = SOURCE.to_vec();
    properties_flag[offset(PROPERTIES, false) - 30 + 7] ^= 8;
    for (bytes, editable) in [
        (identifier_flag, true),
        (local_name, true),
        (properties_flag, false),
    ] {
        let package = Package::from_bytes(&bytes)?;
        assert_eq!(
            package.edit_metadata().commit()?.package().to_bytes()?,
            bytes
        );
        let mut equal = package.edit_metadata();
        equal.set_title(None)?.set_author(None)?;
        let noop = equal.commit()?;
        assert!(noop.patch().is_noop());
        assert_eq!(noop.package().to_bytes()?, bytes);
        let mut edit = package.edit_metadata();
        edit.set_title(Some("Review"))?.set_author(Some("Ana"))?;
        if editable {
            let commit = edit.commit()?;
            let reopened = Package::from_bytes(&commit.package().to_bytes()?)?;
            assert_eq!(reopened.metadata().title.as_deref(), Some("Review"));
            assert_eq!(reopened.metadata().author.as_deref(), Some("Ana"));
            assert_eq!(
                reopened
                    .apply_metadata(&commit.patch().inverse())?
                    .package()
                    .to_bytes()?,
                bytes
            );
        } else {
            assert!(matches!(
                edit.commit(),
                Err(litchi_pages::metadata::Error::Verification)
            ));
        }
    }
    Ok(())
}

#[test]
fn changed_transaction_writes_all_staged_text_keys() -> Result<(), Box<dyn std::error::Error>> {
    let xml = br#"<plist version="1.0"><dict>
        <key>Title</key><integer>7</integer><key>kDocumentTitleKey</key><string>Old</string>
        <key>Author</key><array/><key>Keywords</key><string>A; B</string>
    </dict></plist>"#;
    let limits = Limits::default();
    let bytes = Catalog::from_bytes(SOURCE, limits)?.reassemble_to_bytes(
        &[litchi_iwa_archive::package::EntryEdit::new(PROPERTIES, xml)],
        limits,
    )?;
    let package = Package::from_bytes(&bytes)?;
    assert_eq!(package.metadata().author, None);
    let mut edit = package.edit_metadata();
    edit.set_title(Some("7"))?
        .set_author(None)?
        .set_keywords(&["A".into(), "B".into()])?
        .set_description(Some("New"))?;
    let output = edit.commit()?.package().to_bytes()?;
    let catalog = Catalog::from_bytes(&output, limits)?;
    let data = catalog
        .iter()
        .find(|entry| entry.name() == PROPERTIES)
        .unwrap()
        .data();
    let properties = plist::Value::from_reader(std::io::Cursor::new(data))?
        .into_dictionary()
        .unwrap();
    assert!(!properties.contains_key("Author"));
    assert!(!properties.contains_key("kDocumentTitleKey"));
    assert_eq!(properties["Title"].as_string(), Some("7"));
    assert_eq!(properties["Keywords"].as_string(), Some("A; B"));
    Ok(())
}
