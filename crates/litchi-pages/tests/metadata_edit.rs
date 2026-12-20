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
