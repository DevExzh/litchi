//! The presentation reader sees the edited plist, with the show untouched.
use litchi_iwa_archive::{
    Limits,
    package::{Catalog, EntryEdit},
};
use litchi_keynote::{Package, Presentation, metadata::Error};

const SOURCE: &[u8] = include_bytes!("../../../test-data/iwork/keynote/basic.key");
const PROPERTIES: &str = "Metadata/Properties.plist";

#[test]
fn edit_and_restore_properties() -> Result<(), Box<dyn std::error::Error>> {
    let package = Package::from_bytes(SOURCE)?;
    assert_eq!(
        package.edit_metadata().commit()?.package().to_bytes()?,
        SOURCE
    );
    let mut edit = package.edit_metadata();
    edit.set_title(Some("Forecast"))?
        .set_author(Some("Ana"))?
        .set_keywords(&["Quarter".into(), "東京".into()])?
        .set_description(Some("Draft"))?;
    let commit = edit.commit()?;
    let bytes = commit.package().to_bytes()?;
    let presentation = Presentation::from_bytes(&bytes)?;
    let metadata = presentation.metadata().unwrap();
    assert_eq!(metadata.title.as_deref(), Some("Forecast"));
    assert_eq!(metadata.author.as_deref(), Some("Ana"));
    assert_eq!(metadata.keywords, ["Quarter", "東京"]);
    assert_eq!(metadata.description.as_deref(), Some("Draft"));
    let before = Catalog::from_bytes(SOURCE, Limits::default())?;
    let after = Catalog::from_bytes(&bytes, Limits::default())?;
    assert_eq!(before.len(), after.len());
    for (a, b) in before.iter().zip(after.iter()) {
        assert_eq!(a.name(), b.name());
        if a.name() != PROPERTIES {
            assert_eq!(a.raw_record().local_record(), b.raw_record().local_record());
        }
    }
    let reopened = Package::from_bytes(&bytes)?;
    assert_eq!(reopened.identity()?, package.identity()?);
    assert!(matches!(
        reopened.apply_metadata(commit.patch()),
        Err(Error::PatchConflict)
    ));
    assert_eq!(
        reopened
            .apply_metadata(&commit.patch().inverse())?
            .package()
            .to_bytes()?,
        SOURCE
    );
    Ok(())
}

#[test]
fn refuse_invalid_sidecars_without_overwriting_them() -> Result<(), Box<dyn std::error::Error>> {
    let limits = Limits::default();
    let catalog = Catalog::from_bytes(SOURCE, limits)?;
    for name in [PROPERTIES, "Metadata/BuildVersionHistory.plist"] {
        let bytes = catalog.reassemble_to_bytes(&[EntryEdit::new(name, b"bplist00")], limits)?;
        let package = Package::from_bytes(&bytes)?;
        let mut edit = package.edit_metadata();
        edit.set_author(Some("Ana"))?;
        assert!(matches!(edit.commit(), Err(Error::InvalidSource)));
        assert_eq!(package.to_bytes()?, bytes);
    }
    Ok(())
}

#[test]
fn missing_properties_are_created_only_on_change() -> Result<(), Box<dyn std::error::Error>> {
    let limits = Limits::default();
    let bytes = Catalog::from_bytes(SOURCE, limits)?.reassemble_with_deletions_to_bytes(
        &[],
        &[PROPERTIES],
        limits,
    )?;
    let package = Package::from_bytes(&bytes)?;
    let mut edit = package.edit_metadata();
    edit.set_author(None)?;
    assert_eq!(edit.commit()?.package().to_bytes()?, bytes);
    let mut edit = package.edit_metadata();
    edit.set_author(Some("Lee"))?;
    let candidate = edit.commit()?.package().to_bytes()?;
    let reopened = Presentation::from_bytes(&candidate)?;
    assert_eq!(reopened.metadata().unwrap().author.as_deref(), Some("Lee"));
    let mut oversized = package.edit_metadata();
    oversized.set_description(Some(
        &"x".repeat(litchi_keynote::MAX_DOCUMENT_PROPERTIES_BYTES),
    ))?;
    assert!(matches!(oversized.commit(), Err(Error::Limit { .. })));
    Ok(())
}

#[test]
fn show_title_takes_precedence_over_properties() -> Result<(), Box<dyn std::error::Error>> {
    use litchi_iwa_core::{Archive, RawMessage, SnappyStream};
    use litchi_iwa_protos::Message as _;
    use litchi_iwa_protos::tswp;
    use litchi_keynote::metadata::Refusal;

    let limits = Limits::default();
    let catalog = Catalog::from_bytes(SOURCE, limits)?;
    let document = catalog
        .iter()
        .find(|e| e.name() == "Index/Document.iwa")
        .unwrap();
    let stream = SnappyStream::decompress(document.data(), Default::default())?;
    let mut archive = Archive::parse(&stream.into_bytes(), Default::default())?;
    // An optional text storage on the show object supplies its title.
    let show = archive
        .objects
        .iter_mut()
        .find(|o| o.messages.iter().any(|m| m.type_ == 2))
        .unwrap();
    let storage = tswp::StorageArchive {
        text: vec!["Show".into()],
        ..Default::default()
    };
    show.push_message(
        RawMessage {
            type_: 2_001,
            data: storage.encode_to_vec(),
        },
        Default::default(),
    )?;
    let data = SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?;
    let properties =
        br#"<plist version="1.0"><dict><key>Title</key><string>Fallback</string></dict></plist>"#;
    let bytes = catalog.reassemble_to_bytes(
        &[
            EntryEdit::new(document.name(), &data),
            EntryEdit::new(PROPERTIES, properties),
        ],
        limits,
    )?;
    let package = Package::from_bytes(&bytes)?;
    assert_eq!(package.metadata()?.unwrap().title.as_deref(), Some("Show"));
    for title in [None, Some("Other")] {
        let mut edit = package.edit_metadata();
        edit.set_title(title)?;
        assert!(matches!(
            edit.commit(),
            Err(Error::Refused(Refusal::ShowTitle))
        ));
    }
    let mut same = package.edit_metadata();
    same.set_title(Some("Show"))?;
    assert_eq!(same.commit()?.package().to_bytes()?, bytes);
    Ok(())
}
