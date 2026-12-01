//! PPT metadata: fresh authoring through `Builder::set_metadata` and the
//! opened-package `metadata` transaction family.

use std::io::Cursor;

use litchi_cfb::OleFile;
use litchi_core::Metadata;
use litchi_ole_common::property_set::{
    Binding, CodePage, PropertySetReader, Value, document_summary,
};
use litchi_ppt::package::metadata::Error;
use litchi_ppt::{Builder, Package};

fn metadata() -> Metadata {
    Metadata {
        title: Some("Roadmap".to_owned()),
        author: Some("Ada Lovelace".to_owned()),
        company: Some("Litchi Project".to_owned()),
        created: Some("2026-10-05T09:30:00Z".parse().unwrap()),
        ..Metadata::default()
    }
}

fn fresh() -> Builder {
    let mut builder = Builder::new();
    let slide = builder.add_slide().unwrap();
    builder
        .add_textbox(slide, 0, 0, 1_000_000, 500_000, "Slide text")
        .unwrap();
    builder
}

fn root_clsid(bytes: &[u8]) -> String {
    OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default())
        .unwrap()
        .root_entry()
        .unwrap()
        .clsid
        .clone()
}

fn assert_metadata(package: &Package) {
    let read = package.metadata().unwrap();
    let expected = metadata();
    assert_eq!(read.title, expected.title);
    assert_eq!(read.author, expected.author);
    assert_eq!(read.company, expected.company);
    assert_eq!(read.created, expected.created);
}

#[test]
fn builder_metadata_reads_back() {
    let mut builder = fresh();
    builder.set_metadata(metadata()).unwrap();
    builder
        .summary_properties_mut()
        .set_user_defined("Reviewed", Value::Bool(true))
        .unwrap();
    let package = builder.build().unwrap();
    assert_metadata(&package);
    assert!(
        package
            .presentation()
            .unwrap()
            .text()
            .unwrap()
            .contains("Slide text")
    );
    let mut ole = OleFile::open(
        Cursor::new(package.to_bytes().unwrap()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let custom = ole.get_metadata().unwrap().custom_properties;
    assert_eq!(custom.get("Reviewed"), Some(&Value::Bool(true)));
}

#[test]
fn output_without_metadata_keeps_the_fixed_streams() {
    let plain = fresh().build().unwrap().to_bytes().unwrap();
    let mut cleared = fresh();
    cleared.set_metadata(metadata()).unwrap();
    cleared.set_metadata(Metadata::default()).unwrap();
    assert_eq!(cleared.build().unwrap().to_bytes().unwrap(), plain);

    let mut first = fresh();
    first.set_metadata(metadata()).unwrap();
    let mut second = fresh();
    second.set_metadata(metadata()).unwrap();
    let first = first.build().unwrap().to_bytes().unwrap();
    assert_eq!(first, second.build().unwrap().to_bytes().unwrap());
    assert_eq!(root_clsid(&first), root_clsid(&plain));
}

#[cfg(feature = "encryption")]
#[test]
fn encryption_with_metadata_is_refused() {
    let mut builder = fresh();
    builder.set_metadata(metadata()).unwrap();
    builder
        .set_password(
            "secret",
            litchi_ppt::EncryptionProfile::CryptoApiRc4 { key_bits: 128 },
        )
        .unwrap();
    builder.set_encryption_entropy(litchi_ppt::EncryptionEntropy::from_bytes([1; 16], [2; 16]));
    assert!(matches!(
        builder.build(),
        Err(litchi_ppt::Error::Authoring(
            litchi_ppt::WriteError::EncryptedMetadata
        ))
    ));
}

#[test]
fn unrepresentable_metadata_is_refused_without_change() {
    let mut builder = fresh();
    builder.set_metadata(metadata()).unwrap();
    let before = builder.summary_properties().clone();
    assert!(matches!(
        builder.set_metadata(Metadata {
            identifier: Some("urn:x".to_owned()),
            ..Metadata::default()
        }),
        Err(litchi_ppt::WriteError::Metadata(_))
    ));
    assert_eq!(builder.summary_properties(), &before);
}

#[test]
fn metadata_transaction_fills_the_fixed_blank_streams() {
    let package = fresh().build().unwrap();
    let source = package.to_bytes().unwrap();

    let commit = package.edit_metadata().unwrap().commit().unwrap();
    assert!(!commit.diagnostics().changed());
    assert_eq!(commit.package().to_bytes().unwrap(), source);

    let mut edit = package.edit_metadata().unwrap();
    assert!(edit.merge_metadata(&metadata()).unwrap());
    let (edited, patch) = edit.commit().unwrap().into_parts();
    assert_metadata(&edited);
    let bytes = edited.to_bytes().unwrap();
    assert_eq!(root_clsid(&bytes), root_clsid(&source));
    let mut ole = OleFile::open(
        Cursor::new(bytes.clone()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    assert_eq!(
        document_summary::Snapshot::from_stream(
            &ole.property_set(Binding::DocumentSummaryInformation)
                .unwrap()
        )
        .unwrap()
        .codepage(),
        Some(CodePage::WINDOWS_1252)
    );
    assert_eq!(
        edited.presentation().unwrap().text().unwrap(),
        package.presentation().unwrap().text().unwrap()
    );
    assert_eq!(
        package
            .apply_metadata(&patch)
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        bytes
    );
    assert!(matches!(
        edited.apply_metadata(&patch),
        Err(Error::PatchConflict)
    ));
    assert_eq!(
        edited
            .apply_metadata(&patch.inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        source
    );
}

#[test]
fn powerpoint_files_keep_their_other_streams() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/ole/ppt/SampleShow.ppt");
    let source = std::fs::read(path).unwrap();
    let package = Package::from_bytes(&source).unwrap();
    let mut edit = package.edit_metadata().unwrap();
    edit.merge_metadata(&Metadata {
        title: Some("Retitled".to_owned()),
        ..Metadata::default()
    })
    .unwrap();
    let edited = edit.commit().unwrap().into_package();
    assert_eq!(
        edited.metadata().unwrap().title.as_deref(),
        Some("Retitled")
    );
    assert_eq!(
        edited.metadata().unwrap().author,
        package.metadata().unwrap().author
    );
    let bytes = edited.to_bytes().unwrap();
    assert_eq!(root_clsid(&bytes), root_clsid(&source));
}

/// A presentation whose `\u{5}DocumentSummaryInformation` sector chain
/// cycles opens and keeps its slides, but its metadata fails typed, naming
/// the stream, instead of reading as empty.
#[test]
fn an_unreadable_property_set_fails_the_metadata_accessor_not_the_open() {
    let mut bytes = std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/govdocs1/ppt/123307.ppt"),
    )
    .unwrap();
    let pristine = Package::from_bytes(&bytes).unwrap();
    assert!(pristine.metadata().unwrap().title.is_some());
    assert_eq!(pristine.unreadable_property_set(), None);
    // The stream starts at sector 215; its first FAT link (in FAT sector
    // 224) is turned back to itself.
    let link = (224 + 1) * 512 + (215 % 128) * 4;
    assert_eq!(&bytes[link..link + 4], &216u32.to_le_bytes());
    bytes[link..link + 4].copy_from_slice(&215u32.to_le_bytes());
    let package = Package::from_bytes(&bytes).expect("the presentation streams are intact");
    assert_eq!(
        package.presentation().unwrap().slide_count(),
        pristine.presentation().unwrap().slide_count()
    );
    let error = package
        .metadata()
        .expect_err("the property set is unreadable");
    assert!(
        error.to_string().contains("DocumentSummaryInformation"),
        "{error}"
    );
    assert_eq!(
        package.unreadable_property_set(),
        Some("\u{5}DocumentSummaryInformation")
    );
    // The summary properties stay readable for a conversion.
    let readable = package.readable_metadata().unwrap();
    assert_eq!(readable.title, pristine.metadata().unwrap().title);
    assert_eq!(readable.company, None);
    assert!(pristine.metadata().unwrap().company.is_some());
    let write = || -> Result<(), Error> {
        let mut edit = package.edit_metadata()?;
        edit.merge_metadata(&metadata())?;
        let _ = edit.commit()?;
        Ok(())
    };
    assert!(write().is_err(), "the metadata write needs the stream");
}

/// Document properties read from a `SummaryInformation` stream whose subject
/// holds an unpaired surrogate ([MS-OLEPS] 2.21, 2.23): the read repairs it
/// with a content-changing lossy decode.
fn lossy_properties() -> litchi_ole_common::property_set::SummaryProperties {
    fn u16le(value: u16) -> [u8; 2] {
        value.to_le_bytes()
    }
    fn u32le(value: usize) -> [u8; 4] {
        u32::try_from(value).unwrap().to_le_bytes()
    }
    // CodePage (PID 1, VT_I2 1252) and Subject (PID 3, VT_LPWSTR "\u{d800}").
    let codepage = [2, 0, 0, 0, 0xe4, 0x04, 0, 0];
    let mut subject = vec![0x1f, 0, 0, 0];
    subject.extend_from_slice(&u32le(2));
    subject.extend_from_slice(&u16le(0xd800));
    subject.extend_from_slice(&u16le(0));
    let table_end = 8 + 2 * 8;
    let mut section = u32le(table_end + codepage.len() + subject.len()).to_vec();
    section.extend_from_slice(&u32le(2));
    section.extend_from_slice(&u32le(1));
    section.extend_from_slice(&u32le(table_end));
    section.extend_from_slice(&u32le(3));
    section.extend_from_slice(&u32le(table_end + codepage.len()));
    section.extend_from_slice(&codepage);
    section.extend_from_slice(&subject);
    let mut stream = vec![0xfe, 0xff, 0, 0, 0, 0, 0, 0];
    stream.extend_from_slice(&[0; 16]);
    stream.extend_from_slice(&u32le(1));
    stream.extend_from_slice(
        litchi_ole_common::property_set::SUMMARY_INFORMATION_FMTID.as_bytes(),
    );
    stream.extend_from_slice(&u32le(48));
    stream.extend_from_slice(&section);

    let mut writer = litchi_cfb::writer::OleWriter::new();
    let name = Binding::SummaryInformation.name();
    writer.create_stream(&[name.as_str()], &stream).unwrap();
    let mut file = Cursor::new(Vec::new());
    writer.write_to(&mut file).unwrap();
    let editor = litchi_ole_common::property_set::Edit::new(
        file.into_inner(),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let properties =
        litchi_ole_common::property_set::SummaryProperties::from_editor(&editor).unwrap();
    assert!(!properties.tolerance_report().preserves_content());
    properties
}

/// Properties that would not be written as read keep their typed
/// property-set refusal through the fresh writer.
#[test]
fn lossy_properties_are_refused_as_unsupported_content() {
    let mut builder = fresh();
    *builder.summary_properties_mut() = lossy_properties();
    let Err(litchi_ppt::Error::Authoring(litchi_ppt::WriteError::Properties(
        litchi_ole_common::Error::Refused(refusal),
    ))) = builder.build()
    else {
        panic!("lossy properties must be refused typed");
    };
    assert_eq!(
        refusal.kind(),
        litchi_core::edit::RefusalKind::UnsupportedContent
    );
}
