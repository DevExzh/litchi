//! DOC metadata: fresh authoring through `Builder::set_metadata` and the
//! opened-package `metadata` transaction family.

use std::io::Cursor;

use litchi_cfb::OleFile;
use litchi_core::Metadata;
use litchi_doc::package::metadata::Error;
use litchi_doc::writer::{EncryptionProfile, WriteError};
use litchi_doc::{Builder, OpenOptions, Package, Password};
use litchi_ole_common::property_set::{
    Binding, CodePage, PropertySetReader, Value, document_summary, summary_information,
};

fn time(text: &str) -> chrono::DateTime<chrono::Utc> {
    text.parse().unwrap()
}

fn metadata() -> Metadata {
    Metadata {
        title: Some("Quarterly report".to_owned()),
        author: Some("Ada Lovelace".to_owned()),
        subject: Some("Revenue".to_owned()),
        keywords: vec!["q3".to_owned(), "revenue".to_owned()],
        description: Some("Draft for review".to_owned()),
        company: Some("Litchi Project".to_owned()),
        created: Some(time("2026-10-05T09:30:00Z").into()),
        modified: Some(time("2026-10-05T10:45:00Z").into()),
        ..Metadata::default()
    }
}

fn fresh() -> Builder {
    let mut builder = Builder::new();
    builder.add_paragraph("Body text").unwrap();
    builder
}

fn stream_names(bytes: &[u8]) -> Vec<String> {
    OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default())
        .unwrap()
        .list_streams()
        .into_iter()
        .map(|path| path.join("/"))
        .collect()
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
    assert_eq!(read.subject, expected.subject);
    assert_eq!(read.keywords, expected.keywords);
    assert_eq!(read.description, expected.description);
    assert_eq!(read.company, expected.company);
    assert_eq!(read.created, expected.created);
    assert_eq!(read.modified, expected.modified);
    assert_eq!(package.document().text().unwrap(), "Body text\r");
}

#[test]
fn builder_metadata_reads_back_through_every_reader() {
    let mut builder = fresh();
    builder.set_metadata(metadata()).unwrap();
    builder
        .summary_properties_mut()
        .set_user_defined("Pages reviewed", Value::I4(12))
        .unwrap();
    let package = builder.build().unwrap();
    assert_metadata(&package);
    let bytes = package.to_bytes().unwrap();

    let mut ole = OleFile::open(
        Cursor::new(bytes.clone()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let summary = summary_information::Snapshot::from_stream(
        &ole.property_set(Binding::SummaryInformation).unwrap(),
    )
    .unwrap();
    assert_eq!(summary.title(), Some("Quarterly report"));
    assert_eq!(summary.codepage(), Some(CodePage::WINDOWS_1252));
    let document_summary = ole
        .property_set(Binding::DocumentSummaryInformation)
        .unwrap();
    assert_eq!(
        document_summary::Snapshot::from_stream(&document_summary)
            .unwrap()
            .company(),
        Some("Litchi Project")
    );
    let custom = ole.get_metadata().unwrap().custom_properties;
    assert_eq!(custom.get("Pages reviewed"), Some(&Value::I4(12)));

    // The builder route keeps Word's root class identifier.
    let plain = fresh().build().unwrap().to_bytes().unwrap();
    assert_eq!(root_clsid(&bytes), root_clsid(&plain));
    assert_ne!(
        root_clsid(&plain),
        root_clsid(&{
            let mut writer = litchi_cfb::OleWriter::new();
            writer.create_stream(&["x"], b"x").unwrap();
            let mut output = Cursor::new(Vec::new());
            writer.write_to(&mut output).unwrap();
            output.into_inner()
        })
    );
}

#[test]
fn output_without_metadata_names_only_the_producer_and_is_deterministic() {
    let plain = fresh().build().unwrap().to_bytes().unwrap();
    // Without metadata the property streams name only the producer.
    let mut ole = OleFile::open(
        Cursor::new(plain.clone()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let properties = ole.get_metadata().unwrap();
    assert_eq!(
        properties.creating_application.as_deref(),
        Some(litchi_core::producer::NAME)
    );
    assert_eq!(properties.title, None);

    let mut cleared = fresh();
    cleared.set_metadata(metadata()).unwrap();
    cleared.set_metadata(Metadata::default()).unwrap();
    assert_eq!(cleared.build().unwrap().to_bytes().unwrap(), plain);

    let mut first = fresh();
    first.set_metadata(metadata()).unwrap();
    let mut second = fresh();
    second.set_metadata(metadata()).unwrap();
    assert_eq!(
        first.build().unwrap().to_bytes().unwrap(),
        second.build().unwrap().to_bytes().unwrap()
    );
}

#[test]
fn unrepresentable_metadata_is_refused_without_change() {
    let mut builder = fresh();
    builder.set_metadata(metadata()).unwrap();
    let before = builder.summary_properties().clone();
    let error = builder
        .set_metadata(Metadata {
            title: Some("other".to_owned()),
            identifier: Some("urn:x".to_owned()),
            ..Metadata::default()
        })
        .unwrap_err();
    assert!(matches!(error, WriteError::Metadata(_)));
    assert_eq!(builder.summary_properties(), &before);
}

#[test]
fn cryptoapi_encryption_with_metadata_is_refused() {
    let mut builder = fresh();
    builder.set_metadata(metadata()).unwrap();
    builder
        .set_password("secret", EncryptionProfile::CryptoApiRc4 { key_bits: 128 })
        .unwrap();
    assert!(matches!(
        builder.build(),
        Err(WriteError::EncryptedMetadata)
    ));

    // Without metadata the same profile builds as before.
    let mut plain = fresh();
    plain
        .set_password("secret", EncryptionProfile::CryptoApiRc4 { key_bits: 128 })
        .unwrap();
    assert!(plain.build().is_ok());

    // XOR obfuscation has no encrypted form for the property streams; they
    // are written in plaintext and read back after decryption.
    let mut xor = fresh();
    xor.set_metadata(metadata()).unwrap();
    xor.set_password("secret", EncryptionProfile::WordXorObfuscation)
        .unwrap();
    let bytes = xor.build().unwrap().to_bytes().unwrap();
    let reopened = Package::from_bytes_with_options(
        &bytes,
        OpenOptions::default().password(Password::new("secret".to_owned())),
    )
    .unwrap();
    assert_eq!(
        reopened.metadata().unwrap().title.as_deref(),
        Some("Quarterly report")
    );

    // Construction is O(1); the encrypted source is refused when the
    // deferred property snapshot is first requested.
    let mut edit = reopened
        .edit_metadata()
        .expect("metadata edit construction is deferred");
    assert!(matches!(edit.properties(), Err(Error::Encrypted)));
}

#[test]
fn metadata_transaction_creates_missing_streams_and_keeps_the_clsid() {
    let package = fresh().build().unwrap();
    let source = package.to_bytes().unwrap();
    assert!(package.metadata().unwrap().title.is_none());

    // An exact no-op commits the same package.
    let commit = package.edit_metadata().unwrap().commit().unwrap();
    assert!(!commit.diagnostics().changed());
    assert!(commit.patch().is_noop());
    assert_eq!(commit.package().to_bytes().unwrap(), source);

    let mut edit = package.edit_metadata().unwrap();
    assert!(edit.merge_metadata(&metadata()).unwrap());
    edit.properties_mut()
        .expect("metadata properties")
        .set("Department", "Research")
        .unwrap();
    let commit = edit.commit().unwrap();
    assert!(commit.diagnostics().changed());
    let (edited, patch) = commit.into_parts();
    assert_metadata(&edited);
    let bytes = edited.to_bytes().unwrap();
    assert_eq!(root_clsid(&bytes), root_clsid(&source));

    let mut ole = OleFile::open(
        Cursor::new(bytes.clone()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let document_summary = document_summary::Snapshot::from_stream(
        &ole.property_set(Binding::DocumentSummaryInformation)
            .unwrap(),
    )
    .unwrap();
    assert_eq!(document_summary.codepage(), Some(CodePage::WINDOWS_1252));

    // Replay, conflict and revert.
    assert_eq!(
        package
            .apply_metadata(&patch)
            .unwrap()
            .package()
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
            .package()
            .to_bytes()
            .unwrap(),
        source
    );

    // A second edit removes a property and leaves the others.
    let mut edit = edited.edit_metadata().unwrap();
    assert!(
        edit.properties_mut()
            .expect("metadata properties")
            .remove("title")
            .unwrap()
    );
    let removed = edit.commit().unwrap().into_package();
    assert!(removed.metadata().unwrap().title.is_none());
    assert_eq!(
        removed.metadata().unwrap().author.as_deref(),
        Some("Ada Lovelace")
    );
}

#[test]
fn refused_metadata_edits_leave_the_edit_unchanged() {
    let package = fresh().build().unwrap();
    let mut edit = package.edit_metadata().unwrap();
    edit.merge_metadata(&Metadata {
        title: Some("kept".to_owned()),
        ..Metadata::default()
    })
    .unwrap();
    let staged = edit.properties().expect("metadata properties").clone();
    for refused in [
        Metadata {
            hyperlink_base: Some("https://example.invalid/".to_owned()),
            ..Metadata::default()
        },
        Metadata {
            revision: Some("seven".to_owned()),
            ..Metadata::default()
        },
    ] {
        assert!(matches!(
            edit.merge_metadata(&refused),
            Err(Error::Metadata(_))
        ));
        assert_eq!(edit.properties().expect("metadata properties"), &staged);
    }
    assert!(
        edit.properties_mut()
            .expect("metadata properties")
            .set("_PID_LINKBASE", "x")
            .is_err()
    );
}

#[test]
fn word_documents_keep_their_other_streams() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/ole/doc/FancyFoot.doc");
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
    assert_eq!(
        edited.document().text().unwrap(),
        package.document().text().unwrap()
    );
    let bytes = edited.to_bytes().unwrap();
    assert_eq!(stream_names(&bytes).len(), stream_names(&source).len());
    assert_eq!(root_clsid(&bytes), root_clsid(&source));
}

/// A document whose `\u{5}DocumentSummaryInformation` sector chain cycles
/// opens and keeps its body, but its metadata fails typed, naming the
/// stream, instead of reading as empty.
#[test]
fn an_unreadable_property_set_fails_the_metadata_accessor_not_the_open() {
    let mut bytes = std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/ole/doc/Lists.doc"),
    )
    .unwrap();
    let pristine = Package::from_bytes(&bytes).unwrap();
    // The stream starts at sector 40 and needs eight sectors; its first FAT
    // link (in the only FAT sector) is turned back to itself.
    let fat_sector = u32::from_le_bytes(bytes[0x4C..0x50].try_into().unwrap()) as usize;
    let link = (fat_sector + 1) * 512 + 40 * 4;
    bytes[link..link + 4].copy_from_slice(&40u32.to_le_bytes());
    let package = Package::from_bytes(&bytes).expect("the body is intact");
    assert_eq!(
        package.document().text().unwrap(),
        pristine.document().text().unwrap()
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
    assert_eq!(pristine.unreadable_property_set(), None);
    // The summary properties stay readable for a conversion.
    let source = pristine.metadata().unwrap();
    assert_eq!(pristine.readable_metadata(), source);
    assert!(source.author.is_some());
    assert_eq!(package.readable_metadata().author, source.author);
    assert_eq!(package.readable_metadata().company, None);
}

/// Macintosh Word 6.0.1 stores the `SummaryInformation` FMTID byte-swapped
/// and packs its values at offsets that are not multiples of 4. The
/// properties are read, the FMTID repair is recorded in the document
/// report, and a save keeps the source bytes.
#[test]
fn macintosh_word6_summary_information_is_read_and_recorded() {
    use litchi_ole_common::leniency::{Defect, StreamDefect};

    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/doc/532241.doc");
    let bytes = std::fs::read(path).unwrap();
    let package = Package::from_bytes(&bytes).unwrap();
    let metadata = package.metadata().unwrap();
    assert_eq!(metadata.title.as_deref(), Some("HST AO Addendum"));
    assert_eq!(metadata.author.as_deref(), Some("Code S"));
    assert_eq!(metadata.last_modified_by.as_deref(), Some("Code S"));
    // The values come from the property set itself, not from the Word 6
    // associated strings.
    let mut ole = OleFile::open(
        Cursor::new(bytes.as_slice()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let stream = ole.property_set(Binding::SummaryInformation).unwrap();
    let section = stream
        .section(litchi_ole_common::property_set::SUMMARY_INFORMATION_FMTID)
        .unwrap();
    assert_eq!(
        section.property(2),
        Some(&Value::Lpstr("HST AO Addendum".to_owned()))
    );
    assert_eq!(
        section.property(4),
        Some(&Value::Lpstr("Code S".to_owned()))
    );

    let repairs: Vec<Defect> = package
        .document()
        .tolerance_report()
        .defects()
        .iter()
        .filter_map(|tolerated| match tolerated.defect {
            litchi_doc::Defect::PropertySet(defect) => Some(defect),
            _ => None,
        })
        .collect();
    assert_eq!(
        repairs,
        [Defect::Stream(StreamDefect::ByteSwappedFormatIdentifier)]
    );

    assert_eq!(package.to_bytes().unwrap(), bytes);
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
    stream.extend_from_slice(litchi_ole_common::property_set::SUMMARY_INFORMATION_FMTID.as_bytes());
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
    let Err(WriteError::Properties(litchi_ole_common::Error::Refused(refusal))) = builder.build()
    else {
        panic!("lossy properties must be refused typed");
    };
    assert_eq!(
        refusal.kind(),
        litchi_core::edit::RefusalKind::UnsupportedContent
    );
}
