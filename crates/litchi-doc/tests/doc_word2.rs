//! Word for Windows 2.0 documents read through the Word 97 document model:
//! they open from their flat files, read like any DOC, refuse every edit by
//! name and publish their original bytes.

use std::path::{Path, PathBuf};

use litchi_doc::word6::Version;
use litchi_doc::{Error, OpenOptions, Package, SourceLimitKind, is_flat_word_file};

fn fixture_path(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/doc")
        .join(name)
}

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(fixture_path(name)).unwrap()
}

/// The repairs that are neither Word 6.0/95 nor Word 2.0 translation
/// findings.
fn word97_repairs(package: &Package) -> Vec<litchi_doc::ToleratedDefect> {
    package
        .document()
        .tolerance_report()
        .defects()
        .iter()
        .copied()
        .filter(|defect| {
            !matches!(
                defect.defect,
                litchi_doc::Defect::Word6(_) | litchi_doc::Defect::Word2(_)
            )
        })
        .collect()
}

#[test]
fn a_word2_specification_reads_with_single_paragraph_marks() {
    let bytes = fixture("883207.doc");
    assert!(is_flat_word_file(&bytes));
    let package = Package::from_bytes(&bytes).unwrap();
    assert!(package.is_flat_file());
    let document = package.document();
    assert_eq!(document.word_version(), Some(Version::Word2));
    assert_eq!(Version::Word2.name(), "Word for Windows 2.0");
    let paragraphs = document.paragraphs().unwrap();
    let texts: Vec<String> = paragraphs
        .iter()
        .take(5)
        .map(|paragraph| paragraph.text().unwrap().to_owned())
        .collect();
    // Each Word 2.0 paragraph ends in a carriage return and a line feed;
    // the line feed is not part of the next paragraph.
    assert_eq!(
        texts,
        [
            "",
            "",
            "ELECTRICAL SPECIFICATION",
            "SECTION 16850",
            "LIGHTING"
        ]
    );
    let text = document.text().unwrap();
    assert!(text.contains("A complete lighting system shall be provided"));
    assert!(!text.contains("\r\n"));
    // The footer holds the section number and a page field.
    let footers = document.headers_footers().unwrap();
    assert!(
        footers
            .iter()
            .any(|footer| footer.text().contains("16850-")),
        "{footers:?}"
    );
    // The author is in the associated strings, the only metadata the file
    // has.
    let metadata = package.metadata().unwrap();
    assert_eq!(
        metadata.author.as_deref(),
        Some("Walter A. McAlorum , P.E.")
    );
    assert_eq!(metadata.last_modified_by.as_deref(), Some("jcouto"));
    assert_eq!(metadata.title, None);
    assert_eq!(
        document
            .associated_strings()
            .unwrap()
            .get(litchi_doc::AssociatedStringSlot::Author),
        "Walter A. McAlorum , P.E."
    );
    // The image the reader builds adds no container findings, and the
    // translation needs no Word 97 repair.
    assert!(
        word97_repairs(&package).is_empty(),
        "{:?}",
        word97_repairs(&package)
    );
}

#[test]
fn a_word2_task_load_index_with_tables_and_pictures() {
    let package = Package::open(fixture_path("530491.doc")).unwrap();
    let document = package.document();
    assert_eq!(document.word_version(), Some(Version::Word2));
    let text = document.text().unwrap();
    assert!(
        text.contains("NASA TASK LOAD INDEX (TLX)"),
        "{}",
        &text[..200]
    );
    let tables = document.tables().unwrap();
    assert!(!tables.is_empty());
    assert!(!tables[0].rows().unwrap().is_empty());
    // The Windows metafiles are carried into the Data stream.
    assert!(document.data_stream().is_some());
    assert!(
        !document
            .word6_omissions()
            .contains(&litchi_doc::word6::Omission::Picture)
    );
    assert!(word97_repairs(&package).is_empty());
}

#[test]
fn every_publish_route_writes_the_original_flat_bytes() {
    for name in ["883207.doc", "530491.doc"] {
        let bytes = fixture(name);
        let package = Package::from_bytes(&bytes).unwrap();
        assert_eq!(package.to_bytes().unwrap(), bytes, "{name}");
        assert_eq!(package.source_len(), bytes.len() as u64, "{name}");
        let mut written = Vec::new();
        package.write_to(&mut written).unwrap();
        assert_eq!(written, bytes, "{name}");
        let directory =
            std::env::temp_dir().join(format!("litchi-doc-word2-{}-{name}", std::process::id()));
        std::fs::create_dir_all(&directory).unwrap();
        let path = directory.join("saved.doc");
        package.save(&path).unwrap();
        assert_eq!(std::fs::read(&path).unwrap(), bytes, "{name}");
        package
            .save_with_durability(&path, litchi_core::Durability::Full)
            .unwrap();
        assert_eq!(std::fs::read(&path).unwrap(), bytes, "{name}");
        std::fs::remove_dir_all(&directory).unwrap();
        // The source version is the published bytes' identity, and stays.
        assert_eq!(
            package.source_version().unwrap(),
            package.source_version().unwrap()
        );
        // The shared source is the reader's image, not the file.
        assert_ne!(package.shared_source().file_size(), bytes.len() as u64);
        // Reopening the published bytes reads the same document.
        let reopened = Package::from_bytes(&package.to_bytes().unwrap()).unwrap();
        assert_eq!(
            reopened.document().text().unwrap(),
            package.document().text().unwrap()
        );
    }
}

#[test]
fn every_editor_refuses_a_read_only_word2_package() {
    let package = Package::from_bytes(&fixture("883207.doc")).unwrap();
    let read_only = |error: &dyn std::fmt::Display| {
        let message = error.to_string();
        assert!(
            message.contains("Word for Windows 2.0 documents are read-only"),
            "{message}"
        );
    };
    read_only(&package.edit().unwrap_err());
    read_only(&package.edit_metadata().unwrap_err());
    read_only(&package.edit_property_sets().unwrap_err());
    read_only(&package.edit_tracked_revisions().unwrap_err());
    read_only(&package.edit_embedded_objects().unwrap_err());
    read_only(&package.edit_captions().unwrap_err());
    assert!(matches!(
        package.edit(),
        Err(litchi_doc::package::edit::Error::Package(Error::ReadOnly(
            litchi_doc::LegacyVersion::Word6(Version::Word2)
        )))
    ));
}

#[test]
fn a_truncated_word2_file_is_refused_typed() {
    let bytes = fixture("530491.doc");
    // Every prefix that keeps the recognised header either opens or fails
    // with a typed error; none panics.
    for len in (32..bytes.len()).step_by(997).chain([0x145, 0x146, 0x147]) {
        match Package::from_bytes(&bytes[..len]) {
            Ok(_)
            | Err(
                Error::Corrupted(_)
                | Error::InvalidFormat(_)
                | Error::Limit { .. }
                | Error::UnsupportedVersion { .. },
            ) => {},
            Err(other) => panic!("{len}: {other:?}"),
        }
    }
    assert!(matches!(
        Package::from_bytes(&bytes[..0x100]),
        Err(Error::Corrupted(_))
    ));
}

#[test]
fn a_word2_file_beyond_the_aggregate_limit_is_refused_typed() {
    let bytes = fixture("530491.doc");
    let mut opened = false;
    // From too small for the image to large enough for the document, every
    // limit either opens it or refuses it with the aggregate limit.
    for limit in (16..=1024).step_by(16).map(|kib| kib * 1024) {
        let options = OpenOptions::default().source_limits(
            litchi_doc::SourceLimits::builder()
                .max_aggregate_bytes(limit)
                .unwrap()
                .build()
                .unwrap(),
        );
        match Package::from_bytes_with_options(&bytes, options) {
            Ok(_) => opened = true,
            Err(Error::Limit {
                kind: SourceLimitKind::AggregateBytes,
                ..
            }) => assert!(!opened, "a larger limit refused after a smaller opened"),
            Err(other) => panic!("{limit}: {other:?}"),
        }
    }
    assert!(opened);
}

#[test]
fn an_encrypted_word2_file_needs_a_password_and_is_not_decrypted() {
    let mut bytes = fixture("883207.doc");
    bytes[0x0B] |= 0x01;
    assert!(matches!(
        Package::from_bytes(&bytes),
        Err(Error::PasswordRequired)
    ));
    let options = OpenOptions::default().password(litchi_doc::Password::new("x".to_owned()));
    assert!(matches!(
        Package::from_bytes_with_options(&bytes, options),
        Err(Error::UnsupportedEncryption(_))
    ));
}

#[test]
fn every_word2_fixture_reads_its_paragraphs_tables_sections_and_stories() {
    for name in ["883207.doc", "530491.doc", "065707.doc"] {
        let package = Package::from_bytes(&fixture(name)).unwrap();
        let document = package.document();
        let paragraphs = document.paragraphs().unwrap();
        assert!(!paragraphs.is_empty(), "{name}");
        for paragraph in &paragraphs {
            paragraph.text().unwrap();
            for run in paragraph.runs().unwrap() {
                run.text().unwrap();
            }
        }
        for table in document.tables().unwrap() {
            for row in table.rows().unwrap() {
                for cell in row.cells().unwrap() {
                    cell.text().unwrap();
                }
            }
        }
        assert!(!document.sections().is_empty(), "{name}");
        document.headers_footers().unwrap();
        document.footnotes().unwrap();
    }
}

#[test]
fn word2_revision_marks_read_as_ordinary_text_and_are_recorded() {
    // 065707 marks two characters deleted and one inserted; Word 2.0 keeps
    // no revision author.
    let package = Package::from_bytes(&fixture("065707.doc")).unwrap();
    let document = package.document();
    assert!(document.paragraphs().is_ok());
    assert!(
        document
            .tolerance_report()
            .defects()
            .iter()
            .any(|defect| defect.defect
                == litchi_doc::Defect::Word2(litchi_doc::word6::Word2Defect::RevisionMark))
    );
    assert!(document.revision_authors().is_empty());
}

#[test]
fn compound_file_readers_refuse_a_flat_file_by_version() {
    let bytes = fixture("883207.doc");
    match litchi_doc::raw::Reader::from_bytes(&bytes) {
        Err(Error::UnsupportedLegacyDocument { nfib, kind }) => {
            assert_eq!(nfib, 0x2D);
            assert!(kind.contains("Word for Windows 2.0"), "{kind}");
        },
        other => panic!("expected a typed refusal, got {other:?}"),
    }
    match litchi_doc::source_backed::Package::from_bytes(bytes) {
        Err(litchi_doc::source_backed::Error::Refused(refusal)) => {
            assert_eq!(
                refusal,
                litchi_doc::source_backed::Refusal::ReadOnly(litchi_doc::LegacyVersion::Word6(
                    Version::Word2
                ))
            );
            assert!(refusal.to_string().contains("Word for Windows 2.0"));
        },
        other => panic!("expected a typed refusal, got {other:?}"),
    }
}
