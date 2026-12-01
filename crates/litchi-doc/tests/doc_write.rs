//! Word for MS-DOS documents read through the Word 97 document model.

use litchi_doc::write::{Defect, Omission, Version};
use litchi_doc::{Error, LegacyVersion, Package, is_flat_word_file};

fn bytes(name: &str) -> Vec<u8> {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/doc")
        .join(name);
    std::fs::read(path).unwrap()
}

fn fixture(name: &str) -> Package {
    Package::from_bytes(&bytes(name)).expect("the Word for DOS document opens")
}

/// The main-text paragraphs, one line each.
fn body(package: &Package) -> String {
    package
        .document()
        .body_paragraphs()
        .map(|paragraph| format!("{}\n", paragraph.unwrap()))
        .collect()
}

fn write_defects(package: &Package) -> Vec<Defect> {
    package
        .document()
        .tolerance_report()
        .defects()
        .iter()
        .filter_map(|tolerated| match tolerated.defect {
            litchi_doc::Defect::Write(defect) => Some(defect),
            _ => None,
        })
        .collect()
}

/// The lowered Word 97 streams need no repair of their own: every
/// recorded entry is a Word for MS-DOS one.
fn assert_lowering_is_conformant(package: &Package) {
    let other: Vec<_> = package
        .document()
        .tolerance_report()
        .defects()
        .iter()
        .filter(|tolerated| !matches!(tolerated.defect, litchi_doc::Defect::Write(_)))
        .cloned()
        .collect();
    assert!(other.is_empty(), "{other:?}");
}

#[test]
fn every_fixture_is_a_flat_word_for_dos_file() {
    for name in ["085505.doc", "113599.doc", "191777.doc", "054795.doc"] {
        let source = bytes(name);
        assert!(is_flat_word_file(&source), "{name}");
        assert_eq!(
            litchi_doc::write::detect(&source),
            Some(Version::WordForDos)
        );
        let package = Package::from_bytes(&source).unwrap();
        assert!(package.is_flat_file());
        assert_eq!(
            package.document().legacy_version(),
            Some(LegacyVersion::Write(Version::WordForDos))
        );
        assert_eq!(package.document().word_version(), None);
        assert_lowering_is_conformant(&package);
    }
}

#[test]
fn a_meeting_notice_with_running_heads_divisions_and_a_summary() {
    let package = fixture("085505.doc");
    let text = body(&package);
    assert!(
        text.starts_with("ISO/IEC JTC1/SC18/WG8  N866\n"),
        "{}",
        &text[..80]
    );
    assert!(text.contains("Meeting Notice and Draft Agenda"));
    // The running heads read as headers, not body text.
    assert!(!text.contains("Page \u{13}"));
    let document = package.document();
    let headers = document.headers_footers().unwrap();
    assert!(
        headers
            .iter()
            .any(|story| story.text().contains("ISO/IEC JTC1/SC18/WG8 N866"))
    );
    assert_eq!(document.sections().len(), 2);
    assert_eq!(package.metadata().unwrap().title.as_deref(), Some("622agd"));
    assert_eq!(package.metadata().unwrap().author.as_deref(), Some("JDM"));
    assert!(write_defects(&package).contains(&Defect::Omitted(Omission::StyleSheet)));
}

#[test]
fn a_bulletin_with_a_footnote_and_hidden_text() {
    let package = fixture("191777.doc");
    let document = package.document();
    let notes = document.footnotes().unwrap();
    assert_eq!(notes.len(), 1);
    assert!(
        notes[0]
            .text()
            .contains("All references to the National Electrical Code")
    );
    let text = body(&package);
    assert!(text.contains("National Electrical Code\u{2} (NEC)"));
    assert!(!text.contains("All references to the National Electrical Code"));
}

/// A footnote reference moved onto a paragraph end: the footnote has no
/// reference left, so the table is dropped and the footnote text stays in
/// the main text.
#[test]
fn a_footnote_without_its_reference_keeps_its_text() {
    let mut source = bytes("191777.doc");
    let table = usize::from(u16::from_le_bytes([source[20], source[21]])) * 128;
    // Text position 7232 is a carriage return.
    assert_eq!(source[128 + 7232], b'\r');
    source[table + 4..table + 8].copy_from_slice(&7232u32.to_le_bytes());
    let package = Package::from_bytes(&source).unwrap();
    let document = package.document();
    assert!(document.footnotes().unwrap().is_empty());
    assert!(
        body(&package).contains("All references to the National Electrical Code"),
        "the footnote text stays in the main text"
    );
    assert!(
        document
            .text()
            .unwrap()
            .contains("All references to the National Electrical Code")
    );
    assert_eq!(
        write_defects(&package)
            .iter()
            .filter(|defect| **defect == Defect::FootnoteTable)
            .count(),
        1
    );
}

#[test]
fn text_decodes_with_the_header_code_page() {
    // The header names code page 850.
    let text = body(&fixture("054795.doc"));
    assert!(text.contains("Aida F. r\u{ed}os") || text.contains('\u{f3}'));
    assert!(!text.contains('\u{fffd}'));
    // No code page named: read as 850, as LibreOffice reads it.
    let text = body(&fixture("113599.doc"));
    assert!(text.contains("\u{ac}vector\u{2551}"), "{}", &text[..200]);
}

#[test]
fn every_save_publishes_the_original_bytes() {
    let source = bytes("085505.doc");
    let package = Package::from_bytes(&source).unwrap();
    assert_eq!(package.to_bytes().unwrap(), source);
    let mut sink = Vec::new();
    package.write_to(&mut sink).unwrap();
    assert_eq!(sink, source);
    let directory = std::env::temp_dir().join(format!("litchi-doc-write-{}", std::process::id()));
    std::fs::create_dir_all(&directory).unwrap();
    let path = directory.join("saved.doc");
    package.save(&path).unwrap();
    assert_eq!(std::fs::read(&path).unwrap(), source);
    std::fs::remove_dir_all(&directory).unwrap();
}

#[test]
fn every_editor_refuses_a_read_only_word_for_dos_package() {
    let package = fixture("085505.doc");
    let read_only = |error: &dyn std::fmt::Display| {
        let message = error.to_string();
        assert!(
            message.contains("Word for DOS documents are read-only"),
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
            LegacyVersion::Write(Version::WordForDos)
        )))
    ));
}

#[test]
fn windows_write_is_recognised_and_refused() {
    // A Word for DOS header with a page count at 0x60 is Windows Write.
    let mut source = bytes("085505.doc");
    source[0x60] = u8::try_from(source.len() / 128).unwrap();
    assert!(is_flat_word_file(&source));
    assert_eq!(
        litchi_doc::write::detect(&source),
        Some(Version::WindowsWrite)
    );
    match Package::from_bytes(&source) {
        Err(Error::UnsupportedWriteVersion(Version::WindowsWrite)) => {},
        other => panic!("expected the Windows Write refusal, got {other:?}"),
    }
}

#[test]
fn a_header_whose_tables_lie_past_the_file_end_is_refused_typed() {
    let mut source = bytes("085505.doc");
    source.truncate(30 * 128);
    assert!(is_flat_word_file(&source));
    match Package::from_bytes(&source) {
        Err(Error::Corrupted(message)) => {
            assert!(message.contains("Word for DOS"), "{message}");
        },
        other => panic!("expected a typed corruption error, got {other:?}"),
    }
}

#[test]
fn compound_file_readers_refuse_a_word_for_dos_file_by_version() {
    let source = bytes("085505.doc");
    match litchi_doc::raw::Reader::from_bytes(&source) {
        Err(Error::ReadOnly(LegacyVersion::Write(Version::WordForDos))) => {},
        other => panic!("expected the typed read-only refusal, got {other:?}"),
    }
    match litchi_doc::source_backed::Package::from_bytes(source.clone()) {
        Err(litchi_doc::source_backed::Error::Refused(refusal)) => {
            assert_eq!(
                refusal,
                litchi_doc::source_backed::Refusal::ReadOnly(LegacyVersion::Write(
                    Version::WordForDos
                ))
            );
            assert!(refusal.to_string().contains("Word for DOS"), "{refusal}");
        },
        other => panic!("expected a typed refusal, got {other:?}"),
    }
    // A Windows Write file is not read at all.
    let mut write = source;
    write[0x60] = u8::try_from(write.len() / 128).unwrap();
    match litchi_doc::raw::Reader::from_bytes(&write) {
        Err(Error::UnsupportedWriteVersion(Version::WindowsWrite)) => {},
        other => panic!("expected the Windows Write refusal, got {other:?}"),
    }
    match litchi_doc::source_backed::Package::from_bytes(write) {
        Err(litchi_doc::source_backed::Error::Refused(
            litchi_doc::source_backed::Refusal::UnsupportedSource,
        )) => {},
        other => panic!("expected a typed refusal, got {other:?}"),
    }
}
