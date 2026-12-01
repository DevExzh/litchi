//! Word for Macintosh 4/5 documents read through the Word 97 document
//! model: they open from their flat big-endian files, read like any DOC,
//! refuse every edit by name and publish their original bytes.

use std::path::{Path, PathBuf};

use litchi_doc::word6::{Version, Word2Defect};
use litchi_doc::{Error, OpenOptions, Package, SourceLimitKind, is_flat_word_file};

fn fixture_path(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/doc")
        .join(name)
}

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(fixture_path(name)).unwrap()
}

const FIXTURES: [&str; 3] = ["033248.doc", "223358.doc", "490180.doc"];

fn word2_defects(package: &Package) -> Vec<Word2Defect> {
    package
        .document()
        .tolerance_report()
        .defects()
        .iter()
        .filter_map(|defect| match defect.defect {
            litchi_doc::Defect::Word2(defect) => Some(defect),
            _ => None,
        })
        .collect()
}

#[test]
fn a_fast_saved_macintosh_statement_of_work_with_a_table() {
    let bytes = fixture("033248.doc");
    assert!(is_flat_word_file(&bytes));
    let package = Package::from_bytes(&bytes).unwrap();
    assert!(package.is_flat_file());
    let document = package.document();
    assert_eq!(document.word_version(), Some(Version::MacWord));
    assert_eq!(Version::MacWord.name(), "Word for Macintosh 4/5");
    let paragraphs = document.paragraphs().unwrap();
    assert_eq!(
        paragraphs[1].text().unwrap(),
        "National Spherical Torus Experiment"
    );
    let text = document.text().unwrap();
    assert!(text.contains("STATEMENT OF WORK"));
    // The record of changes: a header row and sixteen revision rows, each
    // of four cells. The file is fast-saved, so the rows' text and their
    // marks lie in different pieces; each paragraph takes its mark's
    // properties, which put every row in the table.
    let tables = document.tables().unwrap();
    assert_eq!(tables.len(), 1);
    let rows = tables[0].rows().unwrap();
    assert_eq!(rows.len(), 17);
    for row in &rows {
        assert_eq!(row.cells().unwrap().len(), 4);
    }
    let first_cells: Vec<String> = rows
        .iter()
        .map(|row| row.cells().unwrap()[0].text().unwrap().trim().to_owned())
        .collect();
    assert_eq!(first_cells[..4], ["Revision", "1", "2", ""]);
    // The page size and margins come from the document properties.
    let section = &document.sections()[0];
    assert_eq!(section.page.width_twips, 12240);
    assert_eq!(section.page.height_twips, 15840);
    // Title, subject and author come from the summary strings.
    let metadata = package.metadata().unwrap();
    assert_eq!(metadata.title.as_deref(), Some("NSTX-PROC-005 App 2"));
    assert_eq!(metadata.subject.as_deref(), Some("NSTX SOW Format"));
    assert_eq!(metadata.author.as_deref(), Some("Erik D. Perry"));
    // Unverified layouts (the cell borders) are recorded, never guessed.
    assert!(word2_defects(&package).contains(&Word2Defect::UnverifiedProperty));
}

#[test]
fn a_macintosh_review_response_with_footnotes() {
    let package = Package::open(fixture_path("223358.doc")).unwrap();
    let document = package.document();
    let text = document.text().unwrap();
    assert!(text.contains("Response to ST questions from Alternative Concepts Review Panel"));
    assert!(!document.footnotes().unwrap().is_empty());
}

#[test]
fn every_macintosh_fixture_reads_its_paragraphs_tables_sections_and_stories() {
    for name in FIXTURES {
        let package = Package::from_bytes(&fixture(name)).unwrap();
        let document = package.document();
        for paragraph in &document.paragraphs().unwrap() {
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
fn every_publish_route_writes_the_original_macintosh_bytes() {
    for name in FIXTURES {
        let bytes = fixture(name);
        let package = Package::from_bytes(&bytes).unwrap();
        assert_eq!(package.to_bytes().unwrap(), bytes, "{name}");
        assert_eq!(package.source_len(), bytes.len() as u64, "{name}");
        let mut written = Vec::new();
        package.write_to(&mut written).unwrap();
        assert_eq!(written, bytes, "{name}");
        let directory =
            std::env::temp_dir().join(format!("litchi-doc-macword-{}-{name}", std::process::id()));
        std::fs::create_dir_all(&directory).unwrap();
        let path = directory.join("saved.doc");
        package.save(&path).unwrap();
        assert_eq!(std::fs::read(&path).unwrap(), bytes, "{name}");
        package
            .save_with_durability(&path, litchi_core::Durability::Full)
            .unwrap();
        assert_eq!(std::fs::read(&path).unwrap(), bytes, "{name}");
        std::fs::remove_dir_all(&directory).unwrap();
    }
}

#[test]
fn every_editor_refuses_a_read_only_macintosh_package() {
    let package = Package::from_bytes(&fixture("033248.doc")).unwrap();
    let read_only = |error: &dyn std::fmt::Display| {
        let message = error.to_string();
        assert!(
            message.contains("Word for Macintosh 4/5 documents are read-only"),
            "{message}"
        );
    };
    read_only(&package.edit().unwrap_err());
    read_only(&package.edit_metadata().unwrap_err());
    read_only(&package.edit_property_sets().unwrap_err());
    assert!(matches!(
        package.edit(),
        Err(litchi_doc::package::edit::Error::Package(Error::ReadOnly(
            litchi_doc::LegacyVersion::Word6(Version::MacWord)
        )))
    ));
    match litchi_doc::raw::Reader::from_bytes(&fixture("033248.doc")) {
        Err(Error::UnsupportedLegacyDocument { nfib, kind }) => {
            assert_eq!(nfib, 0x23);
            assert!(kind.contains("Word for Macintosh 4/5"), "{kind}");
        },
        other => panic!("expected a typed refusal, got {other:?}"),
    }
}

#[test]
fn a_truncated_macintosh_file_is_refused_typed() {
    let bytes = fixture("223358.doc");
    for len in (32..bytes.len()).step_by(997).chain([0xFF, 0x100, 0x101]) {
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
}

#[test]
fn a_macintosh_file_beyond_the_aggregate_limit_is_refused_typed() {
    let bytes = fixture("223358.doc");
    let mut opened = false;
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
fn macintosh_text_without_a_stored_size_is_twelve_points() {
    // This file's Normal style stores a font but no size.
    let package = Package::from_bytes(&fixture("490180.doc")).unwrap();
    let paragraphs = package.document().paragraphs().unwrap();
    let mut sizes = Vec::new();
    for paragraph in &paragraphs {
        for run in paragraph.runs().unwrap() {
            sizes.push(run.font_size());
        }
    }
    assert!(!sizes.is_empty());
    assert!(sizes.iter().all(|size| *size == Some(24)));
}

#[test]
fn macintosh_style_names_decode_from_mac_roman() {
    // Byte 0x8E is "é" in Mac Roman and "Ž" in Windows-1252: rename the
    // fixture's "Playscript" style to "Pl\x8Eyscript".
    let mut bytes = fixture("033248.doc");
    let at = bytes
        .windows(11)
        .position(|window| window == b"\x0aPlayscript")
        .unwrap();
    bytes[at + 3] = 0x8E;
    let package = Package::from_bytes(&bytes).unwrap();
    let document = package.document();
    let names: Vec<&str> = document
        .stylesheet()
        .unwrap()
        .styles()
        .iter()
        .flatten()
        .map(|style| style.name.as_str())
        .collect();
    assert!(names.contains(&"Pl\u{e9}yscript"), "{names:?}");
    assert!(!names.contains(&"Pl\u{17d}yscript"), "{names:?}");
}
