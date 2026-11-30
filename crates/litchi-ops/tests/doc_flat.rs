//! Word-family files stored without a compound file through the unified
//! API: they are detected and opened as DOC.
#![cfg(feature = "doc")]

use std::path::PathBuf;

use litchi_core::FileFormat;
use litchi_ops::detect::{SourceLimits, detect_file_format_from_bytes, detect_format_from_reader};

fn fixture(name: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/doc")
        .join(name)
}

#[test]
fn a_flat_word_file_is_detected_as_doc() {
    let bytes = std::fs::read(fixture("883207.doc")).unwrap();
    let limits = SourceLimits::default();
    assert_eq!(
        detect_file_format_from_bytes(&bytes, &limits),
        Some(FileFormat::Doc)
    );
    let mut reader = std::io::Cursor::new(bytes.clone());
    assert_eq!(
        detect_format_from_reader(&mut reader, &limits),
        Some(FileFormat::Doc)
    );
    assert_eq!(reader.position(), 0, "detection restores the cursor");
    assert_eq!(
        litchi_ops::detect::detect_file_format(fixture("883207.doc"), &limits),
        Some(FileFormat::Doc)
    );
}

#[test]
fn a_flat_word_file_of_an_unread_release_is_refused_by_name() {
    for opened in [
        litchi_ops::open(fixture("883207.doc")),
        litchi_ops::open_bytes(std::fs::read(fixture("883207.doc")).unwrap()),
    ] {
        let error = opened.err().unwrap();
        assert_eq!(error.code(), litchi_ops::Code::UnsupportedFormat, "{error}");
        assert!(error.message().contains("Word 2.0"), "{error}");
    }
}
