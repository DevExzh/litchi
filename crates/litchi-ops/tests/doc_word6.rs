//! Word 6.0 and Word 95 documents through the unified API: they open as
//! DOC, read like any other DOC, refuse every edit and save by name, and
//! convert to DOCX.
#![cfg(feature = "doc")]

use std::path::PathBuf;

use litchi_core::FileFormat;
use litchi_ops::capabilities::Verb;
use litchi_ops::{Code, ToleranceReport, open, open_bytes, props};

fn fixture(name: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/doc")
        .join(name)
}

fn assert_read_only(error: &litchi_ops::Error, version: &str) {
    assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
    let message = error.to_string();
    assert!(message.contains(version), "{message}");
    assert!(message.contains("read-only"), "{message}");
    assert!(
        message.contains("DOCX"),
        "the refusal names the conversion: {message}"
    );
}

#[test]
fn word6_documents_open_as_doc_and_read() {
    for (name, phrase) in [
        ("387660.doc", "SPTR SITE SELECTION ANALYSIS"),
        ("894533.doc", "Liaison Statement"),
        ("532241.doc", "Hubble Space Telescope"),
        ("381233.doc", "ASSEMBLY PROCEDURES"),
    ] {
        let file = open(fixture(name)).unwrap();
        assert_eq!(file.format(), Some(FileFormat::Doc), "{name}");
        assert!(file.text().unwrap().contains(phrase), "{name}");
        assert!(file.metadata().unwrap().is_some(), "{name}");
        let document = file.document().unwrap();
        assert!(document.paragraph_count().unwrap() > 0, "{name}");
        document.tables().unwrap();
        for mode in [
            litchi_ops::view::Mode::Outline,
            litchi_ops::view::Mode::Stats,
            litchi_ops::view::Mode::Annotated,
            litchi_ops::view::Mode::Issues,
        ] {
            // Some views are not offered for DOC at all; none fails untyped.
            if let Err(error) = file.view(mode) {
                assert_ne!(
                    error.code(),
                    Code::InternalError,
                    "{name} {mode:?}: {error}"
                );
                assert!(
                    !error.to_string().contains("read-only"),
                    "{name} {mode:?}: {error}"
                );
            }
        }
        let ToleranceReport::Doc(report) = file.tolerance_report().unwrap() else {
            panic!("{name}: a DOC report");
        };
        assert!(
            report
                .defects()
                .iter()
                .any(|defect| matches!(defect.defect, litchi_doc::Defect::Word6(_))),
            "{name}: the Word 6 lowering findings reach the unified report"
        );
        let capabilities = file.capabilities();
        for verb in [Verb::Set, Verb::Add, Verb::Remove, Verb::Save] {
            assert!(
                !matches!(
                    capabilities.verb(verb),
                    litchi_ops::capabilities::Support::Supported
                ),
                "{name}: {verb:?} is refused"
            );
        }
    }
    let tables = open(fixture("387660.doc"))
        .unwrap()
        .document()
        .unwrap()
        .tables()
        .unwrap();
    assert_eq!(tables.len(), 1);
    assert_eq!(tables[0].row_count().unwrap(), 24);
}

#[test]
fn word6_edits_and_saves_refuse_by_version() {
    let file = open(fixture("894533.doc")).unwrap();
    let directory = tempfile::tempdir().unwrap();
    assert_read_only(&file.to_bytes().unwrap_err(), "Word 6.0");
    assert_read_only(&file.write_to(Vec::new()).unwrap_err(), "Word 6.0");
    assert_read_only(
        &file.save_as(directory.path().join("copy.doc")).unwrap_err(),
        "Word 6.0",
    );
    assert_read_only(
        &file
            .set(
                "/body/p[1]",
                props! { litchi_ops::Key::wire("text") => "changed" },
            )
            .unwrap_err(),
        "Word 6.0",
    );
    assert_read_only(
        &file
            .set(
                "/metadata",
                props! { litchi_ops::Key::wire("title") => "changed" },
            )
            .unwrap_err(),
        "Word 6.0",
    );
    assert_read_only(&file.remove("/body/p[1]").unwrap_err(), "Word 6.0");
    assert!(!directory.path().join("copy.doc").exists());

    let word95 = open_bytes(std::fs::read(fixture("381233.doc")).unwrap()).unwrap();
    assert_read_only(&word95.to_bytes().unwrap_err(), "Word 95");
}

#[cfg(feature = "conversion")]
#[test]
fn word6_documents_convert_to_docx() {
    for name in ["387660.doc", "894533.doc", "532241.doc", "381233.doc"] {
        let file = open(fixture(name)).unwrap();
        let converted = file.convert_to(FileFormat::Docx).unwrap();
        let docx = open_bytes(converted.output).unwrap();
        assert!(matches!(docx, litchi_ops::File::Docx(_)), "{name}");
        let source: String = file.text().unwrap().split_whitespace().take(5).collect();
        let target: String = docx.text().unwrap().split_whitespace().take(5).collect();
        assert_eq!(source, target, "{name}");
        if name == "532241.doc" {
            // Auto-numbering is not carried; the converter says so.
            assert!(
                converted
                    .report
                    .findings_in(litchi_convert::Category::Numbering)
                    .next()
                    .is_some(),
                "{name}: {:?}",
                converted.report.findings()
            );
        }
    }
}
