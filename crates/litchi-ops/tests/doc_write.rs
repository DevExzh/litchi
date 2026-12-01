//! Word for MS-DOS documents through the unified API: they are detected and
//! open as DOC, read like any other DOC, refuse every edit and every
//! container operation by name, save their untouched source byte for byte,
//! and convert to DOCX only.
#![cfg(feature = "doc")]

use std::path::PathBuf;

use litchi_core::FileFormat;
use litchi_ops::capabilities::{Support, Verb};
use litchi_ops::detect::{SourceLimits, detect_file_format_from_bytes, detect_format_from_reader};
use litchi_ops::view::Mode;
use litchi_ops::{Code, ToleranceReport, open, open_bytes, props};

const FIXTURES: [(&str, &str); 4] = [
    ("085505.doc", "Meeting Notice and Draft Agenda"),
    ("113599.doc", "ISO/IEC JTC1/SC18/WG8"),
    ("191777.doc", "National Electrical Code"),
    ("054795.doc", "Aida"),
];

fn fixture(name: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/doc")
        .join(name)
}

fn assert_read_only(error: &litchi_ops::Error) {
    assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
    let message = error.to_string();
    assert!(message.contains("Word for DOS"), "{message}");
    assert!(message.contains("read-only"), "{message}");
    assert!(
        message.contains("DOCX"),
        "the refusal names the conversion: {message}"
    );
}

#[test]
fn word_for_dos_files_are_detected_as_doc() {
    let limits = SourceLimits::default();
    for (name, _) in FIXTURES {
        let bytes = std::fs::read(fixture(name)).unwrap();
        assert_eq!(
            detect_file_format_from_bytes(&bytes, &limits),
            Some(FileFormat::Doc),
            "{name}"
        );
        let mut reader = std::io::Cursor::new(bytes);
        assert_eq!(
            detect_format_from_reader(&mut reader, &limits),
            Some(FileFormat::Doc),
            "{name}"
        );
        assert_eq!(
            litchi_ops::detect::detect_file_format(fixture(name), &limits),
            Some(FileFormat::Doc),
            "{name}"
        );
    }
}

#[test]
fn word_for_dos_documents_open_as_doc_and_read() {
    for (name, phrase) in FIXTURES {
        let file = open(fixture(name)).unwrap();
        assert_eq!(file.format(), Some(FileFormat::Doc), "{name}");
        assert!(file.text().unwrap().contains(phrase), "{name}");
        let document = file.document().unwrap();
        assert!(document.paragraph_count().unwrap() > 0, "{name}");
        // Every view the report offers renders; every other one is refused.
        let capabilities = file.capabilities();
        let mut rendered = 0;
        for mode in [
            Mode::Text,
            Mode::Annotated,
            Mode::Outline,
            Mode::Stats,
            Mode::Issues,
            Mode::Forms,
            Mode::Html,
            Mode::Svg,
            Mode::Screenshot,
            Mode::Pdf,
        ] {
            match capabilities.view(mode) {
                Support::Supported => {
                    file.view(mode)
                        .unwrap_or_else(|error| panic!("{name} {mode:?}: {error}"));
                    rendered += 1;
                },
                _ => assert!(
                    file.view(mode).is_err(),
                    "{name} {mode:?} renders but is refused"
                ),
            }
        }
        assert!(rendered >= 4, "{name}");
        // The issues view is built on validation, which a flat file refuses.
        assert!(!matches!(
            capabilities.view(Mode::Issues),
            Support::Supported
        ));
        let ToleranceReport::Doc(report) = file.tolerance_report().unwrap() else {
            panic!("{name}: a DOC report");
        };
        assert!(
            report
                .defects()
                .iter()
                .any(|defect| matches!(defect.defect, litchi_doc::Defect::Write(_))),
            "{name}: the Word for DOS findings reach the unified report"
        );
        for verb in [Verb::Set, Verb::Add, Verb::Remove] {
            assert!(
                !matches!(capabilities.verb(verb), Support::Supported),
                "{name}: {verb:?} is refused"
            );
        }
        for verb in [Verb::Dump, Verb::Raw, Verb::Validate] {
            assert!(
                !matches!(capabilities.verb(verb), Support::Supported),
                "{name}: {verb:?} is refused"
            );
        }
        assert!(
            matches!(capabilities.verb(Verb::Save), Support::Supported),
            "{name}: a no-op save is offered"
        );
    }
    let metadata = open(fixture("085505.doc")).unwrap().metadata().unwrap();
    assert_eq!(
        metadata.and_then(|metadata| metadata.title),
        Some("622agd".to_string())
    );
}

#[test]
fn word_for_dos_edits_refuse_by_name_and_saves_keep_the_source() {
    let original = std::fs::read(fixture("085505.doc")).unwrap();
    for file in [
        open(fixture("085505.doc")).unwrap(),
        open_bytes(original.clone()).unwrap(),
    ] {
        assert_eq!(file.to_bytes().unwrap(), original);
        let mut written = Vec::new();
        file.write_to(&mut written).unwrap();
        assert_eq!(written, original);
        let directory = tempfile::tempdir().unwrap();
        let copy = directory.path().join("copy.doc");
        file.save_as(&copy).unwrap();
        assert_eq!(std::fs::read(&copy).unwrap(), original);
        assert_read_only(
            &file
                .set(
                    "/body/p[1]",
                    props! { litchi_ops::Key::wire("text") => "changed" },
                )
                .unwrap_err(),
        );
        assert_read_only(
            &file
                .set(
                    "/metadata",
                    props! { litchi_ops::Key::wire("title") => "changed" },
                )
                .unwrap_err(),
        );
        assert_read_only(&file.remove("/body/p[1]").unwrap_err());
        let mut replace = litchi_ops::BatchItem::new("set");
        replace.path = Some("/".into());
        replace.props = Some(
            litchi_ops::Props::new()
                .with(litchi_ops::Key::wire("find"), "Meeting")
                .with(litchi_ops::Key::wire("replace"), "Session"),
        );
        assert_read_only(&file.apply(&replace).unwrap_err());
        let record: litchi_ops::merge::Record =
            [(litchi_ops::merge::FieldName::wire("name"), "Ada")]
                .into_iter()
                .collect();
        assert_read_only(
            &file
                .merge(&record, &litchi_ops::merge::Options::new())
                .unwrap_err(),
        );
    }
    assert_eq!(std::fs::read(fixture("085505.doc")).unwrap(), original);
}

#[test]
fn windows_write_is_refused_by_name() {
    let mut bytes = std::fs::read(fixture("085505.doc")).unwrap();
    bytes[0x60] = u8::try_from(bytes.len() / 128).unwrap();
    let error = open_bytes(bytes).err().unwrap();
    assert_eq!(error.code(), Code::UnsupportedFormat, "{error}");
    assert!(error.message().contains("Windows Write"), "{error}");
}

#[cfg(feature = "conversion")]
#[test]
fn word_for_dos_documents_convert_to_docx_only() {
    for (name, _) in FIXTURES {
        let file = open(fixture(name)).unwrap();
        let refusal = file.convert_to(FileFormat::Doc).unwrap_err();
        assert_read_only(&refusal);
        let converted = file.convert_to(FileFormat::Docx).unwrap();
        let docx = open_bytes(converted.output).unwrap();
        assert!(matches!(docx, litchi_ops::File::Docx(_)), "{name}");
        let source: String = file.text().unwrap().split_whitespace().take(5).collect();
        let target: String = docx.text().unwrap().split_whitespace().take(5).collect();
        assert_eq!(source, target, "{name}");
        // The external style sheet is not stored in the file; the converter
        // says so.
        if name == "085505.doc" {
            assert!(
                converted
                    .report
                    .findings_in(litchi_convert::Category::Styles)
                    .next()
                    .is_some(),
                "{name}: {:?}",
                converted.report.findings()
            );
        }
    }
}
