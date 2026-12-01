//! Word-family files stored without a compound file through the unified
//! API: they are detected and opened as DOC, read, refuse every edit and
//! every layer that would expose the reader's compound-file image, publish
//! their original bytes and convert to DOCX.
#![cfg(feature = "doc")]

use std::path::PathBuf;

use litchi_core::FileFormat;
use litchi_ops::capabilities::{Support, Verb};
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

fn assert_read_only(error: &litchi_ops::Error) {
    assert_eq!(
        error.code(),
        litchi_ops::Code::UnsupportedCapability,
        "{error}"
    );
    let message = error.message();
    assert!(message.contains("Word for Windows 2.0"), "{message}");
    assert!(message.contains("read-only"), "{message}");
    assert!(
        error.suggestion().is_some_and(|text| text.contains("DOCX")),
        "{error:?}"
    );
    assert_eq!(
        error.remedy(),
        Some(litchi_ops::error::Remedy::Convert(FileFormat::Docx)),
        "{error}"
    );
}

#[test]
fn a_word2_file_opens_as_doc_and_reads() {
    for name in ["883207.doc", "530491.doc"] {
        let file = litchi_ops::open(fixture(name)).unwrap();
        assert_eq!(file.format(), Some(FileFormat::Doc), "{name}");
        assert!(file.text().unwrap().len() > 1000, "{name}");
        assert!(file.document().unwrap().paragraph_count().unwrap() > 10);
        let litchi_ops::ToleranceReport::Doc(report) = file.tolerance_report().unwrap() else {
            panic!("{name}: a DOC report");
        };
        assert!(
            report
                .defects()
                .iter()
                .all(|defect| !matches!(defect.defect, litchi_doc::Defect::Container(_))),
            "{name}: the reader's image adds no container findings"
        );
    }
    let tables = litchi_ops::open(fixture("530491.doc"))
        .unwrap()
        .document()
        .unwrap()
        .tables()
        .unwrap();
    assert!(!tables.is_empty());
}

#[test]
fn word2_edits_refuse_by_version_and_every_publish_route_keeps_the_file() {
    let original = std::fs::read(fixture("883207.doc")).unwrap();
    for file in [
        litchi_ops::open(fixture("883207.doc")).unwrap(),
        litchi_ops::open_bytes(original.clone()).unwrap(),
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
                    "/body/p[3]",
                    litchi_ops::props! { litchi_ops::Key::wire("text") => "changed" },
                )
                .unwrap_err(),
        );
        assert_read_only(
            &file
                .set(
                    "/metadata",
                    litchi_ops::props! { litchi_ops::Key::wire("title") => "changed" },
                )
                .unwrap_err(),
        );
        assert_read_only(&file.remove("/body/p[3]").unwrap_err());
        let mut replace = litchi_ops::BatchItem::new("set");
        replace.path = Some("/".into());
        replace.props = Some(
            litchi_ops::Props::new()
                .with(litchi_ops::Key::wire("find"), "LIGHTING")
                .with(litchi_ops::Key::wire("replace"), "LAMPS"),
        );
        assert_read_only(&file.apply(&replace).unwrap_err());
        // The compound-file image the reader builds is not the file: the
        // raw, dump and validate layers refuse it by version.
        assert_read_only(&file.parts().unwrap_err());
        assert_read_only(&file.raw_wire("/document").unwrap_err());
        assert_read_only(&file.dump().unwrap_err());
        assert_read_only(&file.validate().unwrap_err());
        assert_read_only(
            &file
                .raw_set(
                    "/document",
                    "/w:document",
                    litchi_ops::raw::Action::Remove,
                    None,
                )
                .unwrap_err(),
        );
        let capabilities = file.capabilities();
        for verb in [
            Verb::Set,
            Verb::Add,
            Verb::Remove,
            Verb::Dump,
            Verb::Raw,
            Verb::RawSet,
            Verb::Validate,
        ] {
            assert!(
                !matches!(capabilities.verb(verb), Support::Supported),
                "{verb:?} is refused"
            );
        }
        assert!(matches!(capabilities.verb(Verb::Save), Support::Supported));
    }
    assert_eq!(std::fs::read(fixture("883207.doc")).unwrap(), original);
}

#[cfg(feature = "conversion")]
#[test]
fn word2_documents_convert_to_docx_only() {
    for name in ["883207.doc", "530491.doc", "065707.doc"] {
        let file = litchi_ops::open(fixture(name)).unwrap();
        assert_read_only(&file.convert_to(FileFormat::Doc).unwrap_err());
        let converted = file.convert_to(FileFormat::Docx).unwrap();
        let docx = litchi_ops::open_bytes(converted.output).unwrap();
        assert!(matches!(docx, litchi_ops::File::Docx(_)), "{name}");
        let source: Vec<String> = file
            .text()
            .unwrap()
            .split_whitespace()
            .take(8)
            .map(str::to_owned)
            .collect();
        let target: Vec<String> = docx
            .text()
            .unwrap()
            .split_whitespace()
            .take(8)
            .map(str::to_owned)
            .collect();
        assert_eq!(source, target, "{name}");
    }
}

#[test]
fn every_view_a_word2_file_reports_as_supported_renders() {
    use litchi_ops::view::Mode;
    let file = litchi_ops::open(fixture("883207.doc")).unwrap();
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
                    .unwrap_or_else(|error| panic!("{mode:?}: {error}"));
                rendered += 1;
            },
            _ => assert!(file.view(mode).is_err(), "{mode:?} renders but is refused"),
        }
    }
    assert!(rendered >= 4);
    // The issues view is built on validation, which a flat file refuses.
    assert!(!matches!(
        capabilities.view(Mode::Issues),
        Support::Supported
    ));
}

#[test]
fn a_macintosh_word_file_reads_refuses_edits_and_converts() {
    for name in ["033248.doc", "223358.doc"] {
        let original = std::fs::read(fixture(name)).unwrap();
        let file = litchi_ops::open(fixture(name)).unwrap();
        assert_eq!(file.format(), Some(FileFormat::Doc), "{name}");
        assert!(file.document().unwrap().paragraph_count().unwrap() > 10);
        assert_eq!(file.to_bytes().unwrap(), original);
        let error = file
            .set(
                "/body/p[2]",
                litchi_ops::props! { litchi_ops::Key::wire("text") => "changed" },
            )
            .unwrap_err();
        assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
        assert!(
            error.message().contains("Word for Macintosh 4/5"),
            "{error}"
        );
        assert!(file.parts().is_err() && file.dump().is_err() && file.validate().is_err());
        let capabilities = file.capabilities();
        for mode in [
            litchi_ops::view::Mode::Text,
            litchi_ops::view::Mode::Annotated,
            litchi_ops::view::Mode::Outline,
            litchi_ops::view::Mode::Stats,
            litchi_ops::view::Mode::Issues,
        ] {
            if matches!(capabilities.view(mode), Support::Supported) {
                file.view(mode)
                    .unwrap_or_else(|error| panic!("{name} {mode:?}: {error}"));
            }
        }
        #[cfg(feature = "conversion")]
        {
            let converted = file.convert_to(FileFormat::Docx).unwrap();
            let docx = litchi_ops::open_bytes(converted.output).unwrap();
            assert!(docx.document().unwrap().paragraph_count().unwrap() > 10);
        }
    }
}
