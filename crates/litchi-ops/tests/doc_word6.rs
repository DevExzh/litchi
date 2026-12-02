//! Word 6.0 and Word 95 documents through the unified API: they open as
//! DOC, read like any other DOC, refuse every edit by name, save their
//! untouched source byte for byte, and convert to DOCX.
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
        // 532241 uses auto-numbering, which the list model does not carry.
        if name == "532241.doc" {
            assert!(
                report.defects().iter().any(|defect| defect.defect
                    == litchi_doc::Defect::Word6(litchi_doc::word6::Defect::Omitted(
                        litchi_doc::word6::Omission::AutoNumbering
                    ))),
                "{name}: the Word 6 lowering findings reach the unified report"
            );
        }
        let capabilities = file.capabilities();
        for verb in [Verb::Set, Verb::Add, Verb::Remove] {
            assert!(
                !matches!(
                    capabilities.verb(verb),
                    litchi_ops::capabilities::Support::Supported
                ),
                "{name}: {verb:?} is refused"
            );
        }
        assert!(
            matches!(
                capabilities.verb(Verb::Save),
                litchi_ops::capabilities::Support::Supported
            ),
            "{name}: a no-op save is offered"
        );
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
fn word6_edits_refuse_by_version_and_saves_keep_the_source() {
    let original = std::fs::read(fixture("894533.doc")).unwrap();
    let file = open(fixture("894533.doc")).unwrap();
    let directory = tempfile::tempdir().unwrap();
    assert_eq!(file.to_bytes().unwrap(), original);
    let mut written = Vec::new();
    file.write_to(&mut written).unwrap();
    assert_eq!(written, original);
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
    // A find/replace that matches is refused as read-only too.
    let mut replace = litchi_ops::BatchItem::new("set");
    replace.path = Some("/".into());
    replace.props = Some(
        litchi_ops::Props::new()
            .with(litchi_ops::Key::wire("find"), "Liaison")
            .with(litchi_ops::Key::wire("replace"), "Link"),
    );
    assert_read_only(&file.apply(&replace).unwrap_err(), "Word 6.0");
    // So is a template merge, whether or not a field matches.
    let record: litchi_ops::merge::Record = [(litchi_ops::merge::FieldName::wire("name"), "Ada")]
        .into_iter()
        .collect();
    assert_read_only(
        &file
            .merge(&record, &litchi_ops::merge::Options::new())
            .unwrap_err(),
        "Word 6.0",
    );
    assert_eq!(std::fs::read(fixture("894533.doc")).unwrap(), original);

    let bytes = std::fs::read(fixture("381233.doc")).unwrap();
    let word95 = open_bytes(bytes.clone()).unwrap();
    assert_eq!(word95.to_bytes().unwrap(), bytes);
    assert_read_only(
        &word95
            .set(
                "/body/p[1]",
                props! { litchi_ops::Key::wire("text") => "changed" },
            )
            .unwrap_err(),
        "Word 95",
    );
}

#[cfg(feature = "conversion")]
#[test]
fn word6_documents_convert_to_docx() {
    for name in ["387660.doc", "894533.doc", "532241.doc", "381233.doc"] {
        let file = open(fixture(name)).unwrap();
        // Conversion back to DOC would re-serialize the document.
        assert_read_only(&file.convert_to(FileFormat::Doc).unwrap_err(), "Word");
        let converted = file.convert_to(FileFormat::Docx).unwrap();
        let docx = open_bytes(converted.output).unwrap();
        assert!(matches!(docx, litchi_ops::File::Docx(_)), "{name}");
        let source: String = file.text().unwrap().split_whitespace().take(5).collect();
        let target: String = docx.text().unwrap().split_whitespace().take(5).collect();
        assert_eq!(source, target, "{name}");
        // The title and authors carry over, whichever of the property set
        // and the associated strings supplies them.
        let source = file.metadata().unwrap().unwrap();
        let target = docx.metadata().unwrap().unwrap();
        assert!(source.title.is_some(), "{name}");
        assert_eq!(source.title, target.title, "{name}");
        assert_eq!(source.author, target.author, "{name}");
        assert_eq!(source.last_modified_by, target.last_modified_by, "{name}");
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

#[test]
fn a_macintosh_word95_file_keeps_its_title_and_authors() {
    // A Macintosh Word 95 file. Its property set stores properties at
    // offsets that are not multiples of 4: litchi's property-set reader, like
    // LibreOffice, reads no title or author from it, while olefile reads the
    // same title and authors that the associated strings hold. The values
    // are asserted, not their source, so the test holds either way.
    let file = open(fixture("532241.doc")).unwrap();
    let metadata = file.metadata().unwrap().unwrap();
    assert_eq!(metadata.title.as_deref(), Some("HST AO Addendum"));
    assert_eq!(metadata.author.as_deref(), Some("Code S"));
    assert_eq!(metadata.last_modified_by.as_deref(), Some("Code S"));
}

#[test]
fn a_symbol_run_views_as_its_symbol_character() {
    // A Symbol capital pi (0xF050) whose stored placeholder text is "(".
    let file = open(fixture("621978.doc")).unwrap();
    let text = file.view(litchi_ops::view::Mode::Text).unwrap();
    assert!(text.contains("B*\u{f050}Fi, where,"), "{text}");
    assert!(!text.contains("B*(Fi"));
}

#[cfg(feature = "markdown")]
#[test]
fn markdown_carries_no_control_characters() {
    use litchi_markdown::ToMarkdown;

    // 483117's footers hold the page number special character (0x00);
    // 621978 holds symbols, fields, pictures and other special characters.
    for name in ["483117.doc", "621978.doc"] {
        let markdown = open(fixture(name)).unwrap().to_markdown().unwrap();
        assert!(
            !markdown
                .chars()
                .any(|character| character.is_ascii_control() && !matches!(character, '\t' | '\n')),
            "{name}"
        );
    }
    let markdown = open(fixture("621978.doc")).unwrap().to_markdown().unwrap();
    assert!(markdown.contains("\\*\u{f050}Fi, where,"), "{markdown}");
}

#[cfg(feature = "markdown")]
#[test]
fn word6_auto_numbering_becomes_markdown_lists() {
    use litchi_markdown::ToMarkdown;

    // 621978 bullets paragraphs; 381233 numbers them "3.1 " with text
    // before and after the number. LibreOffice shows the same labels.
    let markdown = open(fixture("621978.doc")).unwrap().to_markdown().unwrap();
    assert!(
        markdown.contains("\n- Understand the cost model used."),
        "{markdown}"
    );
    let markdown = open(fixture("381233.doc")).unwrap().to_markdown().unwrap();
    assert!(
        markdown.contains("\n3.1  Any and all operators"),
        "{markdown}"
    );
}

/// Removing the signature of a signed Word 6.0 document would rewrite it,
/// so the unsigned handle reports and refuses its save as read-only; the
/// signed file itself still saves its exact bytes.
#[test]
fn a_signed_word6_document_refuses_signature_removal() {
    let original = std::fs::read(fixture("894533.doc")).unwrap();
    let mut source = litchi_cfb::OleFile::open(
        std::io::Cursor::new(original.as_slice()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let mut writer = litchi_cfb::OleWriter::new();
    for path in source.list_streams() {
        let names: Vec<&str> = path.iter().map(String::as_str).collect();
        let data = source.open_stream(&names).unwrap();
        writer.create_stream(&names, &data).unwrap();
    }
    writer.create_stream(&["_xmlsignatures"], &[0; 16]).unwrap();
    let mut signed = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut signed).unwrap();
    let signed = signed.into_inner();
    let litchi_ops::File::Signed(handle) = open_bytes(signed.clone()).unwrap() else {
        panic!("a signed document");
    };
    assert_eq!(handle.file().to_bytes().unwrap(), signed);
    let unsigned = handle.unsign();
    assert_eq!(
        unsigned.capabilities().verb(Verb::Save).code(),
        Some(Code::UnsupportedCapability)
    );
    let error = unsigned.to_bytes().unwrap_err();
    assert_read_only(&error, "Word 6.0");
    assert!(error.message().contains("signature"), "{error}");
}
