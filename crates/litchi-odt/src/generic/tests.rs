//! Regression tests for the generic ODF snapshot owners.

use super::{Family, FlatDocument, Package};
use crate::constants;
use crate::core::PackageWriter;
use litchi_core::{
    Budget, CancellationSource, Error, ExecutionContext, ExecutionLimits, Limits as BudgetLimits,
    Position, Resource,
};
use soapberry_zip::office::{ArchiveReader, StreamingArchiveWriter};
use std::io::{Cursor, Read};
use std::num::{NonZeroU64, NonZeroUsize};

fn replace_zip_member_raw(package: &[u8], path: &str, replacement: &[u8]) -> Vec<u8> {
    let archive =
        ArchiveReader::new(package, soapberry_zip::office::ArchiveLimits::default()).unwrap();
    let mut writer =
        StreamingArchiveWriter::new(soapberry_zip::office::StreamingArchiveLimits::default());
    let mut replaced = false;
    for name in archive.file_names() {
        let data = if name == path {
            replaced = true;
            replacement.to_vec()
        } else {
            archive.read(name).unwrap()
        };
        writer.write_stored(name, &data).unwrap();
    }
    assert!(replaced, "test ZIP member {path} must exist");
    writer.finish_to_bytes().unwrap()
}

fn package(mimetype: &str) -> Vec<u8> {
    let mut writer = PackageWriter::new(litchi_odf_common::core::StreamingArchiveLimits::default());
    writer.set_mimetype(mimetype).unwrap();
    writer
        .add_file(
            constants::ODF_CONTENT,
            br#"<?xml version="1.0"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><office:body/></office:document-content>"#,
        )
        .unwrap();
    writer
        .add_file_with_media_type("Pictures/pixel.png", b"PNG", "image/png")
        .unwrap();
    writer.finish_to_bytes().unwrap()
}

#[test]
fn opens_every_document_family_and_template_losslessly() {
    for (mimetype, family, template) in [
        (constants::ODF_TEXT, Family::Text, false),
        (constants::ODF_TEXT_TEMPLATE, Family::Text, true),
        (constants::ODF_SPREADSHEET, Family::Spreadsheet, false),
        (
            constants::ODF_SPREADSHEET_TEMPLATE,
            Family::Spreadsheet,
            true,
        ),
        (constants::ODF_PRESENTATION, Family::Presentation, false),
        (
            constants::ODF_PRESENTATION_TEMPLATE,
            Family::Presentation,
            true,
        ),
        (constants::ODF_DRAWING, Family::Drawing, false),
        (constants::ODF_DRAWING_TEMPLATE, Family::Drawing, true),
        (constants::ODF_CHART, Family::Chart, false),
        (constants::ODF_CHART_TEMPLATE, Family::Chart, true),
        (constants::ODF_FORMULA, Family::Formula, false),
        (constants::ODF_FORMULA_TEMPLATE, Family::Formula, true),
        (constants::ODF_IMAGE, Family::Image, false),
        (constants::ODF_IMAGE_TEMPLATE, Family::Image, true),
        (constants::ODF_MASTER, Family::Master, false),
        (constants::ODF_MASTER_TEMPLATE, Family::Master, true),
        (constants::ODF_WEB, Family::Web, true),
        (constants::ODF_DATABASE, Family::Database, false),
    ] {
        let bytes = package(mimetype);
        let document = Package::from_bytes(&bytes).unwrap();
        assert_eq!(document.family(), family);
        assert_eq!(document.is_template(), template);
        assert_eq!(document.mimetype(), mimetype);
        assert!(document.content_xml().unwrap().contains("office:body"));
        assert!(document.odf_metadata().unwrap().is_none());
        assert_eq!(document.media_files().unwrap(), ["Pictures/pixel.png"]);
        assert_eq!(document.to_bytes(), bytes);
        assert_eq!(document.into_bytes(), bytes);
    }
}

#[test]
fn rejects_non_odf_missing_content_and_invalid_xml_bytes() {
    let mut writer = PackageWriter::new(litchi_odf_common::core::StreamingArchiveLimits::default());
    writer.set_mimetype("application/zip").unwrap();
    writer.add_file(constants::ODF_CONTENT, b"<x/>").unwrap();
    assert!(Package::from_bytes(&writer.finish_to_bytes().unwrap()).is_err());

    let mut writer = PackageWriter::new(litchi_odf_common::core::StreamingArchiveLimits::default());
    writer.set_mimetype(constants::ODF_DRAWING).unwrap();
    assert!(Package::from_bytes(&writer.finish_to_bytes().unwrap()).is_err());

    let mut writer = PackageWriter::new(litchi_odf_common::core::StreamingArchiveLimits::default());
    writer.set_mimetype(constants::ODF_CHART).unwrap();
    writer.add_file(constants::ODF_CONTENT, b"<x/>").unwrap();
    let package = writer.finish_to_bytes().unwrap();
    let invalid_xml = replace_zip_member_raw(&package, constants::ODF_CONTENT, &[0xff]);
    assert!(Package::from_bytes(&invalid_xml).is_err());
}

#[test]
fn opens_standard_and_odfdo_compatible_flat_documents_losslessly() {
    for (mimetype, body, family, extension) in [
        (constants::ODF_TEXT, "text", Family::Text, "fodt"),
        (constants::ODF_TEXT_TEMPLATE, "text", Family::Text, "fott"),
        (
            constants::ODF_SPREADSHEET,
            "spreadsheet",
            Family::Spreadsheet,
            "fods",
        ),
        (
            constants::ODF_PRESENTATION,
            "presentation",
            Family::Presentation,
            "fodp",
        ),
        (constants::ODF_DRAWING, "drawing", Family::Drawing, "fodg"),
        (constants::ODF_CHART, "chart", Family::Chart, "fodc"),
        (constants::ODF_FORMULA, "formula", Family::Formula, "fodf"),
        (constants::ODF_IMAGE, "image", Family::Image, "fodi"),
    ] {
        let xml = format!(
            r#"<?xml version="1.0"?><!-- keep --><o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" o:mimetype="{mimetype}" o:version="1.3"><o:body><o:{body}/></o:body></o:document>"#
        );
        let document = FlatDocument::from_bytes(xml.clone().into_bytes()).unwrap();
        assert_eq!(document.family(), family);
        assert_eq!(
            document.is_template(),
            mimetype == constants::ODF_TEXT_TEMPLATE
        );
        assert_eq!(document.mimetype(), mimetype);
        assert_eq!(document.extension(), extension);
        assert_eq!(document.xml(), xml);
        assert_eq!(document.to_bytes(), xml.as_bytes());
        assert_eq!(document.into_bytes(), xml.into_bytes());
    }
}

#[test]
fn flat_document_owned_and_reader_limits_share_exact_boundaries() {
    let xml = format!(
        r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" o:mimetype="{}"><o:body><o:text/></o:body></o:document>"#,
        constants::ODF_TEXT,
    );
    let exact = u64::try_from(xml.len()).unwrap();
    assert!(FlatDocument::from_bytes_with_limit(xml.as_bytes().to_vec(), exact).is_ok());
    assert!(FlatDocument::from_reader_with_limit(Cursor::new(xml.as_bytes()), exact).is_ok());

    let mut oversized = xml.as_bytes().to_vec();
    oversized.push(b'x');
    assert!(matches!(
        FlatDocument::from_bytes_with_limit(oversized.clone(), exact),
        Err(Error::ResourceLimit(_))
    ));
    assert!(matches!(
        FlatDocument::from_reader_with_limit(Cursor::new(oversized), exact),
        Err(Error::ResourceLimit(_))
    ));
    assert!(matches!(
        FlatDocument::from_bytes_with_limit(xml.into_bytes(), 0),
        Err(Error::InvalidFormat(_))
    ));
    assert!(matches!(
        FlatDocument::from_bytes_with_limit(
            b"<o:document/>".to_vec(),
            super::flat::HARD_MAX_FLAT_DOCUMENT_BYTES + 1,
        ),
        Err(Error::InvalidFormat(_))
    ));
}

#[test]
fn rejects_flat_mimetype_body_mismatch_and_incomplete_xml() {
    for xml in [
        r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" o:mimetype="application/vnd.oasis.opendocument.text"><o:body><o:spreadsheet/></o:body></o:document>"#,
        r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" o:mimetype="application/vnd.oasis.opendocument.text"><o:body><o:text/></o:body>"#,
        r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" o:mimetype="application/vnd.oasis.opendocument.text"><o:body><o:text/></o:body></o:document><o:document/>"#,
    ] {
        assert!(
            FlatDocument::from_bytes(xml.as_bytes().to_vec()).is_err(),
            "accepted invalid flat document {xml}"
        );
    }
}

#[test]
fn flat_document_exposes_namespace_aware_metadata() {
    let xml = br#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:d="http://purl.org/dc/elements/1.1/"
        o:mimetype="application/vnd.oasis.opendocument.text">
        <o:meta><d:title>A &amp; B</d:title></o:meta>
        <o:body><o:text/></o:body>
    </o:document>"#;
    let document = FlatDocument::from_bytes(xml.to_vec()).unwrap();
    assert_eq!(
        document.odf_metadata().unwrap().title.as_deref(),
        Some("A & B")
    );
    assert_eq!(document.metadata().unwrap().title.as_deref(), Some("A & B"));
}

#[test]
fn flat_document_accepts_entity_escaped_office_namespace_uri() {
    let xml = br#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:&#x31;.0" o:mimetype="application/vnd.oasis.opendocument.text"><o:body><o:text/></o:body></o:document>"#;
    let document = FlatDocument::from_bytes(xml.to_vec()).expect("escaped office URI is semantic");
    assert_eq!(document.family(), Family::Text);
    assert_eq!(document.as_bytes(), xml);
}

#[test]
fn flat_metadata_absence_preserves_namespace_and_value_checks() {
    let read = |meta: &str| {
        let xml = format!(
            r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:d="http://purl.org/dc/elements/1.1/" o:mimetype="application/vnd.oasis.opendocument.text">{meta}<o:body><o:text/></o:body></o:document>"#
        );
        FlatDocument::from_bytes(xml.into_bytes()).unwrap()
    };
    for (part, title) in [
        ("", None),
        ("<d:title>Outside</d:title>", None),
        ("<d:meta><d:title>Foreign</d:title></d:meta>", None),
        ("<o:meta ><d:title>Alias</d:title></o:meta >", Some("Alias")),
        (
            r#"<meta xmlns="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><d:title>Default</d:title></meta>"#,
            Some("Default"),
        ),
    ] {
        let document = read(part);
        assert_eq!(document.odf_metadata().unwrap().title.as_deref(), title);
        assert_eq!(document.metadata().unwrap().title.as_deref(), title);
    }
    let invalid = read(
        r#"<o:meta xmlns:m="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"><m:document-statistic m:page-count="bad"/></o:meta>"#,
    );
    assert!(invalid.metadata().is_err());
}

fn flat_test_context(memory: u64) -> (Budget, ExecutionContext) {
    let budget = Budget::root(
        "flat generic test",
        BudgetLimits::new(memory, 1 << 30, 1 << 30, 1_000_000, 4_096, 1_000_000_000),
    );
    let (_source, cancellation) = CancellationSource::pair();
    let execution = ExecutionLimits::new(
        NonZeroUsize::new(1).unwrap(),
        NonZeroUsize::new(1).unwrap(),
        NonZeroU64::new(memory.max(1)).unwrap(),
        0,
    )
    .unwrap();
    let context = ExecutionContext::new(budget.clone(), cancellation, execution);
    (budget, context)
}

#[test]
fn flat_validation_releases_unused_event_charges_on_success_and_failure() {
    use super::codec::{
        validate_flat_document_with_context, validate_flat_document_with_private_context,
    };
    let root = r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><o:body><o:text>"#;
    for ending in ["</o:text></o:body></o:document>", "<unbound:element/>"] {
        let xml = format!("{root}{}{ending}", "<p>Text</p>".repeat(300));
        let limits = crate::core::XmlStreamLimits::owner_default_value();
        let (a, shared) = flat_test_context(1 << 20);
        let (b, private) = flat_test_context(1 << 20);
        let exact = validate_flat_document_with_context(&xml, Family::Text, &shared, limits);
        let leased =
            validate_flat_document_with_private_context(&xml, Family::Text, &private, limits);
        assert_eq!(exact.is_ok(), ending.starts_with("</"));
        assert_eq!(
            exact.map_err(|e| e.to_string()),
            leased.map_err(|e| e.to_string())
        );
        for resource in [Resource::Work, Resource::Objects, Resource::Depth] {
            assert_eq!(a.used(resource), b.used(resource));
        }
    }
}

struct CountingReader {
    bytes: Vec<u8>,
    reads: usize,
}

impl Read for CountingReader {
    fn read(&mut self, output: &mut [u8]) -> std::io::Result<usize> {
        self.reads = self.reads.saturating_add(1);
        let amount = output.len().min(self.bytes.len());
        output[..amount].copy_from_slice(&self.bytes[..amount]);
        self.bytes.drain(..amount);
        Ok(amount)
    }
}

#[test]
fn flat_reader_admits_input_incrementally_before_full_stream_consumption() {
    let input_limit = 8 * 1024_u64;
    let budget = Budget::root(
        "flat incremental reader test",
        BudgetLimits::new(
            1 << 30,
            input_limit,
            1 << 30,
            1_000_000,
            4_096,
            1_000_000_000,
        ),
    );
    let (_source, cancellation) = CancellationSource::pair();
    let execution = ExecutionLimits::new(
        NonZeroUsize::new(1).unwrap(),
        NonZeroUsize::new(1).unwrap(),
        NonZeroU64::new(1 << 30).unwrap(),
        0,
    )
    .unwrap();
    let context = ExecutionContext::new(budget.clone(), cancellation, execution);
    let mut reader = CountingReader {
        bytes: vec![b'x'; 64 * 1024],
        reads: 0,
    };
    let result = FlatDocument::from_reader_with_limit_and_context(&mut reader, 1 << 20, context);
    assert!(matches!(
        result,
        Err(Error::ResourceLimit(limit)) if limit.resource == Resource::InputBytes
    ));
    assert_eq!(reader.reads, 2);
    assert_eq!(budget.used(Resource::InputBytes), input_limit);
    assert!(
        !reader.bytes.is_empty(),
        "reader input must not be consumed past the first bounded refusal"
    );
}

#[test]
fn flat_reader_charges_old_and_new_allocations_during_large_growth() {
    let input = vec![b'x'; 72 * 1024];
    let maximum = u64::try_from(input.len()).unwrap();
    let (probe_budget, probe_context) = flat_test_context(u64::MAX);
    let (probe_bytes, probe_memory) =
        super::flat::read_flat_input(Cursor::new(input.clone()), maximum, &probe_context)
            .expect("probe input read");
    assert_eq!(probe_bytes.len(), input.len());
    assert!(probe_bytes.capacity() > 64 * 1024);
    let retained_capacity = probe_budget.used(Resource::Memory);
    assert_eq!(
        retained_capacity,
        u64::try_from(probe_bytes.capacity()).unwrap()
    );
    drop(probe_memory);
    assert_eq!(probe_budget.used(Resource::Memory), 0);

    // The first growth keeps the 64 KiB initial allocation live while the
    // larger destination is allocated. One byte below that measured peak
    // must refuse before the replacement allocation can be admitted.
    let initial_capacity = u64::try_from(64 * 1024).unwrap();
    let exact_peak = initial_capacity
        .checked_add(retained_capacity)
        .expect("test peak fits in u64");
    let (exact_budget, exact_context) = flat_test_context(exact_peak);
    let (exact_bytes, exact_memory) =
        super::flat::read_flat_input(Cursor::new(input.clone()), maximum, &exact_context)
            .expect("exact old-plus-new peak must admit");
    assert_eq!(exact_bytes.len(), input.len());
    drop(exact_memory);
    assert_eq!(exact_budget.used(Resource::Memory), 0);

    let (_under_budget, under_context) = flat_test_context(exact_peak - 1);
    assert!(matches!(
        super::flat::read_flat_input(Cursor::new(input), maximum, &under_context),
        Err(Error::ResourceLimit(limit)) if limit.resource == Resource::Memory
    ));
}

#[test]
fn flat_snapshot_requires_and_retains_exact_source_memory() {
    let xml = format!(
        r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:h="http://www.w3.org/1999/xhtml" xmlns:dc="http://purl.org/dc/elements/1.1/" o:mimetype="{}"><o:body><o:text><t:p>Alpha</t:p></o:text></o:body></o:document>"#,
        constants::ODF_TEXT,
    );
    let source_len = u64::try_from(xml.len()).unwrap();
    let bytes = xml.into_bytes();
    let source_capacity = u64::try_from(bytes.capacity()).unwrap();
    let maximum = source_len + 256;
    let (_zero_budget, zero_context) = flat_test_context(0);
    assert!(matches!(
        FlatDocument::from_bytes_with_limit_and_context(
            bytes.clone(),
            maximum,
            zero_context,
        ),
        Err(Error::ResourceLimit(limit)) if limit.resource == Resource::Memory
    ));
    let (budget, context) = flat_test_context(source_capacity);
    let document =
        FlatDocument::from_bytes_with_limit_and_context(bytes, maximum, context).unwrap();
    assert_eq!(budget.used(Resource::Memory), source_capacity);
    drop(document);
    assert_eq!(budget.used(Resource::Memory), 0);
}

#[test]
fn flat_mutation_refusal_keeps_source_reservation_and_bytes() {
    let xml = format!(
        r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:h="http://www.w3.org/1999/xhtml" xmlns:dc="http://purl.org/dc/elements/1.1/" o:mimetype="{}"><o:body><o:text><t:p>Alpha</t:p></o:text></o:body></o:document>"#,
        constants::ODF_TEXT,
    );
    let source_len = u64::try_from(xml.len()).unwrap();
    let bytes = xml.into_bytes();
    let source_capacity = u64::try_from(bytes.capacity()).unwrap();
    let maximum = source_len + 256;
    let (budget, context) = flat_test_context(source_capacity);
    let mut document =
        FlatDocument::from_bytes_with_limit_and_context(bytes, maximum, context).unwrap();
    let before = document.to_bytes();
    let error = document
        .set_paragraph_rdfa(
            Position::new(0),
            &crate::RdfaAttributes {
                about: Some("#changed".to_string()),
                property: Some("dc:title".to_string()),
                ..crate::RdfaAttributes::default()
            },
        )
        .expect_err("source-only memory budget must refuse before candidate allocation");
    assert!(matches!(error, Error::ResourceLimit(limit) if limit.resource == Resource::Memory));
    assert_eq!(document.as_bytes(), before.as_slice());
    assert_eq!(budget.used(Resource::Memory), source_capacity);
}

#[test]
fn flat_mutations_retain_only_the_new_candidate_and_ignore_large_output_cap() {
    let xml = format!(
        r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:h="http://www.w3.org/1999/xhtml" xmlns:dc="http://purl.org/dc/elements/1.1/" o:mimetype="{}"><o:body><o:text><t:p>Alpha</t:p></o:text></o:body></o:document>"#,
        constants::ODF_TEXT,
    );
    let maximum = super::flat::HARD_MAX_FLAT_DOCUMENT_BYTES;
    let (budget, context) = flat_test_context(1 << 20);
    let mut document =
        FlatDocument::from_bytes_with_limit_and_context(xml.into_bytes(), maximum, context)
            .unwrap();
    document
        .set_paragraph_rdfa(
            Position::new(0),
            &crate::RdfaAttributes {
                about: Some("#changed".to_string()),
                property: Some("dc:title".to_string()),
                ..crate::RdfaAttributes::default()
            },
        )
        .expect("exact aggregate reservation must admit the edit");
    assert!(document.xml().contains("xhtml:about"));
    assert_eq!(
        budget.used(Resource::Memory),
        u64::try_from(document.xml.capacity()).unwrap()
    );
}

#[test]
fn flat_mutation_noop_keeps_source_usage_unchanged() {
    let xml = format!(
        r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" o:mimetype="{}"><o:body><o:text><t:p>Alpha</t:p></o:text></o:body></o:document>"#,
        constants::ODF_TEXT,
    );
    let source_len = u64::try_from(xml.len()).unwrap();
    let bytes = xml.into_bytes();
    let source_capacity = u64::try_from(bytes.capacity()).unwrap();
    let (budget, context) = flat_test_context(1 << 20);
    let mut document =
        FlatDocument::from_bytes_with_limit_and_context(bytes, source_len + 1, context).unwrap();
    let before = document.to_bytes();
    document
        .set_paragraph_rdfa(Position::new(0), &crate::RdfaAttributes::default())
        .expect("equivalent RDFa must be an atomic no-op");
    assert_eq!(document.to_bytes(), before);
    assert_eq!(budget.used(Resource::Memory), source_capacity);
}

#[test]
fn flat_variable_declarations_expand_replace_and_remove_atomically() {
    let xml = format!(
        r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" o:mimetype="{}"><o:body><o:text/></o:body></o:document>"#,
        constants::ODF_TEXT,
    );
    let mut document = FlatDocument::from_bytes(xml.into_bytes()).unwrap();
    let scope = crate::variable_declaration::Scope::Body(crate::variable_declaration::Body::Text);
    let first = crate::variable_declaration::Group {
        kind: crate::variable_declaration::Kind::Simple,
        part: crate::variable_declaration::Part::Flat,
        scope: scope.clone(),
        declarations: vec![crate::variable_declaration::Declaration::Simple {
            name: "counter".to_string(),
            value_type: crate::variable_declaration::ValueType::Float,
        }],
    };
    assert!(
        document
            .set_variable_declaration_group(&first)
            .unwrap()
            .is_none()
    );
    assert!(document.xml().contains("<o:text><text:variable-decls"));
    assert!(
        document
            .variable_declarations()
            .unwrap()
            .find(crate::variable_declaration::Kind::Simple, "counter")
            .is_some()
    );

    let second = crate::variable_declaration::Group {
        declarations: vec![crate::variable_declaration::Declaration::Simple {
            name: "replacement".to_string(),
            value_type: crate::variable_declaration::ValueType::String,
        }],
        ..first.clone()
    };
    assert_eq!(
        document.set_variable_declaration_group(&second).unwrap(),
        Some(first.clone()),
    );
    assert!(
        document
            .variable_declarations()
            .unwrap()
            .find(crate::variable_declaration::Kind::Simple, "replacement")
            .is_some()
    );
    assert_eq!(
        document
            .remove_variable_declaration_group(&scope, crate::variable_declaration::Kind::Simple)
            .unwrap(),
        Some(second),
    );
    assert!(document.variable_declarations().unwrap().groups.is_empty());
}

#[cfg(windows)]
#[test]
fn flat_document_save_replaces_a_windows_destination_atomically() {
    let directory = tempfile::tempdir().expect("temporary directory");
    let destination = directory.path().join("template.fott");
    let xml = format!(
        r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" o:mimetype="{}"><o:body><o:text/></o:body></o:document>"#,
        constants::ODF_TEXT_TEMPLATE,
    );
    let document = FlatDocument::from_bytes(xml.into_bytes()).expect("template opens");

    document.save(&destination).expect("Windows atomic save");

    assert_eq!(
        std::fs::read(destination).expect("saved template"),
        document.as_bytes()
    );
}

/// Runs `run` over the XML envelope orderings built around one root element
/// and compares each `label => outcome` line with the frozen expectation.
fn assert_envelope_matrix(
    open: &str,
    close: &str,
    empty: &str,
    expected: &[&str],
    run: impl Fn(&str) -> String,
) {
    const DECL: &str = r#"<?xml version="1.0" encoding="UTF-8"?>"#;
    let doc = format!("{open}{close}");
    let rows = [
        ("empty input", String::new()),
        ("whitespace only", " \n".to_owned()),
        ("declaration only", DECL.to_owned()),
        ("empty-element root", empty.to_owned()),
        ("start and end root", doc.clone()),
        ("declaration then root", format!("{DECL}{doc}")),
        ("declaration, whitespace, root", format!("{DECL}\n{doc}")),
        ("root then whitespace", format!("{doc}\n ")),
        ("root then comment", format!("{doc}<!--c-->")),
        ("root then PI", format!("{doc}<?pi x?>")),
        ("root then text", format!("{doc}text")),
        ("root then second root", format!("{doc}{doc}")),
        (
            "root then foreign start",
            format!("{doc}<foreign></foreign>"),
        ),
        ("root then foreign empty", format!("{doc}<foreign/>")),
        (
            "empty-element root then second root",
            format!("{empty}{doc}"),
        ),
        ("empty-element root then text", format!("{empty}text")),
        ("declaration after root", format!("{doc}{DECL}")),
        ("two declarations", format!("{DECL}{DECL}{doc}")),
        ("comment before declaration", format!("<!--c-->{DECL}{doc}")),
        ("comment before root", format!("<!--c-->{doc}")),
        ("PI before root", format!("<?pi x?>{doc}")),
        ("text before root", format!("text{doc}")),
        ("whitespace before declaration", format!(" {DECL}{doc}")),
        ("unterminated root", open.to_owned()),
        ("stray end tag", format!("{doc}</stray>")),
        ("DOCTYPE", format!("{DECL}<!DOCTYPE r>{doc}")),
        ("DOCTYPE after root", format!("{doc}<!DOCTYPE r>")),
        ("top-level CDATA", format!("<![CDATA[x]]>{doc}")),
        ("CDATA after root", format!("{doc}<![CDATA[x]]>")),
        ("entity reference before root", format!("&amp;{doc}")),
        ("entity reference after root", format!("{doc}&amp;")),
    ];
    let actual: Vec<String> = rows
        .iter()
        .map(|(label, xml)| format!("{label} => {}", run(xml)))
        .collect();
    let listing: Vec<String> = actual.iter().map(|line| format!("{line:?},")).collect();
    assert!(
        actual
            .iter()
            .map(String::as_str)
            .eq(expected.iter().copied()),
        "actual envelope matrix:\n{}",
        listing.join("\n")
    );
}

#[test]
fn flat_document_envelope_matrix() {
    let root = "office:document xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\"";
    assert_envelope_matrix(
        &format!("<{root}><office:body><office:text></office:text></office:body>"),
        "</office:document>",
        &format!("<{root}/>"),
        &[
            "empty input => InvalidFormat(\"flat OpenDocument is missing its complete family-specific body\")",
            "whitespace only => InvalidFormat(\"flat OpenDocument is missing its complete family-specific body\")",
            "declaration only => InvalidFormat(\"flat OpenDocument is missing its complete family-specific body\")",
            "empty-element root => InvalidFormat(\"flat OpenDocument root cannot be empty\")",
            "start and end root => Ok(())",
            "declaration then root => Ok(())",
            "declaration, whitespace, root => Ok(())",
            "root then whitespace => Ok(())",
            "root then comment => Ok(())",
            "root then PI => Ok(())",
            "root then text => InvalidFormat(\"text is not allowed outside the flat OpenDocument root\")",
            "root then second root => InvalidFormat(\"flat OpenDocument must contain one office:document root\")",
            "root then foreign start => InvalidFormat(\"flat OpenDocument must contain one office:document root\")",
            "root then foreign empty => InvalidFormat(\"flat OpenDocument root cannot be empty\")",
            "empty-element root then second root => InvalidFormat(\"flat OpenDocument root cannot be empty\")",
            "empty-element root then text => InvalidFormat(\"flat OpenDocument root cannot be empty\")",
            "declaration after root => Ok(())",
            "two declarations => Ok(())",
            "comment before declaration => Ok(())",
            "comment before root => Ok(())",
            "PI before root => Ok(())",
            "text before root => InvalidFormat(\"text is not allowed outside the flat OpenDocument root\")",
            "whitespace before declaration => Ok(())",
            "unterminated root => InvalidFormat(\"flat OpenDocument is missing its complete family-specific body\")",
            "stray end tag => InvalidFormat(\"invalid flat OpenDocument XML: XML parsing error: ill-formed document: close tag `</stray>` does not match any open tag\")",
            "DOCTYPE => Ok(())",
            "DOCTYPE after root => Ok(())",
            "top-level CDATA => InvalidFormat(\"content is not allowed outside the flat OpenDocument root\")",
            "CDATA after root => InvalidFormat(\"content is not allowed outside the flat OpenDocument root\")",
            "entity reference before root => InvalidFormat(\"content is not allowed outside the flat OpenDocument root\")",
            "entity reference after root => InvalidFormat(\"content is not allowed outside the flat OpenDocument root\")",
        ],
        |xml| match super::codec::validate_flat_document_with_context(
            xml,
            Family::Text,
            &flat_test_context(1 << 20).1,
            crate::core::XmlStreamLimits::owner_default_value(),
        ) {
            Ok(value) => format!("Ok({value:?})"),
            Err(error) => format!("{error:?}"),
        },
    );
}
