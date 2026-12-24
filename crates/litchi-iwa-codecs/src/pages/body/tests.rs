use buffa::DecodeOptions as BuffaOptions;
use buffa::Message as _;
use litchi_iwa_protos::buffa_pages_body_generated::LitchiIwaProjection as projection;

use super::*;
use litchi_iwa_protos::{tp, tsp, tswp};

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(
        source.len().max(1),
        64,
        source.len().saturating_mul(8).max(1),
        8,
    )
}

fn reference(identifier: u64) -> tsp::Reference {
    tsp::Reference {
        identifier,
        deprecated_type: Some(-7),
        deprecated_is_external: Some(false),
    }
}

fn length_delimited(field: u32, payload: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    let mut tag = u64::from(field) << 3 | 2;
    while tag >= 0x80 {
        output.push((tag as u8 & 0x7f) | 0x80);
        tag >>= 7;
    }
    output.push(tag as u8);
    let mut length = u64::try_from(payload.len()).expect("test payload length");
    while length >= 0x80 {
        output.push((length as u8 & 0x7f) | 0x80);
        length >>= 7;
    }
    output.push(length as u8);
    output.extend_from_slice(payload);
    output
}

fn minimal_document(body: Option<&[u8]>, section: Option<&[u8]>) -> Vec<u8> {
    let mut output = Vec::new();
    if let Some(reference) = body {
        output.extend(length_delimited(DOCUMENT_BODY_STORAGE_FIELD, reference));
    }
    if let Some(reference) = section {
        output.extend(length_delimited(DOCUMENT_INITIAL_SECTION_FIELD, reference));
    }
    output.extend([0x7a, 0x00]);
    output
}

fn root_super(language: Option<&[u8]>) -> Vec<u8> {
    let mut tsa = length_delimited(DOCUMENT_SUPER_SUPER_FIELD, &[]);
    if let Some(language) = language {
        tsa.extend(length_delimited(DOCUMENT_LANGUAGE_FIELD, language));
    }
    length_delimited(DOCUMENT_SUPER_FIELD, &tsa)
}

fn root_reference(field: u32, identifier: u8) -> Vec<u8> {
    length_delimited(field, &[0x08, identifier])
}

fn fixed32(field: u32, value: f32) -> Vec<u8> {
    let tag = field << 3 | 5;
    let mut output = Vec::new();
    let mut tag = u64::from(tag);
    while tag >= 0x80 {
        output.push((tag as u8 & 0x7f) | 0x80);
        tag >>= 7;
    }
    output.push(tag as u8);
    output.extend(value.to_le_bytes());
    output
}

#[test]
fn canonical_native_document_matches_the_strict_projection()
-> Result<(), Box<dyn std::error::Error>> {
    let source = tp::DocumentArchive {
        body_storage: Some(reference(42)),
        section: Some(reference(99)),
        stylesheet: Some(reference(7)),
        ..tp::DocumentArchive::default()
    }
    .encode_to_vec();
    let snapshot = decode_document_body(&source, options(&source))?;
    assert_eq!(
        snapshot.body_storage().map(ReferenceSnapshot::identifier),
        NonZeroU64::new(42)
    );
    let initial = snapshot.initial_section().expect("initial section");
    assert_eq!(initial.identifier(), NonZeroU64::new(99).expect("non-zero"));
    assert_eq!(initial.deprecated_type(), Some(-7));
    assert_eq!(initial.deprecated_is_external(), Some(false));
    Ok(())
}

#[test]
fn canonical_root_projection_borrows_and_streams_host_facts()
-> Result<(), Box<dyn std::error::Error>> {
    let mut source = root_super(Some(b"en-US"));
    source.extend(root_reference(DOCUMENT_FLOATING_DRAWABLES_FIELD, 42));
    source.extend(root_reference(DOCUMENT_THEME_FIELD, 43));
    source.extend(root_reference(DOCUMENT_DRAWABLES_ZORDER_FIELD, 44));
    source.extend(fixed32(DOCUMENT_LEFT_MARGIN_FIELD, 12.5));
    source.extend(root_reference(DOCUMENT_PAGE_TEMPLATES_FIELD, 45));
    source.extend(root_reference(DOCUMENT_PAGE_TEMPLATES_FIELD, 46));

    let root = decode_document_root(&source, options(&source))?;
    assert_eq!(root.raw(), source.as_slice());
    assert_eq!(
        root.floating_drawables().map(ReferenceSnapshot::identifier),
        NonZeroU64::new(42)
    );
    assert_eq!(
        root.theme().map(ReferenceSnapshot::identifier),
        NonZeroU64::new(43)
    );
    assert_eq!(
        root.drawables_zorder().map(ReferenceSnapshot::identifier),
        NonZeroU64::new(44)
    );
    assert_eq!(root.left_margin(), Some(12.5));
    assert_eq!(root.document_language(), Some("en-US"));
    assert_eq!(root.page_template_count(), 2);
    let templates = root.page_templates().collect::<Result<Vec<_>, _>>()?;
    assert_eq!(
        templates
            .iter()
            .map(|reference| reference.identifier().get())
            .collect::<Vec<_>>(),
        [45, 46]
    );
    let language = root.document_language().expect("language");
    assert!(language.as_ptr() >= source.as_ptr());
    assert!(language.as_ptr() < source.as_ptr().wrapping_add(source.len()));
    Ok(())
}

#[test]
fn root_projection_rejects_missing_nested_super_and_singular_duplicates() {
    let source: [u8; 0] = [];
    assert_eq!(
        decode_document_root(&source, options(&source))
            .expect_err("missing root super")
            .missing_required_field(),
        Some("TP.DocumentArchive.super")
    );

    let source = [root_super(None), root_super(None)].concat();
    assert_eq!(
        decode_document_root(&source, options(&source))
            .expect_err("duplicate root super")
            .duplicate_singular_field(),
        Some("TP.DocumentArchive.super")
    );

    let source = [0x7a, 0x00];
    let error =
        decode_document_root(&source, options(&source)).expect_err("missing nested TSA super");
    assert_eq!(
        error.missing_required_field(),
        Some("TSA.DocumentArchive.super")
    );

    let mut source = length_delimited(DOCUMENT_SUPER_FIELD, &[]);
    source.extend(root_reference(DOCUMENT_THEME_FIELD, 1));
    let error = decode_document_root(&source, options(&source)).expect_err("missing TSA super");
    assert_eq!(
        error.missing_required_field(),
        Some("TSA.DocumentArchive.super")
    );

    let mut source = root_super(None);
    source.extend(root_reference(DOCUMENT_THEME_FIELD, 1));
    source.extend(root_reference(DOCUMENT_THEME_FIELD, 2));
    let error = decode_document_root(&source, options(&source)).expect_err("duplicate theme");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TP.DocumentArchive.theme")
    );

    let mut source = root_super(None);
    source.extend(fixed32(DOCUMENT_LEFT_MARGIN_FIELD, 1.0));
    source.extend(fixed32(DOCUMENT_LEFT_MARGIN_FIELD, 2.0));
    let error = decode_document_root(&source, options(&source)).expect_err("duplicate margin");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TP.DocumentArchive.left_margin")
    );
}

#[test]
fn root_projection_rejects_bad_reference_wire_values_and_language() {
    let mut source = root_super(None);
    source.extend(length_delimited(DOCUMENT_THEME_FIELD, &[0x08, 0x00]));
    let error = decode_document_root(&source, options(&source)).expect_err("zero theme");
    assert_eq!(
        error.zero_identifier_field(),
        Some("TSP.Reference.identifier")
    );

    let mut source = root_super(None);
    source.extend(length_delimited(DOCUMENT_THEME_FIELD, &[0x0a, 0x01, 0x01]));
    assert!(decode_document_root(&source, options(&source)).is_err());

    let source = root_super(Some(&[0xff]));
    let error = decode_document_root(&source, options(&source)).expect_err("invalid language");
    assert!(matches!(error.kind, DecodeErrorKind::Wire(_)));

    let mut source = root_super(None);
    source.extend([0x80, 0x02, 0x00]);
    assert!(decode_document_root(&source, options(&source)).is_err());
}

#[test]
fn root_projection_applies_finite_field_and_work_limits() {
    let mut source = root_super(None);
    source.extend(root_reference(DOCUMENT_THEME_FIELD, 1));
    assert!(
        decode_document_root(&source, DecodeOptions::new(source.len(), 0, usize::MAX, 8)).is_err()
    );
    assert!(decode_document_root(&source, DecodeOptions::new(source.len(), 64, 1, 8)).is_err());
    assert!(
        decode_document_root(&source, DecodeOptions::new(source.len(), 64, usize::MAX, 0)).is_err()
    );
}

#[test]
fn canonical_native_boundary_matches_the_strict_projection()
-> Result<(), Box<dyn std::error::Error>> {
    let source = tswp::object_attribute_table::ObjectAttribute {
        character_index: 65_535,
        object: Some(reference(u64::MAX)),
    }
    .encode_to_vec();
    let snapshot = decode_section_boundary(&source, options(&source))?;
    assert_eq!(snapshot.character_index(), 65_535);
    assert_eq!(
        snapshot.section().map(ReferenceSnapshot::identifier),
        NonZeroU64::new(u64::MAX)
    );
    Ok(())
}

#[test]
fn optional_root_and_boundary_references_preserve_absence() -> Result<(), Box<dyn std::error::Error>>
{
    let document = [0x7a, 0x00];
    assert_eq!(
        decode_document_body(&document, options(&document))?,
        DocumentBodySnapshot {
            body_storage: None,
            initial_section: None,
        }
    );
    let boundary = [0x08, 0x00];
    assert_eq!(
        decode_section_boundary(&boundary, options(&boundary))?,
        SectionBoundarySnapshot {
            character_index: 0,
            section: None,
        }
    );
    Ok(())
}

#[test]
fn opaque_super_payload_is_never_decoded() -> Result<(), Box<dyn std::error::Error>> {
    let source = [0x7a, 0x01, 0xff, 0x22, 0x02, 0x08, 0x2a];
    assert_eq!(
        decode_document_body(&source, options(&source))?
            .body_storage()
            .map(ReferenceSnapshot::identifier),
        NonZeroU64::new(42)
    );
    Ok(())
}

#[test]
fn required_outer_and_nested_fields_are_enforced() {
    let source = [0x22, 0x02, 0x08, 0x2a];
    let error = decode_document_body(&source, options(&source)).expect_err("missing super");
    assert_eq!(
        error.missing_required_field(),
        Some("TP.DocumentArchive.super")
    );

    let source = minimal_document(Some(&[]), None);
    let error = decode_document_body(&source, options(&source)).expect_err("missing id");
    assert_eq!(
        error.missing_required_field(),
        Some("TSP.Reference.identifier")
    );

    let source: [u8; 0] = [];
    let error = decode_section_boundary(&source, options(&source)).expect_err("missing index");
    assert_eq!(
        error.missing_required_field(),
        Some("TSWP.ObjectAttributeTable.ObjectAttribute.character_index")
    );
}

#[test]
fn zero_identifiers_are_rejected_in_every_reference_position() {
    let zero = [0x08, 0x00];
    let document = minimal_document(Some(&zero), None);
    let error = decode_document_body(&document, options(&document)).expect_err("zero body");
    assert_eq!(
        error.zero_identifier_field(),
        Some("TSP.Reference.identifier")
    );

    let boundary = [0x08, 0x00, 0x12, 0x02, 0x08, 0x00];
    let error = decode_section_boundary(&boundary, options(&boundary)).expect_err("zero section");
    assert_eq!(
        error.zero_identifier_field(),
        Some("TSP.Reference.identifier")
    );
}

#[test]
fn singular_duplicates_are_rejected_before_buffa_last_one_wins() {
    let mut document = minimal_document(Some(&[0x08, 0x01]), None);
    document.splice(4..4, [0x22, 0x02, 0x08, 0x02]);
    let error = decode_document_body(&document, options(&document)).expect_err("duplicate body");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TP.DocumentArchive.body_storage")
    );

    let nested_duplicate = [0x08, 0x01, 0x08, 0x02];
    let document = minimal_document(Some(&nested_duplicate), None);
    let error = decode_document_body(&document, options(&document)).expect_err("duplicate id");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSP.Reference.identifier")
    );
}

#[test]
fn every_known_singular_scope_rejects_duplicates() {
    let cases: [(Vec<u8>, &str, bool); 6] = [
        (
            [
                length_delimited(DOCUMENT_INITIAL_SECTION_FIELD, &[0x08, 0x01]),
                length_delimited(DOCUMENT_INITIAL_SECTION_FIELD, &[0x08, 0x02]),
                vec![0x7a, 0x00],
            ]
            .concat(),
            "TP.DocumentArchive.section",
            true,
        ),
        (
            [vec![0x7a, 0x00], vec![0x7a, 0x00]].concat(),
            "TP.DocumentArchive.super",
            true,
        ),
        (
            minimal_document(Some(&[0x08, 0x01, 0x10, 0x07, 0x10, 0x08]), None),
            "TSP.Reference.deprecated_type",
            true,
        ),
        (
            minimal_document(Some(&[0x08, 0x01, 0x18, 0x00, 0x18, 0x01]), None),
            "TSP.Reference.deprecated_is_external",
            true,
        ),
        (
            vec![0x08, 0x00, 0x08, 0x01],
            "TSWP.ObjectAttributeTable.ObjectAttribute.character_index",
            false,
        ),
        (
            vec![0x08, 0x00, 0x12, 0x02, 0x08, 0x01, 0x12, 0x02, 0x08, 0x02],
            "TSWP.ObjectAttributeTable.ObjectAttribute.object",
            false,
        ),
    ];
    for (source, expected, document) in cases {
        let result = if document {
            decode_document_body(&source, options(&source)).map(|_snapshot| ())
        } else {
            decode_section_boundary(&source, options(&source)).map(|_snapshot| ())
        };
        let Err(error) = result else {
            panic!("{expected} duplicate must fail");
        };
        assert_eq!(error.duplicate_singular_field(), Some(expected));
    }
}

#[test]
fn malformed_body_footnote_corpus_cases_remain_rejected() {
    #[derive(Clone, Copy)]
    enum ExpectedError {
        Missing(&'static str),
        Duplicate(&'static str),
        Noncanonical(&'static str),
        Wire,
    }

    let assert_error = |result: Result<(), DecodeError>, expected: ExpectedError| {
        let error = result.expect_err("malformed corpus case must fail");
        match expected {
            ExpectedError::Missing(field) => {
                assert_eq!(error.missing_required_field(), Some(field));
            },
            ExpectedError::Duplicate(field) => {
                assert_eq!(error.duplicate_singular_field(), Some(field));
            },
            ExpectedError::Noncanonical(reason) => {
                assert_eq!(error.noncanonical_reason(), Some(reason));
            },
            ExpectedError::Wire => {
                assert!(matches!(&error.kind, DecodeErrorKind::Wire(_)));
            },
        }
    };

    let document_cases: [(&[u8], ExpectedError); 4] = [
        (
            &[0x22, 0x04, 0x08, 0x01, 0x08, 0x02, 0x7a, 0x00],
            ExpectedError::Duplicate("TSP.Reference.identifier"),
        ),
        (
            &[0x22, 0x00, 0x7a, 0x00],
            ExpectedError::Missing("TSP.Reference.identifier"),
        ),
        (
            &[0x22, 0x03, 0x08, 0x80, 0x00, 0x7a, 0x00],
            ExpectedError::Noncanonical("protobuf varint value"),
        ),
        (&[0x22, 0x02, 0x0a, 0x00, 0x7a, 0x00], ExpectedError::Wire),
    ];
    for (source, expected) in document_cases {
        assert_error(
            decode_document_body(source, options(source)).map(|_| ()),
            expected,
        );
    }

    let boundary_cases: [(&[u8], ExpectedError); 4] = [
        (
            &[0x08, 0x01, 0x12, 0x02, 0x08, 0x01, 0x12, 0x02, 0x08, 0x02],
            ExpectedError::Duplicate("TSWP.ObjectAttributeTable.ObjectAttribute.object"),
        ),
        (
            &[0x12, 0x02, 0x08, 0x01],
            ExpectedError::Missing("TSWP.ObjectAttributeTable.ObjectAttribute.character_index"),
        ),
        (
            &[0x08, 0x01, 0x12, 0x00],
            ExpectedError::Missing("TSP.Reference.identifier"),
        ),
        (&[0x08, 0x01, 0x12, 0x02, 0x0a, 0x00], ExpectedError::Wire),
    ];
    for (source, expected) in boundary_cases {
        assert_error(
            decode_section_boundary(source, options(source)).map(|_| ()),
            expected,
        );
    }
}

#[test]
fn malformed_deferred_reference_is_forced() {
    let source = [0x22, 0x01, 0x08, 0x7a, 0x00];
    let direct: projection::PagesDocumentBodyArchiveLazyView<'_> = BuffaOptions::new()
        .with_unknown_field_limit(source.len())
        .decode_lazy_view(&source)
        .expect("outer lazy view");
    assert!(direct.body_storage.get().is_err());
    assert!(decode_document_body(&source, options(&source)).is_err());
}

#[test]
fn wrong_wire_types_are_rejected() {
    let root_wrong_wire = [0x20, 0x2a, 0x7a, 0x00];
    assert!(decode_document_body(&root_wrong_wire, options(&root_wrong_wire)).is_err());

    let nested_wrong_wire = minimal_document(Some(&[0x0a, 0x00]), None);
    assert!(decode_document_body(&nested_wrong_wire, options(&nested_wrong_wire)).is_err());

    let boundary_wrong_wire = [0x0a, 0x00];
    assert!(decode_section_boundary(&boundary_wrong_wire, options(&boundary_wrong_wire)).is_err());

    let deprecated_type_wrong_wire = minimal_document(Some(&[0x08, 0x01, 0x12, 0x00]), None);
    assert!(
        decode_document_body(
            &deprecated_type_wrong_wire,
            options(&deprecated_type_wrong_wire)
        )
        .is_err()
    );

    let deprecated_bool_wrong_wire = minimal_document(Some(&[0x08, 0x01, 0x1a, 0x00]), None);
    assert!(
        decode_document_body(
            &deprecated_bool_wrong_wire,
            options(&deprecated_bool_wrong_wire)
        )
        .is_err()
    );
}

#[test]
fn boundary_character_index_rejects_values_above_u32() {
    let source = [0x08, 0x80, 0x80, 0x80, 0x80, 0x10];
    assert_eq!(
        decode_section_boundary(&source, options(&source))
            .expect_err("oversized uint32")
            .noncanonical_reason(),
        Some("uint32 scalar exceeds u32")
    );
}

#[test]
fn noncanonical_keys_lengths_varints_int32_and_bools_are_rejected() {
    let overlong_key = [0xa2, 0x00, 0x02, 0x08, 0x2a, 0x7a, 0x00];
    assert_eq!(
        decode_document_body(&overlong_key, options(&overlong_key))
            .expect_err("overlong key")
            .noncanonical_reason(),
        Some("protobuf field key")
    );

    let overlong_length = [0x22, 0x82, 0x00, 0x08, 0x2a, 0x7a, 0x00];
    assert_eq!(
        decode_document_body(&overlong_length, options(&overlong_length))
            .expect_err("overlong length")
            .noncanonical_reason(),
        Some("length-delimited size")
    );

    let overlong_identifier = minimal_document(Some(&[0x08, 0xaa, 0x00]), None);
    assert_eq!(
        decode_document_body(&overlong_identifier, options(&overlong_identifier))
            .expect_err("overlong value")
            .noncanonical_reason(),
        Some("protobuf varint value")
    );

    let bad_int32 = minimal_document(
        Some(&[0x08, 0x01, 0x10, 0x80, 0x80, 0x80, 0x80, 0x08]),
        None,
    );
    assert_eq!(
        decode_document_body(&bad_int32, options(&bad_int32))
            .expect_err("bad int32")
            .noncanonical_reason(),
        Some("int32 scalar is not a sign-extended 32-bit value")
    );

    let bad_bool = minimal_document(Some(&[0x08, 0x01, 0x18, 0x02]), None);
    assert_eq!(
        decode_document_body(&bad_bool, options(&bad_bool))
            .expect_err("bad bool")
            .noncanonical_reason(),
        Some("bool scalar is not zero or one")
    );
}

#[test]
fn canonical_unknown_fields_remain_opaque_but_noncanonical_unknowns_fail()
-> Result<(), Box<dyn std::error::Error>> {
    let source = [0x98, 0x06, 0x01, 0x7a, 0x00];
    assert_eq!(
        decode_document_body(&source, options(&source))?.body_storage(),
        None
    );

    let source = [0x98, 0x06, 0x81, 0x00, 0x7a, 0x00];
    assert_eq!(
        decode_document_body(&source, options(&source))
            .expect_err("noncanonical opaque varint")
            .noncanonical_reason(),
        Some("protobuf varint value")
    );
    Ok(())
}

#[test]
fn exact_bytes_fields_work_and_nesting_limits_are_enforced()
-> Result<(), Box<dyn std::error::Error>> {
    let root = [0x7a, 0x00];
    decode_document_body(&root, DecodeOptions::new(2, 1, 4, 1))?;
    assert!(decode_document_body(&root, DecodeOptions::new(1, 1, 4, 1)).is_err());
    assert_eq!(
        decode_document_body(&root, DecodeOptions::new(2, 0, 4, 1))
            .expect_err("field cap")
            .field_limit_values(),
        Some((1, 0))
    );
    assert_eq!(
        decode_document_body(&root, DecodeOptions::new(2, 1, 3, 1))
            .expect_err("work cap")
            .work_limit_values(),
        Some((4, 3))
    );

    let nested = minimal_document(Some(&[0x08, 0x01]), None);
    assert!(
        decode_document_body(
            &nested,
            DecodeOptions::new(nested.len(), 3, nested.len() * 8, 0)
        )
        .is_err()
    );
    decode_document_body(
        &nested,
        DecodeOptions::new(nested.len(), 3, nested.len() * 8, 1),
    )?;
    Ok(())
}

#[test]
fn structural_wire_failures_never_panic() {
    let malformed: [&[u8]; 6] = [
        &[0x80],
        &[0x00],
        &[0x0f],
        &[0x7a, 0x02, 0x00],
        &[0x0b],
        &[
            0x08, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x02,
        ],
    ];
    for source in malformed {
        assert!(decode_document_body(source, options(source)).is_err());
        assert!(decode_section_boundary(source, options(source)).is_err());
    }
}
