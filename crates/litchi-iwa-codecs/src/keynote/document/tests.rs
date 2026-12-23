use buffa::Message as _;

use super::{
    DecodeOptions, WireResourceLimit, decode_show_identifier, decode_show_reference,
    decode_template_identifier,
};

fn decode(source: &[u8]) -> Result<u64, super::DecodeError> {
    decode_show_identifier(source, DecodeOptions::new(source.len(), 2))
}

fn decode_template(source: &[u8]) -> Result<Option<&str>, super::DecodeError> {
    decode_template_identifier(source, DecodeOptions::new(source.len(), 2))
}

#[test]
fn template_identifier_is_borrowed_from_required_envelopes()
-> Result<(), Box<dyn std::error::Error>> {
    let source = [
        0x1a, 0x0a, 0x0a, 0x00, 0x4a, 0x06, b'L', b'i', b't', b'c', b'h', b'i',
    ];
    assert_eq!(decode_template(&source)?, Some("Litchi"));
    assert_eq!(decode_template(&[0x1a, 0x02, 0x0a, 0x00])?, None);
    Ok(())
}

#[test]
fn template_identifier_rejects_ambiguous_or_malformed_envelopes() {
    let duplicate_root = [0x1a, 0x02, 0x0a, 0x00, 0x1a, 0x02, 0x0a, 0x00];
    assert_eq!(
        decode_template(&duplicate_root)
            .expect_err("duplicate root super")
            .duplicate_singular_field(),
        Some("KN.DocumentArchive.super")
    );

    let duplicate_template = [0x1a, 0x08, 0x0a, 0x00, 0x4a, 0x01, b'a', 0x4a, 0x01, b'b'];
    assert_eq!(
        decode_template(&duplicate_template)
            .expect_err("duplicate template")
            .duplicate_singular_field(),
        Some("TSA.DocumentArchive.template_identifier")
    );

    let missing_tsa_super = [0x1a, 0x03, 0x4a, 0x01, b'a'];
    assert_eq!(
        decode_template(&missing_tsa_super)
            .expect_err("missing TSA super")
            .missing_required(),
        Some("TSA.DocumentArchive.super")
    );

    let invalid_utf8 = [0x1a, 0x05, 0x0a, 0x00, 0x4a, 0x01, 0xff];
    assert!(decode_template(&invalid_utf8).is_err());
    assert!(decode_template(&[0x1a, 0x80, 0x00]).is_err());
}

#[test]
fn opaque_document_super_is_not_decoded() -> Result<(), Box<dyn std::error::Error>> {
    let source = [0x12, 0x02, 0x08, 0x2a, 0x1a, 0x01, 0xff];
    assert_eq!(decode(&source)?, 42);
    Ok(())
}

#[test]
fn canonical_native_document_matches_the_projection() -> Result<(), Box<dyn std::error::Error>> {
    let source = litchi_iwa_protos::kn::DocumentArchive {
        super_: litchi_iwa_protos::tsa::DocumentArchive::default(),
        show: litchi_iwa_protos::tsp::Reference {
            identifier: 42,
            deprecated_type: Some(7),
            deprecated_is_external: Some(false),
        },
        tables_custom_format_list: None,
    }
    .encode_to_vec();

    assert_eq!(decode(&source)?, 42);
    Ok(())
}

#[test]
fn nested_reference_is_forced_and_required() {
    let Err(error) = decode(&[0x12, 0x00, 0x1a, 0x00]) else {
        panic!("a show reference without its required identifier must fail");
    };
    assert_eq!(error.missing_required(), Some("TSP.Reference.identifier"));
}

#[test]
fn malformed_nested_reference_is_rejected() {
    let Err(error) = decode(&[0x12, 0x01, 0x08, 0x1a, 0x00]) else {
        panic!("the deferred show reference must be decoded");
    };
    assert!(error.missing_required().is_none());
}

#[test]
fn missing_show_is_rejected() {
    let Err(error) = decode(&[0x1a, 0x00]) else {
        panic!("the required show must be present");
    };
    assert_eq!(error.missing_required(), Some("KN.DocumentArchive.show"));
}

#[test]
fn exact_resource_boundaries_are_typed_and_inclusive() -> Result<(), Box<dyn std::error::Error>> {
    const EXACT_FIELDS: usize = 4;
    const EXACT_WORK: usize = 28;

    // One outer field plus all three reference fields, including an
    // explicitly present false external marker.
    let source = [0x12, 0x06, 0x08, 0x2a, 0x10, 0x07, 0x18, 0x00];
    let exact = DecodeOptions::new(source.len(), 2)
        .with_max_fields(EXACT_FIELDS)
        .with_max_work_bytes(EXACT_WORK);
    let snapshot = decode_show_reference(&source, exact)?;
    assert_eq!(snapshot.identifier(), 42);
    assert_eq!(snapshot.deprecated_type(), Some(7));
    assert_eq!(snapshot.deprecated_is_external(), Some(false));

    let bytes = decode_show_reference(
        &source,
        DecodeOptions::new(source.len() - 1, 2)
            .with_max_fields(EXACT_FIELDS)
            .with_max_work_bytes(EXACT_WORK),
    )
    .expect_err("one byte below the exact source length");
    assert_eq!(
        bytes.wire_resource_limit(),
        Some(WireResourceLimit::Bytes {
            observed: source.len(),
            maximum: source.len() - 1,
        })
    );

    let fields = decode_show_reference(
        &source,
        DecodeOptions::new(source.len(), 2)
            .with_max_fields(EXACT_FIELDS - 1)
            .with_max_work_bytes(EXACT_WORK),
    )
    .expect_err("one field below the exact strict visit count");
    assert_eq!(
        fields.field_limit_values(),
        Some((EXACT_FIELDS, EXACT_FIELDS - 1))
    );

    let work = decode_show_reference(
        &source,
        DecodeOptions::new(source.len(), 2)
            .with_max_fields(EXACT_FIELDS)
            .with_max_work_bytes(EXACT_WORK - 1),
    )
    .expect_err("one byte below strict-plus-Buffa work");
    assert_eq!(work.work_limit_values(), Some((EXACT_WORK, EXACT_WORK - 1)));

    let nesting = decode_show_reference(
        &source,
        DecodeOptions::new(source.len(), 1)
            .with_max_fields(EXACT_FIELDS)
            .with_max_work_bytes(EXACT_WORK),
    )
    .expect_err("one level below Document -> Reference");
    assert_eq!(
        nesting.wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: 2,
            maximum: 1,
        })
    );
    Ok(())
}

#[test]
fn invalid_profiles_and_structural_adversaries_never_lose_typed_limits() {
    let source = [0x12, 0x02, 0x08, 0x2a];
    let zero_nesting = decode_show_reference(&source, DecodeOptions::new(source.len(), 0))
        .expect_err("zero is not a valid nesting policy");
    assert_eq!(
        zero_nesting.wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: 0,
            maximum: 64,
        })
    );
    let excessive_nesting = decode_show_reference(&source, DecodeOptions::new(source.len(), 65))
        .expect_err("Buffa's hard nesting maximum is exact");
    assert_eq!(
        excessive_nesting.wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: 65,
            maximum: 64,
        })
    );

    let malformed: [&[u8]; 8] = [
        &[0x80],
        &[0x00],
        &[0x0f],
        &[0x12, 0x02, 0x08],
        &[0x0b],
        &[0x0c],
        &[0x12, 0x01, 0x80],
        &[
            0x08, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x02,
        ],
    ];
    for bytes in malformed {
        assert!(decode_show_reference(bytes, DecodeOptions::new(bytes.len().max(1), 8)).is_err());
    }
}
