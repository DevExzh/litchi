use buffa::Message as _;

use super::*;
use litchi_iwa_protos::{tsp, tswp};

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(
        source.len().max(1),
        64,
        source.len().saturating_mul(16).max(1),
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

fn fixture() -> tswp::FootnoteReferenceAttachmentArchive {
    tswp::FootnoteReferenceAttachmentArchive {
        super_: Some(tswp::TextualAttachmentArchive {
            string_equivalent: Some("*️".to_owned()),
            kind: Some(tswp::textual_attachment_archive::Kind::KKindFootnoteMark as i32),
        }),
        contained_storage: Some(reference(42)),
        custom_mark_string: Some("*".to_owned()),
    }
}

#[test]
fn canonical_fixture_matches_private_projection() -> Result<(), Box<dyn std::error::Error>> {
    let source = fixture().encode_to_vec();
    let snapshot = decode_footnote_reference(&source, options(&source))?;
    assert_eq!(snapshot.super_kind(), Some(2));
    assert_eq!(snapshot.super_string_equivalent(), Some("*️"));
    assert_eq!(snapshot.contained_storage().unwrap().identifier().get(), 42);
    assert_eq!(snapshot.custom_mark_string(), Some("*"));
    Ok(())
}

#[test]
fn optional_edges_preserve_absence() -> Result<(), Box<dyn std::error::Error>> {
    let source = [0x0a, 0x00];
    let snapshot = decode_footnote_reference(&source, options(&source))?;
    assert_eq!(snapshot.super_kind(), None);
    assert_eq!(snapshot.contained_storage(), None);
    assert_eq!(snapshot.custom_mark_string(), None);
    Ok(())
}

#[test]
fn root_and_one_nested_message_fit_a_one_level_profile() -> Result<(), Box<dyn std::error::Error>> {
    let source = fixture().encode_to_vec();
    let snapshot = decode_footnote_reference(
        &source,
        DecodeOptions::new(source.len(), 64, source.len() * 16, 1),
    )?;
    assert_eq!(snapshot.contained_storage().unwrap().identifier().get(), 42);
    Ok(())
}

#[test]
fn unknown_fields_remain_opaque_but_strictly_framed() -> Result<(), Box<dyn std::error::Error>> {
    let nested = [0x08, 0x2a, 0xa0, 0x06, 0x01];
    let mut source = vec![0x12, nested.len() as u8];
    source.extend_from_slice(&nested);
    source.extend_from_slice(&[0x98, 0x06, 0x01]);
    let snapshot = decode_footnote_reference(&source, options(&source))?;
    assert_eq!(snapshot.contained_storage().unwrap().identifier().get(), 42);
    Ok(())
}

#[test]
fn malformed_known_fields_are_rejected_before_lazy_projection() {
    let mut duplicate = fixture().encode_to_vec();
    duplicate.extend_from_slice(&[0x18, 0x01, 0x18, 0x02]);
    assert_eq!(
        decode_footnote_reference(&duplicate, options(&duplicate))
            .expect_err("duplicate custom marker")
            .duplicate_singular_field(),
        Some("TSWP.FootnoteReferenceAttachmentArchive.custom_mark_string")
    );

    let mut bad_utf8 = fixture().encode_to_vec();
    bad_utf8.extend_from_slice(&[0x18, 0x01, 0xff]);
    assert!(decode_footnote_reference(&bad_utf8, options(&bad_utf8)).is_err());

    let zero_reference = [0x12, 0x02, 0x08, 0x00];
    let error = decode_footnote_reference(&zero_reference, options(&zero_reference))
        .expect_err("zero contained-storage identity");
    assert_eq!(
        error.zero_identifier_field(),
        Some("TSP.Reference.identifier")
    );
}

#[test]
fn exact_limits_are_enforced() {
    let source = fixture().encode_to_vec();
    assert_eq!(
        decode_footnote_reference(
            &source,
            DecodeOptions::new(source.len() - 1, 64, source.len() * 16, 8)
        )
        .expect_err("byte ceiling")
        .resource_limit(),
        Some(DecodeLimit::Bytes {
            observed: source.len(),
            maximum: source.len() - 1,
        })
    );
    assert!(matches!(
        decode_footnote_reference(
            &source,
            DecodeOptions::new(source.len(), 1, source.len() * 16, 8)
        )
        .expect_err("field ceiling")
        .resource_limit(),
        Some(DecodeLimit::Fields {
            observed: 2,
            maximum: 1,
        })
    ));
    assert!(matches!(
        decode_footnote_reference(
            &source,
            DecodeOptions::new(source.len(), 64, source.len(), 8)
        )
        .expect_err("work ceiling")
        .resource_limit(),
        Some(DecodeLimit::Work {
            observed: _,
            maximum,
        }) if maximum == source.len()
    ));
    assert_eq!(
        decode_footnote_reference(
            &source,
            DecodeOptions::new(source.len(), 64, source.len() * 16, 0)
        )
        .expect_err("nesting ceiling")
        .resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 0,
            maximum: MAX_RECURSION_LIMIT,
        })
    );
}
