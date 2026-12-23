use buffa::Message as _;

use super::{
    DecodeLimitKind, DecodeOptions, PlaceholderKind, decode_placeholder_storage_reference,
    decode_placeholder_text_owner,
};
use litchi_iwa_protos::{kn, tsd, tsp, tswp};

fn options(source: &[u8], recursion_limit: u32) -> DecodeOptions {
    DecodeOptions::new(
        source.len().max(1),
        source.len().max(1),
        source.len().saturating_mul(12).max(1),
        recursion_limit,
    )
}

fn reference(identifier: u64) -> tsp::Reference {
    tsp::Reference {
        identifier,
        deprecated_type: Some(-7),
        deprecated_is_external: Some(false),
    }
}

fn placeholder(storage: Option<u64>, kind: Option<i32>) -> kn::PlaceholderArchive {
    kn::PlaceholderArchive {
        super_: tswp::ShapeInfoArchive {
            super_: tsd::ShapeArchive {
                super_: tsd::DrawableArchive::default(),
                ..Default::default()
            },
            owned_storage: storage.map(reference),
            ..Default::default()
        },
        kind,
    }
}

#[test]
fn canonical_native_owner_matches_lazy_projection() -> Result<(), Box<dyn std::error::Error>> {
    let source = placeholder(Some(42), Some(2)).encode_to_vec();
    let owner = decode_placeholder_text_owner(&source, options(&source, 4))?;
    assert_eq!(
        owner
            .owned_storage()
            .map(|reference| reference.identifier().get()),
        Some(42)
    );
    assert_eq!(owner.kind(), Some(2));
    assert_eq!(owner.recognized_kind(), Some(PlaceholderKind::Title));
    assert_eq!(
        decode_placeholder_storage_reference(&source, options(&source, 4))?,
        Some(42)
    );
    Ok(())
}

#[test]
fn absent_optional_storage_and_kind_are_preserved() -> Result<(), Box<dyn std::error::Error>> {
    let source = placeholder(None, None).encode_to_vec();
    let owner = decode_placeholder_text_owner(&source, options(&source, 4))?;
    assert_eq!(owner.owned_storage(), None);
    assert_eq!(owner.kind(), None);
    assert_eq!(owner.recognized_kind(), None);
    Ok(())
}

#[test]
fn unknown_kind_remains_distinguishable_from_absence() -> Result<(), Box<dyn std::error::Error>> {
    let source = placeholder(Some(42), Some(99)).encode_to_vec();
    let owner = decode_placeholder_text_owner(&source, options(&source, 4))?;
    assert_eq!(owner.kind(), Some(99));
    assert_eq!(owner.recognized_kind(), None);
    Ok(())
}

#[test]
fn required_inheritance_envelopes_and_nonzero_ids_are_enforced() {
    assert_eq!(
        decode_placeholder_text_owner(&[], options(&[], 4))
            .expect_err("missing placeholder super")
            .missing_required_field(),
        Some("KN.PlaceholderArchive.super")
    );
    assert_eq!(
        decode_placeholder_text_owner(&[0x0a, 0x00], options(&[0x0a, 0x00], 4))
            .expect_err("missing shape-info super")
            .missing_required_field(),
        Some("TSWP.ShapeInfoArchive.super")
    );
    let missing_drawable = [0x0a, 0x02, 0x0a, 0x00];
    assert_eq!(
        decode_placeholder_text_owner(&missing_drawable, options(&missing_drawable, 4))
            .expect_err("missing shape super")
            .missing_required_field(),
        Some("TSD.ShapeArchive.super")
    );
    let zero_storage = [0x0a, 0x08, 0x0a, 0x02, 0x0a, 0x00, 0x22, 0x02, 0x08, 0x00];
    assert_eq!(
        decode_placeholder_text_owner(&zero_storage, options(&zero_storage, 4))
            .expect_err("zero storage reference")
            .zero_identifier_field(),
        Some("TSP.Reference.identifier")
    );
}

#[test]
fn duplicate_selected_and_nested_fields_fail_before_buffa_last_wins() {
    let mut duplicate_kind = placeholder(None, Some(2)).encode_to_vec();
    duplicate_kind.extend_from_slice(&[0x10, 0x03]);
    assert_eq!(
        decode_placeholder_text_owner(&duplicate_kind, options(&duplicate_kind, 4))
            .expect_err("duplicate kind")
            .duplicate_singular_field(),
        Some("KN.PlaceholderArchive.kind")
    );

    let duplicate_identifier = [
        0x0a, 0x0a, 0x0a, 0x02, 0x0a, 0x00, 0x22, 0x04, 0x08, 0x01, 0x08, 0x02,
    ];
    assert_eq!(
        decode_placeholder_text_owner(&duplicate_identifier, options(&duplicate_identifier, 4),)
            .expect_err("duplicate reference identifier")
            .duplicate_singular_field(),
        Some("TSP.Reference.identifier")
    );
}

#[test]
fn noncanonical_fields_are_rejected() {
    let mut overlong_unknown = placeholder(None, None).encode_to_vec();
    overlong_unknown.extend_from_slice(&[0xa0, 0x00, 0x01]);
    assert_eq!(
        decode_placeholder_text_owner(&overlong_unknown, options(&overlong_unknown, 4))
            .expect_err("overlong unknown key")
            .noncanonical_reason(),
        Some("protobuf field key")
    );

    let mut bad_kind = placeholder(None, None).encode_to_vec();
    bad_kind.extend_from_slice(&[0x10, 0x80, 0x80, 0x80, 0x80, 0x08]);
    assert_eq!(
        decode_placeholder_text_owner(&bad_kind, options(&bad_kind, 4))
            .expect_err("noncanonical int32")
            .noncanonical_reason(),
        Some("int32 scalar is not a sign-extended 32-bit value")
    );
}

#[test]
fn unknown_fields_remain_opaque_but_strictly_framed() -> Result<(), Box<dyn std::error::Error>> {
    let mut source = placeholder(Some(42), Some(3)).encode_to_vec();
    source.extend_from_slice(&[0x82, 0x02, 0x02, 0xff, 0x00]);
    let owner = decode_placeholder_text_owner(&source, options(&source, 4))?;
    assert_eq!(owner.recognized_kind(), Some(PlaceholderKind::Body));
    Ok(())
}

#[test]
fn exact_resource_limits_pass_and_one_less_fails() -> Result<(), Box<dyn std::error::Error>> {
    let source = placeholder(Some(42), Some(2)).encode_to_vec();
    let expected = decode_placeholder_text_owner(&source, options(&source, 4))?;
    let byte_error = decode_placeholder_text_owner(
        &source,
        DecodeOptions::new(source.len() - 1, source.len(), source.len() * 12, 4),
    )
    .expect_err("message-byte limit");
    assert_eq!(byte_error.limit_kind(), Some(DecodeLimitKind::MessageBytes));
    assert_eq!(
        byte_error.message_byte_limit_values(),
        Some((source.len(), source.len() - 1))
    );

    let field_error = decode_placeholder_text_owner(
        &source,
        DecodeOptions::new(source.len(), 1, source.len() * 12, 4),
    )
    .expect_err("field limit");
    assert_eq!(field_error.field_limit_values(), Some((2, 1)));

    let exact_work = strict_work_for_placeholder(&source)?;
    assert_eq!(
        decode_placeholder_text_owner(
            &source,
            DecodeOptions::new(source.len(), source.len(), exact_work, 4),
        )?,
        expected
    );
    assert_eq!(
        decode_placeholder_text_owner(
            &source,
            DecodeOptions::new(source.len(), source.len(), exact_work - 1, 4),
        )
        .expect_err("work limit")
        .work_limit_values(),
        Some((exact_work, exact_work - 1))
    );
    let nesting_error = decode_placeholder_text_owner(
        &source,
        DecodeOptions::new(source.len(), source.len(), source.len() * 12, 2),
    )
    .expect_err("recursion limit");
    assert_eq!(nesting_error.limit_kind(), Some(DecodeLimitKind::Recursion));
    assert_eq!(nesting_error.recursion_limit_values(), Some((3, 2)));
    assert_eq!(nesting_error.message_byte_limit_values(), None);
    assert_eq!(nesting_error.field_limit_values(), None);
    Ok(())
}

#[test]
fn invalid_resource_profiles_have_structured_limit_errors() {
    let source = placeholder(None, None).encode_to_vec();
    let zero_depth = decode_placeholder_text_owner(
        &source,
        DecodeOptions::new(source.len(), source.len(), source.len() * 12, 0),
    )
    .expect_err("zero recursion limit");
    assert_eq!(zero_depth.limit_kind(), Some(DecodeLimitKind::Recursion));
    assert_eq!(zero_depth.recursion_limit_values(), Some((1, 0)));

    let excessive_depth = decode_placeholder_text_owner(
        &source,
        DecodeOptions::new(source.len(), source.len(), source.len() * 12, 65),
    )
    .expect_err("recursion limit above codec ceiling");
    assert_eq!(excessive_depth.recursion_limit_values(), Some((65, 64)));
}

fn strict_work_for_placeholder(source: &[u8]) -> Result<usize, Box<dyn std::error::Error>> {
    let native = kn::PlaceholderArchive::decode_from_slice(source)?;
    let shape_info = native.super_.encode_to_vec();
    let shape = native.super_.super_.encode_to_vec();
    let drawable = native.super_.super_.super_.encode_to_vec();
    let storage = native
        .super_
        .owned_storage
        .map(|reference| reference.encode_to_vec());
    Ok(source
        .len()
        .checked_add(shape_info.len())
        .and_then(|value| value.checked_add(shape.len()))
        .and_then(|value| value.checked_add(drawable.len()))
        .and_then(|value| value.checked_add(storage.as_ref().map_or(0, Vec::len)))
        .and_then(|value| value.checked_mul(2))
        .ok_or("test work overflow")?)
}

#[test]
fn malformed_wire_never_panics() {
    let malformed: [&[u8]; 7] = [
        &[0x80],
        &[0x00],
        &[0x0f],
        &[0x0a, 0x02, 0x08],
        &[0x0b],
        &[0x0a, 0x01, 0x0a],
        &[0x10, 0x80],
    ];
    for source in malformed {
        assert!(decode_placeholder_text_owner(source, options(source, 4)).is_err());
    }
}
