use buffa::Message as _;

use super::{
    DecodeOptions, NoteOwnerSnapshot, SlideNotesOwnerSnapshot, WireResourceLimit,
    decode_note_owner, decode_note_storage_reference, decode_slide_note_reference,
    decode_slide_notes_owner,
};
use litchi_iwa_protos::{kn, tsp};

fn options(source: &[u8], recursion_limit: u32) -> DecodeOptions {
    DecodeOptions::new(
        source.len().max(1),
        source.len().max(1),
        source.len().saturating_mul(8).max(1),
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

fn slide(name: Option<&str>, note: Option<u64>) -> kn::SlideArchive {
    kn::SlideArchive {
        style: reference(11),
        transition: kn::TransitionArchive {
            attributes: kn::TransitionAttributesArchive::default(),
        },
        name: name.map(str::to_owned),
        in_document: true,
        note: note.map(reference),
        ..Default::default()
    }
}

fn decode_slide(source: &[u8]) -> Result<SlideNotesOwnerSnapshot<'_>, super::DecodeError> {
    decode_slide_notes_owner(source, options(source, 3))
}

fn decode_note(source: &[u8]) -> Result<NoteOwnerSnapshot, super::DecodeError> {
    decode_note_owner(source, options(source, 2))
}

#[test]
fn canonical_native_slide_and_note_match_borrowed_projection()
-> Result<(), Box<dyn std::error::Error>> {
    let mut native_slide = slide(Some("Agenda 🚀"), Some(42));
    native_slide.title_placeholder = Some(reference(51));
    native_slide.body_placeholder = Some(reference(52));
    let slide_source = native_slide.encode_to_vec();
    let owner = decode_slide(&slide_source)?;
    assert_eq!(owner.style().identifier().get(), 11);
    assert_eq!(owner.style().deprecated_type(), Some(-7));
    assert_eq!(
        owner
            .title_placeholder()
            .map(|reference| reference.identifier().get()),
        Some(51)
    );
    assert_eq!(
        owner
            .body_placeholder()
            .map(|reference| reference.identifier().get()),
        Some(52)
    );
    assert_eq!(owner.name(), Some("Agenda 🚀"));
    assert!(owner.in_document());
    assert_eq!(
        owner.note().map(|reference| reference.identifier().get()),
        Some(42)
    );

    let note_source = kn::NoteArchive {
        contained_storage: reference(99),
    }
    .encode_to_vec();
    let note = decode_note(&note_source)?;
    assert_eq!(note.contained_storage().identifier().get(), 99);
    assert_eq!(note.contained_storage().deprecated_type(), Some(-7));
    assert_eq!(
        decode_slide_note_reference(&slide_source, options(&slide_source, 3))?,
        Some(42)
    );
    assert_eq!(
        decode_note_storage_reference(&note_source, options(&note_source, 2))?,
        99
    );
    Ok(())
}

#[test]
fn absent_optional_name_and_note_are_preserved() -> Result<(), Box<dyn std::error::Error>> {
    let source = slide(None, None).encode_to_vec();
    let owner = decode_slide(&source)?;
    assert_eq!(owner.title_placeholder(), None);
    assert_eq!(owner.body_placeholder(), None);
    assert_eq!(owner.name(), None);
    assert_eq!(owner.note(), None);
    Ok(())
}

#[test]
fn required_envelopes_and_nonzero_identifiers_are_enforced() {
    let missing_style = [0x22, 0x02, 0x12, 0x00, 0x98, 0x01, 0x01];
    assert_eq!(
        decode_slide(&missing_style)
            .expect_err("missing style")
            .missing_required_field(),
        Some("KN.SlideArchive.style")
    );

    let missing_transition = [0x0a, 0x02, 0x08, 0x01, 0x98, 0x01, 0x01];
    assert_eq!(
        decode_slide(&missing_transition)
            .expect_err("missing transition")
            .missing_required_field(),
        Some("KN.SlideArchive.transition")
    );

    let missing_attributes = [0x0a, 0x02, 0x08, 0x01, 0x22, 0x00, 0x98, 0x01, 0x01];
    assert_eq!(
        decode_slide(&missing_attributes)
            .expect_err("missing transition attributes")
            .missing_required_field(),
        Some("KN.TransitionArchive.attributes")
    );

    let zero_style = [
        0x0a, 0x02, 0x08, 0x00, 0x22, 0x02, 0x12, 0x00, 0x98, 0x01, 0x01,
    ];
    assert_eq!(
        decode_slide(&zero_style)
            .expect_err("zero style")
            .zero_identifier_field(),
        Some("TSP.Reference.identifier")
    );

    assert_eq!(
        decode_note(&[0x0a, 0x00])
            .expect_err("missing nested storage id")
            .missing_required_field(),
        Some("TSP.Reference.identifier")
    );
}

#[test]
fn duplicate_selected_and_nested_fields_fail_before_buffa_last_wins() {
    let mut duplicate_note = slide(None, Some(42)).encode_to_vec();
    duplicate_note.extend_from_slice(&[0xda, 0x01, 0x02, 0x08, 0x2b]);
    assert_eq!(
        decode_slide(&duplicate_note)
            .expect_err("duplicate slide note")
            .duplicate_singular_field(),
        Some("KN.SlideArchive.note")
    );

    let mut native_with_title = slide(None, None);
    native_with_title.title_placeholder = Some(reference(51));
    let mut duplicate_title_source = native_with_title.encode_to_vec();
    duplicate_title_source.extend_from_slice(&[0x2a, 0x02, 0x08, 0x34]);
    assert_eq!(
        decode_slide(&duplicate_title_source)
            .expect_err("duplicate title placeholder")
            .duplicate_singular_field(),
        Some("KN.SlideArchive.titlePlaceholder")
    );

    let duplicate_identifier = [0x0a, 0x04, 0x08, 0x01, 0x08, 0x02];
    assert_eq!(
        decode_note(&duplicate_identifier)
            .expect_err("duplicate nested identifier")
            .duplicate_singular_field(),
        Some("TSP.Reference.identifier")
    );
}

#[test]
fn noncanonical_and_invalid_utf8_fields_are_rejected() {
    let mut overlong_unknown = slide(None, None).encode_to_vec();
    overlong_unknown.extend_from_slice(&[0xa0, 0x00, 0x01]);
    assert_eq!(
        decode_slide(&overlong_unknown)
            .expect_err("overlong unknown key")
            .noncanonical_reason(),
        Some("protobuf field key")
    );

    let mut invalid_name = slide(None, None).encode_to_vec();
    invalid_name.extend_from_slice(&[0x52, 0x01, 0xff]);
    assert_eq!(
        decode_slide(&invalid_name)
            .expect_err("invalid UTF-8 name")
            .invalid_utf8_field(),
        Some("KN.SlideArchive.name")
    );

    let bad_bool = [
        0x0a, 0x02, 0x08, 0x01, 0x22, 0x02, 0x12, 0x00, 0x98, 0x01, 0x02,
    ];
    assert_eq!(
        decode_slide(&bad_bool)
            .expect_err("non-Boolean inDocument")
            .noncanonical_reason(),
        Some("bool scalar is not zero or one")
    );
}

#[test]
fn unknown_fields_remain_opaque_but_are_strictly_framed() -> Result<(), Box<dyn std::error::Error>>
{
    let mut source = slide(Some("Named"), Some(42)).encode_to_vec();
    source.extend_from_slice(&[0x82, 0x02, 0x02, 0xff, 0x00]);
    let owner = decode_slide(&source)?;
    assert_eq!(owner.name(), Some("Named"));
    assert_eq!(owner.note().map(|value| value.identifier().get()), Some(42));
    Ok(())
}

#[test]
fn selected_nested_unknown_fields_remain_opaque_when_lazy_views_are_forced()
-> Result<(), Box<dyn std::error::Error>> {
    // The title/body references each carry a future unknown scalar. Their
    // lazy views are forced during the projection cross-check, so this
    // covers opaque nested bytes rather than only unknown slide fields.
    let source = [
        0x0a, 0x02, 0x08, 0x0b, // style = reference(11)
        0x22, 0x02, 0x12, 0x00, // transition.attributes = {}
        0x2a, 0x05, 0x08, 0x33, 0xa0, 0x06, 0x01, // title = reference(51), unknown 100
        0x32, 0x05, 0x08, 0x34, 0xa8, 0x06, 0x01, // body = reference(52), unknown 101
        0x98, 0x01, 0x01, // in_document = true
    ];
    let owner = decode_slide(&source)?;
    assert_eq!(
        owner
            .title_placeholder()
            .map(|reference| reference.identifier().get()),
        Some(51)
    );
    assert_eq!(
        owner
            .body_placeholder()
            .map(|reference| reference.identifier().get()),
        Some(52)
    );
    Ok(())
}

#[test]
fn exact_resource_limits_pass_and_one_less_fails() -> Result<(), Box<dyn std::error::Error>> {
    let mut native_slide = slide(None, Some(42));
    native_slide.title_placeholder = Some(reference(51));
    native_slide.body_placeholder = Some(reference(52));
    let source = native_slide.encode_to_vec();
    let generous = options(&source, 3);
    let expected = decode_slide_notes_owner(&source, generous)?;

    let bytes_error = decode_slide_notes_owner(
        &source,
        DecodeOptions::new(source.len() - 1, source.len(), source.len() * 8, 3),
    );
    assert_eq!(
        bytes_error
            .expect_err("message bytes limit")
            .wire_resource_limit(),
        Some(WireResourceLimit::Bytes {
            observed: Some(source.len()),
            maximum: Some(source.len() - 1),
        })
    );

    let field_error = decode_slide_notes_owner(
        &source,
        DecodeOptions::new(source.len(), 1, source.len() * 8, 3),
    )
    .expect_err("field limit");
    assert_eq!(field_error.field_limit_values(), Some((2, 1)));

    let exact_work = strict_work_for_slide(&source)?;
    assert_eq!(
        decode_slide_notes_owner(
            &source,
            DecodeOptions::new(source.len(), source.len(), exact_work, 3),
        )?,
        expected
    );
    assert_eq!(
        decode_slide_notes_owner(
            &source,
            DecodeOptions::new(source.len(), source.len(), exact_work - 1, 3),
        )
        .expect_err("work limit")
        .work_limit_values(),
        Some((exact_work, exact_work - 1))
    );
    let nesting_error = decode_slide_notes_owner(
        &source,
        DecodeOptions::new(source.len(), source.len(), source.len() * 8, 1),
    );
    assert_eq!(
        nesting_error
            .expect_err("recursion limit")
            .wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: None,
            maximum: Some(1),
        })
    );
    Ok(())
}

#[test]
fn invalid_resource_policy_has_content_free_limit_classification() {
    let source = slide(None, None).encode_to_vec();
    let error = decode_slide_notes_owner(
        &source,
        DecodeOptions::new(source.len(), source.len(), source.len() * 8, 0),
    )
    .expect_err("zero recursion limit");
    assert_eq!(
        error.wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: Some(0),
            maximum: Some(64),
        })
    );
}

fn strict_work_for_slide(source: &[u8]) -> Result<usize, Box<dyn std::error::Error>> {
    let native = kn::SlideArchive::decode_from_slice(source)?;
    let style = native.style.encode_to_vec();
    let transition = native.transition.encode_to_vec();
    let attributes = native.transition.attributes.encode_to_vec();
    let title_placeholder = native
        .title_placeholder
        .map(|reference| reference.encode_to_vec());
    let body_placeholder = native
        .body_placeholder
        .map(|reference| reference.encode_to_vec());
    let note = native.note.map(|reference| reference.encode_to_vec());
    Ok(source
        .len()
        .checked_add(style.len())
        .and_then(|value| value.checked_add(transition.len()))
        .and_then(|value| value.checked_add(attributes.len()))
        .and_then(|value| value.checked_add(title_placeholder.as_ref().map_or(0, Vec::len)))
        .and_then(|value| value.checked_add(body_placeholder.as_ref().map_or(0, Vec::len)))
        .and_then(|value| value.checked_add(note.as_ref().map_or(0, Vec::len)))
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
        &[0x22, 0x01, 0x12],
        &[0x98, 0x01, 0x80],
    ];
    for source in malformed {
        assert!(decode_slide(source).is_err());
        assert!(decode_note(source).is_err());
    }
}
