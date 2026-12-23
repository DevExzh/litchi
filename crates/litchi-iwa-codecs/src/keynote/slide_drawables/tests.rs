use super::*;

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(
        source.len().max(1),
        128,
        source.len().saturating_mul(16).max(1),
        8,
    )
}

fn varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

fn varint_field(output: &mut Vec<u8>, field: u32, value: u64) {
    varint(output, u64::from(field) << 3);
    varint(output, value);
}

fn bytes_field(output: &mut Vec<u8>, field: u32, payload: &[u8]) {
    varint(output, (u64::from(field) << 3) | 2);
    varint(output, payload.len() as u64);
    output.extend_from_slice(payload);
}

fn unknown_group(output: &mut Vec<u8>, field: u32, depth: usize) {
    for _ in 0..depth {
        varint(output, (u64::from(field) << 3) | 3);
    }
    for _ in 0..depth {
        varint(output, (u64::from(field) << 3) | 4);
    }
}

fn slide(owned: &[u64], z_order: &[u64]) -> Vec<u8> {
    let mut output = Vec::new();
    bytes_field(&mut output, SLIDE_STYLE_FIELD, &[0x08, 0x01]);
    bytes_field(&mut output, SLIDE_TRANSITION_FIELD, &[0x12, 0x00]);
    for &identifier in owned {
        let mut reference = Vec::new();
        varint_field(&mut reference, REFERENCE_IDENTIFIER_FIELD, identifier);
        bytes_field(&mut output, SLIDE_OWNED_DRAWABLES_FIELD, &reference);
    }
    varint_field(&mut output, SLIDE_IN_DOCUMENT_FIELD, 1);
    for &identifier in z_order {
        let mut reference = Vec::new();
        varint_field(&mut reference, REFERENCE_IDENTIFIER_FIELD, identifier);
        bytes_field(&mut output, SLIDE_DRAWABLES_Z_ORDER_FIELD, &reference);
    }
    output
}

#[test]
fn canonical_slide_returns_compact_identifier_lists() {
    let source = slide(&[5, 6], &[6, 5]);
    let snapshot = decode_slide_drawables(&source, options(&source)).expect("valid slide");
    assert_eq!(snapshot.owned_drawables().collect::<Vec<_>>(), [5, 6]);
    assert_eq!(snapshot.drawables_z_order().collect::<Vec<_>>(), [6, 5]);
}

#[test]
fn required_envelopes_and_reference_ids_are_strict() {
    let mut missing_transition = slide(&[5], &[5]);
    missing_transition.retain(|byte| *byte != 0x22);
    assert!(decode_slide_drawables(&missing_transition, options(&missing_transition)).is_err());

    let zero = slide(&[0], &[]);
    assert!(decode_slide_drawables(&zero, options(&zero)).is_err());

    let duplicate_style = {
        let mut value = slide(&[], &[]);
        bytes_field(&mut value, SLIDE_STYLE_FIELD, &[0x08, 0x02]);
        value
    };
    assert!(decode_slide_drawables(&duplicate_style, options(&duplicate_style)).is_err());
}

#[test]
fn reference_legacy_fields_remain_unique_and_canonical() {
    let mut duplicate_type = slide(&[], &[]);
    bytes_field(
        &mut duplicate_type,
        SLIDE_OWNED_DRAWABLES_FIELD,
        &[0x08, 0x05, 0x10, 0x01, 0x10, 0x02],
    );
    assert!(decode_slide_drawables(&duplicate_type, options(&duplicate_type)).is_err());

    let mut duplicate_external = slide(&[], &[]);
    bytes_field(
        &mut duplicate_external,
        SLIDE_OWNED_DRAWABLES_FIELD,
        &[0x08, 0x05, 0x18, 0x00, 0x18, 0x01],
    );
    assert!(decode_slide_drawables(&duplicate_external, options(&duplicate_external)).is_err());
}

#[test]
fn unknown_noncanonical_fields_are_skipped_but_selected_fields_are_strict() {
    let mut source = slide(&[5], &[5]);
    // Unknown field 50: overlong key and overlong varint value.
    source.extend_from_slice(&[0x90, 0x83, 0x00, 0x80, 0x00]);
    // Unknown field 51: overlong length prefix for an empty payload.
    source.extend_from_slice(&[0x9a, 0x03, 0x80, 0x00]);
    // Unknown field 52: overlong group key and an overlong nested field.
    source.extend_from_slice(&[0xa3, 0x83, 0x00, 0x88, 0x00, 0x80, 0x00, 0xa4, 0x03]);

    let snapshot = decode_slide_drawables(&source, options(&source))
        .expect("unknown source-owned fields remain opaque");
    assert_eq!(snapshot.owned_drawables().collect::<Vec<_>>(), [5]);
    assert_eq!(snapshot.drawables_z_order().collect::<Vec<_>>(), [5]);

    let mut noncanonical_selected = slide(&[], &[]);
    bytes_field(
        &mut noncanonical_selected,
        SLIDE_OWNED_DRAWABLES_FIELD,
        &[0x08, 0x80, 0x00],
    );
    assert!(
        decode_slide_drawables(&noncanonical_selected, options(&noncanonical_selected)).is_err()
    );
}

#[test]
fn aggregate_field_budget_is_applied_before_lazy_view_access() {
    let source = slide(&[5], &[5]);
    let options = DecodeOptions::new(source.len(), 1, source.len() * 16, 8);
    let error = decode_slide_drawables(&source, options).expect_err("field cap");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
}

#[test]
fn message_byte_budget_rejects_a_source_one_byte_over_the_ceiling() {
    let source = slide(&[5], &[5]);
    let options = DecodeOptions::new(source.len() - 1, 128, source.len().saturating_mul(16), 8);
    let error = decode_slide_drawables(&source, options).expect_err("message byte cap");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Bytes { observed, maximum })
            if observed == source.len() && maximum == source.len() - 1
    ));
}

#[test]
fn work_budget_threshold_is_derived_from_an_accepted_decode() {
    let source = slide(&[5, 6], &[6, 5]);
    let decode_with_work =
        |work| decode_slide_drawables(&source, DecodeOptions::new(source.len(), 128, work, 8));

    let mut high = 1usize;
    while decode_with_work(high).is_err() {
        high = high.checked_mul(2).expect("work threshold is finite");
    }
    let mut low = 0usize;
    while low + 1 < high {
        let middle = low + (high - low) / 2;
        if decode_with_work(middle).is_ok() {
            high = middle;
        } else {
            low = middle;
        }
    }

    assert!(decode_with_work(high).is_ok());
    assert!(high > 0);
    let error = decode_with_work(high - 1).expect_err("one byte below work threshold");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Work { observed, maximum })
            if observed > maximum && maximum == high - 1
    ));
}

#[test]
fn nested_unknown_groups_respect_recursion_limits() {
    let mut source = slide(&[5], &[5]);
    unknown_group(&mut source, 50, 4);

    let accepted = DecodeOptions::new(source.len(), 128, source.len() * 16, 64);
    assert!(decode_slide_drawables(&source, accepted).is_ok());

    let bounded = DecodeOptions::new(source.len(), 128, source.len() * 16, 4);
    let error = decode_slide_drawables(&source, bounded).expect_err("nested group depth cap");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Nesting { observed, maximum })
            if observed > maximum && maximum == 4
    ));

    let zero = DecodeOptions::new(source.len(), 128, source.len() * 16, 0);
    assert!(matches!(
        decode_slide_drawables(&source, zero)
            .expect_err("zero recursion limit")
            .resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 0,
            maximum: 64,
        })
    ));
}

#[test]
fn malformed_unknown_groups_are_rejected() {
    let mut truncated = slide(&[5], &[5]);
    varint(&mut truncated, (50_u64 << 3) | 3);
    assert!(decode_slide_drawables(&truncated, options(&truncated)).is_err());

    let mut mismatched = slide(&[5], &[5]);
    varint(&mut mismatched, (50_u64 << 3) | 3);
    varint(&mut mismatched, (51_u64 << 3) | 4);
    assert!(decode_slide_drawables(&mismatched, options(&mismatched)).is_err());
}
