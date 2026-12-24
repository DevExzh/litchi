use super::*;

fn push_varint(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = u8::try_from(value & 0x7f).unwrap();
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        output.push(byte);
        if value == 0 {
            return;
        }
    }
}

fn push_key(output: &mut Vec<u8>, number: u32, wire_type: u8) {
    push_varint(output, (u64::from(number) << 3) | u64::from(wire_type));
}

fn push_varint_field(output: &mut Vec<u8>, number: u32, value: u64) {
    push_key(output, number, 0);
    push_varint(output, value);
}

fn push_fixed64_field(output: &mut Vec<u8>, number: u32, value: u64) {
    push_key(output, number, 1);
    output.extend_from_slice(&value.to_le_bytes());
}

fn push_length_field(output: &mut Vec<u8>, number: u32, payload: &[u8]) {
    push_key(output, number, 2);
    push_varint(output, u64::try_from(payload.len()).unwrap());
    output.extend_from_slice(payload);
}

fn rich_reference(identifier: u64) -> Vec<u8> {
    let mut reference = Vec::new();
    push_varint_field(&mut reference, 1, identifier);
    push_varint_field(&mut reference, 2, u64::MAX);
    push_varint_field(&mut reference, 3, 0);
    reference
}

fn title_payload(
    visible: Option<bool>,
    height_bits: Option<u64>,
    outlined: Option<bool>,
    paragraph: Option<&[u8]>,
    shape: Option<&[u8]>,
) -> Vec<u8> {
    let mut source = Vec::new();
    if let Some(value) = visible {
        push_varint_field(&mut source, TABLE_NAME_ENABLED_FIELD, u64::from(value));
    }
    if let Some(reference) = paragraph {
        push_length_field(&mut source, TABLE_NAME_STYLE_FIELD, reference);
    }
    if let Some(bits) = height_bits {
        push_fixed64_field(&mut source, TABLE_NAME_HEIGHT_FIELD, bits);
    }
    if let Some(reference) = shape {
        push_length_field(&mut source, TABLE_NAME_SHAPE_STYLE_FIELD, reference);
    }
    if let Some(value) = outlined {
        push_varint_field(
            &mut source,
            TABLE_NAME_BORDER_ENABLED_FIELD,
            u64::from(value),
        );
    }
    source
}

fn generous(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(source.len().max(1), usize::MAX, usize::MAX, 64, 2)
}

fn decode(source: &[u8]) -> Result<TableTitleSettingsSnapshot, DecodeError> {
    decode_table_title_settings(source, generous(source))
}

#[test]
fn full_snapshot_forces_both_private_lazy_views_and_reports_exact_work() {
    let paragraph = rich_reference(41);
    let shape = rich_reference(42);
    let source = title_payload(
        Some(true),
        Some((-0.0f64).to_bits()),
        Some(false),
        Some(&paragraph),
        Some(&shape),
    );
    let (snapshot, report) =
        decode_table_title_settings_with_report(&source, generous(&source)).unwrap();
    assert_eq!(snapshot.table_name_enabled(), Some(true));
    assert_eq!(snapshot.table_name_height_bits(), Some((-0.0f64).to_bits()));
    assert_eq!(snapshot.table_name_border_enabled(), Some(false));
    assert_eq!(
        snapshot
            .table_name_style()
            .map(ReferenceSnapshot::identifier),
        Some(41)
    );
    assert_eq!(
        snapshot
            .table_name_shape_style()
            .map(ReferenceSnapshot::identifier),
        Some(42)
    );
    assert_eq!(
        snapshot
            .table_name_style()
            .and_then(ReferenceSnapshot::deprecated_type),
        Some(-1)
    );
    assert_eq!(report.fields(), 11);
    assert_eq!(report.references(), 2);
    assert_eq!(report.reference_bytes(), paragraph.len() + shape.len());
    assert_eq!(
        report.work_bytes(),
        source.len() * 2 + report.reference_bytes() * 2
    );
    assert_eq!(report.max_depth(), 2);
}

#[test]
fn scalar_presence_and_all_ieee754_bits_are_lossless() {
    let height_bits = [
        0.0f64.to_bits(),
        (-0.0f64).to_bits(),
        f64::NAN.to_bits(),
        f64::INFINITY.to_bits(),
        f64::NEG_INFINITY.to_bits(),
    ];
    for visible in [None, Some(false), Some(true)] {
        for outlined in [None, Some(false), Some(true)] {
            for height in [None].into_iter().chain(height_bits.into_iter().map(Some)) {
                let source = title_payload(visible, height, outlined, None, None);
                let snapshot = decode(&source).unwrap();
                assert_eq!(snapshot.table_name_enabled(), visible);
                assert_eq!(snapshot.table_name_height_bits(), height);
                assert_eq!(snapshot.table_name_border_enabled(), outlined);
                assert_eq!(snapshot.table_name_style(), None);
                assert_eq!(snapshot.table_name_shape_style(), None);
            }
        }
    }
}

#[test]
fn exact_limits_are_inclusive_and_max_minus_one_is_typed() {
    let paragraph = rich_reference(11);
    let shape = rich_reference(12);
    let source = title_payload(
        Some(true),
        Some(12.5f64.to_bits()),
        Some(true),
        Some(&paragraph),
        Some(&shape),
    );
    let (_, exact) = decode_table_title_settings_with_report(&source, generous(&source)).unwrap();
    let exact_options = DecodeOptions::new(
        source.len(),
        exact.fields(),
        exact.work_bytes(),
        exact.max_depth(),
        exact.references(),
    );
    assert!(decode_table_title_settings(&source, exact_options).is_ok());

    let bytes = decode_table_title_settings(
        &source,
        DecodeOptions::new(
            source.len() - 1,
            exact.fields(),
            exact.work_bytes(),
            exact.max_depth(),
            exact.references(),
        ),
    )
    .unwrap_err();
    assert_eq!(
        bytes.resource_limit(),
        Some(DecodeLimit::Bytes {
            observed: source.len(),
            maximum: source.len() - 1,
        })
    );

    let fields = decode_table_title_settings(
        &source,
        DecodeOptions::new(
            source.len(),
            exact.fields() - 1,
            exact.work_bytes(),
            exact.max_depth(),
            exact.references(),
        ),
    )
    .unwrap_err();
    assert_eq!(
        fields.resource_limit(),
        Some(DecodeLimit::Fields {
            observed: exact.fields(),
            maximum: exact.fields() - 1,
        })
    );

    let work = decode_table_title_settings(
        &source,
        DecodeOptions::new(
            source.len(),
            exact.fields(),
            exact.work_bytes() - 1,
            exact.max_depth(),
            exact.references(),
        ),
    )
    .unwrap_err();
    assert_eq!(
        work.resource_limit(),
        Some(DecodeLimit::Work {
            observed: exact.work_bytes(),
            maximum: exact.work_bytes() - 1,
        })
    );

    let references = decode_table_title_settings(
        &source,
        DecodeOptions::new(
            source.len(),
            exact.fields(),
            exact.work_bytes(),
            exact.max_depth(),
            exact.references() - 1,
        ),
    )
    .unwrap_err();
    assert_eq!(
        references.resource_limit(),
        Some(DecodeLimit::References {
            observed: exact.references(),
            maximum: exact.references() - 1,
        })
    );

    let nesting = decode_table_title_settings(
        &source,
        DecodeOptions::new(
            source.len(),
            exact.fields(),
            exact.work_bytes(),
            exact.max_depth() - 1,
            exact.references(),
        ),
    )
    .unwrap_err();
    assert_eq!(
        nesting.resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: exact.max_depth(),
            maximum: exact.max_depth() - 1,
        })
    );
}

#[test]
fn invalid_configured_nesting_and_buffa_byte_ceiling_are_typed() {
    let zero = decode_table_title_settings(&[], DecodeOptions::new(1, 1, 1, 0, 0)).unwrap_err();
    assert_eq!(
        zero.resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 0,
            maximum: MAX_RECURSION,
        })
    );
    let excessive =
        decode_table_title_settings(&[], DecodeOptions::new(1, 1, 1, MAX_RECURSION + 1, 0))
            .unwrap_err();
    assert_eq!(
        excessive.resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: MAX_RECURSION + 1,
            maximum: MAX_RECURSION,
        })
    );
    let hard = usize::try_from(buffa::MAX_MESSAGE_BYTES).unwrap();
    let bytes =
        decode_table_title_settings(&[], DecodeOptions::new(hard + 1, 1, 1, 1, 0)).unwrap_err();
    assert_eq!(
        bytes.resource_limit(),
        Some(DecodeLimit::Bytes {
            observed: hard + 1,
            maximum: hard,
        })
    );
}

#[test]
fn selected_fields_reject_duplicates_wrong_wires_and_noncanonical_values() {
    let reference = rich_reference(9);
    for field in [
        TABLE_NAME_ENABLED_FIELD,
        TABLE_NAME_STYLE_FIELD,
        TABLE_NAME_HEIGHT_FIELD,
        TABLE_NAME_SHAPE_STYLE_FIELD,
        TABLE_NAME_BORDER_ENABLED_FIELD,
    ] {
        let mut source = Vec::new();
        match field {
            TABLE_NAME_ENABLED_FIELD | TABLE_NAME_BORDER_ENABLED_FIELD => {
                push_varint_field(&mut source, field, 0);
                push_varint_field(&mut source, field, 1);
            },
            TABLE_NAME_STYLE_FIELD | TABLE_NAME_SHAPE_STYLE_FIELD => {
                push_length_field(&mut source, field, &reference);
                push_length_field(&mut source, field, &reference);
            },
            TABLE_NAME_HEIGHT_FIELD => {
                push_fixed64_field(&mut source, field, 0);
                push_fixed64_field(&mut source, field, 1);
            },
            _ => unreachable!(),
        }
        assert!(decode(&source).is_err(), "duplicate field {field}");

        let mut wrong_wire = Vec::new();
        push_varint_field(&mut wrong_wire, field, 0);
        if matches!(
            field,
            TABLE_NAME_STYLE_FIELD | TABLE_NAME_HEIGHT_FIELD | TABLE_NAME_SHAPE_STYLE_FIELD
        ) {
            assert!(decode(&wrong_wire).is_err(), "wrong wire field {field}");
        }
    }

    for field in [TABLE_NAME_ENABLED_FIELD, TABLE_NAME_BORDER_ENABLED_FIELD] {
        let mut source = Vec::new();
        push_varint_field(&mut source, field, 2);
        assert!(decode(&source).is_err());
    }

    assert!(decode(&[0]).is_err());
    assert!(decode(&[0x80, 0]).is_err());
    assert!(decode(&[0x0e]).is_err());
    let mut truncated_fixed = Vec::new();
    push_key(&mut truncated_fixed, TABLE_NAME_HEIGHT_FIELD, 1);
    truncated_fixed.push(0);
    assert!(decode(&truncated_fixed).is_err());
    let mut overlong_value = Vec::new();
    push_key(&mut overlong_value, TABLE_NAME_ENABLED_FIELD, 0);
    overlong_value.extend_from_slice(&[0x80, 0]);
    assert!(decode(&overlong_value).is_err());
    let mut overlong_length = Vec::new();
    push_key(&mut overlong_length, TABLE_NAME_STYLE_FIELD, 2);
    overlong_length.extend_from_slice(&[0x80, 0]);
    assert!(decode(&overlong_length).is_err());
}

#[test]
fn references_reject_missing_duplicate_zero_and_noncanonical_scalars() {
    let mut invalid_references = Vec::new();
    invalid_references.push(Vec::new());
    let mut zero = Vec::new();
    push_varint_field(&mut zero, 1, 0);
    invalid_references.push(zero);
    let mut duplicate = Vec::new();
    push_varint_field(&mut duplicate, 1, 1);
    push_varint_field(&mut duplicate, 1, 2);
    invalid_references.push(duplicate);
    let mut wrong_wire = Vec::new();
    push_fixed64_field(&mut wrong_wire, 1, 1);
    invalid_references.push(wrong_wire);
    let mut bad_int32 = Vec::new();
    push_varint_field(&mut bad_int32, 1, 1);
    push_varint_field(&mut bad_int32, 2, 0x8000_0000);
    invalid_references.push(bad_int32);
    let mut bad_bool = Vec::new();
    push_varint_field(&mut bad_bool, 1, 1);
    push_varint_field(&mut bad_bool, 3, 2);
    invalid_references.push(bad_bool);
    let mut duplicate_type = Vec::new();
    push_varint_field(&mut duplicate_type, 1, 1);
    push_varint_field(&mut duplicate_type, 2, 1);
    push_varint_field(&mut duplicate_type, 2, 1);
    invalid_references.push(duplicate_type);

    for reference in invalid_references {
        let source = title_payload(None, None, None, Some(&reference), None);
        assert!(decode(&source).is_err());
    }

    let valid_negative = rich_reference(7);
    let source = title_payload(None, None, None, Some(&valid_negative), None);
    assert_eq!(
        decode(&source)
            .unwrap()
            .table_name_style()
            .and_then(ReferenceSnapshot::deprecated_type),
        Some(-1)
    );
}

#[test]
fn canonical_unknown_fields_and_matched_groups_are_accepted() {
    let mut source = Vec::new();
    push_varint_field(&mut source, 100, 7);
    push_fixed64_field(&mut source, 101, u64::MAX);
    push_length_field(&mut source, 102, &[0xff, 0x00]);
    push_key(&mut source, 103, 5);
    source.extend_from_slice(&[1, 2, 3, 4]);
    push_key(&mut source, 104, 3);
    push_varint_field(&mut source, 1, 9);
    push_key(&mut source, 105, 3);
    push_varint_field(&mut source, 2, 10);
    push_key(&mut source, 105, 4);
    push_key(&mut source, 104, 4);
    push_varint_field(&mut source, TABLE_NAME_ENABLED_FIELD, 1);
    let (snapshot, report) =
        decode_table_title_settings_with_report(&source, generous(&source)).unwrap();
    assert_eq!(snapshot.table_name_enabled(), Some(true));
    assert_eq!(report.fields(), 11);
    assert_eq!(report.max_depth(), 3);
    assert_eq!(report.references(), 0);
    assert_eq!(report.work_bytes(), source.len() * 2);
}

#[test]
fn malformed_groups_fail_closed() {
    let mut unterminated = Vec::new();
    push_key(&mut unterminated, 100, 3);
    push_varint_field(&mut unterminated, 1, 1);
    assert!(decode(&unterminated).is_err());

    let mut mismatched = Vec::new();
    push_key(&mut mismatched, 100, 3);
    push_key(&mut mismatched, 101, 4);
    assert!(decode(&mismatched).is_err());

    let mut unexpected = Vec::new();
    push_key(&mut unexpected, 100, 4);
    assert!(decode(&unexpected).is_err());

    let mut nested = Vec::new();
    push_key(&mut nested, 100, 3);
    push_key(&mut nested, 101, 3);
    push_key(&mut nested, 101, 4);
    push_key(&mut nested, 100, 4);
    let error = decode_table_title_settings(
        &nested,
        DecodeOptions::new(nested.len(), 4, nested.len() * 2, 2, 0),
    )
    .unwrap_err();
    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 3,
            maximum: 2,
        })
    );
}

#[test]
fn wide_unknown_field_routing_scales_linearly_and_limits_before_crosscheck() {
    fn wide(fields: usize) -> Vec<u8> {
        let mut source = Vec::new();
        for index in 0..fields {
            push_varint_field(&mut source, 100, u64::try_from(index).unwrap());
        }
        source
    }

    const SMALL: usize = 4_096;
    const LARGE: usize = 8_192;
    let small_source = wide(SMALL);
    let large_source = wide(LARGE);
    let (_, small) = decode_table_title_settings_with_report(
        &small_source,
        DecodeOptions::new(small_source.len(), SMALL, usize::MAX, 1, 0),
    )
    .unwrap();
    let (_, large) = decode_table_title_settings_with_report(
        &large_source,
        DecodeOptions::new(large_source.len(), LARGE, usize::MAX, 1, 0),
    )
    .unwrap();
    assert_eq!(small.fields(), SMALL);
    assert_eq!(large.fields(), LARGE);
    assert_eq!(small.work_bytes(), small_source.len() * 2);
    assert_eq!(large.work_bytes(), large_source.len() * 2);
    assert!(large_source.len() * 10 <= small_source.len() * 23);
    assert!(large.fields() * 10 <= small.fields() * 23);
    assert!(large.work_bytes() * 10 <= small.work_bytes() * 23);

    let field_error = decode_table_title_settings(
        &large_source,
        DecodeOptions::new(large_source.len(), LARGE - 1, large.work_bytes(), 1, 0),
    )
    .unwrap_err();
    assert_eq!(
        field_error.resource_limit(),
        Some(DecodeLimit::Fields {
            observed: LARGE,
            maximum: LARGE - 1,
        })
    );
    let work_error = decode_table_title_settings(
        &large_source,
        DecodeOptions::new(large_source.len(), LARGE, large.work_bytes() - 1, 1, 0),
    )
    .unwrap_err();
    assert_eq!(
        work_error.resource_limit(),
        Some(DecodeLimit::Work {
            observed: large.work_bytes(),
            maximum: large.work_bytes() - 1,
        })
    );
}
