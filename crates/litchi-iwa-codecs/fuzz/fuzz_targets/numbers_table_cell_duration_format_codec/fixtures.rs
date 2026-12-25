use super::{
    MAX_FIELDS, MAX_INPUT_BYTES, MAX_OUTPUT_BYTES, MAX_RECURSION, MAX_WORK_BYTES, RootField,
    SELECTED_FIELDS, STYLES, UNITS, VALID, assert_candidate_report, assert_decode_limit,
    assert_output_report, assert_prepared_report, assert_rewrite_requirements, assert_snapshot,
    codec, exercise_rewrites, observe_error, options, parse_root_shape,
};
use std::hint::black_box;

pub(super) fn exercise_all_valid_shapes() {
    for style in STYLES {
        for (largest_index, &largest) in UNITS.iter().enumerate() {
            for &smallest in UNITS.iter().skip(largest_index) {
                for automatic in [false, true] {
                    let source = duration_source(style, largest, smallest, automatic);
                    let snapshot = codec::decode_duration_format(&source, options(&source))
                        .unwrap_or_else(|error| panic!("valid Duration shape rejected: {error}"));
                    assert_snapshot(snapshot);
                    exercise_rewrites(&source, snapshot, &source, &source);
                    black_box(source);
                }
            }
        }
    }

    // Exercise every protobuf wire shape accepted as an opaque extension,
    // including a nested group and the largest legal field number.
    let source = unknown_wire_shapes_source();
    let snapshot = codec::decode_duration_format(&source, options(&source))
        .expect("unknown Duration wire shapes should decode");
    exercise_rewrites(&source, snapshot, b"unknown-wire-shapes", &source);
    let max_field = unknown_max_field_source();
    let snapshot = codec::decode_duration_format(&max_field, options(&max_field))
        .expect("maximum unknown Duration field should decode");
    exercise_rewrites(&max_field, snapshot, b"maximum-unknown-field", &max_field);
}

pub(super) fn exercise_canonical_writes() {
    for style in STYLES {
        for (largest_index, &largest) in UNITS.iter().enumerate() {
            for &smallest in UNITS.iter().skip(largest_index) {
                for automatic in [false, true] {
                    let write =
                        codec::DurationFormatWrite::from_parts(style, largest, smallest, automatic);
                    let prepared = codec::prepare_duration_format_write(write, options(&[]))
                        .unwrap_or_else(|error| {
                            panic!("canonical Duration prepare failed: {error}")
                        });
                    let requirements = prepared.execution_requirements();
                    assert_rewrite_requirements(requirements, 0);
                    assert_prepared_report(prepared.prepare_report(), requirements);
                    let output = prepared
                        .execute(codec::RewriteExecutionLimits::exact(requirements))
                        .unwrap_or_else(|error| {
                            panic!("canonical Duration execute failed: {error}")
                        });
                    assert_eq!(output.bytes().len(), requirements.output_bytes());
                    assert_output_report(output.report(), requirements);
                    let (snapshot, report) = codec::decode_duration_format_with_report(
                        output.bytes(),
                        options(output.bytes()),
                    )
                    .unwrap_or_else(|error| panic!("canonical Duration readback failed: {error}"));
                    assert_eq!(codec::DurationFormatWrite::from_snapshot(snapshot), write);
                    assert_candidate_report(report, requirements, 0);
                    assert_eq!(
                        parse_root_shape(output.bytes()),
                        Some(
                            SELECTED_FIELDS
                                .iter()
                                .copied()
                                .map(RootField::Selected)
                                .collect()
                        )
                    );
                    let one_shot = codec::canonical_duration_format(write, options(&[]))
                        .expect("canonical Duration one-shot");
                    assert_eq!(one_shot.bytes(), output.bytes());
                    assert_eq!(one_shot.report(), output.report());
                    black_box(output);
                }
            }
        }
    }
}

pub(super) fn exercise_malformed_shapes() {
    // Every selected field is required exactly once.
    for &omitted in SELECTED_FIELDS {
        assert_invalid(
            &duration_source_without(omitted),
            "missing selected Duration field",
        );
    }

    // Every selected field rejects duplicates and noncanonical selected
    // keys/values independently.
    for &field in SELECTED_FIELDS {
        let mut duplicate = duration_source(
            codec::DurationStyle::Abbreviated,
            codec::DurationUnit::Hours,
            codec::DurationUnit::Milliseconds,
            true,
        );
        append_varint_field(&mut duplicate, field, selected_value(field));
        assert_invalid(&duplicate, "duplicate selected Duration field");
        assert_invalid(
            &raw_duration_source(Some(field), None),
            "noncanonical selected Duration key",
        );
        assert_invalid(
            &raw_duration_source(None, Some(field)),
            "noncanonical selected Duration value",
        );
    }

    // Wrong-wire records for each selected slot.
    for &(field, wire) in &[(1, 2), (7, 1), (15, 2), (16, 5), (40, 1)] {
        let mut source = duration_source(
            codec::DurationStyle::Abbreviated,
            codec::DurationUnit::Hours,
            codec::DurationUnit::Milliseconds,
            true,
        );
        append_wire_field(
            &mut source,
            field,
            wire,
            &[0xde, 0xad, 0xbe, 0xef, 0x01, 0x02, 0x03, 0x04],
        );
        assert_invalid(&source, "wrong-wire selected Duration field");
    }

    // All other known FormatStructArchive fields belong to another family.
    for field in 2..=45 {
        if SELECTED_FIELDS.contains(&field) {
            continue;
        }
        let mut source = duration_source(
            codec::DurationStyle::Abbreviated,
            codec::DurationUnit::Hours,
            codec::DurationUnit::Milliseconds,
            true,
        );
        append_varint_field(&mut source, field, 0);
        assert_invalid(&source, "known sibling Duration field");
    }

    // The type discriminator is a strict family boundary.
    for value in [
        0,
        255,
        256,
        257,
        258,
        259,
        260,
        261,
        262,
        263,
        264,
        265,
        266,
        267,
        269,
        u64::from(u32::MAX) + 1,
    ] {
        assert_invalid(
            &duration_source_values(
                value,
                u64::from(codec::NATIVE_DURATION_STYLE_ABBREVIATED),
                u64::from(codec::NATIVE_DURATION_UNIT_HOURS),
                u64::from(codec::NATIVE_DURATION_UNIT_MILLISECONDS),
                1,
            ),
            "wrong-family Duration discriminator",
        );
    }

    for style in [3, 7, u64::from(u32::MAX) + 1] {
        assert_invalid(
            &duration_source_values(
                u64::from(codec::NATIVE_DURATION_FORMAT_TYPE),
                style,
                u64::from(codec::NATIVE_DURATION_UNIT_HOURS),
                u64::from(codec::NATIVE_DURATION_UNIT_MILLISECONDS),
                1,
            ),
            "invalid Duration style",
        );
    }
    for unit in [0, 3, 5, 7, 33, u64::from(u32::MAX) + 1] {
        assert_invalid(
            &duration_source_values(
                u64::from(codec::NATIVE_DURATION_FORMAT_TYPE),
                u64::from(codec::NATIVE_DURATION_STYLE_ABBREVIATED),
                unit,
                u64::from(codec::NATIVE_DURATION_UNIT_MILLISECONDS),
                1,
            ),
            "invalid largest Duration unit",
        );
        assert_invalid(
            &duration_source_values(
                u64::from(codec::NATIVE_DURATION_FORMAT_TYPE),
                u64::from(codec::NATIVE_DURATION_STYLE_ABBREVIATED),
                u64::from(codec::NATIVE_DURATION_UNIT_HOURS),
                unit,
                1,
            ),
            "invalid smallest Duration unit",
        );
    }
    for (largest_index, &largest) in UNITS.iter().enumerate() {
        for &smallest in UNITS.iter().take(largest_index) {
            assert_invalid(
                &duration_source(codec::DurationStyle::Abbreviated, largest, smallest, true),
                "inverted Duration unit order",
            );
        }
    }
    for automatic in [2, 3, u64::from(u32::MAX) + 1] {
        assert_invalid(
            &duration_source_values(
                u64::from(codec::NATIVE_DURATION_FORMAT_TYPE),
                u64::from(codec::NATIVE_DURATION_STYLE_ABBREVIATED),
                u64::from(codec::NATIVE_DURATION_UNIT_HOURS),
                u64::from(codec::NATIVE_DURATION_UNIT_MILLISECONDS),
                automatic,
            ),
            "invalid Duration Boolean domain",
        );
    }

    // Root end-groups, reserved wire kinds, truncation, and group mismatch.
    let valid = duration_source(
        codec::DurationStyle::Abbreviated,
        codec::DurationUnit::Hours,
        codec::DurationUnit::Milliseconds,
        true,
    );
    let mut root_end = valid.clone();
    append_raw_key(&mut root_end, 100, 4);
    assert_invalid(&root_end, "root end-group");
    for wire in [6, 7] {
        let mut reserved = valid.clone();
        append_raw_key(&mut reserved, 100, wire);
        assert_invalid(&reserved, "reserved root wire");
    }
    let mut truncated_value = valid.clone();
    append_raw_key(&mut truncated_value, 100, 0);
    truncated_value.push(0x80);
    assert_invalid(&truncated_value, "truncated unknown scalar");
    let mut truncated_length = valid.clone();
    append_raw_key(&mut truncated_length, 100, 2);
    truncated_length.push(0x80);
    assert_invalid(&truncated_length, "truncated unknown length");
    let mut mismatched_group = valid.clone();
    append_raw_key(&mut mismatched_group, 100, 3);
    append_varint_field(&mut mismatched_group, 101, 9);
    append_raw_key(&mut mismatched_group, 102, 4);
    assert_invalid(&mismatched_group, "mismatched unknown group");

    let deep = deep_group_source((MAX_RECURSION + 1) as usize);
    assert_decode_limit(&deep, options(&deep), |limit| {
        matches!(limit, codec::DecodeLimit::Nesting { .. })
    });
}

fn assert_invalid(source: &[u8], label: &str) {
    let before = source.to_vec();
    let decode_options = options(source);
    let scalar = codec::decode_duration_format(source, decode_options);
    let reported = codec::decode_duration_format_with_report(source, decode_options);
    let scalar_error = scalar.expect_err("malformed Duration scalar unexpectedly decoded");
    let reported_error = reported.expect_err("malformed Duration report unexpectedly decoded");
    assert_eq!(source, before.as_slice(), "{label} modified its source");
    assert_eq!(
        scalar_error, reported_error,
        "{label} scalar/report failures are not deterministic"
    );
    assert!(
        scalar_error.resource_limit().is_none(),
        "{label} unexpectedly hit a resource limit: {:?}",
        scalar_error.resource_limit()
    );
    let write = codec::DurationFormatWrite::from_parts(
        codec::DurationStyle::FullNames,
        codec::DurationUnit::Minutes,
        codec::DurationUnit::Seconds,
        false,
    );
    let prepared = codec::prepare_duration_format_rewrite(source, write, decode_options);
    let rewritten = codec::rewrite_duration_format(source, write, decode_options);
    let preparation_error = prepared.expect_err("malformed Duration prepared unexpectedly");
    let rewrite_error = rewritten.expect_err("malformed Duration rewrite unexpectedly");
    assert_eq!(
        preparation_error, rewrite_error,
        "{label} prepare/rewrite failures are not deterministic"
    );
    assert!(
        preparation_error.resource_limit().is_none(),
        "{label} rewrite unexpectedly hit a resource limit"
    );
    observe_error(scalar_error);
    observe_error(reported_error);
    observe_error(preparation_error);
}

pub(super) fn exercise_invalid_writes() {
    let invalid_writes = [
        codec::DurationFormatWrite::new(3, 1, 1, false),
        codec::DurationFormatWrite::new(1, 3, 32, false),
        codec::DurationFormatWrite::new(1, 16, 4, false),
        codec::DurationFormatWrite::new(1, u32::MAX, 32, false),
        codec::DurationFormatWrite::new(1, 4, u32::MAX, true),
    ];
    for write in invalid_writes {
        let prepared = codec::prepare_duration_format_write(write, options(&[]));
        let canonical = codec::canonical_duration_format(write, options(&[]));
        let preparation_error = prepared.expect_err("invalid Duration write prepared");
        let canonical_error = canonical.expect_err("invalid Duration write encoded");
        assert_eq!(
            preparation_error, canonical_error,
            "invalid Duration canonical prepare/encode failures differ"
        );
        assert!(preparation_error.resource_limit().is_none());

        let prepared = codec::prepare_duration_format_rewrite(VALID, write, options(VALID));
        let rewritten = codec::rewrite_duration_format(VALID, write, options(VALID));
        let preparation_error = prepared.expect_err("invalid Duration rewrite prepared");
        let rewrite_error = rewritten.expect_err("invalid Duration rewrite encoded");
        assert_eq!(
            preparation_error, rewrite_error,
            "invalid Duration rewrite prepare/encode failures differ"
        );
        assert!(preparation_error.resource_limit().is_none());
        observe_error(preparation_error);
    }
}

pub(super) fn exercise_limit_guards() {
    let source = duration_source(
        codec::DurationStyle::Colon,
        codec::DurationUnit::Weeks,
        codec::DurationUnit::Weeks,
        false,
    );
    let write = codec::DurationFormatWrite::from_parts(
        codec::DurationStyle::FullNames,
        codec::DurationUnit::Weeks,
        codec::DurationUnit::Milliseconds,
        true,
    );

    let output_limited = options(&source).with_max_output_bytes(0);
    assert_prepare_limit(
        codec::prepare_duration_format_rewrite(&source, write, output_limited),
        |limit| matches!(limit, codec::DecodeLimit::OutputBytes { .. }),
        "rewrite output ceiling",
    );

    // Canonical preparation has no source to scan, so these probes exercise
    // each check_options branch directly.
    let canonical_write = codec::DurationFormatWrite::from_parts(
        codec::DurationStyle::Colon,
        codec::DurationUnit::Weeks,
        codec::DurationUnit::Milliseconds,
        true,
    );
    let message_limited = codec::DecodeOptions::new(
        12,
        MAX_OUTPUT_BYTES,
        MAX_FIELDS,
        MAX_WORK_BYTES,
        MAX_RECURSION,
        0,
        0,
        0,
    );
    assert_prepare_limit(
        codec::prepare_duration_format_write(canonical_write, message_limited),
        |limit| matches!(limit, codec::DecodeLimit::InputBytes { .. }),
        "canonical message ceiling",
    );
    let canonical_output_limited = codec::DecodeOptions::new(
        MAX_INPUT_BYTES,
        12,
        MAX_FIELDS,
        MAX_WORK_BYTES,
        MAX_RECURSION,
        0,
        0,
        0,
    );
    assert_prepare_limit(
        codec::prepare_duration_format_write(canonical_write, canonical_output_limited),
        |limit| matches!(limit, codec::DecodeLimit::OutputBytes { .. }),
        "canonical output ceiling",
    );
    let fields_limited = codec::DecodeOptions::new(
        MAX_INPUT_BYTES,
        MAX_OUTPUT_BYTES,
        4,
        MAX_WORK_BYTES,
        MAX_RECURSION,
        0,
        0,
        0,
    );
    assert_prepare_limit(
        codec::prepare_duration_format_write(canonical_write, fields_limited),
        |limit| matches!(limit, codec::DecodeLimit::Fields { .. }),
        "canonical fields ceiling",
    );
    let work_limited = codec::DecodeOptions::new(
        MAX_INPUT_BYTES,
        MAX_OUTPUT_BYTES,
        MAX_FIELDS,
        1,
        MAX_RECURSION,
        0,
        0,
        0,
    );
    assert_prepare_limit(
        codec::prepare_duration_format_write(canonical_write, work_limited),
        |limit| matches!(limit, codec::DecodeLimit::Work { .. }),
        "canonical work ceiling",
    );

    let prepared = codec::prepare_duration_format_rewrite(&source, write, options(&source))
        .expect("Duration limit guard prepare");
    let requirements = prepared.execution_requirements();
    let allocation_error = prepared
        .execute(codec::RewriteExecutionLimits::exact(requirements).with_allocations(0))
        .expect_err("Duration allocation ceiling accepted");
    assert!(matches!(
        allocation_error.resource_limit(),
        Some(codec::DecodeLimit::Allocation { .. })
    ));
    let retained_error = prepared
        .execute(
            codec::RewriteExecutionLimits::exact(requirements)
                .with_retained_bytes(requirements.retained_bytes() - 1),
        )
        .expect_err("Duration retained-byte ceiling accepted");
    assert!(matches!(
        retained_error.resource_limit(),
        Some(codec::DecodeLimit::Retained { .. })
    ));
    let scratch_output = prepared
        .execute(codec::RewriteExecutionLimits::exact(requirements).with_scratch_bytes(0))
        .expect("Duration zero scratch edge failed");
    assert_eq!(scratch_output.bytes().len(), requirements.output_bytes());
    observe_error(allocation_error);
    observe_error(retained_error);
    black_box(scratch_output);

    // Invalid recursion ceilings fail identically through both decode APIs.
    for recursion in [0, MAX_RECURSION + 1] {
        let limited = codec::DecodeOptions::new(
            MAX_INPUT_BYTES,
            MAX_OUTPUT_BYTES,
            MAX_FIELDS,
            MAX_WORK_BYTES,
            recursion,
            0,
            0,
            0,
        );
        assert_decode_limit(&source, limited, |limit| {
            matches!(limit, codec::DecodeLimit::Nesting { .. })
        });
    }
}

fn assert_prepare_limit<T: std::fmt::Debug>(
    result: Result<T, codec::DecodeError>,
    predicate: impl FnOnce(codec::DecodeLimit) -> bool,
    label: &str,
) {
    let error = result.expect_err("Duration preparation unexpectedly succeeded under a limit");
    let limit = error
        .resource_limit()
        .unwrap_or_else(|| panic!("{label} did not expose a typed limit"));
    assert!(predicate(limit), "unexpected {label}: {limit:?}");
    observe_error(error);
}

fn duration_source(
    style: codec::DurationStyle,
    largest: codec::DurationUnit,
    smallest: codec::DurationUnit,
    automatic: bool,
) -> Vec<u8> {
    duration_source_values(
        u64::from(codec::NATIVE_DURATION_FORMAT_TYPE),
        u64::from(style.native_value()),
        u64::from(largest.native_value()),
        u64::from(smallest.native_value()),
        u64::from(automatic),
    )
}

fn duration_source_values(
    format_type: u64,
    style: u64,
    largest: u64,
    smallest: u64,
    automatic: u64,
) -> Vec<u8> {
    let mut source = Vec::with_capacity(16);
    append_varint_field(&mut source, 1, format_type);
    append_varint_field(&mut source, 7, style);
    append_varint_field(&mut source, 15, largest);
    append_varint_field(&mut source, 16, smallest);
    append_varint_field(&mut source, 40, automatic);
    source
}

fn duration_source_without(omitted: u32) -> Vec<u8> {
    let mut source = Vec::new();
    for (field, value) in [
        (1, u64::from(codec::NATIVE_DURATION_FORMAT_TYPE)),
        (7, u64::from(codec::NATIVE_DURATION_STYLE_ABBREVIATED)),
        (15, u64::from(codec::NATIVE_DURATION_UNIT_HOURS)),
        (16, u64::from(codec::NATIVE_DURATION_UNIT_MILLISECONDS)),
        (40, 1),
    ] {
        if field != omitted {
            append_varint_field(&mut source, field, value);
        }
    }
    source
}

fn selected_value(field: u32) -> u64 {
    match field {
        1 => u64::from(codec::NATIVE_DURATION_FORMAT_TYPE),
        7 => u64::from(codec::NATIVE_DURATION_STYLE_ABBREVIATED),
        15 => u64::from(codec::NATIVE_DURATION_UNIT_HOURS),
        16 => u64::from(codec::NATIVE_DURATION_UNIT_MILLISECONDS),
        40 => 1,
        _ => unreachable!("selected Duration field is bounded"),
    }
}

fn raw_duration_source(noncanonical_key: Option<u32>, noncanonical_value: Option<u32>) -> Vec<u8> {
    let mut source = Vec::new();
    for (field, value) in [
        (1, u64::from(codec::NATIVE_DURATION_FORMAT_TYPE)),
        (7, u64::from(codec::NATIVE_DURATION_STYLE_ABBREVIATED)),
        (15, u64::from(codec::NATIVE_DURATION_UNIT_HOURS)),
        (16, u64::from(codec::NATIVE_DURATION_UNIT_MILLISECONDS)),
        (40, 1),
    ] {
        let key = if noncanonical_key == Some(field) {
            overlong_varint(u64::from(field) << 3)
        } else {
            encode_varint(u64::from(field) << 3)
        };
        let encoded_value = if noncanonical_value == Some(field) {
            overlong_varint(value)
        } else {
            encode_varint(value)
        };
        source.extend_from_slice(&key);
        source.extend_from_slice(&encoded_value);
    }
    source
}

fn unknown_wire_shapes_source() -> Vec<u8> {
    let mut source = Vec::new();
    append_varint_field(
        &mut source,
        1,
        u64::from(codec::NATIVE_DURATION_FORMAT_TYPE),
    );
    append_raw_varint_field(&mut source, 100, &[0x81, 0x00]);
    append_varint_field(
        &mut source,
        7,
        u64::from(codec::NATIVE_DURATION_STYLE_COLON),
    );
    append_wire_field(
        &mut source,
        101,
        1,
        &[0x01, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07, 0x08],
    );
    append_varint_field(
        &mut source,
        15,
        u64::from(codec::NATIVE_DURATION_UNIT_WEEKS),
    );
    append_wire_field(&mut source, 102, 2, &[0xde, 0xad, 0xbe, 0xef]);
    append_varint_field(
        &mut source,
        16,
        u64::from(codec::NATIVE_DURATION_UNIT_MILLISECONDS),
    );
    let mut group_body = Vec::new();
    append_raw_varint_field(&mut group_body, 104, &[0x81, 0x00]);
    append_wire_field(&mut group_body, 105, 5, &[0xca, 0xfe, 0xba, 0xbe]);
    append_group(&mut source, 103, &group_body);
    append_varint_field(&mut source, 40, 0);
    source
}

fn unknown_max_field_source() -> Vec<u8> {
    let mut source = duration_source(
        codec::DurationStyle::Abbreviated,
        codec::DurationUnit::Hours,
        codec::DurationUnit::Milliseconds,
        true,
    );
    append_raw_varint_field(&mut source, 0x1fff_ffff, &[0x81, 0x00]);
    source
}

fn deep_group_source(depth: usize) -> Vec<u8> {
    let mut source = duration_source(
        codec::DurationStyle::Abbreviated,
        codec::DurationUnit::Hours,
        codec::DurationUnit::Milliseconds,
        true,
    );
    for index in 0..depth {
        append_raw_key(
            &mut source,
            100 + u32::try_from(index).unwrap_or(u32::MAX),
            3,
        );
    }
    for index in (0..depth).rev() {
        append_raw_key(
            &mut source,
            100 + u32::try_from(index).unwrap_or(u32::MAX),
            4,
        );
    }
    source
}

fn append_group(output: &mut Vec<u8>, number: u32, body: &[u8]) {
    append_raw_key(output, number, 3);
    output.extend_from_slice(body);
    append_raw_key(output, number, 4);
}

fn append_wire_field(output: &mut Vec<u8>, number: u32, wire: u8, payload: &[u8]) {
    append_raw_key(output, number, wire);
    match wire {
        0 | 1 | 5 => output.extend_from_slice(payload),
        2 => {
            push_varint(output, payload.len() as u64);
            output.extend_from_slice(payload);
        },
        _ => output.extend_from_slice(payload),
    }
}

fn append_raw_varint_field(output: &mut Vec<u8>, number: u32, encoded_value: &[u8]) {
    append_raw_key(output, number, 0);
    output.extend_from_slice(encoded_value);
}

fn append_varint_field(output: &mut Vec<u8>, number: u32, value: u64) {
    append_raw_key(output, number, 0);
    push_varint(output, value);
}

fn append_raw_key(output: &mut Vec<u8>, number: u32, wire: u8) {
    push_varint(output, (u64::from(number) << 3) | u64::from(wire));
}

fn push_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

fn encode_varint(value: u64) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint(&mut output, value);
    output
}

fn overlong_varint(value: u64) -> Vec<u8> {
    let mut output = encode_varint(value);
    let final_byte = output.pop().expect("canonical varint has a final byte");
    output.push(final_byte | 0x80);
    output.push(0);
    output
}
