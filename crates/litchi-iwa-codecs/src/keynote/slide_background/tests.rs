use super::*;

fn options() -> DecodeOptions {
    DecodeOptions::new(1 << 20, 16).with_resource_limits(1 << 16, 1 << 24)
}

fn color_payload(
    model: i32,
    red: Option<f32>,
    green: Option<f32>,
    blue: Option<f32>,
    alpha: Option<f32>,
    rgb_space: Option<i32>,
) -> Vec<u8> {
    let mut output = Vec::new();
    append_varint_field(&mut output, COLOR_MODEL_FIELD, model as u64);
    if let Some(value) = red {
        append_fixed32_field(&mut output, COLOR_RED_FIELD, value);
    }
    if let Some(value) = green {
        append_fixed32_field(&mut output, COLOR_GREEN_FIELD, value);
    }
    if let Some(value) = blue {
        append_fixed32_field(&mut output, COLOR_BLUE_FIELD, value);
    }
    if let Some(value) = alpha {
        append_fixed32_field(&mut output, COLOR_ALPHA_FIELD, value);
    }
    if let Some(value) = rgb_space {
        append_varint_field(&mut output, COLOR_SPACE_FIELD, value as u64);
    }
    output
}

fn solid_fill() -> Vec<u8> {
    let color = color_payload(1, Some(0.1), Some(0.2), Some(0.3), Some(0.4), Some(1));
    let mut output = Vec::new();
    append_length_field(&mut output, FILL_COLOR_FIELD, &color);
    output
}

fn gradient_payload() -> Vec<u8> {
    gradient_payload_with(0, 0.0, 1.0, 0.5, 0.5)
}

fn gradient_payload_with(
    kind: u64,
    first_fraction: f32,
    second_fraction: f32,
    first_inflection: f32,
    second_inflection: f32,
) -> Vec<u8> {
    let mut output = Vec::new();
    append_varint_field(&mut output, GRADIENT_TYPE_FIELD, kind);
    for (red, fraction, inflection) in [
        (0.1, first_fraction, first_inflection),
        (0.9, second_fraction, second_inflection),
    ] {
        let color = color_payload(1, Some(red), Some(0.2), Some(0.3), Some(1.0), Some(1));
        let mut stop = Vec::new();
        append_length_field(&mut stop, STOP_COLOR_FIELD, &color);
        append_fixed32_field(&mut stop, STOP_FRACTION_FIELD, fraction);
        append_fixed32_field(&mut stop, STOP_INFLECTION_FIELD, inflection);
        append_length_field(&mut output, GRADIENT_STOP_FIELD, &stop);
    }
    append_fixed32_field(&mut output, GRADIENT_OPACITY_FIELD, 0.75);
    append_varint_field(&mut output, GRADIENT_ADVANCED_FIELD, 0);
    let mut angle = Vec::new();
    append_fixed32_field(&mut angle, ANGLE_RADIANS_FIELD, 1.25);
    append_length_field(&mut output, GRADIENT_ANGLE_FIELD, &angle);
    output
}

fn gradient_fill() -> Vec<u8> {
    let mut output = Vec::new();
    append_length_field(&mut output, FILL_GRADIENT_FIELD, &gradient_payload());
    output
}

fn advanced_gradient_fill() -> Vec<u8> {
    let mut payload = Vec::new();
    append_varint_field(&mut payload, GRADIENT_TYPE_FIELD, 0);
    for (red, fraction) in [
        (0.0, 0.0),
        (0.1, 0.1),
        (0.2, 0.2),
        (0.3, 0.3),
        (0.4, 0.4),
        (0.5, 0.5),
        (0.6, 0.6),
        (0.7, 0.7),
        (0.8, 0.8),
        (0.9, 0.9),
        (1.0, 1.0),
    ] {
        let color = color_payload(1, Some(red), Some(0.2), Some(0.3), Some(1.0), Some(1));
        let mut stop = Vec::new();
        append_length_field(&mut stop, STOP_COLOR_FIELD, &color);
        append_fixed32_field(&mut stop, STOP_FRACTION_FIELD, fraction);
        append_fixed32_field(&mut stop, STOP_INFLECTION_FIELD, 0.5);
        append_length_field(&mut payload, GRADIENT_STOP_FIELD, &stop);
    }
    append_fixed32_field(&mut payload, GRADIENT_OPACITY_FIELD, 0.75);
    append_varint_field(&mut payload, GRADIENT_ADVANCED_FIELD, 1);
    let mut angle = Vec::new();
    append_fixed32_field(&mut angle, ANGLE_RADIANS_FIELD, 1.25);
    append_length_field(&mut payload, GRADIENT_ANGLE_FIELD, &angle);

    root_field(FILL_GRADIENT_FIELD, &payload)
}

fn gradient_payload_with_transform() -> Vec<u8> {
    let mut payload = gradient_payload();
    let mut transform = Vec::new();
    append_unknown(&mut transform);
    append_length_field(&mut payload, GRADIENT_TRANSFORM_FIELD, &transform);
    payload
}

fn gradient_payload_with_nested_unknown_stop() -> Vec<u8> {
    let mut output = Vec::new();
    append_varint_field(&mut output, GRADIENT_TYPE_FIELD, 0);
    for (red, fraction, add_unknown) in [(0.1, 0.0, true), (0.9, 1.0, false)] {
        let color = color_payload(1, Some(red), Some(0.2), Some(0.3), Some(1.0), Some(1));
        let mut stop = Vec::new();
        append_length_field(&mut stop, STOP_COLOR_FIELD, &color);
        append_fixed32_field(&mut stop, STOP_FRACTION_FIELD, fraction);
        append_fixed32_field(&mut stop, STOP_INFLECTION_FIELD, 0.5);
        if add_unknown {
            append_unknown(&mut stop);
        }
        append_length_field(&mut output, GRADIENT_STOP_FIELD, &stop);
    }
    append_fixed32_field(&mut output, GRADIENT_OPACITY_FIELD, 0.75);
    append_varint_field(&mut output, GRADIENT_ADVANCED_FIELD, 0);
    let mut angle = Vec::new();
    append_fixed32_field(&mut angle, ANGLE_RADIANS_FIELD, 1.25);
    append_length_field(&mut output, GRADIENT_ANGLE_FIELD, &angle);
    output
}

fn root_field(number: u32, payload: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    append_length_field(&mut output, number, payload);
    output
}

fn overlong_unknown_varint_field(number: u32, value: u8) -> Vec<u8> {
    let tag = u64::from(number) << 3;
    let mut output = Vec::new();
    append_varint(&mut output, tag);
    let last = output.len() - 1;
    output[last] |= 0x80;
    output.push(0);
    output.push(value);
    output
}

fn overlong_unknown_length_field(number: u32, payload: &[u8]) -> Vec<u8> {
    let tag = (u64::from(number) << 3) | 2;
    let mut output = Vec::new();
    append_varint(&mut output, tag);
    let last = output.len() - 1;
    output[last] |= 0x80;
    output.push(0);
    output.extend_from_slice(&[0x81, 0x00]);
    output.extend_from_slice(payload);
    output
}

fn append_unknown(output: &mut Vec<u8>) -> Vec<u8> {
    let unknown = overlong_unknown_varint_field(100, 7);
    output.extend_from_slice(&unknown);
    unknown
}

fn typed_solid() -> BackgroundWrite<'static> {
    BackgroundWrite::Solid(ColorWrite::new(0.1, 0.2, 0.3, 0.4, RgbSpace::Srgb))
}

fn typed_gradient<'source>(stops: &'source [GradientStopWrite]) -> BackgroundWrite<'source> {
    BackgroundWrite::Gradient(GradientWrite {
        kind: GradientKind::Linear,
        stops,
        opacity: 0.75,
        advanced: false,
        angle_radians: 1.25,
    })
}

#[test]
fn empty_solid_image_and_opaque_payloads_project_lazily() {
    assert!(matches!(
        decode_slide_background(&[], options()).unwrap(),
        BackgroundSnapshot::None { .. }
    ));
    assert!(matches!(
        decode_slide_background(&solid_fill(), options()).unwrap(),
        BackgroundSnapshot::Solid { .. }
    ));
    assert!(matches!(
        decode_slide_background(&root_field(FILL_IMAGE_FIELD, &[]), options()).unwrap(),
        BackgroundSnapshot::Image { .. }
    ));
    let opaque = overlong_unknown_varint_field(100, 7);
    assert!(matches!(
        decode_slide_background(&opaque, options()).unwrap(),
        BackgroundSnapshot::Opaque { .. }
    ));
}

#[test]
fn required_duplicate_wire_and_finite_color_fields_are_strict() {
    let mut missing_model = Vec::new();
    append_fixed32_field(&mut missing_model, COLOR_RED_FIELD, 0.1);
    append_fixed32_field(&mut missing_model, COLOR_GREEN_FIELD, 0.2);
    append_fixed32_field(&mut missing_model, COLOR_BLUE_FIELD, 0.3);
    append_varint_field(&mut missing_model, COLOR_SPACE_FIELD, 1);
    let error = decode_slide_background(&root_field(FILL_COLOR_FIELD, &missing_model), options())
        .unwrap_err();
    assert_eq!(error.missing_required_field(), Some("TSP.Color.model"));

    let incomplete_rgb = encode_varint_field_for_test(COLOR_MODEL_FIELD, RGB_MODEL as u64);
    let error = decode_slide_background(&root_field(FILL_COLOR_FIELD, &incomplete_rgb), options())
        .unwrap_err();
    assert_eq!(error.missing_required_field(), Some("TSP.Color.r"));

    let mut duplicate = color_payload(1, Some(0.1), Some(0.2), Some(0.3), None, Some(1));
    append_varint_field(&mut duplicate, COLOR_MODEL_FIELD, 1);
    let error =
        decode_slide_background(&root_field(FILL_COLOR_FIELD, &duplicate), options()).unwrap_err();
    assert_eq!(error.duplicate_singular_field(), Some("TSP.Color.model"));

    let mut wrong_wire = Vec::new();
    append_fixed32_field(&mut wrong_wire, COLOR_MODEL_FIELD, 1.0);
    let error =
        decode_slide_background(&root_field(FILL_COLOR_FIELD, &wrong_wire), options()).unwrap_err();
    assert!(matches!(error.kind, DecodeErrorKind::Wire(_)));

    let nan = color_payload(1, Some(f32::NAN), Some(0.2), Some(0.3), None, Some(1));
    let error =
        decode_slide_background(&root_field(FILL_COLOR_FIELD, &nan), options()).unwrap_err();
    assert_eq!(
        error.noncanonical_reason(),
        Some("float scalar is not finite")
    );

    let out_of_range = color_payload(1, Some(1.01), Some(0.2), Some(0.3), None, Some(1));
    let error = decode_slide_background(&root_field(FILL_COLOR_FIELD, &out_of_range), options())
        .unwrap_err();
    assert_eq!(
        error.noncanonical_reason(),
        Some("color component outside [0,1]")
    );
}

#[test]
fn gradient_projection_retains_exact_stop_presence_and_optional_incomplete_is_opaque() {
    let source = gradient_fill();
    let (snapshot, report) = decode_slide_background_with_report(&source, options()).unwrap();
    let BackgroundSnapshot::Gradient { gradient, .. } = snapshot else {
        panic!("expected supported gradient");
    };
    assert_eq!(gradient.gradient_type, Some(0));
    assert_eq!(gradient.opacity.map(f32::to_bits), Some(0.75f32.to_bits()));
    let stops = gradient
        .stops(options())
        .collect::<Result<Vec<_>, _>>()
        .unwrap();
    assert_eq!(stops.len(), 2);
    assert_eq!(stops[0].fraction, Some(0.0));
    assert_eq!(stops[1].fraction, Some(1.0));
    assert!(report.fields > 8);

    let incomplete = root_field(FILL_GRADIENT_FIELD, &encode_varint_field_for_test(1, 0));
    assert!(matches!(
        decode_slide_background(&incomplete, options()).unwrap(),
        BackgroundSnapshot::Opaque { .. }
    ));

    let mut mixed = solid_fill();
    mixed.extend_from_slice(&gradient_fill());
    assert!(matches!(
        decode_slide_background(&mixed, options()).unwrap(),
        BackgroundSnapshot::Opaque { .. }
    ));
}

#[test]
fn for_source_allows_a_large_valid_gradient_within_its_work_ceiling() {
    let source = advanced_gradient_fill();
    let options = DecodeOptions::for_source(&source);
    let (snapshot, report) = decode_slide_background_with_report(&source, options).unwrap();
    assert!(matches!(snapshot, BackgroundSnapshot::Gradient { .. }));
    assert!(report.work_bytes <= source.len().saturating_mul(16));
}

#[test]
fn unsupported_simple_gradient_shapes_are_opaque_after_strict_scan() {
    for payload in [
        gradient_payload_with(0, 0.75, 0.25, 0.5, 0.5),
        gradient_payload_with(1, 0.0, 1.0, 0.5, 0.5),
        gradient_payload_with(0, 0.0, 1.0, 0.4, 0.5),
    ] {
        let source = root_field(FILL_GRADIENT_FIELD, &payload);
        assert!(matches!(
            decode_slide_background(&source, options()).unwrap(),
            BackgroundSnapshot::Opaque { .. }
        ));
    }
}

#[test]
fn image_nested_required_references_are_checked() {
    let missing_reference = root_field(
        FILL_IMAGE_FIELD,
        &root_field(IMAGE_DATABASE_DATA_FIELD, &[]),
    );
    let error = decode_slide_background(&missing_reference, options()).unwrap_err();
    assert_eq!(
        error.missing_required_field(),
        Some("TSP.Reference.identifier")
    );

    let reference = encode_varint_field_for_test(RESOURCE_IDENTIFIER_FIELD, 12);
    let mut duplicate = reference.clone();
    duplicate.extend_from_slice(&reference);
    let error = decode_slide_background(
        &root_field(
            FILL_IMAGE_FIELD,
            &root_field(IMAGE_DATABASE_DATA_FIELD, &duplicate),
        ),
        options(),
    )
    .unwrap_err();
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSP.Reference.identifier")
    );

    let wrong_wire = root_field(
        IMAGE_DATABASE_DATA_FIELD,
        &encode_fixed32_field_for_test(1, 12),
    );
    let error =
        decode_slide_background(&root_field(FILL_IMAGE_FIELD, &wrong_wire), options()).unwrap_err();
    assert!(matches!(error.kind, DecodeErrorKind::Wire(_)));
}

#[test]
fn selected_gradient_fields_remain_strict_even_when_semantics_are_opaque() {
    let mut duplicate_type = encode_varint_field_for_test(GRADIENT_TYPE_FIELD, 0);
    duplicate_type.extend_from_slice(&encode_varint_field_for_test(GRADIENT_TYPE_FIELD, 1));
    let error =
        decode_slide_background(&root_field(FILL_GRADIENT_FIELD, &duplicate_type), options())
            .unwrap_err();
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSD.GradientArchive.type")
    );

    let wrong_wire = encode_fixed32_field_for_test(GRADIENT_ADVANCED_FIELD, 0);
    let error = decode_slide_background(&root_field(FILL_GRADIENT_FIELD, &wrong_wire), options())
        .unwrap_err();
    assert!(matches!(error.kind, DecodeErrorKind::Wire(_)));

    let mut nonfinite = Vec::new();
    append_fixed32_field(&mut nonfinite, GRADIENT_OPACITY_FIELD, f32::INFINITY);
    let error = decode_slide_background(&root_field(FILL_GRADIENT_FIELD, &nonfinite), options())
        .unwrap_err();
    assert_eq!(
        error.noncanonical_reason(),
        Some("float scalar is not finite")
    );
}

#[test]
fn unknown_noncanonical_root_and_nested_fields_are_accepted_verbatim() {
    let mut color = color_payload(1, Some(0.1), Some(0.2), Some(0.3), None, Some(1));
    let nested_unknown = overlong_unknown_length_field(101, &[0x42]);
    color.extend_from_slice(&nested_unknown);
    let mut source = root_field(FILL_COLOR_FIELD, &color);
    let root_unknown = overlong_unknown_varint_field(100, 7);
    source.extend_from_slice(&root_unknown);
    let (snapshot, _) = decode_slide_background_with_report(&source, options()).unwrap();
    assert!(matches!(snapshot, BackgroundSnapshot::Solid { .. }));
    assert!(
        source
            .windows(root_unknown.len())
            .any(|window| window == root_unknown)
    );
    assert!(
        source
            .windows(nested_unknown.len())
            .any(|window| window == nested_unknown)
    );
}

#[test]
fn groups_are_rejected_at_root_and_nested_boundaries() {
    let root_group = [0x23, 0x24];
    assert!(decode_slide_background(&root_group, options()).is_err());
    let nested_group = [0x23, 0x24];
    let color = color_payload(1, Some(0.1), Some(0.2), Some(0.3), None, Some(1));
    let mut color_with_group = color;
    color_with_group.extend_from_slice(&nested_group);
    assert!(
        decode_slide_background(&root_field(FILL_COLOR_FIELD, &color_with_group), options())
            .is_err()
    );
}

#[test]
fn exact_fields_work_bytes_and_depth_boundaries_are_enforced() {
    let mut source = solid_fill();
    append_unknown(&mut source);
    append_unknown(&mut source);
    let exact_fields = DecodeOptions::new(source.len(), 16).with_resource_limits(32, 1 << 24);
    let (_, report) = decode_slide_background_with_report(&source, exact_fields).unwrap();
    let exact =
        DecodeOptions::new(source.len(), 16).with_resource_limits(report.fields, report.work_bytes);
    assert!(decode_slide_background(&source, exact).is_ok());
    let field_limited = exact.with_resource_limits(report.fields - 1, report.work_bytes);
    let error = decode_slide_background(&source, field_limited).unwrap_err();
    assert_eq!(
        error.field_limit_values(),
        Some((report.fields, report.fields - 1))
    );
    let work_limited = exact.with_resource_limits(report.fields, report.work_bytes - 1);
    let error = decode_slide_background(&source, work_limited).unwrap_err();
    assert_eq!(
        error.work_limit_values(),
        Some((report.work_bytes, report.work_bytes - 1))
    );
    let bytes_limited =
        DecodeOptions::new(source.len() - 1, 16).with_resource_limits(1 << 16, 1 << 24);
    assert!(matches!(
        decode_slide_background(&source, bytes_limited).unwrap_err().wire_resource_limit(),
        Some(WireResourceLimit::Bytes { observed, maximum })
            if observed == source.len() && maximum == source.len() - 1
    ));

    let gradient = gradient_fill();
    let exact_depth = DecodeOptions::new(1 << 20, 3).with_resource_limits(1 << 16, 1 << 24);
    assert!(decode_slide_background(&gradient, exact_depth).is_ok());
    let one_over = DecodeOptions::new(1 << 20, 2).with_resource_limits(1 << 16, 1 << 24);
    assert!(matches!(
        decode_slide_background(&gradient, one_over)
            .unwrap_err()
            .wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: 3,
            maximum: 2
        })
    ));
}

#[test]
fn solid_rewrite_preserves_unknown_root_and_color_framing() {
    let mut color = color_payload(1, Some(0.1), Some(0.2), Some(0.3), Some(0.4), Some(1));
    let color_unknown = overlong_unknown_varint_field(100, 7);
    color.extend_from_slice(&color_unknown);
    let mut source = root_field(FILL_COLOR_FIELD, &color);
    let root_unknown = append_unknown(&mut source);
    let (candidate, _) =
        rewrite_slide_background_with_report(&source, typed_solid(), options()).unwrap();
    assert!(
        candidate
            .windows(root_unknown.len())
            .any(|window| window == root_unknown)
    );
    assert!(
        candidate
            .windows(color_unknown.len())
            .any(|window| window == color_unknown)
    );
    let (noop, report) =
        rewrite_slide_background_with_report(&solid_fill(), typed_solid(), options()).unwrap();
    assert_eq!(noop, solid_fill());
    assert!(!report.changed);
    assert_eq!(report.allocations, 3);
}

#[test]
fn typed_gradient_rewrite_preserves_unknown_root_and_reads_every_stop() {
    let stops = [
        GradientStopWrite {
            color: ColorWrite::new(0.1, 0.2, 0.3, 1.0, RgbSpace::Srgb),
            fraction: 0.0,
            inflection: 0.5,
        },
        GradientStopWrite {
            color: ColorWrite::new(0.9, 0.2, 0.3, 1.0, RgbSpace::Srgb),
            fraction: 0.75,
            inflection: 0.5,
        },
    ];
    let mut source = gradient_fill();
    let unknown = append_unknown(&mut source);
    let (candidate, report) =
        rewrite_slide_background_with_report(&source, typed_gradient(&stops), options()).unwrap();
    assert!(report.changed);
    assert_eq!(report.allocations, 9);
    assert!(
        candidate
            .windows(unknown.len())
            .any(|window| window == unknown)
    );
    let (snapshot, _) = decode_slide_background_with_report(&candidate, options()).unwrap();
    let BackgroundSnapshot::Gradient { gradient, .. } = snapshot else {
        panic!("expected gradient readback");
    };
    let actual = gradient
        .stops(options())
        .collect::<Result<Vec<_>, _>>()
        .unwrap();
    assert_eq!(actual.len(), stops.len());
    for (actual, expected) in actual.into_iter().zip(stops) {
        assert_eq!(
            actual.fraction.map(f32::to_bits),
            Some(expected.fraction.to_bits())
        );
        assert_eq!(
            actual.inflection.map(f32::to_bits),
            Some(expected.inflection.to_bits())
        );
        assert!(
            actual
                .color
                .is_some_and(|actual| same_color_value(actual, expected.color))
        );
    }
}

#[test]
fn typed_gradient_rewrite_refuses_unmappable_nested_extensions() {
    let nested_gradient = gradient_payload_with_nested_unknown_stop();
    let source = root_field(FILL_GRADIENT_FIELD, &nested_gradient);
    let stops = [
        GradientStopWrite {
            color: ColorWrite::new(0.1, 0.2, 0.3, 1.0, RgbSpace::Srgb),
            fraction: 0.0,
            inflection: 0.5,
        },
        GradientStopWrite {
            color: ColorWrite::new(0.9, 0.2, 0.3, 1.0, RgbSpace::Srgb),
            fraction: 0.75,
            inflection: 0.5,
        },
    ];
    let error = rewrite_slide_background_with_report(&source, typed_gradient(&stops), options())
        .unwrap_err();
    assert_eq!(error.allocation_requested(), None);
}

#[test]
fn typed_gradient_rewrite_refuses_transforms_and_nested_extensions() {
    let source = root_field(FILL_GRADIENT_FIELD, &gradient_payload_with_transform());
    let stops = [
        GradientStopWrite {
            color: ColorWrite::new(0.1, 0.2, 0.3, 1.0, RgbSpace::Srgb),
            fraction: 0.0,
            inflection: 0.5,
        },
        GradientStopWrite {
            color: ColorWrite::new(0.9, 0.2, 0.3, 1.0, RgbSpace::Srgb),
            fraction: 0.75,
            inflection: 0.5,
        },
    ];
    let error = rewrite_slide_background_with_report(&source, typed_gradient(&stops), options())
        .unwrap_err();
    assert_eq!(error.allocation_requested(), None);
}

#[test]
fn rewrite_work_limit_is_aggregate_over_source_encode_and_readback() {
    let source = solid_fill();
    let (_, generous) = rewrite_slide_background_with_report(
        &source,
        typed_solid(),
        DecodeOptions::new(1 << 20, 16).with_resource_limits(1 << 16, 1 << 24),
    )
    .unwrap();
    let aggregate_limit = generous.work_bytes - 1;
    let options = DecodeOptions::new(1 << 20, 16).with_resource_limits(1 << 16, aggregate_limit);
    let error = rewrite_slide_background_with_report(&source, typed_solid(), options).unwrap_err();
    assert!(error.work_limit_values().is_some());
}

#[test]
fn oversized_option_reports_option_limit_not_source_length() {
    let options = DecodeOptions::new(usize::MAX, 16);
    let error = decode_slide_background(&[], options).unwrap_err();
    assert_eq!(
        error.wire_resource_limit(),
        Some(WireResourceLimit::Bytes {
            observed: usize::MAX,
            maximum: usize::try_from(buffa::MAX_MESSAGE_BYTES).unwrap(),
        })
    );
}

#[test]
fn rewrite_buffer_reservation_reports_allocation_mapping() {
    let error = try_vec(usize::MAX).unwrap_err();
    assert_eq!(error.allocation_requested(), Some(usize::MAX));
}

#[test]
fn bounded_scratch_reservation_respects_message_ceiling() {
    let output = try_vec_bounded(usize::MAX, 17).unwrap();
    assert!(output.capacity() <= 17);
}

#[test]
fn clear_and_raw_rewrites_count_handwritten_buffers() {
    let options = options();
    let (_, clear_report) =
        rewrite_slide_background_with_report(&solid_fill(), BackgroundWrite::Clear, options)
            .unwrap();
    assert_eq!(clear_report.allocations, 0);
    let raw = solid_fill();
    let (_, raw_report) =
        rewrite_slide_background_with_report(&[], BackgroundWrite::Raw(&raw), options).unwrap();
    assert_eq!(raw_report.allocations, 1);
}

fn encode_varint_field_for_test(number: u32, value: u64) -> Vec<u8> {
    let mut output = Vec::new();
    append_varint_field(&mut output, number, value);
    output
}

fn encode_fixed32_field_for_test(number: u32, value: u32) -> Vec<u8> {
    let mut output = Vec::new();
    append_varint(&mut output, (u64::from(number) << 3) | 5);
    output.extend_from_slice(&value.to_le_bytes());
    output
}
