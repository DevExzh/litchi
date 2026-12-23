use super::{
    AxisValueBound, AxisValueBounds, AxisValueSettings, AxisValueSettingsWrite, AxisValueSteps,
    DecodeLimit, DecodeOptions, Scale, decode_axis_value_settings,
    decode_axis_value_settings_with_report, prepare_axis_value_settings_rewrite,
    rewrite_axis_value_settings,
};

fn varint(mut value: u64) -> Vec<u8> {
    let mut output = Vec::new();
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
    output
}

fn i32_value(value: i32) -> u64 {
    if value < 0 {
        u64::MAX - u64::from(value.unsigned_abs()) + 1
    } else {
        value as u64
    }
}

fn field_i32(number: u32, value: i32) -> Vec<u8> {
    let mut output = varint(u64::from(number) << 3);
    output.extend(varint(i32_value(value)));
    output
}

fn field_bytes(number: u32, value: &[u8]) -> Vec<u8> {
    let mut output = varint((u64::from(number) << 3) | 2);
    output.extend(varint(value.len() as u64));
    output.extend(value);
    output
}

fn field_fixed64(number: u32, value: u64) -> Vec<u8> {
    let mut output = varint(u64::from(number) << 3 | 1);
    output.extend(value.to_le_bytes());
    output
}

fn bound(number: u32, value: f64) -> Vec<u8> {
    bound_with_unknown(number, value, false)
}

fn bound_with_unknown(number: u32, value: f64, unknown: bool) -> Vec<u8> {
    let mut nested = field_fixed64(1, value.to_bits());
    if unknown {
        nested.extend(field_i32(7, 44));
    }
    field_bytes(number, &nested)
}

fn start_group(number: u32) -> Vec<u8> {
    varint(u64::from(number) << 3 | 3)
}

fn end_group(number: u32) -> Vec<u8> {
    varint(u64::from(number) << 3 | 4)
}

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::for_source(source)
}

fn full_source() -> Vec<u8> {
    let mut source = field_i32(4, 3);
    source.extend(field_i32(5, 5));
    source.extend(field_i32(6, 2));
    source.extend(field_i32(8, 2));
    source.extend(bound(17, 30.0));
    source.extend(bound(18, -5.0));
    source.extend(field_i32(91, 7));
    source
}

#[test]
fn empty_payload_maps_to_automatic_settings() {
    let source = [];
    let snapshot = decode_axis_value_settings(&source, options(&source)).expect("empty");
    assert_eq!(snapshot.bounds(), AxisValueBounds::automatic());
    assert_eq!(snapshot.steps(), AxisValueSteps::automatic());
    assert_eq!(snapshot.scale(), Scale::Linear);
    assert!(!snapshot.scale_present());
    assert_eq!(snapshot.decades(), None);
}

#[test]
fn decodes_all_selected_fields_and_preserves_adjacent_decades() {
    let source = full_source();
    let (snapshot, report) =
        decode_axis_value_settings_with_report(&source, options(&source)).expect("full");
    assert_eq!(snapshot.decades(), Some(3));
    assert_eq!(snapshot.steps().major(), Some(5));
    assert_eq!(snapshot.steps().minor(), Some(2));
    assert_eq!(snapshot.scale(), Scale::Logarithmic);
    assert!(snapshot.scale_present());
    assert_eq!(snapshot.bounds().minimum().unwrap().value(), -5.0);
    assert_eq!(snapshot.bounds().maximum().unwrap().value(), 30.0);
    assert_eq!(report.source_bytes(), source.len());
    assert!(report.fields() >= 8);
    assert_eq!(snapshot.raw(), source.as_slice());
}

#[test]
fn bounds_rewrite_keeps_nested_unknown_bytes_and_outer_order() {
    let mut source = field_i32(4, 11);
    source.extend(bound_with_unknown(18, -5.0, true));
    source.extend(field_i32(91, 7));
    source.extend(bound(17, 30.0));
    let replacement = AxisValueBounds::new(
        Some(AxisValueBound::new(-1.0).unwrap()),
        Some(AxisValueBound::new(40.0).unwrap()),
    )
    .unwrap();
    let output = rewrite_axis_value_settings(
        &source,
        AxisValueSettingsWrite::preserve().with_bounds(replacement),
        options(&source),
    )
    .expect("bounds rewrite");
    let old_unknown = field_i32(7, 44);
    assert!(
        output
            .windows(old_unknown.len())
            .any(|window| window == old_unknown)
    );
    assert!(output.windows(2).any(|window| window == [0x92, 0x01]));
    let snapshot = decode_axis_value_settings(&output, options(&output)).expect("readback");
    assert_eq!(snapshot.bounds().minimum().unwrap().value(), -1.0);
    assert_eq!(snapshot.bounds().maximum().unwrap().value(), 40.0);
    assert_eq!(snapshot.decades(), Some(11));
}

#[test]
fn clear_bounds_removes_only_the_two_bound_fields() {
    let source = full_source();
    let output = rewrite_axis_value_settings(
        &source,
        AxisValueSettingsWrite::preserve().with_bounds(AxisValueBounds::automatic()),
        options(&source),
    )
    .expect("clear bounds");
    let snapshot = decode_axis_value_settings(&output, options(&output)).expect("readback");
    assert_eq!(snapshot.bounds(), AxisValueBounds::automatic());
    assert_eq!(snapshot.steps().major(), Some(5));
    assert_eq!(snapshot.steps().minor(), Some(2));
    assert_eq!(snapshot.scale(), Scale::Logarithmic);
    assert_eq!(snapshot.decades(), Some(3));
}

#[test]
fn steps_and_scale_rewrite_atomically() {
    let source = full_source();
    let steps = AxisValueSteps::new(Some(7), Some(0)).unwrap();
    let output = rewrite_axis_value_settings(
        &source,
        AxisValueSettingsWrite::preserve()
            .with_steps(steps)
            .with_scale(Scale::Linear),
        options(&source),
    )
    .expect("combined rewrite");
    let snapshot = decode_axis_value_settings(&output, options(&output)).expect("readback");
    assert_eq!(snapshot.steps(), steps);
    assert_eq!(snapshot.scale(), Scale::Linear);
    assert!(snapshot.scale_present());
}

#[test]
fn absent_linear_scale_stays_absent_for_effective_noop() {
    let source = field_i32(5, 4);
    let output = rewrite_axis_value_settings(
        &source,
        AxisValueSettingsWrite::preserve().with_scale(Scale::Linear),
        options(&source),
    )
    .expect("linear no-op");
    assert_eq!(output, source);
    assert!(
        !decode_axis_value_settings(&output, options(&output))
            .unwrap()
            .scale_present()
    );
}

#[test]
fn signed_zero_bound_changes_are_semantic_noops_in_both_directions() {
    let positive_zero = AxisValueBound::new(0.0).unwrap();
    let negative_zero = AxisValueBound::new(-0.0).unwrap();
    let maximum = AxisValueBound::new(1.0).unwrap();
    let positive_source = {
        let mut source = bound(17, maximum.value());
        source.extend(bound(18, positive_zero.value()));
        source
    };
    let negative_request = AxisValueBounds::new(Some(negative_zero), Some(maximum)).unwrap();
    let positive_output = rewrite_axis_value_settings(
        &positive_source,
        AxisValueSettingsWrite::preserve().with_bounds(negative_request),
        options(&positive_source),
    )
    .expect("positive zero source");
    assert_eq!(positive_output, positive_source);

    let negative_source = {
        let mut source = bound(17, maximum.value());
        source.extend(bound(18, negative_zero.value()));
        source
    };
    let positive_request = AxisValueBounds::new(Some(positive_zero), Some(maximum)).unwrap();
    let negative_output = rewrite_axis_value_settings(
        &negative_source,
        AxisValueSettingsWrite::preserve().with_bounds(positive_request),
        options(&negative_source),
    )
    .expect("negative zero source");
    assert_eq!(negative_output, negative_source);
}

#[test]
fn explicit_linear_and_unknown_negative_scale_round_trip() {
    let source = field_i32(8, -9);
    let snapshot = decode_axis_value_settings(&source, options(&source)).expect("negative");
    assert_eq!(snapshot.scale(), Scale::Unsupported(-9));
    let output = rewrite_axis_value_settings(
        &source,
        AxisValueSettingsWrite::preserve().with_explicit_scale(Scale::Linear),
        options(&source),
    )
    .expect("linear");
    assert_eq!(
        decode_axis_value_settings(&output, options(&output))
            .unwrap()
            .scale(),
        Scale::Linear
    );
    assert!(
        decode_axis_value_settings(&output, options(&output))
            .unwrap()
            .scale_present()
    );
    let expected = field_i32(8, 1);
    assert_eq!(output, expected);
}

#[test]
fn prepared_execution_reports_exact_requirements() {
    let source = full_source();
    let write = AxisValueSettingsWrite::preserve()
        .with_steps(AxisValueSteps::new(Some(9), Some(1)).unwrap());
    let prepared =
        prepare_axis_value_settings_rewrite(&source, write, options(&source)).expect("prepare");
    let requirements = prepared.execution_requirements();
    let output = prepared.execute(requirements.exact()).expect("execute");
    assert!(output.report().changed());
    assert_eq!(output.output().len(), requirements.output_bytes);
    assert_eq!(
        decode_axis_value_settings(output.output(), options(output.output()))
            .unwrap()
            .steps()
            .major(),
        Some(9)
    );
}

#[test]
fn rejects_duplicate_wrong_wire_noncanonical_and_invalid_nested_values() {
    let duplicate = [0x28, 0x01, 0x28, 0x02];
    assert!(decode_axis_value_settings(&duplicate, options(&duplicate)).is_err());
    let wrong_wire = [0x2b, 0x01];
    assert!(decode_axis_value_settings(&wrong_wire, options(&wrong_wire)).is_err());
    let noncanonical = [0x28, 0x80, 0x00];
    assert!(decode_axis_value_settings(&noncanonical, options(&noncanonical)).is_err());
    let missing = field_bytes(17, &[]);
    assert!(decode_axis_value_settings(&missing, options(&missing)).is_err());
    for value in [f64::NAN, f64::INFINITY, f64::NEG_INFINITY] {
        let nonfinite = bound(17, value);
        assert!(decode_axis_value_settings(&nonfinite, options(&nonfinite)).is_err());
    }
    let mut duplicate_inner = field_bytes(17, &{
        let mut value = field_fixed64(1, 1.0f64.to_bits());
        value.extend(field_fixed64(1, 2.0f64.to_bits()));
        value
    });
    assert!(decode_axis_value_settings(&duplicate_inner, options(&duplicate_inner)).is_err());
    let inverted = {
        let mut value = bound(18, 9.0);
        value.extend(bound(17, 1.0));
        value
    };
    assert!(decode_axis_value_settings(&inverted, options(&inverted)).is_err());
    duplicate_inner.clear();
}

#[test]
fn rejects_duplicate_for_each_known_singular_field() {
    let fields = [
        field_i32(4, 1),
        field_i32(5, 1),
        field_i32(6, 0),
        field_i32(8, 1),
        bound(17, 1.0),
        bound(18, 1.0),
    ];
    for field in fields {
        let mut duplicate = field.clone();
        duplicate.extend(field);
        let error = decode_axis_value_settings(&duplicate, options(&duplicate))
            .expect_err("duplicate singular field");
        assert!(error.duplicate_singular_field().is_some());
    }
}

#[test]
fn rejects_wrong_wire_and_truncation_for_each_known_field() {
    let wrong_wire = [
        field_fixed64(4, 1),
        field_fixed64(5, 1),
        field_fixed64(6, 1),
        field_fixed64(8, 1),
        field_i32(17, 1),
        field_i32(18, 1),
    ];
    for field in wrong_wire {
        assert!(decode_axis_value_settings(&field, options(&field)).is_err());
    }

    let truncated = [
        field_i32(4, 1),
        field_i32(5, 1),
        field_i32(6, 0),
        field_i32(8, 1),
        bound(17, 1.0),
        bound(18, 1.0),
    ];
    for mut field in truncated {
        field.pop();
        assert!(decode_axis_value_settings(&field, options(&field)).is_err());
    }
}

#[test]
fn rejects_u32_style_negative_int32_and_preserves_nested_unknown_groups() {
    // A negative int32 is canonical only as a sign-extended ten-byte
    // varint. This five-byte u32 encoding must never be truncated/cast.
    let noncanonical_negative = [0x28, 0xff, 0xff, 0xff, 0xff, 0x0f];
    let error = decode_axis_value_settings(&noncanonical_negative, options(&noncanonical_negative))
        .expect_err("five-byte u32 negative");
    assert!(error.noncanonical_reason().is_some());

    let mut nested = field_fixed64(1, 10.0f64.to_bits());
    nested.extend(start_group(2));
    nested.extend(field_i32(3, 44));
    nested.extend(end_group(2));
    let mut source = field_bytes(17, &nested);
    source.extend(bound(18, 0.0));
    let replacement = AxisValueBounds::new(
        Some(AxisValueBound::new(0.0).unwrap()),
        Some(AxisValueBound::new(11.0).unwrap()),
    )
    .unwrap();
    let output = rewrite_axis_value_settings(
        &source,
        AxisValueSettingsWrite::preserve().with_bounds(replacement),
        options(&source),
    )
    .expect("nested unknown group preservation");
    let unknown_group = {
        let mut bytes = start_group(2);
        bytes.extend(field_i32(3, 44));
        bytes.extend(end_group(2));
        bytes
    };
    assert!(
        output
            .windows(unknown_group.len())
            .any(|window| window == unknown_group)
    );
    assert_eq!(
        decode_axis_value_settings(&output, options(&output))
            .unwrap()
            .bounds()
            .maximum()
            .unwrap()
            .value(),
        11.0
    );
}

#[test]
fn rejects_unknown_group_depth_beyond_the_finite_limit() {
    let mut source = start_group(7);
    source.extend(start_group(8));
    source.extend(field_i32(9, 1));
    source.extend(end_group(8));
    source.extend(end_group(7));
    let error = decode_axis_value_settings(&source, options(&source).with_max_depth(2))
        .expect_err("nested unknown group depth");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Nesting { .. })
    ));
}

#[test]
fn rejects_negative_and_zero_major_or_negative_minor_steps() {
    for source in [field_i32(5, 0), field_i32(5, -1), field_i32(6, -1)] {
        assert!(decode_axis_value_settings(&source, options(&source)).is_err());
    }
}

#[test]
fn preserves_unknown_groups_and_rejects_unterminated_groups() {
    let mut source = vec![0x9b, 0x06, 0x08, 0x01, 0x9c, 0x06];
    source.extend(field_i32(5, 2));
    let output = rewrite_axis_value_settings(
        &source,
        AxisValueSettingsWrite::preserve().with_steps(AxisValueSteps::new(Some(3), None).unwrap()),
        options(&source),
    )
    .expect("group preservation");
    assert!(output.starts_with(&[0x9b, 0x06, 0x08, 0x01, 0x9c, 0x06]));
    let unterminated = [0x9b, 0x06, 0x08, 0x01];
    assert!(decode_axis_value_settings(&unterminated, options(&unterminated)).is_err());
}

#[test]
fn resource_limits_are_checked_before_candidate_allocation() {
    let source = full_source();
    let small = DecodeOptions::for_source(&source).with_max_output_bytes(source.len() - 1);
    let error = rewrite_axis_value_settings(
        &source,
        AxisValueSettingsWrite::preserve().with_scale(Scale::Logarithmic),
        small,
    )
    .expect_err("output limit");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Output { .. })
    ));
    let field_error = decode_axis_value_settings(
        &source,
        DecodeOptions::for_source(&source).with_max_fields(1),
    )
    .expect_err("field limit");
    assert!(matches!(
        field_error.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
    let retained_error = decode_axis_value_settings(
        &source,
        DecodeOptions::for_source(&source).with_max_retained_bytes(0),
    )
    .expect_err("retained-byte limit");
    assert!(matches!(
        retained_error.resource_limit(),
        Some(DecodeLimit::Retained { .. })
    ));
}

#[test]
fn aggregate_settings_constructor_is_copy_and_validated() {
    let bounds = AxisValueBounds::fixed(
        AxisValueBound::new(-1.0).unwrap(),
        AxisValueBound::new(1.0).unwrap(),
    )
    .unwrap();
    let steps = AxisValueSteps::new(Some(4), Some(2)).unwrap();
    let settings = AxisValueSettings::new(bounds, steps, Scale::Logarithmic);
    assert_eq!(settings.bounds(), bounds);
    assert_eq!(settings.steps(), steps);
    assert_eq!(settings.scale(), Scale::Logarithmic);
    assert!(
        AxisValueBounds::new(
            Some(AxisValueBound::new(2.0).unwrap()),
            Some(AxisValueBound::new(1.0).unwrap()),
        )
        .is_err()
    );
    assert!(AxisValueBound::new(f64::INFINITY).is_err());
}
