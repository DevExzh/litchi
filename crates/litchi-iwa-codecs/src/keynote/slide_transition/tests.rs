use super::{
    Budget, DecodeError, DecodeOptions, WireResourceLimit, decode_slide_node_has_transition,
    decode_slide_transition, preflight_slide_transition, validate_opaque_color,
    validate_opaque_path,
};

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(source.len().max(1), 8)
}

fn push_varint(mut value: u64, output: &mut Vec<u8>) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

fn push_overlong_varint(value: u64, output: &mut Vec<u8>) {
    let start = output.len();
    push_varint(value, output);
    *output.last_mut().expect("canonical varint has one byte") |= 0x80;
    output.push(0);
    debug_assert!(output.len() >= start + 2);
}

fn varint_field(number: u32, value: u64) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint(u64::from(number) << 3, &mut output);
    push_varint(value, &mut output);
    output
}

fn fixed32_field(number: u32, value: f32) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint((u64::from(number) << 3) | 5, &mut output);
    output.extend_from_slice(&value.to_le_bytes());
    output
}

fn fixed64_field(number: u32, value: f64) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint((u64::from(number) << 3) | 1, &mut output);
    output.extend_from_slice(&value.to_le_bytes());
    output
}

fn length_field(number: u32, payload: &[u8]) -> Vec<u8> {
    let mut output = Vec::with_capacity(payload.len() + 8);
    push_varint((u64::from(number) << 3) | 2, &mut output);
    push_varint(payload.len() as u64, &mut output);
    output.extend_from_slice(payload);
    output
}

fn slide(attributes: &[u8]) -> Vec<u8> {
    let transition = length_field(2, attributes);
    length_field(4, &transition)
}

fn with_animation(animation: &[u8]) -> Vec<u8> {
    slide(&length_field(8, animation))
}

fn error<T>(result: Result<T, DecodeError>) -> DecodeError {
    match result {
        Err(error) => error,
        Ok(_) => panic!("malformed selected transition field unexpectedly decoded"),
    }
}

#[test]
fn projects_every_modern_field_and_borrows_opaque_payloads()
-> Result<(), Box<dyn std::error::Error>> {
    let mut animation = Vec::new();
    animation.extend(length_field(1, b"dissolve"));
    animation.extend(length_field(2, b"in"));
    animation.extend(fixed64_field(3, 1.25));
    animation.extend(varint_field(4, 9));
    animation.extend(fixed64_field(5, 0.5));
    animation.extend(varint_field(6, 1));
    animation.extend(length_field(7, &[0xff, 0x00]));
    animation.extend(length_field(8, &[0x80]));
    animation.extend(length_field(9, &[0x81]));
    animation.extend(length_field(10, &[0x82]));
    animation.extend(varint_field(11, 42));
    animation.extend(fixed64_field(12, 3.5));
    animation.extend(length_field(13, b"curve-a"));
    animation.extend(length_field(14, b"curve-b"));
    animation.extend(length_field(15, b"curve-c"));
    animation.extend(varint_field(16, 0));
    let mut attributes = length_field(8, &animation);
    attributes.extend(fixed32_field(9, 2.5));
    attributes.extend(varint_field(10, 12));
    attributes.extend(varint_field(11, 13));
    attributes.extend(varint_field(12, 1));
    attributes.extend(varint_field(13, 0));
    attributes.extend(varint_field(15, 5));
    attributes.extend(varint_field(16, u64::MAX));
    attributes.extend(varint_field(17, 1));
    attributes.extend(fixed32_field(18, 88.0));
    let source = slide(&attributes);

    let snapshot = decode_slide_transition(&source, options(&source))?;
    let settings = snapshot.settings;
    assert!(!settings.has_legacy_database_fields);
    assert_eq!(settings.custom_twist, Some(2.5));
    assert_eq!(settings.custom_mosaic_size, Some(12));
    assert_eq!(settings.custom_mosaic_type, Some(13));
    assert_eq!(settings.custom_bounce, Some(true));
    assert_eq!(
        settings.custom_magic_move_fade_unmatched_objects,
        Some(false)
    );
    assert_eq!(settings.custom_timing_curve, Some(5));
    assert_eq!(settings.custom_text_delivery_type, Some(-1));
    assert_eq!(settings.custom_motion_blur, Some(true));
    assert_eq!(settings.custom_travel_distance, Some(88.0));
    let animation = settings.animation.expect("animation is present");
    assert_eq!(animation.animation_type, Some("dissolve"));
    assert_eq!(animation.effect, Some("in"));
    assert_eq!(animation.duration, Some(1.25));
    assert_eq!(animation.direction, Some(9));
    assert_eq!(animation.delay, Some(0.5));
    assert_eq!(animation.is_automatic, Some(true));
    assert_eq!(animation.color, Some(&[0xff, 0x00][..]));
    assert_eq!(animation.custom_effect_timing_curve_1, Some(&[0x80][..]));
    assert_eq!(animation.custom_effect_timing_curve_2, Some(&[0x81][..]));
    assert_eq!(animation.custom_effect_timing_curve_3, Some(&[0x82][..]));
    assert_eq!(animation.random_number_seed, Some(42));
    assert_eq!(animation.custom_detail, Some(3.5));
    assert_eq!(
        animation.custom_effect_timing_curve_theme_name_1,
        Some("curve-a")
    );
    assert_eq!(
        animation.custom_effect_timing_curve_theme_name_2,
        Some("curve-b")
    );
    assert_eq!(
        animation.custom_effect_timing_curve_theme_name_3,
        Some("curve-c")
    );
    assert_eq!(animation.writing_direction_is_rtl, Some(false));
    let color = animation.color.expect("color payload is present");
    assert!(core::ptr::eq(
        color.as_ptr(),
        source[color_offset(&source, color)..].as_ptr()
    ));
    Ok(())
}

fn color_offset(source: &[u8], color: &[u8]) -> usize {
    let start = source.as_ptr() as usize;
    let value = color.as_ptr() as usize;
    value.checked_sub(start).expect("borrow points into source")
}

#[test]
fn every_selected_animation_and_custom_field_preserves_presence()
-> Result<(), Box<dyn std::error::Error>> {
    let animation_fields = [
        length_field(1, b"type"),
        length_field(2, b"effect"),
        fixed64_field(3, 1.0),
        varint_field(4, 1),
        fixed64_field(5, 2.0),
        varint_field(6, 0),
        length_field(7, &[1]),
        length_field(8, &[2]),
        length_field(9, &[3]),
        length_field(10, &[4]),
        varint_field(11, 5),
        fixed64_field(12, 6.0),
        length_field(13, b"one"),
        length_field(14, b"two"),
        length_field(15, b"three"),
        varint_field(16, 1),
    ];
    for (index, field) in animation_fields.iter().enumerate() {
        let source = with_animation(field);
        let animation = decode_slide_transition(&source, options(&source))?
            .settings
            .animation
            .expect("one selected field retains an animation envelope");
        assert!(animation_present(animation, index as u32 + 1));
    }
    let custom_fields = [
        fixed32_field(9, 1.0),
        varint_field(10, 1),
        varint_field(11, 1),
        varint_field(12, 0),
        varint_field(13, 1),
        varint_field(15, 1),
        varint_field(16, u64::MAX),
        varint_field(17, 0),
        fixed32_field(18, 2.0),
    ];
    for (index, field) in custom_fields.iter().enumerate() {
        let source = slide(field);
        let settings = decode_slide_transition(&source, options(&source))?.settings;
        assert!(custom_present(
            settings,
            [9, 10, 11, 12, 13, 15, 16, 17, 18][index]
        ));
        assert!(settings.animation.is_none());
    }
    let legacy = slide(&length_field(1, b"legacy"));
    let settings = decode_slide_transition(&legacy, options(&legacy))?.settings;
    assert!(settings.has_legacy_database_fields);
    assert!(settings.animation.is_none());
    Ok(())
}

#[test]
fn unknown_nested_fields_are_skipped_without_retention_or_normalization()
-> Result<(), Box<dyn std::error::Error>> {
    let mut animation = length_field(1, b"known");
    animation.extend(varint_field(92, 77));
    let mut attributes = length_field(8, &animation);
    attributes.extend(length_field(91, &[0xff, 0x00]));
    let source = slide(&attributes);
    let snapshot = decode_slide_transition(&source, options(&source))?;
    assert_eq!(
        snapshot
            .settings
            .animation
            .expect("known animation is retained")
            .animation_type,
        Some("known")
    );
    Ok(())
}

#[test]
fn opaque_validation_charges_aggregate_scanned_bytes() {
    let nested = length_field(1, &[]);
    let source = length_field(7, &nested);
    assert_eq!(source.len(), 4);
    let error = validate_opaque_path(&source, DecodeOptions::new(5, 8)).unwrap_err();
    assert_eq!(
        error.wire_resource_limit(),
        Some(WireResourceLimit::Bytes {
            observed: 6,
            maximum: 5,
        })
    );
}

#[test]
fn opaque_validation_enforces_exact_field_cap() {
    let mut source = varint_field(1, 1);
    source.extend(fixed32_field(3, 1.0));
    let limited = DecodeOptions::new(64, 8).with_resource_limits(1, usize::MAX);
    assert_eq!(
        validate_opaque_color(&source, limited)
            .unwrap_err()
            .field_limit_values(),
        Some((2, 1))
    );
    let exact = DecodeOptions::new(64, 8).with_resource_limits(2, usize::MAX);
    assert!(validate_opaque_color(&source, exact).is_ok());
}

#[test]
fn opaque_unknown_fields_retain_noncanonical_framing_acceptance() {
    let mut source = varint_field(1, 1);
    push_overlong_varint((20_u64 << 3) | 2, &mut source);
    source.push(0);
    assert!(validate_opaque_color(&source, DecodeOptions::new(64, 8)).is_ok());

    let mut path = Vec::new();
    push_overlong_varint((20_u64 << 3) | 2, &mut path);
    path.push(0);
    assert!(validate_opaque_path(&path, DecodeOptions::new(64, 8)).is_ok());
}

#[test]
fn opaque_unknown_groups_are_rejected() {
    let mut source = varint_field(1, 1);
    push_varint((20_u64 << 3) | 3, &mut source);
    push_varint((20_u64 << 3) | 4, &mut source);
    assert!(validate_opaque_color(&source, DecodeOptions::new(64, 8)).is_err());

    let mut path = Vec::new();
    push_varint((20_u64 << 3) | 3, &mut path);
    push_varint((20_u64 << 3) | 4, &mut path);
    assert!(validate_opaque_path(&path, DecodeOptions::new(64, 8)).is_err());
}

#[test]
fn opaque_codec_enforces_color_and_nested_path_schema() {
    let options = DecodeOptions::new(1_024, 8);
    assert!(validate_opaque_color(&varint_field(1, 1), options).is_ok());
    assert_eq!(
        validate_opaque_color(&[], options)
            .unwrap_err()
            .missing_required_field(),
        Some("transition color model field")
    );
    let mut duplicate_model = varint_field(1, 1);
    duplicate_model.extend(varint_field(1, 1));
    assert_eq!(
        validate_opaque_color(&duplicate_model, options)
            .unwrap_err()
            .duplicate_singular_field(),
        Some("transition color field")
    );
    let mut non_finite_color = varint_field(1, 1);
    non_finite_color.extend(fixed32_field(3, f32::NAN));
    assert_eq!(
        validate_opaque_color(&non_finite_color, options)
            .unwrap_err()
            .noncanonical_reason(),
        Some("opaque transition float scalar")
    );

    assert!(validate_opaque_path(&[], options).is_ok());
    let valid_connection = length_field(7, &length_field(1, &[]));
    assert!(validate_opaque_path(&valid_connection, options).is_ok());
    assert!(validate_opaque_path(&length_field(7, &[]), options).is_err());

    let valid_subpath = length_field(8, &length_field(1, &varint_field(2, 0)));
    assert!(validate_opaque_path(&valid_subpath, options).is_ok());
    assert!(validate_opaque_path(&length_field(8, &length_field(1, &[])), options).is_err());

    let typed_element = length_field(5, &length_field(3, &length_field(1, &varint_field(1, 1))));
    assert!(validate_opaque_path(&typed_element, options).is_ok());
    let empty_element = length_field(5, &length_field(3, &length_field(1, &[])));
    assert!(validate_opaque_path(&empty_element, options).is_err());

    let incomplete_point = length_field(3, &length_field(2, &fixed32_field(1, 0.0)));
    assert!(validate_opaque_path(&incomplete_point, options).is_err());
    assert!(validate_opaque_path(&length_field(9, &[0xff]), options).is_err());
    assert!(validate_opaque_path(&varint_field(1, 2), options).is_err());
    assert!(
        validate_opaque_path(&length_field(4, &fixed32_field(2, f32::INFINITY)), options).is_err()
    );
}

#[test]
fn opaque_validation_allows_exact_nesting_boundary() {
    let nested = length_field(1, &[]);
    let source = length_field(7, &nested);
    let exact = DecodeOptions::new(64, 2).with_resource_limits(usize::MAX, usize::MAX);
    assert!(validate_opaque_path(&source, exact).is_ok());
    let below = DecodeOptions::new(64, 1).with_resource_limits(usize::MAX, usize::MAX);
    assert_eq!(
        validate_opaque_path(&source, below)
            .unwrap_err()
            .wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: 2,
            maximum: 1,
        })
    );
}

fn animation_present(animation: super::AnimationSnapshot<'_>, field: u32) -> bool {
    match field {
        1 => animation.animation_type.is_some(),
        2 => animation.effect.is_some(),
        3 => animation.duration.is_some(),
        4 => animation.direction.is_some(),
        5 => animation.delay.is_some(),
        6 => animation.is_automatic.is_some(),
        7 => animation.color.is_some(),
        8 => animation.custom_effect_timing_curve_1.is_some(),
        9 => animation.custom_effect_timing_curve_2.is_some(),
        10 => animation.custom_effect_timing_curve_3.is_some(),
        11 => animation.random_number_seed.is_some(),
        12 => animation.custom_detail.is_some(),
        13 => animation.custom_effect_timing_curve_theme_name_1.is_some(),
        14 => animation.custom_effect_timing_curve_theme_name_2.is_some(),
        15 => animation.custom_effect_timing_curve_theme_name_3.is_some(),
        16 => animation.writing_direction_is_rtl.is_some(),
        _ => false,
    }
}

fn custom_present(settings: super::TransitionSettingsSnapshot<'_>, field: u32) -> bool {
    match field {
        9 => settings.custom_twist.is_some(),
        10 => settings.custom_mosaic_size.is_some(),
        11 => settings.custom_mosaic_type.is_some(),
        12 => settings.custom_bounce.is_some(),
        13 => settings.custom_magic_move_fade_unmatched_objects.is_some(),
        15 => settings.custom_timing_curve.is_some(),
        16 => settings.custom_text_delivery_type.is_some(),
        17 => settings.custom_motion_blur.is_some(),
        18 => settings.custom_travel_distance.is_some(),
        _ => false,
    }
}

#[test]
fn strict_preflight_rejects_required_duplicate_wrong_wire_and_noncanonical_selected_fields() {
    let missing_slide = error(decode_slide_transition(&[], DecodeOptions::new(1, 8)));
    assert_eq!(
        missing_slide.missing_required_field(),
        Some("KN.SlideArchive.transition")
    );
    let missing_attributes = error(decode_slide_transition(
        &length_field(4, &[]),
        DecodeOptions::new(2, 8),
    ));
    assert_eq!(
        missing_attributes.missing_required_field(),
        Some("KN.TransitionArchive.attributes")
    );

    let mut duplicate_animation = length_field(2, b"one");
    duplicate_animation.extend(length_field(2, b"two"));
    let duplicate = error(decode_slide_transition(
        &with_animation(&duplicate_animation),
        options(&with_animation(&duplicate_animation)),
    ));
    assert_eq!(
        duplicate.duplicate_singular_field(),
        Some("KN.AnimationAttributesArchive.effect")
    );

    let wrong_animation = with_animation(&varint_field(2, 1));
    assert!(
        !error(decode_slide_transition(
            &wrong_animation,
            options(&wrong_animation)
        ))
        .to_string()
        .is_empty()
    );
    let wrong_custom = slide(&length_field(9, b"not a float"));
    assert!(
        !error(decode_slide_transition(
            &wrong_custom,
            options(&wrong_custom)
        ))
        .to_string()
        .is_empty()
    );

    let mut noncanonical_key = Vec::new();
    push_overlong_varint((4_u64 << 3) | 2, &mut noncanonical_key);
    let transition = length_field(2, &[]);
    push_varint(transition.len() as u64, &mut noncanonical_key);
    noncanonical_key.extend_from_slice(&transition);
    assert_eq!(
        error(decode_slide_transition(
            &noncanonical_key,
            options(&noncanonical_key)
        ))
        .noncanonical_reason(),
        Some("protobuf field key")
    );

    let mut noncanonical_transition_size = Vec::new();
    push_varint((4_u64 << 3) | 2, &mut noncanonical_transition_size);
    push_overlong_varint(transition.len() as u64, &mut noncanonical_transition_size);
    noncanonical_transition_size.extend_from_slice(&transition);
    assert_eq!(
        error(decode_slide_transition(
            &noncanonical_transition_size,
            options(&noncanonical_transition_size)
        ))
        .noncanonical_reason(),
        Some("length-delimited size")
    );

    let mut noncanonical_direction = Vec::new();
    push_varint(4_u64 << 3, &mut noncanonical_direction);
    push_overlong_varint(1, &mut noncanonical_direction);
    let source = with_animation(&noncanonical_direction);
    assert_eq!(
        error(decode_slide_transition(&source, options(&source))).noncanonical_reason(),
        Some("protobuf varint value")
    );

    let bad_bool = with_animation(&varint_field(6, 2));
    assert_eq!(
        error(decode_slide_transition(&bad_bool, options(&bad_bool))).noncanonical_reason(),
        Some("bool scalar is not zero or one")
    );
}

#[test]
fn node_flag_is_required_canonical_and_cross_checked() -> Result<(), Box<dyn std::error::Error>> {
    let source = varint_field(7, 1);
    assert!(decode_slide_node_has_transition(&source, options(&source))?);
    let absent = error(decode_slide_node_has_transition(
        &[],
        DecodeOptions::new(1, 8),
    ));
    assert_eq!(
        absent.missing_required_field(),
        Some("KN.SlideNodeArchive.hasTransition")
    );
    let mut duplicate = varint_field(7, 0);
    duplicate.extend(varint_field(7, 1));
    assert_eq!(
        error(decode_slide_node_has_transition(
            &duplicate,
            options(&duplicate)
        ))
        .duplicate_singular_field(),
        Some("KN.SlideNodeArchive.hasTransition")
    );
    let invalid = varint_field(7, 2);
    assert_eq!(
        error(decode_slide_node_has_transition(
            &invalid,
            options(&invalid)
        ))
        .noncanonical_reason(),
        Some("bool scalar is not zero or one")
    );
    Ok(())
}

#[test]
fn finite_limits_are_enforced_before_projection() {
    let source = slide(&[]);
    let unlimited =
        DecodeOptions::new(source.len(), 8).with_resource_limits(usize::MAX, usize::MAX);
    let mut budget = Budget::new(unlimited);
    let _ = preflight_slide_transition(&source, unlimited, &mut budget).expect("preflight");
    let baseline =
        DecodeOptions::new(source.len(), 8).with_resource_limits(budget.fields, budget.work);
    assert!(decode_slide_transition(&source, baseline).is_ok());
    assert_eq!(
        error(decode_slide_transition(
            &source,
            DecodeOptions::new(source.len() - 1, 8)
                .with_resource_limits(budget.fields, budget.work)
        ))
        .wire_resource_limit(),
        Some(WireResourceLimit::Bytes {
            observed: source.len(),
            maximum: source.len() - 1
        })
    );
    assert_eq!(
        error(decode_slide_transition(
            &source,
            DecodeOptions::new(source.len(), 8).with_resource_limits(0, budget.work)
        ))
        .field_limit_values(),
        Some((1, 0))
    );
    assert_eq!(
        error(decode_slide_transition(
            &source,
            DecodeOptions::new(source.len(), 8)
                .with_resource_limits(budget.fields, budget.work - 1)
        ))
        .work_limit_values(),
        Some((budget.work, budget.work - 1))
    );
    assert_eq!(
        error(decode_slide_transition(
            &source,
            DecodeOptions::new(source.len(), 8)
                .with_resource_limits(budget.fields - 1, budget.work)
        ))
        .field_limit_values(),
        Some((budget.fields, budget.fields - 1))
    );
    assert!(
        !error(decode_slide_transition(
            &source,
            DecodeOptions::new(source.len() - 1, 8)
        ))
        .to_string()
        .is_empty()
    );
    assert!(
        !error(decode_slide_transition(
            &source,
            DecodeOptions::new(source.len(), 0)
        ))
        .to_string()
        .is_empty()
    );
    let animation = with_animation(&length_field(1, b"x"));
    assert!(
        !error(decode_slide_transition(
            &animation,
            DecodeOptions::new(animation.len(), 2)
        ))
        .to_string()
        .is_empty()
    );
}
