use super::{
    ATTRIBUTES_ANIMATION_FIELD, AnimationSnapshot, Budget, DecodeError, DecodeOptions,
    SLIDE_TRANSITION_FIELD, SlideTransitionSnapshot, StrictFields, TRANSITION_ATTRIBUTES_FIELD,
    TransitionSettingsSnapshot, WireResourceLimit, decode_int32, mark_singular,
    require_canonical_bool, require_canonical_int32, utf8,
};
use litchi_iwa_protos::buffa_keynote_slide_transition_generated::LitchiIwaProjection as projection;

/// Decode selected transition attributes from a complete `KN.SlideArchive`.
///
/// Strict preflight runs before the hidden Buffa lazy view, so malformed
/// selected fields cannot use Buffa's more permissive last-one-wins behavior.
pub fn decode_slide_transition<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<SlideTransitionSnapshot<'source>, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    let strict = preflight_slide_transition(source, options, &mut budget)?;
    let view: projection::KeynoteSlideTransitionArchiveLazyView<'source> =
        options.buffa().decode_lazy_view(source)?;
    let projected = force_slide_transition_projection(&view)?;
    if !same_projected_transition(&projected, &strict) {
        return Err(DecodeError::projection());
    }
    Ok(strict)
}

/// Decode the required `KN.SlideNodeArchive.hasTransition` flag.
pub fn decode_slide_node_has_transition(
    source: &[u8],
    options: DecodeOptions,
) -> Result<bool, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    let strict = preflight_slide_node_transition(source, options, &mut budget)?;
    let view: projection::KeynoteSlideNodeTransitionArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    if !view.has_has_transition() || view.has_transition != strict {
        return Err(DecodeError::projection());
    }
    Ok(strict)
}

pub(super) fn validate_decode_input(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    const MAX_RECURSION_LIMIT: u32 = 64;
    let max_buffa_message_bytes = usize::try_from(buffa::MAX_MESSAGE_BYTES)
        .map_err(|_conversion| DecodeError::projection())?;
    if options.max_message_bytes > max_buffa_message_bytes {
        return Err(DecodeError::resource(WireResourceLimit::Bytes {
            observed: options.max_message_bytes,
            maximum: max_buffa_message_bytes,
        }));
    }
    if source.len() > options.max_message_bytes {
        return Err(DecodeError::resource(WireResourceLimit::Bytes {
            observed: source.len(),
            maximum: options.max_message_bytes,
        }));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION_LIMIT {
        return Err(DecodeError::resource(WireResourceLimit::Nesting {
            observed: options.recursion_limit,
            maximum: MAX_RECURSION_LIMIT,
        }));
    }
    Ok(())
}

pub(super) fn preflight_slide_transition<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<SlideTransitionSnapshot<'source>, DecodeError> {
    budget.charge(source, options)?;
    let mut transition = None;
    for field_result in StrictFields::new(source, options.recursion_limit) {
        let field = field_result?;
        if field.number == SLIDE_TRANSITION_FIELD {
            if transition.is_some() {
                return Err(DecodeError::duplicate_singular(
                    "KN.SlideArchive.transition",
                ));
            }
            transition = Some(preflight_transition(
                field.length_delimited()?,
                options.descend()?,
                budget,
            )?);
        }
    }
    Ok(SlideTransitionSnapshot {
        settings: transition
            .ok_or_else(|| DecodeError::missing_required("KN.SlideArchive.transition"))?,
    })
}

fn preflight_transition<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<TransitionSettingsSnapshot<'source>, DecodeError> {
    budget.charge(source, options)?;
    let mut attributes = None;
    for field_result in StrictFields::new(source, options.recursion_limit) {
        let field = field_result?;
        if field.number == TRANSITION_ATTRIBUTES_FIELD {
            if attributes.is_some() {
                return Err(DecodeError::duplicate_singular(
                    "KN.TransitionArchive.attributes",
                ));
            }
            attributes = Some(preflight_transition_attributes(
                field.length_delimited()?,
                options.descend()?,
                budget,
            )?);
        }
    }
    attributes.ok_or_else(|| DecodeError::missing_required("KN.TransitionArchive.attributes"))
}

fn preflight_transition_attributes<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<TransitionSettingsSnapshot<'source>, DecodeError> {
    budget.charge(source, options)?;
    let mut seen = 0u32;
    let mut animation = None;
    let mut custom_twist = None;
    let mut custom_mosaic_size = None;
    let mut custom_mosaic_type = None;
    let mut custom_bounce = None;
    let mut custom_magic_move_fade_unmatched_objects = None;
    let mut custom_timing_curve = None;
    let mut custom_text_delivery_type = None;
    let mut custom_motion_blur = None;
    let mut custom_travel_distance = None;
    let mut has_legacy_database_fields = false;
    for field_result in StrictFields::new(source, options.recursion_limit) {
        let field = field_result?;
        match field.number {
            1..=7 => has_legacy_database_fields = true,
            ATTRIBUTES_ANIMATION_FIELD => {
                mark_singular(
                    &mut seen,
                    8,
                    "KN.TransitionAttributesArchive.animationAttributes",
                )?;
                animation = Some(preflight_animation(
                    field.length_delimited()?,
                    options.descend()?,
                    budget,
                )?);
            },
            9 => {
                mark_singular(&mut seen, 9, "KN.TransitionAttributesArchive.custom_twist")?;
                custom_twist = Some(f32::from_bits(field.fixed32_bits()?));
            },
            10 => {
                mark_singular(
                    &mut seen,
                    10,
                    "KN.TransitionAttributesArchive.custom_mosaic_size",
                )?;
                custom_mosaic_size =
                    Some(u32::try_from(field.varint()?).map_err(|_error| {
                        DecodeError::noncanonical("uint32 scalar exceeds u32")
                    })?);
            },
            11 => {
                mark_singular(
                    &mut seen,
                    11,
                    "KN.TransitionAttributesArchive.custom_mosaic_type",
                )?;
                custom_mosaic_type =
                    Some(u32::try_from(field.varint()?).map_err(|_error| {
                        DecodeError::noncanonical("uint32 scalar exceeds u32")
                    })?);
            },
            12 => {
                mark_singular(
                    &mut seen,
                    12,
                    "KN.TransitionAttributesArchive.custom_bounce",
                )?;
                custom_bounce = Some(require_canonical_bool(field.varint()?)?);
            },
            13 => {
                mark_singular(
                    &mut seen,
                    13,
                    "KN.TransitionAttributesArchive.custom_magic_move_fade_unmatched_objects",
                )?;
                custom_magic_move_fade_unmatched_objects =
                    Some(require_canonical_bool(field.varint()?)?);
            },
            15 => {
                mark_singular(
                    &mut seen,
                    15,
                    "KN.TransitionAttributesArchive.custom_timing_curve",
                )?;
                custom_timing_curve = Some(decode_int32(require_canonical_int32(field.varint()?)?));
            },
            16 => {
                mark_singular(
                    &mut seen,
                    16,
                    "KN.TransitionAttributesArchive.custom_text_delivery_type",
                )?;
                custom_text_delivery_type =
                    Some(decode_int32(require_canonical_int32(field.varint()?)?));
            },
            17 => {
                mark_singular(
                    &mut seen,
                    17,
                    "KN.TransitionAttributesArchive.custom_motion_blur",
                )?;
                custom_motion_blur = Some(require_canonical_bool(field.varint()?)?);
            },
            18 => {
                mark_singular(
                    &mut seen,
                    18,
                    "KN.TransitionAttributesArchive.custom_travel_distance",
                )?;
                custom_travel_distance = Some(f32::from_bits(field.fixed32_bits()?));
            },
            _ => {},
        }
    }
    Ok(TransitionSettingsSnapshot {
        has_legacy_database_fields,
        animation,
        custom_twist,
        custom_mosaic_size,
        custom_mosaic_type,
        custom_bounce,
        custom_magic_move_fade_unmatched_objects,
        custom_timing_curve,
        custom_text_delivery_type,
        custom_motion_blur,
        custom_travel_distance,
    })
}

fn preflight_animation<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<AnimationSnapshot<'source>, DecodeError> {
    budget.charge(source, options)?;
    let mut seen = 0u32;
    let mut result = AnimationSnapshot {
        animation_type: None,
        effect: None,
        duration: None,
        direction: None,
        delay: None,
        is_automatic: None,
        color: None,
        custom_effect_timing_curve_1: None,
        custom_effect_timing_curve_2: None,
        custom_effect_timing_curve_3: None,
        random_number_seed: None,
        custom_detail: None,
        custom_effect_timing_curve_theme_name_1: None,
        custom_effect_timing_curve_theme_name_2: None,
        custom_effect_timing_curve_theme_name_3: None,
        writing_direction_is_rtl: None,
    };
    for field_result in StrictFields::new(source, options.recursion_limit) {
        let field = field_result?;
        let number = field.number;
        if !(1..=16).contains(&number) {
            continue;
        }
        mark_singular(&mut seen, number, animation_field_name(number))?;
        match number {
            1 => result.animation_type = Some(utf8(field.length_delimited()?)?),
            2 => result.effect = Some(utf8(field.length_delimited()?)?),
            3 => result.duration = Some(f64::from_bits(field.fixed64_bits()?)),
            4 => {
                result.direction =
                    Some(u32::try_from(field.varint()?).map_err(|_error| {
                        DecodeError::noncanonical("uint32 scalar exceeds u32")
                    })?);
            },
            5 => result.delay = Some(f64::from_bits(field.fixed64_bits()?)),
            6 => result.is_automatic = Some(require_canonical_bool(field.varint()?)?),
            7 => result.color = Some(field.length_delimited()?),
            8 => result.custom_effect_timing_curve_1 = Some(field.length_delimited()?),
            9 => result.custom_effect_timing_curve_2 = Some(field.length_delimited()?),
            10 => result.custom_effect_timing_curve_3 = Some(field.length_delimited()?),
            11 => {
                result.random_number_seed =
                    Some(u32::try_from(field.varint()?).map_err(|_error| {
                        DecodeError::noncanonical("uint32 scalar exceeds u32")
                    })?);
            },
            12 => result.custom_detail = Some(f64::from_bits(field.fixed64_bits()?)),
            13 => {
                result.custom_effect_timing_curve_theme_name_1 =
                    Some(utf8(field.length_delimited()?)?);
            },
            14 => {
                result.custom_effect_timing_curve_theme_name_2 =
                    Some(utf8(field.length_delimited()?)?);
            },
            15 => {
                result.custom_effect_timing_curve_theme_name_3 =
                    Some(utf8(field.length_delimited()?)?);
            },
            16 => result.writing_direction_is_rtl = Some(require_canonical_bool(field.varint()?)?),
            _ => unreachable!("range checked above"),
        }
    }
    Ok(result)
}

fn preflight_slide_node_transition(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<bool, DecodeError> {
    budget.charge(source, options)?;
    let mut has_transition = None;
    for field_result in StrictFields::new(source, options.recursion_limit) {
        let field = field_result?;
        if field.number == 7 {
            if has_transition.is_some() {
                return Err(DecodeError::duplicate_singular(
                    "KN.SlideNodeArchive.hasTransition",
                ));
            }
            has_transition = Some(require_canonical_bool(field.varint()?)?);
        }
    }
    has_transition.ok_or_else(|| DecodeError::missing_required("KN.SlideNodeArchive.hasTransition"))
}

fn force_slide_transition_projection<'source>(
    view: &projection::KeynoteSlideTransitionArchiveLazyView<'source>,
) -> Result<SlideTransitionSnapshot<'source>, DecodeError> {
    let transition = view
        .transition
        .get()?
        .ok_or_else(|| DecodeError::missing_required("KN.SlideArchive.transition"))?;
    let attributes = transition
        .attributes
        .get()?
        .ok_or_else(|| DecodeError::missing_required("KN.TransitionArchive.attributes"))?;
    let animation = attributes
        .animation_attributes
        .get()?
        .map(|animation| AnimationSnapshot {
            animation_type: animation.animation_type,
            effect: animation.effect,
            duration: animation.duration,
            direction: animation.direction,
            delay: animation.delay,
            is_automatic: animation.is_automatic,
            color: animation.color,
            custom_effect_timing_curve_1: animation.custom_effect_timing_curve_1,
            custom_effect_timing_curve_2: animation.custom_effect_timing_curve_2,
            custom_effect_timing_curve_3: animation.custom_effect_timing_curve_3,
            random_number_seed: animation.random_number_seed,
            custom_detail: animation.custom_detail,
            custom_effect_timing_curve_theme_name_1: animation
                .custom_effect_timing_curve_theme_name_1,
            custom_effect_timing_curve_theme_name_2: animation
                .custom_effect_timing_curve_theme_name_2,
            custom_effect_timing_curve_theme_name_3: animation
                .custom_effect_timing_curve_theme_name_3,
            writing_direction_is_rtl: animation.writing_direction_is_rtl,
        });
    Ok(SlideTransitionSnapshot {
        settings: TransitionSettingsSnapshot {
            has_legacy_database_fields: false,
            animation,
            custom_twist: attributes.custom_twist,
            custom_mosaic_size: attributes.custom_mosaic_size,
            custom_mosaic_type: attributes.custom_mosaic_type,
            custom_bounce: attributes.custom_bounce,
            custom_magic_move_fade_unmatched_objects: attributes
                .custom_magic_move_fade_unmatched_objects,
            custom_timing_curve: attributes.custom_timing_curve,
            custom_text_delivery_type: attributes.custom_text_delivery_type,
            custom_motion_blur: attributes.custom_motion_blur,
            custom_travel_distance: attributes.custom_travel_distance,
        },
    })
}

fn same_projected_transition(
    projected_snapshot: &SlideTransitionSnapshot<'_>,
    strict_snapshot: &SlideTransitionSnapshot<'_>,
) -> bool {
    let projected_settings = projected_snapshot.settings;
    let strict_settings = strict_snapshot.settings;
    same_animation(projected_settings.animation, strict_settings.animation)
        && projected_settings.custom_twist.map(f32::to_bits)
            == strict_settings.custom_twist.map(f32::to_bits)
        && projected_settings.custom_mosaic_size == strict_settings.custom_mosaic_size
        && projected_settings.custom_mosaic_type == strict_settings.custom_mosaic_type
        && projected_settings.custom_bounce == strict_settings.custom_bounce
        && projected_settings.custom_magic_move_fade_unmatched_objects
            == strict_settings.custom_magic_move_fade_unmatched_objects
        && projected_settings.custom_timing_curve == strict_settings.custom_timing_curve
        && projected_settings.custom_text_delivery_type == strict_settings.custom_text_delivery_type
        && projected_settings.custom_motion_blur == strict_settings.custom_motion_blur
        && projected_settings.custom_travel_distance.map(f32::to_bits)
            == strict_settings.custom_travel_distance.map(f32::to_bits)
}

fn same_animation(
    projected_animation: Option<AnimationSnapshot<'_>>,
    strict_animation: Option<AnimationSnapshot<'_>>,
) -> bool {
    match (projected_animation, strict_animation) {
        (None, None) => true,
        (Some(projected_value), Some(strict_value)) => {
            projected_value.animation_type == strict_value.animation_type
                && projected_value.effect == strict_value.effect
                && projected_value.duration.map(f64::to_bits)
                    == strict_value.duration.map(f64::to_bits)
                && projected_value.direction == strict_value.direction
                && projected_value.delay.map(f64::to_bits) == strict_value.delay.map(f64::to_bits)
                && projected_value.is_automatic == strict_value.is_automatic
                && projected_value.color == strict_value.color
                && projected_value.custom_effect_timing_curve_1
                    == strict_value.custom_effect_timing_curve_1
                && projected_value.custom_effect_timing_curve_2
                    == strict_value.custom_effect_timing_curve_2
                && projected_value.custom_effect_timing_curve_3
                    == strict_value.custom_effect_timing_curve_3
                && projected_value.random_number_seed == strict_value.random_number_seed
                && projected_value.custom_detail.map(f64::to_bits)
                    == strict_value.custom_detail.map(f64::to_bits)
                && projected_value.custom_effect_timing_curve_theme_name_1
                    == strict_value.custom_effect_timing_curve_theme_name_1
                && projected_value.custom_effect_timing_curve_theme_name_2
                    == strict_value.custom_effect_timing_curve_theme_name_2
                && projected_value.custom_effect_timing_curve_theme_name_3
                    == strict_value.custom_effect_timing_curve_theme_name_3
                && projected_value.writing_direction_is_rtl == strict_value.writing_direction_is_rtl
        },
        (None, Some(_)) | (Some(_), None) => false,
    }
}

fn animation_field_name(number: u32) -> &'static str {
    match number {
        1 => "KN.AnimationAttributesArchive.animation_type",
        2 => "KN.AnimationAttributesArchive.effect",
        3 => "KN.AnimationAttributesArchive.duration",
        4 => "KN.AnimationAttributesArchive.direction",
        5 => "KN.AnimationAttributesArchive.delay",
        6 => "KN.AnimationAttributesArchive.is_automatic",
        7 => "KN.AnimationAttributesArchive.color",
        8 => "KN.AnimationAttributesArchive.custom_effect_timing_curve_1",
        9 => "KN.AnimationAttributesArchive.custom_effect_timing_curve_2",
        10 => "KN.AnimationAttributesArchive.custom_effect_timing_curve_3",
        11 => "KN.AnimationAttributesArchive.random_number_seed",
        12 => "KN.AnimationAttributesArchive.custom_detail",
        13 => "KN.AnimationAttributesArchive.custom_effect_timing_curve_theme_name_1",
        14 => "KN.AnimationAttributesArchive.custom_effect_timing_curve_theme_name_2",
        15 => "KN.AnimationAttributesArchive.custom_effect_timing_curve_theme_name_3",
        16 => "KN.AnimationAttributesArchive.writing_direction_is_rtl",
        _ => unreachable!("only selected animation fields call this helper"),
    }
}
