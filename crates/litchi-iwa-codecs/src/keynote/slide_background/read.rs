use super::{
    ANGLE_RADIANS_FIELD, BackgroundSnapshot, Budget, COLOR_ALPHA_FIELD, COLOR_BLACK_FIELD,
    COLOR_BLUE_FIELD, COLOR_CYAN_FIELD, COLOR_GREEN_FIELD, COLOR_MAGENTA_FIELD, COLOR_MODEL_FIELD,
    COLOR_RED_FIELD, COLOR_SPACE_FIELD, COLOR_WHITE_FIELD, COLOR_YELLOW_FIELD, ColorSnapshot,
    DecodeError, DecodeOptions, DecodeReport, FILL_COLOR_FIELD, FILL_GRADIENT_FIELD,
    FILL_IMAGE_FIELD, GRADIENT_ADVANCED_FIELD, GRADIENT_ANGLE_FIELD, GRADIENT_OPACITY_FIELD,
    GRADIENT_STOP_FIELD, GRADIENT_TRANSFORM_FIELD, GRADIENT_TYPE_FIELD, GradientSnapshot,
    GradientStopSnapshot, IMAGE_DATA_FIELD, IMAGE_DATABASE_DATA_FIELD,
    IMAGE_DATABASE_ORIGINAL_FIELD, IMAGE_ORIGINAL_DATA_FIELD, IMAGE_REFERENCE_COLOR_FIELD,
    IMAGE_SIZE_FIELD, IMAGE_TECHNIQUE_FIELD, IMAGE_TINT_FIELD, IMAGE_UNTAGGED_FIELD, ImageSnapshot,
    MAX_RECURSION_LIMIT, P3_SPACE, POINT_X_FIELD, POINT_Y_FIELD, RESOURCE_IDENTIFIER_FIELD,
    RGB_MODEL, SIZE_HEIGHT_FIELD, SIZE_WIDTH_FIELD, SRGB_SPACE, STOP_COLOR_FIELD,
    STOP_FRACTION_FIELD, STOP_INFLECTION_FIELD, SizeSnapshot, TRANSFORM_END_FIELD,
    TRANSFORM_SIZE_FIELD, TRANSFORM_START_FIELD, WireResourceLimit, angle_float, bounded_float,
    next_field, unique_bit, unique_bit_u8, unique_float,
};
use litchi_iwa_protos::buffa_keynote_slide_background_generated::LitchiIwaKeynoteBackgroundProjection as projection;

/// Decode and cross-check one complete native fill payload.
pub fn decode_slide_background<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<BackgroundSnapshot<'source>, DecodeError> {
    Ok(decode_slide_background_with_report(source, options)?.0)
}

/// Decode one fill and return exact finite resource consumption.
pub fn decode_slide_background_with_report<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<(BackgroundSnapshot<'source>, DecodeReport), DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    let strict = preflight_fill(source, options, &mut budget, 0)?;
    let view: projection::KeynoteSlideBackgroundArchiveLazyView<'source> =
        options.buffa().decode_lazy_view(source)?;
    cross_check_projection(&view, &strict, options, &mut budget)?;
    Ok((strict, budget.report(source.len())))
}

fn validate_decode_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    let max_buffa =
        usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_error| DecodeError::projection())?;
    if options.max_message_bytes > max_buffa {
        return Err(DecodeError::resource(WireResourceLimit::Bytes {
            observed: options.max_message_bytes,
            maximum: max_buffa,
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

fn preflight_fill<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<BackgroundSnapshot<'source>, DecodeError> {
    budget.charge(source, options, depth)?;
    if source.is_empty() {
        return Ok(BackgroundSnapshot::None { raw: source });
    }
    let mut color = None;
    let mut gradient = None;
    let mut image = None;
    let mut seen = 0u16;
    let mut input = source;
    while let Some(field) = next_field(&mut input)? {
        match field.number {
            FILL_COLOR_FIELD => {
                unique_bit(&mut seen, 0, "TSD.FillArchive.color")?;
                let payload = field.bytes()?;
                color = Some(preflight_color(payload, options, budget, depth + 1)?);
            },
            FILL_GRADIENT_FIELD => {
                unique_bit(&mut seen, 1, "TSD.FillArchive.gradient")?;
                let payload = field.bytes()?;
                gradient = Some(preflight_gradient(payload, options, budget, depth + 1)?);
            },
            FILL_IMAGE_FIELD => {
                unique_bit(&mut seen, 2, "TSD.FillArchive.image")?;
                let payload = field.bytes()?;
                image = Some(preflight_image(payload, options, budget, depth + 1)?);
            },
            _ => {},
        }
    }
    match (color, gradient, image) {
        (Some(color), None, None) if is_supported_solid(color) => {
            Ok(BackgroundSnapshot::Solid { raw: source, color })
        },
        (None, Some(gradient), None) => {
            if gradient_is_supported(gradient, options, budget, depth + 1)? {
                Ok(BackgroundSnapshot::Gradient {
                    raw: source,
                    gradient,
                })
            } else {
                Ok(BackgroundSnapshot::Opaque { raw: source })
            }
        },
        (None, None, Some(image)) => Ok(BackgroundSnapshot::Image { raw: source, image }),
        _ => Ok(BackgroundSnapshot::Opaque { raw: source }),
    }
}

fn preflight_color(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<ColorSnapshot, DecodeError> {
    budget.charge(source, options, depth)?;
    let mut result = ColorSnapshot {
        model: 0,
        red: None,
        green: None,
        blue: None,
        alpha: None,
        cyan: None,
        magenta: None,
        yellow: None,
        black: None,
        white: None,
        rgb_space: None,
    };
    let mut seen = 0u16;
    let mut input = source;
    let mut model_seen = false;
    while let Some(field) = next_field(&mut input)? {
        match field.number {
            COLOR_MODEL_FIELD => {
                unique_bit(&mut seen, 0, "TSP.Color.model")?;
                result.model = field.int32()?;
                model_seen = true;
            },
            COLOR_RED_FIELD => result.red = Some(unique_float(&mut seen, 2, field, "TSP.Color.r")?),
            COLOR_GREEN_FIELD => {
                result.green = Some(unique_float(&mut seen, 3, field, "TSP.Color.g")?)
            },
            COLOR_BLUE_FIELD => {
                result.blue = Some(unique_float(&mut seen, 4, field, "TSP.Color.b")?)
            },
            COLOR_ALPHA_FIELD => {
                result.alpha = Some(unique_float(&mut seen, 5, field, "TSP.Color.a")?)
            },
            COLOR_CYAN_FIELD => {
                result.cyan = Some(unique_float(&mut seen, 6, field, "TSP.Color.c")?)
            },
            COLOR_MAGENTA_FIELD => {
                result.magenta = Some(unique_float(&mut seen, 7, field, "TSP.Color.m")?)
            },
            COLOR_YELLOW_FIELD => {
                result.yellow = Some(unique_float(&mut seen, 8, field, "TSP.Color.y")?)
            },
            COLOR_BLACK_FIELD => {
                result.black = Some(unique_float(&mut seen, 9, field, "TSP.Color.k")?)
            },
            COLOR_WHITE_FIELD => {
                result.white = Some(unique_float(&mut seen, 10, field, "TSP.Color.w")?)
            },
            COLOR_SPACE_FIELD => {
                unique_bit(&mut seen, 11, "TSP.Color.rgbspace")?;
                result.rgb_space = Some(field.int32()?);
            },
            _ => {},
        }
    }
    if !model_seen {
        return Err(DecodeError::missing_required("TSP.Color.model"));
    }
    // Native Keynote RGB conversion consumes all three channels and the
    // explicit color-space selector.  A message that claims RGB but omits one
    // of those selected fields is malformed rather than a future/opaque color
    // model; unsupported model values remain safely opaque below.
    if result.model == RGB_MODEL {
        if result.red.is_none() {
            return Err(DecodeError::missing_required("TSP.Color.r"));
        }
        if result.green.is_none() {
            return Err(DecodeError::missing_required("TSP.Color.g"));
        }
        if result.blue.is_none() {
            return Err(DecodeError::missing_required("TSP.Color.b"));
        }
        if result.rgb_space.is_none() {
            return Err(DecodeError::missing_required("TSP.Color.rgbspace"));
        }
    }
    Ok(result)
}

fn is_supported_solid(color: ColorSnapshot) -> bool {
    color.model == RGB_MODEL
        && color.red.is_some()
        && color.green.is_some()
        && color.blue.is_some()
        && color
            .rgb_space
            .is_some_and(|space| matches!(space, SRGB_SPACE | P3_SPACE))
        && color.cyan.is_none()
        && color.magenta.is_none()
        && color.yellow.is_none()
        && color.black.is_none()
        && color.white.is_none()
}

fn preflight_gradient<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<GradientSnapshot<'source>, DecodeError> {
    budget.charge(source, options, depth)?;
    let mut gradient_type = None;
    let mut opacity = None;
    let mut advanced = None;
    let mut angle_radians = None;
    let mut transform = None;
    let mut seen = 0u16;
    let mut input = source;
    while let Some(field) = next_field(&mut input)? {
        match field.number {
            GRADIENT_TYPE_FIELD => {
                unique_bit(&mut seen, 0, "TSD.GradientArchive.type")?;
                gradient_type = Some(field.int32()?);
            },
            GRADIENT_STOP_FIELD => {
                // Repeated by schema; every element is independently bounded
                // and checked for required nested color/point values.
                let payload = field.bytes()?;
                parse_gradient_stop_with_budget(payload, options, budget, depth + 1)?;
            },
            GRADIENT_OPACITY_FIELD => {
                opacity = Some(unique_float(
                    &mut seen,
                    1,
                    field,
                    "TSD.GradientArchive.opacity",
                )?);
            },
            GRADIENT_ADVANCED_FIELD => {
                unique_bit(&mut seen, 2, "TSD.GradientArchive.advancedGradient")?;
                advanced = Some(field.bool()?);
            },
            GRADIENT_ANGLE_FIELD => {
                unique_bit(&mut seen, 3, "TSD.GradientArchive.anglegradient")?;
                let payload = field.bytes()?;
                angle_radians = preflight_angle(payload, options, budget, depth + 1)?;
            },
            GRADIENT_TRANSFORM_FIELD => {
                unique_bit(&mut seen, 4, "TSD.GradientArchive.transformgradient")?;
                let payload = field.bytes()?;
                preflight_transform(payload, options, budget, depth + 1)?;
                transform = Some(payload);
            },
            _ => {},
        }
    }
    Ok(GradientSnapshot {
        raw: source,
        gradient_type,
        opacity,
        advanced,
        angle_radians,
        transform,
    })
}

fn gradient_is_supported(
    gradient: GradientSnapshot<'_>,
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<bool, DecodeError> {
    if !matches!(gradient.gradient_type, Some(0 | 1))
        || gradient.opacity.is_none()
        || gradient.advanced.is_none()
        || gradient.angle_radians.is_none()
        || gradient.transform.is_some()
    {
        return Ok(false);
    }
    charge_gradient_iterator_pass(gradient.raw, options, budget, depth)?;
    let mut count = 0usize;
    let mut previous_fraction = None;
    let mut simple_shape = true;
    for result in gradient.stops(options) {
        let stop = result?;
        count += 1;
        let (Some(color), Some(fraction), Some(inflection)) =
            (stop.color, stop.fraction, stop.inflection)
        else {
            return Ok(false);
        };
        if previous_fraction.is_some_and(|previous| fraction < previous) {
            return Ok(false);
        }
        previous_fraction = Some(fraction);
        if inflection.to_bits() != 0.5f32.to_bits() {
            simple_shape = false;
        }
        if !is_supported_solid(color) {
            return Ok(false);
        }
    }
    let advanced = gradient.advanced.expect("checked above");
    if !advanced && (gradient.gradient_type != Some(0) || count != 2 || !simple_shape) {
        return Ok(false);
    }
    Ok(count >= 2)
}

fn charge_gradient_iterator_pass(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.charge(source, options, depth)?;
    let mut input = source;
    while let Some(field) = next_field(&mut input)? {
        if field.number != GRADIENT_STOP_FIELD {
            continue;
        }
        let stop = field.bytes()?;
        budget.charge(stop, options, depth + 1)?;
        let mut stop_input = stop;
        while let Some(stop_field) = next_field(&mut stop_input)? {
            if stop_field.number == STOP_COLOR_FIELD {
                budget.charge(stop_field.bytes()?, options, depth + 2)?;
            }
        }
    }
    Ok(())
}

pub(super) fn parse_gradient_stop(
    source: &[u8],
    options: DecodeOptions,
) -> Result<GradientStopSnapshot, DecodeError> {
    // The iterator is used after the strict pass, so this second read does not
    // charge or allocate; it still uses the same canonical parser to ensure a
    // caller cannot manufacture a snapshot from an unvalidated raw slice.
    let mut input = source;
    let mut color = None;
    let mut fraction = None;
    let mut inflection = None;
    let mut seen = 0u16;
    while let Some(field) = next_field(&mut input)? {
        match field.number {
            STOP_COLOR_FIELD => {
                unique_bit(&mut seen, 0, "TSD.GradientStop.color")?;
                color = Some(preflight_color(
                    field.bytes()?,
                    options,
                    &mut Budget::new(options),
                    0,
                )?);
            },
            STOP_FRACTION_FIELD => {
                unique_bit(&mut seen, 1, "TSD.GradientStop.fraction")?;
                fraction = Some(bounded_float(field, "gradient stop fraction")?);
            },
            STOP_INFLECTION_FIELD => {
                unique_bit(&mut seen, 2, "TSD.GradientStop.inflection")?;
                inflection = Some(bounded_float(field, "gradient stop inflection")?);
            },
            _ => {},
        }
    }
    Ok(GradientStopSnapshot {
        color,
        fraction,
        inflection,
    })
}

fn parse_gradient_stop_with_budget(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.charge(source, options, depth)?;
    let mut input = source;
    let mut seen = 0u16;
    while let Some(field) = next_field(&mut input)? {
        match field.number {
            STOP_COLOR_FIELD => {
                unique_bit(&mut seen, 0, "TSD.GradientStop.color")?;
                preflight_color(field.bytes()?, options, budget, depth + 1)?;
            },
            STOP_FRACTION_FIELD => {
                unique_bit(&mut seen, 1, "TSD.GradientStop.fraction")?;
                bounded_float(field, "gradient stop fraction")?;
            },
            STOP_INFLECTION_FIELD => {
                unique_bit(&mut seen, 2, "TSD.GradientStop.inflection")?;
                bounded_float(field, "gradient stop inflection")?;
            },
            _ => {},
        }
    }
    Ok(())
}

fn preflight_angle(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<f32>, DecodeError> {
    budget.charge(source, options, depth)?;
    let mut input = source;
    let mut result = None;
    let mut seen = false;
    while let Some(field) = next_field(&mut input)? {
        if field.number == ANGLE_RADIANS_FIELD {
            if seen {
                return Err(DecodeError::duplicate_singular(
                    "TSD.AngleGradientArchive.gradientangle",
                ));
            }
            seen = true;
            result = Some(angle_float(field)?);
        }
    }
    Ok(result)
}

fn preflight_transform(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.charge(source, options, depth)?;
    let mut input = source;
    let mut seen = 0u16;
    while let Some(field) = next_field(&mut input)? {
        match field.number {
            TRANSFORM_START_FIELD | TRANSFORM_END_FIELD => {
                unique_bit(
                    &mut seen,
                    field.number as u8 - 1,
                    "TSD.TransformGradientArchive.point",
                )?;
                preflight_point(field.bytes()?, options, budget, depth + 1)?;
            },
            TRANSFORM_SIZE_FIELD => {
                unique_bit(&mut seen, 2, "TSD.TransformGradientArchive.baseNaturalSize")?;
                preflight_size(field.bytes()?, options, budget, depth + 1)?;
            },
            _ => {},
        }
    }
    Ok(())
}

fn preflight_image<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<ImageSnapshot<'source>, DecodeError> {
    budget.charge(source, options, depth)?;
    let mut result = ImageSnapshot {
        raw: source,
        database_image_identifier: None,
        technique: None,
        tint: None,
        fill_size: None,
        database_original_identifier: None,
        image_identifier: None,
        original_image_identifier: None,
        interprets_untagged_image_data_as_generic: None,
        reference_color: None,
    };
    let mut seen = 0u16;
    let mut input = source;
    while let Some(field) = next_field(&mut input)? {
        match field.number {
            IMAGE_DATABASE_DATA_FIELD => {
                unique_bit(&mut seen, 0, "TSD.ImageFillArchive.database_imagedata")?;
                result.database_image_identifier = Some(preflight_reference(
                    field.bytes()?,
                    options,
                    budget,
                    depth + 1,
                    "TSP.Reference.identifier",
                )?);
            },
            IMAGE_TECHNIQUE_FIELD => {
                unique_bit(&mut seen, 1, "TSD.ImageFillArchive.technique")?;
                result.technique = Some(field.int32()?);
            },
            IMAGE_TINT_FIELD => {
                unique_bit(&mut seen, 2, "TSD.ImageFillArchive.tint")?;
                result.tint = Some(preflight_color(field.bytes()?, options, budget, depth + 1)?);
            },
            IMAGE_SIZE_FIELD => {
                unique_bit(&mut seen, 3, "TSD.ImageFillArchive.fillsize")?;
                result.fill_size =
                    Some(preflight_size(field.bytes()?, options, budget, depth + 1)?);
            },
            IMAGE_DATABASE_ORIGINAL_FIELD => {
                unique_bit(
                    &mut seen,
                    4,
                    "TSD.ImageFillArchive.database_originalimagedata",
                )?;
                result.database_original_identifier = Some(preflight_reference(
                    field.bytes()?,
                    options,
                    budget,
                    depth + 1,
                    "TSP.Reference.identifier",
                )?);
            },
            IMAGE_DATA_FIELD => {
                unique_bit(&mut seen, 5, "TSD.ImageFillArchive.imagedata")?;
                result.image_identifier = Some(preflight_data_reference(
                    field.bytes()?,
                    options,
                    budget,
                    depth + 1,
                )?);
            },
            IMAGE_ORIGINAL_DATA_FIELD => {
                unique_bit(&mut seen, 6, "TSD.ImageFillArchive.originalimagedata")?;
                result.original_image_identifier = Some(preflight_data_reference(
                    field.bytes()?,
                    options,
                    budget,
                    depth + 1,
                )?);
            },
            IMAGE_UNTAGGED_FIELD => {
                unique_bit(
                    &mut seen,
                    7,
                    "TSD.ImageFillArchive.interpretsUntaggedImageDataAsGeneric",
                )?;
                result.interprets_untagged_image_data_as_generic = Some(field.bool()?);
            },
            IMAGE_REFERENCE_COLOR_FIELD => {
                unique_bit(&mut seen, 8, "TSD.ImageFillArchive.referencecolor")?;
                result.reference_color =
                    Some(preflight_color(field.bytes()?, options, budget, depth + 1)?);
            },
            _ => {},
        }
    }
    Ok(result)
}

fn preflight_reference(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
    context: &'static str,
) -> Result<u64, DecodeError> {
    budget.charge(source, options, depth)?;
    let mut input = source;
    let mut identifier = None;
    let mut seen = 0u8;
    while let Some(field) = next_field(&mut input)? {
        match field.number {
            RESOURCE_IDENTIFIER_FIELD => {
                unique_bit_u8(&mut seen, 0, context)?;
                let value = field.varint()?;
                if value == 0 {
                    return Err(DecodeError::noncanonical("resource identifier is zero"));
                }
                identifier = Some(value);
            },
            2 => {
                // Deprecated Reference fields are optional but remain strict
                // scalar values when present.
                unique_bit_u8(&mut seen, 1, "TSP.Reference.deprecated_type")?;
                field.int32()?;
            },
            3 => {
                unique_bit_u8(&mut seen, 2, "TSP.Reference.deprecated_is_external")?;
                field.bool()?;
            },
            _ => {},
        }
    }
    identifier.ok_or_else(|| DecodeError::missing_required(context))
}

fn preflight_data_reference(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<u64, DecodeError> {
    budget.charge(source, options, depth)?;
    let mut input = source;
    let mut identifier = None;
    while let Some(field) = next_field(&mut input)? {
        if field.number == RESOURCE_IDENTIFIER_FIELD {
            if identifier.is_some() {
                return Err(DecodeError::duplicate_singular(
                    "TSP.DataReference.identifier",
                ));
            }
            let value = field.varint()?;
            if value == 0 {
                return Err(DecodeError::noncanonical("resource identifier is zero"));
            }
            identifier = Some(value);
        }
    }
    identifier.ok_or_else(|| DecodeError::missing_required("TSP.DataReference.identifier"))
}

fn preflight_point(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.charge(source, options, depth)?;
    let mut input = source;
    let mut seen = 0u16;
    while let Some(field) = next_field(&mut input)? {
        match field.number {
            POINT_X_FIELD => {
                unique_bit(&mut seen, 0, "TSP.Point.x")?;
                field.float()?;
            },
            POINT_Y_FIELD => {
                unique_bit(&mut seen, 1, "TSP.Point.y")?;
                field.float()?;
            },
            _ => {},
        }
    }
    if seen & 0b11 != 0b11 {
        return Err(DecodeError::missing_required("TSP.Point.x/y"));
    }
    Ok(())
}

fn preflight_size(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<SizeSnapshot, DecodeError> {
    budget.charge(source, options, depth)?;
    let mut input = source;
    let mut seen = 0u16;
    let mut width = None;
    let mut height = None;
    while let Some(field) = next_field(&mut input)? {
        match field.number {
            SIZE_WIDTH_FIELD => {
                unique_bit(&mut seen, 0, "TSP.Size.width")?;
                width = Some(field.float()?);
            },
            SIZE_HEIGHT_FIELD => {
                unique_bit(&mut seen, 1, "TSP.Size.height")?;
                height = Some(field.float()?);
            },
            _ => {},
        }
    }
    Ok(SizeSnapshot {
        width: width.ok_or_else(|| DecodeError::missing_required("TSP.Size.width"))?,
        height: height.ok_or_else(|| DecodeError::missing_required("TSP.Size.height"))?,
    })
}

fn cross_check_projection(
    view: &projection::KeynoteSlideBackgroundArchiveLazyView<'_>,
    strict: &BackgroundSnapshot<'_>,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.charge(strict.raw(), options, 0)?;
    let projected_color = view.color.get()?.map(|color| ColorSnapshot {
        model: color.model,
        red: color.r,
        green: color.g,
        blue: color.b,
        alpha: color.a,
        cyan: color.c,
        magenta: color.m,
        yellow: color.y,
        black: color.k,
        white: color.w,
        rgb_space: color.rgbspace,
    });
    let projected_gradient = view.gradient;
    let projected_image = view.image;
    let source = strict.raw();
    if let Some(color) = find_root_payload(source, FILL_COLOR_FIELD)? {
        budget.charge(color, options, 1)?;
    }
    let strict_color = find_root_payload(source, FILL_COLOR_FIELD)?
        .map(parse_color_snapshot_for_projection)
        .transpose()?;
    let strict_gradient = find_root_payload(source, FILL_GRADIENT_FIELD)?;
    let strict_image = find_root_payload(source, FILL_IMAGE_FIELD)?;
    if !same_color(projected_color, strict_color)
        || projected_gradient != strict_gradient
        || projected_image != strict_image
    {
        return Err(DecodeError::projection());
    }
    Ok(())
}

fn parse_color_snapshot_for_projection(source: &[u8]) -> Result<ColorSnapshot, DecodeError> {
    let options = DecodeOptions::new(source.len().max(1), MAX_RECURSION_LIMIT)
        .with_resource_limits(usize::MAX, usize::MAX);
    let mut budget = Budget::new(options);
    preflight_color(source, options, &mut budget, 0)
}

fn same_color(left: Option<ColorSnapshot>, right: Option<ColorSnapshot>) -> bool {
    match (left, right) {
        (None, None) => true,
        (Some(left), Some(right)) => {
            left.model == right.model
                && left.red.map(f32::to_bits) == right.red.map(f32::to_bits)
                && left.green.map(f32::to_bits) == right.green.map(f32::to_bits)
                && left.blue.map(f32::to_bits) == right.blue.map(f32::to_bits)
                && left.alpha.map(f32::to_bits) == right.alpha.map(f32::to_bits)
                && left.cyan.map(f32::to_bits) == right.cyan.map(f32::to_bits)
                && left.magenta.map(f32::to_bits) == right.magenta.map(f32::to_bits)
                && left.yellow.map(f32::to_bits) == right.yellow.map(f32::to_bits)
                && left.black.map(f32::to_bits) == right.black.map(f32::to_bits)
                && left.white.map(f32::to_bits) == right.white.map(f32::to_bits)
                && left.rgb_space == right.rgb_space
        },
        (None, Some(_)) | (Some(_), None) => false,
    }
}

pub(super) fn find_root_payload(source: &[u8], number: u32) -> Result<Option<&[u8]>, DecodeError> {
    let mut input = source;
    while let Some(field) = next_field(&mut input)? {
        if field.number == number {
            return Ok(Some(field.bytes()?));
        }
    }
    Ok(None)
}
