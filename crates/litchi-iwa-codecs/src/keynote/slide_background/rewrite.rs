use super::{
    ANGLE_RADIANS_FIELD, BackgroundSnapshot, BackgroundWrite, COLOR_ALPHA_FIELD, COLOR_BLACK_FIELD,
    COLOR_BLUE_FIELD, COLOR_CYAN_FIELD, COLOR_GREEN_FIELD, COLOR_MAGENTA_FIELD, COLOR_MODEL_FIELD,
    COLOR_RED_FIELD, COLOR_SPACE_FIELD, COLOR_WHITE_FIELD, COLOR_YELLOW_FIELD, ColorSnapshot,
    ColorWrite, DecodeError, DecodeErrorKind, DecodeOptions, FILL_COLOR_FIELD, FILL_GRADIENT_FIELD,
    FILL_IMAGE_FIELD, GRADIENT_ADVANCED_FIELD, GRADIENT_ANGLE_FIELD, GRADIENT_OPACITY_FIELD,
    GRADIENT_STOP_FIELD, GRADIENT_TRANSFORM_FIELD, GRADIENT_TYPE_FIELD, GradientKind,
    GradientStopSnapshot, GradientStopWrite, GradientWrite, P3_SPACE, RGB_MODEL, RewriteReport,
    RgbSpace, SRGB_SPACE, STOP_COLOR_FIELD, STOP_FRACTION_FIELD, STOP_INFLECTION_FIELD,
    WireResourceLimit, count_rewrite_allocations, decode_slide_background_with_report,
    measure_write_output_len, next_field, unique_bit,
};

/// Rewrite a fill with a typed clear/solid/gradient or validated raw payload.
/// The candidate is strictly decoded and cross-checked before publication.
pub fn rewrite_slide_background_with_report<'source>(
    source: &'source [u8],
    write: BackgroundWrite<'source>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let (snapshot, input_report) = decode_slide_background_with_report(source, options)?;
    let measured_output = measure_write_output_len(source, write)?;
    let estimated_output = measured_output.bytes;
    if estimated_output > options.max_message_bytes {
        return Err(DecodeError::resource(WireResourceLimit::Bytes {
            observed: estimated_output,
            maximum: options.max_message_bytes,
        }));
    }
    let measure_work = measured_output
        .scan_bytes
        .checked_mul(2)
        .ok_or_else(DecodeError::projection)?;
    let minimum_output_work = estimated_output
        .checked_mul(2)
        .ok_or_else(DecodeError::projection)?;
    let minimum_total_work = input_report
        .work_bytes
        .checked_add(measure_work)
        .and_then(|value| value.checked_add(minimum_output_work))
        .ok_or_else(DecodeError::projection)?;
    if minimum_total_work > options.max_work_bytes {
        return Err(DecodeError {
            kind: DecodeErrorKind::Work {
                observed: minimum_total_work,
                maximum: options.max_work_bytes,
            },
        });
    }
    let replacement = encode_write(source, snapshot, write, options.max_message_bytes)?;
    let changed = replacement.as_slice() != source;
    let candidate = replacement;
    if candidate.len() > options.max_message_bytes {
        return Err(DecodeError::resource(WireResourceLimit::Bytes {
            observed: candidate.len(),
            maximum: options.max_message_bytes,
        }));
    }
    let (readback, readback_report) = decode_slide_background_with_report(&candidate, options)?;
    ensure_write_matches(write, &readback, options)?;
    // A rewrite has one aggregate resource budget.  The candidate readback
    // uses the same per-message limits as an ordinary decode, then this final
    // check accounts for the source scan, encoded candidate bytes, and the
    // candidate scan together.  Encoding work is charged at one byte per
    // emitted byte; handwritten preflight scans charge two per source byte.
    let fields = input_report
        .fields
        .checked_add(readback_report.fields)
        .ok_or_else(DecodeError::projection)?;
    if fields > options.max_fields {
        return Err(DecodeError {
            kind: DecodeErrorKind::Field {
                observed: fields,
                maximum: options.max_fields,
            },
        });
    }
    let work_bytes = input_report
        .work_bytes
        .checked_add(measure_work)
        .and_then(|value| value.checked_add(candidate.len()))
        .and_then(|value| value.checked_add(readback_report.work_bytes))
        .ok_or_else(DecodeError::projection)?;
    let allocations = count_rewrite_allocations(source, write)?;
    if work_bytes > options.max_work_bytes {
        return Err(DecodeError {
            kind: DecodeErrorKind::Work {
                observed: work_bytes,
                maximum: options.max_work_bytes,
            },
        });
    }
    Ok((
        candidate,
        RewriteReport {
            input_bytes: input_report.input_bytes,
            output_bytes: readback_report.input_bytes,
            fields,
            work_bytes,
            max_depth: input_report.max_depth.max(readback_report.max_depth),
            changed,
            allocations,
        },
    ))
}

/// Rewrite without exposing the resource report.
pub fn rewrite_slide_background<'source>(
    source: &'source [u8],
    write: BackgroundWrite<'source>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    Ok(rewrite_slide_background_with_report(source, write, options)?.0)
}

fn encode_write<'source>(
    source: &'source [u8],
    snapshot: BackgroundSnapshot<'source>,
    write: BackgroundWrite<'source>,
    max_message_bytes: usize,
) -> Result<Vec<u8>, DecodeError> {
    match write {
        BackgroundWrite::Clear => Ok(Vec::new()),
        BackgroundWrite::Raw(payload) => {
            let mut output = try_vec_bounded(payload.len(), max_message_bytes)?;
            output.extend_from_slice(payload);
            Ok(output)
        },
        BackgroundWrite::Gradient(gradient) => {
            rewrite_gradient_fill(source, gradient, max_message_bytes)
        },
        BackgroundWrite::Solid(color) => {
            rewrite_solid_fill(source, snapshot, color, max_message_bytes)
        },
    }
}

fn ensure_write_matches(
    write: BackgroundWrite<'_>,
    snapshot: &BackgroundSnapshot<'_>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    match write {
        BackgroundWrite::Clear => {
            if !matches!(snapshot, BackgroundSnapshot::None { .. }) {
                return Err(DecodeError::projection());
            }
        },
        BackgroundWrite::Solid(color) => {
            let BackgroundSnapshot::Solid { color: actual, .. } = snapshot else {
                return Err(DecodeError::projection());
            };
            if actual.model != RGB_MODEL
                || actual.red.map(f32::to_bits) != Some(color.red.to_bits())
                || actual.green.map(f32::to_bits) != Some(color.green.to_bits())
                || actual.blue.map(f32::to_bits) != Some(color.blue.to_bits())
                || actual.alpha.unwrap_or(1.0).to_bits() != color.alpha.to_bits()
                || actual.rgb_space
                    != Some(match color.rgb_space {
                        RgbSpace::Srgb => SRGB_SPACE,
                        RgbSpace::DisplayP3 => P3_SPACE,
                    })
            {
                return Err(DecodeError::projection());
            }
        },
        BackgroundWrite::Gradient(gradient) => {
            if !matches!(snapshot, BackgroundSnapshot::Gradient { .. }) {
                return Err(DecodeError::projection());
            }
            let BackgroundSnapshot::Gradient {
                gradient: actual, ..
            } = snapshot
            else {
                unreachable!("matches checked above")
            };
            let expected_type = match gradient.kind {
                GradientKind::Linear => 0,
                GradientKind::Radial => 1,
            };
            if actual.gradient_type != Some(expected_type)
                || actual.opacity.map(f32::to_bits) != Some(gradient.opacity.to_bits())
                || actual.advanced != Some(gradient.advanced)
                || actual.angle_radians.map(f32::to_bits) != Some(gradient.angle_radians.to_bits())
            {
                return Err(DecodeError::projection());
            }
            let mut actual_stops = actual.stops(options);
            for expected in gradient.stops {
                let Some(actual_stop) = actual_stops.next() else {
                    return Err(DecodeError::projection());
                };
                let actual_stop = actual_stop?;
                if !same_stop(actual_stop, *expected) {
                    return Err(DecodeError::projection());
                }
            }
            if let Some(extra) = actual_stops.next() {
                let _ = extra?;
                return Err(DecodeError::projection());
            }
        },
        BackgroundWrite::Raw(payload) => {
            if snapshot.raw() != payload {
                return Err(DecodeError::projection());
            }
        },
    }
    Ok(())
}

fn same_stop(actual: GradientStopSnapshot, expected: GradientStopWrite) -> bool {
    actual.fraction.map(f32::to_bits) == Some(expected.fraction.to_bits())
        && actual.inflection.map(f32::to_bits) == Some(expected.inflection.to_bits())
        && actual
            .color
            .is_some_and(|actual| same_color_value(actual, expected.color))
}

pub(super) fn same_color_value(actual: ColorSnapshot, expected: ColorWrite) -> bool {
    actual.model == RGB_MODEL
        && actual.red.map(f32::to_bits) == Some(expected.red.to_bits())
        && actual.green.map(f32::to_bits) == Some(expected.green.to_bits())
        && actual.blue.map(f32::to_bits) == Some(expected.blue.to_bits())
        && actual.alpha.unwrap_or(1.0).to_bits() == expected.alpha.to_bits()
        && actual.rgb_space
            == Some(match expected.rgb_space {
                RgbSpace::Srgb => SRGB_SPACE,
                RgbSpace::DisplayP3 => P3_SPACE,
            })
        && actual.cyan.is_none()
        && actual.magenta.is_none()
        && actual.yellow.is_none()
        && actual.black.is_none()
        && actual.white.is_none()
}

pub(super) fn validate_color_write(color: ColorWrite) -> Result<(), DecodeError> {
    for value in [color.red, color.green, color.blue, color.alpha] {
        if !value.is_finite() || !(0.0..=1.0).contains(&value) {
            return Err(DecodeError::noncanonical(
                "solid color component outside [0,1]",
            ));
        }
    }
    Ok(())
}

pub(super) fn validate_gradient_write(gradient: GradientWrite<'_>) -> Result<(), DecodeError> {
    if !gradient.opacity.is_finite()
        || !(0.0..=1.0).contains(&gradient.opacity)
        || !gradient.angle_radians.is_finite()
        || !(0.0..std::f32::consts::TAU).contains(&gradient.angle_radians)
        || gradient.stops.len() < 2
    {
        return Err(DecodeError::noncanonical("invalid gradient scalar"));
    }
    if !gradient.advanced
        && (gradient.kind != GradientKind::Linear
            || gradient.stops.len() != 2
            || gradient
                .stops
                .iter()
                .any(|stop| stop.inflection.to_bits() != 0.5f32.to_bits()))
    {
        return Err(DecodeError::noncanonical("invalid simple gradient shape"));
    }
    let mut previous = 0.0f32;
    for (index, stop) in gradient.stops.iter().enumerate() {
        validate_color_write(stop.color)?;
        if !stop.fraction.is_finite()
            || !(0.0..=1.0).contains(&stop.fraction)
            || !stop.inflection.is_finite()
            || !(0.0..=1.0).contains(&stop.inflection)
            || (index != 0 && stop.fraction < previous)
        {
            return Err(DecodeError::noncanonical("invalid gradient stop scalar"));
        }
        previous = stop.fraction;
    }
    Ok(())
}

fn encode_gradient_payload(
    gradient: GradientWrite<'_>,
    max_message_bytes: usize,
) -> Result<Vec<u8>, DecodeError> {
    validate_gradient_write(gradient)?;
    let gradient_capacity = gradient.stops.len().saturating_mul(64).saturating_add(64);
    let mut gradient_payload = try_vec_bounded(gradient_capacity, max_message_bytes)?;
    append_varint_field(
        &mut gradient_payload,
        GRADIENT_TYPE_FIELD,
        match gradient.kind {
            GradientKind::Linear => 0,
            GradientKind::Radial => 1,
        },
    );
    for stop in gradient.stops {
        let mut stop_payload = try_vec_bounded(64, max_message_bytes)?;
        let encoded_color = encode_color(stop.color, max_message_bytes)?;
        append_length_field(&mut stop_payload, STOP_COLOR_FIELD, &encoded_color);
        append_fixed32_field(&mut stop_payload, STOP_FRACTION_FIELD, stop.fraction);
        append_fixed32_field(&mut stop_payload, STOP_INFLECTION_FIELD, stop.inflection);
        append_length_field(&mut gradient_payload, GRADIENT_STOP_FIELD, &stop_payload);
    }
    append_fixed32_field(
        &mut gradient_payload,
        GRADIENT_OPACITY_FIELD,
        gradient.opacity,
    );
    append_varint_field(
        &mut gradient_payload,
        GRADIENT_ADVANCED_FIELD,
        u64::from(gradient.advanced),
    );
    let mut angle_payload = try_vec_bounded(16, max_message_bytes)?;
    append_fixed32_field(
        &mut angle_payload,
        ANGLE_RADIANS_FIELD,
        gradient.angle_radians,
    );
    append_length_field(&mut gradient_payload, GRADIENT_ANGLE_FIELD, &angle_payload);
    Ok(gradient_payload)
}

fn encode_color(color: ColorWrite, max_message_bytes: usize) -> Result<Vec<u8>, DecodeError> {
    let mut payload = try_vec_bounded(64, max_message_bytes)?;
    append_varint_field(&mut payload, COLOR_MODEL_FIELD, RGB_MODEL as u64);
    append_fixed32_field(&mut payload, COLOR_RED_FIELD, color.red);
    append_fixed32_field(&mut payload, COLOR_GREEN_FIELD, color.green);
    append_fixed32_field(&mut payload, COLOR_BLUE_FIELD, color.blue);
    append_fixed32_field(&mut payload, COLOR_ALPHA_FIELD, color.alpha);
    append_varint_field(
        &mut payload,
        COLOR_SPACE_FIELD,
        match color.rgb_space {
            RgbSpace::Srgb => SRGB_SPACE as u64,
            RgbSpace::DisplayP3 => P3_SPACE as u64,
        },
    );
    Ok(payload)
}

fn rewrite_solid_fill(
    source: &[u8],
    _snapshot: BackgroundSnapshot<'_>,
    color: ColorWrite,
    max_message_bytes: usize,
) -> Result<Vec<u8>, DecodeError> {
    validate_color_write(color)?;
    let replacement = encode_color(color, max_message_bytes)?;
    let mut output = try_vec_bounded(
        source
            .len()
            .saturating_add(replacement.len())
            .saturating_add(32),
        max_message_bytes,
    )?;
    let mut input = source;
    let mut found_color = false;
    while !input.is_empty() {
        let before = input.len();
        let field = next_field(&mut input)?.ok_or_else(DecodeError::projection)?;
        let consumed = before - input.len();
        let raw = &source[source.len() - before..source.len() - before + consumed];
        match field.number {
            FILL_COLOR_FIELD => {
                if found_color {
                    return Err(DecodeError::duplicate_singular("TSD.FillArchive.color"));
                }
                found_color = true;
                let payload = field.bytes()?;
                let rewritten = rewrite_color_payload(payload, color, max_message_bytes)?;
                append_length_field(&mut output, FILL_COLOR_FIELD, &rewritten);
            },
            // A solid replacement cannot retain another selected fill branch,
            // but all future/extension root fields retain exact source bytes.
            FILL_GRADIENT_FIELD | FILL_IMAGE_FIELD => {},
            _ => output.extend_from_slice(raw),
        }
    }
    if !found_color {
        append_length_field(&mut output, FILL_COLOR_FIELD, &replacement);
    }
    Ok(output)
}

/// Replace selected native gradient fields while retaining every unknown
/// `FillArchive` extension field and its original wire framing.
fn rewrite_gradient_fill(
    source: &[u8],
    gradient: GradientWrite<'_>,
    max_message_bytes: usize,
) -> Result<Vec<u8>, DecodeError> {
    let replacement = encode_gradient_payload(gradient, max_message_bytes)?;
    let mut output = try_vec_bounded(
        source
            .len()
            .saturating_add(replacement.len())
            .saturating_add(32),
        max_message_bytes,
    )?;
    let mut input = source;
    let mut found_gradient = false;
    while !input.is_empty() {
        let before = input.len();
        let field = next_field(&mut input)?.ok_or_else(DecodeError::projection)?;
        let consumed = before - input.len();
        let raw = &source[source.len() - before..source.len() - before + consumed];
        match field.number {
            FILL_COLOR_FIELD | FILL_IMAGE_FIELD => {},
            FILL_GRADIENT_FIELD => {
                if found_gradient {
                    return Err(DecodeError::duplicate_singular("TSD.FillArchive.gradient"));
                }
                found_gradient = true;
                let payload = field.bytes()?;
                reject_unknown_selected_gradient_fields(payload)?;
                let rewritten = rewrite_gradient_payload(payload, &replacement, max_message_bytes)?;
                append_length_field(&mut output, FILL_GRADIENT_FIELD, &rewritten);
            },
            _ => output.extend_from_slice(raw),
        }
    }
    if !found_gradient {
        append_length_field(&mut output, FILL_GRADIENT_FIELD, &replacement);
    }
    Ok(output)
}

/// A typed gradient replacement cannot map arbitrary extension fields nested
/// inside a stop, its color, or its angle archive to a new stop/value.  Refuse
/// that rewrite instead of silently discarding producer-authored bytes.
fn reject_unknown_selected_gradient_fields(source: &[u8]) -> Result<(), DecodeError> {
    let mut input = source;
    while let Some(field) = next_field(&mut input)? {
        match field.number {
            GRADIENT_STOP_FIELD => {
                let mut stop_input = field.bytes()?;
                while let Some(stop_field) = next_field(&mut stop_input)? {
                    match stop_field.number {
                        STOP_COLOR_FIELD => {
                            let mut color_input = stop_field.bytes()?;
                            while let Some(color_field) = next_field(&mut color_input)? {
                                if !matches!(
                                    color_field.number,
                                    COLOR_MODEL_FIELD
                                        | COLOR_RED_FIELD..=COLOR_BLUE_FIELD
                                        | COLOR_ALPHA_FIELD
                                        | COLOR_CYAN_FIELD..=COLOR_WHITE_FIELD
                                        | COLOR_SPACE_FIELD
                                ) {
                                    return Err(DecodeError::projection());
                                }
                            }
                        },
                        STOP_FRACTION_FIELD | STOP_INFLECTION_FIELD => {},
                        _ => return Err(DecodeError::projection()),
                    }
                }
            },
            GRADIENT_TYPE_FIELD
            | GRADIENT_OPACITY_FIELD
            | GRADIENT_ADVANCED_FIELD
            | GRADIENT_ANGLE_FIELD => {
                if field.number == GRADIENT_ANGLE_FIELD {
                    let mut angle_input = field.bytes()?;
                    while let Some(angle_field) = next_field(&mut angle_input)? {
                        if angle_field.number != ANGLE_RADIANS_FIELD {
                            return Err(DecodeError::projection());
                        }
                    }
                }
            },
            // A typed replacement has no representation for the transform
            // archive.  Retaining the field would attach it to a new set of
            // stops, while dropping it would discard producer-authored
            // geometry.  Refuse every transform, including transforms that
            // contain only unknown nested extensions.
            GRADIENT_TRANSFORM_FIELD => return Err(DecodeError::projection()),
            _ => {},
        }
    }
    Ok(())
}

/// Replace selected `GradientArchive` fields while retaining unknown nested
/// extension fields with their original non-canonical framing. Repeated stop
/// messages are selected semantic data and are intentionally replaced as one
/// unit; an extension field inside an old stop therefore cannot silently
/// attach to a new stop value.
fn rewrite_gradient_payload(
    source: &[u8],
    replacement: &[u8],
    max_message_bytes: usize,
) -> Result<Vec<u8>, DecodeError> {
    let mut unknown = try_vec_bounded(source.len(), max_message_bytes)?;
    let mut input = source;
    while !input.is_empty() {
        let before = input.len();
        let field = next_field(&mut input)?.ok_or_else(DecodeError::projection)?;
        let consumed = before - input.len();
        let raw = &source[source.len() - before..source.len() - before + consumed];
        if field.number > GRADIENT_TRANSFORM_FIELD {
            unknown.extend_from_slice(raw);
        }
    }
    let mut output = try_vec_bounded(
        replacement
            .len()
            .saturating_add(unknown.len())
            .saturating_add(16),
        max_message_bytes,
    )?;
    output.extend_from_slice(replacement);
    output.extend_from_slice(&unknown);
    Ok(output)
}

/// Patch the known RGB color scalars in place, dropping incompatible CMYK or
/// white components while retaining unknown color extension fields verbatim.
fn rewrite_color_payload(
    source: &[u8],
    color: ColorWrite,
    max_message_bytes: usize,
) -> Result<Vec<u8>, DecodeError> {
    validate_color_write(color)?;
    let mut output = try_vec_bounded(source.len().saturating_add(32), max_message_bytes)?;
    let mut input = source;
    let mut seen = 0u16;
    while !input.is_empty() {
        let before = input.len();
        let field = next_field(&mut input)?.ok_or_else(DecodeError::projection)?;
        let consumed = before - input.len();
        let raw = &source[source.len() - before..source.len() - before + consumed];
        match field.number {
            COLOR_MODEL_FIELD => {
                unique_bit(&mut seen, 0, "TSP.Color.model")?;
                field.int32()?;
                append_varint_field(&mut output, COLOR_MODEL_FIELD, RGB_MODEL as u64);
            },
            COLOR_RED_FIELD => {
                unique_bit(&mut seen, 1, "TSP.Color.r")?;
                field.float()?;
                append_fixed32_field(&mut output, COLOR_RED_FIELD, color.red);
            },
            COLOR_GREEN_FIELD => {
                unique_bit(&mut seen, 2, "TSP.Color.g")?;
                field.float()?;
                append_fixed32_field(&mut output, COLOR_GREEN_FIELD, color.green);
            },
            COLOR_BLUE_FIELD => {
                unique_bit(&mut seen, 3, "TSP.Color.b")?;
                field.float()?;
                append_fixed32_field(&mut output, COLOR_BLUE_FIELD, color.blue);
            },
            COLOR_ALPHA_FIELD => {
                unique_bit(&mut seen, 4, "TSP.Color.a")?;
                field.float()?;
                append_fixed32_field(&mut output, COLOR_ALPHA_FIELD, color.alpha);
            },
            COLOR_SPACE_FIELD => {
                unique_bit(&mut seen, 5, "TSP.Color.rgbspace")?;
                field.int32()?;
                append_varint_field(
                    &mut output,
                    COLOR_SPACE_FIELD,
                    match color.rgb_space {
                        RgbSpace::Srgb => SRGB_SPACE as u64,
                        RgbSpace::DisplayP3 => P3_SPACE as u64,
                    },
                );
            },
            COLOR_CYAN_FIELD | COLOR_MAGENTA_FIELD | COLOR_YELLOW_FIELD | COLOR_BLACK_FIELD
            | COLOR_WHITE_FIELD => {
                // These are known selected fields, not extensions.  They are
                // intentionally removed when a semantic RGB solid is written.
            },
            _ => output.extend_from_slice(raw),
        }
    }
    if seen & (1 << 0) == 0 {
        append_varint_field(&mut output, COLOR_MODEL_FIELD, RGB_MODEL as u64);
    }
    if seen & (1 << 1) == 0 {
        append_fixed32_field(&mut output, COLOR_RED_FIELD, color.red);
    }
    if seen & (1 << 2) == 0 {
        append_fixed32_field(&mut output, COLOR_GREEN_FIELD, color.green);
    }
    if seen & (1 << 3) == 0 {
        append_fixed32_field(&mut output, COLOR_BLUE_FIELD, color.blue);
    }
    if seen & (1 << 4) == 0 {
        append_fixed32_field(&mut output, COLOR_ALPHA_FIELD, color.alpha);
    }
    if seen & (1 << 5) == 0 {
        append_varint_field(
            &mut output,
            COLOR_SPACE_FIELD,
            match color.rgb_space {
                RgbSpace::Srgb => SRGB_SPACE as u64,
                RgbSpace::DisplayP3 => P3_SPACE as u64,
            },
        );
    }
    Ok(output)
}

pub(super) fn try_vec(capacity: usize) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(capacity)
        .map_err(|_error| DecodeError {
            kind: DecodeErrorKind::Allocation {
                requested: capacity,
            },
        })?;
    Ok(output)
}

pub(super) fn try_vec_bounded(capacity: usize, maximum: usize) -> Result<Vec<u8>, DecodeError> {
    // The exact output size is checked before encoding.  Capping the initial
    // reservation here keeps all handwritten scratch buffers within the
    // configured message ceiling while still allowing a measured candidate
    // smaller than that ceiling to grow normally.
    try_vec(capacity.min(maximum))
}

pub(super) fn append_varint_field(output: &mut Vec<u8>, number: u32, value: u64) {
    append_varint(output, u64::from(number) << 3);
    append_varint(output, value);
}

pub(super) fn append_fixed32_field(output: &mut Vec<u8>, number: u32, value: f32) {
    append_varint(output, (u64::from(number) << 3) | 5);
    output.extend_from_slice(&value.to_le_bytes());
}

pub(super) fn append_length_field(output: &mut Vec<u8>, number: u32, payload: &[u8]) {
    append_varint(output, (u64::from(number) << 3) | 2);
    append_varint(output, payload.len() as u64);
    output.extend_from_slice(payload);
}

pub(super) fn append_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}
