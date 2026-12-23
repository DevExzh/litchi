use super::{
    ANGLE_RADIANS_FIELD, BackgroundWrite, COLOR_ALPHA_FIELD, COLOR_BLACK_FIELD, COLOR_BLUE_FIELD,
    COLOR_CYAN_FIELD, COLOR_GREEN_FIELD, COLOR_MAGENTA_FIELD, COLOR_MODEL_FIELD, COLOR_RED_FIELD,
    COLOR_SPACE_FIELD, COLOR_WHITE_FIELD, COLOR_YELLOW_FIELD, ColorWrite, DecodeError,
    FILL_COLOR_FIELD, FILL_GRADIENT_FIELD, FILL_IMAGE_FIELD, GRADIENT_ADVANCED_FIELD,
    GRADIENT_ANGLE_FIELD, GRADIENT_OPACITY_FIELD, GRADIENT_STOP_FIELD, GRADIENT_TRANSFORM_FIELD,
    GRADIENT_TYPE_FIELD, GradientKind, GradientWrite, OutputMeasure, P3_SPACE, RGB_MODEL, RgbSpace,
    SRGB_SPACE, STOP_COLOR_FIELD, STOP_FRACTION_FIELD, STOP_INFLECTION_FIELD, find_root_payload,
    next_field, unique_bit, validate_color_write, validate_gradient_write,
};

pub(super) fn measure_write_output_len(
    source: &[u8],
    write: BackgroundWrite<'_>,
) -> Result<OutputMeasure, DecodeError> {
    match write {
        BackgroundWrite::Clear => Ok(OutputMeasure {
            bytes: 0,
            scan_bytes: 0,
        }),
        BackgroundWrite::Raw(payload) => Ok(OutputMeasure {
            bytes: payload.len(),
            scan_bytes: 0,
        }),
        BackgroundWrite::Solid(color) => measure_solid_output_len(source, color),
        BackgroundWrite::Gradient(gradient) => measure_gradient_output_len(source, gradient),
    }
}

pub(super) fn count_rewrite_allocations(
    source: &[u8],
    write: BackgroundWrite<'_>,
) -> Result<usize, DecodeError> {
    match write {
        BackgroundWrite::Clear => Ok(0),
        BackgroundWrite::Raw(_) => Ok(1),
        BackgroundWrite::Solid(_) => {
            let has_color = find_root_payload(source, FILL_COLOR_FIELD)?.is_some();
            Ok(if has_color { 3 } else { 2 })
        },
        BackgroundWrite::Gradient(gradient) => {
            let has_gradient = find_root_payload(source, FILL_GRADIENT_FIELD)?.is_some();
            let base = gradient
                .stops
                .len()
                .checked_mul(2)
                .and_then(|value| value.checked_add(3))
                .ok_or_else(DecodeError::projection)?;
            if has_gradient {
                base.checked_add(2).ok_or_else(DecodeError::projection)
            } else {
                Ok(base)
            }
        },
    }
}

fn measure_solid_output_len(
    source: &[u8],
    color: ColorWrite,
) -> Result<OutputMeasure, DecodeError> {
    validate_color_write(color)?;
    let replacement_len = encoded_color_len();
    let mut output_len = 0usize;
    let mut input = source;
    let mut found_color = false;
    let mut scan_bytes = source.len();
    while !input.is_empty() {
        let before = input.len();
        let field = next_field(&mut input)?.ok_or_else(DecodeError::projection)?;
        let consumed = before - input.len();
        let raw_len = consumed;
        match field.number {
            FILL_COLOR_FIELD => {
                if found_color {
                    return Err(DecodeError::duplicate_singular("TSD.FillArchive.color"));
                }
                found_color = true;
                let payload = field.bytes()?;
                let (rewritten, color_scan_bytes) = measure_color_payload_len(payload, color)?;
                scan_bytes = scan_bytes
                    .checked_add(color_scan_bytes)
                    .ok_or_else(DecodeError::projection)?;
                output_len = output_len
                    .checked_add(length_field_len(FILL_COLOR_FIELD, rewritten))
                    .ok_or_else(DecodeError::projection)?;
            },
            FILL_GRADIENT_FIELD | FILL_IMAGE_FIELD => {},
            _ => {
                output_len = output_len
                    .checked_add(raw_len)
                    .ok_or_else(DecodeError::projection)?;
            },
        }
    }
    if !found_color {
        output_len = output_len
            .checked_add(length_field_len(FILL_COLOR_FIELD, replacement_len))
            .ok_or_else(DecodeError::projection)?;
    }
    Ok(OutputMeasure {
        bytes: output_len,
        scan_bytes,
    })
}

fn measure_color_payload_len(
    source: &[u8],
    color: ColorWrite,
) -> Result<(usize, usize), DecodeError> {
    let mut output_len = 0usize;
    let mut input = source;
    let mut seen = 0u16;
    while !input.is_empty() {
        let before = input.len();
        let field = next_field(&mut input)?.ok_or_else(DecodeError::projection)?;
        let consumed = before - input.len();
        match field.number {
            COLOR_MODEL_FIELD => {
                unique_bit(&mut seen, 0, "TSP.Color.model")?;
                field.int32()?;
                output_len = output_len
                    .checked_add(varint_field_len(COLOR_MODEL_FIELD, RGB_MODEL as u64))
                    .ok_or_else(DecodeError::projection)?;
            },
            COLOR_RED_FIELD => {
                unique_bit(&mut seen, 1, "TSP.Color.r")?;
                field.float()?;
                output_len = output_len
                    .checked_add(fixed32_field_len(COLOR_RED_FIELD))
                    .ok_or_else(DecodeError::projection)?;
            },
            COLOR_GREEN_FIELD => {
                unique_bit(&mut seen, 2, "TSP.Color.g")?;
                field.float()?;
                output_len = output_len
                    .checked_add(fixed32_field_len(COLOR_GREEN_FIELD))
                    .ok_or_else(DecodeError::projection)?;
            },
            COLOR_BLUE_FIELD => {
                unique_bit(&mut seen, 3, "TSP.Color.b")?;
                field.float()?;
                output_len = output_len
                    .checked_add(fixed32_field_len(COLOR_BLUE_FIELD))
                    .ok_or_else(DecodeError::projection)?;
            },
            COLOR_ALPHA_FIELD => {
                unique_bit(&mut seen, 4, "TSP.Color.a")?;
                field.float()?;
                output_len = output_len
                    .checked_add(fixed32_field_len(COLOR_ALPHA_FIELD))
                    .ok_or_else(DecodeError::projection)?;
            },
            COLOR_SPACE_FIELD => {
                unique_bit(&mut seen, 5, "TSP.Color.rgbspace")?;
                field.int32()?;
                output_len = output_len
                    .checked_add(varint_field_len(COLOR_SPACE_FIELD, rgb_space_value(color)))
                    .ok_or_else(DecodeError::projection)?;
            },
            COLOR_CYAN_FIELD | COLOR_MAGENTA_FIELD | COLOR_YELLOW_FIELD | COLOR_BLACK_FIELD
            | COLOR_WHITE_FIELD => {},
            _ => {
                output_len = output_len
                    .checked_add(consumed)
                    .ok_or_else(DecodeError::projection)?;
            },
        }
    }
    let missing = [
        (0, varint_field_len(COLOR_MODEL_FIELD, RGB_MODEL as u64)),
        (1, fixed32_field_len(COLOR_RED_FIELD)),
        (2, fixed32_field_len(COLOR_GREEN_FIELD)),
        (3, fixed32_field_len(COLOR_BLUE_FIELD)),
        (4, fixed32_field_len(COLOR_ALPHA_FIELD)),
        (
            5,
            varint_field_len(COLOR_SPACE_FIELD, rgb_space_value(color)),
        ),
    ];
    for (bit, length) in missing {
        if seen & (1 << bit) == 0 {
            output_len = output_len
                .checked_add(length)
                .ok_or_else(DecodeError::projection)?;
        }
    }
    Ok((output_len, source.len()))
}

fn measure_gradient_output_len(
    source: &[u8],
    gradient: GradientWrite<'_>,
) -> Result<OutputMeasure, DecodeError> {
    let replacement_len = encoded_gradient_payload_len(gradient)?;
    let mut output_len = 0usize;
    let mut input = source;
    let mut found_gradient = false;
    let mut scan_bytes = source.len();
    while !input.is_empty() {
        let before = input.len();
        let field = next_field(&mut input)?.ok_or_else(DecodeError::projection)?;
        let consumed = before - input.len();
        match field.number {
            FILL_COLOR_FIELD | FILL_IMAGE_FIELD => {},
            FILL_GRADIENT_FIELD => {
                if found_gradient {
                    return Err(DecodeError::duplicate_singular("TSD.FillArchive.gradient"));
                }
                found_gradient = true;
                let payload = field.bytes()?;
                let (unknown_len, nested_scan_bytes) = measure_unknown_gradient_fields(payload)?;
                scan_bytes = scan_bytes
                    .checked_add(nested_scan_bytes)
                    .ok_or_else(DecodeError::projection)?;
                let rewritten_len = replacement_len
                    .checked_add(unknown_len)
                    .ok_or_else(DecodeError::projection)?;
                output_len = output_len
                    .checked_add(length_field_len(FILL_GRADIENT_FIELD, rewritten_len))
                    .ok_or_else(DecodeError::projection)?;
            },
            _ => {
                output_len = output_len
                    .checked_add(consumed)
                    .ok_or_else(DecodeError::projection)?;
            },
        }
    }
    if !found_gradient {
        output_len = output_len
            .checked_add(length_field_len(FILL_GRADIENT_FIELD, replacement_len))
            .ok_or_else(DecodeError::projection)?;
    }
    Ok(OutputMeasure {
        bytes: output_len,
        scan_bytes,
    })
}

fn measure_unknown_gradient_fields(source: &[u8]) -> Result<(usize, usize), DecodeError> {
    let mut input = source;
    let mut length = 0usize;
    while !input.is_empty() {
        let before = input.len();
        let field = next_field(&mut input)?.ok_or_else(DecodeError::projection)?;
        let consumed = before - input.len();
        if field.number > GRADIENT_TRANSFORM_FIELD {
            length = length
                .checked_add(consumed)
                .ok_or_else(DecodeError::projection)?;
        }
    }
    Ok((length, source.len()))
}

fn encoded_color_len() -> usize {
    varint_field_len(COLOR_MODEL_FIELD, RGB_MODEL as u64)
        + fixed32_field_len(COLOR_RED_FIELD)
        + fixed32_field_len(COLOR_GREEN_FIELD)
        + fixed32_field_len(COLOR_BLUE_FIELD)
        + fixed32_field_len(COLOR_ALPHA_FIELD)
        + varint_field_len(COLOR_SPACE_FIELD, SRGB_SPACE as u64)
}

fn encoded_gradient_payload_len(gradient: GradientWrite<'_>) -> Result<usize, DecodeError> {
    validate_gradient_write(gradient)?;
    let stop_color_len = encoded_color_len();
    let stop_len = length_field_len(STOP_COLOR_FIELD, stop_color_len)
        + fixed32_field_len(STOP_FRACTION_FIELD)
        + fixed32_field_len(STOP_INFLECTION_FIELD);
    let angle_len = fixed32_field_len(ANGLE_RADIANS_FIELD);
    let mut length = varint_field_len(
        GRADIENT_TYPE_FIELD,
        match gradient.kind {
            GradientKind::Linear => 0,
            GradientKind::Radial => 1,
        },
    );
    length = length
        .checked_add(
            gradient
                .stops
                .len()
                .checked_mul(length_field_len(GRADIENT_STOP_FIELD, stop_len))
                .ok_or_else(DecodeError::projection)?,
        )
        .and_then(|value| value.checked_add(fixed32_field_len(GRADIENT_OPACITY_FIELD)))
        .and_then(|value| {
            value.checked_add(varint_field_len(
                GRADIENT_ADVANCED_FIELD,
                u64::from(gradient.advanced),
            ))
        })
        .and_then(|value| value.checked_add(length_field_len(GRADIENT_ANGLE_FIELD, angle_len)))
        .ok_or_else(DecodeError::projection)?;
    Ok(length)
}

fn varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

fn varint_field_len(number: u32, value: u64) -> usize {
    varint_len(u64::from(number) << 3) + varint_len(value)
}

fn fixed32_field_len(number: u32) -> usize {
    varint_len((u64::from(number) << 3) | 5) + 4
}

fn length_field_len(number: u32, payload_len: usize) -> usize {
    varint_len((u64::from(number) << 3) | 2) + varint_len(payload_len as u64) + payload_len
}

fn rgb_space_value(color: ColorWrite) -> u64 {
    match color.rgb_space {
        RgbSpace::Srgb => SRGB_SPACE as u64,
        RgbSpace::DisplayP3 => P3_SPACE as u64,
    }
}
