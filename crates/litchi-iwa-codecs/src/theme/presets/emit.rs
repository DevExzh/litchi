use super::{
    ANGLE_RADIANS_FIELD, COLOR_ALPHA_FIELD, COLOR_BLUE_FIELD, COLOR_GREEN_FIELD, COLOR_MODEL_FIELD,
    COLOR_RED_FIELD, COLOR_SPACE_FIELD, CONTACT_HEIGHT_FIELD, CONTACT_OFFSET_FIELD,
    CURVED_CURVE_FIELD, ColorWrite, FILL_COLOR_FIELD, FILL_GRADIENT_FIELD, FILL_IMAGE_FIELD,
    FillWrite, GRADIENT_ADVANCED_FIELD, GRADIENT_ANGLE_FIELD, GRADIENT_OPACITY_FIELD,
    GRADIENT_STOP_FIELD, GRADIENT_TYPE_FIELD, GradientKind, GradientStopWrite, GradientWrite,
    IMAGE_REFERENCE_COLOR_FIELD, IMAGE_SIZE_FIELD, IMAGE_TECHNIQUE_FIELD, IMAGE_TINT_FIELD,
    IMAGE_UNTAGGED_FIELD, ImageFillWrite, RGB_MODEL, SHADOW_ANGLE_FIELD, SHADOW_COLOR_FIELD,
    SHADOW_CONTACT_FIELD, SHADOW_CURVED_FIELD, SHADOW_DROP_FIELD, SHADOW_ENABLED_FIELD,
    SHADOW_OFFSET_FIELD, SHADOW_OPACITY_FIELD, SHADOW_RADIUS_FIELD, SHADOW_TYPE_FIELD,
    SIZE_HEIGHT_FIELD, SIZE_WIDTH_FIELD, STOP_COLOR_FIELD, STOP_FRACTION_FIELD,
    STOP_INFLECTION_FIELD, ShadowKind, ShadowWrite, ThemeReferenceSnapshot, fixed32_field_len,
    length_field_len, rgb_space_value, varint_field_len,
};

pub(super) fn append_references(
    output: &mut Vec<u8>,
    field_number: u32,
    references: &[ThemeReferenceSnapshot],
) {
    for reference in references {
        let payload_len = reference_payload_len(*reference);
        append_length_header(output, field_number, payload_len);
        append_reference_payload(output, *reference);
    }
}

fn append_reference_payload(output: &mut Vec<u8>, reference: ThemeReferenceSnapshot) {
    append_varint_field(output, 1, reference.identifier);
    if let Some(value) = reference.deprecated_type {
        append_varint_field(output, 2, value as i64 as u64);
    }
    if let Some(value) = reference.deprecated_is_external {
        append_varint_field(output, 3, u64::from(value));
    }
}

fn reference_payload_len(reference: ThemeReferenceSnapshot) -> usize {
    let mut length = varint_field_len(1, reference.identifier);
    if let Some(value) = reference.deprecated_type {
        length += varint_field_len(2, value as i64 as u64);
    }
    if let Some(value) = reference.deprecated_is_external {
        length += varint_field_len(3, u64::from(value));
    }
    length
}

pub(super) fn encoded_color_len(color: ColorWrite) -> usize {
    varint_field_len(COLOR_MODEL_FIELD, RGB_MODEL)
        + fixed32_field_len(COLOR_RED_FIELD)
        + fixed32_field_len(COLOR_GREEN_FIELD)
        + fixed32_field_len(COLOR_BLUE_FIELD)
        + fixed32_field_len(COLOR_ALPHA_FIELD)
        + varint_field_len(COLOR_SPACE_FIELD, rgb_space_value(color.rgb_space))
}

fn encoded_gradient_stop_len(stop: GradientStopWrite) -> usize {
    length_field_len(STOP_COLOR_FIELD, encoded_color_len(stop.color))
        + fixed32_field_len(STOP_FRACTION_FIELD)
        + fixed32_field_len(STOP_INFLECTION_FIELD)
}

fn encoded_gradient_len(gradient: GradientWrite<'_>) -> usize {
    let stops = gradient
        .stops
        .iter()
        .map(|stop| length_field_len(GRADIENT_STOP_FIELD, encoded_gradient_stop_len(*stop)))
        .sum::<usize>();
    varint_field_len(
        GRADIENT_TYPE_FIELD,
        match gradient.kind {
            GradientKind::Linear => 0,
            GradientKind::Radial => 1,
        },
    ) + stops
        + fixed32_field_len(GRADIENT_OPACITY_FIELD)
        + varint_field_len(GRADIENT_ADVANCED_FIELD, u64::from(gradient.advanced))
        + length_field_len(GRADIENT_ANGLE_FIELD, fixed32_field_len(ANGLE_RADIANS_FIELD))
}

fn encoded_size_len() -> usize {
    fixed32_field_len(SIZE_WIDTH_FIELD) + fixed32_field_len(SIZE_HEIGHT_FIELD)
}

fn encoded_image_len(image: ImageFillWrite) -> usize {
    let mut length = varint_field_len(IMAGE_TECHNIQUE_FIELD, image.technique.value());
    if let Some(color) = image.tint {
        length += length_field_len(IMAGE_TINT_FIELD, encoded_color_len(color));
    }
    if image.fill_size.is_some() {
        length += length_field_len(IMAGE_SIZE_FIELD, encoded_size_len());
    }
    if let Some(value) = image.interprets_untagged_image_data_as_generic {
        length += varint_field_len(IMAGE_UNTAGGED_FIELD, u64::from(value));
    }
    if let Some(color) = image.reference_color {
        length += length_field_len(IMAGE_REFERENCE_COLOR_FIELD, encoded_color_len(color));
    }
    length
}

pub(super) fn encoded_fill_len(fill: FillWrite<'_>) -> usize {
    match fill {
        FillWrite::Empty => 0,
        FillWrite::Solid(color) => length_field_len(FILL_COLOR_FIELD, encoded_color_len(color)),
        FillWrite::Gradient(gradient) => {
            length_field_len(FILL_GRADIENT_FIELD, encoded_gradient_len(gradient))
        },
        FillWrite::Image(image) => length_field_len(FILL_IMAGE_FIELD, encoded_image_len(image)),
    }
}

pub(super) fn encoded_shadow_len(shadow: ShadowWrite) -> usize {
    if shadow.empty {
        return 0;
    }
    let mut length = length_field_len(SHADOW_COLOR_FIELD, encoded_color_len(shadow.color))
        + fixed32_field_len(SHADOW_ANGLE_FIELD)
        + fixed32_field_len(SHADOW_OFFSET_FIELD)
        + varint_field_len(SHADOW_RADIUS_FIELD, shadow.radius as i64 as u64)
        + fixed32_field_len(SHADOW_OPACITY_FIELD)
        + varint_field_len(SHADOW_ENABLED_FIELD, u64::from(shadow.is_enabled));
    let nested = match shadow.kind {
        ShadowKind::Drop if shadow.drop_shadow_record => Some((SHADOW_DROP_FIELD, 0)),
        ShadowKind::Drop => None,
        ShadowKind::Contact { offset, .. } => Some((
            SHADOW_CONTACT_FIELD,
            fixed32_field_len(CONTACT_HEIGHT_FIELD)
                + offset.map_or(0, |_| fixed32_field_len(CONTACT_OFFSET_FIELD)),
        )),
        ShadowKind::Curved { .. } => {
            Some((SHADOW_CURVED_FIELD, fixed32_field_len(CURVED_CURVE_FIELD)))
        },
    };
    length += varint_field_len(
        SHADOW_TYPE_FIELD,
        match shadow.kind {
            ShadowKind::Drop => 0,
            ShadowKind::Contact { .. } => 1,
            ShadowKind::Curved { .. } => 2,
        },
    );
    length + nested.map_or(0, |(field, payload)| length_field_len(field, payload))
}

pub(super) fn append_fill(output: &mut Vec<u8>, fill: FillWrite<'_>) {
    match fill {
        FillWrite::Empty => {},
        FillWrite::Solid(color) => {
            append_length_field(
                output,
                FILL_COLOR_FIELD,
                encoded_color_len(color),
                |nested| append_color(nested, color),
            );
        },
        FillWrite::Gradient(gradient) => {
            append_length_field(
                output,
                FILL_GRADIENT_FIELD,
                encoded_gradient_len(gradient),
                |nested| append_gradient(nested, gradient),
            );
        },
        FillWrite::Image(image) => {
            append_length_field(
                output,
                FILL_IMAGE_FIELD,
                encoded_image_len(image),
                |nested| append_image(nested, image),
            );
        },
    }
}

fn append_color(output: &mut Vec<u8>, color: ColorWrite) {
    append_varint_field(output, COLOR_MODEL_FIELD, RGB_MODEL);
    append_fixed32_field(output, COLOR_RED_FIELD, color.red);
    append_fixed32_field(output, COLOR_GREEN_FIELD, color.green);
    append_fixed32_field(output, COLOR_BLUE_FIELD, color.blue);
    append_fixed32_field(output, COLOR_ALPHA_FIELD, color.alpha);
    append_varint_field(output, COLOR_SPACE_FIELD, rgb_space_value(color.rgb_space));
}

fn append_gradient(output: &mut Vec<u8>, gradient: GradientWrite<'_>) {
    append_varint_field(
        output,
        GRADIENT_TYPE_FIELD,
        match gradient.kind {
            GradientKind::Linear => 0,
            GradientKind::Radial => 1,
        },
    );
    for stop in gradient.stops {
        append_length_field(
            output,
            GRADIENT_STOP_FIELD,
            encoded_gradient_stop_len(*stop),
            |nested| {
                append_length_field(
                    nested,
                    STOP_COLOR_FIELD,
                    encoded_color_len(stop.color),
                    |color| append_color(color, stop.color),
                );
                append_fixed32_field(nested, STOP_FRACTION_FIELD, stop.fraction);
                append_fixed32_field(nested, STOP_INFLECTION_FIELD, stop.inflection);
            },
        );
    }
    append_fixed32_field(output, GRADIENT_OPACITY_FIELD, gradient.opacity);
    append_varint_field(
        output,
        GRADIENT_ADVANCED_FIELD,
        u64::from(gradient.advanced),
    );
    append_length_field(
        output,
        GRADIENT_ANGLE_FIELD,
        fixed32_field_len(ANGLE_RADIANS_FIELD),
        |nested| append_fixed32_field(nested, ANGLE_RADIANS_FIELD, gradient.angle_radians),
    );
}

fn append_image(output: &mut Vec<u8>, image: ImageFillWrite) {
    append_varint_field(output, IMAGE_TECHNIQUE_FIELD, image.technique.value());
    if let Some(color) = image.tint {
        append_length_field(
            output,
            IMAGE_TINT_FIELD,
            encoded_color_len(color),
            |nested| append_color(nested, color),
        );
    }
    if let Some(size) = image.fill_size {
        append_length_field(output, IMAGE_SIZE_FIELD, encoded_size_len(), |nested| {
            append_fixed32_field(nested, SIZE_WIDTH_FIELD, size.width);
            append_fixed32_field(nested, SIZE_HEIGHT_FIELD, size.height);
        });
    }
    if let Some(value) = image.interprets_untagged_image_data_as_generic {
        append_varint_field(output, IMAGE_UNTAGGED_FIELD, u64::from(value));
    }
    if let Some(color) = image.reference_color {
        append_length_field(
            output,
            IMAGE_REFERENCE_COLOR_FIELD,
            encoded_color_len(color),
            |nested| append_color(nested, color),
        );
    }
}

pub(super) fn append_shadow(output: &mut Vec<u8>, shadow: ShadowWrite) {
    if shadow.empty {
        return;
    }
    append_length_field(
        output,
        SHADOW_COLOR_FIELD,
        encoded_color_len(shadow.color),
        |nested| append_color(nested, shadow.color),
    );
    append_fixed32_field(output, SHADOW_ANGLE_FIELD, shadow.angle);
    append_fixed32_field(output, SHADOW_OFFSET_FIELD, shadow.offset);
    append_varint_field(output, SHADOW_RADIUS_FIELD, shadow.radius as i64 as u64);
    append_fixed32_field(output, SHADOW_OPACITY_FIELD, shadow.opacity);
    append_varint_field(output, SHADOW_ENABLED_FIELD, u64::from(shadow.is_enabled));
    match shadow.kind {
        ShadowKind::Drop => {
            append_varint_field(output, SHADOW_TYPE_FIELD, 0);
            if shadow.drop_shadow_record {
                append_length_header(output, SHADOW_DROP_FIELD, 0);
            }
        },
        ShadowKind::Contact { height, offset } => {
            append_varint_field(output, SHADOW_TYPE_FIELD, 1);
            append_length_field(
                output,
                SHADOW_CONTACT_FIELD,
                fixed32_field_len(CONTACT_HEIGHT_FIELD)
                    + offset.map_or(0, |_| fixed32_field_len(CONTACT_OFFSET_FIELD)),
                |nested| {
                    append_fixed32_field(nested, CONTACT_HEIGHT_FIELD, height);
                    if let Some(offset) = offset {
                        append_fixed32_field(nested, CONTACT_OFFSET_FIELD, offset);
                    }
                },
            );
        },
        ShadowKind::Curved { curve } => {
            append_varint_field(output, SHADOW_TYPE_FIELD, 2);
            append_length_field(
                output,
                SHADOW_CURVED_FIELD,
                fixed32_field_len(CURVED_CURVE_FIELD),
                |nested| append_fixed32_field(nested, CURVED_CURVE_FIELD, curve),
            );
        },
    }
}

pub(super) fn append_length_field(
    output: &mut Vec<u8>,
    number: u32,
    payload_len: usize,
    append_payload: impl FnOnce(&mut Vec<u8>),
) {
    append_length_header(output, number, payload_len);
    append_payload(output);
}

fn append_length_header(output: &mut Vec<u8>, number: u32, payload_len: usize) {
    append_varint((u64::from(number) << 3) | 2, output);
    append_varint(payload_len as u64, output);
}

fn append_varint_field(output: &mut Vec<u8>, number: u32, value: u64) {
    append_varint(u64::from(number) << 3, output);
    append_varint(value, output);
}

fn append_fixed32_field(output: &mut Vec<u8>, number: u32, value: f32) {
    append_varint((u64::from(number) << 3) | 5, output);
    output.extend_from_slice(&value.to_bits().to_le_bytes());
}

fn append_varint(mut value: u64, output: &mut Vec<u8>) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}
