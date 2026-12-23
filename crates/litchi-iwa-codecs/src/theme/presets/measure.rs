use super::{
    ANGLE_RADIANS_FIELD, COLOR_ALPHA_FIELD, COLOR_BLUE_FIELD, COLOR_GREEN_FIELD, COLOR_MODEL_FIELD,
    COLOR_RED_FIELD, COLOR_SPACE_FIELD, CONTACT_HEIGHT_FIELD, CONTACT_OFFSET_FIELD,
    CURVED_CURVE_FIELD, ColorWrite, FILL_COLOR_FIELD, FILL_GRADIENT_FIELD, FILL_IMAGE_FIELD,
    FillWrite, GRADIENT_ADVANCED_FIELD, GRADIENT_ANGLE_FIELD, GRADIENT_OPACITY_FIELD,
    GRADIENT_STOP_FIELD, GRADIENT_TYPE_FIELD, GradientKind, GradientStopWrite, GradientWrite,
    IMAGE_REFERENCE_COLOR_FIELD, IMAGE_SIZE_FIELD, IMAGE_TECHNIQUE_FIELD, IMAGE_TINT_FIELD,
    IMAGE_UNTAGGED_FIELD, ImageFillWrite, MAX_AUTOMATIC_LIMIT, MAX_RECURSION_LIMIT, RGB_MODEL,
    RgbSpace, SHADOW_ANGLE_FIELD, SHADOW_COLOR_FIELD, SHADOW_CONTACT_FIELD, SHADOW_CURVED_FIELD,
    SHADOW_DROP_FIELD, SHADOW_ENABLED_FIELD, SHADOW_OFFSET_FIELD, SHADOW_OPACITY_FIELD,
    SHADOW_RADIUS_FIELD, SHADOW_TYPE_FIELD, SIZE_HEIGHT_FIELD, SIZE_WIDTH_FIELD, STOP_COLOR_FIELD,
    STOP_FRACTION_FIELD, STOP_INFLECTION_FIELD, ShadowKind, ShadowWrite, SizeWrite,
    ThemePresetEncodeOptions, ThemePresetError, ThemePresetFamily, ThemePresetLimit,
    ThemeReferenceSnapshot, add_checked, encoded_color_len, ensure_minimum_output,
    fixed32_field_len, length_field_len, overflow, read_varint, resource, rgb_space_value,
    varint_field_len, varint_len,
};

#[derive(Debug)]
pub(super) struct Accounting {
    pub(super) options: ThemePresetEncodeOptions,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) output_prefix: usize,
    pub(super) max_depth: u32,
}

impl Accounting {
    pub(super) const fn new(options: ThemePresetEncodeOptions) -> Self {
        Self {
            options,
            fields: 0,
            work_bytes: 0,
            output_prefix: 0,
            max_depth: 0,
        }
    }

    fn field(&mut self, encoded_bytes: usize, depth: u32) -> Result<(), ThemePresetError> {
        self.fields = self.fields.checked_add(1).ok_or_else(|| {
            resource(
                ThemePresetLimit::Fields,
                usize::MAX,
                self.options.max_fields,
            )
        })?;
        if self.fields > self.options.max_fields {
            return Err(resource(
                ThemePresetLimit::Fields,
                self.fields,
                self.options.max_fields,
            ));
        }
        self.charge_work(encoded_bytes)?;
        self.check_depth(depth)
    }

    fn check_depth(&mut self, depth: u32) -> Result<(), ThemePresetError> {
        self.max_depth = self.max_depth.max(depth);
        if depth > self.options.max_depth {
            return Err(resource(
                ThemePresetLimit::Nesting,
                depth as usize,
                self.options.max_depth as usize,
            ));
        }
        Ok(())
    }

    pub(super) fn charge_work(&mut self, bytes: usize) -> Result<(), ThemePresetError> {
        self.work_bytes = self.work_bytes.checked_add(bytes).ok_or_else(|| {
            resource(
                ThemePresetLimit::WorkBytes,
                usize::MAX,
                self.options.max_work_bytes,
            )
        })?;
        if self.work_bytes > self.options.max_work_bytes {
            return Err(resource(
                ThemePresetLimit::WorkBytes,
                self.work_bytes,
                self.options.max_work_bytes,
            ));
        }
        Ok(())
    }
}

pub(super) fn validate_options(options: ThemePresetEncodeOptions) -> Result<(), ThemePresetError> {
    if options.max_output_bytes > MAX_AUTOMATIC_LIMIT
        || options.max_fields > MAX_AUTOMATIC_LIMIT
        || options.max_work_bytes > MAX_AUTOMATIC_LIMIT
    {
        return Err(ThemePresetError::InvalidFormat(
            "theme preset limits exceed the automatic ceiling",
        ));
    }
    if options.max_depth == 0 || options.max_depth > MAX_RECURSION_LIMIT {
        return Err(resource(
            ThemePresetLimit::Nesting,
            options.max_depth as usize,
            MAX_RECURSION_LIMIT as usize,
        ));
    }
    Ok(())
}

pub(super) fn measure_references(
    references: &[ThemeReferenceSnapshot],
    field_number: u32,
    accounting: &mut Accounting,
    depth: u32,
) -> Result<usize, ThemePresetError> {
    let minimum_field_bytes = length_field_len(field_number, varint_field_len(1, 0));
    let minimum_bytes = references
        .len()
        .checked_mul(minimum_field_bytes)
        .ok_or_else(overflow)?;
    ensure_minimum_output(minimum_bytes, accounting)?;
    let mut bytes = 0usize;
    for reference in references {
        if reference.identifier == 0 {
            return Err(ThemePresetError::InvalidFormat(
                "TSP.Reference.identifier must be non-zero",
            ));
        }
        let payload = measure_reference(*reference, accounting, depth)?;
        let field = measure_length_field(field_number, payload, accounting, depth - 1)?;
        add_checked(&mut bytes, field)?;
    }
    Ok(bytes)
}

fn measure_reference(
    reference: ThemeReferenceSnapshot,
    accounting: &mut Accounting,
    depth: u32,
) -> Result<usize, ThemePresetError> {
    let mut bytes = 0usize;
    let identifier = measure_varint_field(1, reference.identifier, accounting, depth)?;
    add_checked(&mut bytes, identifier)?;
    if let Some(value) = reference.deprecated_type {
        add_checked(
            &mut bytes,
            measure_varint_field(2, value as i64 as u64, accounting, depth)?,
        )?;
    }
    if let Some(value) = reference.deprecated_is_external {
        add_checked(
            &mut bytes,
            measure_varint_field(3, u64::from(value), accounting, depth)?,
        )?;
    }
    Ok(bytes)
}

pub(super) fn measure_fill(
    fill: FillWrite<'_>,
    accounting: &mut Accounting,
    depth: u32,
) -> Result<usize, ThemePresetError> {
    match fill {
        FillWrite::Empty => {
            accounting.check_depth(depth)?;
            Ok(0)
        },
        FillWrite::Solid(color) => {
            let payload = measure_color(color, accounting, depth + 1)?;
            measure_length_field(FILL_COLOR_FIELD, payload, accounting, depth)
        },
        FillWrite::Gradient(gradient) => {
            let payload = measure_gradient(gradient, accounting, depth + 1)?;
            measure_length_field(FILL_GRADIENT_FIELD, payload, accounting, depth)
        },
        FillWrite::Image(image) => {
            let payload = measure_image(image, accounting, depth + 1)?;
            measure_length_field(FILL_IMAGE_FIELD, payload, accounting, depth)
        },
    }
}

fn measure_color(
    color: ColorWrite,
    accounting: &mut Accounting,
    depth: u32,
) -> Result<usize, ThemePresetError> {
    validate_color(color)?;
    let mut bytes = 0usize;
    add_checked(
        &mut bytes,
        measure_varint_field(COLOR_MODEL_FIELD, RGB_MODEL, accounting, depth)?,
    )?;
    for (field, value) in [
        (COLOR_RED_FIELD, color.red),
        (COLOR_GREEN_FIELD, color.green),
        (COLOR_BLUE_FIELD, color.blue),
        (COLOR_ALPHA_FIELD, color.alpha),
    ] {
        add_checked(
            &mut bytes,
            measure_fixed32_field(field, value, accounting, depth)?,
        )?;
    }
    add_checked(
        &mut bytes,
        measure_varint_field(
            COLOR_SPACE_FIELD,
            rgb_space_value(color.rgb_space),
            accounting,
            depth,
        )?,
    )?;
    Ok(bytes)
}

fn measure_gradient(
    gradient: GradientWrite<'_>,
    accounting: &mut Accounting,
    depth: u32,
) -> Result<usize, ThemePresetError> {
    validate_gradient_scalars(gradient)?;
    let minimum_color_bytes =
        encoded_color_len(ColorWrite::new(0.0, 0.0, 0.0, 0.0, RgbSpace::Srgb));
    let minimum_stop_bytes = length_field_len(
        GRADIENT_STOP_FIELD,
        length_field_len(STOP_COLOR_FIELD, minimum_color_bytes)
            + fixed32_field_len(STOP_FRACTION_FIELD)
            + fixed32_field_len(STOP_INFLECTION_FIELD),
    );
    let minimum_stops_bytes = gradient
        .stops
        .len()
        .checked_mul(minimum_stop_bytes)
        .ok_or_else(overflow)?;
    let minimum_gradient_bytes = varint_field_len(GRADIENT_TYPE_FIELD, 0)
        .checked_add(minimum_stops_bytes)
        .and_then(|bytes| bytes.checked_add(fixed32_field_len(GRADIENT_OPACITY_FIELD)))
        .and_then(|bytes| bytes.checked_add(varint_field_len(GRADIENT_ADVANCED_FIELD, 0)))
        .and_then(|bytes| {
            bytes.checked_add(length_field_len(
                GRADIENT_ANGLE_FIELD,
                fixed32_field_len(ANGLE_RADIANS_FIELD),
            ))
        })
        .ok_or_else(overflow)?;
    ensure_minimum_output(minimum_gradient_bytes, accounting)?;
    let mut bytes = 0usize;
    add_checked(
        &mut bytes,
        measure_varint_field(
            GRADIENT_TYPE_FIELD,
            match gradient.kind {
                GradientKind::Linear => 0,
                GradientKind::Radial => 1,
            },
            accounting,
            depth,
        )?,
    )?;
    let mut previous_fraction = 0.0;
    let mut simple_inflections = true;
    for (index, stop) in gradient.stops.iter().copied().enumerate() {
        // Admit scalar validation before inspecting this caller-owned record.
        accounting.check_depth(depth + 2)?;
        if accounting.fields >= accounting.options.max_fields {
            return Err(resource(
                ThemePresetLimit::Fields,
                accounting.fields.saturating_add(1),
                accounting.options.max_fields,
            ));
        }
        accounting.charge_work(size_of::<GradientStopWrite>())?;
        validate_gradient_stop(stop, index, &mut previous_fraction, &mut simple_inflections)?;
        let mut stop_bytes = 0usize;
        let color = measure_color(stop.color, accounting, depth + 2)?;
        add_checked(
            &mut stop_bytes,
            measure_length_field(STOP_COLOR_FIELD, color, accounting, depth + 1)?,
        )?;
        add_checked(
            &mut stop_bytes,
            measure_fixed32_field(STOP_FRACTION_FIELD, stop.fraction, accounting, depth + 1)?,
        )?;
        add_checked(
            &mut stop_bytes,
            measure_fixed32_field(
                STOP_INFLECTION_FIELD,
                stop.inflection,
                accounting,
                depth + 1,
            )?,
        )?;
        add_checked(
            &mut bytes,
            measure_length_field(GRADIENT_STOP_FIELD, stop_bytes, accounting, depth)?,
        )?;
    }
    add_checked(
        &mut bytes,
        measure_fixed32_field(GRADIENT_OPACITY_FIELD, gradient.opacity, accounting, depth)?,
    )?;
    add_checked(
        &mut bytes,
        measure_varint_field(
            GRADIENT_ADVANCED_FIELD,
            u64::from(gradient.advanced),
            accounting,
            depth,
        )?,
    )?;
    let angle = measure_fixed32_field(
        ANGLE_RADIANS_FIELD,
        gradient.angle_radians,
        accounting,
        depth + 1,
    )?;
    add_checked(
        &mut bytes,
        measure_length_field(GRADIENT_ANGLE_FIELD, angle, accounting, depth)?,
    )?;
    if !gradient.advanced
        && (gradient.kind != GradientKind::Linear
            || gradient.stops.len() != 2
            || !simple_inflections)
    {
        return Err(ThemePresetError::InvalidFormat(
            "invalid simple gradient shape",
        ));
    }
    Ok(bytes)
}

fn measure_image(
    image: ImageFillWrite,
    accounting: &mut Accounting,
    depth: u32,
) -> Result<usize, ThemePresetError> {
    let mut bytes = 0usize;
    add_checked(
        &mut bytes,
        measure_varint_field(
            IMAGE_TECHNIQUE_FIELD,
            image.technique.value(),
            accounting,
            depth,
        )?,
    )?;
    if let Some(color) = image.tint {
        let payload = measure_color(color, accounting, depth + 1)?;
        add_checked(
            &mut bytes,
            measure_length_field(IMAGE_TINT_FIELD, payload, accounting, depth)?,
        )?;
    }
    if let Some(size) = image.fill_size {
        validate_size(size)?;
        let mut payload = 0usize;
        add_checked(
            &mut payload,
            measure_fixed32_field(SIZE_WIDTH_FIELD, size.width, accounting, depth + 1)?,
        )?;
        add_checked(
            &mut payload,
            measure_fixed32_field(SIZE_HEIGHT_FIELD, size.height, accounting, depth + 1)?,
        )?;
        add_checked(
            &mut bytes,
            measure_length_field(IMAGE_SIZE_FIELD, payload, accounting, depth)?,
        )?;
    }
    if let Some(value) = image.interprets_untagged_image_data_as_generic {
        add_checked(
            &mut bytes,
            measure_varint_field(IMAGE_UNTAGGED_FIELD, u64::from(value), accounting, depth)?,
        )?;
    }
    if let Some(color) = image.reference_color {
        let payload = measure_color(color, accounting, depth + 1)?;
        add_checked(
            &mut bytes,
            measure_length_field(IMAGE_REFERENCE_COLOR_FIELD, payload, accounting, depth)?,
        )?;
    }
    Ok(bytes)
}

pub(super) fn measure_shadow(
    shadow: ShadowWrite,
    accounting: &mut Accounting,
    depth: u32,
) -> Result<usize, ThemePresetError> {
    if shadow.empty {
        accounting.check_depth(depth)?;
        return Ok(0);
    }
    validate_shadow(shadow)?;
    let mut bytes = 0usize;
    let color = measure_color(shadow.color, accounting, depth + 1)?;
    add_checked(
        &mut bytes,
        measure_length_field(SHADOW_COLOR_FIELD, color, accounting, depth)?,
    )?;
    for (field, value) in [
        (SHADOW_ANGLE_FIELD, shadow.angle),
        (SHADOW_OFFSET_FIELD, shadow.offset),
        (SHADOW_OPACITY_FIELD, shadow.opacity),
    ] {
        add_checked(
            &mut bytes,
            measure_fixed32_field(field, value, accounting, depth)?,
        )?;
    }
    add_checked(
        &mut bytes,
        measure_varint_field(
            SHADOW_RADIUS_FIELD,
            shadow.radius as i64 as u64,
            accounting,
            depth,
        )?,
    )?;
    add_checked(
        &mut bytes,
        measure_varint_field(
            SHADOW_ENABLED_FIELD,
            u64::from(shadow.is_enabled),
            accounting,
            depth,
        )?,
    )?;
    let nested = match shadow.kind {
        ShadowKind::Drop if shadow.drop_shadow_record => {
            accounting.check_depth(depth + 1)?;
            Some((SHADOW_DROP_FIELD, 0usize))
        },
        ShadowKind::Drop => None,
        ShadowKind::Contact { height, offset } => {
            let mut payload = 0usize;
            add_checked(
                &mut payload,
                measure_fixed32_field(CONTACT_HEIGHT_FIELD, height, accounting, depth + 1)?,
            )?;
            if let Some(offset) = offset {
                add_checked(
                    &mut payload,
                    measure_fixed32_field(CONTACT_OFFSET_FIELD, offset, accounting, depth + 1)?,
                )?;
            }
            Some((SHADOW_CONTACT_FIELD, payload))
        },
        ShadowKind::Curved { curve } => Some((
            SHADOW_CURVED_FIELD,
            measure_fixed32_field(CURVED_CURVE_FIELD, curve, accounting, depth + 1)?,
        )),
    };
    add_checked(
        &mut bytes,
        measure_varint_field(
            SHADOW_TYPE_FIELD,
            match shadow.kind {
                ShadowKind::Drop => 0,
                ShadowKind::Contact { .. } => 1,
                ShadowKind::Curved { .. } => 2,
            },
            accounting,
            depth,
        )?,
    )?;
    if let Some(nested) = nested {
        add_checked(
            &mut bytes,
            measure_length_field(nested.0, nested.1, accounting, depth)?,
        )?;
    }
    Ok(bytes)
}

pub(super) fn measure_length_field(
    number: u32,
    payload: usize,
    accounting: &mut Accounting,
    depth: u32,
) -> Result<usize, ThemePresetError> {
    let bytes = varint_len((u64::from(number) << 3) | 2)
        .checked_add(varint_len(payload as u64))
        .and_then(|value| value.checked_add(payload))
        .ok_or_else(|| {
            resource(
                ThemePresetLimit::OutputBytes,
                usize::MAX,
                accounting.options.max_output_bytes,
            )
        })?;
    accounting.field(bytes, depth)?;
    Ok(bytes)
}

fn measure_varint_field(
    number: u32,
    value: u64,
    accounting: &mut Accounting,
    depth: u32,
) -> Result<usize, ThemePresetError> {
    let bytes = varint_len(u64::from(number) << 3)
        .checked_add(varint_len(value))
        .ok_or_else(|| {
            resource(
                ThemePresetLimit::OutputBytes,
                usize::MAX,
                accounting.options.max_output_bytes,
            )
        })?;
    accounting.field(bytes, depth)?;
    Ok(bytes)
}

fn measure_fixed32_field(
    number: u32,
    value: f32,
    accounting: &mut Accounting,
    depth: u32,
) -> Result<usize, ThemePresetError> {
    let _ = value;
    let bytes = varint_len((u64::from(number) << 3) | 5)
        .checked_add(4)
        .ok_or_else(|| {
            resource(
                ThemePresetLimit::OutputBytes,
                usize::MAX,
                accounting.options.max_output_bytes,
            )
        })?;
    accounting.field(bytes, depth)?;
    Ok(bytes)
}

pub(super) fn measure_unknown_field(
    source: &[u8],
    family: ThemePresetFamily,
    accounting: &mut Accounting,
    options: ThemePresetEncodeOptions,
) -> Result<(), ThemePresetError> {
    if source.is_empty() {
        return Err(ThemePresetError::InvalidFormat(
            "empty unknown preset field",
        ));
    }
    let (tag, _) = read_varint(source, 0)?;
    let number = u32::try_from(tag >> 3)
        .map_err(|_| ThemePresetError::InvalidFormat("unknown preset field overflows u32"))?;
    if known_field(family, number) {
        return Err(ThemePresetError::InvalidFormat(
            "unknown preset field uses a known field number",
        ));
    }
    let consumed = scan_unknown(source, 1, None, accounting, options)?;
    if consumed != source.len() {
        return Err(ThemePresetError::InvalidFormat(
            "unknown preset entry must contain exactly one field",
        ));
    }
    Ok(())
}

fn known_field(family: ThemePresetFamily, number: u32) -> bool {
    match family {
        ThemePresetFamily::Drawing => {
            number == 1 || number == 2 || number == 3 || (4..=9).contains(&number)
        },
        ThemePresetFamily::Text => (1..=8).contains(&number),
        ThemePresetFamily::Chart => number == 1,
        ThemePresetFamily::Table | ThemePresetFamily::Application => matches!(number, 1 | 2),
    }
}

fn scan_unknown(
    source: &[u8],
    depth: u32,
    expected_group: Option<u32>,
    accounting: &mut Accounting,
    options: ThemePresetEncodeOptions,
) -> Result<usize, ThemePresetError> {
    if depth > options.max_depth {
        return Err(resource(
            ThemePresetLimit::Nesting,
            depth as usize,
            options.max_depth as usize,
        ));
    }
    let mut cursor = 0usize;
    while cursor < source.len() {
        let start = cursor;
        let (tag, after_tag) = read_varint(source, cursor)?;
        cursor = after_tag;
        let number = u32::try_from(tag >> 3)
            .map_err(|_| ThemePresetError::InvalidFormat("unknown field number overflows u32"))?;
        let wire = u8::try_from(tag & 7)
            .map_err(|_| ThemePresetError::InvalidFormat("unknown wire type overflows u8"))?;
        if number == 0 || number > 0x1fff_ffff {
            return Err(ThemePresetError::InvalidFormat(
                "unknown field number is out of range",
            ));
        }
        if wire == 4 {
            if expected_group == Some(number) {
                let span = cursor - start;
                accounting.field(span, depth)?;
                return Ok(cursor);
            }
            return Err(ThemePresetError::InvalidFormat(
                "unexpected unknown end-group",
            ));
        }
        match wire {
            0 => cursor = read_varint(source, cursor)?.1,
            1 => cursor = cursor.checked_add(8).ok_or(overflow())?,
            2 => {
                let (length, after_length) = read_varint(source, cursor)?;
                cursor = after_length
                    .checked_add(usize::try_from(length).map_err(|_| overflow())?)
                    .ok_or(overflow())?;
            },
            3 => {
                let consumed = scan_unknown(
                    &source[cursor..],
                    depth + 1,
                    Some(number),
                    accounting,
                    options,
                )?;
                cursor = cursor.checked_add(consumed).ok_or(overflow())?;
            },
            5 => cursor = cursor.checked_add(4).ok_or(overflow())?,
            _ => return Err(ThemePresetError::InvalidFormat("invalid unknown wire type")),
        }
        if cursor > source.len() {
            return Err(ThemePresetError::InvalidFormat(
                "truncated unknown preset field",
            ));
        }
        accounting.field(cursor - start, depth)?;
    }
    if expected_group.is_some() {
        Err(ThemePresetError::InvalidFormat(
            "unterminated unknown group",
        ))
    } else {
        Ok(cursor)
    }
}

fn validate_color(color: ColorWrite) -> Result<(), ThemePresetError> {
    for value in [color.red, color.green, color.blue, color.alpha] {
        if !value.is_finite() || !(0.0..=1.0).contains(&value) {
            return Err(ThemePresetError::InvalidFormat(
                "theme preset color component is outside [0,1]",
            ));
        }
    }
    Ok(())
}

fn validate_gradient_scalars(gradient: GradientWrite<'_>) -> Result<(), ThemePresetError> {
    if !gradient.opacity.is_finite()
        || !(0.0..=1.0).contains(&gradient.opacity)
        || !gradient.angle_radians.is_finite()
        || !(0.0..core::f32::consts::TAU).contains(&gradient.angle_radians)
        || gradient.stops.len() < 2
    {
        return Err(ThemePresetError::InvalidFormat("invalid gradient scalar"));
    }
    Ok(())
}

fn validate_gradient_stop(
    stop: GradientStopWrite,
    index: usize,
    previous_fraction: &mut f32,
    simple_inflections: &mut bool,
) -> Result<(), ThemePresetError> {
    validate_color(stop.color)?;
    if !stop.fraction.is_finite()
        || !(0.0..=1.0).contains(&stop.fraction)
        || !stop.inflection.is_finite()
        || !(0.0..=1.0).contains(&stop.inflection)
        || (index != 0 && stop.fraction < *previous_fraction)
    {
        return Err(ThemePresetError::InvalidFormat(
            "invalid gradient stop scalar",
        ));
    }
    *previous_fraction = stop.fraction;
    *simple_inflections &= stop.inflection.to_bits() == 0.5f32.to_bits();
    Ok(())
}

fn validate_size(size: SizeWrite) -> Result<(), ThemePresetError> {
    if size.width.is_finite() && size.height.is_finite() {
        Ok(())
    } else {
        Err(ThemePresetError::InvalidFormat(
            "image fill size is not finite",
        ))
    }
}

fn validate_shadow(shadow: ShadowWrite) -> Result<(), ThemePresetError> {
    validate_color(shadow.color)?;
    for value in [shadow.angle, shadow.offset, shadow.opacity] {
        if !value.is_finite() {
            return Err(ThemePresetError::InvalidFormat(
                "shadow scalar is not finite",
            ));
        }
    }
    if !(0.0..=1.0).contains(&shadow.opacity) {
        return Err(ThemePresetError::InvalidFormat(
            "shadow opacity is outside [0,1]",
        ));
    }
    match shadow.kind {
        ShadowKind::Drop => {},
        ShadowKind::Contact { height, offset } => {
            if !height.is_finite() || offset.is_some_and(|offset| !offset.is_finite()) {
                return Err(ThemePresetError::InvalidFormat(
                    "contact shadow scalar is not finite",
                ));
            }
        },
        ShadowKind::Curved { curve } => {
            if !curve.is_finite() {
                return Err(ThemePresetError::InvalidFormat(
                    "curved shadow scalar is not finite",
                ));
            }
        },
    }
    Ok(())
}
