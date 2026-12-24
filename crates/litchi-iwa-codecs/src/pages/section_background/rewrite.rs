use super::{
    BackgroundSnapshot, BackgroundWrite, Budget, COLOR_ALPHA_FIELD, COLOR_BLUE_FIELD,
    COLOR_GREEN_FIELD, COLOR_MODEL_FIELD, COLOR_RED_FIELD, COLOR_SPACE_FIELD, DecodeOptions, Error,
    ErrorKind, FILL_COLOR_FIELD, LimitKind, P3_SPACE, RGB_MODEL, RewriteReport, RgbSpace,
    SECTION_BACKGROUND_FIELD, SRGB_SPACE, SectionInspection, cross_check_buffa, encoded_varint_len,
    inspect_section, next_field,
};

/// Rewrite only field 30, then strictly decode and cross-check the candidate.
pub fn rewrite_section_background_with_report(
    source: &[u8],
    write: BackgroundWrite,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), Error> {
    validate_write(write)?;
    let mut budget = Budget::new(source.len(), options)?;
    let strict = inspect_section(source, &mut budget)?;
    cross_check_buffa(source, options, strict.snapshot, &mut budget)?;
    if strict.snapshot == BackgroundSnapshot::Unsupported {
        return Err(Error::invalid());
    }
    let desired = write.snapshot();
    let changed = strict.snapshot != desired;
    if changed {
        let exact = measure_final_output(source, strict, write, &mut budget)?;
        enforce_output(exact, options)?;
    }
    let candidate = if !changed {
        allocate_copy(source, options, &mut budget)?
    } else {
        let replacement = match write {
            BackgroundWrite::Clear => None,
            BackgroundWrite::Solid {
                red,
                green,
                blue,
                alpha,
                rgb_space,
            } => {
                let fill = match strict.fill {
                    Some(fill) if matches!(strict.snapshot, BackgroundSnapshot::Solid { .. }) => {
                        rewrite_existing_solid(
                            fill,
                            red,
                            green,
                            blue,
                            alpha,
                            rgb_space,
                            options,
                            &mut budget,
                        )?
                    },
                    _ => encode_solid_fill(red, green, blue, alpha, rgb_space, &mut budget)?,
                };
                Some(fill)
            },
        };
        rewrite_selected(
            source,
            SECTION_BACKGROUND_FIELD,
            replacement.as_deref(),
            options,
            &mut budget,
        )?
    };
    let output_bytes = candidate.len();
    let readback = inspect_section(&candidate, &mut budget)?;
    // The source and candidate have independent ceilings. A rewrite is allowed
    // to grow up to `max_output_bytes`, so the Buffa readback must admit the
    // candidate even when the source was subject to a tighter input bound.
    let readback_options = DecodeOptions {
        max_input_bytes: options.max_input_bytes.max(candidate.len()),
        ..options
    };
    cross_check_buffa(&candidate, readback_options, readback.snapshot, &mut budget)?;
    let actual = readback.snapshot;
    if actual != desired {
        return Err(Error {
            kind: ErrorKind::ProjectionMismatch,
        });
    }
    Ok((candidate, budget.rewrite_report(output_bytes, changed)))
}

impl BackgroundWrite {
    pub(super) const fn snapshot(self) -> BackgroundSnapshot {
        match self {
            Self::Clear => BackgroundSnapshot::None,
            Self::Solid {
                red,
                green,
                blue,
                alpha,
                rgb_space,
            } => BackgroundSnapshot::Solid {
                red,
                green,
                blue,
                alpha,
                rgb_space,
            },
        }
    }
}

fn validate_write(write: BackgroundWrite) -> Result<(), Error> {
    if let BackgroundWrite::Solid {
        red,
        green,
        blue,
        alpha,
        ..
    } = write
    {
        for value in [red, green, blue, alpha] {
            if !value.is_finite() || !(0.0..=1.0).contains(&value) {
                return Err(Error::invalid());
            }
        }
    }
    Ok(())
}

fn rewrite_existing_solid(
    fill: &[u8],
    red: f32,
    green: f32,
    blue: f32,
    alpha: f32,
    rgb_space: RgbSpace,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<Vec<u8>, Error> {
    let color = selected_payload(fill, FILL_COLOR_FIELD, budget, 1)?.ok_or_else(Error::invalid)?;
    let rewritten_color =
        rewrite_color(color, red, green, blue, alpha, rgb_space, options, budget)?;
    rewrite_selected(
        fill,
        FILL_COLOR_FIELD,
        Some(&rewritten_color),
        options,
        budget,
    )
}

fn rewrite_color(
    source: &[u8],
    red: f32,
    green: f32,
    blue: f32,
    alpha: f32,
    rgb_space: RgbSpace,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<Vec<u8>, Error> {
    let exact = measure_rewritten_color(source, alpha, rgb_space, budget)?;
    let mut cursor = source;
    let mut output = Vec::new();
    output
        .try_reserve_exact(exact)
        .map_err(|_| Error::limited(LimitKind::Allocation { requested: exact }))?;
    budget.allocations += 1;
    let mut seen_alpha = false;
    let mut seen_space = false;
    while let Some(field) = next_field(&mut cursor, budget, 2)? {
        let replacement = match field.number {
            COLOR_RED_FIELD => Some(red.to_bits()),
            COLOR_GREEN_FIELD => Some(green.to_bits()),
            COLOR_BLUE_FIELD => Some(blue.to_bits()),
            COLOR_ALPHA_FIELD => {
                seen_alpha = true;
                Some(alpha.to_bits())
            },
            COLOR_SPACE_FIELD => {
                seen_space = true;
                append_varint_field(&mut output, COLOR_SPACE_FIELD, space_value(rgb_space));
                None
            },
            _ => {
                output.extend_from_slice(field.raw);
                None
            },
        };
        if let Some(bits) = replacement {
            append_fixed32_field(&mut output, field.number, bits);
        }
    }
    if !seen_alpha && alpha.to_bits() != 1.0f32.to_bits() {
        append_fixed32_field(&mut output, COLOR_ALPHA_FIELD, alpha.to_bits());
    }
    if !seen_space && rgb_space != RgbSpace::Srgb {
        append_varint_field(&mut output, COLOR_SPACE_FIELD, space_value(rgb_space));
    }
    enforce_output(output.len(), options)?;
    Ok(output)
}

pub(super) fn encode_solid_fill(
    red: f32,
    green: f32,
    blue: f32,
    alpha: f32,
    rgb_space: RgbSpace,
    budget: &mut Budget,
) -> Result<Vec<u8>, Error> {
    const COLOR_SIZE: usize = 24;
    let required = encode_bytes_field_len(FILL_COLOR_FIELD, COLOR_SIZE);
    enforce_output(required, budget.options)?;
    let mut color = Vec::new();
    color.try_reserve_exact(COLOR_SIZE).map_err(|_| {
        Error::limited(LimitKind::Allocation {
            requested: COLOR_SIZE,
        })
    })?;
    budget.allocations += 1;
    append_varint_field(&mut color, COLOR_MODEL_FIELD, RGB_MODEL);
    append_fixed32_field(&mut color, COLOR_RED_FIELD, red.to_bits());
    append_fixed32_field(&mut color, COLOR_GREEN_FIELD, green.to_bits());
    append_fixed32_field(&mut color, COLOR_BLUE_FIELD, blue.to_bits());
    append_fixed32_field(&mut color, COLOR_ALPHA_FIELD, alpha.to_bits());
    append_varint_field(&mut color, COLOR_SPACE_FIELD, space_value(rgb_space));
    let size = encode_bytes_field_len(FILL_COLOR_FIELD, color.len());
    let mut fill = Vec::new();
    fill.try_reserve_exact(size)
        .map_err(|_| Error::limited(LimitKind::Allocation { requested: size }))?;
    budget.allocations += 1;
    append_bytes_field(&mut fill, FILL_COLOR_FIELD, &color);
    Ok(fill)
}

fn measure_final_output(
    source: &[u8],
    strict: SectionInspection<'_>,
    write: BackgroundWrite,
    budget: &mut Budget,
) -> Result<usize, Error> {
    let old = strict.fill.map_or(0, |fill| {
        encode_bytes_field_len(SECTION_BACKGROUND_FIELD, fill.len())
    });
    let new = match write {
        BackgroundWrite::Clear => 0,
        BackgroundWrite::Solid {
            alpha, rgb_space, ..
        } => {
            let fill_len = match strict.fill {
                Some(fill) if matches!(strict.snapshot, BackgroundSnapshot::Solid { .. }) => {
                    let color = selected_payload(fill, FILL_COLOR_FIELD, budget, 1)?
                        .ok_or_else(Error::invalid)?;
                    let color_len = measure_rewritten_color(color, alpha, rgb_space, budget)?;
                    fill.len()
                        .checked_sub(encode_bytes_field_len(FILL_COLOR_FIELD, color.len()))
                        .and_then(|retained| {
                            retained
                                .checked_add(encode_bytes_field_len(FILL_COLOR_FIELD, color_len))
                        })
                        .ok_or_else(Error::invalid)?
                },
                _ => encode_bytes_field_len(FILL_COLOR_FIELD, 24),
            };
            encode_bytes_field_len(SECTION_BACKGROUND_FIELD, fill_len)
        },
    };
    source
        .len()
        .checked_sub(old)
        .and_then(|retained| retained.checked_add(new))
        .ok_or_else(Error::invalid)
}

fn measure_rewritten_color(
    source: &[u8],
    alpha: f32,
    rgb_space: RgbSpace,
    budget: &mut Budget,
) -> Result<usize, Error> {
    let mut cursor = source;
    let mut exact = 0usize;
    let mut alpha_seen = false;
    let mut space_seen = false;
    while let Some(field) = next_field(&mut cursor, budget, 2)? {
        let length = match field.number {
            COLOR_RED_FIELD | COLOR_GREEN_FIELD | COLOR_BLUE_FIELD => {
                encode_fixed32_field_len(field.number)
            },
            COLOR_ALPHA_FIELD => {
                alpha_seen = true;
                encode_fixed32_field_len(field.number)
            },
            COLOR_SPACE_FIELD => {
                space_seen = true;
                encode_varint_field_len(field.number, space_value(rgb_space))
            },
            _ => field.raw.len(),
        };
        exact = exact.checked_add(length).ok_or_else(Error::invalid)?;
    }
    if !alpha_seen && alpha.to_bits() != 1.0f32.to_bits() {
        exact = exact
            .checked_add(encode_fixed32_field_len(COLOR_ALPHA_FIELD))
            .ok_or_else(Error::invalid)?;
    }
    if !space_seen && rgb_space != RgbSpace::Srgb {
        exact = exact
            .checked_add(encode_varint_field_len(
                COLOR_SPACE_FIELD,
                space_value(rgb_space),
            ))
            .ok_or_else(Error::invalid)?;
    }
    Ok(exact)
}

fn encode_fixed32_field_len(number: u32) -> usize {
    encoded_varint_len((u64::from(number) << 3) | 5) + 4
}

fn encode_varint_field_len(number: u32, value: u64) -> usize {
    encoded_varint_len(u64::from(number) << 3) + encoded_varint_len(value)
}

fn space_value(space: RgbSpace) -> u64 {
    match space {
        RgbSpace::Srgb => SRGB_SPACE,
        RgbSpace::DisplayP3 => P3_SPACE,
    }
}

fn selected_payload<'a>(
    source: &'a [u8],
    number: u32,
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<&'a [u8]>, Error> {
    let mut cursor = source;
    let mut selected = None;
    while let Some(field) = next_field(&mut cursor, budget, depth)? {
        if field.number == number {
            if selected.is_some() {
                return Err(Error::invalid());
            }
            selected = Some(field.bytes()?);
        }
    }
    Ok(selected)
}

fn rewrite_selected(
    source: &[u8],
    selected: u32,
    replacement: Option<&[u8]>,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<Vec<u8>, Error> {
    let replacement_len =
        replacement.map_or(0, |payload| encode_bytes_field_len(selected, payload.len()));
    let mut measure = source;
    let mut selected_bytes = 0usize;
    let mut selected_count = 0usize;
    while let Some(field) = next_field(&mut measure, budget, 0)? {
        if field.number == selected {
            selected_count = selected_count.checked_add(1).ok_or_else(Error::invalid)?;
            selected_bytes = selected_bytes
                .checked_add(field.raw.len())
                .ok_or_else(Error::invalid)?;
        }
    }
    if selected_count > 1 {
        return Err(Error::invalid());
    }
    let retained = source
        .len()
        .checked_sub(selected_bytes)
        .ok_or_else(Error::invalid)?;
    let exact = retained.checked_add(replacement_len).ok_or_else(|| {
        Error::limited(LimitKind::OutputBytes {
            observed: usize::MAX,
            maximum: options.max_output_bytes,
        })
    })?;
    enforce_output(exact, options)?;
    let mut output = Vec::new();
    output
        .try_reserve_exact(exact)
        .map_err(|_| Error::limited(LimitKind::Allocation { requested: exact }))?;
    budget.allocations += 1;
    let mut cursor = source;
    let mut inserted = false;
    while let Some(field) = next_field(&mut cursor, budget, 0)? {
        if field.number == selected {
            if !inserted {
                if let Some(payload) = replacement {
                    append_bytes_field(&mut output, selected, payload);
                }
                inserted = true;
            }
        } else {
            output.extend_from_slice(field.raw);
        }
    }
    if !inserted {
        if let Some(payload) = replacement {
            append_bytes_field(&mut output, selected, payload);
        }
    }
    enforce_output(output.len(), options)?;
    Ok(output)
}

fn allocate_copy(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<Vec<u8>, Error> {
    enforce_output(source.len(), options)?;
    let mut output = Vec::new();
    output.try_reserve_exact(source.len()).map_err(|_| {
        Error::limited(LimitKind::Allocation {
            requested: source.len(),
        })
    })?;
    budget.allocations += 1;
    output.extend_from_slice(source);
    Ok(output)
}

fn enforce_output(observed: usize, options: DecodeOptions) -> Result<(), Error> {
    if observed > options.max_output_bytes {
        return Err(Error::limited(LimitKind::OutputBytes {
            observed,
            maximum: options.max_output_bytes,
        }));
    }
    Ok(())
}

pub(super) fn append_varint_field(output: &mut Vec<u8>, number: u32, value: u64) {
    push_varint(output, u64::from(number) << 3);
    push_varint(output, value);
}

pub(super) fn append_fixed32_field(output: &mut Vec<u8>, number: u32, bits: u32) {
    push_varint(output, (u64::from(number) << 3) | 5);
    output.extend_from_slice(&bits.to_le_bytes());
}

pub(super) fn append_bytes_field(output: &mut Vec<u8>, number: u32, payload: &[u8]) {
    push_varint(output, (u64::from(number) << 3) | 2);
    push_varint(output, payload.len() as u64);
    output.extend_from_slice(payload);
}

fn encode_bytes_field_len(number: u32, payload_len: usize) -> usize {
    encoded_varint_len((u64::from(number) << 3) | 2)
        + encoded_varint_len(payload_len as u64)
        + payload_len
}

fn push_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}
