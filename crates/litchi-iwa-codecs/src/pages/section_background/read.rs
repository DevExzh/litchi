use super::{
    BackgroundSnapshot, Budget, COLOR_ALPHA_FIELD, COLOR_BLACK_FIELD, COLOR_BLUE_FIELD,
    COLOR_CYAN_FIELD, COLOR_GREEN_FIELD, COLOR_MAGENTA_FIELD, COLOR_MODEL_FIELD, COLOR_RED_FIELD,
    COLOR_SPACE_FIELD, COLOR_WHITE_FIELD, COLOR_YELLOW_FIELD, DecodeOptions, DecodeReport, Error,
    ErrorKind, FILL_COLOR_FIELD, FILL_GRADIENT_FIELD, FILL_IMAGE_FIELD, Field, P3_SPACE, RGB_MODEL,
    RgbSpace, SECTION_BACKGROUND_FIELD, SRGB_SPACE, next_field,
};
use litchi_iwa_protos::buffa_pages_section_background_generated::LitchiIwaPagesBackgroundProjection as projection;

/// Strictly decode and independently cross-check a complete SectionArchive.
pub fn decode_section_background_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(BackgroundSnapshot, DecodeReport), Error> {
    let mut budget = Budget::new(source.len(), options)?;
    let strict = inspect_section(source, &mut budget)?;
    cross_check_buffa(source, options, strict.snapshot, &mut budget)?;
    Ok((strict.snapshot, budget.decode_report()))
}

#[derive(Clone, Copy)]
pub(super) struct SectionInspection<'a> {
    pub(super) snapshot: BackgroundSnapshot,
    pub(super) fill: Option<&'a [u8]>,
}

pub(super) fn inspect_section<'a>(
    source: &'a [u8],
    budget: &mut Budget,
) -> Result<SectionInspection<'a>, Error> {
    let mut cursor = source;
    let mut fill = None;
    while let Some(field) = next_field(&mut cursor, budget, 0)? {
        if field.number == SECTION_BACKGROUND_FIELD {
            if fill.is_some() || field.wire != 2 {
                return Err(Error::invalid());
            }
            let payload = field.bytes()?;
            budget.preauthorize_nested(payload.len(), 1)?;
            fill = Some(payload);
        }
    }
    let snapshot = match fill {
        None => BackgroundSnapshot::None,
        Some(payload) => inspect_fill(payload, budget)?,
    };
    Ok(SectionInspection { snapshot, fill })
}

fn inspect_fill(source: &[u8], budget: &mut Budget) -> Result<BackgroundSnapshot, Error> {
    let mut cursor = source;
    let mut color = None;
    let mut gradient_seen = false;
    let mut image_seen = false;
    while let Some(field) = next_field(&mut cursor, budget, 1)? {
        match field.number {
            FILL_COLOR_FIELD => {
                if color.is_some() || field.wire != 2 {
                    return Err(Error::invalid());
                }
                let payload = field.bytes()?;
                budget.preauthorize_nested(payload.len(), 2)?;
                color = Some(payload);
            },
            FILL_GRADIENT_FIELD => {
                if gradient_seen || field.wire != 2 {
                    return Err(Error::invalid());
                }
                let payload = field.bytes()?;
                budget.preauthorize_nested(payload.len(), 2)?;
                validate_gradient(payload, budget, 2)?;
                gradient_seen = true;
            },
            FILL_IMAGE_FIELD => {
                if image_seen || field.wire != 2 {
                    return Err(Error::invalid());
                }
                let payload = field.bytes()?;
                budget.preauthorize_nested(payload.len(), 2)?;
                validate_image_fill(payload, budget, 2)?;
                image_seen = true;
            },
            _ => {},
        }
    }
    let color_snapshot = match color {
        Some(color) => Some(inspect_color(color, budget, 2)?),
        None => None,
    };
    if gradient_seen || image_seen || color_snapshot.is_none() {
        return Ok(BackgroundSnapshot::Unsupported);
    }
    Ok(color_snapshot.expect("presence checked"))
}

fn inspect_color(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<BackgroundSnapshot, Error> {
    let mut cursor = source;
    let mut model = None;
    let mut red = None;
    let mut green = None;
    let mut blue = None;
    let mut alpha = None;
    let mut rgb_space = None;
    let mut non_rgb_component = false;
    let mut non_rgb_seen = [false; 5];
    let mut non_rgb_values = [None; 5];
    while let Some(field) = next_field(&mut cursor, budget, depth)? {
        match field.number {
            COLOR_MODEL_FIELD => set_once(&mut model, field.canonical_varint()?)?,
            COLOR_RED_FIELD => set_once(&mut red, field.float()?)?,
            COLOR_GREEN_FIELD => set_once(&mut green, field.float()?)?,
            COLOR_BLUE_FIELD => set_once(&mut blue, field.float()?)?,
            COLOR_ALPHA_FIELD => set_once(&mut alpha, field.float()?)?,
            COLOR_SPACE_FIELD => set_once(&mut rgb_space, field.canonical_varint()?)?,
            COLOR_CYAN_FIELD | COLOR_MAGENTA_FIELD | COLOR_YELLOW_FIELD | COLOR_BLACK_FIELD
            | COLOR_WHITE_FIELD => {
                unique(&mut non_rgb_seen, field.number - COLOR_CYAN_FIELD + 1)?;
                non_rgb_values[(field.number - COLOR_CYAN_FIELD) as usize] = Some(field.float()?);
                non_rgb_component = true;
            },
            _ => {},
        }
    }
    let model = model.ok_or_else(Error::invalid)?;
    let alpha = alpha.unwrap_or(1.0);
    for value in [red, green, blue, Some(alpha)]
        .into_iter()
        .flatten()
        .chain(non_rgb_values.into_iter().flatten())
    {
        if !value.is_finite() || !(0.0..=1.0).contains(&value) {
            return Err(Error::invalid());
        }
    }
    if model != RGB_MODEL || non_rgb_component {
        return Ok(BackgroundSnapshot::Unsupported);
    }
    let red = red.ok_or_else(Error::invalid)?;
    let green = green.ok_or_else(Error::invalid)?;
    let blue = blue.ok_or_else(Error::invalid)?;
    let rgb_space = match rgb_space.unwrap_or(SRGB_SPACE) {
        SRGB_SPACE => RgbSpace::Srgb,
        P3_SPACE => RgbSpace::DisplayP3,
        _ => return Ok(BackgroundSnapshot::Unsupported),
    };
    Ok(BackgroundSnapshot::Solid {
        red,
        green,
        blue,
        alpha,
        rgb_space,
    })
}

pub(super) fn cross_check_buffa(
    source: &[u8],
    options: DecodeOptions,
    strict: BackgroundSnapshot,
    budget: &mut Budget,
) -> Result<(), Error> {
    budget.charge_work(source.len())?;
    let view: projection::PagesSectionBackgroundArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    let fill = view.background_fill.get()?;
    match (strict, fill) {
        (BackgroundSnapshot::None, None) => Ok(()),
        (BackgroundSnapshot::None, Some(_)) | (_, None) => Err(Error {
            kind: ErrorKind::ProjectionMismatch,
        }),
        (BackgroundSnapshot::Unsupported, Some(_)) => Ok(()),
        (
            BackgroundSnapshot::Solid {
                red,
                green,
                blue,
                alpha,
                rgb_space,
            },
            Some(fill),
        ) => {
            let color = fill.color.get()?.ok_or(Error {
                kind: ErrorKind::ProjectionMismatch,
            })?;
            let projected_space = match color.rgb_space.unwrap_or(1) {
                1 => RgbSpace::Srgb,
                2 => RgbSpace::DisplayP3,
                _ => {
                    return Err(Error {
                        kind: ErrorKind::ProjectionMismatch,
                    });
                },
            };
            if color.model != 1
                || color.red.map(f32::to_bits) != Some(red.to_bits())
                || color.green.map(f32::to_bits) != Some(green.to_bits())
                || color.blue.map(f32::to_bits) != Some(blue.to_bits())
                || color.alpha.unwrap_or(1.0).to_bits() != alpha.to_bits()
                || projected_space != rgb_space
                || fill.gradient.is_some()
                || fill.image.is_some()
            {
                return Err(Error {
                    kind: ErrorKind::ProjectionMismatch,
                });
            }
            Ok(())
        },
    }
}

fn validate_gradient(source: &[u8], budget: &mut Budget, depth: u32) -> Result<(), Error> {
    let mut cursor = source;
    let mut seen = [false; 6];
    while let Some(field) = next_field(&mut cursor, budget, depth)? {
        match field.number {
            1 => {
                if unique_varint(&mut seen, 1, field)? > 1 {
                    return Err(Error::invalid());
                }
            },
            3 => unique_wire(&mut seen, 3, field, 5)?,
            4 => {
                if unique_varint(&mut seen, 4, field)? > 1 {
                    return Err(Error::invalid());
                }
            },
            2 => {
                if field.wire != 2 {
                    return Err(Error::invalid());
                }
                let nested = field.bytes()?;
                budget.preauthorize_nested(nested.len(), depth + 1)?;
                validate_gradient_stop(nested, budget, depth + 1)?;
            },
            5 | 6 => {
                unique(&mut seen, field.number)?;
                if field.wire != 2 {
                    return Err(Error::invalid());
                }
                let nested = field.bytes()?;
                budget.preauthorize_nested(nested.len(), depth + 1)?;
                if field.number == 5 {
                    validate_angle_gradient(nested, budget, depth + 1)?;
                } else {
                    validate_transform_gradient(nested, budget, depth + 1)?;
                }
            },
            _ => {},
        }
    }
    Ok(())
}

fn validate_gradient_stop(source: &[u8], budget: &mut Budget, depth: u32) -> Result<(), Error> {
    let mut cursor = source;
    let mut seen = [false; 3];
    while let Some(field) = next_field(&mut cursor, budget, depth)? {
        match field.number {
            1 => {
                unique(&mut seen, 1)?;
                if field.wire != 2 {
                    return Err(Error::invalid());
                }
                let nested = field.bytes()?;
                budget.preauthorize_nested(nested.len(), depth + 1)?;
                let _ = inspect_color(nested, budget, depth + 1)?;
            },
            2 | 3 => unique_wire(&mut seen, field.number, field, 5)?,
            _ => {},
        }
    }
    Ok(())
}

fn validate_image_fill(source: &[u8], budget: &mut Budget, depth: u32) -> Result<(), Error> {
    let mut cursor = source;
    let mut seen = [false; 9];
    while let Some(field) = next_field(&mut cursor, budget, depth)? {
        match field.number {
            2 => {
                if unique_varint(&mut seen, 2, field)? > 4 {
                    return Err(Error::invalid());
                }
            },
            8 => {
                if unique_varint(&mut seen, 8, field)? > 1 {
                    return Err(Error::invalid());
                }
            },
            1 | 3 | 4 | 5 | 6 | 7 | 9 => {
                unique(&mut seen, field.number)?;
                if field.wire != 2 {
                    return Err(Error::invalid());
                }
                let nested = field.bytes()?;
                budget.preauthorize_nested(nested.len(), depth + 1)?;
                match field.number {
                    1 | 5 => validate_reference(nested, budget, depth + 1)?,
                    3 | 9 => {
                        let _ = inspect_color(nested, budget, depth + 1)?;
                    },
                    4 => validate_point_or_size(nested, budget, depth + 1)?,
                    6 | 7 => validate_data_reference(nested, budget, depth + 1)?,
                    _ => unreachable!("selected ImageFill fields are exhaustive"),
                }
            },
            _ => {},
        }
    }
    Ok(())
}

fn validate_angle_gradient(source: &[u8], budget: &mut Budget, depth: u32) -> Result<(), Error> {
    let mut cursor = source;
    let mut seen = false;
    while let Some(field) = next_field(&mut cursor, budget, depth)? {
        if field.number == 2 {
            if core::mem::replace(&mut seen, true) {
                return Err(Error::invalid());
            }
            let _ = field.float()?;
        }
    }
    Ok(())
}

fn validate_transform_gradient(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(), Error> {
    let mut cursor = source;
    let mut seen = [false; 3];
    while let Some(field) = next_field(&mut cursor, budget, depth)? {
        if matches!(field.number, 1..=3) {
            unique(&mut seen, field.number)?;
            if field.wire != 2 {
                return Err(Error::invalid());
            }
            let nested = field.bytes()?;
            budget.preauthorize_nested(nested.len(), depth + 1)?;
            validate_point_or_size(nested, budget, depth + 1)?;
        }
    }
    Ok(())
}

fn validate_point_or_size(source: &[u8], budget: &mut Budget, depth: u32) -> Result<(), Error> {
    let mut cursor = source;
    let mut seen = [false; 2];
    while let Some(field) = next_field(&mut cursor, budget, depth)? {
        if matches!(field.number, 1 | 2) {
            unique(&mut seen, field.number)?;
            let _ = field.float()?;
        }
    }
    if seen != [true, true] {
        return Err(Error::invalid());
    }
    Ok(())
}

fn validate_reference(source: &[u8], budget: &mut Budget, depth: u32) -> Result<(), Error> {
    let mut cursor = source;
    let mut seen = [false; 3];
    let mut identifier = None;
    while let Some(field) = next_field(&mut cursor, budget, depth)? {
        match field.number {
            1 => identifier = Some(unique_varint(&mut seen, 1, field)?),
            2 => {
                let _ = unique_varint(&mut seen, 2, field)?;
            },
            3 => {
                if unique_varint(&mut seen, 3, field)? > 1 {
                    return Err(Error::invalid());
                }
            },
            _ => {},
        }
    }
    if identifier.is_none() || identifier == Some(0) {
        return Err(Error::invalid());
    }
    Ok(())
}

fn validate_data_reference(source: &[u8], budget: &mut Budget, depth: u32) -> Result<(), Error> {
    let mut cursor = source;
    let mut identifier = None;
    while let Some(field) = next_field(&mut cursor, budget, depth)? {
        if field.number == 1 {
            set_once(&mut identifier, field.canonical_varint()?)?;
        }
    }
    if identifier.is_none() || identifier == Some(0) {
        return Err(Error::invalid());
    }
    Ok(())
}

fn unique(seen: &mut [bool], number: u32) -> Result<(), Error> {
    let slot = seen
        .get_mut(number.saturating_sub(1) as usize)
        .ok_or_else(Error::invalid)?;
    if core::mem::replace(slot, true) {
        return Err(Error::invalid());
    }
    Ok(())
}

fn unique_wire(seen: &mut [bool], number: u32, field: Field<'_>, wire: u8) -> Result<(), Error> {
    unique(seen, number)?;
    if field.wire != wire {
        return Err(Error::invalid());
    }
    if wire == 0 {
        let _ = field.canonical_varint()?;
    }
    Ok(())
}

fn unique_varint(seen: &mut [bool], number: u32, field: Field<'_>) -> Result<u64, Error> {
    unique(seen, number)?;
    field.canonical_varint()
}

fn set_once<T>(slot: &mut Option<T>, value: T) -> Result<(), Error> {
    if slot.replace(value).is_some() {
        return Err(Error::invalid());
    }
    Ok(())
}
