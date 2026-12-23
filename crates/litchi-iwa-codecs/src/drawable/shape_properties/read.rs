use super::{
    ACCESSIBILITY_DESCRIPTION_FIELD, ANGLE_FIELD, ASPECT_RATIO_LOCKED_FIELD, Budget, DecodeError,
    DecodeOptions, DrawablePropertiesSnapshot, DrawableSnapshot, FLAGS_FIELD, GEOMETRY_FIELD,
    GeometryScan, GeometrySnapshot, HYPERLINK_FIELD, LOCKED_FIELD, NestedFixed, POINT_X_FIELD,
    POINT_Y_FIELD, POSITION_FIELD, ParsedField, Point, SIZE_FIELD, SIZE_HEIGHT_FIELD,
    SIZE_WIDTH_FIELD, Scan, Size, canonical_bool, canonical_u32, fixed32, optional_known,
    parse_message, payload, require_wire, str, stream_message, unique_known, validate_input,
};
use litchi_iwa_protos::buffa_keynote_media_creation_generated::LitchiIwaProjection as geometry_projection;
use litchi_iwa_protos::buffa_keynote_media_properties_generated::LitchiIwaKeynoteMoviePropertiesProjection as properties_projection;

pub(super) fn scan_drawable<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<Scan<'source>, DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new();
    let fields = parse_message(source, options, &mut budget, 1)?;
    let geometry_field = optional_known(&fields, GEOMETRY_FIELD, "DrawableArchive.geometry")?;
    let geometry = if let Some(field) = geometry_field {
        require_wire(field, 2, "DrawableArchive.geometry")?;
        let payload = payload(source, field)?;
        Some(parse_geometry(payload, options, &mut budget, 2)?)
    } else {
        None
    };

    let hyperlink_field =
        optional_known(&fields, HYPERLINK_FIELD, "DrawableArchive.hyperlink_url")?;
    let hyperlink_url = hyperlink_field
        .map(|field| {
            require_wire(field, 2, "DrawableArchive.hyperlink_url")?;
            let bytes = payload(source, field)?;
            str::from_utf8(bytes).map_err(|_| DecodeError::invalid_utf8("hyperlink_url"))
        })
        .transpose()?;
    let locked_field = optional_known(&fields, LOCKED_FIELD, "DrawableArchive.locked")?;
    let locked = locked_field
        .map(|field| {
            require_wire(field, 0, "DrawableArchive.locked")?;
            canonical_bool(field)
        })
        .transpose()?;
    let aspect_field = optional_known(
        &fields,
        ASPECT_RATIO_LOCKED_FIELD,
        "DrawableArchive.aspect_ratio_locked",
    )?;
    let aspect_ratio_locked = aspect_field
        .map(|field| {
            require_wire(field, 0, "DrawableArchive.aspect_ratio_locked")?;
            canonical_bool(field)
        })
        .transpose()?;
    let accessibility_field = optional_known(
        &fields,
        ACCESSIBILITY_DESCRIPTION_FIELD,
        "DrawableArchive.accessibility_description",
    )?;
    let accessibility_description = accessibility_field
        .map(|field| {
            require_wire(field, 2, "DrawableArchive.accessibility_description")?;
            let bytes = payload(source, field)?;
            str::from_utf8(bytes)
                .map_err(|_| DecodeError::invalid_utf8("accessibility_description"))
        })
        .transpose()?;

    force_buffa(
        source,
        options,
        &fields,
        geometry.as_ref(),
        hyperlink_url,
        locked,
        aspect_ratio_locked,
        accessibility_description,
        &mut budget,
    )?;
    let properties = DrawablePropertiesSnapshot {
        hyperlink_url,
        locked,
        aspect_ratio_locked,
        accessibility_description,
    };
    let snapshot = DrawableSnapshot {
        geometry: geometry.as_ref().map(|value| value.snapshot),
        properties,
    };
    Ok(Scan {
        fields,
        geometry_field,
        geometry,
        snapshot,
        accounting: budget.accounting(),
    })
}

/// Record the single occurrence of a known field.
fn once(
    slot: &mut Option<ParsedField>,
    field: ParsedField,
    name: &'static str,
) -> Result<(), DecodeError> {
    if slot.replace(field).is_some() {
        return Err(DecodeError::plain(name));
    }
    Ok(())
}

/// Allocation-free strict decode of a drawable.
///
/// Applies the same framing, canonical-encoding, duplicate, finiteness and
/// UTF-8 rules as the rewrite scan, in one pass over the source and its
/// selected nested messages, without retaining field tables or running the
/// generated cross-check view the rewrite path uses.
pub(super) fn stream_drawable<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<DrawableSnapshot<'source>, DecodeError> {
    let mut geometry_field = None;
    let mut hyperlink_field = None;
    let mut locked_field = None;
    let mut aspect_field = None;
    let mut accessibility_field = None;
    stream_message(source, options, budget, 1, |field| match field.number {
        GEOMETRY_FIELD => once(&mut geometry_field, field, "DrawableArchive.geometry"),
        HYPERLINK_FIELD => once(&mut hyperlink_field, field, "DrawableArchive.hyperlink_url"),
        LOCKED_FIELD => once(&mut locked_field, field, "DrawableArchive.locked"),
        ASPECT_RATIO_LOCKED_FIELD => once(
            &mut aspect_field,
            field,
            "DrawableArchive.aspect_ratio_locked",
        ),
        ACCESSIBILITY_DESCRIPTION_FIELD => once(
            &mut accessibility_field,
            field,
            "DrawableArchive.accessibility_description",
        ),
        _ => Ok(()),
    })?;
    let geometry = geometry_field
        .map(|field| {
            require_wire(field, 2, "DrawableArchive.geometry")?;
            stream_geometry(payload(source, field)?, options, budget, 2)
        })
        .transpose()?;
    let flag = |field: Option<ParsedField>, name: &'static str| {
        field
            .map(|field| {
                require_wire(field, 0, name)?;
                canonical_bool(field)
            })
            .transpose()
    };
    let hyperlink_url = hyperlink_field
        .map(|field| {
            require_wire(field, 2, "DrawableArchive.hyperlink_url")?;
            str::from_utf8(payload(source, field)?)
                .map_err(|_| DecodeError::invalid_utf8("hyperlink_url"))
        })
        .transpose()?;
    let locked = flag(locked_field, "DrawableArchive.locked")?;
    let aspect_ratio_locked = flag(aspect_field, "DrawableArchive.aspect_ratio_locked")?;
    let accessibility_description = accessibility_field
        .map(|field| {
            require_wire(field, 2, "DrawableArchive.accessibility_description")?;
            str::from_utf8(payload(source, field)?)
                .map_err(|_| DecodeError::invalid_utf8("accessibility_description"))
        })
        .transpose()?;
    Ok(DrawableSnapshot {
        geometry,
        properties: DrawablePropertiesSnapshot {
            hyperlink_url,
            locked,
            aspect_ratio_locked,
            accessibility_description,
        },
    })
}

fn stream_geometry(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<GeometrySnapshot, DecodeError> {
    let mut position_field = None;
    let mut size_field = None;
    let mut flags_field = None;
    let mut angle_field = None;
    stream_message(source, options, budget, depth, |field| match field.number {
        POSITION_FIELD => once(&mut position_field, field, "Geometry.position"),
        SIZE_FIELD => once(&mut size_field, field, "Geometry.size"),
        FLAGS_FIELD => once(&mut flags_field, field, "Geometry.flags"),
        ANGLE_FIELD => once(&mut angle_field, field, "Geometry.angle"),
        _ => Ok(()),
    })?;
    let mut pair = |field: Option<ParsedField>, name: &'static str, point: bool| {
        field
            .map(|field| {
                require_wire(field, 2, name)?;
                stream_fixed_pair(payload(source, field)?, options, budget, depth + 1, point)
            })
            .transpose()
    };
    let position = pair(position_field, "Geometry.position", true)?;
    let size = pair(size_field, "Geometry.size", false)?;
    let flags = flags_field
        .map(|field| {
            require_wire(field, 0, "Geometry.flags")?;
            canonical_u32(field, "Geometry.flags")
        })
        .transpose()?;
    let angle = angle_field
        .map(|field| {
            require_wire(field, 5, "Geometry.angle")?;
            let value = fixed32(source, field, "Geometry.angle")?;
            if !value.is_finite() {
                return Err(DecodeError::plain("Geometry.angle must be finite"));
            }
            Ok(value)
        })
        .transpose()?;
    Ok(GeometrySnapshot {
        position: position.map(|(x, y)| Point::new(x, y)),
        size: size.map(|(width, height)| Size::new(width, height)),
        flags,
        angle,
    })
}

fn stream_fixed_pair(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
    point: bool,
) -> Result<(f32, f32), DecodeError> {
    let (first_name, second_name, name) = if point {
        ("Point.x", "Point.y", "Point")
    } else {
        ("Size.width", "Size.height", "Size")
    };
    let mut first = None;
    let mut second = None;
    stream_message(source, options, budget, depth, |field| match field.number {
        // POINT_X_FIELD == SIZE_WIDTH_FIELD, POINT_Y_FIELD == SIZE_HEIGHT_FIELD
        POINT_X_FIELD => once(&mut first, field, first_name),
        POINT_Y_FIELD => once(&mut second, field, second_name),
        _ => Ok(()),
    })?;
    let first = first.ok_or_else(|| DecodeError::plain(first_name))?;
    let second = second.ok_or_else(|| DecodeError::plain(second_name))?;
    require_wire(first, 5, name)?;
    require_wire(second, 5, name)?;
    let first = fixed32(source, first, name)?;
    let second = fixed32(source, second, name)?;
    if !first.is_finite() || !second.is_finite() {
        return Err(DecodeError::plain(if point {
            "Point coordinates must be finite"
        } else {
            "Size dimensions must be finite"
        }));
    }
    if !point && (first < 0.0 || second < 0.0) {
        return Err(DecodeError::plain("Size dimensions must be non-negative"));
    }
    Ok((first, second))
}

fn parse_geometry(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<GeometryScan, DecodeError> {
    let fields = parse_message(source, options, budget, depth)?;
    let position_field = optional_known(&fields, POSITION_FIELD, "Geometry.position")?;
    let size_field = optional_known(&fields, SIZE_FIELD, "Geometry.size")?;
    let flags_field = optional_known(&fields, FLAGS_FIELD, "Geometry.flags")?;
    let angle_field = optional_known(&fields, ANGLE_FIELD, "Geometry.angle")?;

    let position = position_field
        .map(|field| {
            require_wire(field, 2, "Geometry.position")?;
            parse_fixed_pair(
                payload(source, field)?,
                options,
                budget,
                depth + 1,
                "Point",
                true,
            )
        })
        .transpose()?;
    let size = size_field
        .map(|field| {
            require_wire(field, 2, "Geometry.size")?;
            parse_fixed_pair(
                payload(source, field)?,
                options,
                budget,
                depth + 1,
                "Size",
                false,
            )
        })
        .transpose()?;
    let flags = flags_field
        .map(|field| {
            require_wire(field, 0, "Geometry.flags")?;
            canonical_u32(field, "Geometry.flags")
        })
        .transpose()?;
    let angle = angle_field
        .map(|field| {
            require_wire(field, 5, "Geometry.angle")?;
            let value = fixed32(source, field, "Geometry.angle")?;
            if !value.is_finite() {
                return Err(DecodeError::plain("Geometry.angle must be finite"));
            }
            Ok(value)
        })
        .transpose()?;
    let snapshot = GeometrySnapshot {
        position: position
            .as_ref()
            .map(|value| Point::new(value.first, value.second)),
        size: size
            .as_ref()
            .map(|value| Size::new(value.first, value.second)),
        flags,
        angle,
    };
    Ok(GeometryScan {
        fields,
        position,
        size,
        snapshot,
    })
}

fn parse_fixed_pair(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
    name: &'static str,
    point: bool,
) -> Result<NestedFixed, DecodeError> {
    let fields = parse_message(source, options, budget, depth)?;
    let first_number = if point {
        POINT_X_FIELD
    } else {
        SIZE_WIDTH_FIELD
    };
    let second_number = if point {
        POINT_Y_FIELD
    } else {
        SIZE_HEIGHT_FIELD
    };
    let first = unique_known(
        &fields,
        first_number,
        if point { "Point.x" } else { "Size.width" },
    )?;
    let second = unique_known(
        &fields,
        second_number,
        if point { "Point.y" } else { "Size.height" },
    )?;
    require_wire(first, 5, name)?;
    require_wire(second, 5, name)?;
    let first = fixed32(source, first, name)?;
    let second = fixed32(source, second, name)?;
    if !first.is_finite() || !second.is_finite() {
        return Err(DecodeError::plain(if point {
            "Point coordinates must be finite"
        } else {
            "Size dimensions must be finite"
        }));
    }
    if !point && (first < 0.0 || second < 0.0) {
        return Err(DecodeError::plain("Size dimensions must be non-negative"));
    }
    Ok(NestedFixed {
        fields,
        first,
        second,
    })
}

fn parsed_fields_bytes(fields: &[ParsedField]) -> usize {
    fields.iter().fold(0usize, |total, field| {
        total.saturating_add(field.end.saturating_sub(field.start))
    })
}

fn force_buffa(
    source: &[u8],
    options: DecodeOptions,
    fields: &[ParsedField],
    geometry: Option<&GeometryScan>,
    hyperlink_url: Option<&str>,
    locked: Option<bool>,
    aspect_ratio_locked: Option<bool>,
    accessibility_description: Option<&str>,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let top_fields = fields.len();
    budget.buffa_traversal(top_fields, source.len(), top_fields, options)?;
    let creation: geometry_projection::DrawableArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_| DecodeError::plain("Buffa drawable geometry projection rejected source"))?;
    let geometry_fields = geometry.map_or(0, |value| value.fields.len());
    let geometry_work = geometry.map_or(0, |value| parsed_fields_bytes(&value.fields));
    budget.buffa_traversal(geometry_fields, geometry_work, geometry_fields, options)?;
    let projected_geometry = creation
        .geometry
        .get()
        .map_err(|_| DecodeError::plain("Buffa drawable geometry projection rejected geometry"))?;
    match (geometry, projected_geometry) {
        (None, None) => {},
        (Some(expected), Some(projected)) => {
            let position_fields = expected
                .position
                .as_ref()
                .map_or(0, |value| value.fields.len());
            let position_work = expected
                .position
                .as_ref()
                .map_or(0, |value| parsed_fields_bytes(&value.fields));
            budget.buffa_traversal(position_fields, position_work, position_fields, options)?;
            let projected_position = projected
                .position
                .get()
                .map_err(|_| DecodeError::plain("Buffa point projection rejected source"))?
                .map(|point| Point::new(point.x, point.y));
            let size_fields = expected.size.as_ref().map_or(0, |value| value.fields.len());
            let size_work = expected
                .size
                .as_ref()
                .map_or(0, |value| parsed_fields_bytes(&value.fields));
            budget.buffa_traversal(size_fields, size_work, size_fields, options)?;
            let projected_size = projected
                .size
                .get()
                .map_err(|_| DecodeError::plain("Buffa size projection rejected source"))?
                .map(|size| Size::new(size.width, size.height));
            let candidate = GeometrySnapshot {
                position: projected_position,
                size: projected_size,
                flags: projected.flags,
                angle: projected.angle,
            };
            if candidate != expected.snapshot {
                return Err(DecodeError::plain(
                    "Buffa drawable geometry projection disagrees with strict scan",
                ));
            }
        },
        _ => {
            return Err(DecodeError::plain(
                "Buffa drawable geometry projection disagrees with strict presence",
            ));
        },
    }

    budget.buffa_traversal(top_fields, source.len(), top_fields, options)?;
    let properties: properties_projection::DrawableArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_| DecodeError::plain("Buffa drawable property projection rejected source"))?;
    if properties.hyperlink != hyperlink_url
        || properties.locked != locked
        || properties.aspect_ratio_locked != aspect_ratio_locked
        || properties.accessibility_description != accessibility_description
    {
        return Err(DecodeError::plain(
            "Buffa drawable property projection disagrees with strict scan",
        ));
    }
    Ok(())
}
