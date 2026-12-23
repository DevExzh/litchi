use super::{
    Budget, DRAWABLE_GEOMETRY_FIELD, DecodeError, DecodeOptions, DecodeReport,
    GEOMETRY_ANGLE_FIELD, GEOMETRY_FLAGS_FIELD, GEOMETRY_POSITION_FIELD, GEOMETRY_SIZE_FIELD,
    MOVIE_SUPER_FIELD, MovieGeometrySnapshot, MovieTransformSnapshot, POINT_X_FIELD, POINT_Y_FIELD,
    ParsedField, Point, SIZE_HEIGHT_FIELD, SIZE_WIDTH_FIELD, ScanAccounting, Size, parse_message,
    scan_report, validate_input, varint_len,
};
use litchi_iwa_protos::buffa_keynote_movie_geometry_generated::LitchiIwaKeynoteMovieGeometryProjection as projection;

/// Decode the strict movie geometry projection.
pub fn decode_movie_geometry(
    source: &[u8],
    options: DecodeOptions,
) -> Result<MovieGeometrySnapshot, DecodeError> {
    Ok(decode_movie_geometry_with_report(source, options)?.0)
}

/// Decode geometry and return exact strict source accounting.
pub fn decode_movie_geometry_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(MovieGeometrySnapshot, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let (snapshot, scan) = scan_document(source, options)?;
    force_buffa(source, options)?;
    Ok((snapshot, scan_report(source, scan, options)?))
}

/// Decode the strict optional movie transform projection.
pub fn decode_movie_transform(
    source: &[u8],
    options: DecodeOptions,
) -> Result<MovieTransformSnapshot, DecodeError> {
    Ok(decode_movie_transform_with_report(source, options)?.0)
}

/// Decode transform fields and return exact strict source accounting.
pub fn decode_movie_transform_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(MovieTransformSnapshot, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let (_geometry, transform, scan) = scan_document_projection(source, options)?;
    force_buffa(source, options)?;
    Ok((transform, scan_report(source, scan, options)?))
}

/// Decode only the strict movie position projection.
///
/// Unlike [`decode_movie_geometry`], this read does not require the sibling
/// size field or validate its dimensions.  The native host position reader
/// owns this narrower admission: the rooted geometry and position must be
/// present and valid, while size remains source-authoritative.
pub fn decode_movie_position(source: &[u8], options: DecodeOptions) -> Result<Point, DecodeError> {
    Ok(decode_movie_position_with_report(source, options)?.0)
}

/// Decode the strict movie position and return exact source accounting.
pub fn decode_movie_position_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(Point, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let (position, scan) = scan_document_position(source, options)?;
    force_buffa(source, options)?;
    Ok((position, scan_report(source, scan, options)?))
}

pub(super) fn force_buffa(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    let view: projection::MovieArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_| DecodeError::plain("Buffa geometry projection rejected source"))?;
    let drawable = view
        .super_
        .get()
        .map_err(|_| DecodeError::plain("Buffa geometry projection rejected super"))?
        .ok_or_else(|| DecodeError::plain("Buffa geometry projection missing super"))?;
    let _geometry = drawable
        .geometry
        .get()
        .map_err(|_| DecodeError::plain("Buffa geometry projection rejected geometry"))?
        .ok_or_else(|| DecodeError::plain("Buffa geometry projection missing geometry"))?;
    Ok(())
}

pub(super) fn scan_document(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(MovieGeometrySnapshot, ScanAccounting), DecodeError> {
    let (snapshot, _transform, scan) = scan_document_projection(source, options)?;
    Ok((snapshot, scan))
}

pub(super) fn scan_document_position(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(Point, ScanAccounting), DecodeError> {
    let (position, _transform, scan) = scan_document_position_projection(source, options)?;
    Ok((position, scan))
}

fn scan_document_position_projection(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(Point, MovieTransformSnapshot, ScanAccounting), DecodeError> {
    let mut budget = Budget::default();
    let root = parse_message(source, options, &mut budget, 1)?;
    let super_field = unique_known(&root, MOVIE_SUPER_FIELD, "MovieArchive.super")?;
    require_wire(super_field, 2)?;
    let drawable = &source[super_field.value_start..super_field.value_end];
    let drawable_fields = parse_message(drawable, options, &mut budget, 2)?;
    let geometry_field = unique_known(
        &drawable_fields,
        DRAWABLE_GEOMETRY_FIELD,
        "DrawableArchive.geometry",
    )?;
    require_wire(geometry_field, 2)?;
    let geometry = &drawable[geometry_field.value_start..geometry_field.value_end];
    let geometry_fields = parse_message(geometry, options, &mut budget, 3)?;
    let position_field = unique_known(
        &geometry_fields,
        GEOMETRY_POSITION_FIELD,
        "Geometry.position",
    )?;
    require_wire(position_field, 2)?;
    // Size is deliberately outside this transaction's semantic ownership.
    // Still reject duplicate or wrong-wire known fields so the handwritten
    // admission and the hidden Buffa view agree on the source envelope.
    if let Some(size_field) = optional_known(&geometry_fields, GEOMETRY_SIZE_FIELD)? {
        require_wire(size_field, 2)?;
    }
    let transform = parse_transform(&geometry_fields, geometry)?;
    let position = parse_point(
        &geometry[position_field.value_start..position_field.value_end],
        options,
        &mut budget,
    )?;
    Ok((
        position,
        transform,
        ScanAccounting {
            fields: budget.fields,
            work: budget.work,
            max_depth: budget.max_depth,
            allocations: budget.allocations,
            scratch_bytes: budget.scratch_bytes,
        },
    ))
}

pub(super) fn scan_document_projection(
    source: &[u8],
    options: DecodeOptions,
) -> Result<
    (
        MovieGeometrySnapshot,
        MovieTransformSnapshot,
        ScanAccounting,
    ),
    DecodeError,
> {
    let mut budget = Budget::default();
    let root = parse_message(source, options, &mut budget, 1)?;
    let super_field = unique_known(&root, MOVIE_SUPER_FIELD, "MovieArchive.super")?;
    require_wire(super_field, 2)?;
    let drawable = &source[super_field.value_start..super_field.value_end];
    let drawable_fields = parse_message(drawable, options, &mut budget, 2)?;
    let geometry_field = unique_known(
        &drawable_fields,
        DRAWABLE_GEOMETRY_FIELD,
        "DrawableArchive.geometry",
    )?;
    require_wire(geometry_field, 2)?;
    let geometry = &drawable[geometry_field.value_start..geometry_field.value_end];
    let geometry_fields = parse_message(geometry, options, &mut budget, 3)?;
    let position_field = unique_known(
        &geometry_fields,
        GEOMETRY_POSITION_FIELD,
        "Geometry.position",
    )?;
    let size_field = unique_known(&geometry_fields, GEOMETRY_SIZE_FIELD, "Geometry.size")?;
    require_wire(position_field, 2)?;
    require_wire(size_field, 2)?;
    let transform = parse_transform(&geometry_fields, geometry)?;
    let position = parse_point(
        &geometry[position_field.value_start..position_field.value_end],
        options,
        &mut budget,
    )?;
    let size = parse_size(
        &geometry[size_field.value_start..size_field.value_end],
        options,
        &mut budget,
    )?;
    Ok((
        MovieGeometrySnapshot { position, size },
        transform,
        ScanAccounting {
            fields: budget.fields,
            work: budget.work,
            max_depth: budget.max_depth,
            allocations: budget.allocations,
            scratch_bytes: budget.scratch_bytes,
        },
    ))
}

fn parse_point(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<Point, DecodeError> {
    let fields = parse_message(source, options, budget, 4)?;
    let x = unique_known(&fields, POINT_X_FIELD, "Point.x")?;
    let y = unique_known(&fields, POINT_Y_FIELD, "Point.y")?;
    require_wire(x, 5)?;
    require_wire(y, 5)?;
    let x = fixed32(source, x)?;
    let y = fixed32(source, y)?;
    if !x.is_finite() || !y.is_finite() {
        return Err(DecodeError::plain("Point coordinates must be finite"));
    }
    Ok(Point::new(x, y))
}

fn parse_size(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<Size, DecodeError> {
    let fields = parse_message(source, options, budget, 4)?;
    let width = unique_known(&fields, SIZE_WIDTH_FIELD, "Size.width")?;
    let height = unique_known(&fields, SIZE_HEIGHT_FIELD, "Size.height")?;
    require_wire(width, 5)?;
    require_wire(height, 5)?;
    let width = fixed32(source, width)?;
    let height = fixed32(source, height)?;
    if !width.is_finite() || !height.is_finite() || width <= 0.0 || height <= 0.0 {
        return Err(DecodeError::plain("Size must be finite and positive"));
    }
    Ok(Size::new(width, height))
}

pub(super) fn parse_transform(
    fields: &[ParsedField],
    source: &[u8],
) -> Result<MovieTransformSnapshot, DecodeError> {
    let flags_field = optional_known(fields, GEOMETRY_FLAGS_FIELD)?;
    let flags = if let Some(field) = flags_field {
        require_wire(field, 0)?;
        let value = field
            .value
            .ok_or_else(|| DecodeError::plain("invalid geometry flags"))?;
        if varint_len(value) != field.value_end.saturating_sub(field.value_start)
            || value > u64::from(u32::MAX)
        {
            return Err(DecodeError::plain("noncanonical geometry flags"));
        }
        Some(value as u32)
    } else {
        None
    };
    let angle_field = optional_known(fields, GEOMETRY_ANGLE_FIELD)?;
    let angle_degrees = if let Some(field) = angle_field {
        require_wire(field, 5)?;
        let value = fixed32(source, field)?;
        if !value.is_finite() {
            return Err(DecodeError::plain("geometry angle must be finite"));
        }
        Some(value)
    } else {
        None
    };
    Ok(MovieTransformSnapshot {
        flags,
        angle_degrees,
    })
}

pub(super) fn optional_known(
    fields: &[ParsedField],
    number: u32,
) -> Result<Option<&ParsedField>, DecodeError> {
    let mut found = None;
    for field in fields.iter().filter(|field| field.number == number) {
        if found.is_some() {
            return Err(DecodeError::plain("duplicate known geometry field"));
        }
        found = Some(field);
    }
    Ok(found)
}

pub(super) fn unique_known<'a>(
    fields: &'a [ParsedField],
    number: u32,
    name: &'static str,
) -> Result<&'a ParsedField, DecodeError> {
    let mut found = None;
    for field in fields.iter().filter(|field| field.number == number) {
        if found.is_some() {
            return Err(DecodeError::plain("duplicate known geometry field"));
        }
        found = Some(field);
    }
    found.ok_or_else(|| DecodeError::plain(name))
}

pub(super) fn require_wire(field: &ParsedField, wire: u8) -> Result<(), DecodeError> {
    if field.wire != wire {
        return Err(DecodeError::plain(
            "wrong wire type for known geometry field",
        ));
    }
    Ok(())
}

fn fixed32(source: &[u8], field: &ParsedField) -> Result<f32, DecodeError> {
    let bytes: [u8; 4] = source[field.value_start..field.value_end]
        .try_into()
        .map_err(|_| DecodeError::plain("invalid fixed32 geometry value"))?;
    Ok(f32::from_le_bytes(bytes))
}
