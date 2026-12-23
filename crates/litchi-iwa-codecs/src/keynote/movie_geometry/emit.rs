use super::{
    Budget, DRAWABLE_GEOMETRY_FIELD, DecodeError, DecodeOptions, GEOMETRY_ANGLE_FIELD,
    GEOMETRY_FLAGS_FIELD, GEOMETRY_POSITION_FIELD, GEOMETRY_SIZE_FIELD, MOVIE_SUPER_FIELD,
    MovieGeometryWrite, MoviePositionWrite, MovieTransformWrite, POINT_X_FIELD, POINT_Y_FIELD,
    ParsedField, Point, SIZE_HEIGHT_FIELD, SIZE_WIDTH_FIELD, Size, TransformField, field_span,
    length_field_len, optional_known, parse_message, parse_transform, replace_length,
    replace_optional_fields_len, require_wire, unique_known, varint_len,
};

pub(super) fn emit_rewrite(
    source: &[u8],
    write: MovieGeometryWrite,
    expected: usize,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let mut budget = Budget::default();
    let root = parse_message(source, options, &mut budget, 1)?;
    let super_field = unique_known(&root, MOVIE_SUPER_FIELD, "MovieArchive.super")?;
    let drawable = &source[super_field.value_start..super_field.value_end];
    let drawable_fields = parse_message(drawable, options, &mut budget, 2)?;
    let geometry_field = unique_known(
        &drawable_fields,
        DRAWABLE_GEOMETRY_FIELD,
        "DrawableArchive.geometry",
    )?;
    let geometry = &drawable[geometry_field.value_start..geometry_field.value_end];
    let geometry_fields = parse_message(geometry, options, &mut budget, 3)?;
    let position_field = unique_known(
        &geometry_fields,
        GEOMETRY_POSITION_FIELD,
        "Geometry.position",
    )?;
    let size_field = unique_known(&geometry_fields, GEOMETRY_SIZE_FIELD, "Geometry.size")?;
    let point = &geometry[position_field.value_start..position_field.value_end];
    let size = &geometry[size_field.value_start..size_field.value_end];
    let rewritten_point = rewrite_fixed_message(point, write.position, true, options)?;
    let rewritten_size = rewrite_fixed_message(size, write.size, false, options)?;
    let mut new_geometry = Vec::new();
    new_geometry
        .try_reserve_exact(geometry.len())
        .map_err(|_| DecodeError::plain("geometry staging allocation failed"))?;
    for field in geometry_fields.iter().copied() {
        match field.number {
            GEOMETRY_POSITION_FIELD => {
                append_length_replacement(&mut new_geometry, geometry, field, &rewritten_point)
            },
            GEOMETRY_SIZE_FIELD => {
                append_length_replacement(&mut new_geometry, geometry, field, &rewritten_size)
            },
            _ => new_geometry.extend_from_slice(&geometry[field.start..field.end]),
        }
    }
    let mut new_drawable = Vec::new();
    new_drawable
        .try_reserve_exact(drawable.len())
        .map_err(|_| DecodeError::plain("drawable staging allocation failed"))?;
    for field in drawable_fields.iter().copied() {
        if field.number == DRAWABLE_GEOMETRY_FIELD {
            append_length_replacement(&mut new_drawable, drawable, field, &new_geometry);
        } else {
            new_drawable.extend_from_slice(&drawable[field.start..field.end]);
        }
    }
    let mut output = Vec::new();
    output
        .try_reserve_exact(expected)
        .map_err(|_| DecodeError::plain("geometry output allocation failed"))?;
    for field in root.iter().copied() {
        if field.number == MOVIE_SUPER_FIELD {
            append_length_replacement(&mut output, source, field, &new_drawable);
        } else {
            output.extend_from_slice(&source[field.start..field.end]);
        }
    }
    if output.len() != expected {
        return Err(DecodeError::plain(
            "geometry rewrite output sizing disagreed",
        ));
    }
    Ok(output)
}

pub(super) fn emit_position_rewrite(
    source: &[u8],
    write: MoviePositionWrite,
    expected: usize,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let mut budget = Budget::default();
    let root = parse_message(source, options, &mut budget, 1)?;
    let super_field = unique_known(&root, MOVIE_SUPER_FIELD, "MovieArchive.super")?;
    let drawable = &source[super_field.value_start..super_field.value_end];
    let drawable_fields = parse_message(drawable, options, &mut budget, 2)?;
    let geometry_field = unique_known(
        &drawable_fields,
        DRAWABLE_GEOMETRY_FIELD,
        "DrawableArchive.geometry",
    )?;
    let geometry = &drawable[geometry_field.value_start..geometry_field.value_end];
    let geometry_fields = parse_message(geometry, options, &mut budget, 3)?;
    let position_field = unique_known(
        &geometry_fields,
        GEOMETRY_POSITION_FIELD,
        "Geometry.position",
    )?;
    require_wire(position_field, 2)?;
    if let Some(size_field) = optional_known(&geometry_fields, GEOMETRY_SIZE_FIELD)? {
        require_wire(size_field, 2)?;
    }
    let _ = parse_transform(&geometry_fields, geometry)?;
    let point = &geometry[position_field.value_start..position_field.value_end];
    let rewritten_point = rewrite_fixed_message(point, write.position, true, options)?;
    let geometry_len = replace_length(
        geometry.len(),
        field_span(position_field),
        length_field_len(GEOMETRY_POSITION_FIELD, rewritten_point.len()),
    )?;
    let mut new_geometry = Vec::new();
    new_geometry
        .try_reserve_exact(geometry_len)
        .map_err(|_| DecodeError::plain("movie position geometry allocation failed"))?;
    for field in geometry_fields.iter().copied() {
        if field.number == GEOMETRY_POSITION_FIELD {
            append_length_replacement(&mut new_geometry, geometry, field, &rewritten_point);
        } else {
            new_geometry.extend_from_slice(&geometry[field.start..field.end]);
        }
    }
    if new_geometry.len() != geometry_len {
        return Err(DecodeError::plain(
            "movie position geometry sizing disagreed",
        ));
    }
    let drawable_len = replace_length(
        drawable.len(),
        field_span(geometry_field),
        length_field_len(DRAWABLE_GEOMETRY_FIELD, new_geometry.len()),
    )?;
    let mut new_drawable = Vec::new();
    new_drawable
        .try_reserve_exact(drawable_len)
        .map_err(|_| DecodeError::plain("movie position drawable allocation failed"))?;
    for field in drawable_fields.iter().copied() {
        if field.number == DRAWABLE_GEOMETRY_FIELD {
            append_length_replacement(&mut new_drawable, drawable, field, &new_geometry);
        } else {
            new_drawable.extend_from_slice(&drawable[field.start..field.end]);
        }
    }
    if new_drawable.len() != drawable_len {
        return Err(DecodeError::plain(
            "movie position drawable sizing disagreed",
        ));
    }
    let mut output = Vec::new();
    output
        .try_reserve_exact(expected)
        .map_err(|_| DecodeError::plain("movie position output allocation failed"))?;
    for field in root.iter().copied() {
        if field.number == MOVIE_SUPER_FIELD {
            append_length_replacement(&mut output, source, field, &new_drawable);
        } else {
            output.extend_from_slice(&source[field.start..field.end]);
        }
    }
    if output.len() != expected {
        return Err(DecodeError::plain("movie position output sizing disagreed"));
    }
    Ok(output)
}

pub(super) fn emit_transform_rewrite(
    source: &[u8],
    write: MovieTransformWrite,
    expected: usize,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let mut budget = Budget::default();
    let root = parse_message(source, options, &mut budget, 1)?;
    let super_field = unique_known(&root, MOVIE_SUPER_FIELD, "MovieArchive.super")?;
    let drawable = &source[super_field.value_start..super_field.value_end];
    let drawable_fields = parse_message(drawable, options, &mut budget, 2)?;
    let geometry_field = unique_known(
        &drawable_fields,
        DRAWABLE_GEOMETRY_FIELD,
        "DrawableArchive.geometry",
    )?;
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
    let _ = parse_transform(&geometry_fields, geometry)?;
    let flags_field = optional_known(&geometry_fields, GEOMETRY_FLAGS_FIELD)?;
    let angle_field = optional_known(&geometry_fields, GEOMETRY_ANGLE_FIELD)?;
    let geometry_len = replace_optional_fields_len(
        geometry.len(),
        flags_field,
        write.flags,
        angle_field,
        write.angle_degrees,
    )?;
    let mut new_geometry = Vec::new();
    new_geometry
        .try_reserve_exact(geometry_len)
        .map_err(|_| DecodeError::plain("movie transform geometry allocation failed"))?;
    let mut saw_flags = false;
    let mut saw_angle = false;
    for field in geometry_fields.iter().copied() {
        match field.number {
            GEOMETRY_FLAGS_FIELD => {
                saw_flags = true;
                append_flags_replacement(&mut new_geometry, geometry, field, write.flags);
            },
            GEOMETRY_ANGLE_FIELD => {
                saw_angle = true;
                append_angle_replacement(&mut new_geometry, geometry, field, write.angle_degrees);
            },
            _ => new_geometry.extend_from_slice(&geometry[field.start..field.end]),
        }
    }
    if !saw_flags {
        append_missing_transform(&mut new_geometry, GEOMETRY_FLAGS_FIELD, write.flags);
    }
    if !saw_angle {
        append_missing_transform(&mut new_geometry, GEOMETRY_ANGLE_FIELD, write.angle_degrees);
    }
    if new_geometry.len() != geometry_len {
        return Err(DecodeError::plain(
            "movie transform geometry sizing disagreed",
        ));
    }
    let new_drawable_len = replace_length(
        drawable.len(),
        geometry_field.end - geometry_field.start,
        length_field_len(DRAWABLE_GEOMETRY_FIELD, new_geometry.len()),
    )?;
    let mut new_drawable = Vec::new();
    new_drawable
        .try_reserve_exact(new_drawable_len)
        .map_err(|_| DecodeError::plain("movie transform drawable allocation failed"))?;
    for field in drawable_fields.iter().copied() {
        if field.number == DRAWABLE_GEOMETRY_FIELD {
            append_length_replacement(&mut new_drawable, drawable, field, &new_geometry);
        } else {
            new_drawable.extend_from_slice(&drawable[field.start..field.end]);
        }
    }
    if new_drawable.len() != new_drawable_len {
        return Err(DecodeError::plain(
            "movie transform drawable sizing disagreed",
        ));
    }
    let mut output = Vec::new();
    output
        .try_reserve_exact(expected)
        .map_err(|_| DecodeError::plain("movie transform output allocation failed"))?;
    for field in root.iter().copied() {
        if field.number == MOVIE_SUPER_FIELD {
            append_length_replacement(&mut output, source, field, &new_drawable);
        } else {
            output.extend_from_slice(&source[field.start..field.end]);
        }
    }
    if output.len() != expected {
        return Err(DecodeError::plain(
            "movie transform rewrite output sizing disagreed",
        ));
    }
    Ok(output)
}

fn append_flags_replacement(
    output: &mut Vec<u8>,
    source: &[u8],
    field: ParsedField,
    update: TransformField<u32>,
) {
    match update {
        TransformField::Preserve => {
            output.extend_from_slice(&source[field.start..field.end]);
        },
        TransformField::Set(value) => {
            append_varint(output, u64::from(GEOMETRY_FLAGS_FIELD << 3));
            append_varint(output, u64::from(value));
        },
        TransformField::Clear => {},
    }
}

fn append_angle_replacement(
    output: &mut Vec<u8>,
    source: &[u8],
    field: ParsedField,
    update: TransformField<f32>,
) {
    match update {
        TransformField::Preserve => {
            output.extend_from_slice(&source[field.start..field.end]);
        },
        TransformField::Set(value) => {
            append_varint(output, u64::from(GEOMETRY_ANGLE_FIELD << 3 | 5));
            output.extend_from_slice(&value.to_bits().to_le_bytes());
        },
        TransformField::Clear => {},
    }
}

fn append_missing_transform<T>(output: &mut Vec<u8>, number: u32, update: TransformField<T>)
where
    T: TransformScalar,
{
    if let TransformField::Set(value) = update {
        append_varint(output, u64::from(number << 3 | T::WIRE));
        T::append(output, value);
    }
}

trait TransformScalar: Copy {
    const WIRE: u32;

    fn append(output: &mut Vec<u8>, value: Self);
}

impl TransformScalar for u32 {
    const WIRE: u32 = 0;

    fn append(output: &mut Vec<u8>, value: Self) {
        append_varint(output, u64::from(value));
    }
}

impl TransformScalar for f32 {
    const WIRE: u32 = 5;

    fn append(output: &mut Vec<u8>, value: Self) {
        output.extend_from_slice(&value.to_bits().to_le_bytes());
    }
}

fn rewrite_fixed_message<T: FixedPair + Copy>(
    source: &[u8],
    value: T,
    point: bool,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let fields = parse_message(source, options, &mut Budget::default(), 4)?;
    let first = if point {
        POINT_X_FIELD
    } else {
        SIZE_WIDTH_FIELD
    };
    let second = if point {
        POINT_Y_FIELD
    } else {
        SIZE_HEIGHT_FIELD
    };
    let mut output = Vec::new();
    output
        .try_reserve_exact(source.len())
        .map_err(|_| DecodeError::plain("fixed geometry staging allocation failed"))?;
    for field in fields {
        if field.number == first {
            append_fixed_replacement(&mut output, source, field, value.first());
        } else if field.number == second {
            append_fixed_replacement(&mut output, source, field, value.second());
        } else {
            output.extend_from_slice(&source[field.start..field.end]);
        }
    }
    Ok(output)
}

trait FixedPair {
    fn first(self) -> f32;
    fn second(self) -> f32;
}

impl FixedPair for Point {
    fn first(self) -> f32 {
        self.x
    }
    fn second(self) -> f32 {
        self.y
    }
}

impl FixedPair for Size {
    fn first(self) -> f32 {
        self.width
    }
    fn second(self) -> f32 {
        self.height
    }
}

fn append_length_replacement(
    output: &mut Vec<u8>,
    source: &[u8],
    field: ParsedField,
    payload: &[u8],
) {
    let key_end = field.start + varint_len(u64::from(field.number << 3 | u32::from(field.wire)));
    output.extend_from_slice(&source[field.start..key_end]);
    append_varint(output, payload.len() as u64);
    output.extend_from_slice(payload);
}

fn append_fixed_replacement(output: &mut Vec<u8>, source: &[u8], field: ParsedField, value: f32) {
    output.extend_from_slice(&source[field.start..field.value_start]);
    output.extend_from_slice(&value.to_bits().to_le_bytes());
}

fn append_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}
