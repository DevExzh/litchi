use super::{
    ACCESSIBILITY_DESCRIPTION_FIELD, ANGLE_FIELD, ASPECT_RATIO_LOCKED_FIELD, DecodeError,
    DecodeLimit, DecodeOptions, DrawablePropertiesWrite, FLAGS_FIELD, FieldUpdate, GEOMETRY_FIELD,
    GeometryScan, GeometryWrite, HYPERLINK_FIELD, LOCKED_FIELD, NestedFixed, POSITION_FIELD,
    ParsedField, Point, SIZE_FIELD, Scan, Size, payload,
};

pub(super) fn measure_output(
    _source: &[u8],
    scan: &Scan<'_>,
    geometry: GeometryWrite,
    properties: DrawablePropertiesWrite<'_>,
    options: DecodeOptions,
) -> Result<usize, DecodeError> {
    let mut size = 0usize;
    for field in &scan.fields {
        let contribution = if field.number == GEOMETRY_FIELD {
            if geometry.remove_envelope {
                0
            } else if let Some(geometry_scan) = scan.geometry.as_ref() {
                let body = measure_geometry(geometry_scan, geometry)?;
                length_delimited_field_len(GEOMETRY_FIELD, body)
            } else {
                field.end - field.start
            }
        } else if field.number == HYPERLINK_FIELD {
            measure_string_field(field, properties.hyperlink_url)?
        } else if field.number == LOCKED_FIELD {
            measure_bool_field(field, properties.locked)?
        } else if field.number == ASPECT_RATIO_LOCKED_FIELD {
            measure_bool_field(field, properties.aspect_ratio_locked)?
        } else if field.number == ACCESSIBILITY_DESCRIPTION_FIELD {
            measure_string_field(field, properties.accessibility_description)?
        } else {
            field.end - field.start
        };
        size = size.checked_add(contribution).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::OutputBytes {
                observed: usize::MAX,
                maximum: options.max_output_bytes,
            })
        })?;
    }
    if scan.geometry_field.is_none() && geometry_adds_field(geometry) {
        let body = measure_new_geometry(geometry)?;
        size = size
            .checked_add(length_delimited_field_len(GEOMETRY_FIELD, body))
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::OutputBytes {
                    observed: usize::MAX,
                    maximum: options.max_output_bytes,
                })
            })?;
    }
    if !has_field(&scan.fields, HYPERLINK_FIELD)
        && matches!(properties.hyperlink_url, FieldUpdate::Set(_))
    {
        size = size
            .checked_add(string_field_len(HYPERLINK_FIELD, properties.hyperlink_url))
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::OutputBytes {
                    observed: usize::MAX,
                    maximum: options.max_output_bytes,
                })
            })?;
    }
    if !has_field(&scan.fields, LOCKED_FIELD) && matches!(properties.locked, FieldUpdate::Set(_)) {
        size = size
            .checked_add(varint_field_len_bool_update(
                LOCKED_FIELD,
                properties.locked,
            ))
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::OutputBytes {
                    observed: usize::MAX,
                    maximum: options.max_output_bytes,
                })
            })?;
    }
    if !has_field(&scan.fields, ASPECT_RATIO_LOCKED_FIELD)
        && matches!(properties.aspect_ratio_locked, FieldUpdate::Set(_))
    {
        size = size
            .checked_add(varint_field_len_bool_update(
                ASPECT_RATIO_LOCKED_FIELD,
                properties.aspect_ratio_locked,
            ))
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::OutputBytes {
                    observed: usize::MAX,
                    maximum: options.max_output_bytes,
                })
            })?;
    }
    if !has_field(&scan.fields, ACCESSIBILITY_DESCRIPTION_FIELD)
        && matches!(properties.accessibility_description, FieldUpdate::Set(_))
    {
        size = size
            .checked_add(string_field_len(
                ACCESSIBILITY_DESCRIPTION_FIELD,
                properties.accessibility_description,
            ))
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::OutputBytes {
                    observed: usize::MAX,
                    maximum: options.max_output_bytes,
                })
            })?;
    }
    Ok(size)
}

fn measure_new_geometry(write: GeometryWrite) -> Result<usize, DecodeError> {
    let mut size = 0usize;
    if matches!(write.position, FieldUpdate::Set(_)) {
        size = size
            .checked_add(length_delimited_field_len(POSITION_FIELD, fixed_pair_len()))
            .ok_or_else(|| DecodeError::plain("geometry size overflow"))?;
    }
    if matches!(write.size, FieldUpdate::Set(_)) {
        size = size
            .checked_add(length_delimited_field_len(SIZE_FIELD, fixed_pair_len()))
            .ok_or_else(|| DecodeError::plain("geometry size overflow"))?;
    }
    if matches!(write.flags, FieldUpdate::Set(_)) {
        size = size
            .checked_add(varint_field_len_u32(FLAGS_FIELD, write.flags))
            .ok_or_else(|| DecodeError::plain("geometry size overflow"))?;
    }
    if matches!(write.angle, FieldUpdate::Set(_)) {
        size = size
            .checked_add(fixed32_field_len(ANGLE_FIELD))
            .ok_or_else(|| DecodeError::plain("geometry size overflow"))?;
    }
    Ok(size)
}

pub(super) fn geometry_adds_field(write: GeometryWrite) -> bool {
    matches!(write.position, FieldUpdate::Set(_))
        || matches!(write.size, FieldUpdate::Set(_))
        || matches!(write.flags, FieldUpdate::Set(_))
        || matches!(write.angle, FieldUpdate::Set(_))
}

fn measure_string_field(
    field: &ParsedField,
    update: FieldUpdate<&str>,
) -> Result<usize, DecodeError> {
    match update {
        FieldUpdate::Preserve => Ok(field.end - field.start),
        FieldUpdate::Clear => Ok(0),
        FieldUpdate::Set(value) => Ok(length_delimited_field_len(field.number, value.len())),
    }
}

fn measure_bool_field(
    field: &ParsedField,
    update: FieldUpdate<bool>,
) -> Result<usize, DecodeError> {
    match update {
        FieldUpdate::Preserve => Ok(field.end - field.start),
        FieldUpdate::Clear => Ok(0),
        FieldUpdate::Set(value) => Ok(varint_field_len_bool(field.number, value)),
    }
}

fn has_field(fields: &[ParsedField], number: u32) -> bool {
    fields.iter().any(|field| field.number == number)
}

fn fixed_pair_len() -> usize {
    fixed32_field_len(1) + fixed32_field_len(2)
}

fn fixed32_field_len(number: u32) -> usize {
    varint_len(u64::from(number << 3 | 5)) + 4
}

fn length_delimited_field_len(number: u32, payload: usize) -> usize {
    varint_len(u64::from(number << 3 | 2)) + varint_len(payload as u64) + payload
}

fn string_field_len(number: u32, update: FieldUpdate<&str>) -> usize {
    match update {
        FieldUpdate::Set(value) => length_delimited_field_len(number, value.len()),
        _ => 0,
    }
}

fn varint_field_len_u32(number: u32, update: FieldUpdate<u32>) -> usize {
    match update {
        FieldUpdate::Set(value) => varint_len(u64::from(number << 3)) + varint_len(value.into()),
        _ => 0,
    }
}

fn varint_field_len_bool(number: u32, _value: bool) -> usize {
    varint_len(u64::from(number << 3)) + 1
}

fn varint_field_len_bool_update(number: u32, update: FieldUpdate<bool>) -> usize {
    match update {
        FieldUpdate::Set(value) => varint_field_len_bool(number, value),
        _ => 0,
    }
}

pub(super) fn build_output(
    source: &[u8],
    scan: &Scan<'_>,
    geometry: GeometryWrite,
    properties: DrawablePropertiesWrite<'_>,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut saw_geometry = false;
    let mut saw_hyperlink = false;
    let mut saw_locked = false;
    let mut saw_aspect = false;
    let mut saw_accessibility = false;
    for field in &scan.fields {
        match field.number {
            GEOMETRY_FIELD => {
                if geometry.remove_envelope {
                    continue;
                }
                saw_geometry = true;
                let geometry_scan = scan
                    .geometry
                    .as_ref()
                    .ok_or_else(|| DecodeError::plain("geometry scan is missing"))?;
                let geometry_source = payload(source, *field)?;
                let body_len = measure_geometry(geometry_scan, geometry)?;
                append_length_delimited_prefix(output, GEOMETRY_FIELD, body_len);
                build_geometry(geometry_source, geometry_scan, geometry, output)?;
            },
            HYPERLINK_FIELD => {
                saw_hyperlink = true;
                append_string_update(
                    output,
                    field.number,
                    properties.hyperlink_url,
                    source,
                    *field,
                )?;
            },
            LOCKED_FIELD => {
                saw_locked = true;
                if matches!(properties.locked, FieldUpdate::Preserve) {
                    output.extend_from_slice(&source[field.start..field.end]);
                } else {
                    append_bool_update(output, field.number, properties.locked)?;
                }
            },
            ASPECT_RATIO_LOCKED_FIELD => {
                saw_aspect = true;
                if matches!(properties.aspect_ratio_locked, FieldUpdate::Preserve) {
                    output.extend_from_slice(&source[field.start..field.end]);
                } else {
                    append_bool_update(output, field.number, properties.aspect_ratio_locked)?;
                }
            },
            ACCESSIBILITY_DESCRIPTION_FIELD => {
                saw_accessibility = true;
                append_string_update(
                    output,
                    field.number,
                    properties.accessibility_description,
                    source,
                    *field,
                )?;
            },
            _ => output.extend_from_slice(&source[field.start..field.end]),
        }
    }
    if !saw_geometry && geometry_adds_field(geometry) {
        let body_len = measure_new_geometry(geometry)?;
        append_length_delimited_prefix(output, GEOMETRY_FIELD, body_len);
        build_new_geometry(geometry, output);
    }
    if !saw_hyperlink {
        append_string_absent(output, HYPERLINK_FIELD, properties.hyperlink_url);
    }
    if !saw_locked {
        append_bool_absent(output, LOCKED_FIELD, properties.locked);
    }
    if !saw_aspect {
        append_bool_absent(
            output,
            ASPECT_RATIO_LOCKED_FIELD,
            properties.aspect_ratio_locked,
        );
    }
    if !saw_accessibility {
        append_string_absent(
            output,
            ACCESSIBILITY_DESCRIPTION_FIELD,
            properties.accessibility_description,
        );
    }
    Ok(())
}

fn measure_geometry(geometry: &GeometryScan, write: GeometryWrite) -> Result<usize, DecodeError> {
    let mut size = 0usize;
    for field in &geometry.fields {
        let contribution = match field.number {
            POSITION_FIELD => {
                measure_nested_pair(field, geometry.position.as_ref(), write.position)?
            },
            SIZE_FIELD => measure_nested_pair(field, geometry.size.as_ref(), write.size)?,
            FLAGS_FIELD => measure_existing_varint(field, write.flags)?,
            ANGLE_FIELD => measure_existing_fixed32(field, write.angle)?,
            _ => field.end - field.start,
        };
        size = size
            .checked_add(contribution)
            .ok_or_else(|| DecodeError::plain("geometry size overflow"))?;
    }
    if !has_field(&geometry.fields, POSITION_FIELD) && matches!(write.position, FieldUpdate::Set(_))
    {
        size = size
            .checked_add(length_delimited_field_len(POSITION_FIELD, fixed_pair_len()))
            .ok_or_else(|| DecodeError::plain("geometry size overflow"))?;
    }
    if !has_field(&geometry.fields, SIZE_FIELD) && matches!(write.size, FieldUpdate::Set(_)) {
        size = size
            .checked_add(length_delimited_field_len(SIZE_FIELD, fixed_pair_len()))
            .ok_or_else(|| DecodeError::plain("geometry size overflow"))?;
    }
    if !has_field(&geometry.fields, FLAGS_FIELD) && matches!(write.flags, FieldUpdate::Set(_)) {
        size = size
            .checked_add(varint_field_len_u32(FLAGS_FIELD, write.flags))
            .ok_or_else(|| DecodeError::plain("geometry size overflow"))?;
    }
    if !has_field(&geometry.fields, ANGLE_FIELD) && matches!(write.angle, FieldUpdate::Set(_)) {
        size = size
            .checked_add(fixed32_field_len(ANGLE_FIELD))
            .ok_or_else(|| DecodeError::plain("geometry size overflow"))?;
    }
    Ok(size)
}

fn measure_nested_pair<T: Copy>(
    field: &ParsedField,
    current: Option<&NestedFixed>,
    update: FieldUpdate<T>,
) -> Result<usize, DecodeError> {
    match update {
        FieldUpdate::Preserve => Ok(field.end - field.start),
        FieldUpdate::Clear => Ok(0),
        FieldUpdate::Set(_) => {
            if let Some(current) = current {
                let mut size = 0usize;
                for nested in &current.fields {
                    size = size
                        .checked_add(if nested.number == 1 || nested.number == 2 {
                            fixed32_field_len(nested.number)
                        } else {
                            nested.end - nested.start
                        })
                        .ok_or_else(|| DecodeError::plain("nested pair size overflow"))?;
                }
                if !has_field(&current.fields, 1) {
                    size = size
                        .checked_add(fixed32_field_len(1))
                        .ok_or_else(|| DecodeError::plain("nested pair size overflow"))?;
                }
                if !has_field(&current.fields, 2) {
                    size = size
                        .checked_add(fixed32_field_len(2))
                        .ok_or_else(|| DecodeError::plain("nested pair size overflow"))?;
                }
                Ok(length_delimited_field_len(field.number, size))
            } else {
                Ok(length_delimited_field_len(field.number, fixed_pair_len()))
            }
        },
    }
}

fn measure_existing_varint(
    field: &ParsedField,
    update: FieldUpdate<u32>,
) -> Result<usize, DecodeError> {
    match update {
        FieldUpdate::Preserve => Ok(field.end - field.start),
        FieldUpdate::Clear => Ok(0),
        FieldUpdate::Set(_) => Ok(varint_field_len_u32(field.number, update)),
    }
}

fn measure_existing_fixed32(
    field: &ParsedField,
    update: FieldUpdate<f32>,
) -> Result<usize, DecodeError> {
    match update {
        FieldUpdate::Preserve => Ok(field.end - field.start),
        FieldUpdate::Clear => Ok(0),
        FieldUpdate::Set(_) => Ok(fixed32_field_len(field.number)),
    }
}

fn build_geometry(
    source: &[u8],
    geometry: &GeometryScan,
    write: GeometryWrite,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut saw_position = false;
    let mut saw_size = false;
    let mut saw_flags = false;
    let mut saw_angle = false;
    for field in &geometry.fields {
        match field.number {
            POSITION_FIELD => {
                saw_position = true;
                append_pair_update(
                    output,
                    source,
                    *field,
                    geometry.position.as_ref(),
                    write.position,
                )?;
            },
            SIZE_FIELD => {
                saw_size = true;
                append_pair_update(output, source, *field, geometry.size.as_ref(), write.size)?;
            },
            FLAGS_FIELD => {
                saw_flags = true;
                if matches!(write.flags, FieldUpdate::Preserve) {
                    output.extend_from_slice(&source[field.start..field.end]);
                } else {
                    append_u32_update(output, field.number, write.flags)?;
                }
            },
            ANGLE_FIELD => {
                saw_angle = true;
                if matches!(write.angle, FieldUpdate::Preserve) {
                    output.extend_from_slice(&source[field.start..field.end]);
                } else {
                    append_f32_update(output, field.number, write.angle)?;
                }
            },
            _ => output.extend_from_slice(&source[field.start..field.end]),
        }
    }
    if !saw_position {
        append_pair_absent(output, POSITION_FIELD, write.position, true);
    }
    if !saw_size {
        append_pair_absent(output, SIZE_FIELD, write.size, false);
    }
    if !saw_flags {
        append_u32_absent(output, FLAGS_FIELD, write.flags);
    }
    if !saw_angle {
        append_f32_absent(output, ANGLE_FIELD, write.angle);
    }
    Ok(())
}

fn build_new_geometry(write: GeometryWrite, output: &mut Vec<u8>) {
    append_pair_absent(output, POSITION_FIELD, write.position, true);
    append_pair_absent(output, SIZE_FIELD, write.size, false);
    append_u32_absent(output, FLAGS_FIELD, write.flags);
    append_f32_absent(output, ANGLE_FIELD, write.angle);
}

fn append_pair_update<T: Copy + PairValues>(
    output: &mut Vec<u8>,
    source: &[u8],
    field: ParsedField,
    current: Option<&NestedFixed>,
    update: FieldUpdate<T>,
) -> Result<(), DecodeError> {
    match update {
        FieldUpdate::Preserve => output.extend_from_slice(&source[field.start..field.end]),
        FieldUpdate::Clear => {},
        FieldUpdate::Set(value) => {
            let _ = value;
            let body_len = current
                .map(|nested| {
                    nested
                        .fields
                        .iter()
                        .map(|nested_field| {
                            if nested_field.number == 1 || nested_field.number == 2 {
                                fixed32_field_len(nested_field.number)
                            } else {
                                nested_field.end - nested_field.start
                            }
                        })
                        .try_fold(0usize, |sum, size| sum.checked_add(size))
                        .and_then(|size| {
                            let missing = usize::from(!has_field(&nested.fields, 1))
                                + usize::from(!has_field(&nested.fields, 2));
                            size.checked_add(missing * 5)
                        })
                        .unwrap_or(fixed_pair_len())
                })
                .unwrap_or(fixed_pair_len());
            append_length_delimited_prefix(output, field.number, body_len);
            if let Some(nested) = current {
                let nested_source = payload(source, field)?;
                build_pair(nested_source, nested, value, output);
            } else {
                build_new_pair(value, output);
            }
        },
    }
    Ok(())
}

fn build_pair<T: Copy + PairValues>(
    source: &[u8],
    current: &NestedFixed,
    value: T,
    output: &mut Vec<u8>,
) {
    let (first, second) = pair_values(value);
    let mut saw_first = false;
    let mut saw_second = false;
    for field in &current.fields {
        match field.number {
            1 => {
                saw_first = true;
                append_fixed32_field(output, 1, first);
            },
            2 => {
                saw_second = true;
                append_fixed32_field(output, 2, second);
            },
            _ => output.extend_from_slice(&source[field.start..field.end]),
        }
    }
    if !saw_first {
        append_fixed32_field(output, 1, first);
    }
    if !saw_second {
        append_fixed32_field(output, 2, second);
    }
}

fn build_new_pair<T: Copy + PairValues>(value: T, output: &mut Vec<u8>) {
    let (first, second) = pair_values(value);
    append_fixed32_field(output, 1, first);
    append_fixed32_field(output, 2, second);
}

trait PairValues {
    fn pair(self) -> (f32, f32);
}

impl PairValues for Point {
    fn pair(self) -> (f32, f32) {
        (self.x, self.y)
    }
}

impl PairValues for Size {
    fn pair(self) -> (f32, f32) {
        (self.width, self.height)
    }
}

fn pair_values<T: Copy + PairValues>(value: T) -> (u32, u32) {
    let (first, second) = value.pair();
    (first.to_bits(), second.to_bits())
}

pub(super) fn append_length_delimited_prefix(
    output: &mut Vec<u8>,
    number: u32,
    payload_len: usize,
) {
    push_varint(output, u64::from(number << 3 | 2));
    push_varint(output, payload_len as u64);
}

pub(super) fn append_fixed32_field(output: &mut Vec<u8>, number: u32, value: u32) {
    push_varint(output, u64::from(number << 3 | 5));
    output.extend_from_slice(&value.to_le_bytes());
}

fn append_u32_update(
    output: &mut Vec<u8>,
    number: u32,
    update: FieldUpdate<u32>,
) -> Result<(), DecodeError> {
    match update {
        FieldUpdate::Preserve => Err(DecodeError::plain(
            "preserved scalar field requires its source span",
        )),
        FieldUpdate::Set(value) => {
            append_u32_field(output, number, value);
            Ok(())
        },
        FieldUpdate::Clear => Ok(()),
    }
}

fn append_u32_absent(output: &mut Vec<u8>, number: u32, update: FieldUpdate<u32>) {
    if let FieldUpdate::Set(value) = update {
        append_u32_field(output, number, value);
    }
}

pub(super) fn append_u32_field(output: &mut Vec<u8>, number: u32, value: u32) {
    push_varint(output, u64::from(number << 3));
    push_varint(output, u64::from(value));
}

fn append_f32_update(
    output: &mut Vec<u8>,
    number: u32,
    update: FieldUpdate<f32>,
) -> Result<(), DecodeError> {
    match update {
        FieldUpdate::Preserve => Err(DecodeError::plain(
            "preserved scalar field requires its source span",
        )),
        FieldUpdate::Set(value) => {
            append_fixed32_field(output, number, value.to_bits());
            Ok(())
        },
        FieldUpdate::Clear => Ok(()),
    }
}

fn append_f32_absent(output: &mut Vec<u8>, number: u32, update: FieldUpdate<f32>) {
    if let FieldUpdate::Set(value) = update {
        append_fixed32_field(output, number, value.to_bits());
    }
}

fn append_pair_absent<T: Copy + PairValues>(
    output: &mut Vec<u8>,
    number: u32,
    update: FieldUpdate<T>,
    _point: bool,
) {
    if let FieldUpdate::Set(value) = update {
        let (first, second) = pair_values(value);
        append_length_delimited_prefix(output, number, fixed_pair_len());
        append_fixed32_field(output, 1, first);
        append_fixed32_field(output, 2, second);
    }
}

fn append_string_update(
    output: &mut Vec<u8>,
    number: u32,
    update: FieldUpdate<&str>,
    source: &[u8],
    field: ParsedField,
) -> Result<(), DecodeError> {
    match update {
        FieldUpdate::Preserve => output.extend_from_slice(&source[field.start..field.end]),
        FieldUpdate::Set(value) => {
            append_length_delimited_prefix(output, number, value.len());
            output.extend_from_slice(value.as_bytes());
        },
        FieldUpdate::Clear => {},
    }
    Ok(())
}

pub(super) fn append_string_absent(output: &mut Vec<u8>, number: u32, update: FieldUpdate<&str>) {
    if let FieldUpdate::Set(value) = update {
        append_length_delimited_prefix(output, number, value.len());
        output.extend_from_slice(value.as_bytes());
    }
}

fn append_bool_update(
    output: &mut Vec<u8>,
    number: u32,
    update: FieldUpdate<bool>,
) -> Result<(), DecodeError> {
    match update {
        FieldUpdate::Preserve => Err(DecodeError::plain(
            "preserved scalar field requires its source span",
        )),
        FieldUpdate::Set(value) => {
            push_varint(output, u64::from(number << 3));
            push_varint(output, u64::from(value));
            Ok(())
        },
        FieldUpdate::Clear => Ok(()),
    }
}

pub(super) fn append_bool_absent(output: &mut Vec<u8>, number: u32, update: FieldUpdate<bool>) {
    if let FieldUpdate::Set(value) = update {
        push_varint(output, u64::from(number << 3));
        push_varint(output, u64::from(value));
    }
}

pub(super) fn push_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

pub(super) fn varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}
