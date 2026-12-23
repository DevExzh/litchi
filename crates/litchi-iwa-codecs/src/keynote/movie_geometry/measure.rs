use super::{
    Budget, DRAWABLE_GEOMETRY_FIELD, DecodeError, DecodeLimit, DecodeOptions, GEOMETRY_ANGLE_FIELD,
    GEOMETRY_FLAGS_FIELD, GEOMETRY_OUTPUT_BUFFERS, GEOMETRY_POSITION_FIELD, GEOMETRY_SIZE_FIELD,
    MOVIE_SUPER_FIELD, MovieGeometryWrite, MovieTransformWrite, POINT_X_FIELD, POINT_Y_FIELD,
    POSITION_OUTPUT_BUFFERS, ParsedField, SIZE_HEIGHT_FIELD, SIZE_WIDTH_FIELD, ScanAccounting,
    TRANSFORM_OUTPUT_BUFFERS, TransformField, optional_known, parse_message, parse_transform,
    parsed_fields_scratch_envelope, require_wire, unique_known, varint_len,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct OutputMeasure {
    pub(super) bytes: usize,
    pub(super) fields: usize,
    pub(super) work: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
    pub(super) measurement_fields: usize,
    pub(super) measurement_work: usize,
    pub(super) measurement_allocations: usize,
    pub(super) measurement_scratch: usize,
}

#[derive(Debug, Clone, Copy, Default)]
struct TransformDelta {
    add_fields: usize,
    remove_fields: usize,
    add_work: usize,
    remove_work: usize,
}

pub(super) fn measure_output(
    source: &[u8],
    _write: MovieGeometryWrite,
    source_fields: usize,
    source_scan: ScanAccounting,
    options: DecodeOptions,
) -> Result<OutputMeasure, DecodeError> {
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
    let point_fields = parse_message(point, options, &mut budget, 4)?;
    let size_fields = parse_message(size, options, &mut budget, 4)?;
    let point_len = encoded_fixed_pair_len(&point_fields, POINT_X_FIELD, POINT_Y_FIELD)?;
    let size_len = encoded_fixed_pair_len(&size_fields, SIZE_WIDTH_FIELD, SIZE_HEIGHT_FIELD)?;
    let new_geometry_len = geometry
        .len()
        .saturating_sub(position_field.end - position_field.start)
        .saturating_sub(size_field.end - size_field.start)
        .saturating_add(length_field_len(GEOMETRY_POSITION_FIELD, point_len))
        .saturating_add(length_field_len(GEOMETRY_SIZE_FIELD, size_len));
    let new_drawable_len = drawable
        .len()
        .saturating_sub(geometry_field.end - geometry_field.start)
        .saturating_add(length_field_len(DRAWABLE_GEOMETRY_FIELD, new_geometry_len));
    let output_len = source
        .len()
        .saturating_sub(super_field.end - super_field.start)
        .saturating_add(length_field_len(MOVIE_SUPER_FIELD, new_drawable_len));
    let candidate_fields = source_scan.fields.max(source_fields);
    let candidate_work = source_scan.work.checked_add(output_len).ok_or_else(|| {
        DecodeError::limited(DecodeLimit::Work {
            observed: usize::MAX,
            maximum: options.max_work_bytes,
        })
    })?;
    let candidate_parse_scratch = parsed_fields_scratch_envelope(output_len, options)?;
    let output_scratch = output_len
        .checked_mul(GEOMETRY_OUTPUT_BUFFERS)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    let scratch = budget
        .scratch_bytes
        .checked_add(candidate_parse_scratch)
        .and_then(|value| value.checked_add(output_scratch))
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    let retained_bytes = output_len
        .checked_mul(GEOMETRY_OUTPUT_BUFFERS)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Retained {
                observed: usize::MAX,
                maximum: options.max_retained_bytes,
            })
        })?;
    Ok(OutputMeasure {
        bytes: output_len,
        fields: candidate_fields,
        work: candidate_work,
        max_depth: source_scan.max_depth,
        allocations: budget.allocations,
        retained_bytes,
        scratch_bytes: scratch,
        measurement_fields: budget.fields,
        measurement_work: budget.work,
        measurement_allocations: budget.allocations,
        measurement_scratch: budget.scratch_bytes,
    })
}

pub(super) fn measure_position_output(
    source: &[u8],
    source_scan: ScanAccounting,
    parse_options: DecodeOptions,
    sizing_options: DecodeOptions,
) -> Result<OutputMeasure, DecodeError> {
    let mut budget = Budget::default();
    let root = parse_message(source, parse_options, &mut budget, 1)?;
    let super_field = unique_known(&root, MOVIE_SUPER_FIELD, "MovieArchive.super")?;
    let drawable = &source[super_field.value_start..super_field.value_end];
    let drawable_fields = parse_message(drawable, parse_options, &mut budget, 2)?;
    let geometry_field = unique_known(
        &drawable_fields,
        DRAWABLE_GEOMETRY_FIELD,
        "DrawableArchive.geometry",
    )?;
    let geometry = &drawable[geometry_field.value_start..geometry_field.value_end];
    let geometry_fields = parse_message(geometry, parse_options, &mut budget, 3)?;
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
    let point_fields = parse_message(point, parse_options, &mut budget, 4)?;
    let point_len = encoded_fixed_pair_len(&point_fields, POINT_X_FIELD, POINT_Y_FIELD)?;
    let new_geometry_len = replace_length(
        geometry.len(),
        field_span(position_field),
        length_field_len(GEOMETRY_POSITION_FIELD, point_len),
    )?;
    let new_drawable_len = replace_length(
        drawable.len(),
        field_span(geometry_field),
        length_field_len(DRAWABLE_GEOMETRY_FIELD, new_geometry_len),
    )?;
    let output_len = replace_length(
        source.len(),
        field_span(super_field),
        length_field_len(MOVIE_SUPER_FIELD, new_drawable_len),
    )?;
    let candidate_fields = source_scan.fields;
    let candidate_work = source_scan.work.checked_add(output_len).ok_or_else(|| {
        DecodeError::limited(DecodeLimit::Work {
            observed: usize::MAX,
            maximum: sizing_options.max_work_bytes,
        })
    })?;
    let candidate_parse_scratch = parsed_fields_scratch_envelope(output_len, sizing_options)?;
    let output_scratch = output_len
        .checked_mul(POSITION_OUTPUT_BUFFERS)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: sizing_options.max_scratch_bytes,
            })
        })?;
    let scratch = budget
        .scratch_bytes
        .checked_add(candidate_parse_scratch)
        .and_then(|value| value.checked_add(output_scratch))
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: sizing_options.max_scratch_bytes,
            })
        })?;
    let retained_bytes = output_len
        .checked_mul(POSITION_OUTPUT_BUFFERS)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Retained {
                observed: usize::MAX,
                maximum: sizing_options.max_retained_bytes,
            })
        })?;
    Ok(OutputMeasure {
        bytes: output_len,
        fields: candidate_fields,
        work: candidate_work,
        max_depth: source_scan.max_depth,
        allocations: budget.allocations,
        retained_bytes,
        scratch_bytes: scratch,
        measurement_fields: budget.fields,
        measurement_work: budget.work,
        measurement_allocations: budget.allocations,
        measurement_scratch: budget.scratch_bytes,
    })
}

pub(super) fn measure_transform_output(
    source: &[u8],
    write: MovieTransformWrite,
    source_scan: ScanAccounting,
    options: DecodeOptions,
) -> Result<OutputMeasure, DecodeError> {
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
    let new_geometry_len = replace_optional_fields_len(
        geometry.len(),
        flags_field,
        write.flags,
        angle_field,
        write.angle_degrees,
    )?;
    let new_drawable_len = replace_length(
        drawable.len(),
        geometry_field.end - geometry_field.start,
        length_field_len(DRAWABLE_GEOMETRY_FIELD, new_geometry_len),
    )?;
    let output_len = replace_length(
        source.len(),
        super_field.end - super_field.start,
        length_field_len(MOVIE_SUPER_FIELD, new_drawable_len),
    )?;
    let flags_delta = transform_delta(
        flags_field,
        write.flags,
        encoded_flags_len(flags_field, write.flags),
    );
    let angle_delta = transform_delta(
        angle_field,
        write.angle_degrees,
        encoded_angle_len(angle_field, write.angle_degrees),
    );
    let delta = TransformDelta {
        add_fields: flags_delta
            .add_fields
            .checked_add(angle_delta.add_fields)
            .ok_or_else(|| {
                DecodeError::limited(DecodeLimit::Fields {
                    observed: usize::MAX,
                    maximum: options.max_fields,
                })
            })?,
        remove_fields: flags_delta
            .remove_fields
            .checked_add(angle_delta.remove_fields)
            .ok_or_else(|| {
                DecodeError::limited(DecodeLimit::Fields {
                    observed: usize::MAX,
                    maximum: options.max_fields,
                })
            })?,
        add_work: flags_delta
            .add_work
            .checked_add(angle_delta.add_work)
            .ok_or_else(|| {
                DecodeError::limited(DecodeLimit::Work {
                    observed: usize::MAX,
                    maximum: options.max_work_bytes,
                })
            })?,
        remove_work: flags_delta
            .remove_work
            .checked_add(angle_delta.remove_work)
            .ok_or_else(|| {
                DecodeError::limited(DecodeLimit::Work {
                    observed: usize::MAX,
                    maximum: options.max_work_bytes,
                })
            })?,
    };
    let mut delta = delta;
    add_work_delta(
        &mut delta,
        geometry_field.end - geometry_field.start,
        length_field_len(DRAWABLE_GEOMETRY_FIELD, new_geometry_len),
    );
    add_work_delta(
        &mut delta,
        super_field.end - super_field.start,
        length_field_len(MOVIE_SUPER_FIELD, new_drawable_len),
    );
    let candidate_fields = apply_delta(
        source_scan.fields,
        delta.add_fields,
        delta.remove_fields,
        DecodeLimit::Fields {
            observed: usize::MAX,
            maximum: options.max_fields,
        },
    )?;
    let candidate_work = apply_delta(
        source_scan.work,
        delta.add_work,
        delta.remove_work,
        DecodeLimit::Work {
            observed: usize::MAX,
            maximum: options.max_work_bytes,
        },
    )?
    .checked_add(output_len)
    .ok_or_else(|| {
        DecodeError::limited(DecodeLimit::Work {
            observed: usize::MAX,
            maximum: options.max_work_bytes,
        })
    })?;
    let candidate_parse_scratch = parsed_fields_scratch_envelope(output_len, options)?;
    let output_scratch = output_len
        .checked_mul(TRANSFORM_OUTPUT_BUFFERS)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    let scratch = budget
        .scratch_bytes
        .checked_add(candidate_parse_scratch)
        .and_then(|value| value.checked_add(output_scratch))
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    let retained_bytes = output_len
        .checked_mul(TRANSFORM_OUTPUT_BUFFERS)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Retained {
                observed: usize::MAX,
                maximum: options.max_retained_bytes,
            })
        })?;
    Ok(OutputMeasure {
        bytes: output_len,
        fields: candidate_fields,
        work: candidate_work,
        max_depth: source_scan.max_depth,
        allocations: budget.allocations,
        retained_bytes,
        scratch_bytes: scratch,
        measurement_fields: budget.fields,
        measurement_work: budget.work,
        measurement_allocations: budget.allocations,
        measurement_scratch: budget.scratch_bytes,
    })
}

pub(super) fn replace_optional_fields_len(
    original: usize,
    flags_field: Option<&ParsedField>,
    flags: TransformField<u32>,
    angle_field: Option<&ParsedField>,
    angle: TransformField<f32>,
) -> Result<usize, DecodeError> {
    let after_flags = replace_length(
        original,
        flags_field.map_or(0, field_span),
        encoded_flags_len(flags_field, flags),
    )?;
    replace_length(
        after_flags,
        angle_field.map_or(0, field_span),
        encoded_angle_len(angle_field, angle),
    )
}

fn encoded_flags_len(field: Option<&ParsedField>, update: TransformField<u32>) -> usize {
    match update {
        TransformField::Preserve => field.map_or(0, field_span),
        TransformField::Set(value) => varint_len(u64::from(GEOMETRY_FLAGS_FIELD << 3))
            .saturating_add(varint_len(u64::from(value))),
        TransformField::Clear => 0,
    }
}

fn encoded_angle_len(field: Option<&ParsedField>, update: TransformField<f32>) -> usize {
    match update {
        TransformField::Preserve => field.map_or(0, field_span),
        TransformField::Set(_) => varint_len(u64::from(GEOMETRY_ANGLE_FIELD << 3 | 5)) + 4,
        TransformField::Clear => 0,
    }
}

pub(super) fn field_span(field: &ParsedField) -> usize {
    field.end.saturating_sub(field.start)
}

pub(super) fn replace_length(
    original: usize,
    removed: usize,
    replacement: usize,
) -> Result<usize, DecodeError> {
    original
        .checked_sub(removed)
        .and_then(|value| value.checked_add(replacement))
        .ok_or_else(|| DecodeError::plain("movie transform output length overflow"))
}

fn transform_delta<T>(
    field: Option<&ParsedField>,
    update: TransformField<T>,
    replacement_len: usize,
) -> TransformDelta {
    let Some(field) = field else {
        return match update {
            TransformField::Set(_) => TransformDelta {
                add_fields: 1,
                add_work: 1usize.saturating_add(replacement_len),
                ..TransformDelta::default()
            },
            TransformField::Preserve | TransformField::Clear => TransformDelta::default(),
        };
    };
    let old_span = field_span(field);
    let old_work = varint_len(u64::from(field.number << 3 | u32::from(field.wire))) + old_span;
    match update {
        TransformField::Preserve => TransformDelta::default(),
        TransformField::Set(_) => {
            if replacement_len >= old_span {
                TransformDelta {
                    add_work: replacement_len - old_span,
                    ..TransformDelta::default()
                }
            } else {
                TransformDelta {
                    remove_work: old_span - replacement_len,
                    ..TransformDelta::default()
                }
            }
        },
        TransformField::Clear => TransformDelta {
            remove_fields: 1,
            remove_work: old_work,
            ..TransformDelta::default()
        },
    }
}

fn add_work_delta(delta: &mut TransformDelta, original: usize, replacement: usize) {
    if replacement >= original {
        delta.add_work = delta
            .add_work
            .saturating_add(replacement.saturating_sub(original));
    } else {
        delta.remove_work = delta
            .remove_work
            .saturating_add(original.saturating_sub(replacement));
    }
}

fn apply_delta(
    current: usize,
    added: usize,
    removed: usize,
    limit: DecodeLimit,
) -> Result<usize, DecodeError> {
    current
        .checked_add(added)
        .and_then(|value| value.checked_sub(removed))
        .ok_or_else(|| DecodeError::limited(limit))
}

pub(super) fn length_field_len(number: u32, payload: usize) -> usize {
    varint_len(u64::from(number << 3 | 2)) + varint_len(payload as u64) + payload
}

fn encoded_fixed_pair_len(
    fields: &[ParsedField],
    first: u32,
    second: u32,
) -> Result<usize, DecodeError> {
    let first_field = unique_known(fields, first, "fixed32 field")?;
    let second_field = unique_known(fields, second, "fixed32 field")?;
    Ok(fields
        .iter()
        .map(|field| field.end - field.start)
        .sum::<usize>()
        .saturating_sub(first_field.end - first_field.start)
        .saturating_sub(second_field.end - second_field.start)
        .saturating_add(5)
        .saturating_add(5))
}
