use super::{
    DecodeError, DecodeLimit, DecodeOptions, DrawablePropertiesWrite, FieldUpdate, GeometryWrite,
    MAX_MESSAGE_BYTES, OUTPUT_ALLOCATIONS, RewriteExecutionLimits, RewriteExecutionRequirements,
    Scan, geometry_adds_field,
};

pub(super) fn requirements_for(
    source: &[u8],
    scan: &Scan<'_>,
    output_bytes: usize,
    options: DecodeOptions,
) -> Result<RewriteExecutionRequirements, DecodeError> {
    let fields = scan.accounting.fields;
    let work_bytes = scan
        .accounting
        .work_bytes
        .checked_add(output_bytes)
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    let allocations = scan
        .accounting
        .allocations
        .checked_add(OUTPUT_ALLOCATIONS)
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Allocations {
                observed: usize::MAX,
                maximum: options.max_allocations,
            })
        })?;
    let retained_bytes = source.len().checked_add(output_bytes).ok_or_else(|| {
        DecodeError::limit(DecodeLimit::Retained {
            observed: usize::MAX,
            maximum: options.max_retained_bytes,
        })
    })?;
    let scratch_bytes = scan
        .accounting
        .scratch_bytes
        .checked_add(output_bytes)
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    let requirements = RewriteExecutionRequirements {
        output_bytes,
        fields,
        work_bytes,
        max_depth: scan.accounting.max_depth,
        allocations,
        retained_bytes,
        scratch_bytes,
    };
    check_requirements(requirements, options)?;
    Ok(requirements)
}

fn check_requirements(
    requirements: RewriteExecutionRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    for (observed, maximum, limit) in [
        (
            requirements.output_bytes,
            options.max_output_bytes,
            DecodeLimit::OutputBytes {
                observed: requirements.output_bytes,
                maximum: options.max_output_bytes,
            },
        ),
        (
            requirements.fields,
            options.max_fields,
            DecodeLimit::Fields {
                observed: requirements.fields,
                maximum: options.max_fields,
            },
        ),
        (
            requirements.work_bytes,
            options.max_work_bytes,
            DecodeLimit::Work {
                observed: requirements.work_bytes,
                maximum: options.max_work_bytes,
            },
        ),
        (
            requirements.allocations,
            options.max_allocations,
            DecodeLimit::Allocations {
                observed: requirements.allocations,
                maximum: options.max_allocations,
            },
        ),
        (
            requirements.retained_bytes,
            options.max_retained_bytes,
            DecodeLimit::Retained {
                observed: requirements.retained_bytes,
                maximum: options.max_retained_bytes,
            },
        ),
        (
            requirements.scratch_bytes,
            options.max_scratch_bytes,
            DecodeLimit::Scratch {
                observed: requirements.scratch_bytes,
                maximum: options.max_scratch_bytes,
            },
        ),
    ] {
        if observed > maximum {
            return Err(DecodeError::limit(limit));
        }
    }
    if requirements.max_depth > options.recursion_limit {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: options.recursion_limit,
        }));
    }
    Ok(())
}

pub(super) fn check_execution_limits(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    for (observed, maximum, limit) in [
        (
            requirements.output_bytes,
            limits.output_bytes,
            DecodeLimit::OutputBytes {
                observed: requirements.output_bytes,
                maximum: limits.output_bytes,
            },
        ),
        (
            requirements.fields,
            limits.fields,
            DecodeLimit::Fields {
                observed: requirements.fields,
                maximum: limits.fields,
            },
        ),
        (
            requirements.work_bytes,
            limits.work_bytes,
            DecodeLimit::Work {
                observed: requirements.work_bytes,
                maximum: limits.work_bytes,
            },
        ),
        (
            requirements.allocations,
            limits.allocations,
            DecodeLimit::Allocations {
                observed: requirements.allocations,
                maximum: limits.allocations,
            },
        ),
        (
            requirements.retained_bytes,
            limits.retained_bytes,
            DecodeLimit::Retained {
                observed: requirements.retained_bytes,
                maximum: limits.retained_bytes,
            },
        ),
        (
            requirements.scratch_bytes,
            limits.scratch_bytes,
            DecodeLimit::Scratch {
                observed: requirements.scratch_bytes,
                maximum: limits.scratch_bytes,
            },
        ),
    ] {
        if observed > maximum {
            return Err(DecodeError::limit(limit));
        }
    }
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: limits.max_depth,
        }));
    }
    Ok(())
}

pub(super) fn validate_geometry_write(write: GeometryWrite) -> Result<(), DecodeError> {
    if write.remove_envelope && geometry_adds_field(write) {
        return Err(DecodeError::plain(
            "geometry envelope removal cannot add a field",
        ));
    }
    if let FieldUpdate::Set(point) = write.position
        && (!point.x.is_finite() || !point.y.is_finite())
    {
        return Err(DecodeError::plain("drawable position must be finite"));
    }
    if let FieldUpdate::Set(size) = write.size
        && (!size.width.is_finite()
            || !size.height.is_finite()
            || size.width < 0.0
            || size.height < 0.0)
    {
        return Err(DecodeError::plain(
            "drawable size must be finite and non-negative",
        ));
    }
    if let FieldUpdate::Set(angle) = write.angle
        && !angle.is_finite()
    {
        return Err(DecodeError::plain("drawable angle must be finite"));
    }
    Ok(())
}

pub(super) fn validate_properties_write(
    write: DrawablePropertiesWrite<'_>,
) -> Result<(), DecodeError> {
    if let FieldUpdate::Set(value) = write.hyperlink_url {
        validate_property_text(value, "hyperlink_url")?;
    }
    if let FieldUpdate::Set(value) = write.accessibility_description {
        validate_property_text(value, "accessibility_description")?;
    }
    Ok(())
}

fn validate_property_text(value: &str, field: &'static str) -> Result<(), DecodeError> {
    if value.len() > MAX_MESSAGE_BYTES {
        return Err(DecodeError::limit(DecodeLimit::OutputBytes {
            observed: value.len(),
            maximum: MAX_MESSAGE_BYTES,
        }));
    }
    let _ = field;
    Ok(())
}

pub(super) fn semantic_change(
    scan: &Scan<'_>,
    geometry: GeometryWrite,
    properties: DrawablePropertiesWrite<'_>,
) -> bool {
    let current_geometry = scan.snapshot.geometry;
    let current_properties = scan.snapshot.properties;
    (geometry.remove_envelope && scan.geometry.is_some())
        || field_changes(
            current_geometry.and_then(|value| value.position),
            geometry.position,
        )
        || field_changes(current_geometry.and_then(|value| value.size), geometry.size)
        || field_changes(
            current_geometry.and_then(|value| value.flags),
            geometry.flags,
        )
        || field_changes(
            current_geometry.and_then(|value| value.angle),
            geometry.angle,
        )
        || field_changes(current_properties.hyperlink_url, properties.hyperlink_url)
        || field_changes(current_properties.locked, properties.locked)
        || field_changes(
            current_properties.aspect_ratio_locked,
            properties.aspect_ratio_locked,
        )
        || field_changes(
            current_properties.accessibility_description,
            properties.accessibility_description,
        )
}

fn field_changes<T: PartialEq + Copy>(current: Option<T>, update: FieldUpdate<T>) -> bool {
    match update {
        FieldUpdate::Preserve => false,
        FieldUpdate::Set(value) => current != Some(value),
        FieldUpdate::Clear => current.is_some(),
    }
}
