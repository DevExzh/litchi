use super::{
    BUFFA_LOGICAL_ALLOCATIONS, CANDIDATE_SCAN_ALLOCATIONS, DecodeError, DecodeLimit, DecodeOptions,
    DecodeReport, OutputMeasure, RewriteExecutionLimits, RewriteExecutionRequirements,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct ScanAccounting {
    pub(super) fields: usize,
    pub(super) work: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) scratch_bytes: usize,
}

pub(super) fn scan_report(
    source: &[u8],
    scan: ScanAccounting,
    options: DecodeOptions,
) -> Result<DecodeReport, DecodeError> {
    let allocations = scan
        .allocations
        .checked_add(BUFFA_LOGICAL_ALLOCATIONS)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Allocations {
                observed: usize::MAX,
                maximum: options.max_allocations,
            })
        })?;
    if allocations > options.max_allocations {
        return Err(DecodeError::limited(DecodeLimit::Allocations {
            observed: allocations,
            maximum: options.max_allocations,
        }));
    }
    let work_bytes = scan.work.checked_add(source.len()).ok_or_else(|| {
        DecodeError::limited(DecodeLimit::Work {
            observed: usize::MAX,
            maximum: options.max_work_bytes,
        })
    })?;
    if work_bytes > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    let scratch_bytes = scan
        .scratch_bytes
        .checked_add(source.len())
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    if scratch_bytes > options.max_scratch_bytes {
        return Err(DecodeError::limited(DecodeLimit::Scratch {
            observed: scratch_bytes,
            maximum: options.max_scratch_bytes,
        }));
    }
    Ok(DecodeReport {
        input_bytes: source.len(),
        fields: scan.fields,
        work_bytes,
        max_depth: scan.max_depth,
        allocations,
        retained_bytes: source.len(),
        scratch_bytes,
    })
}

pub(super) fn residual_options(
    options: DecodeOptions,
    consumed: DecodeReport,
) -> Result<DecodeOptions, DecodeError> {
    let fields = options
        .max_fields
        .checked_sub(consumed.fields)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Fields {
                observed: options.max_fields.saturating_add(1),
                maximum: options.max_fields,
            })
        })?;
    let work_bytes = options
        .max_work_bytes
        .checked_sub(consumed.work_bytes)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Work {
                observed: options.max_work_bytes.saturating_add(1),
                maximum: options.max_work_bytes,
            })
        })?;
    let allocations = options
        .max_allocations
        .checked_sub(consumed.allocations)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Allocations {
                observed: options.max_allocations.saturating_add(1),
                maximum: options.max_allocations,
            })
        })?;
    let scratch_bytes = options
        .max_scratch_bytes
        .checked_sub(consumed.scratch_bytes)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Scratch {
                observed: options.max_scratch_bytes.saturating_add(1),
                maximum: options.max_scratch_bytes,
            })
        })?;
    Ok(options
        .with_resource_limits(fields, work_bytes)
        .with_max_allocations(allocations)
        .with_max_scratch_bytes(scratch_bytes))
}

pub(super) fn combine_position_prepare_report(
    source_report: DecodeReport,
    measure: OutputMeasure,
    options: DecodeOptions,
) -> Result<DecodeReport, DecodeError> {
    let fields = source_report
        .fields
        .checked_add(measure.measurement_fields)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields,
            })
        })?;
    let work_bytes = source_report
        .work_bytes
        .checked_add(measure.measurement_work)
        .and_then(|value| value.checked_add(source_report.input_bytes))
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    let allocations = source_report
        .allocations
        .checked_add(measure.measurement_allocations)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Allocations {
                observed: usize::MAX,
                maximum: options.max_allocations,
            })
        })?;
    let scratch_bytes = source_report
        .scratch_bytes
        .checked_add(measure.measurement_scratch)
        .and_then(|value| value.checked_add(source_report.input_bytes))
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    let report = DecodeReport {
        input_bytes: source_report.input_bytes,
        fields,
        work_bytes,
        max_depth: source_report.max_depth.max(measure.max_depth),
        allocations,
        retained_bytes: source_report.retained_bytes,
        scratch_bytes,
    };
    check_decode_report_limits(report, options)?;
    Ok(report)
}

fn check_decode_report_limits(
    report: DecodeReport,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    for (observed, maximum, limit) in [
        (
            report.fields,
            options.max_fields,
            DecodeLimit::Fields {
                observed: report.fields,
                maximum: options.max_fields,
            },
        ),
        (
            report.work_bytes,
            options.max_work_bytes,
            DecodeLimit::Work {
                observed: report.work_bytes,
                maximum: options.max_work_bytes,
            },
        ),
        (
            report.allocations,
            options.max_allocations,
            DecodeLimit::Allocations {
                observed: report.allocations,
                maximum: options.max_allocations,
            },
        ),
        (
            report.scratch_bytes,
            options.max_scratch_bytes,
            DecodeLimit::Scratch {
                observed: report.scratch_bytes,
                maximum: options.max_scratch_bytes,
            },
        ),
        (
            report.retained_bytes,
            options.max_retained_bytes,
            DecodeLimit::Retained {
                observed: report.retained_bytes,
                maximum: options.max_retained_bytes,
            },
        ),
    ] {
        if observed > maximum {
            return Err(DecodeError::limited(limit));
        }
    }
    if report.max_depth > options.recursion_limit {
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: report.max_depth,
            maximum: options.recursion_limit,
        }));
    }
    Ok(())
}

pub(super) fn position_rewrite_requirements(
    source_bytes: usize,
    source_scan: ScanAccounting,
    output_measure: OutputMeasure,
    options: DecodeOptions,
    execute_allocations: usize,
) -> Result<RewriteExecutionRequirements, DecodeError> {
    let fields = source_scan
        .fields
        .checked_add(output_measure.fields)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields,
            })
        })?;
    let work_bytes = source_scan
        .work
        .checked_add(output_measure.work)
        .and_then(|value| value.checked_add(source_bytes))
        .and_then(|value| value.checked_add(output_measure.bytes))
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    let candidate_scratch = output_measure
        .scratch_bytes
        .checked_sub(output_measure.measurement_scratch)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    let scratch_bytes = source_scan
        .scratch_bytes
        .checked_add(candidate_scratch)
        .and_then(|value| value.checked_add(source_bytes))
        .and_then(|value| value.checked_add(output_measure.bytes))
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    let allocations = source_scan
        .allocations
        .checked_add(execute_allocations)
        .and_then(|value| value.checked_add(CANDIDATE_SCAN_ALLOCATIONS))
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Allocations {
                observed: usize::MAX,
                maximum: options.max_allocations,
            })
        })?;
    let retained_bytes = source_bytes
        .checked_add(output_measure.retained_bytes)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Retained {
                observed: usize::MAX,
                maximum: options.max_retained_bytes,
            })
        })?;
    let requirements = RewriteExecutionRequirements {
        output_bytes: output_measure.bytes,
        fields,
        work_bytes,
        max_depth: output_measure.max_depth,
        allocations,
        retained_bytes,
        scratch_bytes,
    };
    for (observed, maximum, limit) in [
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
            return Err(DecodeError::limited(limit));
        }
    }
    if requirements.max_depth > options.recursion_limit {
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: options.recursion_limit,
        }));
    }
    Ok(requirements)
}

pub(super) fn rewrite_requirements(
    source_bytes: usize,
    source_scan: ScanAccounting,
    output_measure: OutputMeasure,
    options: DecodeOptions,
    execute_allocations: usize,
) -> Result<RewriteExecutionRequirements, DecodeError> {
    let fields = source_scan
        .fields
        .checked_add(output_measure.fields)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields,
            })
        })?;
    // The source is parsed for admission, sizing, and emission.  The
    // candidate is emitted and then parsed again for exact readback.  Include
    // one Buffa pass for each side and the copied output bytes; these are
    // conservative logical work units, not CPU-instruction telemetry.
    let work_bytes = source_scan
        .work
        .checked_mul(3)
        .and_then(|value| value.checked_add(output_measure.work.checked_mul(2)?))
        .and_then(|value| value.checked_add(source_bytes))
        .and_then(|value| value.checked_add(output_measure.bytes))
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    let scratch_bytes = source_scan
        .scratch_bytes
        .checked_add(output_measure.scratch_bytes)
        .and_then(|value| value.checked_add(source_bytes))
        .and_then(|value| value.checked_add(output_measure.bytes))
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    let allocations = source_scan
        .allocations
        .checked_add(BUFFA_LOGICAL_ALLOCATIONS)
        .and_then(|value| value.checked_add(output_measure.allocations))
        .and_then(|value| value.checked_add(execute_allocations))
        .and_then(|value| value.checked_add(CANDIDATE_SCAN_ALLOCATIONS))
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Allocations {
                observed: usize::MAX,
                maximum: options.max_allocations,
            })
        })?;
    let retained_bytes = source_bytes
        .checked_add(output_measure.retained_bytes)
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Retained {
                observed: usize::MAX,
                maximum: options.max_retained_bytes,
            })
        })?;
    let requirements = RewriteExecutionRequirements {
        output_bytes: output_measure.bytes,
        fields,
        work_bytes,
        max_depth: output_measure.max_depth,
        allocations,
        retained_bytes,
        scratch_bytes,
    };
    for (observed, maximum, limit) in [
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
            return Err(DecodeError::limited(limit));
        }
    }
    Ok(requirements)
}

pub(super) fn check_limits(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    if requirements.output_bytes > limits.output_bytes {
        return Err(DecodeError::limited(DecodeLimit::Output {
            observed: requirements.output_bytes,
            maximum: limits.output_bytes,
        }));
    }
    if requirements.fields > limits.fields {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed: requirements.fields,
            maximum: limits.fields,
        }));
    }
    if requirements.work_bytes > limits.work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: requirements.work_bytes,
            maximum: limits.work_bytes,
        }));
    }
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: limits.max_depth,
        }));
    }
    if requirements.allocations > limits.allocations {
        return Err(DecodeError::limited(DecodeLimit::Allocations {
            observed: requirements.allocations,
            maximum: limits.allocations,
        }));
    }
    if requirements.retained_bytes > limits.retained_bytes {
        return Err(DecodeError::limited(DecodeLimit::Retained {
            observed: requirements.retained_bytes,
            maximum: limits.retained_bytes,
        }));
    }
    if requirements.scratch_bytes > limits.scratch_bytes {
        return Err(DecodeError::limited(DecodeLimit::Scratch {
            observed: requirements.scratch_bytes,
            maximum: limits.scratch_bytes,
        }));
    }
    Ok(())
}
