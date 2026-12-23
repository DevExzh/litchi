use super::{
    Accounting, BUFFA_LOGICAL_ALLOCATIONS, DecodeError, DecodeLimit, DecodeOptions, DecodeReport,
    MAX_RECURSION, RewriteExecutionLimits, RewriteExecutionRequirements, RewriteMeasure,
};

pub(super) fn finish_report(
    source: &[u8],
    accounting: Accounting,
    max_depth: u32,
    options: DecodeOptions,
) -> Result<DecodeReport, DecodeError> {
    let allocations = accounting
        .allocations
        .checked_add(BUFFA_LOGICAL_ALLOCATIONS)
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Allocations {
                observed: usize::MAX,
                maximum: options.max_allocations,
            })
        })?;
    let work_bytes = accounting
        .work_bytes
        .checked_add(source.len())
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    let scratch_bytes = accounting
        .scratch_bytes
        .checked_add(source.len())
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    let report = DecodeReport {
        input_bytes: source.len(),
        fields: accounting.fields,
        work_bytes,
        max_depth,
        allocations,
        retained_bytes: source.len(),
        scratch_bytes,
    };
    check_report_limits(report, options)?;
    Ok(report)
}

pub(super) fn check_report_limits(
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
            report.retained_bytes,
            options.max_retained_bytes,
            DecodeLimit::Retained {
                observed: report.retained_bytes,
                maximum: options.max_retained_bytes,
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
    ] {
        if observed > maximum {
            return Err(DecodeError::limit(limit));
        }
    }
    if report.max_depth > options.recursion_limit {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: report.max_depth,
            maximum: options.recursion_limit,
        }));
    }
    Ok(())
}

pub(super) fn check_requirements(
    requirements: RewriteExecutionRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if requirements.output_bytes > options.max_output_bytes {
        return Err(DecodeError::limit(DecodeLimit::Output {
            observed: requirements.output_bytes,
            maximum: options.max_output_bytes,
        }));
    }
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
    if requirements.output_bytes > limits.output_bytes {
        return Err(DecodeError::limit(DecodeLimit::Output {
            observed: requirements.output_bytes,
            maximum: limits.output_bytes,
        }));
    }
    for (observed, maximum, limit) in [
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

pub(super) fn residual_options(
    options: DecodeOptions,
    consumed: DecodeReport,
) -> Result<DecodeOptions, DecodeError> {
    let fields = options
        .max_fields
        .checked_sub(consumed.fields)
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Fields {
                observed: options.max_fields.saturating_add(1),
                maximum: options.max_fields,
            })
        })?;
    let work_bytes = options
        .max_work_bytes
        .checked_sub(consumed.work_bytes)
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Work {
                observed: options.max_work_bytes.saturating_add(1),
                maximum: options.max_work_bytes,
            })
        })?;
    let allocations = options
        .max_allocations
        .checked_sub(consumed.allocations)
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Allocations {
                observed: options.max_allocations.saturating_add(1),
                maximum: options.max_allocations,
            })
        })?;
    let scratch_bytes = options
        .max_scratch_bytes
        .checked_sub(consumed.scratch_bytes)
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Scratch {
                observed: options.max_scratch_bytes.saturating_add(1),
                maximum: options.max_scratch_bytes,
            })
        })?;
    Ok(options
        .with_resource_limits(fields, work_bytes)
        .with_max_allocations(allocations)
        .with_max_scratch_bytes(scratch_bytes))
}

pub(super) fn combine_prepare_report(
    source_report: DecodeReport,
    measure: RewriteMeasure,
    options: DecodeOptions,
) -> Result<DecodeReport, DecodeError> {
    let report = DecodeReport {
        input_bytes: source_report.input_bytes,
        fields: source_report
            .fields
            .checked_add(measure.measurement.fields)
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Fields {
                    observed: usize::MAX,
                    maximum: options.max_fields,
                })
            })?,
        work_bytes: source_report
            .work_bytes
            .checked_add(measure.measurement.work_bytes)
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Work {
                    observed: usize::MAX,
                    maximum: options.max_work_bytes,
                })
            })?,
        max_depth: source_report.max_depth.max(measure.measurement_depth),
        allocations: source_report
            .allocations
            .checked_add(measure.measurement.allocations)
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Allocations {
                    observed: usize::MAX,
                    maximum: options.max_allocations,
                })
            })?,
        retained_bytes: source_report.retained_bytes,
        scratch_bytes: source_report
            .scratch_bytes
            .checked_add(measure.measurement.scratch_bytes)
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Scratch {
                    observed: usize::MAX,
                    maximum: options.max_scratch_bytes,
                })
            })?,
    };
    check_report_limits(report, options)?;
    Ok(report)
}

pub(super) fn check_combined_requirements(
    prepare: DecodeReport,
    execution: RewriteExecutionRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let fields = prepare
        .fields
        .checked_add(execution.fields)
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields,
            })
        })?;
    let work_bytes = prepare
        .work_bytes
        .checked_add(execution.work_bytes)
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    let allocations = prepare
        .allocations
        .checked_add(execution.allocations)
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Allocations {
                observed: usize::MAX,
                maximum: options.max_allocations,
            })
        })?;
    let scratch_bytes = prepare
        .scratch_bytes
        .checked_add(execution.scratch_bytes)
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    let retained_bytes = prepare
        .retained_bytes
        .checked_add(execution.retained_bytes)
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Retained {
                observed: usize::MAX,
                maximum: options.max_retained_bytes,
            })
        })?;
    for (observed, maximum, limit) in [
        (
            fields,
            options.max_fields,
            DecodeLimit::Fields {
                observed: fields,
                maximum: options.max_fields,
            },
        ),
        (
            work_bytes,
            options.max_work_bytes,
            DecodeLimit::Work {
                observed: work_bytes,
                maximum: options.max_work_bytes,
            },
        ),
        (
            allocations,
            options.max_allocations,
            DecodeLimit::Allocations {
                observed: allocations,
                maximum: options.max_allocations,
            },
        ),
        (
            scratch_bytes,
            options.max_scratch_bytes,
            DecodeLimit::Scratch {
                observed: scratch_bytes,
                maximum: options.max_scratch_bytes,
            },
        ),
        (
            retained_bytes,
            options.max_retained_bytes,
            DecodeLimit::Retained {
                observed: retained_bytes,
                maximum: options.max_retained_bytes,
            },
        ),
    ] {
        if observed > maximum {
            return Err(DecodeError::limit(limit));
        }
    }
    if prepare.max_depth.max(execution.max_depth) > options.recursion_limit {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: prepare.max_depth.max(execution.max_depth),
            maximum: options.recursion_limit,
        }));
    }
    Ok(())
}

pub(super) fn validate_candidate_output_size(
    output_bytes: usize,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let hard_maximum = usize::try_from(buffa::MAX_MESSAGE_BYTES).unwrap_or(usize::MAX);
    if output_bytes > hard_maximum {
        return Err(DecodeError::limit(DecodeLimit::Output {
            observed: output_bytes,
            maximum: hard_maximum,
        }));
    }
    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::limit(DecodeLimit::Output {
            observed: output_bytes,
            maximum: options.max_output_bytes,
        }));
    }
    Ok(())
}

pub(super) fn validate_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    let hard_maximum = usize::try_from(buffa::MAX_MESSAGE_BYTES).unwrap_or(usize::MAX);
    if options.max_message_bytes > hard_maximum || source.len() > options.max_message_bytes {
        return Err(DecodeError::limit(DecodeLimit::Bytes {
            observed: source.len().max(options.max_message_bytes),
            maximum: hard_maximum.min(options.max_message_bytes),
        }));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: options.recursion_limit,
            maximum: MAX_RECURSION,
        }));
    }
    Ok(())
}
