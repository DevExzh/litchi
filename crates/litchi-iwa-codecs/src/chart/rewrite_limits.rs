#![expect(
    clippy::duplicate_mod,
    reason = "Arrangement and legend rewrites use distinct report and limit types."
)]

use super::{
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, RewriteExecutionLimits,
    RewriteExecutionRequirements,
};

pub(super) fn check_decode_report_limits(
    report: DecodeReport,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if report.retained_bytes > options.max_retained_bytes {
        return Err(DecodeError::resource(DecodeLimit::Retained {
            observed: report.retained_bytes,
            maximum: options.max_retained_bytes,
        }));
    }
    Ok(())
}

pub(super) fn check_option_execution_limits(
    requirements: RewriteExecutionRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    check_execution_limits(
        requirements,
        RewriteExecutionLimits {
            output_bytes: options.max_output_bytes,
            fields: options.max_fields,
            work_bytes: options.max_work_bytes,
            max_depth: options.recursion_limit,
            allocations: options.max_allocations,
            retained_bytes: options.max_retained_bytes,
            scratch_bytes: options.max_scratch_bytes,
        },
    )
}

pub(super) fn check_execution_limits(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    let checks = [
        (
            requirements.output_bytes,
            limits.output_bytes,
            DecodeLimit::Output {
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
    ];
    for (observed, maximum, limit) in checks {
        if observed > maximum {
            return Err(DecodeError::resource(limit));
        }
    }
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError::resource(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: limits.max_depth,
        }));
    }
    Ok(())
}

pub(super) fn field_size_overflow(maximum: usize) -> DecodeError {
    DecodeError::resource(DecodeLimit::Fields {
        observed: maximum.saturating_add(1),
        maximum,
    })
}

pub(super) fn work_size_overflow(maximum: usize) -> DecodeError {
    DecodeError::resource(DecodeLimit::Work {
        observed: maximum.saturating_add(1),
        maximum,
    })
}

pub(super) fn output_size_overflow(maximum: usize) -> DecodeError {
    DecodeError::resource(DecodeLimit::Output {
        observed: maximum.saturating_add(1),
        maximum,
    })
}

pub(super) fn retained_size_overflow(maximum: usize) -> DecodeError {
    DecodeError::resource(DecodeLimit::Retained {
        observed: maximum.saturating_add(1),
        maximum,
    })
}
