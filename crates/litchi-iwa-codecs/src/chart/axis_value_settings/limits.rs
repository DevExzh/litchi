use super::{
    DecodeError, DecodeErrorKind, DecodeLimit, DecodeOptions, DecodeReport, MAX_AUTOMATIC_LIMIT,
    MAX_RECURSION_LIMIT, RewriteExecutionLimits, RewriteExecutionRequirements,
};

pub(super) fn validate_decode_input(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let hard_maximum = usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_error| {
        resource_error(DecodeLimit::Bytes {
            observed: options.max_message_bytes,
            maximum: finite_hard_message_limit(),
        })
    })?;
    if options.max_message_bytes > hard_maximum || source.len() > options.max_message_bytes {
        return Err(resource_error(DecodeLimit::Bytes {
            observed: source.len().max(options.max_message_bytes),
            maximum: hard_maximum.min(options.max_message_bytes),
        }));
    }
    if options.max_message_bytes > MAX_AUTOMATIC_LIMIT {
        return Err(resource_error(DecodeLimit::Bytes {
            observed: options.max_message_bytes,
            maximum: MAX_AUTOMATIC_LIMIT,
        }));
    }
    if source.len() > options.max_retained_bytes {
        return Err(resource_error(DecodeLimit::Retained {
            observed: source.len(),
            maximum: options.max_retained_bytes,
        }));
    }
    if options.max_fields > MAX_AUTOMATIC_LIMIT {
        return Err(resource_error(DecodeLimit::Fields {
            observed: options.max_fields,
            maximum: MAX_AUTOMATIC_LIMIT,
        }));
    }
    if options.max_work_bytes > MAX_AUTOMATIC_LIMIT {
        return Err(resource_error(DecodeLimit::Work {
            observed: options.max_work_bytes,
            maximum: MAX_AUTOMATIC_LIMIT,
        }));
    }
    if options.max_output_bytes > MAX_AUTOMATIC_LIMIT {
        return Err(resource_error(DecodeLimit::Output {
            observed: options.max_output_bytes,
            maximum: MAX_AUTOMATIC_LIMIT,
        }));
    }
    if options.max_allocations > MAX_AUTOMATIC_LIMIT {
        return Err(resource_error(DecodeLimit::Allocations {
            observed: options.max_allocations,
            maximum: MAX_AUTOMATIC_LIMIT,
        }));
    }
    if options.max_retained_bytes > MAX_AUTOMATIC_LIMIT {
        return Err(resource_error(DecodeLimit::Retained {
            observed: options.max_retained_bytes,
            maximum: MAX_AUTOMATIC_LIMIT,
        }));
    }
    if options.max_scratch_bytes > MAX_AUTOMATIC_LIMIT {
        return Err(resource_error(DecodeLimit::Scratch {
            observed: options.max_scratch_bytes,
            maximum: MAX_AUTOMATIC_LIMIT,
        }));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION_LIMIT {
        return Err(resource_error(DecodeLimit::Nesting {
            observed: options.recursion_limit,
            maximum: MAX_RECURSION_LIMIT,
        }));
    }
    Ok(())
}

pub(super) fn finite_hard_message_limit() -> usize {
    usize::try_from(buffa::MAX_MESSAGE_BYTES)
        .unwrap_or(MAX_AUTOMATIC_LIMIT)
        .min(MAX_AUTOMATIC_LIMIT)
}

pub(super) fn output_size_overflow() -> DecodeError {
    let maximum = finite_hard_message_limit();
    resource_error(DecodeLimit::Output {
        observed: maximum.checked_add(1).unwrap_or(maximum),
        maximum,
    })
}

pub(super) fn field_size_overflow(maximum: usize) -> DecodeError {
    let maximum = maximum.min(MAX_AUTOMATIC_LIMIT);
    field_limit_error(maximum.checked_add(1).unwrap_or(maximum), maximum)
}

pub(super) fn work_size_overflow(maximum: usize) -> DecodeError {
    let maximum = maximum.min(MAX_AUTOMATIC_LIMIT);
    work_limit_error(maximum.checked_add(1).unwrap_or(maximum), maximum)
}

pub(super) fn retained_size_overflow(maximum: usize) -> DecodeError {
    let maximum = maximum.min(MAX_AUTOMATIC_LIMIT);
    resource_error(DecodeLimit::Retained {
        observed: maximum.checked_add(1).unwrap_or(maximum),
        maximum,
    })
}

pub(super) fn check_decode_report_limits(
    report: DecodeReport,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if report.allocations > options.max_allocations {
        return Err(resource_error(DecodeLimit::Allocations {
            observed: report.allocations,
            maximum: options.max_allocations,
        }));
    }
    if report.retained_bytes > options.max_retained_bytes {
        return Err(resource_error(DecodeLimit::Retained {
            observed: report.retained_bytes,
            maximum: options.max_retained_bytes,
        }));
    }
    if report.scratch_bytes > options.max_scratch_bytes {
        return Err(resource_error(DecodeLimit::Scratch {
            observed: report.scratch_bytes,
            maximum: options.max_scratch_bytes,
        }));
    }
    Ok(())
}

pub(super) fn resource_error(limit: DecodeLimit) -> DecodeError {
    DecodeError {
        kind: DecodeErrorKind::Resource(limit),
    }
}

fn field_limit_error(observed: usize, maximum: usize) -> DecodeError {
    resource_error(DecodeLimit::Fields { observed, maximum })
}

fn work_limit_error(observed: usize, maximum: usize) -> DecodeError {
    resource_error(DecodeLimit::Work { observed, maximum })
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
            return Err(resource_error(limit));
        }
    }
    if requirements.max_depth > limits.max_depth {
        return Err(resource_error(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: limits.max_depth,
        }));
    }
    Ok(())
}

pub(super) fn checked_scale(value: usize, factor: usize) -> Option<usize> {
    value.checked_mul(factor)
}

#[derive(Debug)]
pub(super) struct Budget {
    pub(super) source_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) options: DecodeOptions,
}

impl Budget {
    pub(super) const fn new(source: &[u8], options: DecodeOptions) -> Self {
        Self {
            source_bytes: source.len(),
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            options,
        }
    }

    pub(super) fn field(&mut self) -> Result<(), DecodeError> {
        let observed = self
            .fields
            .checked_add(1)
            .ok_or_else(|| field_size_overflow(self.options.max_fields))?;
        if observed > self.options.max_fields {
            return Err(field_limit_error(observed, self.options.max_fields));
        }
        self.fields = observed;
        Ok(())
    }

    pub(super) fn message(&mut self, bytes: usize, depth: u32) -> Result<(), DecodeError> {
        self.observe_depth(depth)?;
        let cost = bytes
            .checked_mul(2)
            .ok_or_else(|| work_size_overflow(self.options.max_work_bytes))?;
        self.charge_work(cost)
    }

    pub(super) fn buffa(&mut self, bytes: usize) -> Result<(), DecodeError> {
        self.charge_work(bytes)
    }

    fn charge_work(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self
            .work_bytes
            .checked_add(amount)
            .ok_or_else(|| work_size_overflow(self.options.max_work_bytes))?;
        if observed > self.options.max_work_bytes {
            return Err(work_limit_error(observed, self.options.max_work_bytes));
        }
        self.work_bytes = observed;
        Ok(())
    }

    pub(super) fn observe_depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        if depth > self.options.recursion_limit {
            return Err(resource_error(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.recursion_limit,
            }));
        }
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }

    pub(super) const fn report(&self) -> DecodeReport {
        DecodeReport {
            source_bytes: self.source_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            allocations: 0,
            retained_bytes: self.source_bytes,
            scratch_bytes: 0,
        }
    }
}
