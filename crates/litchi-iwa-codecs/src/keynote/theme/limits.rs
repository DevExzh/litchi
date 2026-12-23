use super::{
    DecodeError, DecodeLimit, DecodeOptions, MAX_AUTOMATIC_LIMIT, MAX_RECURSION_LIMIT,
    RewriteExecutionLimits, RewriteExecutionRequirements,
};

pub(super) fn ensure_requirements(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    check_limit(
        DecodeLimit::OutputBytes,
        requirements.output_bytes,
        limits.output_bytes,
    )?;
    check_limit(DecodeLimit::Fields, requirements.fields, limits.fields)?;
    check_limit(
        DecodeLimit::WorkBytes,
        requirements.work_bytes,
        limits.work_bytes,
    )?;
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError::resource(
            DecodeLimit::Nesting,
            requirements.max_depth as usize,
            limits.max_depth as usize,
        ));
    }
    check_limit(
        DecodeLimit::Allocations,
        requirements.allocations,
        limits.allocations,
    )?;
    check_limit(
        DecodeLimit::RetainedBytes,
        requirements.retained_bytes,
        limits.retained_bytes,
    )?;
    check_limit(
        DecodeLimit::ScratchBytes,
        requirements.scratch_bytes,
        limits.scratch_bytes,
    )
}

pub(super) fn admit_output(
    options: &DecodeOptions,
    output_bytes: usize,
    fields: usize,
    work: usize,
    allocations: usize,
    retained: usize,
    scratch: usize,
) -> Result<(), DecodeError> {
    check_limit(
        DecodeLimit::OutputBytes,
        output_bytes,
        options.max_output_bytes,
    )?;
    check_limit(DecodeLimit::Fields, fields, options.max_fields)?;
    check_limit(DecodeLimit::WorkBytes, work, options.max_work_bytes)?;
    check_limit(
        DecodeLimit::Allocations,
        allocations,
        options.max_allocations,
    )?;
    check_limit(
        DecodeLimit::RetainedBytes,
        retained,
        options.max_retained_bytes,
    )?;
    check_limit(
        DecodeLimit::ScratchBytes,
        scratch,
        options.max_scratch_bytes,
    )
}

pub(super) fn check_limit(
    limit: DecodeLimit,
    observed: usize,
    maximum: usize,
) -> Result<(), DecodeError> {
    if observed > maximum {
        return Err(DecodeError::resource(limit, observed, maximum));
    }
    Ok(())
}

pub(super) fn ensure_input(options: &DecodeOptions, input_bytes: usize) -> Result<(), DecodeError> {
    check_limit(
        DecodeLimit::InputBytes,
        input_bytes,
        options.max_message_bytes,
    )
}

pub(super) fn validate_options(options: DecodeOptions) -> Result<(), DecodeError> {
    if options.max_message_bytes > MAX_AUTOMATIC_LIMIT {
        return Err(DecodeError::resource(
            DecodeLimit::InputBytes,
            options.max_message_bytes,
            MAX_AUTOMATIC_LIMIT,
        ));
    }
    for (limit, value) in [
        (DecodeLimit::Fields, options.max_fields),
        (DecodeLimit::WorkBytes, options.max_work_bytes),
        (DecodeLimit::OutputBytes, options.max_output_bytes),
        (DecodeLimit::Allocations, options.max_allocations),
        (DecodeLimit::RetainedBytes, options.max_retained_bytes),
        (DecodeLimit::ScratchBytes, options.max_scratch_bytes),
        (
            DecodeLimit::TemplateReferences,
            options.max_template_references,
        ),
    ] {
        if value > MAX_AUTOMATIC_LIMIT {
            return Err(DecodeError::resource(limit, value, MAX_AUTOMATIC_LIMIT));
        }
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION_LIMIT {
        return Err(DecodeError::resource(
            DecodeLimit::Nesting,
            options.recursion_limit as usize,
            MAX_RECURSION_LIMIT as usize,
        ));
    }
    Ok(())
}

pub(super) fn checked_add(left: usize, right: usize, maximum: usize) -> Result<usize, DecodeError> {
    let value = left
        .checked_add(right)
        .ok_or_else(|| DecodeError::resource(DecodeLimit::OutputBytes, usize::MAX, maximum))?;
    check_limit(DecodeLimit::OutputBytes, value, maximum)?;
    Ok(value)
}
