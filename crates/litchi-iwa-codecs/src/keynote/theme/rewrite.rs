use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, Patch, Replacement, RewritePlan,
    THEME_DEFAULT_TEMPLATE_FIELD, THEME_DEFAULT_TEMPLATE_GUESS_FIELD,
    THEME_DEFAULT_TEMPLATE_REFERENCE_FIELD, THEME_LIVE_VIDEO_FIELD, THEME_SUPER_FIELD,
    THEME_TEMPLATES_FIELD, THEME_UUID_FIELD, ThemeArchiveSnapshot, ThemeArchiveWrite,
    ThemeReferenceSnapshot, absent_replacements, admit_output, append_length_delimited,
    append_reference_field, append_varint_field, check_limit, decode_theme_archive,
    decode_theme_archive_with_report, ensure_requirements, measure_rewrite, next_field,
    raw_template_for_desired, replacement_for_field,
};

/// Exact aggregate costs charged by a source-preserving rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    pub(super) input_bytes: usize,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
    changed: bool,
}

impl RewriteReport {
    /// Input source bytes.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Candidate output bytes.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Aggregate field visits charged before allocation.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate work bytes charged before allocation.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum nested depth required by the transaction.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Logical output allocations.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source and output bytes retained together.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Candidate staging bytes.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Whether the candidate differs byte-for-byte from the source.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }
}

/// Exact finite requirements computed before a rewrite allocation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    /// Candidate output bytes.
    pub output_bytes: usize,
    /// Aggregate field visits across source, emission, and readback charges.
    pub fields: usize,
    /// Aggregate work bytes charged before execution.
    pub work_bytes: usize,
    /// Maximum nested protobuf depth.
    pub max_depth: u32,
    /// Logical output allocations.
    pub allocations: usize,
    /// Source and candidate bytes retained together.
    pub retained_bytes: usize,
    /// Candidate staging bytes.
    pub scratch_bytes: usize,
}

impl RewriteExecutionRequirements {
    /// Convert requirements to exact execution limits.
    #[must_use]
    pub const fn exact(self) -> RewriteExecutionLimits {
        RewriteExecutionLimits {
            output_bytes: self.output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            allocations: self.allocations,
            retained_bytes: self.retained_bytes,
            scratch_bytes: self.scratch_bytes,
        }
    }
}

/// Caller ceilings checked before the candidate `Vec` is allocated.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    /// Candidate output bytes.
    pub output_bytes: usize,
    /// Aggregate field visits.
    pub fields: usize,
    /// Aggregate work bytes.
    pub work_bytes: usize,
    /// Maximum nested protobuf depth.
    pub max_depth: u32,
    /// Logical output allocations.
    pub allocations: usize,
    /// Source and candidate bytes retained together.
    pub retained_bytes: usize,
    /// Candidate staging bytes.
    pub scratch_bytes: usize,
}

impl RewriteExecutionLimits {
    /// Convert exact requirements to exact limits.
    #[must_use]
    pub const fn exact(requirements: RewriteExecutionRequirements) -> Self {
        requirements.exact()
    }

    /// Replace the output-byte ceiling.
    #[must_use]
    pub const fn with_output_bytes(mut self, value: usize) -> Self {
        self.output_bytes = value;
        self
    }

    /// Replace the field ceiling.
    #[must_use]
    pub const fn with_fields(mut self, value: usize) -> Self {
        self.fields = value;
        self
    }

    /// Replace the work-byte ceiling.
    #[must_use]
    pub const fn with_work_bytes(mut self, value: usize) -> Self {
        self.work_bytes = value;
        self
    }

    /// Replace the maximum-depth ceiling.
    #[must_use]
    pub const fn with_max_depth(mut self, value: u32) -> Self {
        self.max_depth = value;
        self
    }

    /// Replace the allocation ceiling.
    #[must_use]
    pub const fn with_allocations(mut self, value: usize) -> Self {
        self.allocations = value;
        self
    }

    /// Replace the retained-byte ceiling.
    #[must_use]
    pub const fn with_retained_bytes(mut self, value: usize) -> Self {
        self.retained_bytes = value;
        self
    }

    /// Replace the scratch-byte ceiling.
    #[must_use]
    pub const fn with_scratch_bytes(mut self, value: usize) -> Self {
        self.scratch_bytes = value;
        self
    }
}

/// Candidate bytes plus exact rewrite accounting.
#[derive(Debug, PartialEq, Eq)]
pub struct RewriteOutput {
    pub(super) bytes: Vec<u8>,
    pub(super) report: RewriteReport,
}

impl RewriteOutput {
    /// Borrow candidate bytes.
    #[must_use]
    pub fn bytes(&self) -> &[u8] {
        &self.bytes
    }

    /// Consume the output and return candidate bytes.
    #[must_use]
    pub fn into_bytes(self) -> Vec<u8> {
        self.bytes
    }

    /// Return exact rewrite accounting.
    #[must_use]
    pub const fn report(&self) -> RewriteReport {
        self.report
    }
}

/// Prepared source-preserving rewrite. No candidate allocation occurs until
/// [`PreparedThemeArchiveRewrite::execute`] admits the exact limits.
#[derive(Debug)]
pub struct PreparedThemeArchiveRewrite<'source, 'write> {
    pub(super) source: &'source [u8],
    pub(super) write: ThemeArchiveWrite<'write>,
    before: ThemeArchiveSnapshot<'source>,
    plan: RewritePlan,
    pub(super) requirements: RewriteExecutionRequirements,
}

impl<'source, 'write> PreparedThemeArchiveRewrite<'source, 'write> {
    /// Return exact requirements computed before output allocation.
    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Execute the prepared rewrite after checking every caller ceiling.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        ensure_requirements(self.requirements, limits)?;
        let mut output = Vec::new();
        output
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_| DecodeError::allocation(self.requirements.output_bytes))?;
        let emit_options = DecodeOptions::new(
            self.source.len().max(1),
            self.requirements.fields,
            self.requirements.work_bytes,
            self.requirements.max_depth.max(1),
        );
        emit_rewrite(self.source, self.write, &mut output, emit_options)?;
        if output.len() != self.plan.output_len {
            return Err(DecodeError::invalid(
                "Keynote theme rewrite size precharge disagreed with emission",
            ));
        }
        let candidate_options = DecodeOptions::new(
            output.len().max(1),
            self.requirements.fields,
            self.requirements.work_bytes,
            self.requirements.max_depth.max(1),
        )
        .with_max_output_bytes(self.requirements.output_bytes)
        .with_max_allocations(0)
        .with_max_retained_bytes(self.requirements.retained_bytes)
        .with_max_scratch_bytes(0)
        .with_max_template_references(self.requirements.fields);
        let after = decode_theme_archive(&output, candidate_options)?;
        if !same_selected_fields(self.before, after, self.write) {
            return Err(DecodeError::projection());
        }
        let report = RewriteReport {
            input_bytes: self.source.len(),
            output_bytes: output.len(),
            fields: self.requirements.fields,
            work_bytes: self.requirements.work_bytes,
            max_depth: self.requirements.max_depth,
            allocations: self.requirements.allocations,
            retained_bytes: self.requirements.retained_bytes,
            scratch_bytes: self.requirements.scratch_bytes,
            changed: output.as_slice() != self.source,
        };
        Ok(RewriteOutput {
            bytes: output,
            report,
        })
    }
}

/// Rewrite selected outer fields while copying all unselected source spans.
pub fn rewrite_theme_archive(
    source: &[u8],
    write: ThemeArchiveWrite<'_>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let prepared = prepare_theme_archive_rewrite(source, write, options)?;
    let requirements = prepared.execution_requirements();
    Ok(prepared
        .execute(RewriteExecutionLimits::exact(requirements))?
        .into_bytes())
}

/// Prepare a source-preserving rewrite and compute all execution requirements
/// before a candidate buffer is allocated.
pub fn prepare_theme_archive_rewrite<'source, 'write>(
    source: &'source [u8],
    write: ThemeArchiveWrite<'write>,
    options: DecodeOptions,
) -> Result<PreparedThemeArchiveRewrite<'source, 'write>, DecodeError> {
    let (before, decode_report) = decode_theme_archive_with_report(source, options)?;
    validate_write(&write, options)?;
    let plan = measure_rewrite(source, write, options)?;

    let candidate_fields = plan.output_fields.checked_mul(3).ok_or_else(|| {
        DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
    })?;
    let comparison_fields = plan
        .source_fields
        .checked_add(plan.output_fields)
        .ok_or_else(|| {
            DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
        })?;
    let fields = decode_report
        .fields()
        .checked_add(plan.source_fields)
        .and_then(|value| value.checked_add(plan.source_fields))
        .and_then(|value| value.checked_add(plan.output_fields))
        .and_then(|value| value.checked_add(candidate_fields))
        .and_then(|value| value.checked_add(comparison_fields))
        .ok_or_else(|| {
            DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
        })?;
    let candidate_work = plan
        .output_len
        .checked_mul(3)
        .and_then(|value| {
            plan.output_template_payload_bytes
                .checked_mul(2)
                .and_then(|amount| value.checked_add(amount))
        })
        .and_then(|value| {
            plan.output_selected_nested_bytes
                .checked_mul(2)
                .and_then(|amount| value.checked_add(amount))
        })
        .ok_or_else(|| {
            DecodeError::resource(DecodeLimit::WorkBytes, usize::MAX, options.max_work_bytes)
        })?;
    let comparison_work = source
        .len()
        .checked_add(plan.source_template_payload_bytes)
        .and_then(|value| {
            plan.output_len
                .checked_add(plan.output_template_payload_bytes)
                .and_then(|amount| value.checked_add(amount))
        })
        .ok_or_else(|| {
            DecodeError::resource(DecodeLimit::WorkBytes, usize::MAX, options.max_work_bytes)
        })?;
    let work = decode_report
        .work_bytes()
        .checked_add(source.len())
        .and_then(|value| value.checked_add(source.len()))
        .and_then(|value| value.checked_add(plan.output_len))
        .and_then(|value| value.checked_add(plan.output_fields))
        .and_then(|value| value.checked_add(candidate_work))
        .and_then(|value| value.checked_add(comparison_work))
        .ok_or_else(|| {
            DecodeError::resource(DecodeLimit::WorkBytes, usize::MAX, options.max_work_bytes)
        })?;
    let retained = source.len().checked_add(plan.output_len).ok_or_else(|| {
        DecodeError::resource(
            DecodeLimit::RetainedBytes,
            usize::MAX,
            options.max_retained_bytes,
        )
    })?;
    let candidate_depth =
        if plan.output_template_payload_bytes != 0 || plan.output_selected_nested_bytes != 0 {
            2
        } else {
            1
        };
    let max_depth = decode_report.max_depth().max(candidate_depth);
    if options.recursion_limit < max_depth {
        return Err(DecodeError::resource(
            DecodeLimit::Nesting,
            max_depth as usize,
            options.recursion_limit as usize,
        ));
    }
    admit_output(
        &options,
        plan.output_len,
        fields,
        work,
        1,
        retained,
        plan.output_len,
    )?;

    Ok(PreparedThemeArchiveRewrite {
        source,
        write,
        before,
        plan,
        requirements: RewriteExecutionRequirements {
            output_bytes: plan.output_len,
            fields,
            work_bytes: work,
            max_depth,
            allocations: 1,
            retained_bytes: retained,
            scratch_bytes: plan.output_len,
        },
    })
}

/// Rewrite selected outer fields and return the precharged transaction report.
pub fn rewrite_theme_archive_with_report(
    source: &[u8],
    write: ThemeArchiveWrite<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let prepared = prepare_theme_archive_rewrite(source, write, options)?;
    let requirements = prepared.execution_requirements();
    let output = prepared.execute(RewriteExecutionLimits::exact(requirements))?;
    let report = output.report();
    Ok((output.into_bytes(), report))
}

fn validate_write(
    write: &ThemeArchiveWrite<'_>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if let Patch::Replace(payload) = write.super_bytes {
        check_limit(
            DecodeLimit::OutputBytes,
            payload.len(),
            options.max_output_bytes,
        )?;
    }
    if let Some(templates) = write.templates {
        validate_reference_slice(templates, options)?;
    }
    for reference in [
        write.default_template_slide_node,
        write.default_template_slide_node_reference,
        write.live_video_source_collection,
    ] {
        if let Patch::Replace(reference) = reference {
            validate_reference_identifier(reference)?;
        }
    }
    if (write
        .templates
        .is_some_and(|templates| !templates.is_empty())
        || matches!(write.default_template_slide_node, Patch::Replace(_))
        || matches!(
            write.default_template_slide_node_reference,
            Patch::Replace(_)
        )
        || matches!(write.live_video_source_collection, Patch::Replace(_)))
        && options.recursion_limit < 2
    {
        return Err(DecodeError::resource(
            DecodeLimit::Nesting,
            2,
            options.recursion_limit as usize,
        ));
    }
    Ok(())
}

pub(super) fn validate_reference_slice(
    references: &[ThemeReferenceSnapshot],
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    for reference in references {
        validate_reference_identifier(*reference)?;
    }
    check_limit(
        DecodeLimit::TemplateReferences,
        references.len(),
        options.max_template_references,
    )?;
    // Each template emits an outer length-delimited field and at least its
    // required identifier field (four encoded bytes). Construction and
    // candidate replay visit at least eight fields and consume at least 22
    // work bytes per template. Admit this width before
    // measurement traverses caller-owned records, even when the independent
    // template-count ceiling is generous.
    let minimum_fields = references.len().checked_mul(8).ok_or_else(|| {
        DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
    })?;
    check_limit(DecodeLimit::Fields, minimum_fields, options.max_fields)?;
    let minimum_bytes = references.len().checked_mul(4).ok_or_else(|| {
        DecodeError::resource(
            DecodeLimit::OutputBytes,
            usize::MAX,
            options.max_output_bytes,
        )
    })?;
    check_limit(
        DecodeLimit::OutputBytes,
        minimum_bytes,
        options.max_output_bytes,
    )?;
    check_limit(
        DecodeLimit::RetainedBytes,
        minimum_bytes,
        options.max_retained_bytes,
    )?;
    check_limit(
        DecodeLimit::ScratchBytes,
        minimum_bytes,
        options.max_scratch_bytes,
    )?;
    let minimum_work = references.len().checked_mul(22).ok_or_else(|| {
        DecodeError::resource(DecodeLimit::WorkBytes, usize::MAX, options.max_work_bytes)
    })?;
    check_limit(DecodeLimit::WorkBytes, minimum_work, options.max_work_bytes)?;
    if !references.is_empty() {
        check_limit(DecodeLimit::Nesting, 2, options.recursion_limit as usize)?;
    }
    Ok(())
}

pub(super) fn validate_reference_identifier(
    reference: ThemeReferenceSnapshot,
) -> Result<(), DecodeError> {
    if reference.identifier == 0 {
        return Err(DecodeError::invalid(
            "TSP.Reference.identifier must be non-zero",
        ));
    }
    Ok(())
}

fn emit_rewrite(
    source: &[u8],
    write: ThemeArchiveWrite<'_>,
    output: &mut Vec<u8>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let mut cursor = 0usize;
    let mut seen_templates = false;
    let mut seen = [false; 6];
    let mut budget = Budget::new(options);
    while let Some(field) = next_field(source, &mut cursor, 1, &mut budget)? {
        if field.number == THEME_TEMPLATES_FIELD {
            if let Some(templates) = write.templates {
                if seen_templates {
                    continue;
                }
                seen_templates = true;
                for (index, reference) in templates.iter().copied().enumerate() {
                    if let Some(raw) = raw_template_for_desired(source, templates, index, None)? {
                        output.extend_from_slice(raw);
                    } else {
                        append_reference_field(output, THEME_TEMPLATES_FIELD, reference);
                    }
                }
                continue;
            }
        }
        if let Some(replacement) = replacement_for_field(write, field.number) {
            let index = selected_index(field.number).unwrap_or(0);
            if seen[index] {
                continue;
            }
            seen[index] = true;
            append_replacement(output, field.number, replacement, field.raw)?;
        } else {
            output.extend_from_slice(field.raw);
        }
    }
    if let Some(templates) = write.templates {
        if !seen_templates {
            for (index, reference) in templates.iter().copied().enumerate() {
                if let Some(raw) = raw_template_for_desired(source, templates, index, None)? {
                    output.extend_from_slice(raw);
                } else {
                    append_reference_field(output, THEME_TEMPLATES_FIELD, reference);
                }
            }
        }
    }
    for (field_number, replacement) in absent_replacements(write, &seen) {
        append_absent_replacement(output, field_number, replacement);
    }
    Ok(())
}

fn append_replacement(
    output: &mut Vec<u8>,
    field_number: u32,
    replacement: Replacement<'_>,
    raw: &[u8],
) -> Result<(), DecodeError> {
    match replacement {
        Replacement::Bytes(Patch::Preserve) => output.extend_from_slice(raw),
        Replacement::Bytes(Patch::Clear) => {},
        Replacement::Bytes(Patch::Replace(payload)) => {
            append_length_delimited(output, field_number, payload)
        },
        Replacement::Reference(Patch::Preserve) => output.extend_from_slice(raw),
        Replacement::Reference(Patch::Clear) => {},
        Replacement::Reference(Patch::Replace(reference)) => {
            append_reference_field(output, field_number, reference)
        },
        Replacement::Bool(Patch::Preserve) => output.extend_from_slice(raw),
        Replacement::Bool(Patch::Clear) => {},
        Replacement::Bool(Patch::Replace(value)) => {
            append_varint_field(output, field_number, u64::from(value))
        },
    }
    Ok(())
}

fn append_absent_replacement(
    output: &mut Vec<u8>,
    field_number: u32,
    replacement: Replacement<'_>,
) {
    match replacement {
        Replacement::Bytes(Patch::Replace(payload)) => {
            append_length_delimited(output, field_number, payload)
        },
        Replacement::Reference(Patch::Replace(reference)) => {
            append_reference_field(output, field_number, reference)
        },
        Replacement::Bool(Patch::Replace(value)) => {
            append_varint_field(output, field_number, u64::from(value))
        },
        _ => {},
    }
}

fn same_selected_fields(
    before: ThemeArchiveSnapshot<'_>,
    after: ThemeArchiveSnapshot<'_>,
    write: ThemeArchiveWrite<'_>,
) -> bool {
    if !same_bytes_patch(before.super_bytes(), after.super_bytes(), write.super_bytes)
        || !same_string_patch(before.uuid(), after.uuid(), write.uuid)
        || !same_reference_patch(
            before.default_template_slide_node(),
            after.default_template_slide_node(),
            write.default_template_slide_node,
        )
        || !same_reference_patch(
            before.default_template_slide_node_reference(),
            after.default_template_slide_node_reference(),
            write.default_template_slide_node_reference,
        )
        || !same_bool_patch(
            before.default_template_slide_node_is_our_best_guess(),
            after.default_template_slide_node_is_our_best_guess(),
            write.default_template_slide_node_is_our_best_guess,
        )
        || !same_reference_patch(
            before.live_video_source_collection(),
            after.live_video_source_collection(),
            write.live_video_source_collection,
        )
    {
        return false;
    }
    if let Some(expected) = write.templates {
        let mut actual = after.templates();
        for reference in expected {
            if actual.next() != Some(*reference) {
                return false;
            }
        }
        actual.next().is_none()
    } else {
        let mut left = before.templates();
        let mut right = after.templates();
        loop {
            let left_value = left.next();
            let right_value = right.next();
            if left_value != right_value {
                return false;
            }
            if left_value.is_none() {
                return true;
            }
        }
    }
}

fn same_bytes_patch(before: &[u8], after: &[u8], patch: Patch<&[u8]>) -> bool {
    match patch {
        Patch::Preserve => before == after,
        Patch::Clear => false,
        Patch::Replace(value) => after == value,
    }
}

fn same_string_patch(before: Option<&str>, after: Option<&str>, patch: Patch<&str>) -> bool {
    match patch {
        Patch::Preserve => before == after,
        Patch::Clear => after.is_none(),
        Patch::Replace(value) => after == Some(value),
    }
}

fn same_reference_patch(
    before: Option<ThemeReferenceSnapshot>,
    after: Option<ThemeReferenceSnapshot>,
    patch: Patch<ThemeReferenceSnapshot>,
) -> bool {
    match patch {
        Patch::Preserve => before == after,
        Patch::Clear => after.is_none(),
        Patch::Replace(value) => after == Some(value),
    }
}

fn same_bool_patch(before: Option<bool>, after: Option<bool>, patch: Patch<bool>) -> bool {
    match patch {
        Patch::Preserve => before == after,
        Patch::Clear => after.is_none(),
        Patch::Replace(value) => after == Some(value),
    }
}

pub(super) fn selected_index(field_number: u32) -> Option<usize> {
    match field_number {
        THEME_SUPER_FIELD => Some(0),
        THEME_UUID_FIELD => Some(1),
        THEME_DEFAULT_TEMPLATE_FIELD => Some(2),
        THEME_DEFAULT_TEMPLATE_REFERENCE_FIELD => Some(3),
        THEME_DEFAULT_TEMPLATE_GUESS_FIELD => Some(4),
        THEME_LIVE_VIDEO_FIELD => Some(5),
        _ => None,
    }
}
