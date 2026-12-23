use super::{
    AnnotationAuthorStorageSnapshot, AuthorReferenceSnapshot, Budget, DecodeError, DecodeLimit,
    DecodeOptions, DecodeReport, REFERENCE_IDENTIFIER_FIELD, STORAGE_AUTHOR_FIELD,
    decode_annotation_author_storage_with_report, decode_storage_strict, length_field_len,
    parity_storage, reserve_push, varint_field_len,
};

/// One source-order storage reference rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum AnnotationAuthorStorageRewrite {
    /// Append one canonical `TSP.Reference` after all source fields.
    Append { identifier: u64 },
    /// Remove one source-order reference after checking its current identity.
    Remove {
        ordinal: usize,
        expected_identifier: u64,
    },
}

/// Concise neutral spelling for one storage rewrite.
pub type AuthorStorageRewrite = AnnotationAuthorStorageRewrite;

impl AnnotationAuthorStorageRewrite {
    #[must_use]
    pub const fn append(identifier: u64) -> Self {
        Self::Append { identifier }
    }

    #[must_use]
    pub const fn remove(ordinal: usize, expected_identifier: u64) -> Self {
        Self::Remove {
            ordinal,
            expected_identifier,
        }
    }
}

/// Resource reservation replayed before a storage rewrite allocation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    input_bytes: usize,
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    allocations: usize,
    scratch_bytes: usize,
    retained_bytes: usize,
}

impl RewriteExecutionRequirements {
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }
    #[must_use]
    pub const fn references(self) -> usize {
        self.references
    }
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    #[must_use]
    pub const fn exact(self) -> RewriteExecutionLimits {
        RewriteExecutionLimits {
            input_bytes: self.input_bytes,
            output_bytes: self.output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            references: self.references,
            allocations: self.allocations,
            scratch_bytes: self.scratch_bytes,
            retained_bytes: self.retained_bytes,
        }
    }

    #[must_use]
    pub const fn exact_limits(self) -> RewriteExecutionLimits {
        self.exact()
    }
}

/// Caller-provided storage rewrite ceilings.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    pub input_bytes: usize,
    pub output_bytes: usize,
    pub fields: usize,
    pub work_bytes: usize,
    pub max_depth: u32,
    pub references: usize,
    pub allocations: usize,
    pub scratch_bytes: usize,
    pub retained_bytes: usize,
}

impl RewriteExecutionLimits {
    #[must_use]
    pub const fn unrestricted() -> Self {
        Self {
            input_bytes: usize::MAX,
            output_bytes: usize::MAX,
            fields: usize::MAX,
            work_bytes: usize::MAX,
            max_depth: u32::MAX,
            references: usize::MAX,
            allocations: usize::MAX,
            scratch_bytes: usize::MAX,
            retained_bytes: usize::MAX,
        }
    }
}

/// Exact accounting returned after a storage rewrite executes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    source: DecodeReport,
    result: DecodeReport,
    requirements: RewriteExecutionRequirements,
    changed: bool,
}

impl RewriteReport {
    #[must_use]
    pub const fn source(self) -> DecodeReport {
        self.source
    }
    #[must_use]
    pub const fn result(self) -> DecodeReport {
        self.result
    }
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.requirements.input_bytes
    }
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.requirements.output_bytes
    }
    #[must_use]
    pub const fn fields(self) -> usize {
        self.requirements.fields
    }
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.requirements.work_bytes
    }
    #[must_use]
    pub const fn references(self) -> usize {
        self.requirements.references
    }
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.requirements.allocations
    }
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.requirements.scratch_bytes
    }
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.requirements.retained_bytes
    }
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }
}

/// Prepared source-bound author-storage rewrite.
#[derive(Debug, Clone, Copy)]
pub struct PreparedAnnotationAuthorStorageRewrite<'source> {
    source: &'source [u8],
    options: DecodeOptions,
    edit: AnnotationAuthorStorageRewrite,
    removed_range: Option<(usize, usize)>,
    requirements: RewriteExecutionRequirements,
    source_report: DecodeReport,
}

impl<'source> PreparedAnnotationAuthorStorageRewrite<'source> {
    #[must_use]
    pub const fn requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Execute only after the caller has replayed the prepared limits.
    pub fn execute(
        self,
        limits: RewriteExecutionLimits,
    ) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
        check_rewrite_limits(self.requirements, limits)?;
        let mut output = Vec::new();
        output
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_error| {
                DecodeError::resource(DecodeLimit::Allocations {
                    observed: self.requirements.allocations,
                    maximum: limits.allocations,
                })
            })?;
        match self.removed_range {
            Some((start, end)) => {
                output.extend_from_slice(&self.source[..start]);
                output.extend_from_slice(&self.source[end..]);
            },
            None => {
                output.extend_from_slice(self.source);
                let identifier = match self.edit {
                    AnnotationAuthorStorageRewrite::Append { identifier } => identifier,
                    AnnotationAuthorStorageRewrite::Remove { .. } => {
                        return Err(DecodeError::invalid());
                    },
                };
                append_reference_field(&mut output, identifier)?;
            },
        }
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::invalid());
        }
        let changed = self.source != output;
        let candidate_options = self
            .options
            .with_max_message_bytes(self.options.max_message_bytes.max(output.len()));
        let (candidate, result) =
            decode_annotation_author_storage_with_report(&output, candidate_options)?;
        let expected = expected_storage_after(
            self.source,
            self.edit,
            self.removed_range,
            candidate_options,
        )?;
        if candidate != expected {
            return Err(DecodeError::invalid());
        }
        Ok((
            output,
            RewriteReport {
                source: self.source_report,
                result,
                requirements: self.requirements,
                changed,
            },
        ))
    }
}

/// Prepare a bounded storage append/remove without allocating candidate bytes.
pub fn prepare_annotation_author_storage_rewrite<'source>(
    source: &'source [u8],
    edit: AnnotationAuthorStorageRewrite,
    options: DecodeOptions,
) -> Result<PreparedAnnotationAuthorStorageRewrite<'source>, DecodeError> {
    if matches!(edit, AnnotationAuthorStorageRewrite::Append { identifier } if identifier == 0) {
        return Err(DecodeError::invalid());
    }
    let mut budget = Budget::new(source, options)?;
    let (snapshot, fields) = decode_storage_strict(source, &mut budget, 1)?;
    parity_storage(source, &snapshot, &mut budget)?;
    let references = snapshot.author_refs.len();
    let removed_range = match edit {
        AnnotationAuthorStorageRewrite::Append { .. } => None,
        AnnotationAuthorStorageRewrite::Remove {
            ordinal,
            expected_identifier,
        } => {
            let mut current = 0usize;
            let mut selected = None;
            for field in &fields {
                if field.number != STORAGE_AUTHOR_FIELD {
                    continue;
                }
                if current == ordinal {
                    let actual = snapshot
                        .author_refs
                        .get(ordinal)
                        .ok_or_else(DecodeError::invalid)?
                        .identifier();
                    if actual != expected_identifier {
                        return Err(DecodeError::invalid());
                    }
                    selected = Some((field.start, field.end));
                    break;
                }
                current = current.checked_add(1).ok_or_else(DecodeError::invalid)?;
            }
            selected.ok_or_else(DecodeError::invalid).map(Some)?
        },
    };
    let output_bytes = match (edit, removed_range) {
        (AnnotationAuthorStorageRewrite::Append { identifier }, None) => source
            .len()
            .checked_add(
                length_field_len(
                    STORAGE_AUTHOR_FIELD,
                    varint_field_len(REFERENCE_IDENTIFIER_FIELD, identifier),
                )
                .ok_or_else(DecodeError::invalid)?,
            )
            .ok_or_else(DecodeError::invalid)?,
        (AnnotationAuthorStorageRewrite::Remove { .. }, Some((start, end))) => source
            .len()
            .checked_sub(end.checked_sub(start).ok_or_else(DecodeError::invalid)?)
            .ok_or_else(DecodeError::invalid)?,
        _ => return Err(DecodeError::invalid()),
    };
    let fields = budget
        .fields
        .checked_add(
            output_bytes
                .checked_add(1)
                .ok_or_else(DecodeError::invalid)?,
        )
        .ok_or_else(DecodeError::invalid)?;
    let work_bytes = budget
        .work_bytes
        .checked_add(
            output_bytes
                .checked_mul(2)
                .ok_or_else(DecodeError::invalid)?,
        )
        .ok_or_else(DecodeError::invalid)?;
    let references = match edit {
        AnnotationAuthorStorageRewrite::Append { .. } => {
            references.checked_add(1).ok_or_else(DecodeError::invalid)?
        },
        AnnotationAuthorStorageRewrite::Remove { .. } => {
            references.checked_sub(1).ok_or_else(DecodeError::invalid)?
        },
    };
    let allocations = rewrite_allocation_upper_bound(budget.allocations, output_bytes, edit)?;
    let requirements = RewriteExecutionRequirements {
        input_bytes: source.len(),
        output_bytes,
        fields,
        work_bytes,
        max_depth: budget.max_depth,
        references,
        allocations,
        scratch_bytes: 0,
        retained_bytes: output_bytes,
    };
    ensure_rewrite_requirements_limits(requirements, options)?;
    Ok(PreparedAnnotationAuthorStorageRewrite {
        source,
        options,
        edit,
        removed_range,
        requirements,
        source_report: budget.report(),
    })
}

/// Concise neutral spelling for a prepared author-storage rewrite.
pub fn prepare_author_storage_rewrite<'source>(
    source: &'source [u8],
    edit: AuthorStorageRewrite,
    options: DecodeOptions,
) -> Result<PreparedAnnotationAuthorStorageRewrite<'source>, DecodeError> {
    prepare_annotation_author_storage_rewrite(source, edit, options)
}

/// Execute a storage append/remove with an unrestricted local ceiling.
pub fn rewrite_annotation_author_storage(
    source: &[u8],
    edit: AnnotationAuthorStorageRewrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let prepared = prepare_annotation_author_storage_rewrite(source, edit, options)?;
    let limits = RewriteExecutionLimits {
        input_bytes: usize::MAX,
        output_bytes: usize::MAX,
        fields: usize::MAX,
        work_bytes: usize::MAX,
        max_depth: u32::MAX,
        references: usize::MAX,
        allocations: usize::MAX,
        scratch_bytes: usize::MAX,
        retained_bytes: usize::MAX,
    };
    Ok(prepared.execute(limits)?.0)
}

/// Concise neutral spelling for an author-storage rewrite.
pub fn rewrite_author_storage(
    source: &[u8],
    edit: AuthorStorageRewrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    rewrite_annotation_author_storage(source, edit, options)
}

fn check_rewrite_limits(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    if requirements.input_bytes > limits.input_bytes {
        return Err(DecodeError::resource(DecodeLimit::Bytes {
            observed: requirements.input_bytes,
            maximum: limits.input_bytes,
        }));
    }
    if requirements.output_bytes > limits.output_bytes {
        return Err(DecodeError::resource(DecodeLimit::OutputBytes {
            observed: requirements.output_bytes,
            maximum: limits.output_bytes,
        }));
    }
    if requirements.fields > limits.fields {
        return Err(DecodeError::resource(DecodeLimit::Fields {
            observed: requirements.fields,
            maximum: limits.fields,
        }));
    }
    if requirements.work_bytes > limits.work_bytes {
        return Err(DecodeError::resource(DecodeLimit::Work {
            observed: requirements.work_bytes,
            maximum: limits.work_bytes,
        }));
    }
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError::resource(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: limits.max_depth,
        }));
    }
    if requirements.references > limits.references {
        return Err(DecodeError::resource(DecodeLimit::References {
            observed: requirements.references,
            maximum: limits.references,
        }));
    }
    if requirements.allocations > limits.allocations {
        return Err(DecodeError::resource(DecodeLimit::Allocations {
            observed: requirements.allocations,
            maximum: limits.allocations,
        }));
    }
    if requirements.scratch_bytes > limits.scratch_bytes {
        return Err(DecodeError::resource(DecodeLimit::Scratch {
            observed: requirements.scratch_bytes,
            maximum: limits.scratch_bytes,
        }));
    }
    if requirements.retained_bytes > limits.retained_bytes {
        return Err(DecodeError::resource(DecodeLimit::Retained {
            observed: requirements.retained_bytes,
            maximum: limits.retained_bytes,
        }));
    }
    Ok(())
}

/// Count the allocations required by the output buffer and both verification
/// passes. The strict source decoder charges each `Vec::try_reserve` push;
/// candidate and expected snapshots are bounded by the source count plus their
/// one logical append. Removal can only shrink those vectors, so the source
/// count is a safe upper bound for both phases.
fn rewrite_allocation_upper_bound(
    source_allocations: usize,
    output_bytes: usize,
    edit: AnnotationAuthorStorageRewrite,
) -> Result<usize, DecodeError> {
    let output_buffer = usize::from(output_bytes != 0);
    let candidate = match edit {
        AnnotationAuthorStorageRewrite::Append { .. } => source_allocations
            .checked_add(3)
            .ok_or_else(DecodeError::invalid)?,
        AnnotationAuthorStorageRewrite::Remove { .. } => source_allocations,
    };
    let expected = match edit {
        AnnotationAuthorStorageRewrite::Append { .. } => source_allocations
            .checked_add(1)
            .ok_or_else(DecodeError::invalid)?,
        AnnotationAuthorStorageRewrite::Remove { .. } => source_allocations,
    };
    output_buffer
        .checked_add(candidate)
        .and_then(|value| value.checked_add(expected))
        .ok_or_else(DecodeError::invalid)
}

fn ensure_rewrite_requirements_limits(
    requirements: RewriteExecutionRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if requirements.input_bytes > options.max_message_bytes {
        return Err(DecodeError::resource(DecodeLimit::Bytes {
            observed: requirements.input_bytes,
            maximum: options.max_message_bytes,
        }));
    }
    if requirements.output_bytes > options.max_message_bytes {
        return Err(DecodeError::resource(DecodeLimit::OutputBytes {
            observed: requirements.output_bytes,
            maximum: options.max_message_bytes,
        }));
    }
    if requirements.fields > options.max_fields {
        return Err(DecodeError::resource(DecodeLimit::Fields {
            observed: requirements.fields,
            maximum: options.max_fields,
        }));
    }
    if requirements.work_bytes > options.max_work_bytes {
        return Err(DecodeError::resource(DecodeLimit::Work {
            observed: requirements.work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    if requirements.max_depth > options.recursion_limit {
        return Err(DecodeError::resource(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: options.recursion_limit,
        }));
    }
    if requirements.references > options.max_references {
        return Err(DecodeError::resource(DecodeLimit::References {
            observed: requirements.references,
            maximum: options.max_references,
        }));
    }
    if requirements.allocations > options.max_allocations {
        return Err(DecodeError::resource(DecodeLimit::Allocations {
            observed: requirements.allocations,
            maximum: options.max_allocations,
        }));
    }
    Ok(())
}

fn expected_storage_after(
    source: &[u8],
    edit: AnnotationAuthorStorageRewrite,
    removed_range: Option<(usize, usize)>,
    options: DecodeOptions,
) -> Result<AnnotationAuthorStorageSnapshot, DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let (mut snapshot, _) = decode_storage_strict(source, &mut budget, 1)?;
    match (edit, removed_range) {
        (AnnotationAuthorStorageRewrite::Append { identifier }, None) => {
            reserve_push(
                &mut snapshot.author_refs,
                AuthorReferenceSnapshot {
                    identifier,
                    deprecated_type: None,
                    deprecated_is_external: None,
                },
                &mut budget,
            )?;
        },
        (AnnotationAuthorStorageRewrite::Remove { ordinal, .. }, Some(_)) => {
            if ordinal >= snapshot.author_refs.len() {
                return Err(DecodeError::invalid());
            }
            snapshot.author_refs.remove(ordinal);
        },
        _ => return Err(DecodeError::invalid()),
    }
    Ok(snapshot)
}

fn append_reference_field(output: &mut Vec<u8>, identifier: u64) -> Result<(), DecodeError> {
    let inner = varint_field_len(REFERENCE_IDENTIFIER_FIELD, identifier);
    let length = u64::try_from(inner).map_err(|_error| DecodeError::invalid())?;
    push_varint(output, (u64::from(STORAGE_AUTHOR_FIELD) << 3) | 2);
    push_varint(output, length);
    push_varint(output, u64::from(REFERENCE_IDENTIFIER_FIELD) << 3);
    push_varint(output, identifier);
    Ok(())
}

fn push_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}
