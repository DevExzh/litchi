use super::{
    CommentStorageReplyRewrite, DecodeError, DecodeLimit, DecodeOptions, DecodeReport, RawField,
    RawReferenceFacts, RewriteExecutionLimits, RewriteExecutionRequirements, RewriteOutput,
    RewriteReport, check_rewrite_limits, encoded_varint_len, scan_comment_storage_raw, size_of,
};

/// Prepared reply mutation.  The source and all selected offsets are borrowed
/// from the caller; no candidate output is allocated until `execute` passes
/// every requested execution ceiling.
#[derive(Debug)]
pub struct PreparedCommentStorageReplyRewrite<'source> {
    source: &'source [u8],
    rewrite: CommentStorageReplyRewrite,
    options: DecodeOptions,
    source_report: DecodeReport,
    requirements: RewriteExecutionRequirements,
    reply_ids: Vec<u64>,
    target: Option<RawField>,
    target_reference: Option<RawReferenceFacts>,
    source_group_depth: u32,
}

impl<'source> PreparedCommentStorageReplyRewrite<'source> {
    /// Return exact source preflight accounting.
    #[must_use]
    pub const fn prepare_report(&self) -> DecodeReport {
        self.source_report
    }

    /// Return all candidate execution requirements.
    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Compatibility alias for callers that name this value `requirements`.
    #[must_use]
    pub const fn requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Execute after all physical and wire ceilings have been charged.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_rewrite_limits(self.requirements, limits)?;

        let mut output = Vec::new();
        output
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_| {
                DecodeError::resource(DecodeLimit::Allocations {
                    observed: self.requirements.allocations,
                    maximum: limits.allocations,
                })
            })?;
        emit_reply_rewrite(
            &mut output,
            self.source,
            self.rewrite,
            self.target,
            self.target_reference,
            self.requirements.output_bytes,
        )?;
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::invalid());
        }

        let candidate_options = DecodeOptions {
            max_message_bytes: output.len().max(1),
            ..self.options
        };
        let candidate = scan_comment_storage_raw(&output, candidate_options, None)?;
        if !reply_ids_match(&candidate.reply_ids, &self.reply_ids, self.rewrite) {
            return Err(DecodeError::invalid());
        }
        let (_, expected_report) = measure_reply_rewrite(
            self.source,
            self.source_report,
            self.rewrite,
            self.target,
            self.target_reference,
        )?;
        let candidate_with_depth_upper_bound = DecodeReport {
            max_depth: expected_report.max_depth,
            ..candidate.report
        };
        if candidate.report.max_depth > expected_report.max_depth
            || candidate_with_depth_upper_bound != expected_report
        {
            return Err(DecodeError::invalid());
        }
        let report = RewriteReport {
            source: self.source_report,
            result: candidate.report,
            input_bytes: self.source.len(),
            output_bytes: output.len(),
            fields: self.requirements.fields,
            work_bytes: self.requirements.work_bytes,
            max_depth: self.requirements.max_depth,
            references: self.requirements.references,
            replies: self.requirements.replies,
            reference_bytes: self.requirements.reference_bytes,
            allocations: self.requirements.allocations,
            scratch_bytes: self.requirements.scratch_bytes,
            retained_bytes: self.requirements.retained_bytes,
            changed: output.as_slice() != self.source,
        };
        let _ = self.source_group_depth;
        Ok(RewriteOutput {
            bytes: output,
            report,
        })
    }
}

/// Prepare an ordered comment-reply mutation without allocating candidate bytes.
pub fn prepare_comment_storage_reply_rewrite<'source>(
    source: &'source [u8],
    rewrite: CommentStorageReplyRewrite,
    options: DecodeOptions,
) -> Result<PreparedCommentStorageReplyRewrite<'source>, DecodeError> {
    // This check intentionally precedes every Vec or parser helper.  A caller
    // can therefore use max-input as a hard allocation-free ingress gate.
    if source.len() > options.max_message_bytes {
        return Err(DecodeError::resource(DecodeLimit::Bytes {
            observed: source.len(),
            maximum: options.max_message_bytes,
        }));
    }
    validate_reply_rewrite(rewrite)?;
    let target_ordinal = match rewrite {
        CommentStorageReplyRewrite::Append { .. } => None,
        CommentStorageReplyRewrite::Replace { ordinal, .. }
        | CommentStorageReplyRewrite::Remove { ordinal, .. } => Some(ordinal),
    };
    let source_scan = scan_comment_storage_raw(source, options, target_ordinal)?;
    let (target, target_reference) = match rewrite {
        CommentStorageReplyRewrite::Append { .. } => (None, None),
        CommentStorageReplyRewrite::Replace {
            ordinal,
            expected_identifier,
            ..
        }
        | CommentStorageReplyRewrite::Remove {
            ordinal,
            expected_identifier,
        } => {
            let target = source_scan.target.ok_or_else(DecodeError::invalid)?;
            let target_reference = source_scan
                .target_reference
                .ok_or_else(DecodeError::invalid)?;
            // The scan records only the requested ordinal.  Keep this explicit
            // check adjacent to the operation so stale callers cannot mutate
            // another occurrence after an ordinal shift.
            if target_reference.identifier != expected_identifier
                || ordinal >= source_scan.reply_ids.len()
            {
                return Err(DecodeError::invalid());
            }
            (Some(target), Some(target_reference))
        },
    };
    validate_reply_identifier_transition(&source_scan.reply_ids, rewrite)?;
    let (output_bytes, result_report) = measure_reply_rewrite(
        source,
        source_scan.report,
        rewrite,
        target,
        target_reference,
    )?;
    let hard_bytes =
        usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_error| DecodeError::invalid())?;
    if output_bytes > hard_bytes {
        return Err(DecodeError::resource(DecodeLimit::OutputBytes {
            observed: output_bytes,
            maximum: hard_bytes,
        }));
    }
    if result_report.max_depth > options.recursion_limit {
        return Err(DecodeError::resource(DecodeLimit::Nesting {
            observed: result_report.max_depth,
            maximum: options.recursion_limit,
        }));
    }
    if result_report.fields > options.max_fields {
        return Err(DecodeError::resource(DecodeLimit::Fields {
            observed: result_report.fields,
            maximum: options.max_fields,
        }));
    }
    if result_report.work_bytes > options.max_work_bytes {
        return Err(DecodeError::resource(DecodeLimit::Work {
            observed: result_report.work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    if result_report.references > options.max_references {
        return Err(DecodeError::resource(DecodeLimit::References {
            observed: result_report.references,
            maximum: options.max_references,
        }));
    }
    let result_ids_len = result_report.replies;
    let source_reply_scratch = source_scan
        .reply_ids
        .len()
        .checked_mul(size_of::<u64>())
        .ok_or_else(DecodeError::invalid)?;
    let candidate_reply_scratch = result_ids_len
        .checked_mul(size_of::<u64>())
        .ok_or_else(DecodeError::invalid)?;
    let group_depth =
        usize::try_from(source_scan.max_group_depth).map_err(|_error| DecodeError::invalid())?;
    let group_scratch = group_depth
        .checked_mul(size_of::<u32>())
        .and_then(|bytes| bytes.checked_mul(2))
        .ok_or_else(DecodeError::invalid)?;
    let scratch_bytes = source_reply_scratch
        .checked_add(candidate_reply_scratch)
        .and_then(|bytes| bytes.checked_add(group_scratch))
        .ok_or_else(DecodeError::invalid)?;
    let planning_allocations = usize::from(!source_scan.reply_ids.is_empty())
        .checked_add(usize::from(source_scan.max_group_depth != 0))
        .ok_or_else(DecodeError::invalid)?;
    let candidate_allocations = usize::from(result_ids_len != 0)
        .checked_add(usize::from(source_scan.max_group_depth != 0))
        .ok_or_else(DecodeError::invalid)?;
    let allocations = planning_allocations
        .checked_add(1)
        .and_then(|count| count.checked_add(candidate_allocations))
        .ok_or_else(DecodeError::invalid)?;
    let max_depth = source_scan.report.max_depth.max(
        if matches!(rewrite, CommentStorageReplyRewrite::Append { .. }) {
            2
        } else {
            0
        },
    );
    let fields = source_scan
        .report
        .fields
        .checked_add(result_report.fields)
        .ok_or_else(DecodeError::invalid)?;
    let work_bytes = source_scan
        .report
        .work_bytes
        .checked_add(result_report.work_bytes)
        .ok_or_else(DecodeError::invalid)?;
    let references = source_scan
        .report
        .references
        .checked_add(result_report.references)
        .ok_or_else(DecodeError::invalid)?;
    let replies = source_scan
        .report
        .replies
        .checked_add(result_report.replies)
        .ok_or_else(DecodeError::invalid)?;
    let reference_bytes = source_scan
        .report
        .reference_bytes
        .checked_add(result_report.reference_bytes)
        .ok_or_else(DecodeError::invalid)?;
    let requirements = RewriteExecutionRequirements {
        input_bytes: source.len(),
        output_bytes,
        fields,
        work_bytes,
        max_depth,
        references,
        replies,
        reference_bytes,
        allocations,
        scratch_bytes,
        retained_bytes: output_bytes,
    };
    Ok(PreparedCommentStorageReplyRewrite {
        source,
        rewrite,
        options,
        source_report: source_scan.report,
        requirements,
        reply_ids: source_scan.reply_ids,
        target,
        target_reference,
        source_group_depth: source_scan.max_group_depth,
    })
}

fn validate_reply_rewrite(rewrite: CommentStorageReplyRewrite) -> Result<(), DecodeError> {
    let invalid_identifier = |identifier: u64| {
        if identifier == 0 {
            Err(DecodeError::invalid())
        } else {
            Ok(())
        }
    };
    match rewrite {
        CommentStorageReplyRewrite::Append { identifier } => invalid_identifier(identifier),
        CommentStorageReplyRewrite::Replace {
            expected_identifier,
            replacement_identifier,
            ..
        } => {
            invalid_identifier(expected_identifier)?;
            invalid_identifier(replacement_identifier)
        },
        CommentStorageReplyRewrite::Remove {
            expected_identifier,
            ..
        } => invalid_identifier(expected_identifier),
    }
}

fn validate_reply_identifier_transition(
    source: &[u64],
    rewrite: CommentStorageReplyRewrite,
) -> Result<(), DecodeError> {
    for (index, identifier) in source.iter().enumerate() {
        if source
            .get(index.checked_add(1).ok_or_else(DecodeError::invalid)?..)
            .is_some_and(|remaining| remaining.contains(identifier))
        {
            return Err(DecodeError::invalid());
        }
    }
    match rewrite {
        CommentStorageReplyRewrite::Append { identifier } => {
            if source.contains(&identifier) {
                return Err(DecodeError::invalid());
            }
        },
        CommentStorageReplyRewrite::Replace {
            ordinal,
            expected_identifier,
            replacement_identifier,
        } => {
            if replacement_identifier != expected_identifier
                && source.iter().enumerate().any(|(index, identifier)| {
                    index != ordinal && *identifier == replacement_identifier
                })
            {
                return Err(DecodeError::invalid());
            }
        },
        CommentStorageReplyRewrite::Remove { .. } => {},
    }
    Ok(())
}

fn canonical_reply_payload_len(identifier: u64) -> Result<usize, DecodeError> {
    1usize
        .checked_add(encoded_varint_len(identifier))
        .ok_or_else(DecodeError::invalid)
}

fn canonical_reply_field_len(payload_len: usize) -> Result<usize, DecodeError> {
    1usize
        .checked_add(encoded_varint_len(
            u64::try_from(payload_len).map_err(|_error| DecodeError::invalid())?,
        ))
        .and_then(|length| length.checked_add(payload_len))
        .ok_or_else(DecodeError::invalid)
}

fn measure_reply_rewrite(
    source: &[u8],
    source_report: DecodeReport,
    rewrite: CommentStorageReplyRewrite,
    target: Option<RawField>,
    target_reference: Option<RawReferenceFacts>,
) -> Result<(usize, DecodeReport), DecodeError> {
    let (
        output_bytes,
        result_fields,
        result_work,
        result_references,
        result_replies,
        result_reference_bytes,
    ) = match rewrite {
        CommentStorageReplyRewrite::Append { identifier } => {
            let payload_len = canonical_reply_payload_len(identifier)?;
            let field_len = canonical_reply_field_len(payload_len)?;
            (
                source
                    .len()
                    .checked_add(field_len)
                    .ok_or_else(DecodeError::invalid)?,
                source_report
                    .fields
                    .checked_add(2)
                    .ok_or_else(DecodeError::invalid)?,
                source_report
                    .work_bytes
                    .checked_add(field_len)
                    .and_then(|work| work.checked_add(payload_len))
                    .ok_or_else(DecodeError::invalid)?,
                source_report
                    .references
                    .checked_add(1)
                    .ok_or_else(DecodeError::invalid)?,
                source_report
                    .replies
                    .checked_add(1)
                    .ok_or_else(DecodeError::invalid)?,
                source_report
                    .reference_bytes
                    .checked_add(payload_len)
                    .ok_or_else(DecodeError::invalid)?,
            )
        },
        CommentStorageReplyRewrite::Replace {
            replacement_identifier,
            ..
        } => {
            let target = target.ok_or_else(DecodeError::invalid)?;
            let target_reference = target_reference.ok_or_else(DecodeError::invalid)?;
            let old_payload_len = target.payload_len()?;
            let new_identifier_len = canonical_reply_payload_len(replacement_identifier)?;
            let new_payload_len = old_payload_len
                .checked_sub(target_reference.identifier_field.raw_len()?)
                .and_then(|length| length.checked_add(new_identifier_len))
                .ok_or_else(DecodeError::invalid)?;
            let new_field_len = canonical_reply_field_len(new_payload_len)?;
            let output_bytes = source
                .len()
                .checked_sub(target.raw_len()?)
                .and_then(|length| length.checked_add(new_field_len))
                .ok_or_else(DecodeError::invalid)?;
            let result_work = source_report
                .work_bytes
                .checked_sub(target.raw_len()?)
                .and_then(|work| work.checked_sub(old_payload_len))
                .and_then(|work| work.checked_add(new_field_len))
                .and_then(|work| work.checked_add(new_payload_len))
                .ok_or_else(DecodeError::invalid)?;
            (
                output_bytes,
                source_report.fields,
                result_work,
                source_report.references,
                source_report.replies,
                source_report
                    .reference_bytes
                    .checked_sub(old_payload_len)
                    .and_then(|bytes| bytes.checked_add(new_payload_len))
                    .ok_or_else(DecodeError::invalid)?,
            )
        },
        CommentStorageReplyRewrite::Remove { .. } => {
            let target = target.ok_or_else(DecodeError::invalid)?;
            let target_reference = target_reference.ok_or_else(DecodeError::invalid)?;
            let removed_fields = target_reference
                .fields
                .checked_add(1)
                .ok_or_else(DecodeError::invalid)?;
            (
                source
                    .len()
                    .checked_sub(target.raw_len()?)
                    .ok_or_else(DecodeError::invalid)?,
                source_report
                    .fields
                    .checked_sub(removed_fields)
                    .ok_or_else(DecodeError::invalid)?,
                source_report
                    .work_bytes
                    .checked_sub(target.raw_len()?)
                    .and_then(|work| work.checked_sub(target.payload_len().ok()?))
                    .ok_or_else(DecodeError::invalid)?,
                source_report
                    .references
                    .checked_sub(1)
                    .ok_or_else(DecodeError::invalid)?,
                source_report
                    .replies
                    .checked_sub(1)
                    .ok_or_else(DecodeError::invalid)?,
                source_report
                    .reference_bytes
                    .checked_sub(target.payload_len()?)
                    .ok_or_else(DecodeError::invalid)?,
            )
        },
    };
    let max_depth = source_report.max_depth.max(
        if matches!(rewrite, CommentStorageReplyRewrite::Append { .. }) {
            2
        } else {
            0
        },
    );
    Ok((
        output_bytes,
        DecodeReport {
            source_bytes: output_bytes,
            fields: result_fields,
            work_bytes: result_work,
            max_depth,
            references: result_references,
            replies: result_replies,
            reference_bytes: result_reference_bytes,
            text_bytes: source_report.text_bytes,
        },
    ))
}

fn emit_reply_rewrite(
    output: &mut Vec<u8>,
    source: &[u8],
    rewrite: CommentStorageReplyRewrite,
    target: Option<RawField>,
    target_reference: Option<RawReferenceFacts>,
    expected_length: usize,
) -> Result<(), DecodeError> {
    match rewrite {
        CommentStorageReplyRewrite::Append { identifier } => {
            output.extend_from_slice(source);
            append_reply_field(output, identifier)?;
        },
        CommentStorageReplyRewrite::Replace {
            replacement_identifier,
            ..
        } => {
            let target = target.ok_or_else(DecodeError::invalid)?;
            let reference = target_reference.ok_or_else(DecodeError::invalid)?;
            if reference.identifier == replacement_identifier {
                output.extend_from_slice(source);
            } else {
                output.extend_from_slice(&source[..target.start]);
                append_replaced_reply_field(
                    output,
                    source,
                    target,
                    reference,
                    replacement_identifier,
                )?;
                output.extend_from_slice(&source[target.end..]);
            }
        },
        CommentStorageReplyRewrite::Remove { .. } => {
            let target = target.ok_or_else(DecodeError::invalid)?;
            output.extend_from_slice(&source[..target.start]);
            output.extend_from_slice(&source[target.end..]);
        },
    }
    if output.len() == expected_length {
        Ok(())
    } else {
        Err(DecodeError::invalid())
    }
}

pub(super) fn append_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

fn append_reply_field(output: &mut Vec<u8>, identifier: u64) -> Result<(), DecodeError> {
    let payload_len = canonical_reply_payload_len(identifier)?;
    output.push(0x22);
    append_varint(
        output,
        u64::try_from(payload_len).map_err(|_error| DecodeError::invalid())?,
    );
    output.push(0x08);
    append_varint(output, identifier);
    Ok(())
}

fn append_replaced_reply_field(
    output: &mut Vec<u8>,
    source: &[u8],
    target: RawField,
    reference: RawReferenceFacts,
    replacement_identifier: u64,
) -> Result<(), DecodeError> {
    let old_payload_len = target.payload_len()?;
    let new_identifier_len = canonical_reply_payload_len(replacement_identifier)?;
    let new_payload_len = old_payload_len
        .checked_sub(reference.identifier_field.raw_len()?)
        .and_then(|length| length.checked_add(new_identifier_len))
        .ok_or_else(DecodeError::invalid)?;
    output.push(0x22);
    append_varint(
        output,
        u64::try_from(new_payload_len).map_err(|_error| DecodeError::invalid())?,
    );
    let identifier_start = target
        .payload_start
        .checked_add(reference.identifier_field.start)
        .ok_or_else(DecodeError::invalid)?;
    let identifier_end = target
        .payload_start
        .checked_add(reference.identifier_field.end)
        .ok_or_else(DecodeError::invalid)?;
    output.extend_from_slice(&source[target.payload_start..identifier_start]);
    output.push(0x08);
    append_varint(output, replacement_identifier);
    output.extend_from_slice(&source[identifier_end..target.payload_end]);
    Ok(())
}

fn reply_ids_match(candidate: &[u64], source: &[u64], rewrite: CommentStorageReplyRewrite) -> bool {
    let expected_len = match rewrite {
        CommentStorageReplyRewrite::Append { .. } => source.len().checked_add(1),
        CommentStorageReplyRewrite::Replace { .. } => Some(source.len()),
        CommentStorageReplyRewrite::Remove { .. } => source.len().checked_sub(1),
    };
    let Some(expected_len) = expected_len else {
        return false;
    };
    if candidate.len() != expected_len {
        return false;
    }
    match rewrite {
        CommentStorageReplyRewrite::Append { identifier } => {
            candidate[..source.len()] == source[..] && candidate.last().copied() == Some(identifier)
        },
        CommentStorageReplyRewrite::Replace {
            ordinal,
            replacement_identifier,
            ..
        } => candidate.iter().enumerate().all(|(index, value)| {
            if index == ordinal {
                *value == replacement_identifier
            } else {
                source.get(index).copied() == Some(*value)
            }
        }),
        CommentStorageReplyRewrite::Remove { ordinal, .. } => {
            candidate.iter().enumerate().all(|(index, value)| {
                let Some(source_index) = (if index >= ordinal {
                    index.checked_add(1)
                } else {
                    Some(index)
                }) else {
                    return false;
                };
                source.get(source_index).copied() == Some(*value)
            })
        },
    }
}
