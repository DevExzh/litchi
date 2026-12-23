use super::{
    AUTHOR_FIELD, CREATION_DATE_FIELD, CommentStorageLeafTextRewrite, CommentStorageLeafWrite,
    CommentStorageTextRewrite, DATE_SECONDS_FIELD, DecodeError, DecodeLimit, DecodeOptions,
    DecodeReport, MAX_RECURSION_LIMIT, REFERENCE_IDENTIFIER_FIELD, RawField,
    RewriteExecutionLimits, RewriteExecutionRequirements, RewriteOutput, RewriteReport,
    STORAGE_UUID_FIELD, UUID_LOWER_FIELD, UUID_UPPER_FIELD, UuidSnapshot, append_varint,
    check_rewrite_limits, encoded_varint_len, ensure_leaf_report_limits,
    ensure_rewrite_requirements_limits, scan_comment_storage_raw, str,
};
use buffa::ViewEncode as _;
use litchi_iwa_protos::buffa_comment_storage_generated::LitchiIwaCommentStorageProjection as projection;

/// Prepared replacement of the text in a direct comment-storage leaf.
///
/// The source payload is borrowed and all non-text spans are copied verbatim
/// at execution.  Preparation validates the complete leaf, including the
/// required date/author/UUID records, and rejects known replies so a nested
/// comment graph cannot be smuggled through this scalar operation.
#[derive(Debug, Clone, Copy)]
pub struct PreparedCommentStorageLeafTextRewrite<'source, 'text> {
    source: &'source [u8],
    replacement_text: &'text str,
    text_field: RawField,
    source_report: DecodeReport,
    candidate_report: DecodeReport,
    requirements: RewriteExecutionRequirements,
}

impl<'source, 'text> PreparedCommentStorageLeafTextRewrite<'source, 'text> {
    /// Return strict accounting for the source validation pass.
    #[must_use]
    pub const fn prepare_report(&self) -> DecodeReport {
        self.source_report
    }

    /// Return aggregate requirements for candidate emission and verification.
    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Compatibility alias used by package transaction owners.
    #[must_use]
    pub const fn requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Execute after the enclosing transaction has charged all requirements.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_rewrite_limits(self.requirements, limits)?;
        let replacement_field_len = canonical_text_field_len(self.replacement_text.as_bytes())?;
        let mut output = Vec::new();
        output
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_error| {
                DecodeError::resource(DecodeLimit::Allocations {
                    observed: self.requirements.allocations,
                    maximum: limits.allocations,
                })
            })?;
        emit_leaf_text_rewrite(
            &mut output,
            self.source,
            self.text_field,
            self.replacement_text.as_bytes(),
            replacement_field_len,
            self.requirements.output_bytes,
        )?;
        let candidate_options = DecodeOptions::new(
            output.len().max(1),
            self.candidate_report.fields.max(1),
            self.candidate_report.work_bytes.max(1),
            self.candidate_report.max_depth.max(1),
            self.candidate_report.references.max(1),
            self.candidate_report.text_bytes.max(1),
        );
        let candidate = scan_comment_storage_raw(&output, candidate_options, None)?;
        if candidate.report != self.candidate_report || !candidate.reply_ids.is_empty() {
            return Err(DecodeError::invalid());
        }
        let candidate_text_field = candidate.text.ok_or_else(DecodeError::invalid)?;
        let candidate_text = str::from_utf8(
            &output[candidate_text_field.payload_start..candidate_text_field.payload_end],
        )
        .map_err(|_error| DecodeError::utf8("TSD.CommentStorageArchive.text"))?;
        if candidate_text != self.replacement_text {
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
        Ok(RewriteOutput {
            bytes: output,
            report,
        })
    }
}

/// Compatibility spelling for a prepared direct-leaf text rewrite.
pub type PreparedCommentStorageTextRewrite<'source, 'text> =
    PreparedCommentStorageLeafTextRewrite<'source, 'text>;
/// Compatibility spelling used by the reply owner.
pub type PreparedCommentStorageLeafRewrite<'source, 'text> =
    PreparedCommentStorageLeafTextRewrite<'source, 'text>;

/// Prepare an exact raw-preserving text replacement for one direct leaf.
pub fn prepare_comment_storage_leaf_text_rewrite<'source, 'text>(
    source: &'source [u8],
    rewrite: CommentStorageLeafTextRewrite<'text>,
    options: DecodeOptions,
) -> Result<PreparedCommentStorageLeafTextRewrite<'source, 'text>, DecodeError> {
    if source.len() > options.max_message_bytes {
        return Err(DecodeError::resource(DecodeLimit::Bytes {
            observed: source.len(),
            maximum: options.max_message_bytes,
        }));
    }
    let source_scan = scan_comment_storage_raw(source, options, None)?;
    let text_field = source_scan
        .text
        .ok_or_else(|| DecodeError::missing("TSD.CommentStorageArchive.text"))?;
    if !source_scan.reply_ids.is_empty()
        || source_scan.creation_date.is_none()
        || source_scan.author.is_none()
        || source_scan.author_reference.is_none()
        || source_scan.storage_uuid.is_none()
        || source_scan.storage_uuid_value.is_none()
    {
        return Err(DecodeError::invalid());
    }
    let author = source_scan
        .author_reference
        .ok_or_else(DecodeError::invalid)?;
    if author.deprecated_type.is_some() || author.deprecated_is_external.is_some() {
        return Err(DecodeError::invalid());
    }
    let uuid = source_scan
        .storage_uuid_value
        .ok_or_else(DecodeError::invalid)?;
    if uuid.lower() == 0 && uuid.upper() == 0 {
        return Err(DecodeError::invalid());
    }
    let source_text = str::from_utf8(&source[text_field.payload_start..text_field.payload_end])
        .map_err(|_error| DecodeError::utf8("TSD.CommentStorageArchive.text"))?;
    if rewrite.expected_text.is_none() && rewrite.expected_fingerprint.is_none() {
        return Err(DecodeError::invalid());
    }
    if rewrite
        .expected_text
        .is_some_and(|expected| expected != source_text)
        || rewrite
            .expected_fingerprint
            .is_some_and(|expected| expected != comment_storage_source_fingerprint(source))
    {
        return Err(DecodeError::invalid());
    }
    if rewrite.replacement_text.len() > options.max_text_bytes {
        return Err(DecodeError::resource(DecodeLimit::Text {
            observed: rewrite.replacement_text.len(),
            maximum: options.max_text_bytes,
        }));
    }
    let replacement_field_len = canonical_text_field_len(rewrite.replacement_text.as_bytes())?;
    let output_bytes = source
        .len()
        .checked_sub(text_field.raw_len()?)
        .and_then(|length| length.checked_add(replacement_field_len))
        .ok_or_else(DecodeError::invalid)?;
    let hard_bytes =
        usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_error| DecodeError::invalid())?;
    if output_bytes > hard_bytes {
        return Err(DecodeError::resource(DecodeLimit::OutputBytes {
            observed: output_bytes,
            maximum: hard_bytes,
        }));
    }
    if output_bytes > options.max_message_bytes {
        return Err(DecodeError::resource(DecodeLimit::OutputBytes {
            observed: output_bytes,
            maximum: options.max_message_bytes,
        }));
    }
    let candidate_report = measure_leaf_text_report(
        source_scan.report,
        source.len(),
        output_bytes,
        rewrite.replacement_text.len(),
    )?;
    ensure_leaf_report_limits(candidate_report, options)?;
    let fields = source_scan
        .report
        .fields
        .checked_add(candidate_report.fields)
        .ok_or_else(DecodeError::invalid)?;
    let work_bytes = source_scan
        .report
        .work_bytes
        .checked_add(candidate_report.work_bytes)
        .ok_or_else(DecodeError::invalid)?;
    let references = source_scan
        .report
        .references
        .checked_add(candidate_report.references)
        .ok_or_else(DecodeError::invalid)?;
    let replies = source_scan
        .report
        .replies
        .checked_add(candidate_report.replies)
        .ok_or_else(DecodeError::invalid)?;
    let reference_bytes = source_scan
        .report
        .reference_bytes
        .checked_add(candidate_report.reference_bytes)
        .ok_or_else(DecodeError::invalid)?;
    let text_scratch = source_scan
        .report
        .text_bytes
        .checked_add(rewrite.replacement_text.len())
        .ok_or_else(DecodeError::invalid)?;
    let requirements = RewriteExecutionRequirements {
        input_bytes: source.len(),
        output_bytes,
        fields,
        work_bytes,
        max_depth: source_scan.report.max_depth.max(candidate_report.max_depth),
        references,
        replies,
        reference_bytes,
        allocations: 1,
        scratch_bytes: text_scratch,
        retained_bytes: output_bytes,
    };
    ensure_rewrite_requirements_limits(requirements, options)?;
    Ok(PreparedCommentStorageLeafTextRewrite {
        source,
        replacement_text: rewrite.replacement_text,
        text_field,
        source_report: source_scan.report,
        candidate_report,
        requirements,
    })
}

/// Prepare a text replacement using a complete-source fingerprint.
pub fn prepare_comment_storage_leaf_text_rewrite_with_fingerprint<'source, 'text>(
    source: &'source [u8],
    expected_fingerprint: u64,
    replacement_text: &'text str,
    options: DecodeOptions,
) -> Result<PreparedCommentStorageLeafTextRewrite<'source, 'text>, DecodeError> {
    prepare_comment_storage_leaf_text_rewrite(
        source,
        CommentStorageLeafTextRewrite::with_fingerprint(expected_fingerprint, replacement_text),
        options,
    )
}

/// One-shot exact raw-preserving text replacement.
pub fn rewrite_comment_storage_leaf_text(
    source: &[u8],
    rewrite: CommentStorageLeafTextRewrite<'_>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_comment_storage_leaf_text_rewrite(source, rewrite, options)?;
    prepared.execute(prepared.execution_requirements().exact())
}

/// Compatibility spelling for the package owner.
pub fn prepare_comment_storage_text_rewrite<'source, 'text>(
    source: &'source [u8],
    rewrite: CommentStorageTextRewrite<'text>,
    options: DecodeOptions,
) -> Result<PreparedCommentStorageTextRewrite<'source, 'text>, DecodeError> {
    prepare_comment_storage_leaf_text_rewrite(source, rewrite, options)
}

/// Compatibility spelling for the package owner.
pub fn rewrite_comment_storage_text(
    source: &[u8],
    rewrite: CommentStorageTextRewrite<'_>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    rewrite_comment_storage_leaf_text(source, rewrite, options)
}

/// Prepared canonical construction of a new direct comment-storage leaf.
///
/// This constructor deliberately has no source argument: it creates the
/// canonical direct-leaf shape used for newly allocated comments.  The
/// package transaction remains responsible for selecting fresh object IDs,
/// registering the UUID, and publishing the object in its owning archive.
#[derive(Debug, Clone, Copy)]
pub struct PreparedCommentStorageLeafWrite<'text> {
    write: CommentStorageLeafWrite<'text>,
    report: DecodeReport,
    requirements: RewriteExecutionRequirements,
    verify_options: DecodeOptions,
}

impl<'text> PreparedCommentStorageLeafWrite<'text> {
    /// Return the candidate accounting calculated during preparation.
    #[must_use]
    pub const fn prepare_report(self) -> DecodeReport {
        self.report
    }

    /// Return exact candidate execution requirements.
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Compatibility alias used by package transaction owners.
    #[must_use]
    pub const fn requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Emit and strictly rescan the canonical leaf after checking ceilings.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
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
        emit_comment_storage_leaf(&mut output, self.write)?;
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::invalid());
        }
        let candidate = scan_comment_storage_raw(&output, self.verify_options, None)?;
        let author_matches = match (self.write.author_present, candidate.author_reference) {
            (true, Some(reference)) => reference.identifier == self.write.author_identifier,
            (false, None) => true,
            _ => false,
        };
        if candidate.report != self.report
            || !candidate.reply_ids.is_empty()
            || !author_matches
            || candidate.storage_uuid_value != Some(self.write.storage_uuid)
        {
            return Err(DecodeError::invalid());
        }
        let candidate_text = candidate
            .text
            .ok_or_else(|| DecodeError::missing("TSD.CommentStorageArchive.text"))?;
        let candidate_text =
            str::from_utf8(&output[candidate_text.payload_start..candidate_text.payload_end])
                .map_err(|_error| DecodeError::utf8("TSD.CommentStorageArchive.text"))?;
        if candidate_text != self.write.text {
            return Err(DecodeError::invalid());
        }
        let report = RewriteReport {
            source: DecodeReport {
                source_bytes: 0,
                fields: 0,
                work_bytes: 0,
                max_depth: 0,
                references: 0,
                replies: 0,
                reference_bytes: 0,
                text_bytes: 0,
            },
            result: candidate.report,
            input_bytes: 0,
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
            changed: true,
        };
        Ok(RewriteOutput {
            bytes: output,
            report,
        })
    }
}

/// Compatibility spelling for a prepared canonical direct leaf.
pub type PreparedCommentStorageLeaf<'text> = PreparedCommentStorageLeafWrite<'text>;
/// Compatibility spelling used by reply-owner code.
pub type PreparedCommentStorageWrite<'text> = PreparedCommentStorageLeafWrite<'text>;

/// Prepare a canonical direct comment-storage leaf from bounded semantic
/// values.  No output allocation occurs before all wire and resource checks
/// have completed.
pub fn prepare_comment_storage_leaf_write<'text>(
    write: CommentStorageLeafWrite<'text>,
    options: DecodeOptions,
) -> Result<PreparedCommentStorageLeafWrite<'text>, DecodeError> {
    validate_leaf_write_options(options)?;
    if write.text.len() > options.max_text_bytes {
        return Err(DecodeError::resource(DecodeLimit::Text {
            observed: write.text.len(),
            maximum: options.max_text_bytes,
        }));
    }
    if write.author_present && write.author_identifier == 0 {
        return Err(DecodeError::invalid());
    }
    if write.storage_uuid.lower == 0 && write.storage_uuid.upper == 0 {
        return Err(DecodeError::invalid());
    }
    let output_bytes = comment_storage_leaf_output_len(write)?;
    let hard_bytes =
        usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_error| DecodeError::invalid())?;
    if output_bytes > hard_bytes {
        return Err(DecodeError::resource(DecodeLimit::OutputBytes {
            observed: output_bytes,
            maximum: hard_bytes,
        }));
    }
    if output_bytes > options.max_message_bytes {
        return Err(DecodeError::resource(DecodeLimit::OutputBytes {
            observed: output_bytes,
            maximum: options.max_message_bytes,
        }));
    }
    let report = comment_storage_leaf_report(write, output_bytes)?;
    ensure_leaf_report_limits(report, options)?;
    let requirements = RewriteExecutionRequirements {
        input_bytes: 0,
        output_bytes,
        fields: report.fields,
        work_bytes: report.work_bytes,
        max_depth: report.max_depth,
        references: report.references,
        replies: report.replies,
        reference_bytes: report.reference_bytes,
        allocations: 1,
        scratch_bytes: write.text.len(),
        retained_bytes: output_bytes,
    };
    ensure_rewrite_requirements_limits(requirements, options)?;
    Ok(PreparedCommentStorageLeafWrite {
        write,
        report,
        requirements,
        verify_options: options,
    })
}

/// One-shot canonical direct comment-storage leaf construction.
pub fn canonical_comment_storage_leaf(
    write: CommentStorageLeafWrite<'_>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_comment_storage_leaf_write(write, options)?;
    prepared.execute(prepared.execution_requirements().exact())
}

/// Compatibility spelling for canonical direct-leaf construction.
pub fn rewrite_comment_storage_leaf(
    write: CommentStorageLeafWrite<'_>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    canonical_comment_storage_leaf(write, options)
}

/// Canonical direct-leaf construction using raw IEEE-754 date bits.
pub fn canonical_comment_storage_leaf_from_values(
    text: &str,
    creation_date_seconds_bits: u64,
    author_identifier: u64,
    storage_uuid: UuidSnapshot,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    canonical_comment_storage_leaf(
        CommentStorageLeafWrite::from_seconds_bits(
            text,
            creation_date_seconds_bits,
            author_identifier,
            storage_uuid,
        ),
        options,
    )
}

/// Stable allocation-free fingerprint for an entire source payload.
///
/// This is the 64-bit FNV-1a byte fingerprint.  It is an optimistic
/// concurrency check only; callers that need cryptographic identity should
/// retain their own digest alongside the payload.
#[must_use]
pub fn comment_storage_source_fingerprint(source: &[u8]) -> u64 {
    let mut fingerprint = 14_695_981_039_346_656_037u64;
    for byte in source {
        fingerprint ^= u64::from(*byte);
        fingerprint = fingerprint.wrapping_mul(1_099_511_628_211u64);
    }
    fingerprint
}

/// Compatibility spelling for the leaf rewrite expectation.
#[must_use]
pub fn comment_storage_fingerprint(source: &[u8]) -> u64 {
    comment_storage_source_fingerprint(source)
}

fn validate_leaf_write_options(options: DecodeOptions) -> Result<(), DecodeError> {
    let hard_bytes =
        usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_error| DecodeError::invalid())?;
    if options.max_message_bytes > hard_bytes {
        return Err(DecodeError::resource(DecodeLimit::Bytes {
            observed: options.max_message_bytes,
            maximum: hard_bytes,
        }));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION_LIMIT {
        return Err(DecodeError::resource(DecodeLimit::Nesting {
            observed: options.recursion_limit,
            maximum: MAX_RECURSION_LIMIT,
        }));
    }
    Ok(())
}

fn canonical_text_field_len(text: &[u8]) -> Result<usize, DecodeError> {
    1usize
        .checked_add(encoded_varint_len(
            u64::try_from(text.len()).map_err(|_error| DecodeError::invalid())?,
        ))
        .and_then(|length| length.checked_add(text.len()))
        .ok_or_else(DecodeError::invalid)
}

pub(super) fn canonical_varint_field_len(number: u32, value: u64) -> Result<usize, DecodeError> {
    encoded_varint_len(u64::from(number) << 3)
        .checked_add(encoded_varint_len(value))
        .ok_or_else(DecodeError::invalid)
}

fn canonical_fixed64_field_len(number: u32) -> Result<usize, DecodeError> {
    encoded_varint_len((u64::from(number) << 3) | 1)
        .checked_add(8)
        .ok_or_else(DecodeError::invalid)
}

pub(super) fn canonical_bytes_field_len(
    number: u32,
    payload_len: usize,
) -> Result<usize, DecodeError> {
    encoded_varint_len((u64::from(number) << 3) | 2)
        .checked_add(encoded_varint_len(
            u64::try_from(payload_len).map_err(|_error| DecodeError::invalid())?,
        ))
        .and_then(|length| length.checked_add(payload_len))
        .ok_or_else(DecodeError::invalid)
}

fn canonical_reference_payload_len(identifier: u64) -> Result<usize, DecodeError> {
    canonical_varint_field_len(REFERENCE_IDENTIFIER_FIELD, identifier)
}

fn canonical_uuid_payload_len(uuid: UuidSnapshot) -> Result<usize, DecodeError> {
    canonical_varint_field_len(UUID_LOWER_FIELD, uuid.lower).and_then(|length| {
        canonical_varint_field_len(UUID_UPPER_FIELD, uuid.upper)
            .and_then(|upper| length.checked_add(upper).ok_or_else(DecodeError::invalid))
    })
}

fn comment_storage_leaf_output_len(
    write: CommentStorageLeafWrite<'_>,
) -> Result<usize, DecodeError> {
    let date_payload = canonical_fixed64_field_len(DATE_SECONDS_FIELD)?;
    let uuid_payload = canonical_uuid_payload_len(write.storage_uuid)?;
    let mut total = canonical_text_field_len(write.text.as_bytes())?;
    total = total
        .checked_add(canonical_bytes_field_len(
            CREATION_DATE_FIELD,
            date_payload,
        )?)
        .ok_or_else(DecodeError::invalid)?;
    if write.author_present {
        let author_payload = canonical_reference_payload_len(write.author_identifier)?;
        total = total
            .checked_add(canonical_bytes_field_len(AUTHOR_FIELD, author_payload)?)
            .ok_or_else(DecodeError::invalid)?;
    }
    total = total
        .checked_add(canonical_bytes_field_len(STORAGE_UUID_FIELD, uuid_payload)?)
        .ok_or_else(DecodeError::invalid)?;
    Ok(total)
}

fn comment_storage_leaf_report(
    write: CommentStorageLeafWrite<'_>,
    output_bytes: usize,
) -> Result<DecodeReport, DecodeError> {
    let date_payload = canonical_fixed64_field_len(DATE_SECONDS_FIELD)?;
    let uuid_payload = canonical_uuid_payload_len(write.storage_uuid)?;
    let author_payload = write
        .author_present
        .then(|| canonical_reference_payload_len(write.author_identifier))
        .transpose()?;
    let work_bytes = output_bytes
        .checked_add(date_payload)
        .and_then(|work| work.checked_add(author_payload.unwrap_or(0)))
        .and_then(|work| work.checked_add(uuid_payload))
        .ok_or_else(DecodeError::invalid)?;
    Ok(DecodeReport {
        source_bytes: output_bytes,
        // The author contributes both its archive field and the nested
        // `TSP.Reference.identifier` field.  The other leaf shape is six
        // fields: text, date, date.seconds, UUID, UUID.lower, UUID.upper.
        fields: 6 + 2 * usize::from(write.author_present),
        work_bytes,
        max_depth: 2,
        references: usize::from(write.author_present),
        replies: 0,
        reference_bytes: author_payload.unwrap_or(0),
        text_bytes: write.text.len(),
    })
}

pub(super) fn emit_comment_storage_leaf(
    output: &mut Vec<u8>,
    write: CommentStorageLeafWrite<'_>,
) -> Result<(), DecodeError> {
    let view = comment_storage_leaf_view(write);
    let maximum = buffa::MAX_MESSAGE_BYTES;
    let encoded = view
        .try_encode_bounded(maximum, output)
        .map_err(|_error| DecodeError::invalid())?;
    if usize::try_from(encoded).ok() != Some(output.len()) {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

fn comment_storage_leaf_view<'text>(
    write: CommentStorageLeafWrite<'text>,
) -> projection::CommentStorageArchiveView<'text> {
    let author = if write.author_present {
        buffa::MessageFieldView::set(projection::ReferenceView {
            identifier: write.author_identifier,
            ..Default::default()
        })
    } else {
        buffa::MessageFieldView::unset()
    };
    projection::CommentStorageArchiveView {
        text: Some(write.text),
        creation_date: buffa::MessageFieldView::set(projection::DateView {
            seconds: write.creation_date.seconds(),
            ..Default::default()
        }),
        author,
        storage_uuid: buffa::MessageFieldView::set(projection::UuidView {
            lower: write.storage_uuid.lower,
            upper: write.storage_uuid.upper,
            ..Default::default()
        }),
    }
}

fn measure_leaf_text_report(
    source_report: DecodeReport,
    source_len: usize,
    output_len: usize,
    replacement_text_len: usize,
) -> Result<DecodeReport, DecodeError> {
    let work_bytes = source_report
        .work_bytes
        .checked_sub(source_len)
        .and_then(|work| work.checked_add(output_len))
        .ok_or_else(DecodeError::invalid)?;
    Ok(DecodeReport {
        source_bytes: output_len,
        fields: source_report.fields,
        work_bytes,
        max_depth: source_report.max_depth,
        references: source_report.references,
        replies: source_report.replies,
        reference_bytes: source_report.reference_bytes,
        text_bytes: replacement_text_len,
    })
}

fn emit_leaf_text_rewrite(
    output: &mut Vec<u8>,
    source: &[u8],
    text_field: RawField,
    replacement: &[u8],
    replacement_field_len: usize,
    expected_length: usize,
) -> Result<(), DecodeError> {
    let source_text = source
        .get(text_field.payload_start..text_field.payload_end)
        .ok_or_else(DecodeError::invalid)?;
    if source_text == replacement {
        output.extend_from_slice(source);
        return if output.len() == expected_length {
            Ok(())
        } else {
            Err(DecodeError::invalid())
        };
    }
    output.extend_from_slice(
        source
            .get(..text_field.start)
            .ok_or_else(DecodeError::invalid)?,
    );
    output.push(0x0a);
    append_varint(
        output,
        u64::try_from(replacement.len()).map_err(|_error| DecodeError::invalid())?,
    );
    output.extend_from_slice(replacement);
    output.extend_from_slice(
        source
            .get(text_field.end..)
            .ok_or_else(DecodeError::invalid)?,
    );
    if replacement_field_len
        != canonical_text_field_len(replacement).map_err(|_error| DecodeError::invalid())?
    {
        return Err(DecodeError::invalid());
    }
    if output.len() == expected_length {
        Ok(())
    } else {
        Err(DecodeError::invalid())
    }
}
