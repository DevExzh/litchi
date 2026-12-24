use super::{
    BodyFootnoteEntryWrite, BodyFootnoteTableRewriteReport, BodyFootnoteTableSnapshot,
    BodyFootnoteTableWrite, Budget, DecodeError, DecodeLimit, DecodeOptions, ParsedEntry, RawField,
    TABLE_ENTRIES_FIELD, append_field_bytes, canonical_entry_payload,
    decode_body_footnote_table_with_report, field_bytes_len, parse_entry_unmetered,
    parse_field_unmetered, reserve_output, scan_table_fields, size_of, validate_input,
};

/// Rewrite body-footnote table entries while retaining all untouched source
/// fields and nested entry bytes.
pub fn rewrite_body_footnote_table(
    source: &[u8],
    write: BodyFootnoteTableWrite<'_, '_>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    Ok(rewrite_body_footnote_table_with_report(source, write, options)?.0)
}

/// Rewrite body-footnote table entries with source/result reports and a
/// candidate strict readback performed before returning the output.
pub fn rewrite_body_footnote_table_with_report(
    source: &[u8],
    write: BodyFootnoteTableWrite<'_, '_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, BodyFootnoteTableRewriteReport), DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let (fields, source_entries) = scan_table_fields(source, options, &mut budget)?;
    let source_report = budget.report(source_entries.len());
    validate_requested_entries(write.entries(), options, &mut budget)?;
    let output_bytes = measured_table_output(&fields, source_entries.len(), write.entries())?;
    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::limit(DecodeLimit::OutputBytes {
            observed: output_bytes,
            maximum: options.max_output_bytes,
        }));
    }
    let rewrite_work_bytes = source
        .len()
        .checked_add(output_bytes)
        .and_then(|value| value.checked_add(source_entries.len().saturating_mul(16)))
        .and_then(|value| value.checked_add(write.entries().len().saturating_mul(16)))
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::WorkBytes {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    let total_work = budget
        .work_bytes
        .checked_add(rewrite_work_bytes)
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::WorkBytes {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    if total_work > options.max_work_bytes {
        return Err(DecodeError::limit(DecodeLimit::WorkBytes {
            observed: total_work,
            maximum: options.max_work_bytes,
        }));
    }
    let mut output = reserve_output(output_bytes)?;
    emit_table(&fields, source_entries.len(), write.entries(), &mut output)?;
    if output.len() != output_bytes {
        return Err(DecodeError::candidate());
    }
    let candidate_options = options
        .with_max_output_bytes(options.max_output_bytes.max(output.len()))
        .with_max_entries(options.max_entries.max(write.entries().len()))
        .with_max_input_bytes(options.max_input_bytes.max(output.len()));
    let (candidate, result_report) =
        decode_body_footnote_table_with_report(&output, candidate_options)?;
    verify_candidate_entries(candidate, write.entries())?;
    let inserted = write
        .entries()
        .iter()
        .filter(|entry| !entry.preserves_raw())
        .count();
    let removed = source_entries.len().saturating_sub(write.entries().len());
    let scratch_bytes = fields
        .len()
        .checked_mul(size_of::<RawField<'_>>())
        .and_then(|value| {
            value.checked_add(
                source_entries
                    .len()
                    .saturating_mul(size_of::<ParsedEntry>()),
            )
        })
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::WorkBytes {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    Ok((
        output,
        BodyFootnoteTableRewriteReport {
            source: source_report,
            result: result_report,
            output_bytes,
            rewrite_work_bytes,
            entries_before: source_entries.len(),
            entries_after: write.entries().len(),
            inserted,
            removed,
            retained_bytes: output_bytes,
            scratch_bytes,
            allocations: 1,
        },
    ))
}

/// Compatibility alias using the shorter table spelling.
pub fn rewrite_footnote_table_with_report(
    source: &[u8],
    write: BodyFootnoteTableWrite<'_, '_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, BodyFootnoteTableRewriteReport), DecodeError> {
    rewrite_body_footnote_table_with_report(source, write, options)
}

fn validate_requested_entries(
    entries: &[BodyFootnoteEntryWrite<'_>],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    if entries.len() > options.max_entries {
        return Err(DecodeError::limit(DecodeLimit::Entries {
            observed: entries.len(),
            maximum: options.max_entries,
        }));
    }
    let mut previous_index = None;
    for (index, entry) in entries.iter().copied().enumerate() {
        if previous_index.is_some_and(|previous| previous >= entry.character_index) {
            return Err(DecodeError::ordering());
        }
        if entries[..index]
            .iter()
            .any(|previous| previous.reference_identifier == entry.reference_identifier)
        {
            return Err(DecodeError::duplicate_key(
                "body footnote reference identifier",
            ));
        }
        previous_index = Some(entry.character_index);
        budget.charge_work(16)?;
        if entry.preserves_raw() {
            let raw = entry.raw.ok_or_else(DecodeError::candidate)?;
            let parsed = parse_entry_unmetered(raw).map_err(|_| DecodeError::candidate())?;
            if parsed.character_index != entry.character_index
                || parsed.reference_identifier != entry.reference_identifier
            {
                return Err(DecodeError::candidate());
            }
            let field_raw = entry.field_raw.ok_or_else(DecodeError::candidate)?;
            let parsed_field = parse_field_unmetered(&mut &field_raw[..])
                .map_err(|_| DecodeError::candidate())?
                .ok_or_else(DecodeError::candidate)?;
            if parsed_field.number != TABLE_ENTRIES_FIELD || parsed_field.payload != Some(raw) {
                return Err(DecodeError::candidate());
            }
        }
    }
    Ok(())
}

fn measured_table_output(
    fields: &[RawField<'_>],
    source_entries: usize,
    requested: &[BodyFootnoteEntryWrite<'_>],
) -> Result<usize, DecodeError> {
    let unknown_bytes = fields
        .iter()
        .filter(|field| field.number != TABLE_ENTRIES_FIELD)
        .try_fold(0usize, |total, field| total.checked_add(field.raw.len()))
        .ok_or_else(|| DecodeError::wire("body table output size overflow"))?;
    let requested_bytes =
        requested
            .iter()
            .try_fold(0usize, |total, entry| -> Result<usize, DecodeError> {
                let length = entry_field_length(*entry)?;
                total
                    .checked_add(length)
                    .ok_or_else(|| DecodeError::wire("body table output size overflow"))
            })?;
    let _ = source_entries;
    unknown_bytes
        .checked_add(requested_bytes)
        .ok_or_else(|| DecodeError::wire("body table output size overflow"))
}

fn entry_field_length(entry: BodyFootnoteEntryWrite<'_>) -> Result<usize, DecodeError> {
    if let Some(raw) = entry.field_raw {
        return Ok(raw.len());
    }
    let payload = canonical_entry_payload(entry.character_index, entry.reference_identifier);
    field_bytes_len(TABLE_ENTRIES_FIELD, payload.len())
}

fn emit_table(
    fields: &[RawField<'_>],
    source_entries: usize,
    requested: &[BodyFootnoteEntryWrite<'_>],
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut requested_index = 0usize;
    let mut source_entry_index = 0usize;
    for field in fields {
        if field.number != TABLE_ENTRIES_FIELD {
            output.extend_from_slice(field.raw);
            continue;
        }
        if let Some(entry) = requested.get(requested_index).copied() {
            emit_entry(entry, output)?;
            requested_index = requested_index.saturating_add(1);
        }
        source_entry_index = source_entry_index.saturating_add(1);
    }
    if source_entry_index != source_entries {
        return Err(DecodeError::candidate());
    }
    while let Some(entry) = requested.get(requested_index).copied() {
        emit_entry(entry, output)?;
        requested_index = requested_index.saturating_add(1);
    }
    Ok(())
}

fn emit_entry(entry: BodyFootnoteEntryWrite<'_>, output: &mut Vec<u8>) -> Result<(), DecodeError> {
    if let Some(raw) = entry.field_raw {
        output.extend_from_slice(raw);
        return Ok(());
    }
    let payload = canonical_entry_payload(entry.character_index, entry.reference_identifier);
    append_field_bytes(output, TABLE_ENTRIES_FIELD, &payload);
    Ok(())
}

fn verify_candidate_entries(
    candidate: BodyFootnoteTableSnapshot<'_>,
    requested: &[BodyFootnoteEntryWrite<'_>],
) -> Result<(), DecodeError> {
    if candidate.len() != requested.len() {
        return Err(DecodeError::candidate());
    }
    for (actual, expected) in candidate.entries().zip(requested.iter().copied()) {
        if actual.character_index() != expected.character_index
            || actual.reference_identifier() != expected.reference_identifier
        {
            return Err(DecodeError::candidate());
        }
    }
    Ok(())
}
