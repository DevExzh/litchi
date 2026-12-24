use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, ReferenceSnapshot, StorageVisitor,
    TableDataListEntryRemoval, TableDataListEntryRemovalReport, TableDataListEntrySnapshot,
    decode_table_data_list_entry_in, decode_table_data_list_with_report,
    decode_table_data_list_with_visitor, next_field, reserve_exact,
};

/// Remove exactly one root comment-storage list entry after strict source
/// validation, preserving every unselected field byte and source order.
pub fn remove_table_data_list_entry(
    source: &[u8],
    removal: TableDataListEntryRemoval,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    Ok(remove_table_data_list_entry_with_report(source, removal, options)?.0)
}

/// Remove one root comment-storage entry and return exact aggregate reports.
pub fn remove_table_data_list_entry_with_report(
    source: &[u8],
    removal: TableDataListEntryRemoval,
    options: DecodeOptions,
) -> Result<(Vec<u8>, TableDataListEntryRemovalReport), DecodeError> {
    let (source_snapshot, source_report) = decode_table_data_list_with_report(source, options)?;
    if source_snapshot.list_type != 10 {
        return Err(DecodeError::invalid());
    }
    let mut budget = Budget::new(source, options)?;
    budget.message(source, 1)?;
    let mut remaining = source;
    let mut selected = None;
    while !remaining.is_empty() {
        let field_start = source.len() - remaining.len();
        let field = next_field(&mut remaining, &mut budget, 1)?.ok_or_else(DecodeError::invalid)?;
        let field_end = source.len() - remaining.len();
        if field.number != 3 {
            continue;
        }
        let entry_source = field.bytes()?;
        let entry = decode_table_data_list_entry_in(entry_source, &mut budget, 2)?;
        if entry.key != removal.key {
            continue;
        }
        validate_exact_comment_entry(entry_source, &mut budget, 2)?;
        if selected.is_some()
            || entry.ref_count != removal.ref_count
            || entry.comment_storage.map(ReferenceSnapshot::identifier)
                != Some(removal.comment_storage_identifier)
            || entry.string_value.is_some()
            || entry.reference.is_some()
            || entry.formula.is_some()
            || entry.format.is_some()
            || entry.custom_format.is_some()
            || entry.rich_text_payload.is_some()
            || entry.import_warning_set.is_some()
            || entry.cell_spec.is_some()
        {
            return Err(DecodeError::invalid());
        }
        selected = Some((field_start, field_end));
    }
    let (start, end) = selected.ok_or_else(DecodeError::invalid)?;
    let output_bytes = source
        .len()
        .checked_sub(end - start)
        .ok_or_else(DecodeError::invalid)?;
    let selection_report = budget.report();
    let copy_work = source
        .len()
        .checked_add(output_bytes)
        .ok_or_else(DecodeError::invalid)?;
    let candidate_work_upper = source_report
        .work_bytes
        .checked_add(selection_report.work_bytes)
        .and_then(|work| work.checked_add(copy_work))
        .and_then(|work| work.checked_add(output_bytes.checked_mul(4)?))
        .ok_or_else(DecodeError::invalid)?;
    let rewrite_work_bytes = candidate_work_upper;
    if rewrite_work_bytes > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: rewrite_work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    let mut output = Vec::new();
    reserve_exact(&mut output, output_bytes)?;
    output.extend_from_slice(&source[..start]);
    output.extend_from_slice(&source[end..]);
    let (result_snapshot, result_report) = decode_table_data_list_with_report(&output, options)?;
    if result_snapshot.list_type != 10 {
        return Err(DecodeError::invalid());
    }
    let mut verifier = RemovedListEntryVerifier {
        removal,
        matching_keys: 0,
    };
    let (_verified, verification_report) =
        decode_table_data_list_with_visitor(&output, options, &mut verifier)?;
    if verifier.matching_keys != 0 {
        return Err(DecodeError::invalid());
    }
    Ok((
        output,
        TableDataListEntryRemovalReport {
            source: source_report,
            selection: selection_report,
            result: result_report,
            verification: verification_report,
            output_bytes,
            rewrite_work_bytes: source_report
                .work_bytes
                .checked_add(selection_report.work_bytes)
                .and_then(|work| work.checked_add(copy_work))
                .and_then(|work| work.checked_add(result_report.work_bytes))
                .and_then(|work| work.checked_add(verification_report.work_bytes))
                .ok_or_else(DecodeError::invalid)?,
        },
    ))
}

fn validate_exact_comment_entry(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 | 2 => {
                let _ = field.varint()?;
            },
            10 => validate_exact_reference(field.bytes()?, budget, child_depth)?,
            _ => return Err(DecodeError::invalid()),
        }
    }
    Ok(())
}

fn validate_exact_reference(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1..=3 => {
                let _ = field.varint()?;
            },
            _ => return Err(DecodeError::invalid()),
        }
    }
    Ok(())
}

struct RemovedListEntryVerifier {
    removal: TableDataListEntryRemoval,
    matching_keys: usize,
}

impl StorageVisitor for RemovedListEntryVerifier {
    fn visit_list_entry(
        &mut self,
        entry: TableDataListEntrySnapshot<'_>,
    ) -> Result<(), DecodeError> {
        if entry.key == self.removal.key {
            self.matching_keys = self
                .matching_keys
                .checked_add(1)
                .ok_or_else(DecodeError::invalid)?;
        }
        Ok(())
    }
}
