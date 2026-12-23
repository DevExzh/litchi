use super::{
    Budget, DecodeError, DecodeOptions, FOOTERS_FIELD, HEADERS_FIELD, REFERENCE_DEPTH, ROOT_DEPTH,
    RewriteReport, SectionTemplateWrite, WireResourceLimit, encoded_varint_len, next_field,
    parse_unmetered_field, scan_reference, scan_template, scan_template_expected, validate_input,
};
#[cfg(test)]
use std::cell::Cell;

/// Rewrite both repeated reference lists while preserving every unrelated raw
/// source field.  The request must contain exactly one replacement for each
/// source header/footer occurrence; it may use borrowed records from another
/// source, but each record is strictly validated before any output allocation.
pub fn rewrite_section_template(
    source: &[u8],
    write: SectionTemplateWrite<'_>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    Ok(rewrite_section_template_with_report(source, write, options)?.0)
}

/// Rewrite a section-template payload with exact output/report accounting.
pub fn rewrite_section_template_with_report(
    source: &[u8],
    write: SectionTemplateWrite<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let source_shape = scan_template(source, options, &mut budget)?;
    if source_shape.headers != write.headers.len() || source_shape.footers != write.footers.len() {
        return Err(DecodeError::missing_required(
            "one replacement per header/footer reference",
        ));
    }
    let mut replacement_fields = 0usize;
    let mut replacement_bytes = 0usize;
    for replacement in write.headers.iter().chain(write.footers.iter()) {
        let fields_before = budget.fields;
        scan_reference(replacement.raw, options, &mut budget)?;
        replacement_fields = replacement_fields
            .checked_add(budget.fields.saturating_sub(fields_before))
            .ok_or_else(|| {
                DecodeError::limit(WireResourceLimit::Fields {
                    observed: usize::MAX,
                    maximum: options.max_fields,
                })
            })?;
        replacement_bytes = replacement_bytes
            .checked_add(replacement.raw.len())
            .ok_or_else(|| {
                DecodeError::limit(WireResourceLimit::WorkBytes {
                    observed: usize::MAX,
                    maximum: options.max_work_bytes,
                })
            })?;
    }

    let output_bytes = measure_template(source, write, options, &mut budget)?;
    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::limit(WireResourceLimit::OutputBytes {
            observed: output_bytes,
            maximum: options.max_output_bytes,
        }));
    }

    // Check the exact candidate traversal before reserving output.  The
    // checks do not mutate the report; the candidate scan after allocation
    // charges these same counters exactly once on the shared budget.
    let candidate_fields = source_shape
        .root_fields
        .checked_add(replacement_fields)
        .ok_or_else(|| {
            DecodeError::limit(WireResourceLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields,
            })
        })?;
    let candidate_work = output_bytes
        .saturating_mul(2)
        .checked_add(replacement_bytes.saturating_mul(2))
        .ok_or_else(|| {
            DecodeError::limit(WireResourceLimit::WorkBytes {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    budget.ensure_fields(candidate_fields)?;
    let emission_work = source.len().saturating_add(output_bytes);
    budget.ensure_work(candidate_work.saturating_add(emission_work))?;
    budget.ensure_depth(budget.max_depth.max(REFERENCE_DEPTH))?;
    budget.ensure_references(source_shape.headers.saturating_add(source_shape.footers))?;
    budget.charge_work(emission_work)?;

    let mut output = reserve_output(output_bytes)?;
    budget.record_allocation(output_bytes);
    emit_template(source, write, &mut output)?;
    if output.len() != output_bytes {
        return Err(DecodeError::projection());
    }
    let changed = source != output;
    let candidate_options = DecodeOptions {
        max_input_bytes: options.max_input_bytes.max(output.len()),
        ..options
    };
    let candidate_shape =
        scan_template_expected(&output, candidate_options, &mut budget, Some(write))?;
    if candidate_shape.headers != source_shape.headers
        || candidate_shape.footers != source_shape.footers
    {
        return Err(DecodeError::projection());
    }
    Ok((
        output,
        budget.rewrite_report(source.len(), output_bytes, changed),
    ))
}

/// Compatibility alias using the native archive name.
pub fn rewrite_section_template_archive(
    source: &[u8],
    write: SectionTemplateWrite<'_>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    rewrite_section_template(source, write, options)
}

fn measure_template(
    source: &[u8],
    write: SectionTemplateWrite<'_>,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    // Sizing is a complete second wire traversal.  Charge its source span
    // explicitly so a large interleaved unknown-field envelope cannot make
    // the pre-allocation pass appear free in the aggregate work report.
    budget.charge_work(source.len())?;
    let mut remaining = source;
    let mut header_index = 0usize;
    let mut footer_index = 0usize;
    let mut output_bytes = 0usize;
    while let Some(field) = next_field(&mut remaining, options.recursion_limit, ROOT_DEPTH, budget)?
    {
        let replacement = match field.number {
            HEADERS_FIELD => {
                let replacement = write
                    .headers
                    .get(header_index)
                    .ok_or_else(DecodeError::projection)?;
                header_index = header_index.saturating_add(1);
                replacement.raw
            },
            FOOTERS_FIELD => {
                let replacement = write
                    .footers
                    .get(footer_index)
                    .ok_or_else(DecodeError::projection)?;
                footer_index = footer_index.saturating_add(1);
                replacement.raw
            },
            _ => {
                output_bytes = output_bytes.checked_add(field.raw_len).ok_or_else(|| {
                    DecodeError::limit(WireResourceLimit::OutputBytes {
                        observed: usize::MAX,
                        maximum: options.max_output_bytes,
                    })
                })?;
                continue;
            },
        };
        let field_len = encoded_varint_len((u64::from(field.number) << 3) | 2)
            .saturating_add(encoded_varint_len(replacement.len() as u64))
            .saturating_add(replacement.len());
        output_bytes = output_bytes.checked_add(field_len).ok_or_else(|| {
            DecodeError::limit(WireResourceLimit::OutputBytes {
                observed: usize::MAX,
                maximum: options.max_output_bytes,
            })
        })?;
        if output_bytes > options.max_output_bytes {
            return Err(DecodeError::limit(WireResourceLimit::OutputBytes {
                observed: output_bytes,
                maximum: options.max_output_bytes,
            }));
        }
    }
    if header_index != write.headers.len() || footer_index != write.footers.len() {
        return Err(DecodeError::projection());
    }
    Ok(output_bytes)
}

fn emit_template(
    source: &[u8],
    write: SectionTemplateWrite<'_>,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut remaining = source;
    let mut header_index = 0usize;
    let mut footer_index = 0usize;
    while !remaining.is_empty() {
        let field = parse_unmetered_field(&mut remaining).map_err(|_| DecodeError::projection())?;
        let field = field.ok_or_else(DecodeError::projection)?;
        match field.number {
            HEADERS_FIELD => {
                let replacement = write
                    .headers
                    .get(header_index)
                    .ok_or_else(DecodeError::projection)?;
                append_length_field(output, HEADERS_FIELD, replacement.raw);
                header_index = header_index.saturating_add(1);
            },
            FOOTERS_FIELD => {
                let replacement = write
                    .footers
                    .get(footer_index)
                    .ok_or_else(DecodeError::projection)?;
                append_length_field(output, FOOTERS_FIELD, replacement.raw);
                footer_index = footer_index.saturating_add(1);
            },
            _ => output.extend_from_slice(field.raw),
        }
    }
    if header_index != write.headers.len() || footer_index != write.footers.len() {
        return Err(DecodeError::projection());
    }
    Ok(())
}

fn reserve_output(amount: usize) -> Result<Vec<u8>, DecodeError> {
    #[cfg(test)]
    OUTPUT_ALLOCATIONS.with(|count| count.set(count.get().saturating_add(1)));
    let mut output = Vec::new();
    output
        .try_reserve_exact(amount)
        .map_err(|_| DecodeError::allocation(amount))?;
    if output.capacity() != amount {
        return Err(DecodeError::allocation(amount));
    }
    Ok(output)
}

#[cfg(test)]
thread_local! {
    static OUTPUT_ALLOCATIONS: Cell<usize> = const { Cell::new(0) };
}

#[cfg(test)]
pub(super) fn reset_output_allocations() {
    OUTPUT_ALLOCATIONS.with(|count| count.set(0));
}

#[cfg(test)]
pub(super) fn output_allocations() -> usize {
    OUTPUT_ALLOCATIONS.with(Cell::get)
}

fn append_length_field(output: &mut Vec<u8>, number: u32, payload: &[u8]) {
    append_varint(output, (u64::from(number) << 3) | 2);
    append_varint(output, payload.len() as u64);
    output.extend_from_slice(payload);
}

fn append_varint(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = (value & 0x7f) as u8;
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        output.push(byte);
        if value == 0 {
            return;
        }
    }
}
