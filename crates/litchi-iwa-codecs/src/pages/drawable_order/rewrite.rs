use super::{
    Budget, DRAWABLES_FIELD, DecodeError, DecodeOptions, DrawableOrderWrite, IdentifierIter,
    ROOT_DEPTH, ReferenceIter, RewriteReport, WireResourceLimit, decode_drawable_order,
    find_reference_field, next_field, parse_unmetered_field, scan_order, validate_input,
};
#[cfg(test)]
use std::cell::Cell;

/// Rewrite the complete order using an exact identifier permutation.
pub fn rewrite_drawable_order(
    source: &[u8],
    write: DrawableOrderWrite<'_>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    Ok(rewrite_drawable_order_with_report(source, write, options)?.0)
}

/// Rewrite the exact identifier permutation with one final output allocation.
pub fn rewrite_drawable_order_with_report(
    source: &[u8],
    write: DrawableOrderWrite<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let references = scan_order(source, options, &mut budget)?;
    validate_permutation(source, references, write.identifiers, options, &mut budget)?;
    let changed = !identifiers_equal(source, write.identifiers, references, options, &mut budget)?;

    let output_bytes = measure_order(source, references, write.identifiers, options, &mut budget)?;
    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::limit(WireResourceLimit::OutputBytes {
            observed: output_bytes,
            maximum: options.max_output_bytes,
        }));
    }

    // Charge the exact emission and candidate-readback shapes before the sole
    // output allocation. The emission itself is allocation-free and copies
    // only source spans plus rewritten identifiers.
    preflight_order(source, references, write.identifiers, options, &mut budget)?;
    // The candidate has the same complete field/reference shape as the
    // source; precharge that strict readback before reserving output. The
    // post-allocation verification below uses a fresh borrowed decoder so no
    // resource limit can first fail after publication-sized allocation.
    let candidate_shape_references = scan_order(source, options, &mut budget)?;
    if candidate_shape_references != references {
        return Err(DecodeError::projection());
    }
    let mut output = reserve_output(output_bytes)?;
    budget.record_allocation(output_bytes);
    emit_order(source, references, write.identifiers, &mut output)?;
    debug_assert_eq!(output.len(), output_bytes);

    let candidate = decode_drawable_order(&output, options_for_candidate(&output, options))?;
    if candidate.len() != references
        || !candidate
            .identifiers()
            .eq(write.identifiers.iter().copied())
    {
        return Err(DecodeError::projection());
    }
    Ok((
        output,
        budget.rewrite_report(source.len(), output_bytes, changed),
    ))
}

/// Compatibility alias spelling for the complete schema archive.
pub fn rewrite_drawables_z_order(
    source: &[u8],
    write: DrawableOrderWrite<'_>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    rewrite_drawable_order(source, write, options)
}

/// Compatibility alias with exact accounting.
pub fn rewrite_drawables_z_order_with_report(
    source: &[u8],
    write: DrawableOrderWrite<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    rewrite_drawable_order_with_report(source, write, options)
}

fn options_for_candidate(source: &[u8], options: DecodeOptions) -> DecodeOptions {
    DecodeOptions {
        max_input_bytes: options.max_input_bytes.max(source.len()),
        ..options
    }
}

fn validate_permutation(
    source: &[u8],
    references: usize,
    requested: &[u64],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    if requested.len() != references {
        return Err(DecodeError::invalid_permutation());
    }
    for (index, &identifier) in requested.iter().enumerate() {
        if identifier == 0 {
            return Err(DecodeError::invalid_permutation());
        }
        for &previous in &requested[..index] {
            budget.charge_work(8)?;
            if previous == identifier {
                return Err(DecodeError::duplicate_identifier_error(identifier));
            }
        }
        let mut found = false;
        // Each requested identifier reparses the source order. Charge the
        // complete source span so large interleaved unknown fields cannot make
        // this allocation-free O(n²) validation appear constant-cost.
        budget.charge_work(source.len())?;
        for (source_index, current) in source.iter_identifiers().enumerate() {
            // The source scan has already charged wire traversal. This
            // comparison charge bounds the O(n²) no-scratch permutation
            // check without allocating a set.
            budget.charge_work(8)?;
            if source_index >= references {
                break;
            }
            if current == identifier {
                found = true;
                break;
            }
        }
        if !found {
            return Err(DecodeError::invalid_permutation());
        }
    }
    let _ = options;
    Ok(())
}

fn measure_order(
    source: &[u8],
    references: usize,
    requested: &[u64],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    budget.charge_message(source.len(), ROOT_DEPTH)?;
    let mut remaining = source;
    let mut index = 0usize;
    let mut output_bytes = 0usize;
    while let Some(field) = next_field(&mut remaining, options.recursion_limit, ROOT_DEPTH, budget)?
    {
        let raw_len = field.raw_len;
        let replacement = if field.number == DRAWABLES_FIELD {
            field.length_delimited()?;
            budget.charge_reference(options.max_references)?;
            let raw = find_reference_field(source, requested[index])?;
            budget.charge_work(source.len().saturating_add(raw.len()).saturating_add(8))?;
            index = index.saturating_add(1);
            raw.len()
        } else {
            raw_len
        };
        output_bytes = output_bytes.checked_add(replacement).ok_or_else(|| {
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
    if index != references {
        return Err(DecodeError::invalid_permutation());
    }
    Ok(output_bytes)
}

fn preflight_order(
    source: &[u8],
    references: usize,
    requested: &[u64],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    // This is the same complete source traversal used by emission. Keeping it
    // separate ensures all field/work/depth ceilings fail before allocation.
    let measured = measure_order(source, references, requested, options, budget)?;
    if measured > options.max_output_bytes {
        return Err(DecodeError::limit(WireResourceLimit::OutputBytes {
            observed: measured,
            maximum: options.max_output_bytes,
        }));
    }
    Ok(())
}

fn emit_order(
    source: &[u8],
    references: usize,
    requested: &[u64],
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut remaining = source;
    let mut index = 0usize;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let field = parse_unmetered_field(&mut remaining)
            .map_err(|_| DecodeError::projection())?
            .ok_or_else(DecodeError::projection)?;
        let end = source.len() - remaining.len();
        if field.number != DRAWABLES_FIELD {
            output.extend_from_slice(&source[start..end]);
            continue;
        }
        output.extend_from_slice(find_reference_field(source, requested[index])?);
        index = index.saturating_add(1);
    }
    if index != references {
        return Err(DecodeError::projection());
    }
    Ok(())
}

fn identifiers_equal(
    source: &[u8],
    requested: &[u64],
    references: usize,
    _options: DecodeOptions,
    budget: &mut Budget,
) -> Result<bool, DecodeError> {
    if requested.len() != references {
        return Ok(false);
    }
    budget.charge_work(source.len())?;
    for (index, current) in source.iter_identifiers().enumerate() {
        budget.charge_work(8)?;
        if index >= requested.len() || current != requested[index] {
            return Ok(false);
        }
    }
    Ok(true)
}

pub(super) fn has_identifier_before(
    source: &[u8],
    occurrence: usize,
    target: u64,
    budget: &mut Budget,
) -> Result<bool, DecodeError> {
    budget.charge_work(source.len())?;
    for identifier in source.iter_identifiers().take(occurrence) {
        budget.charge_work(8)?;
        if identifier == target {
            return Ok(true);
        }
    }
    Ok(false)
}

trait IdentifierSourceExt {
    fn iter_identifiers(&self) -> IdentifierIter<'_>;
}

impl IdentifierSourceExt for [u8] {
    fn iter_identifiers(&self) -> IdentifierIter<'_> {
        IdentifierIter {
            references: ReferenceIter {
                remaining: self,
                yielded: 0,
                maximum: usize::MAX,
            },
        }
    }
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
