use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, ThemeExtension, ThemeReferenceSnapshot,
    append_reference_field, encoded_reference_field_len, extension_field,
    extension_reference_field, field_overflow, next_field, output_overflow, reference_snapshot,
    retained_overflow, size_of, validate_options, validate_theme_extension, work_overflow,
};

/// One source-preserving emission selected while rewriting a repeated
/// TSP.Reference field.
#[derive(Debug, Clone, Copy)]
enum ReferenceEmission<'source> {
    Raw(&'source [u8]),
    Canonical(ThemeReferenceSnapshot),
}

/// Find the source record that supplies one requested reference.
///
/// A reference list can be reordered while its individual `TSP.Reference`
/// records carry unknown nested fields. Matching by the requested semantic
/// value and its occurrence number lets the rewrite retain those complete
/// source records for arbitrary permutations and repeated values. The helper
/// deliberately borrows the source; it does not build an unbounded side table
/// before the rewrite budget has admitted the traversal.
fn raw_reference_for_desired<'source>(
    source: &'source [u8],
    field_number: u32,
    references: &[ThemeReferenceSnapshot],
    desired_index: usize,
    budget: &mut Option<&mut Budget>,
) -> Result<Option<&'source [u8]>, DecodeError> {
    let desired = references[desired_index];
    let mut desired_occurrence = 0usize;
    for reference in &references[..desired_index] {
        if let Some(budget) = budget.as_deref_mut() {
            // Matching the requested occurrence scans the already requested
            // prefix for every desired slot. This is intentionally charged:
            // duplicate-heavy reorder requests otherwise hide an O(n²)
            // comparison pass outside the aggregate work ledger.
            budget.charge_work(size_of::<ThemeReferenceSnapshot>())?;
        }
        if *reference == desired {
            desired_occurrence = desired_occurrence
                .checked_add(1)
                .ok_or_else(|| field_overflow(usize::MAX))?;
        }
    }
    let mut occurrence = 0usize;
    let mut cursor = 0usize;
    while cursor < source.len() {
        let field = next_field(source, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("theme extension source changed after scan"))?;
        if let Some(budget) = budget.as_deref_mut() {
            // This pass is a source traversal in addition to the emitting
            // pass. Charge it before any caller-owned output is allocated.
            budget.field()?;
            budget.charge_work(field.span.end - field.span.start)?;
        }
        if field.number != field_number {
            continue;
        }
        if reference_snapshot(field.span.payload(source)) != desired {
            continue;
        }
        if occurrence == desired_occurrence {
            return Ok(Some(&source[field.span.start..field.span.end]));
        }
        occurrence = occurrence
            .checked_add(1)
            .ok_or_else(|| field_overflow(usize::MAX))?;
    }
    Ok(None)
}

fn walk_reference_rewrite<'source, F>(
    source: &'source [u8],
    field_number: u32,
    references: &[ThemeReferenceSnapshot],
    mut budget: Option<&mut Budget>,
    mut emit: F,
) -> Result<(usize, usize), DecodeError>
where
    F: FnMut(ReferenceEmission<'source>) -> Result<(), DecodeError>,
{
    let mut source_fields = 0usize;
    let mut source_wire_bytes = 0usize;
    let mut desired = 0usize;
    let mut cursor = 0usize;
    while cursor < source.len() {
        let field = next_field(source, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("theme extension source changed after scan"))?;
        source_fields = source_fields
            .checked_add(1)
            .ok_or_else(|| field_overflow(usize::MAX))?;
        let span_bytes = field.span.end - field.span.start;
        source_wire_bytes = source_wire_bytes
            .checked_add(span_bytes)
            .ok_or_else(|| work_overflow(usize::MAX))?;
        if let Some(budget) = budget.as_deref_mut() {
            budget.field()?;
            budget.charge_work(span_bytes)?;
        }

        let raw = &source[field.span.start..field.span.end];
        if field.number == field_number {
            if desired < references.len() {
                // The requested sequence, rather than source order, controls
                // the output slot. If a semantically matching source record
                // exists, retain its complete raw bytes even when it came
                // from a different source slot.
                if let Some(raw) = raw_reference_for_desired(
                    source,
                    field_number,
                    references,
                    desired,
                    &mut budget,
                )? {
                    emit(ReferenceEmission::Raw(raw))?;
                } else {
                    emit(ReferenceEmission::Canonical(references[desired]))?;
                }
            }
            desired = desired
                .checked_add(1)
                .ok_or_else(|| field_overflow(usize::MAX))?;
        } else {
            emit(ReferenceEmission::Raw(raw))?;
        }
    }
    while desired < references.len() {
        if let Some(raw) =
            raw_reference_for_desired(source, field_number, references, desired, &mut budget)?
        {
            emit(ReferenceEmission::Raw(raw))?;
        } else {
            emit(ReferenceEmission::Canonical(references[desired]))?;
        }
        desired = desired
            .checked_add(1)
            .ok_or_else(|| field_overflow(usize::MAX))?;
    }
    Ok((source_fields, source_wire_bytes))
}

fn reference_emission_len(field_number: u32, emission: ReferenceEmission<'_>) -> usize {
    match emission {
        ReferenceEmission::Raw(bytes) => bytes.len(),
        ReferenceEmission::Canonical(reference) => {
            encoded_reference_field_len(field_number, reference)
        },
    }
}

pub(super) fn measure_reference_list_payload(
    source: &[u8],
    field_number: u32,
    references: &[ThemeReferenceSnapshot],
    budget: Option<&mut Budget>,
) -> Result<usize, DecodeError> {
    let mut output_bytes = 0usize;
    let mut canonical_fields = 0usize;
    let mut budget = budget;
    walk_reference_rewrite(
        source,
        field_number,
        references,
        budget.as_deref_mut(),
        |emission| {
            if matches!(emission, ReferenceEmission::Canonical(_)) {
                canonical_fields = canonical_fields
                    .checked_add(1)
                    .ok_or_else(|| field_overflow(usize::MAX))?;
            }
            output_bytes = output_bytes
                .checked_add(reference_emission_len(field_number, emission))
                .ok_or_else(|| output_overflow(usize::MAX))?;
            Ok(())
        },
    )?;
    if let Some(budget) = budget {
        for _ in 0..canonical_fields {
            budget.field()?;
        }
        // The caller will later reserve/copy this exact payload. Account its
        // encoding work while the source is still borrowed and no output Vec
        // exists.
        budget.charge_work(output_bytes)?;
    }
    Ok(output_bytes)
}

pub(super) fn emit_reference_list_payload(
    source: &[u8],
    field_number: u32,
    references: &[ThemeReferenceSnapshot],
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    walk_reference_rewrite(source, field_number, references, None, |emission| {
        match emission {
            ReferenceEmission::Raw(bytes) => output.extend_from_slice(bytes),
            ReferenceEmission::Canonical(reference) => {
                append_reference_field(output, field_number, reference);
            },
        }
        Ok(())
    })?;
    Ok(())
}

/// Replace one repeated TSP.Reference list inside a theme extension.
///
/// The input is the raw payload returned by one of the extension accessors.
/// Every other extension field, including unknown and complex fill/shadow
/// records, is copied byte-for-byte. Existing selected records are also
/// copied byte-for-byte when their known reference fields match the requested
/// source-order sequence; this preserves unknown nested fields in untouched
/// `TSP.Reference` records while still allowing insertions, removals, and
/// replacements.
pub fn rewrite_theme_extension_reference_list(
    source: &[u8],
    extension: ThemeExtension,
    field_number: u32,
    references: &[ThemeReferenceSnapshot],
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let extension_field = extension_field(extension);
    if !extension_reference_field(extension, field_number) {
        return Err(DecodeError::invalid(format!(
            "field {field_number} is not a TSP.Reference list in this theme extension"
        )));
    }
    validate_options(source, options)?;
    let mut budget = Budget::new(source, options);
    validate_theme_extension(source, extension_field, 1, &mut budget)?;
    if options.max_allocations < 1 {
        return Err(DecodeError::resource(
            DecodeLimit::Allocations,
            1,
            options.max_allocations,
        ));
    }

    // Admit the replacement values and the first source walk before sizing
    // the candidate. The second source walk is the fallible-free emitter.
    for reference in references {
        let encoded = encoded_reference_field_len(field_number, *reference);
        budget.field()?;
        budget.charge_work(encoded)?;
    }

    let mut output_bytes = 0usize;
    walk_reference_rewrite(
        source,
        field_number,
        references,
        Some(&mut budget),
        |emission| {
            let bytes = match emission {
                ReferenceEmission::Raw(bytes) => bytes.len(),
                ReferenceEmission::Canonical(reference) => {
                    encoded_reference_field_len(field_number, reference)
                },
            };
            output_bytes = output_bytes
                .checked_add(bytes)
                .ok_or_else(|| output_overflow(options.max_output_bytes))?;
            if output_bytes > options.max_output_bytes {
                return Err(DecodeError::resource(
                    DecodeLimit::OutputBytes,
                    output_bytes,
                    options.max_output_bytes,
                ));
            }
            Ok(())
        },
    )?;

    // The emitter reparses the source, repeats the duplicate/reorder matcher,
    // and walks the replacement slice once more. Reuse the budgeted sizing
    // helper so every source scan, occurrence-prefix comparison, canonical
    // field, and output byte is admitted before the output Vec exists.
    let replay_bytes =
        measure_reference_list_payload(source, field_number, references, Some(&mut budget))?;
    if replay_bytes != output_bytes {
        return Err(DecodeError::invalid(
            "theme extension rewrite replay disagreed with sizing",
        ));
    }
    // The final emitter still walks the source once more after the candidate
    // buffer is reserved. Replay that walk under the same ledger before the
    // reservation so the fallible-free copy cannot escape aggregate work
    // admission.
    let final_bytes =
        measure_reference_list_payload(source, field_number, references, Some(&mut budget))?;
    if final_bytes != output_bytes {
        return Err(DecodeError::invalid(
            "theme extension rewrite emission disagreed with sizing",
        ));
    }

    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::OutputBytes,
            output_bytes,
            options.max_output_bytes,
        ));
    }
    if output_bytes > options.max_scratch_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::ScratchBytes,
            output_bytes,
            options.max_scratch_bytes,
        ));
    }
    let maximum_retained = source
        .len()
        .checked_add(output_bytes)
        .ok_or_else(|| retained_overflow(options.max_retained_bytes))?;
    if maximum_retained > options.max_retained_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::RetainedBytes,
            maximum_retained,
            options.max_retained_bytes,
        ));
    }
    let mut output = Vec::new();
    output
        .try_reserve_exact(output_bytes)
        .map_err(|_| DecodeError::allocation(output_bytes))?;
    walk_reference_rewrite(source, field_number, references, None, |emission| {
        match emission {
            ReferenceEmission::Raw(bytes) => output.extend_from_slice(bytes),
            ReferenceEmission::Canonical(reference) => {
                append_reference_field(&mut output, field_number, reference);
            },
        }
        Ok(())
    })?;
    if output.len() != output_bytes {
        return Err(DecodeError::invalid(
            "theme extension rewrite size precharge disagreed with emission",
        ));
    }
    if output.len() > options.max_output_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::OutputBytes,
            output.len(),
            options.max_output_bytes,
        ));
    }
    Ok(output)
}
