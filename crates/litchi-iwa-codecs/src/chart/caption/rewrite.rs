use super::{
    Budget, CHART_DRAWABLE_SUPER_FIELD, ChartCaptionWrite, DRAWABLE_CAPTION_FIELD, DecodeError,
    DecodeOptions, ParseItem, REFERENCE_DEPRECATED_EXTERNAL_FIELD, REFERENCE_DEPRECATED_TYPE_FIELD,
    REFERENCE_IDENTIFIER_FIELD, RewriteReport, decode_chart_caption_with_budget, next_strict_field,
    parse_strict_field, require_canonical_bool, require_canonical_int32, validate_decode_input,
};

#[cfg(test)]
use std::cell::Cell;
/// Rewrite the selected chart-caption reference identifier.
///
/// The complete source is strictly decoded before any write is considered.
/// Existing unknown fields, selected-envelope ordering, and all unrelated
/// bytes are copied byte-for-byte; only the identifier varint and the enclosing
/// length prefixes can change. A strict decode of the candidate output is
/// performed before it is returned.
pub fn rewrite_chart_caption(
    source: &[u8],
    write: ChartCaptionWrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    Ok(rewrite_chart_caption_with_report(source, write, options)?.0)
}

/// Rewrite the selected chart-caption edge and return exact source/output
/// accounting.
pub fn rewrite_chart_caption_with_report(
    source: &[u8],
    write: ChartCaptionWrite,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    validate_decode_input(source, options)?;
    // One budget spans source validation, sizing, emission, and candidate
    // readback so a rewrite cannot multiply the configured work ceiling by
    // the number of internal passes.
    let mut budget = Budget::new(source, options);
    let current = decode_chart_caption_with_budget(source, options, &mut budget)?;
    let current_identifier = current
        .caption_identifier()
        .ok_or_else(|| DecodeError::missing_required("TSP.Reference.identifier"))?;
    if current_identifier == write.identifier {
        if source.len() > options.max_output_bytes {
            return Err(DecodeError::output_limit(
                source.len(),
                options.max_output_bytes,
            ));
        }
        let output = clone_output(source)?;
        budget.record_allocation(output.len());
        return Ok((
            output,
            budget.rewrite_report(source.len(), source.len(), false),
        ));
    }

    let output_bytes = measure_rewrite_root(source, options, write, &mut budget)?;
    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::output_limit(
            output_bytes,
            options.max_output_bytes,
        ));
    }

    // `measure_rewrite_root` accounts for the sizing pass.  The actual
    // emission has a slightly different traversal shape (the selected
    // nested messages are measured immediately before they are emitted), and
    // the candidate readback is a further full traversal.  Meter both shapes
    // before reserving the output so field/work/nesting failures cannot occur
    // after the sole candidate allocation.
    let shape = measure_rewrite_path_lengths(source, options, write, &mut budget)?;
    preflight_rewrite_pass(source, options, write, &mut budget)?;
    let readback_options = DecodeOptions {
        max_message_bytes: options.max_message_bytes.max(output_bytes),
        max_output_bytes: options.max_output_bytes.max(output_bytes),
        ..options
    };
    preflight_candidate_readback(source, readback_options, shape, &mut budget)?;

    let mut output = reserve_output(output_bytes)?;
    budget.record_allocation(output_bytes);
    let mut emission_budget = Budget::unlimited(source, options);
    rewrite_root_into(source, options, write, &mut emission_budget, &mut output)?;
    debug_assert_eq!(output.len(), output_bytes);

    validate_decode_input(&output, readback_options)?;
    let mut readback_budget = Budget::unlimited(&output, readback_options);
    let readback =
        decode_chart_caption_with_budget(&output, readback_options, &mut readback_budget)?;
    if readback.caption_identifier() != Some(write.identifier) {
        return Err(DecodeError::projection());
    }
    Ok((
        output,
        budget.rewrite_report(source.len(), output_bytes, true),
    ))
}

fn measure_rewrite_root(
    source: &[u8],
    options: DecodeOptions,
    write: ChartCaptionWrite,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    budget.charge_message(source.len(), 1)?;
    let nested_options = options.descend(budget)?;
    let mut remaining = source;
    let mut saw_super = false;
    let mut output_bytes = 0usize;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let item = parse_strict_field(&mut remaining, options.recursion_limit, budget, 1)?;
        let end = source.len() - remaining.len();
        let Some(ParseItem::Field(field)) = item else {
            return Err(match item {
                Some(ParseItem::EndGroup(number)) => {
                    buffa::DecodeError::InvalidEndGroup(number).into()
                },
                None => buffa::DecodeError::UnexpectedEof.into(),
                Some(ParseItem::Field(_)) => DecodeError::projection(),
            });
        };
        let replacement = if field.number == CHART_DRAWABLE_SUPER_FIELD {
            if saw_super {
                return Err(DecodeError::duplicate_singular(
                    "TSCH.ChartDrawableArchive.super",
                ));
            }
            saw_super = true;
            let nested = field.length_delimited()?;
            let nested_bytes = measure_rewrite_drawable(nested, nested_options, write, budget, 2)?;
            length_delimited_field_len(CHART_DRAWABLE_SUPER_FIELD, nested_bytes)
        } else {
            end - start
        };
        output_bytes = checked_output_add(output_bytes, replacement, options)?;
    }
    if !saw_super {
        return Err(DecodeError::missing_required(
            "TSCH.ChartDrawableArchive.super",
        ));
    }
    Ok(output_bytes)
}

fn measure_rewrite_drawable(
    source: &[u8],
    options: DecodeOptions,
    write: ChartCaptionWrite,
    budget: &mut Budget,
    depth: u32,
) -> Result<usize, DecodeError> {
    budget.charge_message(source.len(), depth)?;
    let nested_options = options.descend(budget)?;
    let mut remaining = source;
    let mut saw_caption = false;
    let mut output_bytes = 0usize;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let item = parse_strict_field(&mut remaining, options.recursion_limit, budget, depth)?;
        let end = source.len() - remaining.len();
        let Some(ParseItem::Field(field)) = item else {
            return Err(match item {
                Some(ParseItem::EndGroup(number)) => {
                    buffa::DecodeError::InvalidEndGroup(number).into()
                },
                None => buffa::DecodeError::UnexpectedEof.into(),
                Some(ParseItem::Field(_)) => DecodeError::projection(),
            });
        };
        let replacement = if field.number == DRAWABLE_CAPTION_FIELD {
            if saw_caption {
                return Err(DecodeError::duplicate_singular(
                    "TSD.DrawableArchive.caption",
                ));
            }
            saw_caption = true;
            let nested = field.length_delimited()?;
            let nested_bytes =
                measure_rewrite_reference(nested, nested_options, write, budget, depth + 1)?;
            length_delimited_field_len(DRAWABLE_CAPTION_FIELD, nested_bytes)
        } else {
            end - start
        };
        output_bytes = checked_output_add(output_bytes, replacement, options)?;
    }
    if !saw_caption {
        return Err(DecodeError::missing_required("TSD.DrawableArchive.caption"));
    }
    Ok(output_bytes)
}

fn measure_rewrite_reference(
    source: &[u8],
    options: DecodeOptions,
    write: ChartCaptionWrite,
    budget: &mut Budget,
    depth: u32,
) -> Result<usize, DecodeError> {
    budget.charge_message(source.len(), depth)?;
    let mut remaining = source;
    let mut saw_identifier = false;
    let mut saw_deprecated_type = false;
    let mut saw_deprecated_is_external = false;
    let mut output_bytes = 0usize;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let item = parse_strict_field(&mut remaining, options.recursion_limit, budget, depth)?;
        let end = source.len() - remaining.len();
        let Some(ParseItem::Field(field)) = item else {
            return Err(match item {
                Some(ParseItem::EndGroup(number)) => {
                    buffa::DecodeError::InvalidEndGroup(number).into()
                },
                None => buffa::DecodeError::UnexpectedEof.into(),
                Some(ParseItem::Field(_)) => DecodeError::projection(),
            });
        };
        let replacement = match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                if saw_identifier {
                    return Err(DecodeError::duplicate_singular("TSP.Reference.identifier"));
                }
                saw_identifier = true;
                field.varint()?;
                varint_field_len(REFERENCE_IDENTIFIER_FIELD, write.identifier)
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                if saw_deprecated_type {
                    return Err(DecodeError::duplicate_singular(
                        "TSP.Reference.deprecated_type",
                    ));
                }
                saw_deprecated_type = true;
                require_canonical_int32(field.varint()?)?;
                end - start
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                if saw_deprecated_is_external {
                    return Err(DecodeError::duplicate_singular(
                        "TSP.Reference.deprecated_is_external",
                    ));
                }
                saw_deprecated_is_external = true;
                require_canonical_bool(field.varint()?)?;
                end - start
            },
            _ => end - start,
        };
        output_bytes = checked_output_add(output_bytes, replacement, options)?;
    }
    if !saw_identifier {
        return Err(DecodeError::missing_required("TSP.Reference.identifier"));
    }
    Ok(output_bytes)
}

#[derive(Clone, Copy, Debug)]
struct RewritePathLengths {
    root: usize,
    drawable: usize,
    reference: usize,
}

fn measure_rewrite_path_lengths(
    source: &[u8],
    options: DecodeOptions,
    write: ChartCaptionWrite,
    budget: &mut Budget,
) -> Result<RewritePathLengths, DecodeError> {
    // This pass is used to model the path lengths consumed by candidate
    // readback.  It is still real source traversal, so it must use the
    // transaction budget rather than an unlimited detached budget; otherwise
    // exact report replay would under-account fields/work and limits could be
    // exceeded after the output allocation.
    let root = measure_rewrite_root(source, options, write, budget)?;
    let drawable_source = selected_payload(
        source,
        options,
        CHART_DRAWABLE_SUPER_FIELD,
        "TSCH.ChartDrawableArchive.super",
        budget,
        1,
    )?;
    let drawable_options = options.descend(budget)?;
    let drawable = measure_rewrite_drawable(drawable_source, drawable_options, write, budget, 2)?;
    let reference_source = selected_payload(
        drawable_source,
        drawable_options,
        DRAWABLE_CAPTION_FIELD,
        "TSD.DrawableArchive.caption",
        budget,
        2,
    )?;
    let reference_options = drawable_options.descend(budget)?;
    let reference =
        measure_rewrite_reference(reference_source, reference_options, write, budget, 3)?;
    Ok(RewritePathLengths {
        root,
        drawable,
        reference,
    })
}

fn selected_payload<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    selected_field: u32,
    selected_name: &'static str,
    budget: &mut Budget,
    depth: u32,
) -> Result<&'source [u8], DecodeError> {
    // Selecting the nested source is another complete traversal of this
    // message. Charge its bytes as work as well as its individual fields so
    // the rewrite report remains an exact upper bound for every sizing pass.
    budget.charge_message(source.len(), depth)?;
    let mut remaining = source;
    let mut payload = None;
    while let Some(field) =
        next_strict_field(&mut remaining, options.recursion_limit, budget, depth)?
    {
        if field.number != selected_field {
            continue;
        }
        if payload.is_some() {
            return Err(DecodeError::duplicate_singular(selected_name));
        }
        payload = Some(field.length_delimited()?);
    }
    payload.ok_or_else(|| DecodeError::missing_required(selected_name))
}

fn preflight_rewrite_pass(
    source: &[u8],
    options: DecodeOptions,
    write: ChartCaptionWrite,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.charge_message(source.len(), 1)?;
    let nested_options = options.descend(budget)?;
    let mut remaining = source;
    let mut saw_super = false;
    while let Some(field) = next_strict_field(&mut remaining, options.recursion_limit, budget, 1)? {
        if field.number != CHART_DRAWABLE_SUPER_FIELD {
            continue;
        }
        if saw_super {
            return Err(DecodeError::duplicate_singular(
                "TSCH.ChartDrawableArchive.super",
            ));
        }
        saw_super = true;
        let nested = field.length_delimited()?;
        // This is the sizing sub-pass performed by rewrite_root_into before
        // it delegates to rewrite_drawable_into.
        measure_rewrite_drawable(nested, nested_options, write, budget, 2)?;
        preflight_rewrite_drawable_pass(nested, nested_options, write, budget, 2)?;
    }
    if !saw_super {
        return Err(DecodeError::missing_required(
            "TSCH.ChartDrawableArchive.super",
        ));
    }
    Ok(())
}

fn preflight_rewrite_drawable_pass(
    source: &[u8],
    options: DecodeOptions,
    write: ChartCaptionWrite,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.charge_message(source.len(), depth)?;
    let nested_options = options.descend(budget)?;
    let mut remaining = source;
    let mut saw_caption = false;
    while let Some(field) =
        next_strict_field(&mut remaining, options.recursion_limit, budget, depth)?
    {
        if field.number != DRAWABLE_CAPTION_FIELD {
            continue;
        }
        if saw_caption {
            return Err(DecodeError::duplicate_singular(
                "TSD.DrawableArchive.caption",
            ));
        }
        saw_caption = true;
        let nested = field.length_delimited()?;
        measure_rewrite_reference(nested, nested_options, write, budget, depth + 1)?;
        preflight_rewrite_reference_pass(nested, nested_options, budget, depth + 1)?;
    }
    if !saw_caption {
        return Err(DecodeError::missing_required("TSD.DrawableArchive.caption"));
    }
    Ok(())
}

fn preflight_rewrite_reference_pass(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.charge_message(source.len(), depth)?;
    let mut remaining = source;
    let mut saw_identifier = false;
    let mut saw_deprecated_type = false;
    let mut saw_deprecated_is_external = false;
    while let Some(field) =
        next_strict_field(&mut remaining, options.recursion_limit, budget, depth)?
    {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                if saw_identifier {
                    return Err(DecodeError::duplicate_singular("TSP.Reference.identifier"));
                }
                saw_identifier = true;
                field.varint()?;
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                if saw_deprecated_type {
                    return Err(DecodeError::duplicate_singular(
                        "TSP.Reference.deprecated_type",
                    ));
                }
                saw_deprecated_type = true;
                require_canonical_int32(field.varint()?)?;
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                if saw_deprecated_is_external {
                    return Err(DecodeError::duplicate_singular(
                        "TSP.Reference.deprecated_is_external",
                    ));
                }
                saw_deprecated_is_external = true;
                require_canonical_bool(field.varint()?)?;
            },
            _ => {},
        }
    }
    if !saw_identifier {
        return Err(DecodeError::missing_required("TSP.Reference.identifier"));
    }
    Ok(())
}

fn preflight_candidate_readback(
    source: &[u8],
    options: DecodeOptions,
    shape: RewritePathLengths,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.charge_message(shape.root, 1)?;
    let nested_options = options.descend(budget)?;
    let mut remaining = source;
    let mut saw_super = false;
    while let Some(field) = next_strict_field(&mut remaining, options.recursion_limit, budget, 1)? {
        if field.number != CHART_DRAWABLE_SUPER_FIELD {
            continue;
        }
        if saw_super {
            return Err(DecodeError::duplicate_singular(
                "TSCH.ChartDrawableArchive.super",
            ));
        }
        saw_super = true;
        let nested = field.length_delimited()?;
        preflight_candidate_drawable(nested, nested_options, shape, budget, 2)?;
    }
    if !saw_super {
        return Err(DecodeError::missing_required(
            "TSCH.ChartDrawableArchive.super",
        ));
    }
    Ok(())
}

fn preflight_candidate_drawable(
    source: &[u8],
    options: DecodeOptions,
    shape: RewritePathLengths,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.charge_message(shape.drawable, depth)?;
    let nested_options = options.descend(budget)?;
    let mut remaining = source;
    let mut saw_caption = false;
    while let Some(field) =
        next_strict_field(&mut remaining, options.recursion_limit, budget, depth)?
    {
        if field.number != DRAWABLE_CAPTION_FIELD {
            continue;
        }
        if saw_caption {
            return Err(DecodeError::duplicate_singular(
                "TSD.DrawableArchive.caption",
            ));
        }
        saw_caption = true;
        let nested = field.length_delimited()?;
        preflight_candidate_reference(nested, nested_options, shape, budget, depth + 1)?;
    }
    if !saw_caption {
        return Err(DecodeError::missing_required("TSD.DrawableArchive.caption"));
    }
    Ok(())
}

fn preflight_candidate_reference(
    source: &[u8],
    options: DecodeOptions,
    shape: RewritePathLengths,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.charge_message(shape.reference, depth)?;
    let mut remaining = source;
    let mut saw_identifier = false;
    let mut saw_deprecated_type = false;
    let mut saw_deprecated_is_external = false;
    while let Some(field) =
        next_strict_field(&mut remaining, options.recursion_limit, budget, depth)?
    {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                if saw_identifier {
                    return Err(DecodeError::duplicate_singular("TSP.Reference.identifier"));
                }
                saw_identifier = true;
                field.varint()?;
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                if saw_deprecated_type {
                    return Err(DecodeError::duplicate_singular(
                        "TSP.Reference.deprecated_type",
                    ));
                }
                saw_deprecated_type = true;
                require_canonical_int32(field.varint()?)?;
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                if saw_deprecated_is_external {
                    return Err(DecodeError::duplicate_singular(
                        "TSP.Reference.deprecated_is_external",
                    ));
                }
                saw_deprecated_is_external = true;
                require_canonical_bool(field.varint()?)?;
            },
            _ => {},
        }
    }
    if !saw_identifier {
        return Err(DecodeError::missing_required("TSP.Reference.identifier"));
    }
    Ok(())
}

fn rewrite_root_into(
    source: &[u8],
    options: DecodeOptions,
    write: ChartCaptionWrite,
    budget: &mut Budget,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let nested_options = options.descend(budget)?;
    rewrite_message_fields(
        source,
        options,
        budget,
        output,
        CHART_DRAWABLE_SUPER_FIELD,
        nested_options,
        write,
        rewrite_drawable_into,
        "TSCH.ChartDrawableArchive.super",
        1,
    )
}

fn rewrite_drawable_into(
    source: &[u8],
    options: DecodeOptions,
    write: ChartCaptionWrite,
    budget: &mut Budget,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let nested_options = options.descend(budget)?;
    rewrite_message_fields(
        source,
        options,
        budget,
        output,
        DRAWABLE_CAPTION_FIELD,
        nested_options,
        write,
        rewrite_reference_into,
        "TSD.DrawableArchive.caption",
        2,
    )
}

fn rewrite_reference_into(
    source: &[u8],
    options: DecodeOptions,
    write: ChartCaptionWrite,
    budget: &mut Budget,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    budget.charge_message(source.len(), 3)?;
    let mut remaining = source;
    let mut saw_identifier = false;
    let mut saw_deprecated_type = false;
    let mut saw_deprecated_is_external = false;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let item = parse_strict_field(&mut remaining, options.recursion_limit, budget, 3)?;
        let end = source.len() - remaining.len();
        let Some(ParseItem::Field(field)) = item else {
            return Err(match item {
                Some(ParseItem::EndGroup(number)) => {
                    buffa::DecodeError::InvalidEndGroup(number).into()
                },
                None => buffa::DecodeError::UnexpectedEof.into(),
                Some(ParseItem::Field(_)) => DecodeError::projection(),
            });
        };
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                if saw_identifier {
                    return Err(DecodeError::duplicate_singular("TSP.Reference.identifier"));
                }
                saw_identifier = true;
                field.varint()?;
                append_varint_field(output, REFERENCE_IDENTIFIER_FIELD, write.identifier);
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                if saw_deprecated_type {
                    return Err(DecodeError::duplicate_singular(
                        "TSP.Reference.deprecated_type",
                    ));
                }
                saw_deprecated_type = true;
                require_canonical_int32(field.varint()?)?;
                output.extend_from_slice(&source[start..end]);
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                if saw_deprecated_is_external {
                    return Err(DecodeError::duplicate_singular(
                        "TSP.Reference.deprecated_is_external",
                    ));
                }
                saw_deprecated_is_external = true;
                require_canonical_bool(field.varint()?)?;
                output.extend_from_slice(&source[start..end]);
            },
            _ => output.extend_from_slice(&source[start..end]),
        }
    }
    if !saw_identifier {
        return Err(DecodeError::missing_required("TSP.Reference.identifier"));
    }
    Ok(())
}

fn rewrite_message_fields(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    output: &mut Vec<u8>,
    selected_field: u32,
    nested_options: DecodeOptions,
    write: ChartCaptionWrite,
    nested_rewrite: fn(
        &[u8],
        DecodeOptions,
        ChartCaptionWrite,
        &mut Budget,
        &mut Vec<u8>,
    ) -> Result<(), DecodeError>,
    selected_name: &'static str,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.charge_message(source.len(), depth)?;
    let mut remaining = source;
    let mut saw_selected = false;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let item = parse_strict_field(&mut remaining, options.recursion_limit, budget, depth)?;
        let end = source.len() - remaining.len();
        let Some(ParseItem::Field(field)) = item else {
            return Err(match item {
                Some(ParseItem::EndGroup(number)) => {
                    buffa::DecodeError::InvalidEndGroup(number).into()
                },
                None => buffa::DecodeError::UnexpectedEof.into(),
                Some(ParseItem::Field(_)) => DecodeError::projection(),
            });
        };
        if field.number != selected_field {
            output.extend_from_slice(&source[start..end]);
            continue;
        }
        if saw_selected {
            return Err(DecodeError::duplicate_singular(selected_name));
        }
        saw_selected = true;
        let nested = field.length_delimited()?;
        let nested_len = match selected_field {
            CHART_DRAWABLE_SUPER_FIELD => {
                measure_rewrite_drawable(nested, nested_options, write, budget, depth + 1)?
            },
            DRAWABLE_CAPTION_FIELD => {
                measure_rewrite_reference(nested, nested_options, write, budget, depth + 1)?
            },
            _ => return Err(DecodeError::projection()),
        };
        append_length_delimited_field_header(output, selected_field, nested_len);
        let before = output.len();
        nested_rewrite(nested, nested_options, write, budget, output)?;
        debug_assert_eq!(output.len() - before, nested_len);
    }
    if !saw_selected {
        return Err(DecodeError::missing_required(selected_name));
    }
    Ok(())
}

fn checked_output_add(
    current: usize,
    additional: usize,
    options: DecodeOptions,
) -> Result<usize, DecodeError> {
    let total = current
        .checked_add(additional)
        .ok_or_else(|| DecodeError::output_limit(usize::MAX, options.max_output_bytes))?;
    if total > options.max_output_bytes {
        return Err(DecodeError::output_limit(total, options.max_output_bytes));
    }
    Ok(total)
}

fn length_delimited_field_len(number: u32, payload_len: usize) -> usize {
    varint_len((u64::from(number) << 3) | 2) + varint_len(payload_len as u64) + payload_len
}

fn varint_field_len(number: u32, value: u64) -> usize {
    varint_len(u64::from(number) << 3) + varint_len(value)
}

pub(super) fn reserve_output(amount: usize) -> Result<Vec<u8>, DecodeError> {
    #[cfg(test)]
    OUTPUT_ALLOCATIONS.with(|count| count.set(count.get().saturating_add(1)));
    let mut output = Vec::new();
    output
        .try_reserve_exact(amount)
        .map_err(|_allocation_error| DecodeError::allocation(amount))?;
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

fn clone_output(source: &[u8]) -> Result<Vec<u8>, DecodeError> {
    let mut output = reserve_output(source.len())?;
    output.extend_from_slice(source);
    Ok(output)
}

fn append_length_delimited_field_header(output: &mut Vec<u8>, number: u32, payload_len: usize) {
    append_varint(output, (u64::from(number) << 3) | 2);
    append_varint(output, payload_len as u64);
}

fn append_varint_field(output: &mut Vec<u8>, number: u32, value: u64) {
    append_varint(output, u64::from(number) << 3);
    append_varint(output, value);
}

fn append_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

fn varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}
