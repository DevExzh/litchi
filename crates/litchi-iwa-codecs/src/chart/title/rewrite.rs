use super::{
    Budget, CHART_TITLE_TEXT_FIELD, CHART_TITLE_VISIBLE_FIELD, ChartTitleWrite, DecodeError,
    DecodeOptions, ParseItem, ROOT_DEPTH, RewriteReport, decode_chart_title_with_budget,
    parse_strict_field, validate_decode_input,
};

/// Rewrite only fields 21 and 23 of one generated-extension payload.
///
/// Existing unknown field spans and their order are copied byte-for-byte.
/// Existing selected fields (21 and 23) are replaced at their original
/// positions. A requested selected field that is absent from `source` is
/// appended after all source spans in field-number order (21, then 23).
///
/// This is deliberately a source-local contract. Once a selected field has
/// been removed, its former position is no longer represented by the wire
/// payload, so a later call cannot infer where to put it back. Callers that
/// need an exact inverse across a remove/add sequence must retain the source
/// layout (or the original bytes) outside this API and replay the inverse in a
/// transaction that has that metadata. The codec never guesses a missing
/// field's historical position.
///
/// If the requested pair already matches, the returned bytes are an exact
/// source copy and the report marks the operation as unchanged.
pub fn rewrite_chart_title<'source, 'title>(
    source: &'source [u8],
    write: ChartTitleWrite<'title>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    Ok(rewrite_chart_title_with_report(source, write, options)?.0)
}

/// Rewrite the generated extension and return exact source/output accounting.
pub fn rewrite_chart_title_with_report<'source, 'title>(
    source: &'source [u8],
    write: ChartTitleWrite<'title>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    // Strictly validate the complete source before looking at the requested
    // semantic pair. This keeps an otherwise matching write from taking a
    // fast path around duplicate selected fields or malformed unknown spans.
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let current = decode_chart_title_with_budget(source, options, &mut budget)?;
    if let Some(title) = write.title {
        if title.len() > options.max_title_bytes {
            return Err(DecodeError::title_limit(
                title.len(),
                options.max_title_bytes,
            ));
        }
    }

    // A public clear means "remove a visible title". Hidden and absent title
    // state is already clear, even when an old field-23 value remains in the
    // generated payload. Treat that request as an exact source no-op so a
    // stale hidden value is never rewritten or normalized.
    let clear_noop = write.title_visible == Some(false)
        && write.title.is_none()
        && current.title_visible != Some(true);
    let changed = !clear_noop
        && (current.title_visible != write.title_visible || current.title != write.title);
    if !changed {
        if source.len() > options.max_output_bytes {
            return Err(DecodeError::output_limit(
                source.len(),
                options.max_output_bytes,
            ));
        }
        let output = clone_output(source)?;
        return Ok((
            output,
            RewriteReport {
                input_bytes: source.len(),
                output_bytes: source.len(),
                fields: budget.fields,
                work_bytes: budget.work_bytes,
                max_depth: budget.max_depth,
                changed: false,
            },
        ));
    }

    let output_bytes = measure_rewrite_output(source, write, options, &mut budget)?;
    let mut output = reserve_output(output_bytes)?;
    let mut saw_visible = false;
    let mut saw_title = false;
    visit_field_spans(source, &mut budget, |span| {
        let raw = &source[span.start..span.end];
        match span.number {
            CHART_TITLE_VISIBLE_FIELD => {
                saw_visible = true;
                if let Some(value) = write.title_visible {
                    append_varint_field(&mut output, CHART_TITLE_VISIBLE_FIELD, u64::from(value));
                }
            },
            CHART_TITLE_TEXT_FIELD => {
                saw_title = true;
                if let Some(value) = write.title {
                    append_text_field(&mut output, CHART_TITLE_TEXT_FIELD, value);
                }
            },
            _ => output.extend_from_slice(raw),
        }
        Ok(())
    })?;
    // Append every missing selected field after all original spans in field
    // number order. The source does not carry a position for an absent field,
    // so this deterministic rule is part of the public contract.
    if !saw_visible && let Some(value) = write.title_visible {
        append_varint_field(&mut output, CHART_TITLE_VISIBLE_FIELD, u64::from(value));
    }
    if !saw_title && let Some(value) = write.title {
        append_text_field(&mut output, CHART_TITLE_TEXT_FIELD, value);
    }
    debug_assert_eq!(output.len(), output_bytes);

    // The candidate may be larger than the source when a title grows. Let its
    // message ceiling reach the larger of the caller's input ceiling and the
    // candidate length, but keep the independent output ceiling unchanged.
    // `measure_rewrite_output` has already checked that the candidate fits the
    // caller's output cap, and retaining that cap here keeps readback from
    // widening the write budget.
    let readback_options = DecodeOptions {
        max_message_bytes: options.max_message_bytes.max(output.len()),
        ..options
    };
    validate_decode_input(&output, readback_options)?;
    let readback = decode_chart_title_with_budget(&output, readback_options, &mut budget)?;
    if readback.title_visible != write.title_visible || readback.title != write.title {
        return Err(DecodeError::projection());
    }
    Ok((
        output,
        RewriteReport {
            input_bytes: source.len(),
            output_bytes,
            fields: budget.fields,
            work_bytes: budget.work_bytes,
            max_depth: budget.max_depth,
            changed: true,
        },
    ))
}

/// Rewrite using the explicit generated-extension spelling.
pub fn rewrite_chart_title_extension<'source, 'title>(
    source: &'source [u8],
    write: ChartTitleWrite<'title>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    rewrite_chart_title(source, write, options)
}

#[derive(Clone, Copy, Debug)]
struct FieldSpan {
    number: u32,
    start: usize,
    end: usize,
}

fn visit_field_spans(
    source: &[u8],
    budget: &mut Budget,
    mut visit: impl FnMut(FieldSpan) -> Result<(), DecodeError>,
) -> Result<(), DecodeError> {
    budget.message(source.len(), ROOT_DEPTH)?;
    let mut remaining = source;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let item = parse_strict_field(&mut remaining, budget, ROOT_DEPTH)?;
        let end = source.len() - remaining.len();
        match item {
            Some(ParseItem::Field(field)) => visit(FieldSpan {
                number: field.number,
                start,
                end,
            })?,
            Some(ParseItem::EndGroup(number)) => {
                return Err(buffa::DecodeError::InvalidEndGroup(number).into());
            },
            None => break,
        }
    }
    Ok(())
}

fn measure_rewrite_output(
    source: &[u8],
    write: ChartTitleWrite<'_>,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    let mut length = 0usize;
    let mut saw_visible = false;
    let mut saw_title = false;
    visit_field_spans(source, budget, |span| {
        let replacement = match span.number {
            CHART_TITLE_VISIBLE_FIELD => {
                saw_visible = true;
                write.title_visible.map_or(0, |value| {
                    varint_field_len(CHART_TITLE_VISIBLE_FIELD, u64::from(value))
                })
            },
            CHART_TITLE_TEXT_FIELD => {
                saw_title = true;
                write
                    .title
                    .map_or(0, |value| text_field_len(CHART_TITLE_TEXT_FIELD, value))
            },
            _ => span.end - span.start,
        };
        length = length
            .checked_add(replacement)
            .ok_or_else(|| DecodeError::output_limit(usize::MAX, options.max_output_bytes))?;
        Ok(())
    })?;
    if !saw_visible && let Some(value) = write.title_visible {
        length = length
            .checked_add(varint_field_len(
                CHART_TITLE_VISIBLE_FIELD,
                u64::from(value),
            ))
            .ok_or_else(|| DecodeError::output_limit(usize::MAX, options.max_output_bytes))?;
    }
    if !saw_title && let Some(value) = write.title {
        length = length
            .checked_add(text_field_len(CHART_TITLE_TEXT_FIELD, value))
            .ok_or_else(|| DecodeError::output_limit(usize::MAX, options.max_output_bytes))?;
    }
    if length > options.max_output_bytes {
        return Err(DecodeError::output_limit(length, options.max_output_bytes));
    }
    Ok(length)
}

fn varint_field_len(number: u32, value: u64) -> usize {
    varint_len(u64::from(number) << 3) + varint_len(value)
}

fn text_field_len(number: u32, value: &str) -> usize {
    varint_len((u64::from(number) << 3) | 2) + varint_len(value.len() as u64) + value.len()
}

pub(super) fn reserve_output(amount: usize) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(amount)
        .map_err(|_allocation_error| DecodeError::allocation(amount))?;
    if output.capacity() != amount {
        return Err(DecodeError::allocation(amount));
    }
    Ok(output)
}

fn clone_output(source: &[u8]) -> Result<Vec<u8>, DecodeError> {
    let mut output = reserve_output(source.len())?;
    output.extend_from_slice(source);
    Ok(output)
}

fn append_varint_field(output: &mut Vec<u8>, number: u32, value: u64) {
    append_varint(output, u64::from(number) << 3);
    append_varint(output, value);
}

fn append_text_field(output: &mut Vec<u8>, number: u32, value: &str) {
    append_varint(output, (u64::from(number) << 3) | 2);
    append_varint(output, value.len() as u64);
    output.extend_from_slice(value.as_bytes());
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
