use super::{
    AxisTitleKind, AxisTitleSnapshot, AxisTitleUpdate, AxisTitleWrite, Budget,
    CHART_AXIS_CATEGORY_TEXT_FIELD, CHART_AXIS_CATEGORY_VISIBLE_FIELD, CHART_AXIS_VALUE_TEXT_FIELD,
    CHART_AXIS_VALUE_VISIBLE_FIELD, DecodeError, DecodeErrorKind, DecodeLimit, DecodeOptions,
    DecodeReport, ParseItem, ROOT_DEPTH, RewriteExecutionLimits, RewriteExecutionRequirements,
    RewriteOutput, RewriteReport, decode_axis_title_with_budget, decode_axis_titles_with_report,
    hard_message_maximum, parse_strict_field, str, validate_decode_input,
};

/// Prepared source-preserving axis-title rewrite.
///
/// Preparation validates and measures both source and candidate semantics but
/// does not allocate candidate output. Consuming [`Self::execute`] makes a
/// prepared plan one-shot.
#[derive(Debug, Clone, Copy)]
pub struct PreparedAxisTitleRewrite<'source, 'title> {
    pub(super) source: &'source [u8],
    pub(super) write: AxisTitleWrite<'title>,
    current: AxisTitleSnapshot<'source>,
    pub(super) options: DecodeOptions,
    source_report: DecodeReport,
    pub(super) requirements: RewriteExecutionRequirements,
    candidate_fields: usize,
    candidate_work: usize,
    candidate_depth: u32,
}

impl PreparedAxisTitleRewrite<'_, '_> {
    /// Return source-only accounting performed during preparation.
    #[must_use]
    pub const fn prepare_report(self) -> DecodeReport {
        self.source_report
    }

    /// Return exact aggregate preparation/execution requirements.
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Execute once after replaying caller-provided ceilings.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_execution_limits(self.requirements, limits)?;
        let output = emit_rewrite(
            self.source,
            self.write,
            self.requirements.output_bytes,
            self.source_report,
            self.options,
        )?;
        let readback_options = DecodeOptions {
            max_message_bytes: output.len(),
            max_fields: self.candidate_fields,
            max_work_bytes: self.candidate_work,
            recursion_limit: self.options.recursion_limit,
            max_output_bytes: self.options.max_output_bytes,
            max_title_bytes: self.options.max_title_bytes,
            max_allocations: self.options.max_allocations,
            max_retained_bytes: self.options.max_retained_bytes,
            max_scratch_bytes: self.options.max_scratch_bytes,
        };
        let (readback, candidate_report) =
            decode_axis_titles_with_report(&output, readback_options)?;
        if candidate_report.fields() != self.candidate_fields
            || candidate_report.work_bytes() != self.candidate_work
            || candidate_report.max_depth() != self.candidate_depth
            || !candidate_matches(readback, self.current, self.write)
        {
            return Err(DecodeError::projection());
        }
        let report = RewriteReport {
            input_bytes: self.source.len(),
            output_bytes: output.len(),
            fields: self.requirements.fields,
            work_bytes: self.requirements.work_bytes,
            max_depth: self.requirements.max_depth,
            allocations: self.requirements.allocations,
            retained_bytes: self.requirements.retained_bytes,
            scratch_bytes: self.requirements.scratch_bytes,
            changed: output.as_slice() != self.source,
        };
        Ok(RewriteOutput { output, report })
    }
}

/// Prepare a source-preserving dual-axis rewrite without allocating output.
pub fn prepare_axis_title_rewrite<'source, 'title>(
    source: &'source [u8],
    write: AxisTitleWrite<'title>,
    options: DecodeOptions,
) -> Result<PreparedAxisTitleRewrite<'source, 'title>, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let current = decode_axis_title_with_budget(source, options, &mut budget)?;
    let source_report = budget.report();
    let write = normalize_write(current, write);
    validate_candidate_titles(current, write, options)?;
    let measure = measure_rewrite_output(source, write, options, &mut budget)?;
    let candidate_work = measure
        .bytes
        .checked_mul(2)
        .ok_or_else(|| DecodeError::work_limit(usize::MAX, options.max_work_bytes))?;
    let fields = source_report
        .fields
        .checked_mul(3)
        .and_then(|value| value.checked_add(measure.fields))
        .ok_or_else(|| DecodeError::field_limit(usize::MAX, options.max_fields))?;
    let work_bytes = source
        .len()
        .checked_mul(6)
        .and_then(|value| value.checked_add(candidate_work))
        .ok_or_else(|| DecodeError::work_limit(usize::MAX, options.max_work_bytes))?;
    if fields > options.max_fields {
        return Err(DecodeError::field_limit(fields, options.max_fields));
    }
    if work_bytes > options.max_work_bytes {
        return Err(DecodeError::work_limit(work_bytes, options.max_work_bytes));
    }
    let allocations = usize::from(measure.bytes != 0);
    let retained_bytes = source.len().checked_add(measure.bytes).ok_or(DecodeError {
        kind: DecodeErrorKind::Resource(DecodeLimit::Retained {
            observed: usize::MAX,
            maximum: options.max_retained_bytes,
        }),
    })?;
    let requirements = RewriteExecutionRequirements {
        output_bytes: measure.bytes,
        fields,
        work_bytes,
        max_depth: source_report.max_depth,
        allocations,
        retained_bytes,
        scratch_bytes: measure.bytes,
    };
    check_option_execution_limits(requirements, options)?;
    Ok(PreparedAxisTitleRewrite {
        source,
        write,
        current,
        options,
        source_report,
        requirements,
        candidate_fields: measure.fields,
        candidate_work,
        candidate_depth: source_report.max_depth,
    })
}

/// Rewrite selected fields 13–16 of one generated-extension payload.
///
/// Existing unknown field spans and their order are copied byte-for-byte.
/// Existing selected fields are replaced at their original positions. A
/// requested selected field absent from `source` is appended after all source
/// spans in field-number order (13, 14, 15, then 16).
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
pub fn rewrite_axis_title<'source, 'title>(
    source: &'source [u8],
    write: AxisTitleWrite<'title>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    Ok(rewrite_axis_title_with_report(source, write, options)?.0)
}

/// Rewrite the generated extension and return exact source/output accounting.
pub fn rewrite_axis_title_with_report<'source, 'title>(
    source: &'source [u8],
    write: AxisTitleWrite<'title>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let prepared = prepare_axis_title_rewrite(source, write, options)?;
    let output = prepared.execute(prepared.execution_requirements().exact())?;
    let report = output.report();
    Ok((output.into_output(), report))
}

/// Rewrite using the explicit generated-extension spelling.
pub fn rewrite_axis_title_extension<'source, 'title>(
    source: &'source [u8],
    write: AxisTitleWrite<'title>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    rewrite_axis_title(source, write, options)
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

#[derive(Debug, Clone, Copy)]
struct RewriteMeasure {
    bytes: usize,
    fields: usize,
}

fn measure_rewrite_output(
    source: &[u8],
    write: AxisTitleWrite<'_>,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<RewriteMeasure, DecodeError> {
    let mut length = 0usize;
    // `budget.fields` is an aggregate counter.  Keep the candidate count
    // separate: the source scan below charges every field (including group
    // contents) to the aggregate budget, while a removed selected field must
    // be subtracted only from the candidate pass.  Starting this counter at
    // the aggregate value used to make every rewrite advertise too many
    // candidate fields and caused the exact readback check to reject valid
    // output.
    let fields_before_scan = budget.fields;
    let mut removed_fields = 0usize;
    let mut saw = [false; 4];
    visit_field_spans(source, budget, |span| {
        let replacement = match selected_slot(span.number) {
            Some((slot, update, is_text)) => {
                saw[slot] = true;
                match update_from_write(write, update) {
                    AxisTitleUpdate::Preserve => span.end - span.start,
                    AxisTitleUpdate::Replace { visible, title } => {
                        let replacement = if is_text {
                            title.map_or(Ok(0), |text| {
                                text_field_len(span.number, text).ok_or_else(|| {
                                    DecodeError::output_limit(usize::MAX, options.max_output_bytes)
                                })
                            })?
                        } else {
                            visible
                                .map_or(0, |value| varint_field_len(span.number, u64::from(value)))
                        };
                        if replacement == 0 {
                            removed_fields = removed_fields
                                .checked_add(1)
                                .ok_or_else(DecodeError::projection)?;
                        }
                        replacement
                    },
                }
            },
            None => span.end - span.start,
        };
        length = length
            .checked_add(replacement)
            .ok_or_else(|| DecodeError::output_limit(usize::MAX, options.max_output_bytes))?;
        Ok(())
    })?;

    let scanned_fields = budget
        .fields
        .checked_sub(fields_before_scan)
        .ok_or_else(DecodeError::projection)?;
    let mut fields = scanned_fields
        .checked_sub(removed_fields)
        .ok_or_else(DecodeError::projection)?;
    for (slot, number, update, is_text) in selected_fields(write) {
        if saw[slot] {
            continue;
        }
        let appended = match update {
            AxisTitleUpdate::Preserve => 0,
            AxisTitleUpdate::Replace { title, .. } if is_text => title.map_or(Ok(0), |text| {
                text_field_len(number, text)
                    .ok_or_else(|| DecodeError::output_limit(usize::MAX, options.max_output_bytes))
            })?,
            AxisTitleUpdate::Replace { visible, .. } => {
                visible.map_or(0, |value| varint_field_len(number, u64::from(value)))
            },
        };
        if appended != 0 {
            fields = fields.checked_add(1).ok_or_else(DecodeError::projection)?;
            length = length
                .checked_add(appended)
                .ok_or_else(|| DecodeError::output_limit(usize::MAX, options.max_output_bytes))?;
        }
    }
    if length > options.max_output_bytes {
        return Err(DecodeError::output_limit(length, options.max_output_bytes));
    }
    let hard_maximum = hard_message_maximum(length)?;
    if length > hard_maximum {
        return Err(DecodeError {
            kind: DecodeErrorKind::Resource(DecodeLimit::Bytes {
                observed: length,
                maximum: hard_maximum,
            }),
        });
    }
    Ok(RewriteMeasure {
        bytes: length,
        fields,
    })
}

fn selected_slot(number: u32) -> Option<(usize, AxisTitleKind, bool)> {
    match number {
        CHART_AXIS_CATEGORY_VISIBLE_FIELD => Some((0, AxisTitleKind::Category, false)),
        CHART_AXIS_VALUE_VISIBLE_FIELD => Some((1, AxisTitleKind::Value, false)),
        CHART_AXIS_CATEGORY_TEXT_FIELD => Some((2, AxisTitleKind::Category, true)),
        CHART_AXIS_VALUE_TEXT_FIELD => Some((3, AxisTitleKind::Value, true)),
        _ => None,
    }
}

fn update_from_write(write: AxisTitleWrite<'_>, kind: AxisTitleKind) -> AxisTitleUpdate<'_> {
    match kind {
        AxisTitleKind::Category => write.category,
        AxisTitleKind::Value => write.value,
    }
}

fn selected_fields(write: AxisTitleWrite<'_>) -> [(usize, u32, AxisTitleUpdate<'_>, bool); 4] {
    [
        (0, CHART_AXIS_CATEGORY_VISIBLE_FIELD, write.category, false),
        (1, CHART_AXIS_VALUE_VISIBLE_FIELD, write.value, false),
        (2, CHART_AXIS_CATEGORY_TEXT_FIELD, write.category, true),
        (3, CHART_AXIS_VALUE_TEXT_FIELD, write.value, true),
    ]
}

fn normalize_write<'title>(
    current: AxisTitleSnapshot<'_>,
    write: AxisTitleWrite<'title>,
) -> AxisTitleWrite<'title> {
    AxisTitleWrite {
        category: normalize_update(write.category, current.title_visible, current.title),
        value: normalize_update(
            write.value,
            current.value_title_visible,
            current.value_title,
        ),
    }
}

fn normalize_update<'title>(
    update: AxisTitleUpdate<'title>,
    current_visible: Option<bool>,
    current_title: Option<&str>,
) -> AxisTitleUpdate<'title> {
    match update {
        AxisTitleUpdate::Replace {
            visible: Some(false),
            title: None,
        } if current_visible != Some(true) => AxisTitleUpdate::Preserve,
        AxisTitleUpdate::Replace { visible, title }
            if visible == current_visible && title == current_title =>
        {
            AxisTitleUpdate::Preserve
        },
        other => other,
    }
}

fn validate_candidate_titles(
    current: AxisTitleSnapshot<'_>,
    write: AxisTitleWrite<'_>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let category = match write.category {
        AxisTitleUpdate::Preserve => current.title,
        AxisTitleUpdate::Replace { title, .. } => title,
    };
    let value = match write.value {
        AxisTitleUpdate::Preserve => current.value_title,
        AxisTitleUpdate::Replace { title, .. } => title,
    };
    let observed = category
        .map_or(0, str::len)
        .checked_add(value.map_or(0, str::len))
        .ok_or_else(|| DecodeError::title_limit(usize::MAX, options.max_title_bytes))?;
    if observed > options.max_title_bytes {
        return Err(DecodeError::title_limit(observed, options.max_title_bytes));
    }
    Ok(())
}

fn candidate_matches(
    candidate: AxisTitleSnapshot<'_>,
    current: AxisTitleSnapshot<'_>,
    write: AxisTitleWrite<'_>,
) -> bool {
    let category = expected_axis(write.category, current.title_visible, current.title);
    let value = expected_axis(
        write.value,
        current.value_title_visible,
        current.value_title,
    );
    candidate.title_visible == category.0
        && candidate.title == category.1
        && candidate.value_title_visible == value.0
        && candidate.value_title == value.1
}

fn expected_axis<'value>(
    update: AxisTitleUpdate<'value>,
    visible: Option<bool>,
    title: Option<&'value str>,
) -> (Option<bool>, Option<&'value str>) {
    match update {
        AxisTitleUpdate::Preserve => (visible, title),
        AxisTitleUpdate::Replace { visible, title } => (visible, title),
    }
}

fn emit_rewrite(
    source: &[u8],
    write: AxisTitleWrite<'_>,
    output_bytes: usize,
    source_report: DecodeReport,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let mut output = reserve_output(output_bytes)?;
    let scan_options = DecodeOptions {
        max_message_bytes: source.len(),
        max_fields: source_report.fields,
        max_work_bytes: source.len().saturating_mul(2),
        ..options
    };
    let mut budget = Budget::new(source, scan_options);
    let mut saw = [false; 4];
    visit_field_spans(source, &mut budget, |span| {
        let raw = &source[span.start..span.end];
        let Some((slot, kind, is_text)) = selected_slot(span.number) else {
            output.extend_from_slice(raw);
            return Ok(());
        };
        saw[slot] = true;
        match update_from_write(write, kind) {
            AxisTitleUpdate::Preserve => output.extend_from_slice(raw),
            AxisTitleUpdate::Replace { title, .. } if is_text => {
                if let Some(value) = title {
                    append_text_field(&mut output, span.number, value);
                }
            },
            AxisTitleUpdate::Replace { visible, .. } => {
                if let Some(value) = visible {
                    append_varint_field(&mut output, span.number, u64::from(value));
                }
            },
        }
        Ok(())
    })?;
    for (slot, number, update, is_text) in selected_fields(write) {
        if saw[slot] {
            continue;
        }
        match update {
            AxisTitleUpdate::Preserve => {},
            AxisTitleUpdate::Replace { title, .. } if is_text => {
                if let Some(value) = title {
                    append_text_field(&mut output, number, value);
                }
            },
            AxisTitleUpdate::Replace { visible, .. } => {
                if let Some(value) = visible {
                    append_varint_field(&mut output, number, u64::from(value));
                }
            },
        }
    }
    if output.len() != output_bytes {
        return Err(DecodeError::projection());
    }
    Ok(output)
}

fn check_option_execution_limits(
    requirements: RewriteExecutionRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    check_execution_limits(
        requirements,
        RewriteExecutionLimits {
            output_bytes: options.max_output_bytes,
            fields: options.max_fields,
            work_bytes: options.max_work_bytes,
            max_depth: options.recursion_limit,
            allocations: options.max_allocations,
            retained_bytes: options.max_retained_bytes,
            scratch_bytes: options.max_scratch_bytes,
        },
    )
}

fn check_execution_limits(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    for (observed, maximum, limit) in [
        (
            requirements.output_bytes,
            limits.output_bytes,
            DecodeLimit::Output {
                observed: requirements.output_bytes,
                maximum: limits.output_bytes,
            },
        ),
        (
            requirements.fields,
            limits.fields,
            DecodeLimit::Fields {
                observed: requirements.fields,
                maximum: limits.fields,
            },
        ),
        (
            requirements.work_bytes,
            limits.work_bytes,
            DecodeLimit::Work {
                observed: requirements.work_bytes,
                maximum: limits.work_bytes,
            },
        ),
        (
            requirements.allocations,
            limits.allocations,
            DecodeLimit::Allocations {
                observed: requirements.allocations,
                maximum: limits.allocations,
            },
        ),
        (
            requirements.retained_bytes,
            limits.retained_bytes,
            DecodeLimit::Retained {
                observed: requirements.retained_bytes,
                maximum: limits.retained_bytes,
            },
        ),
        (
            requirements.scratch_bytes,
            limits.scratch_bytes,
            DecodeLimit::Scratch {
                observed: requirements.scratch_bytes,
                maximum: limits.scratch_bytes,
            },
        ),
    ] {
        if observed > maximum {
            return Err(DecodeError {
                kind: DecodeErrorKind::Resource(limit),
            });
        }
    }
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError {
            kind: DecodeErrorKind::Resource(DecodeLimit::Nesting {
                observed: requirements.max_depth,
                maximum: limits.max_depth,
            }),
        });
    }
    Ok(())
}

fn varint_field_len(number: u32, value: u64) -> usize {
    varint_len(u64::from(number) << 3) + varint_len(value)
}

fn text_field_len(number: u32, value: &str) -> Option<usize> {
    varint_len((u64::from(number) << 3) | 2)
        .checked_add(varint_len(value.len() as u64))?
        .checked_add(value.len())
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
