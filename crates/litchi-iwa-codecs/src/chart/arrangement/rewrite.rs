use super::{
    Budget, CHART_DRAWABLE_SUPER_FIELD, CHART_DRAWABLE_SUPER_NAME, ChartArrangementSnapshot,
    ChartArrangementWrite, DRAWABLE_ASPECT_RATIO_LOCKED_FIELD, DRAWABLE_ASPECT_RATIO_LOCKED_NAME,
    DRAWABLE_DEPTH, DRAWABLE_LOCKED_FIELD, DRAWABLE_LOCKED_NAME, DecodeError, DecodeLimit,
    DecodeOptions, DecodeReport, MAX_AUTOMATIC_LIMIT, MAX_RECURSION_LIMIT,
    NormalizedArrangementWrite, NormalizedWrite, ParseItem, ROOT_DEPTH, RewriteExecutionLimits,
    RewriteExecutionRequirements, RewriteOutput, RewriteReport, check_execution_limits,
    check_option_execution_limits, decode_with_budget, field_size_overflow, output_size_overflow,
    parse_strict_field, require_canonical_bool, retained_size_overflow, validate_decode_input,
    work_size_overflow,
};

/// One source-preserving chart-arrangement rewrite prepared without allocating
/// candidate output.
#[derive(Debug, Clone, Copy)]
pub struct PreparedChartArrangementRewrite<'source> {
    pub(super) source: &'source [u8],
    update: NormalizedArrangementWrite,
    pub(super) options: DecodeOptions,
    source_report: DecodeReport,
    pub(super) requirements: RewriteExecutionRequirements,
    emitter_fields: usize,
    emitter_work: usize,
    candidate_fields: usize,
    candidate_work: usize,
}

impl PreparedChartArrangementRewrite<'_> {
    /// Return source-only preparation accounting.
    #[must_use]
    pub const fn prepare_report(self) -> DecodeReport {
        self.source_report
    }

    /// Return exact aggregate execution requirements.
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Allocate and validate the candidate after checking caller ceilings.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_execution_limits(self.requirements, limits)?;
        let mut output = reserve_output(self.requirements.output_bytes)?;
        if self.requirements.output_bytes == self.source.len() && !updates_changed(self.update) {
            output.extend_from_slice(self.source);
        } else {
            let report = emit_rewrite(self.source, self.update, self.options, &mut output)?;
            if report.fields() != self.emitter_fields || report.work_bytes() != self.emitter_work {
                return Err(DecodeError::projection());
            }
        }
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::projection());
        }

        if updates_changed(self.update) {
            let readback_options = DecodeOptions {
                max_message_bytes: output.len().max(1),
                max_output_bytes: self.options.max_output_bytes.max(output.len()),
                ..self.options
            };
            validate_decode_input(&output, readback_options)?;
            let mut readback_budget = Budget::new(&output, readback_options);
            let readback = decode_with_budget(&output, readback_options, &mut readback_budget)?;
            let report = readback_budget.report();
            if report.fields() != self.candidate_fields
                || report.work_bytes() != self.candidate_work
            {
                return Err(DecodeError::projection());
            }
            if !candidate_matches(readback, self.update) {
                return Err(DecodeError::projection());
            }
        }

        Ok(RewriteOutput {
            output,
            report: RewriteReport {
                input_bytes: self.source.len(),
                output_bytes: self.requirements.output_bytes,
                fields: self.requirements.fields,
                work_bytes: self.requirements.work_bytes,
                max_depth: self.requirements.max_depth,
                allocations: self.requirements.allocations,
                retained_bytes: self.requirements.retained_bytes,
                scratch_bytes: self.requirements.scratch_bytes,
                changed: updates_changed(self.update),
            },
        })
    }
}

/// Prepare a source-preserving chart Arrange rewrite without allocating output.
pub fn prepare_chart_arrangement_rewrite<'source>(
    source: &'source [u8],
    write: ChartArrangementWrite,
    options: DecodeOptions,
) -> Result<PreparedChartArrangementRewrite<'source>, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let current = decode_with_budget(source, options, &mut budget)?;
    let source_report = budget.report();
    let update = normalize_write(current, write);
    let measure = measure_rewrite(source, update, options, &mut budget)?;

    if measure.changed {
        // The emitter scans the root and measures then emits the selected
        // nested drawable. Candidate readback performs both strict and Buffa
        // traversals. Charge those exact visits before reserving the sole
        // output allocation so limits cannot fail after publication.
        budget.charge_fields(measure.emitter_fields)?;
        budget.charge_fields(measure.candidate_fields)?;
        budget.charge_work(measure.emitter_work)?;
        budget.charge_work(measure.candidate_work)?;
    }

    let retained_bytes = source
        .len()
        .checked_add(measure.output_bytes)
        .ok_or_else(|| retained_size_overflow(options.max_retained_bytes))?;
    let requirements = RewriteExecutionRequirements {
        output_bytes: measure.output_bytes,
        fields: budget.fields,
        work_bytes: budget.work_bytes,
        max_depth: budget.max_depth.max(measure.max_depth),
        allocations: usize::from(measure.output_bytes != 0),
        retained_bytes,
        scratch_bytes: measure.output_bytes,
    };
    check_option_execution_limits(requirements, options)?;
    Ok(PreparedChartArrangementRewrite {
        source,
        update,
        options,
        source_report,
        requirements,
        emitter_fields: measure.emitter_fields,
        emitter_work: measure.emitter_work,
        candidate_fields: measure.candidate_fields,
        candidate_work: measure.candidate_work,
    })
}

/// Rewrite both selected chart Arrange controls.
pub fn rewrite_chart_arrangement(
    source: &[u8],
    write: ChartArrangementWrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    Ok(rewrite_chart_arrangement_with_report(source, write, options)?.0)
}

/// Rewrite both selected controls and return exact accounting.
pub fn rewrite_chart_arrangement_with_report(
    source: &[u8],
    write: ChartArrangementWrite,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let prepared = prepare_chart_arrangement_rewrite(source, write, options)?;
    let output = prepared.execute(prepared.execution_requirements().exact())?;
    let report = output.report;
    Ok((output.into_output(), report))
}

fn normalize_write(
    current: ChartArrangementSnapshot<'_>,
    write: ChartArrangementWrite,
) -> NormalizedArrangementWrite {
    NormalizedArrangementWrite {
        locked: normalize_value(current.locked, write.locked, write.preserve_absent_false),
        constrain_proportions: normalize_value(
            current.constrain_proportions,
            write.constrain_proportions,
            write.preserve_absent_false,
        ),
    }
}

fn normalize_value(
    current: Option<bool>,
    desired: Option<bool>,
    preserve_absent_false: bool,
) -> NormalizedWrite {
    match desired {
        None => {
            if current.is_some() {
                NormalizedWrite::Clear
            } else {
                NormalizedWrite::Preserve
            }
        },
        Some(value) if current == Some(value) => NormalizedWrite::Preserve,
        Some(false) if current.is_none() && preserve_absent_false => NormalizedWrite::Preserve,
        Some(value) => NormalizedWrite::Replace(value),
    }
}

fn updates_changed(update: NormalizedArrangementWrite) -> bool {
    !matches!(update.locked, NormalizedWrite::Preserve)
        || !matches!(update.constrain_proportions, NormalizedWrite::Preserve)
}

fn candidate_matches(
    snapshot: ChartArrangementSnapshot<'_>,
    update: NormalizedArrangementWrite,
) -> bool {
    matches_update(snapshot.locked, update.locked)
        && matches_update(snapshot.constrain_proportions, update.constrain_proportions)
}

fn matches_update(current: Option<bool>, update: NormalizedWrite) -> bool {
    match update {
        NormalizedWrite::Preserve => true,
        NormalizedWrite::Replace(value) => current == Some(value),
        NormalizedWrite::Clear => current.is_none(),
    }
}

#[derive(Clone, Copy, Debug)]
struct RewriteMeasure {
    output_bytes: usize,
    candidate_fields: usize,
    emitter_fields: usize,
    emitter_work: usize,
    candidate_work: usize,
    max_depth: u32,
    changed: bool,
}

#[derive(Clone, Copy, Debug)]
struct DrawableRewriteMeasure {
    output_bytes: usize,
    source_bytes: usize,
    source_fields: usize,
    candidate_fields: usize,
    changed: bool,
}

fn measure_rewrite(
    source: &[u8],
    update: NormalizedArrangementWrite,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<RewriteMeasure, DecodeError> {
    let fields_before = budget.fields;
    budget.message(source.len(), ROOT_DEPTH)?;
    let mut remaining = source;
    let mut output_bytes = 0usize;
    let mut saw_super = false;
    let mut nested_measure = None;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let item = parse_strict_field(&mut remaining, budget, ROOT_DEPTH)?;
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
        if field.number != CHART_DRAWABLE_SUPER_FIELD {
            output_bytes = output_bytes
                .checked_add(end - start)
                .ok_or_else(|| output_size_overflow(options.max_output_bytes))?;
            continue;
        }
        if saw_super {
            return Err(DecodeError::duplicate(CHART_DRAWABLE_SUPER_NAME));
        }
        saw_super = true;
        let nested = field.length_delimited()?;
        let measured = measure_drawable(nested, update, options, budget)?;
        let replacement = if measured.changed {
            length_delimited_field_len(CHART_DRAWABLE_SUPER_FIELD, measured.output_bytes)?
        } else {
            end - start
        };
        output_bytes = output_bytes
            .checked_add(replacement)
            .ok_or_else(|| output_size_overflow(options.max_output_bytes))?;
        nested_measure = Some(measured);
    }

    let source_fields = budget
        .fields
        .checked_sub(fields_before)
        .ok_or_else(|| field_size_overflow(options.max_fields))?;
    let (candidate_fields, emitter_fields, emitter_work, candidate_nested_bytes, changed) =
        match nested_measure {
            Some(nested) => {
                let root_fields = source_fields
                    .checked_sub(nested.source_fields)
                    .ok_or_else(|| field_size_overflow(options.max_fields))?;
                let candidate_fields = root_fields
                    .checked_add(nested.candidate_fields)
                    .ok_or_else(|| field_size_overflow(options.max_fields))?;
                let emitter_fields = if nested.changed {
                    source_fields
                        .checked_add(nested.source_fields)
                        .ok_or_else(|| field_size_overflow(options.max_fields))?
                } else {
                    0
                };
                let emitter_work = if nested.changed {
                    nested
                        .source_bytes
                        .checked_mul(2)
                        .ok_or_else(|| work_size_overflow(options.max_work_bytes))?
                } else {
                    0
                };
                (
                    candidate_fields,
                    emitter_fields,
                    emitter_work,
                    nested.output_bytes,
                    nested.changed,
                )
            },
            None if updates_changed(update) => {
                let (nested_bytes, nested_fields) = measure_new_drawable(update)?;
                output_bytes = output_bytes
                    .checked_add(length_delimited_field_len(
                        CHART_DRAWABLE_SUPER_FIELD,
                        nested_bytes,
                    )?)
                    .ok_or_else(|| output_size_overflow(options.max_output_bytes))?;
                let candidate_fields = source_fields
                    .checked_add(1)
                    .and_then(|value| value.checked_add(nested_fields))
                    .ok_or_else(|| field_size_overflow(options.max_fields))?;
                (candidate_fields, source_fields, 0, nested_bytes, true)
            },
            None => (source_fields, 0, 0, 0, false),
        };
    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::resource(DecodeLimit::Output {
            observed: output_bytes,
            maximum: options.max_output_bytes,
        }));
    }
    let candidate_work = if changed {
        output_bytes
            .checked_add(candidate_nested_bytes)
            .and_then(|bytes| bytes.checked_mul(3))
            .ok_or_else(|| work_size_overflow(options.max_work_bytes))?
    } else {
        0
    };
    Ok(RewriteMeasure {
        output_bytes,
        candidate_fields,
        emitter_fields,
        emitter_work,
        candidate_work,
        max_depth: budget
            .max_depth
            .max(if changed { DRAWABLE_DEPTH } else { ROOT_DEPTH }),
        changed,
    })
}

fn measure_drawable(
    source: &[u8],
    update: NormalizedArrangementWrite,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<DrawableRewriteMeasure, DecodeError> {
    let fields_before = budget.fields;
    budget.message(source.len(), DRAWABLE_DEPTH)?;
    let mut remaining = source;
    let mut output_bytes = 0usize;
    let mut locked = None;
    let mut constrain_proportions = None;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let item = parse_strict_field(&mut remaining, budget, DRAWABLE_DEPTH)?;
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
            DRAWABLE_LOCKED_FIELD => {
                if locked.is_some() {
                    return Err(DecodeError::duplicate(DRAWABLE_LOCKED_NAME));
                }
                locked = Some(require_canonical_bool(field.varint()?)?);
                replacement_len(locked, update.locked, DRAWABLE_LOCKED_FIELD, end - start)?
            },
            DRAWABLE_ASPECT_RATIO_LOCKED_FIELD => {
                if constrain_proportions.is_some() {
                    return Err(DecodeError::duplicate(DRAWABLE_ASPECT_RATIO_LOCKED_NAME));
                }
                constrain_proportions = Some(require_canonical_bool(field.varint()?)?);
                replacement_len(
                    constrain_proportions,
                    update.constrain_proportions,
                    DRAWABLE_ASPECT_RATIO_LOCKED_FIELD,
                    end - start,
                )?
            },
            _ => end - start,
        };
        output_bytes = output_bytes
            .checked_add(replacement)
            .ok_or_else(|| output_size_overflow(options.max_output_bytes))?;
    }
    let source_fields = budget
        .fields
        .checked_sub(fields_before)
        .ok_or_else(|| field_size_overflow(options.max_fields))?;
    let locked_update = normalized_append_len(locked, update.locked, DRAWABLE_LOCKED_FIELD);
    let constrain_update = normalized_append_len(
        constrain_proportions,
        update.constrain_proportions,
        DRAWABLE_ASPECT_RATIO_LOCKED_FIELD,
    );
    output_bytes = output_bytes
        .checked_add(locked_update)
        .and_then(|value| value.checked_add(constrain_update))
        .ok_or_else(|| output_size_overflow(options.max_output_bytes))?;
    let candidate_fields = adjusted_field_count(
        adjusted_field_count(source_fields, locked, update.locked)?,
        constrain_proportions,
        update.constrain_proportions,
    )?;
    let changed = updates_changed_for_values(locked, constrain_proportions, update);
    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::resource(DecodeLimit::Output {
            observed: output_bytes,
            maximum: options.max_output_bytes,
        }));
    }
    Ok(DrawableRewriteMeasure {
        output_bytes,
        source_bytes: source.len(),
        source_fields,
        candidate_fields,
        changed,
    })
}

fn replacement_len(
    current: Option<bool>,
    update: NormalizedWrite,
    number: u32,
    original_len: usize,
) -> Result<usize, DecodeError> {
    Ok(match update {
        NormalizedWrite::Preserve => original_len,
        NormalizedWrite::Replace(value) => varint_field_len(number, u64::from(value)),
        NormalizedWrite::Clear => {
            if current.is_some() {
                0
            } else {
                original_len
            }
        },
    })
}

fn normalized_append_len(current: Option<bool>, update: NormalizedWrite, number: u32) -> usize {
    match (current, update) {
        (None, NormalizedWrite::Replace(value)) => varint_field_len(number, u64::from(value)),
        _ => 0,
    }
}

fn measure_new_drawable(update: NormalizedArrangementWrite) -> Result<(usize, usize), DecodeError> {
    let mut bytes = 0usize;
    let mut fields = 0usize;
    if let NormalizedWrite::Replace(value) = update.locked {
        bytes = bytes
            .checked_add(varint_field_len(DRAWABLE_LOCKED_FIELD, u64::from(value)))
            .ok_or_else(|| output_size_overflow(MAX_AUTOMATIC_LIMIT))?;
        fields += 1;
    }
    if let NormalizedWrite::Replace(value) = update.constrain_proportions {
        bytes = bytes
            .checked_add(varint_field_len(
                DRAWABLE_ASPECT_RATIO_LOCKED_FIELD,
                u64::from(value),
            ))
            .ok_or_else(|| output_size_overflow(MAX_AUTOMATIC_LIMIT))?;
        fields += 1;
    }
    Ok((bytes, fields))
}

fn adjusted_field_count(
    source_fields: usize,
    current: Option<bool>,
    update: NormalizedWrite,
) -> Result<usize, DecodeError> {
    let removed = usize::from(current.is_some() && matches!(update, NormalizedWrite::Clear));
    let added = usize::from(current.is_none() && matches!(update, NormalizedWrite::Replace(_)));
    source_fields
        .checked_sub(removed)
        .and_then(|value| value.checked_add(added))
        .ok_or_else(|| field_size_overflow(MAX_AUTOMATIC_LIMIT))
}

fn updates_changed_for_values(
    locked: Option<bool>,
    constrain_proportions: Option<bool>,
    update: NormalizedArrangementWrite,
) -> bool {
    !matches!(
        update_for_value(locked, update.locked),
        NormalizedWrite::Preserve
    ) || !matches!(
        update_for_value(constrain_proportions, update.constrain_proportions),
        NormalizedWrite::Preserve
    )
}

fn update_for_value(current: Option<bool>, update: NormalizedWrite) -> NormalizedWrite {
    match update {
        NormalizedWrite::Clear if current.is_none() => NormalizedWrite::Preserve,
        other => other,
    }
}

fn emit_rewrite(
    source: &[u8],
    update: NormalizedArrangementWrite,
    options: DecodeOptions,
    output: &mut Vec<u8>,
) -> Result<DecodeReport, DecodeError> {
    let mut budget = Budget::new(source, options);
    let mut remaining = source;
    let mut saw_super = false;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let item = parse_strict_field(&mut remaining, &mut budget, ROOT_DEPTH)?;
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
        if field.number != CHART_DRAWABLE_SUPER_FIELD {
            output.extend_from_slice(&source[start..end]);
            continue;
        }
        if saw_super {
            return Err(DecodeError::duplicate(CHART_DRAWABLE_SUPER_NAME));
        }
        saw_super = true;
        let nested = field.length_delimited()?;
        if updates_changed(update) {
            let measure = measure_drawable(
                nested,
                update,
                DecodeOptions::new(
                    MAX_AUTOMATIC_LIMIT,
                    MAX_AUTOMATIC_LIMIT,
                    MAX_AUTOMATIC_LIMIT,
                    MAX_RECURSION_LIMIT,
                ),
                &mut budget,
            )?;
            append_length_delimited_field(output, CHART_DRAWABLE_SUPER_FIELD, measure.output_bytes);
            emit_drawable(nested, update, &mut budget, output)?;
        } else {
            output.extend_from_slice(&source[start..end]);
        }
    }
    if !saw_super && updates_changed(update) {
        let (nested_bytes, _) = measure_new_drawable(update)?;
        append_length_delimited_field(output, CHART_DRAWABLE_SUPER_FIELD, nested_bytes);
        emit_new_drawable(update, output);
    }
    Ok(budget.report())
}

fn emit_drawable(
    source: &[u8],
    update: NormalizedArrangementWrite,
    budget: &mut Budget,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut remaining = source;
    let mut locked = None;
    let mut constrain_proportions = None;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let item = parse_strict_field(&mut remaining, budget, DRAWABLE_DEPTH)?;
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
            DRAWABLE_LOCKED_FIELD => {
                if locked.is_some() {
                    return Err(DecodeError::duplicate(DRAWABLE_LOCKED_NAME));
                }
                locked = Some(require_canonical_bool(field.varint()?)?);
                emit_selected_bool(
                    output,
                    DRAWABLE_LOCKED_FIELD,
                    update.locked,
                    &source[start..end],
                );
            },
            DRAWABLE_ASPECT_RATIO_LOCKED_FIELD => {
                if constrain_proportions.is_some() {
                    return Err(DecodeError::duplicate(DRAWABLE_ASPECT_RATIO_LOCKED_NAME));
                }
                constrain_proportions = Some(require_canonical_bool(field.varint()?)?);
                emit_selected_bool(
                    output,
                    DRAWABLE_ASPECT_RATIO_LOCKED_FIELD,
                    update.constrain_proportions,
                    &source[start..end],
                );
            },
            _ => output.extend_from_slice(&source[start..end]),
        }
    }
    if let NormalizedWrite::Replace(value) = update.locked
        && locked.is_none()
    {
        append_varint_field(output, DRAWABLE_LOCKED_FIELD, u64::from(value));
    }
    if let NormalizedWrite::Replace(value) = update.constrain_proportions
        && constrain_proportions.is_none()
    {
        append_varint_field(output, DRAWABLE_ASPECT_RATIO_LOCKED_FIELD, u64::from(value));
    }
    Ok(())
}

fn emit_new_drawable(update: NormalizedArrangementWrite, output: &mut Vec<u8>) {
    if let NormalizedWrite::Replace(value) = update.locked {
        append_varint_field(output, DRAWABLE_LOCKED_FIELD, u64::from(value));
    }
    if let NormalizedWrite::Replace(value) = update.constrain_proportions {
        append_varint_field(output, DRAWABLE_ASPECT_RATIO_LOCKED_FIELD, u64::from(value));
    }
}

fn emit_selected_bool(output: &mut Vec<u8>, number: u32, update: NormalizedWrite, original: &[u8]) {
    match update {
        NormalizedWrite::Preserve => output.extend_from_slice(original),
        NormalizedWrite::Replace(value) => {
            append_varint_field(output, number, u64::from(value));
        },
        NormalizedWrite::Clear => {},
    }
}

pub(super) fn reserve_output(amount: usize) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(amount)
        .map_err(|_error| DecodeError::allocation(amount))?;
    if output.capacity() != amount {
        return Err(DecodeError::allocation(amount));
    }
    Ok(output)
}

fn append_length_delimited_field(output: &mut Vec<u8>, number: u32, length: usize) {
    append_varint(output, u64::from(number) << 3 | 2);
    append_varint(output, length as u64);
}

fn append_varint_field(output: &mut Vec<u8>, number: u32, value: u64) {
    append_varint(output, u64::from(number) << 3);
    append_varint(output, value);
}

fn length_delimited_field_len(number: u32, length: usize) -> Result<usize, DecodeError> {
    let length =
        u64::try_from(length).map_err(|_error| output_size_overflow(MAX_AUTOMATIC_LIMIT))?;
    varint_len(u64::from(number) << 3 | 2)
        .checked_add(varint_len(length))
        .and_then(|value| value.checked_add(length as usize))
        .ok_or_else(|| output_size_overflow(MAX_AUTOMATIC_LIMIT))
}

fn varint_field_len(number: u32, value: u64) -> usize {
    varint_len(u64::from(number) << 3) + varint_len(value)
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
