use super::{
    AxisValueBound, AxisValueSettingsSnapshot, AxisValueSettingsWrite, Budget,
    CHART_AXIS_VALUE_MAJOR_STEPS_FIELD, CHART_AXIS_VALUE_MAXIMUM_FIELD,
    CHART_AXIS_VALUE_MINIMUM_FIELD, CHART_AXIS_VALUE_MINOR_STEPS_FIELD,
    CHART_AXIS_VALUE_SCALE_FIELD, ComponentUpdate, DecodeError, DecodeErrorKind, DecodeLimit,
    DecodeOptions, DecodeReport, FieldSpan, INDEX_FIELD_COUNT, MAX_AUTOMATIC_LIMIT, ROOT_DEPTH,
    RewriteExecutionLimits, RewriteExecutionRequirements, RewriteOutput, RewriteReport, Scale,
    ScaleUpdate, SpanIndex, check_execution_limits, check_option_execution_limits,
    decode_axis_value_settings_with_report, decode_with_budget, field_size_overflow,
    finite_hard_message_limit, output_size_overflow, resource_error, retained_size_overflow,
    selected_slot, validate_decode_input, work_size_overflow,
};

/// One source-preserving rewrite prepared without allocating its candidate.
#[derive(Debug, Clone, Copy)]
pub struct PreparedAxisValueSettingsRewrite<'source> {
    pub(super) source: &'source [u8],
    current: AxisValueSettingsSnapshot<'source>,
    pub(super) write: AxisValueSettingsWrite,
    pub(super) options: DecodeOptions,
    source_report: DecodeReport,
    pub(super) requirements: RewriteExecutionRequirements,
    candidate_fields: usize,
    candidate_work: usize,
    candidate_depth: u32,
}

impl PreparedAxisValueSettingsRewrite<'_> {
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

    /// Execute once after checking caller-provided ceilings.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_execution_limits(self.requirements, limits)?;
        let output = emit_rewrite(
            self.source,
            self.current,
            self.write,
            self.current.index,
            self.requirements.output_bytes,
        )?;
        let readback_options = DecodeOptions::new(
            output.len(),
            self.candidate_fields,
            self.candidate_work,
            self.options.recursion_limit,
        )
        .with_max_output_bytes(self.options.max_output_bytes)
        .with_max_allocations(self.options.max_allocations)
        .with_max_retained_bytes(self.options.max_retained_bytes)
        .with_max_scratch_bytes(self.options.max_scratch_bytes);
        let (readback, candidate_report) =
            decode_axis_value_settings_with_report(&output, readback_options)?;
        if candidate_report.fields != self.candidate_fields
            || candidate_report.work_bytes != self.candidate_work
            || candidate_report.max_depth != self.candidate_depth
            || !candidate_matches(readback, self.current, self.write)
        {
            return Err(DecodeError::projection());
        }
        Ok(RewriteOutput {
            report: RewriteReport {
                input_bytes: self.source.len(),
                output_bytes: output.len(),
                fields: self.requirements.fields,
                work_bytes: self.requirements.work_bytes,
                max_depth: self.requirements.max_depth,
                allocations: self.requirements.allocations,
                retained_bytes: self.requirements.retained_bytes,
                scratch_bytes: self.requirements.scratch_bytes,
                changed: output.as_slice() != self.source,
            },
            output,
        })
    }
}

/// Prepare a source-preserving settings rewrite without allocating output.
pub fn prepare_axis_value_settings_rewrite<'source>(
    source: &'source [u8],
    write: AxisValueSettingsWrite,
    options: DecodeOptions,
) -> Result<PreparedAxisValueSettingsRewrite<'source>, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let current = decode_with_budget(source, options, &mut budget)?;
    let source_report = budget.report();
    let write = normalize_write(current, write);
    let measure = measure_rewrite_output(source, current, write, current.index)?;
    let hard_output_limit = finite_hard_message_limit();
    if measure.output_bytes > hard_output_limit {
        return Err(resource_error(DecodeLimit::Output {
            observed: measure.output_bytes,
            maximum: hard_output_limit,
        }));
    }
    let candidate_work = candidate_work_estimate(measure.output_bytes, measure.nested_bytes)?;
    let candidate_fields = candidate_field_count(current.index, write)?;
    let fields = source_report
        .fields
        .checked_add(candidate_fields)
        .and_then(|value| value.checked_add(measure.rewrite_fields))
        .ok_or_else(|| field_size_overflow(options.max_fields))?;
    let work_bytes = source_report
        .work_bytes
        .checked_add(
            measure
                .output_bytes
                .checked_mul(2)
                .ok_or_else(|| work_size_overflow(options.max_work_bytes))?,
        )
        .and_then(|value| value.checked_add(candidate_work))
        .ok_or_else(|| work_size_overflow(options.max_work_bytes))?;
    let retained_bytes = source
        .len()
        .checked_add(measure.output_bytes)
        .ok_or_else(|| retained_size_overflow(options.max_retained_bytes))?;
    let allocations = usize::from(measure.output_bytes != 0);
    let requirements = RewriteExecutionRequirements {
        output_bytes: measure.output_bytes,
        fields,
        work_bytes,
        max_depth: current.index.max_depth.max(measure.max_depth),
        allocations,
        retained_bytes,
        scratch_bytes: measure.output_bytes,
    };
    check_option_execution_limits(requirements, options)?;
    Ok(PreparedAxisValueSettingsRewrite {
        source,
        current,
        write,
        options,
        source_report,
        requirements,
        candidate_fields,
        candidate_work,
        candidate_depth: measure.max_depth,
    })
}

/// Rewrite selected settings fields while preserving all unselected source.
pub fn rewrite_axis_value_settings(
    source: &[u8],
    write: AxisValueSettingsWrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    Ok(rewrite_axis_value_settings_with_report(source, write, options)?.0)
}

/// Rewrite selected settings fields and return exact accounting.
pub fn rewrite_axis_value_settings_with_report(
    source: &[u8],
    write: AxisValueSettingsWrite,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let prepared = prepare_axis_value_settings_rewrite(source, write, options)?;
    let output = prepared.execute(prepared.execution_requirements().exact())?;
    let report = output.report;
    Ok((output.into_output(), report))
}

/// Explicit generated-extension spelling for the source-local rewrite.
pub fn rewrite_axis_value_settings_extension(
    source: &[u8],
    write: AxisValueSettingsWrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    rewrite_axis_value_settings(source, write, options)
}

fn normalize_write(
    current: AxisValueSettingsSnapshot<'_>,
    write: AxisValueSettingsWrite,
) -> AxisValueSettingsWrite {
    let bounds = match write.bounds {
        ComponentUpdate::Replace(value) if value == current.bounds() => ComponentUpdate::Preserve,
        value => value,
    };
    let steps = match write.steps {
        ComponentUpdate::Replace(value) if value == current.steps() => ComponentUpdate::Preserve,
        value => value,
    };
    let scale = match write.scale {
        ScaleUpdate::Replace { value, explicit } => {
            let value = Scale::from_native(value.native_value());
            if value == current.scale() && (!explicit || current.scale_present()) {
                ScaleUpdate::Preserve
            } else {
                ScaleUpdate::Replace { value, explicit }
            }
        },
        value => value,
    };
    AxisValueSettingsWrite {
        bounds,
        steps,
        scale,
    }
}

#[derive(Clone, Copy, Debug)]
struct RewriteMeasure {
    output_bytes: usize,
    nested_bytes: usize,
    rewrite_fields: usize,
    max_depth: u32,
}

fn measure_rewrite_output(
    source: &[u8],
    _current: AxisValueSettingsSnapshot<'_>,
    write: AxisValueSettingsWrite,
    index: SpanIndex,
) -> Result<RewriteMeasure, DecodeError> {
    let mut output_bytes = source.len();
    let mut nested_bytes = 0usize;
    let mut rewrite_fields = 0usize;
    // Clearing both nested bounds may reduce the candidate depth below the
    // source depth, so derive this value from fields that survive.
    let mut max_depth = index.unselected_max_depth.max(ROOT_DEPTH);
    for slot in 1..INDEX_FIELD_COUNT {
        let Some(span) = index.selected[slot] else {
            continue;
        };
        let old_len = span.end - span.start;
        let update = update_for_index(write, slot);
        let new_len = replacement_len(source, slot, update, span)?;
        output_bytes = output_bytes
            .checked_sub(old_len)
            .and_then(|value| value.checked_add(new_len))
            .ok_or_else(output_size_overflow)?;
        if slot >= 4 && new_len != 0 {
            max_depth = max_depth.max(span.nested_max_depth);
            let payload_len = if span.nested_fields != 0 {
                let nested = &source[span.value_start..span.value_end];
                nested.len()
            } else {
                9
            };
            nested_bytes = nested_bytes
                .checked_add(payload_len)
                .ok_or_else(output_size_overflow)?;
            max_depth = max_depth.max(2);
        }
        rewrite_fields = rewrite_fields
            .checked_add(1)
            .ok_or_else(|| field_size_overflow(MAX_AUTOMATIC_LIMIT))?;
    }
    for slot in 1..INDEX_FIELD_COUNT {
        if index.selected[slot].is_some() {
            continue;
        }
        let update = update_for_index(write, slot);
        let appended = appended_len(slot, update)?;
        output_bytes = output_bytes
            .checked_add(appended)
            .ok_or_else(output_size_overflow)?;
        if appended != 0 {
            rewrite_fields = rewrite_fields
                .checked_add(if slot >= 4 { 2 } else { 1 })
                .ok_or_else(|| field_size_overflow(MAX_AUTOMATIC_LIMIT))?;
            if slot >= 4 {
                nested_bytes = nested_bytes
                    .checked_add(9)
                    .ok_or_else(output_size_overflow)?;
                max_depth = max_depth.max(2);
            }
        }
    }
    Ok(RewriteMeasure {
        output_bytes,
        nested_bytes,
        rewrite_fields,
        max_depth,
    })
}

fn update_for_slot(write: AxisValueSettingsWrite, slot: usize) -> Update {
    match slot {
        0 => Update::Preserve,
        1 => match write.steps {
            ComponentUpdate::Preserve => Update::Preserve,
            ComponentUpdate::Replace(value) => Update::Major(value.major()),
        },
        2 => match write.steps {
            ComponentUpdate::Preserve => Update::Preserve,
            ComponentUpdate::Replace(value) => Update::Minor(value.minor()),
        },
        3 => match write.scale {
            ScaleUpdate::Preserve => Update::Preserve,
            ScaleUpdate::Clear => Update::Scale(None),
            ScaleUpdate::Replace { value, .. } => Update::Scale(Some(value)),
        },
        4 => match write.bounds {
            ComponentUpdate::Preserve => Update::Preserve,
            ComponentUpdate::Replace(value) => Update::Maximum(value.maximum()),
        },
        5 => match write.bounds {
            ComponentUpdate::Preserve => Update::Preserve,
            ComponentUpdate::Replace(value) => Update::Minimum(value.minimum()),
        },
        _ => Update::Preserve,
    }
}

#[derive(Clone, Copy, Debug)]
enum Update {
    Preserve,
    Major(Option<u32>),
    Minor(Option<u32>),
    Scale(Option<Scale>),
    Maximum(Option<AxisValueBound>),
    Minimum(Option<AxisValueBound>),
}

fn update_for_index(write: AxisValueSettingsWrite, slot: usize) -> Update {
    // Field 4 is never selected by the semantic writer.
    if slot == 0 {
        Update::Preserve
    } else {
        update_for_slot(write, slot)
    }
}

fn replacement_len(
    source: &[u8],
    slot: usize,
    update: Update,
    span: FieldSpan,
) -> Result<usize, DecodeError> {
    let old = span.end - span.start;
    let value = match update {
        Update::Preserve => return Ok(old),
        Update::Major(value) | Update::Minor(value) => value.map_or(Ok(0), |value| {
            int32_field_len(field_number(slot), value as i32)
        })?,
        Update::Scale(value) => value.map_or(Ok(0), |value| {
            int32_field_len(field_number(slot), value.native_value())
        })?,
        Update::Maximum(value) | Update::Minimum(value) => {
            let Some(_bound) = value else { return Ok(0) };
            if span.nested_fields == 0 {
                bound_field_len(field_number(slot))?
            } else {
                let nested = &source[span.value_start..span.value_end];
                let old_inner_len = span
                    .nested_inner_end
                    .checked_sub(span.nested_inner_start)
                    .ok_or_else(output_size_overflow)?;
                let nested_len = nested
                    .len()
                    .checked_sub(old_inner_len)
                    .and_then(|length| length.checked_add(9))
                    .ok_or_else(output_size_overflow)?;
                length_delimited_len(field_number(slot), nested_len)?
            }
        },
    };
    Ok(value)
}

fn appended_len(slot: usize, update: Update) -> Result<usize, DecodeError> {
    Ok(match update {
        Update::Preserve => 0,
        Update::Major(value) | Update::Minor(value) => value.map_or(Ok(0), |value| {
            int32_field_len(field_number(slot), value as i32)
        })?,
        Update::Scale(value) => value.map_or(Ok(0), |value| {
            int32_field_len(field_number(slot), value.native_value())
        })?,
        Update::Maximum(value) | Update::Minimum(value) => {
            value.map_or(Ok(0), |_| bound_field_len(field_number(slot)))?
        },
    })
}

fn candidate_field_count(
    index: SpanIndex,
    write: AxisValueSettingsWrite,
) -> Result<usize, DecodeError> {
    let mut fields = index.total_fields;
    for slot in 1..INDEX_FIELD_COUNT {
        let update = update_for_index(write, slot);
        if let Some(span) = index.selected[slot] {
            let removed = match update {
                Update::Preserve
                | Update::Major(Some(_))
                | Update::Minor(Some(_))
                | Update::Scale(Some(_))
                | Update::Maximum(Some(_))
                | Update::Minimum(Some(_)) => 0,
                Update::Major(None) | Update::Minor(None) | Update::Scale(None) => 1,
                Update::Maximum(None) | Update::Minimum(None) => 1usize
                    .checked_add(span.nested_fields)
                    .ok_or_else(|| field_size_overflow(MAX_AUTOMATIC_LIMIT))?,
            };
            fields = fields
                .checked_sub(removed)
                .ok_or_else(|| field_size_overflow(MAX_AUTOMATIC_LIMIT))?;
        } else {
            let added = match update {
                Update::Preserve
                | Update::Major(None)
                | Update::Minor(None)
                | Update::Scale(None)
                | Update::Maximum(None)
                | Update::Minimum(None) => 0,
                Update::Major(Some(_)) | Update::Minor(Some(_)) | Update::Scale(Some(_)) => 1,
                Update::Maximum(Some(_)) | Update::Minimum(Some(_)) => 2,
            };
            fields = fields
                .checked_add(added)
                .ok_or_else(|| field_size_overflow(MAX_AUTOMATIC_LIMIT))?;
        }
    }
    Ok(fields)
}

fn candidate_work_estimate(output_bytes: usize, nested_bytes: usize) -> Result<usize, DecodeError> {
    output_bytes
        // Candidate strict root walk (2x) plus its private Buffa borrowed
        // projection walk (1x), followed by each nested number message (2x).
        .checked_mul(3)
        .and_then(|value| {
            nested_bytes
                .checked_mul(2)
                .and_then(|nested| value.checked_add(nested))
        })
        .ok_or_else(|| work_size_overflow(MAX_AUTOMATIC_LIMIT))
}

fn candidate_matches(
    candidate: AxisValueSettingsSnapshot<'_>,
    current: AxisValueSettingsSnapshot<'_>,
    write: AxisValueSettingsWrite,
) -> bool {
    let expected_bounds = match write.bounds {
        ComponentUpdate::Preserve => current.bounds(),
        ComponentUpdate::Replace(value) => value,
    };
    let expected_steps = match write.steps {
        ComponentUpdate::Preserve => current.steps(),
        ComponentUpdate::Replace(value) => value,
    };
    let (expected_scale, expected_presence) = match write.scale {
        ScaleUpdate::Preserve => (current.scale(), current.scale_present()),
        ScaleUpdate::Clear => (Scale::Linear, false),
        ScaleUpdate::Replace { value, .. } => (Scale::from_native(value.native_value()), true),
    };
    candidate.bounds() == expected_bounds
        && candidate.steps() == expected_steps
        && candidate.scale() == expected_scale
        && candidate.scale_present() == expected_presence
}

fn field_number(slot: usize) -> u32 {
    match slot {
        1 => CHART_AXIS_VALUE_MAJOR_STEPS_FIELD,
        2 => CHART_AXIS_VALUE_MINOR_STEPS_FIELD,
        3 => CHART_AXIS_VALUE_SCALE_FIELD,
        4 => CHART_AXIS_VALUE_MAXIMUM_FIELD,
        5 => CHART_AXIS_VALUE_MINIMUM_FIELD,
        _ => 0,
    }
}

fn int32_field_len(number: u32, value: i32) -> Result<usize, DecodeError> {
    let encoded = if value < 0 {
        u64::MAX - u64::from(value.unsigned_abs()) + 1
    } else {
        value as u64
    };
    varint_len(u64::from(number) << 3)
        .checked_add(varint_len(encoded))
        .ok_or_else(output_size_overflow)
}

fn bound_field_len(number: u32) -> Result<usize, DecodeError> {
    length_delimited_len(number, 9)
}

fn length_delimited_len(number: u32, length: usize) -> Result<usize, DecodeError> {
    let encoded_length = u64::try_from(length).map_err(|_error| output_size_overflow())?;
    varint_len((u64::from(number) << 3) | 2)
        .checked_add(varint_len(encoded_length))
        .and_then(|size| size.checked_add(length))
        .ok_or_else(output_size_overflow)
}

fn emit_rewrite(
    source: &[u8],
    current: AxisValueSettingsSnapshot<'_>,
    write: AxisValueSettingsWrite,
    index: SpanIndex,
    output_bytes: usize,
) -> Result<Vec<u8>, DecodeError> {
    let mut output = reserve_output(output_bytes)?;
    let mut cursor = 0usize;
    loop {
        let next = index
            .selected
            .iter()
            .flatten()
            .filter(|span| span.start >= cursor)
            .min_by_key(|span| span.start);
        let Some(span) = next else {
            append_bytes(&mut output, &source[cursor..])?;
            break;
        };
        append_bytes(&mut output, &source[cursor..span.start])?;
        let slot = selected_slot(span.number).ok_or_else(DecodeError::projection)?;
        let update = update_for_index(write, slot);
        emit_existing_field(&mut output, source, *span, slot, update)?;
        cursor = span.end;
    }
    for slot in 1..INDEX_FIELD_COUNT {
        if index.selected[slot].is_none() {
            emit_appended_field(&mut output, slot, update_for_index(write, slot))?;
        }
    }
    let _ = current;
    if output.len() != output_bytes {
        return Err(DecodeError::projection());
    }
    Ok(output)
}

fn emit_existing_field(
    output: &mut Vec<u8>,
    source: &[u8],
    span: FieldSpan,
    slot: usize,
    update: Update,
) -> Result<(), DecodeError> {
    match update {
        Update::Preserve => append_bytes(output, &source[span.start..span.end])?,
        Update::Major(value) | Update::Minor(value) => {
            if let Some(value) = value {
                append_i32_field(output, field_number(slot), value as i32)?;
            }
        },
        Update::Scale(value) => {
            if let Some(value) = value {
                append_i32_field(output, field_number(slot), value.native_value())?;
            }
        },
        Update::Maximum(value) | Update::Minimum(value) => {
            if let Some(value) = value {
                append_bound_field(output, source, span, field_number(slot), value.value())?;
            }
        },
    }
    Ok(())
}

fn emit_appended_field(
    output: &mut Vec<u8>,
    slot: usize,
    update: Update,
) -> Result<(), DecodeError> {
    match update {
        Update::Preserve => {},
        Update::Major(value) | Update::Minor(value) => {
            if let Some(value) = value {
                append_i32_field(output, field_number(slot), value as i32)?;
            }
        },
        Update::Scale(value) => {
            if let Some(value) = value {
                append_i32_field(output, field_number(slot), value.native_value())?;
            }
        },
        Update::Maximum(value) | Update::Minimum(value) => {
            if let Some(value) = value {
                append_bound_field(
                    output,
                    &[],
                    FieldSpan::EMPTY,
                    field_number(slot),
                    value.value(),
                )?;
            }
        },
    }
    Ok(())
}

impl FieldSpan {
    const EMPTY: Self = Self {
        number: 0,
        start: 0,
        end: 0,
        value_start: 0,
        value_end: 0,
        nested_inner_start: 0,
        nested_inner_end: 0,
        nested_fields: 0,
        nested_max_depth: 0,
    };
}

fn append_bound_field(
    output: &mut Vec<u8>,
    source: &[u8],
    span: FieldSpan,
    number: u32,
    value: f64,
) -> Result<(), DecodeError> {
    append_varint(output, (u64::from(number) << 3) | 2)?;
    if span.nested_fields == 0 {
        append_varint(output, 9)?;
        append_fixed64_field(output, value.to_bits())?;
    } else {
        let nested = &source[span.value_start..span.value_end];
        let nested_length = u64::try_from(nested.len()).map_err(|_error| output_size_overflow())?;
        append_varint(output, nested_length)?;
        append_bytes(output, &nested[..span.nested_inner_start])?;
        append_fixed64_field(output, value.to_bits())?;
        append_bytes(output, &nested[span.nested_inner_end..])?;
    }
    Ok(())
}

fn append_i32_field(output: &mut Vec<u8>, number: u32, value: i32) -> Result<(), DecodeError> {
    append_varint(output, u64::from(number) << 3)?;
    let encoded = if value < 0 {
        u64::MAX - u64::from(value.unsigned_abs()) + 1
    } else {
        value as u64
    };
    append_varint(output, encoded)
}

fn append_fixed64_field(output: &mut Vec<u8>, value: u64) -> Result<(), DecodeError> {
    append_varint(output, 9)?;
    append_bytes(output, &value.to_le_bytes())
}

fn reserve_output(amount: usize) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(amount)
        .map_err(|_error| DecodeError {
            kind: DecodeErrorKind::Allocation { amount },
        })?;
    if output.capacity() != amount {
        return Err(DecodeError {
            kind: DecodeErrorKind::Allocation { amount },
        });
    }
    Ok(output)
}

fn append_varint(output: &mut Vec<u8>, mut value: u64) -> Result<(), DecodeError> {
    while value >= 0x80 {
        append_byte(output, (value as u8 & 0x7f) | 0x80)?;
        value >>= 7;
    }
    append_byte(output, value as u8)
}

fn append_byte(output: &mut Vec<u8>, byte: u8) -> Result<(), DecodeError> {
    let required = output
        .len()
        .checked_add(1)
        .ok_or_else(output_size_overflow)?;
    if required > output.capacity() {
        return Err(DecodeError {
            kind: DecodeErrorKind::Allocation { amount: required },
        });
    }
    output.push(byte);
    Ok(())
}

fn append_bytes(output: &mut Vec<u8>, bytes: &[u8]) -> Result<(), DecodeError> {
    let required = output
        .len()
        .checked_add(bytes.len())
        .ok_or_else(output_size_overflow)?;
    if required > output.capacity() {
        return Err(DecodeError {
            kind: DecodeErrorKind::Allocation { amount: required },
        });
    }
    output.extend_from_slice(bytes);
    Ok(())
}

fn varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}
