use super::{
    Budget, CHART_LEGEND_VISIBLE_FIELD, ChartLegendVisibilitySnapshot, ChartLegendVisibilityWrite,
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, FieldSpan, MAX_AUTOMATIC_LIMIT,
    MAX_RECURSION_LIMIT, NormalizedWrite, ParseItem, ROOT_DEPTH, RewriteExecutionLimits,
    RewriteExecutionRequirements, RewriteOutput, RewriteReport, check_execution_limits,
    check_option_execution_limits, decode_chart_legend_visibility_with_report, decode_with_budget,
    field_size_overflow, output_size_overflow, parse_strict_field, retained_size_overflow,
    validate_decode_input, work_size_overflow,
};

/// One source-preserving legend rewrite prepared without allocating output.
#[derive(Debug, Clone, Copy)]
pub struct PreparedChartLegendVisibilityRewrite<'source> {
    pub(super) source: &'source [u8],
    update: NormalizedWrite,
    pub(super) options: DecodeOptions,
    source_report: DecodeReport,
    pub(super) requirements: RewriteExecutionRequirements,
    candidate_fields: usize,
    candidate_work: usize,
    candidate_depth: u32,
}

impl PreparedChartLegendVisibilityRewrite<'_> {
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
        let output = emit_rewrite(self.source, self.update, self.requirements.output_bytes)?;
        let readback_options = DecodeOptions::new(
            output.len().max(1),
            self.candidate_fields.max(1),
            self.candidate_work.max(1),
            self.options.recursion_limit,
        )
        .with_max_output_bytes(self.options.max_output_bytes)
        .with_max_allocations(self.options.max_allocations)
        .with_max_retained_bytes(self.options.max_retained_bytes)
        .with_max_scratch_bytes(self.options.max_scratch_bytes);
        let (readback, candidate_report) =
            decode_chart_legend_visibility_with_report(&output, readback_options)?;
        if candidate_report.fields != self.candidate_fields
            || candidate_report.work_bytes != self.candidate_work
            || candidate_report.max_depth != self.candidate_depth
            || !candidate_matches(readback, self.update)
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

/// Prepare a source-preserving legend rewrite without allocating output.
pub fn prepare_chart_legend_visibility_rewrite<'source>(
    source: &'source [u8],
    write: ChartLegendVisibilityWrite,
    options: DecodeOptions,
) -> Result<PreparedChartLegendVisibilityRewrite<'source>, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let current = decode_with_budget(source, options, &mut budget)?;
    let source_report = budget.report();
    let update = normalize_write(current, write);
    let measure = measure_rewrite_output(source, update, options, &mut budget)?;
    let candidate_fields = candidate_field_count(source_report.fields, current.visible, update)?;
    let candidate_work = candidate_work(measure.output_bytes)?;
    let fields = budget
        .fields
        .checked_add(source_report.fields)
        .and_then(|value| value.checked_add(candidate_fields))
        .ok_or_else(|| field_size_overflow(options.max_fields))?;
    let work_bytes = source_report
        .work_bytes
        .checked_add(
            source
                .len()
                .checked_mul(2)
                .ok_or_else(|| work_size_overflow(options.max_work_bytes))?,
        )
        .and_then(|value| {
            value.checked_add(candidate_work).and_then(|value| {
                // Emission is another complete strict wire walk.
                value.checked_add(source.len().checked_mul(2)?)
            })
        })
        .ok_or_else(|| work_size_overflow(options.max_work_bytes))?;
    let allocations = usize::from(measure.output_bytes != 0);
    let retained_bytes = source
        .len()
        .checked_add(measure.output_bytes)
        .ok_or_else(|| retained_size_overflow(options.max_retained_bytes))?;
    let requirements = RewriteExecutionRequirements {
        output_bytes: measure.output_bytes,
        fields,
        work_bytes,
        max_depth: source_report.max_depth.max(measure.max_depth),
        allocations,
        retained_bytes,
        scratch_bytes: measure.output_bytes,
    };
    check_option_execution_limits(requirements, options)?;
    Ok(PreparedChartLegendVisibilityRewrite {
        source,
        update,
        options,
        source_report,
        requirements,
        candidate_fields,
        candidate_work,
        candidate_depth: measure.max_depth,
    })
}

/// Compatibility spelling for callers using the shorter chart-legend name.
pub fn prepare_chart_legend_rewrite<'source>(
    source: &'source [u8],
    write: ChartLegendVisibilityWrite,
    options: DecodeOptions,
) -> Result<PreparedChartLegendVisibilityRewrite<'source>, DecodeError> {
    prepare_chart_legend_visibility_rewrite(source, write, options)
}

/// Rewrite field 20 while preserving all unselected source spans.
pub fn rewrite_chart_legend_visibility(
    source: &[u8],
    write: ChartLegendVisibilityWrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    Ok(rewrite_chart_legend_visibility_with_report(source, write, options)?.0)
}

/// Rewrite field 20 and return exact resource accounting.
pub fn rewrite_chart_legend_visibility_with_report(
    source: &[u8],
    write: ChartLegendVisibilityWrite,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let prepared = prepare_chart_legend_visibility_rewrite(source, write, options)?;
    let output = prepared.execute(prepared.execution_requirements().exact())?;
    let report = output.report;
    Ok((output.into_output(), report))
}

/// Compatibility spelling for callers using the shorter chart-legend name.
pub fn rewrite_chart_legend(
    source: &[u8],
    write: ChartLegendVisibilityWrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    rewrite_chart_legend_visibility(source, write, options)
}

fn normalize_write(
    current: ChartLegendVisibilitySnapshot<'_>,
    write: ChartLegendVisibilityWrite,
) -> NormalizedWrite {
    if write.clear {
        return if current.visible.is_some() {
            NormalizedWrite::Clear
        } else {
            NormalizedWrite::Preserve
        };
    }
    let Some(desired) = write.visible else {
        return NormalizedWrite::Preserve;
    };
    if current.visible == Some(desired)
        || (current.visible.is_none() && !desired && !write.force_presence)
    {
        NormalizedWrite::Preserve
    } else {
        NormalizedWrite::Replace(desired)
    }
}

fn candidate_matches(snapshot: ChartLegendVisibilitySnapshot<'_>, update: NormalizedWrite) -> bool {
    match update {
        NormalizedWrite::Preserve => true,
        NormalizedWrite::Replace(value) => snapshot.visible == Some(value),
        NormalizedWrite::Clear => snapshot.visible.is_none(),
    }
}

fn candidate_field_count(
    source_fields: usize,
    current: Option<bool>,
    update: NormalizedWrite,
) -> Result<usize, DecodeError> {
    let removed = usize::from(current.is_some() && !matches!(update, NormalizedWrite::Preserve));
    let added = usize::from(matches!(update, NormalizedWrite::Replace(_)));
    source_fields
        .checked_sub(removed)
        .and_then(|value| value.checked_add(added))
        .ok_or_else(|| field_size_overflow(MAX_AUTOMATIC_LIMIT))
}

fn measure_rewrite_output(
    source: &[u8],
    update: NormalizedWrite,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<RewriteMeasure, DecodeError> {
    let mut output_bytes = 0usize;
    let mut saw_selected = false;
    let mut max_depth = ROOT_DEPTH;
    visit_field_spans(source, budget, |span| {
        let replacement = if span.number == CHART_LEGEND_VISIBLE_FIELD {
            saw_selected = true;
            match update {
                NormalizedWrite::Preserve => span.end - span.start,
                NormalizedWrite::Replace(value) => {
                    varint_field_len(CHART_LEGEND_VISIBLE_FIELD, u64::from(value))
                },
                NormalizedWrite::Clear => 0,
            }
        } else {
            span.end - span.start
        };
        output_bytes = output_bytes
            .checked_add(replacement)
            .ok_or_else(|| output_size_overflow(options.max_output_bytes))?;
        Ok(())
    })?;
    if !saw_selected && let NormalizedWrite::Replace(value) = update {
        output_bytes = output_bytes
            .checked_add(varint_field_len(
                CHART_LEGEND_VISIBLE_FIELD,
                u64::from(value),
            ))
            .ok_or_else(|| output_size_overflow(options.max_output_bytes))?;
    }
    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::resource(DecodeLimit::Output {
            observed: output_bytes,
            maximum: options.max_output_bytes,
        }));
    }
    // The selected payload is scalar-only. Unknown groups are parsed by the
    // visitor and therefore still contribute to the observed depth.
    max_depth = budget.max_depth.max(max_depth);
    Ok(RewriteMeasure {
        output_bytes,
        max_depth,
    })
}

#[derive(Clone, Copy, Debug)]
struct RewriteMeasure {
    output_bytes: usize,
    max_depth: u32,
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

fn emit_rewrite(
    source: &[u8],
    update: NormalizedWrite,
    output_bytes: usize,
) -> Result<Vec<u8>, DecodeError> {
    let mut output = reserve_output(output_bytes)?;
    let mut saw_selected = false;
    let mut budget = Budget::new(
        source,
        DecodeOptions::new(
            MAX_AUTOMATIC_LIMIT,
            usize::MAX,
            usize::MAX,
            MAX_RECURSION_LIMIT,
        ),
    );
    visit_field_spans(source, &mut budget, |span| {
        let raw = &source[span.start..span.end];
        if span.number != CHART_LEGEND_VISIBLE_FIELD {
            output.extend_from_slice(raw);
            return Ok(());
        }
        saw_selected = true;
        match update {
            NormalizedWrite::Preserve => output.extend_from_slice(raw),
            NormalizedWrite::Replace(value) => {
                append_varint_field(&mut output, CHART_LEGEND_VISIBLE_FIELD, u64::from(value));
            },
            NormalizedWrite::Clear => {},
        }
        Ok(())
    })?;
    if !saw_selected && let NormalizedWrite::Replace(value) = update {
        append_varint_field(&mut output, CHART_LEGEND_VISIBLE_FIELD, u64::from(value));
    }
    if output.len() != output_bytes {
        return Err(DecodeError::projection());
    }
    Ok(output)
}

fn candidate_work(output_bytes: usize) -> Result<usize, DecodeError> {
    output_bytes
        .checked_mul(3)
        .ok_or_else(|| work_size_overflow(MAX_AUTOMATIC_LIMIT))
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
