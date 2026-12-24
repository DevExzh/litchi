use super::{
    Budget, DecodeError, DecodeOptions, FOOTER_ROWS_FIELD, HEADER_COLUMNS_FIELD,
    HEADER_COLUMNS_FROZEN_FIELD, HEADER_ROWS_FIELD, HEADER_ROWS_FROZEN_FIELD, Kind,
    REPEATING_HEADER_COLUMNS_FIELD, REPEATING_HEADER_ROWS_FIELD, RewriteReport,
    TABLE_COLUMNS_FIELD, TABLE_ROWS_FIELD, TableHeaderSettingsSnapshot, TableHeaderSettingsWrite,
    WireResourceLimit, decode_snapshot_with_budget_mode, skip, validate, varint,
};

/// Exact limits required by a prepared table-header rewrite.
///
/// Preparation performs all source validation and output sizing without
/// reserving the candidate buffer.  The requirements include the strict
/// source/rewrite/readback traversals and the single candidate allocation, so
/// callers can charge the operation before allowing execution to allocate.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    pub output_bytes: usize,
    pub fields: usize,
    pub work_bytes: usize,
    pub max_depth: u32,
    pub allocations: usize,
    pub retained_bytes: usize,
    pub scratch_bytes: usize,
}

impl RewriteExecutionRequirements {
    /// Return exact limits for this prepared operation.
    #[must_use]
    pub const fn exact(self) -> RewriteExecutionLimits {
        RewriteExecutionLimits {
            output_bytes: self.output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            allocations: self.allocations,
            retained_bytes: self.retained_bytes,
            scratch_bytes: self.scratch_bytes,
        }
    }

    /// Compatibility spelling used by package transaction owners.
    #[must_use]
    pub const fn exact_limits(self) -> RewriteExecutionLimits {
        self.exact()
    }
}

/// Caller-supplied ceilings replayed before candidate allocation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    pub output_bytes: usize,
    pub fields: usize,
    pub work_bytes: usize,
    pub max_depth: u32,
    pub allocations: usize,
    pub retained_bytes: usize,
    pub scratch_bytes: usize,
}

impl RewriteExecutionLimits {
    /// Build exact limits from prepared requirements.
    #[must_use]
    pub const fn exact(requirements: RewriteExecutionRequirements) -> Self {
        requirements.exact()
    }

    /// Build an unbounded limit set for trusted internal callers.
    #[must_use]
    pub const fn unrestricted() -> Self {
        Self {
            output_bytes: usize::MAX,
            fields: usize::MAX,
            work_bytes: usize::MAX,
            max_depth: u32::MAX,
            allocations: usize::MAX,
            retained_bytes: usize::MAX,
            scratch_bytes: usize::MAX,
        }
    }

    #[must_use]
    pub const fn with_output_bytes(mut self, value: usize) -> Self {
        self.output_bytes = value;
        self
    }

    #[must_use]
    pub const fn with_fields(mut self, value: usize) -> Self {
        self.fields = value;
        self
    }

    #[must_use]
    pub const fn with_work_bytes(mut self, value: usize) -> Self {
        self.work_bytes = value;
        self
    }

    #[must_use]
    pub const fn with_max_depth(mut self, value: u32) -> Self {
        self.max_depth = value;
        self
    }

    #[must_use]
    pub const fn with_allocations(mut self, value: usize) -> Self {
        self.allocations = value;
        self
    }

    #[must_use]
    pub const fn with_retained_bytes(mut self, value: usize) -> Self {
        self.retained_bytes = value;
        self
    }

    #[must_use]
    pub const fn with_scratch_bytes(mut self, value: usize) -> Self {
        self.scratch_bytes = value;
        self
    }
}

/// Candidate bytes and the exact accounting replayed by execution.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RewriteOutput {
    pub(super) bytes: Vec<u8>,
    pub(super) report: RewriteReport,
}

impl RewriteOutput {
    #[must_use]
    pub fn bytes(&self) -> &[u8] {
        &self.bytes
    }

    #[must_use]
    pub fn output(&self) -> &[u8] {
        &self.bytes
    }

    #[must_use]
    pub fn as_bytes(&self) -> &[u8] {
        &self.bytes
    }

    #[must_use]
    pub fn into_bytes(self) -> Vec<u8> {
        self.bytes
    }

    #[must_use]
    pub fn into_output(self) -> Vec<u8> {
        self.bytes
    }

    #[must_use]
    pub const fn report(&self) -> RewriteReport {
        self.report
    }
}

/// Borrowed table-header rewrite prepared for exact execution-limit replay.
#[derive(Debug, Clone, Copy)]
pub struct PreparedTableHeaderSettingsRewrite<'source> {
    pub(super) source: &'source [u8],
    pub(super) write: TableHeaderSettingsWrite,
    pub(super) options: DecodeOptions,
    pub(super) report: RewriteReport,
    pub(super) requirements: RewriteExecutionRequirements,
    current: TableHeaderSettingsSnapshot,
}

impl<'source> PreparedTableHeaderSettingsRewrite<'source> {
    /// Return source/preparation accounting without allocating output.
    #[must_use]
    pub const fn prepare_report(&self) -> RewriteReport {
        self.report
    }

    /// Return all ceilings that execution will consume.
    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Execute the already-validated rewrite after replaying all ceilings.
    ///
    /// No candidate allocation occurs before `limits` has accepted every
    /// requirement.  The source slice is never modified.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_execution_limits(self.requirements, limits)?;
        let mut output = reserve_output(self.requirements.output_bytes)?;
        if self.report.changed {
            let mut emit_budget = Budget::new(DecodeOptions {
                bytes: self.source.len().max(1),
                fields: usize::MAX,
                work: usize::MAX,
                recursion: self.options.recursion,
                output_bytes: self.requirements.output_bytes,
                allocations: usize::MAX,
                retained_bytes: usize::MAX,
                scratch_bytes: usize::MAX,
            });
            emit_rewrite_output(
                self.source,
                self.write,
                self.options,
                &mut emit_budget,
                &mut output,
            )?;
        } else {
            append_preserved_bytes(&mut output, self.source)?;
        }
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError(Kind::Projection));
        }

        // A changed candidate is independently re-read through both the
        // strict scanner and the borrowed Buffa view.  A no-op has already
        // been fully validated during preparation and is copied byte-for-
        // byte, so no second scan is needed.
        if self.report.changed {
            let readback_options = DecodeOptions {
                bytes: self.options.bytes.max(output.len()),
                fields: usize::MAX,
                work: usize::MAX,
                recursion: self.options.recursion,
                output_bytes: self.options.output_bytes.max(output.len()),
                allocations: usize::MAX,
                retained_bytes: usize::MAX,
                scratch_bytes: usize::MAX,
            };
            validate(&output, readback_options)?;
            let mut readback_budget = Budget::new(readback_options);
            let readback = decode_snapshot_with_budget_mode(
                &output,
                readback_options,
                &mut readback_budget,
                false,
            )?;
            if readback.optional_write() != self.write {
                return Err(DecodeError(Kind::Projection));
            }
        } else if self.current.optional_write() != self.write {
            return Err(DecodeError(Kind::Projection));
        }
        Ok(RewriteOutput {
            bytes: output,
            report: self.report,
        })
    }
}

/// Prepare a strict table-header rewrite without allocating candidate output.
pub fn prepare_table_header_settings_rewrite<'source>(
    source: &'source [u8],
    write: TableHeaderSettingsWrite,
    options: DecodeOptions,
) -> Result<PreparedTableHeaderSettingsRewrite<'source>, DecodeError> {
    validate(source, options)?;
    let mut budget = Budget::new(options);
    let current = decode_snapshot_with_budget_mode(source, options, &mut budget, false)?;
    let changed = current.optional_write() != write;
    let output_bytes = if changed {
        let bytes = measure_rewrite_output(source, write, options, &mut budget)?;
        if bytes > options.output_bytes {
            return Err(DecodeError(Kind::Output {
                observed: bytes,
                maximum: options.output_bytes,
            }));
        }
        precharge_candidate_readback(source, write, bytes, options, &mut budget)?;
        bytes
    } else {
        if source.len() > options.output_bytes {
            return Err(DecodeError(Kind::Output {
                observed: source.len(),
                maximum: options.output_bytes,
            }));
        }
        source.len()
    };
    let scratch_bytes = if changed {
        source
            .len()
            .checked_add(output_bytes)
            .ok_or(DecodeError(Kind::Projection))?
    } else {
        // Even a byte-exact no-op performs a strict source traversal.  Count
        // that borrowed scan as logical scratch so its ceiling remains
        // independently enforceable before the copy allocation.
        source.len()
    };
    let requirements = RewriteExecutionRequirements {
        output_bytes,
        fields: budget.fields,
        work_bytes: budget.work,
        max_depth: budget.max_depth,
        allocations: 1,
        retained_bytes: output_bytes,
        scratch_bytes,
    };
    check_prepare_limits(requirements, options)?;
    let report = RewriteReport {
        input_bytes: source.len(),
        output_bytes,
        fields: requirements.fields,
        work_bytes: requirements.work_bytes,
        max_depth: requirements.max_depth,
        allocations: requirements.allocations,
        retained_bytes: requirements.retained_bytes,
        scratch_bytes: requirements.scratch_bytes,
        changed,
    };
    Ok(PreparedTableHeaderSettingsRewrite {
        source,
        write,
        options,
        report,
        requirements,
        current,
    })
}

/// Rewrite the seven optional fields while retaining all required and
/// unknown source spans.  This compatibility API delegates through the
/// prepared contract so one-shot and staged callers share identical checks.
pub fn rewrite_table_header_settings(
    source: &[u8],
    write: TableHeaderSettingsWrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let prepared = prepare_table_header_settings_rewrite(source, write, options)?;
    Ok(prepared
        .execute(prepared.execution_requirements().exact())?
        .into_bytes())
}

/// Rewrite one table-header payload and return exact aggregate accounting.
pub fn rewrite_table_header_settings_with_report(
    source: &[u8],
    write: TableHeaderSettingsWrite,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let prepared = prepare_table_header_settings_rewrite(source, write, options)?;
    let output = prepared.execute(prepared.execution_requirements().exact())?;
    let report = output.report();
    Ok((output.into_bytes(), report))
}

fn check_prepare_limits(
    requirements: RewriteExecutionRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    check_execution_limits(
        requirements,
        RewriteExecutionLimits {
            output_bytes: options.output_bytes,
            fields: options.fields,
            work_bytes: options.work,
            max_depth: options.recursion,
            allocations: options.allocations,
            retained_bytes: options.retained_bytes,
            scratch_bytes: options.scratch_bytes,
        },
    )
}

fn check_execution_limits(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    if requirements.output_bytes > limits.output_bytes {
        return Err(DecodeError(Kind::Output {
            observed: requirements.output_bytes,
            maximum: limits.output_bytes,
        }));
    }
    if requirements.fields > limits.fields {
        return Err(DecodeError(Kind::Field {
            observed: requirements.fields,
            maximum: limits.fields,
        }));
    }
    if requirements.work_bytes > limits.work_bytes {
        return Err(DecodeError(Kind::Work {
            observed: requirements.work_bytes,
            maximum: limits.work_bytes,
        }));
    }
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError::resource(WireResourceLimit::Nesting {
            observed: requirements.max_depth,
            maximum: limits.max_depth,
        }));
    }
    if requirements.allocations > limits.allocations {
        return Err(DecodeError(Kind::Allocations {
            observed: requirements.allocations,
            maximum: limits.allocations,
        }));
    }
    if requirements.retained_bytes > limits.retained_bytes {
        return Err(DecodeError(Kind::Retained {
            observed: requirements.retained_bytes,
            maximum: limits.retained_bytes,
        }));
    }
    if requirements.scratch_bytes > limits.scratch_bytes {
        return Err(DecodeError(Kind::Scratch {
            observed: requirements.scratch_bytes,
            maximum: limits.scratch_bytes,
        }));
    }
    Ok(())
}

/// Compatibility alias for callers that use the `rewrite_*_with_report`
/// spelling without the Numbers-specific module prefix.
pub fn rewrite_table_header_settings_extension(
    source: &[u8],
    write: TableHeaderSettingsWrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    rewrite_table_header_settings(source, write, options)
}

#[derive(Clone, Copy)]
struct FieldSpan {
    number: u32,
    start: usize,
    end: usize,
}

fn visit_field_spans<F>(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    mut visitor: F,
) -> Result<(), DecodeError>
where
    F: FnMut(FieldSpan) -> Result<(), DecodeError>,
{
    budget.charge(source.len())?;
    let mut remaining = source;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let (tag, canonical) = varint(&mut remaining)?;
        let raw =
            u32::try_from(tag).map_err(|_conversion| buffa::DecodeError::InvalidFieldNumber)?;
        let number = raw >> 3;
        let wire = raw & 7;
        if number == 0 {
            return Err(buffa::DecodeError::InvalidFieldNumber.into());
        }
        if !canonical && known_field(number) {
            return Err(DecodeError::noncanonical("protobuf field key"));
        }
        budget.field()?;
        if wire == 0 {
            let (_, value_canonical) = varint(&mut remaining)?;
            if !value_canonical && known_field(number) {
                return Err(DecodeError::noncanonical("protobuf varint value"));
            }
        } else {
            skip(
                &mut remaining,
                number,
                wire,
                options.recursion,
                budget,
                false,
            )?;
        }
        let end = source.len() - remaining.len();
        visitor(FieldSpan { number, start, end })?;
    }
    Ok(())
}

fn selected_field(number: u32) -> bool {
    matches!(
        number,
        HEADER_ROWS_FIELD
            | HEADER_COLUMNS_FIELD
            | FOOTER_ROWS_FIELD
            | HEADER_ROWS_FROZEN_FIELD
            | HEADER_COLUMNS_FROZEN_FIELD
            | REPEATING_HEADER_ROWS_FIELD
            | REPEATING_HEADER_COLUMNS_FIELD
    )
}

pub(super) fn known_field(number: u32) -> bool {
    matches!(number, TABLE_ROWS_FIELD | TABLE_COLUMNS_FIELD) || selected_field(number)
}

fn requested_value(write: TableHeaderSettingsWrite, number: u32) -> Option<u64> {
    match number {
        HEADER_ROWS_FIELD => write.header_rows.map(u64::from),
        HEADER_COLUMNS_FIELD => write.header_columns.map(u64::from),
        FOOTER_ROWS_FIELD => write.footer_rows.map(u64::from),
        HEADER_ROWS_FROZEN_FIELD => write.header_rows_frozen.map(u64::from),
        HEADER_COLUMNS_FROZEN_FIELD => write.header_columns_frozen.map(u64::from),
        REPEATING_HEADER_ROWS_FIELD => write.repeating_header_rows_enabled.map(u64::from),
        REPEATING_HEADER_COLUMNS_FIELD => write.repeating_header_columns_enabled.map(u64::from),
        _ => None,
    }
}

fn varint_len(mut value: u64) -> usize {
    let mut length = 1;
    while value >= 128 {
        value >>= 7;
        length += 1;
    }
    length
}

fn encoded_varint_field_len(number: u32, value: u64) -> usize {
    varint_len(u64::from(number) << 3) + varint_len(value)
}

fn measure_rewrite_output(
    source: &[u8],
    write: TableHeaderSettingsWrite,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    let mut output_bytes = 0usize;
    let mut seen = [false; 7];
    visit_field_spans(source, options, budget, |span| {
        if selected_field(span.number) {
            let index = optional_index(span.number).ok_or(DecodeError(Kind::Projection))?;
            seen[index] = true;
            if let Some(value) = requested_value(write, span.number) {
                output_bytes = output_bytes
                    .checked_add(encoded_varint_field_len(span.number, value))
                    .ok_or(DecodeError(Kind::Projection))?;
            }
        } else {
            output_bytes = output_bytes
                .checked_add(span.end - span.start)
                .ok_or(DecodeError(Kind::Projection))?;
        }
        Ok(())
    })?;
    for (index, number) in optional_fields().iter().copied().enumerate() {
        if !seen[index]
            && let Some(value) = requested_value(write, number)
        {
            output_bytes = output_bytes
                .checked_add(encoded_varint_field_len(number, value))
                .ok_or(DecodeError(Kind::Projection))?;
        }
    }
    Ok(output_bytes)
}

fn precharge_candidate_readback(
    source: &[u8],
    write: TableHeaderSettingsWrite,
    output_bytes: usize,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let scan_options = DecodeOptions {
        fields: usize::MAX,
        work: usize::MAX,
        ..options
    };
    let mut scan_budget = Budget::new(scan_options);
    let mut selected_present = [false; 7];
    visit_field_spans(source, scan_options, &mut scan_budget, |span| {
        if let Some(index) = optional_index(span.number) {
            selected_present[index] = true;
        }
        Ok(())
    })?;
    let selected_source_fields = selected_present.iter().filter(|present| **present).count();
    let selected_candidate_fields = optional_fields()
        .iter()
        .filter(|field| requested_value(write, **field).is_some())
        .count();
    let candidate_fields = scan_budget
        .fields
        .checked_sub(selected_source_fields)
        .and_then(|fields| fields.checked_add(selected_candidate_fields))
        .ok_or(DecodeError(Kind::Projection))?;
    budget.charge(source.len())?;
    budget.fields(scan_budget.fields)?;
    budget.fields(candidate_fields)?;
    budget.charge(output_bytes)?;
    // Emission replays the source spans after the sole output reservation.
    // Charge that traversal now so a field/work ceiling can never fail after
    // the candidate Vec exists.
    budget.charge(source.len())?;
    budget.fields(scan_budget.fields)?;
    budget.max_depth = budget.max_depth.max(scan_budget.max_depth);
    Ok(())
}

fn emit_rewrite_output(
    source: &[u8],
    write: TableHeaderSettingsWrite,
    options: DecodeOptions,
    budget: &mut Budget,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut seen = [false; 7];
    visit_field_spans(source, options, budget, |span| {
        if selected_field(span.number) {
            let index = optional_index(span.number).ok_or(DecodeError(Kind::Projection))?;
            seen[index] = true;
            if let Some(value) = requested_value(write, span.number) {
                append_varint_field(output, span.number, value)?;
            }
        } else {
            append_preserved_bytes(output, &source[span.start..span.end])?;
        }
        Ok(())
    })?;
    for (index, number) in optional_fields().iter().copied().enumerate() {
        if !seen[index]
            && let Some(value) = requested_value(write, number)
        {
            append_varint_field(output, number, value)?;
        }
    }
    Ok(())
}

const fn optional_fields() -> [u32; 7] {
    [
        HEADER_ROWS_FIELD,
        HEADER_COLUMNS_FIELD,
        FOOTER_ROWS_FIELD,
        HEADER_ROWS_FROZEN_FIELD,
        HEADER_COLUMNS_FROZEN_FIELD,
        REPEATING_HEADER_ROWS_FIELD,
        REPEATING_HEADER_COLUMNS_FIELD,
    ]
}

const fn optional_index(number: u32) -> Option<usize> {
    match number {
        HEADER_ROWS_FIELD => Some(0),
        HEADER_COLUMNS_FIELD => Some(1),
        FOOTER_ROWS_FIELD => Some(2),
        HEADER_ROWS_FROZEN_FIELD => Some(3),
        HEADER_COLUMNS_FROZEN_FIELD => Some(4),
        REPEATING_HEADER_ROWS_FIELD => Some(5),
        REPEATING_HEADER_COLUMNS_FIELD => Some(6),
        _ => None,
    }
}

pub(super) fn reserve_output(amount: usize) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(amount)
        .map_err(|_error| DecodeError(Kind::Allocation { amount }))?;
    record_output_allocation();
    Ok(output)
}

fn append_preserved_bytes(output: &mut Vec<u8>, bytes: &[u8]) -> Result<(), DecodeError> {
    let remaining = output
        .capacity()
        .checked_sub(output.len())
        .ok_or(DecodeError(Kind::Projection))?;
    if bytes.len() > remaining {
        return Err(DecodeError(Kind::Projection));
    }
    output.extend_from_slice(bytes);
    Ok(())
}

fn append_varint_field(output: &mut Vec<u8>, number: u32, value: u64) -> Result<(), DecodeError> {
    let required = encoded_varint_field_len(number, value);
    let remaining = output
        .capacity()
        .checked_sub(output.len())
        .ok_or(DecodeError(Kind::Projection))?;
    if required > remaining {
        return Err(DecodeError(Kind::Projection));
    }
    push_varint(u64::from(number) << 3, output);
    push_varint(value, output);
    Ok(())
}

fn push_varint(mut value: u64, output: &mut Vec<u8>) {
    while value >= 128 {
        output.push((value as u8 & 127) | 128);
        value >>= 7;
    }
    output.push(value as u8);
}

#[cfg(test)]
thread_local! {
    static OUTPUT_ALLOCATIONS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[inline]
fn record_output_allocation() {
    #[cfg(test)]
    OUTPUT_ALLOCATIONS.with(|count| count.set(count.get().saturating_add(1)));
}

#[cfg(test)]
pub(super) fn output_allocations() -> usize {
    OUTPUT_ALLOCATIONS.with(std::cell::Cell::get)
}
