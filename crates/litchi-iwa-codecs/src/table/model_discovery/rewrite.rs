use super::{
    BUFFA_PARITY_PASSES, DecodeError, DecodeLimit, DecodeOptions, TABLE_NAME_FIELD,
    TableModelDiscoverySnapshot, decode_parsed_model_with_report, decode_table_model_with_report,
};

/// Borrowed table-name rewrite request.  The requested name remains owned by
/// the caller until the prepared operation is executed.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableModelNameWrite<'name> {
    pub(super) name: &'name str,
    expected_fingerprint: Option<u64>,
}

impl<'name> TableModelNameWrite<'name> {
    /// Build a name rewrite request without changing the source fingerprint
    /// policy.
    #[must_use]
    pub const fn new(name: &'name str) -> Self {
        Self {
            name,
            expected_fingerprint: None,
        }
    }

    /// Require the complete source payload to have this fingerprint before a
    /// rewrite is prepared.
    #[must_use]
    pub const fn with_fingerprint(mut self, expected_fingerprint: u64) -> Self {
        self.expected_fingerprint = Some(expected_fingerprint);
        self
    }

    /// Return the requested table name.
    #[must_use]
    pub const fn name(self) -> &'name str {
        self.name
    }

    /// Return the optional source-fingerprint guard.
    #[must_use]
    pub const fn expected_fingerprint(self) -> Option<u64> {
        self.expected_fingerprint
    }
}

impl<'name> From<&'name str> for TableModelNameWrite<'name> {
    fn from(name: &'name str) -> Self {
        Self::new(name)
    }
}

/// Aggregate accounting for one prepared table-name rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableModelNameRewriteReport {
    pub(super) input_bytes: usize,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) text_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
    pub(super) changed: bool,
    source_fingerprint: u64,
}

impl TableModelNameRewriteReport {
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }

    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }

    #[must_use]
    pub const fn source_fingerprint(self) -> u64 {
        self.source_fingerprint
    }
}

/// Exact ceilings required by one prepared table-name rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableModelNameRewriteRequirements {
    pub(super) input_bytes: usize,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) text_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
}

impl TableModelNameRewriteRequirements {
    /// Build execution limits that accept exactly these requirements.
    #[must_use]
    pub const fn exact(self) -> TableModelNameRewriteLimits {
        TableModelNameRewriteLimits {
            input_bytes: self.input_bytes,
            output_bytes: self.output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            text_bytes: self.text_bytes,
            max_depth: self.max_depth,
            allocations: self.allocations,
            retained_bytes: self.retained_bytes,
            scratch_bytes: self.scratch_bytes,
        }
    }

    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }

    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

/// Caller-provided ceilings replayed before the rewrite output is allocated.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableModelNameRewriteLimits {
    pub(super) input_bytes: usize,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) text_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
}

impl TableModelNameRewriteLimits {
    /// Start with no additional execution restriction.
    #[must_use]
    pub const fn unrestricted() -> Self {
        Self {
            input_bytes: usize::MAX,
            output_bytes: usize::MAX,
            fields: usize::MAX,
            work_bytes: usize::MAX,
            text_bytes: usize::MAX,
            max_depth: u32::MAX,
            allocations: usize::MAX,
            retained_bytes: usize::MAX,
            scratch_bytes: usize::MAX,
        }
    }

    #[must_use]
    pub const fn with_input_bytes(mut self, maximum: usize) -> Self {
        self.input_bytes = maximum;
        self
    }

    #[must_use]
    pub const fn with_output_bytes(mut self, maximum: usize) -> Self {
        self.output_bytes = maximum;
        self
    }

    #[must_use]
    pub const fn with_fields(mut self, maximum: usize) -> Self {
        self.fields = maximum;
        self
    }

    #[must_use]
    pub const fn with_work_bytes(mut self, maximum: usize) -> Self {
        self.work_bytes = maximum;
        self
    }

    #[must_use]
    pub const fn with_text_bytes(mut self, maximum: usize) -> Self {
        self.text_bytes = maximum;
        self
    }

    #[must_use]
    pub const fn with_max_depth(mut self, maximum: u32) -> Self {
        self.max_depth = maximum;
        self
    }

    #[must_use]
    pub const fn with_allocations(mut self, maximum: usize) -> Self {
        self.allocations = maximum;
        self
    }

    #[must_use]
    pub const fn with_retained_bytes(mut self, maximum: usize) -> Self {
        self.retained_bytes = maximum;
        self
    }

    #[must_use]
    pub const fn with_scratch_bytes(mut self, maximum: usize) -> Self {
        self.scratch_bytes = maximum;
        self
    }
}

/// Output bytes and accounting produced by one prepared execution.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TableModelNameRewriteOutput {
    pub(super) bytes: Vec<u8>,
    pub(super) report: TableModelNameRewriteReport,
}

impl TableModelNameRewriteOutput {
    #[must_use]
    pub fn bytes(&self) -> &[u8] {
        &self.bytes
    }

    #[must_use]
    pub fn into_bytes(self) -> Vec<u8> {
        self.bytes
    }

    #[must_use]
    pub const fn report(&self) -> TableModelNameRewriteReport {
        self.report
    }
}

/// Strictly prepared raw-preserving table-name rewrite.
#[derive(Debug, Clone, Copy)]
pub struct PreparedTableModelNameRewrite<'source, 'name> {
    pub(super) source: &'source [u8],
    pub(super) name: TableModelNameWrite<'name>,
    pub(super) name_field_start: usize,
    pub(super) name_field_end: usize,
    pub(super) options: DecodeOptions,
    pub(super) report: TableModelNameRewriteReport,
    pub(super) requirements: TableModelNameRewriteRequirements,
    current: TableModelDiscoverySnapshot<'source>,
}

impl<'source, 'name> PreparedTableModelNameRewrite<'source, 'name> {
    /// Return preparation and execution accounting.
    #[must_use]
    pub const fn prepare_report(&self) -> TableModelNameRewriteReport {
        self.report
    }

    /// Return exact ceilings consumed by execution.
    #[must_use]
    pub const fn execution_requirements(&self) -> TableModelNameRewriteRequirements {
        self.requirements
    }

    /// Return the source fingerprint captured during preparation.
    #[must_use]
    pub const fn source_fingerprint(&self) -> u64 {
        self.report.source_fingerprint
    }

    /// Execute the prepared rewrite after checking every advertised ceiling.
    pub fn execute(
        self,
        limits: TableModelNameRewriteLimits,
    ) -> Result<TableModelNameRewriteOutput, DecodeError> {
        check_name_rewrite_limits(self.requirements, limits)?;
        if table_model_source_fingerprint(self.source) != self.report.source_fingerprint {
            return Err(DecodeError::fingerprint_mismatch());
        }

        let mut output = Vec::new();
        output
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_error| DecodeError::wire("table-model name rewrite allocation failed"))?;
        if self.report.changed {
            output.extend_from_slice(&self.source[..self.name_field_start]);
            push_varint((u64::from(TABLE_NAME_FIELD) << 3) | 2, &mut output);
            push_varint(
                u64::try_from(self.name.name.len()).map_err(|_error| DecodeError::projection())?,
                &mut output,
            );
            output.extend_from_slice(self.name.name.as_bytes());
            output.extend_from_slice(&self.source[self.name_field_end..]);
        } else {
            output.extend_from_slice(self.source);
        }
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::projection());
        }

        let readback_options = self
            .options
            .with_max_input_bytes(output.len())
            .with_max_fields(self.requirements.fields)
            .with_max_work_bytes(self.requirements.work_bytes)
            .with_max_text_bytes(self.requirements.text_bytes)
            .with_max_output_bytes(output.len())
            .with_max_allocations(self.requirements.allocations)
            .with_max_retained_bytes(self.requirements.retained_bytes)
            .with_max_scratch_bytes(self.requirements.scratch_bytes);
        let (readback, _report) = decode_table_model_with_report(&output, readback_options)?;
        if readback.table_id() != self.current.table_id()
            || readback.rows() != self.current.rows()
            || readback.columns() != self.current.columns()
            || readback.table_name() != self.name.name
        {
            return Err(DecodeError::projection());
        }

        Ok(TableModelNameRewriteOutput {
            bytes: output,
            report: self.report,
        })
    }
}

/// Prepare a strict raw-preserving rewrite of required field 8
/// (`TST.TableModelArchive.table_name`).
pub fn prepare_table_model_name_rewrite<'source, 'name>(
    source: &'source [u8],
    write: impl Into<TableModelNameWrite<'name>>,
    options: DecodeOptions,
) -> Result<PreparedTableModelNameRewrite<'source, 'name>, DecodeError> {
    let write = write.into();
    let (parsed, source_report) = decode_parsed_model_with_report(source, options)?;
    if write
        .expected_fingerprint()
        .is_some_and(|expected| expected != table_model_source_fingerprint(source))
    {
        return Err(DecodeError::fingerprint_mismatch());
    }

    let changed = parsed.table_name != write.name();
    let old_field_len = parsed
        .name_field_end
        .checked_sub(parsed.name_field_start)
        .ok_or_else(DecodeError::projection)?;
    let new_field_len = encoded_length_delimited_field_len(TABLE_NAME_FIELD, write.name().len())?;
    let output_bytes = source
        .len()
        .checked_sub(old_field_len)
        .and_then(|length| length.checked_add(new_field_len))
        .ok_or_else(DecodeError::projection)?;
    let candidate_text_bytes = source_report
        .text_bytes
        .checked_sub(parsed.table_name.len())
        .and_then(|text| text.checked_add(write.name().len()))
        .ok_or_else(DecodeError::projection)?;
    if candidate_text_bytes > options.max_text_bytes {
        return Err(DecodeError::limit(DecodeLimit::Text {
            observed: candidate_text_bytes,
            maximum: options.max_text_bytes,
        }));
    }

    let candidate_work = output_bytes
        .checked_mul(BUFFA_PARITY_PASSES + 1)
        .ok_or_else(DecodeError::projection)?;
    let rewrite_work = output_bytes;
    let fields = source_report
        .fields
        .checked_mul(2)
        .ok_or_else(DecodeError::projection)?;
    let work_bytes = source_report
        .work_bytes
        .checked_add(candidate_work)
        .and_then(|work| work.checked_add(rewrite_work))
        .ok_or_else(DecodeError::projection)?;
    let text_bytes = source_report
        .text_bytes
        .checked_add(candidate_text_bytes)
        .ok_or_else(DecodeError::projection)?;
    let scratch_bytes = source
        .len()
        .checked_add(output_bytes)
        .ok_or_else(DecodeError::projection)?;
    let requirements = TableModelNameRewriteRequirements {
        input_bytes: source.len(),
        output_bytes,
        fields,
        work_bytes,
        text_bytes,
        max_depth: source_report.max_depth,
        allocations: 1,
        retained_bytes: output_bytes,
        scratch_bytes,
    };
    check_name_rewrite_limits(
        requirements,
        TableModelNameRewriteLimits {
            input_bytes: options.max_input_bytes,
            output_bytes: options.max_output_bytes,
            fields: options.max_fields,
            work_bytes: options.max_work_bytes,
            text_bytes: options.max_text_bytes,
            max_depth: options.recursion_limit,
            allocations: options.max_allocations,
            retained_bytes: options.max_retained_bytes,
            scratch_bytes: options.max_scratch_bytes,
        },
    )?;
    let report = TableModelNameRewriteReport {
        input_bytes: source.len(),
        output_bytes,
        fields,
        work_bytes,
        text_bytes,
        max_depth: source_report.max_depth,
        allocations: 1,
        retained_bytes: output_bytes,
        scratch_bytes,
        changed,
        source_fingerprint: table_model_source_fingerprint(source),
    };
    Ok(PreparedTableModelNameRewrite {
        source,
        name: write,
        name_field_start: parsed.name_field_start,
        name_field_end: parsed.name_field_end,
        options,
        report,
        requirements,
        current: TableModelDiscoverySnapshot {
            table_id: parsed.table_id,
            table_name: parsed.table_name,
            rows: parsed.rows,
            columns: parsed.columns,
        },
    })
}

/// Prepare and execute a strict table-name rewrite in one call.
pub fn rewrite_table_model_name(
    source: &[u8],
    name: &str,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let prepared =
        prepare_table_model_name_rewrite(source, TableModelNameWrite::new(name), options)?;
    Ok(prepared
        .execute(prepared.execution_requirements().exact())?
        .into_bytes())
}

/// Prepare and execute a strict table-name rewrite with accounting.
pub fn rewrite_table_model_name_with_report(
    source: &[u8],
    name: &str,
    options: DecodeOptions,
) -> Result<(Vec<u8>, TableModelNameRewriteReport), DecodeError> {
    let prepared =
        prepare_table_model_name_rewrite(source, TableModelNameWrite::new(name), options)?;
    let output = prepared.execute(prepared.execution_requirements().exact())?;
    let report = output.report();
    Ok((output.into_bytes(), report))
}

/// Stable allocation-free fingerprint for a complete table-model payload.
#[must_use]
pub fn table_model_source_fingerprint(source: &[u8]) -> u64 {
    let mut fingerprint = 14_695_981_039_346_656_037u64;
    for byte in source {
        fingerprint ^= u64::from(*byte);
        fingerprint = fingerprint.wrapping_mul(1_099_511_628_211u64);
    }
    fingerprint
}

fn encoded_length_delimited_field_len(
    field_number: u32,
    payload_len: usize,
) -> Result<usize, DecodeError> {
    let key = (u64::from(field_number) << 3) | 2;
    varint_len(key)
        .checked_add(varint_len(
            u64::try_from(payload_len).map_err(|_error| DecodeError::projection())?,
        ))
        .and_then(|length| length.checked_add(payload_len))
        .ok_or_else(DecodeError::projection)
}

fn varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 128 {
        value >>= 7;
        length += 1;
    }
    length
}

fn push_varint(mut value: u64, output: &mut Vec<u8>) {
    while value >= 128 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

fn check_name_rewrite_limits(
    requirements: TableModelNameRewriteRequirements,
    limits: TableModelNameRewriteLimits,
) -> Result<(), DecodeError> {
    if requirements.input_bytes > limits.input_bytes {
        return Err(DecodeError::limit(DecodeLimit::Bytes {
            observed: requirements.input_bytes,
            maximum: limits.input_bytes,
        }));
    }
    if requirements.output_bytes > limits.output_bytes {
        return Err(DecodeError::limit(DecodeLimit::Output {
            observed: requirements.output_bytes,
            maximum: limits.output_bytes,
        }));
    }
    if requirements.fields > limits.fields {
        return Err(DecodeError::limit(DecodeLimit::Fields {
            observed: requirements.fields,
            maximum: limits.fields,
        }));
    }
    if requirements.work_bytes > limits.work_bytes {
        return Err(DecodeError::limit(DecodeLimit::Work {
            observed: requirements.work_bytes,
            maximum: limits.work_bytes,
        }));
    }
    if requirements.text_bytes > limits.text_bytes {
        return Err(DecodeError::limit(DecodeLimit::Text {
            observed: requirements.text_bytes,
            maximum: limits.text_bytes,
        }));
    }
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: limits.max_depth,
        }));
    }
    if requirements.allocations > limits.allocations {
        return Err(DecodeError::limit(DecodeLimit::Allocations {
            observed: requirements.allocations,
            maximum: limits.allocations,
        }));
    }
    if requirements.retained_bytes > limits.retained_bytes {
        return Err(DecodeError::limit(DecodeLimit::Retained {
            observed: requirements.retained_bytes,
            maximum: limits.retained_bytes,
        }));
    }
    if requirements.scratch_bytes > limits.scratch_bytes {
        return Err(DecodeError::limit(DecodeLimit::Scratch {
            observed: requirements.scratch_bytes,
            maximum: limits.scratch_bytes,
        }));
    }
    Ok(())
}
