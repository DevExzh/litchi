use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, DecodeReport, ErrorKind, FieldSpan,
    ParsedModel, ParsedRule, ParsedSort, SORT_ORDER_FIELD, SORT_RULE_COLUMN_FIELD,
    SORT_RULE_DIRECTION_FIELD, SORT_RULES_FIELD, SORT_TYPE_FIELD, SortOrderSnapshot, SortRule,
    decode_table_sort_order, force_buffa, parse_model, size_of, validate_input, validate_rules,
    varint_len,
};

/// Prepared execution ceilings.  Preparation performs no candidate-output
/// allocation; the output Vec is reserved only after these limits are checked.
/// Allocation and scratch values are conservative operation-local bounds that
/// include candidate emission and semantic readback staging.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    pub output_bytes: usize,
    pub fields: usize,
    pub work_bytes: usize,
    pub max_depth: u32,
    pub rules: usize,
    pub allocations: usize,
    pub retained_bytes: usize,
    pub scratch_bytes: usize,
}

impl RewriteExecutionRequirements {
    #[must_use]
    pub const fn exact(self) -> RewriteExecutionLimits {
        RewriteExecutionLimits {
            output_bytes: self.output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            rules: self.rules,
            allocations: self.allocations,
            retained_bytes: self.retained_bytes,
            scratch_bytes: self.scratch_bytes,
        }
    }

    #[must_use]
    pub const fn exact_limits(self) -> RewriteExecutionLimits {
        self.exact()
    }
}

/// Caller-supplied limits replayed before candidate allocation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    pub output_bytes: usize,
    pub fields: usize,
    pub work_bytes: usize,
    pub max_depth: u32,
    pub rules: usize,
    pub allocations: usize,
    pub retained_bytes: usize,
    pub scratch_bytes: usize,
}

impl RewriteExecutionLimits {
    #[must_use]
    pub const fn exact(requirements: RewriteExecutionRequirements) -> Self {
        requirements.exact()
    }

    #[must_use]
    pub const fn unrestricted() -> Self {
        Self {
            output_bytes: usize::MAX,
            fields: usize::MAX,
            work_bytes: usize::MAX,
            max_depth: u32::MAX,
            rules: usize::MAX,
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
    pub const fn with_rules(mut self, value: usize) -> Self {
        self.rules = value;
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

/// Candidate model bytes and exact execution accounting.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RewriteOutput {
    pub(super) bytes: Vec<u8>,
    pub(super) report: DecodeReport,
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
    pub fn into_bytes(self) -> Vec<u8> {
        self.bytes
    }
    #[must_use]
    pub const fn report(&self) -> DecodeReport {
        self.report
    }
}

/// Prepared source-borrowing field-44 rewrite.
#[derive(Debug, Clone)]
pub struct PreparedTableSortOrderRewrite<'source> {
    pub(super) source: &'source [u8],
    pub(super) desired: Option<SortOrderSnapshot>,
    pub(super) options: DecodeOptions,
    current: ParsedModel,
    pub(super) report: DecodeReport,
    pub(super) requirements: RewriteExecutionRequirements,
}

impl<'source> PreparedTableSortOrderRewrite<'source> {
    #[must_use]
    pub const fn prepare_report(&self) -> DecodeReport {
        self.report
    }
    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Execute after all caller ceilings have passed.  The source remains
    /// untouched when any check or fallible reservation fails.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_limits(self.requirements, limits)?;
        let mut output = Vec::new();
        output
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_| DecodeError {
                kind: ErrorKind::Allocation {
                    requested: self.requirements.output_bytes,
                },
            })?;
        emit_model_rewrite(
            self.source,
            &self.current,
            self.desired.as_ref(),
            &mut output,
        )?;
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::projection());
        }
        // The candidate is a new ingress payload, so its input ceiling must
        // cover the already-preflighted output.  Every semantic/wire ceiling
        // otherwise remains exactly the caller's original option; widening
        // fields/work/rules here would make prepare-time residual checks
        // meaningless.
        let verify_options = self.options.with_max_input_bytes(output.len());
        let verified = decode_table_sort_order(&output, verify_options)?;
        if verified != self.desired {
            return Err(DecodeError::projection());
        }
        Ok(RewriteOutput {
            bytes: output,
            report: DecodeReport {
                input_bytes: self.source.len(),
                output_bytes: self.requirements.output_bytes,
                fields: self.requirements.fields,
                work_bytes: self.requirements.work_bytes,
                max_depth: self.requirements.max_depth,
                rules: self.requirements.rules,
                allocations: self.requirements.allocations,
                retained_bytes: self.requirements.retained_bytes,
                scratch_bytes: self.requirements.scratch_bytes,
            },
        })
    }
}

/// Prepare a strict rewrite of field 44. `None` means clear to an explicit
/// empty marker when one exists; clearing an absent field is an exact no-op.
pub fn prepare_table_sort_order_rewrite<'source>(
    source: &'source [u8],
    desired: Option<SortOrderSnapshot>,
    options: DecodeOptions,
) -> Result<PreparedTableSortOrderRewrite<'source>, DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(options);
    let current = parse_model(source, options, &mut budget)?;
    if let Some(desired_order) = &desired {
        validate_rules(
            desired_order.scope,
            &desired_order.rules,
            options.max_rules,
            options.max_columns,
        )?;
    }
    if let Some(sort) = &current.sort {
        force_buffa(&sort.payload, options, sort.scope)?;
    }
    let output_bytes = measure_model_rewrite(source, &current, desired.as_ref())?;
    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::limit(DecodeLimit::OutputBytes {
            observed: output_bytes,
            maximum: options.max_output_bytes,
        }));
    }
    // Candidate verification may retain nested unknown groups and rule
    // framing. Start with the complete source traversal, then reserve a
    // conservative allowance for a newly inserted outer field and desired
    // rule envelopes rather than undercounting opaque nested fields.
    let desired_field_allowance = desired.as_ref().map_or(0, |order| {
        order.rules.len().saturating_mul(3).saturating_add(1)
    });
    let candidate_fields = budget
        .fields
        .checked_add(desired_field_allowance)
        .ok_or(DecodeError::projection())?;
    let rules = desired.as_ref().map_or(0, |value| value.rules.len());
    let max_rule_count = current
        .sort
        .as_ref()
        .map_or(0, |sort| sort.rules.len())
        .max(rules);
    let max_depth = budget.max_depth.max(if desired.is_some() { 3 } else { 1 });
    if max_depth > options.recursion_limit {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: max_depth,
            maximum: options.recursion_limit,
        }));
    }
    let duplicate_rule_work = Budget::duplicate_rule_work(max_rule_count)?;
    let candidate_work = source
        .len()
        .checked_add(output_bytes)
        .and_then(|value| value.checked_mul(8))
        .and_then(|value| value.checked_add(duplicate_rule_work))
        .ok_or(DecodeError::projection())?;
    let fields = budget
        .fields
        .checked_add(candidate_fields)
        .ok_or(DecodeError::projection())?;
    let work_bytes = budget
        .work
        .checked_add(candidate_work)
        .ok_or(DecodeError::projection())?;
    if fields > options.max_fields {
        return Err(DecodeError::limit(DecodeLimit::Fields {
            observed: fields,
            maximum: options.max_fields,
        }));
    }
    if work_bytes > options.max_work_bytes {
        return Err(DecodeError::limit(DecodeLimit::WorkBytes {
            observed: work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    let parsed_rule_bytes = max_rule_count
        .checked_mul(
            size_of::<ParsedRule>()
                .saturating_add(size_of::<FieldSpan>().saturating_mul(4))
                .saturating_add(size_of::<SortRule>()),
        )
        .ok_or(DecodeError::projection())?;
    let live_bytes = source
        .len()
        .checked_add(output_bytes)
        .and_then(|value| value.checked_mul(4))
        .ok_or(DecodeError::projection())?;
    let scratch = budget
        .scratch_bytes
        .checked_add(live_bytes)
        .and_then(|value| value.checked_add(parsed_rule_bytes))
        .ok_or(DecodeError::projection())?;
    let allocations = budget
        .allocations
        .checked_add(16)
        .and_then(|value| value.checked_add(max_rule_count.saturating_mul(8)))
        .ok_or(DecodeError::projection())?;
    if allocations > options.max_allocations {
        return Err(DecodeError::limit(DecodeLimit::Allocations {
            observed: allocations,
            maximum: options.max_allocations,
        }));
    }
    let report = DecodeReport {
        input_bytes: source.len(),
        output_bytes,
        fields,
        work_bytes,
        max_depth,
        rules,
        allocations,
        retained_bytes: output_bytes,
        scratch_bytes: scratch,
    };
    let requirements = RewriteExecutionRequirements {
        output_bytes,
        fields,
        work_bytes,
        max_depth,
        rules,
        allocations,
        retained_bytes: output_bytes,
        scratch_bytes: scratch,
    };
    Ok(PreparedTableSortOrderRewrite {
        source,
        desired,
        options,
        current,
        report,
        requirements,
    })
}

/// One-shot source-preserving field-44 rewrite.
pub fn rewrite_table_sort_order(
    source: &[u8],
    desired: Option<SortOrderSnapshot>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_table_sort_order_rewrite(source, desired, options)?;
    let limits = prepared.execution_requirements().exact();
    prepared.execute(limits)
}

/// Canonical model-field naming retained for package/boundary ratchets.
pub fn prepare_table_model_sort_order_rewrite<'source>(
    source: &'source [u8],
    desired: Option<SortOrderSnapshot>,
    options: DecodeOptions,
) -> Result<PreparedTableSortOrderRewrite<'source>, DecodeError> {
    prepare_table_sort_order_rewrite(source, desired, options)
}

/// Compatibility alias used by the package owner and boundary checker.
pub type PreparedTableModelSortOrderRewrite<'source> = PreparedTableSortOrderRewrite<'source>;

/// Canonical model-field naming retained for package/boundary ratchets.
pub fn rewrite_table_model_sort_order(
    source: &[u8],
    desired: Option<SortOrderSnapshot>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    rewrite_table_sort_order(source, desired, options)
}

/// Build a canonical nested `TableSortOrderArchive` payload.
pub fn canonical_table_sort_order(order: &SortOrderSnapshot) -> Result<Vec<u8>, DecodeError> {
    emit_canonical_payload(order)
}

pub(super) fn encode_varint(mut value: u64, output: &mut Vec<u8>) {
    while value >= 128 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

fn encoded_varint_len(value: u64) -> usize {
    varint_len(value)
}

fn encoded_field_len(number: u32, payload_len: usize) -> Result<usize, DecodeError> {
    let key = encoded_varint_len(u64::from(number) << 3);
    key.checked_add(encoded_varint_len(payload_len as u64))
        .and_then(|value| value.checked_add(payload_len))
        .ok_or(DecodeError::projection())
}

fn measure_model_rewrite(
    source: &[u8],
    current: &ParsedModel,
    desired: Option<&SortOrderSnapshot>,
) -> Result<usize, DecodeError> {
    let Some(sort) = &current.sort else {
        return if desired.is_some() {
            let payload = canonical_payload_len(desired.ok_or(DecodeError::projection())?)?;
            source
                .len()
                .checked_add(encoded_field_len(SORT_ORDER_FIELD, payload)?)
                .ok_or(DecodeError::projection())
        } else {
            Ok(source.len())
        };
    };
    let payload = measure_payload_rewrite(sort, desired)?;
    source
        .len()
        .checked_sub(sort.outer.end - sort.outer.start)
        .and_then(|base| base.checked_add(encoded_field_len(SORT_ORDER_FIELD, payload).ok()?))
        .ok_or(DecodeError::projection())
}

fn canonical_payload_len(order: &SortOrderSnapshot) -> Result<usize, DecodeError> {
    let mut length = encoded_varint_len(u64::from(SORT_TYPE_FIELD) << 3)
        .checked_add(encoded_varint_len(order.scope.native_value() as u64))
        .ok_or(DecodeError::projection())?;
    for rule in &order.rules {
        let rule_len = encoded_varint_len(8)
            .checked_add(encoded_varint_len(u64::from(rule.column)))
            .and_then(|value| value.checked_add(encoded_varint_len(16)))
            .and_then(|value| {
                value.checked_add(encoded_varint_len(rule.direction.native_value() as u64))
            })
            .ok_or(DecodeError::projection())?;
        length = length
            .checked_add(encoded_field_len(SORT_RULES_FIELD, rule_len)?)
            .ok_or(DecodeError::projection())?;
    }
    Ok(length)
}

fn measure_payload_rewrite(
    sort: &ParsedSort,
    desired: Option<&SortOrderSnapshot>,
) -> Result<usize, DecodeError> {
    let mut length = 0usize;
    let mut saw_rules = false;
    for field in &sort.fields {
        match field.number {
            SORT_TYPE_FIELD => {
                length = length
                    .checked_add(
                        encoded_varint_len(8)
                            + encoded_varint_len(sort.scope.native_value() as u64),
                    )
                    .ok_or(DecodeError::projection())?;
            },
            SORT_RULES_FIELD => {
                if !saw_rules {
                    saw_rules = true;
                    if let Some(order) = desired {
                        for rule in &order.rules {
                            let raw_len = matching_rule_len(sort, *rule)?;
                            length = length
                                .checked_add(encoded_field_len(SORT_RULES_FIELD, raw_len)?)
                                .ok_or(DecodeError::projection())?;
                        }
                    }
                }
            },
            _ => {
                length = length
                    .checked_add(field.end - field.start)
                    .ok_or(DecodeError::projection())?
            },
        }
    }
    if !saw_rules {
        if let Some(order) = desired {
            for rule in &order.rules {
                let raw_len = matching_rule_len(sort, *rule)?;
                length = length
                    .checked_add(encoded_field_len(SORT_RULES_FIELD, raw_len)?)
                    .ok_or(DecodeError::projection())?;
            }
        }
    }
    Ok(length)
}

fn matching_rule_len(sort: &ParsedSort, rule: SortRule) -> Result<usize, DecodeError> {
    if let Some(previous) = sort
        .rules
        .iter()
        .find(|previous| previous.column == rule.column)
    {
        let mut length = 0usize;
        for field in &previous.fields {
            if field.number == SORT_RULE_COLUMN_FIELD {
                length = length
                    .checked_add(encoded_varint_len(8) + encoded_varint_len(u64::from(rule.column)))
                    .ok_or(DecodeError::projection())?;
            } else if field.number == SORT_RULE_DIRECTION_FIELD {
                length = length
                    .checked_add(
                        encoded_varint_len(16)
                            + encoded_varint_len(rule.direction.native_value() as u64),
                    )
                    .ok_or(DecodeError::projection())?;
            } else {
                length = length
                    .checked_add(field.end - field.start)
                    .ok_or(DecodeError::projection())?;
            }
        }
        Ok(length)
    } else {
        let length = encoded_varint_len(8)
            .checked_add(encoded_varint_len(u64::from(rule.column)))
            .and_then(|value| value.checked_add(encoded_varint_len(16)))
            .and_then(|value| {
                value.checked_add(encoded_varint_len(rule.direction.native_value() as u64))
            })
            .ok_or(DecodeError::projection())?;
        Ok(length)
    }
}

fn emit_model_rewrite(
    source: &[u8],
    current: &ParsedModel,
    desired: Option<&SortOrderSnapshot>,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut replaced = false;
    for field in &current.fields {
        if field.number != SORT_ORDER_FIELD {
            output.extend_from_slice(&source[field.start..field.end]);
            continue;
        }
        if replaced {
            return Err(DecodeError::invalid("duplicate sort_order field"));
        }
        replaced = true;
        let rewritten = emit_payload_rewrite(
            current.sort.as_ref().ok_or(DecodeError::projection())?,
            desired,
        )?;
        output.push(0xe2);
        output.push(0x02);
        encode_varint(rewritten.len() as u64, output);
        output.extend_from_slice(&rewritten);
    }
    if !replaced && let Some(order) = desired {
        let payload = emit_canonical_payload(order)?;
        output.push(0xe2);
        output.push(0x02);
        encode_varint(payload.len() as u64, output);
        output.extend_from_slice(&payload);
    }
    Ok(())
}

fn emit_payload_rewrite(
    sort: &ParsedSort,
    desired: Option<&SortOrderSnapshot>,
) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    let capacity = measure_payload_rewrite(sort, desired)?;
    output
        .try_reserve_exact(capacity)
        .map_err(|_| DecodeError::allocation(capacity))?;
    let output_scope = desired.map_or(sort.scope, |order| order.scope);
    let mut replaced_rules = false;
    for field in &sort.fields {
        match field.number {
            SORT_TYPE_FIELD => {
                output.push(8);
                encode_varint(output_scope.native_value() as u64, &mut output);
            },
            SORT_RULES_FIELD => {
                if replaced_rules {
                    continue;
                }
                replaced_rules = true;
                if let Some(order) = desired {
                    for rule in &order.rules {
                        let raw = sort
                            .rules
                            .iter()
                            .find(|previous| previous.column == rule.column);
                        let rule_bytes = raw.map_or_else(
                            || emit_canonical_rule(*rule),
                            |previous| emit_rule_rewrite(previous, *rule),
                        )?;
                        output.push(0x12);
                        encode_varint(rule_bytes.len() as u64, &mut output);
                        output.extend_from_slice(&rule_bytes);
                    }
                }
            },
            _ => output.extend_from_slice(&sort.payload[field.start..field.end]),
        }
    }
    if !replaced_rules && let Some(order) = desired {
        for rule in &order.rules {
            let raw = sort
                .rules
                .iter()
                .find(|previous| previous.column == rule.column);
            let rule_bytes = raw.map_or_else(
                || emit_canonical_rule(*rule),
                |previous| emit_rule_rewrite(previous, *rule),
            )?;
            output.push(0x12);
            encode_varint(rule_bytes.len() as u64, &mut output);
            output.extend_from_slice(&rule_bytes);
        }
    }
    Ok(output)
}

fn emit_canonical_payload(order: &SortOrderSnapshot) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    let capacity = canonical_payload_len(order)?;
    output
        .try_reserve_exact(capacity)
        .map_err(|_| DecodeError::allocation(capacity))?;
    output.push(8);
    encode_varint(order.scope.native_value() as u64, &mut output);
    for rule in &order.rules {
        let bytes = emit_canonical_rule(*rule)?;
        output.push(0x12);
        encode_varint(bytes.len() as u64, &mut output);
        output.extend_from_slice(&bytes);
    }
    Ok(output)
}

fn emit_canonical_rule(rule: SortRule) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    let capacity = encoded_varint_len(8)
        .checked_add(encoded_varint_len(u64::from(rule.column)))
        .and_then(|value| value.checked_add(encoded_varint_len(16)))
        .and_then(|value| {
            value.checked_add(encoded_varint_len(rule.direction.native_value() as u64))
        })
        .ok_or(DecodeError::projection())?;
    output
        .try_reserve_exact(capacity)
        .map_err(|_| DecodeError::allocation(capacity))?;
    output.push(8);
    encode_varint(u64::from(rule.column), &mut output);
    output.push(16);
    encode_varint(rule.direction.native_value() as u64, &mut output);
    Ok(output)
}

fn emit_rule_rewrite(previous: &ParsedRule, rule: SortRule) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    let capacity = rewritten_rule_len(previous, rule)?;
    output
        .try_reserve_exact(capacity)
        .map_err(|_| DecodeError::allocation(capacity))?;
    for field in &previous.fields {
        match field.number {
            SORT_RULE_COLUMN_FIELD => {
                output.push(8);
                encode_varint(u64::from(rule.column), &mut output);
            },
            SORT_RULE_DIRECTION_FIELD => {
                output.push(16);
                encode_varint(rule.direction.native_value() as u64, &mut output);
            },
            _ => output.extend_from_slice(&previous.payload[field.start..field.end]),
        }
    }
    Ok(output)
}

fn rewritten_rule_len(previous: &ParsedRule, rule: SortRule) -> Result<usize, DecodeError> {
    let mut length = 0usize;
    for field in &previous.fields {
        let field_length = match field.number {
            SORT_RULE_COLUMN_FIELD => encoded_varint_len(8)
                .checked_add(encoded_varint_len(u64::from(rule.column)))
                .ok_or(DecodeError::projection())?,
            SORT_RULE_DIRECTION_FIELD => encoded_varint_len(16)
                .checked_add(encoded_varint_len(rule.direction.native_value() as u64))
                .ok_or(DecodeError::projection())?,
            _ => field
                .end
                .checked_sub(field.start)
                .ok_or(DecodeError::projection())?,
        };
        length = length
            .checked_add(field_length)
            .ok_or(DecodeError::projection())?;
    }
    Ok(length)
}

fn check_limits(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    if requirements.output_bytes > limits.output_bytes {
        return Err(DecodeError::limit(DecodeLimit::OutputBytes {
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
        return Err(DecodeError::limit(DecodeLimit::WorkBytes {
            observed: requirements.work_bytes,
            maximum: limits.work_bytes,
        }));
    }
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: limits.max_depth,
        }));
    }
    if requirements.rules > limits.rules {
        return Err(DecodeError::limit(DecodeLimit::Rules {
            observed: requirements.rules,
            maximum: limits.rules,
        }));
    }
    if requirements.allocations > limits.allocations {
        return Err(DecodeError::limit(DecodeLimit::Allocations {
            observed: requirements.allocations,
            maximum: limits.allocations,
        }));
    }
    if requirements.retained_bytes > limits.retained_bytes {
        return Err(DecodeError::limit(DecodeLimit::RetainedBytes {
            observed: requirements.retained_bytes,
            maximum: limits.retained_bytes,
        }));
    }
    if requirements.scratch_bytes > limits.scratch_bytes {
        return Err(DecodeError::limit(DecodeLimit::ScratchBytes {
            observed: requirements.scratch_bytes,
            maximum: limits.scratch_bytes,
        }));
    }
    Ok(())
}
