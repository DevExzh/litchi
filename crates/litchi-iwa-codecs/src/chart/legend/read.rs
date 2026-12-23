use super::{
    CHART_LEGEND_VISIBLE_FIELD, ChartLegendVisibilitySnapshot, DecodeError, DecodeLimit,
    DecodeOptions, DecodeReport, MAX_AUTOMATIC_LIMIT, MAX_RECURSION_LIMIT, ROOT_DEPTH,
    check_decode_report_limits, field_size_overflow, next_strict_field, require_canonical_bool,
    work_size_overflow,
};
use litchi_iwa_protos::buffa_keynote_chart_legend_generated::LitchiIwaProjection as projection;

/// Decode a generated chart non-style extension.
pub fn decode_chart_legend_visibility<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<ChartLegendVisibilitySnapshot<'source>, DecodeError> {
    Ok(decode_chart_legend_visibility_with_report(source, options)?.0)
}

/// Decode a generated extension and return exact resource accounting.
pub fn decode_chart_legend_visibility_with_report<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<(ChartLegendVisibilitySnapshot<'source>, DecodeReport), DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let snapshot = decode_with_budget(source, options, &mut budget)?;
    let report = budget.report();
    check_decode_report_limits(report, options)?;
    Ok((snapshot, report))
}

/// Compatibility spelling for callers referring to the generated extension.
pub fn decode_chart_legend_visibility_extension<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<ChartLegendVisibilitySnapshot<'source>, DecodeError> {
    decode_chart_legend_visibility(source, options)
}

/// Compatibility spelling for callers using the shorter chart-legend name.
pub fn decode_chart_legend<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<ChartLegendVisibilitySnapshot<'source>, DecodeError> {
    decode_chart_legend_visibility(source, options)
}

pub(super) fn decode_with_budget<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ChartLegendVisibilitySnapshot<'source>, DecodeError> {
    budget.message(source.len(), ROOT_DEPTH)?;
    let strict = preflight_chart_legend(source, budget)?;
    // The generated lazy view is an independent semantic check. Unknown
    // fields are skipped by Buffa and remain exclusively source-owned.
    budget.buffa(source.len())?;
    let view: projection::ChartLegendArchiveLazyView<'source> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    if view.tschchartinfodefaultshowlegend != strict.visible {
        return Err(DecodeError::projection());
    }
    Ok(strict)
}

pub(super) fn validate_decode_input(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let hard_maximum = usize::try_from(buffa::MAX_MESSAGE_BYTES)
        .unwrap_or(MAX_AUTOMATIC_LIMIT)
        .min(MAX_AUTOMATIC_LIMIT);
    if options.max_message_bytes > hard_maximum {
        return Err(DecodeError::resource(DecodeLimit::Bytes {
            observed: options.max_message_bytes,
            maximum: hard_maximum,
        }));
    }
    if source.len() > options.max_message_bytes {
        return Err(DecodeError::resource(DecodeLimit::Bytes {
            observed: source.len(),
            maximum: options.max_message_bytes,
        }));
    }
    if options.max_fields > MAX_AUTOMATIC_LIMIT {
        return Err(DecodeError::resource(DecodeLimit::Fields {
            observed: options.max_fields,
            maximum: MAX_AUTOMATIC_LIMIT,
        }));
    }
    if options.max_work_bytes > MAX_AUTOMATIC_LIMIT {
        return Err(DecodeError::resource(DecodeLimit::Work {
            observed: options.max_work_bytes,
            maximum: MAX_AUTOMATIC_LIMIT,
        }));
    }
    if options.max_output_bytes > MAX_AUTOMATIC_LIMIT {
        return Err(DecodeError::resource(DecodeLimit::Output {
            observed: options.max_output_bytes,
            maximum: MAX_AUTOMATIC_LIMIT,
        }));
    }
    if options.max_allocations > MAX_AUTOMATIC_LIMIT {
        return Err(DecodeError::resource(DecodeLimit::Allocations {
            observed: options.max_allocations,
            maximum: MAX_AUTOMATIC_LIMIT,
        }));
    }
    if options.max_retained_bytes > MAX_AUTOMATIC_LIMIT {
        return Err(DecodeError::resource(DecodeLimit::Retained {
            observed: options.max_retained_bytes,
            maximum: MAX_AUTOMATIC_LIMIT,
        }));
    }
    if options.max_scratch_bytes > MAX_AUTOMATIC_LIMIT {
        return Err(DecodeError::resource(DecodeLimit::Scratch {
            observed: options.max_scratch_bytes,
            maximum: MAX_AUTOMATIC_LIMIT,
        }));
    }
    if source.len() > options.max_retained_bytes {
        return Err(DecodeError::resource(DecodeLimit::Retained {
            observed: source.len(),
            maximum: options.max_retained_bytes,
        }));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION_LIMIT {
        return Err(DecodeError::resource(DecodeLimit::Nesting {
            observed: options.recursion_limit,
            maximum: MAX_RECURSION_LIMIT,
        }));
    }
    Ok(())
}

#[derive(Debug)]
pub(super) struct Budget {
    pub(super) source_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) options: DecodeOptions,
}

impl Budget {
    pub(super) const fn new(source: &[u8], options: DecodeOptions) -> Self {
        Self {
            source_bytes: source.len(),
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            options,
        }
    }

    pub(super) fn field(&mut self) -> Result<(), DecodeError> {
        let observed = self
            .fields
            .checked_add(1)
            .ok_or_else(|| field_size_overflow(self.options.max_fields))?;
        if observed > self.options.max_fields {
            return Err(DecodeError::resource(DecodeLimit::Fields {
                observed,
                maximum: self.options.max_fields,
            }));
        }
        self.fields = observed;
        Ok(())
    }

    pub(super) fn message(&mut self, bytes: usize, depth: u32) -> Result<(), DecodeError> {
        self.observe_depth(depth)?;
        let cost = bytes
            .checked_mul(2)
            .ok_or_else(|| work_size_overflow(self.options.max_work_bytes))?;
        self.charge_work(cost)
    }

    pub(super) fn buffa(&mut self, bytes: usize) -> Result<(), DecodeError> {
        self.charge_work(bytes)
    }

    fn charge_work(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self
            .work_bytes
            .checked_add(amount)
            .ok_or_else(|| work_size_overflow(self.options.max_work_bytes))?;
        if observed > self.options.max_work_bytes {
            return Err(DecodeError::resource(DecodeLimit::Work {
                observed,
                maximum: self.options.max_work_bytes,
            }));
        }
        self.work_bytes = observed;
        Ok(())
    }

    pub(super) fn observe_depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        if depth > self.options.recursion_limit {
            return Err(DecodeError::resource(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.recursion_limit,
            }));
        }
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }

    pub(super) const fn report(&self) -> DecodeReport {
        DecodeReport {
            source_bytes: self.source_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            allocations: 0,
            retained_bytes: self.source_bytes,
            scratch_bytes: 0,
        }
    }
}

#[derive(Clone, Copy, Debug)]
pub(super) struct FieldSpan {
    pub(super) number: u32,
    pub(super) start: usize,
    pub(super) end: usize,
}

#[derive(Clone, Copy, Debug)]
struct StrictSnapshot<'source> {
    visible: Option<bool>,
    raw: &'source [u8],
}

fn preflight_chart_legend<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<ChartLegendVisibilitySnapshot<'source>, DecodeError> {
    let mut visible = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, budget, ROOT_DEPTH)? {
        if field.number == CHART_LEGEND_VISIBLE_FIELD {
            if visible.is_some() {
                return Err(DecodeError::duplicate());
            }
            visible = Some(require_canonical_bool(field.varint()?)?);
        }
    }
    let strict = StrictSnapshot {
        visible,
        raw: source,
    };
    Ok(ChartLegendVisibilitySnapshot {
        visible: strict.visible,
        raw: strict.raw,
    })
}
