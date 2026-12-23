use super::{
    CHART_DRAWABLE_SUPER_FIELD, CHART_DRAWABLE_SUPER_NAME, ChartArrangementSnapshot,
    DRAWABLE_ASPECT_RATIO_LOCKED_FIELD, DRAWABLE_ASPECT_RATIO_LOCKED_NAME, DRAWABLE_DEPTH,
    DRAWABLE_LOCKED_FIELD, DRAWABLE_LOCKED_NAME, DecodeError, DecodeLimit, DecodeOptions,
    DecodeReport, MAX_AUTOMATIC_LIMIT, MAX_RECURSION_LIMIT, ROOT_DEPTH, check_decode_report_limits,
    field_size_overflow, next_strict_field, require_canonical_bool, work_size_overflow,
};
use litchi_iwa_protos::buffa_chart_arrangement_generated::LitchiIwaProjection as projection;

/// Decode a chart drawable Arrange payload.
pub fn decode_chart_arrangement<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<ChartArrangementSnapshot<'source>, DecodeError> {
    Ok(decode_chart_arrangement_with_report(source, options)?.0)
}

/// Decode a chart drawable Arrange payload and return exact accounting.
pub fn decode_chart_arrangement_with_report<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<(ChartArrangementSnapshot<'source>, DecodeReport), DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let snapshot = decode_with_budget(source, options, &mut budget)?;
    let report = budget.report();
    check_decode_report_limits(report, options)?;
    Ok((snapshot, report))
}

pub(super) fn decode_with_budget<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ChartArrangementSnapshot<'source>, DecodeError> {
    let strict = preflight_chart_arrangement(source, budget)?;

    // The generated lazy view is an independent semantic check. The strict
    // pass above remains authoritative for canonical wire, duplicate, and
    // resource policy; Buffa only confirms selected field interpretation.
    budget.buffa(source.len())?;
    let view: projection::ChartDrawableArchiveLazyView<'source> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    let projected = view
        .super_
        .get()
        .map_err(DecodeError::from)?
        .map(|drawable| (drawable.locked, drawable.aspect_ratio_locked));
    if let Some((locked, constrain_proportions)) = projected {
        let raw = strict.drawable_raw.ok_or_else(DecodeError::projection)?;
        budget.buffa(raw.len())?;
        if !strict.has_super
            || strict.locked != locked
            || strict.constrain_proportions != constrain_proportions
        {
            return Err(DecodeError::projection());
        }
    } else if strict.has_super {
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

    pub(super) fn charge_fields(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self
            .fields
            .checked_add(amount)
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

    pub(super) fn charge_work(&mut self, amount: usize) -> Result<(), DecodeError> {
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
struct StrictDrawableSnapshot<'source> {
    locked: Option<bool>,
    constrain_proportions: Option<bool>,
    raw: &'source [u8],
}

fn preflight_chart_arrangement<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<ChartArrangementSnapshot<'source>, DecodeError> {
    budget.message(source.len(), ROOT_DEPTH)?;
    let mut drawable = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, budget, ROOT_DEPTH)? {
        if field.number != CHART_DRAWABLE_SUPER_FIELD {
            continue;
        }
        if drawable.is_some() {
            return Err(DecodeError::duplicate(CHART_DRAWABLE_SUPER_NAME));
        }
        let raw = field.length_delimited()?;
        drawable = Some(preflight_drawable(raw, budget)?);
    }
    Ok(match drawable {
        Some(drawable) => ChartArrangementSnapshot {
            has_super: true,
            locked: drawable.locked,
            constrain_proportions: drawable.constrain_proportions,
            drawable_raw: Some(drawable.raw),
            raw: source,
        },
        None => ChartArrangementSnapshot {
            has_super: false,
            locked: None,
            constrain_proportions: None,
            drawable_raw: None,
            raw: source,
        },
    })
}

fn preflight_drawable<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<StrictDrawableSnapshot<'source>, DecodeError> {
    budget.message(source.len(), DRAWABLE_DEPTH)?;
    let mut locked = None;
    let mut constrain_proportions = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, budget, DRAWABLE_DEPTH)? {
        match field.number {
            DRAWABLE_LOCKED_FIELD => {
                if locked.is_some() {
                    return Err(DecodeError::duplicate(DRAWABLE_LOCKED_NAME));
                }
                locked = Some(require_canonical_bool(field.varint()?)?);
            },
            DRAWABLE_ASPECT_RATIO_LOCKED_FIELD => {
                if constrain_proportions.is_some() {
                    return Err(DecodeError::duplicate(DRAWABLE_ASPECT_RATIO_LOCKED_NAME));
                }
                constrain_proportions = Some(require_canonical_bool(field.varint()?)?);
            },
            _ => {},
        }
    }
    Ok(StrictDrawableSnapshot {
        locked,
        constrain_proportions,
        raw: source,
    })
}
