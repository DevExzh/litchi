use super::{
    CHART_TITLE_TEXT_FIELD, CHART_TITLE_VISIBLE_FIELD, ChartTitleSnapshot, DecodeError,
    DecodeErrorKind, DecodeLimit, DecodeOptions, DecodeReport, MAX_RECURSION_LIMIT, ROOT_DEPTH,
    next_strict_field, require_canonical_bool, str,
};
use litchi_iwa_protos::buffa_keynote_chart_title_generated::LitchiIwaProjection as projection;

/// Decode the generated extension and return its borrowed scalar snapshot.
pub fn decode_chart_title<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<ChartTitleSnapshot<'source>, DecodeError> {
    Ok(decode_chart_title_with_report(source, options)?.0)
}

/// Decode the generated extension and return exact aggregate consumption.
pub fn decode_chart_title_with_report<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<(ChartTitleSnapshot<'source>, DecodeReport), DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let snapshot = decode_chart_title_with_budget(source, options, &mut budget)?;
    Ok((snapshot, budget.report()))
}

/// Decode one chart-title payload while charging an existing aggregate
/// budget. Rewrites use this entry point for both their source and candidate
/// readback passes so the field/work ceilings cover the complete transaction.
pub(super) fn decode_chart_title_with_budget<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ChartTitleSnapshot<'source>, DecodeError> {
    // Work and field counters are aggregate across a rewrite transaction,
    // while the selected title/output ceilings apply to each decode pass.
    // Reset the per-pass semantic counters before source and candidate reads
    // so a large replacement is not rejected merely because both snapshots
    // are charged through one shared budget.
    budget.output_bytes = 0;
    budget.title_bytes = 0;
    budget.message(source.len(), ROOT_DEPTH)?;
    let strict = preflight_chart_title(source, budget)?;
    let view: projection::ChartTitleArchiveLazyView<'source> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    let projected = ChartTitleSnapshot {
        title_visible: view.tschchartinfodefaultshowtitle,
        title: view.tschchartinfodefaulttitle,
        raw: source,
    };
    if projected.title_visible != strict.title_visible || projected.title != strict.title {
        return Err(DecodeError::projection());
    }
    Ok(strict)
}

/// Decode only the optional field-23 title text.
pub fn decode_chart_title_text(
    source: &[u8],
    options: DecodeOptions,
) -> Result<Option<&str>, DecodeError> {
    Ok(decode_chart_title(source, options)?.title())
}

/// Decode the title text only when native field 21 is explicitly true.
pub fn decode_visible_chart_title(
    source: &[u8],
    options: DecodeOptions,
) -> Result<Option<&str>, DecodeError> {
    Ok(decode_chart_title(source, options)?.visible_title())
}

/// Compatibility spelling emphasizing that `source` is the extension payload.
pub fn decode_chart_title_extension<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<ChartTitleSnapshot<'source>, DecodeError> {
    decode_chart_title(source, options)
}

pub(super) fn validate_decode_input(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let hard_maximum = usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_error| DecodeError {
        kind: DecodeErrorKind::Resource(DecodeLimit::Bytes {
            observed: options.max_message_bytes,
            maximum: usize::MAX,
        }),
    })?;
    if options.max_message_bytes > hard_maximum {
        return Err(DecodeError {
            kind: DecodeErrorKind::Resource(DecodeLimit::Bytes {
                observed: options.max_message_bytes,
                maximum: hard_maximum,
            }),
        });
    }
    if source.len() > options.max_message_bytes {
        return Err(DecodeError {
            kind: DecodeErrorKind::Resource(DecodeLimit::Bytes {
                observed: source.len(),
                maximum: options.max_message_bytes,
            }),
        });
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION_LIMIT {
        return Err(DecodeError {
            kind: DecodeErrorKind::Resource(DecodeLimit::Nesting {
                observed: options.recursion_limit,
                maximum: MAX_RECURSION_LIMIT,
            }),
        });
    }
    Ok(())
}

#[derive(Debug)]
pub(super) struct Budget {
    pub(super) source_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) output_bytes: usize,
    pub(super) title_bytes: usize,
    pub(super) options: DecodeOptions,
}

impl Budget {
    pub(super) const fn new(source: &[u8], options: DecodeOptions) -> Self {
        Self {
            source_bytes: source.len(),
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            output_bytes: 0,
            title_bytes: 0,
            options,
        }
    }

    pub(super) fn field(&mut self) -> Result<(), DecodeError> {
        let observed = self
            .fields
            .checked_add(1)
            .ok_or_else(|| DecodeError::field_limit(usize::MAX, self.options.max_fields))?;
        if observed > self.options.max_fields {
            return Err(DecodeError::field_limit(observed, self.options.max_fields));
        }
        self.fields = observed;
        Ok(())
    }

    pub(super) fn message(&mut self, bytes: usize, depth: u32) -> Result<(), DecodeError> {
        if depth > self.options.recursion_limit {
            return Err(DecodeError {
                kind: DecodeErrorKind::Resource(DecodeLimit::Nesting {
                    observed: depth,
                    maximum: self.options.recursion_limit,
                }),
            });
        }
        self.max_depth = self.max_depth.max(depth);
        let cost = bytes
            .checked_mul(2)
            .ok_or_else(|| DecodeError::work_limit(usize::MAX, self.options.max_work_bytes))?;
        let observed = self
            .work_bytes
            .checked_add(cost)
            .ok_or_else(|| DecodeError::work_limit(usize::MAX, self.options.max_work_bytes))?;
        if observed > self.options.max_work_bytes {
            return Err(DecodeError::work_limit(
                observed,
                self.options.max_work_bytes,
            ));
        }
        self.work_bytes = observed;
        Ok(())
    }

    pub(super) fn observe_depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        if depth > self.options.recursion_limit {
            return Err(DecodeError {
                kind: DecodeErrorKind::Resource(DecodeLimit::Nesting {
                    observed: depth,
                    maximum: self.options.recursion_limit,
                }),
            });
        }
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }

    pub(super) fn title(&mut self, bytes: usize) -> Result<(), DecodeError> {
        if bytes > self.options.max_title_bytes {
            return Err(DecodeError::title_limit(
                bytes,
                self.options.max_title_bytes,
            ));
        }
        let output = self
            .output_bytes
            .checked_add(bytes)
            .ok_or_else(|| DecodeError::output_limit(usize::MAX, self.options.max_output_bytes))?;
        if output > self.options.max_output_bytes {
            return Err(DecodeError::output_limit(
                output,
                self.options.max_output_bytes,
            ));
        }
        self.title_bytes = self
            .title_bytes
            .checked_add(bytes)
            .ok_or_else(|| DecodeError::title_limit(usize::MAX, self.options.max_title_bytes))?;
        self.output_bytes = output;
        Ok(())
    }

    pub(super) const fn report(&self) -> DecodeReport {
        DecodeReport {
            source_bytes: self.source_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            output_bytes: self.output_bytes,
            title_bytes: self.title_bytes,
        }
    }
}

fn preflight_chart_title<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<ChartTitleSnapshot<'source>, DecodeError> {
    let mut visible = None;
    let mut title = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, budget, ROOT_DEPTH)? {
        match field.number {
            CHART_TITLE_VISIBLE_FIELD => {
                if visible.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSCH.Generated.ChartNonStyleArchive.tschchartinfodefaultshowtitle",
                    ));
                }
                visible = Some(require_canonical_bool(field.varint()?)?);
            },
            CHART_TITLE_TEXT_FIELD => {
                if title.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSCH.Generated.ChartNonStyleArchive.tschchartinfodefaulttitle",
                    ));
                }
                let bytes = field.length_delimited()?;
                budget.title(bytes.len())?;
                title = Some(str::from_utf8(bytes).map_err(|_error| {
                    DecodeError::invalid_utf8(
                        "TSCH.Generated.ChartNonStyleArchive.tschchartinfodefaulttitle",
                    )
                })?);
            },
            _ => {},
        }
    }
    Ok(ChartTitleSnapshot {
        title_visible: visible,
        title,
        raw: source,
    })
}
