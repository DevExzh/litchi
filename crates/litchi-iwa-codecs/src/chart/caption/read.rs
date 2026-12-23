use super::{
    Budget, CHART_DRAWABLE_SUPER_FIELD, ChartCaptionSnapshot, DRAWABLE_CAPTION_FIELD, DecodeError,
    DecodeErrorKind, DecodeOptions, DecodeReport, DrawableCaptionSnapshot, MAX_RECURSION_LIMIT,
    REFERENCE_DEPRECATED_EXTERNAL_FIELD, REFERENCE_DEPRECATED_TYPE_FIELD,
    REFERENCE_IDENTIFIER_FIELD, ReferenceSnapshot, WireResourceLimit, next_strict_field,
    require_canonical_bool, require_canonical_int32,
};
use litchi_iwa_protos::buffa_keynote_chart_caption_generated::LitchiIwaProjection as projection;

/// Decode only the optional chart-caption identifier.
pub fn decode_chart_caption_identifier(
    source: &[u8],
    options: DecodeOptions,
) -> Result<Option<u64>, DecodeError> {
    Ok(decode_chart_caption(source, options)?.caption_identifier())
}

/// Strictly decode the bounded chart-caption projection.
///
/// The raw preflight runs before Buffa and is the resource/presence authority.
/// Buffa is then forced only for the selected singular envelopes, and its
/// borrowed scalar snapshot must agree with the strict result.
pub fn decode_chart_caption(
    source: &[u8],
    options: DecodeOptions,
) -> Result<ChartCaptionSnapshot, DecodeError> {
    Ok(decode_chart_caption_with_report(source, options)?.0)
}

/// Strictly decode the bounded projection and return exact resource usage.
pub fn decode_chart_caption_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(ChartCaptionSnapshot, DecodeReport), DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let snapshot = decode_chart_caption_with_budget(source, options, &mut budget)?;
    Ok((snapshot, budget.decode_report()))
}

/// Decode one chart-caption payload while charging an existing aggregate
/// budget. Rewrites use this entry point for both their source and readback
/// passes so a work/field ceiling applies to the complete transaction rather
/// than independently to each pass.
pub(super) fn decode_chart_caption_with_budget(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ChartCaptionSnapshot, DecodeError> {
    let strict = preflight_chart_caption(source, options, budget)?;
    let view: projection::ChartDrawableArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    let drawable = view
        .super_
        .get()
        .map_err(DecodeError::from)?
        .map(|drawable| {
            let caption = drawable
                .caption
                .get()
                .map_err(DecodeError::from)?
                .map(|reference| {
                    if !reference.has_identifier() {
                        return Err(DecodeError::missing_required("TSP.Reference.identifier"));
                    }
                    Ok(ReferenceSnapshot {
                        identifier: reference.identifier,
                        // The generated sidecar deliberately projects only
                        // `identifier`; selected deprecated fields are
                        // validated by the strict raw pass above and remain
                        // source-authoritative.
                        deprecated_type: None,
                        deprecated_is_external: None,
                    })
                })
                .transpose()?;
            Ok::<_, DecodeError>(DrawableCaptionSnapshot { caption })
        })
        .transpose()?;
    let projected = ChartCaptionSnapshot { drawable };
    if !same_projected_edge(projected, strict) {
        return Err(DecodeError::projection());
    }
    Ok(strict)
}

fn same_projected_edge(projected: ChartCaptionSnapshot, strict: ChartCaptionSnapshot) -> bool {
    match (projected.drawable, strict.drawable) {
        (None, None) => true,
        (Some(projected), Some(strict)) => match (projected.caption, strict.caption) {
            (None, None) => true,
            (Some(projected), Some(strict)) => projected.identifier == strict.identifier,
            _ => false,
        },
        _ => false,
    }
}

pub(super) fn validate_decode_input(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let hard_maximum = usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_error| DecodeError {
        kind: DecodeErrorKind::Resource(WireResourceLimit::Bytes {
            observed: options.max_message_bytes,
            maximum: usize::MAX,
        }),
    })?;
    if options.max_message_bytes > hard_maximum {
        return Err(DecodeError {
            kind: DecodeErrorKind::Resource(WireResourceLimit::Bytes {
                observed: options.max_message_bytes,
                maximum: hard_maximum,
            }),
        });
    }
    if source.len() > options.max_message_bytes {
        return Err(DecodeError {
            kind: DecodeErrorKind::Resource(WireResourceLimit::Bytes {
                observed: source.len(),
                maximum: options.max_message_bytes,
            }),
        });
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION_LIMIT {
        return Err(DecodeError {
            kind: DecodeErrorKind::Resource(WireResourceLimit::Nesting {
                observed: options.recursion_limit,
                maximum: MAX_RECURSION_LIMIT,
            }),
        });
    }
    Ok(())
}

fn preflight_chart_caption(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ChartCaptionSnapshot, DecodeError> {
    budget.charge_message(source.len(), budget.depth_for(options))?;
    let nested_options = options.descend(budget)?;
    let mut drawable = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options.recursion_limit, budget, 1)? {
        if field.number != CHART_DRAWABLE_SUPER_FIELD {
            continue;
        }
        if drawable.is_some() {
            return Err(DecodeError::duplicate_singular(
                "TSCH.ChartDrawableArchive.super",
            ));
        }
        drawable = Some(preflight_drawable(
            field.length_delimited()?,
            nested_options,
            budget,
        )?);
    }
    Ok(ChartCaptionSnapshot { drawable })
}

fn preflight_drawable(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<DrawableCaptionSnapshot, DecodeError> {
    budget.charge_message(source.len(), budget.depth_for(options))?;
    let nested_options = options.descend(budget)?;
    let mut caption = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(
        &mut remaining,
        options.recursion_limit,
        budget,
        budget.depth_for(options),
    )? {
        if field.number != DRAWABLE_CAPTION_FIELD {
            continue;
        }
        if caption.is_some() {
            return Err(DecodeError::duplicate_singular(
                "TSD.DrawableArchive.caption",
            ));
        }
        caption = Some(preflight_reference(
            field.length_delimited()?,
            nested_options,
            budget,
        )?);
    }
    Ok(DrawableCaptionSnapshot { caption })
}

fn preflight_reference(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ReferenceSnapshot, DecodeError> {
    budget.charge_message(source.len(), budget.depth_for(options))?;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(
        &mut remaining,
        options.recursion_limit,
        budget,
        budget.depth_for(options),
    )? {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                if identifier.is_some() {
                    return Err(DecodeError::duplicate_singular("TSP.Reference.identifier"));
                }
                identifier = Some(field.varint()?);
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                if deprecated_type.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSP.Reference.deprecated_type",
                    ));
                }
                deprecated_type = Some(require_canonical_int32(field.varint()?)?);
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                if deprecated_is_external.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSP.Reference.deprecated_is_external",
                    ));
                }
                deprecated_is_external = Some(require_canonical_bool(field.varint()?)?);
            },
            _ => {},
        }
    }
    Ok(ReferenceSnapshot {
        identifier: identifier
            .ok_or_else(|| DecodeError::missing_required("TSP.Reference.identifier"))?,
        deprecated_type,
        deprecated_is_external,
    })
}
