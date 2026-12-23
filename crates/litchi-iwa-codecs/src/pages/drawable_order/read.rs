use super::{
    Budget, DRAWABLES_FIELD, DecodeError, DecodeOptions, DecodeReport, DrawableOrderSnapshot,
    MAX_RECURSION_LIMIT, REFERENCE_DEPRECATED_EXTERNAL_FIELD, REFERENCE_DEPRECATED_TYPE_FIELD,
    REFERENCE_DEPTH, REFERENCE_IDENTIFIER_FIELD, ROOT_DEPTH, ReferenceSnapshot, WireResourceLimit,
    has_identifier_before, next_field, require_canonical_bool, require_canonical_int32,
};
use litchi_iwa_protos::buffa_pages_drawable_order_generated::LitchiIwaProjection as projection;

/// Decode the complete drawable-order payload.
pub fn decode_drawable_order(
    source: &[u8],
    options: DecodeOptions,
) -> Result<DrawableOrderSnapshot<'_>, DecodeError> {
    Ok(decode_drawable_order_with_report(source, options)?.0)
}

/// Decode the complete drawable-order payload with exact resource accounting.
pub fn decode_drawable_order_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(DrawableOrderSnapshot<'_>, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let references = scan_order(source, options, &mut budget)?;
    Ok((
        DrawableOrderSnapshot { source, references },
        budget.decode_report(),
    ))
}

/// Compatibility alias spelling for callers that name the schema archive.
pub fn decode_drawables_z_order(
    source: &[u8],
    options: DecodeOptions,
) -> Result<DrawableOrderSnapshot<'_>, DecodeError> {
    decode_drawable_order(source, options)
}

/// Compatibility alias with exact accounting.
pub fn decode_drawables_z_order_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(DrawableOrderSnapshot<'_>, DecodeReport), DecodeError> {
    decode_drawable_order_with_report(source, options)
}

pub(super) fn validate_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    if options.max_input_bytes > buffa::MAX_MESSAGE_BYTES as usize {
        return Err(DecodeError::limit(WireResourceLimit::InputBytes {
            observed: options.max_input_bytes,
            maximum: buffa::MAX_MESSAGE_BYTES as usize,
        }));
    }
    if source.len() > options.max_input_bytes {
        return Err(DecodeError::limit(WireResourceLimit::InputBytes {
            observed: source.len(),
            maximum: options.max_input_bytes,
        }));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION_LIMIT {
        return Err(DecodeError::limit(WireResourceLimit::Nesting {
            observed: options.recursion_limit,
            maximum: MAX_RECURSION_LIMIT,
        }));
    }
    Ok(())
}

pub(super) fn scan_order(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    budget.charge_message(source.len(), ROOT_DEPTH)?;
    let mut remaining = source;
    let mut references = 0usize;
    while let Some(field) = next_field(&mut remaining, options.recursion_limit, ROOT_DEPTH, budget)?
    {
        if field.number != DRAWABLES_FIELD {
            continue;
        }
        let payload = field.length_delimited()?;
        references = references.checked_add(1).ok_or_else(|| {
            DecodeError::limit(WireResourceLimit::References {
                observed: usize::MAX,
                maximum: options.max_references,
            })
        })?;
        budget.charge_reference(options.max_references)?;
        let strict = scan_reference(payload, options, budget)?;
        if strict.identifier == 0 {
            return Err(DecodeError::noncanonical(
                "drawable identifier must be nonzero",
            ));
        }
        if has_identifier_before(source, references - 1, strict.identifier, budget)? {
            return Err(DecodeError::duplicate_identifier_error(strict.identifier));
        }
        cross_check_reference(payload, strict, options)?;
    }
    Ok(references)
}

fn scan_reference<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ReferenceSnapshot<'source>, DecodeError> {
    budget.charge_message(source.len(), REFERENCE_DEPTH)?;
    let mut remaining = source;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    while let Some(field) = next_field(
        &mut remaining,
        options.recursion_limit,
        REFERENCE_DEPTH,
        budget,
    )? {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                if identifier.is_some() {
                    return Err(DecodeError::duplicate_singular("TSP.Reference.identifier"));
                }
                let value = field.varint()?;
                if value == 0 {
                    return Err(DecodeError::noncanonical(
                        "drawable identifier must be nonzero",
                    ));
                }
                identifier = Some(value);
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
        raw: source,
        identifier: identifier
            .ok_or_else(|| DecodeError::missing_required("TSP.Reference.identifier"))?,
        deprecated_type,
        deprecated_is_external,
    })
}

fn cross_check_reference(
    source: &[u8],
    strict: ReferenceSnapshot<'_>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let view: projection::PagesDrawableOrderReferenceArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    if !view.has_identifier() || view.identifier != strict.identifier {
        return Err(DecodeError::projection());
    }
    let deprecated_type = view.deprecated_type;
    let deprecated_is_external = view.deprecated_is_external;
    if deprecated_type != strict.deprecated_type
        || deprecated_is_external != strict.deprecated_is_external
    {
        return Err(DecodeError::projection());
    }
    Ok(())
}
