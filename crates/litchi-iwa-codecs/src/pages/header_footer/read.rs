use super::{
    Budget, DecodeError, DecodeOptions, DecodeReport, FOOTERS_FIELD, HEADERS_FIELD,
    MAX_RECURSION_LIMIT, REFERENCE_DEPRECATED_EXTERNAL_FIELD, REFERENCE_DEPRECATED_TYPE_FIELD,
    REFERENCE_DEPTH, REFERENCE_IDENTIFIER_FIELD, ROOT_DEPTH, ReferenceSnapshot,
    SectionTemplateSnapshot, SectionTemplateWrite, WireResourceLimit, next_field,
    require_canonical_bool, require_canonical_int32,
};
use litchi_iwa_protos::buffa_pages_drawable_order_generated::LitchiIwaProjection as projection;

/// Decode a complete `TP.SectionTemplateArchive` payload.
pub fn decode_section_template(
    source: &[u8],
    options: DecodeOptions,
) -> Result<SectionTemplateSnapshot<'_>, DecodeError> {
    Ok(decode_section_template_with_report(source, options)?.0)
}

/// Decode a complete section-template payload with exact resource accounting.
pub fn decode_section_template_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(SectionTemplateSnapshot<'_>, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let shape = scan_template(source, options, &mut budget)?;
    Ok((
        SectionTemplateSnapshot {
            source,
            headers: shape.headers,
            footers: shape.footers,
        },
        budget.decode_report(),
    ))
}

/// Compatibility alias using the native archive name.
pub fn decode_section_template_archive(
    source: &[u8],
    options: DecodeOptions,
) -> Result<SectionTemplateSnapshot<'_>, DecodeError> {
    decode_section_template(source, options)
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

#[derive(Debug, Clone, Copy)]
pub(super) struct TemplateShape {
    pub(super) headers: usize,
    pub(super) footers: usize,
    pub(super) root_fields: usize,
    reference_fields: usize,
}

pub(super) fn scan_template(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<TemplateShape, DecodeError> {
    scan_template_expected(source, options, budget, None)
}

pub(super) fn scan_template_expected(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    expected: Option<SectionTemplateWrite<'_>>,
) -> Result<TemplateShape, DecodeError> {
    budget.charge_message(source.len(), ROOT_DEPTH)?;
    let mut remaining = source;
    let fields_before = budget.fields;
    let mut shape = TemplateShape {
        headers: 0,
        footers: 0,
        root_fields: 0,
        reference_fields: 0,
    };
    while let Some(field) = next_field(&mut remaining, options.recursion_limit, ROOT_DEPTH, budget)?
    {
        if field.number != HEADERS_FIELD && field.number != FOOTERS_FIELD {
            continue;
        }
        let payload = field.length_delimited()?;
        if let Some(expected) = expected {
            let replacement = if field.number == HEADERS_FIELD {
                expected.headers.get(shape.headers).map(|value| value.raw)
            } else {
                expected.footers.get(shape.footers).map(|value| value.raw)
            }
            .ok_or_else(DecodeError::projection)?;
            if payload != replacement {
                return Err(DecodeError::projection());
            }
        }
        budget.charge_reference(options.max_references)?;
        let reference_fields_before = budget.fields;
        scan_reference(payload, options, budget)?;
        shape.reference_fields = shape
            .reference_fields
            .saturating_add(budget.fields.saturating_sub(reference_fields_before));
        let count = if field.number == HEADERS_FIELD {
            &mut shape.headers
        } else {
            &mut shape.footers
        };
        *count = count.checked_add(1).ok_or_else(|| {
            DecodeError::limit(WireResourceLimit::References {
                observed: usize::MAX,
                maximum: options.max_references,
            })
        })?;
    }
    shape.root_fields = budget
        .fields
        .saturating_sub(fields_before)
        .saturating_sub(shape.reference_fields);
    Ok(shape)
}

pub(super) fn scan_reference<'source>(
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
                        "TSP.Reference.identifier must be nonzero",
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
    let identifier =
        identifier.ok_or_else(|| DecodeError::missing_required("TSP.Reference.identifier"))?;
    let view: projection::PagesDrawableOrderReferenceArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    if !view.has_identifier()
        || view.identifier != identifier
        || view.deprecated_type != deprecated_type
        || view.deprecated_is_external != deprecated_is_external
    {
        return Err(DecodeError::projection());
    }
    Ok(ReferenceSnapshot {
        raw: source,
        identifier,
        deprecated_type,
        deprecated_is_external,
    })
}
