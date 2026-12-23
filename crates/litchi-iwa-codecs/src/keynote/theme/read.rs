use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, DecodeReport, MIN_SIGN_EXTENDED_INT32,
    Preflight, REFERENCE_DEPRECATED_EXTERNAL_FIELD, REFERENCE_DEPRECATED_TYPE_FIELD,
    REFERENCE_IDENTIFIER_FIELD, THEME_DEFAULT_TEMPLATE_FIELD, THEME_DEFAULT_TEMPLATE_GUESS_FIELD,
    THEME_DEFAULT_TEMPLATE_REFERENCE_FIELD, THEME_LIVE_VIDEO_FIELD, THEME_SUPER_FIELD,
    THEME_TEMPLATES_FIELD, THEME_UUID_FIELD, ThemeArchiveSnapshot, ThemeReferenceSnapshot,
    check_limit, decode_int32, ensure_input, mark_singular, next_field, require_canonical,
    require_length_delimited, require_varint, selected_reference_payload, str, validate_options,
};
use litchi_iwa_protos::buffa_keynote_theme_generated::LitchiIwaKeynoteThemeProjection as projection;

/// Decode one outer Keynote theme with a borrowed snapshot.
pub fn decode_theme_archive(
    source: &[u8],
    options: DecodeOptions,
) -> Result<ThemeArchiveSnapshot<'_>, DecodeError> {
    decode_theme_archive_with_report(source, options).map(|(snapshot, _)| snapshot)
}

/// Decode one outer Keynote theme and return its exact precharged report.
pub fn decode_theme_archive_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(ThemeArchiveSnapshot<'_>, DecodeReport), DecodeError> {
    validate_options(options)?;
    ensure_input(&options, source.len())?;
    let mut budget = Budget::new(options);
    let preflight = preflight_theme(source, options, &mut budget)?;
    let strict_fields = budget.fields;

    // Account for one post-decode template iterator replay before invoking
    // the first lazy view. The iterator remains allocation-free after return.
    budget.reserve_fields(strict_fields)?;
    budget.charge_work(
        source
            .len()
            .checked_add(preflight.template_payload_bytes)
            .ok_or_else(|| {
                DecodeError::resource(DecodeLimit::WorkBytes, usize::MAX, options.max_work_bytes)
            })?,
    )?;

    // Buffa sees only the bounded projection. Its selected lazy fields are
    // forced below, while all unselected source spans stay caller-owned.
    budget.reserve_fields(strict_fields)?;
    budget.charge_work(
        source
            .len()
            .checked_add(preflight.selected_nested_bytes)
            .ok_or_else(|| {
                DecodeError::resource(DecodeLimit::WorkBytes, usize::MAX, options.max_work_bytes)
            })?,
    )?;
    force_projection(source, &preflight, options)?;

    let snapshot = ThemeArchiveSnapshot {
        source,
        super_bytes: preflight.super_bytes,
        uuid: preflight.uuid,
        template_references: preflight.template_references,
        default_template_slide_node: preflight.default_template_slide_node,
        default_template_slide_node_reference: preflight.default_template_slide_node_reference,
        default_template_slide_node_is_our_best_guess: preflight
            .default_template_slide_node_is_our_best_guess,
        live_video_source_collection: preflight.live_video_source_collection,
    };
    Ok((
        snapshot,
        budget.report(source.len(), preflight.template_references),
    ))
}

fn preflight_theme<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<Preflight<'source>, DecodeError> {
    budget.charge_work(source.len())?;
    let mut cursor = 0usize;
    let mut super_bytes = None;
    let mut uuid = None;
    let mut templates = 0usize;
    let mut template_payload_bytes = 0usize;
    let mut selected_nested_bytes = 0usize;
    let mut default_template_slide_node = None;
    let mut default_template_slide_node_reference = None;
    let mut default_template_slide_node_is_our_best_guess = None;
    let mut live_video_source_collection = None;
    let mut seen = 0u16;
    while let Some(field) = next_field(source, &mut cursor, 1, budget)? {
        match field.number {
            THEME_SUPER_FIELD => {
                mark_singular(&mut seen, 0, "KN.ThemeArchive.super")?;
                require_length_delimited(&field, "KN.ThemeArchive.super")?;
                require_canonical(&field, "KN.ThemeArchive.super")?;
                super_bytes = field.payload;
            },
            THEME_TEMPLATES_FIELD => {
                require_length_delimited(&field, "KN.ThemeArchive.templates")?;
                require_canonical(&field, "KN.ThemeArchive.templates")?;
                let payload = field.payload.unwrap_or_default();
                templates = templates.checked_add(1).ok_or_else(|| {
                    DecodeError::resource(
                        DecodeLimit::TemplateReferences,
                        usize::MAX,
                        options.max_template_references,
                    )
                })?;
                if templates > options.max_template_references {
                    return Err(DecodeError::resource(
                        DecodeLimit::TemplateReferences,
                        templates,
                        options.max_template_references,
                    ));
                }
                template_payload_bytes = template_payload_bytes
                    .checked_add(payload.len())
                    .ok_or_else(|| {
                        DecodeError::resource(
                            DecodeLimit::WorkBytes,
                            usize::MAX,
                            options.max_work_bytes,
                        )
                    })?;
                preflight_reference(payload, 2, budget)?;
            },
            THEME_UUID_FIELD => {
                mark_singular(&mut seen, 2, "KN.ThemeArchive.uuid")?;
                require_length_delimited(&field, "KN.ThemeArchive.uuid")?;
                require_canonical(&field, "KN.ThemeArchive.uuid")?;
                uuid = Some(
                    str::from_utf8(field.payload.unwrap_or_default())
                        .map_err(|_| DecodeError::invalid("KN.ThemeArchive.uuid is not UTF-8"))?,
                );
            },
            THEME_DEFAULT_TEMPLATE_FIELD => {
                mark_singular(&mut seen, 4, "KN.ThemeArchive.default_template_slide_node")?;
                let payload = selected_reference_payload(
                    &field,
                    "KN.ThemeArchive.default_template_slide_node",
                )?;
                selected_nested_bytes = selected_nested_bytes
                    .checked_add(payload.len())
                    .ok_or_else(DecodeError::projection)?;
                default_template_slide_node = Some(preflight_reference(payload, 2, budget)?);
            },
            THEME_DEFAULT_TEMPLATE_REFERENCE_FIELD => {
                mark_singular(
                    &mut seen,
                    5,
                    "KN.ThemeArchive.default_template_slide_node_reference",
                )?;
                let payload = selected_reference_payload(
                    &field,
                    "KN.ThemeArchive.default_template_slide_node_reference",
                )?;
                selected_nested_bytes = selected_nested_bytes
                    .checked_add(payload.len())
                    .ok_or_else(DecodeError::projection)?;
                default_template_slide_node_reference =
                    Some(preflight_reference(payload, 2, budget)?);
            },
            THEME_DEFAULT_TEMPLATE_GUESS_FIELD => {
                mark_singular(
                    &mut seen,
                    6,
                    "KN.ThemeArchive.default_template_slide_node_is_our_best_guess",
                )?;
                require_varint(
                    &field,
                    "KN.ThemeArchive.default_template_slide_node_is_our_best_guess",
                )?;
                require_canonical(
                    &field,
                    "KN.ThemeArchive.default_template_slide_node_is_our_best_guess",
                )?;
                let value = field.varint.unwrap_or_default();
                if value > 1 {
                    return Err(DecodeError::noncanonical(
                        "Keynote theme bool scalar is not zero or one",
                    ));
                }
                default_template_slide_node_is_our_best_guess = Some(value == 1);
            },
            THEME_LIVE_VIDEO_FIELD => {
                mark_singular(&mut seen, 8, "KN.ThemeArchive.live_video_source_collection")?;
                let payload = selected_reference_payload(
                    &field,
                    "KN.ThemeArchive.live_video_source_collection",
                )?;
                selected_nested_bytes = selected_nested_bytes
                    .checked_add(payload.len())
                    .ok_or_else(DecodeError::projection)?;
                live_video_source_collection = Some(preflight_reference(payload, 2, budget)?);
            },
            // Fields four, eight, and ten are intentionally opaque. Their
            // outer framing is checked by `next_field`; nested schemas belong
            // to the format owners that consume those source spans.
            _ => {},
        }
    }
    Ok(Preflight {
        super_bytes: super_bytes.ok_or_else(|| DecodeError::missing("KN.ThemeArchive.super"))?,
        uuid,
        template_references: templates,
        template_payload_bytes,
        selected_nested_bytes,
        default_template_slide_node,
        default_template_slide_node_reference,
        default_template_slide_node_is_our_best_guess,
        live_video_source_collection,
    })
}

fn preflight_reference(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<ThemeReferenceSnapshot, DecodeError> {
    budget.charge_work(source.len())?;
    let mut cursor = 0usize;
    let mut seen = 0u16;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    while let Some(field) = next_field(source, &mut cursor, depth, budget)? {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                mark_singular(&mut seen, 0, "TSP.Reference.identifier")?;
                require_varint(&field, "TSP.Reference.identifier")?;
                require_canonical(&field, "TSP.Reference.identifier")?;
                identifier = field.varint;
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                mark_singular(&mut seen, 1, "TSP.Reference.deprecated_type")?;
                require_varint(&field, "TSP.Reference.deprecated_type")?;
                require_canonical(&field, "TSP.Reference.deprecated_type")?;
                let value = field.varint.unwrap_or_default();
                if value > 0x7fff_ffff && value < MIN_SIGN_EXTENDED_INT32 {
                    return Err(DecodeError::noncanonical(
                        "TSP.Reference.deprecated_type is not a sign-extended int32",
                    ));
                }
                deprecated_type = Some(decode_int32(value));
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                mark_singular(&mut seen, 2, "TSP.Reference.deprecated_is_external")?;
                require_varint(&field, "TSP.Reference.deprecated_is_external")?;
                require_canonical(&field, "TSP.Reference.deprecated_is_external")?;
                let value = field.varint.unwrap_or_default();
                if value > 1 {
                    return Err(DecodeError::noncanonical(
                        "TSP.Reference bool scalar is not zero or one",
                    ));
                }
                deprecated_is_external = Some(value == 1);
            },
            _ => {},
        }
    }
    Ok(ThemeReferenceSnapshot {
        identifier: {
            let identifier =
                identifier.ok_or_else(|| DecodeError::missing("TSP.Reference.identifier"))?;
            if identifier == 0 {
                return Err(DecodeError::invalid(
                    "TSP.Reference.identifier must be non-zero",
                ));
            }
            identifier
        },
        deprecated_type,
        deprecated_is_external,
    })
}

fn force_projection(
    source: &[u8],
    preflight: &Preflight<'_>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    check_limit(DecodeLimit::Allocations, 0, options.max_allocations)?;
    check_limit(
        DecodeLimit::RetainedBytes,
        source.len(),
        options.max_retained_bytes,
    )?;
    check_limit(DecodeLimit::ScratchBytes, 0, options.max_scratch_bytes)?;
    let view: projection::KeynoteThemeArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    if !view.has_super() || view.super_ != preflight.super_bytes || view.uuid != preflight.uuid {
        return Err(DecodeError::projection());
    }
    let default_template_slide_node = view
        .default_template_slide_node
        .get()?
        .as_ref()
        .map(force_reference_projection)
        .transpose()?;
    let default_template_slide_node_reference = view
        .default_template_slide_node_reference
        .get()?
        .as_ref()
        .map(force_reference_projection)
        .transpose()?;
    let live_video_source_collection = view
        .live_video_source_collection
        .get()?
        .as_ref()
        .map(force_reference_projection)
        .transpose()?;
    if default_template_slide_node != preflight.default_template_slide_node
        || default_template_slide_node_reference != preflight.default_template_slide_node_reference
        || view.default_template_slide_node_is_our_best_guess
            != preflight.default_template_slide_node_is_our_best_guess
        || live_video_source_collection != preflight.live_video_source_collection
    {
        return Err(DecodeError::projection());
    }
    Ok(())
}

fn force_reference_projection(
    view: &projection::ReferenceLazyView<'_>,
) -> Result<ThemeReferenceSnapshot, DecodeError> {
    if !view.has_identifier() {
        return Err(DecodeError::missing("TSP.Reference.identifier"));
    }
    Ok(ThemeReferenceSnapshot {
        identifier: view.identifier,
        deprecated_type: view.deprecated_type,
        deprecated_is_external: view.deprecated_is_external,
    })
}
