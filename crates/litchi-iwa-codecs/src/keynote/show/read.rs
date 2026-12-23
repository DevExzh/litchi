use super::{
    Budget, DecodeError, DecodeErrorKind, DecodeOptions, DecodeReport, MAX_RECURSION_LIMIT,
    REFERENCE_DEPRECATED_EXTERNAL_FIELD, REFERENCE_DEPRECATED_TYPE_FIELD,
    REFERENCE_IDENTIFIER_FIELD, RawReference, RawSettings, RawSize, ReferencesSnapshot,
    SHOW_AUTOMATICALLY_PLAYS_UPON_OPEN_FIELD, SHOW_AUTOPLAY_BUILD_DELAY_FIELD,
    SHOW_AUTOPLAY_TRANSITION_DELAY_FIELD, SHOW_IDLE_TIMER_ACTIVE_FIELD,
    SHOW_IDLE_TIMER_DELAY_FIELD, SHOW_LOOP_PRESENTATION_FIELD, SHOW_MODE_FIELD,
    SHOW_RECORDING_FIELD, SHOW_SIZE_FIELD, SHOW_SLIDE_LIST_FIELD, SHOW_SLIDE_NUMBERS_VISIBLE_FIELD,
    SHOW_SLIDE_TREE_FIELD, SHOW_SOUNDTRACK_FIELD, SHOW_STYLESHEET_FIELD, SHOW_THEME_FIELD,
    SHOW_UI_STATE_FIELD, SIZE_HEIGHT_FIELD, SIZE_WIDTH_FIELD, SLIDE_TREE_ROOT_FIELD,
    SLIDE_TREE_SLIDES_FIELD, SettingsSnapshot, ShowPreflight, ShowReferences, ShowSnapshot,
    SlideReferenceSnapshot, WireResourceLimit, mark_singular, next_strict_field,
    require_canonical_bool, require_canonical_int32, require_seen,
};
use litchi_iwa_protos::buffa_keynote_show_generated::LitchiIwaProjection as projection;

/// Decode one bounded Keynote show payload.
///
/// The strict handwritten pass validates the complete known envelope and
/// slide tree before Buffa records even one lazy fragment. Slide references
/// are then retained after one exact fallible reservation and projected in
/// source order. Generated Buffa types never cross this API boundary.
pub fn decode_show(source: &[u8], options: DecodeOptions) -> Result<ShowSnapshot, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    let preflight = preflight_show(source, options, &mut budget)?;
    let mut slide_node_identifiers = Vec::new();
    slide_node_identifiers
        .try_reserve_exact(preflight.slide_count)
        .map_err(|_error| DecodeError::allocation(preflight.slide_count))?;

    let settings = project_settings(source, options, &preflight, &mut budget)?;

    project_slide_tree(
        preflight.slide_tree,
        options.descend(&budget)?,
        preflight.slide_count,
        &mut slide_node_identifiers,
        &mut budget,
    )?;
    Ok(ShowSnapshot {
        theme_identifier: preflight.references.theme.identifier,
        slide_node_identifiers: slide_node_identifiers.into_boxed_slice(),
        size: settings.size,
        raw_settings: settings.raw_settings,
        has_deprecated_root_slide_node: preflight.has_deprecated_root_slide_node,
        has_slide_list: preflight.has_slide_list,
    })
}

/// Decode only the direct object-reference edges from one Keynote show.
///
/// The strict preflight validates the complete known envelope and slide tree,
/// while the hidden Buffa pass forces the selected scalar references. No
/// repeated slide-reference vector is allocated, and the caller-owned source
/// remains authoritative for unknown-field preservation.
pub fn decode_references(
    source: &[u8],
    options: DecodeOptions,
) -> Result<ReferencesSnapshot, DecodeError> {
    Ok(decode_references_with_report(source, options)?.0)
}

/// Decode direct object-reference edges and report exact finite consumption.
///
/// The report covers the complete strict envelope and slide-tree validation
/// followed by the selected lazy Buffa projection. It is suitable for
/// callers that need to debit a separate aggregate resource budget after the
/// projection succeeds.
pub fn decode_references_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(ReferencesSnapshot, DecodeReport), DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    let preflight = preflight_show(source, options, &mut budget)?;
    let _settings = project_settings(source, options, &preflight, &mut budget)?;
    let snapshot = ReferencesSnapshot {
        theme_identifier: preflight.references.theme.identifier,
        stylesheet_identifier: preflight.references.stylesheet.identifier,
        ui_state_identifier: preflight
            .references
            .ui_state
            .map(|reference| reference.identifier),
        recording_identifier: preflight
            .references
            .recording
            .map(|reference| reference.identifier),
    };
    Ok((snapshot, budget.report()))
}

/// Decode one selected slide-node reference without allocating the complete
/// slide-ID collection.
///
/// `source` is a complete `KN.ShowArchive` payload and `index` is the
/// zero-based position in its embedded `KN.SlideTreeArchive.slides` field.
/// The complete known show envelope, root reference, and every repeated slide
/// reference are validated by the same strict preflight used by
/// [`decode_show`]. The selected nested `TSP.Reference` is then projected
/// through the lazy Buffa view without allocating the complete slide-ID
/// collection. Consequently, this preserves full-show validation while
/// changing only the selected result's retention contract; it is safe to use
/// wherever complete show validation is required.
pub fn decode_slide_reference_at<'source>(
    source: &'source [u8],
    index: usize,
    options: DecodeOptions,
) -> Result<Option<SlideReferenceSnapshot<'source>>, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    let preflight = preflight_show(source, options, &mut budget)?;
    let nested_options = options.descend(&budget)?;
    selected_slide_reference(
        preflight.slide_tree,
        index,
        nested_options,
        preflight.slide_count,
        &mut budget,
    )
}

/// Decode only the bounded Keynote presentation settings projection.
///
/// The strict handwritten pass validates the complete known show envelope and
/// slide tree, including the caller's slide-reference ceiling. Buffa then
/// projects the presentation size and scalar settings without allocating or
/// retaining the slide-node identifier list.
pub fn decode_settings(
    source: &[u8],
    options: DecodeOptions,
) -> Result<SettingsSnapshot, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    let preflight = preflight_show(source, options, &mut budget)?;
    project_settings(source, options, &preflight, &mut budget)
}

fn selected_slide_reference<'source>(
    source: &'source [u8],
    index: usize,
    options: DecodeOptions,
    expected_slide_count: usize,
    budget: &mut Budget,
) -> Result<Option<SlideReferenceSnapshot<'source>>, DecodeError> {
    budget.charge_work(source.len())?;
    let reference_options = options.descend(budget)?;
    let mut slide_count = 0usize;
    let mut selected = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options.recursion_limit, budget)? {
        match field.number {
            SLIDE_TREE_ROOT_FIELD => {
                // The root slide-node edge is outside the selected ordered
                // list. Validate its framing, but leave its nested reference
                // local to full-show validation.
                field.length_delimited()?;
            },
            SLIDE_TREE_SLIDES_FIELD => {
                let payload = field.length_delimited()?;
                slide_count = slide_count
                    .checked_add(1)
                    .ok_or_else(DecodeError::projection)?;
                if slide_count - 1 == index {
                    let strict = preflight_reference(payload, reference_options, budget)?;
                    selected = Some(project_selected_reference(
                        payload,
                        reference_options,
                        strict,
                        budget,
                    )?);
                }
            },
            _ => {},
        }
    }
    if slide_count != expected_slide_count {
        return Err(DecodeError::projection());
    }
    Ok(selected)
}

fn project_selected_reference<'source>(
    payload: &'source [u8],
    options: DecodeOptions,
    strict: RawReference,
    budget: &mut Budget,
) -> Result<SlideReferenceSnapshot<'source>, DecodeError> {
    budget.charge_work(payload.len())?;
    let view: projection::ReferenceLazyView<'source> = options.buffa().decode_lazy_view(payload)?;
    let projected = force_reference_projection(&view)?;
    if projected != strict {
        return Err(DecodeError::projection());
    }
    Ok(SlideReferenceSnapshot {
        raw: payload,
        identifier: projected.identifier,
        deprecated_type: projected.deprecated_type,
        deprecated_is_external: projected.deprecated_is_external,
    })
}

fn validate_decode_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    let max_buffa_message_bytes = usize::try_from(buffa::MAX_MESSAGE_BYTES)
        .map_err(|_conversion| DecodeError::projection())?;
    if options.max_message_bytes > max_buffa_message_bytes {
        return Err(DecodeError {
            kind: DecodeErrorKind::Resource(WireResourceLimit::Bytes {
                observed: options.max_message_bytes,
                maximum: max_buffa_message_bytes,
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

fn project_settings(
    source: &[u8],
    options: DecodeOptions,
    preflight: &ShowPreflight<'_>,
    budget: &mut Budget,
) -> Result<SettingsSnapshot, DecodeError> {
    budget.charge_work(source.len())?;
    let view: projection::KeynoteShowArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    budget.charge_work(preflight.projected_nested_bytes)?;
    let (projected_size, projected_references) = force_show_projection(&view)?;
    let projected_settings = RawSettings {
        slide_numbers_visible: view.slide_numbers_visible,
        loop_presentation: view.loop_presentation,
        mode: view.mode,
        autoplay_transition_delay: view.autoplay_transition_delay,
        autoplay_build_delay: view.autoplay_build_delay,
        idle_timer_active: view.idle_timer_active,
        idle_timer_delay: view.idle_timer_delay,
        automatically_plays_upon_open: view.automatically_plays_upon_open,
    };
    if projected_size.width.to_bits() != preflight.size.width.to_bits()
        || projected_size.height.to_bits() != preflight.size.height.to_bits()
        || projected_references != preflight.references
        || !same_raw_settings(projected_settings, preflight.raw_settings)
    {
        return Err(DecodeError::projection());
    }
    Ok(SettingsSnapshot {
        size: projected_size,
        raw_settings: projected_settings,
    })
}

fn preflight_show<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ShowPreflight<'source>, DecodeError> {
    budget.charge_work(source.len())?;
    let nested_options = options.descend(budget)?;
    let mut seen = 0u32;
    let mut slide_tree = None;
    let mut size = None;
    let mut ui_state = None;
    let mut theme = None;
    let mut stylesheet = None;
    let mut recording = None;
    let mut soundtrack = None;
    let mut slide_list = None;
    let mut raw_settings = RawSettings {
        slide_numbers_visible: None,
        loop_presentation: None,
        mode: None,
        autoplay_transition_delay: None,
        autoplay_build_delay: None,
        idle_timer_active: None,
        idle_timer_delay: None,
        automatically_plays_upon_open: None,
    };
    let mut has_slide_list = false;
    let mut projected_nested_bytes = 0usize;

    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options.recursion_limit, budget)? {
        match field.number {
            SHOW_UI_STATE_FIELD => {
                mark_singular(&mut seen, field.number, "KN.ShowArchive.uiState")?;
                let payload = field.length_delimited()?;
                projected_nested_bytes = add_nested_bytes(projected_nested_bytes, payload.len())?;
                ui_state = Some(preflight_reference(payload, nested_options, budget)?);
            },
            SHOW_THEME_FIELD => {
                mark_singular(&mut seen, field.number, "KN.ShowArchive.theme")?;
                let payload = field.length_delimited()?;
                projected_nested_bytes = add_nested_bytes(projected_nested_bytes, payload.len())?;
                theme = Some(preflight_reference(payload, nested_options, budget)?);
            },
            SHOW_SLIDE_TREE_FIELD => {
                mark_singular(&mut seen, field.number, "KN.ShowArchive.slideTree")?;
                slide_tree = Some(field.length_delimited()?);
            },
            SHOW_SIZE_FIELD => {
                mark_singular(&mut seen, field.number, "KN.ShowArchive.size")?;
                let payload = field.length_delimited()?;
                projected_nested_bytes = add_nested_bytes(projected_nested_bytes, payload.len())?;
                size = Some(preflight_size(payload, nested_options, budget)?);
            },
            SHOW_STYLESHEET_FIELD => {
                mark_singular(&mut seen, field.number, "KN.ShowArchive.stylesheet")?;
                let payload = field.length_delimited()?;
                projected_nested_bytes = add_nested_bytes(projected_nested_bytes, payload.len())?;
                stylesheet = Some(preflight_reference(payload, nested_options, budget)?);
            },
            SHOW_SLIDE_NUMBERS_VISIBLE_FIELD => {
                mark_singular(
                    &mut seen,
                    field.number,
                    "KN.ShowArchive.slideNumbersVisible",
                )?;
                raw_settings.slide_numbers_visible = Some(require_canonical_bool(field.varint()?)?);
            },
            SHOW_RECORDING_FIELD => {
                mark_singular(&mut seen, field.number, "KN.ShowArchive.recording")?;
                let payload = field.length_delimited()?;
                projected_nested_bytes = add_nested_bytes(projected_nested_bytes, payload.len())?;
                recording = Some(preflight_reference(payload, nested_options, budget)?);
            },
            SHOW_LOOP_PRESENTATION_FIELD => {
                mark_singular(&mut seen, field.number, "KN.ShowArchive.loop_presentation")?;
                raw_settings.loop_presentation = Some(require_canonical_bool(field.varint()?)?);
            },
            SHOW_MODE_FIELD => {
                mark_singular(&mut seen, field.number, "KN.ShowArchive.mode")?;
                raw_settings.mode = Some(require_canonical_int32(field.varint()?)?);
            },
            SHOW_AUTOPLAY_TRANSITION_DELAY_FIELD => {
                mark_singular(
                    &mut seen,
                    field.number,
                    "KN.ShowArchive.autoplay_transition_delay",
                )?;
                raw_settings.autoplay_transition_delay =
                    Some(f64::from_bits(field.fixed64_bits()?));
            },
            SHOW_AUTOPLAY_BUILD_DELAY_FIELD => {
                mark_singular(
                    &mut seen,
                    field.number,
                    "KN.ShowArchive.autoplay_build_delay",
                )?;
                raw_settings.autoplay_build_delay = Some(f64::from_bits(field.fixed64_bits()?));
            },
            SHOW_IDLE_TIMER_ACTIVE_FIELD => {
                mark_singular(&mut seen, field.number, "KN.ShowArchive.idle_timer_active")?;
                raw_settings.idle_timer_active = Some(require_canonical_bool(field.varint()?)?);
            },
            SHOW_IDLE_TIMER_DELAY_FIELD => {
                mark_singular(&mut seen, field.number, "KN.ShowArchive.idle_timer_delay")?;
                raw_settings.idle_timer_delay = Some(f64::from_bits(field.fixed64_bits()?));
            },
            SHOW_SOUNDTRACK_FIELD => {
                mark_singular(&mut seen, field.number, "KN.ShowArchive.soundtrack")?;
                let payload = field.length_delimited()?;
                projected_nested_bytes = add_nested_bytes(projected_nested_bytes, payload.len())?;
                soundtrack = Some(preflight_reference(payload, nested_options, budget)?);
            },
            SHOW_AUTOMATICALLY_PLAYS_UPON_OPEN_FIELD => {
                mark_singular(
                    &mut seen,
                    field.number,
                    "KN.ShowArchive.automatically_plays_upon_open",
                )?;
                raw_settings.automatically_plays_upon_open =
                    Some(require_canonical_bool(field.varint()?)?);
            },
            SHOW_SLIDE_LIST_FIELD => {
                mark_singular(&mut seen, field.number, "KN.ShowArchive.slideList")?;
                has_slide_list = true;
                let payload = field.length_delimited()?;
                projected_nested_bytes = add_nested_bytes(projected_nested_bytes, payload.len())?;
                slide_list = Some(preflight_reference(payload, nested_options, budget)?);
            },
            _ => {},
        }
    }

    require_seen(seen, SHOW_THEME_FIELD, "KN.ShowArchive.theme")?;
    require_seen(seen, SHOW_SLIDE_TREE_FIELD, "KN.ShowArchive.slideTree")?;
    require_seen(seen, SHOW_SIZE_FIELD, "KN.ShowArchive.size")?;
    require_seen(seen, SHOW_STYLESHEET_FIELD, "KN.ShowArchive.stylesheet")?;
    let selected_slide_tree =
        slide_tree.ok_or_else(|| DecodeError::missing_required("KN.ShowArchive.slideTree"))?;
    let selected_size = size.ok_or_else(|| DecodeError::missing_required("KN.ShowArchive.size"))?;
    let (slide_count, has_deprecated_root_slide_node) =
        preflight_slide_tree(selected_slide_tree, nested_options, budget)?;
    Ok(ShowPreflight {
        slide_tree: selected_slide_tree,
        slide_count,
        projected_nested_bytes,
        size: selected_size,
        raw_settings,
        references: ShowReferences {
            ui_state,
            theme: theme.ok_or_else(|| DecodeError::missing_required("KN.ShowArchive.theme"))?,
            stylesheet: stylesheet
                .ok_or_else(|| DecodeError::missing_required("KN.ShowArchive.stylesheet"))?,
            recording,
            soundtrack,
            slide_list,
        },
        has_deprecated_root_slide_node,
        has_slide_list,
    })
}

fn preflight_slide_tree(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(usize, bool), DecodeError> {
    budget.charge_work(source.len())?;
    let reference_options = options.descend(budget)?;
    let mut root_seen = false;
    let mut slide_count = 0usize;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options.recursion_limit, budget)? {
        match field.number {
            SLIDE_TREE_ROOT_FIELD => {
                if root_seen {
                    return Err(DecodeError::duplicate_singular(
                        "KN.SlideTreeArchive.rootSlideNode",
                    ));
                }
                root_seen = true;
                preflight_reference(field.length_delimited()?, reference_options, budget)?;
            },
            SLIDE_TREE_SLIDES_FIELD => {
                preflight_reference(field.length_delimited()?, reference_options, budget)?;
                slide_count = slide_count.checked_add(1).ok_or_else(|| {
                    DecodeError::slide_reference_limit(usize::MAX, options.max_slide_references)
                })?;
                if slide_count > options.max_slide_references {
                    return Err(DecodeError::slide_reference_limit(
                        slide_count,
                        options.max_slide_references,
                    ));
                }
            },
            _ => {},
        }
    }
    Ok((slide_count, root_seen))
}

fn preflight_reference(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<RawReference, DecodeError> {
    budget.charge_work(source.len())?;
    let mut seen = 0u32;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options.recursion_limit, budget)? {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                mark_singular(&mut seen, field.number, "TSP.Reference.identifier")?;
                identifier = Some(field.varint()?);
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                mark_singular(&mut seen, field.number, "TSP.Reference.deprecated_type")?;
                deprecated_type = Some(require_canonical_int32(field.varint()?)?);
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                mark_singular(
                    &mut seen,
                    field.number,
                    "TSP.Reference.deprecated_is_external",
                )?;
                deprecated_is_external = Some(require_canonical_bool(field.varint()?)?);
            },
            _ => {},
        }
    }
    require_seen(seen, REFERENCE_IDENTIFIER_FIELD, "TSP.Reference.identifier")?;
    Ok(RawReference {
        identifier: identifier
            .ok_or_else(|| DecodeError::missing_required("TSP.Reference.identifier"))?,
        deprecated_type,
        deprecated_is_external,
    })
}

fn preflight_size(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<RawSize, DecodeError> {
    budget.charge_work(source.len())?;
    let mut seen = 0u32;
    let mut width = None;
    let mut height = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options.recursion_limit, budget)? {
        match field.number {
            SIZE_WIDTH_FIELD => {
                mark_singular(&mut seen, field.number, "TSP.Size.width")?;
                width = Some(f32::from_bits(field.fixed32_bits()?));
            },
            SIZE_HEIGHT_FIELD => {
                mark_singular(&mut seen, field.number, "TSP.Size.height")?;
                height = Some(f32::from_bits(field.fixed32_bits()?));
            },
            _ => {},
        }
    }
    require_seen(seen, SIZE_WIDTH_FIELD, "TSP.Size.width")?;
    require_seen(seen, SIZE_HEIGHT_FIELD, "TSP.Size.height")?;
    Ok(RawSize {
        width: width.ok_or_else(|| DecodeError::missing_required("TSP.Size.width"))?,
        height: height.ok_or_else(|| DecodeError::missing_required("TSP.Size.height"))?,
    })
}

fn force_show_projection(
    view: &projection::KeynoteShowArchiveLazyView<'_>,
) -> Result<(RawSize, ShowReferences), DecodeError> {
    let ui_state = view
        .ui_state
        .get()?
        .as_ref()
        .map(force_reference_projection)
        .transpose()?;
    let theme_view = view
        .theme
        .get()?
        .ok_or_else(|| DecodeError::missing_required("KN.ShowArchive.theme"))?;
    let theme = force_reference_projection(&theme_view)?;
    let size = view
        .size
        .get()?
        .ok_or_else(|| DecodeError::missing_required("KN.ShowArchive.size"))?;
    let raw_size = force_size_projection(&size)?;
    let stylesheet_view = view
        .stylesheet
        .get()?
        .ok_or_else(|| DecodeError::missing_required("KN.ShowArchive.stylesheet"))?;
    let stylesheet = force_reference_projection(&stylesheet_view)?;
    let recording = view
        .recording
        .get()?
        .as_ref()
        .map(force_reference_projection)
        .transpose()?;
    let soundtrack = view
        .soundtrack
        .get()?
        .as_ref()
        .map(force_reference_projection)
        .transpose()?;
    let slide_list = view
        .slide_list
        .get()?
        .as_ref()
        .map(force_reference_projection)
        .transpose()?;
    Ok((
        raw_size,
        ShowReferences {
            ui_state,
            theme,
            stylesheet,
            recording,
            soundtrack,
            slide_list,
        },
    ))
}

fn same_raw_settings(left: RawSettings, right: RawSettings) -> bool {
    left.slide_numbers_visible == right.slide_numbers_visible
        && left.loop_presentation == right.loop_presentation
        && left.mode == right.mode
        && left.autoplay_transition_delay.map(f64::to_bits)
            == right.autoplay_transition_delay.map(f64::to_bits)
        && left.autoplay_build_delay.map(f64::to_bits)
            == right.autoplay_build_delay.map(f64::to_bits)
        && left.idle_timer_active == right.idle_timer_active
        && left.idle_timer_delay.map(f64::to_bits) == right.idle_timer_delay.map(f64::to_bits)
        && left.automatically_plays_upon_open == right.automatically_plays_upon_open
}

fn add_nested_bytes(total: usize, amount: usize) -> Result<usize, DecodeError> {
    total
        .checked_add(amount)
        .ok_or_else(DecodeError::projection)
}

fn force_reference_projection(
    view: &projection::ReferenceLazyView<'_>,
) -> Result<RawReference, DecodeError> {
    if !view.has_identifier() {
        return Err(DecodeError::missing_required("TSP.Reference.identifier"));
    }
    Ok(RawReference {
        identifier: view.identifier,
        deprecated_type: view.deprecated_type,
        deprecated_is_external: view.deprecated_is_external,
    })
}

fn force_size_projection(view: &projection::SizeLazyView<'_>) -> Result<RawSize, DecodeError> {
    if !view.has_width() {
        return Err(DecodeError::missing_required("TSP.Size.width"));
    }
    if !view.has_height() {
        return Err(DecodeError::missing_required("TSP.Size.height"));
    }
    Ok(RawSize {
        width: view.width,
        height: view.height,
    })
}

fn project_slide_tree(
    source: &[u8],
    options: DecodeOptions,
    expected_slide_count: usize,
    output: &mut Vec<u64>,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.charge_work(source.len())?;
    let reference_options = options.descend(budget)?;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options.recursion_limit, budget)? {
        if field.number != SLIDE_TREE_ROOT_FIELD && field.number != SLIDE_TREE_SLIDES_FIELD {
            continue;
        }
        let payload = field.length_delimited()?;
        let strict = preflight_reference(payload, reference_options, budget)?;
        budget.charge_work(payload.len())?;
        let projected_view: projection::ReferenceLazyView<'_> =
            reference_options.buffa().decode_lazy_view(payload)?;
        let projected_reference = force_reference_projection(&projected_view)?;
        if projected_reference != strict {
            return Err(DecodeError::projection());
        }
        if field.number == SLIDE_TREE_SLIDES_FIELD {
            output.push(projected_reference.identifier);
        }
    }
    if output.len() != expected_slide_count {
        return Err(DecodeError::projection());
    }
    Ok(())
}
