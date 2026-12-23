use super::{
    DecodeError, DecodeOptions, MAX_RECURSION_LIMIT, NOTE_STORAGE_FIELD, NonZeroU64,
    NoteOwnerSnapshot, REFERENCE_DEPRECATED_EXTERNAL_FIELD, REFERENCE_DEPRECATED_TYPE_FIELD,
    REFERENCE_IDENTIFIER_FIELD, ReferenceSnapshot, SLIDE_BODY_PLACEHOLDER_FIELD,
    SLIDE_IN_DOCUMENT_FIELD, SLIDE_NAME_FIELD, SLIDE_NOTE_FIELD, SLIDE_NUMBER_PLACEHOLDER_FIELD,
    SLIDE_STYLE_FIELD, SLIDE_TITLE_PLACEHOLDER_FIELD, SLIDE_TRANSITION_FIELD,
    SlideNotesOwnerSnapshot, TRANSITION_ATTRIBUTES_FIELD, WireResourceLimit, decode_int32,
    next_strict_field, require_canonical_bool, require_canonical_int32,
};
use litchi_iwa_protos::buffa_keynote_speaker_notes_generated::LitchiIwaProjection as projection;

/// Decode slide speaker-note ownership from one complete `KN.SlideArchive`.
///
/// Strict preflight proves the required slide envelope and every selected
/// nested reference before Buffa's deferred values are forced. The returned
/// name borrows `source`; no generated value or preservation state escapes.
pub fn decode_slide_notes_owner<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<SlideNotesOwnerSnapshot<'source>, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    let strict = preflight_slide(source, options, &mut budget)
        .map_err(|error| error.with_recursion_limit_context(options.recursion_limit))?;
    let view: projection::SlideArchiveLazyView<'source> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    let projected = force_slide_projection(&view)
        .map_err(|error| error.with_recursion_limit_context(options.recursion_limit))?;
    if projected != strict {
        return Err(DecodeError::projection());
    }
    Ok(strict)
}

/// Decode the required storage edge from one complete `KN.NoteArchive`.
pub fn decode_note_owner(
    source: &[u8],
    options: DecodeOptions,
) -> Result<NoteOwnerSnapshot, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    let strict = preflight_note(source, options, &mut budget)
        .map_err(|error| error.with_recursion_limit_context(options.recursion_limit))?;
    let view: projection::NoteArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    let projected = force_note_projection(&view)
        .map_err(|error| error.with_recursion_limit_context(options.recursion_limit))?;
    if projected != strict {
        return Err(DecodeError::projection());
    }
    Ok(strict)
}

/// Decode only the optional slide-to-note object identifier.
///
/// This generated-free convenience retains the complete strict slide-envelope
/// validation performed by [`decode_slide_notes_owner`].
pub fn decode_slide_note_reference(
    source: &[u8],
    options: DecodeOptions,
) -> Result<Option<u64>, DecodeError> {
    Ok(decode_slide_notes_owner(source, options)?
        .note()
        .map(|reference| reference.identifier().get()))
}

/// Decode only the required note-to-storage object identifier.
///
/// The identifier is proven non-zero by strict preflight before conversion to
/// the compatibility scalar returned to the format-owned package adapter.
pub fn decode_note_storage_reference(
    source: &[u8],
    options: DecodeOptions,
) -> Result<u64, DecodeError> {
    Ok(decode_note_owner(source, options)?
        .contained_storage()
        .identifier()
        .get())
}

fn validate_decode_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    let max_buffa_message_bytes =
        usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_conversion| {
            DecodeError::wire_resource_limit_error(WireResourceLimit::Bytes {
                observed: None,
                maximum: None,
            })
        })?;
    if options.max_message_bytes > max_buffa_message_bytes {
        return Err(DecodeError::wire_resource_limit_error(
            WireResourceLimit::Bytes {
                observed: None,
                maximum: Some(max_buffa_message_bytes),
            },
        ));
    }
    if source.len() > options.max_message_bytes {
        return Err(DecodeError::wire_resource_limit_error(
            WireResourceLimit::Bytes {
                observed: Some(source.len()),
                maximum: Some(options.max_message_bytes),
            },
        ));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION_LIMIT {
        return Err(DecodeError::wire_resource_limit_error(
            WireResourceLimit::Nesting {
                observed: Some(options.recursion_limit),
                maximum: Some(MAX_RECURSION_LIMIT),
            },
        ));
    }
    Ok(())
}

#[derive(Debug)]
pub(super) struct Budget {
    fields: usize,
    work_bytes: usize,
    pub(super) max_fields: usize,
    pub(super) max_work_bytes: usize,
}

impl Budget {
    pub(super) const fn new(options: DecodeOptions) -> Self {
        Self {
            fields: 0,
            work_bytes: 0,
            max_fields: options.max_fields,
            max_work_bytes: options.max_work_bytes,
        }
    }

    pub(super) fn charge_field(&mut self) -> Result<(), DecodeError> {
        let observed = self.fields.saturating_add(1);
        if observed > self.max_fields {
            return Err(DecodeError::field_limit(observed, self.max_fields));
        }
        self.fields = observed;
        Ok(())
    }

    fn charge_message(&mut self, bytes: usize) -> Result<(), DecodeError> {
        let strict_and_projection = bytes.saturating_mul(2);
        let observed = self.work_bytes.saturating_add(strict_and_projection);
        if observed > self.max_work_bytes {
            return Err(DecodeError::work_limit(observed, self.max_work_bytes));
        }
        self.work_bytes = observed;
        Ok(())
    }
}

fn preflight_slide<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<SlideNotesOwnerSnapshot<'source>, DecodeError> {
    budget.charge_message(source.len())?;
    let nested = options.descend()?;
    let mut style = None;
    let mut saw_transition = false;
    let mut title_placeholder = None;
    let mut body_placeholder = None;
    let mut name = None;
    let mut in_document = None;
    let mut slide_number_placeholder = None;
    let mut note = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options, budget)? {
        match field.number {
            SLIDE_STYLE_FIELD => {
                if style.is_some() {
                    return Err(DecodeError::duplicate_singular("KN.SlideArchive.style"));
                }
                style = Some(preflight_reference(
                    field.length_delimited()?,
                    nested,
                    budget,
                )?);
            },
            SLIDE_TRANSITION_FIELD => {
                if saw_transition {
                    return Err(DecodeError::duplicate_singular(
                        "KN.SlideArchive.transition",
                    ));
                }
                saw_transition = true;
                preflight_transition(field.length_delimited()?, nested, budget)?;
            },
            SLIDE_TITLE_PLACEHOLDER_FIELD => {
                if title_placeholder.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "KN.SlideArchive.titlePlaceholder",
                    ));
                }
                title_placeholder = Some(preflight_reference(
                    field.length_delimited()?,
                    nested,
                    budget,
                )?);
            },
            SLIDE_BODY_PLACEHOLDER_FIELD => {
                if body_placeholder.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "KN.SlideArchive.bodyPlaceholder",
                    ));
                }
                body_placeholder = Some(preflight_reference(
                    field.length_delimited()?,
                    nested,
                    budget,
                )?);
            },
            SLIDE_NAME_FIELD => {
                if name.is_some() {
                    return Err(DecodeError::duplicate_singular("KN.SlideArchive.name"));
                }
                name = Some(
                    std::str::from_utf8(field.length_delimited()?)
                        .map_err(|_error| DecodeError::invalid_utf8("KN.SlideArchive.name"))?,
                );
            },
            SLIDE_IN_DOCUMENT_FIELD => {
                if in_document.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "KN.SlideArchive.inDocument",
                    ));
                }
                in_document = Some(require_canonical_bool(field.varint()?)?);
            },
            SLIDE_NUMBER_PLACEHOLDER_FIELD => {
                if slide_number_placeholder.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "KN.SlideArchive.slideNumberPlaceholder",
                    ));
                }
                slide_number_placeholder = Some(preflight_reference(
                    field.length_delimited()?,
                    nested,
                    budget,
                )?);
            },
            SLIDE_NOTE_FIELD => {
                if note.is_some() {
                    return Err(DecodeError::duplicate_singular("KN.SlideArchive.note"));
                }
                note = Some(preflight_reference(
                    field.length_delimited()?,
                    nested,
                    budget,
                )?);
            },
            _ => {},
        }
    }
    if !saw_transition {
        return Err(DecodeError::missing_required("KN.SlideArchive.transition"));
    }
    Ok(SlideNotesOwnerSnapshot {
        style: style.ok_or_else(|| DecodeError::missing_required("KN.SlideArchive.style"))?,
        title_placeholder,
        body_placeholder,
        name,
        in_document: in_document
            .ok_or_else(|| DecodeError::missing_required("KN.SlideArchive.inDocument"))?,
        slide_number_placeholder,
        note,
    })
}

fn preflight_transition(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.charge_message(source.len())?;
    let nested = options.descend()?;
    let mut saw_attributes = false;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options, budget)? {
        if field.number != TRANSITION_ATTRIBUTES_FIELD {
            continue;
        }
        if saw_attributes {
            return Err(DecodeError::duplicate_singular(
                "KN.TransitionArchive.attributes",
            ));
        }
        saw_attributes = true;
        preflight_opaque_message(field.length_delimited()?, nested, budget)?;
    }
    if !saw_attributes {
        return Err(DecodeError::missing_required(
            "KN.TransitionArchive.attributes",
        ));
    }
    Ok(())
}

fn preflight_opaque_message(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.charge_message(source.len())?;
    let mut remaining = source;
    while next_strict_field(&mut remaining, options, budget)?.is_some() {}
    Ok(())
}

fn preflight_note(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<NoteOwnerSnapshot, DecodeError> {
    budget.charge_message(source.len())?;
    let nested = options.descend()?;
    let mut contained_storage = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options, budget)? {
        if field.number != NOTE_STORAGE_FIELD {
            continue;
        }
        if contained_storage.is_some() {
            return Err(DecodeError::duplicate_singular(
                "KN.NoteArchive.containedStorage",
            ));
        }
        contained_storage = Some(preflight_reference(
            field.length_delimited()?,
            nested,
            budget,
        )?);
    }
    Ok(NoteOwnerSnapshot {
        contained_storage: contained_storage
            .ok_or_else(|| DecodeError::missing_required("KN.NoteArchive.containedStorage"))?,
    })
}

fn preflight_reference(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ReferenceSnapshot, DecodeError> {
    budget.charge_message(source.len())?;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options, budget)? {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                if identifier.is_some() {
                    return Err(DecodeError::duplicate_singular("TSP.Reference.identifier"));
                }
                identifier = Some(
                    NonZeroU64::new(field.varint()?)
                        .ok_or_else(|| DecodeError::zero_identifier("TSP.Reference.identifier"))?,
                );
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                if deprecated_type.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSP.Reference.deprecated_type",
                    ));
                }
                deprecated_type = Some(decode_int32(require_canonical_int32(field.varint()?)?));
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

fn force_slide_projection<'source>(
    view: &projection::SlideArchiveLazyView<'source>,
) -> Result<SlideNotesOwnerSnapshot<'source>, DecodeError> {
    let style_view = view
        .style
        .get()?
        .ok_or_else(|| DecodeError::missing_required("KN.SlideArchive.style"))?;
    let style = force_reference_projection(&style_view)?;
    let transition = view
        .transition
        .get()?
        .ok_or_else(|| DecodeError::missing_required("KN.SlideArchive.transition"))?;
    let _attributes = transition
        .attributes
        .get()?
        .ok_or_else(|| DecodeError::missing_required("KN.TransitionArchive.attributes"))?;
    if !view.has_in_document() {
        return Err(DecodeError::missing_required("KN.SlideArchive.inDocument"));
    }
    let note = view
        .note
        .get()?
        .map(|note| force_reference_projection(&note))
        .transpose()?;
    let title_placeholder = view
        .title_placeholder
        .get()?
        .map(|reference| force_reference_projection(&reference))
        .transpose()?;
    let body_placeholder = view
        .body_placeholder
        .get()?
        .map(|reference| force_reference_projection(&reference))
        .transpose()?;
    let slide_number_placeholder = view
        .slide_number_placeholder
        .get()?
        .map(|reference| force_reference_projection(&reference))
        .transpose()?;
    Ok(SlideNotesOwnerSnapshot {
        style,
        title_placeholder,
        body_placeholder,
        name: view.name,
        in_document: view.in_document,
        slide_number_placeholder,
        note,
    })
}

fn force_note_projection(
    view: &projection::NoteArchiveLazyView<'_>,
) -> Result<NoteOwnerSnapshot, DecodeError> {
    let contained_storage = view
        .contained_storage
        .get()?
        .ok_or_else(|| DecodeError::missing_required("KN.NoteArchive.containedStorage"))?;
    Ok(NoteOwnerSnapshot {
        contained_storage: force_reference_projection(&contained_storage)?,
    })
}

fn force_reference_projection(
    view: &projection::ReferenceLazyView<'_>,
) -> Result<ReferenceSnapshot, DecodeError> {
    if !view.has_identifier() {
        return Err(DecodeError::missing_required("TSP.Reference.identifier"));
    }
    Ok(ReferenceSnapshot {
        identifier: NonZeroU64::new(view.identifier)
            .ok_or_else(|| DecodeError::zero_identifier("TSP.Reference.identifier"))?,
        deprecated_type: view.deprecated_type,
        deprecated_is_external: view.deprecated_is_external,
    })
}
