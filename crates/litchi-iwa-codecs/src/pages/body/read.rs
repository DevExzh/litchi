use super::{
    BOUNDARY_CHARACTER_INDEX_FIELD, BOUNDARY_SECTION_FIELD, DOCUMENT_BODY_STORAGE_FIELD,
    DOCUMENT_DRAWABLES_ZORDER_FIELD, DOCUMENT_FLOATING_DRAWABLES_FIELD,
    DOCUMENT_INITIAL_SECTION_FIELD, DOCUMENT_LANGUAGE_FIELD, DOCUMENT_LEFT_MARGIN_FIELD,
    DOCUMENT_PAGE_TEMPLATES_FIELD, DOCUMENT_SUPER_FIELD, DOCUMENT_SUPER_SUPER_FIELD,
    DOCUMENT_THEME_FIELD, DecodeError, DecodeOptions, DocumentBodySnapshot, DocumentRootSnapshot,
    MAX_RECURSION_LIMIT, NonZeroU64, REFERENCE_DEPRECATED_EXTERNAL_FIELD,
    REFERENCE_DEPRECATED_TYPE_FIELD, REFERENCE_IDENTIFIER_FIELD, ReferenceSnapshot,
    SectionBoundarySnapshot, decode_int32, next_strict_field, require_canonical_bool,
    require_canonical_int32,
};
use litchi_iwa_protos::buffa_pages_body_generated::LitchiIwaProjection as projection;

/// Decode the body-storage and initial-section references from one Pages root.
///
/// The required field-15 base envelope is checked for unique canonical outer
/// framing but its nested payload is deliberately never decoded. Each present
/// reference is strictly preflighted before its singular Buffa lazy `.get()`
/// is forced exactly once.
pub fn decode_document_body(
    source: &[u8],
    options: DecodeOptions,
) -> Result<DocumentBodySnapshot, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    let strict = preflight_document(source, options, &mut budget)?;
    let view: projection::PagesDocumentBodyArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    let body_storage_view = view.body_storage.get()?;
    let initial_section_view = view.initial_section.get()?;
    let projected = DocumentBodySnapshot {
        body_storage: body_storage_view
            .as_ref()
            .map(project_reference)
            .transpose()?,
        initial_section: initial_section_view
            .as_ref()
            .map(project_reference)
            .transpose()?,
    };
    if projected != strict {
        return Err(DecodeError::projection());
    }
    Ok(strict)
}

/// Decode the focused Pages document-root facts.
//
// A complete strict source pass runs before the hidden Buffa lazy view is
// constructed. The view is used only for the already-selected scalar
// `left_margin`; each singular root reference is forced through the shared
// borrowed `TSP.Reference` view. The TSA super envelope is checked for its
// required nested TSK archive and its language is borrowed directly from the
// source. Repeated page templates remain deferred to
// [`DocumentRootSnapshot::page_templates`].
pub fn decode_document_root<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<DocumentRootSnapshot<'source>, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    let strict = preflight_root(source, options, &mut budget)?;
    let view: projection::PagesDocumentBodyArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    if view.left_margin != strict.left_margin {
        return Err(DecodeError::projection());
    }
    for reference in [
        strict.floating_drawables,
        strict.theme,
        strict.drawables_zorder,
    ]
    .into_iter()
    .flatten()
    {
        cross_check_reference(reference.raw, reference.snapshot, options)?;
    }
    Ok(DocumentRootSnapshot {
        source,
        options,
        floating_drawables: strict
            .floating_drawables
            .map(|reference| reference.snapshot),
        theme: strict.theme.map(|reference| reference.snapshot),
        drawables_zorder: strict.drawables_zorder.map(|reference| reference.snapshot),
        page_template_count: strict.page_template_count,
        left_margin: strict.left_margin,
        document_language: strict.document_language,
    })
}

/// Decode one streamed `TSWP.ObjectAttributeTable.ObjectAttribute` entry.
///
/// The entry is decoded independently so an enclosing repeated section table
/// never enters generated Buffa code or allocates an input-width collection.
pub fn decode_section_boundary(
    source: &[u8],
    options: DecodeOptions,
) -> Result<SectionBoundarySnapshot, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    let strict = preflight_boundary(source, options, &mut budget)?;
    let view: projection::PagesSectionBoundaryEntryLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    if !view.has_character_index() {
        return Err(DecodeError::missing_required(
            "TSWP.ObjectAttributeTable.ObjectAttribute.character_index",
        ));
    }
    let section_view = view.section.get()?;
    let projected = SectionBoundarySnapshot {
        character_index: view.character_index,
        section: section_view.as_ref().map(project_reference).transpose()?,
    };
    if projected != strict {
        return Err(DecodeError::projection());
    }
    Ok(strict)
}

fn validate_decode_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    let max_buffa_message_bytes = usize::try_from(buffa::MAX_MESSAGE_BYTES)
        .map_err(|_conversion| buffa::DecodeError::MessageTooLarge)?;
    if options.max_message_bytes > max_buffa_message_bytes
        || source.len() > options.max_message_bytes
    {
        return Err(buffa::DecodeError::MessageTooLarge.into());
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION_LIMIT {
        return Err(DecodeError::recursion_limit());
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

#[derive(Debug, Clone, Copy)]
struct RootReference<'source> {
    raw: &'source [u8],
    snapshot: ReferenceSnapshot,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct StrictRoot<'source> {
    pub(super) floating_drawables: Option<RootReference<'source>>,
    pub(super) theme: Option<RootReference<'source>>,
    pub(super) drawables_zorder: Option<RootReference<'source>>,
    pub(super) page_template_count: usize,
    pub(super) left_margin: Option<f32>,
    pub(super) document_language: Option<&'source str>,
}

fn preflight_root<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<StrictRoot<'source>, DecodeError> {
    budget.charge_message(source.len())?;
    let nested_options = options.descend()?;
    let mut floating_drawables = None;
    let mut theme = None;
    let mut drawables_zorder = None;
    let mut page_template_count = 0usize;
    let mut left_margin = None;
    let mut document_language = None;
    let mut saw_super = false;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options, budget)? {
        match field.number {
            DOCUMENT_FLOATING_DRAWABLES_FIELD => {
                if floating_drawables.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TP.DocumentArchive.floating_drawables",
                    ));
                }
                let raw = field.length_delimited()?;
                let snapshot = preflight_reference(raw, nested_options, budget)?;
                floating_drawables = Some(RootReference { raw, snapshot });
            },
            DOCUMENT_THEME_FIELD => {
                if theme.is_some() {
                    return Err(DecodeError::duplicate_singular("TP.DocumentArchive.theme"));
                }
                let raw = field.length_delimited()?;
                let snapshot = preflight_reference(raw, nested_options, budget)?;
                theme = Some(RootReference { raw, snapshot });
            },
            DOCUMENT_DRAWABLES_ZORDER_FIELD => {
                if drawables_zorder.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TP.DocumentArchive.drawables_zorder",
                    ));
                }
                let raw = field.length_delimited()?;
                let snapshot = preflight_reference(raw, nested_options, budget)?;
                drawables_zorder = Some(RootReference { raw, snapshot });
            },
            DOCUMENT_LEFT_MARGIN_FIELD => {
                if left_margin.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TP.DocumentArchive.left_margin",
                    ));
                }
                left_margin = Some(field.fixed32()?);
            },
            DOCUMENT_PAGE_TEMPLATES_FIELD => {
                page_template_count = page_template_count
                    .checked_add(1)
                    .ok_or_else(|| DecodeError::field_limit(usize::MAX, options.max_fields))?;
                let raw = field.length_delimited()?;
                let _snapshot = preflight_reference(raw, nested_options, budget)?;
            },
            DOCUMENT_SUPER_FIELD => {
                if saw_super {
                    return Err(DecodeError::duplicate_singular("TP.DocumentArchive.super"));
                }
                saw_super = true;
                document_language =
                    preflight_tsa_document(field.length_delimited()?, nested_options, budget)?;
            },
            _ => {},
        }
    }
    if !saw_super {
        return Err(DecodeError::missing_required("TP.DocumentArchive.super"));
    }
    Ok(StrictRoot {
        floating_drawables,
        theme,
        drawables_zorder,
        page_template_count,
        left_margin,
        document_language,
    })
}

fn preflight_tsa_document<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<Option<&'source str>, DecodeError> {
    budget.charge_message(source.len())?;
    let mut saw_super = false;
    let mut language = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options, budget)? {
        match field.number {
            DOCUMENT_SUPER_SUPER_FIELD => {
                if saw_super {
                    return Err(DecodeError::duplicate_singular("TSA.DocumentArchive.super"));
                }
                saw_super = true;
                // TSK.DocumentArchive contains only optional fields. Its
                // payload is deliberately opaque at this boundary.
                let _opaque_tsk_document = field.length_delimited()?;
            },
            DOCUMENT_LANGUAGE_FIELD => {
                if language.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSA.DocumentArchive.document_language",
                    ));
                }
                let bytes = field.length_delimited()?;
                language =
                    Some(std::str::from_utf8(bytes).map_err(|_| buffa::DecodeError::InvalidUtf8)?);
            },
            _ => {},
        }
    }
    if !saw_super {
        return Err(DecodeError::missing_required("TSA.DocumentArchive.super"));
    }
    Ok(language)
}

fn preflight_document(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<DocumentBodySnapshot, DecodeError> {
    budget.charge_message(source.len())?;
    let nested_options = options.descend()?;
    let mut body_storage = None;
    let mut initial_section = None;
    let mut saw_super = false;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options, budget)? {
        match field.number {
            DOCUMENT_BODY_STORAGE_FIELD => {
                if body_storage.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TP.DocumentArchive.body_storage",
                    ));
                }
                body_storage = Some(preflight_reference(
                    field.length_delimited()?,
                    nested_options,
                    budget,
                )?);
            },
            DOCUMENT_INITIAL_SECTION_FIELD => {
                if initial_section.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TP.DocumentArchive.section",
                    ));
                }
                initial_section = Some(preflight_reference(
                    field.length_delimited()?,
                    nested_options,
                    budget,
                )?);
            },
            DOCUMENT_SUPER_FIELD => {
                if saw_super {
                    return Err(DecodeError::duplicate_singular("TP.DocumentArchive.super"));
                }
                saw_super = true;
                let _opaque_super = field.length_delimited()?;
            },
            _ => {},
        }
    }
    if !saw_super {
        return Err(DecodeError::missing_required("TP.DocumentArchive.super"));
    }
    Ok(DocumentBodySnapshot {
        body_storage,
        initial_section,
    })
}

fn preflight_boundary(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<SectionBoundarySnapshot, DecodeError> {
    budget.charge_message(source.len())?;
    let nested_options = options.descend()?;
    let mut character_index = None;
    let mut section = None;
    let mut saw_section = false;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options, budget)? {
        match field.number {
            BOUNDARY_CHARACTER_INDEX_FIELD => {
                if character_index.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSWP.ObjectAttributeTable.ObjectAttribute.character_index",
                    ));
                }
                character_index = Some(u32::try_from(field.varint()?).map_err(|_conversion| {
                    DecodeError::noncanonical("uint32 scalar exceeds u32")
                })?);
            },
            BOUNDARY_SECTION_FIELD => {
                if saw_section {
                    return Err(DecodeError::duplicate_singular(
                        "TSWP.ObjectAttributeTable.ObjectAttribute.object",
                    ));
                }
                saw_section = true;
                section = Some(preflight_reference(
                    field.length_delimited()?,
                    nested_options,
                    budget,
                )?);
            },
            _ => {},
        }
    }
    Ok(SectionBoundarySnapshot {
        character_index: character_index.ok_or_else(|| {
            DecodeError::missing_required(
                "TSWP.ObjectAttributeTable.ObjectAttribute.character_index",
            )
        })?,
        section,
    })
}

pub(super) fn preflight_reference(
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
                identifier = NonZeroU64::new(field.varint()?)
                    .ok_or_else(|| DecodeError::zero_identifier("TSP.Reference.identifier"))
                    .map(Some)?;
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

pub(super) fn cross_check_reference(
    source: &[u8],
    strict: ReferenceSnapshot,
    options: DecodeOptions,
) -> Result<ReferenceSnapshot, DecodeError> {
    let view: projection::ReferenceLazyView<'_> = options.buffa().decode_lazy_view(source)?;
    let projected = project_reference(&view)?;
    if projected != strict {
        return Err(DecodeError::projection());
    }
    Ok(projected)
}

fn project_reference(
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
