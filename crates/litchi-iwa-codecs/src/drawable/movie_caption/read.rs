use super::{
    CAPTION_INFO_KIND_FIELD, CAPTION_INFO_PLACEMENT_FIELD, CAPTION_INFO_SUPER_FIELD,
    CaptionInfoSnapshot, DRAWABLE_PARENT_FIELD, DecodeError, DecodeOptions, MAX_RECURSION_LIMIT,
    REFERENCE_IDENTIFIER_FIELD, SHAPE_INFO_DEPRECATED_STORAGE_FIELD, SHAPE_INFO_IS_TEXT_BOX_FIELD,
    SHAPE_INFO_OWNED_STORAGE_FIELD, SHAPE_INFO_SUPER_FIELD, SHAPE_STYLE_FIELD, SHAPE_SUPER_FIELD,
    decode_int32, next_strict_field, require_canonical_bool, require_canonical_int32,
};
use litchi_iwa_protos::buffa_pages_movie_caption_generated::LitchiIwaProjection as projection;

/// Decode the bounded Pages movie caption-info metadata projection.
pub fn decode_caption_info(
    source: &[u8],
    options: DecodeOptions,
) -> Result<CaptionInfoSnapshot, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    decode_caption_info_with_budget(source, options, &mut budget)
}

/// Decode one caption-info payload while charging an existing aggregate
/// budget. Rewrites use this entry point for both their source and candidate
/// readback passes so a work/field ceiling covers the complete transaction.
pub(super) fn decode_caption_info_with_budget(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<CaptionInfoSnapshot, DecodeError> {
    let strict = preflight_caption_info(source, options, budget)?;
    let view: projection::CaptionInfoArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    let projected = force_caption_info_projection(&view)?;
    if projected != strict {
        return Err(DecodeError::projection());
    }
    Ok(force_snapshot(strict))
}

pub(super) fn validate_decode_input(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let max_buffa_message_bytes = usize::try_from(buffa::MAX_MESSAGE_BYTES)
        .map_err(|_conversion| DecodeError::message_byte_limit(options.max_message_bytes, 0))?;
    if options.max_message_bytes > max_buffa_message_bytes {
        return Err(DecodeError::message_byte_limit(
            options.max_message_bytes,
            max_buffa_message_bytes,
        ));
    }
    if source.len() > options.max_message_bytes {
        return Err(DecodeError::message_byte_limit(
            source.len(),
            options.max_message_bytes,
        ));
    }
    if options.recursion_limit == 0 {
        return Err(DecodeError::recursion_limit(1, 0));
    }
    if options.recursion_limit > MAX_RECURSION_LIMIT {
        return Err(DecodeError::recursion_limit(
            options.recursion_limit,
            MAX_RECURSION_LIMIT,
        ));
    }
    Ok(())
}

#[derive(Debug)]
pub(super) struct Budget {
    fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_fields: usize,
    pub(super) max_work_bytes: usize,
    max_recursion_limit: u32,
}

impl Budget {
    pub(super) const fn new(options: DecodeOptions) -> Self {
        Self {
            fields: 0,
            work_bytes: 0,
            max_fields: options.max_fields,
            max_work_bytes: options.max_work_bytes,
            max_recursion_limit: options.initial_recursion_limit,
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

    pub(super) fn charge_message(&mut self, bytes: usize) -> Result<(), DecodeError> {
        let observed = self.work_bytes.saturating_add(bytes.saturating_mul(2));
        if observed > self.max_work_bytes {
            return Err(DecodeError::work_limit(observed, self.max_work_bytes));
        }
        self.work_bytes = observed;
        Ok(())
    }

    pub(super) const fn recursion_limit_exceeded(&self) -> DecodeError {
        DecodeError::recursion_limit(
            self.max_recursion_limit.saturating_add(1),
            self.max_recursion_limit,
        )
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct ReferenceSnapshot {
    identifier: u64,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct StrictCaptionInfo {
    parent: ReferenceSnapshot,
    deprecated_storage: Option<ReferenceSnapshot>,
    owned_storage: Option<ReferenceSnapshot>,
    pub(super) is_text_box: Option<bool>,
    style: Option<ReferenceSnapshot>,
    placement: Option<ReferenceSnapshot>,
    pub(super) child_info_kind: Option<i32>,
}

fn preflight_caption_info(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<StrictCaptionInfo, DecodeError> {
    budget.charge_message(source.len())?;
    let nested = options.descend(budget)?;
    let mut super_info = None;
    let mut placement = None;
    let mut child_info_kind = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options.recursion_limit, budget)? {
        match field.number {
            CAPTION_INFO_SUPER_FIELD => {
                if super_info.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSA.CaptionInfoArchive.super",
                    ));
                }
                super_info = Some(preflight_shape_info(
                    field.length_delimited()?,
                    nested,
                    budget,
                )?);
            },
            CAPTION_INFO_PLACEMENT_FIELD => {
                if placement.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSA.CaptionInfoArchive.placement",
                    ));
                }
                placement = Some(preflight_reference(
                    field.length_delimited()?,
                    nested,
                    budget,
                )?);
            },
            CAPTION_INFO_KIND_FIELD => {
                if child_info_kind.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSA.CaptionInfoArchive.childInfoKind",
                    ));
                }
                child_info_kind = Some(decode_int32(require_canonical_int32(field.varint()?)?));
            },
            _ => {},
        }
    }
    let super_info =
        super_info.ok_or_else(|| DecodeError::missing_required("TSA.CaptionInfoArchive.super"))?;
    Ok(StrictCaptionInfo {
        parent: super_info.parent,
        deprecated_storage: super_info.deprecated_storage,
        owned_storage: super_info.owned_storage,
        is_text_box: super_info.is_text_box,
        style: super_info.style,
        placement,
        child_info_kind,
    })
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct StrictShapeInfo {
    parent: ReferenceSnapshot,
    deprecated_storage: Option<ReferenceSnapshot>,
    owned_storage: Option<ReferenceSnapshot>,
    is_text_box: Option<bool>,
    style: Option<ReferenceSnapshot>,
}

fn preflight_shape_info(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<StrictShapeInfo, DecodeError> {
    budget.charge_message(source.len())?;
    let nested = options.descend(budget)?;
    let mut shape = None;
    let mut deprecated_storage = None;
    let mut owned_storage = None;
    let mut is_text_box = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options.recursion_limit, budget)? {
        match field.number {
            SHAPE_INFO_SUPER_FIELD => {
                if shape.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSWP.ShapeInfoArchive.super",
                    ));
                }
                shape = Some(preflight_shape(field.length_delimited()?, nested, budget)?);
            },
            SHAPE_INFO_DEPRECATED_STORAGE_FIELD => {
                if deprecated_storage.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSWP.ShapeInfoArchive.deprecated_storage",
                    ));
                }
                deprecated_storage = Some(preflight_reference(
                    field.length_delimited()?,
                    nested,
                    budget,
                )?);
            },
            SHAPE_INFO_OWNED_STORAGE_FIELD => {
                if owned_storage.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSWP.ShapeInfoArchive.owned_storage",
                    ));
                }
                owned_storage = Some(preflight_reference(
                    field.length_delimited()?,
                    nested,
                    budget,
                )?);
            },
            SHAPE_INFO_IS_TEXT_BOX_FIELD => {
                if is_text_box.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSWP.ShapeInfoArchive.is_text_box",
                    ));
                }
                is_text_box = Some(require_canonical_bool(field.varint()?)?);
            },
            _ => {},
        }
    }
    let shape =
        shape.ok_or_else(|| DecodeError::missing_required("TSWP.ShapeInfoArchive.super"))?;
    Ok(StrictShapeInfo {
        parent: shape.parent,
        deprecated_storage,
        owned_storage,
        is_text_box,
        style: shape.style,
    })
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct StrictShape {
    parent: ReferenceSnapshot,
    style: Option<ReferenceSnapshot>,
}

fn preflight_shape(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<StrictShape, DecodeError> {
    budget.charge_message(source.len())?;
    let nested = options.descend(budget)?;
    let mut drawable = None;
    let mut style = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options.recursion_limit, budget)? {
        match field.number {
            SHAPE_SUPER_FIELD => {
                if drawable.is_some() {
                    return Err(DecodeError::duplicate_singular("TSD.ShapeArchive.super"));
                }
                drawable = Some(preflight_drawable(
                    field.length_delimited()?,
                    nested,
                    budget,
                )?);
            },
            SHAPE_STYLE_FIELD => {
                if style.is_some() {
                    return Err(DecodeError::duplicate_singular("TSD.ShapeArchive.style"));
                }
                style = Some(preflight_reference(
                    field.length_delimited()?,
                    nested,
                    budget,
                )?);
            },
            _ => {},
        }
    }
    let parent = drawable.ok_or_else(|| DecodeError::missing_required("TSD.ShapeArchive.super"))?;
    Ok(StrictShape { parent, style })
}

fn preflight_drawable(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ReferenceSnapshot, DecodeError> {
    budget.charge_message(source.len())?;
    let nested = options.descend(budget)?;
    let mut parent = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options.recursion_limit, budget)? {
        if field.number != DRAWABLE_PARENT_FIELD {
            continue;
        }
        if parent.is_some() {
            return Err(DecodeError::duplicate_singular(
                "TSD.DrawableArchive.parent",
            ));
        }
        parent = Some(preflight_reference(
            field.length_delimited()?,
            nested,
            budget,
        )?);
    }
    parent.ok_or_else(|| DecodeError::missing_required("TSD.DrawableArchive.parent"))
}

fn preflight_reference(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ReferenceSnapshot, DecodeError> {
    budget.charge_message(source.len())?;
    let mut identifier = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options.recursion_limit, budget)? {
        if field.number != REFERENCE_IDENTIFIER_FIELD {
            continue;
        }
        if identifier.is_some() {
            return Err(DecodeError::duplicate_singular("TSP.Reference.identifier"));
        }
        identifier = Some(field.varint()?);
    }
    Ok(ReferenceSnapshot {
        identifier: identifier
            .ok_or_else(|| DecodeError::missing_required("TSP.Reference.identifier"))?,
    })
}

fn force_caption_info_projection(
    view: &projection::CaptionInfoArchiveLazyView<'_>,
) -> Result<StrictCaptionInfo, DecodeError> {
    let shape_info = view
        .super_
        .get()
        .map_err(DecodeError::from)?
        .ok_or_else(|| DecodeError::missing_required("TSA.CaptionInfoArchive.super"))?;
    let shape = shape_info
        .super_
        .get()
        .map_err(DecodeError::from)?
        .ok_or_else(|| DecodeError::missing_required("TSWP.ShapeInfoArchive.super"))?;
    let drawable = shape
        .super_
        .get()
        .map_err(DecodeError::from)?
        .ok_or_else(|| DecodeError::missing_required("TSD.ShapeArchive.super"))?;
    let parent = drawable
        .parent
        .get()
        .map_err(DecodeError::from)?
        .map(|reference| force_reference_projection(&reference))
        .transpose()?
        .ok_or_else(|| DecodeError::missing_required("TSD.DrawableArchive.parent"))?;
    let deprecated_storage = shape_info
        .deprecated_storage
        .get()
        .map_err(DecodeError::from)?
        .map(|reference| force_reference_projection(&reference))
        .transpose()?;
    let owned_storage = shape_info
        .owned_storage
        .get()
        .map_err(DecodeError::from)?
        .map(|reference| force_reference_projection(&reference))
        .transpose()?;
    let style = shape
        .style
        .get()
        .map_err(DecodeError::from)?
        .map(|reference| force_reference_projection(&reference))
        .transpose()?;
    let placement = view
        .placement
        .get()
        .map_err(DecodeError::from)?
        .map(|reference| force_reference_projection(&reference))
        .transpose()?;
    Ok(StrictCaptionInfo {
        parent,
        deprecated_storage,
        owned_storage,
        is_text_box: shape_info.is_text_box,
        style,
        placement,
        child_info_kind: view.child_info_kind,
    })
}

fn force_reference_projection(
    view: &projection::ReferenceLazyView<'_>,
) -> Result<ReferenceSnapshot, DecodeError> {
    if !view.has_identifier() {
        return Err(DecodeError::missing_required("TSP.Reference.identifier"));
    }
    Ok(ReferenceSnapshot {
        identifier: view.identifier,
    })
}

fn force_snapshot(strict: StrictCaptionInfo) -> CaptionInfoSnapshot {
    CaptionInfoSnapshot {
        parent_identifier: strict.parent.identifier,
        deprecated_storage_identifier: strict
            .deprecated_storage
            .map(|reference| reference.identifier),
        owned_storage_identifier: strict.owned_storage.map(|reference| reference.identifier),
        is_text_box: strict.is_text_box,
        style_identifier: strict.style.map(|reference| reference.identifier),
        placement_identifier: strict.placement.map(|reference| reference.identifier),
        child_info_kind: strict.child_info_kind,
    }
}
