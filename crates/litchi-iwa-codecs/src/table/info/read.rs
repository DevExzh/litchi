use super::{
    DRAWABLE_LOCKED_FIELD, DRAWABLE_PARENT_FIELD, DecodeError, DecodeOptions, MAX_RECURSION_LIMIT,
    NonZeroU64, REFERENCE_DEPRECATED_EXTERNAL_FIELD, REFERENCE_DEPRECATED_TYPE_FIELD,
    REFERENCE_IDENTIFIER_FIELD, TABLE_MODEL_FIELD, TABLE_SUPER_FIELD, TableInfoSnapshot,
    TableModelReference, WireResourceLimit, next_strict_field, require_canonical_bool,
    require_canonical_int32,
};
use litchi_iwa_protos::buffa_drawable_parent_generated::LitchiIwaProjection as parent_projection;
use litchi_iwa_protos::buffa_table_info_generated::LitchiIwaProjection as projection;

/// Decode model ownership and drawable lock state from one `TableInfo` payload.
///
/// Every root field is strictly scanned for canonical protobuf framing. The
/// required `super` envelope is strictly scanned for the optional lock field;
/// field 2's deferred reference is then forced once after strict preflight.
/// All unselected metadata remains opaque in the caller-owned source
/// representation.
pub fn decode_table_info(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableInfoSnapshot, DecodeError> {
    decode_table_info_selected(source, options, false)
}

/// Decode model ownership, drawable lock state, and the optional drawable
/// parent edge from one `TableInfo` payload.
///
/// This opt-in variant extends [`decode_table_info`] with the one ownership
/// edge needed by rooted Pages table discovery. It strictly visits only
/// `TableInfoArchive.super` field 1, then its `DrawableArchive.parent` field
/// 2 and local `TSP.Reference` fields. Other `TableInfo` and drawable
/// metadata remains source-owned and opaque. The parent reference may be
/// omitted, in which case [`TableInfoSnapshot::parent`] is `None`.
pub fn decode_table_info_with_parent(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableInfoSnapshot, DecodeError> {
    decode_table_info_selected(source, options, true)
}

fn decode_table_info_selected(
    source: &[u8],
    options: DecodeOptions,
    select_parent: bool,
) -> Result<TableInfoSnapshot, DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    decode_table_info_with_budget(source, options, &mut budget, select_parent)
}

pub(super) fn decode_table_info_with_budget(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    select_parent: bool,
) -> Result<TableInfoSnapshot, DecodeError> {
    let preflight = preflight_table_info(source, options, budget, select_parent)
        .map_err(|error| error.with_recursion_limit_context(options.recursion_limit))?;
    let strict = preflight.snapshot;

    let view: projection::TableInfoArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)
        .map_err(|error| error.with_recursion_limit_context(options.recursion_limit))?;
    let super_ = view
        .super_
        .get()
        .map_err(DecodeError::from)
        .map_err(|error| error.with_recursion_limit_context(options.recursion_limit))?
        .ok_or_else(|| DecodeError::missing_required("TST.TableInfoArchive.super"))?;
    if !view.has_table_model() {
        return Err(DecodeError::missing_required(
            "TST.TableInfoArchive.table_model",
        ));
    }
    let model = view
        .table_model
        .get()
        .map_err(DecodeError::from)
        .map_err(|error| error.with_recursion_limit_context(options.recursion_limit))?
        .ok_or_else(|| DecodeError::missing_required("TST.TableInfoArchive.table_model"))?;
    if !model.has_identifier() {
        return Err(DecodeError::missing_required("TSP.Reference.identifier"));
    }
    let projected_model = TableModelReference {
        identifier: NonZeroU64::new(model.identifier)
            .ok_or_else(|| DecodeError::zero_identifier("TSP.Reference.identifier"))?,
    };
    let projected_parent = if select_parent {
        // The existing TableInfo lazy view has already forced `super` for the
        // lock projection. Parent ownership uses a second, narrower lazy view
        // over the same envelope, so reserve that additional traversal before
        // entering Buffa and before publishing any selected parent facts.
        budget.charge_message(preflight.super_source.len())?;
        let parent_drawable: parent_projection::DrawableArchiveLazyView<'_> = options
            .buffa()
            .decode_lazy_view(preflight.super_source)
            .map_err(DecodeError::from)
            .map_err(|error| error.with_recursion_limit_context(options.recursion_limit))?;
        let parent_view = parent_drawable
            .parent
            .get()
            .map_err(DecodeError::from)
            .map_err(|error| error.with_recursion_limit_context(options.recursion_limit))?;
        parent_view
            .as_ref()
            .map(project_parent_reference)
            .transpose()?
            .map(|reference| reference.identifier)
    } else {
        None
    };
    let projected = TableInfoSnapshot {
        table_model: projected_model,
        locked: super_.locked,
        parent: projected_parent,
    };
    if projected != strict {
        return Err(DecodeError::projection());
    }
    Ok(strict)
}

/// Decode only the required `TableInfo` table-model reference.
///
/// This compatibility convenience retains strict lock-state validation.
pub fn decode_table_model_reference(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableModelReference, DecodeError> {
    Ok(decode_table_info(source, options)?.table_model())
}

pub(super) fn validate_decode_input(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(), DecodeError> {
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
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_fields: usize,
    pub(super) max_work_bytes: usize,
    pub(super) max_depth: u32,
}

impl Budget {
    pub(super) const fn new(options: DecodeOptions) -> Self {
        Self {
            fields: 0,
            work_bytes: 0,
            max_fields: options.max_fields,
            max_work_bytes: options.max_work_bytes,
            max_depth: 1,
        }
    }

    pub(super) fn charge_field(&mut self) -> Result<(), DecodeError> {
        self.charge_fields(1)
    }

    pub(super) fn charge_fields(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self
            .fields
            .checked_add(amount)
            .ok_or_else(|| DecodeError::field_limit(usize::MAX, self.max_fields))?;
        if observed > self.max_fields {
            return Err(DecodeError::field_limit(observed, self.max_fields));
        }
        self.fields = observed;
        Ok(())
    }

    pub(super) fn charge_message(&mut self, bytes: usize) -> Result<(), DecodeError> {
        let strict_and_projection = bytes
            .checked_mul(2)
            .ok_or_else(|| DecodeError::work_limit(usize::MAX, self.max_work_bytes))?;
        let observed = self
            .work_bytes
            .checked_add(strict_and_projection)
            .ok_or_else(|| DecodeError::work_limit(usize::MAX, self.max_work_bytes))?;
        if observed > self.max_work_bytes {
            return Err(DecodeError::work_limit(observed, self.max_work_bytes));
        }
        self.work_bytes = observed;
        Ok(())
    }
}

fn preflight_table_info<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
    select_parent: bool,
) -> Result<TableInfoPreflight<'source>, DecodeError> {
    budget.charge_message(source.len())?;
    let nested_options = options.descend()?;
    let mut model = None;
    let mut locked = None;
    let mut parent = None;
    let mut super_source = None;
    let mut saw_super = false;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options, budget)? {
        match field.number {
            TABLE_SUPER_FIELD => {
                if saw_super {
                    return Err(DecodeError::duplicate_singular(
                        "TST.TableInfoArchive.super",
                    ));
                }
                saw_super = true;
                let super_payload = field.length_delimited()?;
                super_source = Some(super_payload);
                budget.max_depth = budget.max_depth.max(2);
                let (drawable_locked, drawable_parent) =
                    preflight_drawable(super_payload, nested_options, budget, select_parent)?;
                locked = Some(drawable_locked);
                parent = drawable_parent;
            },
            TABLE_MODEL_FIELD => {
                if model.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TST.TableInfoArchive.table_model",
                    ));
                }
                budget.max_depth = budget.max_depth.max(2);
                model = Some(preflight_reference(
                    field.length_delimited()?,
                    nested_options,
                    budget,
                )?);
            },
            _ => {},
        }
    }
    if !saw_super {
        return Err(DecodeError::missing_required("TST.TableInfoArchive.super"));
    }
    Ok(TableInfoPreflight {
        snapshot: TableInfoSnapshot {
            table_model: model
                .ok_or_else(|| DecodeError::missing_required("TST.TableInfoArchive.table_model"))?,
            locked: locked.ok_or_else(DecodeError::projection)?,
            parent,
        },
        super_source: super_source.ok_or_else(DecodeError::projection)?,
    })
}

pub(super) struct TableInfoPreflight<'source> {
    pub(super) snapshot: TableInfoSnapshot,
    super_source: &'source [u8],
}

fn preflight_drawable(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    select_parent: bool,
) -> Result<(Option<bool>, Option<NonZeroU64>), DecodeError> {
    budget.charge_message(source.len())?;
    let mut locked = None;
    let mut parent = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options, budget)? {
        match field.number {
            DRAWABLE_LOCKED_FIELD => {
                if locked.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSD.DrawableArchive.locked",
                    ));
                }
                locked = Some(require_canonical_bool(field.varint()?)?);
            },
            DRAWABLE_PARENT_FIELD if select_parent => {
                if parent.is_some() {
                    return Err(DecodeError::duplicate_singular(
                        "TSD.DrawableArchive.parent",
                    ));
                }
                let parent_options = options.descend()?;
                parent = Some(
                    preflight_parent_reference(field.length_delimited()?, parent_options, budget)?
                        .identifier,
                );
            },
            _ => {},
        }
    }
    Ok((locked, parent))
}

fn preflight_reference(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<TableModelReference, DecodeError> {
    budget.charge_message(source.len())?;
    let mut identifier = None;
    let mut remaining = source;
    while let Some(field) = next_strict_field(&mut remaining, options, budget)? {
        if field.number != REFERENCE_IDENTIFIER_FIELD {
            continue;
        }
        if identifier.is_some() {
            return Err(DecodeError::duplicate_singular("TSP.Reference.identifier"));
        }
        identifier = Some(
            NonZeroU64::new(field.varint()?)
                .ok_or_else(|| DecodeError::zero_identifier("TSP.Reference.identifier"))?,
        );
    }
    Ok(TableModelReference {
        identifier: identifier
            .ok_or_else(|| DecodeError::missing_required("TSP.Reference.identifier"))?,
    })
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
struct ParentReferenceFacts {
    identifier: NonZeroU64,
}

fn preflight_parent_reference(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ParentReferenceFacts, DecodeError> {
    budget.charge_message(source.len())?;
    let mut identifier = None;
    let mut saw_deprecated_type = false;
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
                if saw_deprecated_type {
                    return Err(DecodeError::duplicate_singular(
                        "TSP.Reference.deprecated_type",
                    ));
                }
                require_canonical_int32(field.varint()?)?;
                saw_deprecated_type = true;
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
    if deprecated_is_external == Some(true) {
        return Err(DecodeError::nonlocal_reference(
            "TSP.Reference.deprecated_is_external",
        ));
    }
    Ok(ParentReferenceFacts {
        identifier: identifier
            .ok_or_else(|| DecodeError::missing_required("TSP.Reference.identifier"))?,
    })
}

fn project_parent_reference(
    view: &parent_projection::ReferenceLazyView<'_>,
) -> Result<ParentReferenceFacts, DecodeError> {
    if !view.has_identifier() {
        return Err(DecodeError::missing_required("TSP.Reference.identifier"));
    }
    Ok(ParentReferenceFacts {
        identifier: NonZeroU64::new(view.identifier)
            .ok_or_else(|| DecodeError::zero_identifier("TSP.Reference.identifier"))?,
    })
}
