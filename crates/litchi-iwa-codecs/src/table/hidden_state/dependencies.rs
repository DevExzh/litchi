use super::{
    Budget, COLUMN_ROW_UID_MAP_MESSAGE_TYPE, CfuuidSnapshot, DecodeError, DecodeOptions,
    FILTER_SET_ENABLED_FIELD, FILTER_SET_NEEDS_FORMULA_REWRITE_FIELD, FILTER_SET_OFFSETS_FIELD,
    FILTER_SET_TYPE_FIELD, FORMULA_OWNER_BASE_UID_FIELD, FORMULA_OWNER_INTERNAL_ID_FIELD,
    FORMULA_OWNER_KIND_FIELD, FORMULA_OWNER_REFERENCE_FIELD, FORMULA_OWNER_UID_FIELD, FieldSpan,
    HIDDEN_FORMULA_OWNER_ID_FIELD, HIDDEN_FORMULA_OWNER_NEEDS_UPDATE_FIELD,
    LEGACY_COLUMN_ROW_UID_MAP_MESSAGE_TYPE, MAX_CONSTRUCTED_STATES, ReferenceSnapshot,
    UuidSnapshot, child_depth, collect_u32, cross_check_cfuuid, cross_check_reference,
    cross_check_uuid, decode_int32_checked, field_bytes, field_varint, field_wire, fmt,
    parse_cfuuid, parse_reference, parse_uuid, read_varint, require_bool, reserve_states,
    scan_fields, singular,
};
use litchi_iwa_protos::buffa_pages_hidden_state_generated::LitchiIwaPagesHiddenStateProjection as projection;

/// Strict identity projection of one formula-dependency object (type 4008).
/// The existing dependency codec validates the complete dependency closure;
/// this value exposes only the selected ownership edges to Pages adapters.
#[derive(Clone, PartialEq, Eq)]
pub struct FormulaOwnerDependenciesSnapshot {
    formula_owner_uid: UuidSnapshot,
    internal_formula_owner_id: u32,
    owner_kind: Option<u32>,
    formula_owner: Option<ReferenceSnapshot>,
    base_owner_uid: Option<UuidSnapshot>,
    // Keep physical presence separate from the selected identity projection.
    // An empty dependency envelope still changes the mutation contract.
    pub(super) has_dependencies: bool,
}

impl fmt::Debug for FormulaOwnerDependenciesSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("FormulaOwnerDependenciesSnapshot")
            .field("has_owner_kind", &self.owner_kind.is_some())
            .field("has_formula_owner", &self.formula_owner.is_some())
            .field("has_base_owner_uid", &self.base_owner_uid.is_some())
            .field("has_dependencies", &self.has_dependencies)
            .finish()
    }
}

impl FormulaOwnerDependenciesSnapshot {
    #[must_use]
    pub const fn formula_owner_uid(&self) -> UuidSnapshot {
        self.formula_owner_uid
    }

    #[must_use]
    pub const fn internal_formula_owner_id(&self) -> u32 {
        self.internal_formula_owner_id
    }

    #[must_use]
    pub const fn owner_kind(&self) -> Option<u32> {
        self.owner_kind
    }

    #[must_use]
    pub const fn formula_owner(&self) -> Option<ReferenceSnapshot> {
        self.formula_owner
    }

    #[must_use]
    pub const fn base_owner_uid(&self) -> Option<UuidSnapshot> {
        self.base_owner_uid
    }

    /// Whether any physical dependency envelope is present in the source.
    ///
    /// This reports wire presence for fields 4..=10 and 13..=16, including
    /// zero-length envelopes.  It intentionally does not infer presence from
    /// decoded children because an empty envelope is still meaningful to the
    /// existing-owner mutation contract.
    #[must_use]
    pub const fn has_dependencies(&self) -> bool {
        self.has_dependencies
    }
}

/// Selected scalar/collection projection of one type-6220 filter-set object.
/// Rule records remain source-owned and are only structurally scanned.
#[derive(Clone, PartialEq, Eq)]
pub struct FilterSetSnapshot {
    pub(super) filter_type: Option<i32>,
    pub(super) is_enabled: Option<bool>,
    pub(super) needs_formula_rewrite_for_import: Option<bool>,
    pub(super) filter_offsets: Vec<u32>,
}

impl fmt::Debug for FilterSetSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("FilterSetSnapshot")
            .field("has_type", &self.filter_type.is_some())
            .field("has_is_enabled", &self.is_enabled.is_some())
            .field(
                "has_needs_formula_rewrite_for_import",
                &self.needs_formula_rewrite_for_import.is_some(),
            )
            .field("filter_offsets_len", &self.filter_offsets.len())
            .finish()
    }
}

impl FilterSetSnapshot {
    #[must_use = "the constructor may reject an oversized offset collection"]
    pub fn new(
        filter_type: Option<i32>,
        is_enabled: Option<bool>,
        needs_formula_rewrite_for_import: Option<bool>,
        filter_offsets: impl IntoIterator<Item = u32>,
    ) -> Result<Self, DecodeError> {
        let filter_offsets = collect_u32(filter_offsets, MAX_CONSTRUCTED_STATES)?;
        Ok(Self {
            filter_type,
            is_enabled,
            needs_formula_rewrite_for_import,
            filter_offsets,
        })
    }

    #[must_use]
    pub const fn filter_type(&self) -> Option<i32> {
        self.filter_type
    }

    #[must_use]
    pub const fn is_enabled(&self) -> Option<bool> {
        self.is_enabled
    }

    #[must_use]
    pub const fn needs_formula_rewrite_for_import(&self) -> Option<bool> {
        self.needs_formula_rewrite_for_import
    }

    #[must_use]
    pub fn filter_offsets(&self) -> &[u32] {
        &self.filter_offsets
    }
}

/// Selected identity/flag projection of one type-6204 formula-owner object.
#[derive(Clone, PartialEq, Eq)]
pub struct HiddenStateFormulaOwnerSnapshot {
    pub(super) owner_id: Option<CfuuidSnapshot>,
    pub(super) needs_to_update_filter_set_for_import: Option<bool>,
}

impl fmt::Debug for HiddenStateFormulaOwnerSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("HiddenStateFormulaOwnerSnapshot")
            .field("has_owner_id", &self.owner_id.is_some())
            .field(
                "has_needs_to_update_filter_set_for_import",
                &self.needs_to_update_filter_set_for_import.is_some(),
            )
            .finish()
    }
}

impl HiddenStateFormulaOwnerSnapshot {
    /// Construct a borrow-free projection of a type-6204 formula owner.
    #[must_use]
    pub const fn new(
        owner_id: Option<CfuuidSnapshot>,
        needs_to_update_filter_set_for_import: Option<bool>,
    ) -> Self {
        Self {
            owner_id,
            needs_to_update_filter_set_for_import,
        }
    }

    #[must_use]
    pub const fn owner_id(&self) -> Option<&CfuuidSnapshot> {
        self.owner_id.as_ref()
    }

    #[must_use]
    pub const fn needs_to_update_filter_set_for_import(&self) -> Option<bool> {
        self.needs_to_update_filter_set_for_import
    }
}

/// Strict object-type qualification for package routers.  Payload bytes do
/// not carry this information, so callers must pass the archive message type
/// they observed and choose legacy 6200 support explicitly.
pub fn validate_column_row_uid_map_message_type(
    message_type: u32,
    allow_legacy: bool,
) -> Result<(), DecodeError> {
    if message_type == COLUMN_ROW_UID_MAP_MESSAGE_TYPE
        || (allow_legacy && message_type == LEGACY_COLUMN_ROW_UID_MAP_MESSAGE_TYPE)
    {
        Ok(())
    } else {
        Err(DecodeError::invalid(
            "unsupported column/row UID-map message type",
        ))
    }
}

pub(super) fn parse_formula_owner_dependencies(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<FormulaOwnerDependenciesSnapshot, DecodeError> {
    let fields = scan_fields(source, options, budget, depth)?;
    let has_dependencies = fields
        .iter()
        .any(|field| matches!(field.number, 4..=10 | 13..=16));
    let uid_field = singular(
        source,
        &fields,
        FORMULA_OWNER_UID_FIELD,
        2,
        "TSCE.FormulaOwnerDependenciesArchive.formula_owner_uid",
    )?
    .ok_or_else(|| {
        DecodeError::missing("TSCE.FormulaOwnerDependenciesArchive.formula_owner_uid")
    })?;
    let formula_owner_uid_bytes = field_bytes(source, uid_field)?;
    let formula_owner_uid = parse_uuid(
        formula_owner_uid_bytes,
        options,
        budget,
        child_depth(depth)?,
    )?;
    budget.retain(formula_owner_uid_bytes.len())?;
    let internal_field = singular(
        source,
        &fields,
        FORMULA_OWNER_INTERNAL_ID_FIELD,
        0,
        "TSCE.FormulaOwnerDependenciesArchive.internal_formula_owner_id",
    )?
    .ok_or_else(|| {
        DecodeError::missing("TSCE.FormulaOwnerDependenciesArchive.internal_formula_owner_id")
    })?;
    let internal_formula_owner_id = u32::try_from(field_varint(source, internal_field)?)
        .map_err(|_| DecodeError::invalid("formula-owner internal ID is out of range"))?;
    let owner_kind = singular(
        source,
        &fields,
        FORMULA_OWNER_KIND_FIELD,
        0,
        "TSCE.FormulaOwnerDependenciesArchive.owner_kind",
    )?
    .map(|field| {
        u32::try_from(field_varint(source, field)?)
            .map_err(|_| DecodeError::invalid("formula-owner kind is out of range"))
    })
    .transpose()?;
    let formula_owner = singular(
        source,
        &fields,
        FORMULA_OWNER_REFERENCE_FIELD,
        2,
        "TSCE.FormulaOwnerDependenciesArchive.formula_owner",
    )?
    .map(|field| field_bytes(source, field))
    .transpose()?
    .map(|bytes| parse_reference(bytes, options, budget, child_depth(depth)?))
    .transpose()?;
    let base_owner_uid = singular(
        source,
        &fields,
        FORMULA_OWNER_BASE_UID_FIELD,
        2,
        "TSCE.FormulaOwnerDependenciesArchive.base_owner_uid",
    )?
    .map(|field| field_bytes(source, field))
    .transpose()?
    .map(|bytes| parse_uuid(bytes, options, budget, child_depth(depth)?))
    .transpose()?;
    Ok(FormulaOwnerDependenciesSnapshot {
        formula_owner_uid,
        internal_formula_owner_id,
        owner_kind,
        formula_owner,
        base_owner_uid,
        has_dependencies,
    })
}

pub(super) fn cross_check_formula_owner_dependencies(
    source: &[u8],
    expected: &FormulaOwnerDependenciesSnapshot,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let view: projection::FormulaOwnerDependenciesArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    let uid = view.formula_owner_uid;
    cross_check_uuid(uid, expected.formula_owner_uid, options)?;
    if view.internal_formula_owner_id != expected.internal_formula_owner_id
        || view.owner_kind != expected.owner_kind
    {
        return Err(DecodeError::projection());
    }
    match (view.formula_owner, expected.formula_owner) {
        (Some(bytes), Some(reference)) => cross_check_reference(bytes, reference, options)?,
        (None, None) => {},
        _ => return Err(DecodeError::projection()),
    }
    match (view.base_owner_uid, expected.base_owner_uid) {
        (Some(bytes), Some(uuid)) => cross_check_uuid(bytes, uuid, options)?,
        (None, None) => {},
        _ => return Err(DecodeError::projection()),
    }
    Ok(())
}

pub(super) fn parse_hidden_state_formula_owner(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<HiddenStateFormulaOwnerSnapshot, DecodeError> {
    let fields = scan_fields(source, options, budget, depth)?;
    let owner_id = singular(
        source,
        &fields,
        HIDDEN_FORMULA_OWNER_ID_FIELD,
        2,
        "TST.HiddenStateFormulaOwnerArchive.owner_id",
    )?
    .map(|field| field_bytes(source, field))
    .transpose()?
    .map(|bytes| parse_cfuuid(bytes, options, budget, child_depth(depth)?))
    .transpose()?;
    let needs_to_update_filter_set_for_import = singular(
        source,
        &fields,
        HIDDEN_FORMULA_OWNER_NEEDS_UPDATE_FIELD,
        0,
        "TST.HiddenStateFormulaOwnerArchive.needs_to_update_filter_set_for_import",
    )?
    .map(|field| require_bool(field_varint(source, field)?))
    .transpose()?;
    Ok(HiddenStateFormulaOwnerSnapshot {
        owner_id,
        needs_to_update_filter_set_for_import,
    })
}

pub(super) fn cross_check_hidden_state_formula_owner(
    source: &[u8],
    expected: &HiddenStateFormulaOwnerSnapshot,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let view: projection::HiddenStateFormulaOwnerArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    match (view.owner_id, expected.owner_id.as_ref()) {
        (Some(bytes), Some(owner_id)) => cross_check_cfuuid(bytes, owner_id, options)?,
        (None, None) => {},
        _ => return Err(DecodeError::projection()),
    }
    if view.needs_to_update_filter_set_for_import != expected.needs_to_update_filter_set_for_import
    {
        return Err(DecodeError::projection());
    }
    Ok(())
}

pub(super) fn parse_filter_set(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<FilterSetSnapshot, DecodeError> {
    let fields = scan_fields(source, options, budget, depth)?;
    let filter_type = singular(
        source,
        &fields,
        FILTER_SET_TYPE_FIELD,
        0,
        "TST.FilterSetArchive.type",
    )?
    .map(|field| decode_int32_checked(field_varint(source, field)?))
    .transpose()?;
    if let Some(filter_type) = filter_type
        && !matches!(filter_type, 0 | 1)
    {
        return Err(DecodeError::invalid("filter-set type is out of range"));
    }
    let is_enabled = singular(
        source,
        &fields,
        FILTER_SET_ENABLED_FIELD,
        0,
        "TST.FilterSetArchive.is_enabled",
    )?
    .map(|field| require_bool(field_varint(source, field)?))
    .transpose()?;
    let needs_formula_rewrite_for_import = singular(
        source,
        &fields,
        FILTER_SET_NEEDS_FORMULA_REWRITE_FIELD,
        0,
        "TST.FilterSetArchive.needs_formula_rewrite_for_import",
    )?
    .map(|field| require_bool(field_varint(source, field)?))
    .transpose()?;
    // `filter_offsets` is declared as an unpacked proto2 repeated scalar, but
    // protobuf writers are allowed to use the packed representation when the
    // field is decoded by a compatible implementation.  Accept both forms
    // while keeping every packed element canonical and bounded before the
    // result vector is allocated.
    let count = fields.iter().try_fold(0usize, |count, field| {
        if field.number != FILTER_SET_OFFSETS_FIELD {
            return Ok(count);
        }
        count
            .checked_add(filter_offset_count(source, *field)?)
            .ok_or_else(DecodeError::projection)
    })?;
    let mut filter_offsets = Vec::new();
    reserve_states(&mut filter_offsets, count, options, budget)?;
    for field in fields
        .iter()
        .filter(|field| field.number == FILTER_SET_OFFSETS_FIELD)
    {
        match field.wire {
            0 => {
                filter_offsets.push(
                    u32::try_from(field_varint(source, *field)?)
                        .map_err(|_| DecodeError::invalid("filter offset is out of range"))?,
                );
                budget.state()?;
            },
            2 => {
                let packed = field_bytes(source, *field)?;
                let mut offset = 0;
                while offset < packed.len() {
                    let value = read_varint(packed, &mut offset)?;
                    if !value.canonical {
                        return Err(DecodeError::noncanonical("packed filter offset varint"));
                    }
                    filter_offsets.push(
                        u32::try_from(value.value)
                            .map_err(|_| DecodeError::invalid("filter offset is out of range"))?,
                    );
                    budget.state()?;
                }
            },
            _ => {
                // Keep the selected-field error typed like every other
                // singular scalar field. `filter_offset_count` has already
                // rejected this wire form during the bounded preflight.
                field_wire(*field, 0)?;
                unreachable!("validated filter-offset wire type");
            },
        }
    }
    Ok(FilterSetSnapshot {
        filter_type,
        is_enabled,
        needs_formula_rewrite_for_import,
        filter_offsets,
    })
}

fn filter_offset_count(source: &[u8], field: FieldSpan) -> Result<usize, DecodeError> {
    match field.wire {
        0 => {
            let value = field_varint(source, field)?;
            u32::try_from(value)
                .map(|_value| 1)
                .map_err(|_| DecodeError::invalid("filter offset is out of range"))
        },
        2 => {
            let packed = field_bytes(source, field)?;
            let mut offset = 0;
            let mut count = 0usize;
            while offset < packed.len() {
                let value = read_varint(packed, &mut offset)?;
                if !value.canonical {
                    return Err(DecodeError::noncanonical("packed filter offset varint"));
                }
                let _ = u32::try_from(value.value)
                    .map_err(|_| DecodeError::invalid("filter offset is out of range"))?;
                count = count.checked_add(1).ok_or_else(DecodeError::projection)?;
            }
            Ok(count)
        },
        _ => {
            field_wire(field, 0)?;
            unreachable!("validated filter-offset wire type");
        },
    }
}

pub(super) fn cross_check_filter_set(
    source: &[u8],
    expected: &FilterSetSnapshot,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let view: projection::FilterSetArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    if view.r#type != expected.filter_type
        || view.is_enabled != expected.is_enabled
        || view.needs_formula_rewrite_for_import != expected.needs_formula_rewrite_for_import
    {
        return Err(DecodeError::projection());
    }
    Ok(())
}
