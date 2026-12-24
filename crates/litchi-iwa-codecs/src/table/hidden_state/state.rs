use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, EXTENT_BASE_STATES_FIELD,
    EXTENT_DIRECTION_FIELD, EXTENT_FILTER_SET_FIELD, EXTENT_NEEDS_FILTER_UPDATE_FIELD,
    EXTENT_UID_FIELD, MAX_CONSTRUCTED_STATES, OWNER_STATES_FIELD, OWNER_UID_FIELD,
    ROW_STATE_FILTERED_FIELD, ROW_STATE_PIVOT_HIDDEN_FIELD, ROW_STATE_UID_FIELD,
    ROW_STATE_USER_HIDDEN_FIELD, ReferenceSnapshot, STATE_COLUMN_EXTENT_FIELD,
    STATE_ROW_EXTENT_FIELD, STATE_UID_FIELD, UuidSnapshot, charge_extent_clone,
    charge_hidden_states_clone, child_depth, collect_hidden_states, collect_states,
    cross_check_reference, cross_check_uuid, field_bytes, field_varint, fmt, optional_bool,
    parse_reference, parse_uuid, reject_duplicate_row_state_uids, reject_duplicate_state_uids,
    reserve_states, scan_fields, singular, size_of,
};
use litchi_iwa_protos::buffa_pages_hidden_state_generated::LitchiIwaPagesHiddenStateProjection as projection;

/// Native extent direction.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum AxisDirection {
    Column,
    Row,
}

impl AxisDirection {
    #[must_use]
    pub const fn native_value(self) -> i32 {
        match self {
            Self::Column => 0,
            Self::Row => 1,
        }
    }

    fn from_native(value: i32) -> Result<Self, DecodeError> {
        match value {
            0 => Ok(Self::Column),
            1 => Ok(Self::Row),
            _ => Err(DecodeError::invalid("hidden-state extent direction")),
        }
    }
}

/// Compatibility spelling matching the generated enum's semantic name.
pub type RowOrColumnDirection = AxisDirection;

/// One row/column hidden-state record.
#[derive(Clone, Copy, PartialEq, Eq, Hash)]
pub struct RowOrColumnStateSnapshot {
    pub(super) row_or_column_uid: UuidSnapshot,
    pub(super) user_hidden: Option<bool>,
    pub(super) filtered: Option<bool>,
    pub(super) pivot_hidden: Option<bool>,
}

impl fmt::Debug for RowOrColumnStateSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("RowOrColumnStateSnapshot")
            .field("has_user_hidden", &self.user_hidden.is_some())
            .field("has_filtered", &self.filtered.is_some())
            .field("has_pivot_hidden", &self.pivot_hidden.is_some())
            .finish()
    }
}

impl RowOrColumnStateSnapshot {
    #[must_use]
    pub const fn new(row_or_column_uid: UuidSnapshot) -> Self {
        Self {
            row_or_column_uid,
            user_hidden: None,
            filtered: None,
            pivot_hidden: None,
        }
    }

    #[must_use]
    pub const fn with_user_hidden(mut self, value: Option<bool>) -> Self {
        self.user_hidden = value;
        self
    }

    #[must_use]
    pub const fn with_filtered(mut self, value: Option<bool>) -> Self {
        self.filtered = value;
        self
    }

    #[must_use]
    pub const fn with_pivot_hidden(mut self, value: Option<bool>) -> Self {
        self.pivot_hidden = value;
        self
    }

    #[must_use]
    pub const fn row_or_column_uid(self) -> UuidSnapshot {
        self.row_or_column_uid
    }

    #[must_use]
    pub const fn user_hidden(self) -> Option<bool> {
        self.user_hidden
    }

    #[must_use]
    pub const fn filtered(self) -> Option<bool> {
        self.filtered
    }

    #[must_use]
    pub const fn pivot_hidden(self) -> Option<bool> {
        self.pivot_hidden
    }
}

/// Borrow-free projection of one `HiddenStateExtentArchive`.
#[derive(Clone, PartialEq, Eq)]
pub struct HiddenStateExtentSnapshot {
    pub(super) hidden_state_extent_uid: UuidSnapshot,
    pub(super) direction: AxisDirection,
    pub(super) base_hidden_states: Vec<RowOrColumnStateSnapshot>,
    pub(super) needs_to_update_filter_set_for_import: Option<bool>,
    pub(super) filter_set: Option<ReferenceSnapshot>,
}

impl fmt::Debug for HiddenStateExtentSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("HiddenStateExtentSnapshot")
            .field("direction", &self.direction)
            .field("base_hidden_states_len", &self.base_hidden_states.len())
            .field(
                "has_needs_to_update_filter_set_for_import",
                &self.needs_to_update_filter_set_for_import.is_some(),
            )
            .field("has_filter_set", &self.filter_set.is_some())
            .finish()
    }
}

impl HiddenStateExtentSnapshot {
    #[must_use = "the constructor may reject an oversized state collection"]
    pub fn new(
        hidden_state_extent_uid: UuidSnapshot,
        direction: AxisDirection,
        base_hidden_states: impl IntoIterator<Item = RowOrColumnStateSnapshot>,
    ) -> Result<Self, DecodeError> {
        let base_hidden_states = collect_states(base_hidden_states, MAX_CONSTRUCTED_STATES)?;
        Ok(Self {
            hidden_state_extent_uid,
            direction,
            base_hidden_states,
            needs_to_update_filter_set_for_import: None,
            filter_set: None,
        })
    }

    #[must_use]
    pub const fn with_needs_to_update_filter_set_for_import(mut self, value: Option<bool>) -> Self {
        self.needs_to_update_filter_set_for_import = value;
        self
    }

    #[must_use]
    pub fn with_filter_set(mut self, value: Option<ReferenceSnapshot>) -> Self {
        self.filter_set = value;
        self
    }

    #[must_use]
    pub const fn hidden_state_extent_uid(&self) -> UuidSnapshot {
        self.hidden_state_extent_uid
    }

    #[must_use]
    pub const fn direction(&self) -> AxisDirection {
        self.direction
    }

    #[must_use]
    pub fn base_hidden_states(&self) -> &[RowOrColumnStateSnapshot] {
        &self.base_hidden_states
    }

    #[must_use]
    pub fn states(&self) -> &[RowOrColumnStateSnapshot] {
        self.base_hidden_states()
    }

    #[must_use]
    pub const fn needs_to_update_filter_set_for_import(&self) -> Option<bool> {
        self.needs_to_update_filter_set_for_import
    }

    #[must_use]
    pub const fn filter_set(&self) -> Option<ReferenceSnapshot> {
        self.filter_set
    }
}

/// Borrow-free projection of one `HiddenStatesArchive`.
#[derive(Clone, PartialEq, Eq)]
pub struct HiddenStatesSnapshot {
    pub(super) hidden_states_uid: UuidSnapshot,
    pub(super) column_hidden_state_extent: HiddenStateExtentSnapshot,
    pub(super) row_hidden_state_extent: HiddenStateExtentSnapshot,
}

impl fmt::Debug for HiddenStatesSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("HiddenStatesSnapshot")
            .field(
                "column_hidden_state_count",
                &self.column_hidden_state_extent.base_hidden_states.len(),
            )
            .field(
                "row_hidden_state_count",
                &self.row_hidden_state_extent.base_hidden_states.len(),
            )
            .finish()
    }
}

impl HiddenStatesSnapshot {
    #[must_use = "the constructor may reject an oversized hidden-state graph"]
    pub fn new(
        hidden_states_uid: UuidSnapshot,
        column_hidden_state_extent: HiddenStateExtentSnapshot,
        row_hidden_state_extent: HiddenStateExtentSnapshot,
    ) -> Self {
        Self {
            hidden_states_uid,
            column_hidden_state_extent,
            row_hidden_state_extent,
        }
    }

    #[must_use]
    pub const fn hidden_states_uid(&self) -> UuidSnapshot {
        self.hidden_states_uid
    }

    #[must_use]
    pub const fn column_hidden_state_extent(&self) -> &HiddenStateExtentSnapshot {
        &self.column_hidden_state_extent
    }

    #[must_use]
    pub const fn row_hidden_state_extent(&self) -> &HiddenStateExtentSnapshot {
        &self.row_hidden_state_extent
    }
}

/// Borrow-free projection of one `HiddenStatesOwnerArchive`.
#[derive(Clone, PartialEq, Eq)]
pub struct HiddenStatesOwnerSnapshot {
    pub(super) owner_uid: UuidSnapshot,
    pub(super) hidden_states: Vec<HiddenStatesSnapshot>,
}

impl fmt::Debug for HiddenStatesOwnerSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("HiddenStatesOwnerSnapshot")
            .field("hidden_states_len", &self.hidden_states.len())
            .finish()
    }
}

impl HiddenStatesOwnerSnapshot {
    #[must_use = "the constructor may reject an oversized hidden-state graph"]
    pub fn new(
        owner_uid: UuidSnapshot,
        hidden_states: impl IntoIterator<Item = HiddenStatesSnapshot>,
    ) -> Result<Self, DecodeError> {
        let hidden_states = collect_hidden_states(hidden_states, MAX_CONSTRUCTED_STATES)?;
        let mut records = hidden_states.len();
        for hidden_state in &hidden_states {
            records = records
                .checked_add(
                    hidden_state
                        .column_hidden_state_extent
                        .base_hidden_states
                        .len(),
                )
                .and_then(|value| {
                    value.checked_add(
                        hidden_state
                            .row_hidden_state_extent
                            .base_hidden_states
                            .len(),
                    )
                })
                .ok_or_else(DecodeError::projection)?;
            if records > MAX_CONSTRUCTED_STATES {
                return Err(DecodeError::limit(DecodeLimit::States {
                    observed: records,
                    maximum: MAX_CONSTRUCTED_STATES,
                }));
            }
        }
        Ok(Self {
            owner_uid,
            hidden_states,
        })
    }

    #[must_use]
    pub const fn owner_uid(&self) -> UuidSnapshot {
        self.owner_uid
    }

    #[must_use]
    pub fn hidden_states(&self) -> &[HiddenStatesSnapshot] {
        &self.hidden_states
    }

    #[must_use]
    pub fn states(&self) -> &[HiddenStatesSnapshot] {
        self.hidden_states()
    }
}

#[derive(Debug)]
pub(super) struct ParsedOwner<'source> {
    pub(super) snapshot: HiddenStatesOwnerSnapshot,
    pub(super) _source: core::marker::PhantomData<&'source [u8]>,
}

#[derive(Debug)]
pub(super) struct ParsedHiddenStates<'source> {
    pub(super) snapshot: HiddenStatesSnapshot,
    pub(super) _source: core::marker::PhantomData<&'source [u8]>,
}

#[derive(Debug)]
pub(super) struct ParsedExtent<'source> {
    pub(super) snapshot: HiddenStateExtentSnapshot,
    pub(super) _source: core::marker::PhantomData<&'source [u8]>,
}

#[derive(Debug)]
pub(super) struct ParsedState<'source> {
    pub(super) snapshot: RowOrColumnStateSnapshot,
    pub(super) _source: core::marker::PhantomData<&'source [u8]>,
}

pub(super) fn parse_owner<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<ParsedOwner<'source>, DecodeError> {
    let fields = scan_fields(source, options, budget, depth)?;
    let owner_uid_field = singular(
        source,
        &fields,
        OWNER_UID_FIELD,
        2,
        "TST.HiddenStatesOwnerArchive.owner_uid",
    )?
    .ok_or_else(|| DecodeError::missing("TST.HiddenStatesOwnerArchive.owner_uid"))?;
    let owner_uid_bytes = field_bytes(source, owner_uid_field)?;
    let owner_uid = parse_uuid(owner_uid_bytes, options, budget, child_depth(depth)?)?;
    budget.retain(owner_uid_bytes.len())?;
    cross_check_uuid(owner_uid_bytes, owner_uid, options)?;
    let mut states = Vec::new();
    let repeated = fields
        .iter()
        .filter(|field| field.number == OWNER_STATES_FIELD)
        .count();
    reserve_states(&mut states, repeated, options, budget)?;
    for field in fields
        .iter()
        .filter(|field| field.number == OWNER_STATES_FIELD)
    {
        let bytes = field_bytes(source, *field)?;
        budget.state()?;
        let parsed = parse_hidden_states(bytes, options, budget, child_depth(depth)?)?;
        states.push(parsed);
    }
    reject_duplicate_state_uids(&states, budget)?;
    let snapshot_bytes = states
        .len()
        .checked_mul(size_of::<HiddenStatesSnapshot>())
        .ok_or_else(DecodeError::projection)?;
    budget.allocation(snapshot_bytes)?;
    let mut snapshots = Vec::new();
    snapshots
        .try_reserve_exact(states.len())
        .map_err(|_| DecodeError::allocation(snapshot_bytes))?;
    for state in &states {
        charge_hidden_states_clone(&state.snapshot, budget)?;
        snapshots.push(state.snapshot.clone());
    }
    Ok(ParsedOwner {
        snapshot: HiddenStatesOwnerSnapshot {
            owner_uid,
            hidden_states: snapshots,
        },
        _source: core::marker::PhantomData,
    })
}

fn parse_hidden_states<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<ParsedHiddenStates<'source>, DecodeError> {
    let fields = scan_fields(source, options, budget, depth)?;
    let uid_field = singular(
        source,
        &fields,
        STATE_UID_FIELD,
        2,
        "TST.HiddenStatesArchive.hidden_states_uid",
    )?
    .ok_or_else(|| DecodeError::missing("TST.HiddenStatesArchive.hidden_states_uid"))?;
    let uid_bytes = field_bytes(source, uid_field)?;
    let uid = parse_uuid(uid_bytes, options, budget, child_depth(depth)?)?;
    let column_field = singular(
        source,
        &fields,
        STATE_COLUMN_EXTENT_FIELD,
        2,
        "TST.HiddenStatesArchive.column_hidden_state_extent",
    )?
    .ok_or_else(|| DecodeError::missing("TST.HiddenStatesArchive.column_hidden_state_extent"))?;
    let row_field = singular(
        source,
        &fields,
        STATE_ROW_EXTENT_FIELD,
        2,
        "TST.HiddenStatesArchive.row_hidden_state_extent",
    )?
    .ok_or_else(|| DecodeError::missing("TST.HiddenStatesArchive.row_hidden_state_extent"))?;
    let column_bytes = field_bytes(source, column_field)?;
    let row_bytes = field_bytes(source, row_field)?;
    let column = parse_extent(column_bytes, options, budget, child_depth(depth)?)?;
    let row = parse_extent(row_bytes, options, budget, child_depth(depth)?)?;
    if column.snapshot.direction() != AxisDirection::Column
        || row.snapshot.direction() != AxisDirection::Row
    {
        return Err(DecodeError::invalid(
            "hidden-state extent direction does not match axis",
        ));
    }
    charge_extent_clone(&column.snapshot, budget)?;
    charge_extent_clone(&row.snapshot, budget)?;
    let snapshot = HiddenStatesSnapshot::new(uid, column.snapshot.clone(), row.snapshot.clone());
    Ok(ParsedHiddenStates {
        snapshot,
        _source: core::marker::PhantomData,
    })
}

pub(super) fn parse_extent<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<ParsedExtent<'source>, DecodeError> {
    let fields = scan_fields(source, options, budget, depth)?;
    let uid_field = singular(
        source,
        &fields,
        EXTENT_UID_FIELD,
        2,
        "TST.HiddenStateExtentArchive.hidden_state_extent_uid",
    )?
    .ok_or_else(|| DecodeError::missing("TST.HiddenStateExtentArchive.hidden_state_extent_uid"))?;
    let uid_bytes = field_bytes(source, uid_field)?;
    let uid = parse_uuid(uid_bytes, options, budget, child_depth(depth)?)?;
    let direction_field = singular(
        source,
        &fields,
        EXTENT_DIRECTION_FIELD,
        0,
        "TST.HiddenStateExtentArchive.row_or_column_direction",
    )?
    .ok_or_else(|| DecodeError::missing("TST.HiddenStateExtentArchive.row_or_column_direction"))?;
    let direction_value = i32::try_from(field_varint(source, direction_field)?)
        .map_err(|_| DecodeError::invalid("hidden-state extent direction is out of range"))?;
    let direction = AxisDirection::from_native(direction_value)?;
    let needs_to_update_filter_set_for_import = optional_bool(
        source,
        &fields,
        EXTENT_NEEDS_FILTER_UPDATE_FIELD,
        "TST.HiddenStateExtentArchive.needs_to_update_filter_set_for_import",
    )?;
    let filter_set = singular(
        source,
        &fields,
        EXTENT_FILTER_SET_FIELD,
        2,
        "TST.HiddenStateExtentArchive.filter_set",
    )?
    .map(|field| field_bytes(source, field))
    .transpose()?
    .map(|bytes| parse_reference(bytes, options, budget, child_depth(depth)?))
    .transpose()?;
    let repeated = fields
        .iter()
        .filter(|field| field.number == EXTENT_BASE_STATES_FIELD)
        .count();
    let mut states = Vec::new();
    reserve_states(&mut states, repeated, options, budget)?;
    for field in fields
        .iter()
        .filter(|field| field.number == EXTENT_BASE_STATES_FIELD)
    {
        let bytes = field_bytes(source, *field)?;
        budget.state()?;
        states.push(parse_row_state(
            bytes,
            options,
            budget,
            child_depth(depth)?,
        )?);
    }
    reject_duplicate_row_state_uids(&states, budget)?;
    let snapshot_bytes = states
        .len()
        .checked_mul(size_of::<RowOrColumnStateSnapshot>())
        .ok_or_else(DecodeError::projection)?;
    budget.allocation(snapshot_bytes)?;
    let mut snapshots = Vec::new();
    snapshots
        .try_reserve_exact(states.len())
        .map_err(|_| DecodeError::allocation(snapshot_bytes))?;
    snapshots.extend(states.iter().map(|state| state.snapshot));
    Ok(ParsedExtent {
        snapshot: HiddenStateExtentSnapshot {
            hidden_state_extent_uid: uid,
            direction,
            base_hidden_states: snapshots,
            needs_to_update_filter_set_for_import,
            filter_set,
        },
        _source: core::marker::PhantomData,
    })
}

pub(super) fn parse_row_state<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<ParsedState<'source>, DecodeError> {
    let fields = scan_fields(source, options, budget, depth)?;
    let uid_field = singular(
        source,
        &fields,
        ROW_STATE_UID_FIELD,
        2,
        "TST.HiddenStateExtentArchive.RowOrColumnState.row_or_column_uid",
    )?
    .ok_or_else(|| {
        DecodeError::missing("TST.HiddenStateExtentArchive.RowOrColumnState.row_or_column_uid")
    })?;
    let uid_bytes = field_bytes(source, uid_field)?;
    let uid = parse_uuid(uid_bytes, options, budget, child_depth(depth)?)?;
    let user_hidden = optional_bool(
        source,
        &fields,
        ROW_STATE_USER_HIDDEN_FIELD,
        "TST.HiddenStateExtentArchive.RowOrColumnState.user_hidden",
    )?;
    let filtered = optional_bool(
        source,
        &fields,
        ROW_STATE_FILTERED_FIELD,
        "TST.HiddenStateExtentArchive.RowOrColumnState.filtered",
    )?;
    let pivot_hidden = optional_bool(
        source,
        &fields,
        ROW_STATE_PIVOT_HIDDEN_FIELD,
        "TST.HiddenStateExtentArchive.RowOrColumnState.pivot_hidden",
    )?;
    Ok(ParsedState {
        snapshot: RowOrColumnStateSnapshot {
            row_or_column_uid: uid,
            user_hidden,
            filtered,
            pivot_hidden,
        },
        _source: core::marker::PhantomData,
    })
}

pub(super) fn cross_check_owner(
    source: &[u8],
    parsed: &ParsedOwner<'_>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let view: projection::HiddenStatesOwnerArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    let uid = view.owner_uid;
    cross_check_uuid(uid, parsed.snapshot.owner_uid, options)
}

pub(super) fn cross_check_extent(
    source: &[u8],
    parsed: &ParsedExtent<'_>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let view: projection::HiddenStateExtentArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    let uid = view.hidden_state_extent_uid;
    cross_check_uuid(uid, parsed.snapshot.hidden_state_extent_uid, options)?;
    if view.row_or_column_direction != parsed.snapshot.direction.native_value() {
        return Err(DecodeError::projection());
    }
    if view.needs_to_update_filter_set_for_import
        != parsed.snapshot.needs_to_update_filter_set_for_import
    {
        return Err(DecodeError::projection());
    }
    match (view.filter_set, parsed.snapshot.filter_set) {
        (Some(bytes), Some(reference)) => cross_check_reference(bytes, reference, options),
        (None, None) => Ok(()),
        _ => Err(DecodeError::projection()),
    }
}

pub(super) fn cross_check_row_state(
    source: &[u8],
    parsed: &ParsedState<'_>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let view: projection::RowOrColumnStateLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    let uid = view.row_or_column_uid;
    cross_check_uuid(uid, parsed.snapshot.row_or_column_uid, options)?;
    if view.user_hidden != parsed.snapshot.user_hidden
        || view.filtered != parsed.snapshot.filtered
        || view.pivot_hidden != parsed.snapshot.pivot_hidden
    {
        return Err(DecodeError::projection());
    }
    Ok(())
}
