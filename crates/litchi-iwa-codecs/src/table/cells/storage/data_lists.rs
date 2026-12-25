use super::{
    Budget, DecodeError, DecodeOptions, DecodeReport, ReferenceRecord, ReferenceSnapshot,
    StorageVisitor, canonical_bool, canonical_int32, canonical_u32, decode_reference, fmt,
    next_field, scan_opaque_message, set_once, strict_utf8,
};
use litchi_iwa_protos::buffa_numbers_table_cell_storage_generated::LitchiIwaTableCellProjection as projection;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableDataListSnapshot {
    pub(super) list_type: i32,
    pub(super) next_list_id: u32,
    is_new_for_bnc: Option<bool>,
}
impl TableDataListSnapshot {
    #[must_use]
    pub const fn list_type(self) -> i32 {
        self.list_type
    }
    #[must_use]
    pub const fn next_list_id(self) -> u32 {
        self.next_list_id
    }
    #[must_use]
    pub const fn is_new_for_bnc(self) -> Option<bool> {
        self.is_new_for_bnc
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub struct TableDataListEntrySnapshot<'source> {
    pub(super) key: u32,
    pub(super) ref_count: u32,
    pub(super) string_value: Option<&'source str>,
    pub(super) reference: Option<ReferenceSnapshot>,
    pub(super) formula: Option<&'source [u8]>,
    pub(super) format: Option<&'source [u8]>,
    pub(super) custom_format: Option<&'source [u8]>,
    pub(super) rich_text_payload: Option<ReferenceSnapshot>,
    pub(super) comment_storage: Option<ReferenceSnapshot>,
    pub(super) import_warning_set: Option<&'source [u8]>,
    pub(super) cell_spec: Option<&'source [u8]>,
}

/// A validated list entry together with its exact source payload.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct TableDataListEntryRecord<'source> {
    raw: &'source [u8],
    snapshot: TableDataListEntrySnapshot<'source>,
}

impl<'source> TableDataListEntryRecord<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }

    #[must_use]
    pub const fn snapshot(self) -> TableDataListEntrySnapshot<'source> {
        self.snapshot
    }
}

impl fmt::Debug for TableDataListEntryRecord<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("TableDataListEntryRecord { payload: <redacted> }")
    }
}

impl<'source> TableDataListEntrySnapshot<'source> {
    #[must_use]
    pub const fn key(self) -> u32 {
        self.key
    }
    #[must_use]
    pub const fn ref_count(self) -> u32 {
        self.ref_count
    }
    #[must_use]
    pub const fn string_value(self) -> Option<&'source str> {
        self.string_value
    }
    #[must_use]
    pub const fn reference(self) -> Option<ReferenceSnapshot> {
        self.reference
    }
    #[must_use]
    pub const fn formula(self) -> Option<&'source [u8]> {
        self.formula
    }
    #[must_use]
    pub const fn format(self) -> Option<&'source [u8]> {
        self.format
    }
    #[must_use]
    pub const fn custom_format(self) -> Option<&'source [u8]> {
        self.custom_format
    }
    #[must_use]
    pub const fn rich_text_payload(self) -> Option<ReferenceSnapshot> {
        self.rich_text_payload
    }
    #[must_use]
    pub const fn comment_storage(self) -> Option<ReferenceSnapshot> {
        self.comment_storage
    }
    #[must_use]
    pub const fn import_warning_set(self) -> Option<&'source [u8]> {
        self.import_warning_set
    }
    #[must_use]
    pub const fn cell_spec(self) -> Option<&'source [u8]> {
        self.cell_spec
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub struct TableDataListSegmentSnapshot<'source> {
    list_type: i32,
    key_range: &'source [u8],
    key_range_location: u32,
    key_range_length: u32,
}
impl<'source> TableDataListSegmentSnapshot<'source> {
    #[must_use]
    pub const fn list_type(self) -> i32 {
        self.list_type
    }
    #[must_use]
    pub const fn key_range(self) -> &'source [u8] {
        self.key_range
    }
    #[must_use]
    pub const fn key_range_location(self) -> u32 {
        self.key_range_location
    }
    #[must_use]
    pub const fn key_range_length(self) -> u32 {
        self.key_range_length
    }
}

pub fn decode_table_data_list(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableDataListSnapshot, DecodeError> {
    Ok(decode_table_data_list_with_report(source, options)?.0)
}

/// Borrowed list-type envelope used to route a candidate before streaming its
/// entries.  Repeated entry/segment payloads are intentionally not retained
/// or decoded here; the full list codec remains authoritative for those
/// records after the candidate has been admitted.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableDataListTypeSnapshot {
    list_type: i32,
}

impl TableDataListTypeSnapshot {
    #[must_use]
    pub const fn list_type(self) -> i32 {
        self.list_type
    }
}

/// Strictly inspect only the root `TableDataList` envelope needed for
/// candidate routing.
///
/// The handwritten pass validates canonical field framing, unknown groups,
/// and the required root scalars while skipping repeated entry payloads.  A
/// hidden Buffa lazy view then checks the same scalar presence/value contract
/// without allocating the generated repeated representation.  The returned
/// report accounts for both passes, so callers can charge the dispatch work
/// before deciding whether entry values may be staged.
pub fn decode_table_data_list_type_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableDataListTypeSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_table_data_list_type_in(source, &mut budget, 1, false)?;
    Ok((snapshot, budget.report()))
}

/// Strictly inspect only the referenced `TableDataListSegment` envelope
/// needed for candidate routing.  The segment message type is an object-local
/// compatibility route; this function makes no claim about native archive
/// type numbers and validates only the bytes supplied by its caller.
pub fn decode_table_data_list_segment_type_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableDataListTypeSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_table_data_list_type_in(source, &mut budget, 1, true)?;
    Ok((snapshot, budget.report()))
}

fn decode_table_data_list_type_in(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
    segment: bool,
) -> Result<TableDataListTypeSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let mut list_type = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if field.number == 1 {
            set_once(&mut list_type, canonical_int32(field.varint()?)?)?;
        } else if (!segment && matches!(field.number, 3 | 4)) || (segment && field.number == 3) {
            // Repeated entry and segment payloads are intentionally skipped
            // by the routing probe, but their known wire shape still belongs
            // to the strict envelope contract. Reject a wrong wire type
            // before the caller admits the candidate to a full decode.
            let _ = field.bytes()?;
        }
    }
    let snapshot = TableDataListTypeSnapshot {
        list_type: list_type.ok_or_else(DecodeError::invalid)?,
    };

    // Keep the projection pass in lockstep with the full root/segment
    // decoders.  The generated view contains only scalar envelope fields, so
    // repeated entries remain opaque and caller-owned while Buffa still
    // enforces required scalar presence and wire types.
    budget.message(source, depth)?;
    if segment {
        let view: projection::TableDataListSegmentArchiveLazyView<'_> = budget
            .options
            .buffa()
            .decode_lazy_view(source)
            .map_err(|_error| DecodeError::invalid())?;
        if !view.has_list_type() || !view.has_key_range() || view.list_type != snapshot.list_type {
            return Err(DecodeError::invalid());
        }
    } else {
        let view: projection::TableDataListArchiveLazyView<'_> = budget
            .options
            .buffa()
            .decode_lazy_view(source)
            .map_err(|_error| DecodeError::invalid())?;
        if !view.has_list_type() || !view.has_next_list_id() || view.list_type != snapshot.list_type
        {
            return Err(DecodeError::invalid());
        }
    }
    Ok(snapshot)
}

pub fn decode_table_data_list_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableDataListSnapshot, DecodeReport), DecodeError> {
    decode_table_data_list_with_visitor(source, options, &mut ())
}

pub fn decode_table_data_list_with_visitor(
    source: &[u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
) -> Result<(TableDataListSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_table_data_list_in(source, &mut budget, 1, visitor)?;
    Ok((snapshot, budget.report()))
}

fn decode_table_data_list_in(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
    visitor: &mut dyn StorageVisitor,
) -> Result<TableDataListSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut list_type = None;
    let mut next_list_id = None;
    let mut is_new_for_bnc = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut list_type, canonical_int32(field.varint()?)?)?,
            2 => set_once(&mut next_list_id, canonical_u32(field.varint()?)?)?,
            3 => {
                // 3 => visitor.visit_list_entry(decode_table_data_list_entry_in(
                let raw = field.bytes()?;
                let snapshot = decode_table_data_list_entry_in(raw, budget, child_depth)?;
                visitor.visit_list_entry_record(TableDataListEntryRecord { raw, snapshot })?;
            },
            4 => {
                let raw = field.bytes()?;
                let reference = decode_reference(raw, budget, child_depth)?;
                visitor.visit_list_segment(ReferenceRecord { raw, reference })?;
            },
            5 => set_once(&mut is_new_for_bnc, canonical_bool(field.varint()?)?)?,
            _ => {},
        }
    }
    let snapshot = TableDataListSnapshot {
        list_type: list_type.ok_or_else(DecodeError::invalid)?,
        next_list_id: next_list_id.ok_or_else(DecodeError::invalid)?,
        is_new_for_bnc,
    };
    budget.message(source, depth)?;
    let view: projection::TableDataListArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.list_type != snapshot.list_type
        || view.next_list_id != snapshot.next_list_id
        || view.is_new_for_bnc != snapshot.is_new_for_bnc
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_table_data_list_entry(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableDataListEntrySnapshot<'_>, DecodeError> {
    Ok(decode_table_data_list_entry_with_report(source, options)?.0)
}

pub fn decode_table_data_list_entry_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableDataListEntrySnapshot<'_>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_table_data_list_entry_in(source, &mut budget, 1)?;
    Ok((snapshot, budget.report()))
}

pub(super) fn decode_table_data_list_entry_in<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<TableDataListEntrySnapshot<'source>, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut key = None;
    let mut ref_count = None;
    let mut string_value = None;
    let mut reference = None;
    let mut formula = None;
    let mut format = None;
    let mut custom_format = None;
    let mut rich_text_payload = None;
    let mut comment_storage = None;
    let mut import_warning_set = None;
    let mut cell_spec = None;
    let mut raw_reference = None;
    let mut raw_rich_text = None;
    let mut raw_comment = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut key, canonical_u32(field.varint()?)?)?,
            2 => set_once(&mut ref_count, canonical_u32(field.varint()?)?)?,
            3 => {
                let raw = field.bytes()?;
                set_once(&mut string_value, strict_utf8(raw, budget)?)?;
            },
            4 => {
                let raw = field.bytes()?;
                set_once(&mut reference, decode_reference(raw, budget, child_depth)?)?;
                raw_reference = Some(raw);
            },
            5 => {
                let raw = field.bytes()?;
                if formula.is_some() {
                    return Err(DecodeError::invalid());
                }
                scan_opaque_message(raw, budget, child_depth)?;
                formula = Some(raw);
            },
            6 => {
                let raw = field.bytes()?;
                if format.is_some() {
                    return Err(DecodeError::invalid());
                }
                scan_opaque_message(raw, budget, child_depth)?;
                format = Some(raw);
            },
            8 => {
                let raw = field.bytes()?;
                if custom_format.is_some() {
                    return Err(DecodeError::invalid());
                }
                scan_opaque_message(raw, budget, child_depth)?;
                custom_format = Some(raw);
            },
            9 => {
                let raw = field.bytes()?;
                set_once(
                    &mut rich_text_payload,
                    decode_reference(raw, budget, child_depth)?,
                )?;
                raw_rich_text = Some(raw);
            },
            10 => {
                let raw = field.bytes()?;
                set_once(
                    &mut comment_storage,
                    decode_reference(raw, budget, child_depth)?,
                )?;
                raw_comment = Some(raw);
            },
            11 => {
                let raw = field.bytes()?;
                if import_warning_set.is_some() {
                    return Err(DecodeError::invalid());
                }
                scan_opaque_message(raw, budget, child_depth)?;
                import_warning_set = Some(raw);
            },
            12 => {
                let raw = field.bytes()?;
                if cell_spec.is_some() {
                    return Err(DecodeError::invalid());
                }
                scan_opaque_message(raw, budget, child_depth)?;
                cell_spec = Some(raw);
            },
            _ => {},
        }
    }
    let snapshot = TableDataListEntrySnapshot {
        key: key.ok_or_else(DecodeError::invalid)?,
        ref_count: ref_count.ok_or_else(DecodeError::invalid)?,
        string_value,
        reference,
        formula,
        format,
        custom_format,
        rich_text_payload,
        comment_storage,
        import_warning_set,
        cell_spec,
    };
    budget.message(source, depth)?;
    let view: projection::TableDataListEntryArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.key != snapshot.key
        || view.ref_count != snapshot.ref_count
        || view.string_value != snapshot.string_value
        || view.reference != raw_reference
        || view.formula != snapshot.formula
        || view.format != snapshot.format
        || view.custom_format != snapshot.custom_format
        || view.rich_text_payload != raw_rich_text
        || view.comment_storage != raw_comment
        || view.import_warning_set != snapshot.import_warning_set
        || view.cell_spec != snapshot.cell_spec
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_table_data_list_segment(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableDataListSegmentSnapshot<'_>, DecodeError> {
    Ok(decode_table_data_list_segment_with_report(source, options)?.0)
}

pub fn decode_table_data_list_segment_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableDataListSegmentSnapshot<'_>, DecodeReport), DecodeError> {
    decode_table_data_list_segment_with_visitor(source, options, &mut ())
}

pub fn decode_table_data_list_segment_with_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
) -> Result<(TableDataListSegmentSnapshot<'source>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_table_data_list_segment_in(source, &mut budget, 1, visitor)?;
    Ok((snapshot, budget.report()))
}

fn decode_table_data_list_segment_in<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
    visitor: &mut dyn StorageVisitor,
) -> Result<TableDataListSegmentSnapshot<'source>, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut list_type = None;
    let mut key_range = None;
    let mut key_range_location = None;
    let mut key_range_length = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut list_type, canonical_int32(field.varint()?)?)?,
            2 => {
                let raw = field.bytes()?;
                if key_range.is_some() {
                    return Err(DecodeError::invalid());
                }
                let (location, length) = decode_range(raw, budget, child_depth)?;
                key_range = Some(raw);
                key_range_location = Some(location);
                key_range_length = Some(length);
            },
            3 => {
                let raw = field.bytes()?;
                let snapshot = decode_table_data_list_entry_in(raw, budget, child_depth)?;
                visitor.visit_list_entry_record(TableDataListEntryRecord { raw, snapshot })?;
            },
            _ => {},
        }
    }
    let snapshot = TableDataListSegmentSnapshot {
        list_type: list_type.ok_or_else(DecodeError::invalid)?,
        key_range: key_range.ok_or_else(DecodeError::invalid)?,
        key_range_location: key_range_location.ok_or_else(DecodeError::invalid)?,
        key_range_length: key_range_length.ok_or_else(DecodeError::invalid)?,
    };
    budget.message(source, depth)?;
    let view: projection::TableDataListSegmentArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.list_type != snapshot.list_type || view.key_range != snapshot.key_range {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

fn decode_range(source: &[u8], budget: &mut Budget, depth: u32) -> Result<(u32, u32), DecodeError> {
    budget.message(source, depth)?;
    let mut location = None;
    let mut length = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut location, canonical_u32(field.varint()?)?)?,
            2 => set_once(&mut length, canonical_u32(field.varint()?)?)?,
            _ => {},
        }
    }
    Ok((
        location.ok_or_else(DecodeError::invalid)?,
        length.ok_or_else(DecodeError::invalid)?,
    ))
}
