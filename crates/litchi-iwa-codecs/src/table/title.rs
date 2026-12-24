//! Strict generated-free routing for Numbers table-title settings.
//!
//! One handwritten pass validates every protobuf record before Buffa observes
//! the payload. Buffa then supplies a borrowed lazy-view cross-check for the
//! three scalar title fields and for each selected `TSP.Reference`. Generated
//! values never escape this module and caller-owned bytes remain authoritative
//! for preservation and rewriting.

use core::fmt;

use buffa::DecodeOptions as BuffaDecodeOptions;

use litchi_iwa_protos::buffa_numbers_sheet_order_generated::LitchiIwaProjection as reference_projection;
use litchi_iwa_protos::buffa_numbers_table_title_generated::LitchiIwaProjection as title_projection;

const TABLE_NAME_ENABLED_FIELD: u32 = 22;
const TABLE_NAME_STYLE_FIELD: u32 = 30;
const TABLE_NAME_HEIGHT_FIELD: u32 = 33;
const TABLE_NAME_SHAPE_STYLE_FIELD: u32 = 36;
const TABLE_NAME_BORDER_ENABLED_FIELD: u32 = 37;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;
const MAX_RECURSION: u32 = 64;
const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;
const MIN_SIGN_EXTENDED_I32: u64 = 0xffff_ffff_8000_0000;

/// Finite aggregate policy for one table-model title projection.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_references: usize,
}

impl DecodeOptions {
    /// Construct an explicit bytes/fields/work/nesting/reference policy.
    #[must_use]
    pub const fn new(
        max_message_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
        max_references: usize,
    ) -> Self {
        Self {
            max_message_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_references,
        }
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            .with_unknown_field_limit(self.max_fields)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(
                self.max_message_bytes,
            ))
            .with_recursion_limit(self.recursion_limit)
    }
}

/// Successful exact consumption for transaction-budget aggregation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    reference_bytes: usize,
}

impl DecodeReport {
    /// Encoded field records inspected by the strict root/reference traversal.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Bytes inspected by strict and Buffa root/reference passes.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Greatest protobuf message or unknown-group depth reached.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Present table-title style reference occurrences.
    #[must_use]
    pub const fn references(self) -> usize {
        self.references
    }

    /// Aggregate bytes inside selected reference envelopes.
    #[must_use]
    pub const fn reference_bytes(self) -> usize {
        self.reference_bytes
    }
}

/// Typed finite resource failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// The owner payload or configured Buffa message ceiling is too large.
    Bytes { observed: usize, maximum: usize },
    /// Selected style-reference occurrences exceed their finite ceiling.
    References { observed: usize, maximum: usize },
    /// Aggregate encoded fields exceed their finite ceiling.
    Fields { observed: usize, maximum: usize },
    /// Strict plus Buffa traversal work exceeds its finite ceiling.
    Work { observed: usize, maximum: usize },
    /// Configured or traversed nesting exceeds its finite ceiling.
    Nesting { observed: u32, maximum: u32 },
}

/// Strict table-title decode failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    limit: Option<DecodeLimit>,
}

impl DecodeError {
    /// Return the exact resource observation for a limit failure.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        self.limit
    }

    const fn invalid() -> Self {
        Self { limit: None }
    }

    const fn limited(limit: DecodeLimit) -> Self {
        Self { limit: Some(limit) }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("invalid Numbers table-title payload")
    }
}

impl std::error::Error for DecodeError {}

/// Generated-free exact scalar projection of one native `TSP.Reference`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ReferenceSnapshot {
    identifier: u64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
}

impl ReferenceSnapshot {
    /// Required, non-zero native object identifier.
    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }

    /// Optional legacy object-type hint with source presence retained.
    #[must_use]
    pub const fn deprecated_type(self) -> Option<i32> {
        self.deprecated_type
    }

    /// Optional legacy external marker with source presence retained.
    #[must_use]
    pub const fn deprecated_is_external(self) -> Option<bool> {
        self.deprecated_is_external
    }
}

/// Presence-preserving title settings and rendering prerequisites.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableTitleSettingsSnapshot {
    table_name_enabled: Option<bool>,
    table_name_style: Option<ReferenceSnapshot>,
    table_name_height_bits: Option<u64>,
    table_name_shape_style: Option<ReferenceSnapshot>,
    table_name_border_enabled: Option<bool>,
}

impl TableTitleSettingsSnapshot {
    /// Optional native title-visibility flag from field 22.
    #[must_use]
    pub const fn table_name_enabled(self) -> Option<bool> {
        self.table_name_enabled
    }

    /// Optional native title paragraph-style reference from field 30.
    #[must_use]
    pub const fn table_name_style(self) -> Option<ReferenceSnapshot> {
        self.table_name_style
    }

    /// Exact IEEE-754 bits of the optional title height from field 33.
    #[must_use]
    pub const fn table_name_height_bits(self) -> Option<u64> {
        self.table_name_height_bits
    }

    /// Optional native title shape-style reference from field 36.
    #[must_use]
    pub const fn table_name_shape_style(self) -> Option<ReferenceSnapshot> {
        self.table_name_shape_style
    }

    /// Optional native title-outline flag from field 37.
    #[must_use]
    pub const fn table_name_border_enabled(self) -> Option<bool> {
        self.table_name_border_enabled
    }
}

/// Decode title settings and prerequisites without exposing generated values.
pub fn decode_table_title_settings(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableTitleSettingsSnapshot, DecodeError> {
    Ok(decode_table_title_settings_with_report(source, options)?.0)
}

/// Decode title settings and return exact aggregate resource consumption.
pub fn decode_table_title_settings_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableTitleSettingsSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    budget.charge_work(source.len())?;
    let strict = strict_root(source, &mut budget)?;

    budget.charge_work(source.len())?;
    let view: title_projection::TableTitleSettingsArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.table_name_enabled != strict.snapshot.table_name_enabled
        || view.table_name_height_bits != strict.snapshot.table_name_height_bits
        || view.table_name_border_enabled != strict.snapshot.table_name_border_enabled
    {
        return Err(DecodeError::invalid());
    }

    if let Some(reference) = strict.table_name_style {
        crosscheck_reference(reference, strict.snapshot.table_name_style, &mut budget)?;
    }
    if let Some(reference) = strict.table_name_shape_style {
        crosscheck_reference(
            reference,
            strict.snapshot.table_name_shape_style,
            &mut budget,
        )?;
    }
    Ok((strict.snapshot, budget.report()))
}

#[derive(Debug, Clone, Copy)]
struct StrictRoot<'source> {
    snapshot: TableTitleSettingsSnapshot,
    table_name_style: Option<&'source [u8]>,
    table_name_shape_style: Option<&'source [u8]>,
}

fn strict_root<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<StrictRoot<'source>, DecodeError> {
    let mut snapshot = TableTitleSettingsSnapshot {
        table_name_enabled: None,
        table_name_style: None,
        table_name_height_bits: None,
        table_name_shape_style: None,
        table_name_border_enabled: None,
    };
    let mut table_name_style = None;
    let mut table_name_shape_style = None;
    let mut remaining = source;
    while let Some(field) = next_root_field(&mut remaining, budget, 1)? {
        match field.number {
            TABLE_NAME_ENABLED_FIELD => {
                if snapshot.table_name_enabled.is_some() {
                    return Err(DecodeError::invalid());
                }
                snapshot.table_name_enabled = Some(canonical_bool(field.varint()?)?);
            },
            TABLE_NAME_STYLE_FIELD => {
                if table_name_style.is_some() {
                    return Err(DecodeError::invalid());
                }
                let payload = field.length_delimited()?;
                budget.charge_reference(payload.len())?;
                budget.charge_work(payload.len())?;
                let reference = strict_reference(payload, budget, 2)?;
                table_name_style = Some(payload);
                snapshot.table_name_style = Some(reference);
            },
            TABLE_NAME_HEIGHT_FIELD => {
                if snapshot.table_name_height_bits.is_some() {
                    return Err(DecodeError::invalid());
                }
                snapshot.table_name_height_bits = Some(field.fixed64()?);
            },
            TABLE_NAME_SHAPE_STYLE_FIELD => {
                if table_name_shape_style.is_some() {
                    return Err(DecodeError::invalid());
                }
                let payload = field.length_delimited()?;
                budget.charge_reference(payload.len())?;
                budget.charge_work(payload.len())?;
                let reference = strict_reference(payload, budget, 2)?;
                table_name_shape_style = Some(payload);
                snapshot.table_name_shape_style = Some(reference);
            },
            TABLE_NAME_BORDER_ENABLED_FIELD => {
                if snapshot.table_name_border_enabled.is_some() {
                    return Err(DecodeError::invalid());
                }
                snapshot.table_name_border_enabled = Some(canonical_bool(field.varint()?)?);
            },
            _ => {},
        }
    }
    Ok(StrictRoot {
        snapshot,
        table_name_style,
        table_name_shape_style,
    })
}

fn strict_reference(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<ReferenceSnapshot, DecodeError> {
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    let mut remaining = source;
    while let Some(field) = next_root_field(&mut remaining, budget, depth)? {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                if identifier.is_some() {
                    return Err(DecodeError::invalid());
                }
                let value = field.varint()?;
                if value == 0 {
                    return Err(DecodeError::invalid());
                }
                identifier = Some(value);
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                if deprecated_type.is_some() {
                    return Err(DecodeError::invalid());
                }
                deprecated_type = Some(canonical_int32(field.varint()?)?);
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                if deprecated_is_external.is_some() {
                    return Err(DecodeError::invalid());
                }
                deprecated_is_external = Some(canonical_bool(field.varint()?)?);
            },
            _ => {},
        }
    }
    Ok(ReferenceSnapshot {
        identifier: identifier.ok_or_else(DecodeError::invalid)?,
        deprecated_type,
        deprecated_is_external,
    })
}

fn crosscheck_reference(
    source: &[u8],
    strict: Option<ReferenceSnapshot>,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let strict = strict.ok_or_else(DecodeError::invalid)?;
    budget.charge_work(source.len())?;
    let view: reference_projection::NumbersSheetReferenceArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if !view.has_identifier()
        || view.identifier != strict.identifier
        || view.deprecated_type != strict.deprecated_type
        || view.deprecated_is_external != strict.deprecated_is_external
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

#[derive(Clone, Copy)]
struct StrictField<'source> {
    number: u32,
    wire_type: u8,
    value: StrictValue<'source>,
}

impl<'source> StrictField<'source> {
    fn varint(self) -> Result<u64, DecodeError> {
        match self.value {
            StrictValue::Varint(value) if self.wire_type == 0 => Ok(value),
            StrictValue::Varint(_)
            | StrictValue::Fixed64(_)
            | StrictValue::LengthDelimited(_)
            | StrictValue::Group
            | StrictValue::Fixed32 => Err(DecodeError::invalid()),
        }
    }

    fn fixed64(self) -> Result<u64, DecodeError> {
        match self.value {
            StrictValue::Fixed64(value) if self.wire_type == 1 => Ok(value),
            StrictValue::Varint(_)
            | StrictValue::Fixed64(_)
            | StrictValue::LengthDelimited(_)
            | StrictValue::Group
            | StrictValue::Fixed32 => Err(DecodeError::invalid()),
        }
    }

    fn length_delimited(self) -> Result<&'source [u8], DecodeError> {
        match self.value {
            StrictValue::LengthDelimited(value) if self.wire_type == 2 => Ok(value),
            StrictValue::Varint(_)
            | StrictValue::Fixed64(_)
            | StrictValue::LengthDelimited(_)
            | StrictValue::Group
            | StrictValue::Fixed32 => Err(DecodeError::invalid()),
        }
    }
}

#[derive(Clone, Copy)]
enum StrictValue<'source> {
    Varint(u64),
    Fixed64(u64),
    LengthDelimited(&'source [u8]),
    Group,
    Fixed32,
}

enum ParseItem<'source> {
    Field(StrictField<'source>),
    EndGroup(u32),
}

fn next_root_field<'source>(
    source: &mut &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<StrictField<'source>>, DecodeError> {
    match parse_field(source, budget, depth)? {
        Some(ParseItem::Field(field)) => Ok(Some(field)),
        Some(ParseItem::EndGroup(_)) => Err(DecodeError::invalid()),
        None => Ok(None),
    }
}

fn parse_field<'source>(
    source: &mut &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<ParseItem<'source>>, DecodeError> {
    if source.is_empty() {
        return Ok(None);
    }
    budget.observe_depth(depth)?;
    budget.charge_field()?;
    let tag = take_varint(source)?;
    let number = u32::try_from(tag >> 3).map_err(|_conversion| DecodeError::invalid())?;
    let wire_type = u8::try_from(tag & 7).map_err(|_conversion| DecodeError::invalid())?;
    if number == 0 || number > MAX_FIELD_NUMBER {
        return Err(DecodeError::invalid());
    }
    let value = match wire_type {
        0 => StrictValue::Varint(take_varint(source)?),
        1 => StrictValue::Fixed64(u64::from_le_bytes(
            take(source, 8)?
                .try_into()
                .map_err(|_length| DecodeError::invalid())?,
        )),
        2 => {
            let length = usize::try_from(take_varint(source)?)
                .map_err(|_conversion| DecodeError::invalid())?;
            StrictValue::LengthDelimited(take(source, length)?)
        },
        3 => {
            let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
            skip_group(source, number, budget, child_depth)?;
            StrictValue::Group
        },
        4 => return Ok(Some(ParseItem::EndGroup(number))),
        5 => {
            take(source, 4)?;
            StrictValue::Fixed32
        },
        _ => return Err(DecodeError::invalid()),
    };
    Ok(Some(ParseItem::Field(StrictField {
        number,
        wire_type,
        value,
    })))
}

fn skip_group(
    source: &mut &[u8],
    expected_number: u32,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    loop {
        match parse_field(source, budget, depth)? {
            Some(ParseItem::Field(_)) => {},
            Some(ParseItem::EndGroup(number)) if number == expected_number => return Ok(()),
            Some(ParseItem::EndGroup(_)) | None => return Err(DecodeError::invalid()),
        }
    }
}

fn take<'source>(source: &mut &'source [u8], amount: usize) -> Result<&'source [u8], DecodeError> {
    if source.len() < amount {
        return Err(DecodeError::invalid());
    }
    let (selected, remaining) = source.split_at(amount);
    *source = remaining;
    Ok(selected)
}

fn take_varint(source: &mut &[u8]) -> Result<u64, DecodeError> {
    let original = *source;
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *original.get(index).ok_or_else(DecodeError::invalid)?;
        if index == 9 && byte > 1 {
            return Err(DecodeError::invalid());
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let consumed = index + 1;
            if encoded_varint_len(value) != consumed {
                return Err(DecodeError::invalid());
            }
            *source = &original[consumed..];
            return Ok(value);
        }
    }
    Err(DecodeError::invalid())
}

const fn encoded_varint_len(value: u64) -> usize {
    if value == 0 {
        1
    } else {
        (64usize - value.leading_zeros() as usize).div_ceil(7)
    }
}

fn canonical_int32(value: u64) -> Result<i32, DecodeError> {
    if let Ok(positive) = i32::try_from(value) {
        return Ok(positive);
    }
    if value < MIN_SIGN_EXTENDED_I32 {
        return Err(DecodeError::invalid());
    }
    i32::try_from(i64::from_ne_bytes(value.to_ne_bytes()))
        .map_err(|_conversion| DecodeError::invalid())
}

fn canonical_bool(value: u64) -> Result<bool, DecodeError> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeError::invalid()),
    }
}

struct Budget {
    options: DecodeOptions,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    reference_bytes: usize,
}

impl Budget {
    fn new(source: &[u8], options: DecodeOptions) -> Result<Self, DecodeError> {
        let hard_bytes = usize::try_from(buffa::MAX_MESSAGE_BYTES)
            .map_err(|_conversion| DecodeError::invalid())?;
        if options.max_message_bytes > hard_bytes {
            return Err(DecodeError::limited(DecodeLimit::Bytes {
                observed: options.max_message_bytes,
                maximum: hard_bytes,
            }));
        }
        if source.len() > options.max_message_bytes {
            return Err(DecodeError::limited(DecodeLimit::Bytes {
                observed: source.len(),
                maximum: options.max_message_bytes,
            }));
        }
        if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: options.recursion_limit,
                maximum: MAX_RECURSION,
            }));
        }
        let mut budget = Self {
            options,
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            references: 0,
            reference_bytes: 0,
        };
        budget.observe_depth(1)?;
        Ok(budget)
    }

    fn charge_field(&mut self) -> Result<(), DecodeError> {
        let observed = self.fields.saturating_add(1);
        if observed > self.options.max_fields {
            return Err(DecodeError::limited(DecodeLimit::Fields {
                observed,
                maximum: self.options.max_fields,
            }));
        }
        self.fields = observed;
        Ok(())
    }

    fn charge_reference(&mut self, bytes: usize) -> Result<(), DecodeError> {
        let observed = self.references.saturating_add(1);
        if observed > self.options.max_references {
            return Err(DecodeError::limited(DecodeLimit::References {
                observed,
                maximum: self.options.max_references,
            }));
        }
        self.references = observed;
        self.reference_bytes = self
            .reference_bytes
            .checked_add(bytes)
            .ok_or_else(DecodeError::invalid)?;
        Ok(())
    }

    fn charge_work(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.work_bytes.saturating_add(amount);
        if observed > self.options.max_work_bytes {
            return Err(DecodeError::limited(DecodeLimit::Work {
                observed,
                maximum: self.options.max_work_bytes,
            }));
        }
        self.work_bytes = observed;
        Ok(())
    }

    fn observe_depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        if depth > self.options.recursion_limit {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.recursion_limit,
            }));
        }
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }

    const fn report(&self) -> DecodeReport {
        DecodeReport {
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            references: self.references,
            reference_bytes: self.reference_bytes,
        }
    }
}

#[cfg(test)]
mod tests;
