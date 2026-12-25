//! Strict generated-free projection for Numbers control-cell popup menus.
//!
//! The native `PopUpMenuModel` contains a deprecated repeated field and a
//! repeated `TSCE.CellValueArchive` field.  This module deliberately parses
//! those repeated records by borrowing the caller's bytes; the hidden Buffa
//! sidecar contains only singular parity envelopes and cannot materialize
//! input-width collections.  Unknown fields/groups are retained by raw source
//! spans, while every known field is checked for canonical wire shape before
//! a semantic snapshot is published.
//! Control-list refcount validation remains in
//! [`crate::table::cells::storage`]; this codec owns the selected
//! `PopUpMenuModel` and `CellSpecArchive` payloads.

use core::{fmt, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod decimal;
use decimal::number_format_field_len;
pub use decimal::{
    NumberFormatSnapshot, NumberFormatWrite, PreparedNumberFormatRewrite,
    PreparedNumberFormatWrite, canonical_number_format, decode_number_format,
    decode_number_format_with_report, prepare_number_format_append, prepare_number_format_rewrite,
    prepare_number_format_write, rewrite_number_format, rewrite_table_cell_number_format,
};
pub(crate) use decimal::{
    canonical_decimal_format, decode_decimal_format, decode_decimal_format_with_report,
    prepare_decimal_format_rewrite, prepare_decimal_format_write, rewrite_decimal_format,
};

mod text;
pub(crate) use text::{
    PreparedTextFormatRewrite, PreparedTextFormatWrite, TextFormatSnapshot, TextFormatWrite,
    canonical_text_format, decode_text_format, decode_text_format_with_report,
    prepare_text_format_rewrite, prepare_text_format_write, rewrite_text_format,
};

mod currency;
pub(crate) use currency::{
    CurrencyFormatSnapshot, CurrencyFormatWrite, PreparedCurrencyFormatRewrite,
    PreparedCurrencyFormatWrite, canonical_currency_format, decode_currency_format,
    decode_currency_format_with_report, prepare_currency_format_rewrite,
    prepare_currency_format_write, rewrite_currency_format,
};

mod fraction;
pub(crate) use fraction::{
    FractionFormatSnapshot, FractionFormatWrite, PreparedFractionFormatRewrite,
    PreparedFractionFormatWrite, canonical_fraction_format, decode_fraction_format,
    decode_fraction_format_with_report, prepare_fraction_format_rewrite,
    prepare_fraction_format_write, rewrite_fraction_format,
};

mod date_time;
pub(crate) use date_time::{
    DateTimeFormatSnapshot, DateTimeFormatWrite, PreparedDateTimeFormatRewrite,
    PreparedDateTimeFormatWrite, canonical_date_time_format, decode_date_time_format,
    decode_date_time_format_with_report, prepare_date_time_format_rewrite,
    prepare_date_time_format_write, rewrite_date_time_format,
};

mod duration;
pub(crate) use duration::{
    DurationFormatSnapshot, DurationFormatWrite, PreparedDurationFormatRewrite,
    PreparedDurationFormatWrite, canonical_duration_format, decode_duration_format,
    decode_duration_format_with_report, prepare_duration_format_rewrite,
    prepare_duration_format_write, rewrite_duration_format,
};

mod read;
use read::{
    buffa_cell_spec_parity, parse_cell_spec, parse_cell_value_for_iterator,
    parse_control_cell_spec, parse_control_format, parse_popup_model_with_visitor, set_bool,
};

mod wire;
use wire::{
    Budget, Field, emit_fixed64_field, emit_len_field, emit_len_field_header, emit_varint_field,
    encoded_varint_len, parse_one_field, parse_one_field_limited, read_varint, read_varint_relaxed,
};

mod requirements;
pub use requirements::{RewriteExecutionLimits, RewriteExecutionRequirements, RewriteOutput};
use requirements::{check_options, check_requirements, report_from_requirements};

mod write;
pub use write::{
    ControlFormatWrite, PreparedCellSpecWrite, PreparedControlCellSpecWrite,
    PreparedControlFormatWrite, PreparedPopUpMenuModelWrite, canonical_cell_spec,
    canonical_control_cell_spec, canonical_control_format, canonical_control_format_fields,
    canonical_popup_menu_model, prepare_cell_spec_write, prepare_control_cell_spec_write,
    prepare_control_format_write, prepare_control_format_write_fields,
    prepare_popup_menu_model_write, rewrite_cell_spec, rewrite_control_cell_spec,
    rewrite_control_format, rewrite_control_format_fields, rewrite_popup_menu_model,
};

mod emit;
use emit::{
    cell_spec_output_len, control_cell_spec_output_len, control_format_field_count,
    control_format_output_len, control_format_text_bytes, emit_cell_spec, emit_control_cell_spec,
    emit_control_format, emit_popup_model, length_field_len, popup_model_output_len,
    popup_model_work_bytes, validate_control_cell_spec_values, validate_control_format_write,
    validate_text,
};

const POPUP_ITEM_FIELD: u32 = 2;
const POPUP_DEPRECATED_ITEM_FIELD: u32 = 1;
const CELL_VALUE_TYPE_FIELD: u32 = 1;
const CELL_VALUE_STRING_FIELD: u32 = 5;
const STRING_VALUE_FIELD: u32 = 1;
const STRING_FORMAT_FIELD: u32 = 2;
const STRING_IMPLICIT_FIELD: u32 = 3;
const STRING_EXPLICIT_FIELD: u32 = 4;
const STRING_REGEX_FIELD: u32 = 5;
const STRING_CASE_SENSITIVE_REGEX_FIELD: u32 = 6;
const FORMAT_TYPE_FIELD: u32 = 1;
const CELL_SPEC_INTERACTION_FIELD: u32 = 1;
const CELL_SPEC_MODEL_FIELD: u32 = 6;
const CELL_SPEC_FIRST_FIELD: u32 = 7;
const CELL_SPEC_FORMULA_FIELD: u32 = 2;
const CELL_SPEC_DEPRECATED_LABEL_FIELD: u32 = 8;
const FORMAT_DECIMAL_PLACES_FIELD: u32 = 2;
const FORMAT_CURRENCY_CODE_FIELD: u32 = 3;
const FORMAT_NEGATIVE_STYLE_FIELD: u32 = 4;
const FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD: u32 = 5;
const FORMAT_USE_ACCOUNTING_STYLE_FIELD: u32 = 6;
const FORMAT_DURATION_STYLE_FIELD: u32 = 7;
const FORMAT_BASE_FIELD: u32 = 8;
const FORMAT_BASE_PLACES_FIELD: u32 = 9;
const FORMAT_BASE_USE_MINUS_SIGN_FIELD: u32 = 10;
const FORMAT_FRACTION_ACCURACY_FIELD: u32 = 11;
const FORMAT_SUPPRESS_DATE_FORMAT_FIELD: u32 = 12;
const FORMAT_SUPPRESS_TIME_FORMAT_FIELD: u32 = 13;
const FORMAT_DATE_TIME_FORMAT_FIELD: u32 = 14;
const FORMAT_DURATION_UNIT_LARGEST_FIELD: u32 = 15;
const FORMAT_DURATION_UNIT_SMALLEST_FIELD: u32 = 16;
const FORMAT_USE_AUTOMATIC_DURATION_UNITS_FIELD: u32 = 40;
const FORMAT_REQUIRES_FRACTION_REPLACEMENT_FIELD: u32 = 20;
const FORMAT_CONTROL_MINIMUM_FIELD: u32 = 21;
const FORMAT_CONTROL_MAXIMUM_FIELD: u32 = 22;
const FORMAT_CONTROL_INCREMENT_FIELD: u32 = 23;
const FORMAT_CONTROL_FORMAT_TYPE_FIELD: u32 = 24;
const FORMAT_SLIDER_ORIENTATION_FIELD: u32 = 25;
const FORMAT_SLIDER_POSITION_FIELD: u32 = 26;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_TYPE_FIELD: u32 = 2;
const REFERENCE_EXTERNAL_FIELD: u32 = 3;
const POPUP_INTERACTION_TYPE: u32 = 7;
/// Native interaction type for a stepper control.
pub const STEPPER_INTERACTION_TYPE: u32 = 4;
/// Native interaction type for a slider control.
pub const SLIDER_INTERACTION_TYPE: u32 = 5;
/// Native interaction type for a star-rating control.
pub const STAR_RATING_INTERACTION_TYPE: u32 = 6;
/// Native interaction type for a checkbox control.
pub const CHECKBOX_INTERACTION_TYPE: u32 = 8;
const FORMAT_TYPE_TEXT: u64 = 260;
const STRING_TYPE: u64 = 5;
const NIL_TYPE: u64 = 1;
const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;
const MAX_RECURSION: u32 = 64;

/// Finite aggregate limits for one popup-model or cell-spec operation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_output_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_references: usize,
    max_items: usize,
    max_text_bytes: usize,
}

impl DecodeOptions {
    /// Construct all finite decode and rewrite ceilings explicitly.
    #[must_use]
    pub const fn new(
        max_message_bytes: usize,
        max_output_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
        max_references: usize,
        max_items: usize,
        max_text_bytes: usize,
    ) -> Self {
        Self {
            max_message_bytes,
            max_output_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_references,
            max_items,
            max_text_bytes,
        }
    }

    /// Conservative finite limits derived from one source payload.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.checked_mul(2).unwrap_or(usize::MAX),
            bytes.checked_mul(8).unwrap_or(usize::MAX).max(1),
            bytes.checked_mul(16).unwrap_or(usize::MAX).max(1),
            MAX_RECURSION,
            bytes.max(1),
            bytes.max(1),
            bytes,
        )
    }

    /// Replace the output-byte ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Replace the item-count ceiling.
    #[must_use]
    pub const fn with_max_items(mut self, maximum: usize) -> Self {
        self.max_items = maximum;
        self
    }

    /// Replace the selected text-byte ceiling.
    #[must_use]
    pub const fn with_max_text_bytes(mut self, maximum: usize) -> Self {
        self.max_text_bytes = maximum;
        self
    }
}

/// Typed finite failure for strict popup decoding or prepared execution.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Input payload exceeded the configured source ceiling.
    InputBytes { observed: usize, maximum: usize },
    /// Candidate payload exceeded the configured output ceiling.
    OutputBytes { observed: usize, maximum: usize },
    /// Known and unknown field records exceeded the aggregate ceiling.
    Fields { observed: usize, maximum: usize },
    /// Aggregate inspected bytes exceeded the work ceiling.
    Work { observed: usize, maximum: usize },
    /// Nested message/group depth exceeded the ceiling.
    Nesting { observed: u32, maximum: u32 },
    /// Reference envelopes exceeded the aggregate ceiling.
    References { observed: usize, maximum: usize },
    /// Repeated popup values exceeded the aggregate ceiling.
    Items { observed: usize, maximum: usize },
    /// Selected UTF-8 text exceeded the aggregate ceiling.
    Text { observed: usize, maximum: usize },
    /// A fallible output or scratch reservation was refused.
    Allocation { requested: usize },
    /// Retained candidate bytes exceeded the execution ceiling.
    Retained { observed: usize, maximum: usize },
    /// Temporary scratch bytes exceeded the execution ceiling.
    Scratch { observed: usize, maximum: usize },
}

/// Strict popup codec error.  Native identifiers are intentionally omitted
/// from diagnostics to avoid leaking object-routing data.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeError {
    limit: Option<DecodeLimit>,
}

impl DecodeError {
    pub(crate) const fn invalid() -> Self {
        Self { limit: None }
    }

    const fn limited(limit: DecodeLimit) -> Self {
        Self { limit: Some(limit) }
    }

    /// Return a typed resource failure, when this error is a limit failure.
    #[must_use]
    pub const fn resource_limit(self) -> Option<DecodeLimit> {
        self.limit
    }

    /// Return the refused allocation size, if applicable.
    #[must_use]
    pub const fn allocation_requested(self) -> Option<usize> {
        match self.limit {
            Some(DecodeLimit::Allocation { requested }) => Some(requested),
            _ => None,
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("invalid Numbers table-cell popup-menu payload")
    }
}

impl std::error::Error for DecodeError {}

/// Exact aggregate consumption for one strict operation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    input_bytes: usize,
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    items: usize,
    text_bytes: usize,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}

impl DecodeReport {
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }
    #[must_use]
    pub const fn references(self) -> usize {
        self.references
    }
    #[must_use]
    pub const fn items(self) -> usize {
        self.items
    }
    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

/// A strict canonical `TSP.Reference` projection.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct ReferenceSnapshot {
    identifier: u64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
}

impl fmt::Debug for ReferenceSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("ReferenceSnapshot")
            .field("identifier", &"<redacted>")
            .field("deprecated_type", &self.deprecated_type)
            .field("deprecated_is_external", &self.deprecated_is_external)
            .finish()
    }
}

impl ReferenceSnapshot {
    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }
    #[must_use]
    pub const fn deprecated_type(self) -> Option<i32> {
        self.deprecated_type
    }
    #[must_use]
    pub const fn deprecated_is_external(self) -> Option<bool> {
        self.deprecated_is_external
    }
}

/// One borrowed popup string item.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PopUpMenuItem<'source> {
    value: &'source str,
}

impl<'source> PopUpMenuItem<'source> {
    #[must_use]
    pub const fn value(self) -> &'source str {
        self.value
    }
}

/// Borrowed semantic facts for a strict `PopUpMenuModel` payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PopUpMenuModelSnapshot<'source> {
    source: &'source [u8],
    first_nil: bool,
    item_count: usize,
    text_bytes: usize,
}

impl<'source> PopUpMenuModelSnapshot<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }
    #[must_use]
    pub const fn has_nil_sentinel(self) -> bool {
        self.first_nil
    }
    #[must_use]
    pub const fn item_count(self) -> usize {
        self.item_count
    }
    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }

    /// Iterate values without allocating an input-width collection.
    pub fn items(self) -> PopUpMenuItems<'source> {
        PopUpMenuItems {
            source: self.source,
            offset: 0,
            index: 0,
        }
    }
}

/// Borrowed iterator over popup string values.
#[derive(Debug, Clone, Copy)]
pub struct PopUpMenuItems<'source> {
    source: &'source [u8],
    offset: usize,
    index: usize,
}

impl<'source> Iterator for PopUpMenuItems<'source> {
    type Item = PopUpMenuItem<'source>;

    fn next(&mut self) -> Option<Self::Item> {
        while self.offset < self.source.len() {
            let field = parse_one_field(self.source, self.offset, 0).ok()?;
            self.offset = field.end;
            if field.number != POPUP_ITEM_FIELD {
                continue;
            }
            let payload = field.payload?;
            let value = match parse_cell_value_for_iterator(payload) {
                Ok(Some(value)) => value,
                Ok(None) => {
                    self.index = 1;
                    continue;
                },
                Err(_error) => return None,
            };
            self.index = self.index.saturating_add(1);
            return Some(PopUpMenuItem { value });
        }
        None
    }
}

/// Borrowed facts for one popup `CellSpecArchive`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CellSpecSnapshot<'source> {
    source: &'source [u8],
    interaction_type: u32,
    popup_model: ReferenceSnapshot,
    starts_with_first: bool,
}

/// Borrowed facts for one non-popup interactive `CellSpecArchive`.
///
/// The range fields are present only for slider and stepper controls.  The
/// source bytes remain authoritative, so unknown fields and groups are never
/// normalized by this projection.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ControlCellSpecSnapshot<'source> {
    source: &'source [u8],
    interaction_type: u32,
    range_control_min: Option<f64>,
    range_control_max: Option<f64>,
    range_control_inc: Option<f64>,
}

impl<'source> ControlCellSpecSnapshot<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }

    #[must_use]
    pub const fn interaction_type(self) -> u32 {
        self.interaction_type
    }

    #[must_use]
    pub const fn range_control_min(self) -> Option<f64> {
        self.range_control_min
    }

    #[must_use]
    pub const fn range_control_max(self) -> Option<f64> {
        self.range_control_max
    }

    #[must_use]
    pub const fn range_control_inc(self) -> Option<f64> {
        self.range_control_inc
    }

    /// Whether this snapshot describes a slider or stepper range control.
    #[must_use]
    pub const fn is_range_control(self) -> bool {
        matches!(
            self.interaction_type,
            SLIDER_INTERACTION_TYPE | STEPPER_INTERACTION_TYPE
        )
    }
}

/// Borrowed facts for a strict control-cell `FormatStructArchive` payload.
///
/// The control codec intentionally exposes only the fields that identify and
/// parameterize a native control.  Other fields are retained as raw source
/// bytes and are not silently re-encoded.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ControlFormatSnapshot<'source> {
    source: &'source [u8],
    format_type: u32,
    decimal_places: Option<u32>,
    currency_code: Option<&'source str>,
    negative_style: Option<u32>,
    show_thousands_separator: Option<bool>,
    use_accounting_style: Option<bool>,
    duration_style: Option<u32>,
    base: Option<u32>,
    base_places: Option<u32>,
    base_use_minus_sign: Option<bool>,
    fraction_accuracy: Option<u32>,
    suppress_date_format: Option<bool>,
    suppress_time_format: Option<bool>,
    date_time_format: Option<&'source str>,
    duration_unit_largest: Option<u32>,
    duration_unit_smallest: Option<u32>,
    control_minimum: Option<f64>,
    control_maximum: Option<f64>,
    control_increment: Option<f64>,
    control_format_type: Option<u32>,
    slider_orientation: Option<u32>,
    slider_position: Option<u32>,
}

impl<'source> ControlFormatSnapshot<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }
    #[must_use]
    pub const fn format_type(self) -> u32 {
        self.format_type
    }
    #[must_use]
    pub const fn decimal_places(self) -> Option<u32> {
        self.decimal_places
    }
    #[must_use]
    pub const fn currency_code(self) -> Option<&'source str> {
        self.currency_code
    }
    #[must_use]
    pub const fn negative_style(self) -> Option<u32> {
        self.negative_style
    }
    #[must_use]
    pub const fn show_thousands_separator(self) -> Option<bool> {
        self.show_thousands_separator
    }
    #[must_use]
    pub const fn use_accounting_style(self) -> Option<bool> {
        self.use_accounting_style
    }
    #[must_use]
    pub const fn duration_style(self) -> Option<u32> {
        self.duration_style
    }
    #[must_use]
    pub const fn base(self) -> Option<u32> {
        self.base
    }
    #[must_use]
    pub const fn base_places(self) -> Option<u32> {
        self.base_places
    }
    #[must_use]
    pub const fn base_use_minus_sign(self) -> Option<bool> {
        self.base_use_minus_sign
    }
    #[must_use]
    pub const fn fraction_accuracy(self) -> Option<u32> {
        self.fraction_accuracy
    }
    #[must_use]
    pub const fn suppress_date_format(self) -> Option<bool> {
        self.suppress_date_format
    }
    #[must_use]
    pub const fn suppress_time_format(self) -> Option<bool> {
        self.suppress_time_format
    }
    #[must_use]
    pub const fn date_time_format(self) -> Option<&'source str> {
        self.date_time_format
    }
    #[must_use]
    pub const fn duration_unit_largest(self) -> Option<u32> {
        self.duration_unit_largest
    }
    #[must_use]
    pub const fn duration_unit_smallest(self) -> Option<u32> {
        self.duration_unit_smallest
    }
    #[must_use]
    pub const fn control_minimum(self) -> Option<f64> {
        self.control_minimum
    }
    #[must_use]
    pub const fn control_maximum(self) -> Option<f64> {
        self.control_maximum
    }
    #[must_use]
    pub const fn control_increment(self) -> Option<f64> {
        self.control_increment
    }
    #[must_use]
    pub const fn control_format_type(self) -> Option<u32> {
        self.control_format_type
    }
    #[must_use]
    pub const fn slider_orientation(self) -> Option<u32> {
        self.slider_orientation
    }
    #[must_use]
    pub const fn slider_position(self) -> Option<u32> {
        self.slider_position
    }
}

impl<'source> CellSpecSnapshot<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }
    #[must_use]
    pub const fn interaction_type(self) -> u32 {
        self.interaction_type
    }
    #[must_use]
    pub const fn popup_model(self) -> ReferenceSnapshot {
        self.popup_model
    }
    #[must_use]
    pub const fn starts_with_first(self) -> bool {
        self.starts_with_first
    }
}

/// Visitor for streaming popup item values without allocating a vector.
pub trait PopUpMenuVisitor {
    /// Observe one source-borrowed string item.
    fn visit_item(&mut self, item: PopUpMenuItem<'_>) -> Result<(), DecodeError>;
}

/// Decode a popup model without exposing generated Buffa values.
pub fn decode_popup_menu_model(
    source: &[u8],
    options: DecodeOptions,
) -> Result<PopUpMenuModelSnapshot<'_>, DecodeError> {
    Ok(decode_popup_menu_model_with_report(source, options)?.0)
}

/// Decode a popup model and return its aggregate strict resource report.
pub fn decode_popup_menu_model_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(PopUpMenuModelSnapshot<'_>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = parse_popup_model_with_visitor(source, &mut budget, None)?;
    Ok((snapshot, budget.finish(0)))
}

/// Decode a popup model and stream each item to a caller-owned visitor.
pub fn decode_popup_menu_model_with_visitor<V: PopUpMenuVisitor>(
    source: &[u8],
    options: DecodeOptions,
    visitor: &mut V,
) -> Result<DecodeReport, DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let _snapshot = parse_popup_model_with_visitor(source, &mut budget, Some(visitor))?;
    Ok(budget.finish(0))
}

/// Decode a popup cell-spec archive.
pub fn decode_cell_spec(
    source: &[u8],
    options: DecodeOptions,
) -> Result<CellSpecSnapshot<'_>, DecodeError> {
    Ok(decode_cell_spec_with_report(source, options)?.0)
}

/// Decode a popup cell-spec archive with aggregate resource accounting.
pub fn decode_cell_spec_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(CellSpecSnapshot<'_>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = parse_cell_spec(source, &mut budget)?;
    if !budget.unknown_fields {
        buffa_cell_spec_parity(source, &mut budget)?;
    }
    Ok((snapshot, budget.finish(0)))
}

/// Decode a strict checkbox, star-rating, slider, or stepper cell spec.
pub fn decode_control_cell_spec(
    source: &[u8],
    options: DecodeOptions,
) -> Result<ControlCellSpecSnapshot<'_>, DecodeError> {
    Ok(decode_control_cell_spec_with_report(source, options)?.0)
}

/// Decode a strict control cell spec and return its aggregate resource report.
pub fn decode_control_cell_spec_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(ControlCellSpecSnapshot<'_>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = parse_control_cell_spec(source, &mut budget)?;
    if !budget.unknown_fields {
        buffa_cell_spec_parity(source, &mut budget)?;
    }
    Ok((snapshot, budget.finish(0)))
}

/// Decode a strict `FormatStructArchive` used by an interactive cell.
pub fn decode_control_format(
    source: &[u8],
    options: DecodeOptions,
) -> Result<ControlFormatSnapshot<'_>, DecodeError> {
    Ok(decode_control_format_with_report(source, options)?.0)
}

/// Decode a strict control format and return its aggregate resource report.
pub fn decode_control_format_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(ControlFormatSnapshot<'_>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = parse_control_format(source, &mut budget)?;
    Ok((snapshot, budget.finish(0)))
}

/// Native Numbers display-format discriminator for a plain number cell.
///
/// `FormatStructArchive` is shared by many iWork features.  This narrow
/// route intentionally accepts only the four fields that Numbers writes for
/// its plain number format; currency, date, custom, and control formats stay
/// on their respective package-owned paths.
pub const NATIVE_NUMBER_FORMAT_TYPE: u32 = 256;

/// Native Numbers display-format discriminator for a currency cell.
pub const NATIVE_CURRENCY_FORMAT_TYPE: u32 = 257;

/// Native Numbers display-format discriminator for a plain percentage cell.
pub const NATIVE_PERCENTAGE_FORMAT_TYPE: u32 = 258;

/// Native Numbers display-format discriminator for a scientific cell.
pub const NATIVE_SCIENTIFIC_FORMAT_TYPE: u32 = 259;

/// Native Numbers display-format discriminator for a Text cell.
pub const NATIVE_TEXT_FORMAT_TYPE: u32 = 260;

/// Native Numbers display-format discriminator for a date-and-time cell.
pub const NATIVE_DATE_TIME_FORMAT_TYPE: u32 = 261;

/// Native Numbers display-format discriminator for a duration cell.
pub const NATIVE_DURATION_FORMAT_TYPE: u32 = 268;

/// Native duration presentation style that uses colon-separated fields.
pub const NATIVE_DURATION_STYLE_COLON: u32 = 0;

/// Native duration presentation style that uses abbreviated unit symbols.
pub const NATIVE_DURATION_STYLE_ABBREVIATED: u32 = 1;

/// Native duration presentation style that uses complete unit names.
pub const NATIVE_DURATION_STYLE_FULL_NAMES: u32 = 2;

/// Native duration unit bit for weeks.
pub const NATIVE_DURATION_UNIT_WEEKS: u32 = 1;

/// Native duration unit bit for days.
pub const NATIVE_DURATION_UNIT_DAYS: u32 = 2;

/// Native duration unit bit for hours.
pub const NATIVE_DURATION_UNIT_HOURS: u32 = 4;

/// Native duration unit bit for minutes.
pub const NATIVE_DURATION_UNIT_MINUTES: u32 = 8;

/// Native duration unit bit for seconds.
pub const NATIVE_DURATION_UNIT_SECONDS: u32 = 16;

/// Native duration unit bit for milliseconds.
pub const NATIVE_DURATION_UNIT_MILLISECONDS: u32 = 32;

/// Maximum UTF-8 size of the native date-and-time pattern field.
pub const MAX_DATE_TIME_PATTERN_BYTES: usize = 4 * 1_024;

/// Native Numbers display-format discriminator for a fraction cell.
pub const NATIVE_FRACTION_FORMAT_TYPE: u32 = 262;

/// Native fraction accuracy for a denominator with at most one digit.
pub const NATIVE_FRACTION_UP_TO_ONE_DIGIT: u32 = u32::MAX;

/// Native fraction accuracy for a denominator with at most two digits.
pub const NATIVE_FRACTION_UP_TO_TWO_DIGITS: u32 = u32::MAX - 1;

/// Native fraction accuracy for a denominator with at most three digits.
pub const NATIVE_FRACTION_UP_TO_THREE_DIGITS: u32 = u32::MAX - 2;

/// Native fraction accuracy for halves.
pub const NATIVE_FRACTION_HALVES: u32 = 2;

/// Native fraction accuracy for quarters.
pub const NATIVE_FRACTION_QUARTERS: u32 = 4;

/// Native fraction accuracy for eighths.
pub const NATIVE_FRACTION_EIGHTHS: u32 = 8;

/// Native fraction accuracy for sixteenths.
pub const NATIVE_FRACTION_SIXTEENTHS: u32 = 16;

/// Native fraction accuracy for tenths.
pub const NATIVE_FRACTION_TENTHS: u32 = 10;

/// Native fraction accuracy for hundredths.
pub const NATIVE_FRACTION_HUNDREDTHS: u32 = 100;

/// Native negative-number style used by scientific formats.
pub const NATIVE_SCIENTIFIC_NEGATIVE_STYLE: u32 = 0;

/// Scientific formats never display a thousands separator.
pub const NATIVE_SCIENTIFIC_SHOW_THOUSANDS_SEPARATOR: bool = false;

/// Native discriminator used for automatic decimal places.
pub const NATIVE_AUTOMATIC_DECIMAL_PLACES: u32 = 253;

/// Largest fixed decimal-place value accepted by Numbers' native format.
pub const MAX_NUMBER_DECIMAL_PLACES: u32 = 30;

const NUMBER_FORMAT_TYPE_FIELD: u32 = 1;
const NUMBER_FORMAT_DECIMAL_PLACES_FIELD: u32 = 2;
const NUMBER_FORMAT_NEGATIVE_STYLE_FIELD: u32 = 4;
const NUMBER_FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD: u32 = 5;
const NUMBER_FORMAT_MAX_KNOWN_FIELD: u32 = 45;

#[cfg(test)]
mod tests;
