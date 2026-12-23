//! Strict borrowed metadata projections for modern and legacy chart records.
//!
//! The modern chart record is the `TSCH.ChartArchive` extension (field
//! `10000`) carried by `TSCH.ChartDrawableArchive` (message route 5021). The
//! legacy record is `TSCH.PreUFF.ChartInfoArchive` (message route 5000). This
//! module scans those envelopes with one aggregate budget, then forces a
//! hidden Buffa lazy view over the selected scalar/bytes closure. Labels and
//! row counts stay borrowed from the original bytes; no generated message or
//! repeated-field allocation crosses this boundary.

use std::{fmt, num::NonZeroU64, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod read;
pub use read::{
    decode_legacy, decode_legacy_with_report, decode_modern, decode_modern_with_report,
};

mod wire;
use wire::{
    Budget, WireValue, next_field, parse_unchecked_field, preflight_reference, require_bool,
    require_int32,
};

/// Native message route for `TSCH.ChartDrawableArchive`.
pub const MODERN_CHART_DRAWABLE_MESSAGE_TYPE: u32 = 5021;
/// Native message route for `TSCH.PreUFF.ChartInfoArchive`.
pub const LEGACY_CHART_INFO_MESSAGE_TYPE: u32 = 5000;
/// Native message route for `TSCH.ChartNonStyleArchive`.
pub const CHART_NON_STYLE_MESSAGE_TYPE: u32 = 5023;

const MODERN_EXTENSION_FIELD: u32 = 10_000;
const MODERN_CHART_TYPE_FIELD: u32 = 1;
const MODERN_SERIES_DIRECTION_FIELD: u32 = 5;
/// `TSCH.SeriesDirection.series_direction_by_column`.
const SERIES_BY_COLUMN: u64 = 2;
const MODERN_DEFAULT_DATA_FIELD: u32 = 6;
const MODERN_GRID_FIELD: u32 = 7;
const MODERN_NON_STYLE_FIELD: u32 = 10;
const MODERN_ROW_NAME_FIELD: u32 = 1;
const MODERN_COLUMN_NAME_FIELD: u32 = 2;
const MODERN_GRID_ROW_FIELD: u32 = 3;

const LEGACY_CHART_MODEL_FIELD: u32 = 2;
const LEGACY_CHART_TYPE_FIELD: u32 = 4;
const LEGACY_NON_STYLE_FIELD: u32 = 14;
const LEGACY_MODEL_GRID_FIELD: u32 = 2;
const LEGACY_MODEL_INLINE_GRID_FIELD: u32 = 5;
const LEGACY_ROW_NAME_FIELD: u32 = 2;
const LEGACY_COLUMN_NAME_FIELD: u32 = 3;
const LEGACY_VALUE_ROW_FIELD: u32 = 4;

const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;
const MODERN_GRID_ROW_NAME: &str = "TSCH.ChartGridArchive.row_name";
const MODERN_GRID_COLUMN_NAME: &str = "TSCH.ChartGridArchive.column_name";
const LEGACY_GRID_ROW_NAME: &str = "TSCH.PreUFF.ChartGridArchive.row_name";
const LEGACY_GRID_COLUMN_NAME: &str = "TSCH.PreUFF.ChartGridArchive.column_name";
const MAX_RECURSION_LIMIT: u32 = 64;
const MAX_AUTOMATIC_LIMIT: usize = 64 * 1024 * 1024;

/// Whether a snapshot came from the modern generated chart extension or the
/// pre-UFF chart-info message.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ChartMetadataFormat {
    /// `TSCH.ChartDrawableArchive` extension field 10000.
    Modern,
    /// `TSCH.PreUFF.ChartInfoArchive`.
    Legacy,
}

/// Finite limits shared by the complete metadata decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_input_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    max_depth: u32,
    max_label_count: usize,
    max_text_bytes: usize,
}

impl DecodeOptions {
    /// Build an explicit aggregate bytes/fields/work/depth/label policy.
    #[must_use]
    pub const fn new(
        max_input_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        max_depth: u32,
        max_label_count: usize,
        max_text_bytes: usize,
    ) -> Self {
        Self {
            max_input_bytes,
            max_fields,
            max_work_bytes,
            max_depth,
            max_label_count,
            max_text_bytes,
        }
    }

    /// Build a finite policy from one caller-owned archive payload.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        let fields = bytes
            .checked_mul(8)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .clamp(1, MAX_AUTOMATIC_LIMIT);
        let work = bytes
            .checked_mul(32)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .clamp(1, MAX_AUTOMATIC_LIMIT);
        Self::new(bytes, fields, work, 16, bytes, bytes)
    }

    /// Aggregate encoded input-byte ceiling.
    #[must_use]
    pub const fn max_input_bytes(self) -> usize {
        self.max_input_bytes
    }

    /// Aggregate encoded field-visit ceiling.
    #[must_use]
    pub const fn max_fields(self) -> usize {
        self.max_fields
    }

    /// Aggregate strict-plus-Buffa work ceiling.
    #[must_use]
    pub const fn max_work_bytes(self) -> usize {
        self.max_work_bytes
    }

    /// Maximum protobuf nesting depth.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Maximum number of selected row and column labels.
    #[must_use]
    pub const fn max_label_count(self) -> usize {
        self.max_label_count
    }

    /// Maximum aggregate UTF-8 label bytes.
    #[must_use]
    pub const fn max_text_bytes(self) -> usize {
        self.max_text_bytes
    }

    /// Replace the input-byte ceiling.
    #[must_use]
    pub const fn with_max_input_bytes(mut self, maximum: usize) -> Self {
        self.max_input_bytes = maximum;
        self
    }

    /// Compatibility spelling for message-oriented callers.
    #[must_use]
    pub const fn with_max_message_bytes(self, maximum: usize) -> Self {
        self.with_max_input_bytes(maximum)
    }

    /// Replace the field-visit ceiling.
    #[must_use]
    pub const fn with_max_fields(mut self, maximum: usize) -> Self {
        self.max_fields = maximum;
        self
    }

    /// Replace the aggregate work ceiling.
    #[must_use]
    pub const fn with_max_work_bytes(mut self, maximum: usize) -> Self {
        self.max_work_bytes = maximum;
        self
    }

    /// Replace the nesting ceiling.
    #[must_use]
    pub const fn with_max_depth(mut self, maximum: u32) -> Self {
        self.max_depth = maximum;
        self
    }

    /// Compatibility spelling for callers using Buffa terminology.
    #[must_use]
    pub const fn with_recursion_limit(self, maximum: u32) -> Self {
        self.with_max_depth(maximum)
    }

    /// Replace the aggregate row/column label-count ceiling.
    #[must_use]
    pub const fn with_max_label_count(mut self, maximum: usize) -> Self {
        self.max_label_count = maximum;
        self
    }

    /// Replace the aggregate UTF-8 label-byte ceiling.
    #[must_use]
    pub const fn with_max_text_bytes(mut self, maximum: usize) -> Self {
        self.max_text_bytes = maximum;
        self
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_input_bytes)
            .with_unknown_field_limit(0)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(self.max_input_bytes))
            .with_recursion_limit(self.max_depth)
    }
}

/// A lazily reparsed borrowed list of repeated UTF-8 labels.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct LabelList<'source> {
    source: &'source [u8],
    field_number: u32,
    length: usize,
}

impl fmt::Debug for LabelList<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("LabelList")
            .field("field_number", &self.field_number)
            .field("length", &self.length)
            .field("source_len", &self.source.len())
            .finish()
    }
}

impl<'source> LabelList<'source> {
    const fn empty() -> Self {
        Self {
            source: &[],
            field_number: 0,
            length: 0,
        }
    }

    const fn new(source: &'source [u8], field_number: u32, length: usize) -> Self {
        Self {
            source,
            field_number,
            length,
        }
    }

    /// Number of validated labels.
    #[must_use]
    pub const fn len(self) -> usize {
        self.length
    }

    /// Whether no label was present.
    #[must_use]
    pub const fn is_empty(self) -> bool {
        self.length == 0
    }

    /// Return one borrowed label by ordinal.
    #[must_use]
    pub fn get(self, index: usize) -> Option<&'source str> {
        (index < self.length)
            .then(|| self.iter().nth(index))
            .flatten()
    }

    /// Iterate labels in native wire order.
    #[must_use]
    pub fn iter(self) -> LabelIter<'source> {
        LabelIter {
            remaining: self.source,
            field_number: self.field_number,
            emitted: 0,
            length: self.length,
        }
    }
}

/// Iterator returned by [`LabelList::iter`].
#[derive(Clone, Copy)]
pub struct LabelIter<'source> {
    remaining: &'source [u8],
    field_number: u32,
    emitted: usize,
    length: usize,
}

impl fmt::Debug for LabelIter<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("LabelIter")
            .field("field_number", &self.field_number)
            .field("emitted", &self.emitted)
            .field("length", &self.length)
            .field("remaining_len", &self.remaining.len())
            .finish()
    }
}

impl<'source> Iterator for LabelIter<'source> {
    type Item = &'source str;

    fn next(&mut self) -> Option<Self::Item> {
        while self.emitted < self.length && !self.remaining.is_empty() {
            let field = parse_unchecked_field(&mut self.remaining).ok()??;
            if field.number != self.field_number {
                continue;
            }
            let WireValue::LengthDelimited(bytes) = field.value else {
                return None;
            };
            let text = str::from_utf8(bytes).ok()?;
            self.emitted += 1;
            return Some(text);
        }
        None
    }
}

/// Borrowed semantic metadata selected from one chart record.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct ChartMetadataSnapshot<'source> {
    format: ChartMetadataFormat,
    chart_type: i32,
    contains_default_data: Option<bool>,
    row_labels: LabelList<'source>,
    column_labels: LabelList<'source>,
    series_count: usize,
    series_by_column: bool,
    non_style_ref: Option<NonZeroU64>,
    source: &'source [u8],
    grid_source: Option<&'source [u8]>,
}

impl fmt::Debug for ChartMetadataSnapshot<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("ChartMetadataSnapshot")
            .field("format", &self.format)
            .field("chart_type", &self.chart_type)
            .field("contains_default_data", &self.contains_default_data)
            .field("row_label_count", &self.row_labels.len())
            .field("column_label_count", &self.column_labels.len())
            .field("series_count", &self.series_count)
            .field("series_by_column", &self.series_by_column)
            .field("non_style_ref", &self.non_style_ref)
            .field("source_len", &self.source.len())
            .field("grid_source_len", &self.grid_source.map_or(0, <[u8]>::len))
            .finish()
    }
}

impl<'source> ChartMetadataSnapshot<'source> {
    /// Source format selected by the decoder.
    #[must_use]
    pub const fn format(self) -> ChartMetadataFormat {
        self.format
    }

    /// Raw native chart-kind enum value.
    #[must_use]
    pub const fn chart_type(self) -> i32 {
        self.chart_type
    }

    /// Modern default-data presence/value. Legacy records return `None`.
    #[must_use]
    pub const fn contains_default_data(self) -> Option<bool> {
        self.contains_default_data
    }

    /// Borrowed row labels.
    #[must_use]
    pub const fn row_labels(self) -> LabelList<'source> {
        self.row_labels
    }

    /// Borrowed column labels.
    #[must_use]
    pub const fn column_labels(self) -> LabelList<'source> {
        self.column_labels
    }

    /// Number of native grid rows/value rows.
    #[must_use]
    pub const fn series_count(self) -> usize {
        self.series_count
    }

    /// The data components that hold the chart's series, by its series
    /// direction: the column labels of a by-column chart, otherwise
    /// [`Self::series_count`]. Keynote's default pie is by column, with one
    /// grid row and one wedge per column.
    #[must_use]
    pub const fn series_components(self) -> usize {
        if self.series_by_column {
            self.column_labels.len()
        } else {
            self.series_count
        }
    }

    /// Optional non-style object identifier, preserving absence.
    #[must_use]
    pub const fn non_style_ref(self) -> Option<NonZeroU64> {
        self.non_style_ref
    }

    /// Exact caller-owned source bytes.
    #[must_use]
    pub const fn source(self) -> &'source [u8] {
        self.source
    }

    /// Exact embedded grid bytes, when the source contained a grid.
    #[must_use]
    pub const fn grid_source(self) -> Option<&'source [u8]> {
        self.grid_source
    }
}

/// Aggregate accounting for one complete metadata decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct DecodeReport {
    source_bytes: usize,
    fields: usize,
    work_bytes: usize,
    failure_work_bytes: usize,
    max_depth: u32,
    label_count: usize,
    text_bytes: usize,
    allocations: usize,
    retained_bytes: usize,
}

impl DecodeReport {
    /// Encoded root input bytes retained by the snapshot.
    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.source_bytes
    }

    /// Strictly visited wire fields, including unknown fields and groups.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate strict-plus-Buffa work charged before success/failure.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Additional work charged while publishing a rejected decode.
    ///
    /// `work_bytes` already includes every attempted operation, including the
    /// operation that caused the failure, so this additive field is zero.
    #[must_use]
    pub const fn failure_work_bytes(self) -> usize {
        self.failure_work_bytes
    }

    /// Maximum nested message depth observed.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Selected row/column labels visited.
    #[must_use]
    pub const fn label_count(self) -> usize {
        self.label_count
    }

    /// Aggregate UTF-8 label bytes visited.
    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }

    /// Generated-view allocations. Repeated grids remain borrowed bytes.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source bytes retained by the snapshot.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }
}

/// Resource axis rejected by strict metadata ingress.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Aggregate source bytes exceeded their ceiling.
    Bytes { observed: usize, maximum: usize },
    /// Field visits exceeded their ceiling.
    Fields { observed: usize, maximum: usize },
    /// Aggregate strict-plus-Buffa work exceeded its ceiling.
    Work { observed: usize, maximum: usize },
    /// Message nesting exceeded its ceiling.
    Nesting { observed: u32, maximum: u32 },
    /// Selected label count exceeded its ceiling.
    Labels { observed: usize, maximum: usize },
    /// Selected UTF-8 bytes exceeded their ceiling.
    Text { observed: usize, maximum: usize },
}

/// Failure from strict metadata preflight or its private Buffa view.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
    report: DecodeReport,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(buffa::DecodeError),
    Limit(DecodeLimit),
    MissingRequired(&'static str),
    DuplicateSingular(&'static str),
    NonCanonical(&'static str),
    InvalidUtf8(&'static str),
    Projection,
}

impl DecodeError {
    /// Aggregate accounting observed before this failure.
    #[must_use]
    pub const fn report(&self) -> DecodeReport {
        self.report
    }

    /// Typed resource limit, when applicable.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        match self.kind {
            DecodeErrorKind::Limit(limit) => Some(limit),
            _ => None,
        }
    }

    /// Return the missing required field, if applicable.
    #[must_use]
    pub const fn missing_required_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::MissingRequired(field) => Some(field),
            _ => None,
        }
    }

    /// Whether the modern unity extension was absent.
    #[must_use]
    pub fn is_missing_chart_extension(&self) -> bool {
        matches!(&self.kind, DecodeErrorKind::MissingRequired(field) if *field == "TSCH.ChartDrawableArchive.unity")
    }

    /// Return the duplicated singular field, if applicable.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::DuplicateSingular(field) => Some(field),
            _ => None,
        }
    }

    /// Return the canonical-wire failure reason, if applicable.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::NonCanonical(reason) => Some(reason),
            _ => None,
        }
    }

    /// Return the invalid UTF-8 field, if applicable.
    #[must_use]
    pub const fn invalid_utf8_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::InvalidUtf8(field) => Some(field),
            _ => None,
        }
    }

    /// Return the invalid reference field, if applicable.
    #[must_use]
    pub const fn invalid_reference_field(&self) -> Option<&'static str> {
        None
    }

    /// Byte-limit values used by host adapters.
    #[must_use]
    pub const fn input_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Limit(DecodeLimit::Bytes { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Field-limit values used by host adapters.
    #[must_use]
    pub const fn field_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Limit(DecodeLimit::Fields { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Work-limit values used by host adapters.
    #[must_use]
    pub const fn work_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Limit(DecodeLimit::Work { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Label-count limit values used by host adapters.
    #[must_use]
    pub const fn label_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Limit(DecodeLimit::Labels { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// UTF-8 text-limit values used by host adapters.
    #[must_use]
    pub const fn text_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Limit(DecodeLimit::Text { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Nesting-limit values used by host adapters.
    #[must_use]
    pub const fn depth_limit_values(&self) -> Option<(u32, u32)> {
        match self.kind {
            DecodeErrorKind::Limit(DecodeLimit::Nesting { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// No allocation is performed by this borrowed projection.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        None
    }

    const fn new(kind: DecodeErrorKind, report: DecodeReport) -> Self {
        Self { kind, report }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Wire(error) => error.fmt(formatter),
            DecodeErrorKind::Limit(DecodeLimit::Bytes { observed, maximum }) => write!(
                formatter,
                "chart metadata input bytes {observed} exceed maximum {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Fields { observed, maximum }) => write!(
                formatter,
                "chart metadata visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Work { observed, maximum }) => write!(
                formatter,
                "chart metadata requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "chart metadata nesting {observed} exceeds maximum {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Labels { observed, maximum }) => write!(
                formatter,
                "chart metadata contains {observed} labels; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Text { observed, maximum }) => write!(
                formatter,
                "chart metadata contains {observed} UTF-8 bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "missing required field {field}")
            },
            DecodeErrorKind::DuplicateSingular(field) => {
                write!(formatter, "duplicate singular field {field}")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::InvalidUtf8(field) => write!(formatter, "{field} is invalid UTF-8"),
            DecodeErrorKind::Projection => formatter
                .write_str("chart metadata strict preflight disagrees with the Buffa projection"),
        }
    }
}

impl std::error::Error for DecodeError {}

#[cfg(test)]
mod tests;
