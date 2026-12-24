//! Strict source-preserving Numbers custom display-format protocol layer.
//!
//! The native custom-format registry is a pair of parallel repeated fields:
//! UUIDs and `TSK.CustomFormatArchive` values.  A custom archive contains
//! nested `FormatStructArchive` values and (for custom Number formats) an
//! ordered condition list.  This module keeps those collections and nested
//! records borrowed from the caller's source bytes.  A hidden Buffa lazy
//! projection checks the selected scalar/bytes shapes after the handwritten
//! scanner has completed its bounded wire preflight; no generated type is
//! part of the public API or owns a rewrite.

use core::{fmt, mem::size_of, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod formats;
pub use formats::{
    CustomConditionSnapshot, CustomConditionWrite, CustomFormatSnapshot, CustomFormatWrite,
    FormatStructSnapshot, FormatStructWrite, Uuid,
};

mod registry;
pub use registry::{
    CustomConditionIter, CustomFormatIter, CustomFormatListEntry, CustomFormatListEntryIter,
    CustomFormatListSnapshot, CustomFormatListWrite, UuidIter,
};
use registry::{list_format_payloads, list_uuid_payloads};

mod rewrite;
pub use rewrite::{
    PreparedCustomFormatListRewrite, PreparedCustomFormatListWrite, PreparedCustomFormatRewrite,
    PreparedCustomFormatWrite, canonical_custom_format, canonical_custom_format_list,
    canonical_table_cell_custom_format_list, prepare_custom_format_append,
    prepare_custom_format_list_rewrite, prepare_custom_format_list_write,
    prepare_custom_format_rewrite, prepare_custom_format_write, rewrite_custom_format,
    rewrite_custom_format_list, rewrite_table_cell_custom_format,
};

mod limits;
pub use limits::{RewriteExecutionLimits, RewriteExecutionRequirements, RewriteOutput};
use limits::{
    canonical_requirements, check_options, check_requirements, custom_format_list_materialization,
    custom_format_list_write_text_bytes, custom_format_materialization, report_from_requirements,
    rewrite_requirements, write_counts,
};

mod read;
pub use read::{
    decode_custom_format, decode_custom_format_archive, decode_custom_format_list,
    decode_custom_format_list_archive, decode_custom_format_list_with_report,
    decode_custom_format_with_report, decode_format_struct, decode_format_struct_archive,
    decode_format_struct_with_report,
};
use read::{scan_condition, scan_custom_format};

mod budget;
use budget::Budget;

mod wire;
use wire::{
    as_bool, as_u32, decode_uuid, decode_uuid_with_budget, next_raw_field, read_key,
    read_length_payload, read_u32_advance, read_varint, scan_unknown_value,
};

mod parity;
use parity::{buffa_custom_format_list_parity, buffa_custom_format_parity, buffa_format_parity};

mod validation;
use validation::{
    custom_format_list_matches_write, custom_format_matches_write, is_custom_format_type,
    validate_condition_formats, validate_custom_format_list_write, validate_custom_format_write,
    validate_name, validate_pattern, validate_pattern_for_type, validate_unique_uuids,
};

mod measure;
use measure::{
    condition_canonical_len, condition_rewrite_len, custom_format_canonical_len,
    custom_format_list_canonical_len, custom_format_list_rewrite_len, custom_format_rewrite_len,
    format_struct_canonical_fields, format_struct_canonical_len, format_struct_rewrite_len,
    uuid_canonical_len, varint_len,
};

mod emit;
use emit::{
    emit_custom_format_canonical, emit_custom_format_list_canonical,
    emit_custom_format_list_rewrite, emit_custom_format_rewrite,
};

/// Message identifier used by the Numbers custom-format registry.
pub const CUSTOM_FORMAT_REGISTRY_MESSAGE_TYPE: u32 = 222;

/// Alias retaining the archive-oriented name used by existing callers.
pub const CUSTOM_FORMAT_LIST_MESSAGE_TYPE: u32 = CUSTOM_FORMAT_REGISTRY_MESSAGE_TYPE;

/// Field on `TN.DocumentArchive` that roots the document-scoped registry.
pub const CUSTOM_FORMAT_REGISTRY_REFERENCE_FIELD: u32 = 9;

/// `TST.TableDataList.ListType::CUSTOM_FORMAT`, distinct from the registry's
/// native object/message type.
pub const CUSTOM_FORMAT_LIST_KIND: u32 = 6;

/// Native custom Number format discriminator.
pub const NATIVE_CUSTOM_NUMBER_FORMAT_TYPE: u32 = 270;

/// Native custom Text format discriminator.
pub const NATIVE_CUSTOM_TEXT_FORMAT_TYPE: u32 = 271;

/// Native custom Date & Time format discriminator.
pub const NATIVE_CUSTOM_DATE_TIME_FORMAT_TYPE: u32 = 272;

/// Native sentinel stored in `fraction_accuracy` for custom patterns.
pub const NATIVE_CUSTOM_FRACTION_SENTINEL: u32 = u32::MAX - 2;

/// Maximum UTF-8 bytes accepted for one registry name.
pub const MAX_CUSTOM_NAME_BYTES: usize = 255;

/// Maximum UTF-8 bytes accepted for one custom pattern.
pub const MAX_CUSTOM_PATTERN_BYTES: usize = 4 * 1_024;

/// Maximum ordered conditions accepted for one custom Number archive.
pub const MAX_CUSTOM_CONDITIONS: usize = 32;

const FORMAT_TYPE_FIELD: u32 = 1;
const FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD: u32 = 5;
const FORMAT_USE_ACCOUNTING_STYLE_FIELD: u32 = 6;
const FORMAT_FRACTION_ACCURACY_FIELD: u32 = 11;
const FORMAT_CUSTOM_FORMAT_STRING_FIELD: u32 = 18;
const FORMAT_SCALE_FACTOR_FIELD: u32 = 19;
const FORMAT_REQUIRES_FRACTION_REPLACEMENT_FIELD: u32 = 20;
const FORMAT_DECIMAL_WIDTH_FIELD: u32 = 27;
const FORMAT_MIN_INTEGER_WIDTH_FIELD: u32 = 28;
const FORMAT_NONSPACE_INTEGER_DIGITS_FIELD: u32 = 29;
const FORMAT_NONSPACE_DECIMAL_DIGITS_FIELD: u32 = 30;
const FORMAT_INDEX_FROM_RIGHT_FIELD: u32 = 31;
const FORMAT_HASH_DECIMAL_DIGITS_FIELD: u32 = 34;
const FORMAT_TOTAL_DECIMAL_DIGITS_FIELD: u32 = 35;
const FORMAT_IS_COMPLEX_FIELD: u32 = 36;
const FORMAT_CONTAINS_INTEGER_TOKEN_FIELD: u32 = 37;
const FORMAT_MAX_KNOWN_FIELD: u32 = 45;

const LIST_UUIDS_FIELD: u32 = 1;
const LIST_CUSTOM_FORMATS_FIELD: u32 = 2;
const ARCHIVE_NAME_FIELD: u32 = 1;
const ARCHIVE_FORMAT_TYPE_PRE_BNC_FIELD: u32 = 2;
const ARCHIVE_DEFAULT_FORMAT_FIELD: u32 = 3;
const ARCHIVE_CONDITIONS_FIELD: u32 = 4;
const ARCHIVE_FORMAT_TYPE_FIELD: u32 = 5;
const CONDITION_TYPE_FIELD: u32 = 1;
const CONDITION_VALUE_FIELD: u32 = 2;
const CONDITION_FORMAT_FIELD: u32 = 3;
const CONDITION_VALUE_DBL_FIELD: u32 = 4;
const UUID_LOWER_FIELD: u32 = 1;
const UUID_UPPER_FIELD: u32 = 2;

const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;
const MAX_RECURSION: u32 = 64;

/// Finite limits for one custom-format decode or rewrite operation.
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
    /// Construct explicit finite source, output, field, work, nesting,
    /// registry-entry, and text ceilings.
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

    /// Derive conservative finite limits from one source payload.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.checked_mul(2).unwrap_or(usize::MAX),
            bytes.checked_mul(8).unwrap_or(usize::MAX).max(1),
            bytes.checked_mul(128).unwrap_or(usize::MAX).max(1),
            MAX_RECURSION,
            bytes,
            bytes,
            bytes,
        )
    }

    /// Replace the output-byte ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Replace the maximum number of UUID registry references.
    #[must_use]
    pub const fn with_max_references(mut self, maximum: usize) -> Self {
        self.max_references = maximum;
        self
    }

    /// Replace the maximum number of custom archives and conditions.
    #[must_use]
    pub const fn with_max_items(mut self, maximum: usize) -> Self {
        self.max_items = maximum;
        self
    }

    /// Alias for [`Self::with_max_items`].
    #[must_use]
    pub const fn with_max_formats(self, maximum: usize) -> Self {
        self.with_max_items(maximum)
    }

    /// Alias for [`Self::with_max_items`].
    #[must_use]
    pub const fn with_max_conditions(self, maximum: usize) -> Self {
        self.with_max_items(maximum)
    }

    /// Replace the selected text-byte ceiling.
    #[must_use]
    pub const fn with_max_text_bytes(mut self, maximum: usize) -> Self {
        self.max_text_bytes = maximum;
        self
    }
}

/// Typed finite resource failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// The source or Buffa message ceiling was exceeded.
    InputBytes { observed: usize, maximum: usize },
    /// A candidate output exceeded its configured ceiling.
    OutputBytes { observed: usize, maximum: usize },
    /// Wire records exceeded the aggregate field ceiling.
    Fields { observed: usize, maximum: usize },
    /// Strict plus Buffa inspected bytes exceeded the work ceiling.
    Work { observed: usize, maximum: usize },
    /// Nested message/group depth exceeded the recursion ceiling.
    Nesting { observed: u32, maximum: u32 },
    /// UUID registry entries exceeded the ceiling.
    References { observed: usize, maximum: usize },
    /// Custom archives exceeded the ceiling.
    Formats { observed: usize, maximum: usize },
    /// Conditions exceeded the ceiling.
    Conditions { observed: usize, maximum: usize },
    /// Selected UTF-8 bytes exceeded the ceiling.
    Text { observed: usize, maximum: usize },
    /// A fallible output/scratch reservation was refused.
    Allocation { requested: usize },
    /// Retained source plus candidate bytes exceeded the execution ceiling.
    Retained { observed: usize, maximum: usize },
    /// Temporary scratch bytes exceeded the execution ceiling.
    Scratch { observed: usize, maximum: usize },
}

/// Strict custom-format codec failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeError {
    limit: Option<DecodeLimit>,
}

impl DecodeError {
    const fn invalid() -> Self {
        Self { limit: None }
    }

    const fn limited(limit: DecodeLimit) -> Self {
        Self { limit: Some(limit) }
    }

    /// Return the typed resource failure, when this is a limit error.
    #[must_use]
    pub const fn resource_limit(self) -> Option<DecodeLimit> {
        self.limit
    }

    /// Return a refused allocation size, if applicable.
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
        formatter.write_str("invalid Numbers custom-format payload")
    }
}

impl std::error::Error for DecodeError {}

/// Aggregate resource consumption for one strict operation.
///
/// Wire scanning itself is allocation-free, but the hidden Buffa lazy
/// projections use a `Vec` for each repeated bytes field.  `allocations` and
/// `scratch_bytes` include those temporary repeated-view collections using a
/// conservative backing-capacity bound.  The source and all selected text
/// remain borrowed; no generated owned message crosses this API.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    input_bytes: usize,
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    formats: usize,
    conditions: usize,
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
    pub const fn formats(self) -> usize {
        self.formats
    }

    #[must_use]
    pub const fn conditions(self) -> usize {
        self.conditions
    }

    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }

    /// Logical hidden Buffa repeated-view allocations performed by the
    /// strict operation.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source plus candidate bytes retained across the operation.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Conservative temporary backing storage for hidden Buffa repeated
    /// views.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

#[cfg(test)]
mod tests;
