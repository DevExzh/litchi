//! Strict generated-free Numbers table-cell storage projections.
//!
//! Handwritten routing owns canonical wire validation, aggregate resource
//! accounting, and repeated-field streaming. Hidden Buffa lazy views are
//! forced only as borrowed parity oracles; generated values never escape and
//! caller-owned bytes remain authoritative.

use core::{fmt, mem::size_of, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod tiles;
use tiles::decode_tile_storage_in;
pub use tiles::{
    TileRowInfoSnapshot, TileSnapshot, TileStorageSnapshot, decode_tile, decode_tile_row_info,
    decode_tile_row_info_with_report, decode_tile_storage, decode_tile_storage_with_report,
    decode_tile_storage_with_visitor, decode_tile_with_report, decode_tile_with_visitor,
};

mod spans;
pub use spans::{CellSpan, CellSpanIter, CellSpans};

mod headers;
use headers::decode_header_storage_in;
pub use headers::{
    HeaderSnapshot, HeaderStorageBucketSnapshot, HeaderStorageSnapshot, decode_header,
    decode_header_storage, decode_header_storage_bucket, decode_header_storage_bucket_with_report,
    decode_header_storage_bucket_with_visitor, decode_header_storage_with_report,
    decode_header_storage_with_visitor, decode_header_with_report,
};

mod data_lists;
use data_lists::decode_table_data_list_entry_in;
pub use data_lists::{
    TableDataListEntryRecord, TableDataListEntrySnapshot, TableDataListSegmentSnapshot,
    TableDataListSnapshot, TableDataListTypeSnapshot, decode_table_data_list,
    decode_table_data_list_entry, decode_table_data_list_entry_with_report,
    decode_table_data_list_segment, decode_table_data_list_segment_type_with_report,
    decode_table_data_list_segment_with_report, decode_table_data_list_segment_with_visitor,
    decode_table_data_list_type_with_report, decode_table_data_list_with_report,
    decode_table_data_list_with_visitor,
};

mod mutations;
pub use mutations::{
    TableDataListEntryAppend, TableDataListEntryMutation, TableDataListEntryPayload,
    TableDataListEntryRefCountEdit, TableDataListEntryRemoval, TableDataListEntryRemovalReport,
    TableDataListEntryRemovalSpec, TableDataListRewriteExecutionLimits, TableDataListRewriteReport,
    TableDataListRewriteRequirements,
};

mod header_sizes;
pub use header_sizes::{
    DecodeResourceUpperBound, HeaderSizeEdit, HeaderSizeRewritePlan, HeaderSizeRewriteReport,
    HeaderSizeRewriteRequirements, execute_header_storage_bucket_size_plan,
    plan_header_storage_bucket_sizes, rewrite_header_storage_bucket_sizes,
};
use header_sizes::{protobuf_length_delimited_prefix_len, validate_result_ceiling};

mod model;
pub use model::{
    decode_data_store, decode_data_store_compatibility_with_report,
    decode_data_store_compatibility_with_strict_storage_and_visitor,
    decode_data_store_compatibility_with_visitor, decode_data_store_dense_native_with_report,
    decode_data_store_with_report, decode_data_store_with_visitor, decode_rich_text_payload,
    decode_rich_text_payload_with_report, decode_table_model,
    decode_table_model_compatibility_with_data_store_and_visitor,
    decode_table_model_compatibility_with_report,
    decode_table_model_compatibility_with_strict_storage_and_visitor,
    decode_table_model_compatibility_with_visitor,
    decode_table_model_with_compatibility_data_store_with_report,
    decode_table_model_with_data_store_and_visitor, decode_table_model_with_report,
    decode_table_model_with_visitor,
};

mod wire;
pub(crate) use wire::{
    Budget, Field, canonical_bool, canonical_int32, canonical_u32, decode_reference, next_field,
    scan_opaque_message, take_canonical_varint,
};
use wire::{
    decode_canonical_reference, decode_reference_compatibility, default_reference, encode_key,
    encode_varint, encode_varint_array, encoded_varint_len, fallible_copy, reserve_exact, set_once,
    strict_utf8,
};

mod remove_entry;
pub use remove_entry::{remove_table_data_list_entry, remove_table_data_list_entry_with_report};

mod rewrite_entry;
pub use rewrite_entry::{
    PreparedTableDataListEntryRewrite, prepare_table_data_list_entry_rewrite,
    rewrite_table_data_list_entry,
};
use rewrite_entry::{append_length_delimited_field_length, wire_field_span};

mod references;
pub use references::{
    ControlCellSpecTableReferenceEdit, PreparedDataStoreCommentStorageTableRewrite,
    PreparedDataStoreControlCellSpecTableRewrite, PreparedTableModelCommentStorageTableRewrite,
    PreparedTableModelControlCellSpecTableRewrite, StorageReferenceRewriteExecutionLimits,
    StorageReferenceRewriteReport, StorageReferenceRewriteRequirements,
    prepare_data_store_comment_storage_table_rewrite,
    prepare_data_store_control_cell_spec_table_rewrite,
    prepare_table_model_comment_storage_table_rewrite,
    prepare_table_model_control_cell_spec_table_rewrite, rewrite_data_store_comment_storage_table,
    rewrite_data_store_control_cell_spec_table, rewrite_table_model_comment_storage_table,
    rewrite_table_model_control_cell_spec_table,
};

pub(crate) const MAX_RECURSION: u32 = 64;
pub(crate) const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;
const MIN_SIGN_EXTENDED_I32: u64 = 0xffff_ffff_8000_0000;

/// Finite aggregate policy for one storage-root traversal.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    pub(crate) max_message_bytes: usize,
    pub(crate) max_fields: usize,
    pub(crate) max_work_bytes: usize,
    pub(crate) recursion_limit: u32,
    pub(crate) max_references: usize,
    pub(crate) max_text_bytes: usize,
}

impl DecodeOptions {
    /// Construct an explicit bytes/fields/work/nesting/reference/text policy.
    #[must_use]
    pub const fn new(
        max_message_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
        max_references: usize,
        max_text_bytes: usize,
    ) -> Self {
        Self {
            max_message_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_references,
            max_text_bytes,
        }
    }

    pub(crate) fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            .with_unknown_field_limit(self.max_fields)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(
                self.max_message_bytes,
            ))
            .with_recursion_limit(self.recursion_limit)
    }
}

/// Exact successful aggregate consumption for transaction-budget merging.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    source_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    reference_bytes: usize,
    text_bytes: usize,
}

impl DecodeReport {
    /// Bytes in the caller-owned root payload.
    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.source_bytes
    }

    /// Encoded fields inspected by all strict owner/reference traversals.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Exact bytes inspected by handwritten and Buffa passes.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Greatest protobuf message or unknown-group depth reached.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Selected `TSP.Reference` occurrences.
    #[must_use]
    pub const fn references(self) -> usize {
        self.references
    }

    /// Aggregate bytes inside selected reference envelopes.
    #[must_use]
    pub const fn reference_bytes(self) -> usize {
        self.reference_bytes
    }

    /// Aggregate UTF-8 bytes in selected string fields.
    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }
}

/// Typed finite resource failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Root payload or configured Buffa ceiling is too large.
    Bytes { observed: usize, maximum: usize },
    /// Selected reference occurrences exceed their aggregate ceiling.
    References { observed: usize, maximum: usize },
    /// Selected UTF-8 bytes exceed their aggregate ceiling.
    Text { observed: usize, maximum: usize },
    /// Strictly inspected fields exceed their aggregate ceiling.
    Fields { observed: usize, maximum: usize },
    /// Handwritten plus Buffa work exceeds its aggregate ceiling.
    Work { observed: usize, maximum: usize },
    /// Configured or traversed nesting exceeds its finite ceiling.
    Nesting { observed: u32, maximum: u32 },
    /// A fallible transaction-staging allocation was refused.
    Allocation { requested: usize },
    /// Retained candidate bytes exceeded the execution ceiling.
    Retained { observed: usize, maximum: usize },
}

/// Strict table-cell storage decode failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    limit: Option<DecodeLimit>,
}

impl DecodeError {
    /// Return the exact finite resource observation, when applicable.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        self.limit
    }

    /// Requested element count for a refused staging allocation.
    #[must_use]
    pub const fn allocation_requested(&self) -> Option<usize> {
        match self.limit {
            Some(DecodeLimit::Allocation { requested }) => Some(requested),
            _ => None,
        }
    }

    /// Construct a structural failure reported by a caller-owned visitor.
    ///
    /// Visitors use this only while staging validation state; the enclosing
    /// decode remains rollback-free and publishes no partial mutation.
    #[must_use]
    pub const fn invalid_visitor_result() -> Self {
        Self { limit: None }
    }

    pub(crate) const fn invalid() -> Self {
        Self::invalid_visitor_result()
    }

    /// Construct a typed failure for a caller-owned visitor staging
    /// allocation.  Visitors can use this when `try_reserve` refuses to grow
    /// their temporary transaction state; the enclosing decode then forwards
    /// the failure without publishing partial side effects.
    #[must_use]
    pub const fn allocation(requested: usize) -> Self {
        Self::limited(DecodeLimit::Allocation { requested })
    }

    pub(crate) const fn limited(limit: DecodeLimit) -> Self {
        Self { limit: Some(limit) }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("invalid Numbers table-cell storage payload")
    }
}

impl std::error::Error for DecodeError {}

/// Generated-free scalar projection of one canonical `TSP.Reference`.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct ReferenceSnapshot {
    identifier: u64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
}

impl fmt::Debug for ReferenceSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        // Native object identifiers are routing details, not semantic data;
        // keep them out of diagnostics just like the enclosing records.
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

/// Borrowed projection of the source-built rich-text payload envelope used by
/// table-cell sidecar entries.
///
/// The cell-owner and optional range messages remain source-owned opaque
/// payloads. Their presence and framing are part of this envelope's contract;
/// the storage reference is the selected ownership edge needed by graph
/// traversal.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct RichTextPayloadSnapshot<'source> {
    storage: ReferenceSnapshot,
    range: Option<&'source [u8]>,
    cell_owner: &'source [u8],
}

impl<'source> RichTextPayloadSnapshot<'source> {
    #[must_use]
    pub const fn storage(self) -> ReferenceSnapshot {
        self.storage
    }

    #[must_use]
    pub const fn range(self) -> Option<&'source [u8]> {
        self.range
    }

    #[must_use]
    pub const fn cell_owner(self) -> &'source [u8] {
        self.cell_owner
    }
}

/// One source-ordered tile-storage record.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct TileReferenceRecord<'source> {
    raw: &'source [u8],
    tile_id: u32,
    reference: ReferenceSnapshot,
}

impl<'source> TileReferenceRecord<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
    #[must_use]
    pub const fn tile_id(self) -> u32 {
        self.tile_id
    }
    #[must_use]
    pub const fn reference(self) -> ReferenceSnapshot {
        self.reference
    }
}

/// A source-ordered selected reference record.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct ReferenceRecord<'source> {
    pub(crate) raw: &'source [u8],
    pub(crate) reference: ReferenceSnapshot,
}

/// One source-ordered, fully validated table header record.
///
/// The raw payload remains caller-owned and authoritative. `snapshot` is the
/// generated-free strict/Buffa parity result for those exact bytes.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct HeaderRecord<'source> {
    raw: &'source [u8],
    snapshot: HeaderSnapshot,
}

impl<'source> HeaderRecord<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }

    #[must_use]
    pub const fn snapshot(self) -> HeaderSnapshot {
        self.snapshot
    }
}

impl<'source> ReferenceRecord<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
    #[must_use]
    pub const fn reference(self) -> ReferenceSnapshot {
        self.reference
    }
}

/// Streaming hooks for collection fields. Default methods retain nothing.
///
/// Each callback observes a fully validated record, but it can run before the
/// enclosing owner finishes strict validation and Buffa parity. A later error
/// does not roll callbacks back. Callers must therefore stage side effects and
/// publish them only after the decode function returns `Ok`, or provide their
/// own reversible rollback discipline.
pub trait StorageVisitor {
    fn visit_tile_reference(
        &mut self,
        _record: TileReferenceRecord<'_>,
    ) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_tile_row(&mut self, _row: TileRowInfoSnapshot<'_>) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_header_bucket(&mut self, _reference: ReferenceRecord<'_>) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_header(&mut self, _header: HeaderSnapshot) -> Result<(), DecodeError> {
        Ok(())
    }
    /// Visit a validated header together with its exact source payload.
    ///
    /// The default forwards to `visit_header`, preserving existing visitor
    /// implementations. New consumers that need wire-exact mutation should
    /// override this method.
    fn visit_header_record(&mut self, record: HeaderRecord<'_>) -> Result<(), DecodeError> {
        self.visit_header(record.snapshot())
    }
    fn visit_list_entry(
        &mut self,
        _entry: TableDataListEntrySnapshot<'_>,
    ) -> Result<(), DecodeError> {
        Ok(())
    }
    /// Visit a validated list entry with its exact source payload. Older
    /// visitors continue to receive `visit_list_entry` through this default.
    fn visit_list_entry_record(
        &mut self,
        record: TableDataListEntryRecord<'_>,
    ) -> Result<(), DecodeError> {
        self.visit_list_entry(record.snapshot())
    }
    fn visit_list_segment(&mut self, _reference: ReferenceRecord<'_>) -> Result<(), DecodeError> {
        Ok(())
    }
}

impl StorageVisitor for () {}

/// Borrowed model root required by a scalar-cell proof.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct TableModelSnapshot<'source> {
    table_id: &'source str,
    table_name: &'source str,
    base_data_store: &'source [u8],
    number_of_rows: u32,
    number_of_columns: u32,
    table_style: Option<ReferenceSnapshot>,
    body_text_style: Option<ReferenceSnapshot>,
    header_row_text_style: Option<ReferenceSnapshot>,
    header_column_text_style: Option<ReferenceSnapshot>,
    footer_row_text_style: Option<ReferenceSnapshot>,
    body_cell_style: Option<ReferenceSnapshot>,
    header_row_style: Option<ReferenceSnapshot>,
    header_column_style: Option<ReferenceSnapshot>,
    footer_row_style: Option<ReferenceSnapshot>,
    table_name_style: Option<ReferenceSnapshot>,
    table_name_shape_style: Option<ReferenceSnapshot>,
    hidden_state_formula_owner_for_columns: Option<ReferenceSnapshot>,
    hidden_state_formula_owner_for_rows: Option<ReferenceSnapshot>,
    conditional_style_formula_owner_id: Option<&'source [u8]>,
    pivot_owner: Option<ReferenceSnapshot>,
    category_owner: Option<ReferenceSnapshot>,
    spill_owner: Option<&'source [u8]>,
    base_column_row_uids: Option<ReferenceSnapshot>,
    stroke_sidecar: Option<ReferenceSnapshot>,
}

/// Borrowed table-model root together with the exact nested DataStore
/// projection decoded from the same source traversal.
///
/// Keeping both snapshots in one result lets archive adapters stream tile
/// references without reparsing the generated DataStore envelope or
/// materializing either generated message.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct TableModelDataStoreSnapshot<'source> {
    store_references: usize,
    model: TableModelSnapshot<'source>,
    data_store: DataStoreSnapshot<'source>,
}

impl<'source> TableModelDataStoreSnapshot<'source> {
    /// References decoded inside the data store, including nested storage.
    /// A separate ownership walk can account for these edges without
    /// reparsing their protobuf envelopes.
    #[must_use]
    pub const fn store_references(self) -> usize {
        self.store_references
    }

    #[must_use]
    pub const fn model(self) -> TableModelSnapshot<'source> {
        self.model
    }

    #[must_use]
    pub const fn data_store(self) -> DataStoreSnapshot<'source> {
        self.data_store
    }
}

impl<'source> TableModelSnapshot<'source> {
    #[must_use]
    pub const fn table_id(self) -> &'source str {
        self.table_id
    }
    #[must_use]
    pub const fn table_name(self) -> &'source str {
        self.table_name
    }
    #[must_use]
    pub const fn base_data_store(self) -> &'source [u8] {
        self.base_data_store
    }
    #[must_use]
    pub const fn number_of_rows(self) -> u32 {
        self.number_of_rows
    }
    #[must_use]
    pub const fn number_of_columns(self) -> u32 {
        self.number_of_columns
    }
    /// Optional table-style reference from field 3.
    #[must_use]
    pub const fn table_style(self) -> Option<ReferenceSnapshot> {
        self.table_style
    }
    /// Optional body-text-style reference from field 24.
    #[must_use]
    pub const fn body_text_style(self) -> Option<ReferenceSnapshot> {
        self.body_text_style
    }
    /// Optional header-row-text-style reference from field 25.
    #[must_use]
    pub const fn header_row_text_style(self) -> Option<ReferenceSnapshot> {
        self.header_row_text_style
    }
    /// Optional header-column-text-style reference from field 26.
    #[must_use]
    pub const fn header_column_text_style(self) -> Option<ReferenceSnapshot> {
        self.header_column_text_style
    }
    /// Optional footer-row-text-style reference from field 27.
    #[must_use]
    pub const fn footer_row_text_style(self) -> Option<ReferenceSnapshot> {
        self.footer_row_text_style
    }
    /// Optional body-cell-style reference from field 18.
    #[must_use]
    pub const fn body_cell_style(self) -> Option<ReferenceSnapshot> {
        self.body_cell_style
    }
    /// Optional header-row-style reference from field 19.
    #[must_use]
    pub const fn header_row_style(self) -> Option<ReferenceSnapshot> {
        self.header_row_style
    }
    /// Optional header-column-style reference from field 20.
    #[must_use]
    pub const fn header_column_style(self) -> Option<ReferenceSnapshot> {
        self.header_column_style
    }
    /// Optional footer-row-style reference from field 21.
    #[must_use]
    pub const fn footer_row_style(self) -> Option<ReferenceSnapshot> {
        self.footer_row_style
    }
    /// Optional title-paragraph-style reference from field 30.
    #[must_use]
    pub const fn table_name_style(self) -> Option<ReferenceSnapshot> {
        self.table_name_style
    }
    /// Optional title-shape-style reference from field 36.
    #[must_use]
    pub const fn table_name_shape_style(self) -> Option<ReferenceSnapshot> {
        self.table_name_shape_style
    }
    #[must_use]
    pub const fn hidden_state_formula_owner_for_columns(self) -> Option<ReferenceSnapshot> {
        self.hidden_state_formula_owner_for_columns
    }
    #[must_use]
    pub const fn hidden_state_formula_owner_for_rows(self) -> Option<ReferenceSnapshot> {
        self.hidden_state_formula_owner_for_rows
    }
    #[must_use]
    pub const fn conditional_style_formula_owner_id(self) -> Option<&'source [u8]> {
        self.conditional_style_formula_owner_id
    }
    #[must_use]
    pub const fn pivot_owner(self) -> Option<ReferenceSnapshot> {
        self.pivot_owner
    }
    #[must_use]
    pub const fn category_owner(self) -> Option<ReferenceSnapshot> {
        self.category_owner
    }
    #[must_use]
    pub const fn spill_owner(self) -> Option<&'source [u8]> {
        self.spill_owner
    }
    /// Optional base column/row UID-map reference from field 46.
    #[must_use]
    pub const fn base_column_row_uids(self) -> Option<ReferenceSnapshot> {
        self.base_column_row_uids
    }
    /// Optional stroke sidecar reference from field 49.
    #[must_use]
    pub const fn stroke_sidecar(self) -> Option<ReferenceSnapshot> {
        self.stroke_sidecar
    }
}

/// Borrowed base-data-store routes and scalar counters.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct DataStoreSnapshot<'source> {
    row_headers: &'source [u8],
    column_headers: ReferenceSnapshot,
    tiles: &'source [u8],
    string_table: ReferenceSnapshot,
    style_table: ReferenceSnapshot,
    formula_table: ReferenceSnapshot,
    next_row_strip_id: u32,
    next_column_strip_id: u32,
    row_tile_tree: &'source [u8],
    column_tile_tree: &'source [u8],
    format_table_pre_bnc: ReferenceSnapshot,
    formula_error_table: Option<ReferenceSnapshot>,
    merge_region_map: Option<ReferenceSnapshot>,
    storage_version_pre_bnc: Option<u32>,
    deprecated_custom_format_table: Option<ReferenceSnapshot>,
    multiple_choice_list_format_table: Option<ReferenceSnapshot>,
    rich_text_table: Option<ReferenceSnapshot>,
    conditional_style_table: Option<ReferenceSnapshot>,
    comment_storage_table: Option<ReferenceSnapshot>,
    import_warning_set_table: Option<ReferenceSnapshot>,
    control_cell_spec_table: Option<ReferenceSnapshot>,
    format_table: Option<ReferenceSnapshot>,
}

macro_rules! datastore_accessors {
    ($(($name:ident, $ty:ty)),+ $(,)?) => {$(
        #[must_use]
        pub const fn $name(self) -> $ty { self.$name }
    )+};
}

impl<'source> DataStoreSnapshot<'source> {
    datastore_accessors!(
        (row_headers, &'source [u8]),
        (column_headers, ReferenceSnapshot),
        (tiles, &'source [u8]),
        (string_table, ReferenceSnapshot),
        (style_table, ReferenceSnapshot),
        (formula_table, ReferenceSnapshot),
        (next_row_strip_id, u32),
        (next_column_strip_id, u32),
        (row_tile_tree, &'source [u8]),
        (column_tile_tree, &'source [u8]),
        (format_table_pre_bnc, ReferenceSnapshot),
        (formula_error_table, Option<ReferenceSnapshot>),
        (merge_region_map, Option<ReferenceSnapshot>),
        (storage_version_pre_bnc, Option<u32>),
        (deprecated_custom_format_table, Option<ReferenceSnapshot>),
        (multiple_choice_list_format_table, Option<ReferenceSnapshot>),
        (rich_text_table, Option<ReferenceSnapshot>),
        (conditional_style_table, Option<ReferenceSnapshot>),
        (comment_storage_table, Option<ReferenceSnapshot>),
        (import_warning_set_table, Option<ReferenceSnapshot>),
        (control_cell_spec_table, Option<ReferenceSnapshot>),
        (format_table, Option<ReferenceSnapshot>)
    );
}

macro_rules! impl_redacted_debug {
    ($($snapshot:ident),+ $(,)?) => {$(
        impl fmt::Debug for $snapshot<'_> {
            fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
                formatter.write_str(concat!(stringify!($snapshot), " { payloads: <redacted> }"))
            }
        }
    )+};
}

impl_redacted_debug!(
    TileReferenceRecord,
    ReferenceRecord,
    HeaderRecord,
    TableModelSnapshot,
    DataStoreSnapshot,
    TileRowInfoSnapshot,
    TableDataListEntrySnapshot,
    TableDataListSegmentSnapshot,
);

#[cfg(test)]
mod tests;
