//! Strict, source-preserving codecs for the physical table-sort seam.
//!
//! This module owns only the small repeated-storage rewrites needed by a
//! format adapter.  It deliberately does not know about package objects,
//! native message identifiers, or a particular iWork format.  Every plan
//! borrows the caller's source bytes, validates the complete supported wire
//! envelope before staging, and emits the untouched fields byte-for-byte and
//! in their original order.  Buffa lazy views are used as a bounded parity
//! oracle for singular scalar envelopes; they never become the preservation
//! or mutation representation.  Structurally valid unknown fields remain
//! readable and source-preserved for no-op plans, but a plan that changes a
//! mutable row/index rejects those fields before candidate allocation.

use core::fmt;

use buffa::DecodeOptions as BuffaDecodeOptions;

use crate::scalar::encoded_varint_len;

mod rows;
use rows::BucketSnapshot;
pub use rows::{
    PreparedHeaderRowsRewrite, PreparedTileRowsRewrite, execute_header_storage_bucket_rows,
    execute_tile_rows_rewrite, plan_header_storage_bucket_rows, plan_tile_rows_rewrite,
    rewrite_header_storage_bucket_rows, rewrite_tile_rows,
};

mod uids;
pub use uids::{
    PreparedColumnRowUidMapRewrite, execute_column_row_uid_map_rewrite,
    plan_column_row_uid_map_rewrite, rewrite_column_row_uid_map,
};
use uids::{decode_uid_map_in, validate_permutation, validate_values_within_limit};

mod parity;
use parity::{parity_header, parity_header_bucket, parity_tile, parity_tile_row, parity_uid_map};

mod wire;
use wire::{
    Budget, append_replaced_length_delimited_field, append_replaced_varint_field, canonical_u32,
    nested_varint_rewrite_sizes, next_field, replace_size_parts, rewrite_work_upper_bound,
    set_once, try_reserve_exact, validate_requirements,
};

fn canonical_bool(value: u64) -> Result<bool, DecodeError> {
    crate::scalar::canonical_bool(value).ok_or_else(DecodeError::invalid)
}

const MAX_RECURSION: u32 = 64;
const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;

/// Explicit finite resource limits for one decode or rewrite transaction.
///
/// The limits are intentionally operation-local.  A caller running several
/// plans concurrently must account for the sum of their budgets at the
/// orchestration layer.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_records: usize,
    max_elements: usize,
    max_output_bytes: usize,
    max_scratch_bytes: usize,
}

impl DecodeOptions {
    /// Construct an explicit bytes/fields/work/nesting/record policy.
    #[must_use]
    pub const fn new(
        max_message_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
        max_records: usize,
        max_elements: usize,
        max_output_bytes: usize,
        max_scratch_bytes: usize,
    ) -> Self {
        Self {
            max_message_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_records,
            max_elements,
            max_output_bytes,
            max_scratch_bytes,
        }
    }

    /// A bounded policy suitable for ordinary native table objects.
    #[must_use]
    pub const fn bounded() -> Self {
        Self::new(
            64 * 1024 * 1024,
            1 << 20,
            256 * 1024 * 1024,
            MAX_RECURSION,
            1 << 20,
            1 << 20,
            64 * 1024 * 1024,
            64 * 1024 * 1024,
        )
    }

    #[must_use]
    pub const fn max_message_bytes(self) -> usize {
        self.max_message_bytes
    }

    #[must_use]
    pub const fn max_fields(self) -> usize {
        self.max_fields
    }

    #[must_use]
    pub const fn max_work_bytes(self) -> usize {
        self.max_work_bytes
    }

    #[must_use]
    pub const fn recursion_limit(self) -> u32 {
        self.recursion_limit
    }

    #[must_use]
    pub const fn max_records(self) -> usize {
        self.max_records
    }

    #[must_use]
    pub const fn max_elements(self) -> usize {
        self.max_elements
    }

    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.max_output_bytes
    }

    #[must_use]
    pub const fn max_scratch_bytes(self) -> usize {
        self.max_scratch_bytes
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            .with_unknown_field_limit(self.max_fields)
            // The handwritten budget remains authoritative; this allowance
            // only admits the lazy view's deferred fragment slots.
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(
                self.max_message_bytes,
            ))
            .with_recursion_limit(self.recursion_limit)
    }
}

impl Default for DecodeOptions {
    fn default() -> Self {
        Self::bounded()
    }
}

/// Exact successful consumption for one source or candidate pass.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    source_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    records: usize,
    elements: usize,
}

impl DecodeReport {
    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.source_bytes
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
    pub const fn records(self) -> usize {
        self.records
    }

    #[must_use]
    pub const fn elements(self) -> usize {
        self.elements
    }
}

/// Typed finite resource refusal.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    Bytes { observed: usize, maximum: usize },
    Fields { observed: usize, maximum: usize },
    Work { observed: usize, maximum: usize },
    Nesting { observed: u32, maximum: u32 },
    Records { observed: usize, maximum: usize },
    Elements { observed: usize, maximum: usize },
    OutputBytes { observed: usize, maximum: usize },
    ScratchBytes { observed: usize, maximum: usize },
    Allocation { requested: usize },
}

/// Strict physical-sort wire failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeError {
    limit: Option<DecodeLimit>,
}

impl DecodeError {
    #[must_use]
    pub const fn resource_limit(self) -> Option<DecodeLimit> {
        self.limit
    }

    pub(crate) const fn invalid() -> Self {
        Self { limit: None }
    }

    pub(crate) const fn limited(limit: DecodeLimit) -> Self {
        Self { limit: Some(limit) }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("invalid physical table-sort storage payload")
    }
}

impl std::error::Error for DecodeError {}

/// Exact preflight accounting for one prepared rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteRequirements {
    source: DecodeReport,
    output_bytes: usize,
    work_bytes: usize,
    fields: usize,
    records: usize,
    elements: usize,
}

impl RewriteRequirements {
    #[must_use]
    pub const fn source(self) -> DecodeReport {
        self.source
    }

    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    #[must_use]
    pub const fn records(self) -> usize {
        self.records
    }

    #[must_use]
    pub const fn elements(self) -> usize {
        self.elements
    }
}

/// Source/candidate accounting for a rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    source: DecodeReport,
    result: DecodeReport,
    output_bytes: usize,
    changed_records: usize,
}

impl RewriteReport {
    #[must_use]
    pub const fn source(self) -> DecodeReport {
        self.source
    }

    #[must_use]
    pub const fn result(self) -> DecodeReport {
        self.result
    }

    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    #[must_use]
    pub const fn changed_records(self) -> usize {
        self.changed_records
    }
}

/// Stable row move represented as source and destination local indexes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RowMove {
    source_index: u32,
    destination_index: u32,
}

impl RowMove {
    #[must_use]
    pub const fn new(source_index: u32, destination_index: u32) -> Self {
        Self {
            source_index,
            destination_index,
        }
    }

    #[must_use]
    pub const fn source_index(self) -> u32 {
        self.source_index
    }

    #[must_use]
    pub const fn destination_index(self) -> u32 {
        self.destination_index
    }
}

/// A validated row permutation for UID-map rewrites.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RowUidPermutation {
    destination_by_source: Vec<u32>,
}

impl RowUidPermutation {
    /// Validate and copy a source-indexed destination permutation.
    pub fn new(destination_by_source: &[u32]) -> Result<Self, DecodeError> {
        validate_permutation(destination_by_source)?;
        let mut copied = Vec::new();
        try_reserve_exact(&mut copied, destination_by_source.len())?;
        copied.extend_from_slice(destination_by_source);
        Ok(Self {
            destination_by_source: copied,
        })
    }

    /// Build an identity permutation without exposing unchecked offsets.
    pub fn identity(row_count: u32) -> Result<Self, DecodeError> {
        let count = usize::try_from(row_count).map_err(|_| DecodeError::invalid())?;
        let mut values = Vec::new();
        try_reserve_exact(&mut values, count)?;
        for index in 0..count {
            values.push(u32::try_from(index).map_err(|_| DecodeError::invalid())?);
        }
        Ok(Self {
            destination_by_source: values,
        })
    }

    #[must_use]
    pub fn destination_by_source(&self) -> &[u32] {
        &self.destination_by_source
    }

    /// Return the destination for one source index.
    #[must_use]
    pub fn destination_for_source(&self, source_index: usize) -> Option<u32> {
        self.destination_by_source.get(source_index).copied()
    }

    fn validate_len(&self, row_count: usize) -> Result<(), DecodeError> {
        if self.destination_by_source.len() != row_count {
            return Err(DecodeError::invalid());
        }
        validate_permutation(&self.destination_by_source)
    }
}

/// Native UUID words used by the stable row/column UID map.
#[derive(Clone, Copy, PartialEq, Eq, Hash)]
pub struct Uuid {
    lower: u64,
    upper: u64,
}

impl Uuid {
    #[must_use]
    pub const fn new(lower: u64, upper: u64) -> Self {
        Self { lower, upper }
    }

    #[must_use]
    pub const fn lower(self) -> u64 {
        self.lower
    }

    #[must_use]
    pub const fn upper(self) -> u64 {
        self.upper
    }
}

impl fmt::Debug for Uuid {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("Uuid(<redacted>)")
    }
}

/// Fully validated, owned row/column UID projection.
#[derive(Clone, PartialEq, Eq)]
pub struct ColumnRowUidMapSnapshot {
    sorted_column_uids: Vec<Uuid>,
    column_index_for_uid: Vec<u32>,
    column_uid_for_index: Vec<u32>,
    sorted_row_uids: Vec<Uuid>,
    row_index_for_uid: Vec<u32>,
    row_uid_for_index: Vec<u32>,
}

impl fmt::Debug for ColumnRowUidMapSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("ColumnRowUidMapSnapshot")
            .field("column_count", &self.sorted_column_uids.len())
            .field("row_count", &self.sorted_row_uids.len())
            .finish()
    }
}

impl ColumnRowUidMapSnapshot {
    #[must_use]
    pub fn sorted_column_uids(&self) -> &[Uuid] {
        &self.sorted_column_uids
    }

    #[must_use]
    pub fn column_index_for_uid(&self) -> &[u32] {
        &self.column_index_for_uid
    }

    #[must_use]
    pub fn column_uid_for_index(&self) -> &[u32] {
        &self.column_uid_for_index
    }

    #[must_use]
    pub fn sorted_row_uids(&self) -> &[Uuid] {
        &self.sorted_row_uids
    }

    #[must_use]
    pub fn row_index_for_uid(&self) -> &[u32] {
        &self.row_index_for_uid
    }

    #[must_use]
    pub fn row_uid_for_index(&self) -> &[u32] {
        &self.row_uid_for_index
    }

    #[must_use]
    pub fn row_count(&self) -> usize {
        self.sorted_row_uids.len()
    }

    #[must_use]
    pub fn column_count(&self) -> usize {
        self.sorted_column_uids.len()
    }
}

/// Strictly inspect a row/column UID map and validate both inverse pairs.
pub fn decode_column_row_uid_map(
    source: &[u8],
    column_count: usize,
    row_count: usize,
    options: DecodeOptions,
) -> Result<(ColumnRowUidMapSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_uid_map_in(source, column_count, row_count, &mut budget, 1)?;
    Ok((snapshot, budget.report()))
}

/// Tile scalar envelope, with repeated `row_infos` intentionally omitted.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TileSnapshot {
    max_column: u32,
    max_row: u32,
    num_cells: u32,
    num_rows: u32,
    storage_version: Option<u32>,
    last_saved_in_bnc: Option<bool>,
    should_use_wide_rows: Option<bool>,
}

impl TileSnapshot {
    #[must_use]
    pub const fn max_column(self) -> u32 {
        self.max_column
    }

    #[must_use]
    pub const fn max_row(self) -> u32 {
        self.max_row
    }

    #[must_use]
    pub const fn num_cells(self) -> u32 {
        self.num_cells
    }

    #[must_use]
    pub const fn num_rows(self) -> u32 {
        self.num_rows
    }

    #[must_use]
    pub const fn storage_version(self) -> Option<u32> {
        self.storage_version
    }

    #[must_use]
    pub const fn last_saved_in_bnc(self) -> Option<bool> {
        self.last_saved_in_bnc
    }

    #[must_use]
    pub const fn should_use_wide_rows(self) -> Option<bool> {
        self.should_use_wide_rows
    }
}

/// Strict borrowed `TileRowInfo` scalar projection.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct TileRowInfoSnapshot<'source> {
    tile_row_index: u32,
    cell_count: u32,
    cell_storage_buffer_pre_bnc: &'source [u8],
    cell_offsets_pre_bnc: &'source [u8],
    storage_version: Option<u32>,
    cell_storage_buffer: Option<&'source [u8]>,
    cell_offsets: Option<&'source [u8]>,
    has_wide_offsets: Option<bool>,
}

impl fmt::Debug for TileRowInfoSnapshot<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("TileRowInfoSnapshot")
            .field("tile_row_index", &self.tile_row_index)
            .field("cell_count", &self.cell_count)
            .field("pre_bnc_bytes", &self.cell_storage_buffer_pre_bnc.len())
            .field("pre_bnc_offsets", &self.cell_offsets_pre_bnc.len())
            .finish()
    }
}

impl<'source> TileRowInfoSnapshot<'source> {
    #[must_use]
    pub const fn tile_row_index(self) -> u32 {
        self.tile_row_index
    }

    #[must_use]
    pub const fn cell_count(self) -> u32 {
        self.cell_count
    }

    #[must_use]
    pub const fn cell_storage_buffer_pre_bnc(self) -> &'source [u8] {
        self.cell_storage_buffer_pre_bnc
    }

    #[must_use]
    pub const fn cell_offsets_pre_bnc(self) -> &'source [u8] {
        self.cell_offsets_pre_bnc
    }

    #[must_use]
    pub const fn storage_version(self) -> Option<u32> {
        self.storage_version
    }

    #[must_use]
    pub const fn cell_storage_buffer(self) -> Option<&'source [u8]> {
        self.cell_storage_buffer
    }

    #[must_use]
    pub const fn cell_offsets(self) -> Option<&'source [u8]> {
        self.cell_offsets
    }

    #[must_use]
    pub const fn has_wide_offsets(self) -> Option<bool> {
        self.has_wide_offsets
    }
}

/// One source-ordered row record from a tile envelope.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct TileRowRecord<'source> {
    raw: &'source [u8],
    snapshot: TileRowInfoSnapshot<'source>,
}

impl fmt::Debug for TileRowRecord<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("TileRowRecord { payload: <redacted> }")
    }
}

impl<'source> TileRowRecord<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }

    #[must_use]
    pub const fn snapshot(self) -> TileRowInfoSnapshot<'source> {
        self.snapshot
    }
}

/// One source-ordered header record from a bucket envelope.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct HeaderRecord<'source> {
    raw: &'source [u8],
    snapshot: HeaderSnapshot,
}

impl fmt::Debug for HeaderRecord<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("HeaderRecord { payload: <redacted> }")
    }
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

/// Strict header scalar projection.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct HeaderSnapshot {
    index: u32,
    size_bits: u32,
    hiding_state: u32,
    number_of_cells: u32,
    has_cell_style: bool,
    has_text_style: bool,
}

impl HeaderSnapshot {
    #[must_use]
    pub const fn index(self) -> u32 {
        self.index
    }

    #[must_use]
    pub const fn size_bits(self) -> u32 {
        self.size_bits
    }

    #[must_use]
    pub const fn hiding_state(self) -> u32 {
        self.hiding_state
    }

    #[must_use]
    pub const fn number_of_cells(self) -> u32 {
        self.number_of_cells
    }

    /// Optional style payload presence. The payload itself remains opaque.
    #[must_use]
    pub const fn has_cell_style(self) -> bool {
        self.has_cell_style
    }

    /// Optional text-style payload presence. The payload itself remains opaque.
    #[must_use]
    pub const fn has_text_style(self) -> bool {
        self.has_text_style
    }
}

fn header_snapshot(
    index: u32,
    size_bits: u32,
    hiding_state: u32,
    number_of_cells: u32,
    cell_style: Option<&[u8]>,
    text_style: Option<&[u8]>,
) -> HeaderSnapshot {
    HeaderSnapshot {
        index,
        size_bits,
        hiding_state,
        number_of_cells,
        has_cell_style: cell_style.is_some(),
        has_text_style: text_style.is_some(),
    }
}

#[derive(Clone, Copy)]
struct FieldSpan {
    start: usize,
    end: usize,
    value_start: usize,
    value_end: usize,
}

#[cfg(test)]
mod tests;
