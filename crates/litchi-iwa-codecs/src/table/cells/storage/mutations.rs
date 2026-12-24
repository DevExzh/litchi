use super::{DecodeReport, DecodeResourceUpperBound, fmt};

/// Exact semantic precondition for removing one root comment-storage entry.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableDataListEntryRemoval {
    pub(super) key: u32,
    pub(super) ref_count: u32,
    pub(super) comment_storage_identifier: u64,
}

impl TableDataListEntryRemoval {
    #[must_use]
    pub const fn new(key: u32, ref_count: u32, comment_storage_identifier: u64) -> Self {
        Self {
            key,
            ref_count,
            comment_storage_identifier,
        }
    }
}

/// Exact accounting for a source-authoritative root-list removal.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableDataListEntryRemovalReport {
    pub(super) source: DecodeReport,
    pub(super) selection: DecodeReport,
    pub(super) result: DecodeReport,
    pub(super) verification: DecodeReport,
    pub(super) output_bytes: usize,
    pub(super) rewrite_work_bytes: usize,
}

impl TableDataListEntryRemovalReport {
    #[must_use]
    pub const fn source(self) -> DecodeReport {
        self.source
    }
    #[must_use]
    pub const fn result(self) -> DecodeReport {
        self.result
    }
    #[must_use]
    pub const fn selection(self) -> DecodeReport {
        self.selection
    }
    #[must_use]
    pub const fn verification(self) -> DecodeReport {
        self.verification
    }
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }
    #[must_use]
    pub const fn rewrite_work_bytes(self) -> usize {
        self.rewrite_work_bytes
    }
}

/// The source-owned payload kind for a new `TableDataList.ListEntry`.
///
/// The three variants are deliberately narrower than the generated entry
/// message.  Popup-menu lifecycle code may add only a string-table entry, a
/// format-table entry, or a control-cell-spec entry; all other entry fields
/// remain source-owned and are therefore not accidentally synthesized.
#[derive(Clone, Copy, PartialEq, Eq)]
pub enum TableDataListEntryPayload<'source> {
    String(&'source str),
    Format(&'source [u8]),
    ControlCellSpec(&'source [u8]),
}

impl fmt::Debug for TableDataListEntryPayload<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::String(_) => formatter.write_str("String(<redacted>)"),
            Self::Format(_) => formatter.write_str("Format(<redacted>)"),
            Self::ControlCellSpec(_) => formatter.write_str("ControlCellSpec(<redacted>)"),
        }
    }
}

/// A canonical entry to append to a root `TableDataList`.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct TableDataListEntryAppend<'source> {
    pub(super) key: u32,
    pub(super) ref_count: u32,
    pub(super) payload: TableDataListEntryPayload<'source>,
    pub(super) next_list_id_advance: Option<TableDataListNextListIdAdvance>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct TableDataListNextListIdAdvance {
    pub(super) expected: u32,
    pub(super) replacement: u32,
}

impl fmt::Debug for TableDataListEntryAppend<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("TableDataListEntryAppend")
            .field("key", &"<redacted>")
            .field("ref_count", &self.ref_count)
            .field("payload", &self.payload)
            .field(
                "advances_next_list_id",
                &self.next_list_id_advance.is_some(),
            )
            .finish()
    }
}

impl<'source> TableDataListEntryAppend<'source> {
    #[must_use]
    pub const fn string(key: u32, ref_count: u32, value: &'source str) -> Self {
        Self {
            key,
            ref_count,
            payload: TableDataListEntryPayload::String(value),
            next_list_id_advance: None,
        }
    }

    #[must_use]
    pub const fn format(key: u32, ref_count: u32, value: &'source [u8]) -> Self {
        Self {
            key,
            ref_count,
            payload: TableDataListEntryPayload::Format(value),
            next_list_id_advance: None,
        }
    }

    #[must_use]
    pub const fn control_cell_spec(key: u32, ref_count: u32, value: &'source [u8]) -> Self {
        Self {
            key,
            ref_count,
            payload: TableDataListEntryPayload::ControlCellSpec(value),
            next_list_id_advance: None,
        }
    }

    /// Atomically advance the root list allocator while appending this entry.
    ///
    /// The prepared rewrite accepts this transition only when `key` equals
    /// `expected`, the source cursor equals `expected`, and `replacement` is
    /// exactly the checked successor. This keeps dense native registries from
    /// publishing an appended key while leaving `next_list_id` stale.
    #[must_use]
    pub const fn advance_next_list_id(mut self, expected: u32, replacement: u32) -> Self {
        self.next_list_id_advance = Some(TableDataListNextListIdAdvance {
            expected,
            replacement,
        });
        self
    }

    #[must_use]
    pub const fn key(self) -> u32 {
        self.key
    }

    #[must_use]
    pub const fn ref_count(self) -> u32 {
        self.ref_count
    }

    #[must_use]
    pub const fn payload(self) -> TableDataListEntryPayload<'source> {
        self.payload
    }
}

/// A refcount-only update to one source-ordered list entry.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableDataListEntryRefCountEdit {
    pub(super) key: u32,
    pub(super) expected_ref_count: u32,
    pub(super) replacement_ref_count: u32,
}

impl TableDataListEntryRefCountEdit {
    #[must_use]
    pub const fn new(key: u32, expected_ref_count: u32, replacement_ref_count: u32) -> Self {
        Self {
            key,
            expected_ref_count,
            replacement_ref_count,
        }
    }

    #[must_use]
    pub const fn key(self) -> u32 {
        self.key
    }

    #[must_use]
    pub const fn expected_ref_count(self) -> u32 {
        self.expected_ref_count
    }

    #[must_use]
    pub const fn replacement_ref_count(self) -> u32 {
        self.replacement_ref_count
    }
}

/// An exact payload precondition for removing a list entry.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct TableDataListEntryRemovalSpec<'source> {
    pub(super) key: u32,
    pub(super) expected_ref_count: u32,
    pub(super) payload: TableDataListEntryPayload<'source>,
}

impl fmt::Debug for TableDataListEntryRemovalSpec<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("TableDataListEntryRemovalSpec")
            .field("key", &"<redacted>")
            .field("expected_ref_count", &self.expected_ref_count)
            .field("payload", &self.payload)
            .finish()
    }
}

impl<'source> TableDataListEntryRemovalSpec<'source> {
    #[must_use]
    pub const fn string(key: u32, expected_ref_count: u32, value: &'source str) -> Self {
        Self {
            key,
            expected_ref_count,
            payload: TableDataListEntryPayload::String(value),
        }
    }

    #[must_use]
    pub const fn format(key: u32, expected_ref_count: u32, value: &'source [u8]) -> Self {
        Self {
            key,
            expected_ref_count,
            payload: TableDataListEntryPayload::Format(value),
        }
    }

    #[must_use]
    pub const fn control_cell_spec(
        key: u32,
        expected_ref_count: u32,
        value: &'source [u8],
    ) -> Self {
        Self {
            key,
            expected_ref_count,
            payload: TableDataListEntryPayload::ControlCellSpec(value),
        }
    }

    #[must_use]
    pub const fn key(self) -> u32 {
        self.key
    }

    #[must_use]
    pub const fn expected_ref_count(self) -> u32 {
        self.expected_ref_count
    }

    #[must_use]
    pub const fn payload(self) -> TableDataListEntryPayload<'source> {
        self.payload
    }
}

/// One prepared source-preserving list mutation.
#[derive(Clone, Copy, PartialEq, Eq)]
pub enum TableDataListEntryMutation<'source> {
    Append(TableDataListEntryAppend<'source>),
    RefCount(TableDataListEntryRefCountEdit),
    Remove(TableDataListEntryRemovalSpec<'source>),
}

impl fmt::Debug for TableDataListEntryMutation<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Append(value) => formatter.debug_tuple("Append").field(value).finish(),
            Self::RefCount(value) => formatter.debug_tuple("RefCount").field(value).finish(),
            Self::Remove(value) => formatter.debug_tuple("Remove").field(value).finish(),
        }
    }
}

impl<'source> From<TableDataListEntryAppend<'source>> for TableDataListEntryMutation<'source> {
    fn from(value: TableDataListEntryAppend<'source>) -> Self {
        Self::Append(value)
    }
}

impl From<TableDataListEntryRefCountEdit> for TableDataListEntryMutation<'_> {
    fn from(value: TableDataListEntryRefCountEdit) -> Self {
        Self::RefCount(value)
    }
}

/// Resource ceilings for executing a prepared list mutation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableDataListRewriteExecutionLimits {
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) references: usize,
    pub(super) scratch_bytes: usize,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
}

impl TableDataListRewriteExecutionLimits {
    #[must_use]
    pub const fn new(
        output_bytes: usize,
        fields: usize,
        work_bytes: usize,
        max_depth: u32,
        references: usize,
        scratch_bytes: usize,
        allocations: usize,
    ) -> Self {
        Self {
            output_bytes,
            fields,
            work_bytes,
            max_depth,
            references,
            scratch_bytes,
            allocations,
            retained_bytes: usize::MAX,
        }
    }

    #[must_use]
    pub const fn with_retained_bytes(mut self, retained_bytes: usize) -> Self {
        self.retained_bytes = retained_bytes;
        self
    }
}

/// Exact preflight requirements for a list mutation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableDataListRewriteRequirements {
    pub(super) source: DecodeReport,
    pub(super) result: DecodeResourceUpperBound,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) references: usize,
    pub(super) scratch_bytes: usize,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
}

impl TableDataListRewriteRequirements {
    #[must_use]
    pub const fn source(self) -> DecodeReport {
        self.source
    }
    #[must_use]
    pub const fn result(self) -> DecodeResourceUpperBound {
        self.result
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
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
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
    pub const fn exact_limits(self) -> TableDataListRewriteExecutionLimits {
        TableDataListRewriteExecutionLimits::new(
            self.output_bytes,
            self.fields,
            self.work_bytes,
            self.max_depth,
            self.references,
            self.scratch_bytes,
            self.allocations,
        )
        .with_retained_bytes(self.retained_bytes)
    }
}

/// Exact reports for source, candidate, and verification passes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableDataListRewriteReport {
    pub(super) source: DecodeReport,
    pub(super) result: DecodeReport,
    pub(super) verification: DecodeReport,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) references: usize,
    pub(super) scratch_bytes: usize,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
}

impl TableDataListRewriteReport {
    #[must_use]
    pub const fn source(self) -> DecodeReport {
        self.source
    }
    #[must_use]
    pub const fn result(self) -> DecodeReport {
        self.result
    }
    #[must_use]
    pub const fn verification(self) -> DecodeReport {
        self.verification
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
    pub const fn references(self) -> usize {
        self.references
    }
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }
}
