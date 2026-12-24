use super::DecodeError;

/// Borrowed exact component selector.  `locator` is compared against the
/// effective native locator (explicit `locator`, or `preferred_locator` when
/// the optional field is absent).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ComponentSelector<'source> {
    pub(super) identifier: u64,
    pub(super) locator: &'source str,
}

impl<'source> ComponentSelector<'source> {
    #[must_use]
    pub const fn new(identifier: u64, locator: &'source str) -> Self {
        Self {
            identifier,
            locator,
        }
    }

    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }

    #[must_use]
    pub const fn locator(self) -> &'source str {
        self.locator
    }
}

/// Borrowed DataInfo facts.  All slices point into the caller-owned source.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DataInfoSnapshot<'source> {
    pub(super) identifier: u64,
    pub(super) digest: &'source [u8],
    pub(super) preferred_file_name: &'source str,
    pub(super) file_name: Option<&'source str>,
    pub(super) materialized_length: Option<u64>,
    pub(super) raw: &'source [u8],
    pub(super) unknown_fields: bool,
}

impl<'source> DataInfoSnapshot<'source> {
    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }
    #[must_use]
    pub const fn digest(self) -> &'source [u8] {
        self.digest
    }
    #[must_use]
    pub const fn preferred_file_name(self) -> &'source str {
        self.preferred_file_name
    }
    #[must_use]
    pub const fn file_name(self) -> Option<&'source str> {
        self.file_name
    }
    #[must_use]
    pub const fn materialized_length(self) -> Option<u64> {
        self.materialized_length
    }
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
    #[must_use]
    pub const fn has_unknown_fields(self) -> bool {
        self.unknown_fields
    }
}

/// Borrowed component facts needed to authorize a media-owner mutation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ComponentSnapshot<'source> {
    pub(super) identifier: u64,
    pub(super) preferred_locator: &'source str,
    pub(super) locator: Option<&'source str>,
    pub(super) versioned: bool,
    pub(super) unknown_fields: bool,
    pub(super) raw: &'source [u8],
}

impl<'source> ComponentSnapshot<'source> {
    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }
    #[must_use]
    pub const fn preferred_locator(self) -> &'source str {
        self.preferred_locator
    }
    #[must_use]
    pub const fn locator(self) -> Option<&'source str> {
        self.locator
    }
    #[must_use]
    pub const fn effective_locator(self) -> &'source str {
        match self.locator {
            Some(locator) => locator,
            None => self.preferred_locator,
        }
    }
    #[must_use]
    pub const fn is_versioned(self) -> bool {
        self.versioned
    }
    #[must_use]
    pub const fn has_unknown_fields(self) -> bool {
        self.unknown_fields
    }
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
}

/// Borrowed ComponentDataReference facts.  Owners are delivered separately
/// through the visitor, avoiding an input-width allocation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ComponentDataReferenceSnapshot<'source> {
    pub(super) data_identifier: u64,
    pub(super) owner_count: usize,
    pub(super) raw: &'source [u8],
    pub(super) unknown_fields: bool,
}

impl<'source> ComponentDataReferenceSnapshot<'source> {
    #[must_use]
    pub const fn data_identifier(self) -> u64 {
        self.data_identifier
    }
    #[must_use]
    pub const fn owner_count(self) -> usize {
        self.owner_count
    }
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
    #[must_use]
    pub const fn has_unknown_fields(self) -> bool {
        self.unknown_fields
    }
}

/// One borrowed ComponentDataReference.ObjectReference owner.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct OwnerSnapshot<'source> {
    pub(super) object_identifier: u64,
    pub(super) count: u32,
    pub(super) raw: &'source [u8],
    pub(super) unknown_fields: bool,
}

impl<'source> OwnerSnapshot<'source> {
    #[must_use]
    pub const fn object_identifier(self) -> u64 {
        self.object_identifier
    }
    #[must_use]
    pub const fn count(self) -> u32 {
        self.count
    }
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
    #[must_use]
    pub const fn has_unknown_fields(self) -> bool {
        self.unknown_fields
    }
}

/// Fallible streaming sink for PackageMetadata media metadata.
pub trait PackageMetadataMediaVisitor {
    fn visit_data_info(&mut self, _data_info: DataInfoSnapshot<'_>) -> Result<(), DecodeError> {
        Ok(())
    }

    fn visit_component(&mut self, _component: ComponentSnapshot<'_>) -> Result<(), DecodeError> {
        Ok(())
    }

    fn visit_data_reference(
        &mut self,
        _component: ComponentSnapshot<'_>,
        _data_reference: ComponentDataReferenceSnapshot<'_>,
    ) -> Result<(), DecodeError> {
        Ok(())
    }

    fn visit_owner(
        &mut self,
        _component: ComponentSnapshot<'_>,
        _data_reference: ComponentDataReferenceSnapshot<'_>,
        _owner: OwnerSnapshot<'_>,
    ) -> Result<(), DecodeError> {
        Ok(())
    }
}

/// Exact finite consumption from one successful scan.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    pub(super) input_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) max_locator_bytes: usize,
    pub(super) components: usize,
    pub(super) data_records: usize,
    pub(super) data_references: usize,
    pub(super) owners: usize,
    pub(super) unknown_records: usize,
    pub(super) data_metadata_map_present: bool,
    pub(super) data_metadata_map_identifier: Option<u64>,
    pub(super) data_metadata_map_unknown_fields: bool,
}

impl DecodeReport {
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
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
    pub const fn max_locator_bytes(self) -> usize {
        self.max_locator_bytes
    }
    #[must_use]
    pub const fn components(self) -> usize {
        self.components
    }
    #[must_use]
    pub const fn data_records(self) -> usize {
        self.data_records
    }
    #[must_use]
    pub const fn data_references(self) -> usize {
        self.data_references
    }
    #[must_use]
    pub const fn owners(self) -> usize {
        self.owners
    }
    #[must_use]
    pub const fn unknown_records(self) -> usize {
        self.unknown_records
    }
    #[must_use]
    pub const fn data_metadata_map_present(self) -> bool {
        self.data_metadata_map_present
    }

    /// Object identifier referenced by the root `data_metadata_map` edge.
    ///
    /// The identifier is retained in the report so a caller-provided map
    /// payload witness can be paired with the exact source edge without
    /// reparsing PackageMetadata.  `None` means the optional edge is absent.
    #[must_use]
    pub const fn data_metadata_map_identifier(self) -> Option<u64> {
        self.data_metadata_map_identifier
    }

    /// Whether the selected root map reference contains extension fields.
    #[must_use]
    pub const fn data_metadata_map_has_unknown_fields(self) -> bool {
        self.data_metadata_map_unknown_fields
    }
}
