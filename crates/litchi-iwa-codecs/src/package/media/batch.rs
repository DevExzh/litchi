use super::{ComponentSelector, DataMetadataMapSource};

/// One new DataInfo record.  The digest is normally a 20-byte SHA-1 digest,
/// matching iWork's materialized-data metadata.  The optional filename and
/// materialized length are emitted only when present.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DataInfoAddition<'source> {
    pub(super) identifier: u64,
    pub(super) digest: &'source [u8],
    pub(super) preferred_file_name: &'source str,
    pub(super) file_name: Option<&'source str>,
    pub(super) materialized_length: Option<u64>,
}

impl<'source> DataInfoAddition<'source> {
    /// Construct a DataInfo addition with only its required semantic values.
    #[must_use]
    pub const fn new(
        identifier: u64,
        digest: &'source [u8],
        preferred_file_name: &'source str,
    ) -> Self {
        Self {
            identifier,
            digest,
            preferred_file_name,
            file_name: None,
            materialized_length: None,
        }
    }

    #[must_use]
    pub const fn with_file_name(mut self, file_name: &'source str) -> Self {
        self.file_name = Some(file_name);
        self
    }

    #[must_use]
    pub const fn with_materialized_length(mut self, materialized_length: u64) -> Self {
        self.materialized_length = Some(materialized_length);
        self
    }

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
}

/// One exact DataInfo identity removal.  The record must be unambiguous and
/// free of component-level owners before it can be removed.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DataInfoRemoval {
    pub(super) identifier: u64,
}

/// One strict compare-and-set replacement of a materialized DataInfo.
///
/// The identity, digest, and materialized length are all checked against the
/// source before a candidate is allocated.  Only fields 2 and 18 are
/// rewritten; filenames, identifiers, unknown fields, field order, and every
/// component owner envelope remain source-authoritative.  Both digests must
/// be the native 20-byte SHA-1 representation.  A missing field 18 is not a
/// valid target for this operation: callers must first establish the native
/// materialized-length witness.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DataInfoContentReplacement<'source> {
    pub(super) identifier: u64,
    pub(super) expected_digest: &'source [u8],
    pub(super) replacement_digest: &'source [u8],
    pub(super) expected_materialized_length: u64,
    pub(super) replacement_materialized_length: u64,
}

/// Short spelling for [`DataInfoContentReplacement`].
pub type DataInfoReplacement<'source> = DataInfoContentReplacement<'source>;

impl<'source> DataInfoContentReplacement<'source> {
    /// Construct one digest/length compare-and-set operation.
    #[must_use]
    pub const fn new(
        identifier: u64,
        expected_digest: &'source [u8],
        replacement_digest: &'source [u8],
        expected_materialized_length: u64,
        replacement_materialized_length: u64,
    ) -> Self {
        Self {
            identifier,
            expected_digest,
            replacement_digest,
            expected_materialized_length,
            replacement_materialized_length,
        }
    }

    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }

    #[must_use]
    pub const fn expected_digest(self) -> &'source [u8] {
        self.expected_digest
    }

    #[must_use]
    pub const fn replacement_digest(self) -> &'source [u8] {
        self.replacement_digest
    }

    #[must_use]
    pub const fn expected_materialized_length(self) -> u64 {
        self.expected_materialized_length
    }

    #[must_use]
    pub const fn replacement_materialized_length(self) -> u64 {
        self.replacement_materialized_length
    }

    /// Alias used by format owners that call the target value `new_length`.
    #[must_use]
    pub const fn new_materialized_length(self) -> u64 {
        self.replacement_materialized_length
    }

    /// Alias used by format owners that call the target digest `new_digest`.
    #[must_use]
    pub const fn new_digest(self) -> &'source [u8] {
        self.replacement_digest
    }
}

impl DataInfoRemoval {
    #[must_use]
    pub const fn new(identifier: u64) -> Self {
        Self { identifier }
    }

    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }
}

/// One ComponentDataReference owner append.  If the parent data reference is
/// absent, the writer creates one canonical parent containing this owner.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DataReferenceOwnerAddition<'source> {
    pub(super) component: ComponentSelector<'source>,
    pub(super) data_identifier: u64,
    pub(super) object_identifier: u64,
    pub(super) count: u32,
}

impl<'source> DataReferenceOwnerAddition<'source> {
    #[must_use]
    pub const fn new(
        component: ComponentSelector<'source>,
        data_identifier: u64,
        object_identifier: u64,
        count: u32,
    ) -> Self {
        Self {
            component,
            data_identifier,
            object_identifier,
            count,
        }
    }

    #[must_use]
    pub const fn component(self) -> ComponentSelector<'source> {
        self.component
    }
    #[must_use]
    pub const fn data_identifier(self) -> u64 {
        self.data_identifier
    }
    #[must_use]
    pub const fn object_identifier(self) -> u64 {
        self.object_identifier
    }
    #[must_use]
    pub const fn count(self) -> u32 {
        self.count
    }
}

/// One exact ComponentDataReference owner removal.  `expected_count` is a
/// compare-and-remove guard; counts are never silently decremented.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DataReferenceOwnerRemoval<'source> {
    pub(super) component: ComponentSelector<'source>,
    pub(super) data_identifier: u64,
    pub(super) object_identifier: u64,
    pub(super) expected_count: u32,
}

impl<'source> DataReferenceOwnerRemoval<'source> {
    #[must_use]
    pub const fn new(
        component: ComponentSelector<'source>,
        data_identifier: u64,
        object_identifier: u64,
        expected_count: u32,
    ) -> Self {
        Self {
            component,
            data_identifier,
            object_identifier,
            expected_count,
        }
    }

    #[must_use]
    pub const fn component(self) -> ComponentSelector<'source> {
        self.component
    }
    #[must_use]
    pub const fn data_identifier(self) -> u64 {
        self.data_identifier
    }
    #[must_use]
    pub const fn object_identifier(self) -> u64 {
        self.object_identifier
    }
    #[must_use]
    pub const fn expected_count(self) -> u32 {
        self.expected_count
    }
}

/// One exact ComponentDataReference owner count transition.
///
/// The source owner must match `expected_count` exactly and the resulting
/// count must remain non-zero.  A transition to zero is represented by
/// [`DataReferenceOwnerRemoval`], which lets the rewriter retain its existing
/// parent-removal semantics and avoids emitting an invalid zero-count owner.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DataReferenceOwnerCountUpdate<'source> {
    pub(super) component: ComponentSelector<'source>,
    pub(super) data_identifier: u64,
    pub(super) object_identifier: u64,
    pub(super) expected_count: u32,
    pub(super) new_count: u32,
}

impl<'source> DataReferenceOwnerCountUpdate<'source> {
    /// Construct a compare-and-update request.  Zero counts are rejected
    /// during preparation, keeping this constructor allocation-free and
    /// consistent with the other borrowed batch operations.
    #[must_use]
    pub const fn new(
        component: ComponentSelector<'source>,
        data_identifier: u64,
        object_identifier: u64,
        expected_count: u32,
        new_count: u32,
    ) -> Self {
        Self {
            component,
            data_identifier,
            object_identifier,
            expected_count,
            new_count,
        }
    }

    #[must_use]
    pub const fn component(self) -> ComponentSelector<'source> {
        self.component
    }
    #[must_use]
    pub const fn data_identifier(self) -> u64 {
        self.data_identifier
    }
    #[must_use]
    pub const fn object_identifier(self) -> u64 {
        self.object_identifier
    }
    #[must_use]
    pub const fn expected_count(self) -> u32 {
        self.expected_count
    }
    #[must_use]
    pub const fn new_count(self) -> u32 {
        self.new_count
    }
}

/// One atomic metadata-media transaction.  Each request is evaluated against
/// one source snapshot and either all selected records are published or no
/// bytes escape.
#[derive(Debug, Clone, Copy)]
pub struct MediaRewriteBatch<'source> {
    pub(super) data_additions: &'source [DataInfoAddition<'source>],
    pub(super) data_removals: &'source [DataInfoRemoval],
    pub(super) data_replacements: &'source [DataInfoContentReplacement<'source>],
    pub(super) owner_additions: &'source [DataReferenceOwnerAddition<'source>],
    pub(super) owner_removals: &'source [DataReferenceOwnerRemoval<'source>],
    pub(super) owner_updates: &'source [DataReferenceOwnerCountUpdate<'source>],
    pub(super) data_metadata_map_source: Option<DataMetadataMapSource<'source>>,
}

impl<'source> MediaRewriteBatch<'source> {
    #[must_use]
    pub const fn new(
        data_additions: &'source [DataInfoAddition<'source>],
        data_removals: &'source [DataInfoRemoval],
        owner_additions: &'source [DataReferenceOwnerAddition<'source>],
        owner_removals: &'source [DataReferenceOwnerRemoval<'source>],
    ) -> Self {
        Self {
            data_additions,
            data_removals,
            data_replacements: &[],
            owner_additions,
            owner_removals,
            owner_updates: &[],
            data_metadata_map_source: None,
        }
    }

    /// Construct a batch including exact non-zero owner count transitions.
    ///
    /// [`Self::new`] remains the four-slice constructor for source
    /// compatibility; callers that need count transitions can use this
    /// constructor or [`Self::with_owner_updates`].
    #[must_use]
    pub const fn new_with_owner_updates(
        data_additions: &'source [DataInfoAddition<'source>],
        data_removals: &'source [DataInfoRemoval],
        owner_additions: &'source [DataReferenceOwnerAddition<'source>],
        owner_removals: &'source [DataReferenceOwnerRemoval<'source>],
        owner_updates: &'source [DataReferenceOwnerCountUpdate<'source>],
    ) -> Self {
        Self {
            data_additions,
            data_removals,
            data_replacements: &[],
            owner_additions,
            owner_removals,
            owner_updates,
            data_metadata_map_source: None,
        }
    }

    /// Return a copy of this batch with exact owner count transitions.
    #[must_use]
    pub const fn with_owner_updates(
        mut self,
        owner_updates: &'source [DataReferenceOwnerCountUpdate<'source>],
    ) -> Self {
        self.owner_updates = owner_updates;
        self
    }

    /// Pair DataInfo removals with the validated external DataMetadataMap
    /// payload referenced by PackageMetadata field 10.
    #[must_use]
    pub const fn with_data_metadata_map_source(
        mut self,
        map_source: DataMetadataMapSource<'source>,
    ) -> Self {
        self.data_metadata_map_source = Some(map_source);
        self
    }

    /// Return a copy of this batch with strict DataInfo content
    /// compare-and-set replacements.
    #[must_use]
    pub const fn with_data_replacements(
        mut self,
        data_replacements: &'source [DataInfoContentReplacement<'source>],
    ) -> Self {
        self.data_replacements = data_replacements;
        self
    }

    /// Alias emphasizing that the replacement changes materialized content
    /// metadata while retaining the DataInfo identity and envelope.
    #[must_use]
    pub const fn with_content_replacements(
        self,
        data_replacements: &'source [DataInfoContentReplacement<'source>],
    ) -> Self {
        self.with_data_replacements(data_replacements)
    }

    /// Explicit DataInfo spelling for format owners that do not use the
    /// shorter `data_*` batch vocabulary.
    #[must_use]
    pub const fn with_data_info_replacements(
        self,
        data_replacements: &'source [DataInfoContentReplacement<'source>],
    ) -> Self {
        self.with_data_replacements(data_replacements)
    }

    /// Alias emphasizing that these are count transitions rather than owner
    /// additions or removals.
    #[must_use]
    pub const fn with_owner_count_updates(
        self,
        owner_updates: &'source [DataReferenceOwnerCountUpdate<'source>],
    ) -> Self {
        self.with_owner_updates(owner_updates)
    }

    #[must_use]
    pub const fn empty() -> Self {
        Self::new(&[], &[], &[], &[])
    }

    #[must_use]
    pub const fn data_additions(self) -> &'source [DataInfoAddition<'source>] {
        self.data_additions
    }
    #[must_use]
    pub const fn data_removals(self) -> &'source [DataInfoRemoval] {
        self.data_removals
    }
    #[must_use]
    pub const fn data_replacements(self) -> &'source [DataInfoContentReplacement<'source>] {
        self.data_replacements
    }
    #[must_use]
    pub const fn content_replacements(self) -> &'source [DataInfoContentReplacement<'source>] {
        self.data_replacements
    }
    #[must_use]
    pub const fn data_info_replacements(self) -> &'source [DataInfoContentReplacement<'source>] {
        self.data_replacements
    }
    #[must_use]
    pub const fn owner_additions(self) -> &'source [DataReferenceOwnerAddition<'source>] {
        self.owner_additions
    }
    #[must_use]
    pub const fn owner_removals(self) -> &'source [DataReferenceOwnerRemoval<'source>] {
        self.owner_removals
    }
    #[must_use]
    pub const fn owner_updates(self) -> &'source [DataReferenceOwnerCountUpdate<'source>] {
        self.owner_updates
    }
    #[must_use]
    pub const fn owner_count_updates(self) -> &'source [DataReferenceOwnerCountUpdate<'source>] {
        self.owner_updates
    }

    #[must_use]
    pub const fn data_metadata_map_source(self) -> Option<DataMetadataMapSource<'source>> {
        self.data_metadata_map_source
    }

    #[must_use]
    pub const fn is_empty(self) -> bool {
        self.data_additions.is_empty()
            && self.data_removals.is_empty()
            && self.data_replacements.is_empty()
            && self.owner_additions.is_empty()
            && self.owner_removals.is_empty()
            && self.owner_updates.is_empty()
    }
}
