/// Exact, locator-authorized component selector.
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

/// Borrowed exact selectors for a save-token publication.
///
/// Each selector authorizes exactly one current, unversioned component. The
/// component identifier and its effective locator (the explicit locator when
/// present, otherwise the preferred locator) must both match exactly.
#[derive(Debug, Clone, Copy)]
pub struct SaveTokenBatch<'source> {
    pub(super) components: &'source [ComponentSelector<'source>],
}

impl<'source> SaveTokenBatch<'source> {
    #[must_use]
    pub const fn new(components: &'source [ComponentSelector<'source>]) -> Self {
        Self { components }
    }

    #[must_use]
    pub const fn components(self) -> &'source [ComponentSelector<'source>] {
        self.components
    }

    #[must_use]
    pub const fn selectors(self) -> &'source [ComponentSelector<'source>] {
        self.components
    }
}

/// Canonical 128-bit UUID scalar pair.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct UuidBits {
    pub(super) lower: u64,
    pub(super) upper: u64,
}

impl UuidBits {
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

/// One object-to-UUID registry append.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ObjectUuidAddition<'source> {
    pub(super) component: ComponentSelector<'source>,
    pub(super) object_identifier: u64,
    pub(super) uuid: UuidBits,
}

impl<'source> ObjectUuidAddition<'source> {
    #[must_use]
    pub const fn new(
        component: ComponentSelector<'source>,
        object_identifier: u64,
        uuid: UuidBits,
    ) -> Self {
        Self {
            component,
            object_identifier,
            uuid,
        }
    }
    #[must_use]
    pub const fn component(self) -> ComponentSelector<'source> {
        self.component
    }
    #[must_use]
    pub const fn object_identifier(self) -> u64 {
        self.object_identifier
    }
    #[must_use]
    pub const fn uuid(self) -> UuidBits {
        self.uuid
    }
}

/// One source-component external-reference append.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ExternalReferenceAddition<'source> {
    pub(super) source: ComponentSelector<'source>,
    pub(super) target: ComponentSelector<'source>,
    pub(super) object_identifier: u64,
    pub(super) is_weak: Option<bool>,
}

/// One exact current-component object-to-UUID registry removal.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ObjectUuidRemoval<'source> {
    pub(super) component: ComponentSelector<'source>,
    pub(super) object_identifier: u64,
    pub(super) expected_uuid: UuidBits,
}

impl<'source> ObjectUuidRemoval<'source> {
    #[must_use]
    pub const fn new(
        component: ComponentSelector<'source>,
        object_identifier: u64,
        expected_uuid: UuidBits,
    ) -> Self {
        Self {
            component,
            object_identifier,
            expected_uuid,
        }
    }
    #[must_use]
    pub const fn component(self) -> ComponentSelector<'source> {
        self.component
    }
    #[must_use]
    pub const fn object_identifier(self) -> u64 {
        self.object_identifier
    }
    #[must_use]
    pub const fn expected_uuid(self) -> UuidBits {
        self.expected_uuid
    }
}

/// One exact current, unversioned component external-reference removal.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ExternalReferenceRemoval<'source> {
    pub(super) source: ComponentSelector<'source>,
    pub(super) target: ComponentSelector<'source>,
    pub(super) object_identifier: u64,
    pub(super) expected_is_weak: Option<bool>,
}

/// One exact ComponentDataReference owner removal.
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

impl<'source> ExternalReferenceRemoval<'source> {
    #[must_use]
    pub const fn new(
        source: ComponentSelector<'source>,
        target: ComponentSelector<'source>,
        object_identifier: u64,
        expected_is_weak: Option<bool>,
    ) -> Self {
        Self {
            source,
            target,
            object_identifier,
            expected_is_weak,
        }
    }
    #[must_use]
    pub const fn source(self) -> ComponentSelector<'source> {
        self.source
    }
    #[must_use]
    pub const fn target(self) -> ComponentSelector<'source> {
        self.target
    }
    #[must_use]
    pub const fn object_identifier(self) -> u64 {
        self.object_identifier
    }
    #[must_use]
    pub const fn expected_is_weak(self) -> Option<bool> {
        self.expected_is_weak
    }
}

/// One exact removal of the root `PackageMetadata.data_metadata_map`
/// reference (field 10).
///
/// The reference points at the object containing the package's
/// `DataMetadataMap`.  Removing the pointed-to object without also removing
/// this root edge would leave a dangling package-level owner, so the edge is
/// an explicit part of a removal transaction.  The nested `TSP.Reference` is
/// decoded strictly during the source scan; its unknown fields are retained
/// when the edge is not selected and are treated as a hostile extension when
/// the edge is selected.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DataMetadataMapRemoval {
    pub(super) object_identifier: u64,
}

impl DataMetadataMapRemoval {
    #[must_use]
    pub const fn new(object_identifier: u64) -> Self {
        Self { object_identifier }
    }

    #[must_use]
    pub const fn object_identifier(self) -> u64 {
        self.object_identifier
    }

    /// Alias that makes the root-reference role explicit at call sites.
    #[must_use]
    pub const fn map_object_identifier(self) -> u64 {
        self.object_identifier
    }
}

/// Descriptive alias for callers that prefer to distinguish the root edge
/// from the DataMetadataMap object itself.
pub type RootDataMetadataMapRemoval = DataMetadataMapRemoval;

/// Borrowed atomic removal request.
///
/// By default the source `last_object_identifier` is retained.  A focused
/// removal may instead attach a lower watermark with
/// [`Self::with_new_last_object_identifier`].  The lower watermark is applied
/// in the same candidate as the selected registry removals, which is
/// important for packages whose removed physical objects occupied the
/// trailing identifier suffix.  The request remains borrowed and the
/// candidate writer preserves every unselected raw span.
#[derive(Debug, Clone, Copy)]
pub struct RemovalBatch<'source> {
    pub(super) expected_last_object_identifier: u64,
    pub(super) new_last_object_identifier: Option<u64>,
    pub(super) object_uuids: &'source [ObjectUuidRemoval<'source>],
    pub(super) external_references: &'source [ExternalReferenceRemoval<'source>],
    pub(super) data_reference_owners: &'source [DataReferenceOwnerRemoval<'source>],
    pub(super) data_metadata_map: Option<DataMetadataMapRemoval>,
}

impl<'source> RemovalBatch<'source> {
    #[must_use]
    pub const fn new(
        expected_last_object_identifier: u64,
        object_uuids: &'source [ObjectUuidRemoval<'source>],
        external_references: &'source [ExternalReferenceRemoval<'source>],
        data_reference_owners: &'source [DataReferenceOwnerRemoval<'source>],
    ) -> Self {
        Self {
            expected_last_object_identifier,
            new_last_object_identifier: None,
            object_uuids,
            external_references,
            data_reference_owners,
            data_metadata_map: None,
        }
    }

    /// Request a replacement `last_object_identifier` for this removal.
    ///
    /// The codec validates that the replacement is positive and does not
    /// increase the source watermark.
    #[must_use]
    pub const fn with_new_last_object_identifier(mut self, identifier: u64) -> Self {
        self.new_last_object_identifier = Some(identifier);
        self
    }

    /// Add an exact root `data_metadata_map` edge removal to this borrowed
    /// batch.  The builder is `const` so callers can assemble a transaction
    /// without allocating an intermediate request object.
    #[must_use]
    pub const fn with_data_metadata_map(mut self, removal: DataMetadataMapRemoval) -> Self {
        self.data_metadata_map = Some(removal);
        self
    }
    #[must_use]
    pub const fn expected_last_object_identifier(self) -> u64 {
        self.expected_last_object_identifier
    }
    #[must_use]
    pub const fn new_last_object_identifier(self) -> Option<u64> {
        self.new_last_object_identifier
    }
    #[must_use]
    pub const fn object_uuids(self) -> &'source [ObjectUuidRemoval<'source>] {
        self.object_uuids
    }
    #[must_use]
    pub const fn external_references(self) -> &'source [ExternalReferenceRemoval<'source>] {
        self.external_references
    }
    #[must_use]
    pub const fn data_reference_owners(self) -> &'source [DataReferenceOwnerRemoval<'source>] {
        self.data_reference_owners
    }

    #[must_use]
    pub const fn data_metadata_map(self) -> Option<DataMetadataMapRemoval> {
        self.data_metadata_map
    }

    #[must_use]
    pub(super) const fn with_expected_last_object_identifier(self, expected: u64) -> Self {
        Self {
            expected_last_object_identifier: expected,
            new_last_object_identifier: self.new_last_object_identifier,
            object_uuids: self.object_uuids,
            external_references: self.external_references,
            data_reference_owners: self.data_reference_owners,
            data_metadata_map: self.data_metadata_map,
        }
    }

    #[must_use]
    pub(super) const fn output_last_object_identifier(self) -> u64 {
        match self.new_last_object_identifier {
            Some(identifier) => identifier,
            None => self.expected_last_object_identifier,
        }
    }

    #[must_use]
    pub(super) const fn changes_last_object_identifier(self) -> bool {
        match self.new_last_object_identifier {
            Some(identifier) => identifier != self.expected_last_object_identifier,
            None => false,
        }
    }
}

/// One atomic registry-removal, optional watermark release, and save-token
/// transition.
///
/// The two borrowed batches are evaluated against the same source snapshot
/// and published as one candidate.  This is intentionally separate from
/// [`Batch`]: removal normally keeps `last_object_identifier` unchanged, but
/// may lower it when the embedded [`RemovalBatch`] carries a release target;
/// a save-token transition changes fields 8 and 12.
#[derive(Debug, Clone, Copy)]
pub struct RemovalSaveTokenBatch<'source> {
    pub(super) removals: RemovalBatch<'source>,
    pub(super) save_tokens: SaveTokenBatch<'source>,
}

impl<'source> RemovalSaveTokenBatch<'source> {
    #[must_use]
    pub const fn new(
        removals: RemovalBatch<'source>,
        save_tokens: SaveTokenBatch<'source>,
    ) -> Self {
        Self {
            removals,
            save_tokens,
        }
    }

    #[must_use]
    pub const fn removals(self) -> RemovalBatch<'source> {
        self.removals
    }

    #[must_use]
    pub const fn save_tokens(self) -> SaveTokenBatch<'source> {
        self.save_tokens
    }
}

/// One atomic registry-addition and save-token transition.
///
/// The additions update the root last-object watermark and append the
/// requested current-component UUID/external-reference records.  The save
/// token batch must cover exactly the current source components touched by
/// those additions; each covered component receives the one new root token.
/// The two borrowed requests are evaluated against one source snapshot and
/// published as one candidate.
#[derive(Debug, Clone, Copy)]
pub struct AdditionSaveTokenBatch<'source> {
    pub(super) additions: Batch<'source>,
    pub(super) save_tokens: SaveTokenBatch<'source>,
}

impl<'source> AdditionSaveTokenBatch<'source> {
    #[must_use]
    pub const fn new(additions: Batch<'source>, save_tokens: SaveTokenBatch<'source>) -> Self {
        Self {
            additions,
            save_tokens,
        }
    }

    #[must_use]
    pub const fn additions(self) -> Batch<'source> {
        self.additions
    }

    #[must_use]
    pub const fn save_tokens(self) -> SaveTokenBatch<'source> {
        self.save_tokens
    }
}

/// Borrowed atomic registry transition containing both removals and
/// additions.  The two sides share one expected root watermark; the new
/// watermark is written once after all selected records have been applied.
///
/// This is intentionally a distinct request type instead of asking callers
/// to execute two prepared rewrites.  A replacement such as an old external
/// edge becoming a new weak edge must be validated against one source
/// snapshot and published in one candidate, otherwise the first transition
/// can make the second one observe a state that was never actually owned by
/// the package.
#[derive(Debug, Clone, Copy)]
pub struct CombinedBatch<'source> {
    pub(super) expected_last_object_identifier: u64,
    pub(super) new_last_object_identifier: u64,
    pub(super) additions_object_uuids: &'source [ObjectUuidAddition<'source>],
    pub(super) additions_external_references: &'source [ExternalReferenceAddition<'source>],
    pub(super) removals_object_uuids: &'source [ObjectUuidRemoval<'source>],
    pub(super) removals_external_references: &'source [ExternalReferenceRemoval<'source>],
    pub(super) removals_data_reference_owners: &'source [DataReferenceOwnerRemoval<'source>],
    pub(super) removal_data_metadata_map: Option<DataMetadataMapRemoval>,
}

impl<'source> CombinedBatch<'source> {
    #[must_use]
    pub const fn new(
        expected_last_object_identifier: u64,
        new_last_object_identifier: u64,
        additions_object_uuids: &'source [ObjectUuidAddition<'source>],
        additions_external_references: &'source [ExternalReferenceAddition<'source>],
        removals_object_uuids: &'source [ObjectUuidRemoval<'source>],
        removals_external_references: &'source [ExternalReferenceRemoval<'source>],
        removals_data_reference_owners: &'source [DataReferenceOwnerRemoval<'source>],
    ) -> Self {
        Self {
            expected_last_object_identifier,
            new_last_object_identifier,
            additions_object_uuids,
            additions_external_references,
            removals_object_uuids,
            removals_external_references,
            removals_data_reference_owners,
            removal_data_metadata_map: None,
        }
    }

    /// Add an exact root `data_metadata_map` removal to this transition.
    #[must_use]
    pub const fn with_data_metadata_map(mut self, removal: DataMetadataMapRemoval) -> Self {
        self.removal_data_metadata_map = Some(removal);
        self
    }

    #[must_use]
    pub const fn expected_last_object_identifier(self) -> u64 {
        self.expected_last_object_identifier
    }
    #[must_use]
    pub const fn new_last_object_identifier(self) -> u64 {
        self.new_last_object_identifier
    }
    #[must_use]
    pub const fn additions_object_uuids(self) -> &'source [ObjectUuidAddition<'source>] {
        self.additions_object_uuids
    }
    #[must_use]
    pub const fn additions_external_references(
        self,
    ) -> &'source [ExternalReferenceAddition<'source>] {
        self.additions_external_references
    }
    #[must_use]
    pub const fn removals_object_uuids(self) -> &'source [ObjectUuidRemoval<'source>] {
        self.removals_object_uuids
    }
    #[must_use]
    pub const fn removals_external_references(
        self,
    ) -> &'source [ExternalReferenceRemoval<'source>] {
        self.removals_external_references
    }
    #[must_use]
    pub const fn removals_data_reference_owners(
        self,
    ) -> &'source [DataReferenceOwnerRemoval<'source>] {
        self.removals_data_reference_owners
    }
    #[must_use]
    pub const fn removal_data_metadata_map(self) -> Option<DataMetadataMapRemoval> {
        self.removal_data_metadata_map
    }

    #[must_use]
    pub(super) const fn additions(self) -> Batch<'source> {
        Batch::new(
            self.expected_last_object_identifier,
            self.new_last_object_identifier,
            self.additions_object_uuids,
            self.additions_external_references,
        )
    }

    #[must_use]
    pub(super) const fn removals(self) -> RemovalBatch<'source> {
        self.removals_with_expected_last(self.expected_last_object_identifier)
    }

    #[must_use]
    pub(super) const fn removals_with_expected_last(
        self,
        expected_last_object_identifier: u64,
    ) -> RemovalBatch<'source> {
        let mut batch = RemovalBatch::new(
            expected_last_object_identifier,
            self.removals_object_uuids,
            self.removals_external_references,
            self.removals_data_reference_owners,
        );
        if let Some(removal) = self.removal_data_metadata_map {
            batch = batch.with_data_metadata_map(removal);
        }
        batch
    }
}

/// One atomic combined registry transition and deduplicated save-token
/// transition.  Every distinct current component touched by either side must
/// occur exactly once in `save_tokens`.
#[derive(Debug, Clone, Copy)]
pub struct CombinedSaveTokenBatch<'source> {
    pub(super) transition: CombinedBatch<'source>,
    pub(super) save_tokens: SaveTokenBatch<'source>,
}

impl<'source> CombinedSaveTokenBatch<'source> {
    #[must_use]
    pub const fn new(
        transition: CombinedBatch<'source>,
        save_tokens: SaveTokenBatch<'source>,
    ) -> Self {
        Self {
            transition,
            save_tokens,
        }
    }

    #[must_use]
    pub const fn transition(self) -> CombinedBatch<'source> {
        self.transition
    }

    #[must_use]
    pub const fn additions(self) -> Batch<'source> {
        self.transition.additions()
    }

    #[must_use]
    pub const fn removals(self) -> RemovalBatch<'source> {
        self.transition.removals()
    }

    #[must_use]
    pub const fn save_tokens(self) -> SaveTokenBatch<'source> {
        self.save_tokens
    }
}

impl<'source> ExternalReferenceAddition<'source> {
    #[must_use]
    pub const fn new(
        source: ComponentSelector<'source>,
        target: ComponentSelector<'source>,
        object_identifier: u64,
        is_weak: Option<bool>,
    ) -> Self {
        Self {
            source,
            target,
            object_identifier,
            is_weak,
        }
    }
    #[must_use]
    pub const fn source(self) -> ComponentSelector<'source> {
        self.source
    }
    #[must_use]
    pub const fn target(self) -> ComponentSelector<'source> {
        self.target
    }
    #[must_use]
    pub const fn object_identifier(self) -> u64 {
        self.object_identifier
    }
    #[must_use]
    pub const fn is_weak(self) -> Option<bool> {
        self.is_weak
    }
}

/// Borrowed atomic publication request.
#[derive(Debug, Clone, Copy)]
pub struct Batch<'source> {
    pub(super) expected_last_object_identifier: u64,
    pub(super) new_last_object_identifier: u64,
    pub(super) object_uuids: &'source [ObjectUuidAddition<'source>],
    pub(super) external_references: &'source [ExternalReferenceAddition<'source>],
}

impl<'source> Batch<'source> {
    #[must_use]
    pub const fn new(
        expected_last_object_identifier: u64,
        new_last_object_identifier: u64,
        object_uuids: &'source [ObjectUuidAddition<'source>],
        external_references: &'source [ExternalReferenceAddition<'source>],
    ) -> Self {
        Self {
            expected_last_object_identifier,
            new_last_object_identifier,
            object_uuids,
            external_references,
        }
    }
    #[must_use]
    pub const fn expected_last_object_identifier(self) -> u64 {
        self.expected_last_object_identifier
    }
    #[must_use]
    pub const fn new_last_object_identifier(self) -> u64 {
        self.new_last_object_identifier
    }
    #[must_use]
    pub const fn object_uuids(self) -> &'source [ObjectUuidAddition<'source>] {
        self.object_uuids
    }
    #[must_use]
    pub const fn external_references(self) -> &'source [ExternalReferenceAddition<'source>] {
        self.external_references
    }
}
