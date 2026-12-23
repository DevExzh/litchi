use super::{DateSnapshot, DecodeError, DecodeLimit, DecodeOptions, DecodeReport, UuidSnapshot};

/// One ordered mutation of `TSD.CommentStorageArchive.replies`.
///
/// The ordinal is the source order among reply fields, not a text position or
/// a generated-message index.  This distinction is important for comments
/// containing equal reply text: reply identities are the only selected wire
/// values and are matched independently of any text projection.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CommentStorageReplyRewrite {
    /// Append one canonical reply reference after the existing root fields.
    Append { identifier: u64 },
    /// Replace one reply at `ordinal` when its identifier is still `expected_identifier`.
    Replace {
        ordinal: usize,
        expected_identifier: u64,
        replacement_identifier: u64,
    },
    /// Remove one reply at `ordinal` when its identifier is still `expected_identifier`.
    Remove {
        ordinal: usize,
        expected_identifier: u64,
    },
}

/// A checked replacement of the text field on one direct comment-storage
/// leaf.
///
/// The expectation is deliberately part of the request rather than an
/// implicit read-modify-write operation.  A package owner may use the
/// borrowed text projection when it has one, or use [`Self::with_fingerprint`]
/// when it retained only a source fingerprint.  The prepared value keeps the
/// replacement borrowed until execution; it never materializes a generated
/// `CommentStorageArchive`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CommentStorageLeafTextRewrite<'text> {
    pub(super) expected_text: Option<&'text str>,
    pub(super) expected_fingerprint: Option<u64>,
    pub(super) replacement_text: &'text str,
}

impl<'text> CommentStorageLeafTextRewrite<'text> {
    /// Expect the source's canonical text to match `expected_text`.
    #[must_use]
    pub const fn new(expected_text: &'text str, replacement_text: &'text str) -> Self {
        Self {
            expected_text: Some(expected_text),
            expected_fingerprint: None,
            replacement_text,
        }
    }

    /// Expect the complete source payload to have the supplied stable
    /// fingerprint.  The fingerprint is the value returned by
    /// [`comment_storage_source_fingerprint`](super::comment_storage_source_fingerprint).
    #[must_use]
    pub const fn with_fingerprint(expected_fingerprint: u64, replacement_text: &'text str) -> Self {
        Self {
            expected_text: None,
            expected_fingerprint: Some(expected_fingerprint),
            replacement_text,
        }
    }

    /// Build a request with an optional text expectation.  `None` is useful
    /// when the caller already checked a complete source fingerprint.
    #[must_use]
    pub const fn with_optional_text(
        expected_text: Option<&'text str>,
        replacement_text: &'text str,
    ) -> Self {
        Self {
            expected_text,
            expected_fingerprint: None,
            replacement_text,
        }
    }

    /// Add a complete-source fingerprint expectation.
    #[must_use]
    pub const fn expecting_fingerprint(mut self, fingerprint: u64) -> Self {
        self.expected_fingerprint = Some(fingerprint);
        self
    }

    /// Borrow the expected text, if one was supplied.
    #[must_use]
    pub const fn expected_text(self) -> Option<&'text str> {
        self.expected_text
    }

    /// Return the expected complete-source fingerprint, if supplied.
    #[must_use]
    pub const fn expected_fingerprint(self) -> Option<u64> {
        self.expected_fingerprint
    }

    /// Borrow the replacement text.
    #[must_use]
    pub const fn replacement_text(self) -> &'text str {
        self.replacement_text
    }
}

/// Compatibility spelling for callers that name the operation after its
/// direct leaf rather than its changed field.
pub type CommentStorageLeafRewrite<'text> = CommentStorageLeafTextRewrite<'text>;
/// Compatibility spelling used by the package owner.
pub type CommentStorageTextRewrite<'text> = CommentStorageLeafTextRewrite<'text>;

/// Canonical values for a newly created direct comment-storage leaf.
///
/// A leaf created by this codec has text, creation date, storage UUID, and an
/// optional author field, and no replies.  Object ownership, UUID collision
/// checks, and package metadata remain the package transaction's
/// responsibility.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CommentStorageLeafWrite<'text> {
    pub(super) text: &'text str,
    pub(super) creation_date: DateSnapshot,
    pub(super) author_identifier: u64,
    pub(super) author_present: bool,
    pub(super) storage_uuid: UuidSnapshot,
}

impl<'text> CommentStorageLeafWrite<'text> {
    /// Build a canonical direct leaf from already bounded semantic values.
    #[must_use]
    pub const fn new(
        text: &'text str,
        creation_date: DateSnapshot,
        author_identifier: u64,
        storage_uuid: UuidSnapshot,
    ) -> Self {
        Self {
            text,
            creation_date,
            author_identifier,
            author_present: true,
            storage_uuid,
        }
    }

    /// Build a canonical direct leaf without an author reference.
    ///
    /// Existing [`Self::new`] callers retain the original required-author
    /// contract. The private presence bit keeps `new(..., 0, ...)` invalid
    /// while giving package owners an explicit authorless form for native
    /// comments whose field 3 is absent.
    #[must_use]
    pub const fn without_author(
        text: &'text str,
        creation_date: DateSnapshot,
        storage_uuid: UuidSnapshot,
    ) -> Self {
        Self {
            text,
            creation_date,
            author_identifier: 0,
            author_present: false,
            storage_uuid,
        }
    }

    /// Build a canonical direct leaf from raw IEEE-754 seconds bits.
    #[must_use]
    pub const fn from_seconds_bits(
        text: &'text str,
        creation_date_seconds_bits: u64,
        author_identifier: u64,
        storage_uuid: UuidSnapshot,
    ) -> Self {
        Self::new(
            text,
            DateSnapshot::from_bits(creation_date_seconds_bits),
            author_identifier,
            storage_uuid,
        )
    }

    /// Build a canonical direct leaf from a floating-point date value.
    #[must_use]
    pub fn from_seconds(
        text: &'text str,
        creation_date_seconds: f64,
        author_identifier: u64,
        storage_uuid: UuidSnapshot,
    ) -> Self {
        Self::from_seconds_bits(
            text,
            creation_date_seconds.to_bits(),
            author_identifier,
            storage_uuid,
        )
    }

    #[must_use]
    pub const fn text(self) -> &'text str {
        self.text
    }

    #[must_use]
    pub const fn creation_date(self) -> DateSnapshot {
        self.creation_date
    }

    #[must_use]
    pub const fn creation_date_seconds_bits(self) -> u64 {
        self.creation_date.seconds_bits()
    }

    /// Return the author identifier, or zero when [`Self::without_author`]
    /// selected the absent field form.
    #[must_use]
    pub const fn author_identifier(self) -> u64 {
        self.author_identifier
    }

    /// Return whether the canonical field 3 author reference is present.
    #[must_use]
    pub const fn has_author(self) -> bool {
        self.author_present
    }

    #[must_use]
    pub const fn storage_uuid(self) -> UuidSnapshot {
        self.storage_uuid
    }
}

/// Compatibility spelling for a canonical direct storage write.
pub type CommentStorageLeaf<'text> = CommentStorageLeafWrite<'text>;

impl CommentStorageReplyRewrite {
    /// Construct an append operation.
    #[must_use]
    pub const fn append(identifier: u64) -> Self {
        Self::Append { identifier }
    }

    /// Construct a checked ordinal replacement.
    #[must_use]
    pub const fn replace(
        ordinal: usize,
        expected_identifier: u64,
        replacement_identifier: u64,
    ) -> Self {
        Self::Replace {
            ordinal,
            expected_identifier,
            replacement_identifier,
        }
    }

    /// Construct a checked ordinal removal.
    #[must_use]
    pub const fn remove(ordinal: usize, expected_identifier: u64) -> Self {
        Self::Remove {
            ordinal,
            expected_identifier,
        }
    }
}

/// Aggregate requirements for a prepared comment-reply rewrite.
///
/// The counters include the source preflight and the candidate verification
/// pass.  They intentionally include no package or archive bytes: those
/// physical ceilings belong to the enclosing package transaction.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    /// Source bytes inspected during preparation.
    pub input_bytes: usize,
    /// Exact candidate bytes emitted by execution.
    pub output_bytes: usize,
    /// Source plus candidate wire fields inspected.
    pub fields: usize,
    /// Source plus candidate wire work.
    pub work_bytes: usize,
    /// Maximum source/candidate wire depth.
    pub max_depth: u32,
    /// Source plus candidate reference envelopes.
    pub references: usize,
    /// Source plus candidate reply occurrences.
    pub replies: usize,
    /// Source plus candidate reference payload bytes.
    pub reference_bytes: usize,
    /// Conservative count of logical vector allocations requested by staging,
    /// output, and verification. This is not allocator-call telemetry.
    pub allocations: usize,
    /// Conservative upper bound for requested temporary reply-id/group bytes.
    /// Allocator capacity and package-owned scratch are intentionally outside
    /// this codec-local value.
    pub scratch_bytes: usize,
    /// Requested candidate bytes retained by the returned output. This is the
    /// exact logical length, not a claim about allocator capacity.
    pub retained_bytes: usize,
}

impl RewriteExecutionRequirements {
    /// Return a limit set that accepts exactly these requirements.
    #[must_use]
    pub const fn exact(self) -> RewriteExecutionLimits {
        RewriteExecutionLimits {
            input_bytes: self.input_bytes,
            output_bytes: self.output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            references: self.references,
            replies: self.replies,
            reference_bytes: self.reference_bytes,
            allocations: self.allocations,
            scratch_bytes: self.scratch_bytes,
            retained_bytes: self.retained_bytes,
        }
    }

    /// Compatibility spelling used by package transaction owners.
    #[must_use]
    pub const fn exact_limits(self) -> RewriteExecutionLimits {
        self.exact()
    }
}

/// Caller-provided ceilings replayed before a candidate allocation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    pub input_bytes: usize,
    pub output_bytes: usize,
    pub fields: usize,
    pub work_bytes: usize,
    pub max_depth: u32,
    pub references: usize,
    pub replies: usize,
    pub reference_bytes: usize,
    pub allocations: usize,
    pub scratch_bytes: usize,
    pub retained_bytes: usize,
}

impl RewriteExecutionLimits {
    /// Build exact limits from prepared requirements.
    #[must_use]
    pub const fn exact(requirements: RewriteExecutionRequirements) -> Self {
        requirements.exact()
    }

    /// Start with no additional execution restriction.
    #[must_use]
    pub const fn unrestricted() -> Self {
        Self {
            input_bytes: usize::MAX,
            output_bytes: usize::MAX,
            fields: usize::MAX,
            work_bytes: usize::MAX,
            max_depth: u32::MAX,
            references: usize::MAX,
            replies: usize::MAX,
            reference_bytes: usize::MAX,
            allocations: usize::MAX,
            scratch_bytes: usize::MAX,
            retained_bytes: usize::MAX,
        }
    }

    #[must_use]
    pub const fn with_input_bytes(mut self, value: usize) -> Self {
        self.input_bytes = value;
        self
    }
    #[must_use]
    pub const fn with_output_bytes(mut self, value: usize) -> Self {
        self.output_bytes = value;
        self
    }
    #[must_use]
    pub const fn with_fields(mut self, value: usize) -> Self {
        self.fields = value;
        self
    }
    #[must_use]
    pub const fn with_work_bytes(mut self, value: usize) -> Self {
        self.work_bytes = value;
        self
    }
    #[must_use]
    pub const fn with_max_depth(mut self, value: u32) -> Self {
        self.max_depth = value;
        self
    }
    #[must_use]
    pub const fn with_references(mut self, value: usize) -> Self {
        self.references = value;
        self
    }
    #[must_use]
    pub const fn with_replies(mut self, value: usize) -> Self {
        self.replies = value;
        self
    }
    #[must_use]
    pub const fn with_reference_bytes(mut self, value: usize) -> Self {
        self.reference_bytes = value;
        self
    }
    #[must_use]
    pub const fn with_allocations(mut self, value: usize) -> Self {
        self.allocations = value;
        self
    }
    #[must_use]
    pub const fn with_scratch_bytes(mut self, value: usize) -> Self {
        self.scratch_bytes = value;
        self
    }
    #[must_use]
    pub const fn with_retained_bytes(mut self, value: usize) -> Self {
        self.retained_bytes = value;
        self
    }
}

/// Exact source/candidate accounting returned by a prepared rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    pub(super) source: DecodeReport,
    pub(super) result: DecodeReport,
    pub(super) input_bytes: usize,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) references: usize,
    pub(super) replies: usize,
    pub(super) reference_bytes: usize,
    pub(super) allocations: usize,
    pub(super) scratch_bytes: usize,
    pub(super) retained_bytes: usize,
    pub(super) changed: bool,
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
    pub const fn replies(self) -> usize {
        self.replies
    }
    #[must_use]
    pub const fn reference_bytes(self) -> usize {
        self.reference_bytes
    }
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Whether execution changed any source byte.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }
}

/// Candidate bytes and exact accounting for one prepared rewrite.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RewriteOutput {
    pub(super) bytes: Vec<u8>,
    pub(super) report: RewriteReport,
}

impl RewriteOutput {
    /// Borrow candidate bytes without transferring ownership.
    #[must_use]
    pub fn bytes(&self) -> &[u8] {
        &self.bytes
    }

    /// Alias for callers that use the generic codec output convention.
    #[must_use]
    pub fn output(&self) -> &[u8] {
        self.bytes()
    }

    /// Transfer candidate bytes to the caller.
    #[must_use]
    pub fn into_bytes(self) -> Vec<u8> {
        self.bytes
    }

    /// Transfer candidate bytes to the caller.
    #[must_use]
    pub fn into_output(self) -> Vec<u8> {
        self.into_bytes()
    }

    /// Return exact execution accounting.
    #[must_use]
    pub const fn report(&self) -> RewriteReport {
        self.report
    }
}

pub(super) fn ensure_leaf_report_limits(
    report: DecodeReport,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if report.source_bytes > options.max_message_bytes {
        return Err(DecodeError::resource(DecodeLimit::OutputBytes {
            observed: report.source_bytes,
            maximum: options.max_message_bytes,
        }));
    }
    if report.fields > options.max_fields {
        return Err(DecodeError::resource(DecodeLimit::Fields {
            observed: report.fields,
            maximum: options.max_fields,
        }));
    }
    if report.work_bytes > options.max_work_bytes {
        return Err(DecodeError::resource(DecodeLimit::Work {
            observed: report.work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    if report.max_depth > options.recursion_limit {
        return Err(DecodeError::resource(DecodeLimit::Nesting {
            observed: report.max_depth,
            maximum: options.recursion_limit,
        }));
    }
    if report.references > options.max_references {
        return Err(DecodeError::resource(DecodeLimit::References {
            observed: report.references,
            maximum: options.max_references,
        }));
    }
    if report.text_bytes > options.max_text_bytes {
        return Err(DecodeError::resource(DecodeLimit::Text {
            observed: report.text_bytes,
            maximum: options.max_text_bytes,
        }));
    }
    Ok(())
}

pub(super) fn ensure_rewrite_requirements_limits(
    requirements: RewriteExecutionRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if requirements.input_bytes > options.max_message_bytes {
        return Err(DecodeError::resource(DecodeLimit::Bytes {
            observed: requirements.input_bytes,
            maximum: options.max_message_bytes,
        }));
    }
    if requirements.output_bytes > options.max_message_bytes {
        return Err(DecodeError::resource(DecodeLimit::OutputBytes {
            observed: requirements.output_bytes,
            maximum: options.max_message_bytes,
        }));
    }
    if requirements.fields > options.max_fields {
        return Err(DecodeError::resource(DecodeLimit::Fields {
            observed: requirements.fields,
            maximum: options.max_fields,
        }));
    }
    if requirements.work_bytes > options.max_work_bytes {
        return Err(DecodeError::resource(DecodeLimit::Work {
            observed: requirements.work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    if requirements.max_depth > options.recursion_limit {
        return Err(DecodeError::resource(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: options.recursion_limit,
        }));
    }
    if requirements.references > options.max_references {
        return Err(DecodeError::resource(DecodeLimit::References {
            observed: requirements.references,
            maximum: options.max_references,
        }));
    }
    Ok(())
}

pub(super) fn check_rewrite_limits(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    if requirements.input_bytes > limits.input_bytes {
        return Err(DecodeError::resource(DecodeLimit::Bytes {
            observed: requirements.input_bytes,
            maximum: limits.input_bytes,
        }));
    }
    if requirements.output_bytes > limits.output_bytes {
        return Err(DecodeError::resource(DecodeLimit::OutputBytes {
            observed: requirements.output_bytes,
            maximum: limits.output_bytes,
        }));
    }
    if requirements.fields > limits.fields {
        return Err(DecodeError::resource(DecodeLimit::Fields {
            observed: requirements.fields,
            maximum: limits.fields,
        }));
    }
    if requirements.work_bytes > limits.work_bytes {
        return Err(DecodeError::resource(DecodeLimit::Work {
            observed: requirements.work_bytes,
            maximum: limits.work_bytes,
        }));
    }
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError::resource(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: limits.max_depth,
        }));
    }
    if requirements.references > limits.references {
        return Err(DecodeError::resource(DecodeLimit::References {
            observed: requirements.references,
            maximum: limits.references,
        }));
    }
    if requirements.replies > limits.replies {
        return Err(DecodeError::resource(DecodeLimit::Replies {
            observed: requirements.replies,
            maximum: limits.replies,
        }));
    }
    if requirements.reference_bytes > limits.reference_bytes {
        return Err(DecodeError::resource(DecodeLimit::ReferenceBytes {
            observed: requirements.reference_bytes,
            maximum: limits.reference_bytes,
        }));
    }
    if requirements.allocations > limits.allocations {
        return Err(DecodeError::resource(DecodeLimit::Allocations {
            observed: requirements.allocations,
            maximum: limits.allocations,
        }));
    }
    if requirements.scratch_bytes > limits.scratch_bytes {
        return Err(DecodeError::resource(DecodeLimit::Scratch {
            observed: requirements.scratch_bytes,
            maximum: limits.scratch_bytes,
        }));
    }
    if requirements.retained_bytes > limits.retained_bytes {
        return Err(DecodeError::resource(DecodeLimit::Retained {
            observed: requirements.retained_bytes,
            maximum: limits.retained_bytes,
        }));
    }
    Ok(())
}
