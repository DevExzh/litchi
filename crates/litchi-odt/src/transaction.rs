//! Immutable, source-bound transactions for packaged ODT documents.
//!
//! This is the safe package-level mutation boundary. It intentionally stages
//! only operations that keep the authoritative XML snapshot intact: callers
//! get exact no-op bytes, source-checked reversible patches, and a complete
//! compact-XML audit before publication. Broader structural `MutableDocument`
//! operations remain available separately while their opaque-content
//! preservation contracts are migrated to this transaction surface.

#![deny(
    clippy::expect_used,
    clippy::panic,
    clippy::todo,
    clippy::unimplemented,
    clippy::unwrap_used
)]

use crate::{
    Document,
    elements::field::{DynamicTextField, FieldParser},
    mutable::MutableDocument,
};
use litchi_core::{
    BlobBundle, BlobId, BlobLimits, Error as CoreError, ForwardOnly, History as CoreHistory,
    JoinedSubEdits, Patch as CorePatch, PatchLimits, PatchOperation, Result as CoreResult,
    Reversible, ReversibleOperation, SubEdit, ThreeWayMergePlan,
};
use serde_json::Value;
use std::{
    collections::{BTreeMap, BTreeSet},
    sync::Arc,
};

mod document_verbs;

pub use crate::package::paragraph_transfer::ParagraphTransferPlan;
/// Shared zero-based semantic collection position.
pub use litchi_core::Position;
pub use litchi_core::{
    CompositionLimits, ConflictSet, HistoryLimits, MergeChoice, SubEditConflict, SubEditJoinFailure,
};
/// The family error of package-level verbs, [`Edit::commit`] and
/// [`Package::apply`]: typed limits plus the common-core payload.
pub use litchi_odf_common::Error;
use litchi_odf_common::Error as PackageError;
/// The dimension named by [`Error::Limit`] and [`Error::InvalidLimit`].
pub use litchi_odf_common::LimitKind;
pub use litchi_odf_common::OpenOptions;
use litchi_odf_common::SemanticLimitKind;
use litchi_odf_common::XmlStreamLimits;

type FamilyResult<T> = Result<T, PackageError>;

pub(crate) const MAX_PACKAGE_BYTES: usize = 64 * 1024 * 1024;
const MAX_DURABLE_TRANSFER_EXPANSION_BYTES: usize = MAX_PACKAGE_BYTES;
const MAX_OPERATIONS: usize = 1_024;
/// Body edits compile to one splice publication, so one edit admits more of
/// them than of the operations that each republish the package.
const MAX_BODY_OPERATIONS: usize = 65_536;
const MAX_WIRE_JSON_BYTES: usize = 192 * 1024 * 1024;
const MAX_SEMANTIC_TEXT_BYTES: usize = 1024 * 1024;
const MAX_PLAIN_PARAGRAPH_MOVE_POSITIONS: usize = 4_096;
const DURABLE_FORMAT: &str = "litchi.odt";
const RESTORE_OPERATION: &str = "snapshot.restore";
const NOOP_OPERATION: &str = "transaction.noop";
const SOURCE_PRECONDITION: &str = "source_sha256";
const TARGET_PRECONDITION: &str = "target_sha256";
const DEFAULT_COMPOSITION_LIMITS: CompositionLimits =
    CompositionLimits::new(1_024, 64, 4_096, 1_024);

/// The immutable owner of one packaged ODT artifact.
///
/// `Package` owns every state verb: ingress (`open*`, `from_bytes*`,
/// `from_reader*`), the primary [`Edit`] transaction, patch application and
/// output (`save`, `save_with_durability`, `to_bytes`, `write_to`). It is
/// cheap to clone; clones share the exact bytes, the validated archive index
/// and the parsed [`Document`] projection. A commit publishes a new package
/// and never mutates its source.
#[derive(Clone)]
pub struct Package {
    bytes: Arc<Vec<u8>>,
    /// The validated physical package retained alongside its byte owner.
    ///
    /// `OwnedPackage` keeps the immutable ZIP index in an `Arc`, so reopening
    /// a snapshot for semantic validation can reuse the already-built
    /// central-directory/index state instead of rebuilding it from the same
    /// bytes. The byte handle remains separate because lineage and exact
    /// source authorization intentionally compare the immutable artifact.
    package: crate::core::OwnedPackage,
    /// The caller-selected raw XML policy retained across projections,
    /// edits, commits and patch replay.
    xml_limits: XmlStreamLimits,
    /// The parsed read-only projection of exactly these bytes. Opened and
    /// committed packages hold it from construction; freshly built packages
    /// parse it on first use.
    document: Arc<std::sync::OnceLock<Document>>,
}

impl std::fmt::Debug for Package {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("Package")
            .field("bytes", &self.bytes.len())
            .finish_non_exhaustive()
    }
}

impl Package {
    /// Create the minimal valid text document.
    ///
    /// # Errors
    ///
    /// Returns an error only when the fixed minimal package cannot be built.
    pub fn new() -> Result<Self, PackageError> {
        crate::Builder::new().build()
    }

    /// Open an ODT package from a path with the default [`OpenOptions`].
    ///
    /// # Errors
    ///
    /// Returns [`PackageError::Limit`] when a source dimension is exceeded and
    /// [`PackageError::Core`] for I/O, archive or family-validation failures.
    pub fn open(path: impl AsRef<std::path::Path>) -> Result<Self, PackageError> {
        Self::open_with_options(path, OpenOptions::new())
    }

    /// Open an ODT package from a path under caller-selected limits.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn open_with_options(
        path: impl AsRef<std::path::Path>,
        options: OpenOptions,
    ) -> Result<Self, PackageError> {
        let file = litchi_core::source::open_input_file(path)?;
        Self::from_reader_with_options(file, options)
    }

    /// Open a password-encrypted ODT package from a path.
    ///
    /// # Errors
    ///
    /// As [`Self::open`]; a wrong password fails while the projection reads
    /// the encrypted parts.
    pub fn open_with_password(
        path: impl AsRef<std::path::Path>,
        password: impl Into<String>,
    ) -> Result<Self, PackageError> {
        Self::open_with_password_and_options(path, password, OpenOptions::new())
    }

    /// Open a password-encrypted ODT package under caller-selected limits.
    ///
    /// # Errors
    ///
    /// As [`Self::open_with_password`].
    pub fn open_with_password_and_options(
        path: impl AsRef<std::path::Path>,
        password: impl Into<String>,
        options: OpenOptions,
    ) -> Result<Self, PackageError> {
        let password = zeroize::Zeroizing::new(password.into());
        let file = litchi_core::source::open_input_file(path)?;
        let package = crate::core::OwnedPackage::from_reader_with_password_and_options(
            file,
            password.as_str(),
            options,
        )?;
        Self::from_owned_package_with_options(package, options)
    }

    /// Open an ODT package from bytes (the bytes are copied).
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn from_bytes(bytes: &[u8]) -> Result<Self, PackageError> {
        Self::from_bytes_with_options(bytes, OpenOptions::new())
    }

    /// Open an ODT package from bytes under caller-selected limits.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn from_bytes_with_options(
        bytes: &[u8],
        options: OpenOptions,
    ) -> Result<Self, PackageError> {
        let limits = options.source_limits_value();
        check_input_bytes(bytes.len(), limits)?;
        Self::from_vec_with_options(copy_input(bytes)?, options)
    }

    /// Open a password-encrypted ODT package from bytes.
    ///
    /// # Errors
    ///
    /// As [`Self::open_with_password`].
    pub fn from_bytes_with_password(
        bytes: &[u8],
        password: impl Into<String>,
    ) -> Result<Self, PackageError> {
        Self::from_bytes_with_password_and_options(bytes, password, OpenOptions::new())
    }

    /// Open a password-encrypted ODT package from bytes under caller-selected
    /// limits.
    ///
    /// # Errors
    ///
    /// As [`Self::open_with_password`].
    pub fn from_bytes_with_password_and_options(
        bytes: &[u8],
        password: impl Into<String>,
        options: OpenOptions,
    ) -> Result<Self, PackageError> {
        let password = zeroize::Zeroizing::new(password.into());
        let limits = options.source_limits_value();
        check_input_bytes(bytes.len(), limits)?;
        let package = crate::core::OwnedPackage::from_bytes_with_password_and_options(
            copy_input(bytes)?,
            password.as_str(),
            OpenOptions::new().source_limits(limits),
        )?;
        Self::from_owned_package_with_options(package, options)
    }

    /// Open an ODT package from a reader with the default [`OpenOptions`].
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn from_reader(reader: impl std::io::Read) -> Result<Self, PackageError> {
        Self::from_reader_with_options(reader, OpenOptions::new())
    }

    /// Open an ODT package from a reader under caller-selected limits. The
    /// reader is consumed through an input-limit guard before indexing.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    pub fn from_reader_with_options(
        reader: impl std::io::Read,
        options: OpenOptions,
    ) -> Result<Self, PackageError> {
        let package = crate::core::OwnedPackage::from_reader_with_options(reader, options)?;
        Self::from_owned_package_with_options(package, options)
    }

    /// Adopt a packaged ODF result prepared by smart detection, reusing its
    /// validated archive index.
    ///
    /// # Errors
    ///
    /// Returns [`litchi_core::Error::UnexpectedFormat`] (as
    /// [`PackageError::Core`]) when the prepared package is another family.
    pub fn from_prepared_package(
        prepared: crate::core::PreparedPackage,
    ) -> Result<Self, PackageError> {
        Self::from_prepared_package_with_options(prepared, OpenOptions::new())
    }

    /// Adopt a prepared package under the semantic limits in `options`.
    /// Its source limits were applied when the archive was prepared.
    ///
    /// # Errors
    ///
    /// As [`Self::from_prepared_package`], plus a typed semantic limit failure.
    pub fn from_prepared_package_with_options(
        prepared: crate::core::PreparedPackage,
        options: OpenOptions,
    ) -> Result<Self, PackageError> {
        if prepared.format() != litchi_core::FileFormat::Odt {
            return Err(PackageError::Core(litchi_core::Error::UnexpectedFormat {
                detected: prepared.format(),
            }));
        }
        Self::from_owned_package_with_options(prepared.into_package(), options)
    }

    /// Adopt a prepared package of any ODF text-body family — ODT, an
    /// OpenDocument web template (`FileFormat::Oth`) or a master document
    /// (`FileFormat::Odm`) — through this crate's text model, reusing the
    /// validated archive index. Every member outside the edited parts keeps
    /// its source bytes, so the package keeps its own MIME type. This is the
    /// reuse hook of the unified OTH/ODM adapters.
    ///
    /// # Errors
    ///
    /// Returns [`litchi_core::Error::UnexpectedFormat`] (as
    /// [`PackageError::Core`]) for any other family.
    pub fn from_prepared_text_package(
        prepared: crate::core::PreparedPackage,
    ) -> Result<Self, PackageError> {
        Self::from_prepared_text_package_with_options(prepared, OpenOptions::new())
    }

    /// Adopt a prepared text-family package under the semantic limits in
    /// `options`, reusing the archive and its already-applied source policy.
    ///
    /// # Errors
    ///
    /// As [`Self::from_prepared_text_package`], plus a typed semantic limit failure.
    pub fn from_prepared_text_package_with_options(
        prepared: crate::core::PreparedPackage,
        options: OpenOptions,
    ) -> Result<Self, PackageError> {
        use litchi_core::detection::FileFormat;
        match prepared.format() {
            FileFormat::Odt => Self::from_prepared_package_with_options(prepared, options),
            FileFormat::Oth | FileFormat::Odm => {
                Self::from_owned_package_with_options(prepared.into_package(), options)
            },
            detected => Err(PackageError::Core(litchi_core::Error::UnexpectedFormat {
                detected,
            })),
        }
    }

    fn from_vec_with_options(bytes: Vec<u8>, options: OpenOptions) -> Result<Self, PackageError> {
        let package = crate::core::OwnedPackage::from_bytes_with_options(bytes, options)?;
        Self::from_owned_package_with_options(package, options)
    }

    fn from_owned_package_with_options(
        package: crate::core::OwnedPackage,
        options: OpenOptions,
    ) -> Result<Self, PackageError> {
        let document = Document::from_owned_package_with_limits(
            package,
            options.semantic_limits_value(),
            options.xml_limits_value(),
        )?;
        Ok(Self::from_parsed(document))
    }

    /// Adopt a parsed projection; the package shares its exact bytes.
    pub(crate) fn from_parsed(document: Document) -> Self {
        let xml_limits = document.transaction_xml_limits();
        let package = document.transaction_package().clone_without_password();
        Self {
            bytes: package.shared_bytes(),
            package,
            xml_limits,
            document: Arc::new(std::sync::OnceLock::from(document)),
        }
    }

    /// Adopt complete bytes written by the crate's own authoring codecs. The
    /// archive is indexed and validated now; the projection is parsed on the
    /// first [`Self::document`] call.
    pub(crate) fn from_authored(bytes: Vec<u8>) -> CoreResult<Self> {
        let package = crate::core::OwnedPackage::from_bytes(bytes)?;
        Ok(Self {
            bytes: package.shared_bytes(),
            package,
            xml_limits: XmlStreamLimits::owner_default_value(),
            document: Arc::new(std::sync::OnceLock::new()),
        })
    }

    /// Reopen complete bytes produced inside the crate.
    pub(crate) fn from_vec(bytes: Vec<u8>) -> CoreResult<Self> {
        Ok(Self::from_parsed(Document::from_bytes(bytes)?))
    }

    pub(crate) fn from_vec_with_xml_limits(
        bytes: Vec<u8>,
        xml_limits: XmlStreamLimits,
    ) -> CoreResult<Self> {
        Ok(Self::from_parsed(Document::from_bytes_with_xml_limits(
            bytes, xml_limits,
        )?))
    }

    pub(crate) const fn xml_limits_value(&self) -> XmlStreamLimits {
        self.xml_limits
    }

    /// Captures the exact bytes backing an already validated document.
    pub(crate) fn from_document(document: &Document) -> CoreResult<Self> {
        Ok(Self::from_parsed(document.clone()))
    }

    /// The owned read-only projection of this package (one reference-count
    /// increment once parsed).
    ///
    /// # Errors
    ///
    /// Returns the parse failure of a freshly built package whose projection
    /// has not been parsed yet; opened and committed packages never fail.
    pub fn document(&self) -> FamilyResult<Document> {
        if let Some(document) = self.document.get() {
            return Ok(document.clone());
        }
        let document = Document::from_owned_package_with_limits(
            self.package.clone(),
            litchi_odf_common::SemanticLimits::DEFAULT,
            self.xml_limits,
        )?;
        Ok(self.document.get_or_init(|| document).clone())
    }

    /// Repairs tolerated while this package was opened.
    #[must_use]
    pub fn tolerance_report(&self) -> &litchi_odf_common::leniency::ToleranceReport {
        match self.document.get() {
            Some(document) => document.tolerance_report(),
            None => self.package.tolerance_report(),
        }
    }

    /// Apply a primary-transaction patch to this exact package.
    ///
    /// # Errors
    ///
    /// Returns [`PackageError::PatchConflict`] when this package is not
    /// byte-identical to the patch source.
    pub fn apply(&self, patch: &Patch) -> Result<Commit, PackageError> {
        if !patch.is_applicable_to(self) {
            return Err(PackageError::patch_conflict(
                "odt.apply",
                "the package is not the patch source",
            ));
        }
        Ok(Commit::replayed(patch.apply(self)?, patch.clone()))
    }

    /// Atomically replace `path` with this package (full durability).
    ///
    /// The artifact is staged in a sibling temporary file and published with
    /// one rename; a failure before publication leaves the destination
    /// unchanged.
    ///
    /// # Errors
    ///
    /// Returns [`PackageError::Core`] carrying the I/O failure.
    pub fn save(&self, path: impl AsRef<std::path::Path>) -> Result<(), PackageError> {
        self.save_with_durability(path, litchi_core::Durability::Full)
    }

    /// Atomically replace `path` with this package under explicit durability.
    ///
    /// # Errors
    ///
    /// As [`Self::save`].
    pub fn save_with_durability(
        &self,
        path: impl AsRef<std::path::Path>,
        durability: litchi_core::Durability,
    ) -> Result<(), PackageError> {
        litchi_odf_common::publish::save_bytes(path.as_ref(), self.as_bytes(), durability)
    }

    /// Copy the exact package bytes.
    ///
    /// # Errors
    ///
    /// Returns an allocation failure.
    pub fn to_bytes(&self) -> Result<Vec<u8>, PackageError> {
        Ok(copy_input(self.as_bytes())?)
    }

    /// Write the exact package bytes to a stream.
    ///
    /// # Errors
    ///
    /// Returns the stream's I/O failure.
    pub fn write_to(&self, mut writer: impl std::io::Write) -> Result<(), PackageError> {
        writer.write_all(self.as_bytes())?;
        Ok(())
    }

    /// Returns the exact package bytes represented by this snapshot.
    #[must_use]
    pub fn as_bytes(&self) -> &[u8] {
        self.bytes.as_slice()
    }

    /// Return the identity of the validated physical package index retained
    /// by this snapshot.
    #[doc(hidden)]
    #[must_use]
    pub fn prepared_index_identity(&self) -> usize {
        self.package.prepared_index_identity()
    }

    /// Starts a detached, failure-atomic package edit.
    #[must_use]
    pub fn edit(&self) -> Edit {
        Edit {
            source: self.clone(),
            operations: Vec::new(),
            body: None,
        }
    }

    /// Starts a body edit on the package returned by [`crate::flat::Document::to_package`].
    /// Automatic styles in a flat document are shared by the two projected XML parts.
    #[must_use]
    pub fn edit_flat_projection(&self) -> Edit {
        let mut edit = self.edit();
        edit.body = Some(Box::new(crate::body::BodyEdits::flat_projection()));
        edit
    }

    /// Starts a detached edit of the document properties in `meta.xml`.
    #[must_use]
    pub fn edit_metadata(&self) -> crate::metadata::Edit {
        crate::metadata::Edit::new(self)
    }

    /// Applies a metadata patch to the exact snapshot it was made from.
    ///
    /// # Errors
    ///
    /// Returns [`PackageError::PatchConflict`] when this package is not the
    /// patch's source snapshot.
    pub fn apply_metadata(
        &self,
        patch: &crate::metadata::Patch,
    ) -> Result<crate::metadata::Commit, PackageError> {
        let (package, primary) = self.apply(patch.primary())?.into_parts();
        Ok(crate::metadata::Commit::replayed(package, primary))
    }

    /// Starts a bounded deterministic collection of independently prepared edits.
    #[must_use]
    pub fn joined_edits(&self) -> JoinedEdits {
        JoinedEdits::new(self.clone(), DEFAULT_COMPOSITION_LIMITS)
    }

    /// Starts commit-coupled bounded undo/redo history at this snapshot.
    #[must_use]
    pub fn history(&self, limits: HistoryLimits) -> History {
        History::new(self.clone(), limits)
    }

    /// Reports the package envelope policy enforced by immutable edits.
    pub fn envelope_kind(&self) -> FamilyResult<EnvelopeKind> {
        Ok(envelope_kind(self)?)
    }

    /// Plans transfer of one dependency-free direct plain paragraph from an
    /// immutable donor snapshot into this destination snapshot.
    ///
    /// The target position is an insertion position, so `paragraph_count` is
    /// accepted for append.  The donor and destination are both checked before
    /// any bytes are retained by the plan.
    pub fn plan_plain_paragraph_transfer_from(
        &self,
        donor: &Package,
        source: Position,
        target: Position,
    ) -> FamilyResult<ParagraphTransferPlan> {
        Ok(crate::package::paragraph_transfer::plan_one(
            self, donor, source, target,
        )?)
    }

    /// Plans transfer of a bounded ordered batch of dependency-free direct
    /// plain paragraphs from an immutable donor snapshot.
    pub fn plan_plain_paragraphs_transfer_from(
        &self,
        donor: &Package,
        sources: &[Position],
        target: Position,
    ) -> FamilyResult<ParagraphTransferPlan> {
        Ok(crate::package::paragraph_transfer::plan_many(
            self, donor, sources, target,
        )?)
    }

    /// Alias using the singular operation name for callers passing a batch
    /// slice of length one or more.
    pub fn plan_plain_paragraph_transfer_batch_from(
        &self,
        donor: &Package,
        sources: &[Position],
        target: Position,
    ) -> FamilyResult<ParagraphTransferPlan> {
        self.plan_plain_paragraphs_transfer_from(donor, sources, target)
    }
}

fn apply_annotation_operation(
    document: &mut Document,
    operation: &AnnotationOperation,
) -> CoreResult<OperationResult> {
    use crate::package::annotation::AnnotationHost;
    let package = document.transaction_package();
    let content = document.transaction_content_xml();
    let xml_limits = document.transaction_xml_limits();
    let (bytes, result) = match operation {
        AnnotationOperation::Add { anchor, annotation } => {
            let (bytes, index) = crate::package::annotation::add(
                package,
                content,
                AnnotationHost::Text,
                anchor,
                annotation,
                &xml_limits,
            )?;
            (bytes, OperationResult::Index(index))
        },
        AnnotationOperation::Replace { index, annotation } => (
            crate::package::annotation::replace(
                package,
                content,
                AnnotationHost::Text,
                *index,
                annotation,
                &xml_limits,
            )?,
            OperationResult::Unit,
        ),
        AnnotationOperation::Update { index, update } => (
            crate::package::annotation::update(
                package,
                content,
                AnnotationHost::Text,
                *index,
                update,
                &xml_limits,
            )?,
            OperationResult::Unit,
        ),
        AnnotationOperation::Remove { index } => (
            crate::package::annotation::remove(
                package,
                content,
                AnnotationHost::Text,
                *index,
                &xml_limits,
            )?,
            OperationResult::Unit,
        ),
        AnnotationOperation::Reorder { from, to } => (
            crate::package::annotation::reorder(
                package,
                content,
                AnnotationHost::Text,
                *from,
                *to,
                &xml_limits,
            )?,
            OperationResult::Unit,
        ),
    };
    document.replace_transaction_bytes(bytes)?;
    Ok(result)
}

fn snapshot_from_final_document(source: &Package, document: &Document) -> CoreResult<Package> {
    if document.original_bytes() == source.as_bytes() {
        Ok(source.clone())
    } else {
        Package::from_document(document)
    }
}

fn check_input_bytes(
    length: usize,
    limits: litchi_odf_common::SourceLimits,
) -> Result<(), PackageError> {
    let observed = u64::try_from(length).unwrap_or(u64::MAX);
    if observed > limits.max_input_bytes() {
        return Err(PackageError::Limit {
            kind: LimitKind::Source(litchi_odf_common::SourceLimitKind::InputBytes),
            observed,
            maximum: limits.max_input_bytes(),
        });
    }
    Ok(())
}

fn copy_input(source: &[u8]) -> CoreResult<Vec<u8>> {
    let mut bytes = Vec::new();
    bytes
        .try_reserve_exact(source.len())
        .map_err(|allocation_error| CoreError::Allocation {
            resource: "ODT package bytes",
            source: allocation_error,
        })?;
    bytes.extend_from_slice(source);
    Ok(bytes)
}

/// Security envelope classification relevant to package mutation.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum EnvelopeKind {
    /// Credential-free package with no document or macro signature part.
    Plain,
    /// Package containing a document or macro signature part.
    Signed,
    /// Package manifest containing at least one encrypted entry.
    Encrypted,
}

/// Selector used by packaged-document edit operations.
#[derive(Clone, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum ParagraphSelector {
    /// A checked zero-based paragraph position in semantic document order.
    Position(Position),
    /// The zero-based paragraph position in semantic document order.
    ///
    /// Prefer [`ParagraphSelector::position`] for new code.
    Index(usize),
    /// The unique paragraph whose extracted semantic text equals this value.
    ExactText(String),
}

impl ParagraphSelector {
    /// Select a paragraph by a checked semantic document position.
    #[must_use]
    pub const fn position(position: Position) -> Self {
        Self::Position(position)
    }

    /// Select a paragraph by semantic document order.
    #[must_use]
    pub const fn at(index: usize) -> Self {
        Self::Index(index)
    }

    /// Select the one paragraph matching `text` exactly.
    #[must_use]
    pub fn exact_text(text: impl Into<String>) -> Self {
        Self::ExactText(text.into())
    }
}

/// Detached, lossless packaged-ODT edit.
pub struct Edit {
    source: Package,
    operations: Vec<Operation>,
    /// Structural body edits against the source's [`crate::body::Tree`].
    body: Option<Box<crate::body::BodyEdits>>,
}

impl Edit {
    /// Stages insertion of one plain paragraph at a semantic position.
    ///
    /// Refused when the document has footnotes or endnotes, which the
    /// paragraph model this edit rebuilds the body from does not carry.
    pub fn insert_paragraph(
        &mut self,
        position: Position,
        text: impl Into<String>,
    ) -> FamilyResult<&mut Self> {
        let text = bounded_semantic_text(text.into(), "paragraph text")?;
        self.push(Operation::InsertParagraph {
            index: position.get(),
            text,
        })
    }

    /// Stages replacement of one paragraph's content with plain text.
    ///
    /// Refused when the document has footnotes or endnotes, which the
    /// paragraph model this edit rebuilds the body from does not carry.
    pub fn replace_paragraph(
        &mut self,
        position: Position,
        text: impl Into<String>,
    ) -> FamilyResult<&mut Self> {
        let text = bounded_semantic_text(text.into(), "paragraph text")?;
        self.push(Operation::ReplaceParagraph {
            index: position.get(),
            text,
        })
    }

    /// Stages removal of one paragraph selected by semantic position.
    ///
    /// Refused when the document has footnotes or endnotes, which the
    /// paragraph model this edit rebuilds the body from does not carry.
    pub fn remove_paragraph(&mut self, position: Position) -> FamilyResult<&mut Self> {
        self.push(Operation::RemoveParagraph {
            index: position.get(),
        })
    }

    /// Stages an exact-fragment move of one direct, plain `office:text` paragraph.
    ///
    /// Both positions refer to the paragraph order before the move. The
    /// selected fragment is removed and inserted at `to`; equal positions are
    /// an exact no-op. Documents with structured body children, rich paragraph
    /// markup, active content, protection, or unsafe package envelopes are
    /// refused when the transaction commits.
    pub fn move_plain_paragraph(
        &mut self,
        from: Position,
        to: Position,
    ) -> FamilyResult<&mut Self> {
        if from.get() >= MAX_PLAIN_PARAGRAPH_MOVE_POSITIONS
            || to.get() >= MAX_PLAIN_PARAGRAPH_MOVE_POSITIONS
        {
            return Err(PackageError::Limit {
                kind: LimitKind::Semantic(SemanticLimitKind::Units),
                observed: from.get().max(to.get()).saturating_add(1) as u64,
                maximum: MAX_PLAIN_PARAGRAPH_MOVE_POSITIONS as u64,
            });
        }
        if from == to {
            return Ok(self);
        }
        self.push(Operation::MovePlainParagraph {
            from: from.get(),
            to: to.get(),
        })
    }

    /// Stages one checked dependency-free direct plain paragraph transfer.
    pub fn copy_plain_paragraph_from(
        &mut self,
        donor: &Package,
        source: Position,
        target: Position,
    ) -> FamilyResult<&mut Self> {
        let plan = self
            .source
            .plan_plain_paragraph_transfer_from(donor, source, target)?;
        self.stage_plain_paragraph_transfer(&plan)
    }

    /// Alias for [`Edit::copy_plain_paragraph_from`].
    pub fn copy_plain_paragraph_transfer_from(
        &mut self,
        donor: &Package,
        source: Position,
        target: Position,
    ) -> FamilyResult<&mut Self> {
        self.copy_plain_paragraph_from(donor, source, target)
    }

    /// Stages a checked ordered batch of dependency-free direct plain
    /// paragraph transfers.
    pub fn copy_plain_paragraphs_from(
        &mut self,
        donor: &Package,
        sources: &[Position],
        target: Position,
    ) -> FamilyResult<&mut Self> {
        let plan = self
            .source
            .plan_plain_paragraphs_transfer_from(donor, sources, target)?;
        self.stage_plain_paragraph_transfer(&plan)
    }

    /// Alias for [`Edit::copy_plain_paragraphs_from`].
    pub fn copy_plain_paragraphs_transfer_from(
        &mut self,
        donor: &Package,
        sources: &[Position],
        target: Position,
    ) -> FamilyResult<&mut Self> {
        self.copy_plain_paragraphs_from(donor, sources, target)
    }

    /// Applies a previously planned transfer to this exact target edit.
    pub fn apply_plain_paragraph_transfer(
        &mut self,
        plan: &ParagraphTransferPlan,
    ) -> FamilyResult<&mut Self> {
        self.stage_plain_paragraph_transfer(plan)
    }

    pub(crate) fn stage_plain_paragraph_transfer(
        &mut self,
        plan: &ParagraphTransferPlan,
    ) -> FamilyResult<&mut Self> {
        plan.validate_integrity(&self.source)?;
        if plan.fragments.is_empty() {
            return Ok(self);
        }
        self.push(Operation::TransferPlainParagraphs(plan.operation()))
    }

    /// Stages one typed text run at the end of a paragraph.
    ///
    /// Refused when the document has footnotes or endnotes, which the
    /// paragraph model this edit rebuilds the body from does not carry.
    pub fn append_run(
        &mut self,
        paragraph: Position,
        text: impl Into<String>,
        style_name: Option<&str>,
    ) -> FamilyResult<&mut Self> {
        let text = bounded_semantic_text(text.into(), "run text")?;
        let style_name = style_name
            .map(|value| bounded_semantic_text(value.to_owned(), "run style name"))
            .transpose()?;
        self.push(Operation::AppendRun {
            paragraph: paragraph.get(),
            text,
            style_name,
        })
    }

    /// Stages one inert hyperlink at the end of a paragraph.
    pub fn append_hyperlink(
        &mut self,
        paragraph: Position,
        href: impl Into<String>,
        text: impl Into<String>,
    ) -> FamilyResult<&mut Self> {
        let href = bounded_semantic_text(href.into(), "hyperlink target")?;
        let text = bounded_semantic_text(text.into(), "hyperlink text")?;
        self.push(Operation::AppendHyperlink {
            paragraph: paragraph.get(),
            href,
            text,
        })
    }

    /// Stages a line break in the selected paragraph without rebuilding its
    /// inline markup. Scripts, forms, DDE declarations, and other active
    /// content are retained as inert package data and are never executed.
    pub fn append_line_break(&mut self, selector: ParagraphSelector) -> FamilyResult<&mut Self> {
        let index = match &selector {
            ParagraphSelector::Index(index) => *index,
            ParagraphSelector::Position(_) | ParagraphSelector::ExactText(_) => {
                resolve_paragraph(&self.source.document()?, &selector)?
            },
        };
        self.push(Operation::AppendLineBreak { index })
    }

    /// Stages a validated footnote or endnote at the end of one paragraph.
    pub fn insert_note(
        &mut self,
        paragraph: Position,
        note: &crate::note::Note,
    ) -> FamilyResult<&mut Self> {
        note.validate()?;
        self.push(Operation::InsertNote {
            paragraph: paragraph.get(),
            note: note.clone(),
            fragment: None,
        })
    }

    /// Stages replacement of one note in semantic document order.
    pub fn replace_note(
        &mut self,
        note: Position,
        replacement: &crate::note::Note,
    ) -> FamilyResult<&mut Self> {
        replacement.validate()?;
        self.push(Operation::ReplaceNote {
            index: note.get(),
            note: replacement.clone(),
            fragment: None,
        })
    }

    /// Stages removal of one note in semantic document order.
    pub fn remove_note(&mut self, note: Position) -> FamilyResult<&mut Self> {
        self.push(Operation::RemoveNote { index: note.get() })
    }

    /// Stages a validated ruby annotation at the end of one paragraph.
    pub fn insert_ruby_annotation(
        &mut self,
        paragraph: Position,
        annotation: &crate::ruby_family::Annotation,
    ) -> FamilyResult<&mut Self> {
        annotation.validate()?;
        self.push(Operation::InsertRubyAnnotation {
            paragraph: paragraph.get(),
            annotation: annotation.clone(),
        })
    }

    /// Stages replacement of one ruby annotation in document order.
    pub fn replace_ruby_annotation(
        &mut self,
        annotation: Position,
        replacement: &crate::ruby_family::Annotation,
    ) -> FamilyResult<&mut Self> {
        replacement.validate()?;
        self.push(Operation::ReplaceRubyAnnotation {
            index: annotation.get(),
            annotation: replacement.clone(),
        })
    }

    /// Stages removal of one ruby annotation in document order.
    pub fn remove_ruby_annotation(&mut self, annotation: Position) -> FamilyResult<&mut Self> {
        self.push(Operation::RemoveRubyAnnotation {
            index: annotation.get(),
        })
    }

    /// Stages a typed dynamic field at the end of one paragraph.
    pub fn insert_dynamic_text_field(
        &mut self,
        paragraph: Position,
        field: &DynamicTextField,
    ) -> FamilyResult<&mut Self> {
        field.validate()?;
        self.push(Operation::InsertDynamicTextField {
            paragraph: paragraph.get(),
            field: field.clone(),
        })
    }

    /// Stages replacement of one typed dynamic field in document order.
    pub fn replace_dynamic_text_field(
        &mut self,
        field: Position,
        replacement: &DynamicTextField,
    ) -> FamilyResult<&mut Self> {
        replacement.validate()?;
        self.push(Operation::ReplaceDynamicTextField {
            index: field.get(),
            field: replacement.clone(),
        })
    }

    /// Stages removal of one typed dynamic field in document order.
    pub fn remove_dynamic_text_field(&mut self, field: Position) -> FamilyResult<&mut Self> {
        self.push(Operation::RemoveDynamicTextField { index: field.get() })
    }

    /// Edit one paragraph or text style in the common styles collection.
    /// References use the internal name in the same ODF family.
    ///
    /// # Errors
    ///
    /// Refuses invalid properties, unresolved or cyclic parents, deletion
    /// of a referenced style, and edits combined with other body edits.
    pub fn edit_named_style(
        &mut self,
        family: &str,
        name: &str,
        change: crate::body::NamedStyleEdit<'_>,
    ) -> FamilyResult<&mut Self> {
        if !self.operations.is_empty() {
            return Err(litchi_core::Error::InvalidFormat(
                "a named style edit requires a separate transaction".into(),
            )
            .into());
        }
        self.stage_body(|edits, body| {
            edits.edit_named_style(body, family, name, change)?;
            edits.named_style = true;
            Ok(())
        })
    }

    /// Stages insertion or replacement of one named ruby style.
    pub fn set_ruby_style(&mut self, style: &crate::ruby_family::Style) -> FamilyResult<&mut Self> {
        style.validate()?;
        self.push(Operation::SetRubyStyle {
            style: style.clone(),
        })
    }

    /// Stages removal of one named ruby style.
    pub fn remove_ruby_style(&mut self, name: &str) -> FamilyResult<&mut Self> {
        let name = bounded_semantic_text(name.to_owned(), "ruby style name")?;
        self.push(Operation::RemoveRubyStyle { name })
    }

    /// Stages inert tracked-change policy metadata without accepting a credential.
    pub fn set_tracked_change_policy(
        &mut self,
        track_changes: Option<bool>,
        protection_key: Option<&str>,
        digest_algorithm: Option<&str>,
    ) -> FamilyResult<&mut Self> {
        let protection_key = protection_key
            .map(|value| bounded_semantic_text(value.to_owned(), "tracked-change protection key"))
            .transpose()?;
        let digest_algorithm = digest_algorithm
            .map(|value| bounded_semantic_text(value.to_owned(), "tracked-change digest algorithm"))
            .transpose()?;
        self.push(Operation::SetTrackedChangePolicy {
            track_changes,
            protection_key,
            digest_algorithm,
        })
    }

    /// Stages removal of one tracked-change declaration and its correlated markers.
    pub fn remove_tracked_change(&mut self, id: &str) -> FamilyResult<&mut Self> {
        let id = bounded_semantic_text(id.to_owned(), "tracked-change ID")?;
        self.push(Operation::RemoveTrackedChange { id })
    }

    /// Stages creation of one inert RDF/XML metadata graph.
    pub fn add_rdf_graph(
        &mut self,
        preferred_path: Option<&str>,
        triples: &[crate::rdf::Triple],
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::AddRdfGraph {
            preferred_path: preferred_path.map(str::to_owned),
            triples: triples.to_vec(),
        })
    }

    /// Stages replacement of one RDF graph selected by package path.
    pub fn replace_rdf_graph(
        &mut self,
        path: &str,
        triples: &[crate::rdf::Triple],
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::ReplaceRdfGraph {
            path: path.to_owned(),
            triples: triples.to_vec(),
        })
    }

    /// Stages removal of one RDF graph selected by package path.
    pub fn remove_rdf_graph(&mut self, path: &str) -> FamilyResult<&mut Self> {
        self.push(Operation::RemoveRdfGraph {
            path: path.to_owned(),
        })
    }

    /// Stages inert document-protection metadata. The policy is retained but
    /// never enforced by this library.
    pub fn set_protection(
        &mut self,
        policy: &crate::protection::Policy,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::SetProtection {
            policy: policy.clone(),
        })
    }

    /// Stages one RDF assertion in a graph selected by package path.
    pub fn add_rdf_triple(
        &mut self,
        path: &str,
        triple: &crate::rdf::Triple,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::AddRdfTriple {
            path: path.to_owned(),
            triple: triple.clone(),
        })
    }

    /// Stages replacement of one RDF assertion.
    pub fn replace_rdf_triple(
        &mut self,
        path: &str,
        index: usize,
        triple: &crate::rdf::Triple,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::ReplaceRdfTriple {
            path: path.to_owned(),
            index,
            triple: triple.clone(),
        })
    }

    /// Stages removal of one RDF assertion selected by a checked position.
    ///
    /// # Errors
    ///
    /// Returns an error if the transaction operation limit has been reached.
    pub fn remove_rdf_triple_at(
        &mut self,
        path: &str,
        position: Position,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::RemoveRdfTriple {
            path: path.to_owned(),
            index: position.get(),
        })
    }

    /// Stages an RDF assertion move between checked semantic positions.
    ///
    /// # Errors
    ///
    /// Returns an error if the transaction operation limit has been reached.
    pub fn move_rdf_triple_to(
        &mut self,
        path: &str,
        from: Position,
        to: Position,
    ) -> FamilyResult<&mut Self> {
        if from == to {
            return Ok(self);
        }
        self.push(Operation::MoveRdfTriple {
            path: path.to_owned(),
            from: from.get(),
            to: to.get(),
        })
    }

    /// Stages insertion of a top-level inert form into a form group.
    pub fn add_form(
        &mut self,
        group_index: usize,
        form: &crate::package::forms::AuthoredForm,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::AddForm {
            group_index,
            form: form.clone(),
        })
    }

    /// Stages insertion of an inert nested form.
    pub fn add_nested_form(
        &mut self,
        parent_form: usize,
        form: &crate::package::forms::AuthoredForm,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::AddNestedForm {
            parent_form,
            form: form.clone(),
        })
    }

    /// Stages insertion of an inert form control.
    pub fn add_form_control(
        &mut self,
        form_index: usize,
        control: &crate::package::forms::AuthoredFormControl,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::AddFormControl {
            form_index,
            control: control.clone(),
        })
    }

    /// Stages replacement of an inert form control.
    pub fn replace_form_control(
        &mut self,
        index: usize,
        control: &crate::package::forms::AuthoredFormControl,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::ReplaceFormControl {
            index,
            control: control.clone(),
        })
    }

    /// Stages removal of a form control selected by a checked position.
    ///
    /// # Errors
    ///
    /// Returns an error if the transaction operation limit has been reached.
    pub fn remove_form_control_at(&mut self, position: Position) -> FamilyResult<&mut Self> {
        self.push(Operation::RemoveFormControl {
            index: position.get(),
        })
    }

    /// Stages a form-control move between checked semantic positions.
    ///
    /// # Errors
    ///
    /// Returns an error if the transaction operation limit has been reached.
    pub fn move_form_control_to(
        &mut self,
        from: Position,
        to: Position,
    ) -> FamilyResult<&mut Self> {
        if from == to {
            return Ok(self);
        }
        self.push(Operation::MoveFormControl {
            from: from.get(),
            to: to.get(),
        })
    }

    /// Stages replacement of a form selected in semantic document order.
    pub fn replace_form(
        &mut self,
        index: usize,
        form: &crate::package::forms::AuthoredForm,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::ReplaceForm {
            index,
            form: form.clone(),
        })
    }

    /// Stages removal of a form selected by a checked position.
    ///
    /// # Errors
    ///
    /// Returns an error if the transaction operation limit has been reached.
    pub fn remove_form_at(&mut self, position: Position) -> FamilyResult<&mut Self> {
        self.push(Operation::RemoveForm {
            index: position.get(),
        })
    }

    /// Stages a form move between checked semantic positions.
    ///
    /// # Errors
    ///
    /// Returns an error if the transaction operation limit has been reached.
    pub fn move_form_to(&mut self, from: Position, to: Position) -> FamilyResult<&mut Self> {
        if from == to {
            return Ok(self);
        }
        self.push(Operation::MoveForm {
            from: from.get(),
            to: to.get(),
        })
    }

    /// Stages creation of a packaged or inline embedded chart. Formula and
    /// calculation metadata remains inert and is never evaluated.
    pub fn add_embedded_chart(
        &mut self,
        definition: &crate::odc::Definition,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::AddEmbeddedChart {
            definition: definition.clone(),
        })
    }

    /// Stages creation of a chart with an explicit package or inline storage form.
    pub fn add_embedded_chart_with_storage(
        &mut self,
        definition: &crate::odc::Definition,
        storage: crate::package::charts::EmbeddedChartStorage,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::AddEmbeddedChartWithStorage {
            definition: definition.clone(),
            storage,
        })
    }

    /// Stages replacement of an embedded chart selected in document order.
    pub fn replace_embedded_chart(
        &mut self,
        index: usize,
        definition: &crate::odc::Definition,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::ReplaceEmbeddedChart {
            index,
            definition: definition.clone(),
        })
    }

    /// Stages removal of an embedded chart selected by a checked position.
    ///
    /// # Errors
    ///
    /// Returns an error if the transaction operation limit has been reached.
    pub fn remove_embedded_chart_at(&mut self, position: Position) -> FamilyResult<&mut Self> {
        self.push(Operation::RemoveEmbeddedChart {
            index: position.get(),
        })
    }

    /// Stages creation of an inert embedded object or image.
    pub fn add_embedded_resource(
        &mut self,
        resource: &crate::package::embedded::EmbeddedResource,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::AddEmbeddedResource {
            resource: resource.clone(),
        })
    }

    /// Stages up to 256 base-snapshot embedded-resource changes for one
    /// preflight and one package publication.
    ///
    /// Every selector is resolved against the document snapshot at batch
    /// execution, after all previously staged operations. Selecting one owner
    /// twice, selecting an unsupported owner, or any late resource/path/reference
    /// failure refuses the entire transaction.
    /// The corresponding [`OperationResult::Indices`] contains positions for
    /// `Add` changes only, in batch order and within each resource family.
    pub fn edit_embedded_resources(
        &mut self,
        changes: &[crate::package::embedded::EmbeddedResourceChange],
    ) -> FamilyResult<&mut Self> {
        crate::package::embedded::validate_batch_limits(changes)?;
        if changes.is_empty() {
            return Ok(self);
        }
        self.push(Operation::EmbeddedResourceBatch {
            changes: changes.to_vec(),
        })
    }

    /// Stages replacement of an embedded object selected in document order.
    pub fn replace_embedded_object(
        &mut self,
        index: usize,
        resource: &crate::package::embedded::EmbeddedResource,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::ReplaceEmbeddedObject {
            index,
            resource: resource.clone(),
        })
    }

    /// Stages replacement of an embedded image selected in document order.
    pub fn replace_embedded_image(
        &mut self,
        index: usize,
        resource: &crate::package::embedded::EmbeddedResource,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::ReplaceEmbeddedImage {
            index,
            resource: resource.clone(),
        })
    }

    /// Stages removal of an embedded object selected by a checked position.
    ///
    /// # Errors
    ///
    /// Returns an error if the transaction operation limit has been reached.
    pub fn remove_embedded_object_at(&mut self, position: Position) -> FamilyResult<&mut Self> {
        self.push(Operation::RemoveEmbeddedObject {
            index: position.get(),
        })
    }

    /// Stages removal of an embedded image selected by a checked position.
    ///
    /// # Errors
    ///
    /// Returns an error if the transaction operation limit has been reached.
    pub fn remove_embedded_image_at(&mut self, position: Position) -> FamilyResult<&mut Self> {
        self.push(Operation::RemoveEmbeddedImage {
            index: position.get(),
        })
    }

    /// Stages an embedded-object move between checked semantic positions.
    ///
    /// # Errors
    ///
    /// Returns an error if the transaction operation limit has been reached.
    pub fn move_embedded_object_to(
        &mut self,
        from: Position,
        to: Position,
    ) -> FamilyResult<&mut Self> {
        if from == to {
            return Ok(self);
        }
        self.push(Operation::MoveEmbeddedObject {
            from: from.get(),
            to: to.get(),
        })
    }

    /// Stages an embedded-image move between checked semantic positions.
    ///
    /// # Errors
    ///
    /// Returns an error if the transaction operation limit has been reached.
    pub fn move_embedded_image_to(
        &mut self,
        from: Position,
        to: Position,
    ) -> FamilyResult<&mut Self> {
        if from == to {
            return Ok(self);
        }
        self.push(Operation::MoveEmbeddedImage {
            from: from.get(),
            to: to.get(),
        })
    }

    /// Stages validated opaque script bytes. They are never interpreted,
    /// linked, loaded, or executed.
    pub fn add_script_resource(
        &mut self,
        resource: &crate::ScriptResourceSpec,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::AddScriptResource {
            resource: resource.clone(),
        })
    }

    /// Stages replacement of opaque script bytes at an exact package path.
    pub fn replace_script_resource(
        &mut self,
        path: &str,
        resource: &crate::ScriptResourceSpec,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::ReplaceScriptResource {
            path: path.to_owned(),
            resource: resource.clone(),
        })
    }

    /// Stages removal of an unreferenced opaque script resource.
    pub fn remove_script_resource(&mut self, path: &str) -> FamilyResult<&mut Self> {
        self.push(Operation::RemoveScriptResource {
            path: path.to_owned(),
        })
    }

    /// Stages a point or named-range body annotation; the commit result is
    /// its allocated [`OperationResult::Index`].
    pub fn add_annotation(
        &mut self,
        anchor: &crate::AnnotationAnchor,
        annotation: &crate::Annotation,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::Annotation(AnnotationOperation::Add {
            anchor: anchor.clone(),
            annotation: annotation.clone(),
        }))
    }

    /// Stages replacement of an annotation body and metadata, retaining its
    /// anchor.
    pub fn replace_annotation(
        &mut self,
        annotation_index: Position,
        annotation: &crate::Annotation,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::Annotation(AnnotationOperation::Replace {
            index: annotation_index.get(),
            annotation: annotation.clone(),
        }))
    }

    /// Stages a partial typed annotation metadata update.
    pub fn update_annotation(
        &mut self,
        annotation_index: Position,
        update: &crate::AnnotationUpdate,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::Annotation(AnnotationOperation::Update {
            index: annotation_index.get(),
            update: update.clone(),
        }))
    }

    /// Stages removal of an annotation and its paired end marker, if any.
    pub fn remove_annotation(&mut self, annotation_index: Position) -> FamilyResult<&mut Self> {
        self.push(Operation::Annotation(AnnotationOperation::Remove {
            index: annotation_index.get(),
        }))
    }

    /// Stages a reorder of point annotations that are direct XML siblings.
    pub fn reorder_annotation(&mut self, from: Position, to: Position) -> FamilyResult<&mut Self> {
        self.push(Operation::Annotation(AnnotationOperation::Reorder {
            from: from.get(),
            to: to.get(),
        }))
    }

    /// Stage one structural body edit against the source's body index.
    fn stage_body(
        &mut self,
        stage: impl FnOnce(&mut crate::body::BodyEdits, crate::body::Body<'_>) -> CoreResult<()>,
    ) -> FamilyResult<&mut Self> {
        let staged = match self.operations.as_slice() {
            [] => 0,
            [Operation::Body { count }]
                if !self.body.as_ref().is_some_and(|edits| edits.named_style) =>
            {
                *count
            },
            _ => {
                return Err(PackageError::refused(
                    litchi_core::edit::RefusalKind::UnsupportedOperation,
                    "odt.edit.stage_body",
                    "body edits must precede other staged operations",
                ));
            },
        };
        if staged >= MAX_BODY_OPERATIONS {
            return Err(PackageError::Limit {
                kind: LimitKind::Semantic(SemanticLimitKind::Edits),
                observed: staged.saturating_add(1) as u64,
                maximum: MAX_BODY_OPERATIONS as u64,
            });
        }
        let document = self.source.document()?;
        let body = document.body()?;
        let edits = self.body.get_or_insert_with(Box::default);
        stage(edits, body)?;
        match self.operations.first_mut() {
            Some(Operation::Body { count }) => {
                *count += 1;
                Ok(self)
            },
            _ => self.push(Operation::Body { count: 1 }),
        }
    }

    /// Applies paragraph and character formatting to a cell, including a staged text replacement.
    /// Nested tables and text in notes or drawings retain their own formatting.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid properties, an invalid cell or overlapping edits.
    pub fn set_cell_text_format(
        &mut self,
        node: crate::body::NodeId,
        text: &crate::body::TextPropertyUpdate,
        paragraph: &crate::body::ParagraphPropertyUpdate,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.set_cell_text_format(body, node, text, paragraph))
    }

    /// Sets table, row or cell properties, keeping the source style shared by other nodes.
    /// Lengths and colours use OpenDocument spellings.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid property, a mismatched node or overlapping edits.
    pub fn set_table_properties(
        &mut self,
        node: crate::body::NodeId,
        properties: &[(crate::body::TableProperty, String)],
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.set_table_properties(body, node, properties))
    }

    /// Stages replacement of a body node's text (paragraph, heading, run,
    /// hyperlink, cell, list item, text box, note or annotation). Spaces,
    /// tabs and line feeds are kept as `text:s`, `text:tab` and
    /// `text:line-break`; a cell becomes a string cell.
    ///
    /// The set replaces text, not content: an element inside the node that
    /// shows no text — a frame, a note, an annotation, a bookmark, a
    /// reference, index or change mark, a soft page break — is kept, at
    /// the character offset it had in the old text (clamped to the new
    /// text's length), so setting the old text back puts it back where it was.
    ///
    /// Body edits name nodes of [`Document::body`] of this edit's source and
    /// must be staged before any other operation.
    ///
    /// # Errors
    ///
    /// Returns an error for a node without text, text XML cannot carry, or
    /// an edit overlapping another staged body edit, and
    /// [`litchi_core::Error::Unsupported`] naming the first element the set
    /// could neither keep nor replace: an element with text of its own (a
    /// text field such as `text:page-number`, `text:meta`, `text:ruby`) or,
    /// in a cell, list item, text box or note, a block other than a
    /// paragraph (a table, a nested list, a section).
    pub fn set_text(
        &mut self,
        node: crate::body::NodeId,
        text: impl Into<String>,
    ) -> FamilyResult<&mut Self> {
        let text = text.into();
        self.stage_body(|edits, body| edits.set_text(body, node, text))
    }

    /// Stages replacing the displayed text of one body text field
    /// ([`crate::body::text_fields`]), keeping its element and attributes:
    /// a field refresh.
    ///
    /// # Errors
    ///
    /// Returns an error for a field of another body, text XML cannot carry,
    /// or an edit overlapping another staged body edit.
    pub fn set_field_text(
        &mut self,
        field: &crate::body::TextField<'_>,
        text: &str,
    ) -> FamilyResult<&mut Self> {
        let range = field.range();
        self.stage_body(|edits, body| edits.set_field_text(body, range, text))
    }

    /// Update a ruby annotation in content order. Position and alignment
    /// changes derive an automatic style local to the selected annotation.
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown annotation, invalid text or style,
    /// or overlapping body edits.
    pub fn set_ruby(
        &mut self,
        index: Position,
        update: &crate::body::RubyUpdate,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.set_ruby(body, index.get(), update))
    }

    /// Stages replacing the text of one master-page header or footer region
    /// ([`crate::body::parts::Region`] of this edit's source) with one
    /// paragraph that keeps the region's first paragraph start tag; spaces,
    /// tabs and line feeds are kept as `text:s`, `text:tab` and
    /// `text:line-break`. Setting the text the region shows stages nothing.
    ///
    /// # Errors
    ///
    /// Returns [`litchi_core::Error::Unsupported`] when the region holds
    /// content a text set cannot keep (a field, a frame, a table, a
    /// bookmark), and an error for a region of another document, text XML
    /// cannot carry, or a region edited twice.
    pub fn set_region_text(
        &mut self,
        region: &crate::body::parts::Region<'_>,
        text: &str,
    ) -> FamilyResult<&mut Self> {
        let range = region.range();
        self.stage_body(|edits, body| edits.set_region_text(body, range, text))
    }

    /// Stages setting (`Some`) or removing (`None`) one typed attribute of
    /// a body node.
    ///
    /// # Errors
    ///
    /// Returns an error when the node's kind has no such attribute, the value
    /// is invalid (an unknown style, a script hyperlink, a grid attribute),
    /// or the edit overlaps another staged body edit.
    pub fn set_attribute(
        &mut self,
        node: crate::body::NodeId,
        attribute: crate::body::Attribute,
        value: Option<&str>,
    ) -> FamilyResult<&mut Self> {
        let value = value.map(str::to_owned);
        self.stage_body(|edits, body| edits.set_attribute(body, node, attribute, value))
    }

    /// Stages character formatting of a run, paragraph or heading. The
    /// commit derives one new automatic style (from the node's automatic
    /// style when it has one) and points the node at it; a run without a
    /// style of its own becomes a `text:span`.
    ///
    /// # Errors
    ///
    /// Returns an error for a node without character formatting, an invalid
    /// value, or an overlapping body edit.
    pub fn set_text_properties(
        &mut self,
        node: crate::body::NodeId,
        properties: &crate::body::TextPropertyUpdate,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.set_text_properties(body, node, properties))
    }

    /// Stages paragraph formatting of a paragraph or heading through a
    /// derived automatic paragraph style.
    ///
    /// # Errors
    ///
    /// As [`Self::set_text_properties`].
    pub fn set_paragraph_properties(
        &mut self,
        node: crate::body::NodeId,
        properties: &crate::body::ParagraphPropertyUpdate,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.set_paragraph_properties(body, node, properties))
    }

    /// Stages insertion of a new body node at `location`.
    ///
    /// # Errors
    ///
    /// Returns an error when the parent cannot hold the node, the anchor is
    /// not the parent's child, a value is invalid, or the insertion lies in
    /// a node another staged body edit replaces.
    pub fn insert(
        &mut self,
        location: crate::body::Location,
        node: &crate::body::NewNode,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.insert(body, location, node))
    }

    /// Stages removal of a body node with everything inside it. A range
    /// bookmark or a comment loses its end marker with it. Cells and rows
    /// with vertically merged cells keep the table grid and are refused.
    ///
    /// # Errors
    ///
    /// Returns an error for the body, a grid-bound node, or an overlapping
    /// body edit.
    pub fn remove(&mut self, node: crate::body::NodeId) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.remove(body, node))
    }

    /// Stages a move of a body node, keeping its exact bytes.
    ///
    /// # Errors
    ///
    /// As [`Self::remove`], and when the destination cannot hold the node.
    pub fn relocate(
        &mut self,
        node: crate::body::NodeId,
        location: crate::body::Location,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.relocate(body, node, location))
    }

    /// Stages an exchange of two body nodes, keeping both nodes' bytes.
    ///
    /// # Errors
    ///
    /// As [`Self::remove`], and when either destination cannot hold the
    /// other node or one node contains the other.
    pub fn swap(
        &mut self,
        left: crate::body::NodeId,
        right: crate::body::NodeId,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.swap(body, left, right))
    }

    /// Stages setting (`Some`) or removing (`None`) one `meta.xml`
    /// property; the public route is [`crate::metadata::Edit`].
    pub(crate) fn set_metadata(
        &mut self,
        field: crate::metadata::Field,
        value: Option<&str>,
    ) -> FamilyResult<&mut Self> {
        let value = value.map(str::to_owned);
        self.stage_body(|edits, _| edits.set_metadata(field, value))
    }

    /// Stages the `meta.xml` keyword list; the public route is
    /// [`crate::metadata::Edit::set_keywords`].
    pub(crate) fn set_metadata_keywords(&mut self, keywords: &[String]) -> FamilyResult<&mut Self> {
        let keywords = keywords.to_vec();
        self.stage_body(|edits, _| edits.set_metadata_keywords(keywords))
    }

    /// The number of staged operations, body edits included.
    #[must_use]
    pub fn len(&self) -> usize {
        self.operations.len()
    }

    /// Whether nothing is staged.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.operations.is_empty()
    }

    /// Stage one structural document verb.
    fn document_operation(
        &mut self,
        apply: impl Fn(&mut MutableDocument) -> CoreResult<OperationResult> + Send + Sync + 'static,
    ) -> FamilyResult<&mut Self> {
        self.document_operation_at("/package".to_owned(), apply)
    }

    /// Stage one structural document verb writing only `scope`, so joined
    /// and three-way merged edits of disjoint layout owners compose.
    fn document_operation_at(
        &mut self,
        scope: String,
        apply: impl Fn(&mut MutableDocument) -> CoreResult<OperationResult> + Send + Sync + 'static,
    ) -> FamilyResult<&mut Self> {
        self.push(Operation::Document {
            apply: Arc::new(apply),
            scope: Arc::from(scope),
        })
    }

    fn push(&mut self, operation: Operation) -> FamilyResult<&mut Self> {
        if self.operations.len() >= MAX_OPERATIONS {
            return Err(PackageError::Limit {
                kind: LimitKind::Semantic(SemanticLimitKind::Edits),
                observed: self.operations.len().saturating_add(1) as u64,
                maximum: MAX_OPERATIONS as u64,
            });
        }
        self.operations.try_reserve(1).map_err(|source| {
            PackageError::from(CoreError::Allocation {
                resource: "ODT transaction operations",
                source,
            })
        })?;
        self.operations.push(operation);
        Ok(self)
    }

    /// Validates every staged operation and publishes one immutable package.
    ///
    /// An edit with no staged operation commits the source package itself:
    /// `diagnostics().changed()` is false and `patch().is_noop()` holds.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Refused`] for an operation that cannot be composed,
    /// and [`Error::Core`] for invalid operations, including a changed write
    /// on a signed or encrypted source.
    pub fn commit(self) -> Result<Commit, PackageError> {
        if !transfer_operations_are_isolated(&self.operations) {
            return Err(PackageError::refused(
                litchi_core::edit::RefusalKind::UnsupportedOperation,
                "odt.edit.commit",
                "paragraph transfer cannot be composed with another staged mutation",
            ));
        }
        Ok(self.commit_core()?)
    }

    pub(crate) fn commit_core(self) -> CoreResult<Commit> {
        if !transfer_operations_are_isolated(&self.operations) {
            return Err(CoreError::InvalidFormat(
                "ODT paragraph transfer cannot be composed with another staged mutation"
                    .to_string(),
            ));
        }
        if self.operations.is_empty() {
            return Ok(Commit::new(
                self.source.clone(),
                self.source,
                Vec::new(),
                Vec::new(),
            ));
        }

        self.commit_changed()
    }

    #[inline(never)]
    fn commit_changed(mut self) -> CoreResult<Commit> {
        ensure_editable_envelope(&self.source)?;
        let mut document = self.source.document()?;
        // Structural operations can flatten a misidentified list or table
        // before a later replacement has a chance to inspect its binding.
        if self
            .operations
            .iter()
            .any(|op| matches!(op, Operation::ReplaceParagraphAt { .. }))
        {
            crate::package::paragraph_text::check_namespaces(document.transaction_content_xml())?;
        }
        if let Some(body) = self.body.take() {
            if let Some(bytes) = crate::body::apply_body_edits(&document, *body)? {
                document =
                    Document::from_bytes_with_xml_limits(bytes, document.transaction_xml_limits())?;
            }
        }
        let mut results = Vec::new();
        results
            .try_reserve_exact(self.operations.len())
            .map_err(|source| CoreError::Allocation {
                resource: "ODT transaction results",
                source,
            })?;
        let mut operation_index = 0;
        while operation_index < self.operations.len() {
            let operation = &self.operations[operation_index];
            let xml_limits = document.transaction_xml_limits();
            let before_operation = document.transaction_package().clone();
            let run_end = model_content_run_end(&self.operations, operation_index);
            if is_model_content_operation(operation) && run_end - operation_index >= 2 {
                // Keep singleton operations on the established scalar path;
                // the optimization applies only to a real contiguous run.
                // These five operations only touch the mutable document's
                // projected paragraph model. Applying them in order to one
                // candidate preserves the scalar selector state, while a
                // late error still drops the unpublished candidate. XML-only
                // edits, structural moves, and every resource/style/RDF
                // operation intentionally remain barriers below.
                let mut mutable = MutableDocument::from_document(document)?;
                while operation_index < run_end {
                    let result = apply_model_content_operation(
                        &mut mutable,
                        &self.operations[operation_index],
                    )?;
                    results.push(result);
                    operation_index += 1;
                }
                document = Document::from_bytes_with_xml_limits(
                    mutable.to_bytes_content_only()?,
                    xml_limits,
                )?;
                audit_changed_xml_is_compact(&before_operation, document.transaction_package())?;
                continue;
            }
            if is_document_operation(operation) {
                let run = &self.operations[operation_index..];
                let count = run
                    .iter()
                    .take_while(|op| is_document_operation(op))
                    .count();
                let run = &run[..count];
                if run
                    .iter()
                    .any(|op| matches!(op, Operation::ReplaceParagraphAt { .. }))
                {
                    let xml = document.transaction_content_xml();
                    if operation_index != 0 {
                        crate::package::paragraph_text::check_namespaces(xml)?;
                    }
                    crate::package::paragraph_text::check_encoding(xml)?;
                }
                if run
                    .iter()
                    .all(|op| matches!(op, Operation::ReplaceParagraphAt { .. }))
                {
                    let replacements = run.iter().map(|op| match op {
                        Operation::ReplaceParagraphAt { index, text } => (*index, text.as_str()),
                        _ => unreachable!("checked paragraph run"),
                    });
                    crate::package::paragraph_text::replace(&mut document, replacements)?;
                    results.extend((0..count).map(|_| OperationResult::Unit));
                } else {
                    // Keep authored runs and hyperlinks in the same model until
                    // the last structural verb. Reopening would flatten them.
                    let mut mutable = MutableDocument::from_document(document)?;
                    for step in run {
                        results.push(match step {
                            Operation::Document { apply, .. } => apply(&mut mutable)?,
                            Operation::ReplaceParagraphAt { index, text } => {
                                mutable.replace_semantic_paragraph(*index, text)?;
                                OperationResult::Unit
                            },
                            _ => unreachable!("checked document run"),
                        });
                    }
                    document =
                        Document::from_bytes_with_xml_limits(mutable.to_bytes()?, xml_limits)?;
                    audit_changed_xml_is_compact(
                        &before_operation,
                        document.transaction_package(),
                    )?;
                }
                operation_index += count;
                continue;
            }
            let result = match operation {
                Operation::Noop => OperationResult::Unit,
                Operation::Document { .. } | Operation::ReplaceParagraphAt { .. } => {
                    unreachable!("document operations run above")
                },
                Operation::Body { count } => {
                    // One result per staged body edit; the edits were applied
                    // together before this loop.
                    results
                        .try_reserve(*count)
                        .map_err(|source| CoreError::Allocation {
                            resource: "ODT transaction results",
                            source,
                        })?;
                    results.extend((1..*count).map(|_| OperationResult::Unit));
                    OperationResult::Unit
                },
                Operation::RestoreSnapshot => {
                    return Err(CoreError::Refused(litchi_core::edit::Refusal::new(
                        litchi_core::edit::RefusalKind::UnsupportedOperation,
                        "odt.transaction",
                        "snapshot restoration is available only through patch application",
                    )));
                },
                Operation::InsertParagraph { index, text } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.insert_semantic_paragraph(*index, text)?;
                    document = Document::from_bytes_with_xml_limits(
                        mutable.to_bytes_content_only()?,
                        xml_limits,
                    )?;
                    OperationResult::Index(*index)
                },
                Operation::ReplaceParagraph { index, text } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.replace_semantic_paragraph(*index, text)?;
                    document = Document::from_bytes_with_xml_limits(
                        mutable.to_bytes_content_only()?,
                        xml_limits,
                    )?;
                    OperationResult::Unit
                },
                Operation::RemoveParagraph { index } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.remove_semantic_paragraph(*index)?;
                    document = Document::from_bytes_with_xml_limits(
                        mutable.to_bytes_content_only()?,
                        xml_limits,
                    )?;
                    OperationResult::Unit
                },
                Operation::MovePlainParagraph { from, to } => {
                    let snapshot = Package::from_document(&document)?;
                    let moved = crate::package::paragraph_move::move_plain_paragraph(
                        &snapshot, *from, *to,
                    )?;
                    document = moved.document()?;
                    OperationResult::Unit
                },
                Operation::TransferPlainParagraphs(transfer) => {
                    let snapshot = Package::from_document(&document)?;
                    let transferred =
                        crate::package::paragraph_transfer::apply_operation(&snapshot, transfer)?;
                    document = transferred.document()?;
                    let mut indexes = Vec::new();
                    indexes
                        .try_reserve_exact(transfer.fragments.len())
                        .map_err(|source| CoreError::Allocation {
                            resource: "ODT paragraph transfer result indexes",
                            source,
                        })?;
                    indexes.extend(
                        transfer.target_position
                            ..transfer
                                .target_position
                                .saturating_add(transfer.fragments.len()),
                    );
                    if indexes.len() == 1 {
                        OperationResult::Index(indexes[0])
                    } else {
                        OperationResult::Indices(indexes)
                    }
                },
                Operation::AppendRun {
                    paragraph,
                    text,
                    style_name,
                } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.append_semantic_run(*paragraph, text, style_name.as_deref())?;
                    document = Document::from_bytes_with_xml_limits(
                        mutable.to_bytes_content_only()?,
                        xml_limits,
                    )?;
                    OperationResult::Unit
                },
                Operation::AppendHyperlink {
                    paragraph,
                    href,
                    text,
                } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.append_semantic_hyperlink(*paragraph, href, text)?;
                    document = Document::from_bytes_with_xml_limits(
                        mutable.to_bytes_content_only()?,
                        xml_limits,
                    )?;
                    OperationResult::Unit
                },
                Operation::AppendLineBreak { index } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.append_line_break_at(Position::new(*index))?;
                    document = Document::from_bytes_with_xml_limits(
                        mutable.to_bytes_content_only()?,
                        xml_limits,
                    )?;
                    OperationResult::Unit
                },
                Operation::InsertNote {
                    paragraph,
                    note,
                    fragment,
                } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    if let Some(fragment) = fragment {
                        mutable.insert_note_fragment(*paragraph, fragment)?;
                    } else {
                        mutable.insert_note(*paragraph, note)?;
                    }
                    document =
                        Document::from_bytes_with_xml_limits(mutable.to_bytes()?, xml_limits)?;
                    OperationResult::Unit
                },
                Operation::ReplaceNote {
                    index,
                    note,
                    fragment,
                } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    if let Some(fragment) = fragment {
                        mutable.replace_note_fragment(*index, fragment)?;
                    } else {
                        mutable.replace_note(*index, note)?;
                    }
                    document =
                        Document::from_bytes_with_xml_limits(mutable.to_bytes()?, xml_limits)?;
                    OperationResult::Unit
                },
                Operation::RemoveNote { index } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.remove_note(*index)?;
                    document =
                        Document::from_bytes_with_xml_limits(mutable.to_bytes()?, xml_limits)?;
                    OperationResult::Unit
                },
                Operation::InsertRubyAnnotation {
                    paragraph,
                    annotation,
                } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.insert_ruby_annotation(*paragraph, annotation)?;
                    document =
                        Document::from_bytes_with_xml_limits(mutable.to_bytes()?, xml_limits)?;
                    OperationResult::Unit
                },
                Operation::ReplaceRubyAnnotation { index, annotation } => {
                    if document.ruby_annotations()?.annotations.get(*index) != Some(annotation) {
                        let mut mutable = MutableDocument::from_document(document)?;
                        mutable.replace_ruby_annotation(*index, annotation)?;
                        document =
                            Document::from_bytes_with_xml_limits(mutable.to_bytes()?, xml_limits)?;
                    }
                    OperationResult::Unit
                },
                Operation::RemoveRubyAnnotation { index } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.remove_ruby_annotation(*index)?;
                    document =
                        Document::from_bytes_with_xml_limits(mutable.to_bytes()?, xml_limits)?;
                    OperationResult::Unit
                },
                Operation::InsertDynamicTextField { paragraph, field } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.insert_dynamic_text_field(*paragraph, field)?;
                    document =
                        Document::from_bytes_with_xml_limits(mutable.to_bytes()?, xml_limits)?;
                    OperationResult::Unit
                },
                Operation::ReplaceDynamicTextField { index, field } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.replace_dynamic_text_field(*index, field)?;
                    document =
                        Document::from_bytes_with_xml_limits(mutable.to_bytes()?, xml_limits)?;
                    OperationResult::Unit
                },
                Operation::RemoveDynamicTextField { index } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.remove_dynamic_text_field(*index)?;
                    document =
                        Document::from_bytes_with_xml_limits(mutable.to_bytes()?, xml_limits)?;
                    OperationResult::Unit
                },
                Operation::SetRubyStyle { style } => {
                    if document.ruby_styles()?.get(&style.name) != Some(style) {
                        let mut mutable = MutableDocument::from_document(document)?;
                        mutable.set_ruby_style(style)?;
                        document =
                            Document::from_bytes_with_xml_limits(mutable.to_bytes()?, xml_limits)?;
                    }
                    OperationResult::Unit
                },
                Operation::RemoveRubyStyle { name } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.remove_ruby_style(name)?;
                    document =
                        Document::from_bytes_with_xml_limits(mutable.to_bytes()?, xml_limits)?;
                    OperationResult::Unit
                },
                Operation::SetTrackedChangePolicy {
                    track_changes,
                    protection_key,
                    digest_algorithm,
                } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.set_tracked_change_policy(
                        *track_changes,
                        protection_key.clone(),
                        digest_algorithm.clone(),
                    )?;
                    document =
                        Document::from_bytes_with_xml_limits(mutable.to_bytes()?, xml_limits)?;
                    OperationResult::Unit
                },
                Operation::RemoveTrackedChange { id } => {
                    let mut mutable = MutableDocument::from_document(document)?;
                    mutable.remove_tracked_change(id)?;
                    document =
                        Document::from_bytes_with_xml_limits(mutable.to_bytes()?, xml_limits)?;
                    OperationResult::Unit
                },
                Operation::AddRdfGraph {
                    preferred_path,
                    triples,
                } => {
                    let (bytes, path) = crate::rdf::add_graph(
                        document.transaction_package(),
                        preferred_path.as_deref(),
                        triples,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Path(path)
                },
                Operation::ReplaceRdfGraph { path, triples } => {
                    let bytes =
                        crate::rdf::replace_graph(document.transaction_package(), path, triples)?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::RemoveRdfGraph { path } => {
                    let bytes = crate::rdf::remove_graph(document.transaction_package(), path)?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::SetProtection { policy } => {
                    let before = document.protection()?;
                    if &before != policy {
                        let mimetype = document.transaction_package().mimetype()?;
                        let bytes = crate::protection::rewrite_owned_package(
                            document.transaction_package(),
                            &mimetype,
                            policy,
                        )?;
                        document.replace_transaction_bytes(bytes)?;
                    }
                    OperationResult::Unit
                },
                Operation::AddRdfTriple { path, triple } => {
                    let index = document
                        .rdf_graphs()?
                        .into_iter()
                        .find(|graph| graph.path == *path)
                        .ok_or_else(|| {
                            CoreError::InvalidFormat(format!("RDF graph '{path}' was not found"))
                        })?
                        .triples
                        .len();
                    let (bytes, _) =
                        crate::rdf::add_triple(document.transaction_package(), path, triple)?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Index(index)
                },
                Operation::ReplaceRdfTriple {
                    path,
                    index,
                    triple,
                } => {
                    let bytes = crate::rdf::replace_triple(
                        document.transaction_package(),
                        path,
                        *index,
                        triple,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::RemoveRdfTriple { path, index } => {
                    let bytes =
                        crate::rdf::remove_triple(document.transaction_package(), path, *index)?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::MoveRdfTriple { path, from, to } => {
                    let bytes =
                        crate::rdf::move_triple(document.transaction_package(), path, *from, *to)?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::AddForm { group_index, form } => {
                    let (bytes, index) = crate::package::forms::add_form(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        crate::package::forms::FormHost::Text,
                        *group_index,
                        None,
                        form,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Index(index)
                },
                Operation::AddFormFragment {
                    group_index,
                    parent_form,
                    fragment,
                } => {
                    let (bytes, index) = crate::package::forms::add_form_fragment(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        crate::package::forms::FormHost::Text,
                        *group_index,
                        *parent_form,
                        fragment,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Index(index)
                },
                Operation::AddNestedForm { parent_form, form } => {
                    let (bytes, index) = crate::package::forms::add_form(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        crate::package::forms::FormHost::Text,
                        0,
                        Some(*parent_form),
                        form,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Index(index)
                },
                Operation::AddFormControl {
                    form_index,
                    control,
                } => {
                    let (bytes, index) = crate::package::forms::add_control(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *form_index,
                        control,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Index(index)
                },
                Operation::AddFormControlFragment {
                    form_index,
                    fragment,
                } => {
                    let (bytes, index) = crate::package::forms::add_control_fragment(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *form_index,
                        fragment,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Index(index)
                },
                Operation::ReplaceFormControl { index, control } => {
                    let bytes = crate::package::forms::replace_control(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *index,
                        control,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::ReplaceFormControlFragment { index, fragment } => {
                    let bytes = crate::package::forms::replace_control_fragment(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *index,
                        fragment,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::RemoveFormControl { index } => {
                    let bytes = crate::package::forms::remove_control(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *index,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::MoveFormControl { from, to } => {
                    let bytes = crate::package::forms::move_control(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *from,
                        *to,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::ReplaceForm { index, form } => {
                    let bytes = crate::package::forms::replace_form(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *index,
                        form,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::ReplaceFormFragment { index, fragment } => {
                    let bytes = crate::package::forms::replace_form_fragment(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *index,
                        fragment,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::RemoveForm { index } => {
                    let bytes = crate::package::forms::remove_form(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *index,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::MoveForm { from, to } => {
                    let bytes = crate::package::forms::move_form(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *from,
                        *to,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::AddEmbeddedChart { definition } => {
                    let (bytes, index) = crate::package::charts::add_embedded_chart(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        crate::package::charts::EmbeddedChartHost::Text,
                        crate::package::charts::EmbeddedChartStorage::PackageSubdocument,
                        definition,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Index(index)
                },
                Operation::AddEmbeddedChartWithStorage {
                    definition,
                    storage,
                } => {
                    let (bytes, index) = crate::package::charts::add_embedded_chart(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        crate::package::charts::EmbeddedChartHost::Text,
                        *storage,
                        definition,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Index(index)
                },
                Operation::AddEmbeddedChartContent { content, storage } => {
                    let (bytes, index) = crate::package::charts::add_embedded_chart_content(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        crate::package::charts::EmbeddedChartHost::Text,
                        *storage,
                        content,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Index(index)
                },
                Operation::ReplaceEmbeddedChart { index, definition } => {
                    let bytes = crate::package::charts::replace_embedded_chart(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *index,
                        definition,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::ReplaceEmbeddedChartContent { index, content } => {
                    let bytes = crate::package::charts::replace_embedded_chart_content(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *index,
                        content,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::RemoveEmbeddedChart { index } => {
                    let bytes = crate::package::charts::remove_embedded_chart(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *index,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::AddEmbeddedResource { resource } => {
                    let (bytes, index) = crate::package::embedded::add(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        crate::package::charts::EmbeddedChartHost::Text,
                        resource,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Index(index)
                },
                Operation::EmbeddedResourceBatch { changes } => {
                    let (bytes, indices) = crate::package::embedded::apply_batch(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        changes,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Indices(indices)
                },
                Operation::GarbageCollectEmbeddedResources { candidates } => {
                    let current = Package::from_document(&document)?;
                    let plan = crate::package::resource_gc::plan(current, candidates)?;
                    if !plan.is_applicable() {
                        return Err(CoreError::Refused(litchi_core::edit::Refusal::new(
                            litchi_core::edit::RefusalKind::UnsupportedOperation,
                            "odt.transaction",
                            "ODT embedded-resource GC replay contains a typed refusal",
                        )));
                    }
                    let bytes = plan.apply_to_package(document.transaction_package())?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::ReplaceEmbeddedObject { index, resource } => {
                    let bytes = crate::package::embedded::replace(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *index,
                        crate::package::embedded::ResourceTarget::Object,
                        resource,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::ReplaceEmbeddedImage { index, resource } => {
                    let bytes = crate::package::embedded::replace(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *index,
                        crate::package::embedded::ResourceTarget::Image,
                        resource,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::RemoveEmbeddedObject { index } => {
                    let bytes = crate::package::embedded::remove(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *index,
                        crate::package::embedded::ResourceTarget::Object,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::RemoveEmbeddedImage { index } => {
                    let bytes = crate::package::embedded::remove(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *index,
                        crate::package::embedded::ResourceTarget::Image,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::MoveEmbeddedObject { from, to } => {
                    let bytes = crate::package::embedded::reorder(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *from,
                        *to,
                        crate::package::embedded::ResourceTarget::Object,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::MoveEmbeddedImage { from, to } => {
                    let bytes = crate::package::embedded::reorder(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        document.transaction_styles_xml(),
                        *from,
                        *to,
                        crate::package::embedded::ResourceTarget::Image,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::AddScriptResource { resource } => {
                    let (bytes, path) = crate::package::scripts::add_resource(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        resource,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Path(path)
                },
                Operation::ReplaceScriptResource { path, resource } => {
                    let bytes = crate::package::scripts::replace_resource(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        path,
                        resource,
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::RemoveScriptResource { path } => {
                    let bytes = crate::package::scripts::remove_resource(
                        document.transaction_package(),
                        document.transaction_content_xml(),
                        path,
                        &document.transaction_xml_limits(),
                    )?;
                    document.replace_transaction_bytes(bytes)?;
                    OperationResult::Unit
                },
                Operation::Annotation(operation) => {
                    apply_annotation_operation(&mut document, operation)?
                },
            };
            // These verbs already publish checked XML splices. Producer
            // whitespace and partial tags in a maximal byte diff need not
            // pass a second compactness check on the entire source part.
            if !matches!(
                operation,
                Operation::MovePlainParagraph { .. } | Operation::TransferPlainParagraphs(_)
            ) {
                audit_changed_xml_is_compact(&before_operation, document.transaction_package())?;
            }
            results.push(result);
            operation_index += 1;
        }
        let after = snapshot_from_final_document(&self.source, &document)?;
        // `document` is the parse of the final candidate bytes and is retained
        // by `after`, so the commit never returns an unparsed candidate.
        Ok(Commit::new(self.source, after, results, self.operations))
    }
}

fn is_document_operation(operation: &Operation) -> bool {
    matches!(
        operation,
        Operation::Document { .. } | Operation::ReplaceParagraphAt { .. }
    )
}

fn is_model_content_operation(operation: &Operation) -> bool {
    matches!(
        operation,
        Operation::InsertParagraph { .. }
            | Operation::ReplaceParagraph { .. }
            | Operation::RemoveParagraph { .. }
            | Operation::AppendRun { .. }
            | Operation::AppendHyperlink { .. }
    )
}

fn is_inline_append_operation(operation: &Operation) -> bool {
    matches!(
        operation,
        Operation::AppendRun { .. } | Operation::AppendHyperlink { .. }
    )
}

fn model_content_run_end(operations: &[Operation], start: usize) -> usize {
    let Some(operation) = operations.get(start) else {
        return start;
    };
    if !is_model_content_operation(operation) {
        return start + 1;
    }

    let mut end = start;
    let mut saw_inline_append = false;
    while let Some(operation) = operations.get(end) {
        if !is_model_content_operation(operation) {
            break;
        }
        // Reopening after an inline append is an established semantic
        // boundary: a later plain/topology operation must not retain stale
        // inline children in the mutable projection. Consecutive inline
        // appends remain coalescable and preserve their ordered children.
        if saw_inline_append && !is_inline_append_operation(operation) {
            break;
        }
        saw_inline_append |= is_inline_append_operation(operation);
        end += 1;
    }
    end
}

fn apply_model_content_operation(
    mutable: &mut MutableDocument,
    operation: &Operation,
) -> CoreResult<OperationResult> {
    match operation {
        Operation::InsertParagraph { index, text } => {
            mutable.insert_semantic_paragraph(*index, text)?;
            Ok(OperationResult::Index(*index))
        },
        Operation::ReplaceParagraph { index, text } => {
            mutable.replace_semantic_paragraph(*index, text)?;
            Ok(OperationResult::Unit)
        },
        Operation::RemoveParagraph { index } => {
            mutable.remove_semantic_paragraph(*index)?;
            Ok(OperationResult::Unit)
        },
        Operation::AppendRun {
            paragraph,
            text,
            style_name,
        } => {
            mutable.append_semantic_run(*paragraph, text, style_name.as_deref())?;
            Ok(OperationResult::Unit)
        },
        Operation::AppendHyperlink {
            paragraph,
            href,
            text,
        } => {
            mutable.append_semantic_hyperlink(*paragraph, href, text)?;
            Ok(OperationResult::Unit)
        },
        _ => Err(CoreError::InvalidFormat(
            "ODT model-content batch received a non-content operation".to_string(),
        )),
    }
}

#[derive(Clone, PartialEq, Eq)]
struct Lineage(Arc<Vec<u8>>);

/// Deterministic refusal produced when independently prepared edits overlap.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct JoinConflict {
    failure: SubEditJoinFailure,
}

impl JoinConflict {
    /// Structured lineage, identifier, effect, or finite-bound refusal.
    #[must_use]
    pub const fn failure(&self) -> &SubEditJoinFailure {
        &self.failure
    }

    /// Deterministically ordered exact-effect conflicts, when overlap caused the refusal.
    #[must_use]
    pub fn conflicts(&self) -> Option<&ConflictSet<SubEditConflict>> {
        match &self.failure {
            SubEditJoinFailure::Overlap(conflicts) => Some(conflicts),
            _ => None,
        }
    }
}

/// Bounded collection of disjoint edits against one exact immutable snapshot.
pub struct JoinedEdits {
    source: Package,
    limits: CompositionLimits,
    inner: JoinedSubEdits<Lineage, Vec<Operation>>,
}

impl JoinedEdits {
    /// Creates an empty composition under caller-selected finite bounds.
    #[must_use]
    pub fn new(source: Package, limits: CompositionLimits) -> Self {
        let lineage = Lineage(source.bytes.clone());
        Self {
            source,
            limits,
            inner: JoinedSubEdits::new(lineage, limits),
        }
    }

    /// Joins one independently staged edit if lineage and semantic effects are disjoint.
    pub fn join(
        &mut self,
        identifier: impl Into<String>,
        edit: Edit,
    ) -> Result<&mut Self, JoinConflict> {
        if !transfer_operations_are_isolated(&edit.operations) || edit.body.is_some() {
            // Body edits address one source tree and do not compose; the
            // core composition vocabulary has no format-specific
            // isolation variant. Report this admission refusal through its
            // invalid-effect branch rather than retaining an unsafe payload.
            return Err(JoinConflict {
                failure: SubEditJoinFailure::Limit(litchi_core::CompositionError::InvalidEffect),
            });
        }
        let (reads, writes) = operation_effects(&edit.operations);
        let sub_edit = SubEdit::new(
            Lineage(edit.source.bytes.clone()),
            self.limits,
            identifier,
            reads,
            writes,
            edit.operations,
        )
        .map_err(|failure| JoinConflict {
            failure: SubEditJoinFailure::Limit(failure),
        })?;
        self.inner.join(sub_edit).map_err(|error| JoinConflict {
            failure: error.failure().clone(),
        })?;
        Ok(self)
    }

    /// Number of accepted independently prepared edits.
    #[must_use]
    pub fn len(&self) -> usize {
        self.inner.len()
    }

    /// Whether no independently prepared edit has been accepted.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.inner.is_empty()
    }

    /// Atomically commits accepted work in stable identifier order.
    /// Transfer operations are isolated from every other mutation so their
    /// exact lexical destination authentication remains valid.
    pub fn commit(self) -> FamilyResult<Commit> {
        let mut operations = Vec::new();
        for edit in self.inner.into_sub_edits() {
            let payload = edit.into_payload();
            if !transfer_operations_are_isolated(&payload) {
                return Err(PackageError::refused(
                    litchi_core::edit::RefusalKind::UnsupportedOperation,
                    "odt.joined_edits.commit",
                    "paragraph transfer cannot be composed with another staged mutation",
                ));
            }
            operations.extend(payload);
        }
        if !transfer_operations_are_isolated(&operations) {
            return Err(PackageError::refused(
                litchi_core::edit::RefusalKind::UnsupportedOperation,
                "odt.joined_edits.commit",
                "paragraph transfer cannot be composed with another staged mutation",
            ));
        }
        Edit {
            source: self.source,
            operations,
            body: None,
        }
        .commit_core()
        .map_err(PackageError::from)
    }
}

/// Non-applying three-way plan for two branches from one exact ODT snapshot.
pub struct MergePlan {
    source: Package,
    limits: CompositionLimits,
    inner: ThreeWayMergePlan<Lineage, Vec<Operation>>,
}

impl MergePlan {
    /// Plans a merge without mutating or reopening the base snapshot.
    pub fn new(left: JoinedEdits, right: JoinedEdits) -> FamilyResult<Self> {
        if left.source.as_bytes() != right.source.as_bytes() {
            return Err(PackageError::patch_conflict(
                "odt.merge",
                "the merge branches do not share an exact base snapshot",
            ));
        }
        let source = left.source.clone();
        let limits = left.limits;
        let inner = ThreeWayMergePlan::new(left.inner, right.inner)
            .map_err(|error| merge_plan_error(error.failure()))?;
        Ok(Self {
            source,
            limits,
            inner,
        })
    }

    /// Automatically accepted disjoint edit count.
    #[must_use]
    pub fn automatic_len(&self) -> usize {
        self.inner.automatic().len()
    }

    /// Deterministically ordered unresolved conflicts.
    #[must_use]
    pub const fn conflicts(&self) -> &ConflictSet<SubEditConflict> {
        self.inner.conflicts()
    }

    /// Explicitly chooses the left, right, or neither conflicting branch.
    pub fn resolve(&mut self, choice: MergeChoice) -> &mut Self {
        self.inner.resolve(choice);
        self
    }

    /// Finishes only after every conflict has an explicit resolution.
    pub fn finish(self) -> Result<JoinedEdits, Box<Self>> {
        match self.inner.finish() {
            Ok(inner) => Ok(JoinedEdits {
                source: self.source,
                limits: self.limits,
                inner,
            }),
            Err(inner) => Err(Box::new(Self {
                source: self.source,
                limits: self.limits,
                inner: *inner,
            })),
        }
    }
}

fn merge_plan_error(failure: &litchi_core::ThreeWayMergeFailure) -> PackageError {
    match failure {
        litchi_core::ThreeWayMergeFailure::DifferentLineage => PackageError::patch_conflict(
            "odt.merge",
            "the merge branches do not share an exact base lineage",
        ),
        litchi_core::ThreeWayMergeFailure::DifferentLimits => PackageError::refused(
            litchi_core::edit::RefusalKind::UnsupportedOperation,
            "odt.merge",
            "the merge branches use different composition limits",
        ),
        litchi_core::ThreeWayMergeFailure::Limit(error) => composition_limit_error(error),
        _ => PackageError::refused(
            litchi_core::edit::RefusalKind::UnsupportedOperation,
            "odt.merge",
            "the merge plan uses an unsupported composition failure",
        ),
    }
}

fn composition_limit_error(error: &litchi_core::CompositionError) -> PackageError {
    match error {
        litchi_core::CompositionError::Limit {
            observed, limit, ..
        } => PackageError::Limit {
            kind: LimitKind::Semantic(SemanticLimitKind::Edits),
            observed: *observed as u64,
            maximum: *limit as u64,
        },
        litchi_core::CompositionError::InvalidId => PackageError::refused(
            litchi_core::edit::RefusalKind::UnsupportedOperation,
            "odt.merge",
            "the merge branch contains an invalid sub-edit identifier",
        ),
        litchi_core::CompositionError::InvalidEffect => PackageError::refused(
            litchi_core::edit::RefusalKind::UnsupportedOperation,
            "odt.merge",
            "the merge branch contains an invalid semantic effect",
        ),
        _ => PackageError::refused(
            litchi_core::edit::RefusalKind::UnsupportedOperation,
            "odt.merge",
            "the merge plan uses an unsupported composition failure",
        ),
    }
}

/// Commit-coupled bounded undo/redo over exact immutable ODT snapshots.
pub struct History {
    inner: CoreHistory<Package>,
}

impl History {
    /// Starts history at one immutable snapshot.
    #[must_use]
    pub fn new(current: Package, limits: HistoryLimits) -> Self {
        Self {
            inner: CoreHistory::new(current, limits),
        }
    }

    /// Current exact immutable snapshot.
    #[must_use]
    pub const fn current(&self) -> &Package {
        self.inner.current()
    }

    /// Fully reopens the current snapshot for semantic inspection.
    pub fn document(&self) -> FamilyResult<Document> {
        self.current().document()
    }

    /// Starts an edit against the current history head.
    #[must_use]
    pub fn edit(&self) -> Edit {
        self.current().edit()
    }

    /// Commits and records an edit only when it targets the current exact head.
    pub fn commit(&mut self, edit: Edit) -> FamilyResult<Commit> {
        if edit.source.as_bytes() != self.current().as_bytes() {
            return Err(PackageError::patch_conflict(
                "odt.history.commit",
                "the edit is not based on the current history head",
            ));
        }
        let commit = edit.commit()?;
        self.record(commit.package().clone())?;
        Ok(commit)
    }

    /// Applies and records a durable patch only at the current exact head.
    pub fn apply(&mut self, patch: &DurablePatch) -> FamilyResult<Package> {
        let snapshot = patch.apply(self.current())?;
        self.record(snapshot.clone())?;
        Ok(snapshot)
    }

    /// Moves to the exact inverse snapshot when retained.
    pub fn undo(&mut self) -> bool {
        self.inner.undo()
    }

    /// Reapplies one retained exact snapshot when available.
    pub fn redo(&mut self) -> bool {
        self.inner.redo()
    }

    /// Whether an inverse snapshot is retained.
    #[must_use]
    pub fn can_undo(&self) -> bool {
        self.inner.can_undo()
    }

    /// Whether a forward snapshot is retained.
    #[must_use]
    pub fn can_redo(&self) -> bool {
        self.inner.can_redo()
    }

    fn record(&mut self, snapshot: Package) -> CoreResult<()> {
        let weight = u64::try_from(self.current().as_bytes().len()).map_err(|_error| {
            CoreError::InvalidFormat("ODT history snapshot weight exceeds u64".to_string())
        })?;
        self.inner
            .record(snapshot, weight)
            .map_err(durable_wire_error)?;
        Ok(())
    }
}

/// One staged structural document verb: the closure applies the verb to the
/// working document of the commit.
type DocumentStep = Arc<dyn Fn(&mut MutableDocument) -> CoreResult<OperationResult> + Send + Sync>;

#[derive(Clone)]
enum Operation {
    Noop,
    RestoreSnapshot,
    /// A structural document verb; consecutive document operations share one
    /// working document.
    Document {
        apply: DocumentStep,
        /// The effect path the step writes (`/package` when it may rewrite
        /// any part; one layout owner for the layout verbs).
        scope: Arc<str>,
    },
    /// `count` staged structural body edits; the edits themselves live in
    /// [`Edit::body`] and are applied together, before every other
    /// operation.
    Body {
        count: usize,
    },
    InsertParagraph {
        index: usize,
        text: String,
    },
    ReplaceParagraphAt {
        index: usize,
        text: String,
    },
    ReplaceParagraph {
        index: usize,
        text: String,
    },
    RemoveParagraph {
        index: usize,
    },
    MovePlainParagraph {
        from: usize,
        to: usize,
    },
    TransferPlainParagraphs(crate::package::paragraph_transfer::PlainParagraphTransferOperation),
    AppendRun {
        paragraph: usize,
        text: String,
        style_name: Option<String>,
    },
    AppendHyperlink {
        paragraph: usize,
        href: String,
        text: String,
    },
    AppendLineBreak {
        index: usize,
    },
    InsertNote {
        paragraph: usize,
        note: crate::note::Note,
        fragment: Option<String>,
    },
    ReplaceNote {
        index: usize,
        note: crate::note::Note,
        fragment: Option<String>,
    },
    RemoveNote {
        index: usize,
    },
    InsertRubyAnnotation {
        paragraph: usize,
        annotation: crate::ruby_family::Annotation,
    },
    ReplaceRubyAnnotation {
        index: usize,
        annotation: crate::ruby_family::Annotation,
    },
    RemoveRubyAnnotation {
        index: usize,
    },
    InsertDynamicTextField {
        paragraph: usize,
        field: DynamicTextField,
    },
    ReplaceDynamicTextField {
        index: usize,
        field: DynamicTextField,
    },
    RemoveDynamicTextField {
        index: usize,
    },
    SetRubyStyle {
        style: crate::ruby_family::Style,
    },
    RemoveRubyStyle {
        name: String,
    },
    SetTrackedChangePolicy {
        track_changes: Option<bool>,
        protection_key: Option<String>,
        digest_algorithm: Option<String>,
    },
    RemoveTrackedChange {
        id: String,
    },
    AddRdfGraph {
        preferred_path: Option<String>,
        triples: Vec<crate::rdf::Triple>,
    },
    ReplaceRdfGraph {
        path: String,
        triples: Vec<crate::rdf::Triple>,
    },
    RemoveRdfGraph {
        path: String,
    },
    SetProtection {
        policy: crate::protection::Policy,
    },
    AddRdfTriple {
        path: String,
        triple: crate::rdf::Triple,
    },
    ReplaceRdfTriple {
        path: String,
        index: usize,
        triple: crate::rdf::Triple,
    },
    RemoveRdfTriple {
        path: String,
        index: usize,
    },
    MoveRdfTriple {
        path: String,
        from: usize,
        to: usize,
    },
    AddForm {
        group_index: usize,
        form: crate::package::forms::AuthoredForm,
    },
    AddFormFragment {
        group_index: usize,
        parent_form: Option<usize>,
        fragment: String,
    },
    AddNestedForm {
        parent_form: usize,
        form: crate::package::forms::AuthoredForm,
    },
    AddFormControl {
        form_index: usize,
        control: crate::package::forms::AuthoredFormControl,
    },
    AddFormControlFragment {
        form_index: usize,
        fragment: String,
    },
    ReplaceFormControl {
        index: usize,
        control: crate::package::forms::AuthoredFormControl,
    },
    ReplaceFormControlFragment {
        index: usize,
        fragment: String,
    },
    RemoveFormControl {
        index: usize,
    },
    MoveFormControl {
        from: usize,
        to: usize,
    },
    ReplaceForm {
        index: usize,
        form: crate::package::forms::AuthoredForm,
    },
    ReplaceFormFragment {
        index: usize,
        fragment: String,
    },
    RemoveForm {
        index: usize,
    },
    MoveForm {
        from: usize,
        to: usize,
    },
    AddEmbeddedChart {
        definition: crate::odc::Definition,
    },
    AddEmbeddedChartWithStorage {
        definition: crate::odc::Definition,
        storage: crate::package::charts::EmbeddedChartStorage,
    },
    AddEmbeddedChartContent {
        content: String,
        storage: crate::package::charts::EmbeddedChartStorage,
    },
    ReplaceEmbeddedChart {
        index: usize,
        definition: crate::odc::Definition,
    },
    ReplaceEmbeddedChartContent {
        index: usize,
        content: String,
    },
    RemoveEmbeddedChart {
        index: usize,
    },
    AddEmbeddedResource {
        resource: crate::package::embedded::EmbeddedResource,
    },
    EmbeddedResourceBatch {
        changes: Vec<crate::package::embedded::EmbeddedResourceChange>,
    },
    GarbageCollectEmbeddedResources {
        candidates: Vec<crate::package::resource_gc::EmbeddedResourceGcCandidate>,
    },
    ReplaceEmbeddedObject {
        index: usize,
        resource: crate::package::embedded::EmbeddedResource,
    },
    ReplaceEmbeddedImage {
        index: usize,
        resource: crate::package::embedded::EmbeddedResource,
    },
    RemoveEmbeddedObject {
        index: usize,
    },
    RemoveEmbeddedImage {
        index: usize,
    },
    MoveEmbeddedObject {
        from: usize,
        to: usize,
    },
    MoveEmbeddedImage {
        from: usize,
        to: usize,
    },
    AddScriptResource {
        resource: crate::ScriptResourceSpec,
    },
    ReplaceScriptResource {
        path: String,
        resource: crate::ScriptResourceSpec,
    },
    RemoveScriptResource {
        path: String,
    },
    /// A body annotation edit. Annotation operations are source-local: they
    /// are not encoded into durable patches and are refused by transfers.
    Annotation(AnnotationOperation),
}

#[derive(Clone, Debug)]
enum AnnotationOperation {
    Add {
        anchor: crate::AnnotationAnchor,
        annotation: crate::Annotation,
    },
    Replace {
        index: usize,
        annotation: crate::Annotation,
    },
    Update {
        index: usize,
        update: crate::AnnotationUpdate,
    },
    Remove {
        index: usize,
    },
    Reorder {
        from: usize,
        to: usize,
    },
}

/// A validated packaged-ODT transaction result.
pub struct Commit {
    package: Package,
    patch: Patch,
    results: Vec<OperationResult>,
}

/// Content-free facts about one [`Commit`].
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Diagnostics {
    changed: bool,
    operation_count: usize,
}

impl Diagnostics {
    /// Whether the committed package differs from its source bytes.
    #[must_use]
    pub const fn changed(&self) -> bool {
        self.changed
    }

    /// The number of staged operations the commit applied.
    #[must_use]
    pub const fn operation_count(&self) -> usize {
        self.operation_count
    }
}

impl Commit {
    pub(crate) fn replayed(package: Package, patch: Patch) -> Self {
        Self {
            package,
            patch,
            results: Vec::new(),
        }
    }

    fn new(
        before: Package,
        package: Package,
        results: Vec<OperationResult>,
        operations: Vec<Operation>,
    ) -> Self {
        Self {
            patch: Patch {
                before,
                after: package.clone(),
                operations,
            },
            package,
            results,
        }
    }

    /// Returns the committed immutable package.
    #[must_use]
    pub const fn package(&self) -> &Package {
        &self.package
    }

    /// Returns the exact source-checked reversible patch.
    #[must_use]
    pub const fn patch(&self) -> &Patch {
        &self.patch
    }

    /// Returns content-free facts about this commit.
    #[must_use]
    pub fn diagnostics(&self) -> Diagnostics {
        Diagnostics {
            changed: !self.patch.is_noop(),
            operation_count: self
                .patch
                .operations
                .iter()
                .map(|operation| match operation {
                    Operation::Body { count } => *count,
                    _ => 1,
                })
                .sum(),
        }
    }

    /// Returns one deterministic result for each staged operation.
    #[must_use]
    pub fn results(&self) -> &[OperationResult] {
        &self.results
    }

    /// Consumes the commit and returns its immutable package.
    #[must_use]
    pub fn into_package(self) -> Package {
        self.package
    }

    /// Consumes the commit into its package and patch.
    #[must_use]
    pub fn into_parts(self) -> (Package, Patch) {
        (self.package, self.patch)
    }
}

pub(crate) fn embedded_resource_gc_commit(
    before: Package,
    snapshot: Package,
    candidates: Vec<crate::package::resource_gc::EmbeddedResourceGcCandidate>,
) -> Commit {
    let operations = if candidates.is_empty() {
        Vec::new()
    } else {
        vec![Operation::GarbageCollectEmbeddedResources { candidates }]
    };
    Commit::new(before, snapshot, vec![OperationResult::Unit], operations)
}

/// The typed result produced by one staged operation.
#[derive(Clone, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum OperationResult {
    /// Mutation completed without allocating an identity.
    Unit,
    /// Semantic index allocated by an insertion operation.
    Index(usize),
    /// Semantic indexes allocated by insertions in one bounded batch.
    Indices(Vec<usize>),
    /// Package path allocated by a resource insertion operation.
    Path(String),
    /// Name allocated by a document operation (a frame or drawing name).
    Name(String),
}

/// Exact-byte, source-checked package patch.
#[derive(Clone)]
pub struct Patch {
    before: Package,
    after: Package,
    operations: Vec<Operation>,
}

impl Patch {
    /// Whether applying this patch preserves the exact source bytes.
    #[must_use]
    pub fn is_noop(&self) -> bool {
        Arc::ptr_eq(&self.before.bytes, &self.after.bytes)
            || self.before.as_bytes() == self.after.as_bytes()
    }

    /// Whether this patch was made from exactly `source`'s bytes.
    #[must_use]
    pub fn is_applicable_to(&self, source: &Package) -> bool {
        Arc::ptr_eq(&self.before.bytes, &source.bytes)
            || source.as_bytes() == self.before.as_bytes()
    }

    /// Applies this patch only to the exact snapshot from which it was made.
    pub(crate) fn apply(&self, source: &Package) -> CoreResult<Package> {
        if source.as_bytes() != self.before.as_bytes() {
            return Err(CoreError::InvalidFormat(
                "ODT patch source does not match its expected snapshot".to_string(),
            ));
        }
        Ok(self.after.clone())
    }

    /// Returns the patch that restores the exact source bytes.
    #[must_use]
    pub fn inverse(&self) -> Self {
        Self {
            before: self.after.clone(),
            after: self.before.clone(),
            operations: vec![Operation::RestoreSnapshot],
        }
    }

    /// Converts this exact in-memory patch into a bounded durable patch.
    ///
    /// The durable form uses deterministic JSON and content-addressed package
    /// blobs. The complete source artifact is retained only while the patch is
    /// reversible; [`DurablePatch::seal`] permanently discards it.
    ///
    /// # Errors
    ///
    /// Returns an error if either package exceeds the durable patch bounds or
    /// the format-neutral wire envelope cannot be constructed.
    pub fn durable(&self) -> FamilyResult<DurablePatch> {
        Ok(DurablePatch::from_semantic_patch(self)?)
    }

    /// Builds a non-mutating, dependency-checked plan for replaying portable
    /// additions and policy updates onto another package snapshot.
    ///
    /// Form, chart, and embedded-resource positions are checked against the
    /// destination before their replacements, removals, or moves may commit.
    /// Other source-local selectors and snapshot restores remain refused.
    pub fn plan_transfer(&self, destination: &Package) -> FamilyResult<TransferPlan> {
        Ok(TransferPlan::new(destination.clone(), &self.operations)?)
    }
}

/// Kind of prerequisite checked by a cross-document transfer plan.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
#[non_exhaustive]
pub enum TransferDependencyKind {
    /// A paragraph must exist at the checked semantic position.
    Paragraph,
    /// A named ruby parent style must exist or be transferred in the same plan.
    RubyStyle,
    /// A named text style referenced by rich inline content.
    TextStyle,
    /// A chart-local style reference retained inside the transferred payload.
    ChartStyle,
    /// A content-addressed embedded payload travels with the operation.
    ResourcePayload,
    /// A form group must exist, except that group zero may be created on demand.
    FormGroup,
    /// A form must exist at the selected semantic position.
    Form,
    /// A form control must exist at the selected semantic position.
    FormControl,
    /// A validated embedded chart must exist at the selected position.
    EmbeddedChart,
    /// An embedded object must exist at the selected position.
    EmbeddedObject,
    /// An embedded image must exist at the selected position.
    EmbeddedImage,
}

/// One deterministic prerequisite reported by a transfer plan.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct TransferDependency {
    kind: TransferDependencyKind,
    key: String,
    satisfied: bool,
}

impl TransferDependency {
    /// Returns the prerequisite family.
    #[must_use]
    pub const fn kind(&self) -> TransferDependencyKind {
        self.kind
    }

    /// Returns its stable semantic key.
    #[must_use]
    pub fn key(&self) -> &str {
        &self.key
    }

    /// Whether the destination or this plan supplies the prerequisite.
    #[must_use]
    pub const fn is_satisfied(&self) -> bool {
        self.satisfied
    }
}

/// Non-mutating, bounded plan for dependency-aware cross-document replay.
pub struct TransferPlan {
    destination: Package,
    operations: Vec<Operation>,
    dependencies: Vec<TransferDependency>,
}

impl TransferPlan {
    fn new(destination: Package, operations: &[Operation]) -> CoreResult<Self> {
        if operations.len() > MAX_OPERATIONS {
            return Err(invalid_durable_patch());
        }
        let document = destination.document()?;
        let mut paragraph_count = document.paragraphs()?.len();
        let destination_forms = document.forms()?;
        let form_group_count = destination_forms.groups.len();
        let (mut form_count, mut form_control_count) = form_counts(&destination_forms);
        let embedded_objects = document.embedded_objects()?;
        let mut embedded_chart_positions: BTreeSet<usize> = embedded_objects
            .iter()
            .enumerate()
            .filter_map(|(index, _)| document.embedded_chart(index).is_ok().then_some(index))
            .collect();
        let mut next_embedded_object_position = embedded_objects
            .iter()
            .filter(|object| object.part == crate::Part::Content)
            .count();
        let mut embedded_object_count = embedded_objects
            .into_iter()
            .filter(|object| {
                object.part == crate::Part::Content
                    && matches!(
                        object.kind,
                        litchi_odf_common::embedded::Kind::Object
                            | litchi_odf_common::embedded::Kind::ObjectOle
                    )
            })
            .count();
        let mut embedded_image_count = document
            .images()?
            .into_iter()
            .filter(|image| image.part == crate::Part::Content)
            .count();
        let mut ruby_styles: BTreeSet<String> = document
            .ruby_styles()?
            .styles
            .into_iter()
            .map(|style| style.name)
            .collect();
        for operation in operations {
            if let Operation::SetRubyStyle { style } = operation {
                ruby_styles.insert(style.name.clone());
            }
        }

        let mut dependencies = BTreeMap::new();
        for operation in operations {
            match operation {
                Operation::Noop
                | Operation::AddRdfGraph { .. }
                | Operation::SetProtection { .. }
                | Operation::SetTrackedChangePolicy { .. }
                | Operation::AddScriptResource { .. } => {},
                Operation::AddEmbeddedResource { resource } => {
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::ResourcePayload,
                        embedded_resource_dependency_key(resource),
                        true,
                    );
                    if resource.kind == crate::package::embedded::EmbeddedResourceKind::Image {
                        embedded_image_count = embedded_image_count.saturating_add(1);
                    } else {
                        embedded_object_count = embedded_object_count.saturating_add(1);
                        next_embedded_object_position =
                            next_embedded_object_position.saturating_add(1);
                    }
                },
                Operation::AddEmbeddedChart { definition }
                | Operation::AddEmbeddedChartWithStorage { definition, .. } => {
                    for name in chart_style_names(definition) {
                        merge_transfer_dependency(
                            &mut dependencies,
                            TransferDependencyKind::ChartStyle,
                            name,
                            true,
                        );
                    }
                    embedded_chart_positions.insert(next_embedded_object_position);
                    next_embedded_object_position = next_embedded_object_position.saturating_add(1);
                    embedded_object_count = embedded_object_count.saturating_add(1);
                },
                Operation::InsertParagraph { index, .. } => {
                    let satisfied = *index <= paragraph_count;
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::Paragraph,
                        index.to_string(),
                        satisfied,
                    );
                    if satisfied {
                        paragraph_count = paragraph_count.saturating_add(1);
                    }
                },
                Operation::AppendRun {
                    paragraph,
                    style_name: None,
                    ..
                }
                | Operation::AppendHyperlink { paragraph, .. }
                | Operation::AppendLineBreak { index: paragraph }
                | Operation::InsertDynamicTextField { paragraph, .. }
                | Operation::InsertNote { paragraph, .. } => {
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::Paragraph,
                        paragraph.to_string(),
                        *paragraph < paragraph_count,
                    );
                },
                Operation::InsertRubyAnnotation {
                    paragraph,
                    annotation,
                } => {
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::Paragraph,
                        paragraph.to_string(),
                        *paragraph < paragraph_count,
                    );
                    if let Some(style_name) = &annotation.style_name {
                        merge_transfer_dependency(
                            &mut dependencies,
                            TransferDependencyKind::RubyStyle,
                            style_name.clone(),
                            ruby_styles.contains(style_name),
                        );
                    }
                    if let Some(style_name) = &annotation.text_style_name {
                        merge_transfer_dependency(
                            &mut dependencies,
                            TransferDependencyKind::TextStyle,
                            style_name.clone(),
                            false,
                        );
                    }
                },
                Operation::SetRubyStyle { style } => {
                    if let Some(parent) = &style.parent_style_name {
                        merge_transfer_dependency(
                            &mut dependencies,
                            TransferDependencyKind::RubyStyle,
                            parent.clone(),
                            ruby_styles.contains(parent),
                        );
                    }
                },
                Operation::AddForm { group_index, form } => {
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::FormGroup,
                        group_index.to_string(),
                        *group_index < form_group_count
                            || (*group_index == 0 && form_group_count == 0),
                    );
                    let (forms, controls) = authored_form_counts(form);
                    form_count = form_count.saturating_add(forms);
                    form_control_count = form_control_count.saturating_add(controls);
                },
                Operation::AddNestedForm { parent_form, form } => {
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::Form,
                        parent_form.to_string(),
                        *parent_form < form_count,
                    );
                    let (forms, controls) = authored_form_counts(form);
                    form_count = form_count.saturating_add(forms);
                    form_control_count = form_control_count.saturating_add(controls);
                },
                Operation::AddFormControl { form_index, .. } => {
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::Form,
                        form_index.to_string(),
                        *form_index < form_count,
                    );
                    form_control_count = form_control_count.saturating_add(1);
                },
                Operation::ReplaceFormControl { index, .. } => {
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::FormControl,
                        index.to_string(),
                        *index < form_control_count,
                    );
                },
                Operation::RemoveFormControl { index } => {
                    let satisfied = *index < form_control_count;
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::FormControl,
                        index.to_string(),
                        satisfied,
                    );
                    if satisfied {
                        form_control_count = form_control_count.saturating_sub(1);
                    }
                },
                Operation::MoveFormControl { from, to } => {
                    merge_position_dependencies(
                        &mut dependencies,
                        TransferDependencyKind::FormControl,
                        *from,
                        *to,
                        form_control_count,
                    );
                },
                Operation::ReplaceForm { index, .. } => {
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::Form,
                        index.to_string(),
                        *index < form_count,
                    );
                },
                Operation::RemoveForm { index } => {
                    let satisfied = *index < form_count;
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::Form,
                        index.to_string(),
                        satisfied,
                    );
                    if satisfied {
                        form_count = form_count.saturating_sub(1);
                    }
                },
                Operation::MoveForm { from, to } => {
                    merge_position_dependencies(
                        &mut dependencies,
                        TransferDependencyKind::Form,
                        *from,
                        *to,
                        form_count,
                    );
                },
                Operation::ReplaceEmbeddedChart { index, definition } => {
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::EmbeddedChart,
                        index.to_string(),
                        embedded_chart_positions.contains(index),
                    );
                    for name in chart_style_names(definition) {
                        merge_transfer_dependency(
                            &mut dependencies,
                            TransferDependencyKind::ChartStyle,
                            name,
                            true,
                        );
                    }
                },
                Operation::RemoveEmbeddedChart { index } => {
                    let satisfied = embedded_chart_positions.contains(index);
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::EmbeddedChart,
                        index.to_string(),
                        satisfied,
                    );
                    if satisfied {
                        embedded_chart_positions.remove(index);
                        embedded_chart_positions = embedded_chart_positions
                            .into_iter()
                            .map(|position| {
                                if position > *index {
                                    position - 1
                                } else {
                                    position
                                }
                            })
                            .collect();
                        next_embedded_object_position =
                            next_embedded_object_position.saturating_sub(1);
                        embedded_object_count = embedded_object_count.saturating_sub(1);
                    }
                },
                Operation::ReplaceEmbeddedObject { index, resource } => {
                    embedded_resource_transfer_dependencies(
                        &mut dependencies,
                        TransferDependencyKind::EmbeddedObject,
                        *index,
                        embedded_object_count,
                        resource,
                    );
                },
                Operation::ReplaceEmbeddedImage { index, resource } => {
                    embedded_resource_transfer_dependencies(
                        &mut dependencies,
                        TransferDependencyKind::EmbeddedImage,
                        *index,
                        embedded_image_count,
                        resource,
                    );
                },
                Operation::RemoveEmbeddedObject { index } => {
                    let satisfied = *index < embedded_object_count;
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::EmbeddedObject,
                        index.to_string(),
                        satisfied,
                    );
                    if satisfied {
                        embedded_object_count = embedded_object_count.saturating_sub(1);
                        next_embedded_object_position =
                            next_embedded_object_position.saturating_sub(1);
                        embedded_chart_positions.remove(index);
                        embedded_chart_positions = embedded_chart_positions
                            .into_iter()
                            .map(|position| {
                                if position > *index {
                                    position - 1
                                } else {
                                    position
                                }
                            })
                            .collect();
                    }
                },
                Operation::RemoveEmbeddedImage { index } => {
                    let satisfied = *index < embedded_image_count;
                    merge_transfer_dependency(
                        &mut dependencies,
                        TransferDependencyKind::EmbeddedImage,
                        index.to_string(),
                        satisfied,
                    );
                    if satisfied {
                        embedded_image_count = embedded_image_count.saturating_sub(1);
                    }
                },
                Operation::MoveEmbeddedObject { from, to } => {
                    merge_position_dependencies(
                        &mut dependencies,
                        TransferDependencyKind::EmbeddedObject,
                        *from,
                        *to,
                        embedded_object_count,
                    );
                    if *from < embedded_object_count && *to < embedded_object_count {
                        embedded_chart_positions = embedded_chart_positions
                            .into_iter()
                            .map(|position| relocate_position(position, *from, *to))
                            .collect();
                    }
                },
                Operation::MoveEmbeddedImage { from, to } => {
                    merge_position_dependencies(
                        &mut dependencies,
                        TransferDependencyKind::EmbeddedImage,
                        *from,
                        *to,
                        embedded_image_count,
                    );
                },
                _ => {
                    return Err(CoreError::Refused(litchi_core::edit::Refusal::new(
                        litchi_core::edit::RefusalKind::UnsupportedOperation,
                        "odt.transaction",
                        "ODT cross-document transfer refuses this source-local operation",
                    )));
                },
            }
        }
        let dependencies = dependencies
            .into_iter()
            .map(|((kind, key), satisfied)| TransferDependency {
                kind,
                key,
                satisfied,
            })
            .collect();
        Ok(Self {
            destination,
            operations: operations.to_vec(),
            dependencies,
        })
    }

    /// Returns prerequisites in stable kind/key order.
    #[must_use]
    pub fn dependencies(&self) -> &[TransferDependency] {
        &self.dependencies
    }

    /// Returns the number of semantic operations retained by this plan.
    #[must_use]
    pub fn operation_count(&self) -> usize {
        self.operations.len()
    }

    /// Applies the planned edit only when every dependency is satisfied.
    pub fn commit(self) -> FamilyResult<Commit> {
        if self
            .dependencies
            .iter()
            .any(|dependency| !dependency.satisfied)
        {
            return Err(PackageError::refused(
                litchi_core::edit::RefusalKind::UnsupportedOperation,
                "odt.transfer_plan.commit",
                "the transfer plan has unresolved dependencies",
            ));
        }
        Edit {
            source: self.destination,
            operations: self.operations,
            body: None,
        }
        .commit_core()
        .map_err(PackageError::from)
    }
}

fn merge_transfer_dependency(
    dependencies: &mut BTreeMap<(TransferDependencyKind, String), bool>,
    kind: TransferDependencyKind,
    key: String,
    satisfied: bool,
) {
    dependencies
        .entry((kind, key))
        .and_modify(|existing| *existing &= satisfied)
        .or_insert(satisfied);
}

fn merge_position_dependencies(
    dependencies: &mut BTreeMap<(TransferDependencyKind, String), bool>,
    kind: TransferDependencyKind,
    from: usize,
    to: usize,
    count: usize,
) {
    for position in [from, to] {
        merge_transfer_dependency(dependencies, kind, position.to_string(), position < count);
    }
}

fn relocate_position(position: usize, from: usize, to: usize) -> usize {
    if position == from {
        to
    } else if from < to && position > from && position <= to {
        position - 1
    } else if from > to && position >= to && position < from {
        position.saturating_add(1)
    } else {
        position
    }
}

fn form_counts(forms: &crate::form::Forms) -> (usize, usize) {
    forms.groups.iter().flat_map(|group| &group.forms).fold(
        (0usize, 0usize),
        |(forms, controls), form| {
            let (nested_forms, nested_controls) = parsed_form_counts(form);
            (
                forms.saturating_add(nested_forms),
                controls.saturating_add(nested_controls),
            )
        },
    )
}

fn parsed_form_counts(form: &crate::form::Form) -> (usize, usize) {
    form.children
        .iter()
        .fold((1usize, 0usize), |(forms, controls), node| match node {
            crate::form::Node::Form(form) => {
                let (nested_forms, nested_controls) = parsed_form_counts(form);
                (
                    forms.saturating_add(nested_forms),
                    controls.saturating_add(nested_controls),
                )
            },
            crate::form::Node::Control(_) => (forms, controls.saturating_add(1)),
        })
}

fn authored_form_counts(form: &crate::package::forms::AuthoredForm) -> (usize, usize) {
    form.children
        .iter()
        .fold((1usize, 0usize), |(forms, controls), node| match node {
            crate::package::forms::AuthoredFormNode::Form(form) => {
                let (nested_forms, nested_controls) = authored_form_counts(form);
                (
                    forms.saturating_add(nested_forms),
                    controls.saturating_add(nested_controls),
                )
            },
            crate::package::forms::AuthoredFormNode::Control(_) => {
                (forms, controls.saturating_add(1))
            },
        })
}

fn embedded_resource_transfer_dependencies(
    dependencies: &mut BTreeMap<(TransferDependencyKind, String), bool>,
    target_kind: TransferDependencyKind,
    index: usize,
    count: usize,
    resource: &crate::package::embedded::EmbeddedResource,
) {
    merge_transfer_dependency(dependencies, target_kind, index.to_string(), index < count);
    merge_transfer_dependency(
        dependencies,
        TransferDependencyKind::ResourcePayload,
        embedded_resource_dependency_key(resource),
        true,
    );
}

fn embedded_resource_dependency_key(
    resource: &crate::package::embedded::EmbeddedResource,
) -> String {
    use crate::package::embedded::EmbeddedResourceSource;
    let mut material = Vec::new();
    match &resource.source {
        EmbeddedResourceSource::Linked { href } => material.extend_from_slice(href.as_bytes()),
        EmbeddedResourceSource::PackageFile { bytes, .. }
        | EmbeddedResourceSource::InlineBinary { bytes, .. } => material.extend_from_slice(bytes),
        EmbeddedResourceSource::PackageSubdocument { files, .. } => {
            for file in files {
                material.extend_from_slice(file.path.as_bytes());
                material.push(0);
                material.extend_from_slice(&file.bytes);
                material.push(0xff);
            }
        },
        EmbeddedResourceSource::InlineXml { xml, .. } => material.extend_from_slice(xml.as_bytes()),
    }
    BlobId::of(&material).as_hex()
}

fn chart_style_names(definition: &crate::odc::Definition) -> BTreeSet<String> {
    let mut names = BTreeSet::new();
    let mut add = |name: &Option<String>| {
        if let Some(name) = name {
            names.insert(name.clone());
        }
    };
    add(&definition.style_name);
    for text in [&definition.title, &definition.subtitle, &definition.footer]
        .into_iter()
        .flatten()
    {
        add(&text.style_name);
    }
    if let Some(legend) = &definition.legend {
        add(&legend.style_name);
    }
    let plot = &definition.plot_area;
    add(&plot.style_name);
    for axis in &plot.axes {
        add(&axis.style_name);
        if let Some(title) = &axis.title {
            add(&title.style_name);
        }
        for grid in &axis.grids {
            add(&grid.style_name);
        }
    }
    for series in &plot.series {
        add(&series.style_name);
        if let Some(label) = &series.data_label {
            add(&label.style_name);
        }
        for point in &series.data_points {
            add(&point.style_name);
            if let Some(label) = &point.label {
                add(&label.style_name);
            }
        }
        for style in [&series.mean_value, &series.error_indicator]
            .into_iter()
            .flatten()
        {
            add(&style.style_name);
        }
        for regression in &series.regression_curves {
            add(&regression.style_name);
            if let Some(equation) = &regression.equation {
                add(&equation.style_name);
            }
        }
    }
    for style in [
        &plot.wall,
        &plot.floor,
        &plot.stock_gain_marker,
        &plot.stock_loss_marker,
        &plot.stock_range_line,
    ]
    .into_iter()
    .flatten()
    {
        add(&style.style_name);
    }
    names
}

/// Bounded deterministic-JSON patch for cross-process ODT exchange.
#[derive(Clone)]
pub struct DurablePatch {
    inner: CorePatch<Reversible>,
}

impl DurablePatch {
    fn from_semantic_patch(patch: &Patch) -> CoreResult<Self> {
        // Durable patches intentionally do not retain credentials. This
        // credential-free reopen makes the encrypted-package refusal explicit.
        Package::from_vec(copy_bytes(patch.before.as_bytes())?)?;
        Package::from_vec(copy_bytes(patch.after.as_bytes())?)?;
        let limits = durable_patch_limits();
        let blob_limits = limits.blobs();
        let mut forward_blobs = BlobBundle::new(blob_limits);
        let mut reverse_blobs = BlobBundle::new(blob_limits);
        let source_id = BlobId::of(patch.before.as_bytes());
        let target_id = BlobId::of(patch.after.as_bytes());
        let source_blob = reverse_blobs
            .insert(patch.before.as_bytes())
            .map_err(durable_wire_error)?;

        let mut operations = patch.operations.clone();
        if operations.is_empty() {
            operations.push(Operation::Noop);
        }
        // Structural document verbs have no semantic wire vocabulary; a patch
        // holding one is carried as the exact target artifact.
        let restoring = operations
            .iter()
            .all(|operation| matches!(operation, Operation::RestoreSnapshot))
            || operations.iter().any(is_document_operation);
        if restoring {
            let target_blob = forward_blobs
                .insert(patch.after.as_bytes())
                .map_err(durable_wire_error)?;
            let forward = restore_patch_operation(limits, &source_id, &target_id, &target_blob)?;
            let inverse = restore_patch_operation(limits, &target_id, &source_id, &source_blob)?;
            let inner = CorePatch::<Reversible>::new(
                limits,
                DURABLE_FORMAT,
                [ReversibleOperation::new(forward, inverse)],
                forward_blobs,
                reverse_blobs,
            )
            .map_err(durable_wire_error)?;
            return Ok(Self { inner });
        }

        let mut pairs = Vec::new();
        pairs
            .try_reserve_exact(operations.len())
            .map_err(|allocation_error| CoreError::Allocation {
                resource: "ODT durable semantic operations",
                source: allocation_error,
            })?;
        for operation in &operations {
            let forward = semantic_patch_operation(
                limits,
                &source_id,
                &target_id,
                operation,
                &mut forward_blobs,
            )?;
            let inverse = restore_patch_operation(limits, &target_id, &source_id, &source_blob)?;
            pairs.push(ReversibleOperation::new(forward, inverse));
        }
        let inner = CorePatch::<Reversible>::new(
            limits,
            DURABLE_FORMAT,
            pairs,
            forward_blobs,
            reverse_blobs,
        )
        .map_err(durable_wire_error)?;
        Ok(Self { inner })
    }

    /// Parses a canonical durable ODT patch under the crate's finite bounds.
    ///
    /// The retained inverse artifact and every semantic operation are validated
    /// before the patch is published. The target is fully reopened on apply.
    ///
    /// # Errors
    ///
    /// Returns an error for non-canonical JSON, exceeded limits, invalid blob
    /// integrity, a foreign operation vocabulary, or an invalid ODT artifact.
    pub fn from_deterministic_json(bytes: &[u8]) -> FamilyResult<Self> {
        let inner = CorePatch::<Reversible>::from_deterministic_json(bytes, durable_patch_limits())
            .map_err(durable_wire_error)?;
        validate_reversible_patch(&inner)?;
        Ok(Self { inner })
    }

    /// Serializes this patch as canonical deterministic JSON.
    ///
    /// # Errors
    ///
    /// Returns an error if the bounded JSON output cannot be produced.
    pub fn to_deterministic_json(&self) -> FamilyResult<Vec<u8>> {
        Ok(self
            .inner
            .to_deterministic_json()
            .map_err(durable_wire_error)?)
    }

    /// Applies this patch only to its exact source package bytes.
    ///
    /// # Errors
    ///
    /// Returns an error if `source` is not byte-identical to the retained
    /// source artifact or the target package no longer validates as ODT.
    pub fn apply(&self, source: &Package) -> FamilyResult<Package> {
        let inverse = self.inner.inverse();
        if let Some(expected_source) = restore_target_bytes(&inverse)?
            && source.as_bytes() != expected_source
        {
            return Err(PackageError::patch_conflict(
                "odt.durable.apply",
                "the source does not match the retained patch base",
            ));
        }
        apply_durable_patch(&self.inner, source)
    }

    /// Returns the durable patch that restores the exact source package.
    #[must_use]
    pub fn inverse(&self) -> Self {
        Self {
            inner: self.inner.inverse(),
        }
    }

    /// Permanently drops the reverse operation and source package bytes.
    #[must_use]
    pub fn seal(self) -> SealedPatch {
        SealedPatch {
            inner: self.inner.seal(),
        }
    }
}

/// Forward-only durable ODT patch with no retained inverse package.
#[derive(Clone)]
pub struct SealedPatch {
    inner: CorePatch<ForwardOnly>,
}

impl SealedPatch {
    /// Parses a canonical forward-only ODT patch under finite bounds.
    ///
    /// # Errors
    ///
    /// Returns an error for non-canonical JSON, exceeded limits, invalid blob
    /// integrity, a foreign operation vocabulary, or an invalid target ODT.
    pub fn from_deterministic_json(bytes: &[u8]) -> FamilyResult<Self> {
        let inner =
            CorePatch::<ForwardOnly>::from_deterministic_json(bytes, durable_patch_limits())
                .map_err(durable_wire_error)?;
        validate_sealed_patch(&inner)?;
        Ok(Self { inner })
    }

    /// Serializes this forward-only patch as canonical deterministic JSON.
    ///
    /// # Errors
    ///
    /// Returns an error if the bounded JSON output cannot be produced.
    pub fn to_deterministic_json(&self) -> FamilyResult<Vec<u8>> {
        Ok(self
            .inner
            .to_deterministic_json()
            .map_err(durable_wire_error)?)
    }

    /// Applies the sealed patch after checking the source SHA-256 precondition.
    ///
    /// Exact source bytes are intentionally unavailable after sealing; the
    /// cryptographic precondition is the remaining conflict authorization.
    ///
    /// # Errors
    ///
    /// Returns an error if the source digest differs or the target package no
    /// longer validates as ODT.
    pub fn apply(&self, source: &Package) -> FamilyResult<Package> {
        apply_durable_patch(&self.inner, source)
    }
}

struct DurableLineage<'a> {
    source_id: &'a str,
    target_id: &'a str,
}

fn durable_patch_limits() -> PatchLimits {
    PatchLimits::new(
        BlobLimits::new(
            MAX_OPERATIONS.saturating_add(1),
            MAX_PACKAGE_BYTES,
            MAX_WIRE_JSON_BYTES,
        ),
        MAX_WIRE_JSON_BYTES,
        MAX_OPERATIONS,
        6,
        MAX_SEMANTIC_TEXT_BYTES,
        8 * 1024 * 1024,
    )
}

fn durable_preconditions(source: &BlobId, target: &BlobId) -> BTreeMap<String, Value> {
    BTreeMap::from([
        (
            SOURCE_PRECONDITION.to_string(),
            Value::String(source.as_hex()),
        ),
        (
            TARGET_PRECONDITION.to_string(),
            Value::String(target.as_hex()),
        ),
    ])
}

fn restore_patch_operation(
    limits: PatchLimits,
    source: &BlobId,
    target: &BlobId,
    target_blob: &BlobId,
) -> CoreResult<PatchOperation> {
    PatchOperation::new(
        limits,
        RESTORE_OPERATION,
        "/",
        durable_preconditions(source, target),
        Value::String(target_blob.as_hex()),
    )
    .map_err(durable_wire_error)
}

fn semantic_patch_operation(
    limits: PatchLimits,
    source: &BlobId,
    target: &BlobId,
    operation: &Operation,
    blobs: &mut BlobBundle,
) -> CoreResult<PatchOperation> {
    let (name, path, value) = match operation {
        Operation::Noop => (NOOP_OPERATION, "/".to_string(), Value::Null),
        Operation::InsertParagraph { index, text } => (
            "paragraph.insert",
            format!("/body/paragraphs/{index}"),
            serde_json::json!({"text": text}),
        ),
        Operation::ReplaceParagraph { index, text } => (
            "paragraph.replace",
            format!("/body/paragraphs/{index}"),
            serde_json::json!({"text": text}),
        ),
        Operation::RemoveParagraph { index } => (
            "paragraph.remove",
            format!("/body/paragraphs/{index}"),
            Value::Null,
        ),
        Operation::MovePlainParagraph { from, to } => (
            "paragraph.move_plain_fragment",
            "/body/paragraphs/order".to_string(),
            serde_json::json!({"from": from, "to": to}),
        ),
        Operation::TransferPlainParagraphs(transfer) => (
            "paragraph.transfer_plain",
            format!("/body/paragraphs/{}/transfer", transfer.target_position),
            plain_paragraph_transfer_value(transfer, source, blobs)?,
        ),
        Operation::AppendRun {
            paragraph,
            text,
            style_name,
        } => (
            "run.append",
            format!("/body/paragraphs/{paragraph}/runs/-"),
            serde_json::json!({"style_name": style_name, "text": text}),
        ),
        Operation::AppendHyperlink {
            paragraph,
            href,
            text,
        } => (
            "hyperlink.append",
            format!("/body/paragraphs/{paragraph}/hyperlinks/-"),
            serde_json::json!({"href": href, "text": text}),
        ),
        Operation::AppendLineBreak { index } => (
            "run.append_line_break",
            format!("/body/paragraphs/{index}/runs/-"),
            Value::Null,
        ),
        Operation::InsertNote {
            paragraph,
            note,
            fragment,
        } => (
            "note.insert",
            format!("/body/paragraphs/{paragraph}/notes/-"),
            note_fragment_value(note, fragment.as_deref())?,
        ),
        Operation::ReplaceNote {
            index,
            note,
            fragment,
        } => (
            "note.replace",
            format!("/body/notes/{index}"),
            note_fragment_value(note, fragment.as_deref())?,
        ),
        Operation::RemoveNote { index } => {
            ("note.remove", format!("/body/notes/{index}"), Value::Null)
        },
        Operation::InsertRubyAnnotation {
            paragraph,
            annotation,
        } => (
            "ruby.annotation.insert",
            format!("/body/paragraphs/{paragraph}/ruby/-"),
            serde_json::json!({"xml": annotation.to_xml_fragment()?}),
        ),
        Operation::ReplaceRubyAnnotation { index, annotation } => (
            "ruby.annotation.replace",
            format!("/body/ruby/{index}"),
            serde_json::json!({"xml": annotation.to_xml_fragment()?}),
        ),
        Operation::RemoveRubyAnnotation { index } => (
            "ruby.annotation.remove",
            format!("/body/ruby/{index}"),
            Value::Null,
        ),
        Operation::InsertDynamicTextField { paragraph, field } => (
            "field.dynamic.insert",
            format!("/body/paragraphs/{paragraph}/fields/-"),
            serde_json::json!({"xml": field.to_xml_fragment()?}),
        ),
        Operation::ReplaceDynamicTextField { index, field } => (
            "field.dynamic.replace",
            format!("/body/fields/{index}"),
            serde_json::json!({"xml": field.to_xml_fragment()?}),
        ),
        Operation::RemoveDynamicTextField { index } => (
            "field.dynamic.remove",
            format!("/body/fields/{index}"),
            Value::Null,
        ),
        Operation::SetRubyStyle { style } => (
            "style.ruby.set",
            format!("/styles/ruby/{}", style.name),
            serde_json::json!({"xml": style.to_xml_fragment()?}),
        ),
        Operation::RemoveRubyStyle { name } => (
            "style.ruby.remove",
            format!("/styles/ruby/{name}"),
            Value::Null,
        ),
        Operation::SetTrackedChangePolicy {
            track_changes,
            protection_key,
            digest_algorithm,
        } => (
            "revision.policy.set",
            "/body/tracked-changes/policy".to_string(),
            serde_json::json!({
                "digest_algorithm": digest_algorithm,
                "protection_key": protection_key,
                "track_changes": track_changes,
            }),
        ),
        Operation::RemoveTrackedChange { id } => (
            "revision.remove",
            format!("/body/tracked-changes/{id}"),
            Value::Null,
        ),
        Operation::AddRdfGraph {
            preferred_path,
            triples,
        } => (
            "rdf.graph.add",
            "/package/rdf/-".to_string(),
            serde_json::json!({
                "preferred_path": preferred_path,
                "triples": rdf_triples_value(triples)?,
            }),
        ),
        Operation::ReplaceRdfGraph { path, triples } => (
            "rdf.graph.replace",
            format!("/package/rdf/{path}"),
            serde_json::json!({"triples": rdf_triples_value(triples)?}),
        ),
        Operation::RemoveRdfGraph { path } => (
            "rdf.graph.remove",
            format!("/package/rdf/{path}"),
            Value::Null,
        ),
        Operation::SetProtection { policy } => (
            "protection.set",
            "/package/protection".to_string(),
            protection_value(policy),
        ),
        Operation::AddRdfTriple { path, triple } => (
            "rdf.triple.add",
            format!("/package/rdf/{path}/triples/-"),
            rdf_triple_value(triple)?,
        ),
        Operation::ReplaceRdfTriple {
            path,
            index,
            triple,
        } => (
            "rdf.triple.replace",
            format!("/package/rdf/{path}/triples/{index}"),
            rdf_triple_value(triple)?,
        ),
        Operation::RemoveRdfTriple { path, index } => (
            "rdf.triple.remove",
            format!("/package/rdf/{path}/triples/{index}"),
            Value::Null,
        ),
        Operation::MoveRdfTriple { path, from, to } => (
            "rdf.triple.move",
            format!("/package/rdf/{path}/triples/{from}"),
            serde_json::json!({"to": to}),
        ),
        Operation::AddForm { group_index, form } => (
            "form.add",
            format!("/body/form-groups/{group_index}/forms/-"),
            form_fragment_value(&form.to_xml_fragment()?)?,
        ),
        Operation::AddNestedForm { parent_form, form } => (
            "form.add_nested",
            format!("/body/forms/{parent_form}/forms/-"),
            form_fragment_value(&form.to_xml_fragment()?)?,
        ),
        Operation::AddFormFragment {
            group_index,
            parent_form,
            fragment,
        } => match parent_form {
            Some(parent_form) => (
                "form.add_nested",
                format!("/body/forms/{parent_form}/forms/-"),
                form_fragment_value(fragment)?,
            ),
            None => (
                "form.add",
                format!("/body/form-groups/{group_index}/forms/-"),
                form_fragment_value(fragment)?,
            ),
        },
        Operation::AddFormControl {
            form_index,
            control,
        } => (
            "form.control.add",
            format!("/body/forms/{form_index}/controls/-"),
            form_control_fragment_value(&control.to_xml_fragment()?)?,
        ),
        Operation::AddFormControlFragment {
            form_index,
            fragment,
        } => (
            "form.control.add",
            format!("/body/forms/{form_index}/controls/-"),
            form_control_fragment_value(fragment)?,
        ),
        Operation::ReplaceFormControl { index, control } => (
            "form.control.replace",
            format!("/body/form-controls/{index}"),
            form_control_fragment_value(&control.to_xml_fragment()?)?,
        ),
        Operation::ReplaceFormControlFragment { index, fragment } => (
            "form.control.replace",
            format!("/body/form-controls/{index}"),
            form_control_fragment_value(fragment)?,
        ),
        Operation::RemoveFormControl { index } => (
            "form.control.remove",
            format!("/body/form-controls/{index}"),
            Value::Null,
        ),
        Operation::MoveFormControl { from, to } => (
            "form.control.move",
            format!("/body/form-controls/{from}"),
            serde_json::json!({"to": to}),
        ),
        Operation::ReplaceForm { index, form } => (
            "form.replace",
            format!("/body/forms/{index}"),
            form_fragment_value(&form.to_xml_fragment()?)?,
        ),
        Operation::ReplaceFormFragment { index, fragment } => (
            "form.replace",
            format!("/body/forms/{index}"),
            form_fragment_value(fragment)?,
        ),
        Operation::RemoveForm { index } => {
            ("form.remove", format!("/body/forms/{index}"), Value::Null)
        },
        Operation::MoveForm { from, to } => (
            "form.move",
            format!("/body/forms/{from}"),
            serde_json::json!({"to": to}),
        ),
        Operation::AddEmbeddedChart { definition } => (
            "chart.add",
            "/package/charts/-".to_string(),
            chart_content_value(
                &crate::odc::serialize_content(definition)?,
                crate::package::charts::EmbeddedChartStorage::PackageSubdocument,
                blobs,
            )?,
        ),
        Operation::AddEmbeddedChartWithStorage {
            definition,
            storage,
        } => (
            "chart.add",
            "/package/charts/-".to_string(),
            chart_content_value(&crate::odc::serialize_content(definition)?, *storage, blobs)?,
        ),
        Operation::AddEmbeddedChartContent { content, storage } => (
            "chart.add",
            "/package/charts/-".to_string(),
            chart_content_value(content, *storage, blobs)?,
        ),
        Operation::ReplaceEmbeddedChart { index, definition } => (
            "chart.replace",
            format!("/package/charts/{index}"),
            chart_content_value(
                &crate::odc::serialize_content(definition)?,
                crate::package::charts::EmbeddedChartStorage::PackageSubdocument,
                blobs,
            )?,
        ),
        Operation::ReplaceEmbeddedChartContent { index, content } => (
            "chart.replace",
            format!("/package/charts/{index}"),
            chart_content_value(
                content,
                crate::package::charts::EmbeddedChartStorage::PackageSubdocument,
                blobs,
            )?,
        ),
        Operation::AddEmbeddedResource { resource } => (
            "resource.embedded.add",
            "/package/embedded/-".to_string(),
            embedded_resource_value(resource, blobs)?,
        ),
        Operation::EmbeddedResourceBatch { changes } => (
            "resource.embedded.batch",
            "/package/embedded/batch".to_string(),
            embedded_resource_batch_value(changes, blobs)?,
        ),
        Operation::GarbageCollectEmbeddedResources { candidates } => (
            "resource.embedded.gc",
            "/package/embedded/gc".to_string(),
            embedded_resource_gc_value(candidates),
        ),
        Operation::ReplaceEmbeddedObject { index, resource } => (
            "resource.embedded.object.replace",
            format!("/package/embedded/objects/{index}"),
            embedded_resource_value(resource, blobs)?,
        ),
        Operation::ReplaceEmbeddedImage { index, resource } => (
            "resource.embedded.image.replace",
            format!("/package/embedded/images/{index}"),
            embedded_resource_value(resource, blobs)?,
        ),
        Operation::RemoveEmbeddedChart { index } => (
            "chart.remove",
            format!("/package/charts/{index}"),
            Value::Null,
        ),
        Operation::RemoveEmbeddedObject { index } => (
            "resource.embedded.object.remove",
            format!("/package/embedded/objects/{index}"),
            Value::Null,
        ),
        Operation::RemoveEmbeddedImage { index } => (
            "resource.embedded.image.remove",
            format!("/package/embedded/images/{index}"),
            Value::Null,
        ),
        Operation::MoveEmbeddedObject { from, to } => (
            "resource.embedded.object.move",
            format!("/package/embedded/objects/{from}"),
            serde_json::json!({"to": to}),
        ),
        Operation::MoveEmbeddedImage { from, to } => (
            "resource.embedded.image.move",
            format!("/package/embedded/images/{from}"),
            serde_json::json!({"to": to}),
        ),
        Operation::AddScriptResource { resource } => (
            "resource.script.add",
            "/package/scripts/-".to_string(),
            script_resource_value(resource, blobs)?,
        ),
        Operation::ReplaceScriptResource { path, resource } => (
            "resource.script.replace",
            format!("/package/scripts/{path}"),
            script_resource_value(resource, blobs)?,
        ),
        Operation::RemoveScriptResource { path } => (
            "resource.script.remove",
            format!("/package/scripts/{path}"),
            Value::Null,
        ),
        Operation::RestoreSnapshot
        | Operation::Annotation(_)
        | Operation::Body { .. }
        | Operation::ReplaceParagraphAt { .. }
        | Operation::Document { .. } => {
            return Err(CoreError::Refused(litchi_core::edit::Refusal::new(
                litchi_core::edit::RefusalKind::UnsupportedOperation,
                "odt.transaction",
                "this ODT operation has not migrated to the semantic durable vocabulary",
            )));
        },
    };
    PatchOperation::new(
        limits,
        name,
        path,
        durable_preconditions(source, target),
        value,
    )
    .map_err(durable_wire_error)
}

fn durable_lineage<Mode>(patch: &CorePatch<Mode>) -> CoreResult<DurableLineage<'_>> {
    if patch.format() != DURABLE_FORMAT || patch.operations().is_empty() {
        return Err(invalid_durable_patch());
    }
    let first = &patch.operations()[0];
    let source_id = first
        .preconditions
        .get(SOURCE_PRECONDITION)
        .and_then(Value::as_str)
        .ok_or_else(invalid_durable_patch)?;
    let target_id = first
        .preconditions
        .get(TARGET_PRECONDITION)
        .and_then(Value::as_str)
        .ok_or_else(invalid_durable_patch)?;
    if !is_canonical_digest(source_id) || !is_canonical_digest(target_id) {
        return Err(invalid_durable_patch());
    }
    for operation in patch.operations() {
        if operation.preconditions.len() != 2
            || operation
                .preconditions
                .get(SOURCE_PRECONDITION)
                .and_then(Value::as_str)
                != Some(source_id)
            || operation
                .preconditions
                .get(TARGET_PRECONDITION)
                .and_then(Value::as_str)
                != Some(target_id)
        {
            return Err(invalid_durable_patch());
        }
    }
    Ok(DurableLineage {
        source_id,
        target_id,
    })
}

fn validate_reversible_patch(patch: &CorePatch<Reversible>) -> CoreResult<()> {
    validate_patch_direction(patch)?;
    let forward = durable_lineage(patch)?;
    let inverse_patch = patch.inverse();
    validate_patch_direction(&inverse_patch)?;
    let reverse = durable_lineage(&inverse_patch)?;
    if forward.source_id != reverse.target_id || forward.target_id != reverse.source_id {
        return Err(invalid_durable_patch());
    }
    Ok(())
}

fn validate_sealed_patch(patch: &CorePatch<ForwardOnly>) -> CoreResult<()> {
    validate_patch_direction(patch)
}

fn validate_patch_direction<Mode>(patch: &CorePatch<Mode>) -> CoreResult<()> {
    let lineage = durable_lineage(patch)?;
    let restoring = patch
        .operations()
        .iter()
        .all(|operation| operation.op == RESTORE_OPERATION);
    if restoring {
        restore_target_bytes(patch)?.ok_or_else(invalid_durable_patch)?;
        return Ok(());
    }
    preflight_transfer_expansion(patch.operations(), patch.blobs(), lineage.source_id)?;
    let mut referenced_blobs = BTreeSet::new();
    for operation in patch.operations() {
        decode_semantic_operation(operation, patch.blobs())?;
        collect_blob_references(&operation.value, &mut referenced_blobs)?;
    }
    if referenced_blobs.len() != patch.blobs().len()
        || referenced_blobs
            .iter()
            .any(|id| blob_by_hex(patch.blobs(), id).is_none())
    {
        return Err(invalid_durable_patch());
    }
    Ok(())
}

fn preflight_transfer_expansion(
    operations: &[PatchOperation],
    blobs: &BlobBundle,
    expected_destination: &str,
) -> CoreResult<()> {
    let mut total_bytes = 0_usize;
    for operation in operations {
        if operation.op != "paragraph.transfer_plain" {
            continue;
        }
        let expected = operation
            .preconditions
            .get(SOURCE_PRECONDITION)
            .and_then(Value::as_str)
            .ok_or_else(invalid_durable_patch)?;
        if expected != expected_destination {
            return Err(invalid_durable_patch());
        }
        let value = exact_object(&operation.value, 5)?;
        let destination = object_required_string_map(value, "destination")?;
        if !is_canonical_digest(destination) || destination != expected_destination {
            return Err(invalid_durable_patch());
        }
        let target_position = parse_transfer_target(&operation.target)?;
        if target_position
            > crate::package::paragraph_transfer::MAX_PLAIN_PARAGRAPH_TRANSFER_PARAGRAPHS
        {
            return Err(invalid_durable_patch());
        }
        let encoded_target = parse_transfer_target_value(
            value
                .get("target_position")
                .ok_or_else(invalid_durable_patch)?,
        )?;
        if encoded_target != target_position {
            return Err(invalid_durable_patch());
        }
        let positions = value
            .get("source_positions")
            .and_then(Value::as_array)
            .ok_or_else(invalid_durable_patch)?;
        let fragments = value
            .get("fragments")
            .and_then(Value::as_array)
            .ok_or_else(invalid_durable_patch)?;
        if positions.len() != fragments.len()
            || positions.len()
                > crate::package::paragraph_transfer::MAX_PLAIN_PARAGRAPH_TRANSFER_PARAGRAPHS
        {
            return Err(invalid_durable_patch());
        }
        // An empty plan is represented by no transaction operation.  A
        // durable transfer carrying no fragments must therefore never be
        // admitted: otherwise its target position would bypass destination
        // paragraph-count validation in the exact no-op fast path.
        if positions.is_empty() {
            return Err(invalid_durable_patch());
        }
        for position in positions {
            let position = json_usize(Some(position))?;
            if position
                >= crate::package::paragraph_transfer::MAX_PLAIN_PARAGRAPH_TRANSFER_PARAGRAPHS
            {
                return Err(invalid_durable_patch());
            }
        }
        for fragment in fragments {
            let fragment = exact_object(fragment, 1)?;
            let digest = object_required_string_map(fragment, "blob")?;
            if !is_canonical_digest(digest) {
                return Err(invalid_durable_patch());
            }
            let bytes = blob_by_hex(blobs, digest).ok_or_else(invalid_durable_patch)?;
            if bytes.len()
                > crate::package::paragraph_transfer::MAX_PLAIN_PARAGRAPH_TRANSFER_FRAGMENT_BYTES
            {
                return Err(invalid_durable_patch());
            }
            total_bytes = total_bytes
                .checked_add(bytes.len())
                .ok_or_else(invalid_durable_patch)?;
            if total_bytes > MAX_DURABLE_TRANSFER_EXPANSION_BYTES {
                return Err(invalid_durable_patch());
            }
        }
    }
    Ok(())
}

fn collect_blob_references(value: &Value, output: &mut BTreeSet<String>) -> CoreResult<()> {
    match value {
        Value::Object(object) => {
            if let Some(blob) = object.get("blob") {
                let blob = blob.as_str().ok_or_else(invalid_durable_patch)?;
                if !is_canonical_digest(blob) {
                    return Err(invalid_durable_patch());
                }
                output.insert(blob.to_owned());
            }
            for (key, child) in object {
                if key != "blob" {
                    collect_blob_references(child, output)?;
                }
            }
        },
        Value::Array(values) => {
            for child in values {
                collect_blob_references(child, output)?;
            }
        },
        _ => {},
    }
    Ok(())
}

fn restore_target_bytes<Mode>(patch: &CorePatch<Mode>) -> CoreResult<Option<&[u8]>> {
    if !patch
        .operations()
        .iter()
        .all(|operation| operation.op == RESTORE_OPERATION)
    {
        return Ok(None);
    }
    if patch.blobs().len() != 1 {
        return Err(invalid_durable_patch());
    }
    let first_id = patch.operations()[0]
        .value
        .as_str()
        .ok_or_else(invalid_durable_patch)?;
    if patch
        .operations()
        .iter()
        .any(|operation| operation.target != "/" || operation.value.as_str() != Some(first_id))
    {
        return Err(invalid_durable_patch());
    }
    let blob_id = patch
        .blobs()
        .ids()
        .next()
        .ok_or_else(invalid_durable_patch)?;
    if blob_id.as_hex() != first_id {
        return Err(invalid_durable_patch());
    }
    let bytes = patch
        .blobs()
        .get(blob_id)
        .ok_or_else(invalid_durable_patch)?;
    let lineage = durable_lineage(patch)?;
    if BlobId::of(bytes).as_hex() != lineage.target_id {
        return Err(invalid_durable_patch());
    }
    Package::from_vec(copy_bytes(bytes)?)?;
    Ok(Some(bytes))
}

fn apply_durable_patch<Mode>(patch: &CorePatch<Mode>, source: &Package) -> FamilyResult<Package> {
    let lineage = durable_lineage(patch)?;
    if BlobId::of(source.as_bytes()).as_hex() != lineage.source_id {
        return Err(PackageError::patch_conflict(
            "odt.durable.apply",
            "the source does not match the retained patch base",
        ));
    }
    validate_patch_direction(patch)?;
    if let Some(bytes) = restore_target_bytes(patch)? {
        return Package::from_vec_with_xml_limits(copy_bytes(bytes)?, source.xml_limits_value())
            .map_err(PackageError::from);
    }
    let mut operations = Vec::new();
    operations
        .try_reserve_exact(patch.operations().len())
        .map_err(|allocation_error| CoreError::Allocation {
            resource: "ODT durable semantic replay",
            source: allocation_error,
        })?;
    for operation in patch.operations() {
        let decoded = decode_semantic_operation(operation, patch.blobs())?;
        if !matches!(decoded, Operation::Noop) {
            operations.push(decoded);
        }
    }
    let committed = Edit {
        source: source.clone(),
        operations,
        body: None,
    }
    .commit()?;
    if BlobId::of(committed.package().as_bytes()).as_hex() != lineage.target_id {
        return Err(CoreError::InvalidFormat(
            "ODT semantic patch replay produced an unexpected target".to_string(),
        )
        .into());
    }
    Ok(committed.into_package())
}

fn decode_semantic_operation(
    operation: &PatchOperation,
    blobs: &BlobBundle,
) -> CoreResult<Operation> {
    let index = |prefix: &str, suffix: &str| parse_target_index(&operation.target, prefix, suffix);
    match operation.op.as_str() {
        NOOP_OPERATION if operation.target == "/" && operation.value.is_null() => {
            Ok(Operation::Noop)
        },
        "paragraph.insert" => Ok(Operation::InsertParagraph {
            index: index("/body/paragraphs/", "")?,
            text: object_string(&operation.value, "text", 1)?,
        }),
        "paragraph.replace" => Ok(Operation::ReplaceParagraph {
            index: index("/body/paragraphs/", "")?,
            text: object_string(&operation.value, "text", 1)?,
        }),
        "paragraph.remove" if operation.value.is_null() => Ok(Operation::RemoveParagraph {
            index: index("/body/paragraphs/", "")?,
        }),
        "paragraph.move_plain_fragment" if operation.target == "/body/paragraphs/order" => {
            let value = operation
                .value
                .as_object()
                .ok_or_else(invalid_durable_patch)?;
            if value.len() != 2 {
                return Err(invalid_durable_patch());
            }
            let from = value
                .get("from")
                .and_then(Value::as_u64)
                .and_then(|value| usize::try_from(value).ok())
                .ok_or_else(invalid_durable_patch)?;
            let to = value
                .get("to")
                .and_then(Value::as_u64)
                .and_then(|value| usize::try_from(value).ok())
                .ok_or_else(invalid_durable_patch)?;
            if from == to
                || from >= MAX_PLAIN_PARAGRAPH_MOVE_POSITIONS
                || to >= MAX_PLAIN_PARAGRAPH_MOVE_POSITIONS
            {
                return Err(invalid_durable_patch());
            }
            Ok(Operation::MovePlainParagraph { from, to })
        },
        "paragraph.transfer_plain" => {
            let target_position = parse_transfer_target(&operation.target)?;
            let transfer = plain_paragraph_transfer_from_value(
                &operation.value,
                blobs,
                operation
                    .preconditions
                    .get(SOURCE_PRECONDITION)
                    .and_then(Value::as_str)
                    .ok_or_else(invalid_durable_patch)?,
            )?;
            if transfer.target_position != target_position {
                return Err(invalid_durable_patch());
            }
            Ok(Operation::TransferPlainParagraphs(transfer))
        },
        "run.append" => {
            let value = operation
                .value
                .as_object()
                .ok_or_else(invalid_durable_patch)?;
            if value.len() != 2 {
                return Err(invalid_durable_patch());
            }
            let text = value
                .get("text")
                .and_then(Value::as_str)
                .ok_or_else(invalid_durable_patch)?;
            let style_name = match value.get("style_name") {
                Some(Value::String(style)) => {
                    Some(bounded_semantic_text(style.clone(), "run style name")?)
                },
                Some(Value::Null) => None,
                _ => return Err(invalid_durable_patch()),
            };
            Ok(Operation::AppendRun {
                paragraph: index("/body/paragraphs/", "/runs/-")?,
                text: bounded_semantic_text(text.to_owned(), "run text")?,
                style_name,
            })
        },
        "hyperlink.append" => {
            let value = operation
                .value
                .as_object()
                .ok_or_else(invalid_durable_patch)?;
            if value.len() != 2 {
                return Err(invalid_durable_patch());
            }
            Ok(Operation::AppendHyperlink {
                paragraph: index("/body/paragraphs/", "/hyperlinks/-")?,
                href: object_string(&operation.value, "href", 2)?,
                text: object_string(&operation.value, "text", 2)?,
            })
        },
        "run.append_line_break" if operation.value.is_null() => Ok(Operation::AppendLineBreak {
            index: index("/body/paragraphs/", "/runs/-")?,
        }),
        "note.insert" => {
            let (note, fragment) = note_from_value(&operation.value)?;
            Ok(Operation::InsertNote {
                paragraph: index("/body/paragraphs/", "/notes/-")?,
                note,
                fragment: Some(fragment),
            })
        },
        "note.replace" => {
            let (note, fragment) = note_from_value(&operation.value)?;
            Ok(Operation::ReplaceNote {
                index: index("/body/notes/", "")?,
                note,
                fragment: Some(fragment),
            })
        },
        "note.remove" if operation.value.is_null() => Ok(Operation::RemoveNote {
            index: index("/body/notes/", "")?,
        }),
        "ruby.annotation.insert" => Ok(Operation::InsertRubyAnnotation {
            paragraph: index("/body/paragraphs/", "/ruby/-")?,
            annotation: ruby_annotation_from_value(&operation.value)?,
        }),
        "ruby.annotation.replace" => Ok(Operation::ReplaceRubyAnnotation {
            index: index("/body/ruby/", "")?,
            annotation: ruby_annotation_from_value(&operation.value)?,
        }),
        "ruby.annotation.remove" if operation.value.is_null() => {
            Ok(Operation::RemoveRubyAnnotation {
                index: index("/body/ruby/", "")?,
            })
        },
        "field.dynamic.insert" => Ok(Operation::InsertDynamicTextField {
            paragraph: index("/body/paragraphs/", "/fields/-")?,
            field: dynamic_field_from_value(&operation.value)?,
        }),
        "field.dynamic.replace" => Ok(Operation::ReplaceDynamicTextField {
            index: index("/body/fields/", "")?,
            field: dynamic_field_from_value(&operation.value)?,
        }),
        "field.dynamic.remove" if operation.value.is_null() => {
            Ok(Operation::RemoveDynamicTextField {
                index: index("/body/fields/", "")?,
            })
        },
        "style.ruby.set" => {
            let name = target_tail(&operation.target, "/styles/ruby/")?;
            let style = ruby_style_from_value(&operation.value)?;
            if style.name != name {
                return Err(invalid_durable_patch());
            }
            Ok(Operation::SetRubyStyle { style })
        },
        "style.ruby.remove" if operation.value.is_null() => Ok(Operation::RemoveRubyStyle {
            name: target_tail(&operation.target, "/styles/ruby/")?,
        }),
        "revision.policy.set" if operation.target == "/body/tracked-changes/policy" => {
            let value = exact_object(&operation.value, 3)?;
            Ok(Operation::SetTrackedChangePolicy {
                track_changes: optional_bool(value.get("track_changes"))?,
                protection_key: optional_bounded_string(
                    value.get("protection_key"),
                    "tracked-change protection key",
                )?,
                digest_algorithm: optional_bounded_string(
                    value.get("digest_algorithm"),
                    "tracked-change digest algorithm",
                )?,
            })
        },
        "revision.remove" if operation.value.is_null() => Ok(Operation::RemoveTrackedChange {
            id: target_tail(&operation.target, "/body/tracked-changes/")?,
        }),
        "rdf.graph.add" if operation.target == "/package/rdf/-" => {
            let value = exact_object(&operation.value, 2)?;
            Ok(Operation::AddRdfGraph {
                preferred_path: optional_bounded_string(
                    value.get("preferred_path"),
                    "RDF preferred path",
                )?,
                triples: rdf_triples_from_value(
                    value.get("triples").ok_or_else(invalid_durable_patch)?,
                )?,
            })
        },
        "rdf.graph.replace" => {
            let value = exact_object(&operation.value, 1)?;
            Ok(Operation::ReplaceRdfGraph {
                path: target_tail(&operation.target, "/package/rdf/")?,
                triples: rdf_triples_from_value(
                    value.get("triples").ok_or_else(invalid_durable_patch)?,
                )?,
            })
        },
        "rdf.graph.remove" if operation.value.is_null() => Ok(Operation::RemoveRdfGraph {
            path: target_tail(&operation.target, "/package/rdf/")?,
        }),
        "protection.set" if operation.target == "/package/protection" => {
            Ok(Operation::SetProtection {
                policy: protection_from_value(&operation.value)?,
            })
        },
        "rdf.triple.add" => Ok(Operation::AddRdfTriple {
            path: target_middle(&operation.target, "/package/rdf/", "/triples/-")?,
            triple: rdf_triple_from_value(&operation.value)?,
        }),
        "rdf.triple.replace" => {
            let (path, triple_index) = rdf_target(&operation.target)?;
            Ok(Operation::ReplaceRdfTriple {
                path,
                index: triple_index,
                triple: rdf_triple_from_value(&operation.value)?,
            })
        },
        "rdf.triple.remove" if operation.value.is_null() => {
            let (path, triple_index) = rdf_target(&operation.target)?;
            Ok(Operation::RemoveRdfTriple {
                path,
                index: triple_index,
            })
        },
        "rdf.triple.move" => {
            let (path, from) = rdf_target(&operation.target)?;
            let value = exact_object(&operation.value, 1)?;
            let to = value
                .get("to")
                .and_then(Value::as_u64)
                .and_then(|value| usize::try_from(value).ok())
                .ok_or_else(invalid_durable_patch)?;
            Ok(Operation::MoveRdfTriple { path, from, to })
        },
        "form.add" => Ok(Operation::AddFormFragment {
            group_index: index("/body/form-groups/", "/forms/-")?,
            parent_form: None,
            fragment: form_fragment_from_value(&operation.value)?,
        }),
        "form.add_nested" => Ok(Operation::AddFormFragment {
            group_index: 0,
            parent_form: Some(index("/body/forms/", "/forms/-")?),
            fragment: form_fragment_from_value(&operation.value)?,
        }),
        "form.control.add" => Ok(Operation::AddFormControlFragment {
            form_index: index("/body/forms/", "/controls/-")?,
            fragment: form_control_fragment_from_value(&operation.value)?,
        }),
        "form.control.replace" => Ok(Operation::ReplaceFormControlFragment {
            index: index("/body/form-controls/", "")?,
            fragment: form_control_fragment_from_value(&operation.value)?,
        }),
        "form.control.remove" if operation.value.is_null() => Ok(Operation::RemoveFormControl {
            index: index("/body/form-controls/", "")?,
        }),
        "form.control.move" => Ok(Operation::MoveFormControl {
            from: index("/body/form-controls/", "")?,
            to: move_target_from_value(&operation.value)?,
        }),
        "form.replace" => Ok(Operation::ReplaceFormFragment {
            index: index("/body/forms/", "")?,
            fragment: form_fragment_from_value(&operation.value)?,
        }),
        "form.remove" if operation.value.is_null() => Ok(Operation::RemoveForm {
            index: index("/body/forms/", "")?,
        }),
        "form.move" => Ok(Operation::MoveForm {
            from: index("/body/forms/", "")?,
            to: move_target_from_value(&operation.value)?,
        }),
        "chart.add" if operation.target == "/package/charts/-" => {
            let (content, storage) = chart_content_from_value(&operation.value, blobs)?;
            Ok(Operation::AddEmbeddedChartContent { content, storage })
        },
        "chart.replace" => {
            let (content, _) = chart_content_from_value(&operation.value, blobs)?;
            Ok(Operation::ReplaceEmbeddedChartContent {
                index: index("/package/charts/", "")?,
                content,
            })
        },
        "chart.remove" if operation.value.is_null() => Ok(Operation::RemoveEmbeddedChart {
            index: index("/package/charts/", "")?,
        }),
        "resource.embedded.add" if operation.target == "/package/embedded/-" => {
            Ok(Operation::AddEmbeddedResource {
                resource: embedded_resource_from_value(&operation.value, blobs)?,
            })
        },
        "resource.embedded.batch" if operation.target == "/package/embedded/batch" => {
            Ok(Operation::EmbeddedResourceBatch {
                changes: embedded_resource_batch_from_value(&operation.value, blobs)?,
            })
        },
        "resource.embedded.gc" if operation.target == "/package/embedded/gc" => {
            Ok(Operation::GarbageCollectEmbeddedResources {
                candidates: embedded_resource_gc_from_value(&operation.value)?,
            })
        },
        "resource.embedded.object.replace" => Ok(Operation::ReplaceEmbeddedObject {
            index: index("/package/embedded/objects/", "")?,
            resource: embedded_resource_from_value(&operation.value, blobs)?,
        }),
        "resource.embedded.image.replace" => Ok(Operation::ReplaceEmbeddedImage {
            index: index("/package/embedded/images/", "")?,
            resource: embedded_resource_from_value(&operation.value, blobs)?,
        }),
        "resource.embedded.object.remove" if operation.value.is_null() => {
            Ok(Operation::RemoveEmbeddedObject {
                index: index("/package/embedded/objects/", "")?,
            })
        },
        "resource.embedded.image.remove" if operation.value.is_null() => {
            Ok(Operation::RemoveEmbeddedImage {
                index: index("/package/embedded/images/", "")?,
            })
        },
        "resource.embedded.object.move" => Ok(Operation::MoveEmbeddedObject {
            from: index("/package/embedded/objects/", "")?,
            to: move_target_from_value(&operation.value)?,
        }),
        "resource.embedded.image.move" => Ok(Operation::MoveEmbeddedImage {
            from: index("/package/embedded/images/", "")?,
            to: move_target_from_value(&operation.value)?,
        }),
        "resource.script.add" if operation.target == "/package/scripts/-" => {
            Ok(Operation::AddScriptResource {
                resource: script_resource_from_value(&operation.value, blobs)?,
            })
        },
        "resource.script.replace" => Ok(Operation::ReplaceScriptResource {
            path: target_tail(&operation.target, "/package/scripts/")?,
            resource: script_resource_from_value(&operation.value, blobs)?,
        }),
        "resource.script.remove" if operation.value.is_null() => {
            Ok(Operation::RemoveScriptResource {
                path: target_tail(&operation.target, "/package/scripts/")?,
            })
        },
        _ => Err(invalid_durable_patch()),
    }
}

fn note_from_value(value: &Value) -> CoreResult<(crate::note::Note, String)> {
    let fragment = object_string(value, "xml", 1)?;
    crate::note::validate_note_fragment(&fragment)?;
    let xml = format!(
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:text><text:p>{fragment}</text:p></office:text></office:body></office:document-content>"#
    );
    let mut notes = crate::parse_notes(&xml)?;
    if notes.len() != 1 {
        return Err(invalid_durable_patch());
    }
    notes
        .pop()
        .map(|note| (note, fragment))
        .ok_or_else(invalid_durable_patch)
}

fn note_fragment_value(note: &crate::note::Note, fragment: Option<&str>) -> CoreResult<Value> {
    let xml = match fragment {
        Some(fragment) => fragment.to_owned(),
        None => note.to_xml_fragment()?,
    };
    crate::note::validate_note_fragment(&xml)?;
    Ok(serde_json::json!({"xml": xml}))
}

fn ruby_annotation_from_value(value: &Value) -> CoreResult<crate::ruby_family::Annotation> {
    crate::ruby_family::Annotation::from_xml_fragment(&object_string(value, "xml", 1)?)
        .map_err(|_error| invalid_durable_patch())
}

fn form_fragment_value(fragment: &str) -> CoreResult<Value> {
    crate::package::forms::validate_form_fragment(fragment)?;
    Ok(serde_json::json!({"xml": fragment}))
}

fn form_fragment_from_value(value: &Value) -> CoreResult<String> {
    let fragment = object_string(value, "xml", 1)?;
    crate::package::forms::validate_form_fragment(&fragment)?;
    Ok(fragment)
}

fn form_control_fragment_value(fragment: &str) -> CoreResult<Value> {
    crate::package::forms::validate_control_fragment(fragment)?;
    Ok(serde_json::json!({"xml": fragment}))
}

fn form_control_fragment_from_value(value: &Value) -> CoreResult<String> {
    let fragment = object_string(value, "xml", 1)?;
    crate::package::forms::validate_control_fragment(&fragment)?;
    Ok(fragment)
}

fn move_target_from_value(value: &Value) -> CoreResult<usize> {
    json_usize(exact_object(value, 1)?.get("to"))
}

fn plain_paragraph_transfer_value(
    transfer: &crate::package::paragraph_transfer::PlainParagraphTransferOperation,
    destination: &BlobId,
    blobs: &mut BlobBundle,
) -> CoreResult<Value> {
    if transfer.destination_fingerprint != destination.as_hex() {
        return Err(invalid_durable_patch());
    }
    if transfer.source_positions.len() != transfer.fragments.len()
        || transfer.source_positions.len()
            > crate::package::paragraph_transfer::MAX_PLAIN_PARAGRAPH_TRANSFER_PARAGRAPHS
    {
        return Err(invalid_durable_patch());
    }
    let mut source_positions = Vec::new();
    source_positions
        .try_reserve_exact(transfer.source_positions.len())
        .map_err(|source| CoreError::Allocation {
            resource: "ODT paragraph transfer durable positions",
            source,
        })?;
    for position in &transfer.source_positions {
        source_positions.push(serde_json::json!(position));
    }
    let mut fragments = Vec::new();
    fragments
        .try_reserve_exact(transfer.fragments.len())
        .map_err(|source| CoreError::Allocation {
            resource: "ODT paragraph transfer durable fragments",
            source,
        })?;
    for fragment in &transfer.fragments {
        let blob = blobs.insert(fragment).map_err(durable_wire_error)?;
        fragments.push(serde_json::json!({"blob": blob.as_hex()}));
    }
    let value = serde_json::json!({
        "destination": transfer.destination_fingerprint,
        "fragment_digest": transfer.fragment_digest,
        "fragments": fragments,
        "source_positions": source_positions,
        "target_position": transfer.target_position,
    });
    Ok(value)
}

fn plain_paragraph_transfer_from_value(
    value: &Value,
    blobs: &BlobBundle,
    expected_destination: &str,
) -> CoreResult<crate::package::paragraph_transfer::PlainParagraphTransferOperation> {
    let value = exact_object(value, 5)?;
    let destination = object_required_string_map(value, "destination")?;
    let fragment_digest = object_required_string_map(value, "fragment_digest")?;
    if !is_canonical_digest(destination)
        || !is_canonical_digest(fragment_digest)
        || destination != expected_destination
    {
        return Err(invalid_durable_patch());
    }
    let target_position = parse_transfer_target_value(
        value
            .get("target_position")
            .ok_or_else(invalid_durable_patch)?,
    )?;
    let source_positions = transfer_positions_from_value(
        value
            .get("source_positions")
            .ok_or_else(invalid_durable_patch)?,
    )?;
    let fragments_value = value
        .get("fragments")
        .and_then(Value::as_array)
        .ok_or_else(invalid_durable_patch)?;
    if fragments_value.len() != source_positions.len() {
        return Err(invalid_durable_patch());
    }
    // Empty in-memory plans are exact no-ops and are not serialized as
    // operations.  Refuse forged empty durable operations before any blob
    // lookup or owned fragment allocation.
    if fragments_value.is_empty() {
        return Err(invalid_durable_patch());
    }
    let mut total_fragment_bytes = 0_usize;
    for fragment in fragments_value {
        let fragment = exact_object(fragment, 1)?;
        let digest = object_required_string_map(fragment, "blob")?;
        if !is_canonical_digest(digest) {
            return Err(invalid_durable_patch());
        }
        let bytes = blob_by_hex(blobs, digest).ok_or_else(invalid_durable_patch)?;
        if bytes.len()
            > crate::package::paragraph_transfer::MAX_PLAIN_PARAGRAPH_TRANSFER_FRAGMENT_BYTES
        {
            return Err(invalid_durable_patch());
        }
        total_fragment_bytes = total_fragment_bytes
            .checked_add(bytes.len())
            .ok_or_else(invalid_durable_patch)?;
        if total_fragment_bytes
            > crate::package::paragraph_transfer::MAX_PLAIN_PARAGRAPH_TRANSFER_BYTES
        {
            return Err(invalid_durable_patch());
        }
    }

    // The aggregate preflight above must finish before any blob bytes are
    // copied into operation-owned vectors.  A small wire array may repeat one
    // content-addressed blob many times, so validating only after each copy
    // would turn a bounded rejection into an avoidable large allocation.
    let mut fragments = Vec::new();
    fragments
        .try_reserve_exact(fragments_value.len())
        .map_err(|source| CoreError::Allocation {
            resource: "ODT paragraph transfer durable fragment decode",
            source,
        })?;
    for fragment in fragments_value {
        let fragment = exact_object(fragment, 1)?;
        let digest = object_required_string_map(fragment, "blob")?;
        let bytes = blob_by_hex(blobs, digest).ok_or_else(invalid_durable_patch)?;
        let mut owned = Vec::new();
        owned
            .try_reserve_exact(bytes.len())
            .map_err(|source| CoreError::Allocation {
                resource: "ODT paragraph transfer durable fragment",
                source,
            })?;
        owned.extend_from_slice(bytes);
        fragments.push(owned);
    }
    let operation = crate::package::paragraph_transfer::PlainParagraphTransferOperation {
        destination_fingerprint: destination.to_owned(),
        source_positions,
        target_position,
        fragments,
        fragment_digest: fragment_digest.to_owned(),
    };
    crate::package::paragraph_transfer::validate_operation_for_durable(&operation)?;
    Ok(operation)
}

fn parse_transfer_target(target: &str) -> CoreResult<usize> {
    parse_target_index(target, "/body/paragraphs/", "/transfer")
}

fn parse_transfer_target_value(value: &Value) -> CoreResult<usize> {
    json_usize(Some(value))
}

fn transfer_positions_from_value(value: &Value) -> CoreResult<Vec<usize>> {
    let positions = value.as_array().ok_or_else(invalid_durable_patch)?;
    if positions.len() > crate::package::paragraph_transfer::MAX_PLAIN_PARAGRAPH_TRANSFER_PARAGRAPHS
    {
        return Err(invalid_durable_patch());
    }
    let mut output = Vec::new();
    output
        .try_reserve_exact(positions.len())
        .map_err(|source| CoreError::Allocation {
            resource: "ODT paragraph transfer durable source positions",
            source,
        })?;
    for position in positions {
        output.push(json_usize(Some(position))?);
    }
    Ok(output)
}

fn dynamic_field_from_value(value: &Value) -> CoreResult<DynamicTextField> {
    let fragment = object_string(value, "xml", 1)?;
    let xml = format!(
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:text><text:p>{fragment}</text:p></office:text></office:body></office:document-content>"#
    );
    let mut fields = FieldParser::parse_dynamic_text_fields(&xml)?;
    if fields.len() != 1 {
        return Err(invalid_durable_patch());
    }
    fields.pop().ok_or_else(invalid_durable_patch)
}

fn ruby_style_from_value(value: &Value) -> CoreResult<crate::ruby_family::Style> {
    let fragment = object_string(value, "xml", 1)?;
    let xml = format!(
        r#"<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><office:styles>{fragment}</office:styles></office:document-styles>"#
    );
    let mut styles = crate::parse_ruby_styles(&xml)?.styles;
    if styles.len() != 1 {
        return Err(invalid_durable_patch());
    }
    styles.pop().ok_or_else(invalid_durable_patch)
}

fn rdf_triples_value(triples: &[crate::rdf::Triple]) -> CoreResult<Value> {
    triples
        .iter()
        .map(rdf_triple_value)
        .collect::<CoreResult<Vec<_>>>()
        .map(Value::Array)
}

fn rdf_triple_value(triple: &crate::rdf::Triple) -> CoreResult<Value> {
    let (subject_kind, subject_value) = match &triple.subject {
        crate::rdf::Subject::Iri(value) => ("iri", value),
        crate::rdf::Subject::BlankNode(value) => ("blank", value),
        _ => {
            return Err(CoreError::Refused(litchi_core::edit::Refusal::new(
                litchi_core::edit::RefusalKind::UnsupportedOperation,
                "odt.transaction",
                "unsupported RDF subject variant",
            )));
        },
    };
    let object = match &triple.object {
        crate::rdf::Object::Iri(value) => serde_json::json!({"kind": "iri", "value": value}),
        crate::rdf::Object::BlankNode(value) => {
            serde_json::json!({"kind": "blank", "value": value})
        },
        crate::rdf::Object::Literal {
            value,
            datatype,
            language,
        } => serde_json::json!({
            "datatype": datatype,
            "kind": "literal",
            "language": language,
            "value": value,
        }),
        _ => {
            return Err(CoreError::Refused(litchi_core::edit::Refusal::new(
                litchi_core::edit::RefusalKind::UnsupportedOperation,
                "odt.transaction",
                "unsupported RDF object variant",
            )));
        },
    };
    Ok(serde_json::json!({
        "object": object,
        "predicate": triple.predicate,
        "subject": {"kind": subject_kind, "value": subject_value},
    }))
}

fn rdf_triples_from_value(value: &Value) -> CoreResult<Vec<crate::rdf::Triple>> {
    let values = value.as_array().ok_or_else(invalid_durable_patch)?;
    if values.len() > MAX_OPERATIONS {
        return Err(invalid_durable_patch());
    }
    values.iter().map(rdf_triple_from_value).collect()
}

fn rdf_triple_from_value(value: &Value) -> CoreResult<crate::rdf::Triple> {
    let value = exact_object(value, 3)?;
    let subject = exact_object(value.get("subject").ok_or_else(invalid_durable_patch)?, 2)?;
    let subject_value = bounded_semantic_text(
        object_required_string_map(subject, "value")?.to_owned(),
        "RDF subject",
    )?;
    let subject = match object_required_string_map(subject, "kind")? {
        "iri" => crate::rdf::Subject::Iri(subject_value),
        "blank" => crate::rdf::Subject::BlankNode(subject_value),
        _ => return Err(invalid_durable_patch()),
    };
    let object = exact_object(
        value.get("object").ok_or_else(invalid_durable_patch)?,
        value
            .get("object")
            .and_then(Value::as_object)
            .map_or(0, serde_json::Map::len),
    )?;
    let object_value = bounded_semantic_text(
        object_required_string_map(object, "value")?.to_owned(),
        "RDF object",
    )?;
    let object = match object_required_string_map(object, "kind")? {
        "iri" if object.len() == 2 => crate::rdf::Object::Iri(object_value),
        "blank" if object.len() == 2 => crate::rdf::Object::BlankNode(object_value),
        "literal" if object.len() == 4 => crate::rdf::Object::Literal {
            value: object_value,
            datatype: optional_bounded_string(object.get("datatype"), "RDF datatype")?,
            language: optional_bounded_string(object.get("language"), "RDF language")?,
        },
        _ => return Err(invalid_durable_patch()),
    };
    Ok(crate::rdf::Triple {
        subject,
        predicate: bounded_semantic_text(
            object_required_string_map(value, "predicate")?.to_owned(),
            "RDF predicate",
        )?,
        object,
    })
}

fn protection_value(policy: &crate::protection::Policy) -> Value {
    serde_json::json!({
        "bookmarks": policy.bookmarks,
        "forms": policy.forms,
        "read_only": policy.read_only,
        "redline_key": policy.redline_key.as_ref().map(|key| hex_encode(key.as_bytes())),
    })
}

fn protection_from_value(value: &Value) -> CoreResult<crate::protection::Policy> {
    let value = exact_object(value, 4)?;
    let redline_key = match value.get("redline_key") {
        Some(Value::String(value)) => Some(crate::protection::Key::new(hex_decode(value)?)?),
        Some(Value::Null) => None,
        _ => return Err(invalid_durable_patch()),
    };
    let policy = crate::protection::Policy {
        forms: optional_bool(value.get("forms"))?,
        bookmarks: optional_bool(value.get("bookmarks"))?,
        read_only: optional_bool(value.get("read_only"))?,
        redline_key,
    };
    policy.validate()?;
    Ok(policy)
}

fn chart_content_value(
    content: &str,
    storage: crate::package::charts::EmbeddedChartStorage,
    blobs: &mut BlobBundle,
) -> CoreResult<Value> {
    crate::package::charts::validate_chart_content(content)?;
    let blob = blobs
        .insert(content.as_bytes())
        .map_err(durable_wire_error)?;
    let storage = match storage {
        crate::package::charts::EmbeddedChartStorage::PackageSubdocument => "package",
        crate::package::charts::EmbeddedChartStorage::InlineXml => "inline",
    };
    Ok(serde_json::json!({"blob": blob.as_hex(), "storage": storage}))
}

fn chart_content_from_value(
    value: &Value,
    blobs: &BlobBundle,
) -> CoreResult<(String, crate::package::charts::EmbeddedChartStorage)> {
    let value = exact_object(value, 2)?;
    let blob = object_required_string_map(value, "blob")?;
    if !is_canonical_digest(blob) {
        return Err(invalid_durable_patch());
    }
    let content = std::str::from_utf8(blob_by_hex(blobs, blob).ok_or_else(invalid_durable_patch)?)
        .map_err(|_error| invalid_durable_patch())?
        .to_owned();
    crate::package::charts::validate_chart_content(&content)?;
    let storage = match object_required_string_map(value, "storage")? {
        "package" => crate::package::charts::EmbeddedChartStorage::PackageSubdocument,
        "inline" => crate::package::charts::EmbeddedChartStorage::InlineXml,
        _ => return Err(invalid_durable_patch()),
    };
    Ok((content, storage))
}

fn embedded_resource_batch_value(
    changes: &[crate::package::embedded::EmbeddedResourceChange],
    blobs: &mut BlobBundle,
) -> CoreResult<Value> {
    use crate::package::embedded::{EmbeddedResourceChange, EmbeddedResourceSelector};
    if changes.is_empty() || changes.len() > crate::package::embedded::MAX_BATCH_CHANGES {
        return Err(invalid_durable_patch());
    }
    let mut values = Vec::new();
    values
        .try_reserve_exact(changes.len())
        .map_err(|source| CoreError::Allocation {
            resource: "embedded-resource durable batch",
            source,
        })?;
    for change in changes {
        values.push(match change {
            EmbeddedResourceChange::Add(resource) => serde_json::json!({
                "action": "add",
                "resource": embedded_resource_value(resource, blobs)?,
            }),
            EmbeddedResourceChange::Replace { selector, resource } => {
                let (kind, index) = match selector {
                    EmbeddedResourceSelector::Object(position) => ("object", position.get()),
                    EmbeddedResourceSelector::Image(position) => ("image", position.get()),
                };
                serde_json::json!({
                    "action": "replace",
                    "index": index,
                    "kind": kind,
                    "resource": embedded_resource_value(resource, blobs)?,
                })
            },
            EmbeddedResourceChange::Remove(selector) => {
                let (kind, index) = match selector {
                    EmbeddedResourceSelector::Object(position) => ("object", position.get()),
                    EmbeddedResourceSelector::Image(position) => ("image", position.get()),
                };
                serde_json::json!({
                    "action": "remove",
                    "index": index,
                    "kind": kind,
                })
            },
        });
    }
    Ok(Value::Array(values))
}

fn embedded_resource_batch_from_value(
    value: &Value,
    blobs: &BlobBundle,
) -> CoreResult<Vec<crate::package::embedded::EmbeddedResourceChange>> {
    use crate::package::embedded::{EmbeddedResourceChange, EmbeddedResourceSelector};
    let values = value.as_array().ok_or_else(invalid_durable_patch)?;
    if values.is_empty() || values.len() > crate::package::embedded::MAX_BATCH_CHANGES {
        return Err(invalid_durable_patch());
    }
    let mut changes = Vec::new();
    changes
        .try_reserve_exact(values.len())
        .map_err(|source| CoreError::Allocation {
            resource: "embedded-resource durable batch",
            source,
        })?;
    for value in values {
        let object = value.as_object().ok_or_else(invalid_durable_patch)?;
        let action = object
            .get("action")
            .and_then(Value::as_str)
            .ok_or_else(invalid_durable_patch)?;
        if action == "add" && object.len() == 2 {
            changes.push(EmbeddedResourceChange::Add(embedded_resource_from_value(
                object.get("resource").ok_or_else(invalid_durable_patch)?,
                blobs,
            )?));
            continue;
        }
        let expected_fields = if action == "replace" { 4 } else { 3 };
        if object.len() != expected_fields {
            return Err(invalid_durable_patch());
        }
        let index = object
            .get("index")
            .and_then(Value::as_u64)
            .and_then(|value| usize::try_from(value).ok())
            .ok_or_else(invalid_durable_patch)?;
        let selector = match object.get("kind").and_then(Value::as_str) {
            Some("object") => EmbeddedResourceSelector::Object(Position::new(index)),
            Some("image") => EmbeddedResourceSelector::Image(Position::new(index)),
            _ => return Err(invalid_durable_patch()),
        };
        match action {
            "replace" => changes.push(EmbeddedResourceChange::Replace {
                selector,
                resource: embedded_resource_from_value(
                    object.get("resource").ok_or_else(invalid_durable_patch)?,
                    blobs,
                )?,
            }),
            "remove" => changes.push(EmbeddedResourceChange::Remove(selector)),
            _ => return Err(invalid_durable_patch()),
        }
    }
    Ok(changes)
}

fn embedded_resource_gc_value(
    candidates: &[crate::package::resource_gc::EmbeddedResourceGcCandidate],
) -> Value {
    use crate::package::resource_gc::EmbeddedResourceGcCandidate;
    Value::Array(
        candidates
            .iter()
            .map(|candidate| match candidate {
                EmbeddedResourceGcCandidate::PackageFile(path) => {
                    serde_json::json!({"kind": "file", "path": path})
                },
                EmbeddedResourceGcCandidate::PackageSubdocument(path) => {
                    serde_json::json!({"kind": "subdocument", "path": path})
                },
            })
            .collect(),
    )
}

fn embedded_resource_gc_from_value(
    value: &Value,
) -> CoreResult<Vec<crate::package::resource_gc::EmbeddedResourceGcCandidate>> {
    use crate::package::resource_gc::EmbeddedResourceGcCandidate;
    let values = value.as_array().ok_or_else(invalid_durable_patch)?;
    if values.len() > 256 {
        return Err(invalid_durable_patch());
    }
    let mut candidates = Vec::new();
    candidates
        .try_reserve_exact(values.len())
        .map_err(|source| CoreError::Allocation {
            resource: "embedded-resource GC durable candidates",
            source,
        })?;
    for value in values {
        let object = exact_object(value, 2)?;
        let path = object_required_string_map(object, "path")?;
        crate::package::resource_gc::validate_candidate_path_bound(path)
            .map_err(|_error| invalid_durable_patch())?;
        let path = path.to_owned();
        let candidate = match object_required_string_map(object, "kind")? {
            "file" => EmbeddedResourceGcCandidate::PackageFile(path),
            "subdocument" => EmbeddedResourceGcCandidate::PackageSubdocument(path),
            _ => return Err(invalid_durable_patch()),
        };
        candidates.push(candidate);
    }
    Ok(candidates)
}

fn embedded_resource_value(
    resource: &crate::package::embedded::EmbeddedResource,
    blobs: &mut BlobBundle,
) -> CoreResult<Value> {
    use crate::package::embedded::{EmbeddedResourceKind, EmbeddedResourceSource};
    let kind = match resource.kind {
        EmbeddedResourceKind::Object => "object",
        EmbeddedResourceKind::ObjectOle => "object-ole",
        EmbeddedResourceKind::Image => "image",
    };
    let source = match &resource.source {
        EmbeddedResourceSource::Linked { href } => {
            serde_json::json!({"href": href, "type": "linked"})
        },
        EmbeddedResourceSource::PackageFile {
            bytes,
            media_type,
            preferred_path,
        } => {
            let blob = blobs.insert(bytes).map_err(durable_wire_error)?;
            serde_json::json!({
                "blob": blob.as_hex(),
                "media_type": media_type,
                "preferred_path": preferred_path,
                "type": "package-file",
            })
        },
        EmbeddedResourceSource::PackageSubdocument {
            files,
            media_type,
            preferred_root,
        } => {
            if files.len() > 16_384 {
                return Err(CoreError::InvalidFormat(
                    "embedded resource has too many durable files".to_string(),
                ));
            }
            let total = files.iter().try_fold(0usize, |total, file| {
                total.checked_add(file.bytes.len()).ok_or_else(|| {
                    CoreError::InvalidFormat("embedded resource byte count overflow".to_string())
                })
            })?;
            ensure_package_size(total, "embedded resource durable payload")?;
            let mut payload = Vec::new();
            payload
                .try_reserve_exact(total)
                .map_err(|source| CoreError::Allocation {
                    resource: "embedded resource durable payload",
                    source,
                })?;
            let mut offset = 0usize;
            let mut entries = Vec::new();
            entries
                .try_reserve_exact(files.len())
                .map_err(|source| CoreError::Allocation {
                    resource: "embedded resource durable file table",
                    source,
                })?;
            for file in files {
                payload.extend_from_slice(&file.bytes);
                entries.push(serde_json::json!({
                    "length": file.bytes.len(),
                    "media_type": file.media_type,
                    "offset": offset,
                    "path": file.path,
                }));
                offset = offset.saturating_add(file.bytes.len());
            }
            let blob = blobs.insert(payload).map_err(durable_wire_error)?;
            serde_json::json!({
                "blob": blob.as_hex(),
                "files": entries,
                "media_type": media_type,
                "preferred_root": preferred_root,
                "type": "package-subdocument",
            })
        },
        EmbeddedResourceSource::InlineXml { root, xml } => {
            let blob = blobs.insert(xml.as_bytes()).map_err(durable_wire_error)?;
            let root = match root {
                litchi_odf_common::embedded::Root::OpenDocument => "open-document",
                litchi_odf_common::embedded::Root::MathMl => "mathml",
                _ => {
                    return Err(CoreError::Refused(litchi_core::edit::Refusal::new(
                        litchi_core::edit::RefusalKind::UnsupportedOperation,
                        "odt.transaction",
                        "unsupported embedded XML root",
                    )));
                },
            };
            serde_json::json!({"blob": blob.as_hex(), "root": root, "type": "inline-xml"})
        },
        EmbeddedResourceSource::InlineBinary { bytes, media_type } => {
            let blob = blobs.insert(bytes).map_err(durable_wire_error)?;
            serde_json::json!({
                "blob": blob.as_hex(),
                "media_type": media_type,
                "type": "inline-binary",
            })
        },
    };
    Ok(serde_json::json!({
        "class_id": resource.class_id,
        "frame_name": resource.frame_name,
        "kind": kind,
        "source": source,
        "xml_id": resource.xml_id,
    }))
}

fn embedded_resource_from_value(
    value: &Value,
    blobs: &BlobBundle,
) -> CoreResult<crate::package::embedded::EmbeddedResource> {
    use crate::package::embedded::{
        EmbeddedResource, EmbeddedResourceFile, EmbeddedResourceKind, EmbeddedResourceSource,
    };
    let value = exact_object(value, 5)?;
    let kind = match object_required_string_map(value, "kind")? {
        "object" => EmbeddedResourceKind::Object,
        "object-ole" => EmbeddedResourceKind::ObjectOle,
        "image" => EmbeddedResourceKind::Image,
        _ => return Err(invalid_durable_patch()),
    };
    let source = exact_object(
        value.get("source").ok_or_else(invalid_durable_patch)?,
        value
            .get("source")
            .and_then(Value::as_object)
            .map_or(0, serde_json::Map::len),
    )?;
    let source = match object_required_string_map(source, "type")? {
        "linked" if source.len() == 2 => EmbeddedResourceSource::Linked {
            href: bounded_semantic_text(
                object_required_string_map(source, "href")?.to_owned(),
                "embedded resource link",
            )?,
        },
        "package-file" if source.len() == 4 => EmbeddedResourceSource::PackageFile {
            bytes: resource_blob(source, blobs)?,
            media_type: bounded_semantic_text(
                object_required_string_map(source, "media_type")?.to_owned(),
                "embedded resource media type",
            )?,
            preferred_path: optional_bounded_string(
                source.get("preferred_path"),
                "embedded resource path",
            )?,
        },
        "package-subdocument" if source.len() == 5 => {
            let payload = resource_blob_ref(source, blobs)?;
            let entries = source
                .get("files")
                .and_then(Value::as_array)
                .ok_or_else(invalid_durable_patch)?;
            if entries.len() > 16_384 {
                return Err(invalid_durable_patch());
            }
            let mut files = Vec::new();
            files
                .try_reserve_exact(entries.len())
                .map_err(|source| CoreError::Allocation {
                    resource: "embedded resource durable file table",
                    source,
                })?;
            let mut expected_offset = 0usize;
            for entry in entries {
                let entry = exact_object(entry, 4)?;
                let offset = json_usize(entry.get("offset"))?;
                let length = json_usize(entry.get("length"))?;
                if offset != expected_offset {
                    return Err(invalid_durable_patch());
                }
                let end = offset
                    .checked_add(length)
                    .ok_or_else(invalid_durable_patch)?;
                let bytes = payload.get(offset..end).ok_or_else(invalid_durable_patch)?;
                files.push(EmbeddedResourceFile {
                    path: bounded_semantic_text(
                        object_required_string_map(entry, "path")?.to_owned(),
                        "embedded resource file path",
                    )?,
                    bytes: copy_bytes(bytes)?,
                    media_type: bounded_semantic_text(
                        object_required_string_map(entry, "media_type")?.to_owned(),
                        "embedded resource file media type",
                    )?,
                });
                expected_offset = end;
            }
            if expected_offset != payload.len() {
                return Err(invalid_durable_patch());
            }
            EmbeddedResourceSource::PackageSubdocument {
                files,
                media_type: bounded_semantic_text(
                    object_required_string_map(source, "media_type")?.to_owned(),
                    "embedded resource media type",
                )?,
                preferred_root: optional_bounded_string(
                    source.get("preferred_root"),
                    "embedded resource root",
                )?,
            }
        },
        "inline-xml" if source.len() == 3 => {
            let bytes = resource_blob_ref(source, blobs)?;
            let xml = std::str::from_utf8(bytes)
                .map_err(|_error| invalid_durable_patch())?
                .to_owned();
            let root = match object_required_string_map(source, "root")? {
                "open-document" => litchi_odf_common::embedded::Root::OpenDocument,
                "mathml" => litchi_odf_common::embedded::Root::MathMl,
                _ => return Err(invalid_durable_patch()),
            };
            EmbeddedResourceSource::InlineXml { root, xml }
        },
        "inline-binary" if source.len() == 3 => EmbeddedResourceSource::InlineBinary {
            bytes: resource_blob(source, blobs)?,
            media_type: optional_bounded_string(
                source.get("media_type"),
                "embedded resource media type",
            )?,
        },
        _ => return Err(invalid_durable_patch()),
    };
    Ok(EmbeddedResource {
        kind,
        source,
        frame_name: optional_bounded_string(value.get("frame_name"), "embedded frame name")?,
        xml_id: optional_bounded_string(value.get("xml_id"), "embedded resource XML ID")?,
        class_id: optional_bounded_string(value.get("class_id"), "embedded resource class ID")?,
    })
}

fn resource_blob(
    source: &serde_json::Map<String, Value>,
    blobs: &BlobBundle,
) -> CoreResult<Vec<u8>> {
    copy_bytes(resource_blob_ref(source, blobs)?)
}

fn resource_blob_ref<'a>(
    source: &serde_json::Map<String, Value>,
    blobs: &'a BlobBundle,
) -> CoreResult<&'a [u8]> {
    let blob = object_required_string_map(source, "blob")?;
    if !is_canonical_digest(blob) {
        return Err(invalid_durable_patch());
    }
    blob_by_hex(blobs, blob).ok_or_else(invalid_durable_patch)
}

fn json_usize(value: Option<&Value>) -> CoreResult<usize> {
    value
        .and_then(Value::as_u64)
        .and_then(|value| usize::try_from(value).ok())
        .ok_or_else(invalid_durable_patch)
}

fn script_resource_value(
    resource: &crate::ScriptResourceSpec,
    blobs: &mut BlobBundle,
) -> CoreResult<Value> {
    let blob = blobs.insert(&resource.bytes).map_err(durable_wire_error)?;
    let kind = match resource.kind {
        crate::ScriptResourceKind::BasicLibrary => "basic-library",
        crate::ScriptResourceKind::BasicModule => "basic-module",
        crate::ScriptResourceKind::Dialog => "dialog",
        crate::ScriptResourceKind::Opaque => "opaque",
    };
    Ok(serde_json::json!({
        "blob": blob.as_hex(),
        "kind": kind,
        "media_type": resource.media_type,
        "preferred_path": resource.preferred_path,
    }))
}

fn script_resource_from_value(
    value: &Value,
    blobs: &BlobBundle,
) -> CoreResult<crate::ScriptResourceSpec> {
    let value = exact_object(value, 4)?;
    let kind = match object_required_string_map(value, "kind")? {
        "basic-library" => crate::ScriptResourceKind::BasicLibrary,
        "basic-module" => crate::ScriptResourceKind::BasicModule,
        "dialog" => crate::ScriptResourceKind::Dialog,
        "opaque" => crate::ScriptResourceKind::Opaque,
        _ => return Err(invalid_durable_patch()),
    };
    let blob = object_required_string_map(value, "blob")?;
    if !is_canonical_digest(blob) {
        return Err(invalid_durable_patch());
    }
    let bytes = blob_by_hex(blobs, blob).ok_or_else(invalid_durable_patch)?;
    Ok(crate::ScriptResourceSpec {
        kind,
        preferred_path: optional_bounded_string(value.get("preferred_path"), "script path")?,
        media_type: bounded_semantic_text(
            object_required_string_map(value, "media_type")?.to_owned(),
            "script media type",
        )?,
        bytes: copy_bytes(bytes)?,
    })
}

fn blob_by_hex<'a>(blobs: &'a BlobBundle, id: &str) -> Option<&'a [u8]> {
    blobs
        .ids()
        .find(|candidate| candidate.as_hex() == id)
        .and_then(|candidate| blobs.get(candidate))
}

fn exact_object(value: &Value, fields: usize) -> CoreResult<&serde_json::Map<String, Value>> {
    let value = value.as_object().ok_or_else(invalid_durable_patch)?;
    if value.len() != fields {
        return Err(invalid_durable_patch());
    }
    Ok(value)
}

fn object_required_string_map<'a>(
    value: &'a serde_json::Map<String, Value>,
    key: &str,
) -> CoreResult<&'a str> {
    value
        .get(key)
        .and_then(Value::as_str)
        .ok_or_else(invalid_durable_patch)
}

fn optional_bounded_string(value: Option<&Value>, field: &str) -> CoreResult<Option<String>> {
    match value {
        Some(Value::String(value)) => bounded_semantic_text(value.clone(), field).map(Some),
        Some(Value::Null) => Ok(None),
        _ => Err(invalid_durable_patch()),
    }
}

fn optional_bool(value: Option<&Value>) -> CoreResult<Option<bool>> {
    match value {
        Some(Value::Bool(value)) => Ok(Some(*value)),
        Some(Value::Null) => Ok(None),
        _ => Err(invalid_durable_patch()),
    }
}

fn target_tail(target: &str, prefix: &str) -> CoreResult<String> {
    let value = target
        .strip_prefix(prefix)
        .ok_or_else(invalid_durable_patch)?;
    if value.is_empty() {
        return Err(invalid_durable_patch());
    }
    bounded_semantic_text(value.to_owned(), "durable target")
}

fn target_middle(target: &str, prefix: &str, suffix: &str) -> CoreResult<String> {
    let value = target
        .strip_prefix(prefix)
        .and_then(|value| value.strip_suffix(suffix))
        .ok_or_else(invalid_durable_patch)?;
    if value.is_empty() {
        return Err(invalid_durable_patch());
    }
    bounded_semantic_text(value.to_owned(), "durable target")
}

fn rdf_target(target: &str) -> CoreResult<(String, usize)> {
    let value = target
        .strip_prefix("/package/rdf/")
        .ok_or_else(invalid_durable_patch)?;
    let (path, index) = value
        .rsplit_once("/triples/")
        .ok_or_else(invalid_durable_patch)?;
    if path.is_empty() {
        return Err(invalid_durable_patch());
    }
    Ok((
        bounded_semantic_text(path.to_owned(), "RDF path")?,
        parse_canonical_index(index)?,
    ))
}

fn parse_canonical_index(value: &str) -> CoreResult<usize> {
    if value.is_empty() || (value.len() > 1 && value.starts_with('0')) {
        return Err(invalid_durable_patch());
    }
    value.parse().map_err(|_error| invalid_durable_patch())
}

fn hex_encode(bytes: &[u8]) -> String {
    const HEX: &[u8; 16] = b"0123456789abcdef";
    let mut output = String::with_capacity(bytes.len().saturating_mul(2));
    for byte in bytes {
        output.push(char::from(HEX[usize::from(byte >> 4)]));
        output.push(char::from(HEX[usize::from(byte & 0x0f)]));
    }
    output
}

fn hex_decode(value: &str) -> CoreResult<Vec<u8>> {
    if !value.len().is_multiple_of(2) {
        return Err(invalid_durable_patch());
    }
    value
        .as_bytes()
        .as_chunks::<2>()
        .0
        .iter()
        .map(|pair| {
            let high = hex_nibble(pair[0]).ok_or_else(invalid_durable_patch)?;
            let low = hex_nibble(pair[1]).ok_or_else(invalid_durable_patch)?;
            Ok((high << 4) | low)
        })
        .collect()
}

fn hex_nibble(byte: u8) -> Option<u8> {
    match byte {
        b'0'..=b'9' => Some(byte - b'0'),
        b'a'..=b'f' => Some(byte - b'a' + 10),
        _ => None,
    }
}

fn parse_target_index(target: &str, prefix: &str, suffix: &str) -> CoreResult<usize> {
    let value = target
        .strip_prefix(prefix)
        .and_then(|value| value.strip_suffix(suffix))
        .ok_or_else(invalid_durable_patch)?;
    parse_canonical_index(value)
}

fn object_string(value: &Value, key: &str, expected_fields: usize) -> CoreResult<String> {
    let object = value.as_object().ok_or_else(invalid_durable_patch)?;
    if object.len() != expected_fields {
        return Err(invalid_durable_patch());
    }
    let text = object
        .get(key)
        .and_then(Value::as_str)
        .ok_or_else(invalid_durable_patch)?;
    bounded_semantic_text(text.to_owned(), key)
}

fn is_canonical_digest(value: &str) -> bool {
    value.len() == 64
        && value
            .bytes()
            .all(|byte| byte.is_ascii_digit() || (b'a'..=b'f').contains(&byte))
}

fn durable_wire_error(source: litchi_core::PatchError) -> CoreError {
    let message = format!("invalid ODT durable patch: {source}");
    drop(source);
    CoreError::InvalidFormat(message)
}

fn invalid_durable_patch() -> CoreError {
    CoreError::InvalidFormat("invalid ODT durable patch vocabulary".to_string())
}

fn bounded_semantic_text(value: String, field: &str) -> CoreResult<String> {
    if value.len() > MAX_SEMANTIC_TEXT_BYTES || value.chars().any(|character| character == '\0') {
        return Err(CoreError::InvalidFormat(format!(
            "ODT {field} exceeds semantic patch bounds"
        )));
    }
    Ok(value)
}

/// Transfer operations splice authenticated source bytes into the original
/// content.xml. Any additional mutation may regenerate that XML and alter
/// CDATA, entity, namespace-prefix, or formatting spelling, so transfers are
/// admitted only as an isolated operation (a batch remains one operation).
fn transfer_operations_are_isolated(operations: &[Operation]) -> bool {
    let mut transfer_count = 0usize;
    let mut has_non_transfer = false;
    for operation in operations {
        match operation {
            Operation::Noop => {},
            Operation::TransferPlainParagraphs(_) => {
                if has_non_transfer {
                    return false;
                }
                transfer_count = transfer_count.saturating_add(1);
                if transfer_count > 1 {
                    return false;
                }
            },
            _ => {
                has_non_transfer = true;
                if transfer_count > 0 {
                    return false;
                }
            },
        }
    }
    true
}

fn operation_effects(operations: &[Operation]) -> (Vec<String>, Vec<String>) {
    const PARAGRAPH_TRANSFER_GLOBAL_EFFECT: &str = "/package/paragraph-transfer/global";
    let mut reads = Vec::new();
    let mut writes = Vec::new();
    for operation in operations {
        match operation {
            Operation::Noop => {},
            Operation::TransferPlainParagraphs(_) => {
                writes.push(PARAGRAPH_TRANSFER_GLOBAL_EFFECT.to_string());
            },
            _ => {
                // Transfer operations authenticate the exact destination
                // package before splicing source bytes. Any other mutation
                // may regenerate content.xml or alter package dependencies,
                // so every non-noop operation shares one conservative read
                // facet with transfers.
                reads.push(PARAGRAPH_TRANSFER_GLOBAL_EFFECT.to_string());
            },
        }
        match operation {
            Operation::Noop => {},
            // A structural document verb may rewrite any part.
            Operation::Document { scope, .. } => writes.push(scope.to_string()),
            Operation::ReplaceParagraphAt { .. } => writes.push("/package".to_string()),
            Operation::Body { .. } => writes.push("/body".to_string()),
            Operation::Annotation(_) => writes.push("/body/annotations".to_string()),
            Operation::InsertParagraph { index, .. } | Operation::RemoveParagraph { index } => {
                writes.push("/body/paragraphs/order".to_string());
                writes.push(format!("/body/paragraphs/{index}/content"));
            },
            Operation::MovePlainParagraph { from, to } => {
                writes.push("/body/paragraphs/order".to_string());
                for index in (*from).min(*to)..=(*from).max(*to) {
                    writes.push(format!("/body/paragraphs/{index}/content"));
                }
            },
            Operation::TransferPlainParagraphs(_) => {},
            Operation::ReplaceParagraph { index, .. } => {
                append_paragraph_index_point_effects(&mut reads, *index);
                writes.push(format!("/body/paragraphs/{index}/content"));
            },
            Operation::AppendRun { paragraph, .. }
            | Operation::AppendHyperlink { paragraph, .. }
            | Operation::AppendLineBreak { index: paragraph } => {
                append_paragraph_index_point_effects(&mut reads, *paragraph);
                writes.push(format!("/body/paragraphs/{paragraph}/content"));
            },
            Operation::InsertNote { paragraph, .. } => {
                append_paragraph_index_point_effects(&mut reads, *paragraph);
                writes.push(format!("/body/paragraphs/{paragraph}/content"));
                writes.push("/body/notes/order".to_string());
            },
            Operation::ReplaceNote { index, .. } | Operation::RemoveNote { index } => {
                writes.push(format!("/body/notes/{index}"));
            },
            Operation::InsertRubyAnnotation { paragraph, .. } => {
                append_paragraph_index_point_effects(&mut reads, *paragraph);
                writes.push(format!("/body/paragraphs/{paragraph}/content"));
                writes.push("/body/ruby/order".to_string());
            },
            Operation::ReplaceRubyAnnotation { index, .. }
            | Operation::RemoveRubyAnnotation { index } => {
                writes.push(format!("/body/ruby/{index}"));
            },
            Operation::InsertDynamicTextField { paragraph, .. } => {
                append_paragraph_index_point_effects(&mut reads, *paragraph);
                writes.push(format!("/body/paragraphs/{paragraph}/content"));
            },
            Operation::ReplaceDynamicTextField { index, .. }
            | Operation::RemoveDynamicTextField { index } => {
                writes.push(format!("/body/fields/{index}"));
            },
            Operation::SetRubyStyle { style } => {
                writes.push(format!("/styles/ruby/{}", style.name));
            },
            Operation::RemoveRubyStyle { name } => {
                writes.push(format!("/styles/ruby/{name}"));
            },
            Operation::SetTrackedChangePolicy { .. } => {
                writes.push("/body/tracked-changes/policy".to_string());
            },
            Operation::RemoveTrackedChange { id } => {
                writes.push(format!("/body/tracked-changes/{id}"));
            },
            Operation::AddRdfGraph { .. } => writes.push("/package/rdf/order".to_string()),
            Operation::ReplaceRdfGraph { path, .. } | Operation::RemoveRdfGraph { path } => {
                writes.push(format!("/package/rdf/{path}"));
            },
            Operation::SetProtection { .. } => {
                writes.push("/package/protection".to_string());
            },
            Operation::AddRdfTriple { path, .. } => {
                writes.push(format!("/package/rdf/{path}/triples/order"));
            },
            Operation::ReplaceRdfTriple { path, index, .. }
            | Operation::RemoveRdfTriple { path, index } => {
                writes.push(format!("/package/rdf/{path}/triples/{index}"));
            },
            Operation::MoveRdfTriple { path, .. } => {
                writes.push(format!("/package/rdf/{path}/triples/order"));
            },
            Operation::AddForm { group_index, .. } => {
                writes.push(format!("/body/form-groups/{group_index}/forms/order"));
            },
            Operation::AddNestedForm { parent_form, .. } => {
                writes.push(format!("/body/forms/{parent_form}/forms/order"));
            },
            Operation::AddFormFragment {
                group_index,
                parent_form,
                ..
            } => {
                if let Some(parent_form) = parent_form {
                    writes.push(format!("/body/forms/{parent_form}/forms/order"));
                } else {
                    writes.push(format!("/body/form-groups/{group_index}/forms/order"));
                }
            },
            Operation::AddFormControl { form_index, .. }
            | Operation::AddFormControlFragment { form_index, .. } => {
                writes.push(format!("/body/forms/{form_index}/controls/order"));
            },
            Operation::ReplaceFormControl { index, .. }
            | Operation::ReplaceFormControlFragment { index, .. }
            | Operation::RemoveFormControl { index } => {
                writes.push(format!("/body/form-controls/{index}"));
            },
            Operation::MoveFormControl { .. } => {
                writes.push("/body/form-controls/order".to_string());
            },
            Operation::ReplaceForm { index, .. }
            | Operation::ReplaceFormFragment { index, .. }
            | Operation::RemoveForm { index } => {
                writes.push(format!("/body/forms/{index}"));
            },
            Operation::MoveForm { .. } => {
                writes.push("/body/forms/order".to_string());
            },
            Operation::AddScriptResource { .. } => {
                writes.push("/package/scripts/order".to_string());
            },
            Operation::ReplaceScriptResource { path, .. }
            | Operation::RemoveScriptResource { path } => {
                writes.push(format!("/package/scripts/{path}"));
            },
            Operation::AddEmbeddedChart { .. }
            | Operation::AddEmbeddedChartWithStorage { .. }
            | Operation::AddEmbeddedChartContent { .. } => {
                writes.push("/package/charts/order".to_string());
            },
            Operation::ReplaceEmbeddedChart { index, .. }
            | Operation::ReplaceEmbeddedChartContent { index, .. }
            | Operation::RemoveEmbeddedChart { index } => {
                writes.push(format!("/package/charts/{index}"));
            },
            Operation::AddEmbeddedResource { .. } => {
                writes.push("/package/embedded/order".to_string());
            },
            Operation::EmbeddedResourceBatch { changes } => {
                for change in changes {
                    match change {
                        crate::package::embedded::EmbeddedResourceChange::Add(_) => {
                            writes.push("/package/embedded/order".to_string());
                        },
                        crate::package::embedded::EmbeddedResourceChange::Replace {
                            selector,
                            ..
                        } => match selector {
                            crate::package::embedded::EmbeddedResourceSelector::Object(
                                position,
                            ) => {
                                writes
                                    .push(format!("/package/embedded/objects/{}", position.get()));
                            },
                            crate::package::embedded::EmbeddedResourceSelector::Image(position) => {
                                writes.push(format!("/package/embedded/images/{}", position.get()));
                            },
                        },
                        crate::package::embedded::EmbeddedResourceChange::Remove(selector) => {
                            match selector {
                                crate::package::embedded::EmbeddedResourceSelector::Object(
                                    position,
                                ) => {
                                    writes.push(format!(
                                        "/package/embedded/objects/{}",
                                        position.get()
                                    ));
                                },
                                crate::package::embedded::EmbeddedResourceSelector::Image(
                                    position,
                                ) => {
                                    writes.push(format!(
                                        "/package/embedded/images/{}",
                                        position.get()
                                    ));
                                },
                            }
                        },
                    }
                }
            },
            Operation::GarbageCollectEmbeddedResources { candidates } => {
                for candidate in candidates {
                    writes.push(format!("/package/embedded/gc/{}", candidate.path()));
                }
            },
            Operation::ReplaceEmbeddedObject { index, .. }
            | Operation::RemoveEmbeddedObject { index } => {
                writes.push(format!("/package/embedded/objects/{index}"));
            },
            Operation::ReplaceEmbeddedImage { index, .. }
            | Operation::RemoveEmbeddedImage { index } => {
                writes.push(format!("/package/embedded/images/{index}"));
            },
            Operation::MoveEmbeddedObject { .. } => {
                writes.push("/package/embedded/objects/order".to_string());
            },
            Operation::MoveEmbeddedImage { .. } => {
                writes.push("/package/embedded/images/order".to_string());
            },
            Operation::RestoreSnapshot => writes.push("/package".to_string()),
        }
    }
    (reads, writes)
}

// Keep ordinary paragraph selector effects bounded while retaining the
// existing format-owned composition semantics. Transfer isolation itself is
// represented by the single package-wide effect above.
const PARAGRAPH_INDEX_BITS: usize = 9;
const PARAGRAPH_INDEX_LIMIT: usize = (1 << PARAGRAPH_INDEX_BITS) - 1;
const PARAGRAPH_INDEX_OVERFLOW_EFFECT: &str = "/body/paragraphs/index-shift/overflow";

fn append_paragraph_index_point_effects(reads: &mut Vec<String>, index: usize) {
    if index > PARAGRAPH_INDEX_LIMIT {
        reads.push(PARAGRAPH_INDEX_OVERFLOW_EFFECT.to_string());
        return;
    }

    for depth in 0..=PARAGRAPH_INDEX_BITS {
        let prefix = if depth == 0 {
            0
        } else {
            index >> (PARAGRAPH_INDEX_BITS - depth)
        };
        reads.push(format!("/body/paragraphs/index-shift/{depth}/{prefix}"));
    }
}

fn envelope_kind(snapshot: &Package) -> CoreResult<EnvelopeKind> {
    let package = envelope_package(snapshot)?;
    let archive = package.package()?;
    if archive
        .manifest()
        .entries
        .values()
        .any(|entry| entry.encryption.is_some())
    {
        return Ok(EnvelopeKind::Encrypted);
    }
    if archive.has_file("META-INF/documentsignatures.xml")
        || archive.has_file("META-INF/macrosignatures.xml")
    {
        return Ok(EnvelopeKind::Signed);
    }
    Ok(EnvelopeKind::Plain)
}

fn envelope_package(snapshot: &Package) -> CoreResult<crate::core::OwnedPackage> {
    ensure_package_size(snapshot.as_bytes().len(), "ODT transaction package")?;
    Ok(snapshot.package.clone())
}

fn copy_bytes(source: &[u8]) -> CoreResult<Vec<u8>> {
    ensure_package_size(source.len(), "ODT transaction package")?;
    let mut bytes = Vec::new();
    bytes
        .try_reserve_exact(source.len())
        .map_err(|allocation_error| CoreError::Allocation {
            resource: "ODT transaction package",
            source: allocation_error,
        })?;
    bytes.extend_from_slice(source);
    Ok(bytes)
}

fn ensure_package_size(size: usize, scope: &str) -> CoreResult<()> {
    if size > MAX_PACKAGE_BYTES {
        return Err(CoreError::InvalidFormat(format!(
            "{scope} exceeds the {MAX_PACKAGE_BYTES}-byte package limit"
        )));
    }
    Ok(())
}

fn resolve_paragraph(document: &Document, selector: &ParagraphSelector) -> CoreResult<usize> {
    let paragraphs = document.paragraphs()?;
    match selector {
        ParagraphSelector::Position(position) if position.get() < paragraphs.len() => {
            Ok(position.get())
        },
        ParagraphSelector::Position(position) => Err(CoreError::InvalidFormat(format!(
            "paragraph selector position {} is out of bounds (found {})",
            position.get(),
            paragraphs.len()
        ))),
        ParagraphSelector::Index(index) if *index < paragraphs.len() => Ok(*index),
        ParagraphSelector::Index(index) => Err(CoreError::InvalidFormat(format!(
            "paragraph selector index {index} is out of bounds (found {})",
            paragraphs.len()
        ))),
        ParagraphSelector::ExactText(text) => {
            let mut selected = None;
            for (index, paragraph) in paragraphs.into_iter().enumerate() {
                if paragraph.text()? == *text {
                    if selected.replace(index).is_some() {
                        return Err(CoreError::InvalidFormat(
                            "paragraph text selector is ambiguous".to_string(),
                        ));
                    }
                }
            }
            selected.ok_or_else(|| {
                CoreError::InvalidFormat("paragraph text selector did not match".to_string())
            })
        },
    }
}

fn audit_changed_xml_is_compact(
    source: &crate::core::OwnedPackage,
    candidate: &crate::core::OwnedPackage,
) -> CoreResult<()> {
    let source_archive = source.package()?;
    let archive = candidate.package()?;
    for path in archive.files()? {
        let xml_media_type = archive
            .manifest()
            .entries
            .get(&path)
            .is_some_and(|entry| entry.media_type.contains("xml"));
        if path.ends_with(".xml") || path.ends_with(".rdf") || xml_media_type {
            let xml = candidate.get_file(&path)?;
            if source_archive.has_file(&path) && source.get_file(&path)? == xml {
                continue;
            }
            if path == crate::constants::ODF_CONTENT {
                let candidate_content = std::str::from_utf8(&xml).map_err(|error| {
                    CoreError::InvalidFormat(format!(
                        "changed content.xml is not valid UTF-8: {error}"
                    ))
                })?;
                if litchi_odf_common::package::content_splice_publication(
                    &source,
                    candidate_content,
                )
                .is_ok()
                {
                    continue;
                }
            }
            let limits = litchi_odf_common::compact_xml::Limits::new(MAX_PACKAGE_BYTES, 4_096)
                .map_err(CoreError::from)?;
            let validation_xml = numeric_reference_projection(&xml)?;
            litchi_odf_common::compact_xml::validate(&validation_xml, limits).map_err(
                |source| {
                    CoreError::InvalidFormat(format!(
                        "XML publication rejected for '{path}': {source}"
                    ))
                },
            )?;
        }
    }
    Ok(())
}

fn numeric_reference_projection(xml: &[u8]) -> CoreResult<Vec<u8>> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(xml.len())
        .map_err(|source| CoreError::Allocation {
            resource: "ODT compact XML numeric-reference audit",
            source,
        })?;
    let mut cursor = 0usize;
    while cursor < xml.len() {
        if xml[cursor..].starts_with(b"&#") {
            let relative_end = xml[cursor + 2..]
                .iter()
                .position(|byte| *byte == b';')
                .ok_or_else(|| {
                    CoreError::InvalidFormat(
                        "ODT authored XML contains an unterminated numeric reference".to_string(),
                    )
                })?;
            let end = cursor
                .checked_add(2)
                .and_then(|value| value.checked_add(relative_end))
                .ok_or_else(invalid_durable_patch)?;
            let digits = &xml[cursor + 2..end];
            let (radix, digits) = match digits.split_first() {
                Some((b'x', digits)) => (16, digits),
                Some(_) => (10, digits),
                None => return Err(invalid_numeric_reference()),
            };
            if digits.is_empty()
                || digits.len() > 8
                || !digits.iter().all(|byte| match radix {
                    16 => byte.is_ascii_hexdigit(),
                    _ => byte.is_ascii_digit(),
                })
            {
                return Err(invalid_numeric_reference());
            }
            let digits =
                std::str::from_utf8(digits).map_err(|_error| invalid_numeric_reference())?;
            let scalar =
                u32::from_str_radix(digits, radix).map_err(|_error| invalid_numeric_reference())?;
            if !is_xml_scalar(scalar) {
                return Err(invalid_numeric_reference());
            }
            // The shared compactness checker intentionally accepts only
            // predefined named references. This sentinel preserves structure
            // after the numeric reference has been validated here.
            output.push(b'x');
            cursor = end.saturating_add(1);
        } else {
            output.push(xml[cursor]);
            cursor = cursor.saturating_add(1);
        }
    }
    Ok(output)
}

fn is_xml_scalar(value: u32) -> bool {
    matches!(
        value,
        0x9 | 0xa | 0xd | 0x20..=0xd7ff | 0xe000..=0xfffd | 0x10000..=0x10ffff
    )
}

fn invalid_numeric_reference() -> CoreError {
    CoreError::InvalidFormat("ODT authored XML contains an invalid numeric reference".to_string())
}

fn ensure_editable_envelope(snapshot: &Package) -> CoreResult<()> {
    match envelope_kind(snapshot)? {
        EnvelopeKind::Encrypted => Err(CoreError::Refused(litchi_core::edit::Refusal::new(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            "odt.transaction",
            "packaged ODT transactions preserve encrypted snapshots only as exact no-ops",
        ))),
        EnvelopeKind::Signed => Err(CoreError::Refused(litchi_core::edit::Refusal::new(
            litchi_core::edit::RefusalKind::Protected,
            "odt.transaction",
            "packaged ODT transactions preserve signed snapshots only as exact no-ops",
        ))),
        EnvelopeKind::Plain => Ok(()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn snapshot_from_document_shares_exact_package_allocation() -> CoreResult<()> {
        let mut mutable = MutableDocument::new();
        mutable.add_paragraph("shared snapshot")?;
        let document = Document::from_bytes(mutable.to_bytes()?)?;
        let package_bytes = document.transaction_package().shared_bytes();

        let snapshot = Package::from_document(&document)?;

        assert!(Arc::ptr_eq(&snapshot.bytes, &package_bytes));
        assert_eq!(
            snapshot.prepared_index_identity(),
            document.prepared_index_identity()
        );
        assert_eq!(snapshot.as_bytes(), document.original_bytes());
        Ok(())
    }

    #[test]
    fn changed_final_document_handoff_shares_bytes_and_reopens_independently() -> CoreResult<()> {
        let mut source_document = MutableDocument::new();
        source_document.add_paragraph("before")?;
        let source = Package::from_vec(source_document.to_bytes()?)?;

        let mut changed_document = MutableDocument::new();
        changed_document.add_paragraph("after")?;
        let changed_document = Document::from_bytes(changed_document.to_bytes()?)?;
        let changed_bytes = changed_document.transaction_package().shared_bytes();
        let copied_and_reparsed =
            Package::from_vec(copy_bytes(changed_document.original_bytes())?)?;

        let snapshot = snapshot_from_final_document(&source, &changed_document)?;

        assert!(Arc::ptr_eq(&snapshot.bytes, &changed_bytes));
        assert_eq!(snapshot.as_bytes(), copied_and_reparsed.as_bytes());
        assert_ne!(snapshot.as_bytes(), source.as_bytes());
        assert_ne!(
            snapshot.prepared_index_identity(),
            source.prepared_index_identity()
        );
        assert_eq!(snapshot.document()?.text()?, "after");
        Ok(())
    }

    #[test]
    fn direct_snapshot_and_reopened_document_share_exact_package_allocation() -> CoreResult<()> {
        let mut mutable = MutableDocument::new();
        mutable.add_paragraph("shared direct snapshot")?;
        let bytes = mutable.to_bytes()?;
        let source_pointer = bytes.as_ptr();

        let snapshot = Package::from_vec(bytes)?;
        let document = snapshot.document()?;
        let document_bytes = document.transaction_package().shared_bytes();

        assert_eq!(snapshot.as_bytes().as_ptr(), source_pointer);
        assert!(Arc::ptr_eq(&snapshot.bytes, &document_bytes));
        assert_eq!(
            snapshot.prepared_index_identity(),
            document.prepared_index_identity()
        );
        assert_eq!(snapshot.as_bytes(), document.original_bytes());
        Ok(())
    }

    #[test]
    fn repeated_snapshot_reopens_reuse_the_validated_package_index() -> CoreResult<()> {
        let mut mutable = MutableDocument::new();
        mutable.add_paragraph("reused package index")?;
        let snapshot = Package::from_vec(mutable.to_bytes()?)?;

        let first = snapshot.document()?;
        let second = snapshot.document()?;

        assert_eq!(
            first.prepared_index_identity(),
            snapshot.prepared_index_identity()
        );
        assert_eq!(
            second.prepared_index_identity(),
            snapshot.prepared_index_identity()
        );
        assert_eq!(
            first.prepared_index_identity(),
            second.prepared_index_identity()
        );
        Ok(())
    }

    #[test]
    fn envelope_classification_shares_the_snapshot_package_allocation() -> CoreResult<()> {
        let mut mutable = MutableDocument::new();
        mutable.add_paragraph("shared envelope classification")?;
        let snapshot = Package::from_vec(mutable.to_bytes()?)?;

        let package = envelope_package(&snapshot)?;

        assert!(Arc::ptr_eq(&snapshot.bytes, &package.shared_bytes()));
        assert_eq!(
            snapshot.prepared_index_identity(),
            package.prepared_index_identity()
        );
        assert_eq!(envelope_kind(&snapshot)?, EnvelopeKind::Plain);
        Ok(())
    }

    #[test]
    fn exact_noop_commit_shares_bytes_and_package_index() -> CoreResult<()> {
        let mut mutable = MutableDocument::new();
        mutable.add_paragraph("exact no-op")?;
        let snapshot = Package::from_vec(mutable.to_bytes()?)?;
        let commit = snapshot.edit().commit()?;

        assert!(Arc::ptr_eq(&snapshot.bytes, &commit.package().bytes));
        assert_eq!(
            snapshot.prepared_index_identity(),
            commit.package().prepared_index_identity()
        );
        Ok(())
    }

    #[test]
    fn compact_audit_shares_the_validated_predecessor_package() -> CoreResult<()> {
        let mut mutable = MutableDocument::new();
        mutable.add_paragraph("before compact audit")?;
        let source = Document::from_bytes(mutable.to_bytes()?)?;
        let source_bytes = source.transaction_package().shared_bytes();
        let predecessor = source.transaction_package().clone();

        assert!(Arc::ptr_eq(&source_bytes, &predecessor.shared_bytes()));

        let mut mutable = MutableDocument::from_document(source)?;
        mutable.replace_semantic_paragraph(0, "after compact audit")?;
        let candidate = Document::from_bytes(mutable.to_bytes_content_only()?)?;

        audit_changed_xml_is_compact(&predecessor, candidate.transaction_package())?;
        assert!(Arc::ptr_eq(&source_bytes, &predecessor.shared_bytes()));
        Ok(())
    }
}
