//! The canonical primary transaction for an immutable PPT [`Package`].
//!
//! The package edit is an adapter around the established, lossless
//! [`crate::slide_order`] owner.  The native transaction remains private to
//! this module: callers get one stable `Edit`/`Patch`/`Commit` vocabulary and
//! an immutable package is returned by every publication.  Each staged call
//! first runs against a clone of the native transaction.  That extra clone is
//! deliberate.  A few native operations perform validation after touching
//! their working document; publishing the candidate only after the complete
//! call succeeds keeps the canonical transaction failure-atomic.

mod connector;
pub(crate) mod slides;
pub use slides::PictureSource;

#[doc(hidden)]
pub use crate::slide_order::navigation::SlideRemovals;

use super::{Error as PackageError, OpenOptions, Package};
pub use crate::document_structure::CustomTableStylesPlacement;
pub use crate::external_media::Playback;
use crate::slide_order;
pub use crate::slide_order::{
    NewSlide, ShapeTextReplacement, SlideAdvance, SlideTransitionVisual, TransferPlan,
};
pub use crate::text_edit::Target;
pub use litchi_core::Position;
use litchi_core::SourceVersion;
use std::fmt;

/// The finite operation dimension of the primary PPT edit.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum LimitKind {
    /// Number of successful staged edit operations.
    Operations,
}

/// The default and hard bound for one primary PPT edit.
///
/// 16384 (it was 4096).
pub const DEFAULT_MAX_OPERATIONS: usize = 16384;
/// The maximum operation budget accepted by [`EditOptions`].
pub const MAX_OPERATIONS: usize = DEFAULT_MAX_OPERATIONS;

/// Checked bounds for a primary PPT edit.
///
/// The fields remain private so an edit can never be constructed with an
/// unchecked budget.  The default is also the hard bound: callers may choose
/// a stricter budget, but cannot widen the finite safety policy.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct EditOptions {
    max_operations: usize,
}

impl fmt::Debug for EditOptions {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("EditOptions")
            .field("max_operations", &self.max_operations)
            .finish()
    }
}

impl Default for EditOptions {
    fn default() -> Self {
        Self::new()
    }
}

impl EditOptions {
    /// Construct the checked default profile.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            max_operations: DEFAULT_MAX_OPERATIONS,
        }
    }

    /// Select a stricter finite operation budget.
    ///
    /// # Errors
    ///
    /// Returns [`Error::InvalidLimit`] for zero or a value above the hard
    /// bound.
    pub fn max_operations(mut self, value: usize) -> Result<Self> {
        if value == 0 || value > MAX_OPERATIONS {
            return Err(Error::InvalidLimit {
                kind: LimitKind::Operations,
                value,
                maximum: MAX_OPERATIONS,
            });
        }
        self.max_operations = value;
        Ok(self)
    }

    /// Return the selected operation budget.
    #[must_use]
    pub const fn max_operations_value(&self) -> usize {
        self.max_operations
    }
}

/// Typed errors returned by the canonical PPT primary transaction.
#[non_exhaustive]
pub enum Error {
    /// The immutable package rejected an ingress, publication, or freshness
    /// check.
    Package(PackageError),
    /// The established native PPT owner rejected a semantic operation.
    Native(slide_order::Error),
    /// A requested edit budget was outside its checked range.
    InvalidLimit {
        /// Dimension whose value was invalid.
        kind: LimitKind,
        /// Supplied value.
        value: usize,
        /// Hard maximum permitted for this dimension.
        maximum: usize,
    },
    /// A successful call would exceed the selected edit budget.
    Limit {
        /// Dimension whose bound was exceeded.
        kind: LimitKind,
        /// Number that would be retained after the call.
        observed: usize,
        /// Configured maximum.
        maximum: usize,
    },
    /// A patch's exact source image does not match the receiving package.
    PatchConflict,
    /// A changed write would invalidate the package signature.
    Signed,
    /// A durable patch could not be built within the selected bounds.
    Durable(litchi_core::patch::PatchError),
}

impl From<PackageError> for Error {
    fn from(error: PackageError) -> Self {
        Self::Package(error)
    }
}

impl From<slide_order::Error> for Error {
    fn from(error: slide_order::Error) -> Self {
        match error {
            slide_order::Error::Refused(slide_order::Refusal::Signed) => Self::Signed,
            // A transfer plan made against another receiving artifact is a
            // patch for another base.
            slide_order::Error::Refused(slide_order::Refusal::TransferTargetMismatch) => {
                Self::PatchConflict
            },
            error => Self::Native(error),
        }
    }
}

impl fmt::Debug for Error {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        // Leaf errors contain parser-owned strings.  Keep this public
        // wrapper content-free while retaining the typed leaf in `source()`.
        match self {
            Self::Package(_) => formatter.write_str("Error::Package(..)"),
            Self::Native(_) => formatter.write_str("Error::Native(..)"),
            Self::InvalidLimit {
                kind,
                value,
                maximum,
            } => formatter
                .debug_struct("Error::InvalidLimit")
                .field("kind", kind)
                .field("value", value)
                .field("maximum", maximum)
                .finish(),
            Self::Limit {
                kind,
                observed,
                maximum,
            } => formatter
                .debug_struct("Error::Limit")
                .field("kind", kind)
                .field("observed", observed)
                .field("maximum", maximum)
                .finish(),
            Self::PatchConflict => formatter.write_str("Error::PatchConflict"),
            Self::Signed => formatter.write_str("Error::Signed"),
            Self::Durable(_) => formatter.write_str("Error::Durable(..)"),
        }
    }
}

impl fmt::Display for Error {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Signed => {
                formatter.write_str("changed PPT writes require explicit signature removal")
            },
            Self::Package(_) => formatter.write_str("PPT package operation failed"),
            Self::Native(slide_order::Error::Refused(
                slide_order::Refusal::UnsupportedElement {
                    element: "drawing" | "theme",
                    reason,
                },
            )) => formatter.write_str(reason),
            Self::Native(slide_order::Error::Refused(
                reason @ (slide_order::Refusal::SlideLink { .. }
                | slide_order::Refusal::DanglingOrdinal { .. }
                | slide_order::Refusal::SlideRange { .. }),
            )) => reason.fmt(formatter),
            Self::Native(_) => formatter.write_str("PPT native edit operation failed"),
            Self::InvalidLimit {
                kind,
                value,
                maximum,
            } => write!(
                formatter,
                "invalid PPT edit limit for {kind:?}: {value} (maximum {maximum})"
            ),
            Self::Limit {
                kind,
                observed,
                maximum,
            } => write!(
                formatter,
                "PPT edit limit for {kind:?}: {observed} exceeds {maximum}"
            ),
            Self::PatchConflict => formatter.write_str(
                "PPT package patch source does not match the exact package receiving it",
            ),
            Self::Durable(_) => formatter.write_str("PPT durable patch conversion failed"),
        }
    }
}

impl std::error::Error for Error {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Package(error) => Some(error),
            Self::Native(error) => Some(error),
            Self::Durable(error) => Some(error),
            Self::InvalidLimit { .. } | Self::Limit { .. } | Self::PatchConflict | Self::Signed => {
                None
            },
        }
    }
}

impl Error {
    /// Return the limit dimension, if this is a limit failure.
    #[must_use]
    pub const fn limit_kind(&self) -> Option<LimitKind> {
        match self {
            Self::InvalidLimit { kind, .. } | Self::Limit { kind, .. } => Some(*kind),
            Self::Package(_)
            | Self::Native(_)
            | Self::PatchConflict
            | Self::Signed
            | Self::Durable(_) => None,
        }
    }

    /// Return the observed and maximum values, if this is a limit failure.
    #[must_use]
    pub const fn limit_values(&self) -> Option<(usize, usize)> {
        match self {
            Self::InvalidLimit { value, maximum, .. }
            | Self::Limit {
                observed: value,
                maximum,
                ..
            } => Some((*value, *maximum)),
            Self::Package(_)
            | Self::Native(_)
            | Self::PatchConflict
            | Self::Signed
            | Self::Durable(_) => None,
        }
    }
}

/// Result type for the canonical PPT primary transaction.
pub type Result<T> = std::result::Result<T, Error>;

/// Content-free facts about one primary PPT publication.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Diagnostics {
    changed: bool,
    operation_count: usize,
}

impl Diagnostics {
    fn new(changed: bool, operation_count: usize) -> Self {
        Self {
            changed,
            operation_count,
        }
    }

    /// Whether exact package bytes changed.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }

    /// Number of accepted operation inputs, including exact no-ops.
    /// Each item in a text batch counts separately; failed calls charge nothing.
    #[must_use]
    pub const fn operation_count(self) -> usize {
        self.operation_count
    }
}

/// Exact, reversible primary PPT package patch.
#[derive(Clone)]
pub struct Patch {
    inner: slide_order::Patch,
    operation_count: usize,
    /// Built by a durable replay: exact bytes, no semantic operations.
    replayed: bool,
    animation_warnings: Box<[String]>,
    attachment_notice: Option<&'static str>,
}

impl fmt::Debug for Patch {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Patch")
            .field("before_bytes", &self.before().len())
            .field("after_bytes", &self.after().len())
            .field("operation_count", &self.operation_count)
            .field("is_noop", &self.is_noop())
            .finish()
    }
}

impl Patch {
    fn from_native(inner: slide_order::Patch, operation_count: usize) -> Self {
        Self {
            inner,
            operation_count,
            replayed: false,
            animation_warnings: Box::default(),
            attachment_notice: None,
        }
    }

    /// A note about an unchanged preview after replacing an attachment.
    #[must_use]
    pub fn attachment_notice(&self) -> Option<&'static str> {
        self.attachment_notice
    }

    /// Warnings for deleted animation targets and changes to slide
    /// navigation. These messages are not part of the undo data.
    #[must_use]
    pub fn animation_warnings(&self) -> &[String] {
        &self.animation_warnings
    }

    /// Whether exact package bytes are identical.
    #[must_use]
    pub fn is_noop(&self) -> bool {
        self.inner.is_empty()
    }

    /// Exact source artifact required before application.
    #[must_use]
    pub fn before(&self) -> &[u8] {
        self.inner.before()
    }

    /// Exact target artifact produced by application.
    #[must_use]
    pub fn after(&self) -> &[u8] {
        self.inner.after()
    }

    /// Number of accepted operation inputs retained by this patch.
    #[must_use]
    pub const fn operation_count(&self) -> usize {
        self.operation_count
    }

    /// Return the exact inverse patch.
    #[must_use]
    pub fn inverse(&self) -> Self {
        Self {
            inner: self.inner.inverse(),
            operation_count: self.operation_count,
            replayed: self.replayed,
            animation_warnings: Box::default(),
            attachment_notice: None,
        }
    }

    /// Convert this patch to the shared durable patch envelope
    /// (`litchi_core::patch`), replayed by [`Package::apply_durable`].
    ///
    /// Structural operations bind zero-based positions to the exact source
    /// artifact and slide order. The inverse also carries the original
    /// contents of every record the edit changed, under its native persist
    /// identifier. On a presentation that still has all of those records as
    /// the edit left them, the undo restores the originals together.
    /// Otherwise it replays the operations one by one. The undo of a text
    /// change in a file that also holds a PowerPoint 95 presentation restores
    /// the text, but not the streams of that older presentation.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Durable`] if the patch exceeds `limits` or cannot
    /// represent a structural restoration. A changed patch produced by a
    /// durable replay and a patch adding a notes object require in-memory
    /// undo and return [`slide_order::Refusal::UnsupportedPatch`].
    pub fn to_durable(
        &self,
        limits: litchi_core::patch::PatchLimits,
    ) -> Result<litchi_core::patch::Patch<litchi_core::patch::Reversible>> {
        if self.inner.changes_persist_membership() {
            return Err(Error::Native(slide_order::Error::Refused(
                slide_order::Refusal::UnsupportedPatch {
                    reason: "an inserted notes object needs the in-memory reversible patch",
                },
            )));
        }
        if self.replayed && !self.is_noop() {
            return Err(Error::Native(slide_order::Error::Refused(
                slide_order::Refusal::UnsupportedPatch {
                    reason: "a replayed durable patch keeps no semantic operations",
                },
            )));
        }
        self.inner.to_durable(limits).map_err(Error::Durable)
    }

    /// Join an independently prepared patch over the same exact source.
    ///
    /// The two patches must commute. Each may hold slide moves, master
    /// reorders, custom table-style edits, `fNonOutlineData` changes and the
    /// formatting edits (shape and notes text, anchors, slide visibility,
    /// advance and visual transition, external media path and playback).
    /// Neither patch's slide-list positions (moved ranges, `fNonOutlineData`
    /// slides) may meet the other's moved positions, and no semantic target may
    /// be written by both. The joined patch stages both patches' formatting on
    /// the source, then `self`'s structure and `other`'s, in one commit, and
    /// counts the operations of both.
    ///
    /// # Errors
    ///
    /// [`Error::PatchConflict`] when the patches start from different
    /// packages; [`slide_order::Refusal::UnsupportedPatch`] (kind
    /// `UnsupportedOperation`) for slide insertions or removals, element
    /// record edits, an inverse patch with both formatting and structure,
    /// or positions that meet a moved range; and
    /// [`slide_order::Refusal::JoinConflict`] (kind `UnsupportedOperation`)
    /// for a target both patches write, such as two master reorders.
    pub fn join(&self, other: &Self) -> Result<Self> {
        if self.before() != other.before() {
            return Err(Error::PatchConflict);
        }
        if self.replayed || other.replayed {
            return Err(Error::Native(slide_order::Error::Refused(
                slide_order::Refusal::UnsupportedPatch {
                    reason: "a replayed durable patch keeps no semantic operations",
                },
            )));
        }
        let operation_count = self
            .operation_count
            .checked_add(other.operation_count)
            .ok_or(Error::Limit {
                kind: LimitKind::Operations,
                observed: usize::MAX,
                maximum: MAX_OPERATIONS,
            })?;
        let inner = self.inner.join(&other.inner)?;
        Ok(Self::from_native(inner, operation_count))
    }
}

/// One semantic target written by both patches of a [`ThreeWayPlan`].
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Conflict {
    target: String,
}

impl Conflict {
    /// Stable semantic target written by both patches, such as
    /// `slide-id:256/transition-visual` or `slide-list/position:1`.
    #[must_use]
    pub fn target(&self) -> &str {
        &self.target
    }
}

/// Read-only three-way plan of two patches made from one exact package.
///
/// It lists the semantic targets both patches write; a clean plan has none.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ThreeWayPlan {
    conflicts: Vec<Conflict>,
}

impl ThreeWayPlan {
    /// Whether the two patches write no common semantic target.
    #[must_use]
    pub fn is_clean(&self) -> bool {
        self.conflicts.is_empty()
    }

    /// The common semantic targets, sorted.
    #[must_use]
    pub fn conflicts(&self) -> &[Conflict] {
        &self.conflicts
    }
}

/// Successful immutable PPT primary publication.
#[derive(Clone)]
pub struct Commit {
    package: Package,
    patch: Patch,
    diagnostics: Diagnostics,
}

impl fmt::Debug for Commit {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Commit")
            .field("package", &self.package)
            .field("patch", &self.patch)
            .field("diagnostics", &self.diagnostics)
            .finish()
    }
}

impl Commit {
    /// Published immutable package.
    #[must_use]
    pub const fn package(&self) -> &Package {
        &self.package
    }

    /// Exact reversible patch.
    #[must_use]
    pub const fn patch(&self) -> &Patch {
        &self.patch
    }

    /// Content-free publication diagnostics.
    #[must_use]
    pub const fn diagnostics(&self) -> Diagnostics {
        self.diagnostics
    }

    /// Consume the commit into its package.
    #[must_use]
    pub fn into_package(self) -> Package {
        self.package
    }

    /// Consume the commit into its package and patch.
    #[must_use]
    pub fn into_parts(self) -> (Package, Patch) {
        (self.package, self.patch)
    }
}

/// Detached primary PPT edit backed by the checked native slide-order owner.
pub struct Edit {
    package: Package,
    inner: Option<slide_order::Transaction>,
    options: EditOptions,
    operation_count: usize,
    expected_source: SourceVersion,
}

impl fmt::Debug for Edit {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Edit")
            .field("package", &self.package)
            .field("options", &self.options)
            .field("operation_count", &self.operation_count)
            .finish_non_exhaustive()
    }
}

impl Edit {
    pub(crate) fn from_package_with_options(
        package: Package,
        options: EditOptions,
    ) -> Result<Self> {
        if package.is_encrypted() {
            return Err(Error::Package(PackageError::EncryptionPolicy));
        }
        let expected_source = package.source_version().map_err(Error::Package)?;
        Ok(Self {
            package,
            inner: None,
            options,
            operation_count: 0,
            expected_source,
        })
    }

    fn initialize_inner(&self) -> Result<slide_order::Transaction> {
        let bytes = self.package.to_encrypted_bytes().map_err(Error::Package)?;
        ensure_source_version(&self.package, self.expected_source)?;
        let snapshot = slide_order::Snapshot::from_package_with_options(
            &self.package,
            bytes.into(),
            open_options(&self.package),
        );
        ensure_source_version(&self.package, self.expected_source)?;
        let inner = snapshot?.start_edit(true);
        ensure_source_version(&self.package, self.expected_source)?;
        // The package's own projection was parsed from exactly these bytes;
        // target resolution reuses its parsed slides.
        Ok(inner?.with_opened_projection(self.package.presentation().map_err(Error::Package)?))
    }

    /// Immutable package that authorized this edit.
    #[must_use]
    pub const fn source(&self) -> &Package {
        &self.package
    }

    /// Selected checked edit profile.
    #[must_use]
    pub const fn options(&self) -> EditOptions {
        self.options
    }

    /// Number of accepted operation inputs, counting text batch items separately.
    #[must_use]
    pub const fn operation_count(&self) -> usize {
        self.operation_count
    }

    /// Move one slide to a final zero-based position.
    pub fn move_slide(&mut self, from: Position, destination: Position) -> Result<()> {
        self.stage(1, |inner| inner.move_slide(from, destination))
    }

    /// Remove one slide and its order-owned outline records.
    pub fn remove_slide(&mut self, position: Position) -> Result<()> {
        self.stage(1, |inner| inner.remove_slide(position))
    }

    /// Insert a blank slide at a projected position (`slide_count()`
    /// appends). It follows the master and color scheme of its preceding
    /// slide and receives a new drawing and shape-identifier cluster.
    pub fn insert_slide(&mut self, position: Position) -> Result<()> {
        self.stage(1, |inner| inner.insert_slide(position))
    }

    /// Copy a self-contained slide to a new zero-based insertion position.
    /// The copy has independent shape, drawing, slide and persist identifiers.
    ///
    /// # Errors
    ///
    /// Refuses unresolved master references, speaker notes, linked objects,
    /// media, pictures and unsupported animation or extension records.
    pub fn duplicate_slide(&mut self, from: Position, destination: Position) -> Result<()> {
        self.stage(1, |inner| inner.duplicate_slide(from, destination))
    }

    /// Insert a dependency-checked transfer plan at a projected position.
    pub fn insert_transfer(&mut self, position: Position, plan: &TransferPlan) -> Result<()> {
        let plan = plan.without_grid_spacing().map_err(Error::from)?;
        self.stage(1, |inner| inner.insert_transfer(position, &plan))
    }

    /// Replace a slide's outline or inline title, restoring a missing
    /// placeholder from the slide master. Line breaks become manual breaks.
    /// Outer whitespace is preserved.
    /// A title can use up to 65,534 bytes in a byte text atom or 32,767
    /// UTF-16 code units in a Unicode text atom.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous owners, protected text, and empty replacements.
    pub fn set_slide_title(&mut self, position: Position, value: &str) -> Result<()> {
        self.stage_with(1, true, |inner| inner.set_slide_title(position, value))
    }

    /// Set one existing shape's text.
    pub fn set_shape_text(&mut self, target: Target, value: impl Into<String>) -> Result<()> {
        self.stage_with(1, true, move |inner| {
            inner.set_shape_text(target, value.into())
        })
    }

    /// Set several existing shape texts atomically.
    pub fn set_shape_texts(&mut self, replacements: &[ShapeTextReplacement]) -> Result<usize> {
        let charge = replacements.len();
        self.stage_with(charge, true, |inner| inner.set_shape_texts(replacements))
    }

    /// Set shape texts from several bounded chunks as one atomic publication.
    ///
    /// Every chunk retains the 256-replacement contract of
    /// [`Self::set_shape_texts`]. The native owner admits at most 4096 chunks,
    /// including empty chunks, and at most 16384 replacements across the
    /// whole call. Targets must be globally distinct. The operation count charged
    /// to this primary edit is the aggregate replacement count, so a valid
    /// chunked call consumes the same finite operation budget as its flattened
    /// equivalent. Empty plans consume no operations.
    ///
    /// # Errors
    ///
    /// Returns the canonical operation-limit error before native work when
    /// the aggregate charge exceeds this edit's selected budget. Native
    /// chunk, replacement-byte, duplicate-target, encoding, dependency,
    /// signed-source, and publication refusals leave this edit unchanged.
    pub fn set_shape_text_chunks(&mut self, chunks: &[&[ShapeTextReplacement]]) -> Result<usize> {
        if chunks.len() > slide_order::MAX_SHAPE_TEXT_CHUNKS {
            ensure_source_version(&self.package, self.expected_source)?;
            return Err(Error::Package(PackageError::ResourceLimit(format!(
                "PPT shape-text chunk count {} exceeds limit {}",
                chunks.len(),
                slide_order::MAX_SHAPE_TEXT_CHUNKS
            ))));
        }
        let charge = chunks.iter().try_fold(0usize, |total, chunk| {
            total.checked_add(chunk.len()).ok_or_else(|| {
                Error::Package(PackageError::ResourceLimit(
                    "PPT shape-text aggregate operation count overflow".into(),
                ))
            })
        })?;
        self.stage_with(charge, true, |inner| inner.set_shape_text_chunks(chunks))
    }

    /// Attach a new speaker-notes page containing one line of text,
    /// up to 32,767 UTF-16 code units. Creates the notes master if absent.
    ///
    /// # Errors
    ///
    /// Requires a slide without notes, a unique native notes identifier
    /// and a representable text line. The in-memory
    /// patch is reversible. Durable export cannot insert notes objects.
    pub fn add_notes_page(&mut self, position: Position, text: &str) -> Result<()> {
        self.stage(1, |inner| inner.change_notes_page(position, Some(text)))
    }

    /// Detach a slide's speaker-notes page, retaining the original history.
    ///
    /// # Errors
    ///
    /// Refuses a missing page, ambiguous remaining ownership or a signed source.
    pub fn remove_notes_page(&mut self, position: Position) -> Result<()> {
        self.stage(1, |inner| inner.change_notes_page(position, None))
    }

    /// Set the speaker-notes text of the slide at a zero-based position.
    ///
    /// Replacements are limited to 65,534 encoded bytes (32,767 UTF-16 units
    /// for a Unicode text atom).
    /// The slide's notes page must hold exactly one body placeholder. Equal
    /// text is an exact no-op; a signed source refuses a changed text.
    pub fn set_notes_text(&mut self, position: Position, value: impl Into<String>) -> Result<()> {
        self.stage(1, move |inner| inner.set_notes_text(position, value.into()))
    }

    /// Move a top-level shape, picture, table or group to a zero-based
    /// back-to-front stacking position. Its complete drawing record moves
    /// with it. Shape ordinals can change after the move.
    ///
    /// # Errors
    ///
    /// Refuses missing or ambiguous owners and out-of-range destinations.
    pub fn set_shape_order(&mut self, target: Target, destination: Position) -> Result<()> {
        self.stage(1, |inner| inner.set_shape_order(target, &[], destination))
    }

    /// Set one existing shape's complete checked client anchor.
    pub fn set_shape_anchor(&mut self, target: Target, anchor: crate::Anchor) -> Result<()> {
        self.stage(1, |inner| inner.set_shape_anchor(target, anchor))
    }

    /// Move shapes in order. The package is rewritten once for all of them.
    ///
    /// # Errors
    ///
    /// Returns the errors of [`Self::set_shape_anchor`]. A failed call moves
    /// no shape.
    pub fn set_shape_anchors(&mut self, anchors: &[(Target, crate::Anchor)]) -> Result<()> {
        self.stage(anchors.len(), |inner| inner.set_shape_anchors(anchors))
    }

    /// Mirror a shape horizontally or vertically within its existing anchor.
    /// Each supplied flag sets one axis and an omitted axis keeps its value.
    ///
    /// # Errors
    ///
    /// Refuses a missing or ambiguous shape, a changed signed source, and
    /// horizontal mirror changes on text placeholders.
    pub fn set_shape_flip(
        &mut self,
        target: Target,
        horizontal: Option<bool>,
        vertical: Option<bool>,
    ) -> Result<()> {
        self.stage(1, |inner| {
            inner.set_shape_flip(target, &[], horizontal, vertical)
        })
    }

    /// Copy finished shapes from the first slides of other presentations in
    /// one edit: the first shape goes to the first of `copies`, and so on.
    /// Returns their stacking positions.
    ///
    /// The shapes must stand alone. Their fonts, scheme colors and pictures
    /// are taken by number from this presentation.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous drawings, exhausted shape IDs, positions out of
    /// range, a different number of shapes and changes to signed files.
    pub fn copy_shapes(
        &mut self,
        donors: &[Package],
        copies: &[slide_order::ShapeCopy],
    ) -> Result<Vec<Position>> {
        let mut snapshots = Vec::with_capacity(donors.len());
        for donor in donors {
            snapshots.push(slide_order::Snapshot::from_bytes_with_options(
                donor.to_encrypted_bytes().map_err(Error::Package)?,
                open_options(donor),
            )?);
        }
        self.stage(copies.len(), |inner| inner.copy_shapes(&snapshots, copies))
    }

    /// Make the shapes that follow for a slide of another presentation, which
    /// takes them with [`Self::copy_shapes`]. They have the fonts, colors and
    /// inherited styles of that slide, and their changes share one user edit.
    ///
    /// # Errors
    ///
    /// As for any change, when the source cannot be edited.
    pub fn draft_shapes_for(
        &mut self,
        presentation: &crate::Presentation,
        slide: Position,
    ) -> Result<()> {
        self.stage(0, |inner| {
            inner.draft_for(presentation.clone(), slide);
            Ok(())
        })
    }

    /// Append a text box or preset shape to an existing slide. The returned
    /// target counts all direct slide shapes. Text uses carriage returns
    /// between paragraphs and is stored in the shape's own text box.
    ///
    /// # Errors
    ///
    /// Refuses plain lines, text on connectors, picture frames, NUL or LF
    /// in text, empty or non-compact bounds, signed changes, ambiguous
    /// drawing or shape IDs, and exhausted ID space.
    /// When the drawing's last cluster is full, the edit reserves a new one.
    pub fn append_shape(
        &mut self,
        slide: Position,
        kind: crate::writer::ShapeKind,
        anchor: crate::Anchor,
        text: String,
    ) -> Result<Target> {
        self.stage(1, |inner| inner.append_shape(slide, kind, anchor, text))
    }

    /// Change direct OfficeArt properties of one shape, or of a table cell
    /// at the given zero-based row and column of the selected table.
    /// Table borders restyle existing lines only. Each requested edge must
    /// have full coverage without overlaps or lines extending past its ends.
    /// LibreOffice may discard placeholder names, table names and table
    /// descriptions or replace media names on import.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous property tables, merged-away cells, unsupported
    /// frame types, invalid values and changes to signed sources.
    pub fn set_drawing(
        &mut self,
        target: Target,
        cell: Option<(Position, Position)>,
        changes: &[slide_order::DrawingChange],
    ) -> Result<()> {
        self.stage(1, |inner| inner.set_drawing(target, &[], cell, changes))
    }

    /// Replace an existing run range and style its resulting characters.
    /// An empty range inserts a new run there. Positions count UTF-16
    /// units. A single vertical tab inserts a soft break with the default
    /// style. Replace just that character with empty text to remove it.
    /// A rejected style discards the entire replacement.
    ///
    /// # Errors
    ///
    /// Refuses cuts across runs or breaks, invalid Unicode boundaries,
    /// ambiguous annotations, empty styled replacements and signed changes.
    pub fn replace_run(
        &mut self,
        target: Target,
        range: std::ops::Range<usize>,
        text: &str,
        style: &crate::text_edit::TextStyle,
    ) -> Result<()> {
        self.stage(1, |inner| inner.replace_run(target, range, text, style))
    }

    /// Set a shape's text ruler, or one paragraph's level when unshared.
    /// Both lengths are master units. Indent is relative to the left margin.
    ///
    /// # Errors
    ///
    /// Refuses an ambiguous owner, an unrepresentable offset or a change
    /// that would also affect an unselected paragraph.
    pub fn set_text_indentation(
        &mut self,
        target: Target,
        paragraph: Option<Position>,
        margin: Option<i16>,
        indent: Option<i16>,
    ) -> Result<()> {
        self.stage(1, |inner| {
            inner.set_text_indentation(
                target,
                paragraph.map(|p| p.get()..p.get().saturating_add(1)),
                margin,
                indent,
                None,
            )
        })
    }

    /// Apply direct style changes to an existing UTF-16 range of a shape
    /// or table cell. The terminal paragraph mark occupies one unit.
    ///
    /// # Errors
    ///
    /// Refuses invalid values, missing fonts, shared outline bodies, cuts
    /// through surrogate pairs and incomplete paragraph selections.
    pub fn set_text_style(
        &mut self,
        target: Target,
        cell: Option<(Position, Position)>,
        range: std::ops::Range<usize>,
        style: &crate::text_edit::TextStyle,
    ) -> Result<()> {
        self.stage(1, |inner| inner.set_text_style(target, cell, range, style))
    }

    /// The positions of typefaces in the font list of the presentation, for
    /// [`TextStyle::font`](crate::text_edit::TextStyle::font). The list gains
    /// those that are absent.
    ///
    /// # Errors
    ///
    /// Refuses a name that is empty or longer than 31 UTF-16 units, a full or
    /// absent font list and changes to a signed presentation.
    pub fn add_fonts(&mut self, names: &[&str]) -> Result<Vec<u16>> {
        self.stage(1, |inner| inner.add_fonts(names))
    }

    /// Change the presentation numbering, direction or existing print and
    /// slide show settings in the live document record.
    ///
    /// # Errors
    ///
    /// Refuses missing or ambiguous owners, invalid settings and changes
    /// to a signed presentation.
    pub fn set_preferences(&mut self, change: slide_order::Preferences) -> Result<()> {
        self.stage(1, |inner| inner.set_preferences(change))
    }

    /// Create or update the photo album preferences without changing any pictures.
    /// Omitted fields retain their bytes, including unknown layout and frame codes.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous or malformed owners and changes to signed presentations.
    pub fn set_photo_album(&mut self, change: crate::PhotoAlbumChange) -> Result<()> {
        self.stage(1, |inner| inner.set_photo_album(Some(change)))
    }

    /// Remove the photo album preferences. An absent album is a no-op.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous or malformed owners and changes to signed presentations.
    pub fn clear_photo_album(&mut self) -> Result<()> {
        self.stage(1, |inner| inner.set_photo_album(None))
    }

    /// Resize the slide canvas in master units (576 per inch). A change
    /// selects the custom slide-size type and preserves the shapes' anchors.
    ///
    /// # Errors
    ///
    /// Refuses dimensions outside the native range, a signed source that
    /// would change, or a document without an editable size record.
    pub fn set_slide_dimensions(&mut self, dimensions: crate::DocumentDimensions) -> Result<()> {
        self.set_page_dimensions(dimensions, None, None)
    }

    /// Set slide dimensions and optionally the slide preset and notes page size.
    /// A resize without a preset uses the custom size type. Notes and handouts
    /// share the same dimensions. Existing shape anchors stay in place.
    ///
    /// # Errors
    ///
    /// Refuses invalid sizes, changed signed documents or an ambiguous size record.
    pub fn set_page_dimensions(
        &mut self,
        slide: crate::DocumentDimensions,
        preset: Option<crate::SlideSizeType>,
        notes: Option<crate::DocumentDimensions>,
    ) -> Result<()> {
        self.stage(1, |inner| inner.set_page_dimensions(slide, preset, notes))
    }

    /// Change a slide's layout hint or bind it to an existing master.
    /// Omitted values retain the current assignment. Shapes keep their
    /// positions and text. Inherited shapes follow matching placeholders
    /// on the destination master.
    ///
    /// # Errors
    ///
    /// Refuses incompatible placeholders, unresolved inheritance, additional
    /// round-trip layout bindings and changes to signed presentations.
    pub fn set_slide_layout(
        &mut self,
        position: Position,
        geometry: Option<crate::writer::spec::SlideLayoutType>,
        master_id: Option<u32>,
    ) -> Result<()> {
        self.stage(1, |inner| {
            inner.set_slide_layout(position, geometry, master_id)
        })
    }

    /// Assign an opaque solid RGB background to one slide. A changed fill
    /// overrides just the background part of its master inheritance.
    ///
    /// # Errors
    ///
    /// Refuses missing or ambiguous background rectangles and unresolved master dependencies.
    pub fn set_slide_background(&mut self, position: Position, rgb: [u8; 3]) -> Result<()> {
        self.stage(1, |inner| inner.set_slide_background(position, rgb))
    }

    /// Insert or remove a row or column, or merge or split cells in a native table.
    ///
    /// # Errors
    ///
    /// Refuses unsupported drawings, dependent records, covered text that
    /// would be lost, and edits outside the grid.
    pub fn change_table(&mut self, target: Target, change: slide_order::TableChange) -> Result<()> {
        self.stage(1, |inner| inner.change_table(target, change, None, None))
    }

    /// Insert a row before a zero-based position, optionally seeding its cells.
    /// Height is in PPT master units. The default is the first row's height,
    /// or the following row's height inside a merge.
    ///
    /// # Errors
    ///
    /// Refuses nonempty text under a merge, unsupported tables and invalid sizes, positions or text.
    pub fn insert_table_row(
        &mut self,
        target: Target,
        at: Position,
        height: Option<i32>,
        texts: &[&str],
    ) -> Result<()> {
        self.stage(1, |inner| {
            inner.change_table(
                target,
                slide_order::TableChange::InsertRow(at),
                height,
                Some(texts),
            )
        })
    }

    /// Insert a column before a zero-based position with the same text in each cell.
    /// Width is in PPT master units. The default is the average column width.
    /// Inside a merge the default fits a copy of the following column into the frame.
    ///
    /// # Errors
    ///
    /// Refuses nonempty text under a merge, unsupported tables and invalid sizes, positions or text.
    pub fn insert_table_column(
        &mut self,
        target: Target,
        at: Position,
        width: Option<i32>,
        text: &str,
    ) -> Result<()> {
        self.stage(1, |inner| {
            inner.change_table(
                target,
                slide_order::TableChange::InsertColumn(at),
                width,
                Some(&[text]),
            )
        })
    }

    /// Set one slide's hidden state.
    pub fn set_slide_hidden(&mut self, position: Position, hidden: bool) -> Result<()> {
        self.stage(1, |inner| inner.set_slide_hidden(position, hidden))
    }

    /// Create the timing record of a slide that does not yet have one.
    /// An omitted visual selects no transition at medium speed.
    ///
    /// # Errors
    ///
    /// Refuses a second timing record, a malformed slide or a signed presentation.
    pub fn insert_slide_timing(
        &mut self,
        position: Position,
        advance: SlideAdvance,
        visual: Option<SlideTransitionVisual>,
        hidden: bool,
    ) -> Result<()> {
        self.stage(1, |inner| {
            inner.insert_slide_timing(position, advance, visual, hidden)
        })
    }

    /// Set one slide's manual/automatic advance state.
    pub fn set_slide_advance(&mut self, position: Position, advance: SlideAdvance) -> Result<()> {
        self.stage(1, |inner| inner.set_slide_advance(position, advance))
    }

    /// Set one slide's visual transition state.
    pub fn set_slide_transition_visual(
        &mut self,
        position: Position,
        visual: SlideTransitionVisual,
    ) -> Result<()> {
        self.stage(1, |inner| {
            inner.set_slide_transition_visual(position, visual)
        })
    }

    /// Set or clear one inert external media path.
    pub fn set_external_media_path(&mut self, id: u32, path: Option<String>) -> Result<()> {
        self.stage(1, |inner| inner.set_external_media_path(id, path))
    }

    /// Set one external media playback policy.
    pub fn set_external_media_playback(&mut self, id: u32, playback: Playback) -> Result<()> {
        self.stage(1, |inner| inner.set_external_media_playback(id, playback))
    }

    /// Append a comment to the slide at a zero-based position; returns its
    /// zero-based position among the slide's comments.
    pub fn add_comment(
        &mut self,
        position: Position,
        comment: &crate::comments::NewComment,
    ) -> Result<Position> {
        self.stage(1, |inner| inner.add_comment(position, comment))
            .map(Position::new)
    }

    /// Change the text or anchor of one slide comment.
    pub fn set_comment(
        &mut self,
        position: Position,
        comment: Position,
        change: &crate::comments::CommentChange,
    ) -> Result<()> {
        self.stage(1, |inner| inner.set_comment(position, comment, change))
    }

    /// Remove one slide comment.
    pub fn remove_comment(&mut self, position: Position, comment: Position) -> Result<()> {
        self.stage(1, |inner| inner.remove_comment(position, comment))
    }

    /// Replace the text of one table cell.
    pub fn set_table_cell_text(
        &mut self,
        target: Target,
        row: Position,
        column: Position,
        text: &str,
    ) -> Result<()> {
        self.stage(1, |inner| {
            inner.set_table_cell_text(target, row, column, text)
        })
    }

    /// Set or remove the click hyperlink of one top-level shape.
    pub fn set_shape_hyperlink(
        &mut self,
        target: Target,
        click: Option<&crate::hyperlink::Click>,
    ) -> Result<()> {
        self.stage(1, |inner| inner.set_shape_hyperlink(target, click))
    }

    /// Apply character formatting to a UTF-16 range of one top-level
    /// shape's text.
    pub fn set_run_format(
        &mut self,
        target: Target,
        start: usize,
        length: usize,
        format: &crate::text_edit::RunFormat,
    ) -> Result<()> {
        self.stage(1, |inner| {
            inner.set_run_format(target, start, length, format)
        })
    }

    /// Set or remove the click hyperlink over a UTF-16 range of one
    /// top-level shape's text.
    pub fn set_text_hyperlink(
        &mut self,
        target: Target,
        start: usize,
        length: usize,
        click: Option<&crate::hyperlink::Click>,
    ) -> Result<()> {
        self.stage(1, |inner| {
            inner.set_text_hyperlink(target, start, length, click)
        })
    }

    /// Move one main or title master to a final zero-based position in the
    /// document's master list.
    ///
    /// Slides, notes and title masters reference a master by its `masterId`,
    /// which is unchanged, so every reference keeps its master.
    ///
    /// # Errors
    ///
    /// [`slide_order::Refusal::ElementNotFound`] for a position outside the
    /// master list; [`Error::Signed`] for a change on a signed package.
    pub fn move_master(&mut self, from: Position, destination: Position) -> Result<()> {
        self.stage(1, |inner| inner.move_master(from, destination))
    }

    /// Move the master whose `masterId` is `master_id` to a final position.
    ///
    /// # Errors
    ///
    /// [`slide_order::Refusal::ElementNotFound`] when no master has that id.
    pub fn move_master_id(&mut self, master_id: u32, destination: Position) -> Result<()> {
        self.stage(1, |inner| inner.move_master_id(master_id, destination))
    }

    /// Reorder the master list: it becomes `order`, each entry a current
    /// master position. The identity order is a no-op.
    ///
    /// # Errors
    ///
    /// [`slide_order::Refusal::InvalidElementValue`] unless `order` is a
    /// permutation of the master positions.
    pub fn reorder_masters(&mut self, order: &[Position]) -> Result<()> {
        let order: Vec<usize> = order.iter().map(|position| position.get()).collect();
        self.stage(1, |inner| inner.reorder_masters(&order))
    }

    /// Insert a `RoundTripCustomTableStyles12Atom` (its complete record
    /// bytes: the 8-byte header and the payload) before or after the
    /// `EndDocumentAtom`.
    ///
    /// # Errors
    ///
    /// [`slide_order::Refusal::InvalidElementValue`] for bytes that are not
    /// exactly one such atom; [`slide_order::Refusal::UnsupportedElement`]
    /// when the document already has one.
    pub fn insert_custom_table_styles(
        &mut self,
        atom: &[u8],
        placement: CustomTableStylesPlacement,
    ) -> Result<()> {
        let record = custom_table_styles_record(atom)?;
        self.stage(1, |inner| {
            inner.insert_custom_table_styles(record, placement)
        })
    }

    /// Remove the custom table-style atom; returns its complete record bytes.
    ///
    /// # Errors
    ///
    /// [`slide_order::Refusal::ElementNotFound`] when the document has none.
    pub fn remove_custom_table_styles(&mut self) -> Result<Vec<u8>> {
        let record = self.stage(1, slide_order::Transaction::remove_custom_table_styles)?;
        encode_atom(&record)
    }

    /// Replace the custom table-style atom in place with `atom` (its complete
    /// record bytes); returns the previous atom's bytes. An equal atom is a
    /// no-op.
    ///
    /// # Errors
    ///
    /// [`slide_order::Refusal::ElementNotFound`] when the document has none;
    /// [`slide_order::Refusal::InvalidElementValue`] for bytes that are not
    /// exactly one such atom.
    pub fn replace_custom_table_styles(&mut self, atom: &[u8]) -> Result<Vec<u8>> {
        let record = custom_table_styles_record(atom)?;
        let before = self.stage(1, |inner| inner.replace_custom_table_styles(record))?;
        encode_atom(&before)
    }

    /// Move the custom table-style atom before or after the
    /// `EndDocumentAtom`. Its current placement is a no-op.
    ///
    /// # Errors
    ///
    /// [`slide_order::Refusal::ElementNotFound`] when the document has none.
    pub fn move_custom_table_styles(
        &mut self,
        placement: CustomTableStylesPlacement,
    ) -> Result<()> {
        self.stage(1, |inner| inner.move_custom_table_styles(placement))
    }

    /// Set one slide's `SlidePersistAtom.fNonOutlineData` flag ([MS-PPT]
    /// 2.4.14.5). It does not hide the slide; that is
    /// [`Self::set_slide_hidden`].
    ///
    /// # Errors
    ///
    /// [`slide_order::Refusal::SlideNotFound`] for a position outside the
    /// slide list.
    pub fn set_slide_non_outline_data(&mut self, position: Position, present: bool) -> Result<()> {
        self.stage(1, |inner| {
            inner.set_slide_non_outline_data(position, present)
        })
    }

    /// Publish this edit as a new immutable package.
    pub fn commit(self) -> Result<Commit> {
        self.commit_with(None, slide_order::Transaction::commit)
    }

    /// Publish this edit while reporting deterministic, content-free phase
    /// boundaries of the native publication to `observer`.
    ///
    /// This is the opt-in diagnostic equivalent of [`Self::commit`]; it keeps
    /// every validation and ownership rule of the ordinary commit.
    #[cfg(feature = "performance-diagnostics")]
    pub fn commit_profiled(
        self,
        observer: impl FnMut(slide_order::DiagnosticEvent),
    ) -> Result<Commit> {
        self.commit_with(None, |inner| inner.commit_profiled(observer))
    }

    pub(crate) fn commit_with(
        self,
        removals: Option<(&mut SlideRemovals, usize)>,
        native: impl FnOnce(slide_order::Transaction) -> slide_order::Result<slide_order::Commit>,
    ) -> Result<Commit> {
        ensure_source_version(&self.package, self.expected_source)?;
        // A proven identity needs a checked before image, but no editable
        // history, dependency closure or append-only document writer.
        if self.operation_count == 0 {
            let bytes = self.package.to_encrypted_bytes().map_err(Error::Package)?;
            let source =
                slide_order::Snapshot::from_bytes_with_options(bytes, open_options(&self.package))?;
            ensure_source_version(&self.package, self.expected_source)?;
            source.require_intact_edit_chain()?;
            return Ok(Commit {
                package: self.package,
                patch: Patch::from_native(slide_order::Patch::exact(source.clone(), source), 0),
                diagnostics: Diagnostics::new(false, 0),
            });
        }
        let mut inner = self.inner.ok_or_else(|| {
            Error::Package(PackageError::Corrupted(
                "PPT edit native state was not initialized".into(),
            ))
        })?;
        inner.drop_slide_grids()?;
        inner.release_objects(removals)?;
        let verified = inner.verified_shapes();
        let repairs = inner.edit_report.clone();
        let warnings = std::mem::take(&mut inner.animation_warnings);
        let notice = inner.attachment_notice;
        let native_commit = native(inner);
        ensure_source_version(&self.package, self.expected_source)?;
        let native_commit = native_commit?;
        let operation_count = self.operation_count;
        let (snapshot, native_patch) = native_commit.into_parts();
        let mut patch = Patch::from_native(native_patch, operation_count);
        if !patch.is_noop() {
            patch.animation_warnings = warnings.into_boxed_slice();
            patch.attachment_notice = notice;
        }
        let source = self.package.clone();
        let package = if patch.is_noop() {
            Ok(source.clone())
        } else {
            package_from_bytes(&source, snapshot.bytes()).inspect(|package| {
                seed_verified_shapes(&source, package, snapshot.bytes(), verified);
            })
        };
        // This is the final source fence, after the target has been fully
        // parsed.  The source owner remains borrowed through `source` until
        // this check completes.
        ensure_source_version(&source, self.expected_source)?;
        let mut package = package?;
        if !patch.is_noop() {
            package.append_edit_report(&repairs)?;
        }
        let diagnostics = Diagnostics::new(!patch.is_noop(), operation_count);
        Ok(Commit {
            package,
            patch,
            diagnostics,
        })
    }

    fn stage<T>(
        &mut self,
        charge: usize,
        operation: impl FnOnce(&mut slide_order::Transaction) -> slide_order::Result<T>,
    ) -> Result<T> {
        self.stage_with(charge, false, operation)
    }

    fn stage_with<T>(
        &mut self,
        charge: usize,
        shape_text: bool,
        operation: impl FnOnce(&mut slide_order::Transaction) -> slide_order::Result<T>,
    ) -> Result<T> {
        let mut operation = Some(operation);
        let mut result = None;
        self.stage_one(charge, shape_text, &mut |inner| {
            if let Some(operation) = operation.take() {
                result = Some(operation(inner)?);
            }
            Ok(())
        })?;
        result
            .ok_or_else(|| Error::Package(PackageError::Corrupted("a PPT edit did not run".into())))
    }

    /// The part of [`Self::stage_with`] that all operations share, compiled
    /// once.
    fn stage_one(
        &mut self,
        charge: usize,
        shape_text: bool,
        operation: &mut dyn FnMut(&mut slide_order::Transaction) -> slide_order::Result<()>,
    ) -> Result<()> {
        ensure_source_version(&self.package, self.expected_source)?;
        self.reserve_operations(charge)?;
        // On the first stage the freshly initialized transaction is already
        // private. Only an accepted earlier stage needs a rollback image.
        let mut candidate = match &self.inner {
            Some(inner) => inner.clone(),
            None => self.initialize_inner()?,
        };
        if candidate.dual_text_only && !shape_text {
            return Err(Error::Native(slide_order::Error::Refused(
                slide_order::Refusal::DualFormatSource,
            )));
        }
        let result = operation(&mut candidate);
        // Check the retained source even when the native operation failed.
        // A source change must never be hidden by a later semantic refusal.
        ensure_source_version(&self.package, self.expected_source)?;
        result.map_err(Error::from)?;
        self.inner = Some(candidate);
        self.operation_count = self
            .operation_count
            .checked_add(charge)
            .ok_or(Error::Limit {
                kind: LimitKind::Operations,
                observed: usize::MAX,
                maximum: self.options.max_operations,
            })?;
        Ok(())
    }

    fn reserve_operations(&self, charge: usize) -> Result<()> {
        let observed = self
            .operation_count
            .checked_add(charge)
            .ok_or(Error::Limit {
                kind: LimitKind::Operations,
                observed: usize::MAX,
                maximum: self.options.max_operations,
            })?;
        if observed > self.options.max_operations {
            return Err(Error::Limit {
                kind: LimitKind::Operations,
                observed,
                maximum: self.options.max_operations,
            });
        }
        Ok(())
    }
}

impl Package {
    /// Start the canonical primary PPT transaction under the default profile.
    pub fn edit(&self) -> Result<Edit> {
        Edit::from_package_with_options(self.clone(), EditOptions::default())
    }

    /// Start the canonical primary PPT transaction under a stricter profile.
    pub fn edit_with_options(&self, options: EditOptions) -> Result<Edit> {
        Edit::from_package_with_options(self.clone(), options)
    }

    /// Apply a primary exact-source patch without mutating this package.
    ///
    /// The commit carries the published package, a copy of `patch` and its
    /// diagnostics; an exact no-op patch publishes this package unchanged.
    pub fn apply(&self, patch: &Patch) -> Result<Commit> {
        let package = self.apply_package(patch)?;
        Ok(Commit {
            package,
            patch: patch.clone(),
            diagnostics: Diagnostics::new(!patch.is_noop(), patch.operation_count),
        })
    }

    /// Replay a durable patch (see [`Patch::to_durable`]) on this package.
    ///
    /// Each operation checks its own preconditions (the exact artifact
    /// SHA-256 of structural operations, the before value of property
    /// operations). The commit's patch is exact (`apply`, `inverse`) and
    /// counts the durable operations; it keeps no semantic operations of its
    /// own. An empty durable patch publishes this package unchanged.
    ///
    /// # Errors
    ///
    /// [`Error::Native`] for another format, malformed operations or failed
    /// preconditions, [`Error::Signed`] for a changed replay on a signed
    /// package, and [`Error::Package`] for an encrypted package.
    pub fn apply_durable<Mode>(&self, patch: &litchi_core::patch::Patch<Mode>) -> Result<Commit> {
        if self.is_encrypted() {
            return Err(Error::Package(PackageError::EncryptionPolicy));
        }
        let expected = self.source_version().map_err(Error::Package)?;
        let bytes = self.to_encrypted_bytes().map_err(Error::Package)?;
        ensure_source_version(self, expected)?;
        let mut repairs = crate::ToleranceReport::default();
        let replay = (|| {
            let source = slide_order::Snapshot::from_bytes_with_options(bytes, open_options(self))?;
            let target = source.apply_durable_reporting(patch, &mut repairs)?;
            Ok::<_, slide_order::Error>((source, target))
        })();
        ensure_source_version(self, expected)?;
        let (source, target) = replay?;
        let operation_count = patch.operations().len();
        let changed = source.bytes() != target.bytes();
        let package = if changed {
            let mut package = package_from_bytes(self, target.bytes())?;
            package.append_edit_report(&repairs)?;
            package
        } else {
            self.clone()
        };
        ensure_source_version(self, expected)?;
        let mut patch =
            Patch::from_native(slide_order::Patch::exact(source, target), operation_count);
        patch.replayed = true;
        Ok(Commit {
            package,
            patch,
            diagnostics: Diagnostics::new(changed, operation_count),
        })
    }

    /// Plan two patches made from this exact package against each other
    /// without applying either.
    ///
    /// # Errors
    ///
    /// [`Error::PatchConflict`] when either patch starts from another
    /// package.
    pub fn plan_three_way(&self, left: &Patch, right: &Patch) -> Result<ThreeWayPlan> {
        if self.is_encrypted() {
            return Err(Error::Package(PackageError::EncryptionPolicy));
        }
        let expected = self.source_version().map_err(Error::Package)?;
        let bytes = self.to_encrypted_bytes().map_err(Error::Package)?;
        ensure_source_version(self, expected)?;
        if left.before() != bytes || right.before() != bytes {
            return Err(Error::PatchConflict);
        }
        let native = slide_order::ThreeWayPlan::new(&left.inner, &right.inner);
        Ok(ThreeWayPlan {
            conflicts: native
                .conflicts()
                .iter()
                .map(|conflict| Conflict {
                    target: conflict.target().to_owned(),
                })
                .collect(),
        })
    }

    fn apply_package(&self, patch: &Patch) -> Result<Self> {
        if self.is_encrypted() {
            return Err(Error::Package(PackageError::EncryptionPolicy));
        }
        let expected = self.source_version().map_err(Error::Package)?;
        let bytes = self.to_encrypted_bytes().map_err(Error::Package)?;
        ensure_source_version(self, expected)?;
        if bytes != patch.before() {
            return Err(Error::PatchConflict);
        }
        if patch.is_noop() {
            ensure_source_version(self, expected)?;
            return Ok(self.clone());
        }
        let snapshot = slide_order::Snapshot::from_bytes_with_options(bytes, open_options(self));
        ensure_source_version(self, expected)?;
        let target = patch.inner.apply(&snapshot?);
        ensure_source_version(self, expected)?;
        let target = target?;
        let package = package_from_bytes(self, target.bytes());
        ensure_source_version(self, expected)?;
        package
    }

    /// Prepare a transfer plan from `donor` for insertion into this package.
    ///
    /// Both packages are fenced before and after native planning.  The
    /// returned plan is immutable and can be supplied to
    /// [`Edit::insert_transfer`].
    pub fn plan_transfer_from(&self, donor: &Package, position: Position) -> Result<TransferPlan> {
        if self.is_encrypted() || donor.is_encrypted() {
            return Err(Error::Package(PackageError::EncryptionPolicy));
        }
        let expected = self.source_version().map_err(Error::Package)?;
        let donor_expected = donor.source_version().map_err(Error::Package)?;
        let target_bytes = self.to_encrypted_bytes().map_err(Error::Package)?;
        let donor_bytes = donor.to_encrypted_bytes().map_err(Error::Package)?;
        ensure_source_version(self, expected)?;
        ensure_source_version(donor, donor_expected)?;
        let plan = (|| {
            let target =
                slide_order::Snapshot::from_bytes_with_options(target_bytes, open_options(self))?;
            let donor_snapshot =
                slide_order::Snapshot::from_bytes_with_options(donor_bytes, open_options(donor))?;
            target.plan_transfer_from(&donor_snapshot, position)
        })();
        ensure_source_version(self, expected)?;
        ensure_source_version(donor, donor_expected)?;
        Ok(plan?)
    }
}

/// Parse exactly one record from `atom` (the custom table-style verbs).
fn custom_table_styles_record(atom: &[u8]) -> Result<crate::Record> {
    let invalid = || {
        Error::Native(slide_order::Error::Refused(
            slide_order::Refusal::InvalidElementValue {
                element: "custom table styles",
                reason: "the bytes are not exactly one record",
            },
        ))
    };
    let (record, consumed) = crate::Record::parse(atom, 0, &crate::SourceLimits::default())
        .map_err(|_error| invalid())?;
    if consumed != atom.len() {
        return Err(invalid());
    }
    Ok(record)
}

fn encode_atom(record: &crate::Record) -> Result<Vec<u8>> {
    crate::document_structure::encode_record(record, false).map_err(Error::Package)
}

fn open_options(source: &Package) -> OpenOptions<'static> {
    let options = OpenOptions::new()
        .source_limits(source.source_limits())
        .leniency(source.leniency());
    #[cfg(feature = "vba-inspection")]
    let options = options.vba_project_limits(source.vba_project_limits());
    options
}

/// Hand the shapes a batch text publication proved for its output to the
/// published package's slide memo, so the next chunked edit resolves its
/// targets without parsing the slide again.
///
/// The proof was made against a default-policy reopen of exactly the
/// published bytes, from a source parse made by the source package. It
/// transfers only when the published package was opened from the same
/// allocation under the same (default) policies.
fn seed_verified_shapes(
    source: &Package,
    published: &Package,
    bytes: &[u8],
    verified: Option<slide_order::VerifiedSlideShapes>,
) {
    let Some(verified) = verified else {
        return;
    };
    if !std::ptr::eq(verified.bytes.as_ref(), bytes)
        || source.source_limits() != crate::SourceLimits::default()
        || source.leniency() != crate::leniency::Leniency::default()
    {
        return;
    }
    published.seed_slide_shapes(verified.persist_id, verified.shapes);
}

fn package_from_bytes(source: &Package, bytes: &[u8]) -> Result<Package> {
    Package::from_bytes_with_options(bytes, open_options(source)).map_err(Error::Package)
}

fn ensure_source_version(package: &Package, expected: SourceVersion) -> Result<()> {
    let observed = package.source_version().map_err(Error::Package)?;
    if observed != expected {
        return Err(Error::Package(PackageError::Ole(
            litchi_cfb::OleError::SourceChanged { expected, observed },
        )));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::{Edit, EditOptions, Package};

    #[test]
    fn primary_edit_construction_and_drop_do_not_open_native_state() {
        let package = Package::new().unwrap();
        let edit = Edit::from_package_with_options(package, EditOptions::new()).unwrap();
        assert!(edit.inner.is_none());
        drop(edit);
    }
}
