//! Explicit immutable transactions and process-local reversible patches.
//!
//! DOCX main-document operations resolve against preceding staged results.
//! Atomic batches and closure edits group compatible paragraph operations and
//! direct formatting sets. Other commands and staged reads publish the run.

use std::fmt;
use std::io::{self, Write};
use std::sync::Arc;

use sha2::{Digest as _, Sha256};

use crate::path::{IntoPath, Path};
use crate::{Code, File, IntoNode, IntoPlacement, IntoProps, IntoTarget, Result};

#[cfg(feature = "xlsx")]
mod data_bars;
#[cfg(feature = "doc")]
mod doc;
#[cfg(feature = "docx")]
mod docx;
#[cfg(feature = "doc")]
pub(crate) use doc::Report as DocReport;
mod import;
mod limits;
mod merge;
#[cfg(feature = "ods")]
mod ods;
mod options;
#[cfg(feature = "ppt")]
mod ppt;
#[cfg(feature = "pptx")]
mod pptx;
mod refresh;
mod steps;
pub(crate) use steps::ReadHistory;
#[cfg(feature = "xls")]
mod xls;
#[cfg(feature = "xlsb")]
mod xlsb;
#[cfg(feature = "xlsx")]
mod xlsx;
pub use limits::{Error, LimitKind, SemanticLimits, SemanticLimitsBuilder};
pub use options::EditOptions;
#[allow(unused_imports, reason = "a build without formats has no edits")]
use steps::Leaf;
#[cfg(feature = "pptx")]
use steps::PptxLeaf;
#[cfg(feature = "xlsx")]
use steps::XlsxLeaf;
use steps::{Step, Steps};

/// Content-free facts about a complete explicit transaction.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Diagnostics {
    changed: bool,
    operations: usize,
    commits: usize,
    leaf_operations: usize,
    snapshot_bytes: usize,
}
impl Diagnostics {
    /// Whether the final logical artifact differs from the input.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }
    /// Number of successful mutation calls, including exact no-ops.
    #[must_use]
    pub const fn operations(self) -> usize {
        self.operations
    }
    /// Number of native commits. Compatible formatting calls can
    /// share one commit without changing their operation count.
    #[must_use]
    pub const fn commits(self) -> usize {
        self.commits
    }
    /// Sum of semantic operations reported by native commits, saturating on overflow.
    #[must_use]
    pub const fn leaf_operations(self) -> usize {
        self.leaf_operations
    }
    /// Native history charge after folding superseded snapshots at batch
    /// reads. A DOCX run or paragraph added to an earlier result counts
    /// what it inserts.
    #[must_use]
    pub const fn snapshot_bytes(self) -> usize {
        self.snapshot_bytes
    }
}

/// The complete result of [`File::edit`], including the closure's value.
///
/// The accessors follow the commit triad of every format crate
/// (`litchi_core::edit::Commit`): [`Self::file`] is the facade's spelling of
/// `package`. [`Self::into_parts`] takes every result without cloning.
/// `Debug` omits the closure value and all authored document content.
pub struct Commit<T = ()> {
    file: File,
    patch: Patch,
    diagnostics: Diagnostics,
    value: T,
}
impl<T> Commit<T> {
    pub(crate) const fn new(file: File, patch: Patch, diagnostics: Diagnostics, value: T) -> Self {
        Self {
            file,
            patch,
            diagnostics,
            value,
        }
    }
    /// The new immutable file. The original remains unchanged.
    #[must_use]
    pub const fn file(&self) -> &File {
        &self.file
    }
    /// Take the new file, dropping the patch and the value.
    #[must_use]
    pub fn into_file(self) -> File {
        self.file
    }
    /// The process-local reversible patch. The exact owner/clone path uses
    /// retained identity; a same-variant reopened copy is admitted only after
    /// its published base passes the bounded content proof.
    #[must_use]
    pub const fn patch(&self) -> &Patch {
        &self.patch
    }
    /// Content-free transaction facts.
    #[must_use]
    pub const fn diagnostics(&self) -> &Diagnostics {
        &self.diagnostics
    }
    /// The value the closure (or the single command) returned.
    #[must_use]
    pub const fn value(&self) -> &T {
        &self.value
    }
    /// Take the value, dropping the file and the patch.
    #[must_use]
    pub fn into_value(self) -> T {
        self.value
    }
    /// Take the file, the patch and the value; the diagnostics are `Copy`
    /// and stay readable through [`Self::diagnostics`] before the call.
    #[must_use]
    pub fn into_parts(self) -> (File, Patch, T) {
        (self.file, self.patch, self.value)
    }
}
impl<T> fmt::Debug for Commit<T> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Commit")
            .field("diagnostics", &self.diagnostics)
            .finish_non_exhaustive()
    }
}

/// Opaque, process-local history of validated native commits.
///
/// Applying a patch accepts its original input handle, a cheap clone, or a
/// separately opened file of the same variant whose published bytes equal the
/// patch's source. The exact-owner path is constant work; a reopened candidate
/// is checked with a bounded-memory length-and-digest proof. A file whose
/// bytes differ is refused in every format. Native owners, source guards,
/// origin and policy sidecars are retained; applying reuses the
/// already-validated endpoint without a ZIP round trip. Source freshness is
/// checked in both directions.
///
/// Signature consumption precedes changed editing. An empty or exact no-op
/// transaction may retain a signed publication, and inverse replay restores
/// the authorized unsigned logical source without recreating a signed state.
/// This is not a durable or cross-process patch format.
#[derive(Clone)]
pub struct Patch {
    inner: Arc<History>,
    inverse: bool,
}
struct History {
    source: File,
    target: File,
    steps: usize,
    changed: bool,
}
impl fmt::Debug for Patch {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Patch")
            .field("steps", &self.inner.steps)
            .field("inverse", &self.inverse)
            .finish_non_exhaustive()
    }
}
impl Patch {
    /// Whether the complete transaction preserves the input logical artifact.
    #[must_use]
    pub fn is_noop(&self) -> bool {
        !self.inner.changed
    }
    /// Reverse the ordered history, retaining the same immutable endpoints.
    #[must_use]
    pub fn inverse(&self) -> Self {
        Self {
            inner: Arc::clone(&self.inner),
            inverse: !self.inverse,
        }
    }
    /// Apply to the bound input, a cheap clone, or a separately opened
    /// byte-identical copy of the same file variant, returning the retained
    /// validated native endpoint. The input is unchanged on success or
    /// failure. A reopened candidate is checked by streaming its publication
    /// through a bounded-memory content proof.
    ///
    /// # Errors
    /// Returns a typed [`Error::PatchConflict`] for changed or mismatched
    /// content, protected state errors for changed signed/locked input, or
    /// source freshness failures. An exact no-op may replay onto a signed
    /// recipient after its published bytes match the recorded base.
    pub fn apply(&self, file: &File) -> Result<File> {
        let exact_noop = self.is_noop();
        let result = (|| {
            if exact_noop {
                check_source_for_replay(file)?;
            } else {
                check_source(file)?;
            }
            self.check_sources()?;
            let (source, target) = if self.inverse {
                (&self.inner.target, &self.inner.source)
            } else {
                (&self.inner.source, &self.inner.target)
            };
            let matches_recorded_base = if exact_noop && (file.is_signed() || source.is_signed()) {
                // A signed recipient must always go through the byte proof,
                // even when its leaf owner happens to be the same Arc as the
                // patch source. The caller's published bytes are the replay
                // admission fact; owner identity alone is insufficient.
                same_content_for_replay(file, source, true)?
            } else {
                same_snapshot(file, source) || same_content_for_replay(file, source, exact_noop)?
            };
            if !matches_recorded_base {
                return Err(Error::PatchConflict.into());
            }
            let target = if exact_noop && file.is_signed() {
                // Retain the recipient wrapper and signature bytes. The
                // fingerprint above proves it is the patch base; returning a
                // different retained endpoint could silently discard them.
                file.clone()
            } else {
                target.clone()
            };
            self.check_sources()?;
            Ok(target)
        })();
        if exact_noop {
            check_source_for_replay(file)?;
        } else {
            check_source(file)?;
        }
        result
    }
    fn check_sources(&self) -> Result<()> {
        let check = if self.is_noop() {
            check_source_for_replay
        } else {
            check_source
        };
        check(&self.inner.source)?;
        // A transaction only edits its own source. A promotion to an eager
        // owner may drop the physical source guard, so always check the
        // original handle even when returning the promoted endpoint.
        check(&self.inner.target)
    }
}

/// The coalesced native run an [`Edit`] has staged and not yet published.
///
/// An edit holds at most one run. Consecutive compatible commands stage into
/// it; every other command, every read and the end of the closure publish it
/// first, so each command resolves against the result of the ones before it.
/// Each variant is the run of one kind and carries that run's staged work.
///
/// ```text
/// Idle  --first coalescible set, remove or Keynote add (Edit::begin)-->  Kind(run)
/// Kind  --next command the run admits (run.stage)-->                     Kind(run)
/// Kind  --barrier, read or end of closure (Edit::flush_pending)-->       Idle
/// Kind  --failed isolated command (Edit::rollback_to)-->                 Idle
/// ```
///
/// A run never turns into a run of another kind directly: where a file format
/// has several kinds, a command publishes every run it cannot extend
/// (`Edit::publish_unless`) before it is planned, and `Edit::begin` fails the
/// transaction rather than replace a run.
#[derive(Default)]
#[allow(
    clippy::large_enum_variant,
    reason = "an edit holds one run inline; boxing would allocate once per run"
)]
enum RunState {
    /// No staged work.
    #[default]
    Idle,
    #[cfg(feature = "doc")]
    Doc(crate::format::doc::write::Run),
    #[cfg(feature = "doc")]
    DocAppends(crate::format::doc::write::Appends),
    #[cfg(feature = "docx")]
    DocxFormatting(crate::format::docx::write::coalesce::Run),
    #[cfg(feature = "docx")]
    DocxAppends(crate::format::docx::append::Run),
    #[cfg(feature = "docx")]
    DocxCell(Box<crate::format::docx::append::cell::Cell>),
    #[cfg(feature = "docx")]
    DocxReorder(crate::format::docx::reorder::Run),
    #[cfg(feature = "rtf")]
    Rtf(crate::format::rtf::write::coalesce::Run),
    #[cfg(feature = "rtf")]
    RtfAppends(Box<crate::format::rtf::write::append::Appends>),
    /// Compatible RTF removals published as one native edit.
    #[cfg(feature = "rtf")]
    RtfRemovals(crate::format::rtf::write::removal::Removals),
    #[cfg(feature = "odt")]
    Odt(crate::format::odt::write::coalesce::Run),
    #[cfg(feature = "xlsx")]
    XlsxCells(crate::format::xlsx::write::coalesce::Run),
    #[cfg(feature = "xlsx")]
    /// Data bars, and whether they extend an earlier step.
    DataBars(Box<crate::format::xlsx::data_bars::Run>, bool),
    #[cfg(feature = "xlsb")]
    XlsbCells(crate::format::xlsb::write::coalesce::Run),
    /// New charts, staged in one drawing transaction.
    #[cfg(feature = "xlsb")]
    XlsbCharts(Box<crate::format::xlsb::ChartRun>),
    #[cfg(feature = "xls")]
    XlsCells(crate::format::xls::write::coalesce::Run),
    #[cfg(feature = "xlsb")]
    XlsbSheets(crate::format::xlsb::write::sheet_coalesce::Run),
    #[cfg(feature = "pptx")]
    PptxShapes(crate::format::pptx::write::coalesce::Run),
    #[cfg(feature = "ppt")]
    PptShapes(crate::format::ppt::write::coalesce::Run),
    #[cfg(feature = "odp")]
    Odp(crate::format::odp::write::coalesce::Run),
    #[cfg(feature = "ods")]
    OdsCells(crate::format::ods::write::coalesce::Run),
    /// Coalesced object-format sets.
    #[cfg(odf_objects)]
    OdfTree(crate::format::odf_tree::coalesce::Run),
    /// Coalesced Numbers cell values and formulas.
    #[cfg(feature = "numbers")]
    NumbersCells(crate::format::iwork::numbers::coalesce::Run),
    /// Coalesced Pages paragraph text sets.
    #[cfg(feature = "pages")]
    Pages(crate::format::iwork::pages::Run),
    /// Coalesced Keynote sets, new drawables and new slides.
    #[cfg(feature = "keynote")]
    Keynote(crate::format::iwork::keynote::Run),
}

/// What a published run adds to the transaction.
struct Published {
    /// The item index of the run's first command, for error attribution.
    first: Option<usize>,
    step: Step,
    /// What continues `step`, for a run one native edit cannot hold.
    #[cfg(feature = "xls")]
    rest: Option<crate::format::xls::write::coalesce::Parts>,
    /// Item changes the run reported at its commit.
    reported: Vec<(usize, bool)>,
}

/// A failed publication and the item index it belongs to, when known.
type PublishError = (crate::Error, Option<usize>);

impl RunState {
    /// `Kind(run) --> Idle`: commit the native run as one step. The only
    /// place a run is published; `Idle` publishes nothing.
    fn commit(
        self,
        _limits: &SemanticLimits,
    ) -> std::result::Result<Option<Published>, PublishError> {
        match self {
            Self::Idle => Ok(None),
            #[cfg(feature = "doc")]
            Self::Doc(run) => published(
                run.first_index(),
                run.commit()
                    .and_then(|commit| wrap_doc(&commit.before.clone(), commit, ())),
            ),
            #[cfg(feature = "doc")]
            Self::DocAppends(run) => {
                let first = Some(run.first);
                run.commit()
                    .and_then(|(commit, reported)| {
                        let (step, ()) = wrap_doc(&commit.before.clone(), commit, ())?;
                        Ok(Some(Published {
                            first,
                            step,
                            #[cfg(feature = "xls")]
                            rest: None,
                            reported,
                        }))
                    })
                    .map_err(|error| {
                        let item = error.item().or(first);
                        (error, item)
                    })
            },
            #[cfg(feature = "docx")]
            Self::DocxReorder(run) => published(
                Some(run.first),
                run.commit()
                    .and_then(|(base, commit)| wrap(&base, commit, ())),
            ),
            #[cfg(feature = "docx")]
            Self::DocxCell(run) => {
                let inserts = run.inserts;
                published(
                    Some(run.first),
                    run.commit()
                        .map(|(base, commit)| (docx_step(&base, commit, inserts), ())),
                )
            },
            #[cfg(feature = "docx")]
            Self::DocxAppends(run) => published(
                Some(run.first),
                run.commit()
                    .and_then(|(base, commit)| wrap(&base, commit, ())),
            ),
            #[cfg(feature = "docx")]
            Self::DocxFormatting(run) => published(
                run.first_index(),
                run.commit()
                    .and_then(|(base, commit)| wrap(&base, commit, ())),
            ),
            #[cfg(feature = "rtf")]
            Self::Rtf(run) => published(
                run.first_index(),
                run.commit()
                    .and_then(|(base, commit)| wrap_rtf(&base, commit, ())),
            ),
            #[cfg(feature = "rtf")]
            Self::RtfAppends(run) => published(
                Some(run.first),
                run.commit(_limits)
                    .and_then(|(base, commit)| wrap_rtf(&base, commit, ())),
            ),
            #[cfg(feature = "rtf")]
            Self::RtfRemovals(run) => published(
                run.first_index(),
                run.commit(_limits)
                    .and_then(|(base, commit)| wrap_rtf(&base, commit, ())),
            ),
            #[cfg(feature = "pages")]
            Self::Pages(run) => published(
                run.first_index(),
                run.commit()
                    .and_then(|(base, commit)| wrap_iwork(&base, commit, ())),
            ),
            #[cfg(feature = "keynote")]
            Self::Keynote(run) => {
                let first = run.first_index();
                // A Keynote commit names the failing item itself.
                let (base, commit) = run
                    .commit()
                    .map_err(|(error, index)| (error, Some(index)))?;
                published(first, wrap_iwork(&base, commit, ()))
            },
            #[cfg(feature = "odt")]
            Self::Odt(run) => published(
                run.first_index(),
                run.commit()
                    .and_then(|(base, commit)| wrap_odt(&base, commit, ())),
            ),
            #[cfg(feature = "xlsb")]
            Self::XlsbSheets(run) => published(
                run.first_index(),
                run.commit()
                    .and_then(|(base, commit)| wrap_xlsb(&base, commit, ())),
            ),
            #[cfg(feature = "xlsb")]
            Self::XlsbCells(run) => published(
                run.first_index(),
                run.commit()
                    .and_then(|(base, commit)| wrap_xlsb(&base, commit, ())),
            ),
            #[cfg(feature = "xlsb")]
            Self::XlsbCharts(run) => {
                let first = run.first;
                match run.commit().map_err(|error| (error, Some(first)))? {
                    Some((base, commit)) => published(Some(first), wrap_xlsb(&base, commit, ())),
                    None => Ok(None),
                }
            },
            #[cfg(feature = "xls")]
            Self::XlsCells(run) => {
                let first = run.first_index();
                let (base, commit, rest) = run.commit().map_err(|error| (error, first))?;
                let mut published = published(first, wrap_xls(&base, commit, ()))?;
                if let Some(published) = &mut published {
                    published.rest = rest;
                }
                Ok(published)
            },
            #[cfg(feature = "xlsx")]
            Self::DataBars(run, extends) => {
                published(Some(run.first), data_bars::publish(*run, extends))
            },
            #[cfg(feature = "xlsx")]
            Self::XlsxCells(run) => published(
                run.first_index(),
                run.commit()
                    .and_then(|(base, commit)| wrap_xlsx(&base, commit, ())),
            ),
            #[cfg(feature = "pptx")]
            Self::PptxShapes(run) => {
                let first = run.first_index();
                run.commit()
                    .and_then(|(base, commit, reported)| {
                        let (step, ()) = wrap_pptx(&base, commit, ())?;
                        Ok(Some(Published {
                            first,
                            step,
                            #[cfg(feature = "xls")]
                            rest: None,
                            reported,
                        }))
                    })
                    .map_err(|error| (error, first))
            },
            #[cfg(feature = "ods")]
            Self::OdsCells(run) => published(
                run.first_index(),
                run.commit()
                    .and_then(|(base, commit)| wrap_ods(&base, commit, ())),
            ),
            #[cfg(feature = "ppt")]
            Self::PptShapes(run) => published(
                run.first_index(),
                run.commit()
                    .and_then(|(base, commit)| wrap_ppt(&base, commit, ())),
            ),
            #[cfg(feature = "numbers")]
            Self::NumbersCells(run) => published(
                run.first_index(),
                run.commit()
                    .and_then(|(base, commit)| wrap_iwork(&base, commit, ())),
            ),
            #[cfg(odf_objects)]
            Self::OdfTree(run) => published(
                run.first_index(),
                run.commit(_limits)
                    .and_then(|(base, commit)| wrap_object(&base, commit, ())),
            ),
            #[cfg(feature = "odp")]
            Self::Odp(run) => {
                let mut reported = Vec::new();
                let mut result = published(
                    run.first_index(),
                    run.commit(_limits, &mut reported)
                        .and_then(|(base, commit)| wrap_odp(&base, commit, ())),
                )?;
                if let Some(step) = &mut result {
                    step.reported = reported;
                }
                Ok(result)
            },
        }
    }
}

/// The publication of a run whose first command is item `first`.
#[cfg(any(
    feature = "doc",
    feature = "docx",
    feature = "rtf",
    feature = "odt",
    feature = "xlsx",
    feature = "xlsb",
    feature = "xls",
    feature = "ppt",
    feature = "odp",
    feature = "ods",
    odf_objects,
    feature = "numbers",
    feature = "pages",
    feature = "keynote"
))]
fn published(
    first: Option<usize>,
    step: Result<(Step, ())>,
) -> std::result::Result<Option<Published>, PublishError> {
    match step {
        Ok((step, ())) => Ok(Some(Published {
            first,
            step,
            #[cfg(feature = "xls")]
            rest: None,
            reported: Vec::new(),
        })),
        Err(error) => Err((error, first)),
    }
}

/// The rollback point of one isolated command: everything a failed command
/// can have changed in its [`Edit`], apart from the pending run, which is
/// `Idle` when the point is taken and is reset with it.
struct Savepoint {
    current: File,
    steps: Steps,
    snapshot_bytes: usize,
    operations: usize,
}

/// Atomic transaction proxy, created only by [`File::edit`].
///
/// Every mutation resolves against the preceding immutable result. The first
/// failed mutation poisons the transaction even if its error is caught by the
/// closure; no partial commit can escape. Dropping or unwinding discards it.
/// Reads observe successful changes staged so far.
pub struct Edit {
    #[cfg(feature = "xlsx")]
    sort_source: Option<crate::format::xlsx::write::SortSource>,
    #[cfg(feature = "ppt")]
    ppt_removals: Option<Box<litchi_ppt::package::edit::SlideRemovals>>,
    identity: Arc<()>,
    /// A v2 batch starting from the canonical blank DOC can register fonts.
    #[cfg(feature = "doc")]
    pub(crate) doc_replay: bool,
    /// Runs from a dump are independent even after a publication barrier.
    #[cfg(feature = "rtf")]
    pub(crate) rtf_replay: bool,
    /// Document defaults in ODT dumps are independent script declarations.
    #[cfg(feature = "odt")]
    pub(crate) odt_replay: bool,
    #[cfg(feature = "odp")]
    pub(crate) odp_replay: bool,
    /// As with a coalesced run, report a final story failure at the
    /// first item in the group requiring readback.
    #[cfg(feature = "docx")]
    story_first: Option<usize>,
    /// Command position, including reads and declarations. Closure edits count mutations.
    pub(crate) wire_item: Option<usize>,
    current: File,
    steps: Steps,
    limits: SemanticLimits,
    failure: Option<crate::Error>,
    snapshot_bytes: usize,
    operations: usize,
    pending: RunState,
    /// The match count of the last `find=` set.
    matched: Option<usize>,
    /// Coalesced items whose change a native run reported at its commit,
    /// by item index: their staging returned `false`.
    reported: Vec<(usize, bool)>,
}
impl fmt::Debug for Edit {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Edit")
            .field("operations", &self.operations)
            .finish_non_exhaustive()
    }
}

impl File {
    /// Batch inputs are an externally supplied stream.  A signed file is a
    /// protected write target, so reject it before asking the caller for even
    /// one item.  Ordinary `edit` retains its exact no-op exception because a
    /// closure can prove that it made no change; a batch cannot do that before
    /// consuming its stream.
    pub(crate) fn preflight_batch(&self) -> Result<()> {
        if !self.is_signed() {
            return Ok(());
        }
        check_source_for_replay(self)?;
        Err(crate::Error::signed(self.format().ok_or_else(pending)?))
    }

    /// Edit atomically through a closure, retaining a reversible patch and
    /// diagnostics. Integrates DOCX main-document writes, supported XLSX/XLSB
    /// cell and worksheet writes, immutable XLS cell writes, plus PPTX shape text,
    /// slide/text-box creation, slide ordering, top-level shape removal and
    /// dependency-free slide removal. Legacy PPT supports native shape text/anchor
    /// and slide visibility setters.
    ///
    /// # Errors
    /// Returns the first failed mutation with its zero-based item index, the
    /// closure error, source/protection failures, or a resource-limit error.
    /// The original handle is unchanged, including when the closure panics.
    ///
    /// ```
    /// # #[cfg(feature = "docx")]
    /// # {
    /// use litchi_core::FileFormat;
    /// use litchi_ops::{NewNode, create, props};
    /// let file = create(FileFormat::Docx)?;
    /// let commit = file.edit(|tx| {
    ///     let path = tx.add("/body", litchi_ops::NewNode::new(litchi_ops::ElementKind::Paragraph).prop(litchi_ops::keys::TEXT, "Hello"))?;
    ///     tx.set(&path, props! { litchi_ops::Key::wire("align") => "center" })?;
    ///     Ok(path)
    /// })?;
    /// assert!(commit.diagnostics().changed());
    /// let restored = commit.patch().inverse().apply(commit.file())?;
    /// assert_eq!(restored.to_bytes()?, file.to_bytes()?);
    /// # }
    /// # Ok::<(), litchi_ops::Error>(())
    /// ```
    pub fn edit<T>(&self, f: impl FnOnce(&mut Edit) -> Result<T>) -> Result<Commit<T>> {
        self.edit_with_options(EditOptions::default(), f)
    }

    /// [`Self::edit`] under caller-selected [`EditOptions`]: operation,
    /// retained-snapshot and format-specific target-expansion and staging
    /// limits.
    ///
    /// ```
    /// # #[cfg(feature = "docx")]
    /// # {
    /// use litchi_core::FileFormat;
    /// use litchi_ops::transaction::SemanticLimits;
    /// use litchi_ops::{Code, EditOptions, NewNode, create};
    ///
    /// let file = create(FileFormat::Docx)?;
    /// let options = EditOptions::new()
    ///     .semantic_limits(SemanticLimits::builder().max_operations(1)?.build()?);
    /// let error = file
    ///     .edit_with_options(options, |tx| {
    ///         tx.add("/body", litchi_ops::NewNode::new(litchi_ops::ElementKind::Paragraph).prop(litchi_ops::keys::TEXT, "one"))?;
    ///         tx.add("/body", litchi_ops::NewNode::new(litchi_ops::ElementKind::Paragraph).prop(litchi_ops::keys::TEXT, "two"))?;
    ///         Ok(())
    ///     })
    ///     .unwrap_err();
    /// assert_eq!(error.code(), Code::LimitExceeded);
    /// # }
    /// # Ok::<(), litchi_ops::Error>(())
    /// ```
    ///
    /// # Errors
    /// As [`Self::edit`]. A failed limit check discards the complete candidate.
    pub fn edit_with_options<T>(
        &self,
        options: EditOptions,
        f: impl FnOnce(&mut Edit) -> Result<T>,
    ) -> Result<Commit<T>> {
        self.edit_group(options, true, f)
    }

    pub(crate) fn edit_group<T>(
        &self,
        options: EditOptions,
        _atomic: bool,
        f: impl FnOnce(&mut Edit) -> Result<T>,
    ) -> Result<Commit<T>> {
        let limits = options.semantic_limits_value();
        let result = (|| {
            admit(self)?;
            let identity = Arc::new(());
            let mut edit = Edit {
                #[cfg(feature = "xlsx")]
                sort_source: match self {
                    File::Xlsx(handle) => Some((handle.clone(), Default::default())),
                    _ => None,
                },
                identity: Arc::clone(&identity),
                // Coalescers operate on the format leaf.  A signed facade
                // keeps the same signed disposition on that leaf, while the
                // outer wrapper remains the immutable transaction endpoint.
                current: transaction_owner(self),
                #[cfg(feature = "ppt")]
                ppt_removals: None,
                #[cfg(feature = "docx")]
                story_first: None,
                wire_item: None,
                #[cfg(feature = "doc")]
                doc_replay: false,
                #[cfg(feature = "rtf")]
                rtf_replay: false,
                #[cfg(feature = "odt")]
                odt_replay: false,
                #[cfg(feature = "odp")]
                odp_replay: false,
                steps: Steps::default(),
                limits,
                failure: None,
                snapshot_bytes: 0,
                operations: 0,
                pending: RunState::Idle,
                matched: None,
                reported: Vec::new(),
            };
            #[cfg(feature = "docx")]
            if _atomic && let File::Docx(file) = &mut edit.current {
                *file = file.begin_group();
            }
            let value = f(&mut edit);
            if let Some(error) = edit.failure {
                return Err(error);
            }
            let value = value?;
            if !Arc::ptr_eq(&identity, &edit.identity) {
                return Err(Error::PatchConflict.into());
            }
            edit.flush_pending()?;
            #[cfg(feature = "xlsx")]
            if let Some(Step {
                leaf: Leaf::Xlsx(last),
                ..
            }) = &edit.steps.last
                && last.check_settings_ownership
            {
                // Later commands can create metadata parts or alter links.
                last.target.validate_settings_ownership()?;
            }
            let changed = edit.steps.changed()?;
            if changed && self.is_signed() {
                return Err(crate::Error::signed(self.format().ok_or_else(pending)?));
            }
            #[cfg(feature = "docx")]
            if _atomic
                && changed
                && let File::Docx(file) = &mut edit.current
            {
                *file = file
                    .finish_group()
                    .map_err(|error| match edit.story_first {
                        Some(index) => error.with_item(index),
                        None => error,
                    })?;
            }
            // Canonical no-op collapse: public replay uses these endpoints,
            // including when a sequence of edits cancels out.
            let file = if changed { edit.current } else { self.clone() };
            let diagnostics = Diagnostics {
                changed,
                operations: edit.operations,
                commits: edit.steps.count,
                leaf_operations: edit.steps.leaf_operations,
                snapshot_bytes: edit.snapshot_bytes,
            };
            let patch = Patch {
                inner: Arc::new(History {
                    source: self.clone(),
                    target: file.clone(),
                    steps: edit.steps.count,
                    changed,
                }),
                inverse: false,
            };
            patch.check_sources()?;
            Ok(Commit::new(file, patch, diagnostics, value))
        })();
        if self.is_signed() {
            check_source_for_replay(self)?;
        } else {
            check_source(self)?;
        }
        result
    }
}

impl Edit {
    #[cfg(feature = "doc")]
    pub(crate) fn initialize_doc_fonts(&mut self, data: &str) -> Result<()> {
        let limits = self.limits.with_snapshot_budget(
            self.limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes),
        );
        self.execute(|file| {
            let File::Doc(handle) = file else {
                return Err(crate::Error::new(
                    Code::UnsupportedCapability,
                    "DOC font records require a blank DOC replay target",
                ));
            };
            wrap_doc(handle, handle.initialize_fonts(data, &limits)?, ())
        })
    }

    /// Read a required node from the current candidate.
    ///
    /// # Errors
    /// As [`File::get`], or the first previously failed mutation.
    pub fn get<'p>(&mut self, path: impl IntoPath<'p>) -> Result<crate::node::Node<'_>> {
        self.read_candidate()?.get(path)
    }
    /// Read an optional node from the current candidate.
    ///
    /// # Errors
    /// As [`File::find`], or the first previously failed mutation.
    pub fn find<'p>(&mut self, path: impl IntoPath<'p>) -> Result<Option<crate::node::Node<'_>>> {
        self.read_candidate()?.find(path)
    }

    pub(crate) fn read_candidate(&mut self) -> Result<&File> {
        self.check()?;
        self.flush_pending()?;
        Ok(&self.current)
    }
    /// Set properties atomically within this transaction.
    /// Consecutive direct paragraph/run formatting sets share a native edit.
    /// Distinct direct XLSX cell payload assignments also share a native edit.
    /// Distinct direct XLSB cell scalar assignments also share a native edit.
    /// Distinct direct XLS scalar sets, clears and removals share one native
    /// package edit. Repeated coordinates close that run and resolve again.
    /// Consecutive direct XLSB sheet visibility assignments to distinct tabs
    /// with one exact state also share one native structural edit. Hiding the
    /// active tab closes its run before the next command so intermediate view
    /// validation retains sequential semantics.
    /// Distinct direct PPTX shape text/geometry sets also share a native edit.
    /// Repeated PPTX shapes close their run before resolving partial properties.
    /// Distinct direct legacy PPT shape text/geometry sets share a native edit.
    /// Repeated targets and native operation limits close the run before replanning.
    /// Reads and selectors close pending runs; repeated XLSX cells and font
    /// assignments close the payload run.
    /// A successful call stages its assignments; native commit errors can surface
    /// at the next barrier or when the outer closure finishes, with the original
    /// mutation index. Any mutation or flush failure poisons the transaction.
    ///
    /// For DOCX `/revision`, the main story must succeed. Each secondary
    /// story part is reviewed in full or left unchanged, as in [`File::set`].
    /// Query `revision` on the result to list pending main-story changes.
    ///
    /// A `find` property searches the target's subtree, as [`File::set`]
    /// describes, in one native commit that never joins a coalesced run.
    ///
    /// # Errors
    /// As [`File::set`], with the mutation's item index and transaction limits.
    pub fn set<'p, 'v>(
        &mut self,
        _target: impl IntoTarget<'p>,
        _props: impl IntoProps<'v>,
    ) -> Result<()> {
        self.set_with_policy(_target, _props, false, None)
    }

    pub(crate) fn set_command<'p, 'v>(
        &mut self,
        target: impl IntoTarget<'p>,
        props: impl IntoProps<'v>,
        warnings: Option<(&mut Vec<crate::Error>, usize)>,
    ) -> Result<()> {
        self.set_with_policy(target, props, true, warnings)
    }

    fn set_with_policy<'p, 'v>(
        &mut self,
        _target: impl IntoTarget<'p>,
        _props: impl IntoProps<'v>,
        _command_text: bool,
        _warnings: Option<(&mut Vec<crate::Error>, usize)>,
    ) -> Result<()> {
        self.check()?;
        let index = self.operations;
        let result = (|| {
            if index >= self.limits.max_operations() {
                // A deferred native coalescer failure belongs to the earlier
                // wire item and must surface before this admission error.
                self.flush_pending()?;
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: index.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            let target = self.admit_argument(_target.into_target())?;
            let props = self.admit_argument(crate::Props::from_props(_props))?;
            if crate::find::requested(&props) {
                self.matched = Some(self.find_replace(&target, &props)?);
                return Ok(());
            }
            if self
                .coalesce_parsed(
                    &target,
                    &props,
                    index,
                    None,
                    crate::batch::Unsupported::Refuse,
                )?
                .is_some()
            {
                return Ok(());
            }
            // The direct path below is normally flushed by `execute`, but the
            // PPT planner needs the post-flush snapshot remainder before it
            // captures its native before image.
            self.flush_pending()?;
            #[cfg(feature = "ppt")]
            let remaining_snapshot = self
                .limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes);
            #[cfg(any(
                feature = "doc",
                feature = "odp",
                feature = "docx",
                feature = "xlsx",
                feature = "xlsb",
                feature = "xls",
                feature = "ppt",
                feature = "pptx",
                feature = "rtf",
                feature = "ods",
                feature = "odt",
                odf_objects,
                iwork_adapter
            ))]
            let operation_limits = self.limits.with_snapshot_budget(
                self.limits
                    .max_snapshot_bytes()
                    .saturating_sub(self.snapshot_bytes),
            );
            #[cfg(feature = "doc")]
            let doc_replay = self.doc_replay;
            #[cfg(feature = "odt")]
            let odt_replay = self.odt_replay;
            #[cfg(feature = "odp")]
            let odp_replay = self.odp_replay;
            #[cfg(feature = "ppt")]
            let removals = self.ppt_removals.take();
            #[cfg(feature = "xlsx")]
            let mut sort_source = self.sort_source.clone();
            let result = self.execute(|file| match file {
                #[cfg(feature = "doc")]
                File::Doc(handle) => wrap_doc(
                    handle,
                    handle.set_with_limits(target, props, &operation_limits, doc_replay)?,
                    (),
                ),
                #[cfg(feature = "odp")]
                File::Odp(handle) => wrap_odp(
                    handle,
                    handle.set_with_limits(target, props, &operation_limits, odp_replay)?,
                    (),
                ),
                #[cfg(feature = "docx")]
                File::Docx(handle) => {
                    let commit = if _command_text {
                        handle.set_command_with_limits(
                            &target,
                            props,
                            &operation_limits,
                            _warnings,
                        )?
                    } else {
                        handle.set_with_limits(&target, props, &operation_limits)?
                    };
                    wrap(handle, commit, ())
                },
                #[cfg(feature = "xlsx")]
                File::Xlsx(handle) => wrap_xlsx(
                    handle,
                    handle.set_with_prior(
                        target,
                        props,
                        &operation_limits,
                        sort_source.as_mut().zip(_warnings),
                    )?,
                    (),
                ),
                #[cfg(feature = "xlsb")]
                File::Xlsb(handle) => wrap_xlsb(
                    handle,
                    handle.set_with_limits(target, props, &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "xls")]
                File::Xls(handle) => wrap_xls(
                    handle,
                    handle.set_with_limits(target, props, &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "ppt")]
                File::Ppt(handle) => wrap_ppt(
                    handle,
                    handle.set_with_snapshot_budget(
                        target,
                        props,
                        &operation_limits,
                        remaining_snapshot,
                        removals.as_deref(),
                    )?,
                    (),
                ),
                #[cfg(feature = "pptx")]
                File::Pptx(handle) => wrap_pptx(
                    handle,
                    handle.set_with_limits(target, props, &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "rtf")]
                File::Rtf(handle) => wrap_rtf(
                    handle,
                    handle.set_with_limits(target, props, &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "ods")]
                File::Ods(handle) => wrap_ods(
                    handle,
                    handle.set_with_limits(target, props, &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "odt")]
                File::Odt(handle) | File::Oth(handle) | File::Odm(handle) => wrap_odt(
                    handle,
                    handle.set_with_limits(target, props, &operation_limits, odt_replay)?,
                    (),
                ),

                #[cfg(odf_objects)]
                File::Odg(handle)
                | File::Odc(handle)
                | File::Odi(handle)
                | File::Odb(handle)
                | File::Odf(handle) => wrap_object(
                    handle,
                    handle.set_with_limits(target, props, &operation_limits)?,
                    (),
                ),
                #[cfg(iwork_adapter)]
                File::Pages(handle) | File::Keynote(handle) | File::Numbers(handle) => wrap_iwork(
                    handle,
                    handle.set_with_limits(target, props, &operation_limits)?,
                    (),
                ),
                #[allow(unreachable_patterns)]
                _ => Err(pending()),
            });
            #[cfg(feature = "xlsx")]
            if result.is_ok() {
                self.sort_source = sort_source;
            }
            #[cfg(feature = "ppt")]
            {
                self.ppt_removals = removals;
            }
            result
        })();
        result.map_err(|error| self.poison(error, index))
    }
    /// Add an element and return its current canonical path.
    /// Later structural edits can change positional paths; the path is not a
    /// stable element identity.
    ///
    /// # Errors
    /// As [`File::add`], with the mutation's item index and transaction limits.
    pub fn add<'p, 'n>(
        &mut self,
        _parent: impl IntoPath<'p>,
        _node: impl IntoNode<'n>,
    ) -> Result<Path<'static>> {
        #[cfg(feature = "odt")]
        if matches!(self.current, File::Odt(_))
            && self.supports_coalesced_add()
            && self.operations < self.limits.max_operations()
        {
            self.check()?;
            let index = self.operations;
            return (|| {
                let parent = self.admit_argument(_parent.into_path())?;
                let node = self.admit_argument(_node.into_node())?;
                match self.append_odt(&parent, &node, index)? {
                    Some(path) => Ok(path),
                    None => self.add_command(parent, node),
                }
            })()
            .map_err(|error| self.poison(error, index));
        }
        #[cfg(feature = "docx")]
        if matches!(self.current, File::Docx(_)) {
            return self.add_docx(_parent, _node, false, self.operations);
        }
        #[cfg(feature = "keynote")]
        if matches!(self.current, File::Keynote(_)) {
            return self.add_keynote(_parent, _node);
        }
        // The leaf must receive the snapshot remainder after any coalesced
        // run has been published.  Passing the transaction-wide maximum here
        // lets a native add allocate its complete before/after capture and
        // only then fail in `execute`, which is too late for bounded-memory
        // admission.
        self.check()?;
        self.flush_pending()?;
        #[cfg(any(
            feature = "doc",
            feature = "odp",
            feature = "docx",
            feature = "xlsx",
            feature = "xlsb",
            feature = "xls",
            feature = "ppt",
            feature = "pptx",
            feature = "rtf",
            feature = "ods",
            feature = "odt",
            odf_objects,
            iwork_adapter
        ))]
        let operation_limits = self.limits.with_snapshot_budget(
            self.limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes),
        );
        self.execute(|file| match file {
            #[cfg(feature = "docx")]
            File::Docx(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap(handle, commit, path)
            },
            #[cfg(feature = "xls")]
            File::Xls(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_xls(handle, commit, path)
            },
            #[cfg(feature = "xlsx")]
            File::Xlsx(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_xlsx(handle, commit, path)
            },
            #[cfg(feature = "pptx")]
            File::Pptx(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_pptx(handle, commit, path)
            },
            #[cfg(feature = "xlsb")]
            File::Xlsb(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_xlsb(handle, commit, path)
            },
            #[cfg(feature = "rtf")]
            File::Rtf(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_rtf(handle, commit, path)
            },
            #[cfg(feature = "ods")]
            File::Ods(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_ods(handle, commit, path)
            },
            #[cfg(feature = "odt")]
            File::Odt(handle) | File::Oth(handle) | File::Odm(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_odt(handle, commit, path)
            },

            #[cfg(odf_objects)]
            File::Odg(handle)
            | File::Odc(handle)
            | File::Odi(handle)
            | File::Odb(handle)
            | File::Odf(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_object(handle, commit, path)
            },
            #[cfg(iwork_adapter)]
            File::Pages(handle) | File::Keynote(handle) | File::Numbers(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_iwork(handle, commit, path)
            },
            #[cfg(feature = "doc")]
            File::Doc(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_doc(handle, commit, path)
            },
            #[cfg(feature = "ppt")]
            File::Ppt(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_ppt(handle, commit, path)
            },
            #[cfg(feature = "odp")]
            File::Odp(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_odp(handle, commit, path)
            },
            #[allow(unreachable_patterns)]
            _ => Err(pending()),
        })
    }
    pub(crate) fn add_command<'p, 'n>(
        &mut self,
        _parent: impl IntoPath<'p>,
        _node: impl IntoNode<'n>,
    ) -> Result<Path<'static>> {
        #[cfg(feature = "docx")]
        if matches!(self.current, File::Docx(_)) {
            return self.add_docx(
                _parent,
                _node,
                true,
                self.wire_item.unwrap_or(self.operations),
            );
        }
        #[cfg(feature = "keynote")]
        if matches!(self.current, File::Keynote(_)) {
            return self.add_keynote(_parent, _node);
        }
        // Command batches share the same transaction budget as the public
        // route.  Flush a preceding coalesced step before deriving the
        // remainder so native add capture cannot temporarily exceed the
        // outer limit.
        self.check()?;
        self.flush_pending()?;
        #[cfg(any(
            feature = "doc",
            feature = "odp",
            feature = "docx",
            feature = "xlsx",
            feature = "xlsb",
            feature = "xls",
            feature = "ppt",
            feature = "pptx",
            feature = "rtf",
            feature = "ods",
            feature = "odt",
            odf_objects,
            iwork_adapter
        ))]
        let operation_limits = self.limits.with_snapshot_budget(
            self.limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes),
        );
        #[cfg(feature = "rtf")]
        let replay = self.rtf_replay;
        #[cfg(feature = "odp")]
        let odp_replay = self.odp_replay;
        self.execute(|file| match file {
            #[cfg(feature = "docx")]
            File::Docx(handle) => {
                let (commit, path) = handle.add_command_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap(handle, commit, path)
            },
            #[cfg(feature = "xls")]
            File::Xls(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_xls(handle, commit, path)
            },
            #[cfg(feature = "xlsx")]
            File::Xlsx(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_xlsx(handle, commit, path)
            },
            #[cfg(feature = "pptx")]
            File::Pptx(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_pptx(handle, commit, path)
            },
            #[cfg(feature = "xlsb")]
            File::Xlsb(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_xlsb(handle, commit, path)
            },
            #[cfg(feature = "rtf")]
            File::Rtf(handle) => {
                let (commit, path) = crate::format::rtf::write::add_command(
                    handle,
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                    replay,
                )?;
                wrap_rtf(handle, commit, path)
            },
            #[cfg(feature = "ods")]
            File::Ods(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_ods(handle, commit, path)
            },
            #[cfg(feature = "odt")]
            File::Odt(handle) | File::Oth(handle) | File::Odm(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_odt(handle, commit, path)
            },

            #[cfg(odf_objects)]
            File::Odg(handle)
            | File::Odc(handle)
            | File::Odi(handle)
            | File::Odb(handle)
            | File::Odf(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_object(handle, commit, path)
            },
            #[cfg(iwork_adapter)]
            File::Pages(handle) | File::Keynote(handle) | File::Numbers(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_iwork(handle, commit, path)
            },
            #[cfg(feature = "doc")]
            File::Doc(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_doc(handle, commit, path)
            },
            #[cfg(feature = "ppt")]
            File::Ppt(handle) => {
                let (commit, path) = handle.add_with_limits(
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                )?;
                wrap_ppt(handle, commit, path)
            },
            #[cfg(feature = "odp")]
            File::Odp(handle) => {
                let (commit, path) = crate::format::odp::write::add_with_limits(
                    handle,
                    _parent.into_path()?,
                    _node.into_node()?,
                    &operation_limits,
                    odp_replay,
                )?;
                wrap_odp(handle, commit, path)
            },
            #[allow(unreachable_patterns)]
            _ => Err(pending()),
        })
    }

    #[cfg(feature = "rtf")]
    pub(crate) fn rtf_appends(
        &mut self,
    ) -> Option<&mut crate::format::rtf::write::append::Appends> {
        match &mut self.pending {
            RunState::RtfAppends(run) => Some(run),
            _ => None,
        }
    }

    /// Add a command item through a format's coalescing path when one exists.
    ///
    /// The ordinary command executor isolates every item so a failed command
    /// can roll back independently. Keynote drawable additions are staged in
    /// one native run, so atomic batches offer them here before that isolation
    /// boundary. Formats without an add coalescer return `None` and retain
    /// their existing command route.
    pub(crate) fn coalesce_add<'p, 'n>(
        &mut self,
        parent: impl IntoPath<'p>,
        node: impl IntoNode<'n>,
        _item: usize,
    ) -> Result<Option<Path<'static>>> {
        #[cfg(feature = "ods")]
        if matches!(self.current, File::Ods(_)) {
            let node = node.into_node()?;
            if !node.kind_name().eq_ignore_ascii_case("chart") {
                return Ok(None);
            }
            let parent = parent.into_path()?;
            let path = if let RunState::OdsCells(run) = &mut self.pending
                && run.appending_charts()
            {
                run.chart(&parent, &node, _item)
            } else {
                self.flush_pending()?;
                let File::Ods(handle) = &self.current else {
                    return Err(pending());
                };
                let mut run = crate::format::ods::write::coalesce::Run::new(handle, &self.limits)?;
                let path = run.chart(&parent, &node, _item);
                if matches!(path, Ok(Some(_))) {
                    self.begin(RunState::OdsCells(run))?;
                }
                path
            };
            // Let ordinary admission handle warnings and retries for a refused item.
            if let Ok(Some(path)) = path {
                self.operations += 1;
                return Ok(Some(path));
            }
            return Ok(None);
        }
        #[cfg(feature = "odp")]
        if let File::Odp(handle) = &self.current {
            let parent = parent.into_path()?;
            let node = node.into_node()?;
            let path = if let RunState::Odp(run) = &mut self.pending {
                run.append(&parent, &node, &self.limits, _item, self.odp_replay)
            } else {
                let mut run = crate::format::odp::write::coalesce::Run::new(handle);
                let path = run.append(&parent, &node, &self.limits, _item, self.odp_replay);
                if path.is_some() {
                    self.begin(RunState::Odp(run))?;
                }
                path
            };
            self.operations += usize::from(path.is_some());
            return Ok(path);
        }
        #[cfg(feature = "xlsx")]
        if let File::Xlsx(handle) = &self.current {
            let parent = parent.into_path()?;
            let node = node.into_node()?;
            let Some((sheet, reference)) =
                crate::format::xlsx::data_bars::add_target(handle, &parent, &node)?
            else {
                return Ok(None);
            };
            let path = self
                .data_bars(_item)?
                .add(sheet, reference.as_deref(), node.props())?;
            self.operations += 1;
            return Ok(Some(path));
        }
        #[cfg(feature = "xlsb")]
        if matches!(self.current, File::Xlsb(_)) {
            let parent = parent.into_path()?;
            let node = node.into_node()?;
            return self.append_xlsb_chart(&parent, &node, _item);
        }
        #[cfg(feature = "rtf")]
        if let File::Rtf(handle) = &self.current {
            use crate::format::rtf::write::append::Appends;
            let mut handle = handle.clone();
            let parent = self.admit_argument(parent.into_path())?;
            let node = self.admit_argument(node.into_node())?;
            if let RunState::RtfAppends(run) = &self.pending
                && run.yields(&parent, &node)
            {
                self.flush_pending()?;
                if let File::Rtf(published) = &self.current {
                    handle = published.clone();
                }
            }
            if matches!(self.pending, RunState::Idle)
                && let Some(run) = Appends::start(&handle, &parent, &node, _item, self.rtf_replay)?
            {
                self.begin(RunState::RtfAppends(Box::new(run)))?;
            }
            if let RunState::RtfAppends(run) = &mut self.pending
                && let Some(path) = run.push(&parent, &node, &self.limits, _item)?
            {
                self.operations += 1;
                return Ok(Some(path));
            }
            return Ok(None);
        }
        #[cfg(feature = "odt")]
        if let File::Odt(_) = &self.current {
            let parent = self.admit_argument(parent.into_path())?;
            let node = self.admit_argument(node.into_node())?;
            return self.append_odt(&parent, &node, _item);
        }
        #[cfg(feature = "doc")]
        if matches!(self.current, File::Doc(_)) {
            use crate::format::doc::write::Appends;

            self.check()?;
            let parent = self.admit_argument(parent.into_path())?;
            let node = self.admit_argument(node.into_node())?;
            if !Appends::accepts(&parent, &node) {
                return Ok(None);
            }
            if self.operations >= self.limits.max_operations() {
                self.flush_pending()?;
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.saturating_add(1),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            if let RunState::DocAppends(run) = &mut self.pending
                && let Some(path) = run.push(&node)?
            {
                self.operations += 1;
                return Ok(Some(path));
            }
            self.flush_pending()?;
            let File::Doc(handle) = &self.current else {
                return Err(pending());
            };
            let budget = self
                .limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes);
            let mut run = Appends::new(
                handle,
                self.limits.with_snapshot_budget(budget),
                _item,
                self.doc_replay,
            )?;
            let path = run.push(&node)?;
            self.begin(RunState::DocAppends(run))?;
            self.operations += 1;
            return Ok(path);
        }
        #[cfg(feature = "docx")]
        if matches!(self.current, File::Docx(_)) {
            let parent = self.admit_argument(parent.into_path())?;
            let node = self.admit_argument(node.into_node())?;
            return self.append_docx(&parent, &node, true, _item);
        }
        #[cfg(feature = "keynote")]
        if matches!(self.current, File::Keynote(_)) {
            return self.add_keynote(parent, node).map(Some);
        }
        let _ = (parent, node);
        Ok(None)
    }

    #[cfg(feature = "odt")]
    fn append_odt(
        &mut self,
        parent: &crate::PathArg<'_>,
        node: &crate::NewNode<'_>,
        index: usize,
    ) -> Result<Option<Path<'static>>> {
        let path = if let RunState::Odt(run) = &mut self.pending
            && run.has_appends()
        {
            run.append(parent, node, index)?
        } else {
            self.flush_pending()?;
            let File::Odt(handle) = &self.current else {
                return Err(pending());
            };
            let mut run = crate::format::odt::write::coalesce::Run::new(handle, &self.limits)?;
            let path = run.append(parent, node, index)?;
            if path.is_some() {
                self.begin(RunState::Odt(run))?;
            }
            path
        };
        self.operations += usize::from(path.is_some());
        Ok(path)
    }

    #[cfg(feature = "odt")]
    pub(crate) fn legacy_odt_marks(&self) -> Result<bool> {
        self.current
            .odt_family()
            .map_or(Ok(false), |file| Ok(file.body()?.has_rebound_prefixes()))
    }

    pub(crate) fn appending_odt(&self) -> bool {
        #[cfg(feature = "odt")]
        if let RunState::Odt(run) = &self.pending {
            return run.has_appends();
        }
        false
    }

    /// Whether this edit currently owns a format with an add coalescer.
    pub(crate) fn supports_coalesced_add(&self) -> bool {
        #[cfg(feature = "ods")]
        if matches!(self.current, File::Ods(_)) && self.limits == SemanticLimits::default() {
            return true;
        }
        #[cfg(feature = "odp")]
        if matches!(self.current, File::Odp(_)) && self.limits == SemanticLimits::default() {
            return true;
        }
        #[cfg(feature = "xlsx")]
        if matches!(self.current, File::Xlsx(_)) {
            return true;
        }
        #[cfg(feature = "xlsb")]
        if matches!(self.current, File::Xlsb(_)) {
            return true;
        }
        #[cfg(feature = "rtf")]
        if matches!(self.current, File::Rtf(_)) {
            return true;
        }
        #[cfg(feature = "odt")]
        if matches!(self.current, File::Odt(_)) && self.limits == SemanticLimits::default() {
            return true;
        }
        #[cfg(feature = "doc")]
        if matches!(self.current, File::Doc(_)) {
            return true;
        }
        #[cfg(feature = "docx")]
        if matches!(self.current, File::Docx(_)) {
            return true;
        }
        #[cfg(feature = "keynote")]
        if matches!(self.current, File::Keynote(_)) {
            return true;
        }
        false
    }

    /// Remove selected elements from the current candidate.
    ///
    /// Distinct direct XLS removals share a native package edit with scalar
    /// setters. Repeated coordinates, ranges, queries and reads close the run.
    ///
    /// Consecutive direct XLSB cell removals on one worksheet share one
    /// native cell-values edit.  Complete-catalog sheet paths and homogeneous
    /// sheet queries use one native structural edit after any pending direct
    /// cell run is flushed; ranges, heterogeneous queries, and other targets
    /// retain the format handler's precise admission rules.
    ///
    /// # Errors
    /// As [`File::remove`], with the mutation's item index and transaction limits.
    pub fn remove<'p>(&mut self, _target: impl IntoTarget<'p>) -> Result<()> {
        self.check()?;
        let index = self.operations;
        let result = (|| {
            if index >= self.limits.max_operations() {
                // A deferred native coalescer failure belongs to the earlier
                // wire item and must surface before this admission error.
                self.flush_pending()?;
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: index.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            let target = self.admit_argument(_target.into_target())?;
            if self.coalesce_remove_parsed(&target, index)?.is_some() {
                return Ok(());
            }
            // The ordinary path below is flushed again by `execute`; do it
            // here so the leaf sees the post-flush snapshot remainder while
            // it preflights its native before image.
            self.flush_pending()?;
            #[cfg(any(
                feature = "doc",
                feature = "odp",
                feature = "docx",
                feature = "xlsx",
                feature = "xlsb",
                feature = "xls",
                feature = "ppt",
                feature = "pptx",
                feature = "rtf",
                feature = "ods",
                feature = "odt",
                odf_objects,
                iwork_adapter
            ))]
            let operation_limits = self.limits.with_snapshot_budget(
                self.limits
                    .max_snapshot_bytes()
                    .saturating_sub(self.snapshot_bytes),
            );
            self.execute(|file| match file {
                #[cfg(feature = "docx")]
                File::Docx(handle) => wrap(
                    handle,
                    handle.remove_with_limits(target.clone(), &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "xlsx")]
                File::Xlsx(handle) => wrap_xlsx(
                    handle,
                    handle.remove_with_limits(target.clone(), &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "xlsb")]
                File::Xlsb(handle) => wrap_xlsb(
                    handle,
                    handle.remove_with_limits(target.clone(), &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "xls")]
                File::Xls(handle) => wrap_xls(
                    handle,
                    handle.remove_with_limits(target.clone(), &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "ppt")]
                File::Ppt(handle) => wrap_ppt(
                    handle,
                    handle.remove_with_limits(target.clone(), &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "pptx")]
                File::Pptx(handle) => wrap_pptx(
                    handle,
                    handle.remove_with_limits(target.clone(), &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "rtf")]
                File::Rtf(handle) => wrap_rtf(
                    handle,
                    handle.remove_with_limits(target.clone(), &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "ods")]
                File::Ods(handle) => wrap_ods(
                    handle,
                    handle.remove_with_limits(target.clone(), &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "odt")]
                File::Odt(handle) | File::Oth(handle) | File::Odm(handle) => wrap_odt(
                    handle,
                    handle.remove_with_limits(target.clone(), &operation_limits)?,
                    (),
                ),

                #[cfg(odf_objects)]
                File::Odg(handle)
                | File::Odc(handle)
                | File::Odi(handle)
                | File::Odb(handle)
                | File::Odf(handle) => wrap_object(
                    handle,
                    handle.remove_with_limits(target.clone(), &operation_limits)?,
                    (),
                ),
                #[cfg(iwork_adapter)]
                File::Pages(handle) | File::Keynote(handle) | File::Numbers(handle) => wrap_iwork(
                    handle,
                    handle.remove_with_limits(target.clone(), &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "doc")]
                File::Doc(handle) => wrap_doc(
                    handle,
                    handle.remove_with_limits(target.clone(), &operation_limits)?,
                    (),
                ),
                #[cfg(feature = "odp")]
                File::Odp(handle) => wrap_odp(
                    handle,
                    handle.remove_with_limits(target.clone(), &operation_limits)?,
                    (),
                ),
                #[allow(unreachable_patterns)]
                _ => Err(pending()),
            })
        })();
        result.map_err(|error| self.poison(error, index))
    }

    /// Try to stage a direct XLS or XLSB cell removal in the pending native cell
    /// edit.  Range and query removals close the run and use the full
    /// worksheet-grouping path, while consecutive direct removals on one
    /// worksheet share one native transaction.
    fn coalesce_remove_parsed(
        &mut self,
        target: &crate::TargetArg<'_>,
        index: usize,
    ) -> Result<Option<bool>> {
        #[cfg(feature = "docx")]
        if matches!(self.current, File::Docx(_))
            && let Some(path) = target.path()
        {
            return self.reorder_docx(path, None, index);
        }
        #[cfg(feature = "xlsb")]
        if let File::Xlsb(_) = &self.current {
            self.publish_unless(|run| matches!(run, RunState::XlsbCells(_)))?;
            let planned = match &self.pending {
                RunState::XlsbCells(run) => run.remove_plan(target, &self.limits),
                _ => {
                    let File::Xlsb(handle) = &self.current else {
                        return Err(pending());
                    };
                    handle.remove_plan(target, &self.limits)
                },
            };
            if planned.is_err() {
                // An earlier deferred native failure takes precedence over
                // admission failure in the following command.
                self.flush_pending()?;
            }
            let Some(plan) = planned? else {
                return Ok(None);
            };
            if matches!(
                &self.pending,
                RunState::XlsbCells(run) if run.requires_barrier(&plan, &self.limits)
            ) {
                self.flush_pending()?;
            }
            let changed = match &mut self.pending {
                RunState::XlsbCells(run) => run.stage(plan, index)?,
                _ => {
                    let File::Xlsb(handle) = &self.current else {
                        return Err(pending());
                    };
                    let mut run = crate::format::xlsb::write::coalesce::Run::new(
                        handle,
                        plan.target.sheet,
                        &self.limits,
                        self.limits
                            .max_snapshot_bytes()
                            .saturating_sub(self.snapshot_bytes),
                    )?;
                    let staged = run.stage(plan, index);
                    self.begin(RunState::XlsbCells(run))?;
                    staged?
                },
            };
            self.operations += 1;
            return Ok(Some(changed));
        }
        #[cfg(feature = "xls")]
        if let File::Xls(_) = &self.current {
            let planned = match &self.pending {
                RunState::XlsCells(run) => run.remove_plan(target, &self.limits),
                _ => {
                    let File::Xls(handle) = &self.current else {
                        return Err(pending());
                    };
                    handle.remove_plan(target, &self.limits)
                },
            };
            if planned.is_err() {
                // An earlier deferred native failure takes precedence over
                // admission failure in the following command.
                self.flush_pending()?;
            }
            let Some(mut plan) = planned? else {
                return Ok(None);
            };
            if self.operations >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            if matches!(
                &self.pending,
                RunState::XlsCells(run) if run.requires_barrier(&plan, &self.limits)
            ) {
                self.flush_pending()?;
                let File::Xls(handle) = &self.current else {
                    return Err(pending());
                };
                let Some(replanned) = handle.remove_plan(target, &self.limits)? else {
                    return Ok(None);
                };
                plan = replanned;
            }
            let (had_prior, staged) = match &mut self.pending {
                RunState::XlsCells(run) => (run.first_index().is_some(), run.stage(plan, index)),
                _ => {
                    let File::Xls(handle) = &self.current else {
                        return Err(pending());
                    };
                    let mut run = crate::format::xls::write::coalesce::Run::new(
                        handle,
                        &self.limits,
                        self.limits
                            .max_snapshot_bytes()
                            .saturating_sub(self.snapshot_bytes),
                    )?;
                    let staged = (run.first_index().is_some(), run.stage(plan, index));
                    self.begin(RunState::XlsCells(run))?;
                    staged
                },
            };
            let changed = match staged {
                Ok(changed) => changed,
                Err(error) => {
                    // Native staging is failure-atomic. Publish the earlier
                    // prefix first so its deferred error keeps wire precedence.
                    if had_prior {
                        self.flush_pending()?;
                        if xls_staging_full(&error) {
                            return self.coalesce_remove_parsed(target, index);
                        }
                    }
                    return Err(error);
                },
            };
            self.operations += 1;
            return Ok(Some(changed));
        }
        #[cfg(feature = "rtf")]
        if matches!(self.current, File::Rtf(_)) {
            return self.coalesce_rtf_removal(target, index);
        }
        let _ = (target, index);
        Ok(None)
    }

    /// Stage consecutive RTF removals whose original indices are known.
    #[cfg(feature = "rtf")]
    fn coalesce_rtf_removal(
        &mut self,
        target: &crate::TargetArg<'_>,
        index: usize,
    ) -> Result<Option<bool>> {
        use crate::format::rtf::write::removal::Removals;
        self.publish_unless(|run| matches!(run, RunState::RtfRemovals(run) if !run.is_full()))?;
        let File::Rtf(handle) = &self.current else {
            return Err(pending());
        };
        let planned = match &self.pending {
            RunState::RtfRemovals(run) => run.plan(target, &self.limits),
            _ => Removals::new(handle).plan(target, &self.limits),
        };
        let Some(removal) = planned else {
            // Resolve other paths against the published candidate.
            self.flush_pending()?;
            return Ok(None);
        };
        match &mut self.pending {
            RunState::RtfRemovals(run) => run.stage(removal, index),
            _ => {
                let File::Rtf(current) = &self.current else {
                    return Err(pending());
                };
                let mut run = Removals::new(current);
                run.stage(removal, index);
                self.begin(RunState::RtfRemovals(run))?;
            },
        }
        self.operations += 1;
        Ok(Some(true))
    }
    /// Move an element, resolving its path against the current candidate.
    ///
    /// # Errors
    /// As [`File::move_to`], with the mutation's item index and transaction limits.
    pub fn move_to<'p, 'q>(
        &mut self,
        _path: impl IntoPath<'p>,
        _to: impl IntoPlacement<'q>,
    ) -> Result<()> {
        self.check()?;
        #[cfg(feature = "docx")]
        if matches!(self.current, File::Docx(_)) {
            let index = self.operations;
            let result = (|| {
                self.admit_docx_operation()?;
                let path = self.admit_argument(_path.into_path())?;
                let to = self.admit_argument(_to.into_placement())?;
                if self.reorder_docx(&path, Some(&to), index)?.is_some() {
                    return Ok(());
                }
                self.flush_pending()?;
                let limits = self.limits.with_snapshot_budget(
                    self.limits
                        .max_snapshot_bytes()
                        .saturating_sub(self.snapshot_bytes),
                );
                self.execute(|file| {
                    let File::Docx(handle) = file else {
                        return Err(pending());
                    };
                    wrap(handle, handle.move_to_with_limits(path, to, &limits)?, ())
                })
            })();
            return result.map_err(|error| self.poison(error, index));
        }
        self.flush_pending()?;
        #[cfg(any(
            feature = "doc",
            feature = "odp",
            feature = "docx",
            feature = "xlsx",
            feature = "xlsb",
            feature = "xls",
            feature = "ppt",
            feature = "pptx",
            feature = "rtf",
            feature = "ods",
            feature = "odt",
            odf_objects,
            iwork_adapter
        ))]
        let remaining_snapshot = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        #[cfg(any(
            feature = "doc",
            feature = "odp",
            feature = "docx",
            feature = "xlsx",
            feature = "xlsb",
            feature = "xls",
            feature = "ppt",
            feature = "pptx",
            feature = "rtf",
            feature = "ods",
            feature = "odt",
            odf_objects,
            iwork_adapter
        ))]
        let operation_limits = self.limits.with_snapshot_budget(remaining_snapshot);
        self.execute(|file| match file {
            #[cfg(feature = "docx")]
            File::Docx(handle) => wrap(
                handle,
                handle.move_to_with_limits(
                    _path.into_path()?,
                    _to.into_placement()?,
                    &operation_limits,
                )?,
                (),
            ),
            #[cfg(feature = "xls")]
            File::Xls(handle) => wrap_xls(
                handle,
                handle.move_to_with_limits(
                    _path.into_path()?,
                    _to.into_placement()?,
                    &operation_limits,
                )?,
                (),
            ),
            #[cfg(feature = "xlsx")]
            File::Xlsx(handle) => wrap_xlsx(
                handle,
                handle.move_to_with_limits(
                    _path.into_path()?,
                    _to.into_placement()?,
                    &operation_limits,
                )?,
                (),
            ),
            #[cfg(feature = "xlsb")]
            File::Xlsb(handle) => wrap_xlsb(
                handle,
                handle.move_to_with_limits(
                    _path.into_path()?,
                    _to.into_placement()?,
                    &operation_limits,
                )?,
                (),
            ),
            #[cfg(feature = "ppt")]
            File::Ppt(handle) => wrap_ppt(
                handle,
                handle.move_to_with_limits(
                    _path.into_path()?,
                    _to.into_placement()?,
                    &operation_limits,
                )?,
                (),
            ),
            #[cfg(feature = "pptx")]
            File::Pptx(handle) => wrap_pptx(
                handle,
                handle.move_to_with_limits(
                    _path.into_path()?,
                    _to.into_placement()?,
                    &operation_limits,
                )?,
                (),
            ),
            #[cfg(feature = "rtf")]
            File::Rtf(handle) => wrap_rtf(
                handle,
                handle.move_to_with_limits(
                    _path.into_path()?,
                    _to.into_placement()?,
                    &operation_limits,
                )?,
                (),
            ),
            #[cfg(feature = "ods")]
            File::Ods(handle) => wrap_ods(
                handle,
                handle.move_to_with_limits(
                    _path.into_path()?,
                    _to.into_placement()?,
                    &operation_limits,
                )?,
                (),
            ),
            #[cfg(feature = "odt")]
            File::Odt(handle) | File::Oth(handle) | File::Odm(handle) => wrap_odt(
                handle,
                handle.move_to_with_limits(
                    _path.into_path()?,
                    _to.into_placement()?,
                    &operation_limits,
                )?,
                (),
            ),

            #[cfg(odf_objects)]
            File::Odg(handle)
            | File::Odc(handle)
            | File::Odi(handle)
            | File::Odb(handle)
            | File::Odf(handle) => wrap_object(
                handle,
                handle.move_to_with_limits(
                    _path.into_path()?,
                    _to.into_placement()?,
                    &operation_limits,
                )?,
                (),
            ),
            #[cfg(iwork_adapter)]
            File::Pages(handle) | File::Keynote(handle) | File::Numbers(handle) => wrap_iwork(
                handle,
                handle.move_to_with_limits(
                    _path.into_path()?,
                    _to.into_placement()?,
                    &operation_limits,
                )?,
                (),
            ),
            #[cfg(feature = "doc")]
            File::Doc(handle) => wrap_doc(
                handle,
                handle.move_to_with_limits(
                    _path.into_path()?,
                    _to.into_placement()?,
                    &operation_limits,
                )?,
                (),
            ),
            #[cfg(feature = "odp")]
            File::Odp(handle) => wrap_odp(
                handle,
                handle.move_to_with_limits(
                    _path.into_path()?,
                    _to.into_placement()?,
                    &operation_limits,
                )?,
                (),
            ),
            #[allow(unreachable_patterns)]
            _ => Err(pending()),
        })
    }
    /// Swap two elements of the current candidate.
    ///
    /// # Errors
    /// As [`File::swap`], with the mutation's item index and transaction limits.
    pub fn swap<'p, 'q>(&mut self, _a: impl IntoPath<'p>, _b: impl IntoPath<'q>) -> Result<()> {
        self.check()?;
        self.flush_pending()?;
        #[cfg(any(
            feature = "doc",
            feature = "odp",
            feature = "docx",
            feature = "xlsx",
            feature = "xlsb",
            feature = "xls",
            feature = "ppt",
            feature = "pptx",
            feature = "rtf",
            feature = "ods",
            feature = "odt",
            odf_objects,
            iwork_adapter
        ))]
        let remaining_snapshot = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        #[cfg(any(
            feature = "doc",
            feature = "odp",
            feature = "docx",
            feature = "xlsx",
            feature = "xlsb",
            feature = "xls",
            feature = "ppt",
            feature = "pptx",
            feature = "rtf",
            feature = "ods",
            feature = "odt",
            odf_objects,
            iwork_adapter
        ))]
        let operation_limits = self.limits.with_snapshot_budget(remaining_snapshot);
        self.execute(|file| match file {
            #[cfg(feature = "docx")]
            File::Docx(handle) => wrap(
                handle,
                handle.swap_with_limits(_a.into_path()?, _b.into_path()?, &operation_limits)?,
                (),
            ),
            #[cfg(feature = "xls")]
            File::Xls(handle) => wrap_xls(
                handle,
                handle.swap_with_limits(_a.into_path()?, _b.into_path()?, &operation_limits)?,
                (),
            ),
            #[cfg(feature = "xlsx")]
            File::Xlsx(handle) => wrap_xlsx(
                handle,
                handle.swap_with_limits(_a.into_path()?, _b.into_path()?, &operation_limits)?,
                (),
            ),
            #[cfg(feature = "xlsb")]
            File::Xlsb(handle) => wrap_xlsb(
                handle,
                handle.swap_with_limits(_a.into_path()?, _b.into_path()?, &operation_limits)?,
                (),
            ),
            #[cfg(feature = "ppt")]
            File::Ppt(handle) => wrap_ppt(
                handle,
                handle.swap_with_limits(_a.into_path()?, _b.into_path()?, &operation_limits)?,
                (),
            ),
            #[cfg(feature = "pptx")]
            File::Pptx(handle) => wrap_pptx(
                handle,
                handle.swap_with_limits(_a.into_path()?, _b.into_path()?, &operation_limits)?,
                (),
            ),
            #[cfg(feature = "rtf")]
            File::Rtf(handle) => wrap_rtf(
                handle,
                handle.swap_with_limits(_a.into_path()?, _b.into_path()?, &operation_limits)?,
                (),
            ),
            #[cfg(feature = "ods")]
            File::Ods(handle) => wrap_ods(
                handle,
                handle.swap_with_limits(_a.into_path()?, _b.into_path()?, &operation_limits)?,
                (),
            ),
            #[cfg(feature = "odt")]
            File::Odt(handle) | File::Oth(handle) | File::Odm(handle) => wrap_odt(
                handle,
                handle.swap_with_limits(_a.into_path()?, _b.into_path()?, &operation_limits)?,
                (),
            ),

            #[cfg(odf_objects)]
            File::Odg(handle)
            | File::Odc(handle)
            | File::Odi(handle)
            | File::Odb(handle)
            | File::Odf(handle) => wrap_object(
                handle,
                handle.swap_with_limits(_a.into_path()?, _b.into_path()?, &operation_limits)?,
                (),
            ),
            #[cfg(iwork_adapter)]
            File::Pages(handle) | File::Keynote(handle) | File::Numbers(handle) => wrap_iwork(
                handle,
                handle.swap_with_limits(_a.into_path()?, _b.into_path()?, &operation_limits)?,
                (),
            ),
            #[cfg(feature = "doc")]
            File::Doc(handle) => wrap_doc(
                handle,
                handle.swap_with_limits(_a.into_path()?, _b.into_path()?, &operation_limits)?,
                (),
            ),
            #[cfg(feature = "odp")]
            File::Odp(handle) => wrap_odp(
                handle,
                handle.swap_with_limits(_a.into_path()?, _b.into_path()?, &operation_limits)?,
                (),
            ),
            #[allow(unreachable_patterns)]
            _ => Err(pending()),
        })
    }
    /// Command-channel entry to the shared write coordinator. Only proven
    /// operation families join; other commands first close the pending run.
    pub(crate) fn coalesce_set(
        &mut self,
        _target: &str,
        _props: &crate::Props<'_>,
        _index: usize,
    ) -> Result<Option<bool>> {
        self.coalesce_set_with_policy(_target, _props, _index, crate::batch::Unsupported::Refuse)
    }

    pub(crate) fn coalesce_set_with_policy(
        &mut self,
        _target: &str,
        _props: &crate::Props<'_>,
        _index: usize,
        unsupported: crate::batch::Unsupported,
    ) -> Result<Option<bool>> {
        self.check()?;
        let target = match _target.into_target() {
            Ok(target) => target,
            Err(error) => {
                self.flush_pending()?;
                return Err(error);
            },
        };
        self.coalesce_parsed(&target, _props, _index, Some(_target), unsupported)
    }

    /// Command-channel entry to the shared XLSB cell-removal coordinator.
    /// Only a direct cell path joins the pending native run; ranges, queries,
    /// and other formats return `None` so the ordinary dispatcher can handle
    /// them after closing the run.
    pub(crate) fn coalesce_remove(&mut self, _target: &str, _index: usize) -> Result<Option<bool>> {
        self.check()?;
        let target = match _target.into_target() {
            Ok(target) => target,
            Err(error) => {
                self.flush_pending()?;
                return Err(error);
            },
        };
        self.coalesce_remove_parsed(&target, _index)
    }

    fn coalesce_parsed(
        &mut self,
        _target: &crate::TargetArg<'_>,
        _props: &crate::Props<'_>,
        _index: usize,
        _spelling: Option<&str>,
        _unsupported: crate::batch::Unsupported,
    ) -> Result<Option<bool>> {
        if crate::find::requested(_props) {
            // A find resolves its whole scope: it never joins a native run.
            self.flush_pending()?;
            return Ok(None);
        }
        #[cfg(feature = "doc")]
        if let RunState::DocAppends(run) = &mut self.pending {
            if self.operations < self.limits.max_operations()
                && run.join_run(_spelling, _props, _index)?
            {
                self.operations += 1;
                return Ok(Some(true));
            }
            self.flush_pending()?;
        }
        #[cfg(feature = "doc")]
        if let File::Doc(handle) = self.current.clone() {
            // A body paragraph's ordinal is stable across text replacement,
            // so direct `text` assignments can share one variable-width leaf
            // edit. Queries and non-text properties close the run before the
            // ordinary setter resolves them against the published candidate.
            let planned = match &self.pending {
                RunState::Doc(run) => run.plan(_spelling, _target, _props, self.doc_replay),
                _ => handle.paragraph_plan(_target, _props, self.doc_replay),
            };
            if planned.is_err() {
                self.flush_pending()?;
            }
            let Some(plan) = planned? else {
                if matches!(self.pending, RunState::Doc(_)) {
                    self.flush_pending()?;
                }
                return Ok(None);
            };
            if self.operations >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            let stage = |run: &mut crate::format::doc::write::Run| {
                let changed = run.stage(plan, _index, _spelling, _props)?;
                Ok::<_, crate::Error>((changed, run.snapshot_bytes()?))
            };
            let staged = match &mut self.pending {
                RunState::Doc(run) => stage(run),
                _ => {
                    let mut run = crate::format::doc::write::Run::new(
                        &handle,
                        &self.limits,
                        self.limits
                            .max_snapshot_bytes()
                            .saturating_sub(self.snapshot_bytes),
                    )?;
                    let staged = stage(&mut run);
                    self.begin(RunState::Doc(run))?;
                    staged
                },
            };
            let (changed, run_bytes) = staged?;
            let bytes = self.snapshot_bytes.saturating_add(run_bytes);
            if bytes > self.limits.max_snapshot_bytes() {
                return Err(Error::Limit {
                    kind: LimitKind::SnapshotBytes,
                    observed: bytes,
                    maximum: self.limits.max_snapshot_bytes(),
                }
                .into());
            }
            self.operations += 1;
            return Ok(Some(changed));
        }
        #[cfg(feature = "docx")]
        if matches!(self.current, File::Docx(_)) {
            self.publish_unless(|run| matches!(run, RunState::DocxFormatting(_)))?;
        }
        #[cfg(feature = "docx")]
        if let File::Docx(handle) = &self.current {
            // The shared paragraph/run `text` key always closes this family.
            // Let its ordinary handler resolve and admit once, including mixed
            // text/formatting calls. The native setter check remains defensive
            // for any future text alias that is not recognized by this hint.
            //
            // The exception is `text` alone on a direct body paragraph: its
            // ordinal is stable across text replacement, so it joins the
            // run. A run that has replaced text closes before any target it
            // cannot prove against its base.
            let text = _props
                .iter()
                .any(|(key, _)| key.eq_ignore_ascii_case("text"));
            let run = match &self.pending {
                RunState::DocxFormatting(run) => Some(run),
                _ => None,
            };
            let planned = match (run, text) {
                (Some(run), true) => run.text_plan(_target, _props),
                (None, true) => handle.text_plan(_target, _props),
                (Some(run), false) => run.formatting_plan(_spelling, _target, _props),
                (None, false) => handle.formatting_plan(_target, _props),
            };
            if run.is_some_and(|run| run.has_text())
                && planned.as_ref().map_or(true, |plan| {
                    plan.as_ref()
                        .is_none_or(|plan| !run.is_some_and(|run| run.admits(plan)))
                })
            {
                // Resolve against the published candidate instead.
                self.flush_pending()?;
                return Ok(None);
            }
            let Some(plan) = planned? else {
                return Ok(None);
            };
            if self.operations >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            if matches!(
                &self.pending,
                RunState::DocxFormatting(run) if plan.operation_bound() > run.remaining_operations()
            ) {
                self.flush_pending()?;
            }
            let stage = |run: &mut crate::format::docx::write::coalesce::Run| {
                let changed = run.stage(plan, _index, _spelling)?;
                Ok::<_, crate::Error>((changed, run.snapshot_bytes()?))
            };
            let staged = match &mut self.pending {
                RunState::DocxFormatting(run) => stage(run),
                _ => {
                    let File::Docx(handle) = &self.current else {
                        return Err(pending());
                    };
                    let mut run =
                        crate::format::docx::write::coalesce::Run::new_with_snapshot_budget(
                            handle,
                            self.limits
                                .max_snapshot_bytes()
                                .saturating_sub(self.snapshot_bytes),
                        )?;
                    let staged = stage(&mut run);
                    self.begin(RunState::DocxFormatting(run))?;
                    staged
                },
            };
            let (changed, run_bytes) = staged?;
            let bytes = self.snapshot_bytes.saturating_add(run_bytes);
            if bytes > self.limits.max_snapshot_bytes() {
                return Err(Error::Limit {
                    kind: LimitKind::SnapshotBytes,
                    observed: bytes,
                    maximum: self.limits.max_snapshot_bytes(),
                }
                .into());
            }
            self.operations += 1;
            return Ok(Some(changed));
        }
        #[cfg(feature = "rtf")]
        if matches!(self.current, File::Rtf(_)) {
            use crate::format::rtf::write::append::Appends;
            if Appends::sets(_target, _props) {
                self.publish_unless(|run| matches!(run, RunState::RtfAppends(_)))?;
                for _ in 0..2 {
                    if let File::Rtf(handle) = &self.current
                        && matches!(self.pending, RunState::Idle)
                    {
                        let run = Appends::stories(handle, _index, self.rtf_replay)?;
                        self.begin(RunState::RtfAppends(Box::new(run)))?;
                    }
                    if let RunState::RtfAppends(run) = &mut self.pending
                        && let Some(changed) = run.set(_target, _props, _index, &self.limits)?
                    {
                        self.operations += 1;
                        return Ok(Some(changed));
                    }
                    // The pending additions belong to the body.
                    self.flush_pending()?;
                }
                return Ok(None);
            }
            // A set closes pending picture removals and additions.
            self.publish_unless(|run| matches!(run, RunState::Rtf(_)))?;
            use crate::format::rtf::write::coalesce;
            if _props.is_empty() || !coalesce::direct_candidate(_target, _props)? {
                self.flush_pending()?;
                return Ok(None);
            }
            if self.operations >= self.limits.max_operations() {
                self.flush_pending()?;
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.saturating_add(1),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            if let RunState::Rtf(run) = &mut self.pending {
                match run.push(_target, _props, _index) {
                    Ok(Some(changed)) => {
                        self.operations += 1;
                        return Ok(Some(changed));
                    },
                    // The batch can retry admission without this key. The
                    // preceding run has not consumed any part of this item.
                    Err(error)
                        if _spelling.is_some() && error.code() == Code::UnsupportedProperty =>
                    {
                        return Err(error);
                    },
                    // Resolve errors on the preceding items first. A published
                    // edit may create the target or free the staging budget.
                    Ok(None) => self.flush_pending()?,
                    Err(error) => {
                        self.flush_pending()?;
                        if !matches!(error.code(), Code::PathNotFound | Code::LimitExceeded) {
                            return Err(error);
                        }
                    },
                }
            }
            let File::Rtf(handle) = &self.current else {
                return Err(pending());
            };
            let Some(mut run) = coalesce::Run::new(handle, &self.limits)? else {
                return Ok(None);
            };
            let Some(changed) = run.push(_target, _props, _index)? else {
                return Ok(None);
            };
            self.begin(RunState::Rtf(run))?;
            self.operations += 1;
            return Ok(Some(changed));
        }
        #[cfg(feature = "pages")]
        if let File::Pages(handle) = &self.current {
            // Paragraph `text` sets keep every paragraph's position, so a
            // run of them shares one leaf paragraph transaction per section.
            let plan = match crate::format::iwork::pages::plan(handle, _target, _props) {
                Ok(Some(plan)) => plan,
                Ok(None) => {
                    if matches!(self.pending, RunState::Pages(_)) {
                        self.flush_pending()?;
                    }
                    return Ok(None);
                },
                Err(error) => {
                    self.flush_pending()?;
                    return Err(error);
                },
            };
            if self.operations >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            let changed = match &mut self.pending {
                RunState::Pages(run) => run.stage(plan, _index)?,
                _ => {
                    let File::Pages(handle) = &self.current else {
                        return Err(pending());
                    };
                    let mut run = crate::format::iwork::pages::Run::new(handle, &self.limits);
                    let staged = run.stage(plan, _index);
                    self.begin(RunState::Pages(run))?;
                    staged?
                },
            };
            self.operations += 1;
            return Ok(Some(changed));
        }
        #[cfg(feature = "keynote")]
        if let File::Keynote(handle) = self.current.clone() {
            // Direct text, paragraph, frame and visibility sets join one
            // run: one slide-drawable commit plus one commit per text. A
            // run holding new slides publishes first.
            let plan = match &mut self.pending {
                // The run memoizes the paths it resolved.
                RunState::Keynote(run) if run.accepts_sets() => run.plan_set(_target, _props),
                RunState::Keynote(_) => None,
                _ => crate::format::iwork::keynote::coalesce::plan_set(&handle, _target, _props),
            };
            let Some(mut node) = plan else {
                if matches!(self.pending, RunState::Keynote(_)) {
                    self.flush_pending()?;
                }
                return Ok(None);
            };
            if self.operations >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            let mut handle = handle;
            let barrier = match &mut self.pending {
                RunState::Keynote(run) => run.requires_barrier(node, _props),
                _ => false,
            };
            if barrier {
                // Publish the run, then plan on its result.
                self.flush_pending()?;
                let File::Keynote(current) = self.current.clone() else {
                    return Err(pending());
                };
                let Some(replanned) =
                    crate::format::iwork::keynote::coalesce::plan_set(&current, _target, _props)
                else {
                    return Ok(None);
                };
                (node, handle) = (replanned, current);
            }
            let changed = match &mut self.pending {
                RunState::Keynote(run) => run.stage_set(node, _props, _index)?,
                _ => {
                    let mut run = crate::format::iwork::keynote::Run::new(&handle, &self.limits);
                    let staged = run.stage_set(node, _props, _index);
                    self.begin(RunState::Keynote(run))?;
                    staged?
                },
            };
            self.operations += 1;
            return Ok(Some(changed));
        }
        // Closure edits cannot look ahead to distinguish a single
        // paragraph format from a group of sets sharing one style.
        #[cfg(feature = "odt")]
        if _spelling.is_none() && self.appending_odt() {
            self.flush_pending()?;
        }
        #[cfg(feature = "odt")]
        if let Some(handle) = self.current.odt_family().cloned() {
            // A run plans every set against its base handle (the current
            // candidate until the run is flushed). A set the run cannot plan
            // runs on its own after the run is published.
            let mut planned =
                crate::format::odt::write::plan(&handle, _target, _props, &self.limits);
            if let RunState::Odt(run) = &self.pending
                && match &planned {
                    Ok(Some(plan)) => run.requires_barrier(plan),
                    _ => run.has_appends(),
                }
            {
                self.flush_pending()?;
                let handle = self.current.odt_family().ok_or_else(pending)?;
                planned = crate::format::odt::write::plan(handle, _target, _props, &self.limits);
            }
            let Ok(Some(plan)) = planned else {
                self.flush_pending()?;
                return Ok(None);
            };
            if self.operations >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            let staged = match &mut self.pending {
                RunState::Odt(run) => run.stage(plan, _index),
                _ => {
                    let Some(handle) = self.current.odt_family() else {
                        return Err(pending());
                    };
                    let mut run =
                        crate::format::odt::write::coalesce::Run::new(handle, &self.limits)?;
                    let staged = run.stage(plan, _index);
                    self.begin(RunState::Odt(run))?;
                    staged
                },
            };
            let changed = match staged {
                Ok(changed) => changed,
                Err(error) => {
                    self.flush_pending()?;
                    return Err(error);
                },
            };
            self.operations += 1;
            return Ok(Some(changed));
        }
        #[cfg(feature = "xlsb")]
        if let File::Xlsb(_) = &self.current {
            let sheet_shape = crate::format::xlsb::write::sheet_state_shape(_target, _props);
            if sheet_shape {
                // Sheet resolution must see the candidate after a pending run
                // of cells or charts: these native owners share no transaction.
                self.publish_unless(|run| matches!(run, RunState::XlsbSheets(_)))?;
                let mut planned = {
                    let File::Xlsb(handle) = &self.current else {
                        return Err(pending());
                    };
                    match &self.pending {
                        RunState::XlsbSheets(run) => run.sheet_plan(_target, _props, &self.limits),
                        _ => handle.sheet_plan(_target, _props, &self.limits),
                    }
                };
                if planned.is_err() {
                    // An earlier deferred native failure takes precedence over
                    // this command's setter admission error.
                    self.flush_pending()?;
                    let File::Xlsb(handle) = &self.current else {
                        return Err(pending());
                    };
                    planned = handle.sheet_plan(_target, _props, &self.limits);
                }
                let Some(mut plan) = planned? else {
                    return Ok(None);
                };
                if self.operations >= self.limits.max_operations() {
                    return Err(Error::Limit {
                        kind: LimitKind::Operations,
                        observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                        maximum: self.limits.max_operations(),
                    }
                    .into());
                }
                let barrier = (|| -> Result<Option<(bool, bool)>> {
                    let RunState::XlsbSheets(run) = &self.pending else {
                        return Ok(None);
                    };
                    let requires_barrier = run.requires_barrier(&plan, &self.limits);
                    let hides_last_visible = (!requires_barrier)
                        .then(|| run.would_hide_last_visible(&plan))
                        .transpose()?
                        .unwrap_or(false);
                    Ok(Some((requires_barrier, hides_last_visible)))
                })();
                if barrier.is_err() {
                    self.flush_pending()?;
                }
                let barrier = barrier?;
                if let Some((requires_barrier, hides_last_visible)) = barrier {
                    if requires_barrier {
                        self.flush_pending()?;
                        let File::Xlsb(handle) = &self.current else {
                            return Err(pending());
                        };
                        plan = handle
                            .sheet_plan(_target, _props, &self.limits)?
                            .ok_or_else(|| {
                                crate::Error::new(
                                    Code::InternalError,
                                    "XLSB sheet visibility plan disappeared after flush",
                                )
                                .with_format(litchi_core::FileFormat::Xlsb)
                            })?;
                    } else if hides_last_visible {
                        let error = crate::Error::new(
                            Code::InvalidArgument,
                            "a workbook must retain a visible sheet",
                        )
                        .with_format(litchi_core::FileFormat::Xlsb);
                        // Flush first so a deferred native view/source failure
                        // from an earlier item wins over this admission error.
                        self.flush_pending()?;
                        return Err(error);
                    }
                }
                let (had_prior, staged) = match &mut self.pending {
                    RunState::XlsbSheets(run) => {
                        (run.first_index().is_some(), run.stage(plan, _index))
                    },
                    _ => {
                        let File::Xlsb(handle) = &self.current else {
                            return Err(pending());
                        };
                        let mut run = crate::format::xlsb::write::sheet_coalesce::Run::new(
                            handle,
                            plan.state,
                            &self.limits,
                            self.limits
                                .max_snapshot_bytes()
                                .saturating_sub(self.snapshot_bytes),
                        )?;
                        let staged = (run.first_index().is_some(), run.stage(plan, _index));
                        self.begin(RunState::XlsbSheets(run))?;
                        staged
                    },
                };
                let changed = match staged {
                    Ok(changed) => changed,
                    Err(error) => {
                        if had_prior {
                            self.flush_pending()?;
                        }
                        return Err(error);
                    },
                };
                self.operations += 1;
                return Ok(Some(changed));
            }

            // A cell plan must resolve against the package published by a run
            // of sheets or charts, never against its stale pre-edit snapshot.
            self.publish_unless(|run| matches!(run, RunState::XlsbCells(_)))?;
            let planned = match &self.pending {
                RunState::XlsbCells(run) => run.cell_plan(_target, _props, &self.limits),
                _ => {
                    let File::Xlsb(handle) = &self.current else {
                        return Err(pending());
                    };
                    handle.cell_plan(_target, _props, &self.limits)
                },
            };
            if planned.is_err() {
                // An earlier deferred native failure takes precedence over
                // admission failure in the following command.
                self.flush_pending()?;
            }
            let Some(plan) = planned? else {
                return Ok(None);
            };
            if self.operations >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            if matches!(
                &self.pending,
                RunState::XlsbCells(run) if run.requires_barrier(&plan, &self.limits)
            ) {
                self.flush_pending()?;
            }
            let changed = match &mut self.pending {
                RunState::XlsbCells(run) => run.stage(plan, _index)?,
                _ => {
                    let File::Xlsb(handle) = &self.current else {
                        return Err(pending());
                    };
                    let mut run = crate::format::xlsb::write::coalesce::Run::new(
                        handle,
                        plan.target.sheet,
                        &self.limits,
                        self.limits
                            .max_snapshot_bytes()
                            .saturating_sub(self.snapshot_bytes),
                    )?;
                    let staged = run.stage(plan, _index);
                    self.begin(RunState::XlsbCells(run))?;
                    staged?
                },
            };
            self.operations += 1;
            return Ok(Some(changed));
        }
        #[cfg(feature = "xls")]
        if let File::Xls(_) = &self.current {
            let planned = match &self.pending {
                RunState::XlsCells(run) => run.cell_plan(_target, _props, &self.limits),
                _ => {
                    let File::Xls(handle) = &self.current else {
                        return Err(pending());
                    };
                    handle.cell_plan(_target, _props, &self.limits)
                },
            };
            if planned.is_err() {
                // An earlier deferred native failure takes precedence over
                // admission failure in the following command.
                self.flush_pending()?;
            }
            let Some(mut plan) = planned? else {
                return Ok(None);
            };
            if self.operations >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            if matches!(
                &self.pending,
                RunState::XlsCells(run) if run.requires_barrier(&plan, &self.limits)
            ) {
                self.flush_pending()?;
                let File::Xls(handle) = &self.current else {
                    return Err(pending());
                };
                let Some(replanned) = handle.cell_plan(_target, _props, &self.limits)? else {
                    return Ok(None);
                };
                plan = replanned;
            }
            if plan.unchanged_format() {
                self.operations += 1;
                return Ok(Some(false));
            }
            let (had_prior, staged) = match &mut self.pending {
                RunState::XlsCells(run) => (run.first_index().is_some(), run.stage(plan, _index)),
                _ => {
                    let File::Xls(handle) = &self.current else {
                        return Err(pending());
                    };
                    let mut run = crate::format::xls::write::coalesce::Run::new(
                        handle,
                        &self.limits,
                        self.limits
                            .max_snapshot_bytes()
                            .saturating_sub(self.snapshot_bytes),
                    )?;
                    let staged = (run.first_index().is_some(), run.stage(plan, _index));
                    self.begin(RunState::XlsCells(run))?;
                    staged
                },
            };
            let changed = match staged {
                Ok(changed) => changed,
                Err(error) => {
                    // Native staging is failure-atomic. Publish the earlier
                    // prefix first so its deferred error keeps wire precedence.
                    if had_prior {
                        self.flush_pending()?;
                        if xls_staging_full(&error) {
                            return self.coalesce_parsed(
                                _target,
                                _props,
                                _index,
                                _spelling,
                                _unsupported,
                            );
                        }
                    }
                    return Err(error);
                },
            };
            self.operations += 1;
            return Ok(Some(changed));
        }
        #[cfg(feature = "numbers")]
        if let File::Numbers(handle) = &self.current {
            let planned = match &mut self.pending {
                RunState::NumbersCells(run) => run.cell_plan(_target, _props),
                _ => handle.numbers_cell_plan(_target, _props, None),
            };
            if planned.is_err() {
                self.flush_pending()?;
            }
            let Some(mut plan) = planned? else {
                if matches!(self.pending, RunState::NumbersCells(_)) {
                    self.flush_pending()?;
                }
                return Ok(None);
            };
            if self.operations >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            if matches!(&self.pending, RunState::NumbersCells(run) if run.requires_barrier(&plan)) {
                self.flush_pending()?;
                let File::Numbers(handle) = &self.current else {
                    return Err(pending());
                };
                let Some(replanned) = handle.numbers_cell_plan(_target, _props, None)? else {
                    return Ok(None);
                };
                plan = replanned;
            }
            let changed = match &mut self.pending {
                RunState::NumbersCells(run) => run.stage(plan, _index)?,
                _ => {
                    let File::Numbers(handle) = &self.current else {
                        return Err(pending());
                    };
                    let mut run =
                        crate::format::iwork::numbers::coalesce::Run::new(handle, &self.limits)?;
                    let staged = run.stage(plan, _index);
                    self.begin(RunState::NumbersCells(run))?;
                    staged?
                },
            };
            self.operations += 1;
            return Ok(Some(changed));
        }
        #[cfg(feature = "ods")]
        if let File::Ods(_) = &self.current {
            let planned = match &self.pending {
                RunState::OdsCells(run) => run.cell_plan(_target, _props, &self.limits),
                _ => {
                    let File::Ods(handle) = &self.current else {
                        return Err(pending());
                    };
                    handle.cell_plan(_target, _props, &self.limits)
                },
            };
            if planned.is_err() {
                // An earlier deferred native failure takes precedence over
                // admission failure in the following command.
                self.flush_pending()?;
            }
            let Some(mut plan) = planned? else {
                return Ok(None);
            };
            if self.operations >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            if matches!(
                &self.pending,
                RunState::OdsCells(run) if run.requires_barrier(&plan, &self.limits)
            ) {
                self.flush_pending()?;
                let File::Ods(handle) = &self.current else {
                    return Err(pending());
                };
                let Some(replanned) = handle.cell_plan(_target, _props, &self.limits)? else {
                    return Ok(None);
                };
                plan = replanned;
            }
            let changed = match &mut self.pending {
                RunState::OdsCells(run) => run.stage(plan, _index)?,
                _ => {
                    let File::Ods(handle) = &self.current else {
                        return Err(pending());
                    };
                    let mut run =
                        crate::format::ods::write::coalesce::Run::new(handle, &self.limits)?;
                    let staged = run.stage(plan, _index);
                    self.begin(RunState::OdsCells(run))?;
                    staged?
                },
            };
            self.operations += 1;
            return Ok(Some(changed));
        }
        #[cfg(feature = "xlsx")]
        if let File::Xlsx(handle) = &self.current {
            if let Some((sheet, index)) =
                crate::format::xlsx::data_bars::set_target(handle, _target, _props)?
            {
                let run = self.data_bars(_index)?;
                if run.holds(sheet, index)? {
                    let changed = run.set(sheet, index, _props)?;
                    self.operations += 1;
                    return Ok(Some(changed));
                }
                // The ordinary path names the missing rule.
                self.flush_pending()?;
                return Ok(None);
            }
            if matches!(self.pending, RunState::DataBars(..)) {
                self.flush_pending()?;
                return Ok(None);
            }
            let planned = match &self.pending {
                RunState::XlsxCells(run) => run.cell_plan(_target, _props, &self.limits),
                _ => handle.cell_plan_with_snapshot_limit(
                    _target,
                    _props,
                    &self.limits,
                    self.limits
                        .max_snapshot_bytes()
                        .saturating_sub(self.snapshot_bytes),
                ),
            };
            if planned.is_err() {
                // An earlier deferred native failure takes precedence over
                // admission failure in the following command.
                self.flush_pending()?;
            }
            let Some(mut plan) = planned? else {
                return Ok(None);
            };
            if self.operations >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            if let RunState::XlsxCells(run) = &mut self.pending
                && run.requires_barrier(&plan, &self.limits)
            {
                self.flush_pending()?;
            }
            let changed = match &mut self.pending {
                RunState::XlsxCells(run) => run.stage(plan, _index),
                _ => {
                    let File::Xlsx(handle) = &self.current else {
                        return Err(pending());
                    };
                    let promoted_source = plan.take_promoted_source();
                    let mut run = crate::format::xlsx::write::coalesce::Run::new(
                        handle,
                        &self.limits,
                        self.limits
                            .max_snapshot_bytes()
                            .saturating_sub(self.snapshot_bytes),
                        promoted_source,
                    )?;
                    let staged = run.stage(plan, _index);
                    self.begin(RunState::XlsxCells(run))?;
                    staged
                },
            }
            .map_err(|error| crate::format::xlsx::write::payload_error(error, _props))?;
            self.operations += 1;
            return Ok(Some(changed));
        }
        #[cfg(feature = "pptx")]
        if matches!(self.current, File::Pptx(_)) {
            let plan = self.plan_pptx(_target, _props);
            let Some(plan) = self.admit_argument(plan)? else {
                return Ok(None);
            };
            // A mixed-slide property may turn out to be branch-owned
            // only at publication. Warning mode needs the isolated item
            // to retry its remaining assignments.
            if _unsupported == crate::batch::Unsupported::Warn && plan.mixed_key.is_some() {
                return Ok(None);
            }
            return self.stage_pptx(plan, _target, _props, _index);
        }
        #[cfg(feature = "ppt")]
        if let File::Ppt(handle) = &self.current {
            let planned = match &mut self.pending {
                RunState::PptShapes(run) => run.shape_plan(_target, _props, &self.limits),
                _ => handle.shape_plan(_target, _props, &self.limits),
            };
            let planned = if planned.is_err() {
                // Preserve an earlier deferred native failure's wire index.
                self.flush_pending()?;
                // The run can have changed the text that this command replaces.
                let File::Ppt(handle) = &self.current else {
                    return Err(pending());
                };
                handle.shape_plan(_target, _props, &self.limits)
            } else {
                planned
            };
            let Some(mut plan) = planned? else {
                return Ok(None);
            };
            if self.operations >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            if matches!(
                &self.pending,
                RunState::PptShapes(run) if run.requires_barrier(&plan, &self.limits)
            ) {
                self.flush_pending()?;
                // A repeated shape may merge partial geometry with earlier
                // assignments. Resolve it again against the published run.
                let File::Ppt(handle) = &self.current else {
                    return Err(pending());
                };
                let Some(replanned) = handle.shape_plan(_target, _props, &self.limits)? else {
                    return Ok(None);
                };
                plan = replanned;
            }
            let changed = match &mut self.pending {
                RunState::PptShapes(run) => run.stage(plan, _index)?,
                _ => {
                    let File::Ppt(handle) = &self.current else {
                        return Err(pending());
                    };
                    let mut run = crate::format::ppt::write::coalesce::Run::new(
                        handle,
                        &self.limits,
                        self.limits
                            .max_snapshot_bytes()
                            .saturating_sub(self.snapshot_bytes),
                    )?;
                    let staged = run.stage(plan, _index);
                    self.begin(RunState::PptShapes(run))?;
                    staged?
                },
            };
            self.operations += 1;
            return Ok(Some(changed));
        }
        #[cfg(feature = "odp")]
        if let File::Odp(handle) = &self.current {
            // Sets resolve against the pending run's base: the run holds
            // only sets that do not change any positional address.
            let planned = match &self.pending {
                RunState::Odp(run) => {
                    run.base()
                        .set_plan(_target, _props, &self.limits, self.odp_replay)
                },
                _ => handle.set_plan(_target, _props, &self.limits, self.odp_replay),
            };
            let planned = if planned.is_err() && matches!(&self.pending, RunState::Odp(_)) {
                // An earlier set of the run may have removed the reason for
                // the refusal. Publishing the run also reports a failure of
                // its own under the right item.
                self.flush_pending()?;
                let File::Odp(handle) = &self.current else {
                    return Err(pending());
                };
                handle.set_plan(_target, _props, &self.limits, self.odp_replay)
            } else {
                planned
            };
            let Some(mut plan) = planned? else {
                return Ok(None);
            };
            if self.operations >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            if matches!(
                &self.pending,
                RunState::Odp(run) if run.requires_barrier(&plan, &self.limits)
            ) {
                self.flush_pending()?;
                let File::Odp(handle) = &self.current else {
                    return Err(pending());
                };
                let Some(replanned) =
                    handle.set_plan(_target, _props, &self.limits, self.odp_replay)?
                else {
                    return Ok(None);
                };
                plan = replanned;
            }
            let changed = match &mut self.pending {
                RunState::Odp(run) => run.stage(plan, _index)?,
                _ => {
                    let File::Odp(handle) = &self.current else {
                        return Err(pending());
                    };
                    let mut run = crate::format::odp::write::coalesce::Run::new(handle);
                    let changed = run.stage(plan, _index)?;
                    self.begin(RunState::Odp(run))?;
                    changed
                },
            };
            self.operations += 1;
            return Ok(Some(changed));
        }
        #[cfg(odf_objects)]
        if let Some(handle) = self.current.odf_tree() {
            // Sets resolve against the pending run's base: the run holds
            // only sets that change no address and read no pending value.
            let planned = match &self.pending {
                RunState::OdfTree(run) => run.base().set_plan(_target, _props),
                _ => handle.set_plan(_target, _props),
            };
            if planned.is_err() {
                self.flush_pending()?;
            }
            let Some(mut node) = planned? else {
                self.flush_pending()?;
                return Ok(None);
            };
            if self.operations >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            if matches!(
                &self.pending,
                RunState::OdfTree(run) if run.requires_barrier(node, _props, &self.limits)
            ) {
                self.flush_pending()?;
                let Some(handle) = self.current.odf_tree() else {
                    return Err(pending());
                };
                let Some(replanned) = handle.set_plan(_target, _props)? else {
                    return Ok(None);
                };
                node = replanned;
            }
            match &mut self.pending {
                RunState::OdfTree(run) => run.stage(node, _props, _index),
                _ => {
                    let Some(handle) = self.current.odf_tree() else {
                        return Err(pending());
                    };
                    let mut run = crate::format::odf_tree::coalesce::Run::new(handle);
                    run.stage(node, _props, _index);
                    self.begin(RunState::OdfTree(run))?;
                },
            }
            self.operations += 1;
            return Ok(Some(true));
        }
        Ok(None)
    }

    /// `Idle --> Kind(run)`: hold a new run. The caller has published any
    /// run of another kind. If it has not, the transaction fails: the staged
    /// work must not be dropped, and the new run was planned without it.
    #[cfg(any(
        feature = "doc",
        feature = "docx",
        feature = "rtf",
        feature = "odt",
        feature = "xlsx",
        feature = "xlsb",
        feature = "xls",
        feature = "pptx",
        feature = "ppt",
        feature = "odp",
        feature = "ods",
        odf_objects,
        feature = "numbers",
        feature = "pages",
        feature = "keynote"
    ))]
    fn begin(&mut self, run: RunState) -> Result<()> {
        self.check_published()?;
        self.pending = run;
        Ok(())
    }

    /// Fail the transaction if a run is still pending.
    fn check_published(&mut self) -> Result<()> {
        if matches!(self.pending, RunState::Idle) {
            return Ok(());
        }
        let error = crate::Error::new(
            Code::InternalError,
            "staged commands were not published before the next edit",
        );
        Err(self.poison(error, self.operations))
    }

    /// Publish the pending run unless `joins` accepts it. A command names the
    /// runs it can extend, so that a run of any other kind is published
    /// before the command is planned.
    #[cfg(any(feature = "docx", feature = "rtf", feature = "xlsb"))]
    fn publish_unless(&mut self, joins: fn(&RunState) -> bool) -> Result<()> {
        if joins(&self.pending) {
            return Ok(());
        }
        self.flush_pending()
    }

    /// `Kind(run) --> Idle`: publish the pending run as one step of the
    /// transaction. A failure poisons the transaction with the item index of
    /// the run's first command.
    pub(crate) fn flush_pending(&mut self) -> Result<()> {
        if matches!(self.pending, RunState::Idle) {
            // The common case: do not move the state out to learn that.
            return Ok(());
        }
        let result = std::mem::take(&mut self.pending)
            .commit(&self.limits)
            .and_then(|published| {
                let Some(Published {
                    first,
                    step,
                    #[cfg(feature = "xls")]
                    rest,
                    reported,
                }) = published
                else {
                    return Ok(());
                };
                self.admit_published(step, reported)
                    .map_err(|error| (error, first))?;
                #[cfg(feature = "xls")]
                if let Some(mut parts) = rest {
                    // Each part is appended before the next one is built, so
                    // only one intermediate workbook is in memory.
                    while let Some((index, commit)) =
                        parts.next().map_err(|error| (error, first))?
                    {
                        let before = commit.before.clone();
                        wrap_xls(&before, commit, ())
                            .and_then(|(step, ())| self.admit_published(step, Vec::new()))
                            .map_err(|error| (error, Some(index)))?;
                    }
                }
                Ok(())
            });
        result.map_err(|(error, index)| {
            self.poison(error, index.or(self.wire_item).unwrap_or(self.operations))
        })
    }

    /// Charge and append the step of a published run.
    fn admit_published(&mut self, step: Step, reported: Vec<(usize, bool)>) -> Result<()> {
        self.check_published()?;
        let bytes = self.snapshot_bytes.saturating_add(step.snapshot_bytes);
        if bytes > self.limits.max_snapshot_bytes() {
            return Err(Error::Limit {
                kind: LimitKind::SnapshotBytes,
                observed: bytes,
                maximum: self.limits.max_snapshot_bytes(),
            }
            .into());
        }
        self.reported
            .try_reserve(reported.len())
            .map_err(|source| Error::Allocation { source })?;
        self.reported.extend(reported);
        self.current = step.after.clone();
        self.steps.push(step);
        self.snapshot_bytes = bytes;
        Ok(())
    }

    /// The rollback point of an isolated command. The pending run is `Idle`:
    /// the caller has just published it.
    fn savepoint(&mut self) -> Savepoint {
        Savepoint {
            current: self.current.clone(),
            steps: std::mem::take(&mut self.steps),
            snapshot_bytes: self.snapshot_bytes,
            operations: self.operations,
        }
    }

    /// Discard everything staged or published since `savepoint`, including
    /// the pending run of whatever kind.
    fn rollback_to(&mut self, savepoint: Savepoint) {
        let Savepoint {
            current,
            steps,
            snapshot_bytes,
            operations,
        } = savepoint;
        self.pending = RunState::Idle;
        self.current = current;
        self.steps = steps;
        self.snapshot_bytes = snapshot_bytes;
        self.operations = operations;
    }

    /// Isolate one command without allowing its poison or candidate to escape.
    /// The outer closure still owns the complete batch and its final source fence.
    pub(crate) fn isolated<T>(
        &mut self,
        operation: impl FnOnce(&mut Self) -> Result<T>,
    ) -> Result<(T, bool)> {
        let mut operation = Some(operation);
        let mut value = None;
        let changed = self.isolate(&mut |edit| {
            if let Some(operation) = operation.take() {
                value = Some(operation(edit)?);
            }
            Ok(())
        })?;
        value.map(|value| (value, changed)).ok_or_else(pending)
    }

    /// The part of [`isolated`](Self::isolated) that is the same for every
    /// command: whether the command changed the file.
    fn isolate(&mut self, operation: &mut dyn FnMut(&mut Self) -> Result<()>) -> Result<bool> {
        self.check()?;
        self.flush_pending()?;
        let mut savepoint = self.savepoint();
        #[cfg(feature = "docx")]
        let story_first = self.story_first;
        let reported = self.reported.len();
        let result = operation(self).and_then(|()| {
            self.check()?;
            self.flush_pending()?;
            self.steps.changed()
        });
        // The isolated command's change is its steps'.
        self.reported.truncate(reported);
        let result = match self.failure.take() {
            Some(error) => Err(error),
            None => result,
        };
        if result.is_err() {
            self.rollback_to(savepoint);
            #[cfg(feature = "docx")]
            {
                self.story_first = story_first;
            }
        } else {
            savepoint.steps.append(std::mem::take(&mut self.steps));
            self.steps = savepoint.steps;
        }
        result
    }

    /// The match count of the last `find=` set, taken.
    pub(crate) fn take_matched(&mut self) -> Option<usize> {
        self.matched.take()
    }

    /// The changes native runs reported at their commits, by item index,
    /// taken: the items' staging returned `false`. Flush the pending run
    /// first to include it.
    pub(crate) fn take_reported(&mut self) -> Vec<(usize, bool)> {
        std::mem::take(&mut self.reported)
    }

    /// A `set` whose properties name `find`: one native commit over the
    /// target's subtree, returning the match count.
    fn find_replace(
        &mut self,
        target: &crate::TargetArg<'_>,
        props: &crate::Props<'_>,
    ) -> Result<usize> {
        let spec = match crate::find::Spec::admit(props) {
            Ok(spec) => spec,
            Err(error) => {
                self.flush_pending()?;
                return Err(error);
            },
        };
        // Native find adapters capture their source before returning a step;
        // hand them the post-flush remainder so that capture is rejected
        // before a private editor is allocated.
        self.flush_pending()?;
        let limits = self.limits.with_snapshot_budget(
            self.limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes),
        );
        let _ = (target, &spec, &limits);
        #[cfg(feature = "xls")]
        if matches!(self.current, File::Xls(_)) {
            return self.execute_steps(|file| match file {
                File::Xls(handle) => {
                    let (commits, matched) = crate::format::xls::write::find::find_replace(
                        handle, target, &spec, props, &limits,
                    )?;
                    Ok((xls_steps(commits)?, matched))
                },
                _ => Err(crate::find::unsupported(file)),
            });
        }
        self.execute(|file| match file {
            #[cfg(feature = "docx")]
            File::Docx(handle) => {
                let (commit, matched) = handle.find_replace(target, &spec, &limits)?;
                wrap(handle, commit, matched)
            },
            #[cfg(feature = "xlsx")]
            File::Xlsx(handle) => {
                let (commit, matched) = handle.find_replace(target, &spec, &limits)?;
                wrap_xlsx(handle, commit, matched)
            },
            #[cfg(feature = "pptx")]
            File::Pptx(handle) => {
                let (commit, matched) = handle.find_replace(target, &spec, &limits)?;
                wrap_pptx(handle, commit, matched)
            },
            #[cfg(feature = "rtf")]
            File::Rtf(handle) => {
                let (commit, matched) = handle.find_replace(target, &spec, &limits)?;
                wrap_rtf(handle, commit, matched)
            },
            #[cfg(feature = "doc")]
            File::Doc(handle) => {
                let (commit, matched) = handle.find_replace(target, &spec, &limits)?;
                wrap_doc(handle, commit, matched)
            },
            #[cfg(feature = "xlsb")]
            File::Xlsb(handle) => {
                let (commit, matched) =
                    crate::format::xlsb::write::find::find_replace(handle, target, &spec, &limits)?;
                wrap_xlsb(handle, commit, matched)
            },
            #[cfg(feature = "ods")]
            File::Ods(handle) => {
                let (commit, matched) =
                    crate::format::ods::write::find::find_replace(handle, target, &spec, &limits)?;
                wrap_ods(handle, commit, matched)
            },
            #[cfg(feature = "odt")]
            File::Odt(handle) | File::Oth(handle) | File::Odm(handle) => {
                let (commit, matched) =
                    crate::format::odt::write::find::find_replace(handle, target, &spec, &limits)?;
                wrap_odt(handle, commit, matched)
            },
            #[cfg(feature = "odp")]
            File::Odp(handle) => {
                let (commit, matched) =
                    crate::format::odp::write::find::find_replace(handle, target, &spec, &limits)?;
                wrap_odp(handle, commit, matched)
            },
            #[cfg(feature = "ppt")]
            File::Ppt(handle) => {
                let (commit, matched) =
                    crate::format::ppt::write::find::find_replace(handle, target, &spec, &limits)?;
                wrap_ppt(handle, commit, matched)
            },
            #[cfg(iwork_adapter)]
            File::Pages(handle) | File::Keynote(handle) | File::Numbers(handle) => {
                let (commit, matched) = handle.find_replace(target, &spec, &limits)?;
                wrap_iwork(handle, commit, matched)
            },
            _ => Err(crate::find::unsupported(file)),
        })
    }

    #[cfg(feature = "docx")]
    pub(crate) fn reorder_docx(
        &mut self,
        path: &crate::PathArg<'_>,
        to: Option<&crate::Placement<'_>>,
        index: usize,
    ) -> Result<Option<bool>> {
        use crate::format::docx::reorder::{Run, ordinal};
        let Some(position) = ordinal(path) else {
            return Ok(None);
        };
        if !matches!(
            to,
            None | Some(
                crate::Placement::Position(_) | crate::Placement::Start | crate::Placement::End
            )
        ) {
            return Ok(None);
        }
        self.admit_docx_operation()?;
        let changed = if let RunState::DocxReorder(run) = &mut self.pending {
            run.stage(position, to)?
        } else {
            self.flush_pending()?;
            let File::Docx(handle) = &self.current else {
                return Ok(None);
            };
            let budget = self
                .limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes);
            let Some(mut run) = Run::new(handle, path, budget, index)? else {
                return Ok(None);
            };
            let changed = run.stage(position, to)?;
            if changed.is_some() {
                self.begin(RunState::DocxReorder(run))?;
            }
            changed
        };
        if changed.is_some() {
            self.operations += 1;
        } else {
            self.flush_pending()?;
        }
        Ok(changed)
    }

    // Arguments may be parsed before a coalesced edit is published. Its
    // failure still belongs to the earlier mutation.
    fn admit_argument<T>(&mut self, value: Result<T>) -> Result<T> {
        value.or_else(|error| self.flush_pending().and(Err(error)))
    }

    #[cfg(feature = "docx")]
    pub(crate) fn admit_docx_operation(&mut self) -> Result<()> {
        if self.operations >= self.limits.max_operations() {
            self.flush_pending()?;
            return Err(Error::Limit {
                kind: LimitKind::Operations,
                observed: self.operations.saturating_add(1),
                maximum: self.limits.max_operations(),
            }
            .into());
        }
        Ok(())
    }

    #[cfg(feature = "docx")]
    fn add_docx<'p, 'n>(
        &mut self,
        parent: impl IntoPath<'p>,
        node: impl IntoNode<'n>,
        command: bool,
        item: usize,
    ) -> Result<Path<'static>> {
        self.check()?;
        let result = (|| {
            self.admit_docx_operation()?;
            let parent = self.admit_argument(parent.into_path())?;
            let node = self.admit_argument(node.into_node())?;
            self.add_docx_parsed(parent, node, command, item)
        })();
        result.map_err(|error| self.poison(error, item))
    }

    #[cfg(feature = "docx")]
    fn add_docx_parsed(
        &mut self,
        parent: crate::PathArg<'_>,
        node: crate::NewNode<'_>,
        command: bool,
        item: usize,
    ) -> Result<Path<'static>> {
        if let Some(path) = self.append_docx(&parent, &node, command, item)? {
            return Ok(path);
        }

        // The history keeps the first source and the latest result, so a
        // later run or paragraph holds only the bytes it inserts.
        let inserts = self.snapshot_bytes > 0
            && ["r", "run", "p", "paragraph"]
                .iter()
                .any(|kind| node.kind_name().eq_ignore_ascii_case(kind));
        self.flush_pending()?;
        let limits = self.limits.with_snapshot_budget(
            self.limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes),
        );
        self.execute(|file| {
            let File::Docx(handle) = file else {
                return Err(pending());
            };
            let (commit, path) = if command {
                handle.add_command_with_limits(parent, node, &limits)?
            } else {
                handle.add_with_limits(parent, node, &limits)?
            };
            Ok((docx_step(handle, commit, inserts), path))
        })
    }

    /// Stage an addition at the end of the body in the pending append run, or
    /// in a new one. `None` leaves it to the ordinary writer.
    #[cfg(feature = "docx")]
    fn append_docx(
        &mut self,
        parent: &crate::PathArg<'_>,
        node: &crate::NewNode<'_>,
        command: bool,
        index: usize,
    ) -> Result<Option<Path<'static>>> {
        use crate::format::docx::append::{Item, Run};
        self.check()?;
        let result = (|| {
            use crate::format::docx::append::cell::Cell;
            if let Some(run) = Cell::parse(parent, node) {
                self.admit_docx_operation()?;
                if let RunState::DocxCell(cell) = &mut self.pending
                    && cell.accepts(parent)
                {
                    self.operations += 1;
                    return Ok(Some(cell.push(run)));
                }
                self.flush_pending()?;
                let File::Docx(handle) = &self.current else {
                    return Err(pending());
                };
                let budget = self
                    .limits
                    .max_snapshot_bytes()
                    .saturating_sub(self.snapshot_bytes);
                let Some(mut cell) =
                    Cell::new(handle, parent, index, budget, self.snapshot_bytes > 0)
                else {
                    return Ok(None);
                };
                let path = cell.push(run);
                self.begin(RunState::DocxCell(Box::new(cell)))?;
                self.operations += 1;
                return Ok(Some(path));
            }
            let last = match &self.pending {
                RunState::DocxAppends(run) => run.last(),
                _ => None,
            };
            let Some(item) = Item::parse(parent, node, command, last) else {
                return Ok(None);
            };
            self.admit_docx_operation()?;
            if let RunState::DocxAppends(run) = &mut self.pending
                && let Some(path) = run.push(&item, index)?
            {
                self.operations += 1;
                return Ok(Some(path));
            }
            // A full run can start again on its published predecessor. A new
            // run that cannot prove this item leaves it to the ordinary writer.
            self.flush_pending()?;
            if !item.starts_run() {
                return Ok(None);
            }
            let File::Docx(handle) = &self.current else {
                return Err(pending());
            };
            let budget = self
                .limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes);
            if let Some(mut run) = Run::new(handle, budget, index)?
                && let Some(path) = run.push(&item, index)?
            {
                self.begin(RunState::DocxAppends(run))?;
                self.operations += 1;
                return Ok(Some(path));
            }
            Ok(None)
        })();
        result.map_err(|error| self.poison(error, index))
    }

    /// Add to a Keynote presentation: a new slide, text box, shape or
    /// picture joins the transaction's Keynote run; anything else
    /// publishes the run and runs alone.
    #[cfg(feature = "keynote")]
    fn add_keynote<'p, 'n>(
        &mut self,
        parent: impl IntoPath<'p>,
        node: impl IntoNode<'n>,
    ) -> Result<Path<'static>> {
        self.check()?;
        let index = self.wire_item.unwrap_or(self.operations);
        let staged = (|| {
            let (parent, node) = match (parent.into_path(), node.into_node()) {
                (Ok(parent), Ok(node)) => (parent, node),
                (Err(error), _) | (_, Err(error)) => {
                    self.flush_pending()?;
                    return Err(error);
                },
            };
            let File::Keynote(handle) = self.current.clone() else {
                return Err(pending());
            };
            if self.operations >= self.limits.max_operations() {
                self.flush_pending()?;
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            let staged = match &mut self.pending {
                RunState::Keynote(run) => run.stage_add(&parent, &node, index),
                _ => {
                    let mut run = crate::format::iwork::keynote::Run::new(&handle, &self.limits);
                    let staged = run.stage_add(&parent, &node, index);
                    if matches!(staged, Ok(Some(_))) {
                        self.begin(RunState::Keynote(run))?;
                    }
                    staged
                },
            };
            match staged {
                Ok(Some(path)) => {
                    self.operations += 1;
                    Ok(Ok(path))
                },
                Ok(None) => Ok(Err((parent, node))),
                Err(error) => {
                    self.flush_pending()?;
                    Err(error)
                },
            }
        })();
        let (parent, node) = match staged {
            Ok(Ok(path)) => return Ok(path),
            Ok(Err(request)) => request,
            Err(error) => return Err(self.poison(error, index)),
        };
        // A native fallback is still one operation in this transaction.  The
        // staged Keynote run may already have published earlier work, so its
        // native before/after capture must receive the post-flush remainder
        // rather than the transaction-wide ceiling.
        self.flush_pending()?;
        let limits = self.limits.with_snapshot_budget(
            self.limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes),
        );
        self.execute(|file| match file {
            File::Keynote(handle) => {
                let (commit, path) = handle.add_with_limits(parent, node, &limits)?;
                wrap_iwork(handle, commit, path)
            },
            _ => Err(pending()),
        })
    }

    fn poison(&mut self, error: crate::Error, index: usize) -> crate::Error {
        let error = self.failure.clone().unwrap_or_else(|| {
            if error.item().is_some() {
                error
            } else {
                error.with_item(index)
            }
        });
        self.failure = Some(error.clone());
        error
    }

    fn check(&self) -> Result<()> {
        self.failure.clone().map_or(Ok(()), Err)?;
        // The current revision can already own a private archive. Keep
        // checking the transaction's input until the whole edit commits.
        match self.steps.last.as_ref().map(|step| &step.before) {
            #[cfg(feature = "docx")]
            Some(File::Docx(file)) if file.origin().is_some() => file.owner().check_source(),
            #[cfg(feature = "pptx")]
            Some(File::Pptx(file)) if file.origin().is_some() => file.check_source_for_replay(),
            _ => Ok(()),
        }
    }
    /// Advance the candidate and fold a successful native commit into the comparison.
    fn retain_step(&mut self, step: Step) {
        #[cfg(feature = "docx")]
        if let File::Docx(file) = &step.after
            && let crate::format::docx::DocxOwner::Eager(package) = file.owner()
        {
            if package.has_staged_stories() {
                self.story_first
                    .get_or_insert(self.wire_item.unwrap_or(self.operations));
            } else {
                self.story_first = None;
            }
        }
        self.current = step.after.clone();
        self.steps.push(step);
    }

    fn execute<T>(&mut self, operation: impl FnOnce(&File) -> Result<(Step, T)>) -> Result<T> {
        self.execute_steps(|file| {
            let (step, value) = operation(file)?;
            Ok((vec![step], value))
        })
    }

    /// [`Self::execute`] for one mutation that commits several native steps,
    /// each on the previous one's result (XLS chunks).
    fn execute_steps<T>(
        &mut self,
        operation: impl FnOnce(&File) -> Result<(Vec<Step>, T)>,
    ) -> Result<T> {
        self.check()?;
        self.flush_pending()?;
        let index = self.operations;
        let result = (|| {
            if index >= self.limits.max_operations() {
                return Err(Error::Limit {
                    kind: LimitKind::Operations,
                    observed: index.checked_add(1).unwrap_or(usize::MAX),
                    maximum: self.limits.max_operations(),
                }
                .into());
            }
            let (steps, value) = operation(&self.current)?;
            let bytes = steps.iter().fold(self.snapshot_bytes, |bytes, step| {
                bytes.saturating_add(step.snapshot_bytes)
            });
            if bytes > self.limits.max_snapshot_bytes() {
                return Err(Error::Limit {
                    kind: LimitKind::SnapshotBytes,
                    observed: bytes,
                    maximum: self.limits.max_snapshot_bytes(),
                }
                .into());
            }
            for step in steps {
                self.retain_step(step);
            }
            self.snapshot_bytes = bytes;
            self.operations += 1;
            Ok(value)
        })();
        result.map_err(|error| self.poison(error, self.wire_item.unwrap_or(index)))
    }
}

/// The steps of chained XLS commits, each on the previous one's result.
#[cfg(feature = "xls")]
fn xls_steps(commits: Vec<crate::format::xls::WriteCommit>) -> Result<Vec<Step>> {
    commits
        .into_iter()
        .map(|commit| {
            let before = commit.before.clone();
            Ok(wrap_xls(&before, commit, ())?.0)
        })
        .collect()
}

#[cfg(feature = "docx")]
fn wrap<T>(
    before: &crate::format::docx::Docx,
    commit: crate::format::docx::write::Commit,
    value: T,
) -> Result<(Step, T)> {
    Ok((docx_step(before, commit, false), value))
}

/// The step of a DOCX commit, charged with both document parts, or with
/// `inserts` only with the bytes an insertion added to the main part.
#[cfg(feature = "docx")]
fn docx_step(
    before: &crate::format::docx::Docx,
    commit: crate::format::docx::write::Commit,
    inserts: bool,
) -> Step {
    let leaf_operations = commit.operations();
    let (after, main) = commit.into_step();
    let (old, new) = (main.before().len(), main.after().len());
    let stories = match &main {
        crate::format::docx::write::StepPatch::Main { story_bytes, .. } => *story_bytes,
        _ => 0,
    };
    let delta = inserts && new > old;
    let snapshot_bytes = if delta {
        new - old
    } else {
        old.saturating_add(new)
    };
    Step {
        before: File::Docx(before.clone()),
        after: File::Docx(after),
        leaf: Leaf::Docx {
            parts: Box::new(main.into_changes()),
            main: if delta { 0 } else { snapshot_bytes },
        },
        leaf_operations,
        snapshot_bytes: snapshot_bytes.saturating_add(stories),
    }
}

#[cfg(feature = "doc")]
fn wrap_doc<T>(
    _before: &crate::format::doc::Doc,
    commit: crate::format::doc::WriteCommit,
    value: T,
) -> Result<(Step, T)> {
    let crate::format::doc::WriteCommit {
        before: committed_before,
        after,
        patch,
        operations,
        snapshot_bytes,
    } = commit;
    Ok((
        Step {
            before: File::Doc(committed_before),
            after: File::Doc(after),
            leaf: Leaf::Doc(Box::new(patch)),
            leaf_operations: operations,
            snapshot_bytes,
        },
        value,
    ))
}

#[cfg(feature = "xlsb")]
fn wrap_xlsb<T>(
    before: &crate::format::xlsb::Xlsb,
    commit: crate::format::xlsb::write::Commit,
    value: T,
) -> Result<(Step, T)> {
    let leaf_operations = commit.operations();
    let snapshot_bytes = commit.snapshot_bytes();
    let (after, patch) = commit.into_parts();
    // Structural and cell-value patches both retain exact package images.
    // Cell selectors spanning worksheets retain every per-worksheet image;
    // structural patches carry the checked native operation charge.
    Ok((
        Step {
            before: File::Xlsb(before.clone()),
            after: File::Xlsb(after),
            leaf: Leaf::Xlsb(Box::new(patch)),
            leaf_operations,
            snapshot_bytes,
        },
        value,
    ))
}

#[cfg(feature = "xls")]
fn wrap_xls<T>(
    _before: &crate::format::xls::Xls,
    commit: crate::format::xls::write::WriteCommit,
    value: T,
) -> Result<(Step, T)> {
    let crate::format::xls::write::WriteCommit {
        before,
        after,
        patch,
        operations,
        snapshot_bytes,
    } = commit;
    Ok((
        Step {
            snapshot_bytes: if before.same_snapshot(&after) {
                0
            } else {
                snapshot_bytes
            },
            before: File::Xls(before),
            after: File::Xls(after),
            leaf: Leaf::Xls(Box::new(patch)),
            leaf_operations: operations,
        },
        value,
    ))
}

#[cfg(feature = "ppt")]
fn wrap_ppt<T>(
    _before: &crate::format::ppt::Ppt,
    commit: crate::format::ppt::write::WriteCommit,
    value: T,
) -> Result<(Step, T)> {
    let crate::format::ppt::write::WriteCommit {
        before,
        after,
        patch,
        operations,
        snapshot_bytes,
    } = commit;
    Ok((
        Step {
            before: File::Ppt(before),
            after: File::Ppt(after),
            leaf: Leaf::Ppt(Box::new(patch)),
            leaf_operations: operations,
            snapshot_bytes,
        },
        value,
    ))
}

#[cfg(feature = "xlsx")]
fn wrap_xlsx<T>(
    before: &crate::format::xlsx::Xlsx,
    commit: crate::format::xlsx::write::Commit,
    value: T,
) -> Result<(Step, T)> {
    let check_settings_ownership = commit.check_settings_ownership;
    let skipped_anchors = commit.skipped_anchors;
    let leaf_operations = commit.operations();
    let snapshot_bytes = commit.snapshot_bytes();
    let (after, source, target, _) = commit.into_parts();
    Ok((
        Step {
            before: File::Xlsx(before.clone()),
            after: File::Xlsx(after),
            leaf: Leaf::Xlsx(Box::new(XlsxLeaf {
                check_settings_ownership,
                skipped_anchors,
                source,
                target,
            })),
            leaf_operations,
            snapshot_bytes,
        },
        value,
    ))
}

#[cfg(feature = "pptx")]
fn wrap_pptx<T>(
    before: &crate::format::pptx::Pptx,
    commit: crate::format::pptx::write::Commit,
    value: T,
) -> Result<(Step, T)> {
    let snapshot_bytes = commit.snapshot_bytes();
    Ok((
        Step {
            before: File::Pptx(before.clone()),
            after: File::Pptx(commit.after),
            leaf: Leaf::Pptx(Box::new(PptxLeaf {
                warnings: commit.warnings,
                source: commit.source,
                target: commit.target,
            })),
            leaf_operations: commit.operations,
            snapshot_bytes,
        },
        value,
    ))
}

#[cfg(feature = "rtf")]
fn wrap_rtf<T>(
    _before: &crate::format::rtf::Rtf,
    commit: crate::format::rtf::write::Commit,
    value: T,
) -> Result<(Step, T)> {
    let crate::format::rtf::write::Commit {
        before,
        after,
        patch,
        operations,
        snapshot_bytes,
    } = commit;
    Ok((
        Step {
            before: File::Rtf(before),
            after: File::Rtf(after),
            leaf: Leaf::Direct {
                changed: !patch.is_noop(),
            },
            leaf_operations: operations,
            snapshot_bytes,
        },
        value,
    ))
}

#[cfg(feature = "ods")]
fn wrap_ods<T>(
    _before: &crate::format::ods::Ods,
    commit: crate::format::ods::WriteCommit,
    value: T,
) -> Result<(Step, T)> {
    let crate::format::ods::WriteCommit {
        before,
        after,
        patch,
        operations,
        snapshot_bytes,
    } = commit;
    Ok((
        Step {
            before: File::Ods(before),
            after: File::Ods(after),
            leaf: Leaf::Direct {
                changed: !patch.is_noop(),
            },
            leaf_operations: operations,
            snapshot_bytes,
        },
        value,
    ))
}

#[cfg(odf_objects)]
fn wrap_object<T>(
    _before: &crate::format::odf_tree::OdfTree,
    commit: crate::format::odf_tree::write::Commit,
    value: T,
) -> Result<(Step, T)> {
    let crate::format::odf_tree::write::Commit {
        before,
        after,
        patch,
        operations,
        snapshot_bytes,
    } = commit;
    Ok((
        Step {
            before: before.into_file(),
            after: after.into_file(),
            leaf: Leaf::Direct {
                changed: !patch.is_noop(),
            },
            leaf_operations: operations,
            snapshot_bytes,
        },
        value,
    ))
}

#[cfg(iwork_adapter)]
fn wrap_iwork<T>(
    _before: &crate::format::iwork::Iwork,
    commit: crate::format::iwork::write::Commit,
    value: T,
) -> Result<(Step, T)> {
    let crate::format::iwork::write::Commit {
        before,
        after,
        patch,
        operations,
        snapshot_bytes,
    } = commit;
    Ok((
        Step {
            before: before.into_file(),
            after: after.into_file(),
            leaf: Leaf::Direct {
                changed: !patch.is_noop(),
            },
            leaf_operations: operations,
            snapshot_bytes,
        },
        value,
    ))
}

#[cfg(feature = "odt")]
fn wrap_odt<T>(
    _before: &crate::format::odt::Odt,
    commit: crate::format::odt::write::Commit,
    value: T,
) -> Result<(Step, T)> {
    let crate::format::odt::write::Commit {
        before,
        after,
        patch,
        operations,
        snapshot_bytes,
    } = commit;
    Ok((
        Step {
            before: before.into_file(),
            after: after.into_file(),
            leaf: Leaf::Direct {
                changed: !patch.is_noop(),
            },
            leaf_operations: operations,
            snapshot_bytes,
        },
        value,
    ))
}

#[cfg(feature = "odp")]
fn wrap_odp<T>(
    _before: &crate::format::odp::Odp,
    commit: crate::format::odp::write::WriteCommit,
    value: T,
) -> Result<(Step, T)> {
    let crate::format::odp::write::WriteCommit {
        before,
        after,
        patch,
        operations,
        snapshot_bytes,
    } = commit;
    Ok((
        Step {
            before: File::Odp(before),
            after: File::Odp(after),
            leaf: Leaf::Direct {
                changed: !patch.is_noop(),
            },
            leaf_operations: operations,
            snapshot_bytes,
        },
        value,
    ))
}

fn same_snapshot(left: &File, right: &File) -> bool {
    match (left, right) {
        #[cfg(feature = "doc")]
        (File::Doc(left), File::Doc(right)) => left.same_snapshot(right),
        #[cfg(feature = "xlsb")]
        (File::Xlsb(left), File::Xlsb(right)) => left.same_snapshot(right),
        #[cfg(feature = "odt")]
        (File::Odt(left), File::Odt(right))
        | (File::Oth(left), File::Oth(right))
        | (File::Odm(left), File::Odm(right)) => left.same_snapshot(right),
        #[cfg(odf_objects)]
        (File::Odg(left), File::Odg(right))
        | (File::Odc(left), File::Odc(right))
        | (File::Odi(left), File::Odi(right))
        | (File::Odb(left), File::Odb(right))
        | (File::Odf(left), File::Odf(right)) => left.same_snapshot(right),
        #[cfg(iwork_adapter)]
        (File::Pages(left), File::Pages(right))
        | (File::Keynote(left), File::Keynote(right))
        | (File::Numbers(left), File::Numbers(right)) => left.same_snapshot(right),
        #[cfg(feature = "xls")]
        (File::Xls(left), File::Xls(right)) => left.same_snapshot(right),
        #[cfg(feature = "ppt")]
        (File::Ppt(left), File::Ppt(right)) => left.same_snapshot(right),
        #[cfg(feature = "pptx")]
        (File::Pptx(left), File::Pptx(right)) => left.same_snapshot(right),
        #[cfg(feature = "docx")]
        (File::Docx(left), File::Docx(right)) => left.same_snapshot(right),
        #[cfg(feature = "xlsx")]
        (File::Xlsx(left), File::Xlsx(right)) => left.same_snapshot(right),
        (File::Signed(left), File::Signed(right)) => same_snapshot(left.file(), right.file()),
        #[cfg(feature = "rtf")]
        (File::Rtf(left), File::Rtf(right)) => left.same_snapshot(right),
        #[cfg(feature = "ods")]
        (File::Ods(left), File::Ods(right)) => left.same_snapshot(right),
        #[cfg(feature = "odp")]
        (File::Odp(left), File::Odp(right)) => left.same_snapshot(right),
        _ => false,
    }
}

/// Compare two separately opened plain files without retaining either
/// publication in a second `Vec`. The exact-owner path is checked by
/// [`same_snapshot`] before this function is called. A length is compared in
/// addition to SHA-256 so the proof cannot equate a digest of a prefix with a
/// different-length publication. This is a process-local replay proof; it is
/// never serialized into a durable patch envelope.
fn same_content(left: &File, right: &File) -> Result<bool> {
    if std::mem::discriminant(left) != std::mem::discriminant(right)
        || !same_security_disposition(left, right)
        || matches!(left, File::Signed(_) | File::Locked(_))
        || matches!(right, File::Signed(_) | File::Locked(_))
    {
        return Ok(false);
    }
    Ok(stream_fingerprint(left)? == stream_fingerprint(right)?)
}

/// Compare a replay recipient with the recorded base. Exact no-op replay
/// compares each endpoint's actual published bytes, including signature
/// parts; changed patches keep the stricter [`same_content`] policy.
pub(crate) fn same_content_for_replay(left: &File, right: &File, exact_noop: bool) -> Result<bool> {
    if !exact_noop || (!left.is_signed() && !right.is_signed()) {
        return same_content(left, right);
    }
    if matches!(left, File::Locked(_))
        || matches!(right, File::Locked(_))
        || left.format() != right.format()
        || !same_security_disposition(left, right)
    {
        return Ok(false);
    }
    Ok(stream_fingerprint(left)? == stream_fingerprint(right)?)
}

/// Content equality cannot transfer a signature or encryption disposition.
/// This helper keeps an endpoint whose publication happens to be equal from
/// matching a differently protected endpoint.
fn same_security_disposition(left: &File, right: &File) -> bool {
    if left.is_signed() != right.is_signed() {
        return false;
    }
    #[cfg(encrypted_ooxml)]
    if left.protection().is_some() != right.protection().is_some() {
        return false;
    }
    match (left, right) {
        #[cfg(all(feature = "pptx", feature = "encryption"))]
        (File::Pptx(left), File::Pptx(right)) => {
            left.requires_reencryption() == right.requires_reencryption()
        },
        #[cfg(all(feature = "xlsb", feature = "encryption"))]
        (File::Xlsb(left), File::Xlsb(right)) => {
            left.requires_reencryption() == right.requires_reencryption()
        },
        #[cfg(all(feature = "xlsx", feature = "encryption"))]
        (File::Xlsx(left), File::Xlsx(right)) => {
            left.requires_reencryption() == right.requires_reencryption()
        },
        #[cfg(feature = "xls")]
        (File::Xls(left), File::Xls(right)) => left.is_encrypted() == right.is_encrypted(),
        #[cfg(feature = "ppt")]
        (File::Ppt(left), File::Ppt(right)) => left.is_encrypted() == right.is_encrypted(),
        _ => true,
    }
}

#[derive(Debug, PartialEq, Eq)]
struct StreamFingerprint {
    bytes: u64,
    digest: [u8; 32],
}

fn stream_fingerprint(file: &File) -> Result<StreamFingerprint> {
    let mut sink = DigestSink::default();
    let bytes = file.publish(&mut sink)?;
    debug_assert_eq!(bytes, sink.bytes);
    Ok(StreamFingerprint {
        bytes,
        digest: sink.hasher.finalize().into(),
    })
}

#[derive(Default)]
struct DigestSink {
    hasher: Sha256,
    bytes: u64,
}

impl Write for DigestSink {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        self.hasher.update(bytes);
        self.bytes = self
            .bytes
            .checked_add(bytes.len() as u64)
            .ok_or_else(|| io::Error::other("content length exceeds u64"))?;
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

fn admit(file: &File) -> Result<()> {
    // A signed source may establish an exact no-op patch.  The closure is
    // still allowed to run so that the transaction can distinguish that
    // source-only case from an attempted mutation; every mutation path below
    // keeps the signed refusal and the final changed check is a second fence.
    if file.is_signed() {
        return check_source_for_replay(file);
    }
    match file {
        #[cfg(feature = "doc")]
        File::Doc(handle) => {
            if handle.signature() == crate::format::signature::Signature::Signed {
                return Err(crate::Error::signed(litchi_core::FileFormat::Doc));
            }
            match handle.editable_package()? {
                Some(package) => {
                    drop(package.edit()?);
                    Ok(())
                },
                None => Err(crate::Error::new(
                    Code::UnsupportedCapability,
                    "explicit transactions for DOC require retained source bytes",
                )
                .with_format(litchi_core::FileFormat::Doc)),
            }
        },
        #[cfg(feature = "pptx")]
        File::Pptx(handle) => {
            drop(handle.editable()?);
            Ok(())
        },
        #[cfg(feature = "docx")]
        File::Docx(handle) => {
            drop(handle.edit()?);
            Ok(())
        },
        #[cfg(feature = "xlsx")]
        File::Xlsx(handle) => handle.admit_edit(),
        #[cfg(feature = "xlsb")]
        File::Xlsb(handle) => handle.admit_edit(),
        #[cfg(feature = "xls")]
        File::Xls(handle) => handle.admit_edit(),
        #[cfg(feature = "ppt")]
        File::Ppt(handle) => handle.admit_edit(),
        #[cfg(feature = "rtf")]
        File::Rtf(handle) => handle.admit_edit(),
        #[cfg(feature = "ods")]
        File::Ods(handle) => handle.admit_edit(),
        #[cfg(feature = "odt")]
        File::Odt(handle) | File::Oth(handle) | File::Odm(handle) => handle.admit_edit(),
        #[cfg(odf_objects)]
        File::Odg(handle)
        | File::Odc(handle)
        | File::Odi(handle)
        | File::Odb(handle)
        | File::Odf(handle) => handle.admit_edit(),
        #[cfg(iwork_adapter)]
        File::Pages(handle) | File::Keynote(handle) | File::Numbers(handle) => handle.admit_edit(),
        #[cfg(feature = "odp")]
        File::Odp(handle) => handle.admit_edit(),
        _ => check_source(file),
    }
}

/// Return the format owner used while staging an explicit transaction.
///
/// The signed facade is a read-only wrapper around a format leaf.  The leaf
/// keeps its signed disposition, so it still enforces source freshness and
/// the final changed-publication fence.  Staging against that leaf lets the
/// format coalescer see a cancellation (change followed by restoration),
/// while [`File::edit`] returns the original facade when the complete
/// transaction is a no-op.
fn transaction_owner(file: &File) -> File {
    match file {
        File::Signed(signed) => signed.file().clone(),
        _ => file.clone(),
    }
}

fn check_source(file: &File) -> Result<()> {
    // Source freshness wins over the protected-state classification.  The
    // leaf checks below deliberately validate the retained owner without
    // consuming the signed no-op exception; this fence adds the refusal only
    // to changed edits and replay patches.
    check_source_for_replay(file)?;
    if file.is_signed() {
        return Err(crate::Error::signed(file.format().ok_or_else(pending)?));
    }
    Ok(())
}

/// Check retained source freshness while leaving the signature disposition
/// to the exact byte proof in [`same_content_for_replay`]. This is used only
/// by no-op replay; edit admission and changed patches continue through
/// [`check_source`].
fn check_source_for_replay(file: &File) -> Result<()> {
    match file {
        #[cfg(feature = "doc")]
        File::Doc(handle) => handle.check_source(),
        #[cfg(feature = "pptx")]
        File::Pptx(handle) => handle.check_source_for_replay(),
        #[cfg(feature = "docx")]
        File::Docx(handle) => handle.owner().check_source(),
        #[cfg(feature = "xlsx")]
        File::Xlsx(handle) => handle.check_source(),
        #[cfg(feature = "xlsb")]
        File::Xlsb(handle) => handle.check_source_for_replay(),
        #[cfg(feature = "xls")]
        File::Xls(handle) => handle.check_source(),
        #[cfg(feature = "ppt")]
        File::Ppt(handle) => handle.check_source(),
        #[cfg(feature = "rtf")]
        File::Rtf(_) => Ok(()),
        #[cfg(feature = "ods")]
        File::Ods(handle) => handle.check_source(),
        #[cfg(feature = "odt")]
        File::Odt(handle) | File::Oth(handle) | File::Odm(handle) => handle.check_source(),
        #[cfg(odf_objects)]
        File::Odg(handle)
        | File::Odc(handle)
        | File::Odi(handle)
        | File::Odb(handle)
        | File::Odf(handle) => handle.check_source(),
        #[cfg(iwork_adapter)]
        File::Pages(handle) | File::Keynote(handle) | File::Numbers(handle) => {
            handle.check_source()
        },
        #[cfg(feature = "odp")]
        File::Odp(handle) => handle.check_source(),
        File::Signed(signed) => check_source_for_replay(signed.file()),
        File::Locked(locked) => Err(locked.read_error()),
        #[allow(unreachable_patterns)]
        _ => Err(pending()),
    }
}
fn pending() -> crate::Error {
    crate::Error::new(
        Code::UnsupportedCapability,
        "explicit transactions for this format are not integrated",
    )
}

// A native staging boundary closes a run; caller limits and other native
// errors remain failures. Retrying on an empty run is deliberately excluded.
#[cfg(feature = "xls")]
fn xls_staging_full(error: &crate::Error) -> bool {
    matches!(
        error.leaf(),
        crate::error::Source::XlsEdit(litchi_xls::package::edit::Error::Limit {
            kind: litchi_xls::package::edit::LimitKind::Operations,
            ..
        })
    )
}

#[cfg(all(test, any(feature = "rtf", feature = "odb")))]
mod tests {
    #![allow(
        clippy::expect_used,
        clippy::unwrap_used,
        reason = "test assertions panic by design"
    )]

    use crate::{Code, File};

    fn refused() -> crate::Error {
        crate::Error::new(Code::InvalidArgument, "refused")
    }

    /// A failed isolated command leaves nothing behind: neither a published
    /// step nor a staged run that a later flush would publish.
    fn assert_discarded(source: &File, stage: impl FnOnce(&mut super::Edit) -> crate::Result<()>) {
        let commit = source
            .edit(|edit| {
                let error = edit
                    .isolated(|edit| {
                        stage(edit)?;
                        Err::<(), _>(refused())
                    })
                    .unwrap_err();
                assert_eq!(error.code(), Code::InvalidArgument);
                Ok(())
            })
            .unwrap();
        assert!(!commit.diagnostics().changed());
        assert_eq!(commit.diagnostics().operations(), 0);
        assert_eq!(commit.diagnostics().commits(), 0);
        assert_eq!(
            commit.file().to_bytes().unwrap(),
            source.to_bytes().unwrap()
        );
    }

    /// Starting a run over a pending one is a fault of this module. It must
    /// fail the transaction, not drop the staged commands.
    #[cfg(feature = "rtf")]
    #[test]
    fn a_pending_run_is_never_replaced() {
        use super::RunState;
        use crate::format::rtf::write::removal::Removals;
        let source = crate::open_bytes(br"{\rtf1\ansi\pard A\par}".to_vec()).unwrap();
        let File::Rtf(rtf) = &source else {
            unreachable!("an RTF document")
        };
        let mut seen = None;
        let error = source
            .edit(|edit| {
                edit.begin(RunState::RtfRemovals(Removals::new(rtf)))?;
                seen = edit.begin(RunState::RtfRemovals(Removals::new(rtf))).err();
                // Even a caller that ignores the error cannot commit.
                Ok(())
            })
            .unwrap_err();
        assert_eq!(seen.map(|error| error.code()), Some(Code::InternalError));
        assert_eq!(error.code(), Code::InternalError);
    }

    #[cfg(feature = "rtf")]
    #[test]
    fn a_failed_isolated_command_discards_its_staged_picture_removal() {
        let source = crate::open_bytes(
            br"{\rtf1\ansi\pard A{\pict\pngblip 89504e470d0a1a0a0000000d49484452}B\par}".to_vec(),
        )
        .unwrap();
        assert_discarded(&source, |edit| edit.remove("/body/p[1]/picture[1]"));
    }

    #[cfg(feature = "odb")]
    #[test]
    fn a_failed_isolated_command_discards_its_staged_object_set() {
        let source = crate::create(litchi_core::FileFormat::Odb)
            .unwrap()
            .add(
                "/",
                crate::NewNode::wire("query")
                    .prop(crate::Key::wire("name"), "q")
                    .prop(crate::Key::wire("command"), "SELECT 1"),
            )
            .unwrap()
            .file;
        assert_discarded(&source, |edit| {
            edit.set(
                "/query[1]",
                crate::props! { crate::Key::wire("command") => "SELECT 2" },
            )
        });
    }
}
