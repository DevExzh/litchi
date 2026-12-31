//! Consecutive direct PPTX shape writes over one native primary edit.
//!
//! The unified transaction owns the run boundary.  This module owns the
//! narrow admission rule and keeps the native package editor as the only
//! projected state.  Plans contain only a stable slide/shape position and
//! the already-coerced payload; no second presentation model is retained.
//!
//! Besides shape text and geometry, a run takes character and paragraph
//! formatting of a direct shape, paragraph or run path:
//! consecutive formatting plans of a slide publish as one native
//! `set_text_properties` batch, so a formatting batch is one leaf commit.
//! A plan overlapping an earlier plan of the run (the same shape's text,
//! the same paragraph or run) closes the run first, so each plan's change
//! is judged against the text it formats.
//!
//! A run also takes paragraph `text`, table cells (their
//! text, formatting, fill, anchor and insets), the paragraphs and runs of
//! cell bodies, and the paragraphs and runs of the speaker notes. Notes
//! pages are separate parts the source-backed slide edit does not stage, so
//! notes plans join a run on eager owners only; a source owner's notes
//! writes keep the ordinary writer, which promotes it.

mod capacity;
mod failure;
mod structure;

use super::text::{self, TextValues};
use super::{
    Commit, Editable, Pptx, Proof, Target, admit_shape_props, allocation, error, shape_error,
};
use crate::format::pptx::node::CellRef;
use crate::format::pptx::spec::{Kind, PARAGRAPH_WRITE_TABLE, RUN_WRITE_TABLE};
use crate::format::pptx::steps;
use crate::registry::Operation;
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use crate::{Code, Error, Props, Result};
use litchi_core::FileFormat;
use litchi_core::Position;
use litchi_core::selector::{Path, Predicate};
use litchi_pptx::opened::{TextAssignment, TextTarget};
use litchi_pptx::shape::owned::{Handle, Scene};
use std::collections::{HashMap, HashSet};
use std::mem::{size_of, size_of_val};
use std::sync::Arc;

/// One direct shape or placeholder assignment admitted for a coalesced run.
pub(crate) struct Plan {
    // A branch refusal can occur only during the deferred physical splice.
    pub(crate) mixed_key: Option<Box<str>>,
    target: Target,
    text: Option<String>,
    /// Rich formatting of the shape's body, a paragraph or a run;
    /// `None` for a text or geometry plan.
    format: Option<Box<Format>>,
    change: ChangeReport,
    staged_bytes: usize,
    /// Original target text used to prove a signed cancellation.
    original_text: Option<String>,
    /// Whether the target is a text body of the slide's notes page,
    /// which a separate native call edits.
    notes: bool,
}

/// When a plan's change is known.
///
/// ```text
/// shape text and geometry plans -----------planned--> Known(changed)
/// formatting, table-cell and notes plans --planned--> AtCommit
/// ```
///
/// A plan keeps its report for its whole life. `AtCommit` plans are not read
/// before staging: staging returns `false` for them, and the leaf reports each
/// one's change when the run publishes it.
#[derive(Clone, Copy)]
enum ChangeReport {
    /// The change, judged against the target read while planning.
    Known(bool),
    /// A reported value. Keep its scope until the overlap check, then
    /// count the assignment without submitting a native rewrite.
    Reapplied(Scope),
    /// The leaf reports the change when the run publishes the plan.
    AtCommit,
}

impl ChangeReport {
    /// The change staging returns: `false` until the commit reports it.
    const fn at_staging(self) -> bool {
        match self {
            Self::Known(changed) => changed,
            Self::AtCommit | Self::Reapplied(_) => false,
        }
    }
}

/// A formatting plan's native target and admitted assignments.
struct Format {
    target: TextTarget,
    scope: Scope,
    values: TextValues,
}

/// What part of a shape's text a plan touches.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Hash)]
enum Scope {
    /// The whole shape: its text, geometry or every paragraph.
    Shape,
    /// One paragraph, by its index.
    Paragraph(usize),
    /// One run child, by paragraph and child index.
    Run(usize, usize),
    /// One table cell, by row and column.
    Cell(usize, usize),
    /// One paragraph of a table cell's body.
    CellParagraph(usize, usize, usize),
    /// One run child of a table cell's paragraph.
    CellRun(usize, usize, usize, usize),
}

/// The scopes a run's plans of one shape touch, indexed so an overlap test
/// costs O(1) however many cells or paragraphs of the shape a batch
/// formats.
#[derive(Default)]
struct Touched {
    shape: bool,
    paragraphs: HashSet<usize>,
    run_paragraphs: HashSet<usize>,
    runs: HashSet<(usize, usize)>,
    cells: HashSet<(usize, usize)>,
    cell_texts: HashSet<(usize, usize)>,
    cell_paragraphs: HashSet<(usize, usize, usize)>,
    cell_run_paragraphs: HashSet<(usize, usize, usize)>,
    cell_runs: HashSet<(usize, usize, usize, usize)>,
}

impl Touched {
    /// Whether `scope` overlaps a scope already touched, as
    /// [`Scope::overlaps`] judges a pair.
    fn overlaps(&self, scope: Scope) -> bool {
        if self.shape {
            return true;
        }
        match scope {
            Scope::Shape => {
                !(self.paragraphs.is_empty()
                    && self.runs.is_empty()
                    && self.cells.is_empty()
                    && self.cell_texts.is_empty())
            },
            Scope::Paragraph(p) => self.paragraphs.contains(&p) || self.run_paragraphs.contains(&p),
            Scope::Run(p, r) => self.paragraphs.contains(&p) || self.runs.contains(&(p, r)),
            Scope::Cell(row, column) => {
                self.cells.contains(&(row, column)) || self.cell_texts.contains(&(row, column))
            },
            Scope::CellParagraph(row, column, p) => {
                self.cells.contains(&(row, column))
                    || self.cell_paragraphs.contains(&(row, column, p))
                    || self.cell_run_paragraphs.contains(&(row, column, p))
            },
            Scope::CellRun(row, column, p, r) => {
                self.cells.contains(&(row, column))
                    || self.cell_paragraphs.contains(&(row, column, p))
                    || self.cell_runs.contains(&(row, column, p, r))
            },
        }
    }

    fn insert(&mut self, scope: Scope) -> Result<()> {
        fn add<T: std::hash::Hash + Eq>(set: &mut HashSet<T>, value: T) -> Result<()> {
            set.try_reserve(1)
                .map_err(|source| TransactionError::Allocation { source })?;
            set.insert(value);
            Ok(())
        }
        match scope {
            Scope::Shape => self.shape = true,
            Scope::Paragraph(p) => add(&mut self.paragraphs, p)?,
            Scope::Run(p, r) => {
                add(&mut self.run_paragraphs, p)?;
                add(&mut self.runs, (p, r))?;
            },
            Scope::Cell(row, column) => add(&mut self.cells, (row, column))?,
            Scope::CellParagraph(row, column, p) => {
                add(&mut self.cell_texts, (row, column))?;
                add(&mut self.cell_paragraphs, (row, column, p))?;
            },
            Scope::CellRun(row, column, p, r) => {
                add(&mut self.cell_texts, (row, column))?;
                add(&mut self.cell_run_paragraphs, (row, column, p))?;
                add(&mut self.cell_runs, (row, column, p, r))?;
            },
        }
        Ok(())
    }
}

impl Plan {
    fn key(&self) -> (usize, usize, bool) {
        (self.target.slide, self.target.position, self.notes)
    }

    fn scope(&self) -> Scope {
        if let ChangeReport::Reapplied(scope) = self.change {
            return scope;
        }
        self.format
            .as_ref()
            .map_or(Scope::Shape, |format| format.scope)
    }

    fn has_geometry(&self) -> bool {
        self.target.bounds.is_some()
    }

    fn charge(&self) -> usize {
        self.staged_bytes
    }
}

struct Item {
    plan: Plan,
    index: usize,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum BatchKind {
    Text,
    Properties,
    /// Rich formatting through `set_text_properties`.
    Format,
}

#[derive(Clone)]
struct CachedScene {
    preset_colors: std::sync::OnceLock<bool>,
    // Notes have their own scene. Planning them must not read unrelated
    // slide shapes (which can legitimately lie outside the edit profile).
    scene: Option<Scene>,
    shapes: Box<[usize]>,
    placeholders: Box<[usize]>,
    /// The scene positions of the slide's root tables, in `table[M]` order.
    tables: Box<[usize]>,
    /// Each table indexed so far, by scene position: its cells'
    /// paragraphs and text runs, indexed once per run.
    // Hold the lazy reader only for this immutable scene, never on the file.
    cells: HashMap<usize, (Arc<Cells>, Option<Box<super::super::node::TreeItem>>)>,
    /// The notes page's body placeholder: its notes-scene position and
    /// body; `Some(None)` when the slide has none.
    notes: Option<NotesBody>,
}

impl CachedScene {
    fn has_preset_color(&self) -> bool {
        *self.preset_colors.get_or_init(|| {
            self.scene.as_ref().is_some_and(|scene| {
                super::paint::has_preset(litchi_pptx::shape::owned::raw::xml(scene))
            })
        })
    }
}

/// A notes page's body placeholder: its notes-scene position and the
/// paragraphs and text runs of its body; `None` when the slide has none.
pub(crate) type NotesBody = Option<(
    usize,
    Arc<litchi_pptx::shape::BodyTextIndex>,
    Option<Arc<litchi_drawingml::text::body::Body>>,
)>;

type CapturedBody = Arc<litchi_drawingml::text::body::Body>;
type CapturedRow = Vec<Option<CapturedBody>>;

/// One table's cells, by row and position in the row: the paragraphs and
/// text runs plans address. Their properties and text are not
/// read: the leaf reports each cell plan's change when the run stages it.
pub(crate) struct Cells {
    index: litchi_pptx::table::CellTextIndex,
    /// Full cell bodies are retained only for signed text plans, where they
    /// provide the native value used by the cancellation proof. Ordinary
    /// unsigned runs keep the historical index-only path.
    bodies: Option<Vec<CapturedRow>>,
    /// Whether the table's markup fills something with an image.
    images: std::sync::OnceLock<bool>,
    merges: bool,
}

impl Cells {
    /// Whether `xml`, the markup of this table, holds an image: looked up
    /// once for all of its cells.
    fn hold_image(&self, xml: &[u8]) -> bool {
        *self.images.get_or_init(|| text::holds_image(xml))
    }

    fn capture_charge(&self) -> usize {
        let Some(rows) = &self.bodies else {
            return 0;
        };
        rows.iter()
            .fold(size_of_val(rows.as_slice()), |total, row| {
                total
                    .saturating_add(size_of_val(row.as_slice()))
                    .saturating_add(
                        row.iter()
                            .flatten()
                            .map(|body| body_capture_charge(body))
                            .sum::<usize>(),
                    )
            })
    }
}

#[allow(
    clippy::large_enum_variant,
    reason = "one inline native editor per run avoids adding a heap owner solely to balance native representations"
)]
enum NativeEdit {
    Source(litchi_pptx::source::Edit),
    Eager(litchi_pptx::opened::Edit),
}

/// A native primary edit shared by one consecutive direct-path run.
pub(crate) struct Run {
    base: Pptx,
    source: Editable,
    edit: NativeEdit,
    items: Vec<Item>,
    /// The scopes each shape's plans touch.
    seen: HashMap<(usize, usize, bool), Touched>,
    staged_bytes: usize,
    max_snapshot_bytes: usize,
    target_count: usize,
    max_staged_bytes: usize,
    max_expanded_targets: usize,
    /// A direct-path run normally walks one slide. Keeping that one detached
    /// scene alive makes each additional ordinal path a cheap indexed lookup;
    /// replacing it when the slide changes bounds derived-cache retention.
    scene: Option<(usize, CachedScene)>,
    allow_repeated: bool,
    custom_snapshot_limit: bool,
}

impl Pptx {
    /// Admit only an absolute, two-step, ordinal path naming a direct shape
    /// or placeholder. Queries, identities, `[last()]`, groups, and content
    /// paths return `None` so the ordinary selector writer remains the source
    /// of their resolution and diagnostics.
    pub(crate) fn shape_plan(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Plan>> {
        self.check_source_for_write()?;
        let mut scene = None;
        let result = shape_plan(self, target, props, limits, &mut scene, &|_| false);
        self.check_source_for_write().and(result)
    }
}

impl Run {
    /// Start one native edit and its bounded direct-path resolution cache.
    pub(crate) fn new(
        base: &Pptx,
        limits: &SemanticLimits,
        remaining_snapshot: usize,
    ) -> Result<Self> {
        base.check_source_for_write()?;
        let source = if base.signature() == crate::format::signature::Signature::Signed {
            base.editable_owner_for_write()?
        } else {
            base.editable_owner()?
        };
        let edit = new_native_edit_with_snapshot_budget(base, &source, remaining_snapshot)?;
        base.check_source_for_write()?;
        Ok(Self {
            base: base.clone(),
            source,
            edit,
            items: Vec::new(),
            seen: HashMap::new(),
            staged_bytes: 0,
            max_snapshot_bytes: remaining_snapshot,
            custom_snapshot_limit: limits.max_snapshot_bytes()
                != SemanticLimits::default().max_snapshot_bytes(),
            target_count: 0,
            max_staged_bytes: limits.max_staged_bytes(),
            max_expanded_targets: limits.max_expanded_targets(),
            scene: None,
            allow_repeated: base.signature() == crate::format::signature::Signature::Signed,
        })
    }

    /// Resolve against the run's immutable source owner. A repeated target
    /// is rejected by `requires_barrier` before staging; the coordinator
    /// re-plans it after publishing the preceding run.
    pub(crate) fn shape_plan(
        &mut self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Plan>> {
        self.base.check_source_for_write()?;
        let (seen, allow_repeated) = (&self.seen, self.allow_repeated);
        let result = shape_plan(
            &self.base,
            target,
            props,
            limits,
            &mut self.scene,
            &|plan| overlaps(seen, allow_repeated, plan),
        );
        self.base.check_source_for_write().and(result)
    }

    pub(crate) fn first_index(&self) -> Option<usize> {
        self.items.first().map(|item| item.index)
    }

    /// A run closes before a repeated target, an expanded-target bound, or a
    /// cumulative staged-payload boundary. The coordinator then resolves the
    /// next plan against the newly published PPTX revision.
    pub(crate) fn requires_barrier(&self, plan: &Plan, _limits: &SemanticLimits) -> bool {
        self.overlaps(plan)
            || self
                .target_count
                .checked_add(1)
                .is_none_or(|count| count > self.max_expanded_targets)
            || self
                .staged_bytes
                .checked_add(plan.charge())
                .is_none_or(|bytes| bytes > self.max_staged_bytes)
    }

    /// Retain one plan and its exact no-op/change result. Native parsing is
    /// deliberately deferred until commit so one run can issue bounded
    /// aggregate setters instead of reparsing the same slide per command.
    /// Whether `plan` touches text an earlier plan of the run touches.
    fn overlaps(&self, plan: &Plan) -> bool {
        // Adjacent covered cells can address the very same anchor. Keep
        // both assignments in wire order so the leaf reports each change
        // against the updated XML. Admission still sees the prior write.
        if let Some(current) = &plan.format
            && matches!(current.scope, Scope::Cell(..))
            && let Some(previous) = self.items.last()
            && previous.plan.key() == plan.key()
            && let Some(last) = &previous.plan.format
            && last.scope == current.scope
            && current.values.text().is_none()
            && current.values.borders.is_empty()
            && !current.values.edits_images_of(|| false)
            && last.values.properties() == current.values.properties()
        {
            return false;
        }
        overlaps(&self.seen, self.allow_repeated, plan)
    }

    pub(crate) fn stage(&mut self, plan: Plan, index: usize) -> Result<bool> {
        if self.overlaps(&plan)
            || self
                .target_count
                .checked_add(1)
                .is_none_or(|count| count > self.max_expanded_targets)
            || self
                .staged_bytes
                .checked_add(plan.charge())
                .is_none_or(|bytes| bytes > self.max_staged_bytes)
        {
            return Err(Error::new(
                Code::InternalError,
                "PPTX shape coalescing barrier was not flushed",
            )
            .with_format(FileFormat::Pptx));
        }
        self.base.check_source_for_write()?;
        self.check_first_format()?;
        self.items
            .try_reserve(1)
            .map_err(|source| TransactionError::Allocation { source })?;
        self.seen
            .try_reserve(1)
            .map_err(|source| TransactionError::Allocation { source })?;
        let changed = plan.change.at_staging();
        let charge = plan.charge();
        let key = plan.key();
        let scope = plan.scope();
        if !matches!(plan.change, ChangeReport::Reapplied(_)) {
            self.seen.entry(key).or_default().insert(scope)?;
        }
        self.staged_bytes = self.staged_bytes.saturating_add(charge);
        self.target_count = self.target_count.saturating_add(1);
        self.items.push(Item { plan, index });
        self.base.check_source_for_write()?;
        Ok(changed)
    }

    /// Publish all retained plans through one native primary edit. Each
    /// chunk retains the leaf's 256-replacement capacity, while disjoint chunks
    /// share one slide publication. A refusal drops the entire edit and is
    /// located by wire-order replay.
    ///
    /// The third value holds, for each plan whose change the leaf reports,
    /// its wire index and change; [`Self::stage`] returned
    /// `false` for it.
    pub(crate) fn commit(self) -> Result<(Pptx, Commit, Vec<(usize, bool)>)> {
        let Self {
            mut base,
            source,
            edit,
            mut items,
            allow_repeated,
            max_snapshot_bytes,
            custom_snapshot_limit,
            scene,
            seen,
            ..
        } = self;
        // Planning is over: release the detached scene and the scope index
        // before staging reads and rewrites the slide.
        drop(scene);
        drop(seen);
        let mut remaining = max_snapshot_bytes;
        let authored_operations = items.len();
        items.retain(|item| !matches!(item.plan.change, ChangeReport::Reapplied(_)));
        let logical_noop = allow_repeated && logical_noop(&items);
        base.check_source_for_write()?;
        let result = (|| {
            if items.is_empty() {
                // No native writes remain. Opening the source as an editable
                // snapshot could reject unrelated producer content.
                let commit = super::canonical_noop(&base, authored_operations, max_snapshot_bytes)?;
                bound(
                    LimitKind::SnapshotBytes,
                    commit.snapshot_bytes(),
                    max_snapshot_bytes,
                )?;
                return Ok((base.clone(), commit, Vec::new()));
            }
            let mut changes = Vec::new();
            let (mut after, mut commit) = capacity::publish(
                &mut base,
                source,
                edit,
                &mut items,
                &mut changes,
                &mut remaining,
            )?;
            let operations = commit.operations;
            commit.operations = authored_operations;
            // The native proof retains endpoints for both signed and
            // unsigned packages.  Measure it once through the commit cache
            // so unsigned runs are charged and cannot bypass the snapshot
            // limit.
            let staged_snapshot_bytes = commit.measure_snapshot_bytes();
            bound(
                LimitKind::SnapshotBytes,
                staged_snapshot_bytes,
                max_snapshot_bytes,
            )?;
            let canonical_noop = base.signature() == crate::format::signature::Signature::Signed
                && (logical_noop || proof_is_noop(&commit.proof));
            if canonical_noop {
                // The staged commit validates all intermediate operations. Its
                // changed patch is then discarded in favor of a native empty
                // edit over the original signed owner.
                let original = base.original_owner_for_noop()?;
                // Replacement is a peak-accounted phase, not an overlap: the
                // staged target and proof must be released before the
                // canonical signed owner is captured.  Keep only the
                // measured peak and authored operation count below.
                drop(commit);
                drop(after);
                (after, commit) = commit_native(
                    &base,
                    original.clone(),
                    new_native_edit_with_snapshot_budget(&base, &original, max_snapshot_bytes)?,
                    operations,
                )?;
                commit.operations = authored_operations;
                commit.snapshot_bytes = commit.snapshot_bytes().max(staged_snapshot_bytes);
                bound(
                    LimitKind::SnapshotBytes,
                    commit.snapshot_bytes(),
                    max_snapshot_bytes,
                )?;
            }
            Ok((after, commit, changes))
        })();
        let freshness = base.check_source_for_write();
        match freshness.and(result) {
            Ok(value) => Ok(value),
            Err(error) => {
                let failure =
                    failure::locate_failure(&base, &items, error, remaining, custom_snapshot_limit);
                if let Some(index) = failure.item()
                    && let Ok(at) = items.binary_search_by_key(&index, |item| item.index)
                    && let Some(key) = items[at].plan.mixed_key.as_deref()
                {
                    return Err(
                        super::request::alternate(std::iter::once(key), failure).with_item(index)
                    );
                }
                Err(failure)
            },
        }
    }
}

fn overlaps(
    seen: &HashMap<(usize, usize, bool), Touched>,
    allow_repeated: bool,
    plan: &Plan,
) -> bool {
    if allow_repeated && plan.text.is_some() && plan.format.is_none() && !plan.notes {
        return false;
    }
    let scope = plan.scope();
    seen.get(&plan.key())
        .is_some_and(|touched| touched.overlaps(scope))
}

fn proof_is_noop(proof: &Proof) -> bool {
    proof.is_noop()
}

/// Compare each text plan's final assignment with the immutable base. Geometry
/// and formatting-only plans retain no complete original state and therefore
/// remain a real commit unless the native patch itself proves an exact no-op.
fn logical_noop(items: &[Item]) -> bool {
    let mut originals = HashMap::<(usize, usize, bool, Scope), String>::new();
    let mut finals = HashMap::<(usize, usize, bool, Scope), String>::new();
    for item in items {
        let plan = &item.plan;
        let Some(original) = plan.original_text.as_ref() else {
            return false;
        };
        if plan.has_geometry()
            || plan
                .format
                .as_ref()
                .is_some_and(|format| !format.values.is_text_only())
        {
            return false;
        }
        let key = (
            plan.target.slide,
            plan.target.position,
            plan.notes,
            plan.scope(),
        );
        originals.entry(key).or_insert_with(|| original.clone());
        let text = match plan.text.as_ref() {
            Some(text) => text.clone(),
            None => match plan.format.as_ref().and_then(|format| format.values.text()) {
                Some(text) => text.to_owned(),
                None => return false,
            },
        };
        finals.insert(key, text);
    }
    !finals.is_empty()
        && finals
            .into_iter()
            .all(|(key, value)| originals.get(&key) == Some(&value))
}

/// A no-op still has to overlap an earlier edit to the same target.
/// Once that edit publishes, admission compares against its new value.
fn unchanged_plan(
    node: &super::super::Node<'_>,
    staged_bytes: usize,
    limits: &SemanticLimits,
) -> Result<Option<Plan>> {
    use super::super::node::Item;
    let (owner, scope) = match node.item() {
        Item::Tree(tree) => (tree, Scope::Shape),
        Item::Cell(cell) => (
            &cell.table,
            Scope::Cell(cell.row as usize, cell.column as usize),
        ),
        Item::Paragraph(text) | Item::Run(text) => {
            let p = text.paragraph as usize;
            let r = text.run as usize;
            let scope = match (text.cell.get(), matches!(node.item(), Item::Run(_))) {
                (None, false) => Scope::Paragraph(p),
                (None, true) => Scope::Run(p, r),
                (Some((row, col)), false) => Scope::CellParagraph(row as usize, col as usize, p),
                (Some((row, col)), true) => Scope::CellRun(row as usize, col as usize, p, r),
            };
            (&text.shape, scope)
        },
        _ => return Ok(None),
    };
    let Some(slide) = owner.container.slide() else {
        return Ok(None);
    };
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    bound(
        LimitKind::StagedBytes,
        staged_bytes,
        limits.max_staged_bytes(),
    )?;
    Ok(Some(Plan {
        mixed_key: None,
        target: Target {
            slot: true,
            slide: slide as usize,
            position: owner.handle.position().get(),
            bounds: None,
        },
        text: None,
        format: None,
        change: ChangeReport::Reapplied(scope),
        staged_bytes,
        original_text: None,
        notes: false,
    }))
}

/// The path and payload admission shared by the one-shot and run planners.
/// `pending` reports whether a plan overlaps an unpublished edit of the
/// run; such a plan is planned again after a barrier publishes that edit.
fn shape_plan(
    file: &Pptx,
    target: &TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
    scene_cache: &mut Option<(usize, CachedScene)>,
    pending: &dyn Fn(&Plan) -> bool,
) -> Result<Option<Plan>> {
    let Some(path) = target.path() else {
        return Ok(None);
    };
    let direct = direct_path(path.path());
    if direct.is_none() && story_path(path.path()).is_none() {
        return Ok(None);
    }
    let Some(kind) = super::request::target_kind(target) else {
        return Ok(None);
    };
    // Nonvisual properties use the native frame editor. Click commands
    // resolve their owner before admitting any accompanying shape values.
    if props.iter().any(|(key, _)| {
        super::super::stacking::key(key.as_str())
            || super::super::links::is_click_key(key.as_str())
            || ["name", "alt", "animation"]
                .iter()
                .any(|s| key.as_str().eq_ignore_ascii_case(s))
    }) {
        return Ok(None);
    }
    let request = super::Request::admit(kind, props, limits)?;
    let mut parsed = None;
    let mut ordinary = ordinary_plan(file, path, direct, props, limits, scene_cache, &mut parsed);
    if let Ok(Some(plan)) = &mut ordinary
        && !plan.notes
        && scene_cache
            .as_ref()
            .and_then(|(_, s)| s.scene.as_ref())
            .is_some_and(Scene::is_rewritten)
    {
        // Multi-key sets can have both writable and branch-owned fields.
        // Keep those on the individual setter for its warning policy.
        if props.len() != 1 {
            return Ok(None);
        }
        if let Some((key, _)) = props.iter().next() {
            let charge = plan.staged_bytes.saturating_add(key.as_str().len());
            if charge > limits.max_staged_bytes() {
                return Ok(None);
            }
            plan.staged_bytes = charge;
            plan.mixed_key = Some(key.as_str().into());
        }
    }
    if let Ok(Some(plan)) = &mut ordinary
        && let Some(format) = &mut plan.format
    {
        // Resolve aliases before checking overlap with pending cell writes.
        // Keep a refused text or border key available to warning mode.
        if let TextTarget::Cell { shape, .. } = format.target
            && scene_cache
                .as_ref()
                .and_then(|(_, s)| s.cells.get(&shape.get()))
                .is_some_and(|(c, _)| c.merges || !format.values.borders.is_empty())
            && let Some(node) = cached_cell(file, path, scene_cache)
            && let super::super::node::Item::Cell(cell) = node.item()
        {
            if !format.values.borders.is_empty()
                && cell.merge_markers()?.iter().any(Option::is_some)
            {
                return Ok(None);
            }
            if let Some(anchor) = cell.anchor()? {
                if format.values.text().is_some() {
                    return Ok(None);
                }
                let (r, c) = (anchor.row as usize, anchor.column as usize);
                format.scope = Scope::Cell(r, c);
                format.target = TextTarget::Cell {
                    shape,
                    row: Position::new(r),
                    column: Position::new(c),
                };
            }
        }
        format.values.include_paragraph_mark = request.include_paragraph_mark;
    }
    if matches!(ordinary, Ok(None))
        && let Some((slide, kind, ordinal, None)) = direct
        && let Some((cached, scene)) = scene_cache.as_ref()
        && *cached == slide
        && let Some(error) = scene.missing_shape(file, path, slide, kind, ordinal)
    {
        return Err(error);
    }
    if !super::reapply::candidate(target, props) {
        return ordinary;
    }
    // A possible no-op must be resolved against the published owner. When
    // the ordinary plan overlaps a pending edit, the barrier publishes that
    // edit first and the replanned assignment is compared then.
    if let Ok(Some(plan)) = &ordinary
        && pending(plan)
    {
        return ordinary;
    }
    {
        // Reuse the same direct-shape cache that native admission uses.
        let node = if let Some((slide, kind, ordinal, None)) = direct {
            if scene_cache
                .as_ref()
                .is_none_or(|(index, cached)| *index != slide || cached.scene.is_none())
            {
                let Some(scene) = coalescible_scene(file, slide)? else {
                    return Ok(None);
                };
                *scene_cache = Some((slide, scene));
            }
            let Some((_, scene)) = scene_cache.as_ref() else {
                return Ok(None);
            };
            let Some(handle) = direct_handle(scene, kind, ordinal)? else {
                // There is no existing value to reapply. Keep an admission
                // failure (such as an invalid width) ahead of the path error.
                return ordinary;
            };
            let element = match kind {
                DirectKind::Shape => Kind::Shape,
                DirectKind::Placeholder => Kind::Placeholder,
            };
            let tree =
                super::super::node::TreeItem::new(slide as u32, element, handle, ordinal as u32);
            // The ordinary plan parsed this shape's text body: the published
            // value is compared against it rather than a second parse.
            let tree = match parsed {
                Some(body) => tree.with_body(body),
                None => tree,
            };
            Some(super::super::Node::new(
                file,
                super::super::node::Item::Tree(tree),
            ))
        } else if let (Some((slide, kind, ordinal, Some(step))), Some(body)) = (direct, parsed) {
            // The ordinary plan parsed this shape's text body: address the
            // paragraph or run in it rather than parse the body again.
            let Some((_, scene)) = scene_cache.as_ref() else {
                return Ok(None);
            };
            let Some(handle) = direct_handle(scene, kind, ordinal)? else {
                return Ok(None);
            };
            let element = match kind {
                DirectKind::Shape => Kind::Shape,
                DirectKind::Placeholder => Kind::Placeholder,
            };
            let shape =
                super::super::node::TreeItem::new(slide as u32, element, handle, ordinal as u32)
                    .with_body(Arc::clone(&body));
            text_node(file, shape, body, step, CellRef::NONE)
        } else if let Some(cell) = cached_cell(file, path, scene_cache) {
            // The ordinary plan indexed this table's cells: address the
            // cell in the cached scene rather than navigate to it again.
            Some(cell)
        } else {
            // A text or story step reads the slide scene the ordinary plan
            // cached.
            let target = direct
                .map(|(slide, ..)| slide)
                .or_else(|| story_path(path.path()).map(|story| story.slide));
            let nav = match (target, scene_cache.as_ref()) {
                (Some(target), Some((slide, cached))) if *slide == target => {
                    match (cached.scene.as_ref(), u32::try_from(*slide)) {
                        (Some(scene), Ok(position)) => {
                            super::super::Nav::with_slide_scene(file, position, scene)
                        },
                        _ => super::super::Nav::new(file),
                    }
                },
                _ => super::super::Nav::new(file),
            };
            crate::path::resolve::get(&nav, path).ok()
        };
        if let Some(node) = node {
            let matches = props
                .iter()
                .filter(|(key, value)| super::reapply::matches_report(&node, key.as_str(), value))
                .count();
            if matches > 0 {
                // A mixed request needs the ordinary writer to retain just
                // the changed fields against the newly published target.
                if matches != props.len() {
                    return Ok(None);
                }
                return unchanged_plan(&node, request.bytes(), limits);
            }
        }
    }
    ordinary
}

/// The paragraph or run node `step` addresses in `body`, the text body of
/// `shape` or of its table cell `cell`; `None` when it has no such
/// paragraph or run.
fn text_node<'f>(
    file: &'f Pptx,
    shape: super::super::node::TreeItem,
    body: Arc<litchi_drawingml::text::body::Body>,
    step: TextStep,
    cell: CellRef,
) -> Option<super::super::Node<'f>> {
    use super::super::node::{Item, TextItem};
    let to_u32 = |value: usize| u32::try_from(value).ok();
    let item = match step {
        TextStep::Paragraph(paragraph) => {
            body.paragraphs.get(paragraph)?;
            let paragraph = to_u32(paragraph)?;
            Item::Paragraph(TextItem {
                shape,
                body,
                paragraph,
                run: 0,
                ordinal: paragraph,
                cell,
            })
        },
        TextStep::Run(paragraph, ordinal) => {
            let (run, _) = body
                .paragraphs
                .get(paragraph)?
                .runs
                .iter()
                .enumerate()
                .filter(|(_, run)| super::super::text::listed_run(run) == Some(Kind::Run))
                .nth(ordinal)?;
            let (paragraph, run, ordinal) = (to_u32(paragraph)?, to_u32(run)?, to_u32(ordinal)?);
            Item::Run(TextItem {
                shape,
                body,
                paragraph,
                run,
                ordinal,
                cell,
            })
        },
    };
    Some(super::super::Node::new(file, item))
}

/// The cell, or its paragraph or run, that a story path names, built from
/// the scene and the cell index the ordinary plan cached; `None` when either
/// is missing.
fn cached_cell<'f>(
    file: &'f Pptx,
    path: &crate::path::PathArg<'_>,
    scene_cache: &mut Option<(usize, CachedScene)>,
) -> Option<super::super::Node<'f>> {
    use super::super::node::{Item, TableItem, TreeItem};
    let story = story_path(path.path())?;
    let (table, row, column) = story.cell?;
    let (slide, cached) = scene_cache.as_mut()?;
    if *slide != story.slide {
        return None;
    }
    let frame = *cached.tables.get(table)?;
    let (cells, reader) = cached.cells.get_mut(&frame)?;
    if !cells.index.has_cell(row, column) {
        return None;
    }
    if reader.is_none() {
        let handle = cached.scene.as_ref()?.shape(Position::new(frame)).ok()??;
        let tree = TreeItem::new(
            u32::try_from(*slide).ok()?,
            Kind::Table,
            handle,
            u32::try_from(table).ok()?,
        );
        // Initialize the shared frame before cloning. Property lookup still
        // handles any read error under the existing reapplication rules.
        let _ = tree.table_index();
        *reader = Some(Box::new(tree));
    }
    let item = TableItem {
        table: reader.as_deref()?.clone(),
        row: u32::try_from(row).ok()?,
        column: u32::try_from(column).ok()?,
    };
    let Some(paragraph) = story.paragraph else {
        return Some(super::super::Node::new(file, Item::Cell(item)));
    };
    // Navigation reaches a paragraph through the table's direct rows and
    // cells only, while the cell index also counts nested ones.
    let grid = item.table.table_grid().ok()??;
    if *grid.get(row)? <= item.column {
        return None;
    }
    let step = match story.run {
        Some(run) => TextStep::Run(paragraph, run),
        None => TextStep::Paragraph(paragraph),
    };
    let body = Arc::new(super::super::text::cell_body(&item).ok()??);
    let cell = CellRef::new(item.row, item.column)?;
    text_node(file, item.table, body, step, cell)
}

/// The native plan of an assignment that is not a reported value.
/// `parsed` receives the text body a direct shape, paragraph or run plan
/// parsed.
fn ordinary_plan(
    file: &Pptx,
    path: &crate::path::PathArg<'_>,
    direct: Option<(usize, DirectKind, usize, Option<TextStep>)>,
    props: &Props<'_>,
    limits: &SemanticLimits,
    scene_cache: &mut Option<(usize, CachedScene)>,
    parsed: &mut Option<Arc<litchi_drawingml::text::body::Body>>,
) -> Result<Option<Plan>> {
    if super::paint::has_rich_color(props) {
        return Ok(None);
    }
    let Some((slide, kind, ordinal, text)) = direct else {
        return story_plan(file, path, props, limits, scene_cache);
    };
    if let Some(text) = text {
        return text_plan(
            file,
            slide,
            kind,
            ordinal,
            text,
            props,
            limits,
            scene_cache,
            parsed,
        );
    }
    let values = admit_shape_props(props, limits)?;
    if values.click {
        return Ok(None);
    }
    if !values.format.is_empty() {
        if values.text.is_some() || values.has_geometry() || !values.format.coalescible() {
            return Ok(None);
        }
        return format_plan(
            file,
            slide,
            kind,
            ordinal,
            Scope::Shape,
            values.format,
            limits,
            scene_cache,
            parsed,
        );
    }
    if values.text.is_none() && !values.has_geometry() {
        return Ok(None);
    }
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    let staged_bytes = values.charge();
    bound(
        LimitKind::StagedBytes,
        staged_bytes,
        limits.max_staged_bytes(),
    )?;

    if scene_cache
        .as_ref()
        .is_none_or(|(cached_slide, cached)| *cached_slide != slide || cached.scene.is_none())
    {
        let Some(cached) = coalescible_scene(file, slide)? else {
            return Ok(None);
        };
        *scene_cache = Some((slide, cached));
    }
    let Some((_, cached)) = scene_cache.as_ref() else {
        return Err(error(
            Code::InternalError,
            "PPTX shape scene cache was lost during admission",
        ));
    };
    let Some(handle) = direct_handle(cached, kind, ordinal)? else {
        return Ok(None);
    };
    let common = handle.view().common();
    // Plain text replacement on a mixed slide uses the opened
    // writer. Formatting and geometry use the native source index.
    if values.text.is_some() && cached.scene.as_ref().is_some_and(Scene::is_rewritten) {
        return Ok(None);
    }
    if let Some(new) = values.text.as_deref()
        && common
            .text()
            .is_none_or(|old| old.is_empty() || super::needs_body_edit(old, new))
    {
        return Ok(None);
    }
    if values.has_geometry() && !matches!(handle.view(), litchi_pptx::shape::Shape::Auto(_)) {
        return Err(error(
            Code::UnsupportedCapability,
            "shape geometry requires a direct p:sp shape",
        ));
    }
    let current_bounds = common
        .bounds()
        .map(|bounds| (bounds.x(), bounds.y(), bounds.width(), bounds.height()));
    let bounds = if values.has_geometry() {
        let current = current_bounds.ok_or_else(|| {
            error(
                Code::MissingProperty,
                "shape geometry requires a complete local transform",
            )
            .with_property_wire("geometry")
        })?;
        let complete = (
            values.geometry[0].unwrap_or(current.0),
            values.geometry[1].unwrap_or(current.1),
            values.geometry[2].unwrap_or(current.2),
            values.geometry[3].unwrap_or(current.3),
        );
        if complete.2 <= 0 {
            return Err(error(Code::InvalidValue, "shape width must be positive")
                .with_property_wire("width"));
        }
        if complete.3 <= 0 {
            return Err(error(Code::InvalidValue, "shape height must be positive")
                .with_property_wire("height"));
        }
        Some(complete)
    } else {
        None
    };
    let current_text = values.text.as_ref().and_then(|_| {
        common.text().map(|text| {
            if file.signature() == crate::format::signature::Signature::Signed {
                std::borrow::Cow::Owned(text.to_owned())
            } else {
                std::borrow::Cow::Borrowed(text)
            }
        })
    });
    let mut changed = values
        .text
        .as_deref()
        .is_some_and(|text| current_text.as_deref() != Some(text));
    if let Some(requested) = values.geometry[0]
        && current_bounds.is_none_or(|bounds| bounds.0 != requested)
    {
        changed = true;
    }
    if let Some(requested) = values.geometry[1]
        && current_bounds.is_none_or(|bounds| bounds.1 != requested)
    {
        changed = true;
    }
    if let Some(requested) = values.geometry[2]
        && current_bounds.is_none_or(|bounds| bounds.2 != requested)
    {
        changed = true;
    }
    if let Some(requested) = values.geometry[3]
        && current_bounds.is_none_or(|bounds| bounds.3 != requested)
    {
        changed = true;
    }
    let original_text = (file.signature() == crate::format::signature::Signature::Signed)
        .then(|| current_text.map(|text| text.into_owned()))
        .flatten();
    Ok(Some(Plan {
        mixed_key: None,
        target: Target {
            slot: true,
            slide,
            position: handle.position().get(),
            bounds,
        },
        text: values.text,
        format: None,
        change: ChangeReport::Known(changed),
        staged_bytes,
        original_text,
        notes: false,
    }))
}

/// The paragraph or run a direct text path names.
#[derive(Clone, Copy)]
enum TextStep {
    Paragraph(usize),
    Run(usize, usize),
}

/// A formatting plan for a direct paragraph or run path.
fn text_plan(
    file: &Pptx,
    slide: usize,
    kind: DirectKind,
    ordinal: usize,
    step: TextStep,
    props: &Props<'_>,
    limits: &SemanticLimits,
    scene_cache: &mut Option<(usize, CachedScene)>,
    parsed: &mut Option<Arc<litchi_drawingml::text::body::Body>>,
) -> Result<Option<Plan>> {
    let table = match step {
        TextStep::Paragraph(_) => {
            text::admit_for(&PARAGRAPH_WRITE_TABLE, props, Operation::Set, limits)
        },
        TextStep::Run(..) => text::admit_for(&RUN_WRITE_TABLE, props, Operation::Set, limits),
    };
    // A click action or a refused key leaves the plan to the ordinary
    // writer, which reports it.
    let Ok(values) = table else {
        return Ok(None);
    };
    if !values.coalescible() {
        return Ok(None);
    }
    // A line break in run text is refused by the ordinary writer.
    // Paragraph text rebuilds the paragraph's runs.
    if matches!(step, TextStep::Run(..))
        && values
            .text()
            .is_some_and(|text| text.contains(['\n', '\r']))
    {
        return Ok(None);
    }
    let scope = match step {
        TextStep::Paragraph(paragraph) => Scope::Paragraph(paragraph),
        // The run's child index is resolved against the body below.
        TextStep::Run(paragraph, run) => Scope::Run(paragraph, run),
    };
    format_plan(
        file,
        slide,
        kind,
        ordinal,
        scope,
        values,
        limits,
        scene_cache,
        parsed,
    )
}

/// A formatting plan of a direct shape, paragraph or run, resolved against
/// the run's base and judged against the reader's model of its text.
fn format_plan(
    file: &Pptx,
    slide: usize,
    kind: DirectKind,
    ordinal: usize,
    scope: Scope,
    values: TextValues,
    limits: &SemanticLimits,
    scene_cache: &mut Option<(usize, CachedScene)>,
    parsed: &mut Option<Arc<litchi_drawingml::text::body::Body>>,
) -> Result<Option<Plan>> {
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    let staged_bytes = values.charge().saturating_add(if scope == Scope::Shape {
        super::shape_charge(false)
    } else {
        0
    });
    bound(
        LimitKind::StagedBytes,
        staged_bytes,
        limits.max_staged_bytes(),
    )?;
    let first_lookup = scene_cache.is_none();
    if scene_cache
        .as_ref()
        .is_none_or(|(cached_slide, cached)| *cached_slide != slide || cached.scene.is_none())
    {
        let Some(cached) = coalescible_scene(file, slide)? else {
            return Ok(None);
        };
        *scene_cache = Some((slide, cached));
    }
    let Some((_, cached)) = scene_cache.as_ref() else {
        return Err(error(
            Code::InternalError,
            "PPTX shape scene cache was lost during admission",
        ));
    };
    if values.assigns_rgb() && cached.has_preset_color() {
        return Ok(None);
    }
    let Some(handle) = direct_handle(cached, kind, ordinal)? else {
        return Ok(None);
    };
    // A fill, a picture and 3-D effects alone belong to spPr. Every other
    // coalescible shape assignment here needs the same text body as a
    // text-only edit.
    if values.paints_shape() {
        // Leave a missing properties element to the ordinary writer. It
        // can report this target immediately, before we collect more plans.
        if first_lookup
            && handle.view().bounds().is_none()
            && memchr::memmem::find(handle.view().xml()?, b"spPr").is_none()
        {
            return Ok(None);
        }
        if file.signature() == crate::format::signature::Signature::Signed
            || (!file.edits_eagerly()
                && values.edits_images(handle.view().xml().map_err(native_error)?))
        {
            return Ok(None);
        }
        if !values.leaves_text() {
            let Ok(Some(body)) = handle.view().text_body() else {
                return Ok(None);
            };
            *parsed = Some(Arc::new(body));
        }
        let shape = handle.position();
        return Ok(Some(Plan {
            mixed_key: None,
            target: Target {
                slot: true,
                slide,
                position: shape.get(),
                bounds: None,
            },
            text: None,
            format: Some(Box::new(Format {
                target: TextTarget::Shape { shape },
                scope,
                values,
            })),
            change: ChangeReport::AtCommit,
            staged_bytes,
            original_text: None,
            notes: false,
        }));
    }
    let Ok(Some(body)) = handle.view().text_body() else {
        return Ok(None);
    };
    let body = &*parsed.insert(Arc::new(body));
    let shape = handle.position();
    let (target, scope, original_text) = match scope {
        Scope::Shape => (TextTarget::Shape { shape }, Scope::Shape, None),
        Scope::Paragraph(index) => {
            let Some(paragraph) = body.paragraphs.get(index) else {
                return Ok(None);
            };
            (
                TextTarget::Paragraph {
                    shape,
                    paragraph: Position::new(index),
                },
                Scope::Paragraph(index),
                (file.signature() == crate::format::signature::Signature::Signed
                    && values.text().is_some())
                .then(|| paragraph.text()),
            )
        },
        Scope::Run(paragraph_index, ordinal) => {
            let Some(paragraph) = body.paragraphs.get(paragraph_index) else {
                return Ok(None);
            };
            let Some((index, run)) = paragraph
                .runs
                .iter()
                .enumerate()
                .filter(|(_, run)| super::super::text::listed_run(run) == Some(Kind::Run))
                .nth(ordinal)
            else {
                return Ok(None);
            };
            (
                TextTarget::Run {
                    shape,
                    paragraph: Position::new(paragraph_index),
                    run: Position::new(index),
                },
                Scope::Run(paragraph_index, index),
                (file.signature() == crate::format::signature::Signature::Signed
                    && values.text().is_some())
                .then(|| run.text.clone()),
            )
        },
        // Cell scopes are planned by `story_plan`.
        Scope::Cell(..) | Scope::CellParagraph(..) | Scope::CellRun(..) => return Ok(None),
    };
    // The reader exposes inherited formatting and empty paragraph marks.
    // Only the native splice knows which assignments actually changed bytes.
    Ok(Some(Plan {
        mixed_key: None,
        target: Target {
            slot: true,
            slide,
            position: shape.get(),
            bounds: None,
        },
        text: None,
        format: Some(Box::new(Format {
            target,
            scope,
            values,
        })),
        change: ChangeReport::AtCommit,
        staged_bytes,
        original_text,
        notes: false,
    }))
}

/// A cell or notes path: zero-based ordinals.
#[derive(Clone, Copy)]
struct StoryPath {
    slide: usize,
    /// `(table, row, cell)` of a table path; `None` for the notes page.
    cell: Option<(usize, usize, usize)>,
    paragraph: Option<usize>,
    run: Option<usize>,
}

impl StoryPath {
    const fn notes(&self) -> bool {
        self.cell.is_none()
    }
}

/// An absolute, all-ordinal table-cell path (`/slide[N]/table[M]/tr[R]/
/// tc[C]`, optionally `/paragraph[K]` and `/run[J]`) or notes path
/// (`/slide[N]/notes/paragraph[K]`, optionally `/run[J]`).
fn story_path(path: &Path<'_>) -> Option<StoryPath> {
    if !path.is_absolute() {
        return None;
    }
    let steps = path.steps();
    let [slide, rest @ ..] = steps else {
        return None;
    };
    let slide = index_of(slide, &["slide"])?;
    let (cell, text) = match rest {
        [notes, text @ ..]
            if notes.name().eq_ignore_ascii_case("notes") && notes.predicates().is_empty() =>
        {
            (None, text)
        },
        [table, row, cell, text @ ..] => (
            Some((
                index_of(table, &["table"])?,
                index_of(row, &["tr"])?,
                index_of(cell, &["tc"])?,
            )),
            text,
        ),
        _ => return None,
    };
    let (paragraph, run) = match text {
        [] if cell.is_some() => (None, None),
        [paragraph] => (
            Some(index_of(paragraph, &["paragraph", "p", "para"])?),
            None,
        ),
        [paragraph, run] => (
            Some(index_of(paragraph, &["paragraph", "p", "para"])?),
            Some(index_of(run, &["run", "r"])?),
        ),
        _ => return None,
    };
    Some(StoryPath {
        slide,
        cell,
        paragraph,
        run,
    })
}

/// A formatting plan of a table cell, a cell paragraph or run, or a notes
/// paragraph or run. Tables and the notes body are read once
/// per run and slide (the run's base is immutable); anything the plan
/// cannot judge falls back to the ordinary writer.
fn story_plan(
    file: &Pptx,
    path: &crate::path::PathArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
    scene_cache: &mut Option<(usize, CachedScene)>,
) -> Result<Option<Plan>> {
    use crate::format::pptx::spec::CELL_WRITE_TABLE;
    let Some(story) = story_path(path.path()) else {
        return Ok(None);
    };
    let notes = story.notes();
    if notes && !file.edits_eagerly() {
        return Ok(None);
    }
    let table = match (story.paragraph, story.run) {
        (None, _) => text::admit_for(&CELL_WRITE_TABLE, props, Operation::Set, limits),
        (Some(_), None) => text::admit_for(&PARAGRAPH_WRITE_TABLE, props, Operation::Set, limits),
        (Some(_), Some(_)) => text::admit_for(&RUN_WRITE_TABLE, props, Operation::Set, limits),
    };
    let Ok(values) = table else {
        return Ok(None);
    };
    let admitted = match (story.paragraph, story.run) {
        (None, _) => values.cell_coalescible(),
        (Some(_), None) => values.coalescible(),
        (Some(_), Some(_)) => {
            values.coalescible()
                && !values
                    .text()
                    .is_some_and(|text| text.contains(['\n', '\r']))
        },
    };
    if !admitted {
        return Ok(None);
    }
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    let mut staged_bytes = values.charge();
    bound(
        LimitKind::StagedBytes,
        staged_bytes,
        limits.max_staged_bytes(),
    )?;
    if scene_cache.as_ref().is_none_or(|(cached_slide, cached)| {
        *cached_slide != story.slide || (!notes && cached.scene.is_none())
    }) {
        let cached = if notes {
            CachedScene {
                preset_colors: Default::default(),
                scene: None,
                shapes: Box::default(),
                placeholders: Box::default(),
                tables: Box::default(),
                cells: HashMap::new(),
                notes: None,
            }
        } else {
            let Some(cached) = coalescible_scene(file, story.slide)? else {
                return Ok(None);
            };
            cached
        };
        *scene_cache = Some((story.slide, cached));
    }
    let Some((_, cached)) = scene_cache.as_mut() else {
        return Err(error(
            Code::InternalError,
            "PPTX shape scene cache was lost during admission",
        ));
    };
    if !notes && values.assigns_rgb() && cached.has_preset_color() {
        return Ok(None);
    }
    let (shape, target, scope, original_text) = match story.cell {
        None => {
            let notes_was_cached = cached.notes.is_some();
            if !notes_was_cached {
                let capture_text = file.signature() == crate::format::signature::Signature::Signed;
                let remaining = limits.max_staged_bytes().saturating_sub(staged_bytes);
                let body = file.notes_body(story.slide, || {
                    read_notes(file, story.slide, capture_text, remaining)
                })?;
                cached.notes = Some(body);
            }
            if !notes_was_cached {
                let charge = cached
                    .notes
                    .as_ref()
                    .and_then(|notes| notes.as_ref())
                    .and_then(|(_, _, body)| body.as_ref())
                    .map(|body| body_capture_charge(body.as_ref()))
                    .unwrap_or(0);
                staged_bytes = staged_bytes.saturating_add(charge);
                bound(
                    LimitKind::StagedBytes,
                    staged_bytes,
                    limits.max_staged_bytes(),
                )?;
            }
            let Some(Some((position, index, body))) = &cached.notes else {
                return Ok(None);
            };
            // The paragraph and listed run the text step names, and the
            // run's child index; the leaf reports the change.
            let Some(paragraph) = story.paragraph.filter(|p| *p < index.paragraph_count()) else {
                return Ok(None);
            };
            let run = match story.run {
                None => None,
                Some(ordinal) => match index.text_run(paragraph, ordinal) {
                    Some(run) => Some(run),
                    None => return Ok(None),
                },
            };
            let shape = Position::new(*position);
            let original_text = body
                .as_ref()
                .and_then(|body| story_text(body, story.paragraph, story.run));
            let (target, scope) = match run {
                None => (
                    TextTarget::Paragraph {
                        shape,
                        paragraph: Position::new(paragraph),
                    },
                    Scope::Paragraph(paragraph),
                ),
                Some(run) => (
                    TextTarget::Run {
                        shape,
                        paragraph: Position::new(paragraph),
                        run: Position::new(run),
                    },
                    Scope::Run(paragraph, run),
                ),
            };
            (shape, target, scope, original_text)
        },
        Some((table, row, column)) => {
            let Some(&frame) = cached.tables.get(table) else {
                return Ok(None);
            };
            let cells = match cached.cells.get(&frame) {
                Some((cells, _)) => Arc::clone(cells),
                None => {
                    let capture_text =
                        file.signature() == crate::format::signature::Signature::Signed;
                    let remaining = limits.max_staged_bytes().saturating_sub(staged_bytes);
                    let Some(cells) = file.table_cells(story.slide, frame, || {
                        read_cells(cached, frame, capture_text, remaining)
                    })?
                    else {
                        return Ok(None);
                    };
                    cached.cells.try_reserve(1).map_err(allocation)?;
                    let capture_charge = cells.capture_charge();
                    cached.cells.insert(frame, (Arc::clone(&cells), None));
                    staged_bytes = staged_bytes.saturating_add(capture_charge);
                    bound(
                        LimitKind::StagedBytes,
                        staged_bytes,
                        limits.max_staged_bytes(),
                    )?;
                    cells
                },
            };
            let index = &cells.index;
            if !index.has_cell(row, column) {
                return Ok(None);
            }
            if (values.assigns_cell_fill() || values.paints_shape())
                && !file.edits_eagerly()
                && let Some(scene) = cached.scene.as_ref()
                && let Ok(Some(table)) = scene.shape(Position::new(frame))
                && let xml = table.view().xml().map_err(native_error)?
                && values.edits_images_of(|| cells.hold_image(xml))
            {
                return Ok(None);
            }
            let shape = Position::new(frame);
            let original_text = cells.bodies.as_ref().and_then(|bodies| {
                let body = bodies.get(row)?.get(column)?.as_ref()?;
                story_text(body, story.paragraph, story.run)
            });
            let (row_at, column_at) = (Position::new(row), Position::new(column));
            match (story.paragraph, story.run) {
                (None, _) => (
                    shape,
                    TextTarget::Cell {
                        shape,
                        row: row_at,
                        column: column_at,
                    },
                    Scope::Cell(row, column),
                    original_text,
                ),
                (Some(paragraph), run) => {
                    if index
                        .paragraph_count(row, column)
                        .is_none_or(|count| paragraph >= count)
                    {
                        return Ok(None);
                    }
                    match run {
                        None => (
                            shape,
                            TextTarget::CellParagraph {
                                shape,
                                row: row_at,
                                column: column_at,
                                paragraph: Position::new(paragraph),
                            },
                            Scope::CellParagraph(row, column, paragraph),
                            original_text,
                        ),
                        Some(ordinal) => {
                            let Some(run) = index.text_run(row, column, paragraph, ordinal) else {
                                return Ok(None);
                            };
                            (
                                shape,
                                TextTarget::CellRun {
                                    shape,
                                    row: row_at,
                                    column: column_at,
                                    paragraph: Position::new(paragraph),
                                    run: Position::new(run),
                                },
                                Scope::CellRun(row, column, paragraph, run),
                                original_text,
                            )
                        },
                    }
                },
            }
        },
    };
    Ok(Some(Plan {
        mixed_key: None,
        target: Target {
            slot: true,
            slide: story.slide,
            position: shape.get(),
            bounds: None,
        },
        text: None,
        format: Some(Box::new(Format {
            target,
            scope,
            values,
        })),
        change: ChangeReport::AtCommit,
        staged_bytes,
        original_text,
        notes,
    }))
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum DirectKind {
    Shape,
    Placeholder,
}

fn direct_path(path: &Path<'_>) -> Option<(usize, DirectKind, usize, Option<TextStep>)> {
    if !path.is_absolute() {
        return None;
    }
    let steps = path.steps();
    let (slide_step, leaf, text) = match steps {
        [slide_step, leaf] => (slide_step, leaf, None),
        [slide_step, leaf, paragraph] => (
            slide_step,
            leaf,
            Some(TextStep::Paragraph(index_of(
                paragraph,
                &["paragraph", "p", "para"],
            )?)),
        ),
        [slide_step, leaf, paragraph, run] => (
            slide_step,
            leaf,
            Some(TextStep::Run(
                index_of(paragraph, &["paragraph", "p", "para"])?,
                index_of(run, &["run", "r"])?,
            )),
        ),
        _ => return None,
    };
    let [Predicate::Index(slide)] = slide_step.predicates() else {
        return None;
    };
    let [Predicate::Index(ordinal)] = leaf.predicates() else {
        return None;
    };
    if !slide_step.name().eq_ignore_ascii_case("slide") {
        return None;
    }
    let kind = if leaf.name().eq_ignore_ascii_case("placeholder")
        || leaf.name().eq_ignore_ascii_case("ph")
    {
        DirectKind::Placeholder
    } else if leaf.name().eq_ignore_ascii_case("shape")
        || leaf.name().eq_ignore_ascii_case("textbox")
        || leaf.name().eq_ignore_ascii_case("title")
    {
        DirectKind::Shape
    } else {
        return None;
    };
    Some((slide.get(), kind, ordinal.get(), text))
}

/// The ordinal of a step named one of `names` with one index predicate.
fn index_of(step: &litchi_core::selector::Step<'_>, names: &[&str]) -> Option<usize> {
    if !names
        .iter()
        .any(|name| step.name().eq_ignore_ascii_case(name))
    {
        return None;
    }
    match step.predicates() {
        [Predicate::Index(index)] => Some(index.get()),
        _ => None,
    }
}

fn coalescible_scene(file: &Pptx, slide: usize) -> Result<Option<CachedScene>> {
    let Some(scene) = file.slide_scene(slide)? else {
        return Ok(None);
    };
    let mut shapes = Vec::new();
    let mut placeholders = Vec::new();
    shapes.try_reserve(scene.len()).map_err(allocation)?;
    placeholders.try_reserve(scene.len()).map_err(allocation)?;
    for handle in scene.roots() {
        if steps::tree_kind(&handle) != Some(Kind::Shape) {
            continue;
        }
        shapes.push(handle.position().get());
        if handle.view().common().placeholder().is_some() {
            placeholders.push(handle.position().get());
        }
    }
    let mut tables = Vec::new();
    for handle in scene.roots() {
        if steps::tree_kind(&handle) == Some(Kind::Table) {
            tables.try_reserve(1).map_err(allocation)?;
            tables.push(handle.position().get());
        }
    }
    Ok(Some(CachedScene {
        preset_colors: Default::default(),
        scene: Some(scene),
        shapes: shapes.into_boxed_slice(),
        placeholders: placeholders.into_boxed_slice(),
        tables: tables.into_boxed_slice(),
        cells: HashMap::new(),
        notes: None,
    }))
}

/// Read slide `slide`'s notes body placeholder.
fn read_notes(
    file: &Pptx,
    slide: usize,
    capture_text: bool,
    max_staged_bytes: usize,
) -> Result<NotesBody> {
    // As the navigator resolves `/slide[N]/notes/paragraph[K]`: the notes
    // page must have notes text, and its first body placeholder holds the
    // paragraphs.
    let Some((true, scene)) = file.slide_notes_view(slide)? else {
        return Ok(None);
    };
    let found = scene.roots().find(|handle| {
        handle
            .view()
            .common()
            .placeholder()
            .is_some_and(|placeholder| placeholder.kind() == Some("body"))
    });
    Ok(match found {
        // `Slide::notes` has read the body (its text): its structure is
        // indexed without reading it again.
        Some(handle) => match handle.view().common().read_text_index() {
            Ok(Some(index)) => {
                let body = if capture_text {
                    let body = handle.view().common().text_body()?;
                    if let Some(body) = &body {
                        bound(
                            LimitKind::StagedBytes,
                            body_capture_charge(body),
                            max_staged_bytes,
                        )?;
                    }
                    body.map(Arc::new)
                } else {
                    None
                };
                Some((handle.position().get(), Arc::new(index), body))
            },
            _ => None,
        },
        None => None,
    })
}

/// Read every cell of the table at scene position `position` once.
fn read_cells(
    cached: &CachedScene,
    position: usize,
    capture_text: bool,
    max_staged_bytes: usize,
) -> Result<Option<Arc<Cells>>> {
    let Some(handle) = cached
        .scene
        .as_ref()
        .ok_or_else(|| error(Code::InternalError, "PPTX table plan has no main scene"))?
        .shape(Position::new(position))
        .map_err(|_| error(Code::InternalError, "cached PPTX table position is invalid"))?
    else {
        return Ok(None);
    };
    let index = handle.cell_text_index()?;
    let bodies = if capture_text {
        let rows = handle.table()?.cell_contents()?;
        // Account for the complete retained shape before allocating any
        // `Arc<Body>`. The caller passes the remaining run budget, so this
        // preflight keeps a large signed table from bypassing the limit while
        // a partially filled cache is still private.
        let mut retained = size_of::<Vec<CapturedRow>>()
            .saturating_add(rows.len().saturating_mul(size_of::<CapturedRow>()));
        for row in &rows {
            retained = retained
                .saturating_add(row.len().saturating_mul(size_of::<Option<CapturedBody>>()));
            for (_, body) in row {
                if let Some(body) = body {
                    retained = retained.saturating_add(body_capture_charge(body));
                }
            }
        }
        if retained > max_staged_bytes {
            return Err(TransactionError::Limit {
                kind: LimitKind::StagedBytes,
                observed: retained,
                maximum: max_staged_bytes,
            }
            .into());
        }
        let mut output = Vec::new();
        output.try_reserve_exact(rows.len()).map_err(allocation)?;
        for row in rows {
            let mut cells = Vec::new();
            cells.try_reserve_exact(row.len()).map_err(allocation)?;
            for (_, body) in row {
                let Some(body) = body else {
                    cells.push(None);
                    continue;
                };
                cells.push(Some(Arc::new(body)));
            }
            output.push(cells);
        }
        Some(output)
    } else {
        None
    };
    Ok(Some(Arc::new(Cells {
        index,
        bodies,
        images: Default::default(),
        merges: memchr::memmem::find(handle.view().xml()?, b"Merge").is_some(),
    })))
}

fn body_capture_charge(body: &litchi_drawingml::text::body::Body) -> usize {
    let mut bytes = size_of_val(body);
    for paragraph in &body.paragraphs {
        bytes = bytes.saturating_add(size_of_val(paragraph)).saturating_add(
            paragraph
                .runs
                .iter()
                .map(|run| {
                    size_of_val(run)
                        .saturating_add(run.text.len())
                        .saturating_add(size_of_val(&run.properties))
                })
                .sum::<usize>(),
        );
    }
    bytes
}

fn story_text(
    body: &litchi_drawingml::text::body::Body,
    paragraph: Option<usize>,
    run: Option<usize>,
) -> Option<String> {
    let Some(paragraph) = paragraph else {
        return Some(body.text());
    };
    let paragraph = body.paragraphs.get(paragraph)?;
    match run {
        Some(run) => paragraph.runs.get(run).map(|run| run.text.clone()),
        None => Some(paragraph.text()),
    }
}

fn direct_handle(cached: &CachedScene, kind: DirectKind, ordinal: usize) -> Result<Option<Handle>> {
    let position = match kind {
        DirectKind::Shape => cached.shapes.get(ordinal).copied(),
        DirectKind::Placeholder => cached.placeholders.get(ordinal).copied(),
    };
    let Some(position) = position else {
        return Ok(None);
    };
    cached
        .scene
        .as_ref()
        .ok_or_else(|| error(Code::InternalError, "PPTX shape plan has no main scene"))?
        .shape(Position::new(position))
        .map_err(|_| error(Code::InternalError, "cached PPTX shape position is invalid"))
}

fn bound(kind: LimitKind, observed: usize, maximum: usize) -> Result<()> {
    if observed > maximum {
        return Err(TransactionError::Limit {
            kind,
            observed,
            maximum,
        }
        .into());
    }
    Ok(())
}

/// Build a native editor whose own encoded-patch limit is the transaction's
/// remaining snapshot budget.  The native packages perform the exact
/// before/after wire-size preflight at commit; the facade only contributes the
/// remaining budget and never substitutes a Rust struct size for that proof.
fn new_native_edit_with_snapshot_budget(
    _base: &Pptx,
    source: &Editable,
    remaining_snapshot: usize,
) -> Result<NativeEdit> {
    let native_limit = remaining_snapshot;
    match source {
        Editable::Source(package) => package
            .edit_with_options(
                litchi_pptx::source::EditOptions::default().max_patch_bytes(native_limit),
            )
            .map(NativeEdit::Source)
            .map_err(native_error),
        Editable::Eager(package) => {
            let options = litchi_pptx::opened::EditOptions::default()
                .limits(litchi_pptx::opened::Limits::default().with_max_patch_bytes(native_limit));
            package
                .edit_with_options(options)
                .map(NativeEdit::Eager)
                .map_err(native_error)
        },
    }
}

fn native_error(error: litchi_pptx::Error) -> Error {
    Error::from(error).with_format(FileFormat::Pptx)
}

fn stage_all(
    edit: &mut NativeEdit,
    items: &[Item],
    changes: &mut Vec<(usize, bool)>,
) -> Result<usize> {
    let mut operations = 0_usize;
    for run in items.chunk_by(|left, right| {
        left.plan.target.slide == right.plan.target.slide
            && left.plan.format.is_some() == right.plan.format.is_some()
            && left.plan.notes == right.plan.notes
    }) {
        let duplicate = if run.iter().any(|item| item.plan.original_text.is_some()) {
            let mut targets = HashSet::new();
            run.iter().any(|item| !targets.insert(item.plan.key()))
        } else {
            false
        };
        if duplicate {
            for item in run {
                stage_one(edit, &item.plan)?;
                operations = operations.saturating_add(1);
            }
            continue;
        }
        if run[0].plan.notes {
            operations = operations.saturating_add(stage_notes(
                edit,
                run[0].plan.target.slide,
                run,
                changes,
            )?);
            continue;
        }
        let kind = if run[0].plan.format.is_some() {
            BatchKind::Format
        } else if run.iter().any(|item| item.plan.target.bounds.is_some()) {
            BatchKind::Properties
        } else {
            BatchKind::Text
        };
        operations = operations.saturating_add(
            stage_batch(edit, run[0].plan.target.slide, kind, run, changes)
                .map_err(|error| error.with_item(run[0].index))?,
        );
    }
    Ok(operations)
}

// Retain each native chunk's target and text-byte admission while submitting
// all disjoint chunks together for one whole-slide publication.
fn chunk_ranges(items: &[Item]) -> Result<Vec<std::ops::Range<usize>>> {
    let mut chunks = Vec::new();
    let text_limit = litchi_pptx::opened::Limits::default().max_text_bytes();
    let mut start = 0;
    while start < items.len() {
        let maximum = items
            .len()
            .min(start.saturating_add(litchi_pptx::opened::MAX_SHAPE_PROPERTIES_REPLACEMENTS));
        let mut end = start;
        let mut text_bytes = 0usize;
        while end < maximum {
            let next = items[end].plan.text.as_ref().map_or(0, String::len);
            if end > start && next > text_limit.saturating_sub(text_bytes) {
                break;
            }
            // Individually oversized values retain native typed admission.
            text_bytes = text_bytes.saturating_add(next);
            end += 1;
        }
        chunks.try_reserve(1).map_err(allocation)?;
        chunks.push(start..end);
        start = end;
    }
    Ok(chunks)
}

fn stage_batch(
    edit: &mut NativeEdit,
    slide: usize,
    kind: BatchKind,
    items: &[Item],
    changes: &mut Vec<(usize, bool)>,
) -> Result<usize> {
    // A one-item run must use the same native singular operation as the
    // ordinary selector writer.  The chunked source route performs a second
    // reservation/admission pass and can retain a different patch envelope
    // even though it describes the same shape write.  That made a coalesced
    // edit reject a budget obtained from the direct proof.  Multi-item runs
    // still use the bounded chunk API so the coalescer keeps its one-pass
    // publication cost; reported story plans stay on their per-edit path
    // below because their native result is needed for diagnostics.
    if let [item] = items
        && let ChangeReport::Known(changed) = item.plan.change
    {
        stage_one(edit, &item.plan)?;
        return Ok(usize::from(changed));
    }
    if kind == BatchKind::Format {
        let mut edits = Vec::new();
        edits.try_reserve_exact(items.len()).map_err(allocation)?;
        for item in items {
            let format =
                item.plan.format.as_ref().ok_or_else(|| {
                    Error::new(Code::InternalError, "PPTX format batch lost a plan")
                })?;
            edits.push(TextAssignment::new(
                format.target,
                format.values.properties(),
            ));
        }
        // One native call per slide: the chunks keep the per-call limits
        // and share one scene read and publication.
        let mut chunks = Vec::new();
        chunks
            .try_reserve_exact(
                edits
                    .len()
                    .div_ceil(litchi_pptx::opened::MAX_SHAPE_PROPERTIES_REPLACEMENTS),
            )
            .map_err(allocation)?;
        chunks.extend(edits.chunks(litchi_pptx::opened::MAX_SHAPE_PROPERTIES_REPLACEMENTS));
        // The leaf reports each edit's change.
        let flags = match edit {
            NativeEdit::Source(edit) => edit
                .set_text_property_chunks_per_edit(Position::new(slide), &chunks)
                .map_err(native_error)?,
            NativeEdit::Eager(edit) => edit
                .set_text_property_chunks_per_edit(slide, &chunks)
                .map_err(native_error)?,
        };
        if flags.len() != items.len() {
            return Err(Error::new(
                Code::InternalError,
                "PPTX format batch lost an edit's change",
            )
            .with_format(FileFormat::Pptx));
        }
        changes.try_reserve(items.len()).map_err(allocation)?;
        changes.extend(
            items
                .iter()
                .zip(&flags)
                .map(|(item, changed)| (item.index, *changed)),
        );
        return Ok(flags.iter().filter(|changed| **changed).count());
    }
    let ranges = chunk_ranges(items)?;
    match kind {
        BatchKind::Text => {
            let mut texts = Vec::new();
            texts.try_reserve_exact(items.len()).map_err(allocation)?;
            for item in items {
                let text =
                    item.plan.text.as_deref().ok_or_else(|| {
                        Error::new(Code::InternalError, "PPTX text batch lost text")
                    })?;
                texts.push(litchi_pptx::opened::ShapeTextReplacement::new(
                    item.plan.target.position.into(),
                    text,
                ));
            }
            let mut chunks = Vec::new();
            chunks.try_reserve_exact(ranges.len()).map_err(allocation)?;
            chunks.extend(ranges.into_iter().map(|range| &texts[range]));
            match edit {
                NativeEdit::Source(edit) => edit
                    .set_shape_text_chunks(slide, &chunks)
                    .map_err(native_error),
                NativeEdit::Eager(edit) => edit
                    .set_shape_text_chunks(slide, &chunks)
                    .map_err(native_error),
            }
        },
        BatchKind::Properties => {
            let mut properties = Vec::new();
            properties
                .try_reserve_exact(items.len())
                .map_err(allocation)?;
            for item in items {
                let mut replacement = litchi_pptx::opened::ShapePropertiesReplacement::new(
                    item.plan.target.position.into(),
                );
                if let Some(text) = item.plan.text.as_deref() {
                    replacement = replacement.with_text(text);
                }
                if let Some(bounds) = item.plan.target.bounds {
                    replacement = replacement.with_bounds(bounds);
                }
                properties.push(replacement);
            }
            let mut chunks = Vec::new();
            chunks.try_reserve_exact(ranges.len()).map_err(allocation)?;
            chunks.extend(ranges.into_iter().map(|range| &properties[range]));
            match edit {
                NativeEdit::Source(edit) => edit
                    .set_shape_property_chunks(slide, &chunks)
                    .map_err(native_error),
                NativeEdit::Eager(edit) => edit
                    .set_shape_property_chunks(slide, &chunks)
                    .map_err(native_error),
            }
        },
        BatchKind::Format => unreachable!("formatting batches return above"),
    }
}

/// One notes page's formatting plans, through the eager editor's notes
/// text verb in 256-edit chunks, staged in one pass over the
/// notes part.
fn stage_notes(
    edit: &mut NativeEdit,
    slide: usize,
    items: &[Item],
    changes: &mut Vec<(usize, bool)>,
) -> Result<usize> {
    let NativeEdit::Eager(edit) = edit else {
        return Err(Error::new(
            Code::InternalError,
            "PPTX notes formatting joined a source-backed run",
        )
        .with_format(FileFormat::Pptx));
    };
    let mut edits = Vec::new();
    edits.try_reserve_exact(items.len()).map_err(allocation)?;
    for item in items {
        let format = item
            .plan
            .format
            .as_ref()
            .ok_or_else(|| Error::new(Code::InternalError, "PPTX notes batch lost a plan"))?;
        edits.push(TextAssignment::new(
            format.target,
            format.values.properties(),
        ));
    }
    let mut chunks = Vec::new();
    chunks
        .try_reserve_exact(
            edits
                .len()
                .div_ceil(litchi_pptx::opened::MAX_SHAPE_PROPERTIES_REPLACEMENTS),
        )
        .map_err(allocation)?;
    chunks.extend(edits.chunks(litchi_pptx::opened::MAX_SHAPE_PROPERTIES_REPLACEMENTS));
    // The leaf reports each edit's change.
    let flags = edit
        .set_notes_text_property_chunks_per_edit(slide, &chunks)
        .map_err(native_error)?;
    if flags.len() != items.len() {
        return Err(Error::new(
            Code::InternalError,
            "PPTX notes batch lost an edit's change",
        )
        .with_format(FileFormat::Pptx));
    }
    changes.try_reserve(items.len()).map_err(allocation)?;
    changes.extend(
        items
            .iter()
            .zip(&flags)
            .map(|(item, changed)| (item.index, *changed)),
    );
    Ok(flags.iter().filter(|changed| **changed).count())
}

fn stage_one(edit: &mut NativeEdit, plan: &Plan) -> Result<()> {
    #[cfg(test)]
    failure::SINGLE_STAGES.with(|count| count.set(count.get() + 1));
    if plan.notes {
        let Some(format) = &plan.format else {
            return Err(Error::new(
                Code::InternalError,
                "PPTX notes plan lost its format",
            ));
        };
        let NativeEdit::Eager(edit) = edit else {
            return Err(Error::new(
                Code::InternalError,
                "PPTX notes formatting joined a source-backed run",
            ));
        };
        let edits = [TextAssignment::new(
            format.target,
            format.values.properties(),
        )];
        return edit
            .set_notes_text_properties(plan.target.slide, &edits)
            .map(|_| ())
            .map_err(native_error);
    }
    if let Some(format) = &plan.format {
        let edits = [TextAssignment::new(
            format.target,
            format.values.properties(),
        )];
        return match edit {
            NativeEdit::Source(edit)
                if format.scope != Scope::Shape && format.values.has_paragraph_or_language() =>
            {
                edit.set_text_property_chunks(Position::new(plan.target.slide), &[&edits])
                    .map(|_| ())
                    .map_err(shape_error)
            },
            NativeEdit::Source(edit) => edit
                .set_text_properties(Position::new(plan.target.slide), &edits)
                .map(|_| ())
                .map_err(shape_error),
            NativeEdit::Eager(edit) => edit
                .set_text_properties(plan.target.slide, &edits)
                .map(|_| ())
                .map_err(shape_error),
        };
    }
    if plan.has_geometry() {
        let mut replacement =
            litchi_pptx::opened::ShapePropertiesReplacement::new(plan.target.position.into());
        if let Some(text) = plan.text.as_deref() {
            replacement = replacement.with_text(text);
        }
        if let Some(bounds) = plan.target.bounds {
            replacement = replacement.with_bounds(bounds);
        }
        match edit {
            NativeEdit::Source(edit) => edit
                .set_shape_properties(plan.target.slide, std::slice::from_ref(&replacement))
                .map(|_| ())
                .map_err(native_error),
            NativeEdit::Eager(edit) => edit
                .set_shape_properties(plan.target.slide, std::slice::from_ref(&replacement))
                .map(|_| ())
                .map_err(native_error),
        }
    } else {
        let text = plan
            .text
            .as_deref()
            .ok_or_else(|| Error::new(Code::InternalError, "PPTX text plan lost text"))?;
        let replacement =
            litchi_pptx::opened::ShapeTextReplacement::new(plan.target.position.into(), text);
        match edit {
            NativeEdit::Source(edit) => edit
                .set_shape_texts(plan.target.slide, std::slice::from_ref(&replacement))
                .map(|_| ())
                .map_err(native_error),
            NativeEdit::Eager(edit) => edit
                .set_shape_texts(plan.target.slide, std::slice::from_ref(&replacement))
                .map(|_| ())
                .map_err(native_error),
        }
    }
}

fn commit_native(
    base: &Pptx,
    source: Editable,
    edit: NativeEdit,
    operations: usize,
) -> Result<(Pptx, Commit)> {
    match edit {
        NativeEdit::Source(edit) => {
            let (target, patch) = edit.commit().map_err(native_error)?.into_parts();
            let changed = !patch.is_noop();
            let target = Editable::Source(target);
            let after = if changed {
                match &target {
                    Editable::Source(package) => base.adopt_source(package.clone())?,
                    Editable::Eager(_) => unreachable!("source edit produced eager target"),
                }
            } else {
                base.clone()
            };
            let commit_after = after.clone();
            Ok((
                after,
                Commit::new(
                    commit_after,
                    source,
                    target,
                    Proof::Source(patch),
                    operations,
                ),
            ))
        },
        NativeEdit::Eager(edit) => {
            let (target, patch) = base.commit_splice(edit).map_err(native_error)?.into_parts();
            let changed = !patch.is_noop();
            let target = Editable::Eager(Arc::new(target));
            let after = if changed {
                match &target {
                    Editable::Eager(package) => base.adopt_opened(
                        package.clone(),
                        base.0.resumed.or_else(|| {
                            matches!(&source, Editable::Source(p) if p.slide_batch_full())
                                .then_some(super::super::Resume::SlideLimit)
                        }),
                    ),
                    Editable::Source(_) => unreachable!("eager edit produced source target"),
                }
            } else {
                base.clone()
            };
            let commit_after = after.clone();
            Ok((
                after,
                Commit::new(
                    commit_after,
                    source,
                    target,
                    Proof::Eager(patch),
                    operations,
                ),
            ))
        },
    }
}
