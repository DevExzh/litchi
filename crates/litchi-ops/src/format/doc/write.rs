//! Coalesced ordinary body-paragraph writes for the DOC adapter.
//!
//! A run owns one native `Edit`.  Direct paragraph paths are stable
//! while their text is replaced or their characters toggled, so consecutive
//! `set` calls can resolve once, stage in order, and publish one commit:
//! `text` (variable width) and `bold` and `italic` on
//! the whole paragraph. Direct layout settings share a separate native edit.
//! A paragraph takes one kind of change per run (a
//! toggle after a text replacement of the same paragraph, or the reverse,
//! closes the run first).  Queries and any other property remain barriers
//! and use the ordinary isolated setter.

use litchi_core::{FileFormat, Position};
use litchi_doc::body_text::{CharacterProperty, ParagraphValue};
use std::mem::size_of;

use super::edit::slot::{BodyEdit, NewParagraph, ParagraphLayouts, Slot};
use super::{Doc, WriteCommit};
use crate::error::{Code, Error, Result};
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use crate::{Props, TargetArg};

/// A direct paragraph assignment admitted to a native run.
pub(crate) struct Plan {
    pub(crate) position: Position,
    pub(crate) change: Change,
}

/// The one property a run stages for a paragraph.
pub(crate) enum Change {
    /// Direct layout settings leave text and paragraph positions stable.
    Layout(Vec<ParagraphValue>, Option<u16>),
    /// Replace the paragraph's text.
    Text(String),
    /// Set a character toggle on the whole paragraph; `holds` is whether
    /// every run of the base paragraph already reads as `enabled`.
    Toggle {
        property: CharacterProperty,
        enabled: bool,
        holds: bool,
    },
}

impl Change {
    const fn is_text(&self) -> bool {
        matches!(self, Self::Text(_))
    }
}

struct Item {
    index: usize,
    position: Position,
    change: Change,
}

/// One coalesced body-text transaction.
pub(crate) struct Run {
    base: Doc,
    edit: ParagraphLayouts,
    items: Vec<Item>,
    last_target: Option<(Box<str>, Position)>,
    signed: bool,
    max_snapshot_bytes: usize,
    max_operations: usize,
    /// Text replacements staged before a native non-text edit. Applying them
    /// in descending paragraph order avoids moving later piece-table offsets
    /// for every replacement while preserving each operation's authored
    /// value and item index.
    deferred_text: Vec<(Slot, String, usize)>,
    defer_text: bool,
}

impl Doc {
    /// Admit only the direct `/body/p[N]` text shape. Returning `None` keeps
    /// query targets and other property families on the normal setter path,
    /// where their typed capability error can be reported precisely.
    pub(crate) fn paragraph_plan(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        replay: bool,
    ) -> Result<Option<Plan>> {
        if target.path().is_none() {
            return Ok(None);
        }
        let Some((key, value)) = props.iter().next() else {
            return Ok(None);
        };
        let path = target.path().expect("path checked above");
        // A preceding deferred text change can create or remove runs.
        // Let the transaction flush it before resolving any dependent path.
        if !path.path().last().is_some_and(|step| {
            step.name().eq_ignore_ascii_case("p") || step.name().eq_ignore_ascii_case("paragraph")
        }) {
            return Ok(None);
        }
        let toggle = key.eq_ignore_ascii_case("bold") || key.eq_ignore_ascii_case("italic");
        if !toggle && !key.eq_ignore_ascii_case("text") {
            // Keep style, text and character combinations together on the
            // isolated path. Signed edits need the isolated no-op proof.
            if self.signature() == super::Signature::Signed
                || props.len() > super::spec::PARAGRAPH_PROPS.len()
            {
                return Ok(None);
            }
            let mut style = None;
            let mut layout = Vec::with_capacity(props.len());
            for (key, value) in props.iter() {
                if replay && key == "styleId" {
                    if style.is_some() {
                        return Ok(None);
                    }
                    style = value
                        .as_text()
                        .and_then(|id| super::parts::find_style(self, id));
                    if style.is_none() {
                        return Ok(None);
                    }
                    continue;
                }
                if key.eq_ignore_ascii_case("tabs") {
                    super::edit::decoration::tabs(key.as_str(), value, &mut layout)?;
                    continue;
                }
                if super::edit::lists::collect(&mut layout, key.as_str(), value)? {
                    continue;
                }
                let Some(setting) = super::edit::paragraph_value(key.as_str(), value)? else {
                    return Ok(None);
                };
                if super::edit::decoration::border_issue(setting).is_some() {
                    return Ok(None);
                }
                // Let the ordinary parser reconcile repeated keys and aliases.
                if layout.iter().any(|prior| {
                    matches!((prior, setting),
                    (ParagraphValue::Flag(a,_), ParagraphValue::Flag(b,_)) if *a==b)
                }) {
                    return Ok(None);
                }
                layout.push(setting);
            }
            if layout.is_empty() {
                return Ok(None);
            }
            super::edit::decoration::check_keys(props)?;
            super::edit::decoration::spacing(&mut layout, props)?;
            let node = crate::path::resolve::get(&super::Nav::new(self), path)?;
            return Ok(node.paragraph_position().map(|position| Plan {
                position,
                change: Change::Layout(layout, style),
            }));
        }
        let text = value.as_text();
        if props.len() != 1 || (!toggle && text.is_none()) {
            return Ok(None);
        }
        let node = crate::path::resolve::get(&super::Nav::new(self), path)?;
        // Run text and other nodes take the ordinary setter path.
        let Some(position) = node.paragraph_position() else {
            return Ok(None);
        };
        // A paragraph with deletions needs the displayed-to-stored mapping
        // of the isolated setter, including after a previous text edit.
        if !toggle && self.tracked_content(position)?.is_some() {
            return Ok(None);
        }
        let change = if toggle {
            let Some((property, enabled, holds)) =
                super::edit::paragraph_toggle(&node, key.as_str(), value, replay)?
            else {
                return Ok(None);
            };
            Change::Toggle {
                property,
                enabled,
                holds,
            }
        } else {
            Change::Text(text.expect("text checked above").to_owned())
        };
        Ok(Some(Plan { position, change }))
    }
}

impl Run {
    pub(crate) fn new(
        base: &Doc,
        limits: &SemanticLimits,
        remaining_snapshot: usize,
    ) -> Result<Self> {
        if remaining_snapshot == 0 {
            return Err(Error::from(TransactionError::Limit {
                kind: LimitKind::SnapshotBytes,
                observed: 1,
                maximum: 0,
            }));
        }
        base.check_source_for_write()?;
        // Check the live native edit handoff before the signed setter
        // materializes its unsigned private package; the final commit still
        // charges the exact retained before/after proof.
        base.preflight_snapshot_bytes(
            remaining_snapshot,
            size_of::<litchi_doc::body_text::ChangeRef<'static>>(),
        )?;
        let package = (if base.signature() == crate::format::signature::Signature::Signed {
            base.editable_package_for_write()?
        } else {
            base.editable_package()?
        })
        .ok_or_else(|| {
            Error::new(
                Code::UnsupportedCapability,
                "the DOC document was opened without retaining its source for editing",
            )
            .with_format(FileFormat::Doc)
            .with_suggestion("reopen the document with source retention enabled")
        })?;
        let source_bytes = base
            .retained_source_len()
            .map_or(0, |bytes| usize::try_from(bytes).unwrap_or(usize::MAX));
        let edit = package.edit_with_options(super::edit_options(
            super::body_transaction_limits_with_source(*limits, source_bytes, remaining_snapshot),
        ))?;
        Ok(Self {
            base: base.clone(),
            edit: ParagraphLayouts::new(BodyEdit::new(edit)),
            items: Vec::new(),
            last_target: None,
            signed: base.signature() == crate::format::signature::Signature::Signed,
            max_snapshot_bytes: remaining_snapshot,
            max_operations: limits.max_operations(),
            deferred_text: Vec::new(),
            defer_text: true,
        })
    }

    fn flush_deferred_text(&mut self) -> Result<()> {
        if self.deferred_text.is_empty() {
            return Ok(());
        }
        self.deferred_text
            .sort_by_key(|(slot, ..)| std::cmp::Reverse(*slot));
        // Of several refusals, the one of the first item is reported.
        let mut refusal: Option<(usize, Error)> = None;
        for (slot, text, index) in std::mem::take(&mut self.deferred_text) {
            if refusal.as_ref().is_some_and(|(first, _)| *first < index) {
                continue;
            }
            if let Err(error) = self.edit.replace_displayed_paragraph(slot, &text) {
                refusal = Some((index, error.into()));
            }
        }
        refusal.map_or(Ok(()), |(index, error)| Err(error.with_item(index)))
    }

    /// Resolve another direct path against the immutable base. Paragraph
    /// positions do not move when text width changes, while a query does not
    /// meet the run's direct-path proof and is handled as a barrier.
    pub(crate) fn plan(
        &self,
        spelling: Option<&str>,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        replay: bool,
    ) -> Result<Option<Plan>> {
        self.base.check_source_for_write()?;
        let plan = if let (Some(spelling), Some((last, position))) = (spelling, &self.last_target)
            && last.as_ref() == spelling
        {
            let Some((key, value)) = props.iter().next() else {
                return Ok(None);
            };
            if props.len() == 1
                && key.eq_ignore_ascii_case("text")
                && let Some(text) = value.as_text()
            {
                Some(Plan {
                    position: *position,
                    change: Change::Text(text.to_owned()),
                })
            } else {
                self.base.paragraph_plan(target, props, replay)?
            }
        } else {
            self.base.paragraph_plan(target, props, replay)?
        };
        // One kind of change per paragraph per run: a different kind closes
        // the run so the isolated setter sees the published candidate.
        Ok(plan.filter(|plan| {
            if self.items.first().is_some_and(|item| {
                matches!(item.change, Change::Layout(..))
                    != matches!(plan.change, Change::Layout(..))
            }) {
                return false;
            }
            if matches!(plan.change, Change::Layout(..)) {
                return true;
            }
            !self.items.iter().any(|item| {
                item.position == plan.position && item.change.is_text() != plan.change.is_text()
            })
        }))
    }

    pub(crate) fn first_index(&self) -> Option<usize> {
        self.items.first().map(|item| item.index)
    }

    /// Conservative retained-snapshot charge used before commit. The final
    /// rendered snapshot is charged again by `flush_pending`.
    pub(crate) fn snapshot_bytes(&mut self) -> Result<usize> {
        let source = self.edit.source_len()?.saturating_mul(2);
        if self
            .items
            .first()
            .is_some_and(|i| matches!(i.change, Change::Layout(..)))
        {
            return Ok(source.saturating_add(size_of::<litchi_doc::Patch>()));
        }
        let text = self
            .items
            .iter()
            .fold(0usize, |total, item| match &item.change {
                Change::Text(text) => total.saturating_add(text.len().saturating_mul(2)),
                Change::Toggle { .. } | Change::Layout(..) => total,
            });
        Ok(source
            .saturating_add(text)
            .saturating_add(size_of::<litchi_doc::Patch>()))
    }

    pub(crate) fn stage(
        &mut self,
        plan: Plan,
        index: usize,
        spelling: Option<&str>,
        props: &Props<'_>,
    ) -> Result<bool> {
        self.base.check_source_for_write()?;
        let prospective = self.snapshot_bytes_for(&plan)?.ok_or_else(|| {
            Error::from(TransactionError::Limit {
                kind: LimitKind::SnapshotBytes,
                observed: usize::MAX,
                maximum: self.max_snapshot_bytes,
            })
        })?;
        limit(
            LimitKind::SnapshotBytes,
            prospective,
            self.max_snapshot_bytes,
        )?;
        let changed = match &plan.change {
            Change::Layout(values, style) => {
                limit(
                    LimitKind::Operations,
                    values.len() + usize::from(style.is_some()),
                    self.max_operations,
                )?;
                let slot = self.base.slot(plan.position)?;
                self.edit
                    .set(slot, *style, values)
                    .map_err(|err| super::edit::decoration::layout_error(err, props))?
            },
            Change::Text(text) => {
                let prior = self
                    .items
                    .iter()
                    .rev()
                    .find_map(|item| match &item.change {
                        Change::Text(text) if item.position == plan.position => Some(text.as_str()),
                        _ => None,
                    })
                    .map_or_else(
                        || self.base.body_paragraph_at(plan.position),
                        |text| Ok(Some(text)),
                    )?
                    .ok_or_else(|| {
                        Error::new(
                            Code::PathNotFound,
                            "the DOC paragraph is outside the main story",
                        )
                        .with_format(FileFormat::Doc)
                    })?;
                let changed = prior != text;
                // A place that takes no text is refused here, by its own item.
                let slot = self.base.slot(plan.position)?;
                if self.defer_text {
                    self.deferred_text.push((slot, text.clone(), index));
                } else {
                    self.edit.replace_displayed_paragraph(slot, text)?;
                }
                changed
            },
            Change::Toggle {
                property,
                enabled,
                holds,
            } => {
                self.flush_deferred_text()?;
                self.defer_text = false;
                // The latest staged value of this toggle, else the base's.
                let holds = self
                    .items
                    .iter()
                    .rev()
                    .find_map(|item| match &item.change {
                        Change::Toggle {
                            property: staged,
                            enabled: value,
                            ..
                        } if item.position == plan.position && staged == property => {
                            Some(value == enabled)
                        },
                        _ => None,
                    })
                    .unwrap_or(*holds);
                if !holds {
                    self.edit.set_character_property(
                        self.base.slot(plan.position)?.text(),
                        *property,
                        *enabled,
                    )?;
                }
                !holds
            },
        };
        self.base.check_source_for_write()?;
        self.items
            .try_reserve(1)
            .map_err(|source| crate::transaction::Error::Allocation { source })?;
        if let Some(spelling) = spelling {
            self.last_target = Some((spelling.into(), plan.position));
        } else {
            self.last_target = None;
        }
        self.items.push(Item {
            index,
            position: plan.position,
            change: plan.change,
        });
        Ok(changed)
    }

    fn snapshot_bytes_for(&mut self, plan: &Plan) -> Result<Option<usize>> {
        let Some(source) = self.edit.source_len()?.checked_mul(2) else {
            return Ok(None);
        };
        let text = if matches!(plan.change, Change::Layout(..)) {
            0
        } else {
            self.items
                .iter()
                .fold(0usize, |total, item| match &item.change {
                    Change::Text(text) => total.saturating_add(text.len().saturating_mul(2)),
                    Change::Toggle { .. } | Change::Layout(..) => total,
                })
        };
        let incoming = match &plan.change {
            Change::Text(text) => text.len().saturating_mul(2),
            Change::Toggle { .. } | Change::Layout(..) => 0,
        };
        let Some(total) = source.checked_add(text.saturating_add(incoming)) else {
            return Ok(None);
        };
        let Some(total) = total.checked_add(size_of::<litchi_doc::Patch>()) else {
            return Ok(None);
        };
        let total = total.checked_add(
            self.items
                .len()
                .saturating_add(1)
                .saturating_mul(size_of::<litchi_doc::body_text::ChangeRef<'static>>()),
        );
        Ok(total)
    }

    pub(crate) fn commit(self) -> Result<WriteCommit> {
        let mut this = self;
        this.flush_deferred_text()?;
        let Self {
            base,
            edit,
            items,
            signed,
            max_snapshot_bytes,
            ..
        } = this;
        base.check_source_for_write()?;
        let operations = items.iter().fold(0usize, |n, item| {
            n.saturating_add(match &item.change {
                Change::Layout(values, style) => values.len() + usize::from(style.is_some()),
                _ => 1,
            })
        });
        let before = base.clone();
        let commit = edit.finish()?.commit()?;
        base.check_source_for_write()?;
        let changed = commit.diagnostics().changed();
        let staged_snapshot_bytes = super::patch_snapshot_bytes(commit.patch());
        // A native DOC edit may rewrite the compound stream even when a
        // sequence of paragraph assignments returns every touched value to
        // its original state.  Signed transactions must publish the exact
        // retained source in that case; compare the final authored values
        // against the immutable base rather than relying on stream bytes.
        let logical_noop = signed && logical_noop(&base, &items)?;
        let (package, patch) = commit.into_parts();
        let (after, patch, snapshot_bytes) = if logical_noop {
            // The staged edit was still committed above, so native refusal
            // and invalid intermediate operations retain their normal error
            // semantics.  Its changed patch is discarded after the authored
            // plan proves cancellation; the retained signed package gets a
            // fresh canonical identity patch of its own.
            let original = base.original_package_for_noop()?;
            let (_, patch) = empty_commit(&base, &original, max_snapshot_bytes)?;
            let snapshot_bytes = staged_snapshot_bytes.max(super::patch_snapshot_bytes(&patch));
            (base.clone(), patch, snapshot_bytes)
        } else {
            let snapshot_bytes = staged_snapshot_bytes.max(super::patch_snapshot_bytes(&patch));
            let after = if changed {
                base.with_package(package)
            } else {
                base.clone()
            };
            (after, patch, snapshot_bytes)
        };
        limit(LimitKind::SnapshotBytes, snapshot_bytes, max_snapshot_bytes)?;
        base.check_source_for_write()?;
        Ok(WriteCommit {
            before,
            after,
            patch: super::StepPatch::Primary(patch),
            operations,
            snapshot_bytes,
        })
    }
}

fn limit(kind: LimitKind, observed: usize, maximum: usize) -> Result<()> {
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

fn empty_commit(
    base: &Doc,
    source: &litchi_doc::Package,
    max_snapshot_bytes: usize,
) -> Result<(litchi_doc::Package, litchi_doc::Patch)> {
    base.check_source_for_write()?;
    base.preflight_snapshot_bytes(max_snapshot_bytes, 0)?;
    let source_bytes = base
        .retained_source_len()
        .map_or(0, |bytes| usize::try_from(bytes).unwrap_or(usize::MAX));
    let transaction_limits =
        litchi_doc::body_text::TransactionLimits::new(1, usize::MAX, usize::MAX)
            .with_max_retained_render_bytes(max_snapshot_bytes.saturating_sub(source_bytes));
    let commit = source
        .edit_with_options(super::edit_options(transaction_limits))?
        .commit()?;
    base.check_source_for_write()?;
    Ok(commit.into_parts())
}

/// Whether every coalesced paragraph assignment leaves the base's authored
/// value unchanged.  This proof is deliberately limited to the properties
/// admitted by [`Run::plan`]; unsupported or mixed families never enter this
/// run and therefore cannot be mistaken for a no-op.
fn logical_noop(base: &Doc, items: &[Item]) -> Result<bool> {
    use std::collections::HashMap;

    let mut final_text = HashMap::<Position, String>::new();
    let mut final_toggles = HashMap::<(Position, CharacterProperty), (bool, bool)>::new();
    for item in items {
        match &item.change {
            Change::Layout(..) => return Ok(false),
            Change::Text(text) => {
                final_text.insert(item.position, text.clone());
            },
            Change::Toggle {
                property,
                enabled,
                holds,
            } => {
                final_toggles
                    .entry((item.position, *property))
                    .and_modify(|entry| entry.0 = *enabled)
                    .or_insert((*enabled, *holds));
            },
        }
    }
    for (position, text) in final_text {
        let Some(original) = base.body_paragraph_at(position)? else {
            return Ok(false);
        };
        if original != text {
            return Ok(false);
        }
    }
    Ok(final_toggles
        .into_values()
        .all(|(enabled, originally_holds)| enabled == originally_holds))
}

/// Consecutive text-only appends in an atomic batch. The append position
/// advances with each staged item. Only an assignment to the single run
/// just added can join this edit. It cannot affect the mark inherited by
/// later paragraphs. All other dependent paths close the edit.
pub(crate) struct Appends {
    pub(crate) first: usize,
    base: Doc,
    edit: BodyEdit,
    limits: SemanticLimits,
    /// Where the first text goes.
    place: NewParagraph,
    paragraphs: Vec<String>,
    runs: Vec<super::edit::AppendedRun>,
    operations: usize,
    staged_bytes: usize,
    replay: bool,
}

impl Appends {
    pub(crate) fn accepts(parent: &crate::PathArg<'_>, node: &crate::NewNode<'_>) -> bool {
        parent.path().is_absolute()
            && matches!(parent.path().steps(), [body] if body.name() == "body" && body.predicates().is_empty())
            && (node.kind_name().eq_ignore_ascii_case("p")
                || node.kind_name().eq_ignore_ascii_case("paragraph"))
            && matches!(node.placement(), None | Some(crate::Placement::End))
            && node.props().iter().all(|(key, value)| {
                key.eq_ignore_ascii_case("text")
                    && value.as_text().is_some_and(|text| {
                        !text
                            .chars()
                            .any(|ch| (ch.is_control() && ch != '\t') || ch == '\u{fffc}')
                    })
            })
    }

    pub(crate) fn new(
        base: &Doc,
        limits: SemanticLimits,
        first: usize,
        replay: bool,
    ) -> Result<Self> {
        base.check_source_for_write()?;
        Ok(Self {
            first,
            base: base.clone(),
            edit: base.native_edit(&limits)?,
            limits,
            place: base.new_paragraph(None, "")?,
            paragraphs: Vec::new(),
            runs: Vec::new(),
            operations: 0,
            staged_bytes: 0,
            replay,
        })
    }

    pub(crate) fn push(
        &mut self,
        node: &crate::NewNode<'_>,
    ) -> Result<Option<crate::path::Path<'static>>> {
        self.base.check_source_for_write()?;
        let text = super::edit::add_text(node.props())?;
        let staged = self.staged_bytes.saturating_add(text.len());
        if !self.paragraphs.is_empty()
            && (staged > self.limits.max_staged_bytes()
                || self.operations >= self.limits.max_operations())
        {
            return Ok(None);
        }
        limit(
            LimitKind::StagedBytes,
            staged,
            self.limits.max_staged_bytes(),
        )?;
        self.base.preflight_snapshot_bytes(
            self.limits.max_snapshot_bytes(),
            staged.saturating_mul(2).saturating_add(
                (self.operations + 1)
                    .saturating_mul(size_of::<litchi_doc::body_text::ChangeRef<'static>>()),
            ),
        )?;
        if self.paragraphs.is_empty() {
            self.place = self.base.new_paragraph(None, text)?;
        }
        let position = self.place.view.get() + self.paragraphs.len();
        self.paragraphs.push(text.to_owned());
        self.operations += 1;
        self.staged_bytes = staged;
        self.base.check_source_for_write()?;
        Ok(Some(super::edit::paragraph_path(position)))
    }

    pub(crate) fn join_run(
        &mut self,
        spelling: Option<&str>,
        props: &Props<'_>,
        item: usize,
    ) -> Result<bool> {
        let next = self.place.view.get() + self.paragraphs.len();
        let position = next - 1;
        if self.paragraphs.last().is_none_or(String::is_empty)
            || self
                .runs
                .last()
                .is_some_and(|last| last.position == position)
            || spelling != Some(format!("/body/p[{next}]/r[1]").as_str())
            || self.operations.saturating_add(props.len()) > self.limits.max_operations()
            || self.limits.max_expanded_targets() == 0
            || self.base.body_child_count()? != self.place.view.get()
        {
            return Ok(false);
        }
        let staged = props.iter().fold(self.staged_bytes, |sum, (_, value)| {
            if let crate::PropValue::List(names) = value {
                names
                    .iter()
                    .fold(sum, |n, name| n.saturating_add(name.len()))
            } else {
                sum.saturating_add(value.as_text().map_or(0, str::len))
            }
        });
        if staged > self.limits.max_staged_bytes() {
            return Ok(false);
        }
        let Some(run) =
            super::edit::AppendedRun::plan(&self.base, position, item, props, self.replay)
        else {
            return Ok(false);
        };
        self.operations += props.len();
        self.staged_bytes = staged;
        self.runs.push(run);
        Ok(true)
    }

    pub(crate) fn commit(mut self) -> Result<(WriteCommit, Vec<(usize, bool)>)> {
        self.base.check_source_for_write()?;
        self.edit.insert_paragraphs(self.place, &self.paragraphs)?;
        let mut operations = self.paragraphs.len();
        let mut reported = Vec::with_capacity(self.runs.len());
        if !self.runs.is_empty() {
            // Resolve the actual single runs and their inherited formatting
            // after all appends. Keep one reversible edit on the original.
            let preview = self.base.publish(self.edit, operations, &self.limits)?;
            self.edit = self.base.native_edit(&self.limits)?;
            self.edit.insert_paragraphs(self.place, &self.paragraphs)?;
            if self.replay {
                let (names, items): (Vec<_>, Vec<_>) = self
                    .runs
                    .iter()
                    .flat_map(|run| run.font_names().map(|name| (name, run.item)))
                    .unzip();
                if !names.is_empty() {
                    let changed = self
                        .edit
                        .register_fonts_indexed(&names)
                        .map_err(|(index, error)| Error::from(error).with_item(items[index]))?;
                    operations += usize::from(changed);
                }
            }
            for run in &self.runs {
                let changed = run
                    .stage(&preview.after, &mut self.edit, self.replay)
                    .map_err(|error| error.with_item(run.item))?;
                reported.push((run.item, changed != 0));
                operations += changed;
            }
        }
        let result = self.base.publish(self.edit, operations, &self.limits);
        self.base.check_source_for_write()?;
        let result = result?;
        for run in self.runs {
            run.verify_overrides(&result.after)
                .map_err(|error| error.with_item(run.item))?;
        }
        Ok((result, reported))
    }
}
