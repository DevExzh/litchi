//! Unified paragraph and run writes over the native immutable RTF editor.
//!
//! Target resolution is performed against one retained `Rtf` snapshot.  The
//! complete selection is then staged as one native paragraph batch, which
//! keeps selector fan-out atomic and preserves the native source/options
//! policy through publication.

use litchi_core::selector::{Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use litchi_rtf::edit::{
    ParagraphAlignmentUpdate, ParagraphLayoutPatch, ParagraphLayoutUpdate,
    ParagraphTextReplacement, Patch, RunFormatPatch, RunFormatUpdate, RunTables,
    RunTextReplacement,
};

use super::{Nav, Node, Rtf};
use crate::error::{Code, Error, Result};
use crate::new_node::NewNode;
use crate::path::PathArg;
use crate::placement::Placement;
use crate::props::{IntoProps, Props};
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};

use super::paragraph::named as name_eq;
mod add;
pub(crate) use add::{add_command, add_with_limits};
use add::{paragraph_path, run_add_position, run_add_properties, run_path, run_sibling_position};
mod targets;
use targets::{MutationTargets, resolve_mutation_targets};
mod appearance;
pub(crate) mod append;
mod cell;
pub(crate) mod coalesce;
mod comments;
mod destination;
mod find;
mod formatting;
mod links;
pub(crate) mod styles;
use formatting::{
    ParagraphProperties, Resources, paragraph_fields, paragraph_properties, run_format_patch,
    run_property, run_text,
};
pub(super) mod lists;
mod marks;
mod numbering;
pub(crate) use marks::section::section_values;
pub(crate) mod metadata;
mod objects;
mod picture;
pub(crate) mod removal;
mod run_order;
mod scripts;
mod sections;
mod story;
pub(super) mod table;
mod update;

// Staging charges describe semantic work. Keep the existing charges when
// more optional fields fit on the same operation. Table bytes are charged once.
const PARAGRAPH_TEXT_BYTES: usize = 1 + size_of::<usize>() + size_of::<String>();
const RUN_PATCH_BYTES: usize = 16;
const RUN_UPDATE_BYTES: usize = RUN_PATCH_BYTES + 2 * size_of::<Position>();
const RUN_TEXT_BYTES: usize = RUN_UPDATE_BYTES + size_of::<String>();
const LAYOUT_UPDATE_BYTES: usize =
    (108 + size_of::<Position>()).next_multiple_of(align_of::<Position>());

/// The native proof and immutable endpoints of one RTF write.
pub(crate) struct Commit {
    pub(crate) before: Rtf,
    pub(crate) after: Rtf,
    pub(crate) patch: Patch,
    pub(crate) operations: usize,
    pub(crate) snapshot_bytes: usize,
}

/// One value held inline, or a fan-out on the heap. Exact-path writes, the
/// common small edit, resolve and stage without a heap allocation.
pub(super) enum Batch<T> {
    None,
    One(T),
    Many(Vec<T>),
}

impl<T> Batch<T> {
    pub(super) fn as_slice(&self) -> &[T] {
        match self {
            Self::None => &[],
            Self::One(value) => std::slice::from_ref(value),
            Self::Many(values) => values,
        }
    }

    fn is_empty(&self) -> bool {
        self.as_slice().is_empty()
    }

    /// `make` applied to every item, inline for a single item.
    fn map<S>(items: &[S], mut make: impl FnMut(&S) -> Result<T>) -> Result<Self> {
        match items {
            [] => Ok(Self::None),
            [item] => Ok(Self::One(make(item)?)),
            _ => {
                let mut values = Vec::new();
                values
                    .try_reserve_exact(items.len())
                    .map_err(|source| TransactionError::Allocation { source })?;
                for item in items {
                    values.push(make(item)?);
                }
                Ok(Self::Many(values))
            },
        }
    }
}

/// Resolve a path, taking a direct route for exact positional main-story
/// paths (`/body`, `/body/p[N]`, `/body/p[N]/r[M]`). Any other path, and a
/// miss, goes through the generic resolver, so its errors are unchanged.
pub(super) fn resolve_exact<'f>(file: &'f Rtf, path: &PathArg<'_>) -> Result<Node<'f>> {
    if !path.raw
        && path.is_absolute()
        && matches!(
            path.origin(),
            crate::path::arg::Origin::Typed | crate::path::arg::Origin::Text(_)
        )
    {
        let package = &file.0.package;
        match path.path().steps() {
            [body] if coalesce::body_step(body) => return Ok(Node::body(file)),
            steps if steps.len() <= 3 => match coalesce::direct_target(path.path()) {
                Some(coalesce::Target::Paragraph(position)) => {
                    if let Some(paragraph) = package.body().paragraphs().nth(position.get()) {
                        return Ok(Node::paragraph(file, position, paragraph));
                    }
                },
                Some(coalesce::Target::Run { paragraph, run }) => {
                    if let Some(native) = package
                        .body()
                        .paragraphs()
                        .nth(paragraph.get())
                        .and_then(|value| value.runs().nth(run.get()))
                    {
                        return Ok(Node::run(file, paragraph, run, native));
                    }
                },
                _ => {},
            },
            _ => {},
        }
        if let [body, paragraph_step, picture_step] = path.path().steps()
            && coalesce::body_step(body)
            && (paragraph_step.name().eq_ignore_ascii_case("p")
                || paragraph_step.name().eq_ignore_ascii_case("paragraph"))
            && ["picture", "image", "img"]
                .iter()
                .any(|name| picture_step.name().eq_ignore_ascii_case(name))
            && let (Some(position), Some(ordinal)) = (paragraph_step.index(), picture_step.index())
            && let Some(paragraph) = package.body().paragraphs().nth(position.get())
            && let Some(index) =
                super::stories::pictures(file, super::stories::anchor_range(paragraph))
                    .nth(ordinal.get())
            && let Some(value) = package.pictures().get(index)
        {
            return Ok(Node::paragraph(file, position, paragraph).child(
                super::Kind::Picture,
                super::node::Item::Picture { index, value },
                ordinal,
            ));
        }
    }
    crate::path::resolve::get(&Nav::new(file), path)
}

/// Admit paragraph-property assignments and publish all selected paragraphs
/// in one native edit.
pub(crate) fn set_with_limits<'p, 'v>(
    file: &Rtf,
    target: TargetArg<'p>,
    props: impl IntoProps<'v>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    file.admit_edit()?;
    set_properties(file, target, Props::from_props(props)?, limits)
}

fn refused_run_text(error: &Error) -> bool {
    matches!(error.leaf(), crate::error::Source::RtfEdit(litchi_rtf::edit::Error::Refused(r)) if r.operation() == "text")
}

fn set_properties(
    file: &Rtf,
    target: TargetArg<'_>,
    props: Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let root = target
        .path()
        .is_some_and(|path| path.path().is_absolute() && path.path().steps().is_empty());
    if root || metadata::is_target(&target) {
        return metadata::set(file, &props, limits, root);
    }
    if let Some(path) = target.path().filter(|p| cell::applies(p, false)) {
        return cell::edit(file, path, cell::Change::Set(&props), limits).map(|x| x.0);
    }
    if story::sets(&target, &props)
        && let Some(path) = target.path()
    {
        let mut stories = story::Stories::new(file)?;
        stories.set(path, &props, limits, 0)?;
        return stories.commit(limits, false);
    }
    if let Some(path) = target.path()
        && path
            .path()
            .steps()
            .first()
            .is_some_and(|s| s.name().eq_ignore_ascii_case("numbering"))
    {
        return numbering::change(file, path, Some(&props), limits);
    }
    let named_style = super::nav::style_path(&target)?;
    if let Some(path) = target.path().or(named_style.as_ref())
        && matches!(path.path().steps(), [styles, _] if styles.name().eq_ignore_ascii_case("styles"))
        && let super::node::Item::Style(style) = resolve_exact(file, path)?.item
    {
        return styles::set(file, style, props, limits);
    }
    let compare_resources = props.iter().any(|(key, _)| {
        formatting::TABLE_KEYS
            .iter()
            .any(|name| name_eq(key.as_str(), name))
            || scripts::index(key.as_str()).is_some_and(|i| !(5..12).contains(&i))
    });
    let mut current: Option<Resources<'_>> = None;
    let mut before_text_bytes = 0usize;
    let resolved = resolve_mutation_targets(
        file,
        &target,
        limits.max_expanded_targets(),
        Code::UnsupportedType,
        &mut |node| {
            if let Some(run) = node.native_run() {
                before_text_bytes = before_text_bytes.saturating_add(run.text().len());
                if compare_resources {
                    let next = Resources::of(file, RunFormatPatch::from_run(run));
                    current = Some(current.map_or(next, |previous| previous.common(next)));
                }
            }
        },
    )?;
    let positions = match resolved {
        MutationTargets::Run(targets) => {
            let mut tables = RunTables::new(&file.0.package);
            return publish_run_updates(
                file,
                targets.as_slice(),
                run_format_patch(file, &props, current.unwrap_or_default(), &mut tables)?,
                tables,
                run_text(&props)?,
                before_text_bytes,
                limits,
            )
            .map_err(|e| {
                if refused_run_text(&e) {
                    return scripts::named_refusal(formatting::text_key(&props), e);
                }
                scripts::named_refusal(scripts::key(&props, current.unwrap_or_default().active), e)
            });
        },
        MutationTargets::Destination(targets) => {
            return destination::publish_texts(file, targets.as_slice(), &props, limits);
        },
        MutationTargets::Picture(indices) => {
            return picture::set(file, indices.as_slice(), &props, limits);
        },
        MutationTargets::Mark(targets) => {
            return marks::set(file, targets.as_slice(), &props, limits);
        },
        MutationTargets::Paragraph(positions) => positions,
    };
    let positions = positions.as_slice();
    let properties = paragraph_properties(&props)?;
    if lists::requested(&properties) {
        return lists::set(file, positions, &properties, limits);
    }
    if !properties.appearance.is_empty()
        || properties.pagination.is_some()
            && file
                .0
                .package
                .body()
                .paragraphs()
                .any(appearance::dependent)
    {
        return appearance::set(file, positions, &properties, limits);
    }
    let ParagraphProperties {
        text,
        alignment,
        layout,
        ..
    } = properties;

    let property_count = usize::from(text.is_some())
        .checked_add(usize::from(alignment.is_some()))
        .and_then(|count| count.checked_add(usize::from(layout.is_some())))
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    let operations = positions
        .len()
        .checked_mul(property_count)
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    if operations > limits.max_operations() {
        return Err(TransactionError::Limit {
            kind: LimitKind::Operations,
            observed: operations,
            maximum: limits.max_operations(),
        }
        .into());
    }

    // Count the borrowed source text for every selected paragraph before
    // allocating any owned native replacement strings.
    let replacement_bytes = text
        .map(|text| {
            positions
                .len()
                .checked_mul(text.len())
                .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))
        })
        .transpose()?
        .unwrap_or(0);
    let text_action_bytes = text.map_or(Ok(0), |_| {
        positions
            .len()
            .checked_mul(size_of::<ParagraphTextReplacement>())
            .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))
    })?;
    let alignment_action_bytes = alignment.map_or(Ok(0), |_| {
        positions
            .len()
            .checked_mul(size_of::<ParagraphAlignmentUpdate>())
            .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))
    })?;
    let layout_action_bytes = layout.map_or(Ok(0), |_| {
        positions
            .len()
            .checked_mul(LAYOUT_UPDATE_BYTES)
            .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))
    })?;
    let action_bytes = text_action_bytes
        .checked_add(alignment_action_bytes)
        .and_then(|bytes| bytes.checked_add(layout_action_bytes))
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    let staged_bytes = replacement_bytes
        .checked_add(action_bytes)
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    if staged_bytes > limits.max_staged_bytes() {
        return Err(staged_limit(staged_bytes, limits.max_staged_bytes()));
    }

    let replacements = match text {
        Some(text) => Batch::map(positions, |position| {
            let mut replacement = String::new();
            replacement
                .try_reserve_exact(text.len())
                .map_err(|source| TransactionError::Allocation { source })?;
            replacement.push_str(text);
            Ok(ParagraphTextReplacement::new(*position, replacement))
        })?,
        None => Batch::None,
    };
    let alignments = match alignment {
        Some(alignment) => Batch::map(positions, |position| {
            Ok(ParagraphAlignmentUpdate::new(*position, alignment))
        })?,
        None => Batch::None,
    };
    let layouts = match layout {
        Some(layout) => Batch::map(positions, |position| {
            Ok(ParagraphLayoutUpdate::new(*position, layout))
        })?,
        None => Batch::None,
    };

    let mut edit = native_edit(file, limits)?;
    if !replacements.is_empty() {
        edit.replace_body_paragraph_texts(replacements.as_slice())
            .map_err(Error::from)?;
    }
    if !alignments.is_empty() {
        edit.set_body_paragraph_alignments(alignments.as_slice())
            .map_err(Error::from)?;
    }
    if !layouts.is_empty() {
        // The native editor deliberately rejects text-plus-layout batches
        // with a typed `ParagraphLayoutTextConflict`; keeping both staged in
        // this one edit preserves that policy instead of silently splitting
        // the caller's request into two publications.
        edit.patch_body_paragraph_layouts(layouts.as_slice())
            .map_err(Error::from)?;
    }
    let native = edit.commit().map_err(|e| {
        let error = Error::from(e);
        if error.code() == Code::UnsupportedProperty && text.is_some() {
            return scripts::named_refusal(formatting::text_key(&props), error);
        }
        error
    })?;

    publish_format(file, native, limits)
}

/// Admit run text/format properties and publish all selected runs in one native
/// transaction.  `RunFormatPatch` is omission-preserving, so one compound
/// setter keeps every unselected character facet and every unrelated source
/// destination intact.
fn publish_run_updates(
    file: &Rtf,
    targets: &[(Position, Position)],
    patch: RunFormatPatch,
    tables: RunTables,
    text: Option<&str>,
    before_text_bytes: usize,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let mut edit = native_edit(file, limits)?;
    let native = if patch.is_empty() && text.is_none() {
        // An empty property map is a validated, exact no-op.  Still resolve
        // the target so a miss or an abusive selector cannot be hidden behind
        // the no-op shortcut. It carries no native operation or staging
        // charge because it creates no native update.
        edit.commit().map_err(Error::from)?
    } else {
        let operations = targets.len();
        if operations > limits.max_operations() {
            return Err(TransactionError::Limit {
                kind: LimitKind::Operations,
                observed: operations,
                maximum: limits.max_operations(),
            }
            .into());
        }
        let per_target = if let Some(text) = text {
            RUN_TEXT_BYTES.checked_add(text.len())
        } else {
            Some(RUN_UPDATE_BYTES)
        }
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
        let staged_bytes = operations
            .checked_mul(per_target)
            .and_then(|bytes| bytes.checked_add(tables.staged_bytes()))
            .and_then(|bytes| bytes.checked_add(if text.is_some() { before_text_bytes } else { 0 }))
            .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
        if staged_bytes > limits.max_staged_bytes() {
            return Err(staged_limit(staged_bytes, limits.max_staged_bytes()));
        }

        if let Some(text) = text {
            let updates = Batch::map(targets, |(paragraph, run)| {
                let mut replacement = String::new();
                replacement
                    .try_reserve_exact(text.len())
                    .map_err(|source| TransactionError::Allocation { source })?;
                replacement.push_str(text);
                Ok(RunTextReplacement::new(*paragraph, *run, replacement).with_format(patch))
            })?;
            edit.replace_body_run_texts(updates.as_slice())
                .map_err(Error::from)?;
        } else {
            let updates = Batch::map(targets, |(paragraph, run)| {
                Ok(RunFormatUpdate::new(*paragraph, *run, patch))
            })?;
            edit.patch_body_run_formats(updates.as_slice())
                .map_err(Error::from)?;
        }
        tables.commit_runs(edit).map_err(Error::from)?
    };

    publish_format(file, native, limits)
}

fn native_edit(file: &Rtf, limits: &SemanticLimits) -> Result<litchi_rtf::edit::Edit> {
    Ok(file
        .0
        .package
        .edit_with_options(destination::native_options(limits)?))
}

fn publish_format(
    file: &Rtf,
    native: litchi_rtf::edit::Commit,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let changed = native.diagnostics().changed();
    let operation_count = native.diagnostics().operation_count();
    let (package, patch) = native.into_parts();
    let snapshot_bytes = patch_snapshot_bytes(&patch);
    if snapshot_bytes > limits.max_snapshot_bytes() {
        return Err(snapshot_limit(snapshot_bytes, limits.max_snapshot_bytes()));
    }
    let before = file.clone();
    let after = if changed {
        file.with_package(package)
    } else {
        file.clone()
    };
    file.check_source()?;
    Ok(Commit {
        before,
        after,
        patch,
        operations: operation_count,
        snapshot_bytes,
    })
}

fn append_run(
    targets: &mut Vec<(Position, Position)>,
    node: Node<'_>,
    maximum: usize,
) -> Result<()> {
    if node.element_kind() != super::Kind::Run {
        return Err(Error::new(
            Code::UnsupportedType,
            "RTF run-format mutations target run nodes",
        )
        .with_format(FileFormat::Rtf));
    }
    let Some(paragraph) = node.paragraph_position() else {
        return Err(Error::new(
            Code::UnsupportedType,
            "RTF run-format mutations require a body paragraph",
        )
        .with_format(FileFormat::Rtf));
    };
    let Some(run) = node.run_position() else {
        return Err(Error::new(
            Code::UnsupportedType,
            "RTF run-format mutations require a body run",
        )
        .with_format(FileFormat::Rtf));
    };
    if targets.len() >= maximum {
        return Err(TransactionError::Limit {
            kind: LimitKind::ExpandedTargets,
            observed: targets.len().checked_add(1).unwrap_or(usize::MAX),
            maximum,
        }
        .into());
    }
    targets
        .try_reserve(1)
        .map_err(|source| TransactionError::Allocation { source })?;
    targets.push((paragraph, run));
    Ok(())
}

/// Remove selected ordinary body paragraphs or text runs in one native transaction.
pub(crate) fn remove_with_limits<'p>(
    file: &Rtf,
    target: TargetArg<'p>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    file.admit_edit()?;
    if let Some(path) = target.path().filter(|p| cell::applies(p, false)) {
        return cell::edit(file, path, cell::Change::Remove, limits).map(|x| x.0);
    }
    if let Some(path) = target.path()
        && path
            .path()
            .steps()
            .first()
            .is_some_and(|s| s.name().eq_ignore_ascii_case("numbering"))
    {
        return numbering::change(file, path, None, limits);
    }
    let named_style = super::nav::style_path(&target)?;
    if let Some(path) = target.path().or(named_style.as_ref())
        && matches!(path.path().steps(), [styles, _] if styles.name().eq_ignore_ascii_case("styles"))
        && let super::node::Item::Style(style) = resolve_exact(file, path)?.item
    {
        return styles::remove(file, style, limits);
    }
    if story::removes(&target)
        && let Some(path) = target.path()
    {
        let mut stories = story::Stories::new(file)?;
        stories.remove(path, limits, 0)?;
        return stories.commit(limits, false);
    }
    let mut removed_bytes = 0usize;
    let targets = resolve_mutation_targets(
        file,
        &target,
        limits.max_expanded_targets(),
        Code::UnsupportedCapability,
        &mut |node| {
            let bytes = node.native_run().map_or_else(
                || node.body_paragraph().map_or(0, |paragraph| paragraph.len()),
                |run| run.text().len(),
            );
            removed_bytes = removed_bytes.saturating_add(bytes);
        },
    )?;
    let positions = match targets {
        MutationTargets::Picture(indices) => {
            return destination::remove_pictures(file, indices.as_slice(), limits);
        },
        MutationTargets::Mark(targets) => {
            return marks::remove(file, targets.as_slice(), limits);
        },
        MutationTargets::Destination(targets) => {
            if matches!(
                targets.as_slice().first(),
                Some(destination::Target::Comment(_))
            ) {
                return comments::change(file, targets.as_slice(), None, limits);
            }
            return table::structure::remove(file, targets.as_slice(), limits);
        },
        MutationTargets::Run(targets) => {
            // Removing text runs preserves their containing paragraphs and all
            // unselected native formatting. The native empty replacement path
            // owns terminal-empty delimiters and exact inverse/history proofs.
            return publish_run_updates(
                file,
                targets.as_slice(),
                RunFormatPatch::new(),
                RunTables::new(&file.0.package),
                Some(""),
                removed_bytes,
                limits,
            );
        },
        MutationTargets::Paragraph(positions) => positions,
    };
    let positions = positions.as_slice();
    let operations = positions.len();
    if operations > limits.max_operations() {
        return Err(TransactionError::Limit {
            kind: LimitKind::Operations,
            observed: operations,
            maximum: limits.max_operations(),
        }
        .into());
    }

    // Native removal retains each selected paragraph's text for stale-source
    // checks and reversible history. Charge that retained payload before the
    // native operation allocates its owned copies.
    let action_bytes = operations
        .checked_mul(size_of::<usize>() + size_of::<String>())
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    let staged_bytes = removed_bytes
        .checked_add(action_bytes)
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    if staged_bytes > limits.max_staged_bytes() {
        return Err(staged_limit(staged_bytes, limits.max_staged_bytes()));
    }

    let mut edit = native_edit(file, limits)?;
    if let [position] = positions {
        edit.remove_paragraph(*position).map_err(Error::from)?;
    } else {
        edit.remove_body_paragraphs(positions)
            .map_err(Error::from)?;
    }
    let native = edit.commit().map_err(Error::from)?;

    publish_format(file, native, limits)
}

/// Move one ordinary main-story paragraph to a final zero-based position.
///
/// The placement is resolved against the unchanged source snapshot and the
/// resulting final position is passed directly to the native lifecycle edit.
/// Native validation therefore remains responsible for source closure,
/// protection, and exact byte publication.
pub(crate) fn move_to_with_limits<'p, 'q>(
    file: &Rtf,
    path: PathArg<'p>,
    placement: Placement<'q>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    file.admit_edit()?;
    let nav = Nav::new(file);
    let selected = resolve_exact(file, &path)?;
    if let Some(run) = selected.run_position() {
        return run_order::reorder(
            file,
            selected,
            run,
            run_order::Destination::Move(&placement),
            limits,
        );
    }
    if let Some(marks::Target::Bookmark(index)) = marks::Target::of(&selected) {
        return marks::move_bookmark(file, index, placement, limits);
    }
    let from = paragraph_position(selected)?;
    let count = file.0.package.paragraph_count();
    if count == 0 {
        return Err(
            Error::new(Code::PathNotFound, "the RTF body has no paragraphs")
                .with_format(FileFormat::Rtf),
        );
    }
    let to = move_destination(&nav, from, count, &placement)?;

    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    let text_bytes = selected
        .body_paragraph()
        .map_or(0, |paragraph| paragraph.len());
    let staged_bytes = text_bytes
        .saturating_add(size_of::<usize>().saturating_mul(2))
        .saturating_add(size_of::<String>());
    bound(
        LimitKind::StagedBytes,
        staged_bytes,
        limits.max_staged_bytes(),
    )?;
    if limits.max_operations() == 0 {
        return Err(TransactionError::Limit {
            kind: LimitKind::Operations,
            observed: 1,
            maximum: limits.max_operations(),
        }
        .into());
    }

    let mut edit = native_edit(file, limits)?;
    edit.move_paragraph(Position::new(from), Position::new(to))
        .map_err(Error::from)?;
    let native = edit.commit().map_err(Error::from)?;

    publish_format(file, native, limits)
}

/// Exchange two ordinary main-story paragraphs in one native lifecycle edit.
///
/// Both paths are resolved against the same immutable source snapshot.  The
/// native editor retains the selected paragraph payloads and owns candidate
/// publication, validation, and reversible history; this adapter
/// only charges the unified target and staging budgets and adopts the checked
/// endpoint.
pub(crate) fn swap_with_limits<'p, 'q>(
    file: &Rtf,
    left: PathArg<'p>,
    right: PathArg<'q>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    file.admit_edit()?;
    let left = resolve_exact(file, &left)?;
    let right = resolve_exact(file, &right)?;
    if let Some(run) = left.run_position() {
        return run_order::reorder(file, left, run, run_order::Destination::Swap(right), limits);
    }
    let left_bytes = left.body_paragraph().map_or(0, |paragraph| paragraph.len());
    let right_bytes = right
        .body_paragraph()
        .map_or(0, |paragraph| paragraph.len());
    let left = paragraph_position(left)?;
    let right = paragraph_position(right)?;

    let target_count = usize::from(left != right).saturating_add(1);
    bound(
        LimitKind::ExpandedTargets,
        target_count,
        limits.max_expanded_targets(),
    )?;

    // Changed-position staging retains both paragraph payloads. Equal positions
    // retain only the operation descriptors because the native edit skips copies.
    let retained_bytes = if left == right {
        Some(0)
    } else {
        left_bytes.checked_add(right_bytes)
    };
    let payload_bytes = retained_bytes
        .and_then(|bytes| bytes.checked_add(size_of::<usize>().saturating_mul(2)))
        .and_then(|bytes| bytes.checked_add(size_of::<String>().saturating_mul(2)))
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    bound(
        LimitKind::StagedBytes,
        payload_bytes,
        limits.max_staged_bytes(),
    )?;
    bound(LimitKind::Operations, 1, limits.max_operations())?;

    let mut edit = native_edit(file, limits)?;
    edit.swap_paragraphs(Position::new(left), Position::new(right))
        .map_err(Error::from)?;
    let native = edit.commit().map_err(Error::from)?;

    publish_format(file, native, limits)
}

fn move_destination(
    nav: &Nav<'_>,
    from: usize,
    count: usize,
    placement: &Placement<'_>,
) -> Result<usize> {
    let last = count.checked_sub(1).ok_or_else(|| {
        Error::new(Code::PathNotFound, "the RTF body has no paragraphs")
            .with_format(FileFormat::Rtf)
    })?;
    let destination = match placement {
        Placement::Start => 0,
        Placement::End => last,
        Placement::Position(position) => position.get(),
        Placement::Before(path) => {
            let anchor = paragraph_position(crate::path::resolve::get(nav, path)?)?;
            if from == anchor {
                from
            } else if from < anchor {
                anchor.saturating_sub(1)
            } else {
                anchor
            }
        },
        Placement::After(path) => {
            let anchor = paragraph_position(crate::path::resolve::get(nav, path)?)?;
            if from == anchor {
                from
            } else if from < anchor {
                anchor
            } else {
                anchor.saturating_add(1)
            }
        },
        Placement::Into(path, position) => {
            let parent = crate::path::resolve::get(nav, path)?;
            if parent.element_kind() != super::Kind::Body {
                return Err(Error::new(
                    Code::UnsupportedType,
                    "RTF paragraphs can only be moved within the body",
                )
                .with_format(FileFormat::Rtf));
            }
            position.map_or(last, Position::get)
        },
    };
    if destination >= count {
        return Err(Error::new(
            Code::OutOfRange,
            "the RTF paragraph move position is outside the body",
        )
        .with_format(FileFormat::Rtf));
    }
    Ok(destination)
}

fn paragraph_position(node: Node<'_>) -> Result<usize> {
    if node.element_kind() != super::Kind::Paragraph {
        return Err(Error::new(
            Code::UnsupportedType,
            "RTF mutations target ordinary body paragraphs",
        )
        .with_format(FileFormat::Rtf));
    }
    node.paragraph_position().map_or_else(
        || {
            Err(Error::new(
                Code::UnsupportedType,
                "RTF move destinations must select body paragraphs",
            )
            .with_format(FileFormat::Rtf))
        },
        |position| Ok(position.get()),
    )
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

fn append_paragraph(positions: &mut Vec<Position>, node: Node<'_>, maximum: usize) -> Result<()> {
    if node.element_kind() != super::Kind::Paragraph {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "RTF mutations target paragraph nodes",
        )
        .with_format(FileFormat::Rtf));
    }
    let Some(position) = node.paragraph_position() else {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "RTF mutations target paragraph nodes",
        )
        .with_format(FileFormat::Rtf));
    };
    if positions.len() >= maximum {
        return Err(TransactionError::Limit {
            kind: LimitKind::ExpandedTargets,
            observed: positions.len().checked_add(1).unwrap_or(usize::MAX),
            maximum,
        }
        .into());
    }
    positions
        .try_reserve(1)
        .map_err(|source| TransactionError::Allocation { source })?;
    positions.push(position);
    Ok(())
}

fn staged_limit(observed: usize, maximum: usize) -> Error {
    TransactionError::Limit {
        kind: LimitKind::StagedBytes,
        observed,
        maximum,
    }
    .into()
}

fn snapshot_limit(observed: usize, maximum: usize) -> Error {
    TransactionError::Limit {
        kind: LimitKind::SnapshotBytes,
        observed,
        maximum,
    }
    .into()
}

/// Native history weight includes the exact endpoints and the native semantic
/// change payload.  Keep this adapter's charge tied to that native accounting
/// so a long source paragraph replaced by a short value remains bounded.
fn patch_snapshot_bytes(patch: &Patch) -> usize {
    usize::try_from(patch.history_weight()).unwrap_or(usize::MAX)
}
