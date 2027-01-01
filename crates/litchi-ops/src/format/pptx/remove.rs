//! Unified PPTX slide and shape removal through the native source/eager transaction.
//!
//! Target resolution stays in the facade so paths and scoped queries have the
//! same diagnostics as the other mutation verbs.  The native opened-package
//! editor remains the authority for relationship ownership, dependency checks,
//! and the immutable publication proof.

mod dependencies;

use std::collections::HashSet;
use std::sync::Arc;

use litchi_core::{FileFormat, Position};

use super::node::{Item, TreeContainer};
use super::structure::{bound, error};
use super::write::{
    Commit, Proof, native_snapshot_budget, opened_edit_options, source_edit_options,
};
use super::{Editable, Nav, Pptx};
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use crate::{Code, Error, Result};

/// One resolved native target is the bounded action charge for removal.
/// Native snapshot and patch retention is charged separately from the proof.
const REMOVE_TARGET_BYTES: usize = size_of::<Target>();

// Variant order makes descending iteration remove shapes before slides;
// positions within each slide descend so earlier shape ordinals stay valid.
#[derive(Clone, Copy, Debug, Eq, Hash, Ord, PartialEq, PartialOrd)]
enum Target {
    Design(TreeContainer),
    Slide(usize),
    Shape {
        owner: TreeContainer,
        position: usize,
    },
}

impl Pptx {
    /// Remove slides or shapes selected by a path or scoped query.
    pub(crate) fn remove<'p>(&self, target: TargetArg<'p>) -> Result<Commit> {
        self.remove_with_limits(target, &SemanticLimits::default())
    }

    /// Remove selected elements in one failure-atomic native transaction.
    pub(crate) fn remove_with_limits<'p>(
        &self,
        target: TargetArg<'p>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        self.check_source()?;
        let result = self
            .remove_inner(crate::IntoTarget::into_target(&target)?, limits)
            .or_else(|error| self.continue_eagerly(error)?.remove_inner(target, limits))
            .map(|commit| self.after_last_block(commit))
            .map_err(|error| error.with_format(FileFormat::Pptx));
        self.check_source()?;
        result
    }

    fn remove_inner<'p>(&self, target: TargetArg<'p>, limits: &SemanticLimits) -> Result<Commit> {
        self.admit_remove_owner()?;
        if let Some(kind @ (super::spec::Kind::Zoom | super::spec::Kind::Model3d)) =
            super::write::request::target_kind(&target)
        {
            return self.edit_frame(&target, kind, None, limits);
        }
        if super::write::request::target_kind(&target) == Some(super::spec::Kind::Animation) {
            return self.edit_animation(&target, None, limits);
        }
        if let Some(commit) = self.try_remove_smartart_node(&target, limits)? {
            return Ok(commit);
        }
        if let Some(commit) = self.try_remove_column(&target, limits)? {
            return Ok(commit);
        }
        if let Some(commit) = self.try_remove_row(&target, limits)? {
            return Ok(commit);
        }
        if let Some(commit) = self.try_remove_hyperlink(&target, limits)? {
            return Ok(commit);
        }
        if let Some(commit) = self.try_remove_text(&target, limits)? {
            return Ok(commit);
        }
        if let Some(commit) = self.try_remove_comment(&target, limits)? {
            return Ok(commit);
        }
        if let Some(commit) = self.try_remove_equation(&target, limits)? {
            return Ok(commit);
        }
        let mut positions = resolve_targets(self, &target, limits)?;
        admit_remove_targets(positions.len(), limits)?;
        reject_overlaps(&positions)?;
        self.check_source()?;

        // Positions are resolved against one immutable snapshot.  Removing in
        // descending order keeps every remaining position valid while one
        // native edit preserves atomic failure and patch ownership.
        positions.sort_unstable();
        if positions.len() > 1 && positions.iter().all(|t| matches!(t, Target::Slide(_))) {
            let slides: Vec<_> = positions
                .iter()
                .rev()
                .filter_map(|t| match t {
                    Target::Slide(i) => Some(*i),
                    _ => None,
                })
                .collect();
            if let Some((mut commit, warnings)) = self.remove_linked_slides(&slides, limits) {
                commit.warnings = warnings.into_iter().flatten().collect();
                return Ok(commit);
            }
        }
        let plan = dependencies::Dependencies::collect(self, &positions)?;
        self.remove_resolved(&positions, plan, limits, false)
    }

    /// Consecutive positions in the order in which they are to be removed.
    /// Keep source-local deletions on their original writer and byte spelling.
    pub(crate) fn remove_linked_slides(
        &self,
        slides: &[usize],
        limits: &SemanticLimits,
    ) -> Option<(Commit, Vec<Vec<String>>)> {
        self.check_source().ok()?;
        self.admit_remove_owner().ok()?;
        if self.resumed() || slides.len() < 2 {
            return None;
        }
        let source = self.editable_owner().ok()?;
        if let Editable::Source(package) = &source {
            let mut edit = package
                .edit_with_options(source_edit_options(native_snapshot_budget(limits)))
                .ok()?;
            if !edit
                .remove_slide(Position::new(slides[0]))
                .err()?
                .needs_slide_removal_patch()
            {
                return None;
            }
        }
        let (result, warnings) = self
            .native_edit(&source, limits)
            .ok()?
            .try_remove_linked_slides(slides)?;
        let (target, proof) = result.into_parts();
        let target = Arc::new(target);
        let after = self.adopt_eager(Arc::clone(&target));
        self.check_source().ok()?;
        let commit = Commit::new(
            after,
            source,
            Editable::Eager(target),
            Proof::Eager(proof),
            slides.len(),
        );
        Some((self.after_last_block(commit), warnings))
    }

    fn remove_resolved(
        &self,
        positions: &[Target],
        mut plan: dependencies::Dependencies,
        limits: &SemanticLimits,
        whole_package: bool,
    ) -> Result<Commit> {
        let operations = positions.len();
        let source = self.editable_owner()?;
        let native_limit = native_snapshot_budget(limits);
        let (target, proof, changed) = match &source {
            Editable::Source(package)
                if !whole_package
                    && plan.connectors.is_empty()
                    && positions.iter().all(|t| match t {
                        Target::Slide(_) => true,
                        Target::Shape { owner, .. } => owner.slide().is_some(),
                        Target::Design(_) => false,
                    }) =>
            {
                let mut edit = package
                    .edit_with_options(source_edit_options(native_limit))
                    .map_err(super::write::native_error)?;
                let mut sections = Vec::new();
                for position in positions.iter().rev().copied() {
                    match position {
                        Target::Design(_) => unreachable!("design removal uses the native edit"),
                        Target::Slide(slide) => {
                            sections.extend(edit.slide_section_warning(slide)?);
                            if let Err(e) = edit.remove_slide(Position::new(slide)) {
                                if e.needs_slide_removal_patch() {
                                    // Restart from the original selection. The opened patch
                                    // can also retain the original relationship spellings.
                                    return self.remove_resolved(positions, plan, limits, true);
                                }
                                return Err(e.into());
                            }
                        },
                        Target::Shape { owner, position } => {
                            let slide = owner.slide().ok_or_else(|| {
                                error(Code::UnsupportedType, "expected a slide drawing")
                            })? as usize;
                            if let Err(err) = edit.remove_shape(Position::new(slide), position) {
                                // Dropping an animated picture can require a relationship
                                // edit beyond the source-local slide operation.
                                if operations == 1
                                    && err
                                        .refusal()
                                        .is_some_and(|r| r.operation() == "slide_order")
                                    && let Some(handle) = self.slide_scene(slide)?.and_then(|s| {
                                        s.shape(Position::new(position)).ok().flatten()
                                    })
                                    && let Some(id) = handle.view().id()
                                    && self
                                        .animation_effects(slide)?
                                        .iter()
                                        .any(|p| p.timing.shape_id == id)
                                {
                                    let mut native = self
                                        .eager_base(&source)?
                                        .edit_with_options(opened_edit_options(native_limit))?;
                                    native.remove_shape(Position::new(slide), position)?;
                                    let mut commit = self.commit_native(source, native)?;
                                    commit.warnings = plan.warnings.into_boxed_slice();
                                    return Ok(commit);
                                }
                                return Err(err.into());
                            }
                        },
                    }
                }
                plan.warnings.extend(sections);
                let (target, patch) = edit.commit()?.into_parts();
                let changed = !patch.is_noop();
                (Editable::Source(target), Proof::Source(patch), changed)
            },
            _ => {
                let mut edit = self.native_edit(&source, limits)?;
                for (owner, ends) in plan.connectors {
                    let selected = owner.select(&mut edit)?;
                    edit.detach_connectors(selected, &ends)?;
                }
                for position in positions.iter().rev().copied() {
                    match position {
                        Target::Design(owner) => {
                            owner.select(&mut edit)?;
                            let users = edit
                                .remove_unused_design()
                                .map_err(super::structure::structural_error)?;
                            if !users.is_empty() {
                                return Err(Error::new(
                                    Code::UnsupportedCapability,
                                    format!(
                                        "Slides {users:?} use {}. Assign them another layout before removing it.",
                                        owner.path()?
                                    ),
                                ));
                            }
                        },
                        Target::Slide(slide) => {
                            plan.warnings.extend(edit.remove_slide_with_links(slide)?);
                        },
                        Target::Shape { owner, position } => {
                            let selected = owner.select(&mut edit)?;
                            if owner.slide().is_none() {
                                let users = edit.placeholder_users(position)?;
                                if !users.is_empty() {
                                    return Err(Error::new(
                                        Code::UnsupportedCapability,
                                        format!(
                                            "Slides {users:?} use this placeholder. Change their placeholders or layouts before removing it."
                                        ),
                                    ));
                                }
                            }
                            edit.remove_shape(Position::new(selected), position)?;
                        },
                    }
                }
                let (target, patch) = self.commit_splice(edit)?.into_parts();
                let changed = !patch.is_noop();
                (
                    Editable::Eager(Arc::new(target)),
                    Proof::Eager(patch),
                    changed,
                )
            },
        };
        let after = if changed {
            match &target {
                Editable::Source(package) => self.adopt_source(package.clone())?,
                Editable::Eager(package) => self.adopt_eager(Arc::clone(package)),
            }
        } else {
            self.clone()
        };
        let mut commit = Commit::new(after, source, target, proof, operations);
        commit.warnings = plan.warnings.into_boxed_slice();
        Ok(commit)
    }

    // Keep the native patch and the already edited package. After the last
    // block, a reopened slide would use source splices for ordinary edits.
    fn after_last_block(&self, mut commit: Commit) -> Commit {
        if let (Editable::Eager(after), Proof::Eager(patch)) = (&commit.target, &commit.proof)
            && (self.is_source_backed() || self.origin().is_some() || self.0.source_guard.is_some())
            && patch.removed_last_alternate()
        {
            commit.after =
                self.adopt_opened(Arc::clone(after), Some(super::Resume::LastBlockRemoved));
        }
        commit
    }

    fn admit_remove_owner(&self) -> Result<()> {
        if self.signature() == super::Signature::Signed {
            return Err(super::signature::refusal(FileFormat::Pptx));
        }
        if !self.0.retain_source {
            return Err(super::source_not_retained());
        }
        Ok(())
    }

    /// Whether this owner can enter native shape removal.
    /// Per-shape dependency and topology admission runs during staging.
    pub(crate) fn supports_shape_removal(&self) -> bool {
        self.0.retain_source && self.signature() != super::Signature::Signed
    }

    /// Whether this owner can enter the native dependency-free slide-removal
    /// path. Per-slide relationship admission still happens
    /// during the operation, so this is only an owner-level capability answer.
    pub(crate) fn supports_slide_removal(&self) -> bool {
        self.0.retain_source && self.signature() != super::Signature::Signed
    }
}

fn resolve_targets(
    file: &Pptx,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<Target>> {
    let nav = Nav::new(file);
    let mut positions = Vec::new();
    let mut seen = HashSet::new();

    if let Some(path) = target.path() {
        let node = crate::path::resolve::get(&nav, path)?;
        append_target(&mut positions, &mut seen, &node, limits)?;
        return Ok(positions);
    }

    let Some(query) = target.query() else {
        return Err(error(Code::InvalidArgument, "mutation target is empty"));
    };
    let walk = crate::query::run(nav, query)?;
    if !walk.plan().diagnostics().is_empty() {
        return Err(error(
            Code::InvalidSelector,
            "mutation selector contains an unsupported predicate",
        ));
    }

    let mut matched = false;
    for node in walk {
        let node = node?;
        matched = true;
        append_target(&mut positions, &mut seen, &node, limits)?;
    }
    if !matched {
        return Err(error(
            Code::ZeroMatches,
            "mutation selector matched no element",
        ));
    }
    Ok(positions)
}

fn append_target(
    positions: &mut Vec<Target>,
    seen: &mut HashSet<Target>,
    node: &super::Node<'_>,
    limits: &SemanticLimits,
) -> Result<()> {
    let position = match node.item() {
        item @ (Item::Master(_) | Item::Layout(_)) => {
            Target::Design(TreeContainer::drawing_parent(item)?)
        },
        Item::Slide(slide) => Target::Slide(slide.position as usize),
        Item::Tree(tree) => {
            if matches!(tree.container, TreeContainer::Notes(_)) {
                return Err(error(
                    Code::UnsupportedCapability,
                    "remove speaker notes through the notes path",
                ));
            }
            Target::Shape {
                owner: tree.container,
                position: tree.handle.position().get(),
            }
        },
        _ => {
            return Err(error(
                Code::UnsupportedType,
                "PPTX removal requires slides, masters, layouts or shapes",
            ));
        },
    };
    if seen.contains(&position) {
        return Ok(());
    }
    let observed = positions
        .len()
        .checked_add(1)
        .ok_or_else(|| target_limit(usize::MAX, limits.max_expanded_targets()))?;
    admit_remove_targets(observed, limits)?;
    positions
        .try_reserve(1)
        .map_err(|source| allocation("PPTX removal targets", source))?;
    seen.try_reserve(1)
        .map_err(|source| allocation("PPTX removal target identities", source))?;
    seen.insert(position);
    positions.push(position);
    Ok(())
}

fn reject_overlaps(targets: &[Target]) -> Result<()> {
    let slide_count = targets
        .iter()
        .filter(|target| matches!(target, Target::Slide(_)))
        .count();
    if slide_count == 0 {
        return Ok(());
    }
    let mut slides = HashSet::new();
    slides
        .try_reserve(slide_count)
        .map_err(|source| allocation("PPTX removal slide identities", source))?;
    for target in targets {
        if let Target::Slide(slide) = target {
            slides.insert(*slide);
        }
    }
    if targets.iter().any(|target| {
        matches!(target,
        Target::Shape { owner:TreeContainer::Slide(slide), .. } if slides.contains(&(*slide as usize)))
    }) {
        return Err(error(
            Code::InvalidArgument,
            "PPTX removal cannot select both a slide and one of its shapes",
        ));
    }
    Ok(())
}

fn admit_remove_targets(count: usize, limits: &SemanticLimits) -> Result<()> {
    bound(
        LimitKind::ExpandedTargets,
        count,
        limits.max_expanded_targets(),
    )?;
    let staged = count.saturating_mul(REMOVE_TARGET_BYTES);
    bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())
}

fn target_limit(observed: usize, maximum: usize) -> Error {
    TransactionError::Limit {
        kind: LimitKind::ExpandedTargets,
        observed,
        maximum,
    }
    .into()
}

fn allocation(resource: &'static str, source: std::collections::TryReserveError) -> Error {
    litchi_core::Error::Allocation { resource, source }.into()
}

#[cfg(test)]
mod tests {
    use crate::{File, IntoTarget};

    #[test]
    fn source_removal_uses_the_source_revision_without_unsigned_promotion() {
        let mut builder = litchi_pptx::builder::Builder::new().unwrap();
        builder.presentation().unwrap().add_slide().unwrap();
        builder.presentation().unwrap().add_slide().unwrap();
        let bytes = builder.build().unwrap().to_bytes().unwrap();
        let File::Pptx(source) = crate::open_bytes(bytes).unwrap() else {
            panic!("PPTX owner")
        };
        let removed = source
            .remove("/slide[1]".into_target().unwrap())
            .expect("source removal");
        assert_eq!(removed.after.slide_count().unwrap(), 1);
        assert!(removed.after.is_source_backed());
        assert!(matches!(removed.proof, super::Proof::Source(_)));
        assert!(source.0.unsigned_promotion.get().is_none());
    }
}
