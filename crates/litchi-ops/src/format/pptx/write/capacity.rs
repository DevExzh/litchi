//! Continue from the last private revision when the native source editor
//! has no room for another slide. A new edit on the same source would
//! inherit its overlays, including slide insertions and removals.

use super::{Commit, Pptx, SemanticLimits};
use crate::{Error, IntoTarget, NewNode, PathArg, Props, Result, TargetArg};
use litchi_core::selector::Path;
use litchi_pptx::opened::TextAssignment;
use litchi_pptx::{CodecLimitKind, LimitKind, MAX_SOURCE_BACKED_SLIDE_BATCH};

pub(super) fn slide_limit(error: &Error) -> bool {
    matches!(
        std::error::Error::source(error).and_then(|e| e.downcast_ref::<litchi_pptx::Error>()),
        Some(litchi_pptx::Error::Limit {
            kind: LimitKind::Codec(CodecLimitKind::Slides),
            maximum: MAX_SOURCE_BACKED_SLIDE_BATCH,
            observed,
        }) if *observed == MAX_SOURCE_BACKED_SLIDE_BATCH + 1
    )
}

impl Pptx {
    pub(crate) fn resumed(&self) -> bool {
        self.0.resumed.is_some()
    }

    pub(super) fn preserves_slide_xml(&self) -> bool {
        matches!(self.0.resumed, Some(super::super::Resume::LastBlockRemoved))
    }

    // A reopened file would splice a direct slide edit into the source.
    // Keep that XML policy on the existing editor after the last block goes.
    pub(in crate::format::pptx) fn commit_splice(
        &self,
        edit: litchi_pptx::opened::Edit,
    ) -> litchi_pptx::Result<litchi_pptx::opened::Commit> {
        if self.preserves_slide_xml() {
            edit.commit_preserving_slide_xml()
        } else {
            edit.commit()
        }
    }

    pub(super) fn commit_story_text_edits(
        &self,
        groups: &[(usize, Vec<TextAssignment<'_>>)],
        notes: &[(usize, Vec<TextAssignment<'_>>)],
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        self.write_stories(groups, notes, limits).or_else(|error| {
            self.continue_eagerly(error)?
                .write_stories(groups, notes, limits)
        })
    }

    fn slide_batch_full(&self) -> bool {
        self.0
            .revision
            .as_ref()
            .is_some_and(|r| r.slide_batch_full())
    }

    pub(super) fn release_slide_scenes(&self) {
        if let super::super::PptxOwner::Source(owner) = &self.0.owner {
            owner.trim_scene_cache();
        }
    }

    // Retry only the native slide bound. An equal assignment or another
    // edit on an existing overlay can still succeed on a full revision.
    pub(in crate::format::pptx) fn continue_eagerly(&self, error: Error) -> Result<Self> {
        if !slide_limit(&error) || !self.is_source_backed() {
            return Err(error);
        }
        self.resume_slide_batch()
    }

    pub(super) fn resume_slide_batch(&self) -> Result<Self> {
        self.release_slide_scenes();
        let source = self.editable_owner_for_write()?;
        let package = if let super::Editable::Source(owner) = &source
            && let Some(package) = owner.materialize_slide_batch()?
        {
            std::sync::Arc::new(package)
        } else {
            self.eager_base(&source)?
        };
        Ok(self.adopt_opened(package, Some(super::super::Resume::SlideLimit)))
    }

    pub(super) fn set_across_slides(
        &self,
        target: TargetArg<'_>,
        props: Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        if !target.is_selector() && !self.slide_batch_full() {
            return self.set_any(target, props, limits);
        }
        self.set_any((&target).into_target()?, Props::from_props(&props)?, limits)
            .or_else(|e| self.continue_eagerly(e)?.set_any(target, props, limits))
    }

    pub(in crate::format::pptx) fn add_across_slides(
        &self,
        parent: PathArg<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        if let Some(from) = node.copy_source() {
            return self.copy_element(parent, &node, from, limits);
        }
        if !self.slide_batch_full() {
            return self.add_ordered(parent, node, limits);
        }
        // Borrow the payload while the source editor tries the command.
        let mut borrowed = NewNode::wire(node.kind_name()).with_props(node.props())?;
        if let Some(placement) = node.placement() {
            borrowed = borrowed.at(placement.clone());
        }
        self.add_ordered(parent.reborrow(), borrowed, limits)
            .or_else(|e| self.continue_eagerly(e)?.add_ordered(parent, node, limits))
    }
}
