//! Same-file copies retain the source snapshot until the copy is complete.
pub(super) mod placement;
use super::{Edit, Working, invalid};
use crate::Result;
use crate::opened::{copy_plan, model};

impl Edit {
    fn copy_source(&mut self) -> Result<model::Snapshot> {
        self.ensure_ready()?;
        self.refuse_protected()?;
        let snapshot = self.source_ref()?;
        snapshot.owner_state.ensure_plain_mutation("copy_slide")?;
        match self.working {
            Working::Deferred(_) => Ok(snapshot.clone()),
            Working::Owned(_) => model::capture_with_parent_snapshot(&self.working, snapshot),
        }
    }

    /// Insert copies of slides selected in the pre-insertion order.
    #[doc(hidden)]
    pub fn duplicate_slides(&mut self, position: usize, copies: &[usize]) -> Result<()> {
        self.duplicate_slide_batch(position, copies, false)
    }

    /// Allocate identities in command order, even when each insertion
    /// targets the same index and thus precedes the previous insertion.
    #[doc(hidden)]
    pub fn duplicate_slide_batch(
        &mut self,
        position: usize,
        copies: &[usize],
        fixed_index: bool,
    ) -> Result<()> {
        let source = self.copy_source()?;
        let mut candidate = self.working.clone();
        copy_plan::duplicate::stage(&source, &mut candidate, position, copies, fixed_index, None)?;
        let result = model::capture_with_parent_snapshot(&candidate, &source)?;
        if result.slides.len() != self.slides.len() + copies.len() {
            return Err(invalid(
                "slide copies did not resolve at the requested positions",
            ));
        }
        self.slides = result.slides.as_ref().clone();
        self.slide_name_index = Some(result.slide_name_index.as_ref().clone());
        self.working = candidate;
        Ok(())
    }

    /// Transfer one direct drawing from this presentation's staged state.
    #[doc(hidden)]
    pub fn duplicate_drawing(
        &mut self,
        slide: usize,
        shape: usize,
        destination: usize,
    ) -> Result<u32> {
        self.duplicate_drawing_at(slide, shape, destination, [None; 4])
    }

    /// Apply explicit position or size while splicing the drawing.
    #[doc(hidden)]
    pub fn duplicate_drawing_at(
        &mut self,
        slide: usize,
        shape: usize,
        destination: usize,
        axes: [Option<i64>; 4],
    ) -> Result<u32> {
        let source = self.copy_source()?;
        self.transfer_shape_inner(
            &source,
            slide.into(),
            shape.into(),
            destination.into(),
            super::transfer::Mode::Copy(axes),
        )
    }

    /// Replace a single plain text slot in each freshly duplicated slide.
    /// Reuse the audited slot while the same template allocation is shared.
    #[doc(hidden)]
    pub fn replace_copy_texts(
        &mut self,
        start: usize,
        replacements: &[(usize, &str)],
    ) -> Result<bool> {
        self.ensure_ready()?;
        let cache = crate::opened::SingleTextCache::default();
        let limits = self.source_ref()?.limits;
        let shape = self.semantic_limits().shape();
        let mut candidate = self.working.clone();
        for (i, &(position, value)) in replacements.iter().enumerate() {
            let slide = self
                .slides
                .get(start.checked_add(i).ok_or(crate::Error::PatchConflict)?)
                .ok_or(crate::Error::PatchConflict)?;
            let part = candidate.get_part_mut(&slide.part_name)?;
            let (Some(xml), 1) = cache.replace(
                &part.blob_arc(),
                crate::opened::ShapeTextReplacement::at(position, value),
                limits.max_text_bytes(),
                limits.max_patch_bytes(),
                shape,
            )?
            else {
                return Ok(false);
            };
            part.set_blob_shared(xml);
        }
        self.working = candidate;
        Ok(true)
    }
}
