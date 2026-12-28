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
        let source = self.copy_source()?;
        let mut candidate = self.working.clone();
        copy_plan::duplicate::stage(&source, &mut candidate, position, copies, None)?;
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
            Some(axes),
        )
    }
}
