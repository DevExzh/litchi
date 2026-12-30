//! Source-backed slide removal and section membership.
use super::{Edit, Error, Position, Result, topology};

impl Edit {
    /// Name the section that would lose this slide in the current order.
    #[doc(hidden)]
    pub fn slide_section_warning(&self, index: usize) -> Result<Option<String>> {
        let Some(key) = self.working.order.get(index) else {
            return Ok(None);
        };
        Ok(
            crate::opened::sections::removing(self.working.root.as_bytes(), key.slide_id, index)?
                .map(|(message, _)| message),
        )
    }

    /// Remove one slide from the currently staged logical order, with the
    /// Parts it owns exclusively: its notes slide, pictures, diagrams, VML
    /// drawings, comments and embedded objects. A Part that another owner still
    /// targets stays. Admission is delegated to the shared source-native
    /// planner; the resulting candidate retains a prepared effective topology
    /// and can therefore be read before it is published. The final slide,
    /// referenced slides, and unmodeled surfaces are refused. Durable inversion
    /// requires canonical owner-relative relationship targets for the
    /// presentation binding and every internal edge of the slide and its owned
    /// Parts, and refuses an edge to a missing Part, which an inverse could not
    /// restore after reopening.
    ///
    /// ```
    /// # fn main() -> litchi_pptx::Result<()> {
    /// use std::sync::Arc;
    /// use litchi_core::{OwnedSource, Position};
    /// use litchi_pptx::{builder::Builder, source::Package};
    /// let mut builder = Builder::new()?;
    /// {
    ///     let presentation = builder.presentation()?;
    ///     presentation.add_slide()?;
    ///     presentation.add_slide()?;
    /// }
    /// let mut authored = builder.build()?;
    /// let source = Package::from_read_at(Arc::new(OwnedSource::new(authored.to_bytes()?)))?;
    /// let mut edit = source.edit()?;
    /// edit.remove_slide(Position::new(0))?;
    /// let (updated, patch) = edit.commit()?.into_parts();
    /// assert_eq!(updated.presentation()?.slide_count()?, 1);
    /// assert_eq!(
    ///     updated.apply(&patch.inverse())?.into_package().to_bytes()?,
    ///     source.to_bytes()?
    /// );
    /// # Ok(())
    /// # }
    /// ```
    pub fn remove_slide(&mut self, position: Position) -> Result<bool> {
        self.working.check()?;
        let logical = position.get();
        if logical >= self.working.order.len() {
            return Err(Error::SlideIndexOutOfBounds {
                index: logical,
                len: self.working.order.len(),
            });
        }
        let key = self.working.order[logical].clone();
        let topology_budget =
            topology::topology_patch_budget(self.max_patch_bytes, self.shape_removals)?;
        let candidate = topology::remove(&self.working, &key, topology_budget)?;
        self.inserted.remove(&key);
        self.local_only.remove(&key);
        self.working = candidate;
        Ok(true)
    }
}
