//! Publish one bounded direct shape splice through the primary slide edit.
use super::{Arc, Edit, Position, SlideEditSurface, SourcePayload};
use crate::opened::ShapeBatch;
use crate::{Error, Result};

impl Edit {
    /// Whether a local formatting change must also replay as a topology patch.
    #[doc(hidden)]
    #[must_use]
    pub fn uses_topology_patch(&self) -> bool {
        self.source.topology.is_some() || self.working.topology.is_some()
    }

    /// Apply independent shape commands, returning the original scene and direct shape counts.
    #[doc(hidden)]
    pub fn edit_direct_shapes(
        &mut self,
        slide: Position,
        batch: ShapeBatch<'_>,
    ) -> Result<(usize, usize)> {
        let surface = match batch {
            ShapeBatch::Append(_) => SlideEditSurface::Append,
            ShapeBatch::Remove(_) => SlideEditSurface::Expanded,
        };
        let mut counts = (0, 0);
        self.stage_slide_edit(
            slide,
            surface,
            |_, _| Ok(None),
            |edit| {
                if edit.context.is_some() {
                    return Err(Error::Invalid(
                        "managed shape edits require individual reservations".into(),
                    ));
                }
                edit.refuse_enclosed("edit_direct_shapes")?;
                let (xml, scene, shapes) = batch.splice(
                    edit.working.as_bytes(),
                    crate::open_options::selected(edit.source.semantic_limits.as_ref()).shape(),
                    edit.source.max_output_bytes,
                )?;
                counts = (scene, shapes);
                edit.working = SourcePayload::Edited(Arc::new(xml));
                edit.operation_used = true;
                Ok(1)
            },
        )?;
        Ok(counts)
    }
}
