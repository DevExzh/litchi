//! Publish one bounded direct shape splice through the primary slide edit.
use super::{Arc, Edit, Position, SlideEditSurface, SourcePayload};
use crate::opened::ShapeBatch;
use crate::{Error, Result};

enum Change<'a> {
    Splice(ShapeBatch<'a>),
    Move(Position, Position),
}

impl Edit {
    /// Whether a local formatting change must also replay as a topology patch.
    #[doc(hidden)]
    #[must_use]
    pub fn uses_topology_patch(&self) -> bool {
        self.source.topology.is_some() || self.working.topology.is_some()
    }

    /// Reorder siblings on an ordinary source slide without changing how
    /// later edits handle its whitespace. The eager editor handles topology
    /// changes and source policies requiring separate reservations.
    #[doc(hidden)]
    pub fn try_move_drawing(
        &mut self,
        slide: Position,
        from: Position,
        to: Position,
    ) -> Result<bool> {
        if self.uses_topology_patch() {
            return Ok(false);
        }
        Ok(self.change_shapes(slide, Change::Move(from, to))?.is_some())
    }

    /// Apply independent shape commands, returning the original scene and direct shape counts.
    #[doc(hidden)]
    pub fn edit_direct_shapes(
        &mut self,
        slide: Position,
        batch: ShapeBatch<'_>,
    ) -> Result<(usize, usize)> {
        self.change_shapes(slide, Change::Splice(batch))?
            .ok_or_else(|| {
                Error::Invalid("managed shape edits require individual reservations".into())
            })
    }

    // A source splice and an order change share the slide admission and
    // publication path. A managed source needs the individual editor.
    fn change_shapes(
        &mut self,
        slide: Position,
        change: Change<'_>,
    ) -> Result<Option<(usize, usize)>> {
        let surface = match change {
            Change::Splice(ShapeBatch::Append(_)) => SlideEditSurface::Append,
            Change::Splice(ShapeBatch::Remove(_)) => SlideEditSurface::Expanded,
            Change::Move(..) => SlideEditSurface::Local("move_drawing"),
        };
        let mut counts = Some((0, 0));
        self.stage_slide_edit(
            slide,
            surface,
            |_, _| Ok(None),
            |edit| {
                if edit.context.is_some() {
                    counts = None;
                    return Ok(0);
                }
                let limits =
                    crate::open_options::selected(edit.source.semantic_limits.as_ref()).shape();
                let bytes = edit.working.as_bytes();
                let xml = match change {
                    Change::Move(from, to) => {
                        let Some(next) = crate::opened::Edit::reorder_xml(bytes, limits, from, to)?
                        else {
                            return Ok(0);
                        };
                        next
                    },
                    Change::Splice(batch) => {
                        edit.refuse_enclosed("edit_direct_shapes")?;
                        let (xml, scene, shapes) =
                            batch.splice(bytes, limits, edit.source.max_output_bytes)?;
                        counts = Some((scene, shapes));
                        xml
                    },
                };
                edit.working = SourcePayload::Edited(Arc::new(xml));
                edit.operation_used = true;
                Ok(1)
            },
        )?;
        Ok(counts)
    }
}

impl super::super::SourceSlide {
    /// Cheap admission hint for the first shape removal. A miss leaves
    /// resolution and the available-child diagnostic to the normal selector.
    #[doc(hidden)]
    pub fn may_have_shape(&self, ordinal: Position) -> Result<bool> {
        let part = self.part()?;
        let xml = part.source_data().as_bytes();
        // A direct p:sp has one non-visual properties element. Nested and
        // inactive shapes can only overcount, so still validate the splice.
        let mut start = 0;
        let possible = memchr::memmem::find_iter(xml, b"nvSpPr")
            .filter(|&at| {
                let prefix = &xml[start..at];
                start = at;
                memchr::memrchr(b'<', prefix)
                    .is_some_and(|open| prefix.get(open + 1) != Some(&b'/'))
            })
            .nth(ordinal.get())
            .is_some();
        self.owner.package.check_execution()?;
        self.owner.package.source_version()?;
        Ok(possible)
    }
}
