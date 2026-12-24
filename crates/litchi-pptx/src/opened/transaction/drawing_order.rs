//! Drawing order is the order of sibling subtrees in the slide part.
use std::ops::Range;

use super::{Edit, invalid};
use crate::Result;
use crate::shape::Scene;
use litchi_core::Position;

fn reorder(xml: &[u8], from: Range<usize>, to: Range<usize>) -> Vec<u8> {
    let mut out = xml.to_owned();
    if from.start < to.start {
        out[from.start..to.end].rotate_left(from.len());
    } else {
        out[to.start..from.end].rotate_right(from.len());
    }
    out
}

impl Edit {
    /// Move a drawing to a sibling's stacking position. Both positions refer
    /// to the depth-first scene before the move. A group moves as a unit.
    ///
    /// # Errors
    /// Returns an error for invalid positions, different parents, or a
    /// compatibility choice that cannot be moved as one drawing.
    pub fn move_drawing(&mut self, slide: usize, from: Position, to: Position) -> Result<bool> {
        let selected = self.resolve_slide(slide.into())?;
        let xml = self.working.get_part(&selected.part_name)?.blob();
        let limits = self.semantic_limits().shape();
        let Some(next) = Self::reorder_xml(xml, limits, from, to)? else {
            return Ok(false);
        };
        self.working
            .get_part_mut(&selected.part_name)?
            .set_blob(next);
        let payload = self.working.get_part(&selected.part_name)?.blob_arc();
        self.scene_read.insert(
            selected.part_name,
            super::SceneRead {
                payload: std::sync::Arc::downgrade(&payload),
                preserve_xml: true,
            },
        );
        Ok(true)
    }

    pub(crate) fn reorder_xml(
        xml: &[u8],
        limits: crate::shape::Limits,
        from: Position,
        to: Position,
    ) -> Result<Option<Vec<u8>>> {
        let scene = Scene::read(xml, limits)?;
        let source = scene.shape(from.get())?;
        let anchor = scene.shape(to.get())?;
        let parent = source.common().parent_index();
        if parent != anchor.common().parent_index() {
            return Err(invalid("drawing order requires siblings"));
        }
        if from == to {
            return Ok(None);
        }
        let first = source.span()?.range(scene.xml().len())?;
        let last = anchor.span()?.range(scene.xml().len())?;
        let next = if scene.is_rewritten() {
            // A choice and its fallback share one position. Check the
            // processed result as well as the source-to-scene mapping.
            let spans =
                crate::opened::enclosed_removal::source_spans(&scene, xml, parent.is_some())?;
            let raw = |span: &Range<usize>| {
                spans
                    .iter()
                    .find(|(s, _)| s == span)
                    .map(|(_, r)| r.clone())
                    .ok_or_else(|| invalid("missing drawing source span"))
            };
            let next = reorder(xml, raw(&first)?, raw(&last)?);
            if Scene::read(&next, limits)?.xml() != reorder(scene.xml(), first, last) {
                return Err(invalid("markup compatibility changes drawing order"));
            }
            next
        } else {
            let next = reorder(xml, first, last);
            Scene::read(&next, limits)?;
            next
        };
        Ok(Some(next))
    }
}
