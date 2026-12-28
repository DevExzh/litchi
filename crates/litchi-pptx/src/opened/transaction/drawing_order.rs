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
            let (from_span, to_span) = if parent.is_some() {
                let spans = super::grouping::ranges(&scene, xml, &[from.get(), to.get()])?;
                (spans[0].clone(), spans[1].clone())
            } else {
                let spans = crate::opened::enclosed_removal::source_spans(&scene, xml, false)?;
                let raw = |span: &Range<usize>| {
                    spans
                        .iter()
                        .find(|(s, _)| s == span)
                        .map(|(_, r)| r.clone())
                        .ok_or_else(|| invalid("missing drawing source span"))
                };
                (raw(&first)?, raw(&last)?)
            };
            let next = reorder(xml, from_span, to_span);
            // A wrapper can carry comments and whitespace beside its
            // drawing. Those move with the block, so compare the selected
            // siblings themselves in the requested order.
            let published = Scene::read(&next, limits)?;
            let sibling = |shape: &crate::shape::Shape<'_>| shape.common().parent_index() == parent;
            let mut expected = scene.iter().filter(sibling).collect::<Vec<_>>();
            let ordinal = |pos: Position| {
                expected
                    .iter()
                    .position(|s| s.common().index() == pos.get())
                    .ok_or_else(|| invalid("missing drawing position"))
            };
            let (a, b) = (ordinal(from)?, ordinal(to)?);
            let moving = expected.remove(a);
            expected.insert(b, moving);
            let mut actual = published.iter().filter(sibling);
            for shape in expected {
                if actual.next().map(|s| s.xml()).transpose()? != Some(shape.xml()?) {
                    return Err(invalid("markup compatibility changes drawing order"));
                }
            }
            if actual.next().is_some() {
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
