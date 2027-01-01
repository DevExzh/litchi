//! The drawing verbs share a shape tree and relationship owner across
//! slide, master and layout parts. Slide operations still use the slide list.
mod removal;

use super::{Edit, invalid};
use crate::{Result, slide::Selector};
use litchi_core::Position;
use litchi_opc::{PackURI, constants::content_type as ct};

#[derive(Clone)]
pub(super) struct DrawingPart {
    pub(super) part_name: PackURI,
    pub(super) content_type: &'static str,
}

impl Edit {
    /// Bind the additional drawing target to a master or layout. The returned
    /// position is local to this transaction, until the next binding, and is
    /// accepted only by drawing verbs. It never enters the slide catalog.
    ///
    /// # Errors
    /// Returns an error if the selected design part cannot be resolved.
    #[doc(hidden)]
    pub fn master_drawings(&mut self, master: Position, layout: Option<Position>) -> Result<usize> {
        self.ensure_ready()?;
        let (part_name, content_type) = match layout {
            Some(n) => (self.layout_part(master, n)?, ct::PML_SLIDE_LAYOUT),
            None => (self.master_part(master)?, ct::PML_SLIDE_MASTER),
        };
        crate::parts::validate_content_type(self.working.get_part(&part_name)?, content_type)?;
        self.design = Some(DrawingPart {
            part_name,
            content_type,
        });
        Ok(usize::MAX)
    }

    pub(super) fn drawing_part(&mut self, key: Selector<'_>) -> Result<DrawingPart> {
        if let Selector::Position(p) = &key
            && p.get() == usize::MAX
            && let Some(part) = &self.design
        {
            return Ok(part.clone());
        }
        Ok(DrawingPart {
            part_name: self.resolve_slide(key)?.part_name,
            content_type: ct::PML_SLIDE,
        })
    }

    /// Slides inheriting a placeholder in the bound master or layout.
    ///
    /// # Errors
    /// Returns an error if any relevant slide or layout cannot be read.
    #[doc(hidden)]
    pub fn placeholder_users(&self, position: usize) -> Result<Vec<usize>> {
        let part = self
            .design
            .as_ref()
            .ok_or_else(|| invalid("select a master or layout first"))?;
        let package = self.working_ref()?;
        let scene = crate::shape::Scene::read(
            package.get_part(&part.part_name)?.blob(),
            self.semantic_limits().shape(),
        )?;
        let Some(slot) = scene.shape(position)?.placeholder() else {
            return Ok(Vec::new());
        };
        self.design_users(part, Some(slot))
    }

    fn design_users(
        &self,
        part: &DrawingPart,
        slot: Option<crate::shape::Placeholder<'_>>,
    ) -> Result<Vec<usize>> {
        let package = self.working_ref()?;
        let presentation = crate::presentation::Presentation::new_with_semantic_limits(
            crate::parts::PresentationPart::from_package(package)?,
            package,
            self.semantic_limits_ref(),
        );
        let by_index = part.content_type == ct::PML_SLIDE_LAYOUT;
        let mut users = Vec::new();
        for (index, slide) in presentation.slides()?.iter().enumerate() {
            let Some(layout) = slide.layout()? else {
                continue;
            };
            let used = if by_index {
                layout.part().part().partname() == &part.part_name
            } else {
                layout.master()?.part().part().partname() == &part.part_name
            };
            if !used {
                continue;
            }
            if let Some(slot) = slot
                && !slide
                    .shapes()?
                    .roots()
                    .filter_map(|s| s.placeholder())
                    .any(|ph| {
                        if by_index && (slot.index() != 0 || ph.index() != 0) {
                            slot.index() == ph.index()
                        } else {
                            crate::authoring::placeholder_family(slot.kind().unwrap_or("obj"))
                                == crate::authoring::placeholder_family(ph.kind().unwrap_or("obj"))
                        }
                    })
            {
                continue;
            }
            users.push(index + 1);
        }
        Ok(users)
    }
}

/// Some layouts repeat IDs on unrelated placeholders. A positional removal
/// needs a unique identity for the selected subtree, not for its neighbours.
pub(super) fn remove_member(
    xml: &[u8],
    key: crate::shape::Key<'_>,
    limits: crate::shape::Limits,
) -> Result<Option<(std::ops::Range<usize>, Vec<u8>)>> {
    use crate::opened::xml;
    let scene = crate::shape::Scene::read(xml, limits)?;
    if scene.is_rewritten() && memchr::memmem::find(xml, b"AlternateContent").is_some() {
        return Ok(None);
    }
    let selected = scene.shape(key)?;
    let range = selected.span()?.range(scene.xml().len())?;
    let targets = crate::opened::mixed::Targets::new(&scene, xml)?;
    let span = targets
        .direct(selected, "remove_shape")?
        .span()?
        .range(xml.len())?;
    let mut ids = std::collections::BTreeSet::new();
    for shape in scene.iter() {
        if range.contains(&shape.span()?.range(scene.xml().len())?.start) {
            ids.insert(
                shape
                    .id()
                    .ok_or_else(|| invalid("the drawing has no identity"))?,
            );
        }
    }
    let mut matches = 0;
    super::visit_shape_ids(xml, |id| matches += usize::from(ids.contains(&id)), |_| {})?;
    if matches != ids.len() {
        return Err(crate::Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedTarget,
            "remove_shape",
            "this drawing shares an ID with another drawing. Assign unique IDs in PowerPoint first",
        ));
    }
    let next = xml::remove_selected(
        xml,
        &scene,
        std::slice::from_ref(&span),
        &ids,
        limits.output_bytes(),
        limits,
        None,
    )?;
    Ok(Some((span, next)))
}
