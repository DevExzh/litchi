//! Relationships of pictures on slides, layouts and masters.
use super::{Pptx, PptxOwner};
use crate::format::pptx::node::TreeContainer;

impl Pptx {
    /// Use the owner retained when the master or layout scene was read.
    pub(in crate::format::pptx) fn picture_relationships(
        &self,
        owner: TreeContainer,
    ) -> Option<&litchi_opc::Relationships> {
        let uri = match owner {
            TreeContainer::Slide(slide) => return self.slide_relationships(slide as usize),
            TreeContainer::Notes(_) => return None,
            TreeContainer::Master(position) => self
                .0
                .related
                .masters
                .lock()
                .ok()?
                .iter()
                .rev()
                .find(|(index, _)| *index == position as usize)
                .map(|(_, (_, uri))| uri.clone())?,
            TreeContainer::Layout { master, position } => self
                .0
                .related
                .layouts
                .lock()
                .ok()?
                .iter()
                .rev()
                .find(|(index, _)| *index == (master as usize, position as usize))
                .map(|(_, (_, uri))| uri.clone())?,
        };
        match &self.0.owner {
            PptxOwner::Eager(package) => Some(package.opc().ok()?.part_metadata(&uri)?.rels()),
            PptxOwner::Source(p) => Some(p.source_backed_package().part(&uri).ok()?.rels()),
        }
    }
}
