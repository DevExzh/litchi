//! Word requires a paragraph after a nested table. Inspect just the cell
//! whose block sequence changed, after the edit, before publishing it.

use super::{
    Edit, ElementAnchor, ElementPath, ElementStep, NewParagraph, Position, Result, bindings_at,
    locate_path,
};
use crate::document::{BlockKind, Blocks, ContainerRoot};
use crate::parts::memo::RawPositions;

pub(super) fn cell(parent: &ElementPath) -> Option<ElementPath> {
    let steps = parent.steps();
    let last = steps.iter().rposition(|step| {
        !matches!(
            step,
            ElementStep::CustomXml(_) | ElementStep::ContentControl(_)
        )
    })?;
    matches!(steps[last], ElementStep::Cell(_)).then(|| ElementPath::new(&steps[..=last]))
}

// The block reader flattens custom XML. Descend through block controls too,
// ignoring range markers, property elements and empty wrappers.
fn tail(blocks: &Blocks) -> Result<Option<BlockKind>> {
    for index in (0..blocks.len()).rev() {
        let Some(block) = blocks.get(Position::new(index)) else {
            continue;
        };
        if let Some(control) = block.content_control() {
            if let Some(kind) = tail(&control.blocks()?)? {
                return Ok(Some(kind));
            }
        } else if matches!(
            block.kind(),
            BlockKind::Table | BlockKind::Paragraph | BlockKind::Equation
        ) {
            return Ok(Some(block.kind()));
        }
    }
    Ok(None)
}

impl Edit {
    pub(super) fn finish_cell(
        &mut self,
        cell: &ElementPath,
        inserted: Option<ElementStep>,
    ) -> Result<()> {
        let range = locate_path(&self.projected, cell.steps(), true)?;
        let blocks = Blocks::index(
            self.projected.shared_xml()?,
            range.start as u32,
            (range.end - range.start) as u32,
            &bindings_at(self.projected.xml_bytes(), range.start)?,
            ContainerRoot::CELL,
            RawPositions::Preserved,
        )?;
        let can_append = matches!(
            inserted,
            Some(
                ElementStep::Table(_) | ElementStep::ContentControl(_) | ElementStep::CustomXml(_)
            )
        );
        match tail(&blocks)? {
            Some(BlockKind::Table) if can_append => {
                self.insert_paragraph_at(cell, ElementAnchor::End, &NewParagraph::new())?;
                Ok(())
            },
            None => Err(super::refusal(super::Refusal::ComplexContent)),
            Some(BlockKind::Table) => Err(crate::Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "edit cell contents",
                "a table cell must end with a paragraph. Add a paragraph at the end of the cell first",
            ).into()),
            _ => Ok(()),
        }
    }
}
