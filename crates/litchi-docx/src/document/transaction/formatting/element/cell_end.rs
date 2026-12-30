//! Word needs a paragraph after a nested table or in a final control.
//! Check only the cell whose block sequence changed.

use super::{
    Edit, ElementAnchor, ElementPath, ElementStep, NewParagraph, Position, Result, bindings_at,
    locate_path,
};
use crate::document::{BlockKind, Blocks, ContainerRoot, IndexedBlock};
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
// ignoring range markers and property elements. An empty control itself
// occupies the last slot, even if the preceding block is a paragraph.
fn tail(blocks: &Blocks) -> Result<Option<IndexedBlock>> {
    for index in (0..blocks.len()).rev() {
        let Some(block) = blocks.get(Position::new(index)) else {
            continue;
        };
        if let Some(control) = block.content_control() {
            let contents = control.blocks()?;
            if let Some(last) = tail(&contents)? {
                return Ok(Some(last));
            }
            // An emptied custom XML wrapper is still content in Word.
            if !contents.has_custom_xml_container() {
                return Ok(Some(block));
            }
        } else if matches!(
            block.kind(),
            BlockKind::Table | BlockKind::Paragraph | BlockKind::Equation
        ) {
            return Ok(Some(block));
        }
    }
    Ok(None)
}

impl Edit {
    pub(super) fn finish_cell(
        &mut self,
        cell: &ElementPath,
        removed_from: Option<&ElementPath>,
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
        let last = tail(&blocks)?.ok_or_else(|| super::refusal(super::Refusal::ComplexContent))?;
        let owner = match last.kind() {
            BlockKind::ContentControl => {
                // Both slices borrow the projected part. Only fill the exact
                // control we emptied. If the edit exposed an existing empty
                // control, keep its bytes and append outside it.
                if let Some(parent) = removed_from
                    && matches!(parent.steps().last(), Some(ElementStep::ContentControl(_)))
                    && std::ptr::eq(last.xml_bytes(), self.element_xml(parent)?)
                {
                    parent
                } else {
                    cell
                }
            },
            BlockKind::Table if can_append => cell,
            BlockKind::Table => return Err(crate::Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "edit cell contents",
                "a table cell must end with a paragraph. Add a paragraph at the end of the cell first",
            ).into()),
            _ => return Ok(()),
        };
        self.insert_paragraph_at(owner, ElementAnchor::End, &NewParagraph::new())?;
        Ok(())
    }
}
