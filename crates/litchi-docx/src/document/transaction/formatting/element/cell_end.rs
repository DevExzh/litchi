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

impl super::Children {
    // A later paragraph or table survives the removal. In particular, an
    // existing bad ending elsewhere in the cell is not a reason to fail it.
    pub(super) fn has_later_block(&self, child: usize) -> bool {
        self.children[child + 1..]
            .iter()
            .any(|entry| matches!(entry.2.as_deref(), Some(b"p" | b"tbl")))
    }
}

impl Edit {
    fn cell_tail(&self, cell: &ElementPath) -> Result<IndexedBlock> {
        let range = locate_path(&self.projected, cell.steps(), true)?;
        let blocks = Blocks::index(
            self.projected.shared_xml()?,
            range.start as u32,
            (range.end - range.start) as u32,
            &bindings_at(self.projected.xml_bytes(), range.start)?,
            ContainerRoot::CELL,
            RawPositions::Preserved,
        )?;
        tail(&blocks)?.ok_or_else(|| super::refusal(super::Refusal::ComplexContent))
    }

    pub(super) fn finish_cell(
        &mut self,
        cell: &ElementPath,
        removed_from: Option<(&Self, &ElementPath)>,
        inserted: Option<ElementStep>,
    ) -> Result<()> {
        let last = self.cell_tail(cell)?;
        let can_append = matches!(
            inserted,
            Some(
                ElementStep::Table(_) | ElementStep::ContentControl(_) | ElementStep::CustomXml(_)
            )
        );
        let owner = match last.kind() {
            BlockKind::ContentControl => {
                // Both slices borrow the projected part. Only fill the exact
                // control we emptied. If the edit exposed an existing empty
                // control, keep its bytes and append outside it.
                if let Some((_, parent)) = removed_from
                    && matches!(parent.steps().last(), Some(ElementStep::ContentControl(_)))
                    && std::ptr::eq(last.xml_bytes(), self.element_xml(parent)?)
                {
                    parent
                } else {
                    cell
                }
            },
            BlockKind::Table if can_append => cell,
            BlockKind::Table => {
                // Across a wrapper boundary the direct children cannot
                // prove that the same table was already last.
                if let Some((before, _)) = removed_from
                    && before.cell_tail(cell)?.xml_bytes() == last.xml_bytes()
                {
                    return Ok(());
                }
                return Err(crate::Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedContent,
                    "edit cell contents",
                    "a table cell must end with a paragraph. Add a paragraph at the end of the cell first",
                ).into());
            },
            _ => return Ok(()),
        };
        self.insert_paragraph_at(owner, ElementAnchor::End, &NewParagraph::new())?;
        Ok(())
    }
}
