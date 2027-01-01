//! A cell paragraph uses the untrimmed ClientTextbox and its physical
//! coordinates. The table frame itself is never a text edit target.
use super::{Arc, Element, Node, Position, Result};
use litchi_ppt::text_edit::TextRuns;

pub(crate) struct CellText {
    pub(crate) position: (Position, Position),
    pub(crate) id: u32,
    pub(crate) body: Arc<TextRuns>,
}

impl CellText {
    pub(crate) fn read(node: &Node<'_>) -> Result<Option<Arc<Self>>> {
        let Some(Element::Cell { shape, row, column }) = node.element_item() else {
            return Ok(None);
        };
        let table = super::super::elements::table(node)?;
        let Some(id) = table.cell_shape_id(*row, *column) else {
            return Ok(None);
        };
        let body = node
            .file()
            .reader()?
            .shared_shape_text_runs(shape.slide, id)?;
        Ok(body.map(|body| {
            Arc::new(Self {
                position: (Position::new(*row), Position::new(*column)),
                id,
                body,
            })
        }))
    }
}
