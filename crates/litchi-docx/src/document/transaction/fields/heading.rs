//! The paragraph before a field, such as the title of a table of contents.

use litchi_core::Position;

use super::{ElementPath, ElementStep, Fields};

impl Fields {
    /// Index the main-document XML.
    pub(crate) fn read(xml: std::sync::Arc<Vec<u8>>) -> super::Result<Self> {
        super::scan(xml)
    }

    /// The paragraph directly before the first paragraph of the field at
    /// `field`, when both are in the same container and nothing but markers
    /// such as bookmarks is between them.
    #[must_use]
    pub fn paragraph_before(&self, field: usize) -> Option<usize> {
        let first = self.fields.get(field)?.begin_paragraph;
        let before = first.checked_sub(1)?;
        let (above, below) = (self.paragraphs.get(before)?, self.paragraphs.get(first)?);
        let between = self.xml.get(above.range.end..below.range.start)?;
        let blocks = [&b"sdt"[..], b"tbl", b"altChunk"];
        (above.parent == below.parent
            && !above.nested
            && !below.nested
            && !blocks
                .iter()
                .any(|name| between.windows(name.len()).any(|part| part == *name)))
        .then_some(before)
    }

    /// The path of the paragraph at `paragraph`, when it stands in the body
    /// or directly in a content control of the body.
    #[must_use]
    pub fn paragraph_path(&self, paragraph: usize) -> Option<ElementPath> {
        let target = self.paragraphs.get(paragraph)?;
        if let Some(at) = target.body_position {
            return Some(ElementPath::new([ElementStep::Paragraph(Position::new(
                at,
            ))]));
        }
        let child = self.children.get(target.block?)?;
        let control @ ElementStep::ContentControl(_) = child.step? else {
            return None;
        };
        // Only the outer content control may begin before the paragraph's
        // parent, which is its content.
        let outer = self.xml.get(child.range.start..target.parent)?;
        let name = b"sdtContent";
        if target.nested || outer.windows(name.len()).any(|part| part == name) {
            return None;
        }
        let siblings = self.paragraphs[..paragraph].iter();
        let at = siblings
            .filter(|other| other.parent == target.parent)
            .count();
        Some(ElementPath::new([
            control,
            ElementStep::Paragraph(Position::new(at)),
        ]))
    }
}
