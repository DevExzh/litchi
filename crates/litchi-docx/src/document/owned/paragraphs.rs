//! Insert a sequence at one body boundary without publishing each prefix.
use super::{Edit, Result, transaction};
use crate::document::{BodyAnchor, NewParagraph};

impl<P: Clone> Edit<P> {
    /// Insert `count` paragraphs at the same anchor. The callback supplies
    /// one paragraph at a time in document order, by zero-based index.
    /// A missing paragraph or a limit requiring individual publication
    /// returns `None` and discards the entire edit.
    ///
    /// # Errors
    /// Returns the anchor, content and budget errors of a paragraph insertion.
    pub fn try_insert_paragraphs(
        mut self,
        at: BodyAnchor,
        count: usize,
        paragraph: &mut dyn FnMut(usize) -> Option<NewParagraph>,
    ) -> Result<Option<Self>> {
        let edit = self.inner_mut()?;
        if count > edit.remaining_operations() {
            return Ok(None);
        }
        let mut tail = transaction::ParagraphTail::new(edit, at, count)?;
        let mut bound = transaction::AppendBound::new(edit, &tail);
        for i in 0..count {
            let Some(p) = paragraph(i) else {
                return Ok(None);
            };
            if tail.push(edit, &p, Some(&mut bound))?.is_none() {
                return Ok(None);
            }
        }
        tail.finish(edit)?;
        Ok(Some(self))
    }
}
