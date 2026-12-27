//! Insert a sequence at one body boundary without publishing each prefix.
use super::{Edit, Result, transaction};
use crate::document::{BodyAnchor, NewParagraph};

impl<P: Clone> Edit<P> {
    /// Insert the paragraphs in slice order at the same anchor. Returns
    /// `None` when a publication limit needs checking after each insertion.
    ///
    /// # Errors
    /// Returns the anchor, content and budget errors of a paragraph insertion.
    pub fn try_insert_paragraphs(
        mut self,
        at: BodyAnchor,
        paragraphs: &[NewParagraph],
    ) -> Result<Option<Self>> {
        let edit = self.inner_mut()?;
        let mut tail = transaction::ParagraphTail::new(edit, at)?;
        let mut bound = transaction::AppendBound::new(edit, &tail);
        for paragraph in paragraphs {
            if tail.push(edit, paragraph, Some(&mut bound))?.is_none() {
                return Ok(None);
            }
        }
        tail.finish(edit)?;
        Ok(Some(self))
    }
}
