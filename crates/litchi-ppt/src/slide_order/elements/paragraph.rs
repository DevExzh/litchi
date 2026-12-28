//! Paragraph insertions use explicit UTF-16 boundaries so that neighboring
//! annotations remain on their original text, even across repeated words.
use super::{Error, Position, Refusal, Result, Transaction};

impl Transaction {
    pub(crate) fn insert_paragraphs(
        &mut self,
        target: crate::text_edit::Target,
        index: Position,
        text: &str,
    ) -> Result<std::ops::Range<usize>> {
        if text.is_empty() || text.contains(['\n', '\0']) || text.ends_with('\r') {
            return Err(Error::Refused(Refusal::InvalidElementValue {
                element: "text",
                reason: "supply paragraph text separated by carriage returns",
            }));
        }
        let (persist, id, body, _) = self.shape_runs(target)?;
        let length = text.encode_utf16().count() + 1;
        let Some(body) = body.filter(|body| !body.text().is_empty()) else {
            self.set_shape_text(target, text.to_owned())?;
            return Ok(0..length);
        };
        // Keep the old paragraph mark on its own side of the insertion.
        // An exact boundary matters when the new and old words coincide.
        let start = if let Some(range) = body.paragraph_range(Some(index.get())) {
            let at = range.start;
            self.splice_text(target, persist, id, at..at, &format!("{text}\r"))?;
            at
        } else {
            let at = body.text().encode_utf16().count();
            self.splice_text(target, persist, id, at..at, &format!("\r{text}"))?;
            at + 1
        };
        Ok(start..start + length)
    }
}
