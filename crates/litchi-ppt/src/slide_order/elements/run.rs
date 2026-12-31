//! Replace a run or insert a soft break at exact UTF-16 boundaries.
use super::{Error, Refusal, Result, Transaction, missing_record};

impl Transaction {
    pub(crate) fn replace_run(
        &mut self,
        target: crate::text_edit::Target,
        range: std::ops::Range<usize>,
        text: &str,
        style: &crate::text_edit::TextStyle,
    ) -> Result<()> {
        self.require_position(target.slide())?;
        let line_break = text == "\u{b}" && range.is_empty() && *style == Default::default();
        if !line_break && text.contains(['\r', '\n', '\u{b}'])
            || (text.is_empty() && *style != Default::default())
            || style.paragraph != Default::default()
        {
            return Err(Error::Refused(Refusal::InvalidElementValue {
                element: "run",
                reason: "run formatting requires a nonempty span within a single line",
            }));
        }
        let (persist_id, id, _, _) = self.shape_runs(target)?;
        self.splice_text(target, persist_id, id, range.clone(), text)?;
        if !line_break && (range.is_empty() || *style != Default::default()) {
            let end = range
                .start
                .checked_add(text.encode_utf16().count())
                .ok_or_else(missing_record)?;
            self.style_range(target, &[], None, range.start..end, style, range.is_empty())?;
        }
        Ok(())
    }
}
