//! Proofing language edits for local and outline-backed shape text.
use super::{Error, Refusal, Replacement, Result, Transaction, missing_record};
use crate::text_edit::{Target, TextLanguage, runs};

impl Transaction {
    pub(crate) fn set_text_language(
        &mut self,
        target: Target,
        range: std::ops::Range<usize>,
        language: TextLanguage,
    ) -> Result<()> {
        self.require_position(target.slide())?;
        let (persist, id, body, _) = self.shape_runs(target)?;
        let body = body.ok_or_else(missing_record)?;
        let text = body.text();
        let units = text.encode_utf16().count();
        let splits_pair = |at| matches!(text.encode_utf16().nth(at), Some(0xdc00..=0xdfff));
        if range.is_empty()
            || range.end > units + 1
            || splits_pair(range.start)
            || splits_pair(range.end)
        {
            return Err(Error::Refused(Refusal::InvalidElementValue {
                element: "lang",
                reason: "the range must select complete characters in one text body",
            }));
        }
        self.language_by_id(target, persist, id, range, language)
    }

    pub(super) fn language_by_id(
        &mut self,
        target: Target,
        persist: u32,
        id: u32,
        range: std::ops::Range<usize>,
        language: TextLanguage,
    ) -> Result<()> {
        self.stage_records(Some(target.slide()), true, |view| {
            let (slide, document) = runs::rewrite(
                view.slide.ok_or_else(missing_record)?.bytes,
                view.document.ok_or_else(missing_record)?,
                persist,
                id,
                &|records| runs::language::rewrite(records, range.clone(), language),
            )?;
            Ok(Replacement { slide, document })
        })
        .map(drop)
    }
}
