use super::{Error, Position, Refusal, Replacement, Result, Transaction, missing_record};
use crate::slide_order::effective::Defaults;

impl Transaction {
    pub(crate) fn set_text_indentation(
        &mut self,
        target: crate::text_edit::Target,
        paragraph: Option<Position>,
        margin: Option<i16>,
        indent: Option<i16>,
    ) -> Result<()> {
        self.require_position(target.slide())?;
        if margin.is_some_and(|m| m < 0) {
            return Err(Error::Refused(Refusal::InvalidElementValue {
                element: "paragraph",
                reason: "the left margin must be nonnegative",
            }));
        }
        let (persist, id, body, presentation) = self.shape_runs(target)?;
        let body = body.ok_or(Error::Refused(Refusal::UnsupportedElement {
            element: "paragraph",
            reason: "a ruler requires a local text body",
        }))?;
        let slide = presentation
            .slides()?
            .into_iter()
            .find(|s| s.persist_id() == persist)
            .ok_or_else(missing_record)?;
        let index = paragraph.map(Position::get);
        let (old, delta) = body.indentation(&presentation, &slide, index);
        if margin.is_none_or(|m| Some(m) == old)
            && indent.is_none_or(|d| Some(i32::from(d)) == delta)
        {
            return Ok(());
        }
        if body.text().is_empty() {
            return Err(Error::Refused(Refusal::UnsupportedElement {
                element: "paragraph",
                reason: "a ruler on an empty text body is lost on import",
            }));
        }
        let defaults = Defaults::for_slide(&presentation, &slide);
        self.stage_records(Some(target.slide()), false, |view| {
            let bytes = view.slide.ok_or_else(missing_record)?.bytes;
            let slide = crate::text_edit::runs::rewrite_ruler(
                bytes, id, &body, &defaults, index, margin, indent,
            )?;
            Ok(Replacement {
                slide,
                document: None,
            })
        })
        .map(drop)
    }
}
