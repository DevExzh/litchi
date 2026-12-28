use super::{Error, Refusal, Replacement, Result, Transaction, missing_record};
use crate::slide_order::effective::Defaults;

impl Transaction {
    pub(crate) fn set_text_indentation(
        &mut self,
        target: crate::text_edit::Target,
        paragraph: Option<std::ops::Range<usize>>,
        margin: Option<i16>,
        indent: Option<i16>,
        tabs: Option<&[crate::TextTabStop]>,
    ) -> Result<()> {
        self.require_position(target.slide())?;
        if let Some(stops) = tabs
            && (stops.len() > u16::MAX as usize
                || stops.iter().any(|s| s.alignment > 3)
                || stops.windows(2).any(|w| w[0].position >= w[1].position))
        {
            return Err(Error::Refused(Refusal::InvalidElementValue {
                element: "tabs",
                reason: "use distinct ordered tab stops with valid alignments",
            }));
        }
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
        let (old, delta) = body
            .indentation_for(&presentation, &slide, paragraph.as_ref())
            .ok_or(Error::Refused(Refusal::ElementNotFound {
                element: "paragraph",
            }))?;
        let tabs = tabs.filter(|stops| Some(*stops) != body.tab_stops());
        if tabs.is_none()
            && margin.is_none_or(|m| Some(m) == old)
            && indent.is_none_or(|d| Some(i32::from(d)) == delta)
        {
            return Ok(());
        }
        if tabs.is_some()
            && paragraph.as_ref().is_some_and(|range| {
                range.start != 0 || range.end != body.text().split('\r').count()
            })
        {
            return Err(Error::Refused(Refusal::UnsupportedElement {
                element: "tabs",
                reason: "tab stops belong to the whole text box and would change other paragraphs",
            }));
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
                bytes,
                id,
                &body,
                &defaults,
                paragraph.as_ref(),
                (margin, indent),
                tabs,
            )?;
            Ok(Replacement {
                slide,
                document: None,
            })
        })
        .map(drop)
    }
}
