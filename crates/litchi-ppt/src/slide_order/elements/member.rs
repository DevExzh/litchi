//! Group members and cells both own inline text by drawing ID.
use super::{Error, Refusal, Result, Transaction, missing_record};
use crate::slide_order::Position;
use crate::text_edit::{Target, TextLanguage, TextStyle};

impl Transaction {
    pub(crate) fn member_text(
        &mut self,
        group: Target,
        members: &[usize],
        text: Option<&str>,
        style: &TextStyle,
        language: Option<TextLanguage>,
    ) -> Result<()> {
        let (reader, at) = self.located(group.slide())?;
        let page = reader.slide_at(at)?.ok_or_else(missing_record)?;
        let shape = super::super::stacking::selected(&page, group, members)?;
        if members.is_empty() || (shape.as_autoshape().is_none() && shape.as_textbox().is_none()) {
            return Err(Error::Refused(Refusal::UnsupportedElement {
                element: "text",
                reason: "select a text box or an AutoShape inside the group",
            }));
        }
        super::super::stacking::check_preset(shape)?;
        let id = shape.id();
        let cell = (id, None, Position::new(0), Position::new(0));
        let formatting = *style != TextStyle::default() || language.is_some();
        if let Some(value) = text {
            self.set_inline_text(group, cell, value, true)?;
        } else if formatting && shape.paragraph_text() == Some("") {
            self.set_inline_text(group, cell, "", true)?;
        }
        if formatting {
            let value = text
                .or_else(|| shape.paragraph_text())
                .ok_or_else(missing_record)?;
            let range = 0..value.encode_utf16().count() + 1;
            if *style != TextStyle::default() {
                self.style_range(group, members, None, range.clone(), style, false)?;
            }
            if let Some(language) = language {
                self.language_by_id(group, page.persist_id(), id, range, language)?;
            }
        }
        Ok(())
    }
}
