//! Capture a picture where the story emits its surrounding text.
use super::{ControlWord as C, NestedTableBuilder, Parser, Token};
use crate::picture::{Owner, Placement};

impl Parser<'_> {
    // An isolated itap must not create a table. Once the row actually
    // opens, transfer its leading pictures from the pending cell.
    pub(super) fn take_leading_pictures(&mut self, builder: &mut NestedTableBuilder<'_>) {
        let Some(p) = self.text_provenance.placements.as_deref_mut() else {
            return;
        };
        let pending = &mut self.current_cell_drawings.pictures;
        let mut start = pending.len();
        for (pic, (index, before, _, level)) in
            pending.iter_mut().rev().zip(p.cells.iter_mut().rev())
        {
            if *level != builder.level || *index != pic.index {
                break;
            }
            start -= 1;
            pic.position = 0;
            *before = 0;
        }
        if start < pending.len() {
            builder.cell_drawings.pictures = pending.split_off(start);
        }
    }

    pub(super) fn header_slot(&self) -> crate::math::Story {
        let section = self
            .sections
            .len()
            .saturating_sub(usize::from(self.section_properties_active));
        let slot = self
            .sections
            .get(section)
            .map_or(0, |s| s.headers_footers.len());
        crate::math::Story::HeaderFooter(section, slot)
    }

    pub(super) fn story_picture(
        &mut self,
        owner: Owner,
        at: usize,
        before: usize,
    ) -> crate::Result<bool> {
        let Some(kind @ (C::Picture | C::ShapePicture(_) | C::NonShapePicture(_))) =
            self.nested_control_word()
        else {
            return Ok(false);
        };
        let start = self.pos;
        self.skip_group()?;
        if matches!(owner, Owner::Text(_)) {
            self.text_provenance.story_pictures += 1;
            self.text_provenance.flattened_story_paragraphs = true;
        } else {
            self.mark_unknown_syntax()?;
        }
        let Some(placements) = self.text_provenance.placements.as_deref_mut() else {
            return Ok(true);
        };
        if placements.stories.len() >= crate::picture::MAX_PICTURES {
            placements.truncated = true;
            return Ok(true);
        }
        let shape_end = placements.shape_end.take();
        if self.current_state()?.revision_type == Some(crate::RevisionType::Deletion) {
            return Ok(true);
        }
        let end = self.pos;
        let paired = matches!(kind, C::NonShapePicture(_))
            && shape_end.is_some_and(|last| self.adjacent_picture(last, start));
        let mut token = start + 1;
        if matches!(
            self.tokens.get(token),
            Some(Token::Control(C::IgnorableDestination))
        ) {
            token += 1;
        }
        if !matches!(kind, C::Picture) {
            token += 1;
            while matches!(self.tokens.get(token),Some(Token::Text(s)) if s.trim().is_empty()) {
                token += 1;
            }
            if matches!(self.tokens.get(token), Some(Token::OpenBrace)) {
                token += 1;
            }
        }
        // A malformed rendition used to be skipped. Keep the surrounding
        // story and try the partner even if this one has no usable picture.
        let mut picture = None;
        if matches!(self.tokens.get(token), Some(Token::Control(C::Picture))) {
            self.pos = token;
            let index = self.pictures.len();
            if self.parse_picture().is_ok() && self.pictures.len() > index {
                picture = self.pictures.pop().map(crate::Picture::into_owned);
            }
            self.pos = end;
        }
        if let Some(placements) = self.text_provenance.placements.as_deref_mut() {
            placements.shape_end = matches!(kind, C::ShapePicture(_)).then_some(end);
            if paired && let Some(previous) = placements.stories.last_mut() {
                use crate::picture_compatibility::readable;
                if previous.picture.is_none()
                    || previous.picture.as_ref().is_some_and(|p| !readable(p))
                        && picture.as_ref().is_some_and(readable)
                {
                    previous.picture = picture;
                }
            } else {
                placements.stories.push(Placement {
                    owner,
                    position: at,
                    before,
                    equations: self.text_provenance.equations.len(),
                    picture,
                });
            }
        }
        Ok(true)
    }

    pub(super) fn adjacent_picture(&self, end: usize, start: usize) -> bool {
        self.tokens.get(end..start).is_some_and(|gap| {
            gap.iter()
                .all(|t| matches!(t, Token::Text(s) if s.trim_matches(['\r', '\n']).is_empty()))
        })
    }
}
