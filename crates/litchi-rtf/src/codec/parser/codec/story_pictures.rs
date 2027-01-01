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
            // An object owns its preview. Keep the containing group's range
            // while the story continues reading its result as usual.
            if matches!(owner, Owner::Text(_) | Owner::TextBox(_)) {
                let start = self.pos;
                if let Some(change) = self.states.last().and_then(|s| s.revision_type)
                    && self.take_story_object(change == crate::RevisionType::Deletion)?
                {
                    self.track_object(start, change);
                    return Ok(true);
                }
                self.story_object(self.pos);
            }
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
        let picture = self.decode_story_picture(start, kind)?;
        if let Some(placements) = self.text_provenance.placements.as_deref_mut() {
            placements.shape_end = matches!(kind, C::ShapePicture(_)).then_some(end);
            if paired && let Some(previous) = placements.stories.last_mut() {
                if let Some(fallback) = picture
                    && previous.picture.as_ref().is_none_or(|shape| {
                        !crate::picture_compatibility::prefer_for_conversion(shape, &fallback)
                    })
                {
                    previous.picture = Some(fallback);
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

    fn decode_story_picture(
        &mut self,
        start: usize,
        kind: C<'_>,
    ) -> crate::Result<Option<crate::Picture<'static>>> {
        use crate::Error;
        let end = self.pos;
        let starred = matches!(
            self.tokens.get(start + 1),
            Some(Token::Control(C::IgnorableDestination))
        );
        let index = self.pictures.len();
        self.pos = start + 1;
        let parsed = match (kind, starred) {
            (C::Picture, false) => self.parse_picture(),
            (C::ShapePicture(None), true) | (C::NonShapePicture(None), false) => {
                self.parse_wrapped_picture(starred).map(|_| ())
            },
            _ => Ok(()),
        };
        self.pos = end;
        // A trailing child can invalidate a wrapper after its payload
        // was decoded. Never leave that picture in the main store.
        let picture = (self.pictures.len() > index)
            .then(|| self.pictures.pop())
            .flatten();
        match parsed {
            Ok(()) => Ok(picture.map(crate::Picture::into_owned)),
            // Keep malformed renditions inert and allow a usable partner.
            Err(
                Error::MalformedDocument(_)
                | Error::UnsupportedContent(_)
                | Error::InvalidUnicode(_),
            ) => Ok(None),
            Err(error) => Err(error),
        }
    }

    pub(super) fn adjacent_picture(&self, end: usize, start: usize) -> bool {
        self.tokens.get(end..start).is_some_and(|gap| {
            gap.iter()
                .all(|t| matches!(t, Token::Text(s) if s.trim_matches(['\r', '\n']).is_empty()))
        })
    }
}
