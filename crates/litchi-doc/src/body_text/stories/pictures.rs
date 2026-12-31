//! Editing an anchored picture without replacing its surrounding text.
use super::{Edit, Error, Refusal, Result, Splices, StoryText, anchored};
use crate::CpRange;
use crate::body_text::DrawingDependency;
use crate::writer::Picture;

fn unsupported() -> Error {
    Error::Refused(Refusal::DrawingDependency {
        dependency: DrawingDependency::UnsupportedPictureGraph,
    })
}

impl Edit {
    fn check_picture(&self, cp: u32, shape: Option<u32>) -> Result<()> {
        self.ensure_operation_capacity()?;
        if !self
            .editor
            .owns_picture(cp, shape)
            .map_err(Error::Invalid)?
        {
            return Err(unsupported());
        }
        Ok(())
    }

    pub(crate) fn update_picture(
        &mut self,
        cp: u32,
        shape: Option<u32>,
        extent: [Option<u16>; 2],
        alt: Option<&str>,
        crop: Option<[i32; 4]>,
        source: Option<&Picture>,
    ) -> Result<()> {
        self.check_picture(cp, shape)?;
        if alt.is_some_and(|s| s.contains('\0') || s.encode_utf16().count() > 32767)
            || extent
                .into_iter()
                .flatten()
                .any(|n| !(1..=32767).contains(&n))
            || crop.is_some_and(|c| {
                c[0].saturating_add(c[2]) >= 65536 || c[1].saturating_add(c[3]) >= 65536
            })
        {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        if let Some(id) = shape {
            if extent != [None; 2] || crop.is_some() || source.is_some() {
                return Err(unsupported());
            }
            let Some(text) = alt else { return Ok(()) };
            self.editor
                .describe_floating_picture(id, text)
                .map_err(Error::Invalid)?;
        } else if !self
            .editor
            .update_inline_picture(cp, extent, alt, crop, source)
            .map_err(Error::Invalid)?
        {
            return Ok(());
        }
        self.auxiliary_operations += 1;
        self.auxiliary_changed = true;
        Ok(())
    }

    pub(crate) fn transfer_picture(
        &mut self,
        cp: u32,
        shape: Option<u32>,
        to: Option<u32>,
        copy: bool,
    ) -> Result<()> {
        self.check_picture(cp, shape)?;
        let (slot, part) = self.story_at(cp)?;
        if self
            .editor
            .is_inside_field(slot, cp)
            .map_err(Error::Invalid)?
        {
            return Err(Error::Refused(Refusal::ComplexField));
        }
        if !copy && to.is_some_and(|at| at == cp || at == cp + 1) {
            return Ok(());
        }
        let mut candidate = self.editor.clone();
        let mut work = Splices::default();
        if let Some(at) = to {
            if shape.is_some() {
                return Err(unsupported());
            }
            let (target, piece) = self.story_at(at)?;
            if self
                .editor
                .is_inside_field(target, at)
                .map_err(Error::Invalid)?
            {
                return Err(Error::Refused(Refusal::ComplexField));
            }
            self.ensure_replacement_capacity(1)?;
            self.refuse_erasure(at, at)?;
            let mut text = StoryText::default();
            text.text(
                "\x01",
                &self
                    .editor
                    .character_grpprl_at(cp)
                    .map_err(Error::Invalid)?,
            );
            candidate
                .splice_story(&mut work, target, piece, (at, at), &text)
                .map_err(anchored)?;
        } else if shape.is_none() {
            let offset = candidate
                .picture_location_at_cp(cp)
                .map_err(Error::Invalid)?;
            candidate
                .release_picture_block(offset)
                .map_err(Error::Invalid)?;
        }
        if !copy {
            self.refuse_erasure(cp, cp + 1)?;
            let start = cp + u32::from(to.is_some_and(|at| at <= cp));
            candidate
                .splice_checked(
                    &mut work,
                    slot,
                    part,
                    (start, start + 1),
                    &StoryText::default(),
                )
                .map_err(anchored)?;
            if shape.is_some() {
                let range = CpRange {
                    start,
                    end: start + 1,
                };
                candidate
                    .carry_anchors(&self.editor, &mut work, &[(range, None)], false, None)
                    .map_err(anchored)?;
            }
        }
        self.adopt_stories(candidate, work, usize::from(to.is_some()))
    }
}
