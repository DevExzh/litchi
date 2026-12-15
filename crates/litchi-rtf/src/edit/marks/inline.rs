//! Control-only edits to retained inline objects.

use super::{Error, Group, Mark, Package, Source, Splice};

impl Source<'_> {
    /// Require a bijection with the retained collection. In particular, a
    /// lookalike inside a skipped destination must never shift an ordinal.
    fn body_group(&self, name: &[u8], count: usize, index: usize) -> Result<&Group, Error> {
        let mut selected = None;
        let mut seen = 0;
        for group in self.groups.iter().filter(|group| group.word == name) {
            if seen == index {
                selected = Some(group);
            }
            seen += 1;
        }
        selected
            .filter(|group| {
                seen == count
                    && group.depth == 1
                    && group.open < group.close
                    && group.word_span.start == group.range.start + 1
            })
            .ok_or(Error::unsupported_source(
                "RTF inline edits require an unambiguous standalone body group",
            ))
    }
}

impl super::super::Edit {
    /// Change the displayed size of an inline picture in twips. A missing
    /// dimension retains its original control. Scaling and data are preserved.
    ///
    /// # Errors
    /// Returns an error for missing pictures, empty changes, dimensions outside
    /// 1 through 31680 twips, inexact scaling, conflicts or finite limits.
    pub fn set_picture_extent(
        &mut self,
        picture: usize,
        width: Option<i32>,
        height: Option<i32>,
    ) -> Result<&mut Self, Error> {
        let current = self
            .source
            .pictures()
            .get(picture)
            .ok_or(Error::DestinationOutOfRange("picture"))?;
        if self.source.picture_body_offset(picture).is_none()
            || (width.is_none() && height.is_none())
        {
            return Err(Error::unsupported_source(
                "an RTF body picture needs at least one dimension",
            ));
        }
        let goal = |extent: i32, scale: Option<i32>| {
            let scale = scale.unwrap_or(100);
            if !(1..=31680).contains(&extent) || scale <= 0 || (extent * 100) % scale != 0 {
                return Err(Error::unsupported_source(
                    "RTF picture extent must be in range and exactly representable at its existing scale",
                ));
            }
            Ok(extent * 100 / scale)
        };
        let width = width
            .map(|value| goal(value, current.scale_x))
            .transpose()?;
        let height = height
            .map(|value| goal(value, current.scale_y))
            .transpose()?;
        self.stage_mark(Mark::Picture {
            picture,
            width,
            height,
        })
    }
}

pub(super) fn picture_splices(
    source: &Source<'_>,
    package: &Package,
    index: usize,
    width: Option<i32>,
    height: Option<i32>,
    out: &mut Vec<Splice>,
) -> Result<(), Error> {
    let group = source.body_group(b"pict", package.pictures().len(), index)?;
    for (name, extent) in [("picwgoal", width), ("pichgoal", height)] {
        if let Some(value) = extent {
            source.control_splice(
                group.open + 2..group.close,
                group.word_span.end,
                &[name.as_bytes()],
                format!("\\{name}{value}"),
                out,
            )?;
        }
    }
    Ok(())
}

pub(super) fn verify_pictures(source: &Package, candidate: &Package, marks: &[Mark]) -> bool {
    source.pictures().len() == candidate.pictures().len()
        && source
            .pictures()
            .iter()
            .zip(candidate.pictures())
            .enumerate()
            .all(|(index, (before, after))| {
                if let Some(Mark::Picture { width, height, .. }) = marks
                    .iter()
                    .find(|mark| matches!(mark, Mark::Picture {picture,..} if *picture == index))
                {
                    let mut expected = before.clone();
                    expected.goal_width = width.or(before.goal_width);
                    expected.goal_height = height.or(before.goal_height);
                    expected == *after
                        && source.picture_body_offset(index) == candidate.picture_body_offset(index)
                } else {
                    before == after
                }
            })
}
