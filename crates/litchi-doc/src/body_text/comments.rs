//! Comment references in the main story and their annotation paragraphs.

use super::{Edit, Error, Refusal, Result, stories::anchored};
use crate::tracked_revision::{Splices, StorySlot, StoryText};
use crate::{CpRange, DateTime};

/// Fields to write on a new or existing DOC comment. Unspecified fields
/// stay unchanged on an existing comment.
#[derive(Clone, Copy, Debug, Default)]
pub struct CommentUpdate<'a> {
    /// Paragraphs separated by line feeds.
    pub text: Option<&'a str>,
    /// Owner name (up to 55 UTF-16 units).
    pub author: Option<&'a str>,
    /// Initials (up to nine UTF-16 units).
    pub initials: Option<&'a str>,
    /// Word's timestamp, at minute precision.
    pub date: Option<DateTime>,
}

impl CommentUpdate<'_> {
    fn write(
        &self,
        editor: &mut super::RevisionEditor,
        work: &mut Splices,
        index: usize,
        added: bool,
    ) -> Result<()> {
        let owner = match self.author {
            None => None,
            Some(author) => Some(
                editor
                    .annotation_owner(work, author)
                    .map_err(Error::Invalid)?
                    .ok_or(Error::Refused(Refusal::PositionDependency {
                        fib_index: 36,
                    }))?,
            ),
        };
        editor
            .annotation_properties(work, index, self, owner, added)
            .map_err(Error::Invalid)
    }

    fn validate(&self, edit: &Edit) -> Result<()> {
        for (field, max) in [(self.author, 55), (self.initials, 9)] {
            if field
                .is_some_and(|s| s.encode_utf16().count() > max || s.chars().any(char::is_control))
            {
                return Err(Error::Refused(
                    Refusal::ReplacementContainsStructuralContent,
                ));
            }
        }
        if self.date.is_some() && !edit.editor.comment_dates().map_err(Error::Invalid)? {
            return Err(Error::Refused(Refusal::PositionDependency {
                fib_index: 112,
            }));
        }
        Ok(())
    }
}

fn paragraphs(text: &str, body: &mut StoryText) -> Result<()> {
    for line in text.split('\n') {
        body.text(&super::stories::stored(line)?, &[]);
        body.paragraph(&[], &[0, 0]).map_err(Error::Invalid)?;
    }
    Ok(())
}

impl Edit {
    pub(crate) fn restore_comments(
        &mut self,
        comments: &[(CpRange, CommentUpdate<'_>)],
    ) -> Result<()> {
        if comments.is_empty() {
            return Ok(());
        }
        if comments.len() > crate::parts::annotation_bookmarks::MAX_ENTRIES
            || comments
                .windows(2)
                .any(|pair| pair[0].0.end() > pair[1].0.start())
        {
            return Err(Error::Refused(Refusal::AnchoredContent));
        }
        self.ensure_operations(comments.len())?;
        let mut body = StoryText::default();
        let mut bounds = vec![0];
        for (_, patch) in comments {
            patch.validate(self)?;
            if patch.author.is_none() {
                return Err(Error::Refused(Refusal::InvalidProperty));
            }
            body.annotation_mark();
            paragraphs(patch.text.unwrap_or_default(), &mut body)?;
            bounds.push(body.len().map_err(Error::Invalid)?);
        }
        let added = body.len().map_err(Error::Invalid)? as usize + comments.len();
        self.ensure_replacement_capacity(added)?;
        let mut candidate = self.editor.clone();
        let mut work = Splices::default();
        candidate
            .restore_annotations(&mut work, comments, &body, bounds)
            .map_err(anchored)?;
        self.adopt_stories(candidate, work, added)?;
        self.auxiliary_operations += comments.len() - 1;
        Ok(())
    }

    pub(crate) fn insert_comment(
        &mut self,
        range: CpRange,
        patch: CommentUpdate<'_>,
    ) -> Result<usize> {
        patch.validate(self)?;
        let at = range.end();
        if patch.author.is_none() {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        if at >= self.editor.main_story_cp_len() {
            return Err(Error::Refused(Refusal::TargetNotFound));
        }
        let table = self.editor.comments().map_err(Error::Invalid)?;
        let refs = table.references();
        for boundary in [range.start(), at] {
            if self
                .editor
                .is_inside_field(StorySlot::Main, boundary)
                .map_err(Error::Invalid)?
            {
                return Err(Error::Refused(Refusal::ComplexField));
            }
            let next = refs.partition_point(|r| r.reference_cp < boundary);
            if refs
                .get(next)
                .and_then(|r| r.extended_metadata)
                .is_some_and(|m| m.depth != 0)
            {
                return Err(Error::Refused(Refusal::AnchoredContent));
            }
        }
        self.refuse_tracked(at, at)?;
        let mut body = StoryText::default();
        body.annotation_mark();
        paragraphs(patch.text.unwrap_or_default(), &mut body)?;
        let added = body.len().map_err(Error::Invalid)? as usize + 1;
        self.ensure_replacement_capacity(added)?;
        self.ensure_operation_capacity()?;
        let mut candidate = self.editor.clone();
        let mut work = Splices::default();
        let index = candidate
            .add_annotation(&mut work, range, &body)
            .map_err(anchored)?;
        patch.write(&mut candidate, &mut work, index, true)?;
        self.adopt_stories(candidate, work, added)?;
        Ok(index)
    }

    pub(crate) fn set_comment(&mut self, index: usize, mut patch: CommentUpdate<'_>) -> Result<()> {
        let table = self.editor.comments().map_err(Error::Invalid)?;
        let r = table
            .references()
            .get(index)
            .ok_or(Error::Refused(Refusal::TargetNotFound))?;
        patch.author = patch.author.filter(|s| *s != r.author);
        patch.initials = patch.initials.filter(|s| *s != r.descriptor.initials);
        patch.date = patch
            .date
            .filter(|d| r.extended_metadata.and_then(|m| m.modified_at) != Some(*d));
        patch.validate(self)?;
        let mut added = 0;
        let mut work = Splices::default();
        let mut candidate = self.editor.clone();
        if let Some(text) = patch.text {
            let old = self
                .editor
                .decode_text_range(r.marker_cp, r.text_end_cp)
                .map_err(Error::Invalid)?;
            let Some((_, body)) = old.split_once('\u{5}') else {
                return Err(Error::Refused(Refusal::StructuralContent));
            };
            let units = u32::try_from(body.encode_utf16().count())
                .map_err(|_overflow| super::cp_overflow())?;
            let start = r
                .text_end_cp
                .checked_sub(units)
                .ok_or_else(super::cp_overflow)?;
            if body
                .strip_suffix('\r')
                .is_none_or(|s| s.replace('\r', "\n") != text)
            {
                self.refuse_erasure(start, r.text_end_cp)?;
                let mut content = StoryText::default();
                paragraphs(text, &mut content)?;
                added = content.len().map_err(Error::Invalid)? as usize;
                self.ensure_replacement_capacity(added)?;
                candidate
                    .splice_story(
                        &mut work,
                        StorySlot::Comment,
                        index,
                        (start, r.text_end_cp),
                        &content,
                    )
                    .map_err(anchored)?;
            }
        }
        if patch.author.is_some() || patch.initials.is_some() || patch.date.is_some() {
            patch.write(&mut candidate, &mut work, index, false)?;
        } else if added == 0 {
            return Ok(());
        }
        self.ensure_operation_capacity()?;
        self.adopt_stories(candidate, work, added)
    }

    pub(crate) fn remove_comment(&mut self, index: Option<usize>) -> Result<()> {
        let table = self.editor.comments().map_err(Error::Invalid)?;
        let indices = match index {
            Some(i) if i >= table.count() => return Err(Error::Refused(Refusal::TargetNotFound)),
            Some(i) => i..i + 1,
            None if table.count() == 0 => return Ok(()),
            None => 0..table.count(),
        };
        self.ensure_operation_capacity()?;
        let mut candidate = self.editor.clone();
        let mut work = Splices::default();
        for i in indices.rev() {
            let r = &table.references()[i];
            let at = r.reference_cp;
            if at >= self.editor.main_story_cp_len()
                || self
                    .editor
                    .decode_text_range(at, at + 1)
                    .map_err(Error::Invalid)?
                    != "\u{5}"
            {
                return Err(Error::Refused(Refusal::TargetNotFound));
            }
            self.refuse_erasure(at, at + 1)?;
            self.refuse_erasure(r.marker_cp, r.text_end_cp)?;
            candidate
                .delete_annotation(&mut work, i, at, index.and(r.descriptor.bookmark_tag))
                .map_err(anchored)?;
        }
        if let Some(i) = index {
            candidate
                .annotation_removed(&mut work, i, table.count() - 1)
                .map_err(Error::Invalid)?;
        } else {
            candidate.clear_annotations().map_err(Error::Invalid)?;
        }
        self.adopt_stories(candidate, work, 0)
    }
}
