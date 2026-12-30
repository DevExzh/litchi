//! Footnotes, endnotes and manual breaks.

use super::stories::{StoryParagraph, anchored, plain};
use super::{CharacterValue, Edit, Error, Refusal, Result};
use crate::parts::styles::StyleKind;
use crate::sprm_operations::SPRM_C_F_SPEC;
use crate::tracked_revision::{Splices, StorySlot, StoryText};

/// A manual break.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum BreakKind {
    /// The text continues on the next page.
    Page,
    /// The text continues in the next column.
    Column,
    /// The text continues on the next line of the paragraph.
    Line,
}

impl BreakKind {
    /// The character that stands for the break.
    #[must_use]
    pub const fn character(self) -> char {
        match self {
            Self::Page => '\u{c}',
            Self::Column => '\u{e}',
            Self::Line => '\u{b}',
        }
    }
}

const fn slot(endnote: bool) -> StorySlot {
    if endnote {
        StorySlot::Endnote
    } else {
        StorySlot::Footnote
    }
}

impl Edit {
    /// Insert a break before `at`, a CP of the main story, a note, a header
    /// or a footer. Only the main story has page and column breaks.
    pub(crate) fn insert_break(&mut self, at: u32, kind: BreakKind) -> Result<()> {
        self.write_break((at, at), kind)
    }

    /// Change the kind of the break character at `at`.
    pub(crate) fn set_break(&mut self, at: u32, kind: BreakKind) -> Result<()> {
        self.expect_break(at)?;
        self.write_break((at, at + 1), kind)
    }

    fn write_break(&mut self, (at, end): (u32, u32), kind: BreakKind) -> Result<()> {
        let (slot, _) = self.story_at(at)?;
        let mark = self
            .editor
            .story_mark_after(at)
            .map_err(Error::Invalid)?
            .ok_or(Error::Refused(Refusal::ParagraphNotFound))?;
        if kind != BreakKind::Line
            && (slot != StorySlot::Main
                || self
                    .editor
                    .is_in_table_at_cp(mark)
                    .map_err(Error::Invalid)?)
        {
            return Err(Error::Refused(Refusal::StructuralContent));
        }
        let chpx = plain(&self.formatting_at(at)?)?;
        let mut text = StoryText::default();
        text.text(kind.character().encode_utf8(&mut [0; 4]), &chpx);
        self.splice((at, end), &text)
    }

    /// Remove the break character at `at`.
    pub(crate) fn remove_break(&mut self, at: u32) -> Result<()> {
        self.expect_break(at)?;
        self.splice((at, at + 1), &StoryText::default())
    }

    /// Refuse `at` unless it holds a break that does not end a section.
    fn expect_break(&self, at: u32) -> Result<()> {
        let text = self
            .editor
            .decode_text_range(at, at + 1)
            .map_err(Error::Invalid)?;
        if !matches!(text.as_str(), "\u{b}" | "\u{c}" | "\u{e}")
            || self
                .editor
                .sections()
                .map_err(Error::Invalid)?
                .iter()
                .any(|&(_, end, _)| end == at + 1)
        {
            return Err(Error::Refused(Refusal::TargetNotFound));
        }
        Ok(())
    }

    /// Insert a footnote or an endnote whose reference goes before `at`, a
    /// CP of the main story, and return its place among the notes.
    pub(crate) fn insert_note(
        &mut self,
        at: u32,
        endnote: bool,
        content: &StoryParagraph<'_>,
    ) -> Result<usize> {
        let slot = slot(endnote);
        let (story, _) = self.story_at(at)?;
        if story != StorySlot::Main {
            return Err(Error::Refused(Refusal::StructuralContent));
        }
        if self
            .editor
            .is_inside_field(story, at)
            .map_err(Error::Invalid)?
        {
            return Err(Error::Refused(Refusal::ComplexField));
        }
        let [reference_style, text_style] = if endnote {
            ["endnote reference", "endnote text"]
        } else {
            ["footnote reference", "footnote text"]
        };
        let mark = |edit: &Self, base: &[u8]| -> Result<Vec<u8>> {
            let value = edit
                .style_named(reference_style, StyleKind::Character)?
                .map_or(CharacterValue::Superscript, CharacterValue::Style);
            let mut chpx = edit.story_character_grpprl(base, &[value])?;
            chpx.extend_from_slice(&SPRM_C_F_SPEC.to_le_bytes());
            chpx.push(1);
            Ok(chpx)
        };
        let mut reference = StoryText::default();
        reference.text("\u{2}", &mark(self, &plain(&self.formatting_at(at)?)?)?);
        let mut note = StoryText::default();
        note.text("\u{2}", &mark(self, &[])?);
        let style = self
            .style_named(text_style, StyleKind::Paragraph)?
            .unwrap_or(0);
        self.story_paragraph_in(style, content, &mut note)?;

        let added = (note.len().map_err(Error::Invalid)? + 1) as usize;
        self.ensure_replacement_capacity(added)?;
        self.ensure_operation_capacity()?;
        self.refuse_tracked(at, at + 1)?;
        let mut candidate = self.editor.clone();
        let mut work = Splices::default();
        candidate
            .splice_story(&mut work, StorySlot::Main, 0, (at, at), &reference)
            .map_err(anchored)?;
        let index = candidate
            .insert_note_text(&mut work, slot, at, &note, &1u16.to_le_bytes())
            .map_err(Error::Invalid)?;
        self.adopt_stories(candidate, work, added)?;
        Ok(index)
    }

    /// Remove a footnote or an endnote with its reference.
    pub(crate) fn remove_note(&mut self, index: usize, endnote: bool) -> Result<()> {
        let slot = slot(endnote);
        let missing = Error::Refused(Refusal::TargetNotFound);
        let Some(at) = self.editor.note_reference(slot, index) else {
            return Err(missing);
        };
        // The entire definition goes with its reference, even if Word
        // has marked the reference itself as deleted.
        if at >= self.editor.main_story_cp_len() {
            return Err(missing);
        }
        if self
            .editor
            .decode_text_range(at, at + 1)
            .map_err(Error::Invalid)?
            != "\u{2}"
        {
            self.refuse_tracked(at, at + 1)?;
        }
        self.ensure_operation_capacity()?;
        let mut candidate = self.editor.clone();
        let mut work = Splices::default();
        candidate
            .remove_note_text(&mut work, slot, index, at)
            .map_err(anchored)?;
        self.adopt_stories(candidate, work, 0)
    }

    fn style_named(&self, name: &str, kind: StyleKind) -> Result<Option<u16>> {
        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        Ok(sheet
            .styles()
            .iter()
            .position(|style| {
                style.as_ref().is_some_and(|style| {
                    style.kind == kind && style.name.eq_ignore_ascii_case(name)
                })
            })
            .and_then(|index| u16::try_from(index).ok()))
    }
}
