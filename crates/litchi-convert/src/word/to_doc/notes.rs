//! DOC note bodies and reference marks.

use super::{Category, Location, Reason, Result, Story, Writer, blocks_text};
use crate::word::model::{Inline, NoteKind};
use litchi_doc::writer::{CharacterFormatting, FootnoteEntry};

impl Writer<'_, '_, '_> {
    pub(super) fn note(
        &mut self,
        kind: NoteKind,
        index: usize,
        location: Location,
        at_end: bool,
        reference_cp: u32,
        (reference, end): (CharacterFormatting, CharacterFormatting),
    ) -> Result<()> {
        let note = match kind {
            NoteKind::Footnote => self.model.footnotes.get(index).cloned(),
            NoteKind::Endnote => self.model.endnotes.get(index).cloned(),
        };
        let Some(note) = note else {
            return Ok(());
        };
        let paragraphs = self.cell_paragraphs(&note.blocks, location)?;
        let mut mark = CharacterFormatting::default();
        let mut runs = Vec::new();
        let story = match kind {
            NoteKind::Footnote => Story::Footnote,
            NoteKind::Endnote => Story::Endnote,
        };
        for (paragraph_index, paragraph) in paragraphs.iter().enumerate() {
            if let Some(Inline::NoteMark { props, .. }) = paragraph
                .inlines
                .iter()
                .find(|item| matches!(item, Inline::NoteMark { .. }))
            {
                mark = self.character_formatting(paragraph.props.style, props, location)?;
            }
            let (paragraph_runs, _) = self.story_runs(paragraph, story, paragraph_index)?;
            runs.extend(paragraph_runs);
        }
        let text = blocks_text(&note.blocks);
        let number = u16::try_from(index + 1).unwrap_or(u16::MAX);
        let entry = FootnoteEntry::new(reference_cp, text, number).with_runs(runs);
        match kind {
            NoteKind::Footnote => self
                .builder
                .add_footnote_with_marks(entry, reference, mark, end),
            NoteKind::Endnote => self
                .builder
                .add_endnote_with_marks(entry, reference, mark, end),
        }
        self.cp += 1;
        self.recorder.converted(Category::FootnotesEndnotes, 1);
        if !at_end {
            self.loss_once(Category::FootnotesEndnotes, location, Reason::Approximated)?;
        }
        Ok(())
    }
}
