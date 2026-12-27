//! DOC note bodies and reference marks.

use super::{Category, Location, Reason, Result, Story, Writer};
use crate::word::model::{Inline, NoteKind, RunProps};
use litchi_doc::writer::{CharacterFormatting, FootnoteEntry};
use std::sync::Arc;

#[derive(Clone, Copy)]
pub(super) enum Mark {
    Reference,
    Number,
    Paragraph,
}

/// Adjacent notes usually share all three formats. Keep one previous value
/// per role, so documents with many distinct styles need no lookup table.
pub(super) struct CachedMark {
    style: Option<usize>,
    direct: RunProps,
    format: Arc<CharacterFormatting>,
}

impl Writer<'_, '_, '_> {
    pub(super) fn note_format(
        &mut self,
        role: Mark,
        style: Option<usize>,
        direct: &RunProps,
        location: Location,
    ) -> Result<Arc<CharacterFormatting>> {
        if let Some(last) = &self.note_formats[role as usize]
            && last.style == style
            && last.direct == *direct
        {
            return Ok(Arc::clone(&last.format));
        }
        let props = self.cascade.run(style, direct);
        // Resolve potentially lossy properties on every occurrence so
        // the report still counts them individually.
        let reusable = props.revision.is_none()
            && props.border.is_none()
            && props.complex_script != Some(true)
            && props.special_vanish != Some(true);
        let mut format = self.resolved_character(props, location)?;
        if !matches!(role, Mark::Paragraph) {
            format.special = Some(true);
        }
        let format = Arc::new(format);
        if reusable {
            self.note_formats[role as usize] = Some(Box::new(CachedMark {
                style,
                direct: direct.clone(),
                format: Arc::clone(&format),
            }));
        }
        Ok(format)
    }

    pub(super) fn note(
        &mut self,
        kind: NoteKind,
        index: usize,
        location: Location,
        at_end: bool,
        reference_cp: u32,
        (reference, end): (Arc<CharacterFormatting>, Arc<CharacterFormatting>),
    ) -> Result<()> {
        let note = match kind {
            NoteKind::Footnote => self.model.footnotes.get(index),
            NoteKind::Endnote => self.model.endnotes.get(index),
        };
        let Some(note) = note else {
            return Ok(());
        };
        let paragraphs = self.cell_paragraphs(&note.blocks, location)?;
        let mut mark = None;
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
                mark =
                    Some(self.note_format(Mark::Number, paragraph.props.style, props, location)?);
            }
            let (paragraph_runs, _) = self.story_runs(paragraph, story, paragraph_index)?;
            runs.extend(paragraph_runs);
        }
        let mark = mark.unwrap_or_default();
        let number = u16::try_from(index + 1).unwrap_or(u16::MAX);
        let entry = FootnoteEntry::new(reference_cp, String::new(), number).with_runs(runs);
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
