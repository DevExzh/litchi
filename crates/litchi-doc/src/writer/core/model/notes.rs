//! The two citation marks of a note have independent character formatting.

use crate::writer::footnotes::{MarkFormat, Reference, ReferenceId};

use super::{Builder, FootnoteEntry, ParagraphFormatting, WriteError};
use crate::writer::Picture;

/// Plain one-paragraph notes need no separate layout.
#[derive(Default)]
pub(in crate::writer::core) struct NoteLayout {
    pub paragraphs: Box<[(usize, ParagraphFormatting)]>,
    pub pictures: Vec<(usize, u32, Picture)>,
}

pub(in crate::writer::core) struct FormattedNote {
    pub entry: FootnoteEntry,
    pub layout: Option<Box<NoteLayout>>,
    pub reference: Option<MarkFormat>,
    pub mark: MarkFormat,
    pub paragraph_end: MarkFormat,
}

impl FormattedNote {
    fn new(
        entry: FootnoteEntry,
        paragraphs: Vec<(usize, ParagraphFormatting)>,
        reference: Option<MarkFormat>,
        mark: MarkFormat,
        paragraph_end: MarkFormat,
    ) -> Self {
        Self {
            entry,
            layout: (!paragraphs.is_empty()).then(|| {
                Box::new(NoteLayout {
                    paragraphs: paragraphs.into_boxed_slice(),
                    pictures: Vec::new(),
                })
            }),
            reference,
            mark,
            paragraph_end,
        }
    }
}

impl From<FootnoteEntry> for FormattedNote {
    fn from(entry: FootnoteEntry) -> Self {
        Self::new(
            entry,
            Vec::new(),
            None,
            MarkFormat::default(),
            MarkFormat::default(),
        )
    }
}

impl Builder {
    /// Bind a note's inline picture to its marker run in source order.
    #[doc(hidden)]
    pub fn note_picture(
        &mut self,
        Reference(id): Reference,
        run: usize,
        picture: Picture,
    ) -> Result<(), WriteError> {
        let shape = self.allocate_shape_id()?;
        let note = match id {
            ReferenceId::Footnote(index) => self.footnotes.get_mut(index),
            ReferenceId::Endnote(index) => self.endnotes.get_mut(index),
            _ => None,
        };
        let Some(note) = note else {
            return Err(WriteError::InvalidData(
                "missing DOC note for picture".into(),
            ));
        };
        let layout = note.layout.get_or_insert_with(Default::default);
        if !note
            .entry
            .runs
            .get(run)
            .is_some_and(|(text, _)| text == "\u{1}")
            || layout
                .pictures
                .last()
                .is_some_and(|&(last, ..)| last >= run)
        {
            return Err(WriteError::InvalidData(
                "invalid DOC note picture run".into(),
            ));
        }
        layout.pictures.push((run, shape, picture));
        Ok(())
    }

    /// Append a text paragraph with one trailing citation without allocating
    /// a second character formatting for the mark.
    pub fn add_note_host(
        &mut self,
        text: &str,
        run: super::CharacterFormatting,
        paragraph: ParagraphFormatting,
        reference: Reference,
    ) -> Result<(), super::WriteError> {
        self.add_paragraph_with_format(text, run, paragraph)?;
        if let Some(host) = self.paragraphs.last_mut() {
            host.references = vec![(host.runs.len(), reference)];
        }
        Ok(())
    }

    /// Add a footnote with separate formatting for the main text reference, note number and host paragraph end.
    /// Each paragraph specifies its exclusive end in the run list and its formatting.
    /// An empty list gives a single default paragraph. Place the returned
    /// reference in the host paragraph instead of supplying a character position.
    pub fn add_footnote_with_marks(
        &mut self,
        entry: FootnoteEntry,
        paragraphs: Vec<(usize, ParagraphFormatting)>,
        reference: MarkFormat,
        mark: MarkFormat,
        paragraph_end: MarkFormat,
    ) -> Reference {
        let index = self.footnotes.len();
        self.footnotes.push(FormattedNote::new(
            entry,
            paragraphs,
            Some(reference),
            mark,
            paragraph_end,
        ));
        Reference(ReferenceId::Footnote(index))
    }

    /// Add an endnote with separate formatting for the main text reference, note number and host paragraph end.
    /// Each paragraph specifies its exclusive end in the run list and its formatting.
    /// An empty list gives a single default paragraph. Place the returned
    /// reference in the host paragraph instead of supplying a character position.
    pub fn add_endnote_with_marks(
        &mut self,
        entry: FootnoteEntry,
        paragraphs: Vec<(usize, ParagraphFormatting)>,
        reference: MarkFormat,
        mark: MarkFormat,
        paragraph_end: MarkFormat,
    ) -> Reference {
        let index = self.endnotes.len();
        self.endnotes.push(FormattedNote::new(
            entry,
            paragraphs,
            Some(reference),
            mark,
            paragraph_end,
        ));
        Reference(ReferenceId::Endnote(index))
    }
}

impl MarkFormat {
    pub(in crate::writer::core) fn encode(
        &self,
        special: bool,
        fonts: &mut crate::writer::font_table::FontTableBuilder,
    ) -> Result<Vec<u8>, super::WriteError> {
        let empty;
        let format = if let Some(base) = &self.base {
            base.as_ref()
        } else {
            empty = super::CharacterFormatting::default();
            &empty
        };
        super::super::codec::build_mark_chpx(format, self, special, fonts)
    }
}
