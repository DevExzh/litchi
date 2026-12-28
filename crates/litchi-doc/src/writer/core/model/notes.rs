//! The two citation marks of a note have independent character formatting.

use crate::writer::footnotes::{MarkFormat, Reference, ReferenceId};

use super::{Builder, FootnoteEntry, ParagraphFormatting};

pub(in crate::writer::core) struct FormattedNote {
    pub entry: FootnoteEntry,
    pub paragraphs: Box<[(usize, ParagraphFormatting)]>,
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
            paragraphs: paragraphs.into_boxed_slice(),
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
