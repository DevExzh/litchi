//! The two citation marks of a note have independent character formatting.

use crate::writer::footnotes::MarkFormat;

use super::{Builder, FootnoteEntry};

pub(in crate::writer::core) struct FormattedNote {
    pub entry: FootnoteEntry,
    pub reference: MarkFormat,
    pub mark: MarkFormat,
    pub paragraph_end: MarkFormat,
}

impl FormattedNote {
    fn new(
        entry: FootnoteEntry,
        reference: MarkFormat,
        mark: MarkFormat,
        paragraph_end: MarkFormat,
    ) -> Self {
        Self {
            entry,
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
            MarkFormat::default(),
            MarkFormat::default(),
            MarkFormat::default(),
        )
    }
}

impl Builder {
    /// Add a footnote with separate formatting for the main text reference, note number and host paragraph end.
    pub fn add_footnote_with_marks(
        &mut self,
        entry: FootnoteEntry,
        reference: MarkFormat,
        mark: MarkFormat,
        paragraph_end: MarkFormat,
    ) {
        self.footnotes
            .push(FormattedNote::new(entry, reference, mark, paragraph_end));
    }

    /// Add an endnote with separate formatting for the main text reference, note number and host paragraph end.
    pub fn add_endnote_with_marks(
        &mut self,
        entry: FootnoteEntry,
        reference: MarkFormat,
        mark: MarkFormat,
        paragraph_end: MarkFormat,
    ) {
        self.endnotes
            .push(FormattedNote::new(entry, reference, mark, paragraph_end));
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
