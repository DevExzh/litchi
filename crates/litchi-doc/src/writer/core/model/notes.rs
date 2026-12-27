//! The two citation marks of a note have independent character formatting.

use super::{Builder, CharacterFormatting, FootnoteEntry};

pub(in crate::writer::core) struct FormattedNote {
    pub entry: FootnoteEntry,
    pub reference: CharacterFormatting,
    pub mark: CharacterFormatting,
    pub paragraph_end: CharacterFormatting,
}

impl FormattedNote {
    fn new(
        entry: FootnoteEntry,
        mut reference: CharacterFormatting,
        mut mark: CharacterFormatting,
        paragraph_end: CharacterFormatting,
    ) -> Self {
        reference.special = Some(true);
        mark.special = Some(true);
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
            CharacterFormatting::default(),
            CharacterFormatting::default(),
            CharacterFormatting::default(),
        )
    }
}

impl Builder {
    /// Add a footnote with separate formatting for the main text reference, note number and host paragraph end.
    pub fn add_footnote_with_marks(
        &mut self,
        entry: FootnoteEntry,
        reference: CharacterFormatting,
        mark: CharacterFormatting,
        paragraph_end: CharacterFormatting,
    ) {
        self.footnotes
            .push(FormattedNote::new(entry, reference, mark, paragraph_end));
    }

    /// Add an endnote with separate formatting for the main text reference, note number and host paragraph end.
    pub fn add_endnote_with_marks(
        &mut self,
        entry: FootnoteEntry,
        reference: CharacterFormatting,
        mark: CharacterFormatting,
        paragraph_end: CharacterFormatting,
    ) {
        self.endnotes
            .push(FormattedNote::new(entry, reference, mark, paragraph_end));
    }
}
