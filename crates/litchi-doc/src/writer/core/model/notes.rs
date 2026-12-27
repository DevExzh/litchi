//! The two citation marks of a note have independent character formatting.

use std::sync::Arc;

use super::{Builder, CharacterFormatting, FootnoteEntry};

pub(in crate::writer::core) struct FormattedNote {
    pub entry: FootnoteEntry,
    pub reference: Arc<CharacterFormatting>,
    pub mark: Arc<CharacterFormatting>,
    pub paragraph_end: Arc<CharacterFormatting>,
}

impl FormattedNote {
    fn new(
        entry: FootnoteEntry,
        mut reference: Arc<CharacterFormatting>,
        mut mark: Arc<CharacterFormatting>,
        paragraph_end: Arc<CharacterFormatting>,
    ) -> Self {
        for format in [&mut reference, &mut mark] {
            if format.special != Some(true) {
                Arc::make_mut(format).special = Some(true);
            }
        }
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
        Self::new(entry, Arc::default(), Arc::default(), Arc::default())
    }
}

impl Builder {
    /// Add a footnote with separate formatting for the main text reference, note number and host paragraph end.
    pub fn add_footnote_with_marks(
        &mut self,
        entry: FootnoteEntry,
        reference: Arc<CharacterFormatting>,
        mark: Arc<CharacterFormatting>,
        paragraph_end: Arc<CharacterFormatting>,
    ) {
        self.footnotes
            .push(FormattedNote::new(entry, reference, mark, paragraph_end));
    }

    /// Add an endnote with separate formatting for the main text reference, note number and host paragraph end.
    pub fn add_endnote_with_marks(
        &mut self,
        entry: FootnoteEntry,
        reference: Arc<CharacterFormatting>,
        mark: Arc<CharacterFormatting>,
        paragraph_end: Arc<CharacterFormatting>,
    ) {
        self.endnotes
            .push(FormattedNote::new(entry, reference, mark, paragraph_end));
    }
}
