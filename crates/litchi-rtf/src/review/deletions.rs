//! Tracked text removed from secondary stories.

/// Owner of deleted text in the retained RTF model. Indices are zero based.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub enum DeletionStory {
    /// A field result, by field index.
    Field(usize),
    /// A header or footer, by section and index within its headers and footers.
    HeaderFooter(usize, usize),
    /// A footnote or endnote, by index in the combined note collection.
    Note(usize),
    /// A comment, by annotation index.
    Comment(usize),
}

/// A tracked deletion anchored in the current text of a secondary story.
#[derive(Debug, Clone)]
pub struct DeletedRun {
    /// UTF-8 byte offset in the visible story text.
    pub position: usize,
    /// Number of preceding events, distinguishing adjacent fields at the same offset.
    pub preceding_events: usize,
    /// Index in the revision author table, if supplied.
    pub author: Option<i32>,
    /// Packed RTF date and time.
    pub date: Option<i32>,
    /// Deleted characters, omitted from ordinary reads.
    pub text: String,
}

impl crate::Package {
    /// Whether a field or secondary story has tracked deletions.
    #[must_use]
    pub fn has_story_deletions(&self) -> bool {
        let source = self.model().text_provenance();
        !source.deletions.is_empty() || source.deleted_drawing_text
    }

    /// Whether converting the plain text of a text box omits revision history.
    #[must_use]
    pub fn has_deleted_drawing_text(&self) -> bool {
        self.model().text_provenance().deleted_drawing_text
    }

    /// Deleted runs in source order for this field result, note, comment, header or footer.
    #[must_use]
    pub fn story_deletions(&self, story: DeletionStory) -> &[DeletedRun] {
        self.model()
            .text_provenance()
            .deletions
            .get(&story)
            .map_or(&[], Vec::as_slice)
    }
}
