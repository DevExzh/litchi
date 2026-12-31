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

// Each kind of owner finishes in index order, including nested results.
// Append to the corresponding sorted vector without sorting the document.
type Entries = Vec<(DeletionStory, Vec<DeletedRun>)>;

#[derive(Clone, Debug, Default)]
pub(crate) struct Stories(Option<Box<[Entries; 4]>>);

impl Stories {
    fn index(owner: DeletionStory) -> usize {
        match owner {
            DeletionStory::Field(_) => 0,
            DeletionStory::HeaderFooter(..) => 1,
            DeletionStory::Note(_) => 2,
            DeletionStory::Comment(_) => 3,
        }
    }

    pub(crate) fn is_empty(&self) -> bool {
        self.0.is_none()
    }

    pub(crate) fn insert(&mut self, owner: DeletionStory, runs: Vec<DeletedRun>) {
        let all = self.0.get_or_insert_with(Default::default);
        if let Some(entries) = all.get_mut(Self::index(owner)) {
            entries.push((owner, runs));
        }
    }

    fn get(&self, owner: DeletionStory) -> Option<&[DeletedRun]> {
        let entries = self.0.as_ref()?.get(Self::index(owner))?;
        let i = entries.binary_search_by_key(&owner, |r| r.0).ok()?;
        Some(&entries.get(i)?.1)
    }
}

/// A tracked deletion anchored in the current text of a secondary story.
#[derive(Debug, Clone)]
pub struct DeletedRun {
    /// UTF-8 byte offset in the visible story text.
    pub position: usize,
    /// Number of preceding events, distinguishing adjacent fields at the same offset.
    pub preceding_events: usize,
    /// Number of equations read before this run, including in other stories.
    #[doc(hidden)]
    pub preceding_equations: usize,
    /// Number of inline story pictures read before this run.
    #[doc(hidden)]
    pub preceding_pictures: usize,
    /// Index in the revision author table, if supplied.
    pub author: Option<i32>,
    /// Packed RTF date and time.
    pub date: Option<i32>,
    /// Deleted characters, omitted from ordinary reads.
    pub text: String,
    pub(crate) format: crate::model::provenance::LinkFormat,
}

impl DeletedRun {
    /// Retained font, size, colour, bold, italic and underline of the deleted text.
    #[must_use]
    pub fn formatting(&self) -> Option<crate::Formatting> {
        // A plain deletion inherits the same defaults as adjacent text.
        if self.format == Default::default() {
            return None;
        }
        let plain = crate::Formatting::default();
        Some(crate::Formatting {
            font_ref: self.format.font.unwrap_or(plain.font_ref),
            color_ref: self.format.color.unwrap_or(plain.color_ref),
            font_size: self.format.size.unwrap_or(plain.font_size),
            bold: self.format.bold.unwrap_or_default(),
            italic: self.format.italic.unwrap_or_default(),
            underline: self.format.underline.unwrap_or(plain.underline),
            ..plain
        })
    }
}

impl crate::Package {
    /// Insertion markers on secondary stories which retain current text only.
    #[must_use]
    pub fn flattened_story_insertions(&self) -> u32 {
        self.model().text_provenance().story_insertions
    }

    /// Whether a field or secondary story has tracked deletions.
    #[must_use]
    pub fn has_story_deletions(&self) -> bool {
        let source = self.model().text_provenance();
        !source.deletions.is_empty()
            || source.deleted_drawing_text
            || source.removed_field
            || source.removed_note
            || source.removed_comment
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
            .get(story)
            .unwrap_or_default()
    }
}
