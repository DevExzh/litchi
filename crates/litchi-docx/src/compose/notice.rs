//! What [`read`](super::read) and [`write`](super::write) could not carry.

/// The content family a notice concerns.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Aspect {
    /// Plain text.
    Text,
    /// Run formatting.
    CharacterFormatting,
    /// Paragraph formatting.
    ParagraphFormatting,
    /// Footnote and endnote references.
    FootnotesEndnotes,
    /// List numbering.
    Numbering,
    /// Pictures.
    Images,
    /// Drawing shapes and text boxes.
    Shapes,
    /// Charts.
    Charts,
    /// SmartArt diagrams.
    Diagrams,
    /// Office Math equations.
    Equations,
    /// Embedded OLE objects.
    EmbeddedObjects,
    /// Content controls.
    ContentControls,
    /// Tracked changes.
    TrackedChanges,
    /// Macros.
    Macros,
    /// Document properties.
    Metadata,
    /// Section properties, including page numbering.
    Sections,
    /// Tables.
    Tables,
}

/// Whether the construct was approximated or left out.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Severity {
    /// Carried approximately.
    Degraded,
    /// Left out.
    Dropped,
}

/// Why a construct was not carried exactly.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Cause {
    /// The model or the package has no place for it.
    NotRepresentable,
    /// Not supported by this reader or writer.
    NotSupported,
    /// Carried with the nearest available value.
    Approximated,
    /// The source part or value could not be read.
    Unreadable,
    /// Only its text or content was kept.
    Flattened,
    /// Only its picture was kept.
    ReplacedByPicture,
    /// The model has no place for the formatting property `name`, which
    /// `count` places in the document use.
    Property {
        /// The property.
        name: &'static str,
        /// The number of places.
        count: u32,
    },
}

/// A story of a document.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum StoryKind {
    /// The main document.
    Main,
    /// A header.
    Header,
    /// A footer.
    Footer,
    /// A footnote.
    Footnote,
    /// An endnote.
    Endnote,
    /// A comment.
    Comment,
}

/// Where a notice applies.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Place {
    /// The document as a whole.
    Document,
    /// The section at the zero-based position in document order.
    Section { index: usize },
    /// The paragraph at `index` among the paragraphs of a story, counted in
    /// reading order.
    Paragraph {
        /// The story.
        story: StoryKind,
        /// The paragraph's position.
        index: usize,
    },
    /// A note definition referenced from a story, before any reordering.
    Note {
        /// Footnote or endnote.
        story: StoryKind,
        /// Zero-based index in that collection.
        index: usize,
    },
    /// The picture at `index` in [`Document::images`](super::Document::images).
    Image {
        /// The picture's index.
        index: usize,
    },
}

/// One construct that was not carried exactly.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Notice {
    /// The content family.
    pub aspect: Aspect,
    /// Approximated or left out.
    pub severity: Severity,
    /// Where.
    pub place: Place,
    /// Why.
    pub cause: Cause,
}

/// Collects notices.
#[derive(Debug, Default)]
pub(super) struct Recorder {
    pub(super) notices: Vec<Notice>,
}

impl Recorder {
    pub(super) fn degraded(
        &mut self,
        aspect: Aspect,
        place: Place,
        cause: Cause,
    ) -> crate::Result<()> {
        self.notices.push(Notice {
            aspect,
            severity: Severity::Degraded,
            place,
            cause,
        });
        Ok(())
    }

    pub(super) fn dropped(
        &mut self,
        aspect: Aspect,
        place: Place,
        cause: Cause,
    ) -> crate::Result<()> {
        self.notices.push(Notice {
            aspect,
            severity: Severity::Dropped,
            place,
            cause,
        });
        Ok(())
    }
}
