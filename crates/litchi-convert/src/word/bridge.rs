//! Between the converter's report and the leaf composition model: image
//! kinds, notices and converted counts.

use litchi_docx::compose::{self, Aspect, Cause, Notice, Place, Severity, StoryKind};

use crate::error::Result;
use crate::report::{Category, ImageKind, Location, Reason, Recorder, Story};
use crate::word::model::{Block, Document, Inline};

/// The report's image kind of a model image kind.
pub(crate) const fn report_kind(kind: compose::ImageKind) -> ImageKind {
    match kind {
        compose::ImageKind::Png => ImageKind::Png,
        compose::ImageKind::Jpeg => ImageKind::Jpeg,
        compose::ImageKind::Gif => ImageKind::Gif,
        compose::ImageKind::Bmp => ImageKind::Bmp,
        compose::ImageKind::Tiff => ImageKind::Tiff,
        compose::ImageKind::Emf => ImageKind::Emf,
        compose::ImageKind::Wmf => ImageKind::Wmf,
        compose::ImageKind::Pict => ImageKind::Pict,
        compose::ImageKind::Svg => ImageKind::Svg,
        _ => ImageKind::Other,
    }
}

/// The model image kind of a report image kind.
pub(crate) const fn model_kind(kind: ImageKind) -> compose::ImageKind {
    match kind {
        ImageKind::Png => compose::ImageKind::Png,
        ImageKind::Jpeg => compose::ImageKind::Jpeg,
        ImageKind::Gif => compose::ImageKind::Gif,
        ImageKind::Bmp => compose::ImageKind::Bmp,
        ImageKind::Tiff => compose::ImageKind::Tiff,
        ImageKind::Emf => compose::ImageKind::Emf,
        ImageKind::Wmf => compose::ImageKind::Wmf,
        ImageKind::Pict => compose::ImageKind::Pict,
        ImageKind::Svg => compose::ImageKind::Svg,
        _ => compose::ImageKind::Other,
    }
}

const fn story(kind: StoryKind) -> Story {
    match kind {
        StoryKind::Header => Story::Header,
        StoryKind::Footer => Story::Footer,
        StoryKind::Footnote => Story::Footnote,
        StoryKind::Endnote => Story::Endnote,
        StoryKind::Comment => Story::Comment,
        _ => Story::Main,
    }
}

/// Records the leaf's notices as findings.
pub(crate) fn record(notices: &[Notice], recorder: &mut Recorder<'_>) -> Result<()> {
    for notice in notices {
        let category = match notice.aspect {
            Aspect::Text => Category::Text,
            Aspect::CharacterFormatting => Category::CharacterFormatting,
            Aspect::ParagraphFormatting => Category::ParagraphFormatting,
            Aspect::Numbering => Category::Numbering,
            Aspect::Images => Category::Images,
            Aspect::Shapes => Category::Shapes,
            Aspect::Charts => Category::Charts,
            Aspect::Diagrams => Category::Diagrams,
            Aspect::Equations => Category::Equations,
            Aspect::EmbeddedObjects => Category::EmbeddedObjects,
            Aspect::ContentControls => Category::ContentControls,
            Aspect::TrackedChanges => Category::TrackedChanges,
            Aspect::Macros => Category::Macros,
            Aspect::Metadata => Category::Metadata,
            Aspect::Sections => Category::Sections,
            _ => Category::Other,
        };
        let location = match notice.place {
            Place::Paragraph { story: kind, index } => Location::Paragraph {
                story: story(kind),
                index,
            },
            Place::Image { index } => Location::Image { index },
            Place::Section { index } => Location::Section { index },
            _ => Location::Document,
        };
        let reason = match notice.cause {
            Cause::NotRepresentable => Reason::NotRepresentable,
            Cause::Approximated => Reason::Approximated,
            Cause::Unreadable => Reason::UnreadableSource,
            Cause::Flattened => Reason::FlattenedToText,
            Cause::ReplacedByPicture => Reason::ReplacedByPicture,
            _ => Reason::NotYetSupported,
        };
        match notice.severity {
            Severity::Degraded => recorder.degraded(category, location, reason)?,
            Severity::Dropped => recorder.dropped(category, location, reason)?,
        }
    }
    Ok(())
}

/// Counts the constructs of `document` as converted.
pub(crate) fn count(document: &Document, recorder: &mut Recorder<'_>) {
    fn walk(blocks: &[Block], recorder: &mut Recorder<'_>) {
        for block in blocks {
            match block {
                Block::Paragraph(paragraph) => {
                    recorder.converted(Category::ParagraphFormatting, 1);
                    for inline in &paragraph.inlines {
                        let category = match inline {
                            Inline::Text { .. } => Category::CharacterFormatting,
                            Inline::FieldBegin(_) => Category::Fields,
                            Inline::BookmarkStart { .. } => Category::Bookmarks,
                            Inline::Picture(_) => Category::Images,
                            Inline::Equation { .. } => Category::Equations,
                            Inline::TextBox { .. } => Category::Shapes,
                            _ => continue,
                        };
                        recorder.converted(category, 1);
                    }
                },
                Block::Table(table) => {
                    recorder.converted(Category::Tables, 1);
                    for row in &table.rows {
                        for cell in &row.cells {
                            walk(&cell.blocks, recorder);
                        }
                    }
                },
            }
        }
    }
    walk(&document.body, recorder);
    recorder.converted(Category::Styles, document.styles.len() as u64);
    recorder.converted(
        Category::Numbering,
        document.numbering.definitions.len() as u64,
    );
    recorder.converted(Category::Sections, document.sections.len() as u64);
    recorder.converted(
        Category::FootnotesEndnotes,
        (document.footnotes.len() + document.endnotes.len()) as u64,
    );
    recorder.converted(Category::Comments, document.comments.len() as u64);
}
