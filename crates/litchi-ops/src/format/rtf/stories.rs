//! Positional addressing of the native RTF stories behind unified nodes.
//!
//! The native owner keeps tables, header/footer stories, notes, comments,
//! fields, pictures, styles and lists in flat source-ordered collections.
//! These helpers map the unified ordinal axes onto them without building a
//! second document model.

use litchi_rtf::{HeaderFooter, HeaderFooterType, Note};

use super::Rtf;
use litchi_rtf::edit::{StoryId, StoryPlaces};
use std::sync::OnceLock;

/// Every header, footer and note as a document of its own, made on demand:
/// only the runs, links and pictures of a story need one.
#[derive(Clone)]
pub(super) struct Documents {
    places: StoryPlaces,
    /// The headers and footers in source order, then the notes.
    files: Vec<OnceLock<Option<Rtf>>>,
}

impl Rtf {
    /// The document of a story, or nothing if it cannot stand on its own.
    pub(crate) fn story(&self, id: StoryId) -> Option<&Rtf> {
        let package = &self.0.package;
        let sections = package.sections();
        let count = |end: usize| {
            let sections = sections.iter().take(end);
            sections.map(|s| s.headers_footers.len()).sum::<usize>()
        };
        if self.0.stories.get().is_none() {
            let files = vec![OnceLock::new(); count(usize::MAX) + package.notes().len()];
            let places = StoryPlaces::new(package).ok()?;
            _ = self.0.stories.set(Documents { places, files });
        }
        let documents = self.0.stories.get()?;
        let index = match id {
            StoryId::HeaderFooter(section, story) => count(section) + story,
            StoryId::Note(index) => count(usize::MAX) + index,
            StoryId::Comment(_) => return None,
        };
        let file = documents.files.get(index)?.get_or_init(|| {
            let document = documents.places.document(Some(id), None).ok()?;
            // The runs must belong to the paragraphs that the story shows.
            if let StoryId::HeaderFooter(section, story) = id {
                let story = sections.get(section)?.headers_footers.get(story)?;
                let paragraphs = document.body().paragraphs();
                if document.paragraph_count() < story.paragraphs.len()
                    || !paragraphs
                        .zip(&story.paragraphs)
                        .all(|(a, b)| a.to_text() == b.text)
                {
                    return None;
                }
            }
            Some(self.with_package(document))
        });
        file.as_ref()
    }
}

/// Whether a native header/footer kind is a header (`true`) or footer.
pub(crate) const fn is_header(kind: HeaderFooterType) -> bool {
    matches!(
        kind,
        HeaderFooterType::Header
            | HeaderFooterType::HeaderFirst
            | HeaderFooterType::HeaderLeft
            | HeaderFooterType::HeaderRight
    )
}

/// The unified `type` token of a native header/footer kind.
pub(crate) const fn story_type(kind: HeaderFooterType) -> &'static str {
    match kind {
        HeaderFooterType::Header | HeaderFooterType::Footer => "default",
        HeaderFooterType::HeaderFirst | HeaderFooterType::FooterFirst => "first",
        HeaderFooterType::HeaderLeft | HeaderFooterType::FooterLeft => "even",
        HeaderFooterType::HeaderRight | HeaderFooterType::FooterRight => "odd",
    }
}

/// One header or footer story with its native coordinates.
#[derive(Clone, Copy)]
pub(crate) struct StoryRef<'f> {
    pub(crate) section: usize,
    pub(crate) story: usize,
    pub(crate) value: &'f HeaderFooter<'f>,
}

/// The header (`headers == true`) or footer stories in document order.
pub(crate) fn header_footers(doc: &Rtf, headers: bool) -> impl Iterator<Item = StoryRef<'_>> {
    doc.0
        .package
        .sections()
        .iter()
        .enumerate()
        .flat_map(move |(section, value)| {
            value
                .headers_footers
                .iter()
                .enumerate()
                .filter(move |(_, story)| is_header(story.header_type) == headers)
                .map(move |(story, value)| StoryRef {
                    section,
                    story,
                    value,
                })
        })
}

/// One footnote or endnote with its native index and 1-based number.
#[derive(Clone, Copy)]
pub(crate) struct NoteRef<'f> {
    pub(crate) index: usize,
    pub(crate) number: usize,
    pub(crate) value: &'f Note<'f>,
}

/// The footnotes (`footnotes == true`) or endnotes in source order.
pub(crate) fn notes(doc: &Rtf, footnotes: bool) -> impl Iterator<Item = NoteRef<'_>> {
    doc.0
        .package
        .notes()
        .iter()
        .enumerate()
        .filter(move |(_, note)| note.is_footnote == footnotes)
        .enumerate()
        .map(|(ordinal, (index, value))| NoteRef {
            index,
            number: ordinal.saturating_add(1),
            value,
        })
}

/// Indices of main-story `HYPERLINK` fields anchored in `range`.
pub(crate) fn hyperlinks(
    doc: &Rtf,
    range: std::ops::RangeInclusive<usize>,
) -> impl Iterator<Item = usize> + '_ {
    hyperlinks_from(doc, range, 0)
}

pub(crate) fn hyperlinks_from(
    doc: &Rtf,
    range: std::ops::RangeInclusive<usize>,
    first: usize,
) -> impl Iterator<Item = usize> + '_ {
    doc.0
        .package
        .fields()
        .iter()
        .enumerate()
        .skip(first)
        .filter(move |(_, field)| {
            field.owner == litchi_rtf::field::FieldOwner::Body
                && field.field_type == litchi_rtf::field::FieldType::Hyperlink
                && range.contains(&field.position)
        })
        .map(|(index, _)| index)
}

/// Indices of main-story pictures anchored in `range`.
pub(crate) fn pictures(
    doc: &Rtf,
    range: std::ops::RangeInclusive<usize>,
) -> impl Iterator<Item = usize> + '_ {
    let package = &doc.0.package;
    package
        .inline_pictures_from(*range.start(), 0)
        .take_while(move |(_, offset)| *offset <= *range.end())
        .map(|(index, _)| index)
}

/// The body-text range a paragraph's inline objects may be anchored in: its
/// text plus the position of its terminating mark.
pub(crate) fn anchor_range(
    paragraph: litchi_rtf::text::Paragraph<'_>,
) -> std::ops::RangeInclusive<usize> {
    let range = paragraph.text_range();
    range.start..=range.end
}

/// The name of the stylesheet entry of `kind` with native handle `id`.
pub(crate) fn style_name(doc: &Rtf, kind: litchi_rtf::style::Kind, id: u16) -> Option<&str> {
    doc.0
        .package
        .styles()
        .iter()
        .find(|style| style.id == id && style.style_type == kind)
        .map(|style| style.name.as_ref())
}
