//! Positional addressing of the native RTF stories behind unified nodes.
//!
//! The native owner keeps tables, header/footer stories, notes, comments,
//! fields, pictures, styles and lists in flat source-ordered collections.
//! These helpers map the unified ordinal axes onto them without building a
//! second document model.

use litchi_rtf::{HeaderFooter, HeaderFooterType, Note, Package};

use super::{
    Kind, Rtf,
    node::{Item, Node},
};
use litchi_core::Position;
use litchi_rtf::edit::{StoryId, StoryPlaces};
use std::sync::OnceLock;

/// The places of the headers, footers and notes, and each header and footer as
/// a document of its own, made on demand: only the runs, links and pictures of
/// a story need one.
pub(super) struct Documents {
    places: StoryPlaces,
    /// The headers and footers in source order.
    files: Vec<OnceLock<Option<Rtf>>>,
    notes: OnceLock<Vec<OnceLock<Option<Rtf>>>>,
}

impl Rtf {
    fn documents(&self) -> Option<&Documents> {
        if self.0.stories.get().is_none() {
            let package = &self.0.package;
            let sections = package.sections().iter();
            let count = sections.map(|s| s.headers_footers.len()).sum();
            let mut files = Vec::new();
            files.resize_with(count, OnceLock::new);
            let places = StoryPlaces::new(package).ok()?;
            _ = self.0.stories.set(Documents {
                places,
                files,
                notes: OnceLock::new(),
            });
        }
        self.0.stories.get()
    }

    /// The document of a header or footer, or nothing if it cannot stand on
    /// its own. A clone of the file keeps it.
    pub(super) fn story(&self, section: usize, story: usize) -> Option<&Rtf> {
        let sections = self.0.package.sections().iter().take(section);
        let earlier: usize = sections.map(|s| s.headers_footers.len()).sum();
        let file = self.documents()?.files.get(earlier + story)?;
        file.get_or_init(|| self.read_story(section, story))
            .as_ref()
    }

    /// The document of a header or footer, made anew. It is for reading only.
    pub(crate) fn read_story(&self, section: usize, story: usize) -> Option<Rtf> {
        let id = StoryId::HeaderFooter(section, story);
        let document = self.documents()?.places.view(id).ok()?;
        // The runs must belong to the paragraphs that the story shows.
        let package = self.package();
        let header = package
            .sections()
            .get(section)?
            .headers_footers
            .get(story)?;
        let mut paragraphs = document.body().paragraphs();
        for i in 0..header.paragraphs.len() {
            if paragraphs.next().map(|p| p.to_text()).unwrap_or_default()
                != package.header_paragraph_text(section, story, i)?
            {
                return None;
            }
        }
        Some(self.with_view(document))
    }

    /// The editable paragraph and table paths inside one note.
    pub(super) fn note_story(&self, index: usize) -> Option<&Rtf> {
        let docs = self.documents()?;
        let notes = docs.notes.get_or_init(|| {
            self.0
                .package
                .notes()
                .iter()
                .map(|_| OnceLock::new())
                .collect()
        });
        notes
            .get(index)?
            .get_or_init(|| {
                let doc = docs.places.view(StoryId::Note(index)).ok()?;
                Some(self.with_view(doc))
            })
            .as_ref()
    }

    /// The document of a note without the fonts, colors and styles of the
    /// file, which `blank` gives.
    pub(crate) fn plain_note(&self, index: usize, blank: &Package) -> Option<Package> {
        let places = &self.documents()?.places;
        places.isolate(StoryId::Note(index), Some(blank)).ok()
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

/// The kind with the same place on the pages: a reader shows only the last of
/// the headers for all pages and for odd pages.
pub(crate) const fn slot(kind: HeaderFooterType) -> HeaderFooterType {
    match kind {
        HeaderFooterType::HeaderRight => HeaderFooterType::Header,
        HeaderFooterType::FooterRight => HeaderFooterType::Footer,
        kind => kind,
    }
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

impl<'f> Node<'f> {
    /// Resolve both paths and child views against the same story as the edit.
    pub(super) fn content_document(&self, kind: Kind) -> Option<(&'f Rtf, usize)> {
        if kind == Kind::Table && self.doc.0.package.tables().is_empty() {
            return None;
        }
        let story = match self.item {
            Item::Story { section, story, .. }
                if StoryPlaces::has_table(self.doc.package(), section, story) =>
            {
                self.doc.story(section, story)?
            },
            Item::Note { index, .. } => self.doc.note_story(index)?,
            _ => return None,
        };
        let package = story.package();
        let count = if kind == Kind::Paragraph {
            package.paragraph_count()
        } else {
            package.tables().len()
        };
        Some((story, count))
    }

    pub(super) fn content_child(
        &self,
        story: &'f Rtf,
        kind: Kind,
        position: Position,
    ) -> Option<Self> {
        let package = story.package();
        let i = position.get();
        let item = if kind == Kind::Paragraph {
            Item::Paragraph(package.paragraph_at(i)?)
        } else {
            Item::Table {
                table: i,
                value: package.tables().get(i)?,
            }
        };
        Some(Node::under(story, &self.steps, kind, item, position))
    }
}

impl Node<'_> {
    pub(crate) fn content(&self) -> crate::Result<Option<crate::extract::Content>> {
        if let Item::Ole(index) = self.item {
            return super::ole::content(self.doc.package(), index);
        }
        let Item::Picture { value, .. } = self.item else {
            return Ok(None);
        };
        let kind = match value.image_type {
            litchi_rtf::ImageType::Dib => "dib",
            litchi_rtf::ImageType::Pict => "pict",
            _ => "",
        };
        crate::extract::Content::legacy_picture(value.data().to_vec(), None, kind).map(Some)
    }
}
