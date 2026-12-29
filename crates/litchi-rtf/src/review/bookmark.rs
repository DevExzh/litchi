//! RTF bookmark support.
//!
//! Bookmarks are named locations in a document that can be referenced
//! by hyperlinks or cross-references.

use std::borrow::Cow;

/// A bookmark in an RTF document
#[derive(Debug, Clone)]
pub struct Bookmark<'a> {
    /// Bookmark name (unique identifier)
    pub name: Cow<'a, str>,
    /// UTF-8 byte offset in the document body text where the bookmark starts.
    pub position: usize,
    /// Body text covered by the bookmark.
    pub content: Cow<'a, str>,
    /// First table column covered by the bookmark, when specified.
    pub first_column: Option<i32>,
    /// Last table column covered by the bookmark, when specified.
    pub last_column: Option<i32>,
    /// Whether this is a public bookmark.
    pub is_public: bool,
}

impl<'a> Bookmark<'a> {
    /// Create a new bookmark
    #[inline]
    #[must_use]
    pub fn new(name: Cow<'a, str>) -> Self {
        Self {
            name,
            position: 0,
            content: Cow::Borrowed(""),
            first_column: None,
            last_column: None,
            is_public: false,
        }
    }

    /// Create a bookmark with content
    #[inline]
    #[must_use]
    pub fn with_content(name: Cow<'a, str>, content: Cow<'a, str>) -> Self {
        Self {
            name,
            position: 0,
            content,
            first_column: None,
            last_column: None,
            is_public: false,
        }
    }
}

/// Bookmark table for managing all bookmarks in a document
#[derive(Debug, Clone, Default)]
pub struct BookmarkTable<'a> {
    /// All bookmarks in the document
    bookmarks: Vec<Bookmark<'a>>,
    /// Offsets of the paired control words in the lexer view. Zero means no source marker.
    pub(crate) markers: Vec<(u32, u32)>,
}

impl<'a> BookmarkTable<'a> {
    /// Create a new bookmark table
    #[inline]
    #[must_use]
    pub fn new() -> Self {
        Self {
            bookmarks: Vec::new(),
            markers: Vec::new(),
        }
    }

    pub(crate) fn into_owned(self) -> BookmarkTable<'static> {
        BookmarkTable {
            markers: self.markers,
            bookmarks: self
                .bookmarks
                .into_iter()
                .map(|mark| Bookmark {
                    name: Cow::Owned(mark.name.into_owned()),
                    content: Cow::Owned(mark.content.into_owned()),
                    position: mark.position,
                    first_column: mark.first_column,
                    last_column: mark.last_column,
                    is_public: mark.is_public,
                })
                .collect(),
        }
    }

    /// Add a bookmark
    #[inline]
    pub fn add(&mut self, bookmark: Bookmark<'a>) {
        self.bookmarks.push(bookmark);
    }

    /// Get a bookmark by name
    #[must_use]
    pub fn get(&self, name: &str) -> Option<&Bookmark<'a>> {
        self.bookmarks.iter().find(|b| b.name.as_ref() == name)
    }

    /// Get all bookmarks
    #[inline]
    #[must_use]
    pub fn bookmarks(&self) -> &[Bookmark<'a>] {
        &self.bookmarks
    }

    /// Check if a bookmark exists
    #[inline]
    #[must_use]
    pub fn contains(&self, name: &str) -> bool {
        self.get(name).is_some()
    }
}

pub(crate) fn nested_target(code: &[u8]) -> Option<String> {
    local_target(std::str::from_utf8(code).ok()?).map(Cow::into_owned)
}

fn local_target(instruction: &str) -> Option<Cow<'_, str>> {
    use crate::field::ParsedFieldCode as Code;
    match crate::field::parse_field_code(instruction) {
        Code::Hyperlink(link) if link.external_target.is_none() => link.bookmark,
        Code::Reference(r) | Code::PageReference(r) | Code::NoteReference(r) => Some(r.bookmark),
        _ => None,
    }
}

impl crate::Package {
    /// Local bookmark operands of references and links, including nested instructions.
    pub fn bookmark_references(&self) -> impl Iterator<Item = Cow<'_, str>> {
        let nested = &self.model().text_provenance().nested_targets;
        self.fields()
            .iter()
            .filter_map(|f| local_target(&f.instruction))
            .chain(nested.iter().map(|s| Cow::Borrowed(s.as_str())))
    }
}
