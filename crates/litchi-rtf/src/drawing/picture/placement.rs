//! Inline pictures outside the body, recorded only for conversion.
use crate::{Picture, math::Story};

/// The owner of a picture in a separate text story.
#[doc(hidden)]
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub enum Owner {
    /// A header, footer or note with its own fields and equations.
    Text(Story),
    /// Only a root shape in the main stream has a body shape index.
    TextBox(Option<usize>),
    /// Zero-based index in the annotation collection.
    Comment(usize),
}

/// The UTF-8 text offset and preceding zero-width events at an inline picture.
#[doc(hidden)]
#[derive(Debug, Clone)]
pub struct Placement {
    /// Story whose visible text supplies the position.
    pub owner: Owner,
    /// Byte offset in the story's UTF-8 text, excluding field results.
    pub position: usize,
    /// Number of preceding local story events, including fields and breaks.
    pub before: usize,
    /// Number of preceding native equations across the source document.
    pub equations: usize,
    /// Selected rendition, or none if neither group could be decoded.
    pub picture: Option<Picture<'static>>,
}

#[derive(Debug, Clone, Default)]
pub(crate) struct Placements {
    pub(crate) stories: Vec<Placement>,
    pub(crate) cells: Vec<(usize, usize, usize, u8)>,
    pub(crate) shape_end: Option<usize>,
    pub(crate) truncated: bool,
}

impl crate::read::OpenOptions {
    /// Retain inline pictures in separate stories for conversion.
    #[doc(hidden)]
    pub const fn with_story_pictures(mut self) -> Self {
        self.story_pictures = true;
        self
    }
}

impl crate::Package {
    /// Inline pictures in separate stories, in source order.
    #[doc(hidden)]
    #[must_use]
    pub fn story_pictures(&self) -> &[Placement] {
        self.raw()
            .text_provenance()
            .placements
            .as_deref()
            .map_or(&[], |p| &p.stories)
    }

    /// Whether the picture limit left additional story pictures undecoded.
    #[doc(hidden)]
    #[must_use]
    pub fn story_pictures_truncated(&self) -> bool {
        self.raw()
            .text_provenance()
            .placements
            .as_deref()
            .is_some_and(|p| p.truncated)
    }

    /// Number of preceding local events and source equations at a cell picture.
    #[doc(hidden)]
    #[must_use]
    pub fn cell_picture_order(&self, index: usize) -> Option<(usize, usize)> {
        let cells = &self.raw().text_provenance().placements.as_deref()?.cells;
        let slot = cells.binary_search_by_key(&index, |e| e.0).ok()?;
        let &(_, before, equations, _) = cells.get(slot)?;
        Some((before, equations))
    }
}
