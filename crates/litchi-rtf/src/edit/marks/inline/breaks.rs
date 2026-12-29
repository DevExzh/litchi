//! Explicit breaks in the main story. Only a line break consumes a byte
//! of the flattened text, so later objects move by the number of new lines.

use super::{Expected, InlineObject, InlinePlace, Package};

/// A hard break within an RTF paragraph.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum BreakKind {
    /// Start a new page.
    Page,
    /// Start a new column.
    Column,
    /// Continue the paragraph on the next line.
    Line,
}

impl BreakKind {
    /// Explicit breaks in document order and their UTF-8 text offsets.
    #[must_use]
    pub fn in_body(package: &Package) -> Vec<(usize, Self)> {
        use crate::BodyStoryEvent as Event;
        let doc = package.model();
        let mut breaks: Vec<_> = doc
            .body_story_events()
            .iter()
            .filter_map(|event| match event {
                Event::PageBreak(b) => Some((b.position, Self::Page)),
                Event::ColumnBreak(b) => Some((b.position, Self::Column)),
                _ => None,
            })
            .collect();
        let pages = breaks.len();
        breaks.extend(doc.body_boundaries().iter().filter_map(|b| {
            (b.kind == crate::text::Break::Line).then_some((b.position, Self::Line))
        }));
        if pages != 0 && pages < breaks.len() {
            breaks.sort_by_key(|b| b.0);
        }
        breaks
    }

    /// A scoped control with no effect on the surrounding formatting.
    #[must_use]
    pub fn object(self) -> InlineObject {
        let bytes: &[u8] = match self {
            Self::Page => br"{\page}",
            Self::Column => br"{\column}",
            Self::Line => br"{\line}",
        };
        InlineObject::new(bytes.to_vec(), Expected::Break(self))
    }
}

pub(super) fn same_text(old: &str, new: &str, items: &[(InlinePlace, InlineObject)]) -> bool {
    let mut rest = new;
    let mut start = 0;
    for (place, object) in items {
        let inserted = object.expected.inserted();
        if !inserted.is_empty() {
            let Some(before) = old.get(start..place.position) else {
                return false;
            };
            let Some(after) = rest
                .strip_prefix(before)
                .and_then(|s| s.strip_prefix(inserted))
            else {
                return false;
            };
            rest = after;
            start = place.position;
        }
    }
    old.get(start..) == Some(rest)
}
