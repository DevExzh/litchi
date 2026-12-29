//! Numbering from direct children of office:styles. A section's local
//! settings have a different scope and are never document defaults.
use super::defaults::opening;
use crate::body::xml::{self, Ns, Prefixes};

/// Numbering of automatically labelled footnotes or endnotes.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
#[non_exhaustive]
pub struct NoteNumbering {
    /// ODF number format character.
    pub format: Option<char>,
    /// One-based initial label. Writer stores an offset from one.
    pub start: Option<u16>,
}

#[derive(Default, Debug)]
pub(crate) struct Notes<'a> {
    pub(crate) tags: [&'a str; 2],
    pub(crate) values: [NoteNumbering; 2],
    pub(crate) restarts: bool,
    pub(crate) ambiguous: [bool; 2],
}

impl<'a> Notes<'a> {
    pub(super) fn read(xml: &'a str, offsets: &[usize], p: &Prefixes) -> Self {
        let mut notes = Self::default();
        for &at in offsets {
            let Some(tag) = opening(xml, at) else {
                continue;
            };
            let Some(p) = p.scoped(tag) else {
                notes.ambiguous = [true; 2];
                continue;
            };
            if !p.element(tag, Ns::Text, "notes-configuration") {
                continue;
            }
            let attr = |ns, key| xml::attribute(tag, &p, ns, key);
            let i = match attr(Ns::Text, "note-class").as_deref() {
                Some("footnote") => 0,
                Some("endnote") => 1,
                _ => continue,
            };
            notes.ambiguous[i] |= !notes.tags[i].is_empty();
            notes.tags[i] = tag;
            // Writer ignores the offset when numbering restarts on each page.
            let scope = attr(Ns::Text, "start-numbering-at");
            if i == 0 {
                notes.restarts = scope.as_deref().is_some_and(|s| s != "document");
            }
            notes.values[i] = NoteNumbering {
                start: attr(Ns::Text, "start-value")
                    .and_then(|s| s.parse::<u16>().ok()?.checked_add(1))
                    .filter(|&n| i == 1 || n == 1 || scope.as_deref() == Some("document")),
                format: attr(Ns::Style, "num-format").and_then(|s| s.parse().ok()),
            };
        }
        notes
    }
}
