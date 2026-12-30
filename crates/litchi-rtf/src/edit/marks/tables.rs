//! Locate resource tables and their references without editing Word's ANSI copy.

use super::{Group, Source, Token};
use std::ops::Range;

impl Source<'_> {
    /// A root table may instead be the direct child of the Unicode
    /// branch. Never select the fallback or a copy in an opaque destination.
    pub(super) fn root_table(&self, word: &[u8]) -> Option<&Group> {
        let mut alternate = false;
        let mut fallback = false;
        let mut unicode = false;
        for group in &self.groups {
            match group.depth {
                1 if group.word == word => return Some(group),
                1 => {
                    alternate = group.word == b"upr";
                    fallback = alternate;
                },
                2 => {
                    unicode = alternate && !fallback && group.word == b"ud";
                    fallback = false;
                },
                3 if unicode && group.word == word => return Some(group),
                _ => {},
            }
        }
        None
    }

    pub(super) fn scoped_text<'a>(&'a self, parent: &'a Group) -> impl Iterator<Item = &'a Group> {
        let start = self.groups.partition_point(|g| g.open <= parent.open);
        self.groups
            .iter()
            .skip(start)
            .take_while(|g| g.open < parent.close)
            .filter(|g| {
                g.depth == parent.depth + 1
                    && crate::parser::unicode_text_group(&self.tokens, g.open)
            })
    }

    /// Removal checks use the same branch as the reader. Otherwise the
    /// fallback list ID looks like a reference, and the fallback style
    /// selector looks like a body paragraph to detach.
    pub(super) fn active_tokens(
        &self,
    ) -> impl Iterator<Item = (usize, (&Token<'_>, &Range<usize>))> {
        let mut fallbacks = self
            .groups
            .windows(2)
            .filter_map(|pair| match pair {
                [parent, first]
                    if parent.depth == 1 && parent.word == b"upr" && first.depth == 2 =>
                {
                    Some(first.open..=first.close)
                },
                _ => None,
            })
            .peekable();
        self.tokens
            .iter()
            .zip(&self.spans)
            .enumerate()
            .filter(move |(i, _)| {
                if fallbacks.peek().is_some_and(|r| r.end() < i) {
                    fallbacks.next();
                }
                fallbacks.peek().is_none_or(|r| !r.contains(i))
            })
    }
}
