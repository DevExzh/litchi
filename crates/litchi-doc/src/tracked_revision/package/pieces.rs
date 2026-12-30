//! Intersect file-ordered formatting runs with the pieces of the logical text.

use super::{RawPiece, Result, corrupted};
use std::borrow::Cow;

pub(super) struct Pieces<'a> {
    pieces: Cow<'a, [RawPiece]>,
    previous: Option<u32>,
    first: usize,
}

impl<'a> Pieces<'a> {
    pub(super) fn new(pieces: &'a [RawPiece]) -> Self {
        Self {
            pieces: Cow::Borrowed(pieces),
            previous: None,
            first: 0,
        }
    }

    pub(super) fn covering(
        &mut self,
        start: u32,
        end: u32,
    ) -> Result<impl Iterator<Item = &RawPiece>> {
        match self.previous {
            None => {
                // No work for an unmarked document. After a fast save the
                // stored pieces may no longer follow logical text order.
                for p in self.pieces.iter() {
                    (p.end - p.start)
                        .checked_mul(if p.unicode { 2 } else { 1 })
                        .and_then(|len| p.fc.checked_add(len))
                        .ok_or_else(|| corrupted("piece FC overflow"))?;
                }
                if !self.pieces.is_sorted_by_key(|p| p.fc) {
                    self.pieces.to_mut().sort_unstable_by_key(|p| p.fc);
                }
            },
            // Paragraph formatting starts its own pass after character runs.
            Some(previous) if start < previous => self.first = 0,
            _ => {},
        }
        self.previous = Some(start);
        // Different revisions can cover the same run. Leave intersecting
        // pieces in place until the next run actually passes their end.
        while let Some(p) = self.pieces.get(self.first) {
            if p.fc + (p.end - p.start) * if p.unicode { 2 } else { 1 } > start {
                break;
            }
            self.first += 1;
        }
        Ok(self.pieces[self.first..]
            .iter()
            .take_while(move |p| p.fc < end))
    }
}
