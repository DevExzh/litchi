//! Text provenance is needed only when searching or applying a match.
//! An uninterrupted UTF-8 string maps byte-for-byte. A character reference,
//! a whitespace sequence or an explicit control has its own source range.
use super::{Projection, Run, Scanner, Scene, xml_space};
use litchi_core::Result;
use std::ops::Range;

#[derive(Clone, Debug, Eq, PartialEq)]
pub(in crate::scene) struct Piece {
    pub(in crate::scene) source: Range<usize>,
    pub(in crate::scene) display: Range<usize>,
    pub(in crate::scene) literal: bool,
}

#[derive(Default)]
pub(super) struct Index {
    pub(super) pieces: Vec<Piece>,
    pub(super) pending: Option<usize>,
}

impl Index {
    // Only the next visible token commits a pending space to paragraph
    // text. Its source still belongs to the earlier piece.
    pub(super) fn flush(&mut self, text: &mut Projection) {
        if let Some(i) = self.pending.take() {
            text.flush();
            self.pieces[i].display.end = text.value.len();
        }
    }
}

impl Projection {
    pub(super) fn indexed(
        &mut self,
        run: &mut Self,
        raw: &str,
        source: Range<usize>,
        index: &mut Index,
    ) {
        let literal = raw.chars().all(xml_space);
        // Consecutive literal spaces and references can occupy a
        // single XML gap, including the bytes folded out of view.
        if literal
            && let Some(last) = index.pieces.last_mut()
            && last.literal
            && last.source.end == source.start
        {
            last.source.end = source.end;
            return;
        }
        if !literal {
            index.flush(self);
        }
        let start = self.value.len();
        self.push_pair(run, raw);
        if self.trailing_collapsible_space && index.pending.is_none() {
            index.pending = Some(index.pieces.len());
        }
        index.pieces.push(Piece {
            source,
            display: start..self.value.len(),
            literal,
        });
    }
}

impl Scanner<'_> {
    pub(super) fn literal(&mut self, raw: &str, start: usize) {
        // Keep stretches with a one-to-one byte mapping together. Only
        // split where collapsing or XML escaping can change that mapping.
        let mut begin = 0;
        for (i, c) in raw.char_indices() {
            if c == ' '
                && i > begin
                && raw
                    .as_bytes()
                    .get(i + 1)
                    .is_some_and(|b| !b.is_ascii_whitespace())
            {
                continue;
            }
            if xml_space(c) || c == '>' {
                if begin < i {
                    self.text(&raw[begin..i], start + begin, start + i);
                }
                self.text(&raw[i..i + 1], start + i, start + i + 1);
                begin = i + 1;
            }
        }
        if begin < raw.len() {
            self.text(&raw[begin..], start + begin, start + raw.len());
        }
    }
}

impl Scene {
    /// Scan an editable presentation, retaining the locations of visible text.
    ///
    /// # Errors
    /// Returns the same XML and resource errors as [Self::parse].
    pub fn parse_for_find(xml: &str) -> Result<Self> {
        super::read(xml, Some(Index::default()))
    }
    pub(in crate::scene) fn sources(&self, run: &Run) -> &[Piece] {
        let pieces = &self.inline;
        let start = pieces.partition_point(|p| p.source.start < run.content.start);
        let end = pieces.partition_point(|p| p.source.start < run.content.end);
        &pieces[start..end]
    }
    /// Ranges in paragraph text, in source order. The flag distinguishes
    /// literal XML whitespace from explicit controls.
    pub fn inline_pieces(&self, run: &Run) -> impl Iterator<Item = (Range<usize>, bool)> {
        self.sources(run)
            .iter()
            .map(|piece| (piece.display.clone(), piece.literal))
    }
}
