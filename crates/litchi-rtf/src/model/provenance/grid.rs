//! The character and paragraph states of outer cells. The text itself
//! stays in Cell. Paragraphs and runs share consecutive equal formats.

use super::{CellKey, TextProvenance};
use crate::{Formatting, Paragraph};

#[derive(Debug, Default, Clone)]
pub(crate) struct Grid {
    cells: Vec<u32>,
    paragraphs: Vec<Mark>,
    runs: Vec<Span>,
    characters: Vec<Formatting>,
    layouts: Vec<Paragraph>,
    join_at: Option<usize>,
}

#[derive(Debug, Clone, Copy)]
struct Mark {
    layout: u32,
    end: u32,
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct Span {
    pub(crate) start: u32,
    pub(crate) end: u32,
    pub(crate) format: u32,
}

// Cell bytes and the token count are bounded by the parser's source limits.
// Reuse alternating formats too, as in rows with a bold first column.
fn intern<T: Copy + Eq>(pool: &mut Vec<T>, value: &T) -> u32 {
    if let Some(distance) = pool.iter().rev().take(4).position(|x| x == value) {
        return (pool.len() - distance - 1) as u32;
    }
    let index = pool.len() as u32;
    pool.push(*value);
    index
}

impl Grid {
    pub(crate) fn run(
        &mut self,
        raw: &Formatting,
        start: usize,
        text: &[u8],
        token: usize,
        next: Option<usize>,
    ) {
        if text.is_empty() || text == b"\n" {
            return;
        }
        let end = (start + text.len()) as u32;
        let format = intern(&mut self.characters, raw);
        if self.join_at == Some(token)
            && let Some(span) = self.runs.last_mut()
            && span.end as usize == start
            && span.format == format
        {
            span.end = end;
        } else {
            self.runs.push(Span {
                start: start as u32,
                end,
                format,
            });
        }
        self.join_at = next;
    }

    pub(crate) fn paragraph(&mut self, raw: &Paragraph) {
        self.paragraphs.push(Mark {
            layout: intern(&mut self.layouts, raw),
            end: self.runs.len() as u32,
        });
        self.join_at = None;
    }

    pub(crate) fn finish(&mut self) {
        self.cells.push(self.paragraphs.len() as u32);
    }

    pub(crate) fn character(&self, index: u32) -> Option<&Formatting> {
        self.characters.get(index as usize)
    }
}

impl TextProvenance {
    pub(crate) fn grid_mut(&mut self) -> &mut Grid {
        self.grid.get_or_insert_with(Default::default)
    }

    pub(crate) fn cell_ordinal(&self, key: CellKey) -> Option<usize> {
        self.cells.binary_search_by_key(&key, |x| x.0).ok()
    }

    pub(crate) fn cell_paragraph(&self, key: CellKey, p: usize) -> Option<(&Paragraph, &[Span])> {
        let g = self.grid.as_deref()?;
        let c = self.cell_ordinal(key)?;
        let start = c
            .checked_sub(1)
            .and_then(|i| g.cells.get(i))
            .copied()
            .unwrap_or(0);
        let i = (start as usize).checked_add(p)?;
        if i >= *g.cells.get(c)? as usize {
            return None;
        }
        let mark = g.paragraphs.get(i)?;
        let first = i
            .checked_sub(1)
            .and_then(|n| g.paragraphs.get(n))
            .map_or(0, |m| m.end);
        Some((
            g.layouts.get(mark.layout as usize)?,
            g.runs.get(first as usize..mark.end as usize)?,
        ))
    }
}
