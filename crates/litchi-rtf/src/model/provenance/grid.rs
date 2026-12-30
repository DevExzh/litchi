//! The character and paragraph states of outer cells. The text itself
//! stays in Cell. Paragraphs and runs share consecutive equal formats.

use super::{CellKey, TextProvenance};
use crate::{Formatting, Paragraph};

#[derive(Debug, Default, Clone)]
pub(crate) struct Grid {
    cells: Vec<u32>,
    pub(crate) edges: Vec<Edges>,
    cursor: Option<Cursor>,
    states: Vec<State>,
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
        if next.is_some()
            && self.join_at == Some(token)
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

/// State on either side of a cell range, including any groups that
/// close right after the mark. The indices refer to lexer tokens.
#[derive(Debug, Clone, Copy)]
pub(crate) struct Edges {
    pub(crate) first: u32,
    pub(crate) end: u32,
    pub(crate) before: u32,
    pub(crate) after: u32,
    pub(crate) open: u16,
}

#[derive(Debug, Clone, Copy)]
struct Cursor {
    token: u32,
    state: u32,
    depth: u16,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct State {
    layout: u32,
    character: u32,
    skip: i32,
    in_table: bool,
}

impl Grid {
    pub(crate) fn state(
        &mut self,
        layout: &Paragraph,
        fmt: &Formatting,
        skip: i32,
        in_table: bool,
    ) -> u32 {
        let state = State {
            layout: intern(&mut self.layouts, layout),
            character: intern(&mut self.characters, fmt),
            skip,
            in_table,
        };
        intern(&mut self.states, &state)
    }

    pub(crate) fn properties(&self, index: u32) -> Option<(&Paragraph, &Formatting, i32, bool)> {
        let state = self.states.get(index as usize)?;
        Some((
            self.layouts.get(state.layout as usize)?,
            self.character(state.character)?,
            state.skip,
            state.in_table,
        ))
    }

    pub(crate) fn start(&mut self, token: usize, depth: usize, state: u32) {
        self.cursor = Some(Cursor {
            token: token as u32,
            depth: depth as u16,
            state,
        });
    }

    pub(crate) fn has_start(&self) -> bool {
        self.cursor.is_some()
    }

    pub(crate) fn mark(&mut self, token: usize, depth: usize, state: u32) {
        let cursor = self.cursor.unwrap_or(Cursor {
            token: token as u32,
            state,
            depth: depth as u16,
        });
        self.edges.push(Edges {
            first: cursor.token,
            end: token as u32,
            before: cursor.state,
            after: state,
            open: (depth as u16).saturating_sub(cursor.depth),
        });
        self.start(token, depth, state);
    }

    pub(crate) fn ends_before(&self, pos: usize, depth: usize, empty: bool) -> bool {
        // Word can put row direction controls between the row mark
        // and the end of its group. Keep them with the preceding row.
        self.cursor
            .is_some_and(|c| c.token as usize + 1 == pos || (empty && depth < usize::from(c.depth)))
    }

    pub(crate) fn close(&mut self, pos: usize, depth: usize, state: u32) {
        if let Some(last) = self.edges.last_mut()
            && last.end as usize + 1 == pos
            && last.open > 0
        {
            last.open -= 1;
            last.after = state;
            last.end = pos as u32;
        }
        self.start(pos, depth, state);
    }
}
