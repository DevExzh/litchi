//! The character and paragraph states of outer cells. The text itself
//! stays in Cell. Paragraphs and runs share consecutive equal formats.

use super::{CellKey, TextProvenance};
use crate::{Formatting, Paragraph, table::CellParagraphFormat};

#[derive(Debug, Default, Clone)]
pub(crate) struct Grid {
    cells: Vec<u32>,
    pub(crate) edges: Vec<Edges>,
    // A read snapshot has no edges. Its first edit fills this once,
    // including for no-ops and retries against the same snapshot.
    edit_index: std::sync::OnceLock<Box<Grid>>,
    cursor: Option<Cursor>,
    states: Vec<State>,
    paragraphs: Vec<Mark>,
    runs: Vec<Span>,
    characters: Vec<Formatting>,
    layouts: Vec<Paragraph>,
    summaries: Vec<CellParagraphFormat>,
    /// Parser position and value of the formats read last.
    pub(crate) last_character: Option<(usize, u32)>,
    pub(crate) last_layout: Option<(usize, u32)>,
    pub(crate) last_state: Option<(usize, u32)>,
    #[cfg(test)]
    layout_lookups: usize,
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
fn intern<T: Copy>(pool: &mut Vec<T>, value: &T, same: impl Fn(&T, &T) -> bool) -> u32 {
    if let Some(distance) = pool.iter().rev().take(4).position(|x| same(x, value)) {
        return (pool.len() - distance - 1) as u32;
    }
    let index = pool.len() as u32;
    pool.push(*value);
    index
}

// TabStops has fixed capacity. Comparing all its unused slots for each
// cell is costly. Match the stored stops and all other paragraph fields.
// The exhaustive pattern makes a new field a compile-time error.
fn same_layout(a: &Paragraph, b: &Paragraph) -> bool {
    macro_rules! compare {
        ($($field:ident),+) => {{
            let Paragraph { tab_stops, $($field),+ } = a;
            tab_stops.as_slice() == b.tab_stops.as_slice() $(&& *$field == b.$field)+
        }};
    }
    compare!(
        paragraph_style,
        paragraph_rsid,
        outline_level,
        direction,
        alignment,
        spacing,
        spacing_policy,
        indentation,
        logical_indentation,
        borders,
        shading,
        keep_together,
        keep_next,
        side_by_side,
        page_break_before,
        widow_control,
        no_line_numbering,
        no_auto_tab_indent,
        drop_cap,
        frame,
        line_breaking,
        list_override,
        list_level,
        legacy_numbering,
        revision
    )
}

impl Grid {
    pub(crate) fn has_edit_index(&self) -> bool {
        !self.edges.is_empty() || self.edit_index.get().is_some()
    }

    pub(crate) fn for_edit(
        &self,
        bytes: &[u8],
        mut options: crate::OpenOptions,
    ) -> crate::Result<&Self> {
        if !self.has_edit_index() {
            options.cell_edits = true;
            let mut model = crate::raw::Tree::parse_transport(bytes, options, None, None)?;
            if let Some(mut index) = model.text_provenance.grid.take() {
                // The original already owns the text spans and paragraph map.
                index.cells = Vec::new();
                index.runs = Vec::new();
                index.paragraphs = Vec::new();
                index.summaries = Vec::new();
                let _ = self.edit_index.set(index);
            }
        }
        Ok(self.edit_index.get().map_or(self, Box::as_ref))
    }

    pub(crate) fn run(
        &mut self,
        raw: &Formatting,
        start: usize,
        text: &[u8],
        token: usize,
        next: Option<usize>,
        known: Option<u32>,
        at: usize,
    ) {
        if text.is_empty() || text == b"\n" {
            return;
        }
        let end = (start + text.len()) as u32;
        let format = known.unwrap_or_else(|| intern(&mut self.characters, raw, PartialEq::eq));
        self.last_character = Some((at, format));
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

    fn layout(&mut self, raw: &Paragraph) -> u32 {
        #[cfg(test)]
        {
            self.layout_lookups += 1;
        }
        let id = intern(&mut self.layouts, raw, same_layout);
        if id as usize == self.summaries.len() {
            self.summaries.push(CellParagraphFormat::from(raw));
        }
        id
    }

    pub(crate) fn paragraph(
        &mut self,
        raw: &Paragraph,
        token: usize,
        known: Option<u32>,
    ) -> CellParagraphFormat {
        let layout = known.unwrap_or_else(|| self.layout(raw));
        self.last_layout = Some((token, layout));
        self.paragraphs.push(Mark {
            layout,
            end: self.runs.len() as u32,
        });
        self.join_at = None;
        self.summaries
            .get(layout as usize)
            .copied()
            .unwrap_or_else(|| CellParagraphFormat::from(raw))
    }

    pub(crate) fn finish(&mut self) {
        self.cells.push(self.paragraphs.len() as u32);
    }

    pub(crate) fn current_run(&self) -> usize {
        let first = self.paragraphs.last().map_or(0, |mark| mark.end as usize);
        self.runs.len().saturating_sub(first + 1)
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
        token: usize,
        known: [Option<u32>; 3],
    ) -> u32 {
        if let Some(state) = known[2] {
            self.last_state = Some((token, state));
            return state;
        }
        let layout = known[1].unwrap_or_else(|| self.layout(layout));
        let character =
            known[0].unwrap_or_else(|| intern(&mut self.characters, fmt, PartialEq::eq));
        self.last_layout = Some((token, layout));
        self.last_character = Some((token, character));
        let state = State {
            layout,
            character,
            skip,
            in_table,
        };
        let id = intern(&mut self.states, &state, PartialEq::eq);
        self.last_state = Some((token, id));
        id
    }

    pub(crate) fn properties(&self, index: u32) -> Option<(&Paragraph, &Formatting, i32, bool)> {
        if let Some(grid) = self.edit_index.get() {
            return grid.properties(index);
        }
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

#[test]
fn a_cell_and_its_final_paragraph_share_one_layout_lookup() {
    let rows = r"\trowd\cellx1000\cellx2000\pard\intbl\tx180 A\cell\pard\intbl\tx360 B\cell\row "
        .repeat(100);
    let package = crate::Package::from_bytes(format!(r"{{\rtf1{rows}}}").as_bytes()).unwrap();
    let grid = package.model().text_provenance().grid.as_ref().unwrap();
    assert_eq!(grid.cells.len(), 200);
    assert!(
        grid.layout_lookups <= 401,
        "{} lookups",
        grid.layout_lookups
    );
    let left = package.cell_paragraph(0, 0, 0, 0).unwrap();
    let right = package.cell_paragraph(0, 0, 1, 0).unwrap();
    assert_ne!(left.format().tab_stops(), right.format().tab_stops());
}

#[test]
fn literal_cell_text_reuses_formats_until_a_control_or_group_changes_them() {
    let row = r"\trowd\cellx1000\cellx2000\cellx3000\cellx4000\cellx5000\pard\intbl\b\qr A\cell B\cell {\b0 C}\cell D\cell\qc E\cell\row";
    let package = crate::Package::from_bytes(format!(r"{{\rtf1{row}}}").as_bytes()).unwrap();
    let grid = package.model().text_provenance().grid.as_ref().unwrap();
    assert!(
        grid.layout_lookups <= 4,
        "{} layout comparisons",
        grid.layout_lookups
    );
    for i in 0..5 {
        let p = package.cell_paragraph(0, 0, i, 0).unwrap();
        assert_eq!(p.run(0).unwrap().format().bold(), i != 2);
        assert_eq!(
            p.format().alignment(),
            if i == 4 {
                crate::Alignment::Center
            } else {
                crate::Alignment::Right
            }
        );
    }
}
#[test]
fn reads_skip_edit_boundaries_and_cell_edits_keep_them_on_the_next_snapshot() {
    use crate::{Package, edit::StoryPlaces};
    let original =
        Package::from_bytes(br"{\rtf1\trowd\cellx1000\cellx2000\pard\intbl A\cell B\cell\row}")
            .unwrap();
    assert_eq!(
        original
            .cell_paragraph(0, 0, 1, 0)
            .unwrap()
            .run(0)
            .unwrap()
            .text(),
        "B"
    );
    let grid = original.model().text_provenance().grid.as_ref().unwrap();
    assert!(grid.edges.is_empty() && grid.states.is_empty());
    let mut current = original.clone();
    for i in 0..24 {
        let places = StoryPlaces::for_cells(&current).unwrap();
        let old = current.model().text_provenance().grid.as_ref().unwrap();
        // Only the original read snapshot needs the extra parse. Every
        // edited candidate already has its boundaries when published.
        assert_eq!(old.edit_index.get().is_some(), i == 0);
        let value = if i % 2 == 0 { "X" } else { "A" };
        let content = format!(r"\pard {value}\par ");
        let doc = places.assemble(content.as_bytes(), None).unwrap();
        let next = current
            .edit()
            .commit_cell_document(&places, (0, 0, 0), &doc)
            .unwrap()
            .into_parts()
            .0;
        assert_eq!(next.open_options(), original.open_options());
        assert_eq!(next.cell_paragraph(0, 0, 0, 0).unwrap().text(), value);
        assert_eq!(next.cell_paragraph(0, 0, 1, 0).unwrap().text(), "B");
        assert_eq!(
            next.model()
                .text_provenance()
                .grid
                .as_ref()
                .unwrap()
                .edges
                .len(),
            2
        );
        current = next;
    }
    let first = grid.edit_index.get().unwrap();
    let _same = StoryPlaces::for_cells(&original).unwrap();
    assert!(std::ptr::eq(first, grid.edit_index.get().unwrap()));
}
