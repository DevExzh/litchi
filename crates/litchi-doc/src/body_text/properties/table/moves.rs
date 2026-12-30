//! Relocate whole row marks with their text, formatting and field characters.

use super::{COMPLEX, Edit, Error, Refusal, Result, external, rows};
use crate::body_text::stories;
use crate::tracked_revision::{Splices, StorySlot, StoryText};
use crate::{CpRange, Row, StoryBlock, StoryBlockKind, Table};
use litchi_core::Position;

enum Transfer {
    MoveRow(u32),
    SwapRows,
    Tables { separator: Option<u32> },
}

impl Edit {
    pub(crate) fn move_table_row(&mut self, row: &Row, table: &Table, gap: Position) -> Result<()> {
        let source = self.row_range(row)?;
        if table
            .iter_rows()
            .as_slice()
            .get(gap.get())
            .and_then(Row::cp_range)
            == Some(source)
        {
            return Ok(());
        }
        let (template, at) = self.row_insertion(table, gap)?;
        if at == source.end {
            return Ok(());
        }
        rows::check_merge(row)?;
        let mark = template.cp_range().ok_or(COMPLEX)?.end - 1;
        self.exchange_rows(
            source,
            CpRange { start: at, end: at },
            Transfer::MoveRow(mark),
        )
    }

    pub(crate) fn swap_table_rows(&mut self, a: &Row, b: &Row) -> Result<()> {
        let (left, right) = (self.row_range(a)?, self.row_range(b)?);
        if left != right {
            rows::check_merge(a)?;
            rows::check_merge(b)?;
        }
        self.exchange_rows(left, right, Transfer::SwapRows)
    }

    fn table_range(&self, table: &Table) -> Result<CpRange> {
        let rows = table.iter_rows().as_slice();
        let first = self.row_range(rows.first().ok_or(COMPLEX)?)?;
        let last = self.row_range(rows.last().ok_or(COMPLEX)?)?;
        let range = first.cover(last);
        if Some(range) != table.cp_range() {
            return Err(Error::Refused(Refusal::NestedTable));
        }
        Ok(range)
    }

    pub(crate) fn swap_tables(&mut self, a: &Table, b: &Table) -> Result<()> {
        self.exchange_rows(
            self.table_range(a)?,
            self.table_range(b)?,
            Transfer::Tables { separator: None },
        )
    }

    pub(crate) fn move_table(&mut self, table: &Table, before: Option<&StoryBlock>) -> Result<()> {
        let source = self.table_range(table)?;
        let end = self.editor.main_story_cp_len();
        let at = before.map_or(end, |block| block.cp_range().start);
        if at == source.start || at == source.end {
            return Ok(());
        }
        // Adjacent rows would coalesce. Keep each table distinct and
        // leave a terminating ordinary paragraph at the story end.
        let separator = if before.is_none_or(|b| b.kind() == StoryBlockKind::Table) {
            Some(at.checked_add(source.len()).ok_or(COMPLEX)?)
        } else if at > 0
            && self
                .editor
                .table_depth_at_mark(at - 1)
                .map_err(Error::Invalid)?
                != 0
        {
            Some(at)
        } else {
            None
        };
        self.exchange_rows(
            source,
            CpRange { start: at, end: at },
            Transfer::Tables { separator },
        )
    }

    // An empty range denotes an insertion. Capture both sides in the
    // original coordinates, then splice from right to left in one editor.
    fn exchange_rows(&mut self, a: CpRange, b: CpRange, transfer: Transfer) -> Result<()> {
        let separator = match transfer {
            Transfer::Tables { separator } => separator,
            _ => None,
        };
        if a == b {
            return Ok(());
        }
        let (left, right) = (a.min(b), a.max(b));
        if left.end > right.start {
            return Err(COMPLEX);
        }
        for (target, incoming) in [(a, b), (b, a)] {
            let next = if incoming.is_empty() {
                target.end
            } else {
                incoming.start
            };
            if self
                .editor
                .exposes_nested_table(target.start, next)
                .map_err(Error::Invalid)?
            {
                return Err(Error::Refused(Refusal::NestedTable));
            }
        }
        self.ensure_structural_capacity()?;
        let added = left.len() as usize + right.len() as usize + usize::from(separator.is_some());
        self.ensure_replacement_capacity(added)?;
        let mut editor = self.editor.table_candidate().map_err(Error::Invalid)?;
        let mut capture = |range: CpRange, other: CpRange| -> Result<StoryText> {
            self.check_row_content(range)?;
            if range.is_empty() {
                Ok(StoryText::default())
            } else {
                // Inserting the replacement must not extend a bookmark
                // ending at this row's first character.
                if !a.is_empty() && !b.is_empty() {
                    self.check_row_boundaries(CpRange {
                        start: range.start,
                        end: range.start,
                    })?;
                }
                let mut text = editor.capture_row(range).map_err(stories::anchored)?;
                let target = match transfer {
                    Transfer::MoveRow(mark) => mark,
                    Transfer::SwapRows => other.end - 1,
                    Transfer::Tables { .. } => return Ok(text),
                };
                external::place_row(&mut editor, &mut text, range.end - 1, target)?;
                Ok(text)
            }
        };
        let first = capture(left, right)?;
        let last = capture(right, left)?;
        let effects = editor.pending_effects.detach(left);
        let other = editor.pending_effects.detach(right);
        let mut work = Splices::default();
        for (range, text, pending) in [(right, &first, effects), (left, &last, other)] {
            editor
                .splice_story(
                    &mut work,
                    StorySlot::Main,
                    0,
                    (range.start, range.end),
                    text,
                )
                .map_err(stories::anchored)?;
            editor.pending_effects.attach(pending, range.start)?;
            if range.is_empty()
                && let Some(cp) = separator
            {
                let mut paragraph = StoryText::default();
                paragraph.paragraph(&[], &[0, 0]).map_err(Error::Invalid)?;
                editor
                    .splice_story(&mut work, StorySlot::Main, 0, (cp, cp), &paragraph)
                    .map_err(stories::anchored)?;
            }
        }
        self.adopt_stories(editor, work, added)
    }
}
