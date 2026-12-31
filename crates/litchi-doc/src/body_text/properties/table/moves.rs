//! Relocate whole row marks with their text, formatting and field characters.

use super::{COMPLEX, Edit, Error, Refusal, Result, external, rows};
use crate::body_text::stories;
use crate::tracked_revision::{Splices, StoryText};
use crate::{CpRange, Row, StoryBlock, StoryBlockKind, Table};
use litchi_core::Position;

enum Transfer {
    MoveRow(u32),
    SwapRows,
    SwapParagraphs(CpRange),
    KeepParagraphMark,
    Blocks { separator: Option<u32> },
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
            Transfer::Blocks { separator: None },
        )
    }

    pub(crate) fn move_table(
        &mut self,
        table: &Table,
        before: Option<&StoryBlock>,
        after_previous: bool,
    ) -> Result<()> {
        let source = self.table_range(table)?;
        let at = self.block_start(before, after_previous)?;
        if at == source.start || at == source.end {
            return Ok(());
        }
        let separator = self.table_separator(at, source.len(), before)?;
        self.exchange_rows(
            source,
            CpRange { start: at, end: at },
            Transfer::Blocks { separator },
        )
    }

    fn block_start(&self, before: Option<&StoryBlock>, after_previous: bool) -> Result<u32> {
        let Some(block) = before else {
            return Ok(self.editor.main_story_cp_len());
        };
        let range = block.cp_range();
        if after_previous {
            // A section mark between two tables can belong to neither
            // listed block. Stay on the previous side of the break.
            let at = block.previous_end;
            if at < range.start
                && self
                    .editor
                    .after_section_breaks(at, range.start)
                    .map_err(Error::Invalid)?
                    == range.start
            {
                return Ok(at);
            }
            return Ok(range.start);
        }
        let at = self
            .editor
            .after_section_breaks(range.start, range.end)
            .map_err(Error::Invalid)?;
        // A standalone break before a table is a separate block.
        Ok(if at == range.end { range.start } else { at })
    }

    fn table_separator(
        &self,
        at: u32,
        length: u32,
        before: Option<&StoryBlock>,
    ) -> Result<Option<u32>> {
        // Adjacent rows would coalesce. Keep each table distinct and
        // leave a terminating ordinary paragraph at the story end.
        let separator = if before
            .is_none_or(|b| b.kind() == StoryBlockKind::Table && b.cp_range().start == at)
        {
            Some(at.checked_add(length).ok_or(COMPLEX)?)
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
        Ok(separator)
    }

    pub(crate) fn copy_body_block(
        &mut self,
        block: &StoryBlock,
        before: Option<&StoryBlock>,
        after_previous: bool,
    ) -> Result<()> {
        self.ensure_structural_capacity()?;
        if block.cp_range().end > self.editor.main_story_cp_len() {
            return Err(COMPLEX);
        }
        let mut source = block.cp_range();
        let at = self.block_start(before, after_previous)?;
        let gap = CpRange { start: at, end: at };
        let separator = if block.kind() == StoryBlockKind::Table {
            external::row_mark(&self.editor, source.end.checked_sub(1).ok_or(COMPLEX)?)?;
            self.table_separator(at, source.len(), before)?
        } else {
            source.start = self
                .editor
                .after_section_breaks(source.start, source.end)
                .map_err(Error::Invalid)?;
            if source.is_empty() {
                return Err(Error::Refused(Refusal::TransferDependency {
                    dependency: "section break",
                }));
            }
            if self
                .editor
                .main_units(source.end - 1, source.end)
                .map_err(Error::Invalid)?
                != [13]
            {
                return Err(Error::Refused(Refusal::StructuralContent));
            }
            None
        };
        self.check_row_content(source)?;
        self.check_row_content(gap)?;
        self.ensure_replacement_capacity(source.len() as usize)?;
        let editor = self.editor.table_candidate().map_err(Error::Invalid)?;
        let text = editor.capture_row(source).map_err(stories::anchored)?;
        self.splice_rows(editor, gap, &text, Some(source), separator)
    }

    pub(crate) fn swap_enclosed_paragraphs(
        &mut self,
        a: CpRange,
        b: CpRange,
        span: CpRange,
    ) -> Result<()> {
        self.exchange_rows(a, b, Transfer::SwapParagraphs(span))
    }

    pub(crate) fn transfer_paragraphs(&mut self, a: CpRange, b: Option<CpRange>) -> Result<()> {
        // A cut cannot leave the last section without a paragraph mark,
        // or cause two adjacent tables to coalesce.
        let previous = a.start.saturating_sub(1);
        let last = a.end == self.editor.main_story_cp_len();
        let keep = b.is_none_or(|r| r.is_empty())
            && (last
                && (a.start == 0
                    || self
                        .editor
                        .after_section_breaks(previous, a.start)
                        .map_err(Error::Invalid)?
                        == a.start)
                || a.start > 0
                    && self
                        .editor
                        .is_in_table_at_cp(previous)
                        .map_err(Error::Invalid)?
                    && (last
                        || self
                            .editor
                            .is_in_table_at_cp(a.end)
                            .map_err(Error::Invalid)?));
        if let Some(b) = b {
            return self.exchange_rows(
                a,
                b,
                if keep {
                    Transfer::KeepParagraphMark
                } else {
                    Transfer::Blocks { separator: None }
                },
            );
        }
        self.check_row_content(a)?;
        let editor = self.editor.table_candidate().map_err(Error::Invalid)?;
        let mark = if keep {
            editor
                .capture_row(CpRange {
                    start: a.end - 1,
                    end: a.end,
                })
                .map_err(stories::anchored)?
        } else {
            StoryText::default()
        };
        self.splice_rows(editor, a, &mark, None, None)
    }

    // An empty range denotes an insertion. Capture both sides in the
    // original coordinates, then splice from right to left in one editor.
    fn exchange_rows(&mut self, a: CpRange, b: CpRange, transfer: Transfer) -> Result<()> {
        let swap = match transfer {
            Transfer::SwapParagraphs(span) => Some(span),
            _ => None,
        };
        let separator = match transfer {
            Transfer::Blocks { separator } => separator,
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
        let added = left.len() as usize
            + right.len() as usize
            + usize::from(separator.is_some() || matches!(transfer, Transfer::KeepParagraphMark));
        self.ensure_replacement_capacity(added)?;
        let mut editor = self.editor.table_candidate().map_err(Error::Invalid)?;
        let mut capture = |range: CpRange, other: CpRange| -> Result<StoryText> {
            self.check_block(range, swap)?;
            if range.is_empty() {
                if matches!(transfer, Transfer::KeepParagraphMark) {
                    return editor
                        .capture_row(CpRange {
                            start: other.end - 1,
                            end: other.end,
                        })
                        .map_err(stories::anchored);
                }
                Ok(StoryText::default())
            } else {
                // Inserting the replacement must not extend a bookmark
                // ending at this row's first character.
                if !a.is_empty() && !b.is_empty() {
                    self.check_boundaries(
                        CpRange {
                            start: range.start,
                            end: range.start,
                        },
                        true,
                        swap,
                    )?;
                }
                let mut text = editor.capture_row(range).map_err(stories::anchored)?;
                let target = match transfer {
                    Transfer::MoveRow(mark) => mark,
                    Transfer::SwapRows => other.end - 1,
                    Transfer::Blocks { .. }
                    | Transfer::SwapParagraphs(_)
                    | Transfer::KeepParagraphMark => return Ok(text),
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
                .splice_block(&mut work, range, text)
                .map_err(stories::anchored)?;
            editor.pending_effects.attach(pending, range.start)?;
            if range.is_empty()
                && let Some(cp) = separator
            {
                editor
                    .separate_tables(&mut work, cp)
                    .map_err(stories::anchored)?;
            }
        }
        // The right-hand splice shifts once more when the left is replaced.
        let to_right = right.start - left.len()
            + last.len().map_err(Error::Invalid)?
            + u32::from(separator == Some(right.start));
        let to_left = left.start + u32::from(separator == Some(left.start));
        let spans = [(left, Some(to_right)), (right, Some(to_left))];
        let carried = editor
            .carry_anchors(&self.editor, &mut work, &spans, false, swap)
            .map_err(stories::anchored)?;
        self.ensure_replacement_capacity(added + carried)?;
        self.adopt_stories(editor, work, added + carried)
    }
}
