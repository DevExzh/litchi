//! A merge is a span on its first cell and a covered cell at each other
//! coordinate. Inserting through it needs both changes in the same splice plan.

use super::{Action, Change, Grid, MAX_COLUMNS, MAX_ROWS, Result, invalid, set_attr, sf};
use sf::invalid_error;
use std::collections::BTreeMap;

const HEIGHT: &str = "table:number-rows-spanned";
const WIDTH: &str = "table:number-columns-spanned";

/// For each distinct inserted line, the intervals it crosses on the other axis.
#[derive(Default)]
pub(super) struct Covered(Vec<(u32, u32, u32)>);

impl Covered {
    pub(super) fn sort(&mut self) -> Result<()> {
        self.0.sort_unstable();
        if self
            .0
            .windows(2)
            .any(|w| w[0].0 == w[1].0 && w[0].2 > w[1].1)
        {
            return invalid("overlapping ODS merges. Unmerge the cells first");
        }
        Ok(())
    }

    pub(super) fn column(&self, row: &sf::RowRun) -> Result<bool> {
        let i = self.0.partition_point(|&(_, _, end)| end <= row.first);
        let Some(&(_, start, end)) = self.0.get(i) else {
            return Ok(false);
        };
        let last = row.first.saturating_add(row.repeat);
        if start >= last {
            return Ok(false);
        }
        if start > row.first || end < last {
            return invalid("a merge splits a repeated ODS row. Unmerge the cells first");
        }
        Ok(true)
    }

    pub(super) fn row(&self, at: u32, blank: String) -> Result<String> {
        let i = self.0.partition_point(|&(n, ..)| n < at);
        let mut cells = String::new();
        let mut next = 0;
        for &(_, start, end) in self.0[i..].iter().take_while(|&&(n, ..)| n == at) {
            for (count, kind) in [
                (start - next, "table-cell"),
                (end - start, "covered-table-cell"),
            ] {
                if count > 0 {
                    cells.push_str(&format!(
                        r#"<table:{kind} table:number-columns-repeated="{count}"/>"#
                    ));
                }
            }
            next = end;
        }
        if cells.is_empty() {
            return Ok(blank);
        }
        if !matches!(
            blank.split_once('>'),
            Some((_, "<table:table-cell/></table:table-row>"))
        ) {
            return invalid("insert a blank row through an ODS merge before adding values");
        }
        Ok(blank.replacen("<table:table-cell/>", &cells, 1))
    }
}

impl Grid<'_> {
    pub(super) fn merge(
        &self,
        index: usize,
        rows: bool,
        change: Change<'_>,
        positions: &mut Option<BTreeMap<usize, (u32, u32)>>,
        inserts: &mut super::Inserts,
    ) -> Result<Option<String>> {
        let span = &self.spans[index];
        let count = |key| sf::repeat_of(self.xml, self.spans, index, key);
        let (axis, other, limit) = if rows {
            (HEIGHT, WIDTH, MAX_ROWS)
        } else {
            (WIDTH, HEIGHT, MAX_COLUMNS)
        };
        let length = count(axis)?;
        if length == 1 {
            return Ok(None);
        }
        let (r, c) = self.cell_position(index, positions)?;
        let (first, start) = if rows { (r, c) } else { (c, r) };
        let last = first.saturating_add(length - 1);
        let split = || invalid_error("the edit would split an ODS merge. Unmerge the cells first");
        let (low, high) = change.range(first, last).ok_or_else(split)?;
        if high >= limit || last >= limit {
            return invalid("ODS merge would exceed the grid. Unmerge the cells first");
        }
        let new = high - low + 1;
        let removed =
            matches!(change, Change::Line { action: Action::Remove(at), .. } if at == first);
        let moving = matches!(
            change,
            Change::Line {
                action: Action::Move { .. },
                ..
            }
        );
        // A moved anchor could cover unrelated data at the destination.
        if !removed && (change.range(first, first) != Some((low, low)) || moving && new > length) {
            return Err(split());
        }
        if removed || moving && new < length {
            let row = span.parent.ok_or_else(split)?;
            let height = sf::repeat_of(self.xml, self.spans, row, "table:number-rows-repeated")?;
            let cols = count("table:number-columns-repeated")?;
            let (along, across) = if rows { (height, cols) } else { (cols, height) };
            let width = count(other)?;
            if along != 1 || across > 1 && width != 1 {
                return Err(split());
            }
            let end = start
                .checked_add(width.max(across))
                .filter(|&n| n <= if rows { MAX_COLUMNS } else { MAX_ROWS })
                .ok_or_else(split)?;
            inserts.uncover.record(start, end, last + 1);
            if removed {
                return Ok(None);
            }
        }
        if new == length {
            return Ok(None);
        }
        let tag = &self.xml[span.start..span.tag_end];
        let width = count(other)?;
        if new == 1 && width == 1 {
            return Ok(Some(set_attr(&set_attr(tag, axis, None)?, other, None)?));
        }
        if new > length {
            let row = span.parent.ok_or_else(split)?;
            let repeats = sf::repeat_of(self.xml, self.spans, row, "table:number-rows-repeated")?;
            if count("table:number-columns-repeated")? != 1 || repeats != 1 {
                return invalid("an ODS merge anchor repeats. Unmerge the cells first");
            }
            let end = start
                .checked_add(width)
                .filter(|&n| n <= if rows { MAX_COLUMNS } else { MAX_ROWS })
                .ok_or_else(split)?;
            let cuts = match change {
                Change::Line {
                    action: Action::Insert(ref at),
                    ..
                } => std::slice::from_ref(at),
                Change::InsertRows(at) => {
                    &at[at.partition_point(|&n| n <= first)..at.partition_point(|&n| n <= last)]
                },
                _ => return Err(split()),
            };
            for cut in cuts.chunk_by(|a, b| a == b) {
                if inserts.covered.0.len()
                    >= crate::worksheet::validation::MAX_CONTENT_XML_BYTES
                        / "<table:covered-table-cell/>".len()
                {
                    return invalid("inserted ODS merge cells exceed the content limit");
                }
                inserts.covered.0.push((cut[0], start, end));
            }
        }
        Ok(Some(super::database::replace(tag, axis, &new.to_string())?))
    }
}
