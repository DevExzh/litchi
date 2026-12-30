//! Calc and Excel can store empty runs all the way to the grid boundary.
//! An insertion consumes just the part of the tail that would overflow.

use super::{Grid, Result, Splice, invalid, put, sf, tag_parts};
use sf::{RowRun, TABLE, is_element};

impl Grid<'_> {
    /// The run containing the last insertion is split by the caller, who
    /// clips its right fragment at the same exclusive bound.
    pub(super) fn reserve(
        &self,
        runs: &[RowRun],
        end: u32,
        at: u32,
        edits: &mut Vec<Splice>,
    ) -> Result<()> {
        if at > end {
            return invalid("the ODS insertion exceeds the grid. Insert before the last line");
        }
        for run in runs.iter().rev() {
            if run.first.saturating_add(run.repeat) <= end {
                break;
            }
            let s = &self.spans[run.span];
            let row = is_element(s, TABLE, "table-row");
            if !self.blank_tail(run.span, row)? {
                return invalid(
                    "the ODS insertion needs blank space at the sheet edge. Clear data or show hidden rows and columns there",
                );
            }
            if run.first < at {
                break;
            }
            let keep = end.saturating_sub(run.first);
            if keep == 0 {
                put(edits, s.start..s.end, String::new());
            } else {
                let key = if row {
                    "table:number-rows-repeated"
                } else {
                    "table:number-columns-repeated"
                };
                let tag = sf::set_attr(
                    &self.xml[s.start..s.tag_end],
                    key,
                    (keep > 1).then(|| keep.to_string()).as_deref(),
                )?;
                put(edits, s.start..s.tag_end, tag);
            }
        }
        Ok(())
    }

    fn blank_tail(&self, index: usize, row: bool) -> Result<bool> {
        let s = &self.spans[index];
        let column = is_element(s, TABLE, "table-column");
        if (row || column) && s.parent != Some(self.table)
            || !(row || column || is_element(s, TABLE, "table-cell"))
        {
            return Ok(false);
        }
        let (_, attrs, empty) = tag_parts(&self.xml[s.start..s.tag_end])?;
        if !attrs.iter().all(|(key, _)| {
            matches!(
                key.as_str(),
                "table:style-name"
                    | "table:default-cell-style-name"
                    | "table:number-rows-repeated"
                    | "table:number-columns-repeated"
            ) || key.starts_with("xmlns:")
        }) {
            return Ok(false);
        }
        if empty {
            return Ok(true);
        }
        let mut cursor = s.tag_end;
        if row {
            for cell in sf::cell_runs(self.xml, self.spans, index)? {
                let c = &self.spans[cell.span];
                if !self.xml[cursor..c.start].trim().is_empty()
                    || !self.blank_tail(cell.span, false)?
                {
                    return Ok(false);
                }
                cursor = c.end;
            }
        }
        Ok(self.xml[cursor..s.close_start].trim().is_empty())
    }
}
