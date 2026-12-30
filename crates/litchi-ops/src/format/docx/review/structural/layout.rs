//! Word assigns vacated grid positions to the previous surviving cell,
//! or the first survivor for a deletion at the beginning of the row.
use super::{Edits, HashSet, Index, Result, unsupported};
use crate::format::docx::structure::tracked::change::{insert, word_attribute};

impl Index<'_> {
    pub(super) fn cell_prop(&self, cell: usize, name: &str) -> Option<usize> {
        self.child(cell, "tcPr").and_then(|p| self.child(p, name))
    }
    pub(super) fn span(&self, cell: usize) -> Result<usize> {
        self.cell_prop(cell, "gridSpan")
            .map_or(Ok(1), |p| self.count(p))
    }

    fn count(&self, p: usize) -> Result<usize> {
        self.attr(p, b"val")
            .and_then(|a| a.parse::<usize>().ok())
            .filter(|n| *n <= 4096)
            .ok_or_else(|| {
                unsupported("check the table's grid span in Word before reviewing this change")
            })
    }

    pub(super) fn set_span(&self, cell: usize, n: usize, edits: &mut Edits) -> Result<()> {
        if let Some(i) = self.cell_prop(cell, "gridSpan") {
            let item = &self.elements[i];
            let slot = word_attribute(self.xml, item.start, item.namespace(), b"val")?;
            edits.push((slot, n.to_string().into_bytes()));
            return Ok(());
        }
        let ns = self.elements[cell].namespace();
        let tag = format!(r#"<w:gridSpan xmlns:w="{ns}" w:val="{n}"/>"#);
        if let Some(props) = self.child(cell, "tcPr") {
            let owner = &self.elements[props];
            if owner.empty() {
                let mut out = Vec::new();
                insert(&self.xml[owner.range()], 0..0, tag.as_bytes(), &mut out)?;
                edits.push((owner.range(), out));
            } else {
                let at = self
                    .children(props)
                    .filter(|&i| matches!(self.elements[i].kind, "cnfStyle" | "tcW"))
                    .map(|i| self.elements[i].end)
                    .last()
                    .unwrap_or(owner.head);
                edits.push((at..at, tag.into_bytes()));
            }
        } else {
            let at = self.elements[cell].head;
            edits.push((
                at..at,
                format!(r#"<w:tcPr xmlns:w="{ns}">{tag}</w:tcPr>"#).into_bytes(),
            ));
        }
        Ok(())
    }

    pub(super) fn settle_cells(
        &self,
        table: usize,
        affected: &HashSet<usize>,
        gone: &HashSet<usize>,
        cells: &HashSet<usize>,
        edits: &mut Edits,
    ) -> Result<()> {
        let rows = || self.members(table, "tr").filter(|r| !gone.contains(r));
        // When every remaining row loses the same columns Word removes
        // those columns from the grid rather than spanning them.
        if rows().all(|r| affected.contains(&r))
            && let Some(grid) = self.child(table, "tblGrid")
        {
            let mut columns = None;
            for row in rows() {
                let mut drop_at = Vec::new();
                let mut col = 0;
                for cell in self.members(row, "tc") {
                    let span = self.span(cell)?;
                    if cells.contains(&cell) {
                        drop_at.push(col..col + span);
                    }
                    col += span;
                }
                if columns.as_ref().is_some_and(|old| *old != drop_at) {
                    columns = None;
                    break;
                }
                columns = Some(drop_at);
            }
            if let Some(columns) = columns {
                for (n, i) in self
                    .children(grid)
                    .filter(|i| self.elements[*i].kind == "gridCol")
                    .enumerate()
                {
                    if columns
                        .get(columns.partition_point(|r| r.end <= n))
                        .is_some_and(|r| r.contains(&n))
                    {
                        edits.push((self.elements[i].range(), Vec::new()));
                    }
                }
                return Ok(());
            }
        }
        let width = self.child(table, "tblGrid").map_or(0, |grid| {
            self.children(grid)
                .filter(|&i| self.elements[i].kind == "gridCol")
                .count()
        });
        for row in rows().filter(|i| affected.contains(i)) {
            // A legacy insertion beyond the declared grid did not vacate
            // a grid position. Do not create another column by spanning it.
            let mut occupied = 0;
            for cell in self.members(row, "tc") {
                occupied += self.span(cell)?;
            }
            if width != 0 && occupied > width {
                continue;
            }
            let mut prior = None;
            let mut extra = 0;
            for cell in self.members(row, "tc") {
                if cells.contains(&cell) {
                    extra += self.span(cell)?;
                } else if let Some(prev) = prior.replace(cell)
                    && extra != 0
                {
                    self.set_span(prev, self.span(prev)? + extra, edits)?;
                    extra = 0;
                }
            }
            if let Some(prev) = prior
                && extra != 0
            {
                self.set_span(prev, self.span(prev)? + extra, edits)?;
            }
        }
        Ok(())
    }
}
