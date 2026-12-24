//! Check omitted columns and continuation markers against the enclosing grid.
use super::{Edit, ElementPath, ElementStep, Refusal, Result, invalid, not_found, refusal};
use crate::properties::{Cell, Merge, Row};

impl Edit {
    fn enclosing_table(&self, path: &ElementPath) -> Result<(crate::Table, usize)> {
        let (parent, ElementStep::Row(index)) = path.split_last().ok_or_else(not_found)? else {
            return Err(not_found());
        };
        let (located, scope) = self.element_with_scope(&parent, b"tbl")?;
        let xml = self.element_bytes(located)?;
        let len = u32::try_from(xml.len()).map_err(|_| invalid("table length overflow"))?;
        let table = crate::Table::from_arc_range_with_context(xml, 0, len, scope.into());
        Ok((table, index.get()))
    }

    pub(super) fn check_merge(&self, path: &ElementPath, cell: &Cell) -> Result<()> {
        let (row, ElementStep::Cell(col)) = path.split_last().ok_or_else(not_found)? else {
            return Err(not_found());
        };
        let (table, r) = self.enclosing_table(&row)?;
        if cell.horizontal_merge.is_some()
            && matches!(self.projected.conformance, super::Conformance::Strict)
        {
            return Err(refusal(Refusal::TransitionalValue));
        }
        if !table.regular_merges(Some((r, col.get(), cell)), None)? {
            return Err(refusal(Refusal::ComplexContent));
        }
        Ok(())
    }

    pub(super) fn check_row_grid(&self, path: &ElementPath, target: &Row) -> Result<()> {
        let (table, index) = self.enclosing_table(path)?;
        let grid = table
            .properties()?
            .grid
            .ok_or_else(|| refusal(Refusal::ComplexContent))?;
        let row = table.row(index)?.ok_or_else(not_found)?;
        let mut span =
            u64::from(target.grid_before.unwrap_or(0)) + u64::from(target.grid_after.unwrap_or(0));
        for cell in row.cells()?.iter() {
            let p = cell.properties()?;
            if p.invalid_properties().next().is_some()
                || p.vertical_merge.is_some()
                || p.horizontal_merge.is_some()
            {
                return Err(refusal(Refusal::ComplexContent));
            }
            span += u64::from(p.grid_span.unwrap_or(1));
        }
        if span != grid.len() as u64 {
            return Err(refusal(Refusal::InvalidPropertyValue));
        }
        Ok(())
    }
}

type GridVisit<'a> = dyn FnMut(usize, usize, &Row, &Cell) + 'a;

impl crate::Table {
    /// Whether merge markers can be replayed in row order on a rectangular grid.
    /// This requires one cell per column and a predecessor for every continuation.
    ///
    /// # Errors
    /// Returns a parsing error for unreadable table, row or cell properties.
    pub fn has_regular_merges(&self) -> crate::Result<bool> {
        self.regular_merges(None, None)
    }

    /// Visit direct properties during the same pass that checks merge
    /// continuity. Positions are zero-based. Use the visits only when the
    /// result is true, since an irregular grid stops the walk early.
    ///
    /// # Errors
    /// Returns a parsing error for unreadable table, row or cell properties.
    pub fn visit_regular_cells(
        &self,
        visit: &mut dyn FnMut(usize, usize, &Row, &Cell),
    ) -> crate::Result<bool> {
        self.regular_merges(None, Some(visit))
    }

    fn regular_merges(
        &self,
        change: Option<(usize, usize, &Cell)>,
        mut visit: Option<&mut GridVisit<'_>>,
    ) -> crate::Result<bool> {
        let Some(grid) = self.properties()?.grid else {
            return Ok(false);
        };
        let mut above = vec![false; grid.len()];
        for (r, row) in self.rows()?.iter().enumerate() {
            let props = row.properties()?;
            let cells = row.cells()?;
            if props.grid_before.unwrap_or(0) != 0
                || props.grid_after.unwrap_or(0) != 0
                || props.invalid_properties().next().is_some()
                || cells.len() != grid.len()
            {
                return Ok(false);
            }
            let mut left = false;
            for (c, cell) in cells.iter().enumerate() {
                let current = cell.properties()?;
                let p = match change {
                    Some((i, j, new)) if (r, c) == (i, j) => new,
                    _ => &current,
                };
                if p.invalid_properties().next().is_some()
                    || p.grid_span.unwrap_or(1) != 1
                    || p.horizontal_merge.is_some() && p.vertical_merge.is_some()
                    || p.horizontal_merge == Some(Merge::Continue) && !left
                    || p.vertical_merge == Some(Merge::Continue) && !above[c]
                {
                    return Ok(false);
                }
                if let Some(f) = &mut visit {
                    f(r, c, &props, p);
                }
                left = p.horizontal_merge.is_some();
                above[c] = p.vertical_merge.is_some();
            }
        }
        Ok(true)
    }
}
