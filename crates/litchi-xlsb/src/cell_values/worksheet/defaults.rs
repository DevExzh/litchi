//! Sparse XF defaults collected during the existing worksheet metadata scan.
use super::{Draft, Reference, Result, StyleIndex, binary};

#[derive(Debug, Default, Clone)]
pub(super) struct Defaults {
    rows: Vec<(u32, u32)>,
    columns: Vec<(u32, u32, u32)>,
}

impl Defaults {
    pub(super) fn column(&mut self, data: &[u8]) -> Result<()> {
        if data.len() == 18 {
            let style = binary::read_u32_le_at(data, 12)?;
            if style != 0 {
                let first = binary::read_u32_le_at(data, 0)?;
                let last = binary::read_u32_le_at(data, 4)?;
                self.columns.push((first, last, style));
            }
        }
        Ok(())
    }

    pub(super) fn row(&mut self, row: u32, data: &[u8]) -> Result<()> {
        // Only fGhostDirty makes the row XF effective.
        if data.get(11).is_some_and(|flags| flags & 0x40 != 0) {
            self.rows.push((row, binary::read_u32_le_at(data, 4)?));
        }
        Ok(())
    }
}

impl Draft {
    /// Excel uses the row XF before the column XF for a new cell.
    pub(crate) fn inherited_style(&mut self, at: Reference) -> Result<StyleIndex> {
        let Defaults { rows, columns } = &self.source_metadata()?.defaults;
        let xf = match rows.binary_search_by_key(&at.row(), |&(row, _)| row) {
            Ok(index) => rows[index].1,
            Err(_) => columns
                .get(columns.partition_point(|&(_, last, _)| last < at.column()))
                .filter(|&&(first, _, _)| first <= at.column())
                .map_or(0, |&(_, _, style)| style),
        };
        StyleIndex::new(xf)
    }
}
