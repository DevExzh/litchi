//! The rows and cells visible through Word table wrappers.
use super::{HashSet, Index, R, Range, Result};

impl Index<'_> {
    // Traverse only transparent grid wrappers. Never count the rows of
    // a nested table as siblings of its containing row.
    fn members(&self, owner: usize, kind: &'static str) -> impl Iterator<Item = usize> + '_ {
        let end = self.elements[owner].after;
        let mut next = owner + 1;
        std::iter::from_fn(move || {
            while next < end {
                let i = next;
                let child = &self.elements[i];
                next = if matches!(child.kind, "sdt" | "sdtContent" | "customXml") {
                    i + 1
                } else {
                    child.after
                };
                if child.kind == kind {
                    return Some(i);
                }
            }
            None
        })
    }

    pub(super) fn drop_members(
        &self,
        cells: &HashSet<usize>,
        rows: &mut HashSet<usize>,
        drops: &mut Vec<Range<usize>>,
    ) -> Result<()> {
        let mut touched = HashSet::new();
        for &cell in cells {
            touched.insert(self.parent(cell, "tr", R::CellDelete)?);
            drops.push(self.elements[cell].range());
        }
        for row in touched.drain() {
            if self.members(row, "tc").all(|i| cells.contains(&i)) {
                rows.insert(row);
            }
        }
        for &row in rows.iter() {
            touched.insert(self.parent(row, "tbl", R::RowDelete)?);
            drops.push(self.elements[row].range());
        }
        for table in touched {
            if self.members(table, "tr").all(|i| rows.contains(&i)) {
                drops.push(self.elements[table].range());
            }
        }
        Ok(())
    }
}
