//! Merge an independent rectangle, retaining the content of the covered cells.
use super::{Fragment, Planner, StoryRef, missing, unsupported};
use crate::scene::{Table, parts};
use litchi_core::Result;

impl Table {
    /// Check a proposed span at a zero-based cell. Returns whether a merge is needed.
    ///
    /// # Errors
    /// Rejects overlaps, repeated positions and rectangles outside the grid.
    pub fn check_span(
        &self,
        row: usize,
        col: usize,
        span: [u16; 2],
    ) -> std::result::Result<bool, &'static str> {
        let [width, height] = span.map(usize::from);
        let outside = "the merge extends past the table";
        let overlap = "the merge overlaps an existing merge";
        let anchor = self
            .rows
            .get(row)
            .and_then(|r| r.cells.get(col))
            .ok_or(outside)?;
        if anchor.is_covered() || anchor.is_repeated() {
            return Err(overlap);
        }
        if [anchor.column_span(), anchor.row_span()] == span.map(u32::from) {
            return Ok(false);
        }
        if anchor.column_span() != 1 || anchor.row_span() != 1 {
            return Err(overlap);
        }
        if width == 0 || height == 0 {
            return Err(outside);
        }
        for r in self.rows.get(row..row + height).ok_or(outside)? {
            let cells = r.cells.get(..col + width).ok_or(outside)?;
            if cells.iter().any(|c| c.is_repeated()) {
                return Err("a merge cannot address repeated ODP cells");
            }
            if cells[col..]
                .iter()
                .any(|c| c.is_covered() || c.column_span() != 1 || c.row_span() != 1)
            {
                return Err(overlap);
            }
        }
        Ok(true)
    }
}

impl Planner<'_> {
    pub(super) fn merge_cells(&mut self, target: &StoryRef, span: [u16; 2]) -> Result<()> {
        let table = self
            .object(&target.object)?
            .table()
            .ok_or_else(|| missing("table"))?;
        let (row, col) = target.cell.ok_or_else(|| missing("cell"))?;
        if !table.check_span(row, col, span).map_err(unsupported)? {
            return Ok(());
        }
        let prefix = self.prefix(self.scene.prefixes.table.as_ref(), "table")?;
        let [width, height] = span.map(usize::from);
        for (i, r) in table.rows[row..row + height].iter().enumerate() {
            for (j, c) in r.cells[col..col + width].iter().enumerate() {
                let tag = parts::start_tag(self.xml, c.range())
                    .ok_or_else(|| missing("cell start tag"))?;
                if i == 0 && j == 0 {
                    for (axis, n) in [("columns", width), ("rows", height)] {
                        if n > 1 {
                            self.tag(
                                &tag,
                                format!("{prefix}:number-{axis}-spanned"),
                                Some(n.to_string()),
                            );
                        }
                    }
                    continue;
                }
                let raw = &self.xml[tag.clone()];
                let name = super::StartTag::parse(raw)?.name;
                let prefix = name
                    .strip_suffix("table-cell")
                    .ok_or_else(|| missing("cell"))?;
                let mut open = raw.to_owned();
                open.insert_str(1 + prefix.len(), "covered-");
                if raw.ends_with("/>") {
                    self.push(tag, Fragment::Markup(open));
                } else {
                    self.push(tag, Fragment::StartTag(open));
                    let range = c.range();
                    let end = self.xml[range.clone()]
                        .rfind("</")
                        .ok_or_else(|| missing("cell end tag"))?;
                    self.push(
                        range.start + end..range.end,
                        Fragment::EndTag(format!("</{prefix}covered-table-cell>")),
                    );
                }
            }
        }
        Ok(())
    }
}
