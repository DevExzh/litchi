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

    // Word keeps a fixed preferred table width and apportions it over
    // the surviving grid columns. Keep tcW as the cell's preferred width.
    fn fit_columns(&self, table: usize, kept: &[usize], edits: &mut Edits) -> Result<()> {
        let width = |i| {
            self.attr(i, b"w")
                .and_then(|x| x.parse::<u32>().ok())
                .map(u128::from)
        };
        let Some(total) = self
            .child(table, "tblPr")
            .and_then(|p| self.child(p, "tblW"))
            .filter(|&w| self.attr(w, b"type") == Some("dxa"))
            .and_then(width)
            .filter(|&w| w > 0)
        else {
            return Ok(());
        };
        let Some(sum) = kept
            .iter()
            .map(|&i| width(i))
            .sum::<Option<u128>>()
            .filter(|&w| w > 0 && w != total)
        else {
            return Ok(());
        };
        let (mut consumed, mut allocated) = (0, 0);
        for &i in kept {
            let col = &self.elements[i];
            consumed += width(i).expect("grid widths checked above");
            let end = (consumed * total + sum / 2) / sum;
            let attr = word_attribute(self.xml, col.start, col.namespace(), b"w")?;
            edits.push((attr, (end - allocated).to_string().into_bytes()));
            allocated = end;
        }
        Ok(())
    }

    pub(super) fn removed_columns(
        &self,
        row: usize,
        cells: &HashSet<usize>,
    ) -> Result<Vec<std::ops::Range<usize>>> {
        let mut columns = Vec::new();
        let mut col = 0;
        for cell in self.members(row, "tc") {
            let span = self.span(cell)?;
            if cells.contains(&cell) {
                columns.push(col..col + span);
            }
            col += span;
        }
        Ok(columns)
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
                let drop_at = self.removed_columns(row, cells)?;
                if columns.as_ref().is_some_and(|old| *old != drop_at) {
                    columns = None;
                    break;
                }
                columns = Some(drop_at);
            }
            if let Some(columns) = columns {
                let mut kept = Vec::new();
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
                    } else {
                        kept.push(i);
                    }
                }
                return self.fit_columns(table, &kept, edits);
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

// A deleted row or a new row can split a vertical merge. Keep only
// chains crossing the previous row, in increasing grid-column order.
struct Chain {
    col: usize,
    span: usize,
    first: usize,
    changed_start: bool,
    continued: bool,
}

impl Index<'_> {
    fn restart(&self, i: usize) -> (std::ops::Range<usize>, Vec<u8>) {
        let node = &self.elements[i];
        let at = node.name.end;
        // A Word element's own prefix can also qualify its attributes.
        // A default namespace cannot, so avoid shadowing extension names.
        let name = &self.xml[node.name.clone()];
        let attribute = if let Some(end) = memchr::memchr(b':', name) {
            [b" ".as_slice(), &name[..=end], br#"val="restart""#].concat()
        } else {
            let ns = node.namespace();
            let raw = &self.xml[node.range()];
            let mut prefix = String::from("merge");
            // Continue past each match. Earlier bytes cannot contain
            // a longer name with the same prefix.
            let mut rest = raw;
            while let Some(at) = memchr::memmem::find(rest, prefix.as_bytes()) {
                rest = &rest[at + prefix.len()..];
                let n = rest.iter().take_while(|c| **c == b'_').count();
                prefix.extend(std::iter::repeat_n('_', n + 1));
            }
            format!(r#" xmlns:{prefix}="{ns}" {prefix}:val="restart""#).into_bytes()
        };
        (at..at, attribute)
    }

    pub(super) fn vertical_merges(
        &self,
        table: usize,
        removed: &HashSet<usize>,
        inserted: &HashSet<usize>,
        edits: &mut Edits,
    ) -> Result<()> {
        let mut active = Vec::<Chain>::new();
        let mut next = Vec::new();
        let mut edge = false;
        for row in self.members(table, "tr") {
            if removed.contains(&row) {
                edge = true;
                continue;
            }
            let new = inserted.contains(&row);
            edge |= new;
            let mut col = self
                .child(row, "trPr")
                .and_then(|p| self.child(p, "gridBefore"))
                .map(|g| self.count(g))
                .transpose()?
                .unwrap_or(0);
            let mut previous = active.drain(..).peekable();
            for cell in self.members(row, "tc") {
                let span = self.span(cell)?;
                if let Some(first) = self.cell_prop(cell, "vMerge") {
                    while let Some(chain) = previous.next_if(|a| a.col < col) {
                        self.finish_merge(chain, edge, edits)?;
                    }
                    if let Some(mut chain) = previous.next_if(|a| {
                        a.col == col
                            && a.span == span
                            && self.attr(first, b"val") != Some("restart")
                    }) {
                        chain.continued = true;
                        next.push(chain);
                    } else {
                        next.push(Chain {
                            col,
                            span,
                            first,
                            changed_start: edge,
                            continued: false,
                        });
                    }
                }
                col += span;
            }
            for chain in previous {
                self.finish_merge(chain, edge, edits)?;
            }
            std::mem::swap(&mut active, &mut next);
            edge = new;
        }
        for chain in active {
            self.finish_merge(chain, edge, edits)?;
        }
        Ok(())
    }

    fn finish_merge(&self, chain: Chain, changed_end: bool, edits: &mut Edits) -> Result<()> {
        if !changed_end && !chain.changed_start {
            return Ok(());
        }
        let i = chain.first;
        let node = &self.elements[i];
        if !chain.continued {
            edits.push((node.range(), Vec::new()));
            return Ok(());
        }
        match self.attr(i, b"val") {
            Some("restart") => (),
            Some(_) => {
                let slot = word_attribute(self.xml, node.start, node.namespace(), b"val")?;
                edits.push((slot, b"restart".to_vec()));
            },
            None => {
                edits.push(self.restart(i));
            },
        }
        Ok(())
    }
}
