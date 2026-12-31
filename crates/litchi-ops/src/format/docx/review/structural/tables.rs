//! The rows and cells visible through Word table wrappers.
use super::{HashSet, Index, R, Range, Result};

impl Index<'_> {
    // Traverse only transparent grid wrappers. Never count the rows of
    // a nested table as siblings of its containing row.
    pub(super) fn members(
        &self,
        owner: usize,
        kind: &'static str,
    ) -> impl Iterator<Item = usize> + '_ {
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
        inserted: &HashSet<usize>,
        drops: &mut Vec<Range<usize>>,
        edits: &mut super::Edits,
    ) -> Result<()> {
        let mut touched = HashSet::new();
        for &cell in cells {
            touched.insert(self.parent(cell, "tr", R::CellDelete)?);
            drops.push(self.elements[cell].range());
        }
        let mut tables = HashSet::new();
        for &row in &touched {
            if self.members(row, "tc").all(|i| cells.contains(&i)) {
                rows.insert(row);
            } else {
                tables.insert(self.parent(row, "tbl", R::CellDelete)?);
            }
        }
        for &row in rows.iter() {
            tables.insert(self.parent(row, "tbl", R::RowDelete)?);
            drops.push(self.elements[row].range());
        }
        for &row in inserted {
            tables.insert(self.parent(row, "tbl", R::RowInsert)?);
        }
        for table in tables {
            if self.members(table, "tr").all(|i| rows.contains(&i)) {
                drops.push(self.elements[table].range());
            } else {
                if !cells.is_empty() {
                    self.settle_cells(table, &touched, rows, cells, edits)?;
                }
                if (!rows.is_empty() || !inserted.is_empty())
                    && memchr::memmem::find(&self.xml[self.elements[table].range()], b"vMerge")
                        .is_some()
                {
                    self.vertical_merges(table, rows, inserted, edits)?;
                }
            }
        }
        Ok(())
    }
}

use super::unsupported;
use litchi_docx::document::{ElementPath, ElementStep, Snapshot};

/// Bind visible row and cell ordinals to the same namespace-aware positions
/// that review will edit. Resolve each sibling sequence once per selector.
pub(in crate::format::docx) struct Grid<'a> {
    index: Index<'a>,
    siblings: Vec<(usize, usize)>,
}

impl<'a> Grid<'a> {
    pub(in crate::format::docx) fn read(doc: &'a Snapshot) -> Result<Self> {
        Self::from_xml(doc.xml_bytes())
    }

    pub(in crate::format::docx) fn from_xml(xml: &'a [u8]) -> Result<Self> {
        let index = Index::read(xml, &super::HashMap::new(), false)?;
        // Each parent's members form one run in source order. A single
        // contiguous list avoids a separate allocation for every row.
        let mut siblings = Vec::new();
        for (owner, element) in index.elements.iter().enumerate() {
            let name = match element.kind {
                "tbl" => "tr",
                "tr" => "tc",
                _ => continue,
            };
            for child in index.members(owner, name) {
                siblings.push((owner, child));
            }
        }
        Ok(Self { index, siblings })
    }

    fn locate(&self, doc: &Snapshot, path: &ElementPath) -> Result<usize> {
        let missing = || {
            unsupported(
                "the table member has no unambiguous source position. Check the table in Word",
            )
        };
        let steps = path.steps();
        let root = steps
            .iter()
            .rposition(|s| matches!(s, ElementStep::Table(_)))
            .ok_or_else(missing)?;
        let table = doc.element_range(&ElementPath::new(&steps[..=root]))?;
        let mut owner = self
            .index
            .elements
            .binary_search_by_key(&table.start, |e| e.start)
            .map_err(|_| missing())?;
        for step in &steps[root + 1..] {
            if !matches!(
                (self.index.elements[owner].kind, step),
                ("tbl", ElementStep::Row(_)) | ("tr", ElementStep::Cell(_))
            ) {
                return Err(missing());
            }
            let start = self.siblings.partition_point(|&(i, _)| i < owner);
            let &(_, child) = self.siblings[start..]
                .get(step.position().get())
                .filter(|(i, _)| *i == owner)
                .ok_or_else(missing)?;
            if self.index.elements[child].parent != Some(owner) {
                return Err(unsupported(
                    "the selected table member is wrapped. Review its content control or custom XML in Word first",
                ));
            }
            owner = child;
        }
        Ok(owner)
    }

    pub(in crate::format::docx) fn range(
        &self,
        doc: &Snapshot,
        path: &ElementPath,
    ) -> Result<Range<usize>> {
        let i = self.locate(doc, path)?;
        Ok(self.index.elements[i].range())
    }
}

impl Grid<'_> {
    fn member(&self, start: usize) -> Result<usize> {
        self.index
            .elements
            .binary_search_by_key(&start, |e| e.start)
            .map_err(|_| unsupported("the table member has no physical range"))
    }

    pub(in crate::format::docx) fn properties(
        &self,
        start: usize,
        name: &str,
    ) -> Result<Range<usize>> {
        let i = self.member(start)?;
        let mut matches = self
            .index
            .children(i)
            .filter(|j| self.index.elements[*j].kind == name);
        let range = matches.next().map_or(0..0, |j| {
            let e = &self.index.elements[j];
            e.start - start..e.end - start
        });
        if matches.next().is_some() {
            return Err(unsupported(
                "review duplicate table properties before tracking this change",
            ));
        }
        Ok(range)
    }
}

impl Grid<'_> {
    // Track every enclosing table deletion, including a row containing
    // another table. Ignore property snapshots, which are never live.
    pub(in crate::format::docx) fn check_deletions(
        &self,
        records: &[litchi_docx::revision::Revision],
        targets: &[usize],
    ) -> Result<()> {
        let origin = litchi_core::xml::ReaderOrigin::of(self.index.xml);
        for record in records {
            if record.is_historical()
                || !matches!(record.revision_type(), R::RowDelete | R::CellDelete)
            {
                continue;
            }
            let at = record
                .source_offset()
                .and_then(|n| origin.offset(n as u64))
                .ok_or_else(|| unsupported("the table deletion has no source position"))?;
            let i = self.member(at)?;
            let kind = record.revision_type();
            let (props, owner) = if kind == R::RowDelete {
                ("trPr", "tr")
            } else {
                ("tcPr", "tc")
            };
            let ancestor = self
                .index
                .parent(self.index.parent(i, props, kind)?, owner, kind)?;
            let range = self.index.elements[ancestor].range();
            // An insertion at the start stands before the deleted member.
            let first = targets.partition_point(|p| *p <= range.start);
            if targets.get(first).is_some_and(|p| range.contains(p)) {
                return Err(unsupported(
                    "review the pending row or cell deletion before editing its contents",
                ));
            }
        }
        Ok(())
    }
}

impl Grid<'_> {
    pub(in crate::format::docx) fn check_cells(
        &self,
        targets: &[(Range<usize>, bool)],
    ) -> Result<()> {
        let mut checked = HashSet::new();
        let mut tables = HashSet::new();
        let mut cells = HashSet::new();
        for (range, row) in targets {
            if !row {
                let i = self.member(range.start)?;
                let owner = self.index.parent(i, "tr", R::CellDelete)?;
                if checked.insert(owner) {
                    self.check_row(owner)?;
                    tables.insert(self.index.parent(owner, "tbl", R::CellDelete)?);
                }
                if self.index.cell_prop(i, "cellIns").is_none() {
                    cells.insert(i);
                }
            }
        }
        // If no complete row remains to anchor the grid, Word may
        // redistribute columns on save. Require matching coverage.
        'table: for table in tables {
            let mut expected = None;
            let mut mixed = false;
            for row in self.index.members(table, "tr") {
                if self
                    .index
                    .child(row, "trPr")
                    .is_some_and(|p| self.index.child(p, "deletion").is_some())
                {
                    continue;
                }
                let mut survives = false;
                for c in self.index.members(row, "tc") {
                    if self.index.cell_prop(c, "deletion").is_some() {
                        cells.insert(c);
                    }
                    survives |= !cells.contains(&c);
                }
                if !survives {
                    continue;
                }
                let removed = self.index.removed_columns(row, &cells)?;
                if removed.is_empty() {
                    continue 'table;
                }
                if expected.as_ref().is_some_and(|old| *old != removed) {
                    mixed = true;
                }
                expected = Some(removed);
            }
            if mixed {
                return Err(unsupported(
                    "deleting different grid columns in every row changes the table width. Review the pending deletions or edit whole rows",
                ));
            }
        }
        Ok(())
    }

    fn check_row(&self, row: usize) -> Result<()> {
        let index = &self.index;
        if let Some(p) = index.child(row, "trPr") {
            if index.child(p, "deletion").is_some() {
                return Err(unsupported(
                    "review the pending row deletion before editing its cells",
                ));
            }
            if index.child(p, "gridBefore").is_some() || index.child(p, "gridAfter").is_some() {
                return Err(unsupported(
                    "the row skips grid columns. Edit the whole row or change the cell without tracking",
                ));
            }
        }
        for i in index.members(row, "tc") {
            if index.cell_prop(i, "hMerge").is_some() || index.cell_prop(i, "vMerge").is_some() {
                return Err(unsupported(
                    "a horizontal or vertical merge crosses this row. Edit the whole row or change the cell without tracking",
                ));
            }
        }
        Ok(())
    }
}

impl Grid<'_> {
    pub(in crate::format::docx) fn insert_slot(
        &self,
        owner: usize,
        projected: &Self,
        added: usize,
        edits: &mut super::Edits,
    ) -> Result<()> {
        let i = self.member(owner)?;
        let new = projected.member(added)?;
        let ix = &self.index;
        let row = ix.elements[i].kind == "tbl";
        let table = if row {
            i
        } else {
            ix.parent(i, "tbl", R::CellInsert)?
        };
        let grid = ix.child(table, "tblGrid");
        let columns = grid
            .into_iter()
            .flat_map(|g| ix.children(g))
            .filter(|&i| ix.elements[i].kind == "gridCol")
            .collect::<Vec<_>>();
        if row {
            let count = projected.index.members(new, "tc").count();
            if !columns.is_empty() && count > columns.len() {
                return Err(unsupported(
                    "the new row would widen the table grid. Use the existing column count or add the row without tracking",
                ));
            }
            return Ok(());
        }
        self.check_row(i)?;
        // On rejection Word gives the extra column back to the preceding
        // cell. Only reuse a trailing position that is already covered by
        // that cell and whose existing preferred width can stay unchanged.
        let blocked = || {
            unsupported(
                "Word cannot restore the table grid after this cell insertion. Add the cell without tracking or track a whole row instead",
            )
        };
        let mut occupied = 0;
        let mut last = None;
        for c in ix.members(i, "tc") {
            occupied += ix.span(c)?;
            last = Some(c);
        }
        let prev = last.ok_or_else(blocked)?;
        let next = &projected.index;
        let new_row = next.parent(new, "tr", R::CellInsert)?;
        if occupied != columns.len()
            || ix.span(prev)? != 2
            || next.members(new_row, "tc").last() != Some(new)
            || ix.members(table, "tr").count() < 2
        {
            return Err(blocked());
        }
        let matches = |index: &Index<'_>, cell: usize, col: usize| {
            let Some(width) = index.cell_prop(cell, "tcW") else {
                return false;
            };
            index.attr(width, b"type") == Some("dxa")
                && ix.attr(col, b"w").is_some()
                && index.attr(width, b"w") == ix.attr(col, b"w")
        };
        if !matches(ix, prev, columns[occupied - 2])
            || next.cell_prop(new, "tcW").is_some() && !matches(next, new, columns[occupied - 1])
            || ix.cell_prop(prev, "deletion").is_some()
            || ix.cell_prop(prev, "tcPrChange").is_some()
        {
            return Err(blocked());
        }
        ix.set_span(prev, 1, edits)
    }
}
