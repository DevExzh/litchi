//! A PtgTbl names the top-left result. Each result uses its own pair
//! of edge cells, plus the common corner in a two-variable table.
use super::*;
use crate::{DataTable, DataTableInputCell, DataTableKind};

impl Results {
    pub(super) fn table_member(&mut self, member: Source, tokens: &[u8]) {
        if let Source::Cell(sheet, row, col) = member
            && let Some((r, c)) = formula_anchor(tokens)
            && r != 0
            && c != 0
        {
            // A single changed edge can miss the anchor Formula. Excel also
            // needs fAlwaysCalc on the owner to run the table on open.
            self.links.push((member, Source::Table(sheet, r, c)));
            self.links.push((Source::Cell(sheet, r - 1, col), member));
            self.links.push((Source::Cell(sheet, row, c - 1), member));
        }
    }

    pub(super) fn table(&mut self, index: usize, p: &[u8], band: Band) -> Result<()> {
        let table = DataTable::parse(p)?;
        let r = table.range().first_row();
        let c = u16::from(table.range().first_col());
        let group = Source::Group(self.sheet, r, c);
        self.cells.push((index, Source::Table(self.sheet, r, c)));
        let full = Area::new(
            r - 1,
            c - 1,
            table.range().last_row(),
            table.range().last_col().into(),
        );
        if self.sheet == self.target && band.touches(full) && !band.whole(full) {
            return Err(refused("shift would split a data table"));
        }
        let inputs = match *table.kind() {
            DataTableKind::OneVariable { input, .. } => [input, DataTableInputCell::Deleted],
            DataTableKind::TwoVariable {
                row_input,
                column_input,
            } => {
                self.links
                    .push((Source::Cell(self.sheet, r - 1, c - 1), group));
                [row_input, column_input]
            },
        };
        for input in inputs {
            if let DataTableInputCell::Present { row, col } = input {
                let col = u16::from(col);
                self.links.push((Source::Cell(self.sheet, row, col), group));
                if self.sheet == self.target && band.touches(Area::cell(row, col)) {
                    self.changed_text(group);
                    if !band.insert && band.area.overlaps(Area::cell(row, col)) {
                        self.pending.push(group);
                    }
                }
            }
        }
        Ok(())
    }
}

impl Band {
    pub(in crate::cell_values::structural::band) fn shift_table(
        self,
        p: &mut [u8],
    ) -> Result<bool> {
        let table = DataTable::parse(p)?;
        let range = table.range();
        let first = Area::cell(range.first_row() - 1, u16::from(range.first_col()) - 1);
        let last = Area::cell(range.last_row(), u16::from(range.last_col()));
        let before: [u8; 16] = (&*p)
            .try_into()
            .map_err(|_| refused("invalid XLS data table"))?;
        if self.touches(first) {
            let start = self
                .moved(first)?
                .ok_or_else(|| refused("shift erases a data table"))?;
            let end = self
                .moved(last)?
                .ok_or_else(|| refused("shift erases a data table"))?;
            write_formula_u16(p, 0, start.first_row + 1)?;
            write_formula_u16(p, 2, end.first_row)?;
            p[4] = (start.first_column + 1) as u8;
            p[5] = end.first_column as u8;
        }
        // Keep unused one-variable coordinates and reserved bits verbatim.
        for (at, deleted) in [(8, 0x10), (12, 0x20)] {
            if p[6] & deleted != 0 || at == 12 && !table.is_two_variable() {
                continue;
            }
            let cell = Area::cell(
                binary::read_u16_le_at(p, at)?,
                binary::read_u16_le_at(p, at + 2)?,
            );
            if let Some(to) = self.moved(cell)? {
                write_formula_u16(p, at, to.first_row)?;
                write_formula_u16(p, at + 2, to.first_column)?;
            } else {
                p[6] |= deleted;
                p[at..at + 4].fill(0xff);
            }
        }
        Ok(*p != before)
    }
}
