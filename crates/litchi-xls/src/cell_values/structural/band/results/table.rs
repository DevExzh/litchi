//! A PtgTbl names the top-left result. Each result uses its own pair
//! of edge cells, plus the common corner in a two-variable table.
use super::*;
use crate::{DataTable, DataTableInputCell, DataTableKind};

// Only the model is evaluated under substitution. The trial values on the
// other edges are read from the workbook as usual.
#[derive(Default)]
pub(super) struct Substitutions {
    single: HashMap<u64, (u64, bool)>,
    blocked: Vec<(u64, u64, u64)>,
}

impl Substitutions {
    pub(super) fn member(&mut self, group: Source, member: Source) {
        if !self.single.is_empty()
            && let Some(&(input, horizontal)) = self.single.get(&group.key())
            && let (Source::Group(s, r, c), Source::Cell(_, row, col)) = (group, member)
        {
            let model = if horizontal {
                Source::Cell(s, row, c - 1)
            } else {
                Source::Cell(s, r - 1, col)
            };
            self.blocked.push((input, model.key(), member.key()));
        }
    }

    // Process ordinary changes together, then each substituted input with
    // just its own model edges disabled. A different write can still reach
    // that model, including in a batch writing both input cells.
    pub(super) fn separate(&mut self, pending: &mut Vec<Source>) -> Vec<Source> {
        let mut inputs = Vec::new();
        if !self.blocked.is_empty() {
            self.blocked.sort_unstable();
            pending.retain(|&key| {
                if self
                    .blocked
                    .binary_search_by_key(&key.key(), |b| b.0)
                    .is_err()
                {
                    return true;
                }
                inputs.push(key);
                false
            });
        }
        inputs
    }

    pub(super) fn blocks(&self, input: u64, from: u64, to: Source) -> bool {
        self.blocked.binary_search(&(input, from, to.key())).is_ok()
    }
}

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
        if !self.written.contains(&Source::Cell(self.sheet, r, c).key()) {
            self.cells.push((index, Source::Table(self.sheet, r, c)));
        }
        let full = Area::new(
            r - 1,
            c - 1,
            table.range().last_row(),
            table.range().last_col().into(),
        );
        // Some producers put the Formula owning this Table outside its
        // output range. The selection must also remove that owner.
        if self.sheet == self.target
            && band.deletes_table(&table)
            && let Some(Source::Cell(_, row, column)) = self.owner
            && band.deletes(Area::cell(row, column))
        {
            return Ok(());
        }
        if self.sheet == self.target && band.touches(full) && !band.whole(full) {
            return Err(rules::split_group(
                "a data table",
                Area::new(r, c, full.last_row, full.last_column),
            ));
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
                let input = Source::Cell(self.sheet, row, col).key();
                if self.written.contains(&input) {
                    if table.is_two_variable() {
                        let model = Source::Cell(self.sheet, r - 1, c - 1);
                        self.substitutions
                            .blocked
                            .push((input, model.key(), group.key()));
                    } else {
                        self.substitutions
                            .single
                            .insert(group.key(), (input, table.row_orientation()));
                    }
                }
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
    fn deletes_table(self, table: &DataTable) -> bool {
        let r = table.range();
        self.deletes(Area::new(
            r.first_row(),
            r.first_col().into(),
            r.last_row(),
            r.last_col().into(),
        ))
    }

    pub(in crate::cell_values::structural::band) fn shift_table(
        self,
        p: &mut [u8],
    ) -> Result<bool> {
        let table = DataTable::parse(p)?;
        if self.deletes_table(&table) {
            return Ok(true);
        }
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
