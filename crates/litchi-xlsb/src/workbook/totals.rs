//! Update the totals of a binary table together with its worksheet cells.

use crate::cell_values::{Change, StoredCell, Value};
use crate::package::error::{Error, Result};
use crate::package::table::{self, Formula, TotalsRowFunction};
use litchi_opc::PackURI;

impl super::Workbook {
    pub(crate) fn sync_table_totals(
        &mut self,
        sheet: usize,
        uri: &PackURI,
        changes: &[Change],
    ) -> Result<()> {
        let mut ids = None;
        for (index, (_, table)) in self
            .structured_tables
            .iter_mut()
            .filter(|(i, _)| *i == sheet)
            .enumerate()
        {
            if table.totals_row_count == 0 {
                continue;
            }
            let range = table.range;
            // Semantic changes are in (row, column) order.
            let first = changes.partition_point(|c| {
                let at = c.reference();
                (at.row(), at.column()) < (range.last_row, range.first_column)
            });
            let mut changed = Vec::new();
            for change in &changes[first..] {
                let at = change.reference();
                if at.row() != range.last_row || at.column() > range.last_column {
                    break;
                }
                let formula = change.after().and_then(StoredCell::formula);
                if formula == change.before().and_then(StoredCell::formula)
                    && (formula.is_some()
                        || change.before().map(StoredCell::value)
                            == change.after().map(StoredCell::value))
                {
                    continue;
                }
                let i = (at.column() - range.first_column) as usize;
                let column = table
                    .columns
                    .get_mut(i)
                    .ok_or(Error::InvalidFormat("missing table column"))?;
                let label = match change.after().map(StoredCell::value) {
                    Some(Value::InlineString(text)) => Some(text),
                    Some(Value::RichString(rich)) => Some(&rich.text),
                    Some(Value::SharedStringIndex(id)) => {
                        self.shared_strings.get(*id as usize).map(|s| &s.text)
                    },
                    _ => None,
                };
                column.totals_row_label = label.filter(|s| !s.is_empty()).cloned();
                // Excel stores a literal number as a custom total without BrtListTrFmla.
                column.totals_row_function = match change.after().map(StoredCell::value) {
                    None
                    | Some(
                        Value::Blank
                        | Value::InlineString(_)
                        | Value::RichString(_)
                        | Value::SharedStringIndex(_),
                    ) => TotalsRowFunction::None,
                    Some(_) => TotalsRowFunction::Custom,
                };
                column.totals_row_formula = formula.map(|f| Formula {
                    array: false,
                    tokens: f.tokens().to_vec(),
                    extra: f.ancillary().to_vec(),
                });
                changed.push(i);
            }
            if changed.is_empty() {
                continue;
            }
            let part = self.package.get_part(uri)?;
            let ids = match &mut ids {
                Some(ids) => ids,
                slot => slot.insert(table::parse_table_part_rel_ids(
                    part.blob(),
                    self.raw_limits,
                )?),
            };
            let dest = ids
                .get(index)
                .and_then(|id| part.rels().get(id))
                .ok_or(Error::InvalidFormat("missing table relationship"))?
                .target_partname()?;
            let part = self.package.get_part_mut(&dest)?;
            let updated = crate::sheet::settings::write_totals(
                part.blob(),
                table,
                &changed,
                self.raw_limits,
            )?;
            part.set_blob(updated);
        }
        Ok(())
    }
}
