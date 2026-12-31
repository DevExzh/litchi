//! Update the totals of a binary table together with its worksheet cells.

use crate::cell_values::{Change, StoredCell, Value};
use crate::package::error::{Error, Result};
use crate::package::table::{self, Formula, Table, TotalsRowFunction};
use crate::package::walker::RecordWalker;
use crate::raw::{Cursor, Encoder, Limits, kind};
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
            let updated = rewrite(part.blob(), table, &changed, self.raw_limits)?;
            part.set_blob(updated);
        }
        Ok(())
    }
}

#[cold]
fn rewrite(data: &[u8], table: &Table, changed: &[usize], limits: Limits) -> Result<Vec<u8>> {
    let mut walker = RecordWalker::new(data, limits);
    let begin = walker.required_begin(kind::BEGIN_LIST, "BrtBeginList")?;
    let mut cursor = Cursor::new(begin.payload(), "BrtBeginList", limits);
    cursor.skip(20)?;
    if cursor.read_u32()? != table.id {
        return Err(Error::InvalidFormat("table identity mismatch"));
    }
    let mut output = Vec::with_capacity(data.len());
    let mut copied = 0;
    let mut index = 0;
    let mut pending = changed.iter().copied().peekable();
    while let Some(rec) = walker.next()? {
        match rec.kind() {
            kind::BEGIN_LIST_COLS => continue,
            kind::END_LIST_COLS => break,
            kind::BEGIN_LIST_COL => {
                index += 1;
                if pending.next_if_eq(&(index - 1)).is_none() {
                    walker.skip_unhandled(rec.kind(), "BrtBeginListCol")?;
                    continue;
                }
            },
            other => {
                walker.skip_unhandled(other, "BrtBeginList")?;
                continue;
            },
        }
        let col = &table.columns[index - 1];
        // Keep the styles, query field and any producer-specific tail.
        let raw = rec.payload();
        let mut cursor = Cursor::new(raw, "BrtBeginListCol", limits);
        cursor.skip(24)?;
        cursor.read_nullable_wide_string()?;
        cursor.read_nullable_wide_string()?;
        let mut payload = raw[..cursor.position()].to_vec();
        payload[4..8].copy_from_slice(&(col.totals_row_function as u32).to_le_bytes());
        cursor.read_nullable_wide_string()?;
        table::write::write_nullable_wide_string(&mut payload, &col.totals_row_label);
        payload.extend_from_slice(&raw[cursor.position()..]);
        output.extend_from_slice(&data[copied..rec.offset()]);
        Encoder::new(&mut output, limits).write_record(rec.kind(), &payload)?;
        copied = walker.offset();
        // A new total follows the calculated column formula, before XML maps.
        let mut formula = col.totals_row_formula.as_ref();
        loop {
            let child = walker.required("BrtEndListCol")?;
            if child.kind() != kind::LIST_CC_FMLA
                && let Some(f) = formula.take()
            {
                output.extend_from_slice(&data[copied..child.offset()]);
                copied = child.offset();
                Encoder::new(&mut output, limits)
                    .write_record(kind::LIST_TR_FMLA, &table::write::formula_payload(f))?;
            }
            match child.kind() {
                kind::END_LIST_COL => break,
                kind::LIST_TR_FMLA => {
                    output.extend_from_slice(&data[copied..child.offset()]);
                    copied = walker.offset();
                },
                other => walker.skip_unhandled(other, "BrtBeginListCol")?,
            }
        }
    }
    if pending.next().is_some() {
        return Err(Error::InvalidFormat("missing table column"));
    }
    output.extend_from_slice(&data[copied..]);
    Ok(output)
}
