//! Insert a ListObject in worksheet order and edit its identifying strings.

mod columns;
pub(super) mod references;

use super::{Edit, Encoder, Rank, Records, Result, SheetLayout, kind};
use crate::package::table::{self, Table};
use crate::part_edit::{invalid, splice};
use crate::raw::Cursor;
use litchi_opc::{BlobPart, constants::relationship_type};

impl Edit {
    /// Append a table part and its worksheet reference. The caller supplies
    /// the workbook-unique identity and matching worksheet header cells.
    pub fn add_table(&mut self, sheet: usize, table: &Table) -> Result<()> {
        let mut staged = self.staged.clone();
        let limits = staged.raw_limits();
        let worksheet = staged.worksheet(sheet)?;
        let uri = staged.free_name("/xl/tables/table", ".bin")?;
        let bytes = table::write::write_list(table, table.header_row_count == 1)?;
        table::parse_table_part(&bytes, limits)?;
        staged.add_part(BlobPart::new(
            uri.clone(),
            "application/vnd.ms-excel.table".into(),
            bytes,
        ))?;
        let id = staged.opc_mut()?.get_part_mut(&worksheet)?.relate_to(
            &uri.relative_ref(worksheet.base_uri()),
            relationship_type::TABLE,
        );
        let data = staged.blob(&worksheet)?;
        let layout = SheetLayout::scan_with_limits(data, limits)?;
        let mut parts = layout.units_of(kind::BEGIN_LIST_PARTS);
        let mut out = Vec::new();
        let mut writer = Encoder::new(&mut out, limits);
        let bytes = if let Some(unit) = parts.next() {
            if parts.next().is_some() {
                return Err(invalid("duplicate worksheet table collections"));
            }
            // Append inside the existing collection. Leave identifiers,
            // opaque records and noncanonical record headers intact.
            let mut records = Records::new(&data[unit.span.clone()], limits);
            let begin = records
                .next()
                .transpose()?
                .ok_or(invalid("missing table collection"))?;
            let offset = unit.span.start + records.offset() - begin.len();
            let count = Cursor::new(begin.payload(), "BrtBeginListParts", limits)
                .read_u32()?
                .checked_add(1)
                .ok_or(invalid("too many worksheet tables"))?;
            let end = records
                .last()
                .transpose()?
                .ok_or(invalid("missing table collection end"))?;
            let at = unit.span.start + end.offset();
            let mut payload = Vec::new();
            Encoder::new(&mut payload, limits).write_wide_string(&id)?;
            writer.write_record(kind::LIST_PART, &payload)?;
            let mut bytes = splice(data, at..at, &out);
            bytes[offset..offset + 4].copy_from_slice(&count.to_le_bytes());
            bytes
        } else {
            let at = layout.insertion(Rank::ListParts);
            table::write::write_list_parts(&mut writer, &[id])?;
            splice(data, at..at, &out)
        };
        staged.replace_worksheet(&worksheet, bytes)?;
        self.staged = staged;
        Ok(())
    }

    /// Drop the stored calculation order of the workbook, if there is one. It
    /// is an optional cache; a cell that stops being a formula must leave it.
    pub fn remove_calculation_chain(&mut self) -> Result<()> {
        let workbook = self.staged.opc().main_document_part()?;
        let owner = workbook.partname().clone();
        let chain = workbook.rels().iter().find(|r| {
            matches!(
                r.reltype(),
                relationship_type::CALC_CHAIN | relationship_type::STRICT_CALC_CHAIN
            )
        });
        if let Some(chain) = chain {
            let part = chain.target_partname()?;
            let id = chain.r_id().to_owned();
            let workbook = self.staged.opc_mut()?.get_part_mut(&owner)?;
            workbook.rels_mut().remove(&id);
            self.staged.touch(&owner);
            self.staged.remove_part(&part)?;
        }
        Ok(())
    }

    /// The ranges of the data tables and of the array formulas with more than
    /// one cell on one worksheet. A table may not contain or cut any of them.
    ///
    /// # Errors
    /// Returns an error for a missing worksheet or a malformed record.
    pub fn formula_blocks(&self, sheet: usize) -> Result<Vec<table::Range>> {
        let limits = self.staged.raw_limits();
        let mut blocks = Vec::new();
        for record in Records::new(self.staged.blob(&self.staged.worksheet(sheet)?)?, limits) {
            let record = record?;
            if matches!(record.kind(), kind::ARR_FMLA | kind::TABLE) {
                let mut range = Cursor::new(record.payload(), "formula range", limits);
                let block = table::Range {
                    first_row: range.read_u32()?,
                    last_row: range.read_u32()?,
                    first_column: range.read_u32()?,
                    last_column: range.read_u32()?,
                };
                // Excel allows an array formula of one cell in a table.
                if record.kind() == kind::TABLE
                    || block.first_row != block.last_row
                    || block.first_column != block.last_column
                {
                    blocks.push(block);
                }
            }
        }
        Ok(blocks)
    }

    /// Replace the table identifiers, its column captions and the texts of
    /// its totals row. Column formulas, formatting and extension collections keep their bytes.
    pub fn set_table_labels(&mut self, sheet: usize, index: usize, table: &Table) -> Result<bool> {
        self.labels(sheet, index, table, 3)
    }

    /// Update headings after cell edits, keeping any totals those edits wrote.
    #[doc(hidden)]
    pub fn set_table_headings(
        &mut self,
        sheet: usize,
        index: usize,
        table: &Table,
    ) -> Result<bool> {
        self.labels(sheet, index, table, 2)
    }

    fn labels(
        &mut self,
        sheet: usize,
        index: usize,
        table: &Table,
        column_fields: usize,
    ) -> Result<bool> {
        let uri = self.table_uri(sheet, index)?;
        let data = self.staged.blob(&uri)?;
        let limits = self.staged.raw_limits();
        let mut out = Vec::with_capacity(data.len());
        let mut columns = table.columns.iter();
        let mut records = Records::new(data, limits);
        let mut start = 0;
        let mut depth = 0;
        while let Some(r) = records.next() {
            let record = r?;
            let (prefix, texts) = match record.kind() {
                kind::AC_BEGIN | kind::FRT_BEGIN => {
                    depth += 1;
                    continue;
                },
                kind::AC_END | kind::FRT_END => {
                    depth -= 1;
                    continue;
                },
                _ if depth != 0 => continue,
                kind::BEGIN_LIST => (64, [&table.name, &table.display_name, &table.comment]),
                kind::BEGIN_LIST_COL => {
                    let column = columns.next().ok_or(invalid("missing table column"))?;
                    (
                        24,
                        [&column.name, &column.caption, &column.totals_row_label],
                    )
                },
                _ => continue,
            };
            let count = if record.kind() == kind::BEGIN_LIST_COL {
                column_fields
            } else {
                texts.len()
            };
            let Some(payload) = relabel(record.payload(), prefix, &texts[..count], limits)? else {
                continue;
            };
            out.extend_from_slice(&data[start..record.offset()]);
            Encoder::new(&mut out, limits).write_record(record.kind(), &payload)?;
            start = records.offset();
        }
        if columns.next().is_some() {
            return Err(invalid("too many table columns"));
        }
        if start == 0 {
            return Ok(false);
        }
        out.extend_from_slice(&data[start..]);
        table::parse_table_part(&out, limits)?;
        self.staged.replace_blob(&uri, out)
    }
}

/// Replace the nullable strings that [MS-XLSB] 2.4.100 and 2.4.101 put right
/// after the fixed part of a record. `None` when they are already equal.
#[inline(never)]
fn relabel(
    source: &[u8],
    prefix: usize,
    texts: &[&Option<String>],
    limits: crate::raw::Limits,
) -> Result<Option<Vec<u8>>> {
    let mut cursor = Cursor::new(source, "table identifiers", limits);
    cursor.skip(prefix)?;
    let mut payload = source[..prefix].to_vec();
    let mut same = true;
    for text in texts {
        same &= cursor.read_nullable_wide_string()? == **text;
        table::write::write_nullable_wide_string(&mut payload, text);
    }
    if same {
        return Ok(None);
    }
    payload.extend_from_slice(&source[cursor.position()..]);
    Ok(Some(payload))
}
