//! Put the columns of a table in a new order, together with every formula
//! that names a column by its position.

use super::super::{Edit, Records, Result, kind};
use crate::package::error::Error;
use crate::package::table::{self, Column};
use crate::part_edit::{invalid, splice};
use crate::raw::{Cursor, Encoder};
use litchi_core::edit::RefusalKind;
use std::collections::HashMap;

fn refused(reason: &'static str) -> Error {
    Error::refused(
        RefusalKind::UnsupportedContent,
        "move table columns",
        reason,
    )
}

impl Edit {
    /// Replace the columns of a table by `columns`, which must be as many. A
    /// column whose identifier the table already has keeps its stored records;
    /// any other one is written anew. Structured references to a kept column
    /// follow it.
    ///
    /// # Errors
    /// Refuses to drop a column that a formula names or a slicer may use, and
    /// to move the columns below saved filter or sort settings.
    pub fn set_table_columns(
        &mut self,
        sheet: usize,
        index: usize,
        columns: &[Column],
    ) -> Result<bool> {
        let uri = self.table_uri(sheet, index)?;
        let limits = self.staged.raw_limits();
        let data = self.staged.blob(&uri)?;
        let before = table::parse_table_part(data, limits)?;
        if before.columns.len() != columns.len() {
            return Err(invalid("a table must keep its column count"));
        }
        let ids = |columns: &[Column]| -> HashMap<u32, u16> {
            columns.iter().map(|column| column.id).zip(0..).collect()
        };
        let (old, new) = (ids(&before.columns), ids(columns));
        let places: Vec<_> = (before.columns.iter())
            .map(|column| new.get(&column.id).copied())
            .collect();
        if (0..).zip(&places).all(|(i, place)| *place == Some(i)) {
            return Ok(false);
        }
        if before.sort_state.is_some()
            || (before.auto_filter.as_ref())
                .is_some_and(|f| !f.columns().is_empty() || f.has_unmodeled_records())
        {
            return Err(refused("the table has filter or sort settings"));
        }

        // Each column owns the records since the end of the previous one: an
        // identifier may stand in front of it.
        let mut spans = Vec::with_capacity(columns.len());
        let mut start = None;
        let mut depth = 0;
        let mut records = Records::new(data, limits);
        while let Some(record) = records.next() {
            let kind = record?.kind();
            match kind {
                kind::AC_BEGIN | kind::FRT_BEGIN => depth += 1,
                kind::AC_END | kind::FRT_END => depth -= 1,
                kind::BEGIN_LIST_COLS if depth == 0 => start = Some(records.offset()),
                kind::END_LIST_COL if depth == 0 => {
                    let end = records.offset();
                    let from = start
                        .replace(end)
                        .ok_or(invalid("misplaced table column"))?;
                    spans.push(from..end);
                },
                _ => {},
            }
        }
        let (Some(first), Some(last)) = (spans.first(), spans.last()) else {
            return Err(invalid("missing table columns"));
        };
        let whole = first.start..last.end;
        let mut out = Vec::with_capacity(whole.len());
        for column in columns {
            match old.get(&column.id) {
                Some(i) => {
                    let span = spans
                        .get(usize::from(*i))
                        .ok_or(invalid("missing table column"))?;
                    out.extend_from_slice(&data[span.clone()]);
                },
                None => {
                    table::write::write_column(&mut Encoder::new(&mut out, limits), column)?;
                },
            }
        }
        let bytes = splice(data, whole, &out);

        let mut parts = Vec::new();
        for part in self.staged.opc().iter_parts() {
            let name = part.partname();
            if name.as_str().contains("/slicerCaches/") && places.contains(&None) {
                return Err(refused("a slicer may use a column that leaves the table"));
            }
            if part.content_type().starts_with("application/vnd.ms-excel.") {
                parts.push(name.clone());
            }
        }
        self.staged.replace_blob(&uri, bytes)?;
        for name in parts {
            if let Some(bytes) = follow(self.staged.blob(&name)?, before.id, &places)? {
                self.staged.replace_blob(&name, bytes)?;
            }
        }
        Ok(true)
    }
}

/// Renumber the columns in the `PtgList` tokens ([MS-XLSB] 2.5.98.52) that name a
/// table. `None` when nothing changes.
///
/// The search covers all records, as names, conditional formats and shared
/// formulas hold such tokens too. The token mark together with the table
/// identifier, whose upper bytes are zero, cannot be part of a text.
fn follow(data: &[u8], id: u32, places: &[Option<u16>]) -> Result<Option<Vec<u8>>> {
    let mut out: Option<Vec<u8>> = None;
    for (at, token) in data.windows(14).enumerate() {
        if token[1] != 0x19 || !matches!(token[0], 0x18 | 0x38 | 0x58 | 0x78) {
            continue;
        }
        let mut fields = Cursor::new(&token[4..], "PtgList", crate::raw::Limits::DEFAULT);
        let flags = fields.read_u16()?;
        // Invalid and external references carry no column positions.
        let used = usize::from(flags & 3);
        if flags & 0xF000 != 0 || !(1..=2).contains(&used) || fields.read_u32()? != id {
            continue;
        }
        let first = fields.read_u16()?;
        let last = fields.read_u16()?;
        for (i, old) in [first, if used == 2 { last } else { first }]
            .into_iter()
            .enumerate()
        {
            let Some(place) = places.get(usize::from(old)) else {
                continue;
            };
            let new =
                place.ok_or_else(|| refused("a formula names a column that leaves the table"))?;
            if new != old && (i == 0 || used == 2 || last == first) {
                let at = at + 10 + 2 * i;
                out.get_or_insert_with(|| data.to_vec())[at..at + 2]
                    .copy_from_slice(&new.to_le_bytes());
            }
        }
    }
    Ok(out)
}
