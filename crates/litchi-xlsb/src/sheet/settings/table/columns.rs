//! Put the columns of a table in a new order, together with every formula
//! that names a column by its position.

use super::super::{Edit, Records, Result, kind};
use super::references::{follow, is_named};
use crate::package::error::Error;
use crate::package::table::{self, Column};
use crate::part_edit::{invalid, splice};
use crate::raw::Encoder;
use litchi_core::edit::RefusalKind;
use std::collections::HashMap;

#[cold]
pub(super) fn refused(reason: &'static str) -> Error {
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
    /// Refuses to drop a column that a formula names or a slicer may use, to
    /// move the columns below saved filter or sort settings, and any change
    /// while a formula of the workbook cannot be read or a chart names a column.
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
        let workbook = self.staged.opc().main_document_part()?.partname().clone();
        let title = before.display_name.as_deref().unwrap_or_default();
        for part in self.staged.opc().iter_parts() {
            let name = part.partname();
            let content = part.content_type();
            if name.as_str().contains("/slicerCaches/") && places.contains(&None) {
                return Err(refused("a slicer may use a column that leaves the table"));
            }
            if content.ends_with("revisionLog") {
                return Err(refused("the workbook keeps a list of changes"));
            }
            // Charts, drawings and controls hold formulas as text.
            if ["chart", "rawing", "controlproperties"]
                .iter()
                .any(|kind| content.contains(kind))
                && !content.starts_with("application/vnd.ms-excel.chartsheet")
            {
                if !title.is_empty() && is_named(self.staged.blob(name)?, title) {
                    return Err(refused("a chart or drawing names a column of the table"));
                }
            } else if *name == workbook
                || content
                    .strip_prefix("application/vnd.ms-excel.")
                    .is_some_and(|kind| {
                        matches!(
                            kind,
                            "worksheet"
                                | "macrosheet"
                                | "intlmacrosheet"
                                | "dialogsheet"
                                | "chartsheet"
                                | "table"
                                | "tableSingleCells"
                        )
                    })
            {
                parts.push(name.clone());
            }
        }
        self.staged.replace_blob(&uri, bytes)?;
        for name in parts {
            if let Some(bytes) = follow(self.staged.blob(&name)?, before.id, &places, limits)? {
                self.staged.replace_blob(&name, bytes)?;
            }
        }
        Ok(true)
    }
}
