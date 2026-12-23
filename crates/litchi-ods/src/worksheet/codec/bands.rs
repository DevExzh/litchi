//! Index outline and title spans on the existing worksheet event stream.

use super::{
    BytesStart, Decoder, LayoutIndex, NamespaceResolver, TABLE_NAMESPACE, WorksheetHandler,
};
use crate::advanced::sheet_features::layout::Bands;
use crate::model::protection::optional_attribute_resolved;

#[derive(Default, Clone, Debug)]
pub(super) struct Axis {
    bands: Bands,
    parents: Vec<Option<usize>>,
}

#[derive(Default)]
pub(super) struct Cursor {
    pub row: usize,
    open: Vec<(usize, bool, Option<usize>)>,
}

impl WorksheetHandler {
    pub(super) fn start_band(
        &mut self,
        tag: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
    ) {
        let (rows, title) = match tag.local_name().as_ref() {
            b"table-row-group" => (true, false),
            b"table-column-group" => (false, false),
            b"table-header-rows" => (true, true),
            b"table-header-columns" => (false, true),
            _ => return,
        };
        let start = if rows { self.cursor.row } else { self.column };
        let Ok(start) = u32::try_from(start) else {
            return;
        };
        let Some(sheet) = self.columns.layout.sheets.last_mut() else {
            return;
        };
        let axis = &mut sheet.axes.get_or_insert_with(Default::default)[usize::from(rows)];
        let index = if title {
            match &mut axis.bands.titles {
                Some(range) if range.end == start => {},
                None => axis.bands.titles = Some(start..start),
                _ => axis.bands.titles = Some(u32::MAX..u32::MAX),
            }
            None
        } else {
            let display = optional_attribute_resolved(
                resolver,
                decoder,
                tag,
                TABLE_NAMESPACE.as_bytes(),
                b"display",
            )
            .ok()
            .flatten();
            axis.parents.push(
                self.cursor
                    .open
                    .last()
                    .filter(|entry| entry.1 == rows)
                    .and_then(|entry| entry.2),
            );
            axis.bands.groups.push((
                start..start,
                matches!(display.as_deref(), Some("false" | "0")),
            ));
            Some(axis.bands.groups.len() - 1)
        };
        self.cursor.open.push((self.stack.len(), rows, index));
    }

    pub(super) fn end_band(&mut self) {
        if let Some(&(depth, rows, i)) = self.cursor.open.last()
            && self.stack.len() == depth
            && let Some(axes) = self
                .columns
                .layout
                .sheets
                .last_mut()
                .and_then(|s| s.axes.as_mut())
        {
            self.cursor.open.pop();
            let bands = &mut axes[usize::from(rows)].bands;
            let end =
                u32::try_from(if rows { self.cursor.row } else { self.column }).unwrap_or(u32::MAX);
            if let Some(i) = i {
                bands.groups[i].0.end = end;
            } else if let Some(title) = &mut bands.titles
                && title.start != u32::MAX
            {
                title.end = end;
            }
        }
    }
}

impl LayoutIndex {
    fn axis(&self, sheet: usize, rows: bool) -> Option<&Axis> {
        Some(&self.sheets.get(sheet)?.axes.as_ref()?[usize::from(rows)])
    }

    /// The row or column groups and print titles in document order.
    pub fn bands(&self, sheet: usize, rows: bool) -> Option<&Bands> {
        Some(&self.axis(sheet, rows)?.bands)
    }

    /// Outline level and innermost group collapse for a zero-based line.
    pub fn outline(&self, sheet: usize, rows: bool, at: u32) -> Option<(u32, bool)> {
        let axis = self.axis(sheet, rows)?;
        let groups = &axis.bands.groups;
        let mut i = groups
            .partition_point(|(range, _)| range.start <= at)
            .checked_sub(1)?;
        let mut summary = None;
        while groups[i].0.end <= at {
            if summary.is_none() && groups[i].0.end == at {
                summary = Some((0, groups[i].1));
            }
            let Some(p) = axis.parents[i] else {
                return summary;
            };
            i = p;
        }
        let collapsed = summary.map_or(groups[i].1, |(_, flag)| flag);
        let mut level = 1;
        while let Some(p) = axis.parents[i] {
            level += 1;
            i = p;
        }
        Some((level, collapsed))
    }
}
