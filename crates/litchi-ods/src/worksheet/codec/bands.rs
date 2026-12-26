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

pub(super) fn collapsed(
    tag: &BytesStart<'_>,
    resolver: &NamespaceResolver,
    decoder: Decoder,
) -> bool {
    !tag.attributes_raw().is_empty()
        && matches!(
            optional_attribute_resolved(
                resolver,
                decoder,
                tag,
                TABLE_NAMESPACE.as_bytes(),
                b"display"
            )
            .ok()
            .flatten()
            .as_deref(),
            Some("false" | "0")
        )
}

impl WorksheetHandler {
    pub(super) fn print_titles(
        &mut self,
        tag: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
    ) {
        let attr = |name: &[u8]| {
            optional_attribute_resolved(resolver, decoder, tag, TABLE_NAMESPACE.as_bytes(), name)
                .ok()
                .flatten()
        };
        if let Some(sheet) = &self.current_sheet
            && attr(b"name").is_some_and(|n| n.eq_ignore_ascii_case("Print_Titles"))
            && let Some(formula) = attr(b"expression")
                .or_else(|| attr(b"cell-range-address").map(|range| format!("of:=[{range}]")))
            && let Some(titles) =
                crate::advanced::sheet_features::layout::titles::read(&sheet.name, &formula)
            && let Some(layout) = self.columns.layout.sheets.last_mut()
        {
            let axes = layout.axes.get_or_insert_with(Default::default);
            for (axis, fallback) in axes.iter_mut().zip(titles) {
                if axis.bands.titles.is_none() {
                    axis.bands.titles = fallback;
                }
            }
        }
    }

    // Only groups carry a display flag. A title has no group index.
    pub(super) fn start_band(&mut self, rows: bool, collapsed: Option<bool>) {
        let start = if rows { self.cursor.row } else { self.column };
        let Ok(start) = u32::try_from(start) else {
            return;
        };
        let Some(sheet) = self.columns.layout.sheets.last_mut() else {
            return;
        };
        let axis = &mut sheet.axes.get_or_insert_with(Default::default)[usize::from(rows)];
        let index = if let Some(flag) = collapsed {
            // Flat outlines need no parent index. Fill gaps only when a
            // nested group actually needs a link to its parent.
            if let Some(&(_, axis_rows, Some(parent))) = self.cursor.open.last()
                && axis_rows == rows
            {
                axis.parents.resize(axis.bands.groups.len(), None);
                axis.parents.push(Some(parent));
            }
            axis.bands.groups.push((start..start, flag));
            Some(axis.bands.groups.len() - 1)
        } else {
            match &mut axis.bands.titles {
                Some(range) if range.end == start => {},
                None => axis.bands.titles = Some(start..start),
                _ => axis.bands.titles = Some(u32::MAX..u32::MAX),
            }
            None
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
        let parent = |i: usize| axis.parents.get(i).copied().flatten();
        let mut i = groups
            .partition_point(|(range, _)| range.start <= at)
            .checked_sub(1)?;
        let mut summary = None;
        while groups[i].0.end <= at {
            if summary.is_none() && groups[i].0.end == at {
                summary = Some((0, groups[i].1));
            }
            let Some(p) = parent(i) else {
                return summary;
            };
            i = p;
        }
        let collapsed = summary.map_or(groups[i].1, |(_, flag)| flag);
        let mut level = 1;
        while let Some(p) = parent(i) {
            level += 1;
            i = p;
        }
        Some((level, collapsed))
    }
}
