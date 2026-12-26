//! Detach a standalone BIFF8 pivot after the cell editor clears its output.

use super::settings::unsupported;
use super::{Area, Edit, Error, Result, stream, u16_at};
use crate::pivot_table::{self, SXADDL_TYPE, SXEX_TYPE, SXVIEW_TYPE, SXVS_TYPE};
use crate::worksheet::StoredCellView;
use crate::{ConsolidationSource, PivotSourceType};

const SXSTREAMID: u16 = 0x00d5;

fn dependent() -> Error {
    unsupported("only an independent worksheet pivot with a private range cache can be removed")
}

impl Edit {
    /// Remove a sole view and its worksheet cache from an already cleared
    /// output range. The caller publishes the cell and feature patches together.
    #[doc(hidden)]
    pub fn remove_pivot_definition(&mut self, sheet: usize) -> Result<()> {
        self.ensure_ready()?;
        if self.operations != 0 {
            return Err(dependent());
        }
        let book = self.base.reader_ref()?;
        let tab = book.sheets().get(sheet).ok_or_else(dependent)?;
        let ws = book.xls_worksheet(tab.parsed_worksheet_index().ok_or_else(dependent)?)?;
        if book.protection().structure_protected() || ws.protection().is_protected() {
            return Err(unsupported(
                "pivot removal requires an unprotected worksheet and workbook structure",
            ));
        }
        let [table] = ws.pivot_tables() else {
            return Err(dependent());
        };
        let [id] = book.pivot_cache_stream_ids() else {
            return Err(dependent());
        };
        let source = book
            .pivot_cache_source(0)
            .ok()
            .flatten()
            .ok_or_else(dependent)?;
        let Some(ConsolidationSource::CellRange { file, range }) = &source.reference else {
            return Err(dependent());
        };
        let v = &table.view;
        let area = Area::new(v.first_row, v.first_col, v.last_row, v.last_col);
        let input = Area::new(
            range.first_row(),
            range.first_column().into(),
            range.last_row(),
            range.last_column().into(),
        );
        if source.source_type != PivotSourceType::Worksheet
            || file.is_external()
            || (file
                .encoded_path()
                .strip_prefix('\u{2}')
                .is_some_and(|name| crate::sheet_name::equivalent(name, tab.name()))
                && input.overlaps(area))
            || !table.page_entries.is_empty()
            || ws
                .merged_cells()
                .iter()
                .any(|r| area.overlaps(Area::from(*r)))
            || !ws.list_objects().is_empty()
        {
            return Err(dependent());
        }
        // The output must be fully vacated, including formatting-only cells.
        ws.visit_stored_cells(|cell| {
            let (row, column) = match cell {
                StoredCellView::Cell(c) => (c.row() as u16, c.column() as u16),
                StoredCellView::Blank { row, column, .. } => (row, column),
            };
            if area.overlaps(Area::cell(row, column)) {
                return Err(dependent());
            }
            Ok(())
        })?;
        let (globals, layout) = self.sheet(sheet)?;
        // A second view, a pivot chart or a GETPIVOTDATA formula can still
        // need this cache. Do not try to detach objects or remap dependencies.
        let mut views = 0;
        for bound in &globals.bounds {
            if bound.kind != 0 {
                return Err(dependent());
            }
            let mut linked = false;
            stream::visit_substream(&self.stream, bound.position, |r| match r.kind {
                SXVIEW_TYPE => views += 1,
                stream::BOF if r.start != bound.position => linked = true,
                // A constant PtgBool has no references. Other formula types
                // would require following their dependencies.
                0x0006
                    if !matches!(r.payload(&self.stream).get(20..), Some([2, 0, 0x1d, 0 | 1])) =>
                {
                    linked = true
                },
                stream::MSO_DRAWING | stream::COND_FMT | stream::COND_FMT12 => linked = true,
                _ => {},
            })?;
            if linked {
                return Err(dependent());
            }
        }
        if views != 1 || globals.first(stream::LBL).is_some() {
            return Err(dependent());
        }

        let start = layout.find(SXVIEW_TYPE).ok_or_else(dependent)?;
        let view = &layout.records[start..];
        let mut end = 1;
        while let Some(r) = view.get(end) {
            // SXSelect, SXRule, SXFilt and SXItm can follow SXEX.
            if r.kind == SXADDL_TYPE
                || !(pivot_table::is_worksheet_view_record(r.kind)
                    || matches!(r.kind, 0x00f7 | 0x00f0 | 0x00f2 | 0x00f5))
            {
                break;
            }
            end += 1;
        }
        if !view[..end].iter().any(|r| r.kind == SXEX_TYPE) {
            return Err(dependent());
        }
        let view_end = extension_end(&self.stream, view, end, 0)?;
        if !matches!(
            view.get(view_end).map(|r| r.kind),
            Some(stream::WINDOW2 | 0x00ef | stream::EOF)
        ) {
            return Err(dependent());
        }
        let start = globals.first(SXSTREAMID).ok_or_else(dependent)?;
        let cache = &globals.records[start..];
        if cache.get(1).map(|r| r.kind) != Some(SXVS_TYPE)
            || cache.get(2).map(|r| r.kind) != Some(crate::consolidation::DCON_REF_RECORD_TYPE)
        {
            return Err(dependent());
        }
        let cache_end = extension_end(&self.stream, cache, 3, 3)?;
        if cache
            .get(cache_end)
            .is_some_and(|r| matches!(r.kind, SXADDL_TYPE | stream::CONTINUE))
        {
            return Err(dependent());
        }
        let mut bytes = self.stream.clone();
        stream::splice(&mut bytes, view[0].start, view[view_end - 1].end, &[])?;
        stream::splice(&mut bytes, cache[0].start, cache[cache_end - 1].end, &[])?;
        self.removed_cache = Some(*id);
        self.stream = bytes;
        self.operations = 1;
        Ok(())
    }
}

// A view can enclose field groups. Only the matching outer end closes it.
fn extension_end(bytes: &[u8], records: &[stream::Raw], start: usize, class: u8) -> Result<usize> {
    let mut end = start;
    for r in &records[start..] {
        if r.kind != SXADDL_TYPE {
            break;
        }
        let data = r.payload(bytes);
        if data.len() < 6
            || u16_at(data, 0) != SXADDL_TYPE
            || (end == start && data[4..6] != [class, 0])
            || !(data[4] == class || class == 0 && data[4] == 0x17)
        {
            return Err(dependent());
        }
        end += 1;
        if data[4..6] == [class, 0xff] {
            return Ok(end);
        }
    }
    if end == start {
        Ok(end)
    } else {
        Err(dependent())
    }
}
