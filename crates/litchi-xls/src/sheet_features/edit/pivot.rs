//! Detach a standalone BIFF8 pivot after the cell editor clears its output.

use super::settings::unsupported;
use super::{Area, Edit, Error, Result, stream, u16_at};
use crate::pivot_table::{self, SXADDL_TYPE, SXEX_TYPE, SXVIEW_TYPE, SXVS_TYPE};
use crate::utils::cell_reference;
use crate::worksheet::StoredCellView;
use crate::{ConsolidationSource, PivotSourceType};

const SXSTREAMID: u16 = 0x00d5;

#[cold]
fn blocked(reason: std::fmt::Arguments<'_>) -> Error {
    crate::Error::UnsupportedFeature(format!(
        "cannot remove the pivot because {reason}. Remove the pivot in Excel"
    ))
    .into()
}

fn damaged_view() -> Error {
    unsupported("the pivot records are incomplete or unsupported. Resave the workbook in Excel")
}

fn damaged_cache() -> Error {
    unsupported("the pivot cache definition is incomplete or unsupported. Refresh it in Excel")
}

impl Edit {
    /// Remove a sole view and its worksheet cache from an already cleared
    /// output range. The caller publishes the cell and feature patches together.
    #[doc(hidden)]
    pub fn remove_pivot_definition(&mut self, sheet: usize) -> Result<()> {
        self.ensure_ready()?;
        if self.operations != 0 {
            return Err(unsupported("start a separate edit to remove the pivot"));
        }
        let book = self.base.reader_ref()?;
        let tab = book
            .sheet(sheet)
            .ok_or_else(|| unsupported("select a worksheet containing a pivot"))?;
        let name = tab.name();
        let index = tab
            .parsed_worksheet_index()
            .ok_or_else(|| blocked(format_args!("{name:?} is not a worksheet")))?;
        let ws = book.xls_worksheet(index)?;
        if book.protection().structure_protected() {
            return Err(unsupported(
                "unprotect the workbook structure before removing a pivot",
            ));
        }
        if ws.protection().is_protected() {
            return Err(blocked(format_args!("worksheet {name:?} is protected")));
        }
        if ws.source_pivot_table_count() > 1 {
            return Err(blocked(format_args!(
                "worksheet {name:?} has more than one pivot"
            )));
        }
        let [table] = ws.pivot_tables() else {
            return Err(damaged_view());
        };
        let [id] = book.pivot_cache_stream_ids() else {
            return Err(unsupported(
                "the workbook has multiple pivot caches. Remove the pivot in Excel",
            ));
        };
        let source = book
            .pivot_cache_source(0)
            .ok()
            .flatten()
            .ok_or_else(damaged_cache)?;
        let Some(ConsolidationSource::CellRange { file, range }) = &source.reference else {
            return Err(blocked(format_args!(
                "the pivot on {name:?} has no worksheet range as its source"
            )));
        };
        if source.source_type != PivotSourceType::Worksheet || file.is_external() {
            return Err(blocked(format_args!(
                "the pivot on {name:?} needs a local worksheet range as its source"
            )));
        }
        let v = &table.view;
        let area = Area::new(v.first_row, v.first_col, v.last_row, v.last_col);
        let input = Area::new(
            range.first_row(),
            range.first_column().into(),
            range.last_row(),
            range.last_column().into(),
        );
        if file
            .encoded_path()
            .strip_prefix('\u{2}')
            .is_some_and(|source| crate::sheet_name::equivalent(source, name))
            && input.overlaps(area)
        {
            return Err(blocked(format_args!(
                "the source range on {name:?} overlaps the pivot output"
            )));
        }
        if !table.page_entries.is_empty() {
            return Err(blocked(format_args!(
                "the pivot on {name:?} has report filters"
            )));
        }
        if let Some(r) = ws
            .merged_cells()
            .iter()
            .find(|r| area.overlaps(Area::from(**r)))
        {
            return Err(blocked(format_args!(
                "merged cells beginning at {name:?}!{} overlap the pivot output",
                cell_reference(r.first_row.into(), r.first_col.into())
            )));
        }
        if let Some(list) = ws.list_objects().first() {
            return Err(blocked(format_args!(
                "{name:?} contains worksheet table {:?}",
                list.name()
            )));
        }
        // The output must be fully vacated, including formatting-only cells.
        ws.visit_stored_cells(|cell| {
            let (row, column) = match cell {
                StoredCellView::Cell(c) => (c.row() as u16, c.column() as u16),
                StoredCellView::Blank { row, column, .. } => (row, column),
            };
            if area.overlaps(Area::cell(row, column)) {
                return Err(blocked(format_args!(
                    "the output cell {name:?}!{} is still occupied",
                    cell_reference(row.into(), column.into())
                )));
            }
            Ok(())
        })?;
        let (globals, layout) = self.sheet(sheet)?;
        // A second view, a pivot chart or a GETPIVOTDATA formula can still
        // need this cache. Do not try to detach objects or remap dependencies.
        let mut views = 0;
        for (position, bound) in globals.bounds.iter().enumerate() {
            let entry = book.sheet(position).ok_or_else(damaged_view)?;
            let sheet_name = entry.name();
            if bound.kind != 0 {
                return Err(blocked(format_args!(
                    "the workbook contains a chart or non-worksheet tab {sheet_name:?}"
                )));
            }
            let mut obstacle = None;
            stream::visit_substream(&self.stream, bound.position, |r| {
                if obstacle.is_some() {
                    return;
                }
                let data = r.payload(&self.stream);
                let (kind, at) = match r.kind {
                    SXVIEW_TYPE => {
                        views += 1;
                        if position == sheet && views == 1 {
                            return;
                        }
                        ("another pivot", None)
                    },
                    stream::BOF if r.start != bound.position => ("an embedded chart", None),
                    // A constant PtgBool has no references.
                    0x0006 if !matches!(data.get(20..), Some([2, 0, 0x1d, 0 | 1])) => (
                        "a formula",
                        data.get(..4)
                            .map(|d| cell_reference(u16_at(d, 0).into(), u16_at(d, 2).into())),
                    ),
                    stream::MSO_DRAWING => {
                        let note = entry
                            .parsed_worksheet_index()
                            .and_then(|i| book.xls_worksheet(i).ok())
                            .and_then(|ws| ws.comments().first());
                        if let Some(note) = note {
                            (
                                "a comment",
                                Some(cell_reference(note.row().into(), note.column().into())),
                            )
                        } else {
                            ("a drawing", None)
                        }
                    },
                    // Both headers give the enclosing Ref8U at byte four.
                    stream::COND_FMT | stream::COND_FMT12 => (
                        "conditional formatting",
                        data.get(4..12)
                            .map(|d| cell_reference(u16_at(d, 0).into(), u16_at(d, 4).into())),
                    ),
                    _ => return,
                };
                obstacle = Some((kind, at));
            })?;
            if let Some((kind, at)) = obstacle {
                return Err(blocked(format_args!(
                    "{sheet_name:?} contains {kind}{}",
                    at.map_or_else(String::new, |cell| format!(" at {cell}"))
                )));
            }
        }
        if views != 1 {
            return Err(damaged_view());
        }
        if globals.first(stream::LBL).is_some() {
            let Some(entry) = book.defined_name_records().first() else {
                return Err(blocked(format_args!("the workbook contains defined names")));
            };
            return Err(blocked(format_args!(
                "the workbook contains the defined name {:?}",
                entry.name
            )));
        }
        let start = layout.find(SXVIEW_TYPE).ok_or_else(damaged_view)?;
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
            return Err(damaged_view());
        }
        let view_end = extension_end(&self.stream, view, end, 0)?;
        if !matches!(
            view.get(view_end).map(|r| r.kind),
            Some(stream::WINDOW2 | 0x00ef | stream::EOF)
        ) {
            return Err(damaged_view());
        }
        let start = globals.first(SXSTREAMID).ok_or_else(damaged_cache)?;
        let cache = &globals.records[start..];
        if cache.get(1).map(|r| r.kind) != Some(SXVS_TYPE)
            || cache.get(2).map(|r| r.kind) != Some(crate::consolidation::DCON_REF_RECORD_TYPE)
        {
            return Err(damaged_cache());
        }
        let cache_end = extension_end(&self.stream, cache, 3, 3)?;
        if cache
            .get(cache_end)
            .is_some_and(|r| matches!(r.kind, SXADDL_TYPE | stream::CONTINUE))
        {
            return Err(damaged_cache());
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
    let invalid = if class == 0 {
        damaged_view
    } else {
        damaged_cache
    };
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
            return Err(invalid());
        }
        end += 1;
        if data[4..6] == [class, 0xff] {
            return Ok(end);
        }
    }
    if end == start {
        Ok(end)
    } else {
        Err(invalid())
    }
}
