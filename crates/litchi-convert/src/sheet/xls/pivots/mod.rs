//! Translate BIFF8 worksheet caches and their dependent views together.

mod cache;
mod external;
mod table;

use std::collections::{HashMap, hash_map::Entry};

use litchi_core::FileFormat;
use litchi_xls::Package;
use litchi_xlsx::authoring::PivotParts;

use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder};
use crate::sheet::model::Workbook;

type Reader = litchi_xls::raw::Reader<std::io::Cursor<Vec<u8>>>;
type Mapped<T> = std::result::Result<T, Reason>;

fn unsupported(detail: &'static str) -> Reason {
    Reason::PivotTable { detail }
}

pub(in crate::sheet) fn read(
    source: &Package,
    workbook: &Workbook,
    recorder: &mut Recorder<'_>,
) -> Result<PivotParts> {
    for _ in 0..source.legacy_pivot_table_count() {
        recorder.dropped(
            Category::Pivots,
            Location::Document,
            unsupported("pre-BIFF8 PivotTable view and cache"),
        )?;
    }
    let reader = source
        .reader_ref()
        .map_err(|error| Error::read(FileFormat::Xls, error))?;
    let mut parts = PivotParts::default();
    let mut caches = HashMap::new();
    for (sheet, tab) in reader.sheets().iter().enumerate() {
        let Some(index) = tab.parsed_worksheet_index() else {
            continue;
        };
        let ws = reader
            .xls_worksheet(index)
            .map_err(|error| Error::read(FileFormat::Xls, error))?;
        let cache_losses = ws.unreadable_pivot_cache_links();
        for (count, reason) in [
            (
                cache_losses,
                "unreadable BIFF PivotCache or cache-to-view reference",
            ),
            (
                ws.source_pivot_table_count()
                    .saturating_sub(ws.pivot_tables().len() + cache_losses),
                "unreadable BIFF worksheet PivotTable records",
            ),
        ] {
            for _ in 0..count {
                recorder.dropped(
                    Category::Pivots,
                    Location::Sheet { sheet },
                    unsupported(reason),
                )?;
            }
        }
        for pivot in ws.pivot_tables() {
            let view = &pivot.view;
            let location = Location::Range {
                sheet,
                first_row: view.first_row.into(),
                last_row: view.last_row.into(),
                first_column: view.first_col.into(),
                last_column: view.last_col.into(),
            };
            let ((source, external_target), table) = match cache::source(reader, workbook, pivot)
                .and_then(|source| Ok((source, table::Table::from_xls(pivot)?)))
            {
                Ok(mapped) => mapped,
                Err(reason) => {
                    recorder.dropped(Category::Pivots, location, reason)?;
                    continue;
                },
            };
            let cache_index = pivot.cache_index();
            let id = u32::from(cache_index) + 1;
            let status = match caches.entry(cache_index) {
                Entry::Occupied(entry) => entry.into_mut(),
                Entry::Vacant(entry) => {
                    let mapped = cache::from_xls(reader, pivot, source);
                    entry.insert(match mapped {
                        Ok((definition, records)) => {
                            match external_target {
                                Some(target) => parts.add_external_cache(
                                    id,
                                    definition,
                                    records.as_ref(),
                                    &target,
                                ),
                                None => parts.add_cache(id, definition, records.as_ref()),
                            }
                            .map_err(|e| Error::write(FileFormat::Xlsx, e))?;
                            Ok(())
                        },
                        Err(reason) => Err(reason),
                    })
                },
            };
            if let Err(reason) = status {
                recorder.dropped(Category::Pivots, location, reason.clone())?;
                continue;
            }
            parts
                .add_table(sheet, &table.definition(id), &table.layout)
                .map_err(|e| Error::write(FileFormat::Xlsx, e))?;
            if table.omitted_style {
                recorder.dropped(Category::CellStyles, location, Reason::PivotTableStyle)?;
            }
            if let Some(ext) = &pivot.extension {
                if ext.format_count > 0 {
                    recorder.dropped(
                        Category::CellStyles,
                        location,
                        Reason::PivotFormattingRules {
                            count: ext.format_count,
                        },
                    )?;
                }
                if ext.select_count > 0 {
                    recorder.dropped(
                        Category::SheetViews,
                        location,
                        Reason::PivotSelectionRules {
                            count: ext.select_count,
                        },
                    )?;
                }
                if [&ext.page_field_style, &ext.table_style, &ext.vacate_style]
                    .into_iter()
                    .flatten()
                    .any(|s| !s.is_empty())
                {
                    recorder.dropped(Category::CellStyles, location, Reason::PivotCellStyles)?;
                }
            }
            recorder.converted(Category::Pivots, 1);
        }
    }
    Ok(parts)
}
