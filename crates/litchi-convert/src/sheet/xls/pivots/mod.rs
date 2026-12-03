//! Translate BIFF8 worksheet caches and their dependent views together.

mod cache;
mod table;

use std::collections::HashMap;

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
        for _ in ws.pivot_tables().len()..ws.source_pivot_table_count() {
            recorder.dropped(
                Category::Pivots,
                Location::Sheet { sheet },
                unsupported("unreadable BIFF PivotTable view or linked cache"),
            )?;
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
            let table = match table::Table::from_xls(pivot) {
                Ok(table) => table,
                Err(reason) => {
                    recorder.dropped(Category::Pivots, location, reason)?;
                    continue;
                },
            };
            let cache_index = pivot.cache_index();
            let id = u32::from(cache_index) + 1;
            if let std::collections::hash_map::Entry::Vacant(entry) = caches.entry(cache_index) {
                let mapped = cache::from_xls(reader, workbook, pivot);
                entry.insert(match mapped {
                    Ok((definition, records)) => {
                        parts
                            .add_cache(id, definition, records.as_ref())
                            .map_err(|e| Error::write(FileFormat::Xlsx, e))?;
                        Ok(())
                    },
                    Err(reason) => Err(reason),
                });
            }
            if let Err(reason) = &caches[&cache_index] {
                recorder.dropped(Category::Pivots, location, reason.clone())?;
                continue;
            }
            parts
                .add_table(sheet, &table.definition(id), &table.layout)
                .map_err(|e| Error::write(FileFormat::Xlsx, e))?;
            recorder.converted(Category::Pivots, 1);
        }
    }
    Ok(parts)
}
