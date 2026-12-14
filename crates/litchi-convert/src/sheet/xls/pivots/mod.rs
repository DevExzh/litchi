//! Translate BIFF8 worksheet caches and their dependent views together.

mod cache;
mod external;
mod table;

use std::collections::{HashMap, hash_map::Entry};

use litchi_core::FileFormat;
use litchi_xls::Package;
use litchi_xlsx::authoring::PivotParts;

use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder, TargetLimit};
use crate::sheet::model::Workbook;

type Reader = litchi_xls::raw::Reader<std::io::Cursor<Vec<u8>>>;
type Mapped<T> = std::result::Result<T, Reason>;

fn unsupported(detail: &'static str) -> Reason {
    Reason::PivotTable { detail }
}

fn register(result: litchi_xlsx::Result<()>, limit: TargetLimit) -> Result<Mapped<()>> {
    match result {
        Ok(()) => Ok(Ok(())),
        Err(litchi_xlsx::Error::Limit {
            kind: litchi_xlsx::LimitKind::XmlAttributes,
            observed,
            maximum,
        }) => Ok(Err(Reason::ExceedsTargetLimit {
            limit,
            value: observed,
            maximum,
        })),
        Err(error) => Err(Error::write(FileFormat::Xlsx, error)),
    }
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
    let maximum = recorder.options().limits.max_xml_attributes;
    let mut parts = PivotParts::with_xml_attribute_limit(maximum)
        .map_err(|e| Error::write(FileFormat::Xlsx, e))?;
    let mut caches = HashMap::new();
    for (sheet, tab) in reader.sheets().iter().enumerate() {
        let Some(index) = tab.parsed_worksheet_index() else {
            continue;
        };
        let ws = reader
            .xls_worksheet(index)
            .map_err(|error| Error::read(FileFormat::Xls, error))?;
        unreadable(ws, sheet, recorder)?;
        for pivot in ws.pivot_tables() {
            let location = output_range(sheet, pivot);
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
                Entry::Vacant(entry) => entry.insert(cache::add(
                    reader,
                    pivot,
                    source,
                    external_target.as_deref(),
                    &mut parts,
                    maximum,
                )?),
            };
            let pending_loss = match status {
                Ok(pending) => pending,
                Err(reason) => {
                    recorder.dropped(Category::Pivots, location, reason.clone())?;
                    continue;
                },
            };
            if let Err(reason) = register(
                parts.add_table(sheet, &table.definition(id), &table.layout),
                TargetLimit::PivotTableAttributes,
            )? {
                recorder.dropped(Category::Pivots, location, reason)?;
                continue;
            }
            if let Some(reason) = pending_loss.take() {
                recorder.degraded(Category::Pivots, Location::Document, reason)?;
            }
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
    parts.retain_referenced_caches();
    Ok(parts)
}

fn unreadable(ws: &litchi_xls::Worksheet, sheet: usize, recorder: &mut Recorder<'_>) -> Result<()> {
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
    Ok(())
}

fn output_range(sheet: usize, pivot: &litchi_xls::PivotTable) -> Location {
    let view = &pivot.view;
    Location::Range {
        sheet,
        first_row: view.first_row.into(),
        last_row: view.last_row.into(),
        first_column: view.first_col.into(),
        last_column: view.last_col.into(),
    }
}

/// The binary grid carries the displayed cells only. Each missing live
/// view needs its own diagnostic even when multiple tables share a cache.
pub(super) fn binary_losses(
    ws: &litchi_xls::Worksheet,
    sheet: usize,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    unreadable(ws, sheet, recorder)?;
    for pivot in ws.pivot_tables() {
        recorder.dropped(
            Category::Pivots,
            output_range(sheet, pivot),
            unsupported("XLSB export retains the grid without a live PivotTable or PivotCache"),
        )?;
    }
    Ok(())
}
