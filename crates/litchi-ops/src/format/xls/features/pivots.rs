//! Shared Excel report properties followed by the original BIFF cache metadata.

use super::{
    Data, Feature, GapSpec, Kind, Lookup, Node, Result, Select, Sheet, SheetHandle, Value, Xls,
    int, text,
};
use crate::error::Error;
use crate::format::workbook::pivot;
use litchi_sheet::pivot::{
    PivotValueFunction, Report,
    read::{LabelBudget, Reports},
};
use std::sync::Arc;

pub(crate) struct View {
    pub(super) report: Report,
    cache: Option<(u32, bool)>,
    external_name: Option<String>,
}

impl View {
    pub(in super::super) fn remove(
        &self,
        file: &Xls,
        sheet: usize,
        index: usize,
        limits: &crate::transaction::SemanticLimits,
    ) -> Result<super::super::write::WriteCommit> {
        use super::super::{feature_write::native, write};
        if index != 0 {
            return Err(Error::new(
                crate::Code::UnsupportedCapability,
                format!(
                    "worksheet {:?} has more than one pivot. Remove the pivot in Excel",
                    self.report.table.sheet_name
                ),
            ));
        }
        if self.report.settings.name.is_none() || self.report.table.location_ref.is_empty() {
            return Err(Error::new(
                crate::Code::UnsupportedCapability,
                format!(
                    "cannot read all details of pivot {:?} on {:?}. Refresh it in Excel before removal",
                    self.report.table.name, self.report.table.sheet_name
                ),
            ));
        }
        let path = format!("/sheet[{}]/{}", sheet + 1, self.report.table.location_ref);
        let mut cells = write::remove_cells(file, &crate::TargetArg::parse(&path)?, limits)?;
        let mut edit = cells.after.feature_edit(
            limits
                .max_snapshot_bytes()
                .saturating_sub(cells.snapshot_bytes),
        )?;
        edit.remove_pivot_definition(sheet)
            .map_err(|cause| match cause {
                litchi_xls::sheet_features::edit::Error::Records(
                    litchi_xls::Error::UnsupportedFeature(message),
                ) => Error::new(crate::Code::UnsupportedCapability, message)
                    .with_format(litchi_core::FileFormat::Xls),
                other => native(other),
            })?;
        cells.operations = 1;
        cells.with_features(edit, limits)
    }

    pub(super) fn value<'a>(&'a self, index: usize, file: &'a Xls) -> Option<Value<'a>> {
        let table = &self.report.table;
        Some(match index {
            0 if table.name.is_empty() && self.report.settings.name.is_none() => return None,
            // A readable BIFF style always supplies every flag. Custom is
            // the report model's fallback for an unknown SXDI code.
            1..=6 if self.report.settings.style.show_last_column.is_none() => return None,
            15 | 16 if table.location_ref.is_empty() => return None,
            21 if table
                .data_fields
                .iter()
                .any(|d| d.function == PivotValueFunction::Custom) =>
            {
                return None;
            },
            22 | 35..=38 if self.cache.is_some() && self.report.settings.name.is_none() => {
                return cache_value(file, (table.cache_id - 1) as u16, index);
            },
            32 => int(table.cache_id - 1),
            33 => int(self.cache?.0),
            34 => Value::Bool(self.cache?.1),
            35 if self.report.settings.name.is_some() => {
                Value::List((&table.field_names[..]).into())
            },
            36 => text(table.source_sheet.as_deref()?),
            37 => text(table.source_ref.as_deref()?),
            38 => text(
                self.external_name
                    .as_deref()
                    .or(table.source_name.as_deref())?,
            ),
            _ => return pivot::value(&self.report, index),
        })
    }
}

// After the label allowance runs out, keep the cache in its original
// workbook. Only expand its headings when the caller requests cacheFields.
fn cache_value(file: &Xls, cache: u16, index: usize) -> Option<Value<'_>> {
    use litchi_xls::ConsolidationSource;
    let book = file.owner().reader_ref().ok()?;
    if matches!(index, 22 | 35) {
        let id = book.pivot_cache_stream_ids().get(usize::from(cache))?;
        let caches = book.pivot_caches();
        let position = caches
            .binary_search_by_key(id, litchi_xls::PivotCache::stream_id)
            .ok()?;
        let fields = caches[position].fields();
        return Some(if index == 22 {
            int(fields.len() as i64)
        } else {
            Value::List(fields.iter().map(|f| f.name().to_owned()).collect())
        });
    }
    let source = book.pivot_cache_source(cache).ok()??;
    match (index, source.reference.as_ref()?) {
        (36, ConsolidationSource::CellRange { file, .. })
            if source.source_type == litchi_xls::PivotSourceType::Worksheet =>
        {
            Some(text(file.encoded_path().strip_prefix('\u{2}')?))
        },
        (37, ConsolidationSource::CellRange { file, range })
            if source.source_type == litchi_xls::PivotSourceType::Worksheet
                && file.is_self_reference() =>
        {
            Some(super::owned(super::area_label(
                litchi_xls::sheet_features::Area::new(
                    range.first_row(),
                    range.first_column().into(),
                    range.last_row(),
                    range.last_column().into(),
                ),
            )))
        },
        (38, ConsolidationSource::DefinedName { name, .. }) => Some(text(name)),
        (38, ConsolidationSource::BuiltInName { name, file })
            if source.source_type == litchi_xls::PivotSourceType::Worksheet
                && !file.as_ref().is_some_and(|f| f.is_external()) =>
        {
            let builtin = litchi_sheet::names::BuiltinName::ALL.get(usize::from(name.code()))?;
            Some(super::owned(format!("_xlnm.{}", builtin.name())))
        },
        _ => None,
    }
}

pub(in super::super) type Pivots<'f> = Reports<'f, Error, Feature>;

pub(in super::super) fn reports<'f>(
    handle: &SheetHandle<'f>,
    labels: &LabelBudget,
) -> Result<Pivots<'f>> {
    if !handle.is_grid() {
        return Ok(Reports::new(0, |_| {
            unreachable!("no pivots on a non-worksheet")
        }));
    }
    let reader = handle.package().reader_ref()?;
    Ok(reader
        .iter_pivot_reports(handle.eager_worksheet()?, labels.clone())
        .project(|index, (report, cache, raw_name)| Feature {
            kind: Kind::PivotTable,
            index: index as u32,
            data: Data::Pivot(Arc::new(View {
                external_name: raw_name
                    .filter(|_| report.table.source_name.is_none())
                    .map(str::to_owned),
                report,
                cache: cache.map(|c| (c.record_count(), c.has_saved_records())),
            })),
        }))
}

pub(in super::super) fn lookup<'f>(
    file: &'f Xls,
    sheet: &Sheet<'f>,
    select: Select<'_>,
    labels: &LabelBudget,
) -> Result<Lookup<Node<'f>, GapSpec>> {
    let mut views = reports(&sheet.handle, labels)?;
    let index = match select {
        Select::Ordinal(position) => position.get(),
        Select::None => 0,
        Select::Last => views.len().saturating_sub(1),
        _ => {
            return super::lookup_items(
                file,
                sheet.position,
                views.collect::<Result<_>>()?,
                select,
            );
        },
    };
    Ok(match views.nth(index).transpose()? {
        Some(feature) => Lookup::Found(Node::new_feature(file, sheet.position, feature)),
        None => Lookup::Missing,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn exhausted_label_budget_keeps_the_original_xls_pivot_properties() {
        let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
        for (path, sheet) in [
            (
                "libreoffice-core/sc/qa/unit/data/xls/pivottable_empty_item.xls",
                0,
            ),
            ("microsoft-office/excel/excel-pivot-controls.xls", 1),
        ] {
            let crate::File::Xls(file) = crate::open(root.join(path)).unwrap() else {
                panic!("expected XLS")
            };
            let handle = SheetHandle::at(&file, sheet).unwrap().unwrap();
            let load = |labels: &LabelBudget| {
                let feature = reports(&handle, labels).unwrap().next().unwrap().unwrap();
                Node::new_feature(&file, sheet, feature)
            };
            let labels = LabelBudget::new();
            let complete = load(&LabelBudget::new());
            assert!(labels.admit(
                &[],
                &mut std::iter::empty(),
                &mut std::iter::once(32 * 1024 * 1024)
            ));
            let limited = load(&labels);
            let read = |node: &Node<'_>, key: &str| {
                node.props()
                    .unwrap()
                    .find(|p| p.key() == key)
                    .map(|p| p.value().to_string())
            };
            assert!(read(&limited, "values").is_none());
            for key in [
                "name",
                "ref",
                "cacheIndex",
                "fieldCount",
                "cacheRecordCount",
                "cacheSaved",
                "cacheFields",
                "sourceSheet",
                "sourceRange",
                "sourceName",
            ] {
                assert_eq!(read(&limited, key), read(&complete, key), "{path} {key}");
            }
        }
    }
}
