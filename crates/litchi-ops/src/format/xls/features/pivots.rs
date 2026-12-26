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

    pub(super) fn value(&self, index: usize) -> Option<Value<'_>> {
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
