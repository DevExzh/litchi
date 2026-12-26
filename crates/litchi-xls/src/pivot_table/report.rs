//! Project the validated BIFF view and linked cache into an Excel pivot report.

use super::{
    PivotAdditionalExtension, PivotAxis, PivotAxisField, PivotCache, PivotCacheSource,
    PivotSourceType, PivotTable, PivotViewDef, ViewSlot,
};
use crate::{
    ConsolidationSource,
    package::{Error, Result},
    raw::Reader,
};
use litchi_core::sheet::Worksheet as _;
use litchi_sheet::pivot::read::{LabelBudget, Reports};
use litchi_sheet::pivot::{
    Layout, PivotAxis as Axis, PivotDataField, PivotFieldRole, PivotValueFunction as Function,
    Report, SortType, Style,
};
use std::io::{Read, Seek};

// The raw BIFF source name can refer to another workbook. As in XLSX,
// the shared source property only identifies an internal range or name.
type Projection<'a> = (Report, Option<&'a PivotCache>, Option<&'a str>);

impl<R: Read + Seek + Send + Sync> Reader<R> {
    /// Read worksheet views in BIFF order, including headers with damaged details.
    ///
    /// # Errors
    ///
    /// Returns an error for an absent worksheet.
    pub fn pivot_reports(&self, index: usize) -> Result<Vec<Report>> {
        self.iter_pivot_reports(self.xls_worksheet(index)?, LabelBudget::new())
            .map(|r| r.map(|(report, ..)| report))
            .collect()
    }

    /// Select a view before expanding cache labels. Keep cache statistics
    /// available to callers that display the BIFF-specific properties too.
    #[doc(hidden)]
    pub fn iter_pivot_reports<'a>(
        &'a self,
        sheet: &'a crate::Worksheet,
        labels: LabelBudget,
    ) -> Reports<'a, Error, Projection<'a>> {
        Reports::new(sheet.pivot_order.len(), move |index| {
            let table = match &sheet.pivot_order[index] {
                ViewSlot::Binding(view) => return Ok((binding(view, sheet.name()), None, None)),
                ViewSlot::Table(i) => &sheet.pivot_tables()[*i],
            };
            let mut report = binding(&table.view, sheet.name());
            let cache = self.pivot_cache_for_table(table).ok();
            let mut raw_name = None;
            if let Some(cache) = cache {
                let source = self.pivot_cache_source(table.cache_index()).ok().flatten();
                if table.admit(cache, source, &labels) {
                    table.details(&mut report, cache, source);
                    if let Some(ConsolidationSource::DefinedName { name, .. }) =
                        source.and_then(|s| s.reference.as_ref())
                    {
                        raw_name = Some(name.as_str());
                    }
                }
            }
            Ok((report, cache, raw_name))
        })
    }
}

fn area(r1: u16, c1: u16, r2: u16, c2: u16) -> String {
    litchi_sheet::Rect::at(r1.into(), c1.into(), u32::from(r2) + 1, u32::from(c2) + 1)
        .map_or_else(|_| String::new(), litchi_sheet::Rect::a1)
}

fn binding(v: &PivotViewDef, sheet: &str) -> Report {
    let mut r = Report::default();
    r.table.name.clone_from(&v.name);
    r.table.sheet_name = sheet.to_owned();
    r.table.cache_id = u32::from(v.cache_index) + 1;
    r.table.location_ref = area(v.first_row, v.first_col, v.last_row, v.last_col);
    r
}

fn field(entry: &PivotAxisField) -> Option<u16> {
    match entry {
        PivotAxisField::Field(i) => Some(*i),
        PivotAxisField::DataLayout => None,
    }
}

impl PivotTable {
    fn admit(
        &self,
        cache: &PivotCache,
        source: Option<&PivotCacheSource>,
        labels: &LabelBudget,
    ) -> bool {
        let fields = cache.fields();
        if fields.len() != self.fields.len() {
            return false;
        }
        // Count references against borrowed cache names. One repeated heading
        // can cost much more than the entire view on disk.
        let mut bytes = 0usize;
        let mut charge = |len: usize| {
            bytes = bytes.saturating_add(len.max(size_of::<String>()));
        };
        for (heading, field) in fields.iter().zip(&self.fields) {
            let len = heading.name().len();
            charge(len);
            if field
                .extension
                .as_ref()
                .is_some_and(|e| e.flags & (1 << 9) != 0)
            {
                charge(len);
            }
            if field.items.iter().any(|item| item.flags & 2 != 0) {
                charge(len);
            }
        }
        let heading = |i: u16| {
            fields
                .get(usize::from(i))
                .map_or(usize::MAX, |f| f.name().len())
        };
        for i in self
            .row_fields
            .iter()
            .chain(&self.column_fields)
            .filter_map(field)
        {
            charge(heading(i));
        }
        for page in &self.page_entries {
            charge(heading(page.field_index));
        }
        for data in &self.data_items {
            charge(heading(data.source_field_index));
            charge(data.name.len());
        }
        charge(self.view.data_field_name.len());
        charge(self.view.name.len());
        if let Some(ex) = &self.view_ex9 {
            charge(ex.grand_total_name.len());
        }
        for e in &self.additional_extensions {
            if (e.class, e.kind) == (0, 0x1e) {
                charge(e.payload.len() * 2);
            }
        }
        if let Some(reference) = source.and_then(|s| s.reference.as_ref()) {
            charge(match reference {
                ConsolidationSource::CellRange { file, .. } => file.encoded_path().len(),
                ConsolidationSource::DefinedName { name, .. } => name.len(),
                ConsolidationSource::BuiltInName { .. } => 32,
            });
        }
        labels.admit(&[], &mut std::iter::empty(), &mut std::iter::once(bytes))
    }

    fn details(&self, r: &mut Report, cache: &PivotCache, source: Option<&PivotCacheSource>) {
        let s = &mut r.settings;
        let v = &self.view;
        s.name = Some(v.name.clone());
        s.row_grand_totals = Some(v.flags & 1 != 0);
        s.col_grand_totals = Some(v.flags & 2 != 0);
        s.grand_total_caption = self
            .view_ex9
            .as_ref()
            .map(|e| &e.grand_total_name)
            .filter(|n| !n.is_empty())
            .cloned();
        s.layout = Some(Layout::Classic);
        // Only an absent record gets Excel's legacy defaults. Do not
        // guess the flags of a style or a layout that failed to decode.
        let mut style = None;
        for e in &self.additional_extensions {
            match (e.class, e.kind) {
                (0, 0x19) => {
                    s.layout = e.payload.first_chunk::<4>().map(|&[flags, ..]| {
                        if flags & 16 == 0 {
                            Layout::Classic
                        } else if flags & 1 != 0 {
                            Layout::Compact
                        } else if flags & 2 != 0 {
                            Layout::Outline
                        } else {
                            Layout::Tabular
                        }
                    });
                },
                (0, 0x1e) => style = Some(&e.payload),
                _ => {},
            }
        }
        if let Some(payload) = style {
            if let Some(style) = PivotAdditionalExtension::table_style(payload) {
                s.style = style;
            }
        } else {
            s.style.show_last_column = Some(true);
        }
        r.refresh_on_load = Some(cache.flags() & 4 != 0);
        r.data_caption.clone_from(&v.data_field_name);
        r.data_on_rows = v.data_axis == PivotAxis::Row;
        let t = &mut r.table;
        if let Some(PivotCacheSource {
            source_type: PivotSourceType::Worksheet,
            reference: Some(src),
        }) = source
        {
            match src {
                ConsolidationSource::CellRange { range, file } if !file.is_external() => {
                    t.source_sheet = file.encoded_path().strip_prefix('\u{2}').map(str::to_owned);
                    t.source_ref = Some(area(
                        range.first_row(),
                        range.first_column().into(),
                        range.last_row(),
                        range.last_column().into(),
                    ));
                },
                ConsolidationSource::DefinedName { name, file }
                    if !file.as_ref().is_some_and(|f| f.is_external()) =>
                {
                    t.source_name = Some(name.clone())
                },
                ConsolidationSource::BuiltInName { name, file }
                    if !file.as_ref().is_some_and(|f| f.is_external()) =>
                {
                    if let Some(builtin) =
                        litchi_sheet::names::BuiltinName::ALL.get(usize::from(name.code()))
                    {
                        t.source_name = Some(format!("_xlnm.{}", builtin.name()));
                    }
                },
                _ => {},
            }
        }
        t.field_names = cache.fields().iter().map(|f| f.name().to_owned()).collect();
        let name = |i: u16| t.field_names[usize::from(i)].clone();
        let row = self.row_fields.iter().find_map(field);
        let outer = row.or_else(|| self.column_fields.iter().find_map(field));
        for (i, f) in self.fields.iter().enumerate() {
            if !matches!(f.axis.placement(), PivotAxis::Row | PivotAxis::Column) {
                continue;
            }
            let flags = f.extension.as_ref().map_or(0, |e| e.flags);
            if Some(i) == row.map(usize::from) {
                s.blank_rows = Some(flags & (1 << 22) != 0);
            }
            if Some(i) == outer.map(usize::from) {
                s.subtotals = Some(f.subtotal_flags & 1 != 0);
            }
            r.axis_as_data_field |= f.axis.is_data();
            if flags & (1 << 9) != 0 {
                let sort = if flags & (1 << 10) != 0 {
                    SortType::Ascending
                } else {
                    SortType::Descending
                };
                r.sorted_fields.push((t.field_names[i].clone(), sort));
            }
            if f.items.iter().any(|item| item.flags & 2 != 0) {
                r.collapsed_fields.push(t.field_names[i].clone());
            }
        }
        for (entries, axis, roles) in [
            (&self.row_fields, Axis::Row, &mut t.row_fields),
            (&self.column_fields, Axis::Column, &mut t.column_fields),
        ] {
            for (position, entry) in entries.iter().enumerate() {
                if let Some(i) = field(entry) {
                    roles.push(PivotFieldRole {
                        field_name: name(i),
                        axis,
                        position: roles.len() as u32,
                    });
                } else {
                    t.data_layout = Some((axis, position));
                }
            }
        }
        for (entry, position) in self.page_entries.iter().zip(0..) {
            t.filter_fields.push(PivotFieldRole {
                field_name: name(entry.field_index),
                axis: Axis::Filter,
                position,
            });
        }
        static FUNCTIONS: &[Function] = &[
            Function::Sum,
            Function::Count,
            Function::Average,
            Function::Max,
            Function::Min,
            Function::Product,
            Function::CountNums,
            Function::StdDev,
            Function::StdDevP,
            Function::Var,
            Function::VarP,
        ];
        for d in &self.data_items {
            t.data_fields.push(PivotDataField {
                field_name: name(d.source_field_index),
                function: FUNCTIONS
                    .get(usize::from(d.function.code()))
                    .copied()
                    .unwrap_or(Function::Custom),
                display_name: (!d.name.is_empty()).then(|| d.name.clone()),
            });
            r.number_formats
                .push((d.num_format_index != 0).then(|| d.num_format_index.into()));
        }
    }
}

impl PivotAdditionalExtension {
    /// Decode the flags and LPWideString of SXAddl_SXView_SXDTblStyle.
    #[doc(hidden)]
    pub fn table_style(payload: &[u8]) -> Option<Style> {
        let (&[a, b, c, d], text) = payload.get(6..)?.split_first_chunk::<4>()?;
        let flags = u16::from_le_bytes([a, b]);
        let (pairs, tail) = text.as_chunks::<2>();
        if !tail.is_empty() || pairs.len() != usize::from(u16::from_le_bytes([c, d])) {
            return None;
        }
        let units = pairs
            .iter()
            .copied()
            .map(u16::from_le_bytes)
            .collect::<Vec<_>>();
        let name = String::from_utf16(&units).ok()?;
        Some(Style {
            name: (!name.is_empty()).then_some(name),
            show_last_column: Some(flags & 2 != 0),
            show_row_stripes: Some(flags & 4 != 0),
            show_col_stripes: Some(flags & 8 != 0),
            show_row_headers: Some(flags & 16 != 0),
            show_col_headers: Some(flags & 32 != 0),
        })
    }
}
