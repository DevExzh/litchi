//! Resolve worksheet pivot views and just the headings of their linked caches.
//! The (potentially much larger) cache records and sheet cells are not needed.

use super::Workbook;
use crate::package::error::{Error, Result};
use crate::package::formula::View;
use crate::package::pivot::PivotCacheWorksheetSource;
use crate::raw::{Cursor, Kind, Limits, Record, kind};
use litchi_opc::{PackURI, Relationships, constants::relationship_type as rt};
use litchi_sheet::pivot::read::{LabelBudget, Reports};
use litchi_sheet::pivot::{
    Layout, PivotAxis, PivotDataField, PivotFieldRole, PivotValueFunction as Function, Report,
    SortType,
};

pub(crate) const CACHE_TYPE: &str = "application/vnd.ms-excel.pivotCacheDefinition";

pub(crate) fn tables(rels: &Relationships) -> Result<Vec<PackURI>> {
    super::features::related_names(rels, &[rt::PIVOT_TABLE, rt::STRICT_PIVOT_TABLE])
}

pub(super) fn cache(rels: &Relationships) -> Option<PackURI> {
    let mut links = rels.iter().filter(|r| {
        matches!(
            r.reltype(),
            rt::PIVOT_CACHE_DEFINITION | rt::STRICT_PIVOT_CACHE_DEFINITION
        )
    });
    let link = links.next()?;
    if link.is_external() || links.next().is_some() {
        return None;
    }
    link.target_partname().ok()
}

impl Workbook {
    /// Reports on one worksheet, in worksheet relationship order.
    pub fn pivot_reports(&self, sheet: usize) -> Result<Vec<Report>> {
        self.iter_pivot_reports(sheet, LabelBudget::new())?
            .collect()
    }

    /// Iterate in worksheet relationship order, loading each view on demand.
    #[doc(hidden)]
    pub fn iter_pivot_reports(
        &self,
        sheet: usize,
        labels: LabelBudget,
    ) -> Result<Reports<'_, Error>> {
        let uri = crate::part_edit::worksheet_uri(self, sheet)?;
        let name = self.sheet_tabs[sheet].name();
        let names = tables(self.package.get_part(&uri)?.rels())?;
        Ok(Reports::new(names.len(), move |index| {
            let part = self.package.get_part(&names[index])?;
            let definition = cache(part.rels())
                .and_then(|uri| self.package.get_part(&uri).ok())
                .filter(|p| p.content_type() == CACHE_TYPE);
            read(
                part.blob(),
                definition.map(|p| p.blob()),
                name,
                self.raw_limits,
                &labels,
            )
        }))
    }
}

struct Field {
    subtotal: bool,
    blank: bool,
    axis: bool,
    collapsed: bool,
    sort: Option<SortType>,
}

/// Optional annotation of the normal formula binding pass.
#[derive(Default)]
pub(super) struct Details {
    report: Report,
    pub(super) incomplete: bool,
    ends: Vec<Kind>,
    in_field: bool,
    fields: Vec<Field>,
    rows: Vec<u32>,
    columns: Vec<u32>,
    pages: Vec<u32>,
    data: Vec<(u32, Function, Option<String>)>,
}

fn set_binding(table: &mut litchi_sheet::pivot::PivotTable, view: &View, sheet: &str) {
    table.sheet_name = sheet.to_owned();
    table.name = view.name().to_owned();
    table.cache_id = view.cache_id();
    if let Some(rect) = view.location() {
        table.location_ref = rect.a1();
    }
}

pub(super) fn binding(view: &View, sheet: &str) -> Report {
    let mut report = Report::default();
    set_binding(&mut report.table, view, sheet);
    report
}

pub(super) fn read(
    bytes: &[u8],
    cache: Option<&[u8]>,
    sheet: &str,
    limits: Limits,
    labels: &LabelBudget,
) -> Result<Report> {
    let mut details = Details::default();
    let view = Workbook::parse_pivot_view(bytes, 0, limits, Some(&mut details))?;
    let mut r = details.report;
    let t = &mut r.table;
    if details.incomplete || !details.ends.is_empty() {
        return Ok(binding(&view, sheet));
    }
    set_binding(t, &view, sheet);
    let s = &mut r.settings;
    s.name = Some(t.name.clone());
    if let Some(bytes) = cache {
        let Ok((refresh, source, names)) = crate::package::pivot::headings(bytes, limits) else {
            return Ok(binding(&view, sheet));
        };
        if names.len() != details.fields.len() {
            return Ok(binding(&view, sheet));
        }
        r.refresh_on_load = Some(refresh);
        t.field_names = names;
        if let Some(PivotCacheWorksheetSource {
            named_range,
            sheet_name,
            range,
            external_rel_id: None,
            ..
        }) = source
        {
            t.source_name = named_range;
            t.source_sheet = sheet_name;
            t.source_ref = range.and_then(|a| {
                let rect = litchi_sheet::Rect::at(
                    a.first_row.try_into().ok()?,
                    a.first_column.try_into().ok()?,
                    u32::try_from(a.last_row).ok()? + 1,
                    u32::try_from(a.last_column).ok()? + 1,
                )
                .ok()?;
                Some(rect.a1())
            });
        }
    }
    // Check the whole report before copying a heading for each reference.
    {
        let mut indexes = details
            .rows
            .iter()
            .chain(&details.columns)
            .chain(&details.pages)
            .chain(details.data.iter().map(|d| &d.0))
            .copied();
        let mut captions = details
            .data
            .iter()
            .map(|d| d.2.as_ref().map_or(0, String::len))
            .chain(
                [
                    s.style.name.as_ref(),
                    s.grand_total_caption.as_ref(),
                    t.source_name.as_ref(),
                    t.source_sheet.as_ref(),
                    Some(&r.data_caption),
                ]
                .into_iter()
                .flatten()
                .map(String::len),
            );
        if !labels.admit(&t.field_names, &mut indexes, &mut captions) {
            return Ok(binding(&view, sheet));
        }
    }
    let row = details.rows.first();
    let outer = row.or_else(|| details.columns.first());
    for (i, f) in details.fields.into_iter().enumerate() {
        if !f.axis {
            continue;
        }
        let name = &t.field_names[i];
        if let Some(sort) = f.sort {
            r.sorted_fields.push((name.clone(), sort));
        }
        if f.collapsed {
            r.collapsed_fields.push(name.clone());
        }
        if row.is_some_and(|&x| x as usize == i) {
            s.blank_rows = Some(f.blank);
        }
        if outer.is_some_and(|&x| x as usize == i) {
            s.subtotals = Some(f.subtotal);
        }
    }
    let name = |index: u32| {
        t.field_names
            .get(index as usize)
            .cloned()
            .unwrap_or_else(|| format!("Field{index}"))
    };
    for (indexes, axis, roles) in [
        (details.rows, PivotAxis::Row, &mut t.row_fields),
        (details.columns, PivotAxis::Column, &mut t.column_fields),
        (details.pages, PivotAxis::Filter, &mut t.filter_fields),
    ] {
        for (index, position) in indexes.into_iter().zip(0..) {
            roles.push(PivotFieldRole {
                field_name: name(index),
                axis,
                position,
            });
        }
    }
    for (index, function, display_name) in details.data {
        t.data_fields.push(PivotDataField {
            field_name: name(index),
            function,
            display_name,
        });
    }
    Ok(r)
}

impl Details {
    // An unreadable optional field must not hide the original view binding.
    pub(super) fn observe(&mut self, record: Record<'_>, limits: Limits) {
        if !self.incomplete
            && (!self.balanced(record.kind()) || self.decode(record, limits).is_err())
        {
            self.incomplete = true;
        }
    }

    // A missing collection can otherwise look like an empty axis, or a
    // doubled field can shift every heading that follows. Check nesting
    // only when the caller wants details, never during formula discovery.
    fn balanced(&mut self, k: Kind) -> bool {
        use kind::*;
        static GROUPS: &[(Kind, Kind)] = &[
            (BEGIN_SXVI, END_SXVI),
            (BEGIN_SXVIS, END_SXVIS),
            (BEGIN_SXVD, END_SXVD),
            (BEGIN_SXVDS, END_SXVDS),
            (BEGIN_SXLI, END_SXLI),
            (BEGIN_ISXVIS, END_ISXVIS),
            (BEGIN_SX_VIEW, END_SX_VIEW),
            (BEGIN_SX_LOCATION, END_SX_LOCATION),
            (BEGIN_ISXVD_RWS, END_ISXVD_RWS),
            (BEGIN_ISXVD_COLS, END_ISXVD_COLS),
            (BEGIN_SXLI_RWS, END_SXLI_RWS),
            (BEGIN_SXLI_COLS, END_SXLI_COLS),
            (BEGIN_SXPI, END_SXPI),
            (BEGIN_SXPIS, END_SXPIS),
            (BEGIN_SXDI, END_SXDI),
            (BEGIN_SXDIS, END_SXDIS),
            (BEGIN_SX_FORMAT, END_SX_FORMAT),
            (BEGIN_SX_FORMATS, END_SX_FORMATS),
            (BEGIN_SX_CRT_FORMAT, END_SX_CRT_FORMAT),
            (BEGIN_SX_CRT_FORMATS, END_SX_CRT_FORMATS),
            (BEGIN_SX_COND_FMT, END_SX_COND_FMT),
            (BEGIN_SX_COND_FMTS, END_SX_COND_FMTS),
            (BEGIN_PRULE, END_PRULE),
            (BEGIN_PR_FILTERS, END_PR_FILTERS),
            (BEGIN_PR_FILTER, END_PR_FILTER),
            (BEGIN_PRF_ITEM, END_PRF_ITEM),
            (BEGIN_SX_FILTERS, END_SX_FILTERS),
            (BEGIN_SX_FILTER, END_SX_FILTER),
            (BEGIN_A_FILTER, END_A_FILTER),
            (BEGIN_FILTER_COLUMN, END_FILTER_COLUMN),
            (BEGIN_FILTERS, END_FILTERS),
            (BEGIN_CUSTOM_FILTERS, END_CUSTOM_FILTERS),
            (BEGIN_SX_VIEW14, END_SX_VIEW14),
            (BEGIN_SX_VIEW16, END_SX_VIEW16),
            (AC_BEGIN, AC_END),
            (FRT_BEGIN, FRT_END),
        ];
        if self.ends.last() == Some(&k) {
            self.ends.pop();
        } else if let Some(&(begin, end)) = GROUPS.iter().find(|&&(a, b)| a == k || b == k) {
            if k != begin
                || self.ends.len() == 64
                || (!matches!(k, AC_BEGIN | FRT_BEGIN) && self.ends.contains(&end))
            {
                return false;
            }
            self.ends.push(end);
        }
        true
    }

    fn decode(&mut self, record: Record<'_>, limits: Limits) -> Result<()> {
        use Function::*;
        static FUNCTIONS: &[Function] = &[
            Sum, Count, Average, Max, Min, Product, CountNums, StdDev, StdDevP, Var, VarP,
        ];
        let mut c = Cursor::new(record.payload(), "PivotTable", limits);
        let r = &mut self.report;
        match record.kind() {
            kind::BEGIN_SX_VIEW => {
                let b = c.read_bytes(32)?;
                let s = &mut r.settings;
                s.row_grand_totals = Some(b[5] & 32 != 0);
                s.col_grand_totals = Some(b[5] & 64 != 0);
                s.layout = Some(if b[8] & 16 == 0 {
                    Layout::Classic
                } else if b[8] & 1 != 0 {
                    Layout::Compact
                } else if b[8] & 2 != 0 {
                    Layout::Outline
                } else {
                    Layout::Tabular
                });
                r.data_on_rows = b[12] == 1;
                let units = c.read_u32()?;
                c.skip((units as usize).saturating_mul(2))?;
                if b[6] & 8 != 0 {
                    r.data_caption = c.read_wide_string()?;
                }
                if b[6] & 16 != 0 {
                    s.grand_total_caption = Some(c.read_wide_string()?);
                }
            },
            kind::TABLE_STYLE_CLIENT => {
                let b = c.read_u16()?;
                let s = &mut r.settings.style;
                s.show_last_column = Some(b & 2 != 0);
                s.show_row_stripes = Some(b & 4 != 0);
                s.show_col_stripes = Some(b & 8 != 0);
                s.show_row_headers = Some(b & 16 != 0);
                s.show_col_headers = Some(b & 32 != 0);
                // Excel also uses a present, zero-length string for no style.
                s.name = c
                    .read_nullable_wide_string()?
                    .filter(|name| !name.is_empty());
            },
            kind::END_SXVD => self.in_field = false,
            kind::BEGIN_SXVD => {
                self.in_field = true;
                let b = c.read_bytes(20)?;
                let axis = b[0] & 3 != 0;
                r.axis_as_data_field |= axis && b[0] & 8 != 0;
                // Excel writes fAscendSort for ascending order.
                let sort = (b[9] & 16 != 0).then_some(if b[9] & 32 != 0 {
                    SortType::Ascending
                } else {
                    SortType::Descending
                });
                let names = &mut r.table.field_names;
                names.push(if b[3] & 32 != 0 {
                    c.read_wide_string()?
                } else {
                    format!("Field{}", names.len())
                });
                self.fields.push(Field {
                    axis,
                    subtotal: b[1] & 1 != 0,
                    blank: b[8] & 128 != 0,
                    collapsed: false,
                    sort,
                });
            },
            kind::BEGIN_SXVI if self.in_field => {
                if let Some(field) = self.fields.last_mut() {
                    field.collapsed |= c.read_bytes(2)?[1] & 2 != 0;
                }
            },
            kind::SXVD14 if self.in_field => {
                if self.fields.last().is_some_and(|f| f.axis) {
                    c.skip(4)?;
                    r.repeat_labels |= c.read_bool32()?;
                }
            },
            kind::BEGIN_ISXVD_RWS | kind::BEGIN_ISXVD_COLS => {
                let (axis, fields) = if record.kind() == kind::BEGIN_ISXVD_RWS {
                    (PivotAxis::Row, &mut self.rows)
                } else {
                    (PivotAxis::Column, &mut self.columns)
                };
                let count = c.read_u32()?;
                if count as usize > c.remaining() / 4 || fields.len() + count as usize > 16_385 {
                    return Err(Error::InvalidFormat("invalid PivotTable axis field count"));
                }
                for i in 0..count {
                    match c.read_u32()? {
                        0xffff_fffe => r.table.data_layout = Some((axis, i as usize)),
                        index => fields.push(index),
                    }
                }
            },
            kind::BEGIN_SXPI => self.pages.push(c.read_u32()?),
            kind::BEGIN_SXDI => {
                let index = c.read_u32()?;
                let function = FUNCTIONS
                    .get(c.read_u32()? as usize)
                    .copied()
                    .unwrap_or(Custom);
                c.skip(12)?;
                let id = c.read_u32()?;
                // Excel saves General as zero here and omits numFmtId in XML.
                r.number_formats
                    .push((id != 0 && id != u32::MAX).then_some(id));
                let display = if c.read_bool8()? {
                    Some(c.read_wide_string()?)
                } else {
                    None
                };
                self.data.push((index, function, display));
            },
            _ => {},
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::raw::Encoder;

    #[test]
    fn extensions_cannot_override_the_view_or_cache() {
        let mut out = Encoder::new(Vec::new(), Limits::DEFAULT);
        let mut view = vec![0; 32];
        Encoder::new(&mut view, Limits::DEFAULT)
            .write_wide_string("Sales")
            .unwrap();
        out.write_record(kind::BEGIN_SX_VIEW, &view).unwrap();
        let mut field = [0; 20];
        field[0] = 1;
        out.write_record(kind::BEGIN_SXVD, &field).unwrap();
        out.write_record(kind::TABLE_STYLE_CLIENT, &[0x30, 0, 1, 0, 0, 0, b'A', 0])
            .unwrap();
        out.write_record(kind::FRT_BEGIN, &[0; 4]).unwrap();
        out.write_record(kind::SXVD14, &[0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0])
            .unwrap();
        out.write_record(kind::AC_BEGIN, &[0; 6]).unwrap();
        out.write_record(kind::TABLE_STYLE_CLIENT, &[0, 0, 1, 0, 0, 0, b'B', 0])
            .unwrap();
        out.write_record(kind::AC_END, &[]).unwrap();
        out.write_record(kind::BEGIN_SX_LOCATION, &[0; 36]).unwrap();
        out.write_record(kind::FRT_END, &[]).unwrap();
        out.write_record(kind::END_SXVD, &[]).unwrap();
        out.write_record(kind::END_SX_VIEW, &[]).unwrap();

        let mut cache = Encoder::new(Vec::new(), Limits::DEFAULT);
        cache
            .write_record(kind::BEGIN_PIVOT_CACHE_DEF, &[0; 4])
            .unwrap();
        cache.write_record(kind::AC_BEGIN, &[0; 6]).unwrap();
        cache.write_record(kind::BEGIN_PCD_FIELD, &[0; 24]).unwrap();
        cache.write_record(kind::AC_END, &[]).unwrap();
        let mut heading = vec![0; 20];
        Encoder::new(&mut heading, Limits::DEFAULT)
            .write_wide_string("Date")
            .unwrap();
        cache.write_record(kind::BEGIN_PCD_FIELD, &heading).unwrap();
        let bytes = out.finish();
        let report = read(
            &bytes,
            Some(&cache.finish()),
            "Report",
            Limits::DEFAULT,
            &LabelBudget::new(),
        )
        .unwrap();
        assert_eq!(report.settings.style.name.as_deref(), Some("A"));
        assert!(report.repeat_labels);
        assert!(report.table.location_ref.is_empty());
        assert_eq!(report.table.field_names, ["Date"]);

        // Recovering the view inside an unclosed outer wrapper must not
        // expose the fake location in the closed inner wrapper.
        let mut damaged = Vec::new();
        Encoder::new(&mut damaged, Limits::DEFAULT)
            .write_record(kind::AC_BEGIN, &[0; 6])
            .unwrap();
        damaged.extend_from_slice(&bytes);
        let report = read(
            &damaged,
            None,
            "Report",
            Limits::DEFAULT,
            &LabelBudget::new(),
        )
        .unwrap();
        assert_eq!(report.table.name, "Sales");
        assert!(report.table.location_ref.is_empty());
        assert!(report.settings.layout.is_none());
    }

    #[test]
    fn malformed_field_keeps_the_original_binding() {
        let mut out = Encoder::new(Vec::new(), Limits::DEFAULT);
        let mut view = vec![0; 32];
        view[28] = 17;
        Encoder::new(&mut view, Limits::DEFAULT)
            .write_wide_string("Sales")
            .unwrap();
        out.write_record(kind::BEGIN_SX_VIEW, &view).unwrap();
        out.write_record(kind::BEGIN_SXVD, &[]).unwrap();
        out.write_record(kind::END_SX_VIEW, &[]).unwrap();
        let report = read(
            &out.finish(),
            None,
            "Report",
            Limits::DEFAULT,
            &LabelBudget::new(),
        )
        .unwrap();
        assert_eq!(report.table.name, "Sales");
        assert_eq!(report.table.cache_id, 17);
        assert!(report.table.location_ref.is_empty());
        assert!(report.settings.layout.is_none());
    }

    #[test]
    fn axis_order_captions_and_measure_formats_survive_without_a_cache() {
        let mut out = Encoder::new(Vec::new(), Limits::DEFAULT);
        let mut view = vec![0; 32];
        view[5] = 32;
        view[6] = 24;
        view[8] = 18;
        view[12] = 1;
        let mut names = Encoder::new(&mut view, Limits::DEFAULT);
        for text in ["Orders", "Amounts", "All"] {
            names.write_wide_string(text).unwrap();
        }
        out.write_record(kind::BEGIN_SX_VIEW, &view).unwrap();
        for index in 0..2 {
            let mut field = [0; 20];
            field[0] = 1;
            field[1] = index;
            field[8] = 128;
            field[9] = 16;
            out.write_record(kind::BEGIN_SXVD, &field).unwrap();
            out.write_record(kind::BEGIN_SXVI, &[0, 2, 0, 0, 0, 0, 0])
                .unwrap();
            out.write_record(kind::END_SXVI, &[]).unwrap();
            out.write_record(kind::END_SXVD, &[]).unwrap();
        }
        let mut rows = Vec::new();
        for index in [3i32, 1, -2, 0] {
            rows.extend_from_slice(&index.to_le_bytes());
        }
        out.write_record(kind::BEGIN_ISXVD_RWS, &rows).unwrap();
        out.write_record(kind::END_ISXVD_RWS, &[]).unwrap();
        let mut measure = [0; 25];
        measure[4] = 6;
        measure[20] = 14;
        out.write_record(kind::BEGIN_SXDI, &measure).unwrap();
        out.write_record(kind::END_SXDI, &[]).unwrap();
        out.write_record(kind::TABLE_STYLE_CLIENT, &[0x33, 0, 0, 0, 0, 0])
            .unwrap();
        out.write_record(kind::END_SX_VIEW, &[]).unwrap();
        let report = read(
            &out.finish(),
            None,
            "Sales",
            Limits::DEFAULT,
            &LabelBudget::new(),
        )
        .unwrap();
        assert!(report.settings.style.name.is_none());
        assert_eq!(report.settings.style.show_last_column, Some(true));
        assert_eq!(report.settings.layout, Some(Layout::Outline));
        assert_eq!(report.settings.grand_total_caption.as_deref(), Some("All"));
        assert_eq!(report.settings.subtotals, Some(true));
        assert_eq!(report.settings.blank_rows, Some(true));
        assert_eq!(report.table.row_fields[0].field_name, "Field1");
        assert_eq!(report.table.data_layout, Some((PivotAxis::Row, 1)));
        assert_eq!(report.collapsed_fields, ["Field0", "Field1"]);
        assert_eq!(report.sorted_fields[0].1, SortType::Descending);
        assert_eq!(report.table.data_fields[0].function, Function::CountNums);
        assert_eq!(report.number_formats, [Some(14)]);
    }
}
