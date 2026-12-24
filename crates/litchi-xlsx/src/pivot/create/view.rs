//! Bind headings to cache columns and build the view's field and item lists.

use super::{Create, Source, bad, calculate::Axis, unsupported};
use crate::Result;
use crate::pivot::{
    AxisType, ItemType, Layout,
    fields::{AxisField, AxisItem, DataField, Field, FieldItem, PageField, Subtotal},
    styles::{Location, TableLayout},
    writer::{TableDefinition, write_pivot_table_with_layout},
};

#[derive(Default)]
pub(super) struct View {
    pub location: Location,
    fields: Vec<Field>,
    pub rows: Vec<AxisField>,
    pub cols: Vec<AxisField>,
    pub pages: Vec<PageField>,
    pub data: Vec<DataField>,
    pub row_items: Vec<AxisItem>,
    pub col_items: Vec<AxisItem>,
}

impl View {
    pub(super) fn bind(
        source: &Source,
        request: &Create,
        layout: Layout,
        subtotals: bool,
    ) -> Result<Self> {
        let columns = &source.cache.cache_fields;
        let find = |key, name: &str| {
            columns
                .iter()
                .position(|c| crate::sheet::equivalent(&c.name, name))
                .ok_or_else(|| bad(key, "pivot field is not a source heading"))
        };
        if request.values.is_empty() || request.values.len() > 256 {
            return Err(bad(
                "values",
                "a pivot requires between one and 256 measures",
            ));
        }
        let mut view = Self {
            fields: vec![
                Field {
                    show_all: false,
                    compact: layout == Layout::Compact,
                    outline: layout != Layout::Tabular,
                    subtotal_top: layout != Layout::Tabular,
                    ..Field::default()
                };
                columns.len()
            ],
            ..Default::default()
        };
        for (key, axis, names) in [
            ("rows", AxisType::AxisRow, &request.rows),
            ("cols", AxisType::AxisCol, &request.cols),
            ("filters", AxisType::AxisPage, &request.filters),
        ] {
            if names.len() > 256 {
                return Err(bad(key, "too many pivot fields"));
            }
            for name in names {
                let i = find(key, name)?;
                let field = &mut view.fields[i];
                if field.axis.replace(axis.clone()).is_some() {
                    return Err(bad(key, "a pivot field cannot appear on two axes"));
                }
                let x = i as u32;
                match axis {
                    AxisType::AxisRow => view.rows.push(AxisField { x }),
                    AxisType::AxisCol => view.cols.push(AxisField { x }),
                    _ => view.pages.push(PageField {
                        fld: x,
                        item: None,
                        hier: None,
                        name: None,
                        cap: None,
                    }),
                }
                field.num_fmt_id = columns[i].num_fmt_id;
                field.default_subtotal = subtotals || axis == AxisType::AxisPage;
                for j in 0..columns[i].shared_items.len() {
                    field.items.push(FieldItem {
                        index: Some(j as u32),
                        ..FieldItem::default()
                    });
                }
                if field.default_subtotal && axis != AxisType::AxisPage {
                    field.items.push(FieldItem {
                        item_type: ItemType::Default,
                        ..FieldItem::default()
                    });
                }
            }
        }
        for (name, subtotal) in &request.values {
            let i = find("values", name)?;
            // Calc aliases the third measure on a single source column to
            // the first when refreshing the pivot.
            if view.data.iter().filter(|d| d.fld as usize == i).count() >= 2 {
                return Err(unsupported(
                    "values",
                    "use at most two measures per source field",
                ));
            }
            let function = match subtotal {
                Subtotal::Sum => "Sum",
                Subtotal::Count => "Count",
                Subtotal::Min => "Min",
                Subtotal::Max => "Max",
                Subtotal::CountNums => "Count Numbers",
                Subtotal::Product => "Product",
                Subtotal::Average => "Average",
                Subtotal::Var => "Var",
                Subtotal::VarP => "Varp",
                Subtotal::StdDev => "StdDev",
                Subtotal::StdDevP => "StdDevp",
            };
            let caption = format!("{function} of {}", columns[i].name);
            if view.data.iter().any(|d| d.name.as_ref() == Some(&caption))
                || find("values", &caption).is_ok()
            {
                return Err(bad("values", "duplicate pivot caption"));
            }
            if caption.encode_utf16().count() > 255 {
                return Err(unsupported("values", "pivot caption is too long"));
            }
            view.fields[i].data_field = Some(true);
            view.data.push(DataField {
                name: Some(caption),
                fld: i as u32,
                subtotal: *subtotal,
                base_field: 0,
                base_item: 0,
                ..Default::default()
            });
        }
        Ok(view)
    }

    pub(super) fn xml(mut self, name: &str, cache_id: u32, request: &Create) -> Result<String> {
        if self.data.len() > 1 {
            self.cols.push(AxisField::DATA_LAYOUT);
        }
        let s = &request.settings;
        let layout = TableLayout {
            compact: self.fields[0].compact,
            compact_data: self.fields[0].compact,
            outline: self.fields[0].outline,
            outline_data: self.fields[0].outline,
            row_grand_totals: s.row_grand_totals.unwrap_or(true),
            col_grand_totals: s.col_grand_totals.unwrap_or(true),
            grand_total_caption: s.grand_total_caption.as_deref(),
            grid_drop_zones: false,
            show_drill: request.show_drill.unwrap_or(true),
            ..Default::default()
        };
        let mut style = s.style.clone();
        style.name.get_or_insert_with(|| "PivotStyleLight16".into());
        let definition = TableDefinition {
            name,
            cache_id,
            location: &self.location,
            pivot_fields: &self.fields,
            row_fields: &self.rows,
            col_fields: &self.cols,
            page_fields: &self.pages,
            data_fields: &self.data,
            row_items: &self.row_items,
            col_items: &self.col_items,
            filters: &[],
            style: Some(&style),
        };
        write_pivot_table_with_layout(&definition, &layout, None)
    }
}

// Excel encodes a repeated prefix in r, then indexes the remaining fields
// relative to their pivotField/items. Values use a final synthetic field.
pub(super) fn items(
    axis: &Axis,
    order: &[usize],
    depth: usize,
    outline: bool,
    measures: usize,
) -> Vec<AxisItem> {
    let mut out = Vec::new();
    let mut previous: &[u32] = &[];
    for &id in order {
        let path = axis.path(id);
        for i in 0..measures {
            let mut item = AxisItem {
                i: i as u32,
                ..Default::default()
            };
            if id == 0 && depth > 0 {
                item.item_type = ItemType::Grand;
            } else {
                let repeated = if path.len() < depth && !outline {
                    item.item_type = ItemType::Default;
                    path.len().saturating_sub(1)
                } else {
                    path.iter()
                        .zip(previous)
                        .take_while(|(a, b)| a == b)
                        .count()
                };
                item.r = repeated as u32;
                item.x.extend_from_slice(&path[repeated..]);
                if measures > 1 {
                    item.x.push(i as u32);
                }
            }
            previous = path;
            out.push(item);
        }
        if path.len() < depth && !outline {
            previous = &path[..path.len().saturating_sub(1)];
        }
    }
    out
}
