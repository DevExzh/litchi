//! Bind headings to cache columns and build the view's field and item lists.

use super::{Create, Source, bad, calculate::Axis, unsupported};
use crate::Result;
use crate::pivot::{
    AxisType, ItemType, Layout,
    cache::Field as CacheField,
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
    // Position of each shared item in the sorted items of an axis field.
    pub ranks: Vec<Vec<u32>>,
    pub row_items: Vec<AxisItem>,
    pub col_items: Vec<AxisItem>,
}

impl View {
    #[inline(never)]
    pub(super) fn bind(
        source: &Source,
        request: &Create,
        layout: Layout,
        subtotals: bool,
    ) -> Result<Self> {
        let columns = &source.cache.cache_fields;
        // A field is named by its heading, with or without the blanks around
        // it, or by its zero-based column number.
        let locate = |name: &str| {
            let exact = source.headings.get(&crate::sheet::key(name));
            exact
                .map(|&i| i as usize)
                .or_else(|| {
                    let name = crate::sheet::key(name.trim());
                    let same = |c: &CacheField| crate::sheet::key(c.name.trim()) == name;
                    columns.iter().position(same)
                })
                .or_else(|| name.parse().ok().filter(|&i| i < columns.len()))
        };
        let find = |key, name: &str| {
            let Some(i) = locate(name) else {
                if key == "values" {
                    return Err(bad(key, "expected a source heading and a known aggregate"));
                }
                if name
                    .split_once(':')
                    .is_some_and(|(n, _)| locate(n).is_some())
                {
                    return Err(unsupported(key, "grouping expressions are unavailable"));
                }
                return Err(bad(key, "pivot field is not a source heading"));
            };
            if source.unusable[i] {
                return Err(unsupported(
                    key,
                    "the source column has cells without a saved value",
                ));
            }
            Ok(i)
        };
        if request.values.is_empty() || request.values.len() > 256 {
            return Err(bad(
                "values",
                "a pivot requires between one and 256 measures",
            ));
        }
        let mut view = Self::default();
        view.ranks.resize_with(columns.len(), Vec::new);
        view.fields.resize_with(columns.len(), || Field {
            show_all: false,
            compact: layout == Layout::Compact,
            outline: layout != Layout::Tabular,
            subtotal_top: layout != Layout::Tabular,
            ..Field::default()
        });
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
                if field.axis.as_ref() == Some(&axis) {
                    continue;
                }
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
                // Excel requires the default item wherever the flag is set,
                // which it always is on a report filter.
                field.default_subtotal = subtotals || axis == AxisType::AxisPage;
                view.ranks[i].resize(columns[i].shared_items.len(), 0);
                for (position, index) in source.sorted(i).into_iter().enumerate() {
                    view.ranks[i][index as usize] = position as u32;
                    field.items.push(FieldItem {
                        index: Some(index),
                        ..FieldItem::default()
                    });
                }
                if field.default_subtotal {
                    field.items.push(FieldItem {
                        item_type: ItemType::Default,
                        ..FieldItem::default()
                    });
                }
            }
        }
        let mut captions = Vec::new();
        for (name, subtotal) in &request.values {
            let i = find("values", name)?;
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
            // Excel numbers a caption that a field or measure already has.
            let base = format!("{function} of {}", columns[i].name);
            let mut caption = base.clone();
            let mut folded = crate::sheet::key(&caption);
            let mut suffix = 1;
            while captions.contains(&folded) || source.headings.contains_key(&folded) {
                suffix += 1;
                caption = format!("{base}{suffix}");
                folded = crate::sheet::key(&caption);
            }
            captions.push(folded);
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

    /// The shared item at a position of an axis field.
    pub(super) fn member(&self, field: u32, position: u32) -> usize {
        self.fields[field as usize].items[position as usize]
            .index
            .unwrap_or_default() as usize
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
        // Absent flags mean false to Excel, which stores all five and turns
        // on both headers and the last column in a new report.
        for (flag, default) in [
            (&mut style.show_row_headers, true),
            (&mut style.show_col_headers, true),
            (&mut style.show_row_stripes, false),
            (&mut style.show_col_stripes, false),
            (&mut style.show_last_column, true),
        ] {
            flag.get_or_insert(default);
        }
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
                // Totals name their measure in i alone.
                if measures > 1 && path.len() == depth {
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
