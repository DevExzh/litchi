//! Bind headings to cache columns and build the view's field and item lists.

use std::collections::HashMap;

use super::keep::{Keep, Kept};
use super::selection::Order;
use super::source::identity;
use super::{Create, Source, bad, calculate::Axis, unsupported};
use crate::pivot::{
    AxisType, ItemType, Layout,
    fields::{AxisField, AxisItem, DataField, Field, FieldItem, PageField, Subtotal},
    styles::{Location, TableLayout},
    writer::{TableDefinition, write_pivot_table_with_layout},
};
use crate::sheet::key as fold;
use crate::{Error, Result};

#[derive(Default)]
pub(in crate::pivot) struct View {
    pub location: Location,
    pub(super) filters: String,
    pub fields: Vec<Field>,
    pub rows: Vec<AxisField>,
    pub cols: Vec<AxisField>,
    pub pages: Vec<PageField>,
    pub data: Vec<DataField>,
    // The cell format of each measure.
    pub styles: Vec<Option<u32>>,
    // Position of each shared item in the sorted items of an axis field.
    pub ranks: Vec<Vec<u32>>,
    pub row_items: Vec<AxisItem>,
    pub col_items: Vec<AxisItem>,
}

/// The shared items of a field in the order of its report. Members in the
/// usual order take in new ones at their place. After another order the new
/// ones follow.
#[inline(never)]
fn order(source: &Source, i: usize, kept: Option<&Kept>, sort: Order) -> Vec<u32> {
    let mut sorted = source.sorted(i, sort != Order::Manual && sort.custom(), &[]);
    if sort != Order::Manual {
        if sort.direction() == crate::pivot::SortType::Descending {
            let blank = sorted.last().is_some_and(|&idx| {
                matches!(
                    source.cache.cache_fields[i].shared_items[idx as usize],
                    crate::pivot::cache::Item::Missing
                )
            });
            let end = sorted.len() - usize::from(blank);
            sorted[..end].reverse();
        }
        return sorted;
    }
    let Some(kept) = kept.filter(|kept| !kept.members.is_empty()) else {
        return sorted;
    };
    let items = &source.cache.cache_fields[i].shared_items;
    let mut added: HashMap<_, _> = (items.iter().zip(0u32..))
        .map(|(item, index)| (identity(item), index))
        .collect();
    let mut stored: Vec<_> = (kept.members.iter())
        .filter_map(|member| added.remove(member))
        .collect();
    let mut new = vec![false; items.len()];
    for item in added.into_values() {
        new[item as usize] = true;
    }
    if sorted.iter().filter(|&&i| !new[i as usize]).eq(&stored) {
        return sorted;
    }
    stored.extend(sorted.iter().filter(|&&i| new[i as usize]));
    stored
}

#[cold]
#[inline(never)]
fn misused(key: &'static str, name: &str, reason: &'static str) -> Error {
    let name = name.to_owned();
    Error::PivotField { key, name, reason }
}

impl View {
    #[inline(never)]
    pub(super) fn bind(
        source: &Source,
        request: &Create,
        layout: Layout,
        keep: &Keep,
    ) -> Result<Self> {
        let settings = &request.settings;
        let new = keep.fields.is_empty();
        let columns = &source.cache.cache_fields;
        let find = |key, name: &str| {
            let Some(i) = source.locate(name) else {
                if key == "values" {
                    return Err(misused(
                        key,
                        name,
                        "expected a source heading and a known aggregate; after a heading that ends in \
                         an aggregate, add another one, as in A:sum:sum",
                    ));
                }
                if name
                    .split_once(':')
                    .is_some_and(|(n, _)| source.locate(n).is_some())
                {
                    return Err(unsupported(key, "grouping expressions are unavailable"));
                }
                return Err(misused(key, name, "pivot field is not a source heading"));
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
        for column in columns {
            let kept = keep.fields.get(&fold(&column.name));
            let mut field = kept.map_or_else(Field::default, |kept| kept.field.clone());
            if !matches!(
                field.axis.take(),
                Some(AxisType::AxisRow | AxisType::AxisCol)
            ) {
                field.subtotal_top = true;
            }
            field.show_all = false;
            field.compact = layout == Layout::Compact;
            field.outline = layout != Layout::Tabular;
            view.fields.push(field);
        }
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
                    return Err(misused(
                        key,
                        name,
                        "a pivot field cannot appear on two axes",
                    ));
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
                field.num_fmt_id = columns[i].num_fmt_id.or(field.num_fmt_id);
                // Excel requires the default item wherever the flag is set,
                // which it always is on a report filter.
                let kept = keep.fields.get(&fold(&columns[i].name));
                let on_axis = (kept.and_then(|kept| kept.field.axis.as_ref()))
                    .is_some_and(|axis| *axis != AxisType::AxisPage);
                // On a stored report this setting is for the outer fields.
                let first = names.first() == Some(name);
                field.default_subtotal = axis == AxisType::AxisPage
                    || (settings.default_subtotal)
                        .or(settings.subtotals.filter(|_| new || first))
                        .or(Some(field.default_subtotal).filter(|_| on_axis))
                        .or(keep.subtotal)
                        .unwrap_or(true);
                view.ranks[i].resize(columns[i].shared_items.len(), 0);
                let sort = request
                    .selection
                    .order
                    .filter(|o| axis != AxisType::AxisPage && !o.by_value())
                    .unwrap_or_default();
                field.sort_type = sort.direction();
                let kept = kept.filter(|_| !request.selection.order.is_some_and(Order::by_value));
                for (position, index) in order(source, i, kept, sort).into_iter().enumerate() {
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
        let mut kept: Vec<_> = keep.measures.iter().collect();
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
            // The same measure keeps its caption and number format.
            let field = fold(&columns[i].name);
            let old = (kept.iter())
                .position(|old| old.subtotal == *subtotal && old.field == field)
                .map(|at| kept.remove(at));
            let base = (old.and_then(|old| old.caption.clone()))
                .unwrap_or_else(|| format!("{function} of {}", columns[i].name));
            let mut caption = base.clone();
            let mut folded = fold(&caption);
            let mut suffix = 1;
            while captions.contains(&folded) || source.headings.contains_key(&folded) {
                suffix += 1;
                caption = format!("{base}{suffix}");
                folded = fold(&caption);
            }
            captions.push(folded);
            if caption.encode_utf16().count() > 255 {
                return Err(unsupported("values", "pivot caption is too long"));
            }
            view.fields[i].data_field = Some(true);
            let display = request
                .displays
                .get(view.data.len())
                .copied()
                .unwrap_or_default();
            let base_field = if display.relative() {
                if view.rows.len() != 1 {
                    return Err(unsupported(
                        "showDataAs",
                        "relative calculations need one row field",
                    ));
                }
                view.rows[0].x as i32
            } else {
                0
            };
            view.data.push(DataField {
                name: Some(caption),
                fld: i as u32,
                subtotal: *subtotal,
                show_data_as: display.xml().into(),
                base_field,
                base_item: 0,
                num_fmt_id: old.and_then(|old| old.number_format),
            });
            view.styles.push(old.and_then(|old| old.style));
        }
        Ok(view)
    }

    /// Which fields of an axis show subtotals.
    pub(super) fn subtotals(&self, axis: &[AxisField]) -> Vec<bool> {
        axis.iter()
            .map(|field| self.fields[field.x as usize].default_subtotal)
            .collect()
    }

    /// The shared item at a position of an axis field.
    pub(super) fn member(&self, field: u32, position: u32) -> usize {
        self.fields[field as usize].items[position as usize]
            .index
            .unwrap_or_default() as usize
    }

    pub(in crate::pivot) fn xml(
        mut self,
        name: &str,
        cache_id: u32,
        request: &Create,
    ) -> Result<String> {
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
            merge_item: s.merge_labels.unwrap_or(false),
            grid_drop_zones: false,
            custom_list_sort: request.selection.order.unwrap_or_default().custom(),
            show_drill: request.show_drill.unwrap_or(true),
            ..Default::default()
        };
        let outer = [
            self.rows.first().map(|f| f.x),
            self.cols
                .first()
                .filter(|_| !request.cols.is_empty())
                .map(|f| f.x),
        ];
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
        let mut xml = write_pivot_table_with_layout(&definition, &layout, None)?;
        if !self.filters.is_empty() {
            xml.insert_str(xml.len() - "</pivotTableDefinition>".len(), &self.filters);
        }
        if s.repeat_labels == Some(true) {
            let change = crate::pivot::Settings {
                repeat_labels: Some(true),
                ..Default::default()
            };
            let (bytes, _) =
                crate::pivot::reader::reports::rewrite(xml.as_bytes(), &change, outer)?;
            return String::from_utf8(bytes).map_err(crate::error::malformed);
        }
        Ok(xml)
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
