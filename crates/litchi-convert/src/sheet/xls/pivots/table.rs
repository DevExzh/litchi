use litchi_xls::{
    PivotAxis, PivotAxisField, PivotDataItem, PivotFunction, PivotLayoutLine, PivotPageSelection,
    PivotTable, PivotViewField,
};
use litchi_xlsx::pivot::fields::{
    AxisField, AxisItem, DataField, Field, FieldItem, PageField, Subtotal,
};
use litchi_xlsx::pivot::styles::{Location, Style, TableLayout};
use litchi_xlsx::pivot::writer::TableDefinition;
use litchi_xlsx::pivot::{AxisType, ItemType, SortType};

use super::{Mapped, unsupported};
use crate::sheet::model::Range;

pub(super) struct Table<'a> {
    name: &'a str,
    location: Location,
    pub(super) layout: TableLayout<'a>,
    fields: Vec<Field>,
    rows: Vec<AxisField>,
    columns: Vec<AxisField>,
    pages: Vec<PageField>,
    data: Vec<DataField>,
    row_items: Vec<AxisItem>,
    col_items: Vec<AxisItem>,
    style: Option<Style>,
}

impl<'a> Table<'a> {
    pub(super) fn from_xls(source: &'a PivotTable) -> Mapped<Self> {
        let view = &source.view;
        if view.name.is_empty() {
            return Err(unsupported("empty PivotTable name"));
        }
        let offset = |absolute: u16, first: u16| {
            absolute
                .checked_sub(first)
                .map(u32::from)
                .ok_or_else(|| unsupported("PivotTable headers or body precede the output range"))
        };
        let ext = source.extension.as_ref();
        let ex9 = source.view_ex9.as_ref();
        let location = Location {
            reference: Range::new(
                view.first_row.into(),
                view.first_col.into(),
                view.last_row.into(),
                view.last_col.into(),
            )
            .text(),
            first_header_row: offset(view.first_header_row, view.first_row)?,
            first_data_row: offset(view.first_data_row, view.first_row)?,
            first_data_col: offset(view.first_data_col, view.first_col)?,
            row_page_count: ext.map(|e| e.page_rows.into()),
            col_page_count: ext.map(|e| e.page_cols.into()),
        };
        let mut layout = TableLayout {
            data_caption: &view.data_field_name,
            data_on_rows: view.data_axis == PivotAxis::Row,
            data_position: (view.data_position != u16::MAX).then(|| view.data_position.into()),
            row_grand_totals: view.flags & 1 != 0,
            col_grand_totals: view.flags & 2 != 0,
            use_auto_formatting: view.flags & 8 != 0,
            apply_number_formats: Some(view.flags & 0x10 != 0),
            apply_font_formats: Some(view.flags & 0x20 != 0),
            apply_alignment_formats: Some(view.flags & 0x40 != 0),
            apply_border_formats: Some(view.flags & 0x80 != 0),
            apply_pattern_formats: Some(view.flags & 0x100 != 0),
            apply_width_height_formats: Some(view.flags & 0x200 != 0),
            auto_format_id: Some(
                ex9.filter(|e| e.auto_format_index != 1)
                    .map_or(view.auto_format_index, |e| e.auto_format_index)
                    .into(),
            ),
            grand_total_caption: ex9
                .map(|e| e.grand_total_name.as_str())
                .filter(|s| !s.is_empty()),
            field_print_titles: ex9.is_some_and(|e| e.view_flags & 2 != 0),
            item_print_titles: ex9.is_some_and(|e| e.view_flags & 32 != 0),
            ..TableLayout::default()
        };
        if let Some(e) = ext {
            if e.format_count != 0 {
                return Err(unsupported("PivotTable differential formatting rules"));
            }
            if e.select_count != 0 {
                return Err(unsupported("PivotTable selection rules"));
            }
            if [
                e.page_field_style.as_ref(),
                e.table_style.as_ref(),
                e.vacate_style.as_ref(),
            ]
            .into_iter()
            .flatten()
            .any(|s| !s.is_empty())
            {
                return Err(unsupported("PivotTable uses named cell styles"));
            }
            layout.tag = e.tag.as_deref();
            layout.enable_wizard = e.flags & (1 << 16) != 0;
            layout.enable_field_properties = e.flags & (1 << 18) != 0;
            layout.error_caption = e.error_string.as_deref();
            layout.missing_caption = e.null_string.as_deref();
            layout.page_over_then_down = e.flags & 1 != 0;
            layout.page_wrap = (e.flags >> 1) & 0xff;
            layout.enable_drill = e.flags & (1 << 17) != 0;
            layout.preserve_formatting = e.flags & (1 << 19) != 0;
            layout.merge_item = e.flags & (1 << 20) != 0;
            layout.show_error = e.flags & (1 << 21) != 0;
            layout.show_missing = e.flags & (1 << 22) != 0;
            layout.subtotal_hidden_items = e.flags & (1 << 23) != 0;
        }
        let mut style = None;
        for e in &source.additional_extensions {
            match (e.class, e.kind) {
                // Identity, version stamps and end of the view.
                (0, 0 | 1 | 0xff) => {},
                (0, 2) => {
                    // The creation version precedes the option bits in SXDVer10Info.
                    let bits = extension_flags(&e.payload)? >> 8;
                    layout.show_items = bits & 1 != 0;
                    layout.edit_data = bits & 2 != 0;
                    layout.disable_field_list = bits & 4 != 0;
                    layout.show_multiple_label = bits & (1 << 6) != 0;
                    layout.show_data_dropdown = bits & (1 << 8) == 0;
                },
                (0, 0x19) => {
                    let bits = extension_flags(&e.payload)?;
                    layout.compact = bits & 1 != 0;
                    layout.outline = bits & 2 != 0;
                    layout.outline_data = bits & 4 != 0;
                    layout.compact_data = bits & 8 != 0;
                    layout.grid_drop_zones = bits & 16 == 0;
                    layout.multiple_field_filters = bits & (1 << 7) == 0;
                    layout.field_list_sort_ascending = bits & (1 << 8) != 0;
                    layout.custom_list_sort = bits & (1 << 10) == 0;
                    layout.show_drill = bits & (1 << 20) == 0;
                    layout.print_drill = bits & (1 << 21) != 0;
                    layout.show_data_tips = bits & (1 << 23) == 0;
                    layout.indent = bits >> 24 & 0x7f;
                    layout.show_headers = bits & (1 << 31) == 0;
                },
                (0, 0x1e) => style = Some(table_style(&e.payload)?),
                _ => return Err(unsupported("unsupported PivotTable view extension")),
            }
        }
        let axis = |fields: &[PivotAxisField]| {
            fields
                .iter()
                .map(|entry| match entry {
                    PivotAxisField::Field(index) => AxisField {
                        x: u32::from(*index),
                    },
                    PivotAxisField::DataLayout => AxisField::DATA_LAYOUT,
                })
                .collect()
        };
        Ok(Self {
            name: &view.name,
            location,
            layout,
            style,
            fields: source.fields.iter().map(field).collect::<Mapped<_>>()?,
            rows: axis(&source.row_fields),
            columns: axis(&source.column_fields),
            pages: source
                .page_entries
                .iter()
                .map(|p| PageField {
                    fld: p.field_index.into(),
                    item: match p.selection() {
                        PivotPageSelection::All => None,
                        PivotPageSelection::Item(i) => Some(i.into()),
                    },
                    name: None,
                    hier: None,
                    cap: None,
                })
                .collect(),
            data: source
                .data_items
                .iter()
                .map(data_field)
                .collect::<Mapped<_>>()?,
            row_items: source.row_lines.iter().map(line).collect::<Mapped<_>>()?,
            col_items: source
                .column_lines
                .iter()
                .map(line)
                .collect::<Mapped<_>>()?,
        })
    }

    pub(super) fn definition(&self, cache_id: u32) -> TableDefinition<'_> {
        TableDefinition {
            name: self.name,
            cache_id,
            location: &self.location,
            pivot_fields: &self.fields,
            row_fields: &self.rows,
            col_fields: &self.columns,
            page_fields: &self.pages,
            data_fields: &self.data,
            row_items: &self.row_items,
            col_items: &self.col_items,
            filters: &[],
            style: self.style.as_ref(),
        }
    }
}

fn extension_flags(data: &[u8]) -> Mapped<u32> {
    data.first_chunk()
        .copied()
        .map(u32::from_le_bytes)
        .ok_or_else(|| unsupported("truncated PivotTable extension flags"))
}

fn table_style(data: &[u8]) -> Mapped<Style> {
    // [MS-XLS] 2.4.273.107: six reserved bytes, flags, and an LPWideString.
    let Some((&[a, b, c, d], text)) = data.get(6..).and_then(|s| s.split_first_chunk::<4>()) else {
        return Err(unsupported("truncated PivotTable style"));
    };
    let flags = u16::from_le_bytes([a, b]);
    let (pairs, tail) = text.as_chunks::<2>();
    if !tail.is_empty() || pairs.len() != usize::from(u16::from_le_bytes([c, d])) {
        return Err(unsupported("invalid PivotTable style name length"));
    }
    let name = String::from_utf16(
        &pairs
            .iter()
            .copied()
            .map(u16::from_le_bytes)
            .collect::<Vec<_>>(),
    )
    .map_err(|_| unsupported("invalid PivotTable style name"))?;
    if !name.is_empty()
        && !["PivotStyleLight", "PivotStyleMedium", "PivotStyleDark"]
            .iter()
            .any(|prefix| {
                name.strip_prefix(prefix).is_some_and(|n| {
                    !n.starts_with('0')
                        && n.bytes().all(|b| b.is_ascii_digit())
                        && matches!(n.parse::<u8>(), Ok(1..=28))
                })
            })
    {
        return Err(unsupported("custom PivotTable style definition"));
    }
    Ok(Style {
        name: (!name.is_empty()).then_some(name),
        show_last_column: Some(flags & 2 != 0),
        show_row_stripes: Some(flags & 4 != 0),
        show_col_stripes: Some(flags & 8 != 0),
        show_row_headers: Some(flags & 16 != 0),
        show_col_headers: Some(flags & 32 != 0),
    })
}

fn field(src: &PivotViewField) -> Mapped<Field> {
    let axis = match src.axis.placement() {
        PivotAxis::Row => Some(AxisType::AxisRow),
        PivotAxis::Column => Some(AxisType::AxisCol),
        PivotAxis::Page => Some(AxisType::AxisPage),
        PivotAxis::None => None,
        _ => return Err(unsupported("unsupported PivotTable field axis")),
    };
    let subtotal = |mask| (src.subtotal_flags & mask != 0).then_some(true);
    let mut dest = Field {
        name: src.name.clone(),
        axis,
        data_field: src.axis.is_data().then_some(true),
        compact: false,
        default_subtotal: src.subtotal_flags & 1 != 0,
        sum_subtotal: subtotal(2),
        count_a_subtotal: subtotal(4),
        avg_subtotal: subtotal(8),
        max_subtotal: subtotal(16),
        min_subtotal: subtotal(32),
        product_subtotal: subtotal(64),
        count_subtotal: subtotal(128),
        std_dev_subtotal: subtotal(256),
        std_dev_p_subtotal: subtotal(512),
        var_subtotal: subtotal(1024),
        var_p_subtotal: subtotal(2048),
        ..Field::default()
    };
    for e in &src.additional_extensions {
        match (e.class, e.kind) {
            (0x17, 0 | 1 | 0xff) => {},
            (0x17, 0x19) => {
                let flags = extension_flags(&e.payload)?;
                dest.compact = flags & 8 != 0;
                dest.non_auto_sort_default = Some(flags & 16 != 0);
                dest.include_new_items_in_filter = Some(flags & 32 != 0);
            },
            _ => return Err(unsupported("unsupported PivotTable field extension")),
        }
    }
    if let Some(e) = &src.extension {
        let bits = e.flags;
        if bits & (1 << 13) != 0 {
            return Err(unsupported("calculated PivotTable field"));
        }
        if bits & (1 << 7) != 0 {
            return Err(unsupported("server-based PivotTable field"));
        }
        if bits & (1 << 9) != 0 && e.auto_sort_data_index.is_some() {
            return Err(unsupported("sorting a pivot field by a data field"));
        }
        dest.show_all = bits & 1 != 0;
        dest.drag_to_row = bits & 2 != 0;
        dest.drag_to_col = bits & 4 != 0;
        dest.drag_to_page = bits & 8 != 0;
        dest.drag_off = bits & 16 != 0;
        dest.drag_to_data = bits & 32 == 0;
        dest.sort_type = if bits & (1 << 9) == 0 {
            SortType::Manual
        } else if bits & (1 << 10) != 0 {
            SortType::Ascending
        } else {
            SortType::Descending
        };
        if bits & (1 << 11) != 0 {
            dest.auto_show = Some(true);
            dest.top_auto_show = bits & (1 << 12) != 0;
            dest.item_page_count = bits >> 24;
            dest.rank_by = e.auto_show_data_index.map(u32::from);
        }
        dest.insert_page_break = (bits & (1 << 14) != 0).then_some(true);
        dest.outline = bits & (1 << 21) != 0;
        dest.insert_blank_row = (bits & (1 << 22) != 0).then_some(true);
        dest.subtotal_top = bits & (1 << 23) != 0;
        dest.subtotal_caption = e.subtotal_name.clone();
        dest.num_fmt_id = (e.number_format_index != 0).then(|| e.number_format_index.into());
    }
    for i in &src.items {
        if i.flags & 8 != 0 {
            return Err(unsupported("calculated PivotTable item"));
        }
        let kind = item_type(i.item_type.code(), false)?;
        let hidden = i.flags & 1 != 0;
        if hidden && src.axis.placement() == PivotAxis::Page {
            dest.multiple_item_selection_allowed = Some(true);
        }
        dest.items.push(FieldItem {
            name: i.name.clone(),
            index: (kind == ItemType::Data).then(|| i.cache_index.into()),
            item_type: kind,
            hidden: hidden.then_some(true),
            show_detail: i.flags & 2 == 0,
            missing: (i.flags & 16 != 0).then_some(true),
            ..Default::default()
        });
    }
    Ok(dest)
}

// SXVI and SXLIItem encode Count (numbers) at different positions in their
// subtotal enumerations ([MS-XLS] 2.4.312 and 2.5.259).
fn item_type(mut code: u16, layout_line: bool) -> Mapped<ItemType> {
    if layout_line {
        code = match code {
            4 => 8,
            5..=8 => code - 1,
            other => other,
        };
    }
    Ok(match code {
        0 => ItemType::Data,
        1 => ItemType::Default,
        2 => ItemType::Sum,
        3 => ItemType::CountA,
        4 => ItemType::Avg,
        5 => ItemType::Max,
        6 => ItemType::Min,
        7 => ItemType::Product,
        8 => ItemType::Count,
        9 => ItemType::StdDev,
        10 => ItemType::StdDevP,
        11 => ItemType::Var,
        12 => ItemType::VarP,
        13 => ItemType::Grand,
        14 => ItemType::Blank,
        _ => return Err(unsupported("unknown PivotTable item type")),
    })
}

fn line(src: &PivotLayoutLine) -> Mapped<AxisItem> {
    let item_type = item_type(src.item_type & 0x7fff, true)?;
    let r = src.repeated_item_count;
    let indices = if matches!(item_type, ItemType::Grand | ItemType::Blank) {
        &[][..]
    } else {
        src.item_indices
            .get(usize::from(r)..usize::from(src.displayed_item_count))
            .ok_or_else(|| unsupported("invalid pivot line item span"))?
    };
    if indices.contains(&0x7fff) {
        return Err(unsupported("pivot layout line contains an unassigned item"));
    }
    Ok(AxisItem {
        item_type,
        r: r.into(),
        i: u32::from((src.custom_name_flags >> 1) & 0xff),
        x: indices.iter().copied().map(u32::from).collect(),
    })
}

fn data_field(src: &PivotDataItem) -> Mapped<DataField> {
    let subtotal = match src.function {
        PivotFunction::Sum => Subtotal::Sum,
        PivotFunction::Count => Subtotal::Count,
        PivotFunction::Average => Subtotal::Average,
        PivotFunction::Max => Subtotal::Max,
        PivotFunction::Min => Subtotal::Min,
        PivotFunction::Product => Subtotal::Product,
        PivotFunction::CountNums => Subtotal::CountNums,
        PivotFunction::StdDev => Subtotal::StdDev,
        PivotFunction::StdDevP => Subtotal::StdDevP,
        PivotFunction::Var => Subtotal::Var,
        PivotFunction::VarP => Subtotal::VarP,
        PivotFunction::Unknown(_) => return Err(unsupported("unknown data-field aggregation")),
    };
    let show = match src.display_format {
        0 => "normal",
        1 => "difference",
        2 => "percent",
        3 => "percentDiff",
        4 => "runTotal",
        5 => "percentOfRow",
        6 => "percentOfCol",
        7 => "percentOfTotal",
        8 => "index",
        _ => return Err(unsupported("unknown data-field display calculation")),
    };
    let mut dest = DataField {
        name: (!src.name.is_empty()).then(|| src.name.clone()),
        fld: src.source_field_index.into(),
        subtotal,
        show_data_as: show.into(),
        num_fmt_id: (src.num_format_index != 0).then(|| src.num_format_index.into()),
        ..DataField::default()
    };
    if (1..=4).contains(&src.display_format) {
        dest.base_field = src.base_field_index.into();
    }
    if (1..=3).contains(&src.display_format) {
        dest.base_item = match src.base_item_index {
            0x7ffb => 1_048_828,
            0x7ffc => 1_048_829,
            other => other.into(),
        };
    }
    Ok(dest)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn custom_names_with_a_builtin_style_prefix_are_reported() {
        for (name, builtin) in [
            ("PivotStyleLight28", true),
            ("PivotStyleLight29", false),
            ("PivotStyleDark01", false),
        ] {
            let mut payload = vec![0; 8];
            payload.extend_from_slice(&(name.len() as u16).to_le_bytes());
            payload.extend(name.encode_utf16().flat_map(u16::to_le_bytes));
            assert_eq!(table_style(&payload).is_ok(), builtin);
        }
    }
}
