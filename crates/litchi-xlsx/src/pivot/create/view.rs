//! Encode the calculated report as SpreadsheetML.
use crate::Result;
use crate::pivot::{
    Create,
    fields::AxisField,
    styles::TableLayout,
    writer::{TableDefinition, write_pivot_table_with_layout},
};
use litchi_sheet::pivot::View;

pub(in crate::pivot) fn xml(
    mut view: View,
    name: &str,
    cache_id: u32,
    request: &Create,
) -> Result<String> {
    if view.data.len() > 1 {
        view.cols.push(AxisField::DATA_LAYOUT);
    }
    let s = &request.settings;
    let layout = TableLayout {
        compact: view.fields[0].compact,
        compact_data: view.fields[0].compact,
        outline: view.fields[0].outline,
        outline_data: view.fields[0].outline,
        row_grand_totals: s.row_grand_totals.unwrap_or(true),
        col_grand_totals: s.col_grand_totals.unwrap_or(true),
        grand_total_caption: s.grand_total_caption.as_deref(),
        grid_drop_zones: false,
        show_drill: request.show_drill.unwrap_or(true),
        ..Default::default()
    };
    let style = request.style();
    let definition = TableDefinition {
        name,
        cache_id,
        location: &view.location,
        pivot_fields: &view.fields,
        row_fields: &view.rows,
        col_fields: &view.cols,
        page_fields: &view.pages,
        data_fields: &view.data,
        row_items: &view.row_items,
        col_items: &view.col_items,
        filters: &[],
        style: Some(&style),
    };
    write_pivot_table_with_layout(&definition, &layout, None)
}
