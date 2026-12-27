//! Encode the calculated report as SpreadsheetML.
use crate::Result;
use crate::error::fmt_error;
use crate::pivot::{
    Create, Settings,
    reader::reports::{Axes, rewrite},
    styles::TableLayout,
    writer::{TableDefinition, write_pivot_table_with_layout, xstring},
};
use litchi_sheet::pivot::{LABELS, View};
use std::fmt::Write as _;

pub(in crate::pivot) fn xml(
    view: &View,
    name: &str,
    cache_id: u32,
    request: &Create,
) -> Result<String> {
    let s = &request.settings;
    let layout = TableLayout {
        compact: view.fields[0].compact,
        compact_data: view.fields[0].compact,
        outline: view.fields[0].outline,
        outline_data: view.fields[0].outline,
        row_grand_totals: s.row_grand_totals.unwrap_or(true),
        col_grand_totals: s.col_grand_totals.unwrap_or(true),
        grand_total_caption: s.grand_total_caption.as_deref(),
        merge_item: s.merge_labels.unwrap_or(false),
        grid_drop_zones: false,
        custom_list_sort: request.selection.order.unwrap_or_default().custom(),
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
    let mut xml = write_pivot_table_with_layout(&definition, &layout, None)?;
    let filters = filters(view)?;
    if !filters.is_empty() {
        xml.insert_str(xml.len() - "</pivotTableDefinition>".len(), &filters);
    }
    if s.repeat_labels != Some(true) {
        return Ok(xml);
    }
    let change = Settings {
        repeat_labels: Some(true),
        repeat_inner: s.repeat_inner,
        ..Default::default()
    };
    // The values field can be the only one on the column axis.
    let outer = [
        view.rows.first().map(|f| f.x),
        view.cols
            .first()
            .filter(|_| !request.cols.is_empty())
            .map(|f| f.x),
    ];
    let (bytes, _) = rewrite(
        xml.as_bytes(),
        &change,
        &Axes {
            outer,
            parents: Vec::new(),
            fields: Vec::new(),
        },
    )?;
    String::from_utf8(bytes).map_err(crate::error::malformed)
}

#[cold]
fn filters(view: &View) -> Result<String> {
    let (label, top) = (view.label.as_ref(), view.top);
    let n = usize::from(label.is_some()) + usize::from(top.is_some());
    let mut xml = String::new();
    if n == 0 {
        return Ok(xml);
    }
    write!(xml, r#"<filters count="{n}">"#).map_err(fmt_error)?;
    if let Some(label) = label {
        let &(_, kind, operator) = LABELS
            .get(label.op)
            .ok_or_else(|| super::bad("labelFilter", "unknown comparison"))?;
        let a = xstring(&label.first)?;
        let b = xstring(&label.second)?;
        write!(
            xml,
            r#"<filter fld="{}" type="{kind}" id="1" stringValue1="{a}""#,
            label.field
        )
        .map_err(fmt_error)?;
        if !b.is_empty() {
            write!(xml, r#" stringValue2="{b}""#).map_err(fmt_error)?;
        }
        xml.push_str(r#"><autoFilter ref="A1"><filterColumn colId="0"><customFilters"#);
        if label.op == 10 {
            xml.push_str(r#" and="1""#);
        }
        let first = if matches!(label.op, 3..=5) { "*" } else { "" };
        let last = if matches!(label.op, 2 | 4 | 5) {
            "*"
        } else {
            ""
        };
        write!(
            xml,
            r#"><customFilter operator="{operator}" val="{first}{a}{last}"/>"#
        )
        .map_err(fmt_error)?;
        if !b.is_empty() {
            let operator = if label.op == 10 {
                "lessThanOrEqual"
            } else {
                "greaterThan"
            };
            write!(xml, r#"<customFilter operator="{operator}" val="{b}"/>"#).map_err(fmt_error)?;
        }
        xml.push_str("</customFilters></filterColumn></autoFilter></filter>");
    }
    if let Some((field, limit)) = top {
        write!(xml,r#"<filter fld="{field}" type="count" id="{n}" iMeasureFld="0"><autoFilter ref="A1"><filterColumn colId="0"><top10 val="{limit}"/></filterColumn></autoFilter></filter>"#).map_err(fmt_error)?;
    }
    xml.push_str("</filters>");
    Ok(xml)
}
