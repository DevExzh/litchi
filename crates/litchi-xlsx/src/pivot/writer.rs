mod output;

use crate::Result as SheetResult;
use crate::error::{fmt_error, invalid};
use litchi_core::xml::escape_xml;
use output::{PivotXml, xml_index};
use std::fmt::Write as FmtWrite;

use super::cache::{Definition, Field as CacheField, Item, Records};
use super::fields::{AxisField, AxisItem, DataField, Field, FieldItem, PageField};
use super::filters::Filter;
pub use super::styles::TableLayout;
use super::styles::{Location, Style};

const XML_HEADER: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const SPREADSHEET_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

pub struct TableDefinition<'a> {
    pub name: &'a str,
    pub cache_id: u32,
    pub location: &'a Location,
    pub pivot_fields: &'a [Field],
    pub row_fields: &'a [AxisField],
    pub col_fields: &'a [AxisField],
    pub page_fields: &'a [PageField],
    pub data_fields: &'a [DataField],
    pub row_items: &'a [AxisItem],
    pub col_items: &'a [AxisItem],
    pub filters: &'a [Filter],
    pub style: Option<&'a Style>,
}

pub fn write_pivot_table(def: &TableDefinition<'_>) -> SheetResult<String> {
    write_pivot_table_with_layout(def, &TableLayout::default(), None)
}

pub(crate) fn write_pivot_table_with_layout(
    def: &TableDefinition<'_>,
    layout: &TableLayout<'_>,
    maximum: Option<usize>,
) -> SheetResult<String> {
    PivotXml::render(8192, maximum, |xml| emit_table(xml, def, layout))
}

fn emit_table(
    xml: &mut PivotXml,
    def: &TableDefinition<'_>,
    layout: &TableLayout<'_>,
) -> SheetResult<()> {
    let name = def.name;
    let cache_id = def.cache_id;
    let location = def.location;
    let pivot_fields = def.pivot_fields;
    let row_fields = def.row_fields;
    let col_fields = def.col_fields;
    let page_fields = def.page_fields;
    let data_fields = def.data_fields;
    let row_items = def.row_items;
    let col_items = def.col_items;
    let filters = def.filters;
    let style = def.style;

    xml.push_str(XML_HEADER);
    write!(
        xml,
        r#"<pivotTableDefinition xmlns="{SPREADSHEET_NS}" name="{}" cacheId="{cache_id}" dataCaption="{}" updatedVersion="3" minRefreshableVersion="3" showCalcMbrs="0" createdVersion="3""#,
        xstring(name)?, xstring(layout.data_caption)?
    ).map_err(fmt_error)?;
    write_table_layout(xml, layout)?;
    xml.push('>');

    write_location(xml, location)?;

    if !pivot_fields.is_empty() {
        write_pivot_fields(xml, pivot_fields)?;
    }

    if !row_fields.is_empty() {
        write!(xml, r#"<rowFields count="{}">"#, row_fields.len()).map_err(fmt_error)?;
        for field in row_fields {
            write!(xml, r#"<field x="{}"/>"#, xml_index(field)?).map_err(fmt_error)?;
        }
        xml.push_str("</rowFields>");
    }

    if !row_items.is_empty() {
        write_row_col_items(xml, "rowItems", row_items)?;
    }

    if !col_fields.is_empty() {
        write!(xml, r#"<colFields count="{}">"#, col_fields.len()).map_err(fmt_error)?;
        for field in col_fields {
            write!(xml, r#"<field x="{}"/>"#, xml_index(field)?).map_err(fmt_error)?;
        }
        xml.push_str("</colFields>");
    }

    if !col_items.is_empty() {
        write_row_col_items(xml, "colItems", col_items)?;
    }

    if !page_fields.is_empty() {
        write_page_fields(xml, page_fields)?;
    }

    if !data_fields.is_empty() {
        write_data_fields(xml, data_fields)?;
    }

    if let Some(style) = style {
        write_pivot_table_style(xml, style)?;
    }
    if !filters.is_empty() {
        write_filters(xml, filters)?;
    }

    xml.push_str("</pivotTableDefinition>");

    Ok(())
}

pub(super) fn xstring(value: &str) -> SheetResult<String> {
    String::from_utf8(crate::source_attributes::try_escaped_xstring(value)?)
        .map_err(crate::error::malformed)
}

fn write_table_layout(xml: &mut PivotXml, layout: &TableLayout<'_>) -> SheetResult<()> {
    for (name, value) in [
        ("dataOnRows", layout.data_on_rows),
        ("rowGrandTotals", layout.row_grand_totals),
        ("colGrandTotals", layout.col_grand_totals),
        ("showError", layout.show_error),
        ("showMissing", layout.show_missing),
        ("pageOverThenDown", layout.page_over_then_down),
        ("mergeItem", layout.merge_item),
        ("subtotalHiddenItems", layout.subtotal_hidden_items),
        ("compact", layout.compact),
        ("outline", layout.outline),
        ("compactData", layout.compact_data),
        ("outlineData", layout.outline_data),
        ("gridDropZones", layout.grid_drop_zones),
        ("showHeaders", layout.show_headers),
        ("useAutoFormatting", layout.use_auto_formatting),
        ("fieldPrintTitles", layout.field_print_titles),
        ("itemPrintTitles", layout.item_print_titles),
        ("preserveFormatting", layout.preserve_formatting),
        ("enableDrill", layout.enable_drill),
        ("enableWizard", layout.enable_wizard),
        ("enableFieldProperties", layout.enable_field_properties),
        ("showItems", layout.show_items),
        ("editData", layout.edit_data),
        ("disableFieldList", layout.disable_field_list),
        ("showMultipleLabel", layout.show_multiple_label),
        ("showDataDropDown", layout.show_data_dropdown),
        ("showDrill", layout.show_drill),
        ("printDrill", layout.print_drill),
        ("showDataTips", layout.show_data_tips),
        ("multipleFieldFilters", layout.multiple_field_filters),
        ("customListSort", layout.custom_list_sort),
        ("fieldListSortAscending", layout.field_list_sort_ascending),
    ] {
        write_bool_attribute(xml, name, value)?;
    }
    for (name, value) in [
        ("grandTotalCaption", layout.grand_total_caption),
        ("tag", layout.tag),
        ("errorCaption", layout.error_caption),
        ("missingCaption", layout.missing_caption),
    ] {
        if let Some(value) = value {
            write!(xml, r#" {name}="{}""#, xstring(value)?).map_err(fmt_error)?;
        }
    }
    for (name, value) in [
        ("applyNumberFormats", layout.apply_number_formats),
        ("applyFontFormats", layout.apply_font_formats),
        ("applyAlignmentFormats", layout.apply_alignment_formats),
        ("applyBorderFormats", layout.apply_border_formats),
        ("applyPatternFormats", layout.apply_pattern_formats),
        ("applyWidthHeightFormats", layout.apply_width_height_formats),
    ] {
        if let Some(value) = value {
            write_bool_attribute(xml, name, value)?;
        }
    }
    for (name, value) in [
        ("autoFormatId", layout.auto_format_id),
        ("dataPosition", layout.data_position),
    ] {
        if let Some(value) = value {
            write!(xml, r#" {name}="{value}""#).map_err(fmt_error)?;
        }
    }
    write!(
        xml,
        r#" pageWrap="{}" indent="{}""#,
        layout.page_wrap, layout.indent
    )
    .map_err(fmt_error)
}

fn write_location(xml: &mut PivotXml, location: &Location) -> SheetResult<()> {
    write!(
        xml,
        r#"<location ref="{}" firstHeaderRow="{}" firstDataRow="{}" firstDataCol="{}""#,
        escape_xml(&location.reference),
        location.first_header_row,
        location.first_data_row,
        location.first_data_col
    )
    .map_err(fmt_error)?;

    if let Some(row_page_count) = location.row_page_count {
        write!(xml, r#" rowPageCount="{row_page_count}""#).map_err(fmt_error)?;
    }
    if let Some(col_page_count) = location.col_page_count {
        write!(xml, r#" colPageCount="{col_page_count}""#).map_err(fmt_error)?;
    }

    xml.push_str("/>");
    Ok(())
}

fn write_pivot_fields(xml: &mut PivotXml, fields: &[Field]) -> SheetResult<()> {
    write!(xml, r#"<pivotFields count="{}">"#, fields.len()).map_err(fmt_error)?;

    for field in fields {
        xml.push_str("<pivotField");

        if let Some(name) = &field.name {
            write!(xml, r#" name="{}""#, xstring(name)?).map_err(fmt_error)?;
        }
        if let Some(axis) = &field.axis {
            write!(xml, r#" axis="{}""#, axis.as_str()).map_err(fmt_error)?;
        }
        if let Some(data_field) = field.data_field {
            write!(
                xml,
                r#" dataField="{}""#,
                if data_field { "1" } else { "0" }
            )
            .map_err(fmt_error)?;
        }

        if !field.show_drop_downs {
            xml.push_str(r#" showDropDowns="0""#);
        }
        if !field.compact {
            xml.push_str(r#" compact="0""#);
        }
        if !field.outline {
            xml.push_str(r#" outline="0""#);
        }
        if !field.subtotal_top {
            xml.push_str(r#" subtotalTop="0""#);
        }
        if !field.drag_to_row {
            xml.push_str(r#" dragToRow="0""#);
        }
        if !field.drag_to_col {
            xml.push_str(r#" dragToCol="0""#);
        }
        if !field.drag_to_page {
            xml.push_str(r#" dragToPage="0""#);
        }
        if !field.drag_to_data {
            xml.push_str(r#" dragToData="0""#);
        }
        if !field.drag_off {
            xml.push_str(r#" dragOff="0""#);
        }
        if !field.show_all {
            xml.push_str(r#" showAll="0""#);
        }
        if !field.top_auto_show {
            xml.push_str(r#" topAutoShow="0""#);
        }
        if field.item_page_count != 10 {
            write!(xml, r#" itemPageCount="{}""#, field.item_page_count).map_err(fmt_error)?;
        }
        if field.sort_type.as_str() != "manual" {
            write!(xml, r#" sortType="{}""#, field.sort_type.as_str()).map_err(fmt_error)?;
        }
        if !field.default_subtotal {
            xml.push_str(r#" defaultSubtotal="0""#);
        }

        if let Some(caption) = &field.subtotal_caption {
            write!(xml, r#" subtotalCaption="{}""#, xstring(caption)?).map_err(fmt_error)?;
        }
        for (name, value) in [("numFmtId", field.num_fmt_id), ("rankBy", field.rank_by)] {
            if let Some(value) = value {
                write!(xml, r#" {name}="{value}""#).map_err(fmt_error)?;
            }
        }
        for (name, value) in [
            ("sumSubtotal", field.sum_subtotal),
            ("countASubtotal", field.count_a_subtotal),
            ("avgSubtotal", field.avg_subtotal),
            ("maxSubtotal", field.max_subtotal),
            ("minSubtotal", field.min_subtotal),
            ("productSubtotal", field.product_subtotal),
            ("countSubtotal", field.count_subtotal),
            ("stdDevSubtotal", field.std_dev_subtotal),
            ("stdDevPSubtotal", field.std_dev_p_subtotal),
            ("varSubtotal", field.var_subtotal),
            ("varPSubtotal", field.var_p_subtotal),
            ("autoShow", field.auto_show),
            ("measureFilter", field.measure_filter),
            (
                "multipleItemSelectionAllowed",
                field.multiple_item_selection_allowed,
            ),
            ("insertBlankRow", field.insert_blank_row),
            ("insertPageBreak", field.insert_page_break),
            ("hideNewItems", field.hide_new_items),
            ("nonAutoSortDefault", field.non_auto_sort_default),
            ("includeNewItemsInFilter", field.include_new_items_in_filter),
        ] {
            if let Some(value) = value {
                write_bool_attribute(xml, name, value)?;
            }
        }

        if field.items.is_empty() && field.auto_sort_data_field.is_none() {
            xml.push_str("/>");
        } else {
            xml.push('>');
            if !field.items.is_empty() {
                write_field_items(xml, &field.items)?;
            }
            if let Some(data) = field.auto_sort_data_field {
                // ECMA-376 Part 1 §18.10.1.69: the values-field reference
                // selects which measure supplies the sort key.
                write!(xml, r#"<autoSortScope><pivotArea dataOnly="0" outline="0"><references count="1"><reference field="4294967294" count="1" selected="0"><x v="{data}"/></reference></references></pivotArea></autoSortScope>"#).map_err(fmt_error)?;
            }
            xml.push_str("</pivotField>");
        }
    }

    xml.push_str("</pivotFields>");
    Ok(())
}

fn write_field_items(xml: &mut PivotXml, items: &[FieldItem]) -> SheetResult<()> {
    write!(xml, r#"<items count="{}">"#, items.len()).map_err(fmt_error)?;

    for item in items {
        xml.push_str("<item");

        if let Some(name) = &item.name {
            write!(xml, r#" n="{}""#, xstring(name)?).map_err(fmt_error)?;
        }

        let item_type_str = item.item_type.as_str();
        if item_type_str != "data" {
            write!(xml, r#" t="{item_type_str}""#).map_err(fmt_error)?;
        }

        if let Some(hidden) = item.hidden {
            write!(xml, r#" h="{}""#, if hidden { "1" } else { "0" }).map_err(fmt_error)?;
        }
        if let Some(selected) = item.selected {
            write!(xml, r#" s="{}""#, if selected { "1" } else { "0" }).map_err(fmt_error)?;
        }
        if let Some(index) = item.index {
            write!(xml, r#" x="{index}""#).map_err(fmt_error)?;
        }
        if let Some(missing) = item.missing {
            write_bool_attribute(xml, "m", missing)?;
        }
        if !item.show_detail {
            xml.push_str(r#" sd="0""#);
        }

        xml.push_str("/>");
    }

    xml.push_str("</items>");
    Ok(())
}

fn write_row_col_items(xml: &mut PivotXml, tag_name: &str, items: &[AxisItem]) -> SheetResult<()> {
    write!(xml, r#"<{} count="{}">"#, tag_name, items.len()).map_err(fmt_error)?;

    for item in items {
        xml.push_str("<i");

        let item_type_str = item.item_type.as_str();
        if item_type_str != "data" {
            write!(xml, r#" t="{item_type_str}""#).map_err(fmt_error)?;
        }
        if item.r != 0 {
            write!(xml, r#" r="{}""#, item.r).map_err(fmt_error)?;
        }
        if item.i != 0 {
            write!(xml, r#" i="{}""#, item.i).map_err(fmt_error)?;
        }

        if item.item_type == super::ItemType::Grand {
            // ECMA-376 §18.10.1.44 uses the default zero index on grand totals.
            xml.push_str("><x/></i>");
        } else if item.x.is_empty() {
            xml.push_str("/>");
        } else {
            xml.push('>');
            for &x_val in &item.x {
                if x_val == AxisItem::EMPTY_MEMBER {
                    // [MS-OI29500] 2.1.766 specifies this index for a position with no item.
                    xml.push_str(r#"<x v="1048832"/>"#);
                } else if x_val == 0 {
                    xml.push_str("<x/>");
                } else {
                    let index = i32::try_from(x_val).map_err(|_| {
                        invalid("pivot line member exceeds the signed field index range")
                    })?;
                    write!(xml, r#"<x v="{index}"/>"#).map_err(fmt_error)?;
                }
            }
            xml.push_str("</i>");
        }
    }

    write!(xml, "</{tag_name}>").map_err(fmt_error)?;
    Ok(())
}

fn write_page_fields(xml: &mut PivotXml, page_fields: &[PageField]) -> SheetResult<()> {
    write!(xml, r#"<pageFields count="{}">"#, page_fields.len()).map_err(fmt_error)?;

    for field in page_fields {
        write!(xml, r#"<pageField fld="{}""#, field.fld).map_err(fmt_error)?;

        if let Some(item) = field.item {
            write!(xml, r#" item="{item}""#).map_err(fmt_error)?;
        }
        if let Some(hier) = field.hier {
            write!(xml, r#" hier="{hier}""#).map_err(fmt_error)?;
        }
        if let Some(name) = &field.name {
            write!(xml, r#" name="{}""#, xstring(name)?).map_err(fmt_error)?;
        }
        if let Some(cap) = &field.cap {
            write!(xml, r#" cap="{}""#, xstring(cap)?).map_err(fmt_error)?;
        }

        xml.push_str("/>");
    }

    xml.push_str("</pageFields>");
    Ok(())
}

fn write_data_fields(xml: &mut PivotXml, data_fields: &[DataField]) -> SheetResult<()> {
    write!(xml, r#"<dataFields count="{}">"#, data_fields.len()).map_err(fmt_error)?;

    for field in data_fields {
        write!(xml, r"<dataField").map_err(fmt_error)?;

        if let Some(name) = &field.name {
            write!(xml, r#" name="{}""#, xstring(name)?).map_err(fmt_error)?;
        }

        write!(xml, r#" fld="{}""#, field.fld).map_err(fmt_error)?;

        let subtotal_str = field.subtotal.as_str();
        if subtotal_str != "sum" {
            write!(xml, r#" subtotal="{subtotal_str}""#).map_err(fmt_error)?;
        }

        if field.show_data_as != "normal" {
            write!(xml, r#" showDataAs="{}""#, escape_xml(&field.show_data_as))
                .map_err(fmt_error)?;
        }
        if field.base_field != -1 {
            write!(xml, r#" baseField="{}""#, field.base_field).map_err(fmt_error)?;
        }
        if field.base_item != 1_048_832 {
            write!(xml, r#" baseItem="{}""#, field.base_item).map_err(fmt_error)?;
        }
        if let Some(num_fmt_id) = field.num_fmt_id {
            write!(xml, r#" numFmtId="{num_fmt_id}""#).map_err(fmt_error)?;
        }

        xml.push_str("/>");
    }

    xml.push_str("</dataFields>");
    Ok(())
}

fn write_filters(xml: &mut PivotXml, filters: &[Filter]) -> SheetResult<()> {
    write!(xml, r#"<filters count="{}">"#, filters.len()).map_err(fmt_error)?;

    for filter in filters {
        write!(
            xml,
            r#"<filter fld="{}" type="{}" id="{}""#,
            filter.fld,
            escape_xml(&filter.filter_type),
            filter.id
        )
        .map_err(fmt_error)?;

        if let Some(mp_fld) = filter.mp_fld {
            write!(xml, r#" mpFld="{mp_fld}""#).map_err(fmt_error)?;
        }
        if let Some(eval_order) = filter.eval_order {
            write!(xml, r#" evalOrder="{eval_order}""#).map_err(fmt_error)?;
        }
        if let Some(name) = &filter.name {
            write!(xml, r#" name="{}""#, xstring(name)?).map_err(fmt_error)?;
        }
        if let Some(desc) = &filter.description {
            write!(xml, r#" description="{}""#, xstring(desc)?).map_err(fmt_error)?;
        }
        if let Some(sv1) = &filter.string_value1 {
            write!(xml, r#" stringValue1="{}""#, xstring(sv1)?).map_err(fmt_error)?;
        }
        if let Some(sv2) = &filter.string_value2 {
            write!(xml, r#" stringValue2="{}""#, xstring(sv2)?).map_err(fmt_error)?;
        }

        xml.push_str("/>");
    }

    xml.push_str("</filters>");
    Ok(())
}

fn write_pivot_table_style(xml: &mut PivotXml, style: &Style) -> SheetResult<()> {
    xml.push_str("<pivotTableStyleInfo");

    if let Some(name) = &style.name {
        write!(xml, r#" name="{}""#, xstring(name)?).map_err(fmt_error)?;
    }
    if let Some(show_row_headers) = style.show_row_headers {
        write!(
            xml,
            r#" showRowHeaders="{}""#,
            if show_row_headers { "1" } else { "0" }
        )
        .map_err(fmt_error)?;
    }
    if let Some(show_col_headers) = style.show_col_headers {
        write!(
            xml,
            r#" showColHeaders="{}""#,
            if show_col_headers { "1" } else { "0" }
        )
        .map_err(fmt_error)?;
    }
    if let Some(show_row_stripes) = style.show_row_stripes {
        write!(
            xml,
            r#" showRowStripes="{}""#,
            if show_row_stripes { "1" } else { "0" }
        )
        .map_err(fmt_error)?;
    }
    if let Some(show_col_stripes) = style.show_col_stripes {
        write!(
            xml,
            r#" showColStripes="{}""#,
            if show_col_stripes { "1" } else { "0" }
        )
        .map_err(fmt_error)?;
    }
    if let Some(show_last_column) = style.show_last_column {
        write!(
            xml,
            r#" showLastColumn="{}""#,
            if show_last_column { "1" } else { "0" }
        )
        .map_err(fmt_error)?;
    }

    xml.push_str("/>");
    Ok(())
}

fn write_bool_attribute(xml: &mut PivotXml, name: &str, value: bool) -> SheetResult<()> {
    write!(xml, r#" {name}="{}""#, if value { "1" } else { "0" }).map_err(fmt_error)?;
    Ok(())
}

fn validate_pivot_cache_definition(cache_def: &Definition) -> SheetResult<()> {
    if cache_def.id.as_deref() == Some("") {
        return Err(invalid(
            "pivot cache records relationship ID cannot be empty",
        ));
    }
    if cache_def.source_relationship_id.as_deref() == Some("") {
        return Err(invalid(
            "pivot cache source relationship ID cannot be empty",
        ));
    }
    if !matches!(
        cache_def.source_type.as_str(),
        "worksheet" | "external" | "consolidation" | "scenario"
    ) {
        return Err(invalid(format!(
            "invalid pivot cache source type '{}'",
            cache_def.source_type
        )));
    }
    let has_worksheet_source = cache_def.source_worksheet.is_some()
        || cache_def.source_ref.is_some()
        || cache_def.source_name.is_some()
        || cache_def.source_relationship_id.is_some();
    if cache_def.source_type == "worksheet" && !has_worksheet_source {
        return Err(invalid(
            "worksheet pivot cache is missing worksheetSource metadata",
        ));
    }
    if cache_def.source_type != "worksheet" && has_worksheet_source {
        return Err(invalid(
            "worksheetSource metadata requires a worksheet pivot-cache source",
        ));
    }
    if cache_def.cache_fields.is_empty() {
        return Err(invalid("pivot cache must contain at least one cache field"));
    }
    if cache_def
        .refreshed_date
        .is_some_and(|value| !value.is_finite())
    {
        return Err(invalid("pivot cache refreshedDate must be finite"));
    }
    for field in &cache_def.cache_fields {
        if field.name.is_empty() {
            return Err(invalid("pivot cache field name cannot be empty"));
        }
        for item in &field.shared_items {
            match item {
                Item::Index(_) => {
                    return Err(invalid(
                        "shared-item indexes are only valid in pivot cache records",
                    ));
                },
                Item::Number(value) if !value.is_finite() => {
                    return Err(invalid("pivot cache shared number must be finite"));
                },
                Item::Missing
                | Item::Number(_)
                | Item::Boolean(_)
                | Item::Error(_)
                | Item::String(_)
                | Item::DateTime(_) => {},
            }
        }
    }
    Ok(())
}

pub fn write_pivot_cache_definition(cache_def: &Definition) -> SheetResult<String> {
    write_pivot_cache_definition_with_limit(cache_def, None)
}

pub(crate) fn write_pivot_cache_definition_with_limit(
    cache_def: &Definition,
    maximum: Option<usize>,
) -> SheetResult<String> {
    validate_pivot_cache_definition(cache_def)?;
    PivotXml::render(4096, maximum, |xml| emit_cache_definition(xml, cache_def))
}

fn emit_cache_definition(xml: &mut PivotXml, cache_def: &Definition) -> SheetResult<()> {
    xml.push_str(XML_HEADER);
    write!(
        xml,
        r#"<pivotCacheDefinition xmlns="{SPREADSHEET_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#
    ).map_err(fmt_error)?;

    if let Some(id) = &cache_def.id {
        write!(xml, r#" r:id="{}""#, escape_xml(id)).map_err(fmt_error)?;
    }

    if cache_def.invalid {
        xml.push_str(r#" invalid="1""#);
    }
    if !cache_def.save_data {
        xml.push_str(r#" saveData="0""#);
    }
    if cache_def.refresh_on_load {
        xml.push_str(r#" refreshOnLoad="1""#);
    }
    if let Some(value) = cache_def.optimize_memory {
        write_bool_attribute(xml, "optimizeMemory", value)?;
    }
    if !cache_def.enable_refresh {
        xml.push_str(r#" enableRefresh="0""#);
    }
    if let Some(value) = &cache_def.refreshed_by {
        write!(xml, r#" refreshedBy="{}""#, xstring(value)?).map_err(fmt_error)?;
    }
    if let Some(value) = cache_def.refreshed_date {
        write!(xml, r#" refreshedDate="{value}""#).map_err(fmt_error)?;
    }
    if let Some(value) = &cache_def.refreshed_date_iso {
        write!(xml, r#" refreshedDateIso="{}""#, escape_xml(value)).map_err(fmt_error)?;
    }
    if cache_def.background_query {
        xml.push_str(r#" backgroundQuery="1""#);
    }
    if let Some(value) = cache_def.missing_items_limit {
        write!(xml, r#" missingItemsLimit="{value}""#).map_err(fmt_error)?;
    }

    write!(
        xml,
        r#" createdVersion="{}" refreshedVersion="{}" minRefreshableVersion="{}""#,
        cache_def.created_version, cache_def.refreshed_version, cache_def.min_refreshable_version
    )
    .map_err(fmt_error)?;
    if let Some(value) = cache_def.record_count {
        write!(xml, r#" recordCount="{value}""#).map_err(fmt_error)?;
    }
    if let Some(value) = cache_def.upgrade_on_refresh {
        write_bool_attribute(xml, "upgradeOnRefresh", value)?;
    }
    if let Some(value) = cache_def.tuples_cache {
        write_bool_attribute(xml, "tupleCache", value)?;
    }
    if let Some(value) = cache_def.supports_subquery {
        write_bool_attribute(xml, "supportSubquery", value)?;
    }
    if let Some(value) = cache_def.supports_advanced_drill {
        write_bool_attribute(xml, "supportAdvancedDrill", value)?;
    }
    xml.push('>');

    write!(xml, r#"<cacheSource type="{}""#, cache_def.source_type).map_err(fmt_error)?;
    if let Some(connection_id) = cache_def.source_connection_id {
        write!(xml, r#" connectionId="{connection_id}""#).map_err(fmt_error)?;
    }
    if cache_def.source_type == "worksheet" {
        xml.push('>');
        xml.push_str("<worksheetSource");

        if let Some(sheet) = &cache_def.source_worksheet {
            write!(xml, r#" sheet="{}""#, xstring(sheet)?).map_err(fmt_error)?;
        }
        if let Some(ref_str) = &cache_def.source_ref {
            write!(xml, r#" ref="{}""#, escape_xml(ref_str)).map_err(fmt_error)?;
        }
        if let Some(name) = &cache_def.source_name {
            write!(xml, r#" name="{}""#, xstring(name)?).map_err(fmt_error)?;
        }
        if let Some(relationship_id) = &cache_def.source_relationship_id {
            write!(xml, r#" r:id="{}""#, escape_xml(relationship_id)).map_err(fmt_error)?;
        }

        xml.push_str("/>");
        xml.push_str("</cacheSource>");
    } else {
        xml.push_str("/>");
    }

    write_cache_fields(xml, &cache_def.cache_fields)?;

    xml.push_str("</pivotCacheDefinition>");

    Ok(())
}

fn write_cache_fields(xml: &mut PivotXml, fields: &[CacheField]) -> SheetResult<()> {
    write!(xml, r#"<cacheFields count="{}">"#, fields.len()).map_err(fmt_error)?;

    for field in fields {
        write!(xml, r#"<cacheField name="{}""#, xstring(&field.name)?).map_err(fmt_error)?;

        if let Some(num_fmt_id) = field.num_fmt_id {
            write!(xml, r#" numFmtId="{num_fmt_id}""#).map_err(fmt_error)?;
        }
        if !field.database_field {
            xml.push_str(r#" databaseField="0""#);
        }
        if let Some(caption) = &field.caption {
            write!(xml, r#" caption="{}""#, xstring(caption)?).map_err(fmt_error)?;
        }
        if let Some(property_name) = &field.property_name {
            write!(xml, r#" propertyName="{}""#, xstring(property_name)?).map_err(fmt_error)?;
        }
        if let Some(server_field) = field.server_field {
            write_bool_attribute(xml, "serverField", server_field)?;
        }
        if !field.unique_list {
            xml.push_str(r#" uniqueList="0""#);
        }
        if let Some(formula) = &field.formula {
            write!(xml, r#" formula="{}""#, xstring(formula)?).map_err(fmt_error)?;
        }
        if let Some(sql_type) = field.sql_type {
            write!(xml, r#" sqlType="{sql_type}""#).map_err(fmt_error)?;
        }
        if let Some(hierarchy) = field.hierarchy {
            write!(xml, r#" hierarchy="{hierarchy}""#).map_err(fmt_error)?;
        }
        if let Some(level) = field.level {
            write!(xml, r#" level="{level}""#).map_err(fmt_error)?;
        }
        if let Some(mapping_count) = field.mapping_count {
            write!(xml, r#" mappingCount="{mapping_count}""#).map_err(fmt_error)?;
        }
        if let Some(member_property_field) = field.member_property_field {
            write_bool_attribute(xml, "memberPropertyField", member_property_field)?;
        }

        if field.database_field || !field.shared_items.is_empty() {
            xml.push('>');
            write_shared_items(xml, field)?;
            xml.push_str("</cacheField>");
        } else {
            xml.push_str("/>");
        }
    }

    xml.push_str("</cacheFields>");
    Ok(())
}

fn write_shared_items(xml: &mut PivotXml, field: &CacheField) -> SheetResult<()> {
    let items = &field.shared_items;
    xml.push_str("<sharedItems");
    let types = if items.is_empty() {
        let Some(types) = field.inline_value_types else {
            xml.push_str("/>");
            return Ok(());
        };
        types
    } else {
        write!(xml, r#" count="{}""#, items.len()).map_err(fmt_error)?;
        let mut types = super::cache::SharedItemTypes::default();
        for item in items {
            types.include(item);
        }
        types
    };
    // [MS-OI29500] 2.1.797 counts Boolean/error values as text and excludes
    // blanks from the mixed-types count, including for inline fields.
    if (types.integer && !types.number) || (types.long_text && !types.text) {
        return Err(invalid("inconsistent inline PivotCache value types"));
    }
    let mixed = u8::from(types.text) + u8::from(types.number) + u8::from(types.date) > 1;
    for (name, value, default) in [
        ("containsString", types.text, true),
        (
            "containsNonDate",
            types.text || types.number || !(types.date || types.blank),
            true,
        ),
        ("containsSemiMixedTypes", types.text || types.blank, true),
        ("containsMixedTypes", mixed, false),
        // Excel does not open a field that has these next to a date.
        ("containsNumber", types.number && !types.date, false),
        ("containsInteger", types.integer && !types.date, false),
        ("containsDate", types.date, false),
        ("containsBlank", types.blank, false),
        ("longText", types.long_text, false),
    ] {
        if value != default {
            write_bool_attribute(xml, name, value)?;
        }
    }
    if items.is_empty() {
        xml.push_str("/>");
        return Ok(());
    }
    xml.push('>');

    for item in items {
        match item {
            Item::Missing => xml.push_str("<m/>"),
            Item::Index(_) => {
                return Err(invalid(
                    "shared-item indexes are only valid in pivot cache records",
                ));
            },
            Item::Number(n) => write!(xml, r#"<n v="{n}"/>"#).map_err(fmt_error)?,
            Item::Boolean(b) => {
                write!(xml, r#"<b v="{}"/>"#, if *b { "1" } else { "0" }).map_err(fmt_error)?
            },
            Item::Error(e) => write!(xml, r#"<e v="{}"/>"#, escape_xml(e)).map_err(fmt_error)?,
            Item::String(s) => write!(xml, r#"<s v="{}"/>"#, xstring(s)?).map_err(fmt_error)?,
            Item::DateTime(d) => write!(xml, r#"<d v="{}"/>"#, escape_xml(d)).map_err(fmt_error)?,
        }
    }

    xml.push_str("</sharedItems>");
    Ok(())
}

pub fn write_pivot_cache_records(records: &Records) -> SheetResult<String> {
    for record in &records.records {
        if record
            .values
            .iter()
            .any(|value| matches!(value, Item::Number(number) if !number.is_finite()))
        {
            return Err(invalid("pivot cache record number must be finite"));
        }
    }
    let mut xml = String::with_capacity(4096);

    xml.push_str(XML_HEADER);
    write!(
        xml,
        r#"<pivotCacheRecords xmlns="{}" count="{}">"#,
        SPREADSHEET_NS,
        records.records.len()
    )
    .map_err(fmt_error)?;

    for record in &records.records {
        xml.push_str("<r>");
        for value in &record.values {
            match value {
                Item::Missing => xml.push_str("<m/>"),
                Item::Index(index) => write!(xml, r#"<x v="{index}"/>"#).map_err(fmt_error)?,
                Item::Number(n) => write!(xml, r#"<n v="{n}"/>"#).map_err(fmt_error)?,
                Item::Boolean(b) => {
                    write!(xml, r#"<b v="{}"/>"#, if *b { "1" } else { "0" }).map_err(fmt_error)?
                },
                Item::Error(e) => {
                    write!(xml, r#"<e v="{}"/>"#, escape_xml(e)).map_err(fmt_error)?
                },
                Item::String(s) => write!(xml, r#"<s v="{}"/>"#, xstring(s)?).map_err(fmt_error)?,
                Item::DateTime(d) => {
                    write!(xml, r#"<d v="{}"/>"#, escape_xml(d)).map_err(fmt_error)?
                },
            }
        }
        xml.push_str("</r>");
    }

    xml.push_str("</pivotCacheRecords>");

    Ok(xml)
}

#[cfg(test)]
mod tests {
    use crate::pivot::cache::CacheRecord;
    use crate::pivot::reader::{read_pivot_cache_definition, read_pivot_cache_records};

    use super::*;

    fn assert_compact_xml(xml: &str) {
        assert!(
            !xml.bytes()
                .any(|byte| matches!(byte, b'\n' | b'\r' | b'\t'))
        );
        assert!(!xml.contains("> <"));
    }

    #[test]
    fn excel_axis_members_distinguish_zero_blank_and_grand_total() {
        let members = [
            AxisItem {
                x: vec![0, AxisItem::EMPTY_MEMBER, 3],
                ..Default::default()
            },
            AxisItem {
                item_type: crate::pivot::ItemType::Grand,
                ..Default::default()
            },
        ];
        for tag in ["rowItems", "colItems"] {
            let xml =
                PivotXml::render(128, Some(10), |xml| write_row_col_items(xml, tag, &members))
                    .unwrap();
            assert_eq!(
                xml,
                format!(
                    r#"<{tag} count="2"><i><x/><x v="1048832"/><x v="3"/></i><i t="grand"><x/></i></{tag}>"#
                )
            );
        }
    }

    #[test]
    fn every_public_pivot_writer_emits_compact_xml() {
        let location = Location {
            reference: "A1:B2".to_owned(),
            ..Default::default()
        };
        let table = TableDefinition {
            name: "Pivot",
            cache_id: 1,
            location: &location,
            pivot_fields: &[],
            row_fields: &[],
            col_fields: &[],
            page_fields: &[],
            data_fields: &[],
            row_items: &[],
            col_items: &[],
            filters: &[],
            style: None,
        };
        assert_compact_xml(&write_pivot_table(&table).unwrap());

        let mut definition = Definition {
            source_ref: Some("A1:B2".to_owned()),
            ..Default::default()
        };
        definition.cache_fields.push(CacheField {
            name: "Value".to_owned(),
            ..Default::default()
        });
        assert_compact_xml(&write_pivot_cache_definition(&definition).unwrap());
        assert_compact_xml(&write_pivot_cache_records(&Records::default()).unwrap());
    }

    #[test]
    fn writes_complete_pivot_cache_definition_round_trip() {
        let mut definition = Definition {
            id: Some("records & data".to_string()),
            optimize_memory: Some(true),
            enable_refresh: false,
            refreshed_by: Some("A & B".to_string()),
            refreshed_date: Some(42.5),
            refreshed_date_iso: Some("2026-07-14T00:00:00Z".to_string()),
            missing_items_limit: Some(12),
            record_count: Some(2),
            upgrade_on_refresh: Some(true),
            tuples_cache: Some(false),
            supports_subquery: Some(true),
            supports_advanced_drill: Some(false),
            source_connection_id: Some(8),
            source_worksheet: Some("Data & More".to_string()),
            source_ref: Some("$A$1:$B$3".to_string()),
            source_relationship_id: Some("source-sheet".to_string()),
            ..Default::default()
        };
        definition.cache_fields.push(CacheField {
            name: "Region & Area".to_string(),
            num_fmt_id: Some(4),
            database_field: false,
            caption: Some("Area".to_string()),
            property_name: Some("Property".to_string()),
            server_field: Some(false),
            unique_list: false,
            level: Some(3),
            formula: Some("a < b".to_string()),
            sql_type: Some(-1),
            hierarchy: Some(2),
            mapping_count: Some(1),
            member_property_field: Some(true),
            shared_items: vec![Item::String("North & West".to_string()), Item::Number(2.5)],
            inline_value_types: None,
        });

        let xml = write_pivot_cache_definition(&definition).unwrap();
        assert_compact_xml(&xml);
        let parsed = read_pivot_cache_definition(&xml).unwrap().unwrap();

        assert_eq!(parsed.id.as_deref(), Some("records & data"));
        assert_eq!(
            parsed.source_relationship_id.as_deref(),
            Some("source-sheet")
        );
        assert_eq!(parsed.refreshed_by.as_deref(), Some("A & B"));
        assert_eq!(parsed.cache_fields[0].formula.as_deref(), Some("a < b"));
        assert_eq!(parsed.cache_fields[0].mapping_count, Some(1));
        assert_eq!(parsed.cache_fields[0].member_property_field, Some(true));
    }

    #[test]
    fn writes_pivot_cache_record_indexes_round_trip() {
        let records = Records {
            records: vec![CacheRecord {
                values: vec![
                    Item::Index(3),
                    Item::Missing,
                    Item::String("A & B".to_string()),
                ],
            }],
        };

        let xml = write_pivot_cache_records(&records).unwrap();
        assert_compact_xml(&xml);
        let parsed = read_pivot_cache_records(&xml).unwrap().unwrap();

        assert!(matches!(parsed.records[0].values[0], Item::Index(3)));
        assert!(matches!(
            &parsed.records[0].values[2],
            Item::String(value) if value == "A & B"
        ));
    }

    #[test]
    fn rejects_invalid_pivot_cache_output() {
        assert!(write_pivot_cache_definition(&Definition::default()).is_err());

        let mut definition = Definition {
            source_ref: Some("A1".to_string()),
            ..Default::default()
        };
        definition.cache_fields.push(CacheField {
            name: "One".to_string(),
            shared_items: vec![Item::Index(0)],
            ..Default::default()
        });
        assert!(write_pivot_cache_definition(&definition).is_err());

        let records = Records {
            records: vec![CacheRecord {
                values: vec![Item::Number(f64::NAN)],
            }],
        };
        assert!(write_pivot_cache_records(&records).is_err());
    }
}
