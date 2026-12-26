//! Conversion of worksheet PivotTables through the public XLS and XLSX packages.
#![cfg(feature = "sheet")]

use litchi_convert::{Category, FileFormat, Options, Reason, convert};
use litchi_opc::{OpcPackage, PackURI};
use litchi_xls::writer::{
    PivotCacheValue, PivotDataItemConfig, PivotFieldConfig, PivotItemConfig, PivotTableConfig,
};
use litchi_xlsx::pivot::{self, PivotAxis, PivotValueFunction};
use std::io::Cursor;

fn config(saved: bool) -> PivotTableConfig {
    let mut fields = Vec::new();
    let mut data_items = Vec::new();
    for (index, (name, axis, function)) in [
        ("Region", 9, 1),
        ("Year", 10, 6),
        ("Channel", 12, 5),
        ("Sales", 8, 8),
    ]
    .into_iter()
    .enumerate()
    {
        let numeric = index == 3;
        fields.push(PivotFieldConfig {
            axis,
            subtotal_count: 0,
            subtotal_flags: 0,
            items: if numeric {
                Vec::new()
            } else {
                vec![PivotItemConfig {
                    item_type: 0,
                    flags: 0,
                    cache_index: 0,
                    name: None,
                }]
            },
            name: None,
            cache_name: name.into(),
            cache_items: if numeric {
                Vec::new()
            } else {
                vec!["East & West".into()]
            },
            is_numeric: numeric,
            grouping: None,
        });
        data_items.push(PivotDataItemConfig {
            source_field_index: index as u16,
            function,
            display_format: 0,
            base_field_index: 0,
            base_item_index: 0,
            num_format_index: 0,
            name: format!("Measure {name}"),
        });
    }
    PivotTableConfig {
        name: "Report".into(),
        source_type: 1,
        source_sheet_name: "Sales & costs".into(),
        source_first_row: 1,
        source_last_row: 2,
        source_first_col: 0,
        source_last_col: 3,
        first_row: 4,
        last_row: 7,
        first_col: 1,
        last_col: 4,
        first_header_row: 5,
        first_data_row: 6,
        first_data_col: 3,
        data_field_name: "Measures & totals".into(),
        data_axis: 1,
        data_position: u16::MAX,
        fields,
        data_items,
        page_entries: vec![(0, 2, 0)],
        source_data: if saved {
            vec![vec![
                PivotCacheValue::StringIndex(0),
                PivotCacheValue::StringIndex(0),
                PivotCacheValue::StringIndex(0),
                PivotCacheValue::Number(42.5),
            ]]
        } else {
            vec![]
        },
    }
}

fn workbook(configs: Vec<PivotTableConfig>) -> litchi_xls::Package {
    let mut w = litchi_xls::Builder::new();
    let source = w.add_worksheet("Sales & costs").unwrap();
    for (i, name) in ["Region", "Year", "Channel", "Sales"]
        .into_iter()
        .enumerate()
    {
        w.write_string(source, 1, i as u16, name).unwrap();
    }
    for i in 0..3 {
        w.write_string(source, 2, i, "East & West").unwrap();
    }
    w.write_number(source, 2, 3, 42.5).unwrap();
    for (i, config) in configs.into_iter().enumerate() {
        let sheet = w.add_worksheet(&format!("Summary{}", i + 1)).unwrap();
        w.add_pivot_table(sheet, config).unwrap();
    }
    w.build().unwrap()
}

fn xml<'a>(package: &'a OpcPackage, path: &str) -> &'a str {
    std::str::from_utf8(
        package
            .get_part(&PackURI::new(path).unwrap())
            .unwrap()
            .blob(),
    )
    .unwrap()
}

#[test]
fn saved_cache_and_combined_axes_survive_the_package_graph() {
    let mut second = config(true);
    second.name = "OtherView".into();
    let source = workbook(vec![config(true), second]);
    let mut edit = source.edit_pivot_views().unwrap();
    edit.reassign_cache_by_index(2, 0, 0).unwrap();
    let shared = edit.commit().unwrap();
    let mut bytes = Cursor::new(Vec::new());
    shared.package().write_to(&mut bytes).unwrap();
    let converted = convert(bytes.get_ref(), FileFormat::Xlsx, &Options::new()).unwrap();
    assert_eq!(converted.report.converted(Category::Pivots), 2);
    let package = litchi_xlsx::Package::from_bytes(&converted.output).unwrap();
    assert_eq!(package.workbook().pivot_caches().len(), 1);
    let opc = package.into_plain_opc();
    let tables = pivot::read_pivot_tables(&opc).unwrap();
    assert_eq!(tables.len(), 2);
    assert_eq!(tables[0].cache_id, tables[1].cache_id);
    let table = &tables[0];
    assert_eq!(table.name, "Report");
    assert_eq!(table.source_ref.as_deref(), Some("A2:D3"));
    assert_eq!(table.source_sheet.as_deref(), Some("Sales & costs"));
    assert_eq!(table.location_ref, "B5:E8");
    assert_eq!(table.data_layout, Some((PivotAxis::Row, 1)));
    assert_eq!(table.row_fields[0].field_name, "Region");
    assert_eq!(table.column_fields[0].field_name, "Year");
    assert_eq!(table.filter_fields[0].field_name, "Channel");
    assert_eq!(
        table
            .data_fields
            .iter()
            .map(|f| &f.function)
            .collect::<Vec<_>>(),
        [
            &PivotValueFunction::Count,
            &PivotValueFunction::CountNums,
            &PivotValueFunction::Product,
            &PivotValueFunction::StdDevP
        ]
    );
    let definition =
        pivot::read_pivot_cache_definition(xml(&opc, "/xl/pivotCache/pivotCacheDefinition1.xml"))
            .unwrap()
            .unwrap();
    assert!(definition.save_data);
    assert_eq!(definition.record_count, Some(1));
    assert_eq!(
        definition.cache_fields[0].shared_items[0].as_string(),
        "East & West"
    );
    let records =
        pivot::read_pivot_cache_records(xml(&opc, "/xl/pivotCache/pivotCacheRecords1.xml"))
            .unwrap()
            .unwrap();
    assert!(matches!(
        records.records[0].values.as_slice(),
        [
            pivot::cache::Item::Index(0),
            pivot::cache::Item::Index(0),
            pivot::cache::Item::Index(0),
            pivot::cache::Item::Number(42.5)
        ]
    ));
    let view = xml(&opc, "/xl/pivotTables/pivotTable1.xml");
    // ECMA-376 CT_pivotTableDefinition sequence, required location attributes,
    // signed CT_Field index and separate axis/dataField attributes.
    let mut rest = view;
    for child in [
        "location",
        "pivotFields",
        "rowFields",
        "rowItems",
        "colFields",
        "colItems",
        "pageFields",
        "dataFields",
        "pivotTableStyleInfo",
    ] {
        rest = rest.split_once(&format!("<{child} ")).unwrap().1;
    }
    assert!(view.contains(r#"firstHeaderRow="1" firstDataRow="2" firstDataCol="2""#));
    assert!(view.contains(r#"dataCaption="Measures &amp; totals""#));
    for axis in ["axisRow", "axisCol", "axisPage"] {
        assert!(view.contains(&format!(r#"axis="{axis}" dataField="1""#)));
    }
    assert!(view.contains(r#"<field x="-2"/>"#));
    assert!(view.contains(r#"<item x="0"/>"#));
    assert!(view.contains(r#"<pageField fld="2" item="0"/>"#));
}

#[test]
fn unsaved_cache_refreshes_from_the_original_worksheet() {
    let converted =
        litchi_convert::sheet::xls_to_xlsx(&workbook(vec![config(false)]), &Options::new())
            .unwrap();
    assert_eq!(converted.report.converted(Category::Pivots), 1);
    let opc = converted.output.into_plain_opc();
    let definition =
        pivot::read_pivot_cache_definition(xml(&opc, "/xl/pivotCache/pivotCacheDefinition1.xml"))
            .unwrap()
            .unwrap();
    assert!(!definition.save_data);
    assert!(definition.refresh_on_load && definition.enable_refresh);
    assert!(definition.id.is_none());
    assert!(
        opc.get_part(&PackURI::new("/xl/pivotCache/pivotCacheRecords1.xml").unwrap())
            .is_err()
    );
    assert_eq!(pivot::read_pivot_tables(&opc).unwrap().len(), 1);
}

#[test]
fn external_cache_is_reported_without_dangling_pivot_parts() {
    let mut external = config(true);
    external.source_type = 2;
    let converted =
        litchi_convert::sheet::xls_to_xlsx(&workbook(vec![external]), &Options::new()).unwrap();
    assert!(
        converted
            .report
            .findings()
            .iter()
            .any(|f| f.category == Category::Pivots
                && matches!(
                    f.reason,
                    Reason::PivotTable {
                        detail: "external or OLAP PivotCache"
                    }
                ))
    );
    let opc = converted.output.into_plain_opc();
    assert!(pivot::read_pivot_tables(&opc).unwrap().is_empty());
    assert!(!xml(&opc, "/xl/workbook.xml").contains("<pivotCaches>"));
}

#[test]
fn cache_string_controls_and_literal_escape_markers_remain_distinct() {
    let mut source = config(true);
    let label = "A\u{1} & _x0042_\nC";
    source.fields[0].cache_items[0] = label.into();
    let converted =
        litchi_convert::sheet::xls_to_xlsx(&workbook(vec![source]), &Options::new()).unwrap();
    let opc = converted.output.into_plain_opc();
    let raw = xml(&opc, "/xl/pivotCache/pivotCacheDefinition1.xml");
    assert!(raw.contains("A_x0001_ &amp; _x005F_x0042_&#xA;C"));
    let def = pivot::read_pivot_cache_definition(raw).unwrap().unwrap();
    assert_eq!(def.cache_fields[0].shared_items[0].as_string(), label);
}

#[test]
fn view_survives_omitted_differential_formats_and_selections() {
    let source = workbook(vec![config(true)]);
    let mut edit = source.edit_pivot_views().unwrap();
    edit.update_by_index(1, 0, |pivot| {
        let ext = pivot.extension.as_mut().unwrap();
        ext.format_count = 2;
        ext.select_count = 1;
        let custom = "CustomStyle";
        let style = pivot
            .additional_extensions
            .iter_mut()
            .find(|e| (e.class, e.kind) == (0, 0x1e))
            .unwrap();
        style.payload.truncate(8);
        style
            .payload
            .extend_from_slice(&(custom.len() as u16).to_le_bytes());
        style
            .payload
            .extend(custom.encode_utf16().flat_map(u16::to_le_bytes));
    })
    .unwrap();
    let modified = edit.commit().unwrap();
    let converted =
        litchi_convert::sheet::xls_to_xlsx(modified.package(), &Options::new()).unwrap();
    assert_eq!(converted.report.converted(Category::Pivots), 1);
    for (category, reason) in [
        (
            Category::CellStyles,
            Reason::PivotFormattingRules { count: 2 },
        ),
        (
            Category::SheetViews,
            Reason::PivotSelectionRules { count: 1 },
        ),
        (Category::CellStyles, Reason::PivotTableStyle),
    ] {
        assert!(
            converted
                .report
                .findings()
                .iter()
                .any(|f| f.category == category && f.reason == reason)
        );
    }
    assert_eq!(
        pivot::read_pivot_tables(&converted.output.into_plain_opc())
            .unwrap()
            .len(),
        1
    );
}

fn external_range_bytes(source: &litchi_xls::Package, cache_index: usize) -> Vec<u8> {
    let mut bytes = Vec::new();
    source.write_to(&mut bytes).unwrap();
    // Replace one DConRef path with an equally long external workbook/sheet path.
    let old = b"\x02Sales & costs";
    let external = b"\x01[Src.xls]Data";
    assert_eq!(old.len(), external.len());
    let offset = bytes
        .windows(old.len())
        .enumerate()
        .filter_map(|(i, s)| (s == old).then_some(i))
        .nth(cache_index)
        .unwrap();
    bytes[offset..offset + old.len()].copy_from_slice(external);
    bytes
}

#[test]
fn an_external_range_is_linked_from_its_cache_definition() {
    let bytes = external_range_bytes(&workbook(vec![config(true)]), 0);
    let converted = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
    let opc = litchi_xlsx::Package::from_bytes(&converted.output)
        .unwrap()
        .into_plain_opc();
    let views = pivot::read_pivot_tables(&opc).unwrap();
    assert_eq!(views.len(), 1);
    assert_eq!(views[0].source_workbook.as_deref(), Some("Src.xls"));
    assert_eq!(views[0].source_sheet.as_deref(), Some("Data"));
    assert_eq!(views[0].source_ref.as_deref(), Some("A2:D3"));
    let cache = opc
        .get_part(&PackURI::new("/xl/pivotCache/pivotCacheDefinition1.xml").unwrap())
        .unwrap();
    let definition = pivot::read_pivot_cache_definition(std::str::from_utf8(cache.blob()).unwrap())
        .unwrap()
        .unwrap();
    let link = cache
        .rels()
        .get(definition.source_relationship_id.as_deref().unwrap())
        .unwrap();
    assert!(link.is_external());
    assert_eq!(
        link.reltype(),
        litchi_opc::constants::relationship_type::EXTERNAL_LINK_PATH
    );
    assert_eq!(link.target_ref(), "Src.xls");
    assert!(definition.save_data);
}

#[test]
fn sorting_by_a_measure_keeps_the_data_field_ordinal() {
    let source = workbook(vec![config(true)]);
    let mut edit = source.edit_pivot_views().unwrap();
    edit.update_by_index(1, 0, |pivot| {
        let ext = pivot.fields[0].extension.as_mut().unwrap();
        ext.flags |= (1 << 9) | (1 << 10);
        ext.auto_sort_data_index = Some(3);
    })
    .unwrap();
    let modified = edit.commit().unwrap();
    let result = litchi_convert::sheet::xls_to_xlsx(modified.package(), &Options::new()).unwrap();
    assert_eq!(result.report.converted(Category::Pivots), 1);
    let opc = result.output.into_plain_opc();
    let view = xml(&opc, "/xl/pivotTables/pivotTable1.xml");
    assert!(view.contains(r#"sortType="ascending""#));
    assert!(view.contains(r#"<reference field="4294967294" count="1" selected="0"><x v="3"/>"#));
}

#[test]
fn an_external_defined_name_keeps_its_workbook_scope() {
    let source = workbook(vec![config(true)]);
    let mut bytes = Vec::new();
    source.write_to(&mut bytes).unwrap();
    let old = b"\x02Sales & costs";
    let at = bytes.windows(old.len()).position(|v| v == old).unwrap() - 9;
    let path = b"\x01[List.xls]";
    let name = b"Source";
    let mut dref = Vec::new();
    dref.extend_from_slice(&(name.len() as u16).to_le_bytes());
    dref.push(0);
    dref.extend_from_slice(name);
    dref.extend_from_slice(&(path.len() as u16).to_le_bytes());
    dref.push(0);
    dref.extend_from_slice(path);
    assert_eq!(
        dref.len(),
        usize::from(u16::from_le_bytes([bytes[at - 2], bytes[at - 1]]))
    );
    assert_eq!(&bytes[at - 4..at - 2], &0x51u16.to_le_bytes());
    bytes[at - 4..at - 2].copy_from_slice(&0x52u16.to_le_bytes());
    bytes[at..at + dref.len()].copy_from_slice(&dref);
    let converted = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
    let opc = litchi_xlsx::Package::from_bytes(&converted.output)
        .unwrap()
        .into_plain_opc();
    let views = pivot::read_pivot_tables(&opc).unwrap();
    assert_eq!(views[0].source_workbook.as_deref(), Some("List.xls"));
    assert_eq!(views[0].source_name.as_deref(), Some("Source"));
    assert_eq!(views[0].source_sheet, None);
    assert_eq!(views[0].source_ref, None);
}

/// Two views share a saved cache with 256 four-value rows. A third view uses
/// a separate one-row cache. The raw worksheet range can refresh the first cache.
fn workbook_with_shared_snapshot() -> litchi_xls::Package {
    let mut first = config(true);
    first.source_last_row = first.source_first_row + 256;
    first.source_data = vec![first.source_data[0].clone(); 256];
    let mut second = first.clone();
    second.name = "Second".into();
    let mut small = config(true);
    small.name = "Small".into();
    let source = workbook(vec![first, second, small]);
    let mut edit = source.edit_pivot_views().unwrap();
    edit.reassign_cache_by_index(2, 0, 0).unwrap();
    edit.commit().unwrap().into_package()
}

fn attribute_budget(maximum: usize) -> Options {
    Options::new().limits(litchi_convert::Limits::new().max_xml_attributes(maximum))
}

#[test]
fn local_cache_refreshes_once_at_the_budget_boundary() {
    let source = workbook_with_shared_snapshot();
    let required = 2 + 256 * 4;
    let exact = litchi_convert::sheet::xls_to_xlsx(&source, &attribute_budget(required)).unwrap();
    assert!(
        !exact
            .report
            .findings()
            .iter()
            .any(|f| matches!(f.reason, Reason::PivotCacheRecordsAttributeLimit { .. }))
    );
    let opc = exact.output.into_plain_opc();
    let saved = xml(&opc, "/xl/pivotCache/pivotCacheRecords1.xml");
    let audit = xml_minifier::audit::verify_authored(saved.as_bytes(), Default::default()).unwrap();
    assert_eq!(audit.attributes(), required);
    assert_eq!(
        pivot::read_pivot_cache_records(saved)
            .unwrap()
            .unwrap()
            .records
            .len(),
        256
    );

    let limited =
        litchi_convert::sheet::xls_to_xlsx(&source, &attribute_budget(required - 1)).unwrap();
    assert_eq!(limited.report.converted(Category::Pivots), 3);
    let findings: Vec<_> = limited
        .report
        .findings()
        .iter()
        .filter(|f| matches!(f.reason, Reason::PivotCacheRecordsAttributeLimit { .. }))
        .collect();
    assert_eq!(findings.len(), 1);
    assert_eq!(findings[0].severity, litchi_convert::Severity::Degraded);
    assert_eq!(findings[0].location, litchi_convert::Location::Document);
    assert_eq!(
        findings[0].reason,
        Reason::PivotCacheRecordsAttributeLimit {
            cache_index: 0,
            required,
            maximum: required - 1
        }
    );
    let strict = attribute_budget(required - 1).on_loss(litchi_convert::OnLoss::Fail);
    let error = litchi_convert::sheet::xls_to_xlsx(&source, &strict).unwrap_err();
    assert!(
        matches!(&error, litchi_convert::Error::LossRefused {finding} if finding.reason == findings[0].reason),
        "{error}"
    );
    let opc = limited.output.into_plain_opc();
    let views = pivot::read_pivot_tables(&opc).unwrap();
    assert_eq!(views.len(), 3);
    assert_eq!(views[0].cache_id, views[1].cache_id);
    let definition =
        pivot::read_pivot_cache_definition(xml(&opc, "/xl/pivotCache/pivotCacheDefinition1.xml"))
            .unwrap()
            .unwrap();
    assert!(!definition.save_data);
    assert!(definition.refresh_on_load && definition.enable_refresh);
    assert!(definition.id.is_none() && definition.record_count.is_none());
    assert_eq!(
        definition.source_worksheet.as_deref(),
        Some("Sales & costs")
    );
    assert_eq!(definition.source_ref.as_deref(), Some("A2:D258"));
    assert!(
        opc.get_part(&PackURI::new("/xl/pivotCache/pivotCacheRecords1.xml").unwrap())
            .is_err()
    );
    assert!(
        opc.get_part(&PackURI::new("/xl/pivotCache/pivotCacheRecords3.xml").unwrap())
            .is_ok()
    );
}

#[test]
fn oversized_external_cache_reports_each_view_and_keeps_other_pivots() {
    let source = external_range_bytes(&workbook_with_shared_snapshot(), 0);
    let required = 2 + 256 * 4;
    let limited = convert(&source, FileFormat::Xlsx, &attribute_budget(required - 1)).unwrap();
    assert_eq!(limited.report.converted(Category::Pivots), 1);
    let reason = Reason::PivotCacheRecordsAttributeLimit {
        cache_index: 0,
        required,
        maximum: required - 1,
    };
    let sheets: Vec<_> = limited
        .report
        .findings()
        .iter()
        .filter(|f| f.reason == reason)
        .map(|f| {
            assert_eq!(f.category, Category::Pivots);
            assert_eq!(f.severity, litchi_convert::Severity::Dropped);
            let litchi_convert::Location::Range { sheet, .. } = f.location else {
                panic!("expected a view range");
            };
            sheet
        })
        .collect();
    assert_eq!(sheets, [1, 2]);
    let package = litchi_xlsx::Package::from_bytes(&limited.output).unwrap();
    assert_eq!(package.workbook().pivot_caches().len(), 1);
    let opc = package.into_plain_opc();
    assert_eq!(pivot::read_pivot_tables(&opc).unwrap()[0].name, "Small");
    assert!(
        opc.get_part(&PackURI::new("/xl/pivotCache/pivotCacheDefinition1.xml").unwrap())
            .is_err()
    );
    assert!(
        opc.get_part(&PackURI::new("/xl/pivotCache/pivotCacheRecords1.xml").unwrap())
            .is_err()
    );
    let exact = convert(&source, FileFormat::Xlsx, &attribute_budget(required)).unwrap();
    assert_eq!(exact.report.converted(Category::Pivots), 3);
}

#[test]
fn oversized_cache_definitions_and_views_leave_independent_pivots_intact() {
    use litchi_convert::TargetLimit::{PivotCacheDefinitionAttributes, PivotTableAttributes};
    for (shared_count, oversized_items, expected_limit) in [
        (3000, false, PivotCacheDefinitionAttributes),
        (1500, true, PivotTableAttributes),
    ] {
        let mut first = config(false);
        first.fields[2].cache_items = (0..shared_count)
            .map(|i| format!("Item {i}").into())
            .collect();
        let mut second = first.clone();
        second.name = "Second".into();
        if oversized_items {
            first.fields[2].items = (0..shared_count)
                .map(|i| PivotItemConfig {
                    item_type: 0,
                    flags: u16::from(i != 0),
                    cache_index: i,
                    name: None,
                })
                .collect();
        }
        if oversized_items {
            let only = workbook(vec![first.clone()]);
            let dropped =
                litchi_convert::sheet::xls_to_xlsx(&only, &attribute_budget(2500)).unwrap();
            assert_eq!(dropped.report.converted(Category::Pivots), 0);
            assert!(dropped.output.workbook().pivot_caches().is_empty());
        }
        let mut small = config(true);
        small.name = "Small".into();
        let source = workbook(vec![first, second, small]);
        let mut edit = source.edit_pivot_views().unwrap();
        edit.reassign_cache_by_index(2, 0, 0).unwrap();
        let source = edit.commit().unwrap().into_package();
        let result = litchi_convert::sheet::xls_to_xlsx(&source, &attribute_budget(2500)).unwrap();
        let losses: Vec<_> = result
            .report
            .findings()
            .iter()
            .filter_map(|f| {
                if let Reason::ExceedsTargetLimit {
                    limit,
                    value,
                    maximum: 2500,
                } = f.reason
                {
                    assert_eq!(limit, expected_limit);
                    assert_eq!(f.severity, litchi_convert::Severity::Dropped);
                    assert!(matches!(f.location, litchi_convert::Location::Range { .. }));
                    Some(value)
                } else {
                    None
                }
            })
            .collect();
        assert_eq!(losses.len(), if oversized_items { 1 } else { 2 });
        let required = usize::try_from(losses[0]).unwrap();
        assert!(required > 2500);
        let opc = result.output.into_plain_opc();
        let views: Vec<_> = pivot::read_pivot_tables(&opc)
            .unwrap()
            .into_iter()
            .map(|v| v.name)
            .collect();
        let names = if oversized_items {
            vec!["Second", "Small"]
        } else {
            vec!["Small"]
        };
        assert_eq!(views, names);
        let definition = "/xl/pivotCache/pivotCacheDefinition1.xml";
        assert_eq!(
            opc.get_part(&PackURI::new(definition).unwrap()).is_ok(),
            oversized_items
        );
        let exact =
            litchi_convert::sheet::xls_to_xlsx(&source, &attribute_budget(required)).unwrap();
        assert_eq!(exact.report.converted(Category::Pivots), 3);
        let exact = exact.output.into_plain_opc();
        let checked = if oversized_items {
            "/xl/pivotTables/pivotTable1.xml"
        } else {
            definition
        };
        let audit = xml_minifier::audit::verify_authored(
            xml(&exact, checked).as_bytes(),
            Default::default(),
        )
        .unwrap();
        assert_eq!(audit.attributes(), required);
        let strict = attribute_budget(2500).on_loss(litchi_convert::OnLoss::Fail);
        assert!(matches!(
            litchi_convert::sheet::xls_to_xlsx(&source, &strict),
            Err(litchi_convert::Error::LossRefused { .. })
        ));
    }
}

#[test]
fn inline_cache_fields_describe_their_values_without_saving_shared_items() {
    let mut config = config(true);
    config.source_last_row = config.source_first_row + 2;
    config.source_data = [PivotCacheValue::Number(2.0), PivotCacheValue::Number(2.5)]
        .into_iter()
        .map(|value| {
            let mut row = config.source_data[0].clone();
            row[3] = value;
            row
        })
        .collect();
    let source = workbook(vec![config]);
    let result = litchi_convert::sheet::xls_to_xlsx(&source, &Options::new()).unwrap();
    let opc = result.output.into_plain_opc();
    let raw = xml(&opc, "/xl/pivotCache/pivotCacheDefinition1.xml");
    let parsed = pivot::read_pivot_cache_definition(raw).unwrap().unwrap();
    let field = &parsed.cache_fields[3];
    assert!(field.shared_items.is_empty());
    let types = field.inline_value_types.unwrap();
    assert!(types.number && !types.blank);
    assert!(!types.integer && !types.text && !types.date);
    assert!(raw.contains(r#"<cacheField name="Sales"><sharedItems containsString="0" containsSemiMixedTypes="0" containsNumber="1"/></cacheField>"#));
}

#[test]
fn binary_target_reports_each_xls_view_sharing_a_cache_at_its_output_range() {
    let source = workbook_with_shared_snapshot();
    let options = Options::new();
    let result = litchi_convert::sheet::xls_to_xlsb(&source, &options).unwrap();
    let locations = result
        .report
        .findings()
        .iter()
        .filter(|f| f.category == Category::Pivots)
        .map(|f| f.location)
        .collect::<Vec<_>>();
    let reader = source.reader_ref().unwrap();
    let mut count = 0;
    for (sheet, tab) in reader.sheets().iter().enumerate() {
        let Some(index) = tab.parsed_worksheet_index() else {
            continue;
        };
        for table in reader.xls_worksheet(index).unwrap().pivot_tables() {
            let view = &table.view;
            let at = litchi_convert::Location::Range {
                sheet,
                first_row: view.first_row.into(),
                last_row: view.last_row.into(),
                first_column: view.first_col.into(),
                last_column: view.last_col.into(),
            };
            assert!(locations.contains(&at));
            count += 1;
        }
    }
    assert!(count >= 2);
    assert_eq!(count, locations.len());
    assert!(matches!(
        litchi_convert::sheet::xls_to_xlsb(
            &source,
            &Options::new().on_loss(litchi_convert::OnLoss::Fail)
        ),
        Err(litchi_convert::Error::LossRefused { .. })
    ));
}

#[test]
fn binary_and_xml_pivot_losses_are_reported() {
    for (ext, target) in [
        ("xlsb", FileFormat::Xlsx),
        ("xlsx", FileFormat::Xlsb),
        ("xlsb", FileFormat::Xls),
    ] {
        let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/microsoft-office/excel");
        let bytes = std::fs::read(root.join(format!("excel-pivot-controls.{ext}"))).unwrap();
        let result = convert(&bytes, target, &Options::new()).unwrap();
        assert_eq!(result.report.findings_in(Category::Pivots).count(), 1);
    }
}
