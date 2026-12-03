use std::io::Cursor;
use std::path::PathBuf;

use litchi_xls::writer::{
    Builder, PivotCacheValue, PivotDataItemConfig, PivotFieldConfig, PivotItemConfig,
    PivotTableConfig,
};
use litchi_xls::{
    PivotAxis, PivotAxisField, PivotCacheGrouping, PivotCacheItem, PivotCacheNumericGrouping,
    raw::Reader,
};

fn generated_workbook() -> Vec<u8> {
    let mut writer = Builder::new();
    let sheet = writer.add_worksheet("Source").unwrap();
    writer
        .add_pivot_table(
            sheet,
            PivotTableConfig {
                name: "SalesPivot".to_string(),
                source_type: 1,
                source_sheet_name: "Source".to_string(),
                source_first_row: 0,
                source_last_row: 2,
                source_first_col: 0,
                source_last_col: 1,
                first_row: 8,
                last_row: 10,
                first_col: 0,
                last_col: 1,
                first_header_row: 8,
                first_data_row: 9,
                first_data_col: 1,
                data_field_name: "Values".to_string(),
                data_axis: 0,
                data_position: 0,
                fields: vec![
                    PivotFieldConfig {
                        axis: 1,
                        subtotal_count: 0,
                        subtotal_flags: 0,
                        items: vec![
                            PivotItemConfig {
                                item_type: 0,
                                flags: 0,
                                cache_index: 0,
                                name: None,
                            },
                            PivotItemConfig {
                                item_type: 0,
                                flags: 0,
                                cache_index: 1,
                                name: None,
                            },
                        ],
                        name: None,
                        cache_name: "Region".to_string(),
                        cache_items: vec![
                            PivotCacheItem::from("East"),
                            PivotCacheItem::from("West"),
                        ],
                        is_numeric: false,
                        grouping: None,
                    },
                    PivotFieldConfig {
                        axis: 8,
                        subtotal_count: 0,
                        subtotal_flags: 0,
                        items: Vec::new(),
                        name: None,
                        cache_name: "Amount".to_string(),
                        cache_items: Vec::new(),
                        is_numeric: true,
                        grouping: None,
                    },
                ],
                data_items: vec![PivotDataItemConfig {
                    source_field_index: 1,
                    function: 0,
                    display_format: 0,
                    base_field_index: 0,
                    base_item_index: 0,
                    num_format_index: 0,
                    name: "Sum of Amount".to_string(),
                }],
                page_entries: Vec::new(),
                source_data: vec![
                    vec![
                        PivotCacheValue::StringIndex(0),
                        PivotCacheValue::Number(10.0),
                    ],
                    vec![
                        PivotCacheValue::StringIndex(1),
                        PivotCacheValue::Number(20.0),
                    ],
                ],
            },
        )
        .unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    output.into_inner()
}

#[test]
fn writer_view_records_reopen_with_identical_layout_and_cache_link() {
    let workbook = Reader::new(Cursor::new(generated_workbook())).unwrap();
    let table = workbook
        .xls_worksheet(0)
        .unwrap()
        .pivot_table("SalesPivot")
        .unwrap();
    assert_eq!(table.cache_index(), 0);
    assert_eq!(table.view.data_row_count, 2);
    assert_eq!(table.view.data_col_count, 1);
    assert_eq!(table.fields.len(), 2);
    assert_eq!(table.fields[0].axis, PivotAxis::Row);
    assert_eq!(table.fields[0].items.len(), 2);
    assert_eq!(
        table.fields[0].extension.as_ref().unwrap().flags,
        0x0AA0_141E
    );
    assert_eq!(table.row_fields, [PivotAxisField::Field(0)]);
    assert!(table.column_fields.is_empty());
    assert_eq!(table.row_lines.len(), 2);
    assert_eq!(table.column_lines.len(), 1);
    assert_eq!(table.extension.as_ref().unwrap().flags, 0x004F_0200);
    assert_eq!(table.query_tag.as_ref().unwrap().table_name, "SalesPivot");
    assert_eq!(table.view_ex9.as_ref().unwrap().auto_format_index, 1);
    assert!(
        table
            .additional_extensions
            .iter()
            .any(|extension| extension.payload == [0x08, 0x41, 0x40, 0, 0, 0])
    );
    assert!(
        table
            .fields
            .iter()
            .all(|field| !field.additional_extensions.is_empty())
    );

    let cache = workbook.pivot_cache_for_table(table).unwrap();
    assert_eq!(cache.stream_id(), 1);
    assert_eq!(table.cache_field(cache, 0).unwrap().name(), "Region");
}

#[test]
fn libreoffice_pivot_views_parse_with_cache_links() {
    let root = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/libreoffice-core/sc/qa/unit/data/xls");
    for name in [
        "pivottable_number_grouping.xls",
        "pivottable_dates_grouping.xls",
    ] {
        let workbook = Reader::new(std::fs::File::open(root.join(name)).unwrap()).unwrap();
        let tables = (0..workbook.sheets().len())
            .filter_map(|index| workbook.worksheet_pivot_tables(index).ok())
            .flatten()
            .collect::<Vec<_>>();
        assert!(!tables.is_empty(), "{name}");
        for table in tables {
            assert!(workbook.pivot_cache_for_table(table).is_ok(), "{name}");
        }
    }
}

#[test]
fn pivot_view_editor_is_byte_exact_for_noop_and_reopens_mutations() {
    let original = generated_workbook();
    assert_eq!(
        litchi_xls::Package::from_bytes(&original)
            .unwrap()
            .edit_pivot_views()
            .unwrap()
            .commit()
            .unwrap()
            .patch()
            .after()
            .to_vec(),
        original
    );

    let mut editor = litchi_xls::Package::from_bytes(&original)
        .unwrap()
        .edit_pivot_views()
        .unwrap();
    editor
        .update_by_name(0, "SalesPivot", |table| {
            table.view.name = "RenamedPivot".to_string();
            table.view.first_row += 2;
            table.view.last_row += 2;
            table.view.first_header_row += 2;
            table.view.first_data_row += 2;
        })
        .unwrap();
    let rewritten = editor.commit().unwrap().patch().after().to_vec();
    let workbook = Reader::new(Cursor::new(rewritten)).unwrap();
    let table = workbook
        .xls_worksheet(0)
        .unwrap()
        .pivot_table("RenamedPivot")
        .unwrap();
    assert_eq!(table.view.first_row, 10);
    assert_eq!(table.query_tag.as_ref().unwrap().table_name, "RenamedPivot");
    assert_eq!(
        workbook.pivot_cache_for_table(table).unwrap().stream_id(),
        1
    );
}

#[test]
fn pivot_view_editor_rolls_back_invalid_cache_and_supports_remove_add() {
    let original = generated_workbook();
    let mut editor = litchi_xls::Package::from_bytes(&original)
        .unwrap()
        .edit_pivot_views()
        .unwrap();
    assert!(editor.reassign_cache_by_name(0, "SalesPivot", 99).is_err());
    assert_eq!(editor.commit().unwrap().patch().after().to_vec(), original);

    let mut editor = litchi_xls::Package::from_bytes(&original)
        .unwrap()
        .edit_pivot_views()
        .unwrap();
    let table = editor.remove_by_name(0, "SalesPivot").unwrap();
    editor.add(0, table).unwrap();
    let reopened = Reader::new(Cursor::new(
        editor.commit().unwrap().patch().after().to_vec(),
    ))
    .unwrap();
    assert!(
        reopened
            .xls_worksheet(0)
            .unwrap()
            .pivot_table("SalesPivot")
            .is_some()
    );
}

#[test]
fn pivot_view_editor_regenerates_grouping_cache_and_preserves_fixture_noops() {
    let mut editor = litchi_xls::Package::from_bytes(&generated_workbook())
        .unwrap()
        .edit_pivot_views()
        .unwrap();
    editor
        .update_cache_grouping(
            0,
            1,
            Some(PivotCacheGrouping::Numeric(PivotCacheNumericGrouping {
                start: 0.0,
                end: 30.0,
                step: 10.0,
                auto_start: false,
                auto_end: false,
                group_items: vec!["0-9".into(), "10-19".into(), "20-29".into()],
            })),
        )
        .unwrap();
    let workbook = Reader::new(Cursor::new(
        editor.commit().unwrap().patch().after().to_vec(),
    ))
    .unwrap();
    assert!(matches!(
        workbook.pivot_caches()[0].fields()[1].grouping(),
        Some(PivotCacheGrouping::Numeric(_))
    ));

    let fixture = PathBuf::from(env!("CARGO_MANIFEST_DIR")).join(
        "../../test-data/libreoffice-core/sc/qa/unit/data/xls/pivottable_number_grouping.xls",
    );
    let bytes = std::fs::read(fixture).unwrap();
    assert_eq!(
        litchi_xls::Package::from_bytes(&bytes)
            .unwrap()
            .edit_pivot_views()
            .unwrap()
            .commit()
            .unwrap()
            .patch()
            .after()
            .to_vec(),
        bytes
    );
}

/// A workbook whose `Region` field carries `region_axis` and is also the
/// source of the only data item (Count of Region), as Excel writes a field
/// that is on an axis and summarized at the same time.
fn combined_axis_workbook(region_axis: u16) -> Vec<u8> {
    let item = |cache_index| PivotItemConfig {
        item_type: 0,
        flags: 0,
        cache_index,
        name: None,
    };
    let mut writer = Builder::new();
    let sheet = writer.add_worksheet("Source").unwrap();
    writer
        .add_pivot_table(
            sheet,
            PivotTableConfig {
                name: "CombinedPivot".to_string(),
                source_type: 1,
                source_sheet_name: "Source".to_string(),
                source_first_row: 0,
                source_last_row: 2,
                source_first_col: 0,
                source_last_col: 1,
                first_row: 8,
                last_row: 10,
                first_col: 0,
                last_col: 1,
                first_header_row: 8,
                first_data_row: 9,
                first_data_col: 1,
                data_field_name: "Values".to_string(),
                data_axis: 0,
                data_position: 0,
                fields: vec![
                    PivotFieldConfig {
                        axis: region_axis,
                        subtotal_count: 0,
                        subtotal_flags: 0,
                        items: vec![item(0), item(1)],
                        name: None,
                        cache_name: "Region".to_string(),
                        cache_items: vec![
                            PivotCacheItem::from("East"),
                            PivotCacheItem::from("West"),
                        ],
                        is_numeric: false,
                        grouping: None,
                    },
                    PivotFieldConfig {
                        axis: 0,
                        subtotal_count: 0,
                        subtotal_flags: 0,
                        items: Vec::new(),
                        name: None,
                        cache_name: "Amount".to_string(),
                        cache_items: Vec::new(),
                        is_numeric: true,
                        grouping: None,
                    },
                ],
                data_items: vec![PivotDataItemConfig {
                    source_field_index: 0,
                    function: 1,
                    display_format: 0,
                    base_field_index: 0,
                    base_item_index: 0,
                    num_format_index: 0,
                    name: "Count of Region".to_string(),
                }],
                page_entries: if region_axis & 0x4 == 0 {
                    Vec::new()
                } else {
                    vec![(0x7FFD, 0, 0)]
                },
                source_data: vec![
                    vec![
                        PivotCacheValue::StringIndex(0),
                        PivotCacheValue::Number(10.0),
                    ],
                    vec![
                        PivotCacheValue::StringIndex(1),
                        PivotCacheValue::Number(20.0),
                    ],
                ],
            },
        )
        .unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    output.into_inner()
}

/// The `sxaxis` field of every SXVD record (0x00B1) in a BIFF8 Workbook
/// stream.
fn sxvd_axis_bits(workbook: &[u8]) -> Vec<u16> {
    let mut ole =
        litchi_cfb::OleFile::open(Cursor::new(workbook), litchi_cfb::OleFileLimits::default())
            .unwrap();
    let stream = ole.open_stream(&["Workbook"]).unwrap();
    let mut bits = Vec::new();
    let mut offset = 0;
    while offset + 4 <= stream.len() {
        let kind = u16::from_le_bytes([stream[offset], stream[offset + 1]]);
        let len = usize::from(u16::from_le_bytes([stream[offset + 2], stream[offset + 3]]));
        if kind == 0x00B1 {
            bits.push(u16::from_le_bytes([stream[offset + 4], stream[offset + 5]]));
        }
        offset += 4 + len;
    }
    bits
}

#[test]
fn combined_axis_fields_read_and_keep_their_bits_through_edits() {
    for (bits, axis, placement) in [
        (0x0009, PivotAxis::RowAndData, PivotAxis::Row),
        (0x000A, PivotAxis::ColumnAndData, PivotAxis::Column),
        (0x000C, PivotAxis::PageAndData, PivotAxis::Page),
    ] {
        let original = combined_axis_workbook(bits);
        assert_eq!(sxvd_axis_bits(&original), [bits, 0]);
        let workbook = Reader::new(Cursor::new(original.clone())).unwrap();
        assert!(
            workbook.tolerance_report().defects().is_empty(),
            "{bits:#x}"
        );
        let table = workbook
            .xls_worksheet(0)
            .unwrap()
            .pivot_table("CombinedPivot")
            .unwrap();
        let field = &table.fields[0];
        assert_eq!(field.axis, axis);
        assert_eq!(field.axis.code(), bits);
        assert_eq!(field.axis.placement(), placement);
        assert!(field.axis.is_data());
        assert_eq!(table.fields[1].axis, PivotAxis::None);
        let on_row = placement == PivotAxis::Row;
        let on_column = placement == PivotAxis::Column;
        assert_eq!(
            table.row_fields,
            if on_row {
                vec![PivotAxisField::Field(0)]
            } else {
                Vec::new()
            }
        );
        assert_eq!(
            table.column_fields,
            if on_column {
                vec![PivotAxisField::Field(0)]
            } else {
                Vec::new()
            }
        );
        assert_eq!(
            table.page_entries.len(),
            usize::from(placement == PivotAxis::Page)
        );
        assert_eq!(table.data_items[0].source_field_index, 0);

        // A no-op save is byte-identical.
        let noop = litchi_xls::Package::from_bytes(&original)
            .unwrap()
            .edit_pivot_views()
            .unwrap()
            .commit()
            .unwrap()
            .patch()
            .after()
            .to_vec();
        assert_eq!(noop, original, "{bits:#x}");

        // An edited table keeps the combined bits.
        let mut editor = litchi_xls::Package::from_bytes(&original)
            .unwrap()
            .edit_pivot_views()
            .unwrap();
        editor
            .update_by_name(0, "CombinedPivot", |table| {
                table.view.name = "RenamedPivot".to_string();
            })
            .unwrap();
        let rewritten = editor.commit().unwrap().patch().after().to_vec();
        assert_ne!(rewritten, original);
        assert_eq!(sxvd_axis_bits(&rewritten), [bits, 0]);
        let reopened = Reader::new(Cursor::new(rewritten)).unwrap();
        let table = reopened
            .xls_worksheet(0)
            .unwrap()
            .pivot_table("RenamedPivot")
            .unwrap();
        assert_eq!(table.fields[0].axis, axis);
    }
}

#[test]
fn a_data_axis_field_without_a_data_item_is_unreadable_and_not_writable() {
    // Point the only SXDI (0x00C5) at the hidden field: the combined-axis
    // field is then on the data axis with no data item naming it.
    let mut bytes = combined_axis_workbook(0x0009);
    let sxdi = bytes
        .windows(4)
        .enumerate()
        .filter(|(_, window)| window[..2] == [0xC5, 0x00] && window[3] == 0)
        .map(|(offset, _)| offset)
        .find(|&offset| bytes[offset + 4..offset + 6] == [0, 0])
        .unwrap();
    bytes[sxdi + 4] = 1;
    let workbook = Reader::new(Cursor::new(bytes)).unwrap();
    assert!(
        workbook
            .xls_worksheet(0)
            .unwrap()
            .pivot_table("CombinedPivot")
            .is_none()
    );
    assert!(!workbook.tolerance_report().defects().is_empty());

    // An edit that removes the data item is refused.
    let original = combined_axis_workbook(0x0009);
    let mut editor = litchi_xls::Package::from_bytes(&original)
        .unwrap()
        .edit_pivot_views()
        .unwrap();
    assert!(
        editor
            .update_by_name(0, "CombinedPivot", |table| table.data_items.clear())
            .is_err()
    );
    assert_eq!(editor.commit().unwrap().patch().after().to_vec(), original);
}

#[test]
fn inactive_autosort_and_autoshow_ordinals_do_not_reference_data_fields() {
    let package = litchi_xls::Package::from_bytes(&generated_workbook()).unwrap();
    let mut edit = package.edit_pivot_views().unwrap();
    edit.update_by_index(0, 0, |view| {
        let ext = view.fields[0].extension.as_mut().unwrap();
        ext.flags &= !((1 << 9) | (1 << 11));
        ext.auto_sort_data_index = Some(57);
        ext.auto_show_data_index = Some(78);
    })
    .unwrap();
    let result = edit.commit().unwrap();
    assert_eq!(
        result
            .package()
            .reader_ref()
            .unwrap()
            .worksheet_pivot_tables(0)
            .unwrap()
            .len(),
        1
    );
}
