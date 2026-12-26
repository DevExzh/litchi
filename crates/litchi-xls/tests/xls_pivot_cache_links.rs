use std::io::Cursor;

use litchi_xls::raw::Reader;
use litchi_xls::writer::{
    Builder, PivotCacheValue, PivotDataItemConfig, PivotFieldConfig, PivotTableConfig,
};

const SXVIEW: u16 = 0x00B0;
const SXSTREAMID: u16 = 0x00D5;
const DCONREF: u16 = 0x0051;

fn pivot_config(
    name: &str,
    source_sheet_name: &str,
    first_row: u16,
    value: f64,
) -> PivotTableConfig {
    PivotTableConfig {
        name: name.to_string(),
        source_type: 1,
        source_sheet_name: source_sheet_name.to_string(),
        source_first_row: 0,
        source_last_row: 1,
        source_first_col: 0,
        source_last_col: 0,
        first_row,
        last_row: first_row + 1,
        first_col: 0,
        last_col: 1,
        first_header_row: first_row,
        first_data_row: first_row + 1,
        first_data_col: 1,
        data_field_name: "Values".to_string(),
        data_axis: 2,
        data_position: 0,
        fields: vec![PivotFieldConfig {
            axis: 8,
            subtotal_count: 0,
            subtotal_flags: 0,
            items: Vec::new(),
            name: None,
            cache_name: "Value".to_string(),
            cache_items: Vec::new(),
            is_numeric: true,
            grouping: None,
        }],
        data_items: vec![PivotDataItemConfig {
            source_field_index: 0,
            function: 0,
            display_format: 0,
            base_field_index: 0,
            base_item_index: 0,
            num_format_index: 0,
            name: "Sum of Value".to_string(),
        }],
        page_entries: Vec::new(),
        source_data: vec![vec![PivotCacheValue::Number(value)]],
    }
}

fn generated_bytes(pivots_per_sheet: &[usize]) -> Vec<u8> {
    let mut writer = Builder::new();
    for (sheet_index, &pivot_count) in pivots_per_sheet.iter().enumerate() {
        let sheet_name = format!("Source{}", sheet_index + 1);
        let sheet = writer.add_worksheet(&sheet_name).unwrap();
        for pivot_index in 0..pivot_count {
            let ordinal = pivots_per_sheet[..sheet_index].iter().sum::<usize>() + pivot_index;
            writer
                .add_pivot_table(
                    sheet,
                    pivot_config(
                        &format!("Pivot{}", ordinal + 1),
                        &sheet_name,
                        4 + u16::try_from(pivot_index).unwrap() * 4,
                        11.0 + ordinal as f64 * 11.0,
                    ),
                )
                .unwrap();
        }
    }
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    output.into_inner()
}

fn workbook_records(bytes: &[u8]) -> Vec<(u16, Vec<u8>)> {
    let mut ole =
        litchi_cfb::OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default())
            .unwrap();
    let stream = ole.open_stream(&["Workbook"]).unwrap();
    let mut records = Vec::new();
    let mut offset = 0usize;
    while offset + 4 <= stream.len() {
        let record_type = u16::from_le_bytes(stream[offset..offset + 2].try_into().unwrap());
        let length = usize::from(u16::from_le_bytes(
            stream[offset + 2..offset + 4].try_into().unwrap(),
        ));
        let end = offset + 4 + length;
        records.push((record_type, stream[offset + 4..end].to_vec()));
        offset = end;
    }
    records
}

fn record_u16_values(records: &[(u16, Vec<u8>)], record_type: u16, offset: usize) -> Vec<u16> {
    records
        .iter()
        .filter(|(kind, data)| *kind == record_type && data.len() >= offset + 2)
        .map(|(_, data)| u16::from_le_bytes(data[offset..offset + 2].try_into().unwrap()))
        .collect()
}

fn cache_streams(bytes: &[u8], count: u16) -> Vec<Vec<u8>> {
    let mut ole =
        litchi_cfb::OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default())
            .unwrap();
    (1..=count)
        .map(|stream_id| {
            let name = format!("{stream_id:04X}");
            ole.open_stream(&["_SX_DB_CUR", &name]).unwrap()
        })
        .collect()
}

fn contains_f64(bytes: &[u8], value: f64) -> bool {
    let encoded = value.to_le_bytes();
    bytes.windows(encoded.len()).any(|window| window == encoded)
}

#[test]
fn pivot_cache_links_progress_across_two_worksheets() {
    let bytes = generated_bytes(&[1, 1]);
    let records = workbook_records(&bytes);
    assert_eq!(record_u16_values(&records, SXVIEW, 14), vec![0, 1]);
    assert_eq!(record_u16_values(&records, SXSTREAMID, 0), vec![1, 2]);

    let dconrefs = records
        .iter()
        .filter(|(record_type, _)| *record_type == DCONREF)
        .map(|(_, data)| data.as_slice())
        .collect::<Vec<_>>();
    assert_eq!(dconrefs.len(), 2);
    assert!(dconrefs[0].windows(7).any(|window| window == b"Source1"));
    assert!(dconrefs[1].windows(7).any(|window| window == b"Source2"));

    let caches = cache_streams(&bytes, 2);
    assert_ne!(caches[0], caches[1]);
    assert!(contains_f64(&caches[0], 11.0));
    assert!(!contains_f64(&caches[0], 22.0));
    assert!(contains_f64(&caches[1], 22.0));
    assert!(!contains_f64(&caches[1], 11.0));

    let workbook = Reader::new(Cursor::new(bytes)).unwrap();
    assert_eq!(workbook.sheets().len(), 2);
    assert!(workbook.xls_worksheet(0).is_ok());
    assert!(workbook.xls_worksheet(1).is_ok());
}

#[test]
fn pivot_cache_links_progress_from_same_sheet_to_later_sheet() {
    let bytes = generated_bytes(&[2, 1]);
    let records = workbook_records(&bytes);
    assert_eq!(record_u16_values(&records, SXVIEW, 14), vec![0, 1, 2]);
    assert_eq!(record_u16_values(&records, SXSTREAMID, 0), vec![1, 2, 3]);

    let caches = cache_streams(&bytes, 3);
    for (cache_index, expected_value) in [11.0, 22.0, 33.0].into_iter().enumerate() {
        assert!(contains_f64(&caches[cache_index], expected_value));
    }

    let workbook = Reader::new(Cursor::new(bytes)).unwrap();
    assert_eq!(workbook.sheets().len(), 2);
    for (index, expected_sheet) in ["Source1", "Source1", "Source2"].into_iter().enumerate() {
        let source = workbook.pivot_cache_source(index as u16).unwrap().unwrap();
        assert_eq!(source.source_type, litchi_xls::PivotSourceType::Worksheet);
        let Some(litchi_xls::ConsolidationSource::CellRange { range, file }) = &source.reference
        else {
            panic!("expected a worksheet source range");
        };
        assert_eq!(
            file,
            &litchi_xls::ConsolidationFile::self_reference(expected_sheet).unwrap()
        );
        assert_eq!(
            (
                range.first_row(),
                range.last_row(),
                range.first_column(),
                range.last_column()
            ),
            (0, 1, 0, 0)
        );
    }
    assert!(workbook.pivot_cache_source(3).unwrap().is_none());
    assert!(workbook.xls_worksheet(0).is_ok());
    assert!(workbook.xls_worksheet(1).is_ok());
}

fn cache_header_offset(bytes: &[u8], id: u16) -> usize {
    let cache = cache_streams(bytes, id).pop().unwrap();
    bytes.windows(24).position(|s| s == &cache[..24]).unwrap()
}

#[test]
fn a_zero_named_cache_is_reported_and_omitted() {
    let source = generated_bytes(&[1]);
    let mut cache = cache_streams(&source, 1).pop().unwrap();
    let container = litchi_ole_common::object::Package::open(source).unwrap();
    for stored_id in [0u16, 1] {
        cache[8..10].copy_from_slice(&stored_id.to_le_bytes()); // SXDB stream ID
        let mut edit = container.edit().unwrap();
        edit.add_stream(vec!["_SX_DB_CUR".into(), "0000".into()], cache.clone())
            .unwrap();
        let commit = edit.commit().unwrap();
        let bytes = commit.patch().after();
        let package = litchi_xls::Package::from_bytes(bytes).unwrap();
        let reader = package.reader_ref().unwrap();
        let [valid_cache] = reader.pivot_caches() else {
            panic!("expected only the cache linked to the worksheet");
        };
        assert_eq!(valid_cache.stream_id(), 1);
        assert_eq!(reader.worksheet_pivot_tables(0).unwrap().len(), 1);
        let unreadable = litchi_xls::WorkbookDefect::PivotCacheUnreadable.into();
        let failures: Vec<_> = reader
            .tolerance_report()
            .defects()
            .iter()
            .filter(|entry| entry.defect() == unreadable)
            .map(|entry| (entry.ordinal(), entry.observed()))
            .collect();
        assert_eq!(failures, [(0, 0x00c6)]);
        assert_eq!(package.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn an_invalid_cache_link_leaves_independent_views_and_caches_available() {
    let mut bytes = generated_bytes(&[1, 1]);
    let first = cache_header_offset(&bytes, 1);
    bytes[first + 8..first + 10].copy_from_slice(&3u16.to_le_bytes());
    let workbook = Reader::new(Cursor::new(bytes)).unwrap();
    assert!(workbook.worksheet_pivot_tables(0).unwrap().is_empty());
    assert_eq!(
        workbook
            .xls_worksheet(0)
            .unwrap()
            .unreadable_pivot_cache_links(),
        1
    );
    assert_eq!(workbook.worksheet_pivot_tables(1).unwrap().len(), 1);
    assert_eq!(workbook.pivot_caches().len(), 1);
    assert_eq!(
        workbook
            .tolerance_report()
            .count(litchi_xls::WorkbookDefect::PivotCacheUnreadable),
        1
    );
}

#[test]
fn renaming_a_view_preserves_the_omitted_view_in_its_original_slot() {
    for damaged in [1, 2] {
        let mut bytes = change_stream(&generated_bytes(&[2]), &["Workbook"], |stream| {
            // Inactive automatic-sort ordinals may retain arbitrary values in
            // the source. Re-encoding this untouched SXVDEx would erase them.
            let mut offset = 0;
            while offset < stream.len() {
                let kind = u16::from_le_bytes(stream[offset..offset + 2].try_into().unwrap());
                let length = u16::from_le_bytes(stream[offset + 2..offset + 4].try_into().unwrap());
                if kind == 0x100 {
                    stream[offset + 8..offset + 10].copy_from_slice(&123u16.to_le_bytes());
                }
                offset += 4 + usize::from(length);
            }
        });
        let start = cache_header_offset(&bytes, damaged);
        bytes[start + 8..start + 10].copy_from_slice(&3u16.to_le_bytes());
        let package = litchi_xls::Package::from_bytes(&bytes).unwrap();
        let mut edit = package.edit_pivot_views().unwrap();
        assert_eq!(edit.pivot_tables(0).unwrap().len(), 1);
        edit.update_by_index(0, 0, |view| view.view.name = "Renamed".into())
            .unwrap();
        let mut saved = Vec::new();
        let commit = edit.commit().unwrap();
        commit.package().write_to(&mut saved).unwrap();
        let replay = package.apply_pivot_views(commit.patch()).unwrap();
        let mut replayed = Vec::new();
        replay.package().write_to(&mut replayed).unwrap();
        assert_eq!(replayed, saved);

        let reopened = litchi_xls::Package::from_bytes(&saved).unwrap();
        let sheet = reopened.reader_ref().unwrap().xls_worksheet(0).unwrap();
        assert_eq!(sheet.source_pivot_table_count(), 2);
        assert_eq!(sheet.unreadable_pivot_cache_links(), 1);
        assert_eq!(sheet.pivot_tables()[0].view.name, "Renamed");
        let before = workbook_records(&bytes);
        let after = workbook_records(&saved);
        fn omitted(records: &[(u16, Vec<u8>)], damaged: u16) -> &[(u16, Vec<u8>)] {
            let start = records
                .iter()
                .enumerate()
                .filter(|(_, r)| r.0 == SXVIEW)
                .nth(usize::from(damaged - 1))
                .unwrap()
                .0;
            let count = records[start + 1..]
                .iter()
                .take_while(|r| r.0 != SXVIEW && r.0 != 0xa)
                .count();
            &records[start..=start + count]
        }
        assert_eq!(omitted(&after, damaged), omitted(&before, damaged));
        let untouched = |record: &&(u16, Vec<u8>)| !matches!(record.0, SXVIEW | 0x0802);
        assert!(
            before
                .iter()
                .filter(untouched)
                .eq(after.iter().filter(untouched))
        );

        assert_eq!(cache_streams(&bytes, 2), cache_streams(&saved, 2));
    }
}

fn change_stream(bytes: &[u8], target: &[&str], change: impl Fn(&mut Vec<u8>)) -> Vec<u8> {
    let mut ole = litchi_cfb::OleFile::open(Cursor::new(bytes), Default::default()).unwrap();
    let mut writer = litchi_cfb::OleWriter::new();
    for path in ole.list_streams() {
        let parts: Vec<_> = path.iter().map(String::as_str).collect();
        let mut stream = ole.open_stream(&parts).unwrap();
        if parts == target {
            change(&mut stream);
        }
        writer.create_stream(&parts, &stream).unwrap();
    }
    let mut out = Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    out.into_inner()
}

fn empty_chart_substream(workbook: &[u8]) -> Vec<u8> {
    let bof_len = usize::from(u16::from_le_bytes([workbook[2], workbook[3]]));
    let mut chart = workbook[..4 + bof_len].to_vec();
    chart[6..8].copy_from_slice(&0x0020u16.to_le_bytes());
    chart.extend([0x0a, 0, 0, 0]);
    chart
}

#[test]
fn adding_a_view_after_an_omitted_view_uses_the_worksheet_eof() {
    let mut bytes = change_stream(&generated_bytes(&[2]), &["Workbook"], |stream| {
        let chart = empty_chart_substream(stream);
        let mut pos = 0;
        while u16::from_le_bytes(stream[pos..pos + 2].try_into().unwrap()) != SXVIEW {
            pos += 4 + usize::from(u16::from_le_bytes([stream[pos + 2], stream[pos + 3]]));
        }
        stream.splice(pos..pos, chart);
    });
    let start = cache_header_offset(&bytes, 2);
    bytes[start + 8..start + 10].copy_from_slice(&3u16.to_le_bytes());
    let source = litchi_xls::Package::from_bytes(&bytes).unwrap();
    let mut edit = source.edit_pivot_views().unwrap();
    let mut added = edit.pivot_tables(0).unwrap()[0].clone();
    added.view.name = "Appended".into();
    added.view.first_row += 30;
    added.view.last_row += 30;
    added.view.first_header_row += 30;
    added.view.first_data_row += 30;
    edit.add(0, added).unwrap();
    let saved = edit.commit().unwrap();
    let sheet = saved
        .package()
        .reader_ref()
        .unwrap()
        .xls_worksheet(0)
        .unwrap();
    assert_eq!(sheet.source_pivot_table_count(), 3);
    assert_eq!(sheet.unreadable_pivot_cache_links(), 1);
    assert_eq!(sheet.pivot_tables()[1].view.name, "Appended");
}

#[test]
fn adding_a_view_requires_the_worksheets_own_eof() {
    let bytes = change_stream(&generated_bytes(&[1, 0]), &["Workbook"], |stream| {
        assert!(stream.ends_with(&[0x0a, 0, 0, 0]));
        stream.truncate(stream.len() - 4);
        stream.extend(empty_chart_substream(stream));
    });
    let source = litchi_xls::Package::from_bytes(&bytes).unwrap();
    let mut edit = source.edit_pivot_views().unwrap();
    let added = edit.pivot_tables(0).unwrap()[0].clone();
    edit.add(1, added).unwrap();
    assert!(matches!(
        edit.commit(),
        Err(litchi_xls::Error::InvalidRecord {
            record_type: 0x000a,
            ..
        })
    ));
}

#[test]
fn a_broken_physical_cache_frame_is_isolated_to_its_dependent_view() {
    let source = generated_bytes(&[2]);
    let corruptions: [fn(&mut Vec<u8>); 5] = [
        |s| s[2..4].copy_from_slice(&u16::MAX.to_le_bytes()),
        |s| {
            s.pop();
        }, // partial EOF header
        |s| {
            s.truncate(s.len() - 4);
            s.extend([0xa, 0, 1, 0, 0]);
        },
        |s| s.extend([0xa, 0, 0, 0]), // records after EOF
        |s| {
            s.truncate(s.len() - 4);
            s[4..8].copy_from_slice(&2u32.to_le_bytes());
        },
    ];
    for corrupt in corruptions {
        let bytes = change_stream(&source, &["_SX_DB_CUR", "0001"], corrupt);
        let package = litchi_xls::Package::from_bytes(&bytes).unwrap();
        let reader = package.reader_ref().unwrap();
        let sheet = reader.xls_worksheet(0).unwrap();
        assert_eq!(sheet.source_pivot_table_count(), 2);
        assert_eq!(sheet.unreadable_pivot_cache_links(), 1);
        assert_eq!(sheet.pivot_tables()[0].view.name, "Pivot2");
        assert_eq!(
            reader
                .tolerance_report()
                .count(litchi_xls::WorkbookDefect::PivotCacheUnreadable),
            1
        );
        assert_eq!(
            reader
                .tolerance_report()
                .count(litchi_xls::WorkbookDefect::PivotCacheEofMissing),
            0
        );
        let mut saved = Vec::new();
        package.write_to(&mut saved).unwrap();
        assert_eq!(saved, bytes);
    }
}

#[test]
fn a_complete_cache_can_end_at_its_stream_boundary() {
    let source = generated_bytes(&[2]);
    let bytes = change_stream(&source, &["_SX_DB_CUR", "0001"], |s| {
        s.truncate(s.len() - 4)
    });
    let package = litchi_xls::Package::from_bytes(&bytes).unwrap();
    let reader = package.reader_ref().unwrap();
    assert_eq!(reader.xls_worksheet(0).unwrap().pivot_tables().len(), 2);
    let original = litchi_xls::Package::from_bytes(&source).unwrap();
    assert_eq!(
        reader.pivot_caches(),
        original.reader_ref().unwrap().pivot_caches()
    );
    assert_eq!(
        reader
            .tolerance_report()
            .count(litchi_xls::WorkbookDefect::PivotCacheEofMissing),
        1
    );
    assert_eq!(
        reader
            .tolerance_report()
            .count(litchi_xls::WorkbookDefect::PivotCacheUnreadable),
        0
    );
    let mut saved = Vec::new();
    package.write_to(&mut saved).unwrap();
    assert_eq!(saved, bytes);
}

#[test]
fn missing_invalid_records_are_reported_on_a_strict_package_open() {
    let mut w = Builder::new();
    let sheet = w.add_worksheet("Source").unwrap();
    let mut cfg = pivot_config("Summary", "Source", 4, 10.);
    cfg.source_data.clear();
    w.add_pivot_table(sheet, cfg).unwrap();
    let mut bytes = Vec::new();
    w.build().unwrap().write_to(&mut bytes).unwrap();
    let first = cache_header_offset(&bytes, 1);
    bytes[first + 4..first + 8].copy_from_slice(&1u32.to_le_bytes());
    bytes[first + 10..first + 12].copy_from_slice(&0x23u16.to_le_bytes());
    let package = litchi_xls::Package::from_bytes(&bytes).unwrap();
    let reader = package.reader_ref().unwrap();
    assert_eq!(
        reader
            .tolerance_report()
            .count(litchi_xls::WorkbookDefect::PivotCacheRecordsMissing),
        1
    );
    assert_eq!(reader.worksheet_pivot_tables(0).unwrap().len(), 1);
    assert!(!reader.pivot_caches()[0].has_saved_records());
    let mut saved = Vec::new();
    package.write_to(&mut saved).unwrap();
    assert_eq!(saved, bytes);
}

#[test]
fn damaged_pivot_view_and_cache_keep_their_places_between_readable_reports() {
    let mut bytes = change_stream(&generated_bytes(&[5]), &["Workbook"], |stream| {
        let mut pos = 0;
        let mut view = 0;
        while pos + 4 <= stream.len() {
            let kind = u16::from_le_bytes(stream[pos..pos + 2].try_into().unwrap());
            let len = u16::from_le_bytes(stream[pos + 2..pos + 4].try_into().unwrap());
            if kind == SXVIEW {
                view += 1;
            }
            if kind == 0xb1 && view == 2 {
                stream[pos + 4] = 3; // Invalid field axis.
            }
            if kind == SXVIEW && view == 4 {
                stream[pos + 4 + 42..pos + 4 + 44].fill(255); // Truncated caption.
                break;
            }
            pos += 4 + usize::from(len);
        }
    });
    let pos = cache_header_offset(&bytes, 3);
    bytes[pos + 8..pos + 10].fill(0);
    let reader = Reader::new(Cursor::new(bytes)).unwrap();
    let views = reader.pivot_reports(0).unwrap();
    assert_eq!(views.len(), 5);
    for (i, view) in views.iter().enumerate() {
        assert_eq!(view.table.name, format!("Pivot{}", i + 1));
        assert_eq!(view.table.cache_id as usize, i + 1);
        assert_eq!(
            view.table.location_ref,
            format!("A{}:B{}", i * 4 + 5, i * 4 + 6)
        );
        assert_eq!(view.settings.layout.is_some(), matches!(i, 0 | 4));
    }
    assert_eq!(views[4].table.data_fields[0].field_name, "Value");
    assert_eq!(reader.worksheet_pivot_tables(0).unwrap().len(), 2);
}

#[test]
fn pivot_selection_precedes_the_shared_label_budget_across_tabs() {
    let reader = Reader::new(Cursor::new(generated_bytes(&[2, 1]))).unwrap();
    let labels = litchi_sheet::pivot::read::LabelBudget::new();
    // Leave space for one report after earlier views in a large workbook.
    assert!(labels.admit(
        &[],
        &mut std::iter::empty(),
        &mut std::iter::once(32 * 1024 * 1024 - 300)
    ));
    let mut views = reader.iter_pivot_reports(reader.xls_worksheet(0).unwrap(), labels.clone());
    let (second, ..) = views.nth(1).unwrap().unwrap();
    assert_eq!(second.table.name, "Pivot2");
    assert_eq!(second.table.field_names, ["Value"]);
    let (third, ..) = reader
        .iter_pivot_reports(reader.xls_worksheet(1).unwrap(), labels)
        .next()
        .unwrap()
        .unwrap();
    assert_eq!(third.table.name, "Pivot3");
    assert_eq!(third.table.location_ref, "A5:B6");
    assert!(third.settings.layout.is_none());
    assert!(third.table.field_names.is_empty());
}

#[test]
fn pivot_sort_direction_and_value_function_follow_their_biff_codes() {
    use litchi_sheet::pivot::{PivotValueFunction as Function, SortType};
    use litchi_xls::pivot_table::{SXDI_TYPE, SXVDEX_TYPE};
    let source = include_bytes!(
        "../../../test-data/libreoffice-core/sc/qa/unit/data/xls/pivottable_empty_item.xls"
    );
    for (bits, code, sort, aggregate) in [
        (0x0600u16, 2u16, SortType::Ascending, Function::Average),
        (0x0200, 3, SortType::Descending, Function::Max),
    ] {
        let bytes = change_stream(source, &["Workbook"], |stream| {
            let mut pos = 0;
            let mut first_field = true;
            while pos + 4 <= stream.len() {
                let kind = u16::from_le_bytes([stream[pos], stream[pos + 1]]);
                let len = u16::from_le_bytes([stream[pos + 2], stream[pos + 3]]);
                let data = &mut stream[pos + 4..pos + 4 + usize::from(len)];
                if kind == SXVDEX_TYPE && first_field {
                    let flags = u16::from_le_bytes([data[0], data[1]]);
                    data[..2].copy_from_slice(&(flags & !0x0600 | bits).to_le_bytes());
                    first_field = false;
                }
                if kind == SXDI_TYPE {
                    data[2..4].copy_from_slice(&code.to_le_bytes());
                    break;
                }
                pos += 4 + usize::from(len);
            }
        });
        let reader = Reader::new(Cursor::new(bytes)).unwrap();
        let report = &reader.pivot_reports(0).unwrap()[0];
        assert_eq!(report.sorted_fields, [("Category".to_owned(), sort)]);
        assert_eq!(report.table.data_fields[0].function, aggregate);
    }
}

#[test]
fn pivot_collapsed_items_use_the_grouped_cache_heading() {
    let source = include_bytes!(
        "../../../test-data/libreoffice-core/sc/qa/unit/data/xls/pivottable_dates_grouping.xls"
    );
    let reader = Reader::new(Cursor::new(source.as_slice())).unwrap();
    let report = &reader.pivot_reports(1).unwrap()[0];
    assert_eq!(report.collapsed_fields, ["Date2"]);
}

fn pivot_offsets(stream: &[u8]) -> Vec<usize> {
    litchi_biff::Records::new(stream, Default::default())
        .unwrap()
        .map(Result::unwrap)
        .filter(|r| r.kind().get() == SXVIEW)
        .map(|r| r.offset())
        .collect()
}

#[test]
fn pivot_field_limit_leaves_the_next_view_and_worksheet_readable() {
    let bytes = change_stream(&generated_bytes(&[3, 1]), &["Workbook"], |stream| {
        let start = pivot_offsets(stream)[1];
        let len = u16::from_le_bytes([stream[start + 2], stream[start + 3]]);
        let header = &mut stream[start + 4..start + 4 + usize::from(len)];
        header[22..24].fill(255);
        assert!(matches!(
            litchi_xls::pivot_table::parse_sxview(header),
            Err(litchi_xls::Error::ReaderLimit { limit: 4096, .. })
        ));
    });
    let reader = Reader::new(Cursor::new(bytes)).unwrap();
    let views = reader.pivot_reports(0).unwrap();
    assert_eq!(views.len(), 3);
    assert_eq!(views[0].table.field_names, ["Value"]);
    assert_eq!(views[1].table.name, "Pivot2");
    assert_eq!(views[1].table.location_ref, "A9:B10");
    assert!(views[1].settings.layout.is_none());
    assert_eq!(views[2].table.field_names, ["Value"]);
    assert_eq!(
        reader.pivot_reports(1).unwrap()[0].table.field_names,
        ["Value"]
    );
    assert_eq!(
        reader
            .tolerance_report()
            .count(litchi_xls::WorksheetDefect::PivotTableUnreadable),
        1
    );
}

#[test]
fn pivot_extension_limit_discards_only_the_oversized_details() {
    let bytes = change_stream(&generated_bytes(&[2]), &["Workbook"], |stream| {
        let second = pivot_offsets(stream)[1];
        let mut extension = vec![0; 4 + 8192];
        extension[..6].copy_from_slice(&[0x64, 8, 0, 32, 0x64, 8]);
        stream.splice(second..second, extension.repeat(129));
    });
    let reader = Reader::new(Cursor::new(bytes)).unwrap();
    let views = reader.pivot_reports(0).unwrap();
    assert_eq!(views.len(), 2);
    assert_eq!(views[0].table.name, "Pivot1");
    assert_eq!(views[0].table.location_ref, "A5:B6");
    assert!(views[0].settings.layout.is_none());
    assert_eq!(views[1].table.field_names, ["Value"]);
}

#[test]
fn pivot_view_limit_keeps_the_excess_header_without_building_another_table() {
    let bytes = change_stream(&generated_bytes(&[2]), &["Workbook"], |stream| {
        let offsets = pivot_offsets(stream);
        let mut view = stream[offsets[0]..offsets[1]].to_vec();
        let mut extra = Vec::new();
        for i in 2..=1024u16 {
            for (offset, row) in [(0, 4), (2, 5), (8, 4), (10, 5)] {
                view[4 + offset..6 + offset].copy_from_slice(&(row + 4 * i).to_le_bytes());
            }
            extra.extend_from_slice(&view);
        }
        stream.splice(offsets[1]..offsets[1], extra);
    });
    let reader = Reader::new(Cursor::new(bytes)).unwrap();
    let sheet = reader.xls_worksheet(0).unwrap();
    assert_eq!(sheet.source_pivot_table_count(), 1025);
    assert_eq!(sheet.pivot_tables().len(), 1024);
    let views = reader.pivot_reports(0).unwrap();
    assert_eq!(views.len(), 1025);
    assert_eq!(views[1024].table.name, "Pivot2");
    assert_eq!(views[1024].table.location_ref, "A9:B10");
    assert!(views[1024].settings.layout.is_none());
}
