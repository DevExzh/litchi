use std::io::Cursor;
use std::path::PathBuf;

use litchi_xls::writer::{
    Builder, PivotCacheValue, PivotFieldConfig, PivotItemConfig, PivotTableConfig,
};
use litchi_xls::{PivotCacheDateTime, PivotCacheError, PivotCacheItem, raw::Reader};

fn typed_items() -> Vec<PivotCacheItem> {
    vec![
        PivotCacheItem::Boolean(false),
        PivotCacheItem::Boolean(true),
        PivotCacheItem::Error(PivotCacheError::DivisionByZero),
        PivotCacheItem::DateTime(PivotCacheDateTime::try_new(2026, 7, 19, 12, 34, 56).unwrap()),
        PivotCacheItem::Empty,
    ]
}

fn typed_config(name: &str, sheet_name: &str) -> PivotTableConfig {
    PivotTableConfig {
        name: name.to_string(),
        source_type: 1,
        source_sheet_name: sheet_name.to_string(),
        source_first_row: 0,
        source_last_row: 5,
        source_first_col: 0,
        source_last_col: 0,
        first_row: 8,
        last_row: 13,
        first_col: 0,
        last_col: 1,
        first_header_row: 8,
        first_data_row: 9,
        first_data_col: 1,
        data_field_name: "Values".to_string(),
        data_axis: 0,
        data_position: 0,
        fields: vec![PivotFieldConfig {
            axis: 1,
            subtotal_count: 0,
            subtotal_flags: 0,
            items: (0..5)
                .map(|index| PivotItemConfig {
                    item_type: 0,
                    flags: 0,
                    cache_index: index,
                    name: None,
                })
                .collect(),
            name: None,
            cache_name: "Mixed".to_string(),
            cache_items: typed_items(),
            is_numeric: false,
            grouping: None,
        }],
        data_items: Vec::new(),
        page_entries: Vec::new(),
        source_data: vec![
            vec![PivotCacheValue::Boolean(false)],
            vec![PivotCacheValue::Boolean(true)],
            vec![PivotCacheValue::Error(PivotCacheError::DivisionByZero)],
            vec![PivotCacheValue::DateTime(
                PivotCacheDateTime::try_new(2026, 7, 19, 12, 34, 56).unwrap(),
            )],
            vec![PivotCacheValue::Empty],
        ],
    }
}

fn write_typed_workbook(sheet_count: usize) -> Vec<u8> {
    let mut writer = Builder::new();
    for index in 0..sheet_count {
        let sheet_name = format!("Typed{}", index + 1);
        let sheet = writer.add_worksheet(&sheet_name).unwrap();
        writer
            .add_pivot_table(
                sheet,
                typed_config(&format!("Pivot{}", index + 1), &sheet_name),
            )
            .unwrap();
    }
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    output.into_inner()
}

fn cache_stream(bytes: &[u8], id: u16) -> Vec<u8> {
    let mut ole =
        litchi_cfb::OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default())
            .unwrap();
    ole.open_stream(&["_SX_DB_CUR", &format!("{id:04X}")])
        .unwrap()
}

fn records(bytes: &[u8]) -> Vec<(u16, Vec<u8>)> {
    let mut result = Vec::new();
    let mut offset = 0usize;
    while offset < bytes.len() {
        let kind = u16::from_le_bytes(bytes[offset..offset + 2].try_into().unwrap());
        let len = usize::from(u16::from_le_bytes(
            bytes[offset + 2..offset + 4].try_into().unwrap(),
        ));
        result.push((kind, bytes[offset + 4..offset + 4 + len].to_vec()));
        offset += 4 + len;
    }
    result
}

#[test]
fn typed_cache_items_emit_exact_flags_payloads_and_rows() {
    let bytes = write_typed_workbook(1);
    let cache = cache_stream(&bytes, 1);
    let records = records(&cache);
    let field = records.iter().find(|(kind, _)| *kind == 0x00C7).unwrap();
    assert_eq!(
        u16::from_le_bytes(field.1[0..2].try_into().unwrap()),
        0x0D81
    );
    assert_eq!(u16::from_le_bytes(field.1[6..8].try_into().unwrap()), 5);
    assert_eq!(u16::from_le_bytes(field.1[12..14].try_into().unwrap()), 5);

    let typed = records
        .iter()
        .filter(|(kind, _)| matches!(*kind, 0x00CA | 0x00CB | 0x00CE | 0x00CF))
        .collect::<Vec<_>>();
    assert_eq!(
        typed.iter().map(|record| record.0).collect::<Vec<_>>(),
        vec![0x00CA, 0x00CA, 0x00CB, 0x00CE, 0x00CF]
    );
    assert_eq!(typed[0].1, 0u16.to_le_bytes());
    assert_eq!(typed[1].1, 1u16.to_le_bytes());
    assert_eq!(typed[2].1, 0x0007u16.to_le_bytes());
    assert_eq!(typed[3].1, vec![0xEA, 0x07, 0x07, 0x00, 19, 12, 34, 56]);
    assert!(typed[4].1.is_empty());
    assert_eq!(
        records
            .iter()
            .filter(|(kind, _)| *kind == 0x00C8)
            .map(|record| record.1.clone())
            .collect::<Vec<_>>(),
        vec![vec![0], vec![1], vec![2], vec![3], vec![4]]
    );

    let workbook = Reader::new(Cursor::new(bytes)).unwrap();
    assert_eq!(workbook.pivot_caches().len(), 1);
    let cache = &workbook.pivot_caches()[0];
    for ordinal in 0..5u16 {
        assert_eq!(
            cache.row_shared_indices(usize::from(ordinal)),
            Some([ordinal].as_slice())
        );
    }
    assert_eq!(cache.row_shared_indices(5), None);
    assert_eq!(
        workbook.pivot_caches()[0].fields()[0].items(),
        typed_items()
    );
    assert_eq!(
        workbook.pivot_caches()[0]
            .rows()
            .iter()
            .map(|row| row[0].clone())
            .collect::<Vec<_>>(),
        typed_items()
    );
}

#[test]
fn typed_caches_coexist_with_workbook_global_stream_ids() {
    let bytes = write_typed_workbook(2);
    assert!(!cache_stream(&bytes, 1).is_empty());
    assert!(!cache_stream(&bytes, 2).is_empty());
    let workbook = Reader::new(Cursor::new(bytes)).unwrap();
    assert_eq!(
        workbook
            .pivot_caches()
            .iter()
            .map(litchi_xls::PivotCache::stream_id)
            .collect::<Vec<_>>(),
        vec![1, 2]
    );
    assert_eq!(
        workbook.pivot_caches()[0].rows(),
        workbook.pivot_caches()[1].rows()
    );
}

#[test]
fn reads_libreoffice_boolean_and_empty_pivot_caches() {
    let root = PathBuf::from(env!("CARGO_MANIFEST_DIR"));
    for (name, expected) in [
        (
            "pivottable_bool_field_filter.xls",
            PivotCacheItem::Boolean(true),
        ),
        ("pivottable_empty_item.xls", PivotCacheItem::Empty),
    ] {
        let path = root
            .join("../../test-data/libreoffice-core/sc/qa/unit/data/xls")
            .join(name);
        let workbook = Reader::new(std::fs::File::open(path).unwrap()).unwrap();
        assert!(
            workbook
                .pivot_caches()
                .iter()
                .flat_map(litchi_xls::PivotCache::fields)
                .flat_map(litchi_xls::PivotCacheField::items)
                .any(|item| item == &expected)
        );
    }
}

#[test]
fn malformed_typed_records_are_rejected_and_invalid_add_is_atomic() {
    assert!(PivotCacheError::try_from(1).is_err());
    assert!(PivotCacheDateTime::try_new(2026, 2, 30, 0, 0, 0).is_err());

    let bytes = write_typed_workbook(1);
    let mut cache = cache_stream(&bytes, 1);
    let boolean = cache
        .windows(4)
        .position(|window| window == [0xCA, 0x00, 0x02, 0x00])
        .unwrap();
    cache[boolean + 4..boolean + 6].copy_from_slice(&2u16.to_le_bytes());
    assert!(litchi_xls::pivot_table::parse_pivot_cache_stream(&cache).is_err());

    let mut writer = Builder::new();
    let sheet = writer.add_worksheet("Atomic").unwrap();
    let mut invalid = typed_config("Invalid", "Atomic");
    invalid.fields[0]
        .cache_items
        .push(PivotCacheItem::Boolean(false));
    assert!(writer.add_pivot_table(sheet, invalid).is_err());
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    let workbook = Reader::new(Cursor::new(output.into_inner())).unwrap();
    assert!(workbook.pivot_caches().is_empty());
}

/// An ODBC cache's SQL type reads as stored, and so does a field with
/// `fAllAtoms` set and no stored items, as Excel writes calculated fields
/// ([MS-XLS] 2.4.283), and a grouping field that stores only group items
/// without it. A field that stores SRCSXOPER items without `fAllAtoms`
/// breaks the rule that `catm` is then zero and is refused.
#[test]
fn a_cache_field_reads_its_sql_type_and_its_stored_items() {
    let bytes = write_typed_workbook(1);
    let original = cache_stream(&bytes, 1);

    let mut sql_typed = original.clone();
    let at = sql_typed
        .windows(6)
        .position(|window| window == [0xBB, 0x01, 0x02, 0x00, 0x00, 0x00])
        .unwrap();
    sql_typed[at + 4] = 4;
    assert!(litchi_xls::pivot_table::parse_pivot_cache_stream(&sql_typed).is_ok());

    // A calculated field after the standard one: `fAllAtoms` and
    // `fCalculatedField` set, no items.
    let mut parsed = records(&original);
    let total = u16::from_le_bytes(parsed[0].1[12..14].try_into().unwrap());
    parsed[0].1[12..14].copy_from_slice(&(total + 1).to_le_bytes());
    let rows = parsed
        .iter()
        .position(|(kind, _)| matches!(*kind, 0x00C8 | 0x000A))
        .unwrap();
    let mut calculated = 0x8001u16.to_le_bytes().to_vec();
    calculated.extend_from_slice(&[0; 12]);
    calculated.extend_from_slice(&[4, 0, 0]);
    calculated.extend_from_slice(b"Calc");
    parsed.insert(rows, (0x01BB, vec![0, 0]));
    parsed.insert(rows, (0x00C7, calculated));
    let mut with_calculated = Vec::new();
    for (kind, body) in &parsed {
        with_calculated.extend_from_slice(&kind.to_le_bytes());
        with_calculated.extend_from_slice(&u16::try_from(body.len()).unwrap().to_le_bytes());
        with_calculated.extend_from_slice(body);
    }
    let cache = litchi_xls::pivot_table::parse_pivot_cache_stream(&with_calculated).unwrap();
    assert_eq!(cache.fields().len(), 2);
    assert_eq!(cache.fields()[0].items().len(), 5);
    assert!(cache.fields()[1].items().is_empty());

    // A discrete grouping field after the standard one stores its group
    // items (`csxoper`) and no SRCSXOPER items: `catm` is zero, so the
    // `fAllAtoms` rule does not apply and the field reads without the flag.
    let mut parsed = records(&original);
    parsed[0].1[12..14].copy_from_slice(&(total + 1).to_le_bytes());
    let first_item = parsed.iter().position(|(kind, _)| *kind == 0x01BB).unwrap() + 1;
    let group_item = parsed[first_item].clone();
    let rows = parsed
        .iter()
        .position(|(kind, _)| matches!(*kind, 0x00C8 | 0x000A))
        .unwrap();
    let mut grouping = 0u16.to_le_bytes().to_vec();
    // ifdbParent, ifdbBase, citmUnq, csxoper = 2, cisxoper = 5, catm = 0.
    grouping.extend_from_slice(&[0, 0, 0, 0, 0, 0, 2, 0, 5, 0, 0, 0]);
    grouping.extend_from_slice(&[5, 0, 0]);
    grouping.extend_from_slice(b"Group");
    let mut item_to_group = Vec::new();
    for group in [0u16, 0, 1, 1, 1] {
        item_to_group.extend_from_slice(&group.to_le_bytes());
    }
    parsed.insert(rows, (0x00D9, item_to_group));
    parsed.insert(rows, group_item.clone());
    parsed.insert(rows, group_item);
    parsed.insert(rows, (0x01BB, vec![0, 0]));
    parsed.insert(rows, (0x00C7, grouping));
    let mut with_grouping = Vec::new();
    for (kind, body) in &parsed {
        with_grouping.extend_from_slice(&kind.to_le_bytes());
        with_grouping.extend_from_slice(&u16::try_from(body.len()).unwrap().to_le_bytes());
        with_grouping.extend_from_slice(body);
    }
    let cache = litchi_xls::pivot_table::parse_pivot_cache_stream(&with_grouping).unwrap();
    assert_eq!(cache.fields().len(), 2);
    assert!(cache.fields()[1].items().is_empty());
    assert!(cache.fields()[1].grouping().is_some());

    let mut flagless = original;
    let field = flagless
        .windows(4)
        .position(|window| window == [0xC7, 0x00, window[2], window[3]])
        .unwrap();
    flagless[field + 4] &= !1;
    assert!(litchi_xls::pivot_table::parse_pivot_cache_stream(&flagless).is_err());
}

/// A workbook whose PivotCache stores items without `fAllAtoms` opens with
/// the cache and its PivotTables left out and the refusal recorded, so
/// nothing is dropped silently.
#[test]
fn a_cache_with_items_but_no_all_atoms_is_left_out_and_recorded() {
    let mut bytes = write_typed_workbook(1);
    let original = cache_stream(&bytes, 1);
    let parsed = records(&original);
    let (_, field) = parsed
        .iter()
        .find(|(kind, _)| *kind == 0x00C7)
        .expect("the cache has a field");
    assert_ne!(field[0] & 1, 0, "the written field sets fAllAtoms");
    let mut needle = 0x00C7u16.to_le_bytes().to_vec();
    needle.extend_from_slice(&u16::try_from(field.len()).unwrap().to_le_bytes());
    needle.extend_from_slice(field);
    let at = bytes
        .windows(needle.len())
        .position(|window| window == needle.as_slice())
        .expect("the field record is stored contiguously");
    assert_eq!(
        bytes
            .windows(needle.len())
            .filter(|window| *window == needle.as_slice())
            .count(),
        1
    );
    bytes[at + 4] &= !1;

    let package = litchi_xls::Package::from_bytes(&bytes).unwrap();
    let workbook = package.workbook();
    assert_eq!(
        workbook
            .tolerance_report()
            .unwrap()
            .count(litchi_xls::WorkbookDefect::PivotCacheUnreadable),
        1
    );
    assert!(workbook.reader_ref().unwrap().pivot_caches().is_empty());
}
