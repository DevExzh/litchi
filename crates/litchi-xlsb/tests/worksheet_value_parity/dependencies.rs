//! Dependency parts must be admitted before the first callback even if
//! the selected worksheet contains no formula, CF or DV records.

use super::*;

const TABLE: &str = "xl/tables/table1.bin";
const LINK: &str = "xl/externalLinks/externalLink1.bin";
const SIMPLE: &[u8] =
    include_bytes!("../../../../test-data/unified-ops/acceptance-fixtures/table.xlsb");
const CONNECTIONS: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-connections.xlsb");
const LINKS: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-links-objects.xlsb");
const OTHER_LINK: &[u8] = include_bytes!("../../../../test-data/ooxml/xlsb/bug66682.xlsb");

fn scalars_only(source: &[u8]) -> Vec<u8> {
    let archive = ArchiveReader::new(source, ArchiveLimits::default()).unwrap();
    let mut writer = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    for name in archive.file_names() {
        let mut bytes = archive.read(name).unwrap();
        if name.starts_with("xl/worksheets/sheet") && name.ends_with(".bin") {
            let start = first(&bytes, kind::BEGIN_SHEET_DATA).offset();
            bytes.truncate(start);
            bytes.extend(record(kind::BEGIN_SHEET_DATA, &[]));
            bytes.extend(rk(0, 10));
            bytes.extend(record(kind::END_SHEET_DATA, &[]));
            bytes.extend(record(kind::END_SHEET, &[]));
        }
        writer.write_stored(name, &bytes).unwrap();
    }
    writer.finish_to_bytes().unwrap()
}

#[track_caller]
fn refused(source: &[u8], name: &str, data: &[u8]) {
    let bytes = replace_part(source, name, data, true, false);
    let expected = compare(&bytes).unwrap_err();
    let book = SourceBackedWorkbook::from_reader(Cursor::new(bytes)).unwrap();
    let sheet = book.worksheet_by_index(0).unwrap().unwrap();
    let mut delivered = 0;
    let error = sheet
        .visit_cached_values(|_, _| {
            delivered += 1;
            ControlFlow::Break(())
        })
        .unwrap_err();
    assert_eq!(delivered, 0);
    assert_eq!(format!("{error:?}"), format!("{expected:?}"));
}

#[test]
fn malformed_tables_and_links_are_refused_before_delivery() {
    for (source, name) in [
        (SIMPLE, TABLE),
        (CONNECTIONS, TABLE),
        (LINKS, LINK),
        (OTHER_LINK, LINK),
        (
            include_bytes!(
                "../../../../test-data/microsoft-office/excel/excel-pivot-controls.xlsb"
            )
            .as_slice(),
            TABLE,
        ),
        (
            include_bytes!(
                "../../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsb"
            )
            .as_slice(),
            TABLE,
        ),
        (
            include_bytes!(
                "../../../../test-data/microsoft-office/excel/excel-visual-analytics.xlsb"
            )
            .as_slice(),
            TABLE,
        ),
    ] {
        let plain = scalars_only(source);
        if name == LINK {
            assert_eq!(
                read(&plain, true, Limits::DEFAULT).unwrap().0,
                [(0, 0, CellValue::Int(10))]
            );
        }
        for data in [&[0x81][..], &[]] {
            refused(source, name, data);
            refused(&plain, name, data);
        }
    }
}

#[test]
fn truncated_dependency_records_match_at_each_cut() {
    for (source, name) in [(SIMPLE, TABLE), (CONNECTIONS, TABLE), (LINKS, LINK)] {
        let data = ArchiveReader::new(source, ArchiveLimits::default())
            .unwrap()
            .read(name)
            .unwrap();
        for n in [1, 2, 3, 4, 6, 9, 19] {
            refused(source, name, &data[..data.len() - n]);
        }
    }
}

#[test]
fn formula_free_table_repairs_are_published_once() {
    let table = ArchiveReader::new(SIMPLE, ArchiveLimits::default())
        .unwrap()
        .read(TABLE)
        .unwrap();
    let mut repaired = 0;
    for entry in Records::new(&table, Limits::DEFAULT).map(|r| r.unwrap()) {
        if entry.is_empty() {
            continue;
        }
        let mut changed = table.clone();
        let mut extended = entry.payload().to_vec();
        extended.push(0);
        let start = entry.offset();
        let end = start + record(entry.kind(), entry.payload()).len();
        changed.splice(start..end, record(entry.kind(), &extended));
        if entry.kind() == kind::BEGIN_LIST_COLS {
            refused(SIMPLE, TABLE, &changed);
            continue;
        }
        let bytes = replace_part(SIMPLE, TABLE, &changed, true, false);
        // Reading values needs the names and columns of a table, not its style.
        let style = entry.kind() == kind::TABLE_STYLE_CLIENT;
        let expected = if style {
            vec![]
        } else {
            vec![(entry.kind().get(), 1)]
        };
        assert_eq!(compare(&bytes).unwrap(), expected);
        let book = SourceBackedWorkbook::from_reader(Cursor::new(bytes)).unwrap();
        let sheet = book.worksheet_by_index(0).unwrap().unwrap();
        for _ in 0..2 {
            let flow = sheet
                .visit_cached_values(|_, _| {
                    assert_eq!(extensions(&book.read_tolerance_report().unwrap()), expected);
                    ControlFlow::<()>::Continue(())
                })
                .unwrap();
            assert!(flow.is_continue());
        }
        sheet.grid().unwrap();
        assert_eq!(extensions(&book.read_tolerance_report().unwrap()), expected);
        repaired += usize::from(!style);
    }
    assert_eq!(repaired, 4);
}

#[test]
fn structured_references_use_the_caption_instead_of_a_query_field_id() {
    let source = include_bytes!(
        "../../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsb"
    );
    let part = ArchiveReader::new(source, ArchiveLimits::default())
        .unwrap()
        .read(TABLE)
        .unwrap();
    for caption in ["Value", "Quantity"] {
        let changed = change(&part, kind::BEGIN_LIST_COL, |d| {
            // Excel query tables store a field identifier and a display caption.
            d[20..24].copy_from_slice(&17u32.to_le_bytes());
            d.splice(24..40, [wide("17"), wide(caption)].concat());
        });
        let bytes = replace_part(source, TABLE, &changed, true, false);
        let package = litchi_xlsb::Package::from_bytes(&bytes).unwrap();
        let workbook = package.workbook().unwrap();
        let columns = workbook.tables()[0].columns();
        // Retain distinct field names if a duplicate caption cannot identify a column.
        assert_eq!(columns[0], if caption == "Value" { "Value" } else { "17" });
        assert_eq!(columns[1], "Quantity");
    }
}
