//! Integration coverage for worksheet binary-index lookup and maintenance.
//!
//! The index is an internal wire codec, so these tests exercise it through
//! the public source-backed lookup and workbook publication boundaries.  Raw
//! record inspection is limited to checking the offsets that the public API
//! promises to validate and maintain.

use litchi_core::sheet::WorkbookTrait as _;
use std::io::{self, Cursor};
use std::path::Path;
use std::sync::Arc;
use std::sync::atomic::{AtomicU64, AtomicUsize, Ordering};

use litchi_core::sheet::CellValue;
use litchi_core::{
    Budget, CancellationSource, ExecutionContext, ExecutionLimits, Limits as BudgetLimits,
    OwnedSource, ReadAt, SourceVersion,
};
use litchi_opc::{OpcError, OpcPackage, PackURI};
use litchi_xlsb::binary_index::Limits as BinaryIndexLimits;
use litchi_xlsb::builder::{self, Builder};
use litchi_xlsb::cell_values::{Reference, StyleIndex, Value};
use litchi_xlsb::package::PackageError;
use litchi_xlsb::raw::{Encoder, Header, Kind, Limits as RawLimits, Records, kind};
use litchi_xlsb::{Package, SourceBackedWorkbook, SourceLimits, Workbook};

#[path = "support/projection.rs"]
mod projection;
use projection::OwnedWorkbook as _;

const SHEET1: &str = "/xl/worksheets/sheet1.bin";
const INDEX1: &str = "/xl/worksheets/binaryIndex1.bin";
const OPAQUE_KIND: u16 = 0x1234;
const MAX_ROW: u32 = 1_048_575;
const MAX_COLUMN: u32 = 16_383;

fn fixture(relative: &str) -> Vec<u8> {
    std::fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../..")
            .join(relative),
    )
    .expect("fixture")
}

fn source_workbook(relative: &str) -> SourceBackedWorkbook {
    SourceBackedWorkbook::from_reader(Cursor::new(fixture(relative))).expect("source workbook")
}

/// The first worksheet of a source owner opened under binary-index limits.
fn limited_sheet(relative: &str, limits: BinaryIndexLimits) -> litchi_xlsb::SourceBackedWorksheet {
    SourceBackedWorkbook::from_reader_with_options(
        Cursor::new(fixture(relative)),
        litchi_xlsb::OpenOptions::new()
            .semantic_limits(litchi_xlsb::SemanticLimits::new().binary_index(limits)),
    )
    .expect("source workbook")
    .worksheet_by_index(0)
    .expect("worksheet selector")
    .expect("first worksheet")
}

fn package_part(package_bytes: &[u8], path: &str) -> Vec<u8> {
    let package = OpcPackage::from_reader(Cursor::new(package_bytes), SourceLimits::default())
        .expect("OPC package");
    package
        .get_part(&PackURI::new(path).expect("part URI"))
        .expect("part")
        .blob()
        .to_vec()
}

fn save_workbook(workbook: &Workbook) -> Vec<u8> {
    let mut output = Cursor::new(Vec::new());
    workbook
        .to_package()
        .write_to(&mut output)
        .expect("save workbook");
    output.into_inner()
}

fn package_edit(workbook: &Workbook, sheet: usize) -> (Package, litchi_xlsb::cell_values::Edit) {
    let package = workbook.to_package();
    let name = workbook.worksheet_names()[sheet].clone();
    let edit = package
        .edit_cell_values(name)
        .expect("cell-value selector")
        .resolve()
        .expect("worksheet resolution")
        .expect("worksheet selector");
    (package, edit)
}

fn publish(commit: litchi_xlsb::cell_values::Commit) -> Workbook {
    commit
        .into_package()
        .owned_workbook()
        .expect("published workbook")
}

#[derive(Debug, Clone)]
struct RawRecord {
    kind: Kind,
    start: usize,
    payload: Vec<u8>,
}

fn records(data: &[u8]) -> Vec<RawRecord> {
    let mut output = Vec::new();
    for record in Records::new(data, litchi_xlsb::raw::Limits::DEFAULT) {
        let record = record.expect("record framing");
        output.push(RawRecord {
            kind: record.kind(),
            start: record.offset(),
            payload: record.payload().to_vec(),
        });
    }
    output
}

fn rewrite_index(package_bytes: &[u8], transform: impl FnOnce(&[u8]) -> Vec<u8>) -> Vec<u8> {
    rewrite_part(package_bytes, INDEX1, transform)
}

fn rewrite_part(
    package_bytes: &[u8],
    part: &str,
    transform: impl FnOnce(&[u8]) -> Vec<u8>,
) -> Vec<u8> {
    let mut package = OpcPackage::from_reader(Cursor::new(package_bytes), SourceLimits::default())
        .expect("OPC package");
    let uri = PackURI::new(part).expect("part URI");
    let changed = transform(package.get_part(&uri).expect("source part").blob());
    package
        .get_part_mut(&uri)
        .expect("source part")
        .set_blob(changed);
    let mut output = Vec::new();
    package.write_to(&mut output).expect("rewrite package");
    output
}

fn remove_index_relationship(package_bytes: &[u8]) -> Vec<u8> {
    let mut package = OpcPackage::from_reader(Cursor::new(package_bytes), SourceLimits::default())
        .expect("OPC package");
    let worksheet = PackURI::new(SHEET1).expect("worksheet URI");
    let relationship_id = package
        .get_part(&worksheet)
        .expect("worksheet part")
        .rels()
        .iter()
        .find(|relationship| {
            relationship.reltype()
                == "http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex"
        })
        .expect("binary-index relationship")
        .r_id()
        .to_owned();
    package
        .get_part_mut(&worksheet)
        .expect("worksheet part")
        .rels_mut()
        .remove(&relationship_id)
        .expect("remove binary-index relationship");
    let mut output = Vec::new();
    package.write_to(&mut output).expect("rewrite package");
    output
}

fn insert_opaque_index_record(index: &[u8]) -> Vec<u8> {
    let insertion = {
        let mut bytes = Vec::new();
        Encoder::new(&mut bytes, litchi_xlsb::raw::Limits::DEFAULT)
            .write_record(
                Kind::new(OPAQUE_KIND).expect("opaque kind"),
                b"extension bytes",
            )
            .expect("opaque record");
        bytes
    };
    let offset = records(index)
        .into_iter()
        .find(|record| record.kind == kind::INDEX_BLOCK)
        .expect("index block")
        .start;
    let mut output = Vec::with_capacity(index.len() + insertion.len());
    output.extend_from_slice(&index[..offset]);
    output.extend_from_slice(&insertion);
    output.extend_from_slice(&index[offset..]);
    output
}

fn truncate_first_row_block(index: &[u8]) -> Vec<u8> {
    let first_row_block = records(index)
        .into_iter()
        .find(|record| record.kind == kind::INDEX_ROW_BLOCK)
        .expect("row block");
    let (_, header_len) = Header::parse(&index[first_row_block.start..], RawLimits::DEFAULT)
        .expect("row block header");
    let original_payload_end = first_row_block.start + header_len + first_row_block.payload.len();
    let new_payload_len = first_row_block.payload.len() - 4;
    let mut rebuilt = Vec::with_capacity(index.len() - 4);
    rebuilt.extend_from_slice(&index[..first_row_block.start]);
    let mut writer = Encoder::new(&mut rebuilt, litchi_xlsb::raw::Limits::DEFAULT);
    writer
        .write_record(
            kind::INDEX_ROW_BLOCK,
            &first_row_block.payload[..new_payload_len],
        )
        .expect("truncated row block");
    rebuilt.extend_from_slice(&index[original_payload_end..]);
    rebuilt
}

fn append_index_part_end(index: &[u8]) -> Vec<u8> {
    let mut output = index.to_vec();
    Encoder::new(&mut output, litchi_xlsb::raw::Limits::DEFAULT)
        .write_record(kind::INDEX_PART_END, &[])
        .expect("second end marker");
    output
}

fn append_empty_index_block(index: &[u8]) -> Vec<u8> {
    let end = records(index)
        .into_iter()
        .find(|record| record.kind == kind::INDEX_PART_END)
        .expect("part end marker")
        .start;
    let mut block = Vec::new();
    block.extend_from_slice(&32_u32.to_le_bytes());
    block.extend_from_slice(&64_u32.to_le_bytes());
    block.extend_from_slice(&[0; 8]);
    block.extend_from_slice(&[0; 8]);
    let mut encoded = Vec::new();
    Encoder::new(&mut encoded, litchi_xlsb::raw::Limits::DEFAULT)
        .write_record(kind::INDEX_BLOCK, &block)
        .expect("empty index block");
    let mut output = Vec::with_capacity(index.len() + encoded.len());
    output.extend_from_slice(&index[..end]);
    output.extend_from_slice(&encoded);
    output.extend_from_slice(&index[end..]);
    output
}

fn write_empty_index_block(writer: &mut Encoder<&mut Vec<u8>>, row_start: u32) {
    let mut block = Vec::new();
    block.extend_from_slice(&row_start.to_le_bytes());
    block.extend_from_slice(&(row_start + 32).to_le_bytes());
    block.extend_from_slice(&[0; 8]);
    block.extend_from_slice(&[0; 8]);
    writer
        .write_record(kind::INDEX_BLOCK, &block)
        .expect("empty index block");
}

fn two_empty_index_blocks(_index: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    let mut writer = Encoder::new(&mut output, litchi_xlsb::raw::Limits::DEFAULT);
    write_empty_index_block(&mut writer, 0);
    write_empty_index_block(&mut writer, 32);
    writer
        .write_record(kind::INDEX_PART_END, &[])
        .expect("empty index end marker");
    output
}

fn empty_index_with_end(_index: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    Encoder::new(&mut output, litchi_xlsb::raw::Limits::DEFAULT)
        .write_record(kind::INDEX_PART_END, &[])
        .expect("empty index end marker");
    output
}

fn append_two_index_part_ends(index: &[u8]) -> Vec<u8> {
    append_index_part_end(&append_index_part_end(index))
}

fn overlap_second_index_block(index: &[u8]) -> Vec<u8> {
    let second = records(index)
        .into_iter()
        .filter(|record| record.kind == kind::INDEX_BLOCK)
        .nth(1)
        .expect("second index block");
    let (_, header_len) =
        Header::parse(&index[second.start..], RawLimits::DEFAULT).expect("index block header");
    let mut output = index.to_vec();
    output[second.start + header_len..second.start + header_len + 4]
        .copy_from_slice(&16_u32.to_le_bytes());
    output[second.start + header_len + 4..second.start + header_len + 8]
        .copy_from_slice(&48_u32.to_le_bytes());
    output
}

fn is_cell_kind(record_kind: Kind) -> bool {
    (kind::CELL_BLANK.get()..=kind::FMLA_ERROR.get()).contains(&record_kind.get())
        || record_kind == kind::CELL_R_STRING
}

fn worksheet_cell_offset(worksheet: &[u8], wanted_row: u32, wanted_column: u32) -> usize {
    let mut current_row = None;
    records(worksheet)
        .into_iter()
        .find_map(|record| {
            if record.kind == kind::ROW_HDR {
                current_row = Some(u32::from_le_bytes(
                    record.payload[..4].try_into().expect("row header payload"),
                ));
                return None;
            }
            if !is_cell_kind(record.kind) || current_row != Some(wanted_row) {
                return None;
            }
            let column = u32::from_le_bytes(record.payload[..4].try_into().expect("cell payload"));
            (column == wanted_column).then_some(record.start)
        })
        .expect("worksheet cell")
}

fn index_anchor_offset(index: &[u8], wanted_row: u32, wanted_column_block: u32) -> u64 {
    let mut block_start = None;
    for record in records(index) {
        match record.kind {
            kind::INDEX_BLOCK => {
                block_start = Some(u32::from_le_bytes(
                    record.payload[..4]
                        .try_into()
                        .expect("index block row start"),
                ));
            },
            kind::INDEX_ROW_BLOCK if block_start.is_some() => {
                let start = block_start.expect("block start");
                let row_mask =
                    u32::from_le_bytes(record.payload[..4].try_into().expect("row mask"));
                let base = u64::from_le_bytes(record.payload[4..12].try_into().expect("row base"));
                let row_count = usize::try_from(row_mask.count_ones()).expect("row count");
                let mut mask_offset = 12;
                let mut offset_cursor = 12 + row_count * 2;
                for row_offset in 0..32_u32 {
                    if row_mask & (1_u32 << row_offset) == 0 {
                        continue;
                    }
                    let row = start + row_offset;
                    let mask = u16::from_le_bytes(
                        record.payload[mask_offset..mask_offset + 2]
                            .try_into()
                            .expect("column mask"),
                    );
                    mask_offset += 2;
                    for column_block in 0..16_u32 {
                        if mask & (1_u16 << column_block) == 0 {
                            continue;
                        }
                        let relative = u32::from_le_bytes(
                            record.payload[offset_cursor..offset_cursor + 4]
                                .try_into()
                                .expect("column offset"),
                        );
                        offset_cursor += 4;
                        if row == wanted_row && column_block == wanted_column_block {
                            return base + u64::from(relative);
                        }
                    }
                }
                block_start = None;
            },
            _ => {},
        }
    }
    panic!("missing index anchor row={wanted_row} block={wanted_column_block}");
}

fn index_row_masks(index: &[u8]) -> Vec<(u32, u16)> {
    let mut block_start = None;
    let mut rows = Vec::new();
    for record in records(index) {
        match record.kind {
            kind::INDEX_BLOCK => {
                block_start = Some(u32::from_le_bytes(
                    record.payload[..4]
                        .try_into()
                        .expect("index block row start"),
                ));
            },
            kind::INDEX_ROW_BLOCK => {
                let start = block_start.take().expect("row block after index block");
                let row_mask =
                    u32::from_le_bytes(record.payload[..4].try_into().expect("index row mask"));
                let mut cursor = 12;
                for row_offset in 0..32_u32 {
                    if row_mask & (1_u32 << row_offset) == 0 {
                        continue;
                    }
                    let mask = u16::from_le_bytes(
                        record.payload[cursor..cursor + 2]
                            .try_into()
                            .expect("index column mask"),
                    );
                    cursor += 2;
                    rows.push((start + row_offset, mask));
                }
            },
            _ => {},
        }
    }
    rows
}

fn forge_first_index_offset(index: &[u8]) -> Vec<u8> {
    let row_block = records(index)
        .into_iter()
        .find(|record| record.kind == kind::INDEX_ROW_BLOCK)
        .expect("row block");
    let (_, header_len) =
        Header::parse(&index[row_block.start..], RawLimits::DEFAULT).expect("row block header");
    let row_mask = u32::from_le_bytes(row_block.payload[..4].try_into().expect("row mask"));
    let offsets_offset = header_len + 12 + usize::try_from(row_mask.count_ones()).unwrap() * 2;
    let absolute = row_block.start + offsets_offset;
    let mut output = index.to_vec();
    output[absolute..absolute + 4].copy_from_slice(&u32::MAX.to_le_bytes());
    output
}

#[test]
fn sequential_values_use_the_worksheet_and_enforce_cell_limits() {
    use std::ops::ControlFlow;
    let path = "test-data/ooxml/xlsb/sample.xlsb";
    // A sequential scan needs only the worksheet. A broken index still
    // prevents an indexed lookup on the very same package.
    let bytes = rewrite_index(&fixture(path), forge_first_index_offset);
    let workbook = SourceBackedWorkbook::from_reader(Cursor::new(bytes)).unwrap();
    let sheet = workbook.worksheet_by_index(0).unwrap().unwrap();
    assert!(sheet.indexed_values().is_err());
    let mut prefix = Vec::new();
    let flow = sheet
        .visit_cached_values(|offset, value| {
            prefix.push((offset.row, offset.column, value));
            if prefix.len() == 2 {
                ControlFlow::Break(())
            } else {
                ControlFlow::Continue(())
            }
        })
        .unwrap();
    assert_eq!(flow, ControlFlow::Break(()));
    assert_eq!(
        prefix,
        [
            (0, 0, CellValue::String("Lorem".into())),
            (0, 1, CellValue::Int(111))
        ]
    );

    let limits = BinaryIndexLimits {
        max_cells: 1,
        ..BinaryIndexLimits::DEFAULT
    };
    let mut visited = 0;
    let error = limited_sheet(path, limits)
        .visit_cached_values(|_, _| {
            visited += 1;
            ControlFlow::<()>::Continue(())
        })
        .unwrap_err();
    assert!(matches!(error, PackageError::Limit { .. }));
    assert_eq!(visited, 0);
}

mod sequential_rows {
    use super::*;
    use litchi_core::sheet::Cell as _;
    use litchi_xlsb::binary_index::LimitKind::{WorksheetCells, WorksheetRecords};
    use litchi_xlsb::package::LimitKind;
    use litchi_xlsb::{OpenOptions, SemanticLimits, SourceBackedWorksheet};
    use std::ops::ControlFlow;

    type Entry = (Kind, Vec<u8>);
    type Values = Vec<(u32, u32, CellValue)>;

    fn row(index: u32) -> Entry {
        let mut data = vec![0; 17];
        data[..4].copy_from_slice(&index.to_le_bytes());
        (kind::ROW_HDR, data)
    }

    fn cell(typ: Kind, column: u32, value: &[u8]) -> Entry {
        (typ, [&column.to_le_bytes()[..], &[0; 4], value].concat())
    }

    fn rk(column: u32, value: i32) -> Entry {
        cell(kind::CELL_RK, column, &((value << 2) | 2).to_le_bytes())
    }

    fn book(entries: &[Entry], complete: bool) -> Vec<u8> {
        rewrite_part(&fixture("test-data/ooxml/xlsb/sample.xlsb"), SHEET1, |_| {
            let mut writer = Encoder::new(Vec::new(), RawLimits::DEFAULT);
            writer.write_record(kind::BEGIN_SHEET, &[]).unwrap();
            let dimensions = [0u32, 1, 0, 10]
                .into_iter()
                .flat_map(u32::to_le_bytes)
                .collect::<Vec<_>>();
            writer.write_record(kind::WS_DIM, &dimensions).unwrap();
            writer.write_record(kind::BEGIN_SHEET_DATA, &[]).unwrap();
            for (typ, data) in entries {
                writer.write_record(*typ, data).unwrap();
            }
            if complete {
                writer.write_record(kind::END_SHEET_DATA, &[]).unwrap();
                writer.write_record(kind::END_SHEET, &[]).unwrap();
            }
            writer.finish()
        })
    }

    fn open(bytes: &[u8], limits: BinaryIndexLimits) -> SourceBackedWorksheet {
        let options =
            OpenOptions::new().semantic_limits(SemanticLimits::new().binary_index(limits));
        SourceBackedWorkbook::from_reader_with_options(Cursor::new(bytes), options)
            .unwrap()
            .worksheet_by_index(0)
            .unwrap()
            .unwrap()
    }

    fn scan(
        sheet: &SourceBackedWorksheet,
        stop: bool,
    ) -> (Values, Result<ControlFlow<()>, PackageError>) {
        let mut seen = Vec::new();
        let result = sheet.visit_cached_values(|at, value| {
            seen.push((at.row, at.column, value));
            if stop {
                ControlFlow::Break(())
            } else {
                ControlFlow::Continue(())
            }
        });
        (seen, result)
    }

    #[track_caller]
    fn refusals(sheet: &SourceBackedWorksheet) -> [PackageError; 2] {
        [false, true].map(|stop| {
            let (seen, result) = scan(sheet, stop);
            assert!(
                seen.is_empty(),
                "unexpected delivery with stop={stop}: {seen:?}"
            );
            result.unwrap_err()
        })
    }

    #[track_caller]
    fn assert_limit(error: PackageError, expected: LimitKind, cap: usize) {
        let PackageError::Limit {
            kind,
            observed,
            maximum,
        } = error
        else {
            panic!("expected a limit error, got {error:?}");
        };
        assert_eq!((kind, observed, maximum), (expected, cap + 1, cap));
    }

    #[test]
    fn cell_limits_cannot_publish_provisional_values() {
        let mut cache = Encoder::new(Vec::new(), RawLimits::DEFAULT);
        cache.write_wide_string("λ🍏漢\0test").unwrap();
        cache.write_u16(2).unwrap();
        cache.write_u32(3).unwrap();
        cache.write_u8(0x1e).unwrap(); // PtgInt
        cache.write_u16(23).unwrap();
        cache.write_u32(0).unwrap();

        for entries in [
            vec![row(0), rk(1, 11), rk(1, 99)],
            vec![rk(1, 11), row(0), rk(1, 99)],
            vec![rk(1, 11), row(0), cell(kind::CELL_BLANK, 1, &[])],
            vec![
                row(1),
                rk(2, 11),
                cell(kind::FMLA_STRING, 2, &cache.finish()),
            ],
            vec![
                row(1),
                cell(kind::CELL_ISST, 4, &[255; 4]),
                cell(kind::CELL_ISST, 4, &[0; 4]),
            ],
            vec![row(0), rk(10, 3), rk(2, 11), rk(0, 5)],
        ] {
            let bytes = book(&entries, true);
            let count = entries.iter().filter(|(typ, _)| is_cell_kind(*typ)).count();
            let grid = open(&bytes, BinaryIndexLimits::DEFAULT).grid().unwrap();
            let expected: Values = grid
                .cells_in("A1:XFD1048576")
                .unwrap()
                .map(|c| {
                    (
                        c.row(),
                        c.column(),
                        c.cached_value().unwrap_or_else(|| c.value()).clone(),
                    )
                })
                .collect();
            assert!(!expected.is_empty());
            for max_cells in [1, 2, 3, 1000] {
                let sheet = open(
                    &bytes,
                    BinaryIndexLimits {
                        max_cells,
                        ..BinaryIndexLimits::DEFAULT
                    },
                );
                if max_cells < count {
                    for error in refusals(&sheet) {
                        assert_limit(error, LimitKind::BinaryIndex(WorksheetCells), max_cells);
                    }
                } else {
                    for stop in [false, true] {
                        let (seen, result) = scan(&sheet, stop);
                        assert_eq!(result.unwrap().is_break(), stop);
                        assert_eq!(seen, if stop { &expected[..1] } else { &expected[..] });
                    }
                }
            }
        }
    }

    #[test]
    fn a_completed_row_can_stop_before_a_later_limit() {
        let bytes = book(&[row(0), rk(0, 7), row(1), rk(1, 11), rk(1, 99)], true);
        let sheet = open(
            &bytes,
            BinaryIndexLimits {
                max_cells: 2,
                ..BinaryIndexLimits::DEFAULT
            },
        );
        for stop in [false, true] {
            let (seen, result) = scan(&sheet, stop);
            assert_eq!(seen, [(0, 0, CellValue::Int(7))]);
            if stop {
                assert!(result.unwrap().is_break());
            } else {
                assert_limit(
                    result.unwrap_err(),
                    LimitKind::BinaryIndex(WorksheetCells),
                    2,
                );
            }
        }
    }

    #[test]
    fn record_limit_and_eof_do_not_complete_a_row() {
        // Three preamble records, one header and two cells. The next
        // record is the end marker, possibly fetched by formula lookahead.
        for last in [
            rk(1, 99),
            cell(
                kind::FMLA_BOOL,
                1,
                &[1, 0, 0, 3, 0, 0, 0, 0x1e, 23, 0, 0, 0, 0, 0],
            ),
        ] {
            let entries = [row(0), rk(0, 11), last];
            let limited = open(
                &book(&entries, true),
                BinaryIndexLimits {
                    max_records: 6,
                    ..BinaryIndexLimits::DEFAULT
                },
            );
            let incomplete = open(&book(&entries, false), BinaryIndexLimits::DEFAULT);
            for error in refusals(&limited) {
                assert_limit(error, LimitKind::BinaryIndex(WorksheetRecords), 6);
            }
            for error in refusals(&incomplete) {
                assert!(matches!(error, PackageError::UnexpectedEndOfStream(_)));
            }
        }
    }

    #[test]
    fn string_and_formula_limits_precede_row_delivery() {
        use litchi_xlsb::raw::Error as WireError;
        use litchi_xlsb::workbook::LimitKind::IndexedStringUnits;

        let limits = BinaryIndexLimits {
            raw: RawLimits::new(64, 4),
            ..BinaryIndexLimits::DEFAULT
        };
        let errors = |last| {
            let bytes = book(&[row(0), rk(0, 11), last], true);
            refusals(&open(&bytes, limits))
        };

        // Shared strings are expanded on delivery. A break on column zero
        // must not hide the five-unit string in column one.
        for error in errors(cell(kind::CELL_ISST, 1, &[0; 4])) {
            assert_limit(error, LimitKind::Workbook(IndexedStringUnits), 4);
        }

        let mut text = Encoder::new(Vec::new(), RawLimits::DEFAULT);
        text.write_wide_string("Lorem").unwrap();
        for error in errors(cell(kind::CELL_ST, 1, &text.finish())) {
            assert!(matches!(
                error,
                PackageError::Wire(WireError::StringLimit {
                    units: 5,
                    limit: 4,
                    ..
                })
            ));
        }

        // A valid cached Boolean followed by flags and an over-budget cce.
        for error in errors(cell(kind::FMLA_BOOL, 1, &[1, 0, 0, 65, 0, 0, 0])) {
            assert!(matches!(
                error,
                PackageError::Wire(WireError::PayloadLimit {
                    length: 65,
                    limit: 64,
                    ..
                })
            ));
        }
    }
}

#[test]
fn one_million_cells_and_their_row_headers_fit_a_single_sequential_scan() {
    use litchi_xlsb::binary_index::LimitKind::WorksheetRecords;
    use litchi_xlsb::package::LimitKind;
    use std::ops::ControlFlow;

    const ROWS: u32 = 50_000;
    const COLUMNS: u32 = 20;
    let mut data = builder::Worksheet::new("Data");
    for row in 0..ROWS {
        for column in 0..COLUMNS {
            data.set_cell(row, column, f64::from(row * COLUMNS + column) + 0.25);
        }
    }
    let mut writer = Builder::new();
    writer.add_worksheet(data);
    let bytes = writer.build().unwrap().to_bytes().unwrap();
    let workbook = SourceBackedWorkbook::from_reader(Cursor::new(&bytes)).unwrap();
    assert_eq!(workbook.worksheet_count().unwrap(), 1);
    let sheet = workbook.worksheet_by_index(0).unwrap().unwrap();
    let mut count = 0u32;
    let flow = sheet
        .visit_cached_values(|at, value| {
            assert_eq!((at.row, at.column), (count / COLUMNS, count % COLUMNS));
            assert_eq!(value, CellValue::Float(f64::from(count) + 0.25));
            count += 1;
            ControlFlow::<()>::Continue(())
        })
        .unwrap();
    assert!(flow.is_continue());
    assert_eq!(count, ROWS * COLUMNS);
    assert_eq!(sheet.grid().unwrap().stored_cell_count(), 1_000_000);

    // Explicitly selecting the index profile must still enforce its record
    // limit, even when it is numerically identical to the index default.
    let limits = BinaryIndexLimits::DEFAULT;
    let options = litchi_xlsb::OpenOptions::new()
        .semantic_limits(litchi_xlsb::SemanticLimits::new().binary_index(limits));
    let limited =
        SourceBackedWorkbook::from_reader_with_options(Cursor::new(bytes), options).unwrap();
    let error = limited
        .worksheet_by_index(0)
        .unwrap()
        .unwrap()
        .visit_cached_values(|_, _| ControlFlow::<()>::Continue(()))
        .unwrap_err();
    assert!(matches!(error, PackageError::Limit {
        kind: LimitKind::BinaryIndex(WorksheetRecords), observed, maximum,
    } if observed == limits.max_records + 1 && maximum == limits.max_records));
}

#[test]
fn worksheet_stream_matches_the_pinned_scan_across_record_boundaries() {
    use std::ops::ControlFlow;

    let mut sheet = builder::Worksheet::new("Values");
    for row in 0..2_500 {
        sheet.set_cell(row, 1, "shared text");
        sheet.set_cell(row, 3, f64::from(row) + 0.25);
        sheet.set_cell(row, 5, row % 2 == 0);
    }
    let mut builder = Builder::new();
    builder.add_worksheet(sheet);
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let workbook = SourceBackedWorkbook::from_reader(Cursor::new(bytes)).unwrap();
    let sheet = workbook.worksheet_by_index(0).unwrap().unwrap();
    let mut streamed = Vec::new();
    let result = sheet
        .visit_cached_values(|offset, value| {
            streamed.push((offset, value));
            ControlFlow::<()>::Continue(())
        })
        .unwrap();
    assert!(result.is_continue());
    assert_eq!(streamed.len(), 7_500);
    assert!(streamed.last().unwrap().0.offset > 65_536);

    let indexed = sheet.indexed_values().unwrap().unwrap();
    let mut expected = streamed.into_iter();
    let result = indexed
        .visit_cached_values(|offset, value| {
            assert_eq!(expected.next(), Some((offset, value)));
            ControlFlow::<()>::Continue(())
        })
        .unwrap();
    assert!(result.is_continue());
    assert_eq!(expected.next(), None);
}

#[test]
fn indexed_values_lookup_present_absent_and_formula_cache() {
    let workbook = source_workbook("test-data/ooxml/xlsb/sample.xlsb");
    let sheet = workbook
        .worksheet_by_index(0)
        .expect("worksheet selector")
        .expect("first worksheet");
    let indexed = sheet
        .indexed_values()
        .expect("indexed values")
        .expect("binary index relationship");

    assert_eq!(
        indexed.cached_value(0, 1).expect("numeric lookup"),
        Some(CellValue::Float(111.0))
    );
    assert!(
        indexed
            .cached_value(9, 1)
            .expect("formula cache lookup")
            .is_some_and(|value| matches!(value, CellValue::Float(_)))
    );
    assert_eq!(indexed.cached_value(0, 2).expect("absent lookup"), None);
    assert!(indexed.cached_value(1_048_576, 0).is_err());
    assert!(indexed.cached_value(0, 16_384).is_err());
}

#[test]
fn selected_shared_string_obeys_index_raw_string_limit() {
    let high_limits = BinaryIndexLimits::new(
        RawLimits::new(RawLimits::DEFAULT.payload(), 5),
        1_000_000,
        32_768,
        1_000_000,
    );
    let high = limited_sheet("test-data/ooxml/xlsb/sample.xlsb", high_limits)
        .indexed_values()
        .expect("high-limit indexed values")
        .expect("binary index relationship");
    assert_eq!(
        high.cached_value(0, 0).expect("shared string lookup"),
        Some(CellValue::String("Lorem".to_string()))
    );

    let low_limits = BinaryIndexLimits::new(
        RawLimits::new(RawLimits::DEFAULT.payload(), 1),
        1_000_000,
        32_768,
        1_000_000,
    );
    let low = limited_sheet("test-data/ooxml/xlsb/sample.xlsb", low_limits)
        .indexed_values()
        .expect("low-limit index binding")
        .expect("binary index relationship");
    assert!(low.cached_value(0, 0).is_err());
    assert_eq!(
        low.cached_value(0, 1).expect("numeric lookup"),
        Some(CellValue::Float(111.0))
    );
}

#[test]
fn indexed_values_accepts_real_zero_column_masks() {
    let workbook = source_workbook("test-data/poi/test-data/spreadsheet/testVarious.xlsb");
    let sheet = workbook
        .worksheet_by_index(0)
        .expect("worksheet selector")
        .expect("first worksheet");
    let indexed = sheet
        .indexed_values()
        .expect("indexed values")
        .expect("binary index relationship");

    assert!(
        indexed
            .cached_value(0, 0)
            .expect("first indexed cell")
            .is_some()
    );
    assert_eq!(indexed.cached_value(64, 0).expect("zero-column row"), None);
    assert_eq!(
        indexed.cached_value(65, 16_383).expect("zero-column row"),
        None
    );
}

#[test]
fn topology_change_preserves_formatting_only_index_rows() {
    let mut workbook = Workbook::new(Cursor::new(fixture(
        "test-data/poi/test-data/spreadsheet/testVarious.xlsb",
    )))
    .expect("workbook");
    let before_package = save_workbook(&workbook);
    let before_index = package_part(&before_package, INDEX1);
    let before_rows = index_row_masks(&before_index);
    for row in [22, 23, 27, 64, 65] {
        assert!(
            before_rows.contains(&(row, 0)),
            "fixture row {row} should be represented with a zero column mask"
        );
    }

    let reference = Reference::new(22, 0).expect("reference");
    let snapshot = workbook.cell_values(0).expect("cell snapshot");
    assert!(snapshot.cell(reference).expect("lookup").is_none());
    let (_, mut edit) = package_edit(&workbook, 0);
    edit.insert(
        reference,
        StyleIndex::new(0).expect("style"),
        Value::Number(9.25),
    )
    .expect("insert cell into formatting-only row");
    let commit = edit.commit().expect("commit");
    workbook = publish(commit);
    let published = workbook.cell_values(0).expect("published snapshot");
    assert_eq!(
        published
            .cell(reference)
            .expect("published lookup")
            .expect("inserted cell")
            .value(),
        &Value::Number(9.25)
    );

    let after_package = save_workbook(&workbook);
    let after_index = package_part(&after_package, INDEX1);
    let after_rows = index_row_masks(&after_index);
    assert!(after_rows.contains(&(22, 1)), "new cell mask for row 22");
    for row in [23, 27, 64, 65] {
        assert!(
            after_rows.contains(&(row, 0)),
            "topology regeneration dropped formatting-only row {row}"
        );
    }

    let published_source = SourceBackedWorkbook::from_reader(Cursor::new(after_package))
        .expect("reopen published package");
    let indexed = published_source
        .worksheet_by_index(0)
        .expect("worksheet selector")
        .expect("worksheet")
        .indexed_values()
        .expect("indexed values")
        .expect("index");
    assert_eq!(
        indexed.cached_value(22, 0).expect("indexed inserted cell"),
        Some(CellValue::Float(9.25))
    );
    assert_eq!(indexed.cached_value(64, 0).expect("row-only lookup"), None);
}

#[test]
fn missing_index_relationship_returns_no_index_handle() {
    let source = remove_index_relationship(&fixture("test-data/ooxml/xlsb/sample.xlsb"));
    let workbook = SourceBackedWorkbook::from_reader(Cursor::new(source)).expect("catalog");
    let sheet = workbook
        .worksheet_by_index(0)
        .expect("worksheet selector")
        .expect("worksheet");
    assert!(
        sheet
            .indexed_values()
            .expect("missing index is not an error")
            .is_none()
    );
}

#[test]
fn writer_emits_lookupable_offsets_for_sparse_cells() {
    let mut sheet = builder::Worksheet::new("Indexed");
    sheet.set_cell(0, 0, 1.25_f64);
    sheet.set_cell(0, 1_024, 2.5_f64);
    sheet.set_cell(33, 2, 3.75_f64);
    sheet.set_cell(MAX_ROW, MAX_COLUMN, 4.0_f64);
    let mut writer = Builder::new();
    writer.add_worksheet(sheet);
    let mut bytes = Cursor::new(Vec::new());
    writer
        .build()
        .expect("build package")
        .write_to(&mut bytes)
        .expect("writer save");
    let package_bytes = bytes.into_inner();

    let index = package_part(&package_bytes, INDEX1);
    assert!(
        records(&index)
            .iter()
            .any(|record| record.kind == kind::INDEX_BLOCK)
    );
    let worksheet = package_part(&package_bytes, SHEET1);
    assert_eq!(
        index_anchor_offset(&index, 0, 0),
        u64::try_from(worksheet_cell_offset(&worksheet, 0, 0)).expect("offset")
    );
    assert_eq!(
        index_anchor_offset(&index, 0, 1),
        u64::try_from(worksheet_cell_offset(&worksheet, 0, 1_024)).expect("offset")
    );
    assert_eq!(
        index_anchor_offset(&index, 33, 0),
        u64::try_from(worksheet_cell_offset(&worksheet, 33, 2)).expect("offset")
    );

    let workbook = SourceBackedWorkbook::from_reader(Cursor::new(package_bytes)).expect("open");
    let indexed = workbook
        .worksheet_by_index(0)
        .expect("worksheet selector")
        .expect("worksheet")
        .indexed_values()
        .expect("indexed values")
        .expect("index");
    assert_eq!(
        indexed.cached_value(0, 1_024).expect("far-column lookup"),
        Some(CellValue::Float(2.5))
    );
    assert_eq!(
        indexed.cached_value(33, 2).expect("second block lookup"),
        Some(CellValue::Float(3.75))
    );
    assert_eq!(
        indexed
            .cached_value(MAX_ROW, MAX_COLUMN)
            .expect("maximum coordinate lookup"),
        Some(CellValue::Float(4.0))
    );
}

#[test]
fn writer_emits_an_empty_index_block_for_an_empty_sheet() {
    let mut writer = Builder::new();
    writer.add_worksheet(builder::Worksheet::new("Empty"));
    let mut bytes = Cursor::new(Vec::new());
    writer
        .build()
        .expect("build package")
        .write_to(&mut bytes)
        .expect("writer save");
    let package_bytes = bytes.into_inner();
    let index = package_part(&package_bytes, INDEX1);
    let index_records = records(&index);
    assert_eq!(
        index_records
            .iter()
            .filter(|record| record.kind == kind::INDEX_BLOCK)
            .count(),
        1
    );
    assert_eq!(
        index_records
            .iter()
            .filter(|record| record.kind == kind::INDEX_ROW_BLOCK)
            .count(),
        0
    );
    assert_eq!(
        index_records
            .iter()
            .filter(|record| record.kind == kind::INDEX_PART_END)
            .count(),
        1
    );
    let workbook = SourceBackedWorkbook::from_reader(Cursor::new(package_bytes)).expect("open");
    let indexed = workbook
        .worksheet_by_index(0)
        .expect("worksheet selector")
        .expect("worksheet")
        .indexed_values()
        .expect("indexed values")
        .expect("empty index");
    assert_eq!(indexed.cached_value(0, 0).expect("empty lookup"), None);
}

#[test]
fn index_accepts_optional_empty_blocks_and_two_end_markers() {
    let source = rewrite_index(&fixture("test-data/ooxml/xlsb/sample.xlsb"), |index| {
        append_index_part_end(&append_empty_index_block(index))
    });
    let workbook = SourceBackedWorkbook::from_reader(Cursor::new(source)).expect("catalog");
    let indexed = workbook
        .worksheet_by_index(0)
        .expect("worksheet selector")
        .expect("worksheet")
        .indexed_values()
        .expect("optional empty block and second end")
        .expect("index");
    assert_eq!(
        indexed.cached_value(0, 1).expect("indexed lookup"),
        Some(CellValue::Float(111.0))
    );
}

#[test]
fn index_accepts_an_empty_block_before_a_later_empty_block() {
    let mut writer = Builder::new();
    writer.add_worksheet(builder::Worksheet::new("Empty"));
    let mut bytes = Cursor::new(Vec::new());
    writer
        .build()
        .expect("build package")
        .write_to(&mut bytes)
        .expect("writer save");
    let source = rewrite_index(&bytes.into_inner(), two_empty_index_blocks);
    let workbook = SourceBackedWorkbook::from_reader(Cursor::new(source)).expect("catalog");
    let indexed = workbook
        .worksheet_by_index(0)
        .expect("worksheet selector")
        .expect("worksheet")
        .indexed_values()
        .expect("two empty blocks")
        .expect("index");
    assert_eq!(indexed.cached_value(32, 0).expect("empty lookup"), None);
}

#[test]
fn removing_an_earlier_cell_updates_later_anchor_offsets() {
    let source = fixture("test-data/ooxml/xlsb/sample.xlsb");
    let before_index = package_part(&source, INDEX1);
    let mut workbook = Workbook::new(Cursor::new(source)).expect("workbook");
    let (_, mut edit) = package_edit(&workbook, 0);
    edit.remove(Reference::new(0, 1).expect("reference"))
        .expect("remove second cell");
    let commit = edit.commit().expect("commit");
    workbook = publish(commit);
    let saved = save_workbook(&workbook);
    let after_index = package_part(&saved, INDEX1);
    let after_sheet = package_part(&saved, SHEET1);

    assert_ne!(before_index, after_index);
    assert_eq!(
        index_anchor_offset(&after_index, 1, 0),
        u64::try_from(worksheet_cell_offset(&after_sheet, 1, 0)).expect("later cell offset")
    );
    let indexed = SourceBackedWorkbook::from_reader(Cursor::new(saved))
        .expect("reopen source workbook")
        .worksheet_by_index(0)
        .expect("worksheet selector")
        .expect("worksheet")
        .indexed_values()
        .expect("indexed values")
        .expect("index");
    assert_eq!(
        indexed.cached_value(1, 0).expect("later cell lookup"),
        Some(CellValue::String("ipsum".to_string()))
    );
}

#[test]
fn no_op_save_keeps_the_source_index_byte_exact() {
    let source = rewrite_index(
        &fixture("test-data/ooxml/xlsb/sample.xlsb"),
        insert_opaque_index_record,
    );
    let before_index = package_part(&source, INDEX1);
    let mut workbook = Workbook::new(Cursor::new(source)).expect("workbook");
    let (_, edit) = package_edit(&workbook, 0);
    let commit = edit.commit().expect("empty commit");
    assert!(commit.patch().is_noop());
    workbook = publish(commit);
    let after_index = package_part(&save_workbook(&workbook), INDEX1);
    assert_eq!(before_index, after_index);
}

#[test]
fn opaque_index_record_refuses_offset_patch_atomically() {
    let source = fixture("test-data/ooxml/xlsb/sample.xlsb");
    let decorated = rewrite_index(&source, insert_opaque_index_record);
    let before_index = package_part(&decorated, INDEX1);
    let before_sheet = package_part(&decorated, SHEET1);
    assert!(records(&before_index).iter().any(|record| {
        record.kind.get() == OPAQUE_KIND && record.payload == b"extension bytes"
    }));
    let workbook = Workbook::new(Cursor::new(decorated)).expect("workbook");
    let (_, mut edit) = package_edit(&workbook, 0);
    edit.remove(Reference::new(0, 1).expect("reference"))
        .expect("remove second cell");
    assert!(edit.commit().is_err());
    let after_package = save_workbook(&workbook);
    assert_eq!(before_index, package_part(&after_package, INDEX1));
    assert_eq!(before_sheet, package_part(&after_package, SHEET1));
}

#[test]
fn malformed_or_forged_index_is_refused_before_lookup() {
    let cases: [(&str, fn(&[u8]) -> Vec<u8>); 2] = [
        ("truncated", |_index| vec![42]),
        ("forged offset", forge_first_index_offset),
    ];
    for (name, transform) in cases {
        let source = rewrite_index(&fixture("test-data/ooxml/xlsb/sample.xlsb"), transform);
        let workbook = SourceBackedWorkbook::from_reader(Cursor::new(source)).expect("catalog");
        let sheet = workbook
            .worksheet_by_index(0)
            .expect("worksheet selector")
            .expect("worksheet");
        assert!(sheet.indexed_values().is_err(), "accepted {name} index");
    }
}

#[test]
fn malformed_index_structure_is_refused() {
    let cases: [(&str, &str, fn(&[u8]) -> Vec<u8>); 2] = [
        (
            "truncated offset array",
            "test-data/ooxml/xlsb/sample.xlsb",
            truncate_first_row_block,
        ),
        (
            "overlapping index ranges",
            "test-data/poi/test-data/spreadsheet/testVarious.xlsb",
            overlap_second_index_block,
        ),
    ];
    for (name, fixture_name, transform) in cases {
        let source = rewrite_index(&fixture(fixture_name), transform);
        let workbook = SourceBackedWorkbook::from_reader(Cursor::new(source)).expect("catalog");
        let sheet = workbook
            .worksheet_by_index(0)
            .expect("worksheet selector")
            .expect("worksheet");
        assert!(sheet.indexed_values().is_err(), "accepted {name}");
    }
}

#[test]
fn index_rejects_zero_blocks_and_more_than_two_end_markers() {
    let cases: [(&str, &str, fn(&[u8]) -> Vec<u8>); 2] = [
        (
            "zero blocks",
            "test-data/ooxml/xlsb/sample.xlsb",
            empty_index_with_end,
        ),
        (
            "three end markers",
            "test-data/ooxml/xlsb/sample.xlsb",
            append_two_index_part_ends,
        ),
    ];
    for (name, fixture_name, transform) in cases {
        let source = rewrite_index(&fixture(fixture_name), transform);
        let workbook = SourceBackedWorkbook::from_reader(Cursor::new(source)).expect("catalog");
        let sheet = workbook
            .worksheet_by_index(0)
            .expect("worksheet selector")
            .expect("worksheet");
        assert!(sheet.indexed_values().is_err(), "accepted {name}");
    }
}

#[derive(Debug)]
struct VersionedSource {
    bytes: Vec<u8>,
    revision: AtomicU64,
}

impl VersionedSource {
    fn new(bytes: Vec<u8>) -> Self {
        Self {
            bytes,
            revision: AtomicU64::new(0),
        }
    }

    fn change(&self) {
        self.revision.fetch_add(1, Ordering::SeqCst);
    }
}

impl ReadAt for VersionedSource {
    fn len(&self) -> io::Result<u64> {
        Ok(u64::try_from(self.bytes.len()).expect("source length"))
    }

    fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
        let offset = usize::try_from(offset)
            .map_err(|_| io::Error::new(io::ErrorKind::InvalidInput, "offset too large"))?;
        if offset >= self.bytes.len() {
            return Ok(0);
        }
        let end = offset.saturating_add(output.len()).min(self.bytes.len());
        output[..end - offset].copy_from_slice(&self.bytes[offset..end]);
        Ok(end - offset)
    }

    fn version(&self) -> io::Result<SourceVersion> {
        Ok(SourceVersion::new(
            0x584c_5342,
            self.revision.load(Ordering::SeqCst),
        ))
    }
}

fn managed_context() -> (CancellationSource, ExecutionContext) {
    let budget = Budget::root(
        "xlsb-index-integration",
        BudgetLimits::new(u64::MAX, u64::MAX, u64::MAX, u64::MAX, u64::MAX, u64::MAX),
    );
    let (cancellation_source, cancellation) = CancellationSource::pair();
    let execution_limits = ExecutionLimits::new(
        std::num::NonZeroUsize::new(1).expect("concurrency"),
        std::num::NonZeroUsize::new(1).expect("recursion"),
        std::num::NonZeroU64::new(u64::MAX).expect("work"),
        0,
    )
    .expect("execution limits");
    (
        cancellation_source,
        ExecutionContext::new(budget, cancellation, execution_limits),
    )
}

#[test]
fn indexed_handle_refuses_stale_source_and_cancellation() {
    let source = Arc::new(VersionedSource::new(fixture(
        "test-data/ooxml/xlsb/sample.xlsb",
    )));
    let workbook = SourceBackedWorkbook::from_read_at(source.clone()).expect("source workbook");
    let indexed = workbook
        .worksheet_by_index(0)
        .expect("worksheet selector")
        .expect("worksheet")
        .indexed_values()
        .expect("indexed values")
        .expect("index");
    source.change();
    assert!(matches!(
        indexed.cached_value(0, 1),
        Err(PackageError::Opc(OpcError::SourceChanged { .. }))
    ));

    let (cancellation_source, context) = managed_context();
    let managed = SourceBackedWorkbook::from_read_at_with_options(
        Arc::new(OwnedSource::new(fixture(
            "test-data/ooxml/xlsb/sample.xlsb",
        ))),
        litchi_xlsb::OpenOptions::new()
            .source_limits(SourceLimits::default())
            .execution_context(context),
    )
    .expect("managed source workbook");
    let managed_index = managed
        .worksheet_by_index(0)
        .expect("worksheet selector")
        .expect("worksheet")
        .indexed_values()
        .expect("indexed values")
        .expect("index");
    cancellation_source.cancel();
    assert!(matches!(
        managed_index.cached_value(0, 1),
        Err(PackageError::Opc(OpcError::Cancelled))
    ));
}

#[derive(Debug)]
struct CountingSource {
    bytes: Vec<u8>,
    reads: AtomicUsize,
}

impl CountingSource {
    fn new(bytes: Vec<u8>) -> Self {
        Self {
            bytes,
            reads: AtomicUsize::new(0),
        }
    }

    fn reads(&self) -> usize {
        self.reads.load(Ordering::SeqCst)
    }
}

impl ReadAt for CountingSource {
    fn len(&self) -> io::Result<u64> {
        Ok(u64::try_from(self.bytes.len()).expect("source length"))
    }

    fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
        self.reads.fetch_add(1, Ordering::SeqCst);
        let offset = usize::try_from(offset)
            .map_err(|_| io::Error::new(io::ErrorKind::InvalidInput, "offset too large"))?;
        if offset >= self.bytes.len() {
            return Ok(0);
        }
        let end = offset.saturating_add(output.len()).min(self.bytes.len());
        output[..end - offset].copy_from_slice(&self.bytes[offset..end]);
        Ok(end - offset)
    }

    fn version(&self) -> io::Result<SourceVersion> {
        Ok(SourceVersion::new(0x584c_5342, 0))
    }
}

#[test]
fn managed_index_handle_keeps_worksheet_part_data_alive() {
    let source = Arc::new(CountingSource::new(fixture(
        "test-data/ooxml/xlsb/62815.xlsb",
    )));
    let (_cancellation_source, context) = managed_context();
    let workbook = SourceBackedWorkbook::from_read_at_with_options(
        source.clone(),
        litchi_xlsb::OpenOptions::new()
            .source_limits(SourceLimits::default())
            .execution_context(context),
    )
    .expect("managed source workbook");
    let indexed = workbook
        .worksheet_by_index(0)
        .expect("worksheet selector")
        .expect("worksheet")
        .indexed_values()
        .expect("indexed values")
        .expect("index");
    let reads_after_open = source.reads();
    drop(workbook);

    assert!(matches!(
        indexed.cached_value(0, 0).expect("retained cell lookup"),
        Some(CellValue::Float(_))
    ));
    assert_eq!(source.reads(), reads_after_open);
}

#[test]
fn source_bytes_limit_rejects_index_before_payload_reads() {
    let source = Arc::new(CountingSource::new(fixture(
        "test-data/ooxml/xlsb/sample.xlsb",
    )));
    let limits = BinaryIndexLimits::new_with_source_bytes(
        RawLimits::DEFAULT,
        1,
        1_000_000,
        32_768,
        1_000_000,
    );
    let workbook = SourceBackedWorkbook::from_read_at_with_options(
        source.clone(),
        litchi_xlsb::OpenOptions::new()
            .semantic_limits(litchi_xlsb::SemanticLimits::new().binary_index(limits)),
    )
    .expect("source workbook");
    let sheet = workbook
        .worksheet_by_index(0)
        .expect("worksheet selector")
        .expect("worksheet");
    let reads_before = source.reads();
    assert!(sheet.indexed_values().is_err());
    assert_eq!(source.reads(), reads_before);
}
