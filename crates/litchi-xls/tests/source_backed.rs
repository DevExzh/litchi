use litchi_cfb::{OleWriter, SharedOleFile};
use litchi_core::sheet::{Cell as CellTrait, CellValue, WorkbookTrait, Worksheet as _};
use litchi_core::{
    Budget, CancellationSource, ExecutionContext, ExecutionError, ExecutionLimits, Limits,
    OwnedSource, Position, ReadAt, SheetTextLayout, SourceVersion, TextOutputError,
    TextOutputLimitKind, TextOutputOptions,
};
use litchi_xls::{
    CellFormatDefect, Defect, FormattingDefect, Leniency, SourceBackedCell, SourceBackedError,
    SourceBackedLimits, SourceBackedOptions, SourceBackedWorkbook, SourceBackedWorksheet,
    cell_values::Reference,
    package::{Error as PackageError, Package},
    raw::Reader,
};
use std::io::{self, Cursor};
use std::num::{NonZeroU64, NonZeroUsize};
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::{Arc, Mutex};

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/poi/test-data/spreadsheet")
            .join(name),
    )
    .unwrap()
}

fn ole_fixture(name: &str) -> Vec<u8> {
    std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/ole/xls")
            .join(name),
    )
    .unwrap()
}

fn libreoffice_fixture(name: &str) -> Vec<u8> {
    std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/libreoffice-core/sc/qa/unit/data/xls")
            .join(name),
    )
    .unwrap()
}

fn workbook_stream(bytes: Vec<u8>, name: &str) -> Vec<u8> {
    SharedOleFile::open(
        Arc::new(OwnedSource::new(bytes)),
        litchi_cfb::SharedOleFileLimits::default(),
    )
    .unwrap()
    .open_stream(&[name])
    .unwrap()
}

fn cfb_with_streams(streams: &[(&str, &[u8])]) -> Vec<u8> {
    let mut writer = OleWriter::new();
    for (name, bytes) in streams {
        writer.create_stream(&[*name], bytes).unwrap();
    }
    let mut output = Vec::new();
    writer.write_to(&mut Cursor::new(&mut output)).unwrap();
    output
}

fn two_sheet_package() -> Vec<u8> {
    let mut builder = litchi_xls::Builder::new();
    let first = builder.add_worksheet("First").unwrap();
    let second = builder.add_worksheet("Second").unwrap();
    builder.write_number(first, 0, 0, 1.0).unwrap();
    builder.write_number(second, 0, 0, 2.0).unwrap();
    let mut output = Cursor::new(Vec::new());
    builder.build().unwrap().write_to(&mut output).unwrap();
    output.into_inner()
}

fn first_sheet_offset(stream: &[u8]) -> usize {
    let mut cursor = 0;
    while cursor + 4 <= stream.len() {
        let kind = u16::from_le_bytes([stream[cursor], stream[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[cursor + 2], stream[cursor + 3]]));
        if kind == 0x0085 {
            let payload = cursor + 4;
            return usize::try_from(u32::from_le_bytes([
                stream[payload],
                stream[payload + 1],
                stream[payload + 2],
                stream[payload + 3],
            ]))
            .unwrap();
        }
        cursor += 4 + length;
    }
    panic!("fixture has no BoundSheet8");
}

fn worksheet_eof_offset(stream: &[u8], start: usize) -> usize {
    let mut cursor = start;
    loop {
        assert!(cursor + 4 <= stream.len());
        let kind = u16::from_le_bytes([stream[cursor], stream[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[cursor + 2], stream[cursor + 3]]));
        if kind == 0x000A {
            return cursor;
        }
        cursor += 4 + length;
    }
}

fn insert_before_worksheet_eof(stream: &[u8], extra: &[u8]) -> Vec<u8> {
    let eof = worksheet_eof_offset(stream, first_sheet_offset(stream));
    let mut output = Vec::with_capacity(stream.len() + extra.len());
    output.extend_from_slice(&stream[..eof]);
    output.extend_from_slice(extra);
    output.extend_from_slice(&stream[eof..]);
    let delta = u32::try_from(extra.len()).unwrap();
    let mut cursor = 0;
    while cursor + 4 <= eof {
        let kind = u16::from_le_bytes([output[cursor], output[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([output[cursor + 2], output[cursor + 3]]));
        if kind == 0x0085 && cursor + 8 <= output.len() {
            let position = u32::from_le_bytes([
                output[cursor + 4],
                output[cursor + 5],
                output[cursor + 6],
                output[cursor + 7],
            ]);
            if usize::try_from(position).unwrap() > eof {
                let shifted = position.checked_add(delta).unwrap();
                output[cursor + 4..cursor + 8].copy_from_slice(&shifted.to_le_bytes());
            }
        }
        cursor += 4 + length;
    }
    output
}

fn replace_dimensions(stream: &[u8], payload: &[u8]) -> Vec<u8> {
    let start = first_sheet_offset(stream);
    let eof = worksheet_eof_offset(stream, start);
    let mut output = stream.to_vec();
    let mut cursor = start;
    while cursor < eof {
        let kind = u16::from_le_bytes([stream[cursor], stream[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[cursor + 2], stream[cursor + 3]]));
        if kind == 0x0200 {
            assert_eq!(length, payload.len());
            output[cursor + 4..cursor + 4 + length].copy_from_slice(payload);
            return output;
        }
        cursor += 4 + length;
    }
    panic!("fixture has no worksheet dimensions");
}

fn global_eof_offset(stream: &[u8]) -> usize {
    let mut cursor = 0;
    loop {
        assert!(cursor + 4 <= stream.len());
        let kind = u16::from_le_bytes([stream[cursor], stream[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[cursor + 2], stream[cursor + 3]]));
        if kind == 0x000A {
            return cursor;
        }
        cursor += 4 + length;
    }
}

fn insert_before_global_eof(stream: &[u8], extra: &[u8]) -> Vec<u8> {
    let eof = global_eof_offset(stream);
    let mut output = Vec::with_capacity(stream.len() + extra.len());
    output.extend_from_slice(&stream[..eof]);
    output.extend_from_slice(extra);
    output.extend_from_slice(&stream[eof..]);
    let delta = u32::try_from(extra.len()).unwrap();
    let mut cursor = 0;
    while cursor < eof {
        assert!(cursor + 4 <= output.len());
        let kind = u16::from_le_bytes([output[cursor], output[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([output[cursor + 2], output[cursor + 3]]));
        if kind == 0x0085 && cursor + 8 <= output.len() {
            let position = u32::from_le_bytes([
                output[cursor + 4],
                output[cursor + 5],
                output[cursor + 6],
                output[cursor + 7],
            ]);
            if usize::try_from(position).unwrap() >= eof {
                let shifted = position.checked_add(delta).unwrap();
                output[cursor + 4..cursor + 8].copy_from_slice(&shifted.to_le_bytes());
            }
        }
        cursor += 4 + length;
    }
    output
}

/// Upper bound the globals fill window doubles to, from `source.rs`.
const GLOBALS_MAX_WINDOW_BYTES: usize = 64 * 1024;
/// Globals records the scan reads one header and one payload at a time.
const GLOBALS_EXACT_PROLOGUE_RECORDS: usize = 4;

fn global_bof_frame_end(stream: &[u8]) -> usize {
    assert!(stream.len() >= 4);
    assert_eq!(
        u16::from_le_bytes([stream[0], stream[1]]),
        0x0809,
        "fixture globals do not start with BOF"
    );
    4 + usize::from(u16::from_le_bytes([stream[2], stream[3]]))
}

/// End of the globals record at `index`, counting BOF as index zero.
fn global_record_end(stream: &[u8], index: usize) -> usize {
    let mut offset = 0;
    for _ in 0..=index {
        assert!(offset + 4 <= stream.len());
        let length = usize::from(u16::from_le_bytes([stream[offset + 2], stream[offset + 3]]));
        offset += 4 + length;
    }
    offset
}

/// Inserts `extra` immediately after the globals record at `index`, patching
/// `BoundSheet8` stream positions the way [`insert_before_global_eof`] does.
fn insert_after_global_record(stream: &[u8], index: usize, extra: &[u8]) -> Vec<u8> {
    let at = global_record_end(stream, index);
    let eof = global_eof_offset(stream);
    assert!(at <= eof);
    let delta = u32::try_from(extra.len()).unwrap();
    let mut patched = stream.to_vec();
    let mut cursor = 0;
    while cursor < eof {
        assert!(cursor + 4 <= patched.len());
        let kind = u16::from_le_bytes([patched[cursor], patched[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([
            patched[cursor + 2],
            patched[cursor + 3],
        ]));
        if kind == 0x0085 && cursor + 8 <= patched.len() {
            let position = u32::from_le_bytes([
                patched[cursor + 4],
                patched[cursor + 5],
                patched[cursor + 6],
                patched[cursor + 7],
            ]);
            if usize::try_from(position).unwrap() >= eof {
                let shifted = position.checked_add(delta).unwrap();
                patched[cursor + 4..cursor + 8].copy_from_slice(&shifted.to_le_bytes());
            }
        }
        cursor += 4 + length;
    }
    let mut output = Vec::with_capacity(patched.len() + extra.len());
    output.extend_from_slice(&patched[..at]);
    output.extend_from_slice(extra);
    output.extend_from_slice(&patched[at..]);
    output
}

/// Index of the first globals record of `kind`, counting BOF as index zero.
fn global_record_index_of(stream: &[u8], kind: u16) -> usize {
    let eof = global_eof_offset(stream);
    let mut offset = 0;
    let mut index = 0;
    while offset < eof {
        let found = u16::from_le_bytes([stream[offset], stream[offset + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[offset + 2], stream[offset + 3]]));
        if found == kind {
            return index;
        }
        offset += 4 + length;
        index += 1;
    }
    panic!("fixture has no record of kind {kind:#06x}");
}

/// Offsets of every `BoundSheet8` record in the globals.
fn bound_sheet_record_offsets(stream: &[u8]) -> Vec<usize> {
    let eof = global_eof_offset(stream);
    let mut offsets = Vec::new();
    let mut offset = 0;
    while offset < eof {
        let kind = u16::from_le_bytes([stream[offset], stream[offset + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[offset + 2], stream[offset + 3]]));
        if kind == 0x0085 {
            offsets.push(offset);
        }
        offset += 4 + length;
    }
    offsets
}

/// Builds a fixture whose `BoundSheet8` positions descend and whose
/// `BoundSheet8` run is split wide enough that a window fill lands inside the
/// gap, so only a clamp that every `BoundSheet8` lowers keeps the fills off the
/// sheet bodies.
fn descending_bound_sheets_split_by_a_fill(stream: &[u8]) -> Vec<u8> {
    // Padding before the globals EOF keeps a fill pending after the last
    // BoundSheet8 has been framed; padding inside the run puts a fill boundary
    // between the first BoundSheet8 and the rest.
    let padded = insert_before_global_eof(stream, &frame_bytes(0x1234, &[0xA5; 2_000]));
    let first = global_record_index_of(&padded, 0x0085);
    let mut spread =
        insert_after_global_record(&padded, first, &frame_bytes(0x1234, &[0xA5; 2_000]));
    let offsets = bound_sheet_record_offsets(&spread);
    let mut positions = workbook_bound_sheet_positions(&spread);
    assert!(positions.len() >= 3);
    positions.reverse();
    for (offset, position) in offsets.iter().zip(positions) {
        spread[offset + 4..offset + 8]
            .copy_from_slice(&u32::try_from(position).unwrap().to_le_bytes());
    }
    spread
}

/// One past the last globals byte, so `[0, global_end)` is the globals range.
fn global_end_offset(stream: &[u8]) -> usize {
    global_eof_offset(stream) + 4
}

/// Bytes consumed by the exact prologue and an upper bound on the reads it
/// takes, derived from the fixture's own framing rather than from a recorded
/// schedule. The bound is loose: the prologue's payload fetch also covers the
/// next record's header, so it takes fewer reads than this.
fn globals_prologue(stream: &[u8]) -> (usize, usize) {
    let mut offset = 0;
    let mut reads = 0;
    for _ in 0..GLOBALS_EXACT_PROLOGUE_RECORDS {
        assert!(offset + 4 <= stream.len());
        let kind = u16::from_le_bytes([stream[offset], stream[offset + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[offset + 2], stream[offset + 3]]));
        reads += 1;
        if length > 0 {
            reads += 1;
        }
        offset += 4 + length;
        if kind == 0x000A {
            break;
        }
    }
    (offset, reads)
}

/// Upper bound on window fills needed to cover `bytes`, given a first window of
/// one CFB sector doubling to [`GLOBALS_MAX_WINDOW_BYTES`].
fn globals_fill_bound(bytes: usize) -> usize {
    let mut covered = 0;
    let mut window = 512;
    let mut fills = 1;
    while covered < bytes {
        covered += window;
        window = (window * 2).min(GLOBALS_MAX_WINDOW_BYTES);
        fills += 1;
    }
    fills
}

/// First window fill of a worksheet scan, from `source.rs`.
const WORKSHEET_FIRST_WINDOW_BYTES: usize = 512;
/// Upper bound the worksheet window fill size doubles to, from `source.rs`.
const WORKSHEET_MAX_WINDOW_BYTES: usize = 64 * 1024;
/// Mean framed bytes per record above which fills become exact, from
/// `source.rs`.
const WORKSHEET_DENSE_FRAME_BYTES: usize = 1024;

/// Upper bound on window fills needed to cover `bytes`, given a first fill of
/// one CFB sector doubling to [`WORKSHEET_MAX_WINDOW_BYTES`].
fn worksheet_fill_bound(bytes: usize) -> usize {
    let mut covered = 0;
    let mut window = WORKSHEET_FIRST_WINDOW_BYTES;
    let mut fills = 1;
    while covered < bytes {
        covered += window;
        window = (window * 2).min(WORKSHEET_MAX_WINDOW_BYTES);
        fills += 1;
    }
    fills
}

/// Stream region of each sheet in `BoundSheet8` order, derived the way
/// `validate_sheet_offsets` derives it: the next start in offset order, or the
/// stream end.
fn workbook_sheet_regions(stream: &[u8]) -> Vec<(usize, usize)> {
    let positions = workbook_bound_sheet_positions(stream);
    let mut sorted = positions.clone();
    sorted.sort_unstable();
    positions
        .iter()
        .map(|start| {
            let end = sorted
                .iter()
                .copied()
                .find(|value| value > start)
                .unwrap_or(stream.len());
            (*start, end)
        })
        .collect()
}

/// Records framed in one sheet substream, and the bytes they frame, up to and
/// including its EOF.
fn worksheet_frame_totals(stream: &[u8], region: (usize, usize)) -> (usize, usize) {
    let mut at = region.0;
    let mut records = 0;
    while at + 4 <= region.1 {
        let kind = u16::from_le_bytes([stream[at], stream[at + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[at + 2], stream[at + 3]]));
        records += 1;
        at += 4 + length;
        if kind == 0x000A {
            break;
        }
    }
    (records, at - region.0)
}

/// Validated region of the sheet one worksheet index selects.
fn selected_sheet_region(
    owner: &SourceBackedWorkbook,
    stream: &[u8],
    worksheet_index: usize,
) -> (usize, usize) {
    let descriptor = owner
        .worksheet_descriptor(worksheet_index)
        .unwrap()
        .expect("fixture has the selected worksheet");
    workbook_sheet_regions(stream)[descriptor.workbook_index()]
}

/// Asserts the windowed worksheet contract: no two reads share a byte, so every
/// byte is read at most once; every read lies inside the selected sheet's own
/// validated region or inside `extra`, which carries the workbook globals when
/// the query also resolves a shared string; and the reads inside the region are
/// within the window schedule plus one read per physically contiguous run of it.
fn assert_worksheet_window(
    source: &CountingSource,
    region: (usize, usize),
    extra: &[(u64, usize)],
    actual: &[(u64, usize)],
) {
    assert!(
        reads_are_disjoint(actual),
        "two worksheet reads share a byte: {actual:?}"
    );
    let span = region.1 - region.0;
    let region_ranges = physical_ranges_for_stream_range(source, region.0 as u64, span);
    let region_spans = merged_spans(&region_ranges);
    let mut allowed = region_ranges.clone();
    allowed.extend_from_slice(extra);
    assert!(
        spans_cover(&merged_spans(&allowed), actual),
        "a worksheet read left the selected sheet's validated region: \
         region={region:?} spans={region_spans:?} actual={actual:?}"
    );
    let scan_reads = actual
        .iter()
        .filter(|range| spans_cover(&region_spans, std::slice::from_ref(range)))
        .count();
    let bound = worksheet_fill_bound(span) + region_ranges.len();
    assert!(
        scan_reads <= bound,
        "{scan_reads} of {} reads exceed the window bound {bound}",
        actual.len()
    );
}

/// Merges recorded reads into maximal disjoint physical spans.
fn merged_spans(ranges: &[(u64, usize)]) -> Vec<(u64, u64)> {
    let mut spans = ranges
        .iter()
        .map(|(offset, length)| (*offset, offset + *length as u64))
        .collect::<Vec<_>>();
    spans.sort_unstable();
    let mut merged = Vec::<(u64, u64)>::new();
    for (start, end) in spans {
        match merged.last_mut() {
            Some(last) if start <= last.1 => last.1 = last.1.max(end),
            _ => merged.push((start, end)),
        }
    }
    merged
}

/// True when every range in `inner` lies inside one span of `outer`.
fn spans_cover(outer: &[(u64, u64)], inner: &[(u64, usize)]) -> bool {
    inner.iter().all(|(offset, length)| {
        let end = offset + *length as u64;
        outer
            .iter()
            .any(|(start, stop)| *start <= *offset && end <= *stop)
    })
}

/// True when a recorded read begins at an offset inside one of `probes`.
fn begins_inside(ranges: &[(u64, usize)], probes: &[(u64, usize)]) -> bool {
    ranges.iter().any(|(offset, _)| {
        probes
            .iter()
            .any(|(start, length)| *start <= *offset && *offset < start + *length as u64)
    })
}

/// True when no two recorded reads share a byte.
fn reads_are_disjoint(ranges: &[(u64, usize)]) -> bool {
    let mut spans = ranges
        .iter()
        .map(|(offset, length)| (*offset, offset + *length as u64))
        .collect::<Vec<_>>();
    spans.sort_unstable();
    spans.windows(2).all(|pair| pair[0].1 <= pair[1].0)
}

/// Physical ranges of the Workbook stream at or after `position`.
fn physical_ranges_from(
    source: &CountingSource,
    stream: &[u8],
    position: usize,
) -> Vec<(u64, usize)> {
    physical_ranges_for_stream_range(source, position as u64, stream.len() - position)
}

/// Opens the globals through the raw handoff and returns only the reads the
/// globals scan itself performed, with the CFB catalog reads excluded.
fn globals_reads(
    source: &Arc<CountingSource>,
) -> (Vec<(u64, usize)>, Result<(), SourceBackedError>) {
    globals_reads_with_limits(source, SourceBackedLimits::default())
}

fn globals_reads_with_limits(
    source: &Arc<CountingSource>,
    limits: SourceBackedLimits,
) -> (Vec<(u64, usize)>, Result<(), SourceBackedError>) {
    let retained: Arc<dyn ReadAt> = source.clone();
    let cfb = Arc::new(
        SharedOleFile::open(
            Arc::clone(&retained),
            litchi_cfb::SharedOleFileLimits::default(),
        )
        .unwrap(),
    );
    source.clear_ranges();
    let result = litchi_xls::raw::source_backed_workbook_from_shared_ole_file(cfb, limits);
    let ranges = source.ranges();
    (ranges, result.map(|_| ()))
}

/// Asserts the one-pass globals contract: every globals byte read exactly once,
/// nothing read past one window beyond the globals end, and a read count inside
/// the prologue-plus-window bound. Returns the bytes read past the globals end.
fn assert_globals_read_once(
    source: &CountingSource,
    stream: &[u8],
    actual: &[(u64, usize)],
) -> usize {
    let global_end = global_end_offset(stream);
    let globals_ranges = physical_ranges_for_stream_range(source, 0, global_end);
    assert!(
        reads_are_disjoint(actual),
        "two globals reads share a byte: {actual:?}"
    );
    assert!(
        spans_cover(&merged_spans(actual), &globals_ranges),
        "a globals byte was never read"
    );
    let bound = (global_end + GLOBALS_MAX_WINDOW_BYTES).min(stream.len());
    let allowed = merged_spans(&physical_ranges_for_stream_range(source, 0, bound));
    assert!(
        spans_cover(&allowed, actual),
        "a globals read reached past one window beyond the globals end"
    );
    let (prologue_end, prologue_reads) = globals_prologue(stream);
    let fills = globals_fill_bound(bound - prologue_end);
    assert!(
        actual.len() <= prologue_reads + fills + globals_ranges.len(),
        "{} reads exceed the prologue-plus-window bound {}",
        actual.len(),
        prologue_reads + fills + globals_ranges.len()
    );
    let read_bytes: usize = actual.iter().map(|(_, length)| *length).sum();
    assert!(read_bytes >= global_end);
    read_bytes - global_end
}

fn late_codepage_bound_sheet_stream(stream: &[u8]) -> Vec<u8> {
    let eof = global_eof_offset(stream);
    let mut modified = stream.to_vec();
    let mut cursor = 0;
    let mut changed = false;
    while cursor < eof {
        assert!(cursor + 4 <= stream.len());
        let kind = u16::from_le_bytes([stream[cursor], stream[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[cursor + 2], stream[cursor + 3]]));
        let end = cursor + 4 + length;
        if kind == 0x0085 {
            let payload = cursor + 4;
            assert!(length >= 9);
            // CP1251 0xC0 is CYRILLIC CAPITAL LETTER A.  Keep the frame
            // width unchanged while changing only its decoded name.
            let name_length = length - 8;
            assert!(name_length <= usize::from(u8::MAX));
            modified[payload + 6] = u8::try_from(name_length).unwrap();
            modified[payload + 7] = 0;
            modified[payload + 8..payload + 8 + name_length].fill(0xC0);
            changed = true;
            break;
        }
        cursor = end;
    }
    assert!(changed, "fixture has no BoundSheet8");
    insert_before_global_eof(&modified, &frame_bytes(0x0042, &1251_u16.to_le_bytes()))
}

fn split_global_sst_stream(stream: &[u8]) -> Vec<u8> {
    let eof = global_eof_offset(stream);
    let mut output = Vec::with_capacity(stream.len() + 4);
    let mut cursor = 0;
    let mut split = false;
    while cursor < eof {
        assert!(cursor + 4 <= stream.len());
        let kind = u16::from_le_bytes([stream[cursor], stream[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[cursor + 2], stream[cursor + 3]]));
        let end = cursor + 4 + length;
        if kind == 0x00FC && !split {
            let payload = &stream[cursor + 4..end];
            assert!(payload.len() > 8, "fixture SST is too short to split");
            // Ending the SST segment after its two counts is a valid
            // continuation boundary: the next segment starts at the first
            // shared-string header, while any existing SST CONTINUE records
            // remain in their original order and retain their flags.
            output.extend_from_slice(&frame_bytes(0x00FC, &payload[..8]));
            output.extend_from_slice(&frame_bytes(0x003C, &payload[8..]));
            cursor = end;
            split = true;
        } else {
            output.extend_from_slice(&stream[cursor..end]);
            cursor = end;
        }
    }
    assert!(split, "fixture has no SST");
    output.extend_from_slice(&stream[eof..]);

    let new_eof = global_eof_offset(&output);
    let delta = i64::try_from(output.len()).unwrap() - i64::try_from(stream.len()).unwrap();
    let mut cursor = 0;
    while cursor < new_eof {
        let kind = u16::from_le_bytes([output[cursor], output[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([output[cursor + 2], output[cursor + 3]]));
        if kind == 0x0085 {
            let position = u32::from_le_bytes([
                output[cursor + 4],
                output[cursor + 5],
                output[cursor + 6],
                output[cursor + 7],
            ]);
            let shifted = if delta >= 0 {
                position.checked_add(u32::try_from(delta).unwrap()).unwrap()
            } else {
                position
                    .checked_sub(u32::try_from(-delta).unwrap())
                    .unwrap()
            };
            output[cursor + 4..cursor + 8].copy_from_slice(&shifted.to_le_bytes());
        }
        cursor += 4 + length;
    }
    output
}

fn number_frame(row: u16, column: u16, xf: u16, value: f64) -> Vec<u8> {
    let mut payload = Vec::with_capacity(14);
    payload.extend_from_slice(&row.to_le_bytes());
    payload.extend_from_slice(&column.to_le_bytes());
    payload.extend_from_slice(&xf.to_le_bytes());
    payload.extend_from_slice(&value.to_le_bytes());
    frame_bytes(0x0203, &payload)
}

fn legacy_dimensions_frame(last_row: u16, last_column: u16) -> Vec<u8> {
    let mut payload = vec![0_u8; 10];
    payload[2..4].copy_from_slice(&last_row.to_le_bytes());
    payload[6..8].copy_from_slice(&last_column.to_le_bytes());
    frame_bytes(0x0200, &payload)
}

fn rk_frame(row: u16, column: u16, xf: u16, value: u32) -> Vec<u8> {
    let mut payload = Vec::with_capacity(10);
    payload.extend_from_slice(&row.to_le_bytes());
    payload.extend_from_slice(&column.to_le_bytes());
    payload.extend_from_slice(&xf.to_le_bytes());
    payload.extend_from_slice(&((value << 2) | 0x02).to_le_bytes());
    frame_bytes(0x027E, &payload)
}

fn mul_rk_frame(row: u16, first_column: u16, values: &[u32]) -> Vec<u8> {
    let mut payload = Vec::with_capacity(6 + values.len() * 6);
    payload.extend_from_slice(&row.to_le_bytes());
    payload.extend_from_slice(&first_column.to_le_bytes());
    for value in values {
        payload.extend_from_slice(&0_u16.to_le_bytes());
        payload.extend_from_slice(&((*value << 2) | 0x02).to_le_bytes());
    }
    payload.extend_from_slice(
        &(first_column + u16::try_from(values.len()).unwrap() - 1).to_le_bytes(),
    );
    frame_bytes(0x00BD, &payload)
}

fn mul_blank_frame(row: u16, first_column: u16, count: usize) -> Vec<u8> {
    let mut payload = Vec::with_capacity(6 + count * 2);
    payload.extend_from_slice(&row.to_le_bytes());
    payload.extend_from_slice(&first_column.to_le_bytes());
    for _ in 0..count {
        payload.extend_from_slice(&0_u16.to_le_bytes());
    }
    payload.extend_from_slice(&(first_column + u16::try_from(count).unwrap() - 1).to_le_bytes());
    frame_bytes(0x00BE, &payload)
}

fn bool_err_frame(row: u16, column: u16, value: u8, is_error: bool) -> Vec<u8> {
    let mut payload = Vec::with_capacity(8);
    payload.extend_from_slice(&row.to_le_bytes());
    payload.extend_from_slice(&column.to_le_bytes());
    payload.extend_from_slice(&0_u16.to_le_bytes());
    payload.push(value);
    payload.push(u8::from(is_error));
    frame_bytes(0x0205, &payload)
}

fn blank_frame(row: u16, column: u16, xf: u16) -> Vec<u8> {
    let mut payload = Vec::with_capacity(6);
    payload.extend_from_slice(&row.to_le_bytes());
    payload.extend_from_slice(&column.to_le_bytes());
    payload.extend_from_slice(&xf.to_le_bytes());
    frame_bytes(0x0201, &payload)
}

fn label_frame(row: u16, column: u16, xf: u16, value: &[u8]) -> Vec<u8> {
    let mut payload = Vec::with_capacity(9 + value.len());
    payload.extend_from_slice(&row.to_le_bytes());
    payload.extend_from_slice(&column.to_le_bytes());
    payload.extend_from_slice(&xf.to_le_bytes());
    payload.extend_from_slice(&u16::try_from(value.len()).unwrap().to_le_bytes());
    payload.push(0);
    payload.extend_from_slice(value);
    frame_bytes(0x0204, &payload)
}

fn first_frame_of_kind(stream: &[u8], wanted: u16) -> Vec<u8> {
    let mut cursor = first_sheet_offset(stream);
    loop {
        assert!(cursor + 4 <= stream.len());
        let kind = u16::from_le_bytes([stream[cursor], stream[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[cursor + 2], stream[cursor + 3]]));
        let end = cursor + 4 + length;
        if kind == wanted {
            return stream[cursor..end].to_vec();
        }
        assert_ne!(kind, 0x000A, "fixture has no requested BIFF frame");
        cursor = end;
    }
}

fn shifted_label_sst_frame(stream: &[u8], row: u16, column: u16) -> Vec<u8> {
    let mut frame = first_frame_of_kind(stream, 0x00FD);
    frame[4..6].copy_from_slice(&row.to_le_bytes());
    frame[6..8].copy_from_slice(&column.to_le_bytes());
    frame
}

fn first_numeric_formula(stream: &[u8]) -> (u16, u16, Vec<u8>) {
    let mut cursor = first_sheet_offset(stream);
    loop {
        assert!(cursor + 4 <= stream.len());
        let kind = u16::from_le_bytes([stream[cursor], stream[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[cursor + 2], stream[cursor + 3]]));
        let end = cursor + 4 + length;
        if kind == 0x0006 {
            let payload = &stream[cursor + 4..end];
            if payload.len() >= 14 && payload[12..14] != [0xFF, 0xFF] {
                return (
                    u16::from_le_bytes([payload[0], payload[1]]),
                    u16::from_le_bytes([payload[2], payload[3]]),
                    stream[cursor..end].to_vec(),
                );
            }
        }
        if kind == 0x000A {
            break;
        }
        cursor = end;
    }
    panic!("formula fixture has no numeric cached formula");
}

fn first_label_sst_cell(stream: &[u8]) -> (u16, u16) {
    let frame = first_frame_of_kind(stream, 0x00FD);
    (
        u16::from_le_bytes([frame[4], frame[5]]),
        u16::from_le_bytes([frame[6], frame[7]]),
    )
}

fn first_sst_payload_span(stream: &[u8]) -> (usize, usize) {
    let mut cursor = 0_usize;
    while cursor + 4 <= stream.len() {
        let kind = u16::from_le_bytes([stream[cursor], stream[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[cursor + 2], stream[cursor + 3]]));
        if kind == 0x00FC {
            let start = cursor + 4;
            let mut end = start + length;
            cursor = end;
            while cursor + 4 <= stream.len()
                && u16::from_le_bytes([stream[cursor], stream[cursor + 1]]) == 0x003C
            {
                let continuation_length =
                    usize::from(u16::from_le_bytes([stream[cursor + 2], stream[cursor + 3]]));
                end = cursor + 4 + continuation_length;
                cursor = end;
            }
            return (start, end - start);
        }
        cursor += 4 + length;
    }
    panic!("fixture has no SST");
}

fn sst_header(stream: &[u8]) -> (usize, u32, u32) {
    let mut cursor = 0_usize;
    while cursor + 12 <= stream.len() {
        let kind = u16::from_le_bytes([stream[cursor], stream[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[cursor + 2], stream[cursor + 3]]));
        if kind == 0x00FC {
            let payload = cursor + 4;
            return (
                payload,
                u32::from_le_bytes([
                    stream[payload],
                    stream[payload + 1],
                    stream[payload + 2],
                    stream[payload + 3],
                ]),
                u32::from_le_bytes([
                    stream[payload + 4],
                    stream[payload + 5],
                    stream[payload + 6],
                    stream[payload + 7],
                ]),
            );
        }
        cursor += 4 + length;
    }
    panic!("fixture has no SST");
}

fn label_sst_frame(row: u16, column: u16, string_index: u32) -> Vec<u8> {
    let mut payload = Vec::with_capacity(10);
    payload.extend_from_slice(&row.to_le_bytes());
    payload.extend_from_slice(&column.to_le_bytes());
    payload.extend_from_slice(&0_u16.to_le_bytes());
    payload.extend_from_slice(&string_index.to_le_bytes());
    frame_bytes(0x00FD, &payload)
}

#[derive(Clone)]
struct CountingSource {
    bytes: Arc<Vec<u8>>,
    ranges: Arc<Mutex<Vec<(u64, usize)>>>,
    cancel_on_read: Arc<Mutex<Option<CancellationSource>>>,
    revision: Arc<AtomicU64>,
    versions: Arc<AtomicU64>,
    /// One-based observation ordinal after which the source mutates, or zero.
    bump_after_version: Arc<AtomicU64>,
}

impl CountingSource {
    fn new(bytes: Vec<u8>) -> Self {
        Self {
            bytes: Arc::new(bytes),
            ranges: Arc::new(Mutex::new(Vec::new())),
            cancel_on_read: Arc::new(Mutex::new(None)),
            revision: Arc::new(AtomicU64::new(0)),
            versions: Arc::new(AtomicU64::new(0)),
            bump_after_version: Arc::new(AtomicU64::new(0)),
        }
    }

    /// Mutates the source immediately after its `ordinal`-th observation.
    ///
    /// Every former fence point lies between two observations the reader still
    /// takes, so sweeping `ordinal` over an operation places a mutation in
    /// every window a removed fence used to cover.
    fn bump_after_observation(&self, ordinal: u64) {
        self.bump_after_version.store(ordinal, Ordering::Relaxed);
    }

    fn version_calls(&self) -> u64 {
        self.versions.load(Ordering::Relaxed)
    }

    fn clear_version_calls(&self) {
        self.versions.store(0, Ordering::Relaxed);
    }

    fn bytes_read(&self) -> usize {
        self.ranges
            .lock()
            .unwrap()
            .iter()
            .map(|(_, length)| *length)
            .sum()
    }

    fn ranges(&self) -> Vec<(u64, usize)> {
        self.ranges.lock().unwrap().clone()
    }

    fn clear_ranges(&self) {
        self.ranges.lock().unwrap().clear();
    }

    fn bump(&self) {
        self.revision.fetch_add(1, Ordering::Relaxed);
    }

    fn cancel_on_next_read(&self, source: CancellationSource) {
        *self.cancel_on_read.lock().unwrap() = Some(source);
    }
}

impl ReadAt for CountingSource {
    fn len(&self) -> io::Result<u64> {
        Ok(self.bytes.len() as u64)
    }

    fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
        let start = usize::try_from(offset)
            .map_err(|_| io::Error::new(io::ErrorKind::InvalidInput, "offset overflow"))?;
        if start >= self.bytes.len() || output.is_empty() {
            return Ok(0);
        }
        let count = output.len().min(self.bytes.len() - start);
        output[..count].copy_from_slice(&self.bytes[start..start + count]);
        self.ranges.lock().unwrap().push((offset, count));
        if let Some(source) = self.cancel_on_read.lock().unwrap().take() {
            source.cancel();
        }
        Ok(count)
    }

    fn version(&self) -> io::Result<SourceVersion> {
        let ordinal = self.versions.fetch_add(1, Ordering::Relaxed) + 1;
        let observed =
            SourceVersion::new(0x584c_535f_5445_5354, self.revision.load(Ordering::Relaxed));
        if self.bump_after_version.load(Ordering::Relaxed) == ordinal {
            self.revision.fetch_add(1, Ordering::Relaxed);
        }
        Ok(observed)
    }
}

#[test]
fn retained_metadata_queries_observe_the_source_once() {
    let source = Arc::new(CountingSource::new(fixture("Simple.xls")));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    // Acquiring the handle is itself one metadata query; hold it so the
    // counted region covers exactly one query each.
    let worksheet = owner.worksheet(0).unwrap().unwrap();

    let mut queries: Vec<(&str, Box<dyn Fn()>)> = Vec::new();
    queries.push((
        "worksheet_count",
        Box::new(|| {
            owner.worksheet_count().unwrap();
        }),
    ));
    queries.push((
        "worksheet_names",
        Box::new(|| {
            owner.worksheet_names().unwrap();
        }),
    ));
    queries.push((
        "worksheet_handle",
        Box::new(|| {
            owner.worksheet(0).unwrap().unwrap();
        }),
    ));
    queries.push((
        "worksheet_name",
        Box::new(|| {
            worksheet.name().unwrap();
        }),
    ));
    queries.push((
        "worksheet_visibility",
        Box::new(|| {
            worksheet.visibility().unwrap();
        }),
    ));

    for (query, run) in &queries {
        source.clear_ranges();
        source.clear_version_calls();
        run();
        assert_eq!(
            source.version_calls(),
            1,
            "{query} must fence the retained source exactly once"
        );
        assert_eq!(source.bytes_read(), 0, "{query} must read no source bytes");
    }
}

#[test]
fn retained_metadata_queries_still_refuse_a_changed_source() {
    let source = Arc::new(CountingSource::new(fixture("Simple.xls")));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    owner.worksheet_count().unwrap();
    let worksheet = owner.worksheet(0).unwrap().unwrap();
    worksheet.name().unwrap();

    source.bump();

    assert!(
        matches!(
            owner.worksheet_count(),
            Err(SourceBackedError::SourceChanged { .. })
        ),
        "a changed source must still be refused by workbook metadata"
    );
    assert!(
        matches!(
            worksheet.name(),
            Err(SourceBackedError::SourceChanged { .. })
        ),
        "a changed source must still be refused by worksheet metadata"
    );
}

/// True for the two typed refusals a mutation can surface on these paths.
///
/// A mutation seen by a `litchi-xls` fence is `SourceBackedError::SourceChanged`;
/// one seen by the CFB reader's own fence arrives already mapped, so both
/// spellings name the same refusal.
fn refuses_a_changed_source(error: &SourceBackedError) -> bool {
    matches!(error, SourceBackedError::SourceChanged { .. })
}

/// Builds `Simple.xls` with `extra` further `LabelSst` cells on one new row,
/// each naming the string the fixture already has.
fn workbook_with_extra_shared_string_cells(extra: u16) -> Vec<u8> {
    let stream = workbook_stream(fixture("Simple.xls"), "Workbook");
    let (row, _column) = first_label_sst_cell(&stream);
    let row = row.checked_add(1).unwrap();
    let mut frames = Vec::new();
    for column in 0..extra {
        frames.extend_from_slice(&shifted_label_sst_frame(&stream, row, column));
    }
    let stream = insert_before_worksheet_eof(&stream, &frames);
    cfb_with_streams(&[("Workbook", &stream)])
}

fn text_reads_and_observations(extra: u16) -> (u64, u64) {
    let source = Arc::new(CountingSource::new(
        workbook_with_extra_shared_string_cells(extra),
    ));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    source.clear_version_calls();
    source.clear_ranges();
    owner.text().unwrap();
    (source.ranges().len() as u64, source.version_calls())
}

#[test]
fn a_text_extraction_observes_the_source_once_per_shared_string_read_and_no_more() {
    // Resolving a shared string reads its bytes through the CFB cursor, which
    // observes the source once after the read. The resolver adds none of its
    // own: its former observations sat between in-memory steps and between a
    // read and that read's own trailing fence.
    //
    // The slope is the invariant, not the intercept: adding cells on one row
    // adds no rows and so no written objects, and every added cell resolves
    // one shared string out of one chunk. One added read and one added
    // observation per cell is the discipline; the four the resolver used to
    // take per string would make this four.
    //
    // Where that slope applies is bounded. A scan reads entries one at a time
    // until it has taken more than `SHARED_STRING_WINDOW_RESOLVES` of them, so
    // a projection of this shape stays on the per-entry path while it resolves
    // at most eight strings. `Simple.xls` stores one string cell of its own,
    // so `extra` of one and five are two and six resolves.
    let (base_reads, base_observations) = text_reads_and_observations(1);
    let (wide_reads, wide_observations) = text_reads_and_observations(5);
    assert_eq!(
        (
            wide_reads - base_reads,
            wide_observations - base_observations
        ),
        (4, 4),
        "four more shared-string cells must cost four reads and four observations"
    );
}

#[test]
fn a_text_extraction_past_the_resolver_threshold_reads_the_string_table_once() {
    // Past the threshold the resolver reads the workbook's whole string table
    // with one `read_exact` and serves every later resolve from it, so further
    // string cells cost no read and -- the one-observation-per-read rule
    // holding, with the fill as the read -- no observation either.
    //
    // The residue the bound allows is not the resolver's: more cells means more
    // worksheet substream, which the worksheet scan's own growing window may
    // cross one more time. Twenty-four more string cells would cost twenty-four
    // more reads on the per-entry path.
    let (base_reads, base_observations) = text_reads_and_observations(9);
    let (wide_reads, wide_observations) = text_reads_and_observations(33);
    assert!(
        wide_reads - base_reads <= 2,
        "twenty-four more shared-string cells past the threshold cost \
         {} more reads",
        wide_reads - base_reads
    );
    assert_eq!(
        wide_observations - base_observations,
        wide_reads - base_reads,
        "every added read must carry exactly one added observation"
    );

    // The intercept is pinned too, so a regression that simply stopped
    // resolving would not pass: eight entry reads, then one fill, where ten
    // entry reads would make this eight.
    let (one_reads, _) = text_reads_and_observations(1);
    assert_eq!(
        base_reads - one_reads,
        7,
        "ten resolves must cost eight entry reads and one table fill"
    );
}

#[test]
fn a_whole_sheet_walk_reads_the_shared_string_table_once() {
    // `WithCustomViews.xls` stores 474 distinct shared strings across a
    // 101,121-byte string table and resolves 862 of them in one walk of its
    // first worksheet. The table is read exactly once, in one read of its
    // whole extent, and no resolve reads again.
    const TABLE_BYTES: usize = 101_121;
    let source = Arc::new(CountingSource::new(ole_fixture("WithCustomViews.xls")));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let worksheet = owner.worksheet_by_index(0).unwrap().unwrap();
    source.clear_ranges();
    let mut strings = 0_usize;
    worksheet
        .visit_cells(|cell| {
            if matches!(cell.value(), CellValue::String(_)) {
                strings += 1;
            }
            Ok(())
        })
        .unwrap();
    let ranges = source.ranges();
    assert!(
        strings > 800,
        "the fixture must resolve many shared strings, got {strings}"
    );
    assert_eq!(
        ranges
            .iter()
            .filter(|(_offset, length)| *length == TABLE_BYTES)
            .count(),
        1,
        "the string table must be read exactly once, in one read: {:?}",
        ranges
            .iter()
            .map(|(_offset, length)| *length)
            .collect::<Vec<_>>()
    );
    assert!(
        ranges.len() < strings / 10,
        "{} reads for {strings} shared strings is not one table read",
        ranges.len()
    );
}

#[test]
fn a_mutation_in_any_observation_window_of_a_walk_past_the_threshold_is_refused() {
    // The change-under-read sweep, extended to the fill boundary the retained
    // table introduces. Past the threshold a resolve publishes bytes that an
    // earlier fill read, so a mutation between two served resolves is reported
    // by the walk's own trailing fence rather than by the next resolve.
    // Sweeping the mutation over every observation window of the operation
    // covers both halves: the windows before the fill, where a resolve still
    // reads, and the windows after it, where nothing but the fences observes.
    let bytes = workbook_with_extra_shared_string_cells(24);
    let probe = Arc::new(CountingSource::new(bytes.clone()));
    let owner = SourceBackedWorkbook::from_read_at(probe.clone()).unwrap();
    probe.clear_ranges();
    owner.text().unwrap();
    let walk_reads = probe.ranges().len();
    let total = probe.version_calls();
    assert!(
        walk_reads < 25,
        "the projection must cross the resolver's fill, but took {walk_reads} reads"
    );
    assert!(total > 30, "expected a multi-window operation, got {total}");

    for ordinal in 1..total {
        let source = Arc::new(CountingSource::new(bytes.clone()));
        source.bump_after_observation(ordinal);
        let outcome =
            SourceBackedWorkbook::from_read_at(source.clone()).and_then(|workbook| workbook.text());
        match outcome {
            Ok(_) => panic!("a mutation after observation {ordinal} was not refused"),
            Err(error) => assert!(
                refuses_a_changed_source(&error),
                "a mutation after observation {ordinal} reported {error:?}"
            ),
        }
    }

    // The control: mutating after the operation's last observation is outside
    // the operation, and the projection still succeeds.
    let source = Arc::new(CountingSource::new(bytes));
    source.bump_after_observation(total);
    let workbook = SourceBackedWorkbook::from_read_at(source).unwrap();
    workbook.text().unwrap();
}

#[test]
fn a_text_extraction_observes_the_source_once_per_read_and_twice_per_written_object() {
    // The composition this pins, for `Simple.xls`:
    //
    //   * one observation per source read, taken by the CFB reader after the
    //     read -- the globals fills, the worksheet frames and every
    //     shared-string chunk;
    //   * two per `Write` call reaching the source-checked sink, one before
    //     the bytes leave and one after;
    //   * the few the operation's own brackets take.
    //
    // Nothing is taken per shared string and nothing per emitted row. A fence
    // re-added at either place fails this assertion.
    let source = Arc::new(CountingSource::new(fixture("Simple.xls")));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let open_observations = source.version_calls();
    source.clear_version_calls();
    source.clear_ranges();

    let text = owner.text().unwrap();
    assert_eq!(text, "replaceMe\n\n\n", "unexpected projection");
    let reads = source.ranges().len() as u64;
    assert_eq!(
        (open_observations, reads, source.version_calls()),
        (12, 4, 21),
        "the observation composition of the open and the text projection is pinned"
    );
}

#[test]
fn a_mutation_in_any_observation_window_of_a_text_extraction_is_refused() {
    // Every fence this change removed sat between two observations the reader
    // still takes. Sweeping the mutation over every one of those windows
    // therefore covers each removed fence, and the same typed refusal has to
    // surface in all of them. The final window is the one after the last
    // observation of the operation, where a mutation is by construction
    // invisible; the sweep stops before it and the assertion below states it.
    let probe = Arc::new(CountingSource::new(fixture("Simple.xls")));
    let owner = SourceBackedWorkbook::from_read_at(probe.clone()).unwrap();
    owner.text().unwrap();
    let total = probe.version_calls();
    assert!(total > 30, "expected a multi-window operation, got {total}");

    for ordinal in 1..total {
        let source = Arc::new(CountingSource::new(fixture("Simple.xls")));
        source.bump_after_observation(ordinal);
        let outcome =
            SourceBackedWorkbook::from_read_at(source.clone()).and_then(|workbook| workbook.text());
        match outcome {
            Ok(_) => panic!("a mutation after observation {ordinal} was not refused"),
            Err(error) => assert!(
                refuses_a_changed_source(&error),
                "a mutation after observation {ordinal} reported {error:?}"
            ),
        }
    }

    // The control: mutating after the operation's last observation is outside
    // the operation, and the projection still succeeds.
    let source = Arc::new(CountingSource::new(fixture("Simple.xls")));
    source.bump_after_observation(total);
    let workbook = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    workbook.text().unwrap();
}

#[test]
fn a_mutation_in_any_observation_window_of_an_open_is_refused() {
    let probe = Arc::new(CountingSource::new(fixture("Simple.xls")));
    SourceBackedWorkbook::from_read_at(probe.clone()).unwrap();
    let total = probe.version_calls();

    for ordinal in 1..total {
        let source = Arc::new(CountingSource::new(fixture("Simple.xls")));
        source.bump_after_observation(ordinal);
        match SourceBackedWorkbook::from_read_at(source) {
            Ok(_) => panic!("an open mutated after observation {ordinal} was not refused"),
            Err(error) => assert!(
                refuses_a_changed_source(&error),
                "an open mutated after observation {ordinal} reported {error:?}"
            ),
        }
    }
}

#[test]
fn a_mutation_from_inside_the_output_sink_stops_the_text_stream() {
    // The row loop no longer observes the source; the sink does, immediately
    // before and immediately after every write. This is the test that the
    // stream still stops promptly rather than emitting the rest of the
    // document and refusing at the end.
    struct MutatingSink {
        source: Arc<CountingSource>,
        written: usize,
        writes: usize,
    }

    impl io::Write for MutatingSink {
        fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
            self.writes += 1;
            self.written += bytes.len();
            if self.writes == 1 {
                self.source.bump();
            }
            Ok(bytes.len())
        }

        fn flush(&mut self) -> io::Result<()> {
            Ok(())
        }
    }

    let source = Arc::new(CountingSource::new(fixture("Simple.xls")));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let complete = owner.text().unwrap();

    let stable = Arc::new(CountingSource::new(fixture("Simple.xls")));
    let owner = SourceBackedWorkbook::from_read_at(stable.clone()).unwrap();
    let mut sink = MutatingSink {
        source: stable.clone(),
        written: 0,
        writes: 0,
    };
    let error = owner
        .write_text_to(&mut sink, Default::default())
        .unwrap_err();
    let written = sink.written;
    let writes = sink.writes;
    match error {
        TextOutputError::Document { source, .. } => assert!(
            refuses_a_changed_source(&source),
            "expected SourceChanged from the sink bracket, got {source:?}"
        ),
        other => panic!("expected a document error, got {other:?}"),
    }
    assert_eq!(writes, 1, "the stream stops at the write that mutated");
    assert!(
        written < complete.len(),
        "the stream emitted {written} of {} bytes after the mutation",
        complete.len()
    );
}

#[test]
fn a_changed_source_outranks_a_missing_workbook_stream() {
    // `select_workbook_stream` no longer fences before looking the name up,
    // because the lookup reads no source byte. Each of its exits still
    // observes before it reports, which is what keeps this precedence.
    let mut writer = OleWriter::new();
    writer.create_stream(&["NotAWorkbook"], b"payload").unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    let bytes = output.into_inner();

    let probe = Arc::new(CountingSource::new(bytes.clone()));
    let error = SourceBackedWorkbook::from_read_at(probe.clone()).unwrap_err();
    assert!(
        matches!(error, SourceBackedError::WorkbookStreamMissing),
        "expected WorkbookStreamMissing on a stable source, got {error:?}"
    );
    let cfb_observations = {
        let counter = Arc::new(CountingSource::new(bytes.clone()));
        SharedOleFile::open(counter.clone(), litchi_cfb::SharedOleFileLimits::default()).unwrap();
        counter.version_calls()
    };

    let source = Arc::new(CountingSource::new(bytes));
    source.bump_after_observation(cfb_observations);
    let error = SourceBackedWorkbook::from_read_at(source).unwrap_err();
    assert!(
        refuses_a_changed_source(&error),
        "a changed source must outrank WorkbookStreamMissing, got {error:?}"
    );
}

fn ranges_overlap(left: (u64, usize), right: (u64, usize)) -> bool {
    let left_end = left.0.checked_add(left.1 as u64).unwrap();
    let right_end = right.0.checked_add(right.1 as u64).unwrap();
    left.0 < right_end && right.0 < left_end
}

fn overlaps_any(ranges: &[(u64, usize)], probes: &[(u64, usize)]) -> bool {
    ranges.iter().copied().any(|range| {
        probes
            .iter()
            .copied()
            .any(|probe| ranges_overlap(range, probe))
    })
}

fn physical_ranges_for_stream_range(
    source: &CountingSource,
    offset: u64,
    length: usize,
) -> Vec<(u64, usize)> {
    source.clear_ranges();
    let cfb = SharedOleFile::open(
        Arc::new(source.clone()),
        litchi_cfb::SharedOleFileLimits::default(),
    )
    .unwrap();
    source.clear_ranges();
    let mut output = vec![0; length];
    cfb.read_stream_range(&["Workbook"], offset, &mut output)
        .unwrap();
    let ranges = source.ranges();
    source.clear_ranges();
    ranges
}

fn workbook_bound_sheet_positions(stream: &[u8]) -> Vec<usize> {
    let eof = global_eof_offset(stream);
    let mut positions = Vec::new();
    let mut cursor = 0;
    while cursor < eof {
        assert!(cursor + 4 <= stream.len());
        let kind = u16::from_le_bytes([stream[cursor], stream[cursor + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[cursor + 2], stream[cursor + 3]]));
        if kind == 0x0085 {
            positions.push(
                usize::try_from(u32::from_le_bytes([
                    stream[cursor + 4],
                    stream[cursor + 5],
                    stream[cursor + 6],
                    stream[cursor + 7],
                ]))
                .unwrap(),
            );
        }
        cursor += 4 + length;
    }
    positions
}

fn physical_ranges_for_workbook_sheets(
    source: &CountingSource,
    stream: &[u8],
) -> Vec<Vec<(u64, usize)>> {
    let positions = workbook_bound_sheet_positions(stream);
    let mut boundaries = positions.clone();
    boundaries.sort_unstable();
    let cfb = SharedOleFile::open(
        Arc::new(source.clone()),
        litchi_cfb::SharedOleFileLimits::default(),
    )
    .unwrap();
    source.clear_ranges();
    let mut all_ranges = Vec::with_capacity(positions.len());
    for start in positions {
        let end = boundaries
            .iter()
            .copied()
            .find(|boundary| *boundary > start)
            .unwrap_or(stream.len());
        let mut ranges = Vec::new();
        let mut offset = start as u64;
        while offset < end as u64 {
            let length = usize::try_from((end as u64 - offset).min(8 * 1024)).unwrap();
            let mut output = vec![0; length];
            source.clear_ranges();
            cfb.read_stream_range(&["Workbook"], offset, &mut output)
                .unwrap();
            ranges.extend(source.ranges());
            offset += length as u64;
        }
        all_ranges.push(ranges);
    }
    source.clear_ranges();
    all_ranges
}

fn execution_pair() -> (CancellationSource, ExecutionContext) {
    let budget = Budget::root(
        "xls-source-backed-test",
        Limits::new(
            8 * 1024 * 1024,
            u64::MAX,
            u64::MAX,
            1_000_000,
            u64::MAX,
            u64::MAX,
        ),
    );
    let (source, token) = CancellationSource::pair();
    let limits = ExecutionLimits::new(
        NonZeroUsize::new(1).unwrap(),
        NonZeroUsize::new(1).unwrap(),
        NonZeroU64::new(8 * 1024 * 1024).unwrap(),
        1,
    )
    .unwrap();
    (source, ExecutionContext::new(budget, token, limits))
}

#[test]
fn opens_without_worksheet_payload_and_matches_eager_selected_cells() {
    let bytes = fixture("Simple.xls");
    let source = Arc::new(CountingSource::new(bytes.clone()));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let worksheet_count = owner.worksheet_count().unwrap();
    assert!(worksheet_count > 0);
    assert_eq!(owner.worksheet_names().unwrap().len(), worksheet_count);
    assert!(source.bytes_read() < bytes.len());

    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    let mut saw_string = false;
    for worksheet_index in 0..worksheet_count {
        let eager_sheet = eager.xls_worksheet(worksheet_index).unwrap();
        for row in 0..4 {
            for column in 0..4 {
                let expected = eager_sheet.get_cell(row, column).map(CellTrait::value);
                saw_string |= matches!(expected, Some(CellValue::String(_)));
                let actual = owner
                    .cell_value_by_index(worksheet_index, row, column)
                    .unwrap();
                assert_eq!(actual.as_ref(), expected);
            }
        }
    }
    assert!(saw_string);
    assert_eq!(owner.cell_value_by_index(0, 65_535, 65_535).unwrap(), None);
}

#[test]
fn column_beyond_biff8_visible_range_returns_none_without_reading_worksheet() {
    let source = Arc::new(CountingSource::new(fixture("Simple.xls")));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    source.clear_ranges();
    assert_eq!(owner.cell_value_by_index(0, 0, 256).unwrap(), None);
    assert_eq!(source.bytes_read(), 0);
}

#[test]
fn materialize_eager_returns_typed_semantic_workbook_with_matching_values() {
    let bytes = fixture("Simple.xls");
    let owner = SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes))).unwrap();
    let materialized: Reader<Cursor<Vec<u8>>> = owner.materialize_eager().unwrap();
    let sheet = materialized.xls_worksheet(0).unwrap();
    for row in 0..4 {
        for column in 0..4 {
            let expected = owner.cell_value_by_index(0, row, column).unwrap();
            let actual = sheet.get_cell(row, column).map(CellTrait::value);
            assert_eq!(actual, expected.as_ref(), "cell ({row}, {column})");
        }
    }
}

#[test]
fn materialize_eager_limit_is_typed_and_independent() {
    let source = Arc::new(CountingSource::new(fixture("Simple.xls")));
    let limits = SourceBackedLimits::default().with_max_materialize_bytes(1);
    let owner = SourceBackedWorkbook::from_read_at_with_options(
        source,
        SourceBackedOptions::new().limits(limits),
    )
    .unwrap();
    assert!(matches!(
        owner.materialize_eager(),
        Err(SourceBackedError::ResourceLimit {
            resource: "materialization bytes",
            ..
        })
    ));
}

#[test]
fn late_codepage_bound_sheet_names_match_eager_workbook() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let modified = late_codepage_bound_sheet_stream(&original);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes.clone()))).unwrap();
    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    let expected = eager.sheet(0).unwrap().name().to_owned();
    assert_eq!(owner.worksheet_names().unwrap()[0], expected);
}

#[test]
fn split_global_sst_continue_matches_eager_workbook() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let (row, column) = first_label_sst_cell(&original);
    let modified = split_global_sst_stream(&original);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let source = Arc::new(CountingSource::new(bytes.clone()));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    let expected = eager
        .xls_worksheet(0)
        .unwrap()
        .get_cell(u32::from(row), u32::from(column))
        .map(CellTrait::value);
    assert!(matches!(expected, Some(CellValue::String(_))));
    source.clear_ranges();
    assert_eq!(
        owner
            .cell_value_by_index(0, u32::from(row), u32::from(column))
            .unwrap()
            .as_ref(),
        expected
    );
    let query_ranges = source.ranges();
    assert!(!query_ranges.is_empty());
}

#[test]
fn invalid_label_sst_index_is_typed_without_an_sst_read() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let (sst_offset, sst_length) = first_sst_payload_span(&original);
    let modified = insert_before_worksheet_eof(&original, &label_sst_frame(60_005, 6, u32::MAX));
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let source = Arc::new(CountingSource::new(bytes));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let sst_ranges = physical_ranges_for_stream_range(&source, sst_offset as u64, sst_length);
    let before_query = source.ranges();

    assert!(matches!(
        owner.cell_value_by_index(0, 60_005, 6).unwrap(),
        Some(CellValue::Error(message))
            if message.starts_with("Invalid SST index: 4294967295 (max: ")
    ));
    let after_query = source.ranges();
    assert!(after_query[before_query.len()..].iter().all(|range| {
        sst_ranges
            .iter()
            .all(|sst_range| !ranges_overlap(*range, *sst_range))
    }));
}

#[test]
fn exact_sst_entry_limit_is_allowed_and_one_over_is_rejected() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let (payload, total, unique) = sst_header(&original);
    let maximum = usize::try_from(total.max(unique)).unwrap();
    let exact = cfb_with_streams(&[("Workbook", &original)]);
    assert!(
        SourceBackedWorkbook::from_read_at_with_options(
            Arc::new(CountingSource::new(exact)),
            SourceBackedOptions::new()
                .limits(SourceBackedLimits::default().with_max_sst_entries(maximum),)
        )
        .is_ok()
    );

    let mut over_stream = original;
    let over = total.max(unique).checked_add(1).unwrap();
    over_stream[payload..payload + 4].copy_from_slice(&over.to_le_bytes());
    let source = Arc::new(CountingSource::new(cfb_with_streams(&[(
        "Workbook",
        &over_stream,
    )])));
    assert!(matches!(
        SourceBackedWorkbook::from_read_at_with_options(
            source,
            SourceBackedOptions::new()
                .limits(SourceBackedLimits::default().with_max_sst_entries(maximum),)
        ),
        Err(SourceBackedError::ResourceLimit {
            resource: "SST entries",
            ..
        })
    ));
}

#[test]
fn formula_fixture_matches_eager_cached_values() {
    let bytes = ole_fixture("FormulaSheetRange.xls");
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes.clone()))).unwrap();
    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    for worksheet_index in 0..owner.worksheet_count().unwrap() {
        let eager_sheet = eager.xls_worksheet(worksheet_index).unwrap();
        for row in 0..12 {
            for column in 0..8 {
                let expected = eager_sheet.get_cell(row, column).map(CellTrait::value);
                let actual = owner
                    .cell_value_by_index(worksheet_index, row, column)
                    .unwrap();
                assert_eq!(actual.as_ref(), expected);
            }
        }
    }
}

#[test]
fn date_fixture_matches_eager_date_values() {
    let bytes = libreoffice_fixture("pivottable_dates_grouping.xls");
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes.clone()))).unwrap();
    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    let mut dates = Vec::new();
    for worksheet_index in 0..owner.worksheet_count().unwrap() {
        let eager_sheet = eager.xls_worksheet(worksheet_index).unwrap();
        for row in 0..64 {
            for column in 0..16 {
                let expected = eager_sheet.get_cell(row, column).map(CellTrait::value);
                if matches!(expected, Some(CellValue::DateTime(_))) {
                    dates.push((worksheet_index, row, column, expected.cloned()));
                }
            }
        }
    }
    assert!(
        !dates.is_empty(),
        "date fixture did not expose a DateTime cell"
    );
    for (worksheet_index, row, column, expected) in dates {
        let actual = owner
            .cell_value_by_index(worksheet_index, row, column)
            .unwrap();
        assert_eq!(actual, expected);
    }
}

#[test]
fn selected_queries_are_bounded_to_the_selected_owner() {
    let bytes = fixture("TwoSheetsOneHidden.xls");
    let source = Arc::new(CountingSource::new(bytes.clone()));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let open_ranges = source.ranges();
    let workbook = workbook_stream(bytes.clone(), "Workbook");
    let sheet_ranges = physical_ranges_for_workbook_sheets(&source, &workbook);
    let (sst_offset, sst_length) = first_sst_payload_span(&workbook);
    let sst_ranges = physical_ranges_for_stream_range(&source, sst_offset as u64, sst_length);
    let descriptors = owner.worksheet_descriptors().unwrap();
    assert!(descriptors.len() >= 2);
    let first_workbook_index = descriptors[0].workbook_index();
    let second_workbook_index = descriptors[1].workbook_index();
    source.clear_ranges();
    let _ = owner.cell_value_by_index(0, 0, 0).unwrap();
    let first_ranges = source.ranges();
    source.clear_ranges();
    let _ = owner.cell_value_by_index(1, 0, 0).unwrap();
    let second_ranges = source.ranges();
    let first_query: usize = first_ranges.iter().map(|(_, length)| *length).sum();
    let second_query: usize = second_ranges.iter().map(|(_, length)| *length).sum();
    assert!(first_query > 0);
    assert!(second_query > 0);
    assert!(first_query < bytes.len());
    assert!(second_query < bytes.len());
    // Open frames the globals and retains their bytes in one pass. A window
    // fill may run past the globals end, so the contract is that open reads no
    // byte at or beyond the smallest BoundSheet8 stream position, and that its
    // total is the CFB catalog plus the globals plus at most one window.
    // The clamp is the minimum over the BoundSheet8 records framed so far; this
    // fixture's lbPlyPos ascend, so it equals the minimum over the whole
    // globals from the first BoundSheet8 on.
    let smallest_sheet = workbook_bound_sheet_positions(&workbook)
        .into_iter()
        .min()
        .unwrap();
    let sheet_tail = physical_ranges_from(&source, &workbook, smallest_sheet);
    assert!(!overlaps_any(&open_ranges, &sheet_tail));
    let catalog_probe = Arc::new(CountingSource::new(bytes.clone()));
    let catalog = SharedOleFile::open(
        catalog_probe.clone(),
        litchi_cfb::SharedOleFileLimits::default(),
    )
    .unwrap();
    let catalog_bytes = catalog_probe.bytes_read();
    drop(catalog);
    let open_bytes: usize = open_ranges.iter().map(|(_, length)| *length).sum();
    assert!(
        open_bytes <= catalog_bytes + global_end_offset(&workbook) + GLOBALS_MAX_WINDOW_BYTES,
        "open read {open_bytes} bytes"
    );
    for (query_ranges, selected_workbook_index) in [
        (&first_ranges, first_workbook_index),
        (&second_ranges, second_workbook_index),
    ] {
        assert!(overlaps_any(
            query_ranges,
            &sheet_ranges[selected_workbook_index]
        ));
        let allowed_ranges = sheet_ranges[selected_workbook_index]
            .iter()
            .chain(&sst_ranges)
            .copied()
            .collect::<Vec<_>>();
        assert!(query_ranges.iter().copied().all(|range| {
            allowed_ranges
                .iter()
                .copied()
                .any(|selected| ranges_overlap(range, selected))
        }));
        assert!(
            sheet_ranges
                .iter()
                .enumerate()
                .filter(|(index, _)| *index != selected_workbook_index)
                .all(|(_, unselected)| !overlaps_any(query_ranges, unselected))
        );
    }
}

#[test]
fn selected_scan_limits_are_enforced_incrementally() {
    let bytes = fixture("Simple.xls");
    let early_limit = SourceBackedLimits::default().with_max_worksheet_scan_records(32);
    let source = Arc::new(CountingSource::new(bytes.clone()));
    let owner = SourceBackedWorkbook::from_read_at_with_options(
        source,
        SourceBackedOptions::new().limits(early_limit),
    )
    .unwrap();
    assert!(owner.cell_value_by_index(0, 0, 0).unwrap().is_some());

    let bytes_limit = SourceBackedLimits::default().with_max_worksheet_scan_bytes(8);
    let source = Arc::new(CountingSource::new(bytes.clone()));
    let owner = SourceBackedWorkbook::from_read_at_with_options(
        source,
        SourceBackedOptions::new().limits(bytes_limit),
    )
    .unwrap();
    assert!(matches!(
        owner.cell_value_by_index(0, 0, 0),
        Err(SourceBackedError::ResourceLimit {
            resource: "worksheet scan bytes",
            ..
        })
    ));

    let records_limit = SourceBackedLimits::default().with_max_worksheet_scan_records(1);
    let source = Arc::new(CountingSource::new(bytes));
    let owner = SourceBackedWorkbook::from_read_at_with_options(
        source,
        SourceBackedOptions::new().limits(records_limit),
    )
    .unwrap();
    assert!(matches!(
        owner.cell_value_by_index(0, 0, 0),
        Err(SourceBackedError::ResourceLimit {
            resource: "worksheet scan records",
            ..
        })
    ));
}

#[test]
fn duplicate_scalar_keeps_the_latest_value_like_eager_workbook() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let modified = insert_before_worksheet_eof(&original, &number_frame(0, 0, 0, 99.0));
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes.clone()))).unwrap();
    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    let expected = eager
        .xls_worksheet(0)
        .unwrap()
        .get_cell(0, 0)
        .map(CellTrait::value);
    assert_eq!(
        owner.cell_value_by_index(0, 0, 0).unwrap().as_ref(),
        expected
    );
}

#[test]
fn duplicate_cached_formula_keeps_the_latest_value_like_eager_workbook() {
    let original = workbook_stream(ole_fixture("FormulaSheetRange.xls"), "Workbook");
    let (row, column, mut formula) = first_numeric_formula(&original);
    formula[10..18].copy_from_slice(&987.25_f64.to_le_bytes());
    let modified = insert_before_worksheet_eof(&original, &formula);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes.clone()))).unwrap();
    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    let expected = eager
        .xls_worksheet(0)
        .unwrap()
        .get_cell(u32::from(row), u32::from(column))
        .map(CellTrait::value);
    assert_eq!(
        owner
            .cell_value_by_index(0, u32::from(row), u32::from(column))
            .unwrap()
            .as_ref(),
        expected
    );
}

#[test]
fn out_of_order_late_packed_duplicate_keeps_the_latest_value() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let mut inserted = number_frame(0, 0, 0, 7.0);
    inserted.extend_from_slice(&number_frame(1, 0, 0, 8.0));
    inserted.extend_from_slice(&mul_rk_frame(0, 0, &[99, 101]));
    let modified = insert_before_worksheet_eof(&original, &inserted);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes.clone()))).unwrap();
    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    let expected = eager
        .xls_worksheet(0)
        .unwrap()
        .get_cell(0, 0)
        .map(CellTrait::value);

    assert_eq!(
        owner.cell_value_by_index(0, 0, 0).unwrap().as_ref(),
        expected
    );
}

#[test]
fn synthetic_supported_cell_families_match_eager_values() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let mut extra = Vec::new();
    extra.extend_from_slice(&rk_frame(60_000, 1, 0, 42));
    extra.extend_from_slice(&mul_rk_frame(60_001, 2, &[7, 11]));
    extra.extend_from_slice(&mul_blank_frame(60_002, 3, 2));
    extra.extend_from_slice(&bool_err_frame(60_003, 4, 1, false));
    extra.extend_from_slice(&shifted_label_sst_frame(&original, 60_004, 5));
    let modified = insert_before_worksheet_eof(&original, &extra);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes.clone()))).unwrap();
    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    let eager_sheet = eager.xls_worksheet(0).unwrap();
    for (row, column) in [
        (60_000, 1),
        (60_001, 2),
        (60_001, 3),
        (60_002, 3),
        (60_002, 4),
        (60_003, 4),
        (60_004, 5),
    ] {
        let expected = eager_sheet.get_cell(row, column).map(CellTrait::value);
        let actual = owner.cell_value_by_index(0, row, column).unwrap();
        assert_eq!(actual.as_ref(), expected, "cell ({row}, {column})");
    }
}

#[test]
fn scalar_label_blank_and_error_boolerr_match_eager_values() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let mut extra = Vec::new();
    extra.extend_from_slice(&label_frame(60_006, 7, 0, b"scalar label"));
    extra.extend_from_slice(&blank_frame(60_007, 8, 0));
    extra.extend_from_slice(&bool_err_frame(60_008, 9, 7, true));
    let modified = insert_before_worksheet_eof(&original, &extra);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes.clone()))).unwrap();
    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    let eager_sheet = eager.xls_worksheet(0).unwrap();
    for (row, column) in [(60_006, 7), (60_007, 8), (60_008, 9)] {
        let expected = eager_sheet.get_cell(row, column).map(CellTrait::value);
        let actual = owner.cell_value_by_index(0, row, column).unwrap();
        assert_eq!(actual.as_ref(), expected, "cell ({row}, {column})");
    }
}

#[test]
fn cached_formula_string_with_multiple_continues_matches_eager_value() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let mut formula = Vec::new();
    formula.extend_from_slice(&60_005_u16.to_le_bytes());
    formula.extend_from_slice(&6_u16.to_le_bytes());
    formula.extend_from_slice(&0_u16.to_le_bytes());
    formula.extend_from_slice(&[0, 0, 0, 0, 0, 0, 0xFF, 0xFF]);
    formula.extend_from_slice(&0_u16.to_le_bytes());
    formula.extend_from_slice(&0_u32.to_le_bytes());
    formula.extend_from_slice(&0_u16.to_le_bytes());
    let mut string = Vec::new();
    string.extend_from_slice(&9_u16.to_le_bytes());
    string.push(0);
    string.extend_from_slice(b"abc");
    let continuation = |text: &[u8]| {
        let mut payload = vec![0];
        payload.extend_from_slice(text);
        frame_bytes(0x003C, &payload)
    };
    let mut chain = frame_bytes(0x0006, &formula);
    chain.extend_from_slice(&frame_bytes(0x0207, &string));
    chain.extend_from_slice(&continuation(b"def"));
    chain.extend_from_slice(&continuation(b"ghi"));
    let modified = insert_before_worksheet_eof(&original, &chain);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes.clone()))).unwrap();
    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    let expected = eager
        .xls_worksheet(0)
        .unwrap()
        .get_cell(60_005, 6)
        .map(CellTrait::value);
    assert_eq!(
        owner.cell_value_by_index(0, 60_005, 6).unwrap().as_ref(),
        expected
    );
}

#[test]
fn truncated_tail_is_refused_after_a_matching_cell() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let truncated = [0x03_u8, 0x02, 14, 0, 0];
    let modified = insert_before_worksheet_eof(&original, &truncated);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let owner = SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes))).unwrap();
    assert!(matches!(
        owner.cell_by_index(0, 0, 0),
        Err(SourceBackedError::InvalidData(_))
    ));
}

#[test]
fn malformed_unselected_cell_after_a_match_is_refused() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let mut inserted = number_frame(0, 0, 7, 7.0);
    let mut malformed_payload = Vec::new();
    malformed_payload.extend_from_slice(&60_006_u16.to_le_bytes());
    malformed_payload.extend_from_slice(&7_u16.to_le_bytes());
    malformed_payload.extend_from_slice(&0_u16.to_le_bytes());
    malformed_payload.extend_from_slice(&1_u16.to_le_bytes());
    malformed_payload.push(0);
    inserted.extend_from_slice(&frame_bytes(0x0204, &malformed_payload));
    let modified = insert_before_worksheet_eof(&original, &inserted);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let owner = SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes))).unwrap();

    assert!(matches!(
        owner.cell_by_index(0, 0, 0),
        Err(SourceBackedError::Parse(_))
    ));
}

#[test]
fn oversized_record_is_refused_on_its_header_alone() {
    // A record header declaring more than `MAX_RECORD_BYTES` is refused on the
    // header alone: no read is issued for that payload and no window grows to
    // cover it. Payload bytes a fill taken to frame earlier records already
    // carries are never framed, interpreted or published.
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let payload = vec![0xA5; litchi_biff::MAX_RECORD_BYTES + 1];
    let oversized = frame_bytes(0x1234, &payload);
    let oversized_offset = worksheet_eof_offset(&original, first_sheet_offset(&original));
    let modified = insert_before_worksheet_eof(&original, &oversized);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let source = Arc::new(CountingSource::new(bytes));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let region = selected_sheet_region(&owner, &modified, 0);
    let header_ranges = physical_ranges_for_stream_range(&source, oversized_offset as u64, 4);
    let payload_ranges =
        physical_ranges_for_stream_range(&source, oversized_offset as u64 + 4, payload.len());
    let payload_end_ranges = physical_ranges_for_stream_range(
        &source,
        (oversized_offset + 4 + payload.len() - 1) as u64,
        1,
    );
    let globals_ranges = physical_ranges_for_stream_range(&source, 0, global_end_offset(&modified));
    source.clear_ranges();
    assert!(matches!(
        owner.cell_by_index(0, 0, 0),
        Err(SourceBackedError::ResourceLimit {
            resource: "BIFF record bytes",
            ..
        })
    ));
    let query_ranges = source.ranges();
    assert!(overlaps_any(&query_ranges, &header_ranges));
    assert!(
        !begins_inside(&query_ranges, &payload_ranges),
        "a read was issued for the oversized payload"
    );
    assert!(
        !overlaps_any(&query_ranges, &payload_end_ranges),
        "a window grew to cover the oversized payload"
    );
    assert_worksheet_window(&source, region, &globals_ranges, &query_ranges);
}

#[test]
fn supported_unknown_payload_is_skipped_without_a_read_of_its_own() {
    // A skipped payload is never framed, interpreted or published, and the scan
    // issues no read whose purpose is one: no read begins inside it, and a
    // payload that extends past the filled end is passed without reading the
    // remainder. Bytes of it inside a window already filled to frame earlier
    // records are read, bounded by the window ceiling and confined to the
    // selected sheet's own validated region.
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let payload = vec![0xA5; 4_096];
    let unknown_offset = worksheet_eof_offset(&original, first_sheet_offset(&original));
    let modified = insert_before_worksheet_eof(&original, &frame_bytes(0x1234, &payload));
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let source = Arc::new(CountingSource::new(bytes.clone()));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let region = selected_sheet_region(&owner, &modified, 0);
    let header_ranges = physical_ranges_for_stream_range(&source, unknown_offset as u64, 4);
    let payload_ranges =
        physical_ranges_for_stream_range(&source, unknown_offset as u64 + 4, payload.len());
    let tail = unknown_offset + 4 + WORKSHEET_FIRST_WINDOW_BYTES;
    let payload_tail_ranges = physical_ranges_for_stream_range(
        &source,
        tail as u64,
        unknown_offset + 4 + payload.len() - tail,
    );
    let globals_ranges = physical_ranges_for_stream_range(&source, 0, global_end_offset(&modified));
    source.clear_ranges();

    let actual = owner.cell_value_by_index(0, 0, 0).unwrap();
    let query_ranges = source.ranges();
    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    let expected = eager
        .xls_worksheet(0)
        .unwrap()
        .get_cell(0, 0)
        .map(CellTrait::value);
    assert_eq!(actual.as_ref(), expected);

    assert!(overlaps_any(&query_ranges, &header_ranges));
    assert!(
        !begins_inside(&query_ranges, &payload_ranges),
        "a read was issued for the skipped payload"
    );
    assert!(
        !overlaps_any(&query_ranges, &payload_tail_ranges),
        "the skipped remainder past one window was read"
    );
    let read_bytes: usize = query_ranges.iter().map(|(_, length)| *length).sum();
    assert!(
        read_bytes < payload.len(),
        "{read_bytes} bytes read for a {}-byte skipped payload",
        payload.len()
    );
    assert_worksheet_window(&source, region, &globals_ranges, &query_ranges);
}

#[test]
fn stale_sources_are_rejected_before_selected_reads() {
    let source = Arc::new(CountingSource::new(fixture("Simple.xls")));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    source.bump();
    assert!(matches!(
        owner.worksheet_count(),
        Err(SourceBackedError::SourceChanged { .. })
    ));
    assert!(matches!(
        owner.worksheet_names(),
        Err(SourceBackedError::SourceChanged { .. })
    ));
    assert!(matches!(
        owner.date_system(),
        Err(SourceBackedError::SourceChanged { .. })
    ));
    assert!(matches!(
        owner.worksheet_by_index(0),
        Err(SourceBackedError::SourceChanged { .. })
    ));
    assert!(matches!(
        owner.worksheet_by_name("Sheet1"),
        Err(SourceBackedError::SourceChanged { .. })
    ));
    assert!(matches!(
        owner.worksheets(),
        Err(SourceBackedError::SourceChanged { .. })
    ));
    assert!(matches!(
        owner.cell_by_index(0, u32::MAX, 0),
        Err(SourceBackedError::SourceChanged { .. })
    ));
    assert!(matches!(
        owner.cell_value_by_index(0, 0, 0),
        Err(SourceBackedError::SourceChanged { .. })
    ));
    assert!(matches!(
        owner.materialize_eager(),
        Err(SourceBackedError::SourceChanged { .. })
    ));
}

fn deferred_numeric_fixture() -> (
    Arc<CountingSource>,
    SourceBackedWorkbook,
    usize,
    Reference,
    String,
) {
    // `Simple.xls` is intentionally a string-only corpus fixture.  Generate a
    // small valid BIFF workbook here so the deferred edit and freshness tests
    // always exercise a real numeric cell instead of depending on a corpus
    // accident.  The writer emits the same CFB/Workbook source shape consumed
    // by the source-backed reader, so all cold, cached, and handoff paths stay
    // under test.
    let mut builder = litchi_xls::Builder::new();
    let sheet = builder.add_worksheet("Deferred").unwrap();
    builder.write_number(sheet, 0, 0, 42.0).unwrap();
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let source = Arc::new(CountingSource::new(bytes));
    let workbook = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let mut numeric = None;
    for worksheet in workbook.worksheets().unwrap() {
        let sheet_index = worksheet.index().unwrap();
        let sheet_name = worksheet.name().unwrap();
        worksheet
            .visit_cells(|cell| {
                if numeric.is_none() {
                    numeric = match cell.value() {
                        CellValue::Float(value) => Some((
                            sheet_index,
                            Reference::new(cell.row(), cell.column()).unwrap(),
                            *value,
                        )),
                        CellValue::Int(value) => Some((
                            sheet_index,
                            Reference::new(cell.row(), cell.column()).unwrap(),
                            *value as f64,
                        )),
                        CellValue::Empty
                        | CellValue::Bool(_)
                        | CellValue::DateTime(_)
                        | CellValue::String(_)
                        | CellValue::Error(_)
                        | CellValue::Formula { .. } => None,
                    };
                }
                Ok(())
            })
            .unwrap();
        if numeric.is_some() {
            let (index, reference, value) = numeric.take().unwrap();
            let mut edit = workbook.edit_cells().unwrap();
            edit.set_number(index, reference, value + 1.0).unwrap();
            let committed = edit.commit().unwrap().into_package();
            return (source, committed, index, reference, sheet_name);
        }
    }
    panic!("generated deferred fixture has no numeric cell");
}

fn deferred_comment_fixture() -> (Arc<CountingSource>, SourceBackedWorkbook) {
    let mut builder = litchi_xls::Builder::new();
    let sheet = builder.add_worksheet("Comments").unwrap();
    builder
        .add_comment(sheet, 0, 0, "Author", "original")
        .unwrap();
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let source = Arc::new(CountingSource::new(bytes));
    let workbook = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    (source, workbook)
}

fn deferred_visibility_fixture() -> (Arc<CountingSource>, SourceBackedWorkbook) {
    let mut builder = litchi_xls::Builder::new();
    builder.add_worksheet("Visible").unwrap();
    builder.add_worksheet("Other").unwrap();
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let source = Arc::new(CountingSource::new(bytes));
    let workbook = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    (source, workbook)
}

#[test]
fn source_backed_comments_fence_commit_output_replay_and_inverse() {
    let (source, workbook) = deferred_comment_fixture();
    let mut edit = workbook.edit_comments().unwrap();
    edit.replace(
        litchi_xls::cell_values::Selector::Position(Position::new(0)),
        Reference::new(0, 0).unwrap(),
        litchi_xls::comments::Value::new("Author", "changed!").unwrap(),
    )
    .unwrap();
    source.bump();
    assert!(matches!(edit.commit(), Err(litchi_xls::Error::Io(_))));

    let (source, workbook) = deferred_comment_fixture();
    let mut edit = workbook.edit_comments().unwrap();
    edit.replace(
        litchi_xls::cell_values::Selector::Position(Position::new(0)),
        Reference::new(0, 0).unwrap(),
        litchi_xls::comments::Value::new("Author", "changed!").unwrap(),
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    let target = commit.package().clone();
    let mut output = Vec::new();
    target.write_to(&mut output).unwrap();
    assert!(!output.is_empty());
    source.bump();
    let mut output = Vec::new();
    assert!(matches!(
        target.write_to(&mut output),
        Err(litchi_xls::source_backed::OutputError::Package(
            PackageError::Source(SourceBackedError::SourceChanged { .. })
        ))
    ));
    assert!(matches!(
        workbook.apply_comments(commit.patch()),
        Err(litchi_xls::Error::Io(_))
    ));
    assert!(matches!(
        target.apply_comments(&commit.patch().inverse()),
        Err(litchi_xls::Error::Io(_))
    ));
}

#[test]
fn source_backed_visibility_fences_commit_output_replay_and_inverse() {
    let (source, workbook) = deferred_visibility_fixture();
    let mut edit = workbook.edit_sheet_visibility().unwrap();
    edit.hide(litchi_xls::sheet_visibility::Selector::Name("Other"))
        .unwrap();
    source.bump();
    assert!(matches!(edit.commit(), Err(litchi_xls::Error::Io(_))));

    let (source, workbook) = deferred_visibility_fixture();
    let mut edit = workbook.edit_sheet_visibility().unwrap();
    edit.hide(litchi_xls::sheet_visibility::Selector::Name("Other"))
        .unwrap();
    let commit = edit.commit().unwrap();
    let target = commit.package().clone();
    let mut output = Vec::new();
    target.write_to(&mut output).unwrap();
    assert!(!output.is_empty());
    source.bump();
    let mut output = Vec::new();
    assert!(matches!(
        target.write_to(&mut output),
        Err(litchi_xls::source_backed::OutputError::Package(
            PackageError::Source(SourceBackedError::SourceChanged { .. })
        ))
    ));
    assert!(matches!(
        workbook.apply_sheet_visibility(commit.patch()),
        Err(litchi_xls::Error::Io(_))
    ));
    assert!(matches!(
        target.apply_sheet_visibility(&commit.patch().inverse()),
        Err(litchi_xls::Error::Io(_))
    ));
}

#[test]
fn source_backed_cross_copy_replay_retains_recipient_fence_for_output() {
    let (source, workbook) = deferred_comment_fixture();
    let original = source.bytes.as_ref().clone();
    let mut edit = workbook.edit_comments().unwrap();
    edit.replace(
        litchi_xls::cell_values::Selector::Position(Position::new(0)),
        Reference::new(0, 0).unwrap(),
        litchi_xls::comments::Value::new("Author", "changed!").unwrap(),
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    let recipient_source = Arc::new(CountingSource::new(original));
    let recipient = SourceBackedWorkbook::from_read_at(recipient_source.clone()).unwrap();
    let applied = recipient.apply_comments(commit.patch()).unwrap();

    recipient_source.bump();
    let mut output = Vec::new();
    assert!(matches!(
        applied.package().write_to(&mut output),
        Err(litchi_xls::source_backed::OutputError::Package(
            PackageError::Source(SourceBackedError::SourceChanged { .. })
        ))
    ));
    let path = source_fence_temp_path("litchi-xls-rebased-source-fence");
    let result = applied.package().save(&path);
    let _ = std::fs::remove_file(path);
    assert!(matches!(
        result,
        Err(litchi_xls::source_backed::OutputError::Package(
            PackageError::Source(SourceBackedError::SourceChanged { .. })
        ))
    ));
}

#[test]
fn lazy_chart_and_pivot_editors_can_retry_after_capture_failure() {
    let (source, workbook) = deferred_visibility_fixture();
    let package = Package::from_source(workbook).unwrap();
    let mut charts = package.edit_charts().unwrap();
    source.bump();
    assert!(matches!(
        charts.charts(),
        Err(litchi_xls::Error::Internal(_))
    ));
    assert!(matches!(
        charts.charts(),
        Err(litchi_xls::Error::Internal(_))
    ));

    let (source, workbook) = deferred_visibility_fixture();
    let package = Package::from_source(workbook).unwrap();
    let mut pivots = package.edit_pivot_views().unwrap();
    source.bump();
    assert!(matches!(
        pivots.worksheet_count(),
        Err(litchi_xls::Error::Internal(_))
    ));
    assert!(matches!(
        pivots.worksheet_count(),
        Err(litchi_xls::Error::Internal(_))
    ));
}

fn assert_inflight_projection_source_change(
    operation: impl FnOnce(&SourceBackedWorksheet) -> Result<(), SourceBackedError>,
) {
    let (source, package, sheet_index, _reference, _sheet_name) = deferred_numeric_fixture();
    let worksheet = package.worksheet_by_index(sheet_index).unwrap().unwrap();
    // Materialize the deferred target before arming the mutation. The next
    // projection operation's leading original-owner fence then mutates the
    // source immediately after its observation, leaving only its trailing
    // fence to classify the target read's composed-source failure.
    source.clear_version_calls();
    source.bump_after_observation(1);
    let error = operation(&worksheet).unwrap_err();
    assert!(
        matches!(error, SourceBackedError::SourceChanged { .. }),
        "expected typed SourceChanged after an in-flight mutation, got {error:?}"
    );
}

fn assert_inflight_workbook_source_change(
    operation: impl FnOnce(
        &SourceBackedWorkbook,
        usize,
        Reference,
        &str,
    ) -> Result<(), SourceBackedError>,
) {
    let (source, package, sheet_index, reference, sheet_name) = deferred_numeric_fixture();
    // Open the deferred target once so the operation below takes the cached
    // target path. Its leading original-source fence then mutates immediately
    // after observation, forcing the operation's trailing promotion path.
    package.worksheet_by_index(sheet_index).unwrap();
    source.clear_version_calls();
    source.bump_after_observation(1);
    let error = operation(&package, sheet_index, reference, &sheet_name).unwrap_err();
    assert!(
        matches!(error, SourceBackedError::SourceChanged { .. }),
        "expected typed SourceChanged after an in-flight workbook mutation, got {error:?}"
    );
}

fn assert_cold_inflight_workbook_source_change(
    operation: impl FnOnce(&SourceBackedWorkbook, usize, Reference) -> Result<(), SourceBackedError>,
) {
    let (source, package, sheet_index, reference, _sheet_name) = deferred_numeric_fixture();
    // Do not materialize the deferred target first: the mutation lands after
    // effective_inner's leading fence while from_read_at opens the composed
    // source. That open may report I/O, so effective_inner must fence again
    // before propagating its error.
    source.clear_version_calls();
    source.bump_after_observation(1);
    let error = operation(&package, sheet_index, reference).unwrap_err();
    assert!(
        matches!(error, SourceBackedError::SourceChanged { .. }),
        "expected typed SourceChanged after cold in-flight mutation, got {error:?}"
    );
}

#[test]
fn deferred_projection_handles_keep_the_original_source_fence() {
    let (source, package, sheet_index, reference, sheet_name) = deferred_numeric_fixture();
    let by_index = package.worksheet_by_index(sheet_index).unwrap().unwrap();
    let by_name = package.worksheet_by_name(&sheet_name).unwrap().unwrap();
    let from_list = package.worksheets().unwrap().into_iter().next().unwrap();

    // The first read materializes the deferred target; all three projections
    // must retain the original owner rather than only that cache.
    assert!(
        by_index
            .cell_value(u32::from(reference.row()), u32::from(reference.column()))
            .unwrap()
            .is_some()
    );
    assert!(
        by_name
            .cell_value(u32::from(reference.row()), u32::from(reference.column()))
            .unwrap()
            .is_some()
    );
    assert!(
        from_list
            .cell_value(u32::from(reference.row()), u32::from(reference.column()))
            .unwrap()
            .is_some()
    );

    source.bump();
    for worksheet in [by_index, by_name, from_list] {
        assert!(matches!(
            worksheet.cell_value(u32::from(reference.row()), u32::from(reference.column())),
            Err(SourceBackedError::SourceChanged { .. })
        ));
    }
}

#[test]
fn deferred_projection_promotes_inflight_source_changes_for_all_reads() {
    assert_inflight_projection_source_change(|worksheet| worksheet.cell(0, 0).map(|_| ()));
    assert_inflight_projection_source_change(|worksheet| {
        let (_cancellation, execution) = execution_pair();
        worksheet.cell_with_execution(0, 0, &execution).map(|_| ())
    });
    assert_inflight_projection_source_change(|worksheet| {
        worksheet.visit_cells(|_cell| Ok(())).map(|_| ())
    });
    assert_inflight_projection_source_change(|worksheet| {
        let (_cancellation, execution) = execution_pair();
        worksheet
            .visit_cells_with_execution(&execution, |_cell| Ok(()))
            .map(|_| ())
    });
    assert_inflight_projection_source_change(|worksheet| worksheet.name().map(|_| ()));
}

#[test]
fn deferred_text_with_options_preserves_the_original_source_fence() {
    let (source, deferred, _sheet_index, _reference, _sheet_name) = deferred_numeric_fixture();
    source.clear_version_calls();
    source.bump_after_observation(1);
    assert!(matches!(
        deferred.text_with_options(TextOutputOptions::default()),
        Err(TextOutputError::Document {
            source: SourceBackedError::SourceChanged { .. },
            ..
        })
    ));
}

#[test]
fn deferred_workbook_facade_promotes_inflight_source_changes() {
    assert_inflight_workbook_source_change(|workbook, sheet, reference, _name| {
        workbook
            .cell_by_index(
                sheet,
                u32::from(reference.row()),
                u32::from(reference.column()),
            )
            .map(|_| ())
    });
    assert_inflight_workbook_source_change(|workbook, sheet, reference, _name| {
        workbook
            .cell_value_by_index(
                sheet,
                u32::from(reference.row()),
                u32::from(reference.column()),
            )
            .map(|_| ())
    });
    assert_inflight_workbook_source_change(|workbook, sheet, reference, _name| {
        let (_cancellation, execution) = execution_pair();
        workbook
            .cell_by_index_with_execution(
                sheet,
                u32::from(reference.row()),
                u32::from(reference.column()),
                &execution,
            )
            .map(|_| ())
    });
    assert_inflight_workbook_source_change(|workbook, sheet, _reference, _name| {
        workbook.worksheet_by_index(sheet).map(|_| ())
    });
    assert_inflight_workbook_source_change(|workbook, _sheet, _reference, name| {
        workbook.worksheet_by_name(name).map(|_| ())
    });
    assert_inflight_workbook_source_change(|workbook, _sheet, _reference, _name| {
        workbook.worksheets().map(|_| ())
    });
    assert_inflight_workbook_source_change(|workbook, _sheet, _reference, _name| {
        workbook.worksheet_count().map(|_| ())
    });
    assert_inflight_workbook_source_change(|workbook, _sheet, _reference, _name| {
        workbook.worksheet_names().map(|_| ())
    });
    assert_inflight_workbook_source_change(|workbook, _sheet, _reference, _name| {
        workbook.worksheet_descriptors().map(|_| ())
    });
    assert_inflight_workbook_source_change(|workbook, _sheet, _reference, _name| {
        workbook.sheet_count().map(|_| ())
    });
    assert_inflight_workbook_source_change(|workbook, _sheet, _reference, _name| {
        workbook.date_system().map(|_| ())
    });
    assert_inflight_workbook_source_change(|workbook, _sheet, _reference, _name| {
        workbook.formatting().map(|_| ())
    });
    assert_inflight_workbook_source_change(|workbook, _sheet, _reference, _name| {
        workbook.source_version().map(|_| ())
    });
    assert_inflight_workbook_source_change(|workbook, _sheet, _reference, _name| {
        workbook.materialize_eager().map(|_| ())
    });
    assert_inflight_workbook_source_change(|workbook, _sheet, _reference, _name| {
        workbook.text().map(|_| ())
    });
}

#[test]
fn deferred_materialized_package_handoff_keeps_the_original_source_fence() {
    let (source, package, sheet_index, reference, _sheet_name) = deferred_numeric_fixture();
    let package = Package::from_source(package).unwrap();
    let workbook = package.workbook();
    let source_backed = workbook.source_backed_ref().unwrap();

    assert!(
        source_backed
            .cell_value_by_index(
                sheet_index,
                u32::from(reference.row()),
                u32::from(reference.column()),
            )
            .unwrap()
            .is_some()
    );
    source.bump();
    assert!(matches!(
        source_backed.cell_value_by_index(
            sheet_index,
            u32::from(reference.row()),
            u32::from(reference.column()),
        ),
        Err(SourceBackedError::SourceChanged { .. })
    ));
}

#[test]
fn deferred_package_handoff_promotes_original_source_changes_for_primary_edit_and_replay() {
    let (source, deferred, sheet_index, reference, _sheet_name) = deferred_numeric_fixture();
    let handoff = Package::from_source(deferred).unwrap();

    let edit = handoff.edit().unwrap();
    source.bump();
    assert!(matches!(
        edit.source_cell(sheet_index, reference),
        Err(litchi_xls::EditError::Package(PackageError::Source(
            SourceBackedError::SourceChanged { .. }
        )))
    ));

    let (source, deferred, _sheet_index, _reference, _sheet_name) = deferred_numeric_fixture();
    let handoff = Package::from_source(deferred).unwrap();
    let patch = handoff.edit().unwrap().commit().unwrap().patch().clone();
    source.bump();
    assert!(matches!(
        handoff.apply(&patch),
        Err(litchi_xls::EditError::Package(PackageError::Source(
            SourceBackedError::SourceChanged { .. }
        )))
    ));
}

fn assert_handoff_package_source_change(
    operation: impl FnOnce(&Package) -> Result<(), PackageError>,
) {
    let (source, deferred, _sheet_index, _reference, _sheet_name) = deferred_numeric_fixture();
    let package = Package::from_source(deferred).unwrap();
    source.clear_version_calls();
    source.bump_after_observation(1);
    let error = operation(&package).unwrap_err();
    assert!(
        matches!(
            error,
            PackageError::Source(SourceBackedError::SourceChanged { .. })
        ),
        "expected typed package SourceChanged after an in-flight output mutation, got {error:?}"
    );
}

fn assert_handoff_source_owner_output_source_change(
    operation: impl FnOnce(&SourceBackedWorkbook) -> Result<(), litchi_xls::source_backed::OutputError>,
) {
    let (source, deferred, _sheet_index, _reference, _sheet_name) = deferred_numeric_fixture();
    let package = Package::from_source(deferred).unwrap();
    let workbook = package.source_workbook().unwrap();
    source.clear_version_calls();
    source.bump_after_observation(1);
    let error = operation(workbook).unwrap_err();
    assert!(
        matches!(
            error,
            litchi_xls::source_backed::OutputError::Package(PackageError::Source(
                SourceBackedError::SourceChanged { .. }
            ))
        ),
        "expected typed source-owner SourceChanged after an in-flight output mutation, got {error:?}"
    );
}

fn source_fence_temp_path(prefix: &str) -> std::path::PathBuf {
    static NEXT: AtomicU64 = AtomicU64::new(0);
    std::env::temp_dir().join(format!(
        "{prefix}-{}-{}.xls",
        std::process::id(),
        NEXT.fetch_add(1, Ordering::Relaxed)
    ))
}

#[test]
fn deferred_package_output_boundaries_promote_inflight_source_changes() {
    assert_handoff_package_source_change(|package| package.source_bytes().map(|_| ()));
    assert_handoff_package_source_change(|package| package.to_bytes().map(|_| ()));
    assert_handoff_package_source_change(|package| {
        let mut output = Vec::new();
        package.write_to(&mut output)
    });
    assert_handoff_package_source_change(|package| package.reader_ref().map(|_| ()));
    assert_handoff_package_source_change(|package| {
        let path = source_fence_temp_path("litchi-xls-source-fence");
        let result = package.save(&path);
        let _ = std::fs::remove_file(path);
        result
    });
}

#[test]
fn handed_off_source_owner_output_boundaries_promote_inflight_source_changes() {
    assert_handoff_source_owner_output_source_change(|workbook| {
        let mut output = Vec::new();
        workbook.write_to(&mut output).map(|_| ())
    });
    assert_handoff_source_owner_output_source_change(|workbook| {
        let path = source_fence_temp_path("litchi-xls-source-owner-fence");
        let result = workbook.save(&path).map(|_| ());
        let _ = std::fs::remove_file(path);
        result
    });
}

#[test]
fn deferred_cold_materialization_promotes_inflight_source_changes() {
    assert_cold_inflight_workbook_source_change(|workbook, sheet, reference| {
        workbook
            .cell_by_index(
                sheet,
                u32::from(reference.row()),
                u32::from(reference.column()),
            )
            .map(|_| ())
    });
}

#[test]
fn execution_variants_honor_pre_and_mid_scan_cancellation() {
    let source = Arc::new(CountingSource::new(fixture("Simple.xls")));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let (cancellation, context) = execution_pair();
    cancellation.cancel();
    assert!(matches!(
        owner.cell_value_with_execution(0, 0, 0, &context),
        Err(SourceBackedError::Execution(ExecutionError::Cancelled))
    ));

    let (cancellation, context) = execution_pair();
    cancellation.cancel();
    assert!(matches!(
        owner.materialize_eager_with_execution(&context),
        Err(SourceBackedError::Execution(ExecutionError::Cancelled))
    ));

    let (cancellation, context) = execution_pair();
    source.cancel_on_next_read(cancellation);
    assert!(matches!(
        owner.cell_value_with_execution(0, 0, 0, &context),
        Err(SourceBackedError::Execution(ExecutionError::Cancelled))
    ));

    let (cancellation, context) = execution_pair();
    source.cancel_on_next_read(cancellation);
    assert!(matches!(
        owner.materialize_eager_with_execution(&context),
        Err(SourceBackedError::Execution(ExecutionError::Cancelled))
    ));
}

#[test]
fn explicit_limits_and_filepass_are_typed() {
    let source = Arc::new(CountingSource::new(fixture("Simple.xls")));
    let limits = SourceBackedLimits::default().with_max_global_bytes(1);
    assert!(matches!(
        SourceBackedWorkbook::from_read_at_with_options(
            source,
            SourceBackedOptions::new().limits(limits)
        ),
        Err(SourceBackedError::ResourceLimit {
            resource: "global bytes",
            ..
        })
    ));

    let encrypted = Arc::new(CountingSource::new(fixture("xor-encryption-abc.xls")));
    assert!(matches!(
        SourceBackedWorkbook::from_read_at(encrypted),
        Err(SourceBackedError::EncryptedUnsupported)
    ));
}

/// Builds a `FilePass` frame whose header always claims 8,192 payload bytes.
fn filepass_frame(payload: &[u8]) -> Vec<u8> {
    let mut frame = Vec::with_capacity(4 + payload.len());
    frame.extend_from_slice(&0x002F_u16.to_le_bytes());
    frame.extend_from_slice(&8_192_u16.to_le_bytes());
    frame.extend_from_slice(payload);
    frame
}

#[test]
fn filepass_header_scan_never_reads_its_payload_or_worksheets() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    // A FilePass framed after the exact prologue may have payload bytes
    // resident in the fill that carried its header; they are never framed,
    // interpreted or published. The bound below is the stream prefix that
    // framing the unmodified fixture's globals reads, so the refusal costs no
    // more of the stream than a plain open of the same fixture and the
    // declared payload is never walked.
    let plain = Arc::new(CountingSource::new(cfb_with_streams(&[(
        "Workbook", &original,
    )])));
    let (plain_ranges, plain_result) = globals_reads(&plain);
    assert!(plain_result.is_ok());
    let plain_bytes: usize = plain_ranges.iter().map(|(_, length)| *length).sum();
    for payload in [vec![0xA5; 8_192], vec![0xA5; 2]] {
        let filepass = filepass_frame(&payload);
        let filepass_offset = global_eof_offset(&original) as u64;
        let modified = insert_before_global_eof(&original, &filepass);
        let bytes = cfb_with_streams(&[("Workbook", &modified)]);
        let source = Arc::new(CountingSource::new(bytes));

        let header_ranges = physical_ranges_for_stream_range(&source, filepass_offset, 4);
        let allowed = merged_spans(&physical_ranges_for_stream_range(&source, 0, plain_bytes));

        let (actual, result) = globals_reads(&source);
        assert!(matches!(
            result,
            Err(SourceBackedError::EncryptedUnsupported)
        ));
        assert!(overlaps_any(&actual, &header_ranges));
        assert!(reads_are_disjoint(&actual));
        assert!(
            spans_cover(&allowed, &actual),
            "the refusal read past the prefix a plain open reads: {actual:?}"
        );
        let read_bytes: usize = actual.iter().map(|(_, length)| *length).sum();
        assert!(read_bytes <= plain_bytes);
    }
}

#[test]
fn spec_position_filepass_is_refused_before_its_payload_is_read() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let smallest_sheet = workbook_bound_sheet_positions(&original)
        .into_iter()
        .min()
        .unwrap();
    // [MS-XLS] 2.1.7.20.1 places FilePass immediately after BOF, so index one
    // is the spec position. The exact prologue covers indices one to three and
    // its last fetch also buffers the header of index four, so a FilePass at
    // any of those four positions is refused before a fill is ever issued and
    // no byte of its payload and no worksheet byte is read.
    for after in 0..GLOBALS_EXACT_PROLOGUE_RECORDS {
        for payload in [vec![0xA5; 8_192], vec![0xA5; 2]] {
            let filepass = filepass_frame(&payload);
            let filepass_offset = global_record_end(&original, after) as u64;
            let modified = insert_after_global_record(&original, after, &filepass);
            let bytes = cfb_with_streams(&[("Workbook", &modified)]);
            let source = Arc::new(CountingSource::new(bytes));

            let header_ranges = physical_ranges_for_stream_range(&source, filepass_offset, 4);
            let payload_ranges =
                physical_ranges_for_stream_range(&source, filepass_offset + 4, payload.len());
            let sheet_tail =
                physical_ranges_from(&source, &modified, smallest_sheet + filepass.len());

            let (actual, result) = globals_reads(&source);
            assert!(matches!(
                result,
                Err(SourceBackedError::EncryptedUnsupported)
            ));
            assert!(overlaps_any(&actual, &header_ranges));
            assert!(
                !overlaps_any(&actual, &payload_ranges),
                "FilePass at index {} had payload bytes read",
                after + 1
            );
            assert!(!overlaps_any(&actual, &sheet_tail));
        }
    }
}

#[test]
fn encrypted_fixtures_are_refused_without_reading_a_filepass_payload() {
    // Every FilePass carrier in the corpus places the record at stream offset
    // 20, immediately after BOF, so the globals scan stops with the buffer
    // holding exactly the BOF frame and the FilePass header.
    for bytes in [
        ole_fixture("password.xls"),
        fixture("xor-encryption-abc.xls"),
        fixture("35897-type4.xls"),
    ] {
        let stream = workbook_stream(bytes.clone(), "Workbook");
        let filepass_offset = global_bof_frame_end(&stream);
        assert_eq!(
            u16::from_le_bytes([stream[filepass_offset], stream[filepass_offset + 1]]),
            0x002F
        );
        let source = Arc::new(CountingSource::new(bytes));
        let (actual, result) = globals_reads(&source);
        assert!(matches!(
            result,
            Err(SourceBackedError::EncryptedUnsupported)
        ));
        let framed = physical_ranges_for_stream_range(&source, 0, filepass_offset + 4);
        assert!(
            spans_cover(&merged_spans(&framed), &actual),
            "the scan read past the FilePass header: {actual:?}"
        );
        // The header-only pre-pass this replaced also took two reads to refuse
        // these fixtures, so the refusal costs no more than it did.
        assert_eq!(actual.len(), 2, "{actual:?}");
    }
}

#[test]
fn truncated_global_header_is_rejected_without_reading_past_the_stream() {
    let mut stream = frame_bytes(0x0809, &[0; 16]);
    stream.extend_from_slice(&[0x42, 0]);
    let framed_end = global_record_end(&stream, 0);
    let source = Arc::new(CountingSource::new(cfb_with_streams(&[(
        "Workbook", &stream,
    )])));

    // The exact prologue reads the BOF header, then one fetch covering its
    // payload and the next record's four-byte header, clamped by the stream
    // length. The second record's header is then refused as truncated, so the
    // scan reads at most the framed record plus one header and nothing at all
    // past the stream.
    let whole_stream = merged_spans(&physical_ranges_for_stream_range(&source, 0, stream.len()));
    let (actual, result) = globals_reads(&source);
    assert!(matches!(
        result,
        Err(SourceBackedError::InvalidData(message))
            if message == "truncated BIFF global record header"
    ));
    assert!(
        spans_cover(&whole_stream, &actual),
        "a read passed the Workbook stream: {actual:?}"
    );
    assert!(reads_are_disjoint(&actual));
    let read_bytes: usize = actual.iter().map(|(_, length)| *length).sum();
    assert!(read_bytes <= framed_end + 4, "{read_bytes} bytes read");
}

#[test]
fn workbook_and_book_selection_only_falls_back_for_missing_stream() {
    let stream = workbook_stream(fixture("Simple.xls"), "Workbook");
    let book_only = cfb_with_streams(&[("Book", &stream)]);
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(book_only))).unwrap();
    assert!(owner.worksheet_count().unwrap() > 0);

    let malformed = frame_bytes(0x0809, &[0; 16]);
    let both = cfb_with_streams(&[("Workbook", &malformed), ("Book", &stream)]);
    let result = SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(both)));
    assert!(matches!(
        result,
        Err(SourceBackedError::Cfb(_))
            | Err(SourceBackedError::Parse(_))
            | Err(SourceBackedError::InvalidData(_))
    ));
}

#[test]
fn worksheet_bof_version_and_substream_type_are_deferred_to_selected_access() {
    for (version, substream_type, expected) in [
        (0x0500_u16, 0x0010_u16, "version"),
        (0x0600_u16, 0x0020_u16, "substream"),
    ] {
        let mut stream = workbook_stream(fixture("Simple.xls"), "Workbook");
        let offset = first_sheet_offset(&stream);
        stream[offset + 4..offset + 6].copy_from_slice(&version.to_le_bytes());
        stream[offset + 6..offset + 8].copy_from_slice(&substream_type.to_le_bytes());
        let bytes = cfb_with_streams(&[("Workbook", &stream)]);
        let owner =
            SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes))).unwrap();
        let result = owner.cell_by_index(0, 0, 0);
        if expected == "version" {
            assert!(matches!(result, Err(SourceBackedError::Parse(_))));
        } else {
            assert!(matches!(result, Err(SourceBackedError::InvalidData(_))));
        }
    }
}

#[test]
fn raw_handoff_over_read_is_bounded_by_the_stream_on_a_small_fixture() {
    // This fixture's Workbook stream is 4 KiB, so the binding bound on the
    // over-read is the stream, not the window: no BoundSheet8 has been framed
    // when the last fill is issued, and the fill stops at the stream end or
    // sooner. The window bound biting is covered by the large fixture below.
    let workbook = workbook_stream(fixture("Simple.xls"), "Workbook");
    let global_end = global_end_offset(&workbook);
    assert!(workbook.len() < global_end + GLOBALS_MAX_WINDOW_BYTES);
    let source = Arc::new(CountingSource::new(cfb_with_streams(&[(
        "Workbook", &workbook,
    )])));
    let (actual, result) = globals_reads(&source);
    assert!(result.is_ok());

    let over_read = assert_globals_read_once(&source, &workbook, &actual);
    assert!(over_read < workbook.len() - global_end);

    // The fill reaches into the first sheet body and stops well before the
    // next one, which is the bound a stream-clamped fill can promise.
    let mut positions = workbook_bound_sheet_positions(&workbook);
    positions.sort_unstable();
    assert!(positions.len() >= 2);
    let second_sheet = physical_ranges_from(&source, &workbook, positions[1]);
    assert!(!overlaps_any(&actual, &second_sheet));
}

#[test]
fn source_backed_open_reads_each_global_byte_once() {
    // The globals of this fixture are 621 records and 551,377 bytes inside a
    // 1.3 MB stream, so the one-window bound is well inside the stream and
    // bites. Its first BoundSheet8 is framed long before the fills reach the
    // globals end, so the clamp holds and no byte at or beyond the smallest
    // sheet position is read. Each header was once read twice.
    let bytes = ole_fixture("ConditionalFormattingSamples.xls");
    let workbook = workbook_stream(bytes.clone(), "Workbook");
    let global_end = global_end_offset(&workbook);
    assert!(workbook.len() > global_end + GLOBALS_MAX_WINDOW_BYTES);
    let source = Arc::new(CountingSource::new(bytes));
    let (actual, result) = globals_reads(&source);
    assert!(result.is_ok());

    let over_read = assert_globals_read_once(&source, &workbook, &actual);
    assert_eq!(over_read, 0);
    // This fixture's lbPlyPos ascend, so the running minimum the fill clamp
    // keeps equals the minimum over the whole globals from the first
    // BoundSheet8 on. The descending case is covered separately.
    let smallest_sheet = workbook_bound_sheet_positions(&workbook)
        .into_iter()
        .min()
        .unwrap();
    let sheet_tail = physical_ranges_from(&source, &workbook, smallest_sheet);
    assert!(!overlaps_any(&actual, &sheet_tail));
    // Headroom over the count this schedule actually takes.
    assert!(actual.len() <= 64, "{} globals reads", actual.len());
}

#[test]
fn mini_stream_workbook_globals_are_read_once_each() {
    // A Workbook stream below the 4,096-byte CFB cutoff lives in the mini
    // stream, so the fills run through the MiniFAT range reader.
    let bytes = ole_fixture("SimpleWithColours.xls");
    let workbook = workbook_stream(bytes.clone(), "Workbook");
    assert!(workbook.len() < 4_096);
    let source = Arc::new(CountingSource::new(bytes));
    let (actual, result) = globals_reads(&source);
    assert!(result.is_ok());
    let over_read = assert_globals_read_once(&source, &workbook, &actual);
    assert!(over_read <= GLOBALS_MAX_WINDOW_BYTES);
}

#[test]
fn corrupt_bound_sheet_positions_terminate_the_globals_scan() {
    // One position is zero and one points inside the globals, so the fill clamp
    // is contradicted by framing that has already passed it and is dropped for
    // the rest of the scan. With only the stream and `max_global_bytes` left,
    // the scan still stops within one window of the globals end rather than
    // running to the stream end, and reports the offset error the semantic pass
    // used to report.
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let mut stream = original.clone();
    let offsets = bound_sheet_record_offsets(&stream);
    assert!(offsets.len() >= 3);
    stream[offsets[0] + 4..offsets[0] + 8].copy_from_slice(&0_u32.to_le_bytes());
    stream[offsets[1] + 4..offsets[1] + 8].copy_from_slice(&100_u32.to_le_bytes());
    let global_end = global_end_offset(&stream);
    let source = Arc::new(CountingSource::new(cfb_with_streams(&[(
        "Workbook", &stream,
    )])));
    let (actual, result) = globals_reads(&source);
    assert!(matches!(
        result,
        Err(SourceBackedError::InvalidData(message))
            if message == "BoundSheet8 stream offset is outside the Workbook stream"
    ));
    // The framing itself completed, so the one-pass contract still applies.
    let over_read = assert_globals_read_once(&source, &stream, &actual);
    assert!(
        over_read < stream.len() - global_end,
        "the dropped clamp let the scan run to the stream end"
    );
}

#[test]
fn every_bound_sheet_lowers_the_globals_fill_clamp() {
    // The fixture's BoundSheet8 run is split by padding wide enough that a
    // window fill boundary lands between the first record and the rest, and the
    // declared positions descend, so the first BoundSheet8 alone gives a clamp
    // that is too high. A later fill is still pending when the last BoundSheet8
    // lowers the clamp to the true smallest position; only a clamp that every
    // BoundSheet8 lowers keeps that fill off the sheet bodies.
    let stream = descending_bound_sheets_split_by_a_fill(&workbook_stream(
        fixture("Simple.xls"),
        "Workbook",
    ));
    let offsets = bound_sheet_record_offsets(&stream);
    let positions = workbook_bound_sheet_positions(&stream);
    assert!(positions.windows(2).all(|pair| pair[0] > pair[1]));
    assert!(
        offsets[1] - offsets[0] > 2_000,
        "the BoundSheet8 run was not split"
    );

    let source = Arc::new(CountingSource::new(cfb_with_streams(&[(
        "Workbook", &stream,
    )])));
    let (actual, result) = globals_reads(&source);
    assert!(result.is_ok(), "{result:?}");
    assert_eq!(assert_globals_read_once(&source, &stream, &actual), 0);
    let smallest_sheet = positions.iter().copied().min().unwrap();
    let sheet_tail = physical_ranges_from(&source, &stream, smallest_sheet);
    assert!(!overlaps_any(&actual, &sheet_tail));
}

#[test]
fn mid_globals_byte_limit_reads_at_most_one_header_past_the_limit() {
    // `max_global_bytes` bounds retained globals, not the four header bytes
    // that prove a record crosses it: the header at the limit is read and the
    // record's own end is then reported, which is the order and the `observed`
    // value the header-only pre-pass produced. The limit is a record boundary
    // inside the window phase, so it is reached through a clamped fill rather
    // than through the exact prologue.
    let stream = workbook_stream(fixture("Simple.xls"), "Workbook");
    let mut offset = 0;
    while offset < 1_024 {
        let length = usize::from(u16::from_le_bytes([stream[offset + 2], stream[offset + 3]]));
        offset += 4 + length;
    }
    let limit = offset;
    let length = usize::from(u16::from_le_bytes([stream[limit + 2], stream[limit + 3]]));
    let observed = limit + 4 + length;
    assert!(limit < global_end_offset(&stream));

    let source = Arc::new(CountingSource::new(cfb_with_streams(&[(
        "Workbook", &stream,
    )])));
    let allowed = merged_spans(&physical_ranges_for_stream_range(&source, 0, limit + 4));
    let limits = SourceBackedLimits::default().with_max_global_bytes(limit as u64);
    let (actual, result) = globals_reads_with_limits(&source, limits);
    assert!(
        matches!(
            result,
            Err(SourceBackedError::ResourceLimit {
                resource: "global bytes",
                observed: seen,
                maximum,
            }) if seen == observed as u64 && maximum == limit as u64
        ),
        "{result:?}"
    );
    assert!(
        spans_cover(&allowed, &actual),
        "a read passed four bytes beyond the limit: {actual:?}"
    );
    let read_bytes: usize = actual.iter().map(|(_, length)| *length).sum();
    assert!((limit..=limit + 4).contains(&read_bytes), "{read_bytes}");
}

#[test]
fn selected_worksheet_scan_reads_each_byte_at_most_once() {
    // Worksheet 1 of this fixture is 177 records in a 46,843-byte region, and
    // a one-cell query there was measured at one four-byte read per record
    // header plus one read per consumed payload. The window schedule covers
    // the scanned span in disjoint, forward fills clamped to that region.
    let bytes = ole_fixture("ConditionalFormattingSamples.xls");
    let stream = workbook_stream(bytes.clone(), "Workbook");
    let source = Arc::new(CountingSource::new(bytes));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let region = selected_sheet_region(&owner, &stream, 1);
    assert!(region.1 - region.0 > WORKSHEET_FIRST_WINDOW_BYTES);
    let regions = workbook_sheet_regions(&stream);
    source.clear_ranges();
    assert!(owner.cell_value_by_index(1, 20, 4).unwrap().is_none());
    let actual = source.ranges();

    assert_worksheet_window(&source, region, &[], &actual);
    let read_bytes: usize = actual.iter().map(|(_, length)| *length).sum();
    assert!(read_bytes <= region.1 - region.0, "{read_bytes} bytes read");
    let globals_ranges = physical_ranges_for_stream_range(&source, 0, global_end_offset(&stream));
    assert!(!overlaps_any(&actual, &globals_ranges));
    for neighbour in regions.iter().copied().filter(|candidate| {
        *candidate != region && (candidate.1 == region.0 || candidate.0 == region.1)
    }) {
        let neighbour_ranges = physical_ranges_for_stream_range(
            &source,
            neighbour.0 as u64,
            neighbour.1 - neighbour.0,
        );
        assert!(
            !overlaps_any(&actual, &neighbour_ranges),
            "a read reached the sheet at {neighbour:?}"
        );
    }
}

#[test]
fn worksheet_scan_byte_limit_is_a_read_fence() {
    // `max_worksheet_scan_bytes` bounds the reads as well as the framing: no
    // byte at or past `sheet.start + limit` is read. The limit is a record
    // boundary past the first window, so it is reached through clamped fills,
    // and the header that would prove the limit is crossed leaves fewer than
    // four bytes of budget and is not read.
    let bytes = ole_fixture("ConditionalFormattingSamples.xls");
    let stream = workbook_stream(bytes.clone(), "Workbook");
    let source = Arc::new(CountingSource::new(bytes.clone()));
    let probe = SourceBackedWorkbook::from_read_at(source).unwrap();
    let region = selected_sheet_region(&probe, &stream, 1);
    drop(probe);
    let mut limit = 0;
    while limit <= WORKSHEET_FIRST_WINDOW_BYTES {
        let at = region.0 + limit;
        limit += 4 + usize::from(u16::from_le_bytes([stream[at + 2], stream[at + 3]]));
    }
    let at = region.0 + limit;
    let frame_len = 4 + usize::from(u16::from_le_bytes([stream[at + 2], stream[at + 3]]));
    assert!(frame_len > 4, "the record at the limit has no payload");

    let source = Arc::new(CountingSource::new(bytes));
    let limits = SourceBackedLimits::default().with_max_worksheet_scan_bytes(limit as u64);
    let owner = SourceBackedWorkbook::from_read_at_with_options(
        source.clone(),
        SourceBackedOptions::new().limits(limits),
    )
    .unwrap();
    let fence_ranges =
        physical_ranges_for_stream_range(&source, at as u64, region.1 - region.0 - limit);
    source.clear_ranges();
    let result = owner.cell_value_by_index(1, 20, 4);
    let actual = source.ranges();
    assert!(
        matches!(
            result,
            Err(SourceBackedError::ResourceLimit {
                resource: "worksheet scan bytes",
                observed,
                maximum,
            }) if observed == limit as u64 + 4 && maximum == limit as u64
        ),
        "{result:?}"
    );
    assert!(
        !overlaps_any(&actual, &fence_ranges),
        "a read reached the byte fence"
    );
    assert_worksheet_window(&source, region, &[], &actual);
}

#[test]
fn worksheet_byte_limit_below_one_header_reports_the_header_it_does_not_read() {
    // With fewer than four bytes of budget the header cannot be read inside the
    // fence, so the limit is reported against the four bytes it would have
    // taken and the scan issues no read at all.
    let source = Arc::new(CountingSource::new(fixture("Simple.xls")));
    let limits = SourceBackedLimits::default().with_max_worksheet_scan_bytes(2);
    let owner = SourceBackedWorkbook::from_read_at_with_options(
        source.clone(),
        SourceBackedOptions::new().limits(limits),
    )
    .unwrap();
    source.clear_ranges();
    let result = owner.cell_value_by_index(0, 0, 0);
    assert!(
        matches!(
            result,
            Err(SourceBackedError::ResourceLimit {
                resource: "worksheet scan bytes",
                observed: 4,
                maximum: 2,
            })
        ),
        "{result:?}"
    );
    assert_eq!(source.bytes_read(), 0, "the refused header was read");
}

#[test]
fn mini_stream_worksheet_scan_reads_each_byte_at_most_once() {
    // A Workbook stream below the 4,096-byte CFB cutoff lives in the mini
    // stream, so the worksheet fills run through the MiniFAT reader rather than
    // the FAT one.
    let bytes = ole_fixture("SimpleWithColours.xls");
    let stream = workbook_stream(bytes.clone(), "Workbook");
    assert!(stream.len() < 4_096);
    let source = Arc::new(CountingSource::new(bytes.clone()));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let region = selected_sheet_region(&owner, &stream, 0);
    let globals_ranges = physical_ranges_for_stream_range(&source, 0, global_end_offset(&stream));
    source.clear_ranges();
    let value = owner.cell_value_by_index(0, 0, 0).unwrap();
    let actual = source.ranges();

    assert_eq!(
        value,
        Some(CellValue::String("I'm plain".to_string())),
        "the mini-stream fixture's first cell changed"
    );
    assert_worksheet_window(&source, region, &globals_ranges, &actual);
}

#[test]
fn opaque_heavy_worksheet_falls_back_to_exact_fills() {
    // 200 near-maximum opaque records raise the mean framed bytes per record
    // far past the density bound. Their payloads are skipped rather than
    // framed, so a window that reads ahead over them spends bytes without
    // saving reads; above the bound each fill covers only what the current
    // record needs and the scan stays at one four-byte header per record.
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let mut opaque = Vec::new();
    for _ in 0..200 {
        opaque.extend_from_slice(&frame_bytes(0x1234, &[0xA5; 8_224]));
    }
    let modified = insert_before_worksheet_eof(&original, &opaque);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let source = Arc::new(CountingSource::new(bytes.clone()));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let region = selected_sheet_region(&owner, &modified, 0);
    let globals_ranges = physical_ranges_for_stream_range(&source, 0, global_end_offset(&modified));
    source.clear_ranges();
    let value = owner.cell_value_by_index(0, 0, 0).unwrap();
    let actual = source.ranges();

    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    let expected = eager
        .xls_worksheet(0)
        .unwrap()
        .get_cell(0, 0)
        .map(CellTrait::value);
    assert_eq!(value.as_ref(), expected);

    assert!(reads_are_disjoint(&actual), "two reads share a byte");
    let mut allowed =
        physical_ranges_for_stream_range(&source, region.0 as u64, region.1 - region.0);
    allowed.extend_from_slice(&globals_ranges);
    assert!(
        spans_cover(&merged_spans(&allowed), &actual),
        "a read left the selected sheet's validated region"
    );
    // One header per record plus the windows taken before the running mean
    // crossed the bound, which is the ceiling the opaque corpus gate states:
    // today's bytes plus one window.
    let read_bytes: usize = actual.iter().map(|(_, length)| *length).sum();
    let ceiling = 4 * (actual.len() + 1) + WORKSHEET_MAX_WINDOW_BYTES;
    assert!(
        read_bytes <= ceiling,
        "{read_bytes} bytes read, ceiling {ceiling}"
    );
    let exact = actual.iter().filter(|(_, length)| *length == 4).count();
    assert!(
        exact >= 150,
        "only {exact} of {} reads covered one header",
        actual.len()
    );
}

#[test]
fn a_real_worksheet_scan_stays_on_the_windowed_path() {
    // No XLS fixture in `test-data` frames a mean of more than 1 KiB per
    // record, so the density bound never binds on a real workbook and the fills
    // follow the doubling schedule unbroken. This sheet frames 46,843 bytes in
    // 177 records and its region is one contiguous physical run, so each fill is
    // one read and the recorded sizes are the schedule itself.
    let bytes = ole_fixture("ConditionalFormattingSamples.xls");
    let stream = workbook_stream(bytes.clone(), "Workbook");
    let source = Arc::new(CountingSource::new(bytes));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let region = selected_sheet_region(&owner, &stream, 1);
    let (records, framed) = worksheet_frame_totals(&stream, region);
    assert!(
        framed / records < WORKSHEET_DENSE_FRAME_BYTES,
        "{framed} bytes over {records} records is not below the density bound"
    );
    assert_eq!(
        physical_ranges_for_stream_range(&source, region.0 as u64, region.1 - region.0).len(),
        1,
        "the selected sheet is no longer one contiguous physical run"
    );
    source.clear_ranges();
    assert!(owner.cell_value_by_index(1, 20, 4).unwrap().is_none());
    let actual = source.ranges();

    let mut expected = WORKSHEET_FIRST_WINDOW_BYTES;
    for (index, (_, length)) in actual.iter().enumerate() {
        if index + 1 < actual.len() {
            assert_eq!(*length, expected, "fill {index} left the doubling schedule");
        } else {
            assert!(
                *length <= expected,
                "the last fill of {length} bytes exceeds its window"
            );
        }
        expected = (expected * 2).min(WORKSHEET_MAX_WINDOW_BYTES);
    }
    assert_worksheet_window(&source, region, &[], &actual);
}

#[test]
fn worksheet_density_gate_releases_when_the_running_mean_falls() {
    // The density bound is re-evaluated for every fill against the running
    // mean, so it is not a latch: a sheet whose mean rises past the bound and
    // then falls back below it takes exact fills in between and returns to
    // window fills afterwards. Ten near-maximum opaque records raise the mean,
    // and the empty records after them bring it back down.
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let mut mixed = Vec::new();
    for _ in 0..10 {
        mixed.extend_from_slice(&frame_bytes(0x1234, &[0xA5; 8_224]));
    }
    let dense_bytes = mixed.len();
    for _ in 0..120 {
        mixed.extend_from_slice(&frame_bytes(0x1234, &[]));
    }
    let sparse_bytes = mixed.len() - dense_bytes;
    let inserted = worksheet_eof_offset(&original, first_sheet_offset(&original));
    let modified = insert_before_worksheet_eof(&original, &mixed);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    let source = Arc::new(CountingSource::new(bytes.clone()));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let region = selected_sheet_region(&owner, &modified, 0);
    let dense_ranges = physical_ranges_for_stream_range(&source, inserted as u64, dense_bytes);
    let sparse_ranges =
        physical_ranges_for_stream_range(&source, (inserted + dense_bytes) as u64, sparse_bytes);
    let globals_ranges = physical_ranges_for_stream_range(&source, 0, global_end_offset(&modified));
    source.clear_ranges();
    let value = owner.cell_value_by_index(0, 0, 0).unwrap();
    let actual = source.ranges();

    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    let expected = eager
        .xls_worksheet(0)
        .unwrap()
        .get_cell(0, 0)
        .map(CellTrait::value);
    assert_eq!(value.as_ref(), expected);
    let exact = actual
        .iter()
        .filter(|(_, length)| *length == 4)
        .copied()
        .collect::<Vec<_>>();
    assert!(
        begins_inside(&exact, &dense_ranges),
        "no exact fill was taken over the dense run"
    );
    let windowed = actual
        .iter()
        .filter(|(_, length)| *length > 4)
        .copied()
        .collect::<Vec<_>>();
    assert!(
        begins_inside(&windowed, &sparse_ranges),
        "the window never returned after the running mean fell: {actual:?}"
    );
    let mut allowed =
        physical_ranges_for_stream_range(&source, region.0 as u64, region.1 - region.0);
    allowed.extend_from_slice(&globals_ranges);
    assert!(reads_are_disjoint(&actual));
    assert!(spans_cover(&merged_spans(&allowed), &actual));
}

#[test]
fn worksheet_window_reads_the_sheet_slack_but_no_other_region() {
    // A sheet's validated end is the next sheet's start, not its own EOF, so a
    // fill can carry trailing bytes of the selected sheet's own region that a
    // record-at-a-time scan never reached. The clamp is still exact: no byte of
    // another sheet, of the globals, or past the stream is read.
    let bytes = fixture("Simple.xls");
    let stream = workbook_stream(bytes.clone(), "Workbook");
    let source = Arc::new(CountingSource::new(bytes));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let region = selected_sheet_region(&owner, &stream, 2);
    let eof_end = worksheet_eof_offset(&stream, region.0) + 4;
    assert!(
        region.1 - eof_end > WORKSHEET_FIRST_WINDOW_BYTES,
        "the selected sheet has no trailing slack"
    );
    let slack_ranges =
        physical_ranges_for_stream_range(&source, eof_end as u64, region.1 - eof_end);
    let globals_ranges = physical_ranges_for_stream_range(&source, 0, global_end_offset(&stream));
    let earlier = workbook_sheet_regions(&stream)[0];
    let earlier_ranges =
        physical_ranges_for_stream_range(&source, earlier.0 as u64, earlier.1 - earlier.0);
    source.clear_ranges();
    owner.cell_value_by_index(2, 0, 0).unwrap();
    let actual = source.ranges();

    assert!(
        overlaps_any(&actual, &slack_ranges),
        "no fill reached the selected sheet's trailing slack"
    );
    assert!(
        !overlaps_any(&actual, &globals_ranges),
        "a read reached the globals"
    );
    assert!(
        !overlaps_any(&actual, &earlier_ranges),
        "a read reached an unselected sheet"
    );
    assert_worksheet_window(&source, region, &[], &actual);
}

fn append_eager_text_cell(output: &mut String, value: &CellValue) {
    match value {
        CellValue::Empty => {},
        CellValue::Bool(value) => output.push_str(if *value { "TRUE" } else { "FALSE" }),
        CellValue::Int(value) => output.push_str(&value.to_string()),
        CellValue::Float(value) | CellValue::DateTime(value) => {
            output.push_str(&value.to_string());
        },
        CellValue::String(value) | CellValue::Error(value) => output.push_str(value),
        CellValue::Formula {
            formula,
            cached_value,
            ..
        } => match cached_value.as_deref() {
            Some(value) => append_eager_text_cell(output, value),
            None => {
                output.push('=');
                output.push_str(formula);
            },
        },
    }
}

fn eager_text(workbook: &Reader<Cursor<Vec<u8>>>) -> String {
    let mut output = String::new();
    for worksheet_index in 0..workbook.worksheet_count() {
        let worksheet = workbook.worksheet_by_index(worksheet_index).unwrap();
        for row in worksheet.rows() {
            let row = row.unwrap();
            for (column, cell) in row.iter().enumerate() {
                if column != 0 {
                    output.push('\t');
                }
                append_eager_text_cell(&mut output, cell);
            }
            output.push('\n');
        }
    }
    output
}

fn assert_source_text_matches_eager(bytes: Vec<u8>) {
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes.clone()))).unwrap();
    let eager = Reader::new(Cursor::new(bytes)).unwrap();
    assert_eq!(owner.text().unwrap(), eager_text(&eager));
}

#[test]
fn source_text_sink_matches_legacy_text_and_reports_output_limits() {
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(fixture("Simple.xls"))))
            .unwrap();
    let legacy = owner.text().unwrap();
    assert!(legacy.ends_with("\n"));

    let mut output = Vec::new();
    let report = owner
        .write_text_to(&mut output, TextOutputOptions::default())
        .unwrap();
    assert_eq!(output, legacy.strip_suffix("\n").unwrap().as_bytes());
    assert_eq!(report.bytes_written(), output.len() as u64);
    assert!(report.objects_written() > 0);

    let mut limited = Vec::new();
    let error = owner
        .write_text_to(
            &mut limited,
            TextOutputOptions::new("\n", "\n\n", 1, u64::MAX),
        )
        .unwrap_err();
    assert!(matches!(error, TextOutputError::Limit { .. }));
    assert_eq!(error.progress().bytes_written(), limited.len() as u64);
}

#[test]
fn source_text_matches_eager_formula_and_out_of_order_packed_duplicate() {
    assert_source_text_matches_eager(ole_fixture("FormulaSheetRange.xls"));

    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let mut inserted = number_frame(0, 0, 0, 7.0);
    inserted.extend_from_slice(&number_frame(1, 0, 0, 8.0));
    inserted.extend_from_slice(&mul_rk_frame(0, 0, &[99, 101]));
    let modified = insert_before_worksheet_eof(&original, &inserted);
    assert_source_text_matches_eager(cfb_with_streams(&[("Workbook", &modified)]));
}

#[test]
fn source_text_honors_valid_dimensions_and_retained_text_limits() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let mut dimensions = Vec::new();
    dimensions.extend_from_slice(&0_u32.to_le_bytes());
    dimensions.extend_from_slice(&13_u32.to_le_bytes());
    dimensions.extend_from_slice(&0_u16.to_le_bytes());
    dimensions.extend_from_slice(&2_u16.to_le_bytes());
    dimensions.extend_from_slice(&0_u16.to_le_bytes());
    let mut extra = frame_bytes(0x0200, &dimensions);
    extra.extend_from_slice(&number_frame(10, 0, 0, 101.0));
    extra.extend_from_slice(&number_frame(11, 0, 0, 102.0));
    let modified = insert_before_worksheet_eof(&original, &extra);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);
    assert_source_text_matches_eager(bytes.clone());

    let mut legacy_dimensions = Vec::new();
    legacy_dimensions.extend_from_slice(&0_u16.to_le_bytes());
    legacy_dimensions.extend_from_slice(&13_u16.to_le_bytes());
    legacy_dimensions.extend_from_slice(&0_u16.to_le_bytes());
    legacy_dimensions.extend_from_slice(&2_u16.to_le_bytes());
    legacy_dimensions.extend_from_slice(&0_u16.to_le_bytes());
    let modified = insert_before_worksheet_eof(&original, &frame_bytes(0x0200, &legacy_dimensions));
    assert_source_text_matches_eager(cfb_with_streams(&[("Workbook", &modified)]));

    let owner = SourceBackedWorkbook::from_read_at_with_options(
        Arc::new(CountingSource::new(bytes.clone())),
        SourceBackedOptions::new().limits(SourceBackedLimits::default().with_max_text_cells(1)),
    )
    .unwrap();
    assert!(matches!(
        owner.text(),
        Err(SourceBackedError::ResourceLimit {
            resource: "text cells",
            ..
        })
    ));

    let owner = SourceBackedWorkbook::from_read_at_with_options(
        Arc::new(CountingSource::new(bytes)),
        SourceBackedOptions::new().limits(SourceBackedLimits::default().with_max_text_bytes(1)),
    )
    .unwrap();
    assert!(matches!(
        owner.text(),
        Err(SourceBackedError::ResourceLimit {
            resource: "text bytes",
            ..
        })
    ));

    let owner = SourceBackedWorkbook::from_read_at_with_options(
        Arc::new(CountingSource::new(cfb_with_streams(&[(
            "Workbook", &modified,
        )]))),
        SourceBackedOptions::new().limits(SourceBackedLimits::default().with_max_text_bytes(1)),
    )
    .unwrap();
    let mut sink = Vec::new();
    let error = owner
        .write_text_to(
            &mut sink,
            TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
        )
        .expect_err("retained text bytes should reject before output");
    assert!(matches!(
        error,
        TextOutputError::Document {
            source: SourceBackedError::ResourceLimit {
                resource: "text bytes",
                ..
            },
            ..
        }
    ));
    assert!(
        sink.is_empty(),
        "retained payload limit must precede output"
    );
}

#[test]
fn invalid_dimensions_do_not_expand_eager_or_source_projection() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let mut dimensions = vec![0_u8; 14];
    dimensions[4..8].copy_from_slice(&u32::MAX.to_le_bytes());
    dimensions[10..12].copy_from_slice(&1_u16.to_le_bytes());
    let modified = replace_dimensions(&original, &dimensions);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);

    let eager = Package::from_bytes(&bytes).unwrap();
    let eager_text = eager.workbook().text().unwrap();
    assert!(eager_text.len() < 64 * 1024);

    let owner = SourceBackedWorkbook::from_read_at_with_options(
        Arc::new(CountingSource::new(bytes)),
        SourceBackedOptions::new().limits(
            SourceBackedLimits::default()
                .with_max_text_cells(4_096)
                .with_max_text_bytes(64 * 1024),
        ),
    )
    .unwrap();
    let source_text = owner.text().unwrap();
    assert_eq!(source_text, eager_text);
    assert!(source_text.len() < 64 * 1024);
}

#[test]
fn dense_extent_and_tiny_output_limits_refuse_before_text_projection() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let mut dimensions = vec![0_u8; 14];
    dimensions[4..8].copy_from_slice(&65_536_u32.to_le_bytes());
    dimensions[10..12].copy_from_slice(&256_u16.to_le_bytes());
    let bytes = cfb_with_streams(&[("Workbook", &replace_dimensions(&original, &dimensions))]);

    let dense = TextOutputOptions::default().with_sheet_layout(SheetTextLayout::Dense);
    let eager = Package::from_bytes(&bytes).unwrap();
    assert!(matches!(
        eager.workbook().text_with_options(dense),
        Err(TextOutputError::Limit { limit, .. })
            if limit.kind() == TextOutputLimitKind::Cells
    ));
    assert!(matches!(
        eager.workbook().text_with_options(dense.with_max_cells(1)),
        Err(TextOutputError::Limit { limit, .. })
            if limit.kind() == TextOutputLimitKind::Cells
    ));
    // The default automatic layout writes the A1:IV65536 range sparsely.
    let sparse = eager.workbook().text().unwrap();
    assert!(
        sparse.starts_with('\'') && sparse.contains("'!A1\t"),
        "{sparse:?}"
    );
    assert_eq!(
        eager
            .workbook()
            .text_with_options(
                TextOutputOptions::default().with_sheet_layout(SheetTextLayout::Sparse)
            )
            .unwrap(),
        sparse
    );

    let owner = SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes))).unwrap();
    assert!(matches!(
        owner.text_with_options(dense),
        Err(TextOutputError::Document {
            source: SourceBackedError::ResourceLimit {
                resource: "text cells",
                ..
            },
            ..
        })
    ));
    assert_eq!(owner.text().unwrap(), sparse);

    let ordinary = cfb_with_streams(&[("Workbook", &original)]);
    let eager = Package::from_bytes(&ordinary).unwrap();
    let eager_text = eager.workbook().text().unwrap();
    let ordinary_owner =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(ordinary.clone())))
            .unwrap();
    assert_eq!(ordinary_owner.text().unwrap(), eager_text);
    assert!(matches!(
        eager
            .workbook()
            .text_with_options(TextOutputOptions::new("\n", "\n\n", 1, 8)),
        Err(TextOutputError::Limit { limit, .. })
            if limit.kind() == TextOutputLimitKind::OutputBytes
    ));
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(ordinary))).unwrap();
    assert!(matches!(
        owner.text_with_options(TextOutputOptions::new("\n", "\n\n", 1, 8)),
        Err(TextOutputError::Limit { limit, .. })
            if limit.kind() == TextOutputLimitKind::OutputBytes
    ));
}

#[test]
fn text_cell_budget_is_workbook_wide_and_empty_sheets_have_zero_cells() {
    let bytes = two_sheet_package();
    let options = TextOutputOptions::default().with_max_cells(2);
    let eager = Package::from_bytes(&bytes).unwrap();
    let eager_text = eager.workbook().text_with_options(options).unwrap();
    let owner = SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes))).unwrap();
    assert_eq!(owner.text_with_options(options).unwrap(), eager_text);

    let too_small = TextOutputOptions::default()
        .with_max_cells(1)
        .with_sheet_layout(SheetTextLayout::Dense);
    assert!(matches!(
        eager.workbook().text_with_options(too_small),
        Err(TextOutputError::Limit { limit, .. })
            if limit.kind() == TextOutputLimitKind::Cells
    ));
    assert!(matches!(
        owner.text_with_options(too_small),
        Err(TextOutputError::Document {
            source: SourceBackedError::ResourceLimit {
                resource: "text cells",
                ..
            },
            ..
        })
    ));

    let empty = Package::new().unwrap();
    let none = TextOutputOptions::default()
        .with_max_cells(0)
        .with_sheet_layout(SheetTextLayout::Dense);
    assert!(matches!(
        empty.workbook().text_with_options(none),
        Err(TextOutputError::Limit { limit, .. })
            if limit.kind() == TextOutputLimitKind::Cells
    ));
    let empty_source = SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(
        empty.to_bytes().unwrap(),
    )))
    .unwrap();
    assert!(matches!(
        empty_source.text_with_options(none),
        Err(TextOutputError::Document {
            source: SourceBackedError::ResourceLimit {
                resource: "text cells",
                ..
            },
            ..
        })
    ));
}

#[test]
fn repeated_dimensions_and_late_cells_charge_each_extent_growth_once() {
    let mut builder = litchi_xls::Builder::new();
    let sheet = builder.add_worksheet("Growth").unwrap();
    builder.write_number(sheet, 0, 0, 1.0).unwrap();
    let original_package = builder.build().unwrap().to_bytes().unwrap();
    let original = workbook_stream(original_package, "Workbook");
    let mut extra = legacy_dimensions_frame(1, 2);
    extra.extend_from_slice(&number_frame(2, 0, 0, 3.0));
    extra.extend_from_slice(&legacy_dimensions_frame(3, 2));
    let modified = insert_before_worksheet_eof(&original, &extra);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);

    let exact = TextOutputOptions::default().with_max_cells(6);
    let eager = Package::from_bytes(&bytes).unwrap();
    assert!(eager.workbook().text_with_options(exact).is_ok());
    let owner = SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(bytes))).unwrap();
    assert!(owner.text_with_options(exact).is_ok());

    let below = TextOutputOptions::default()
        .with_max_cells(5)
        .with_sheet_layout(SheetTextLayout::Dense);
    assert!(matches!(
        eager.workbook().text_with_options(below),
        Err(TextOutputError::Limit { limit, .. })
            if limit.kind() == TextOutputLimitKind::Cells
    ));
    assert!(matches!(
        owner.text_with_options(below),
        Err(TextOutputError::Document {
            source: SourceBackedError::ResourceLimit {
                resource: "text cells",
                ..
            },
            ..
        })
    ));
}

#[test]
fn source_text_rejects_malformed_recognized_tail_and_bare_string_without_rows() {
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let malformed =
        insert_before_worksheet_eof(&original, &frame_bytes(0x0204, &[0, 0, 0, 0, 1, 0]));
    let mut output = Vec::new();
    let owner = SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(
        cfb_with_streams(&[("Workbook", &malformed)]),
    )))
    .unwrap();
    let error = owner
        .write_text_to(&mut output, TextOutputOptions::default())
        .unwrap_err();
    assert!(matches!(error, TextOutputError::Document { .. }));
    assert!(output.is_empty());
    assert_eq!(error.progress().objects_written(), 0);

    let bare_string = insert_before_worksheet_eof(&original, &frame_bytes(0x0207, &[]));
    let owner = SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(
        cfb_with_streams(&[("Workbook", &bare_string)]),
    )))
    .unwrap();
    let mut output = Vec::new();
    let error = owner
        .write_text_to(&mut output, TextOutputOptions::default())
        .unwrap_err();
    assert!(matches!(
        error,
        TextOutputError::Document {
            source: SourceBackedError::InvalidData(_),
            ..
        }
    ));
    assert!(output.is_empty());
    assert_eq!(error.progress().objects_written(), 0);
}

fn frame_bytes(kind: u16, payload: &[u8]) -> Vec<u8> {
    let mut bytes = Vec::with_capacity(4 + payload.len());
    bytes.extend_from_slice(&kind.to_le_bytes());
    bytes.extend_from_slice(&(u16::try_from(payload.len()).unwrap()).to_le_bytes());
    bytes.extend_from_slice(payload);
    bytes
}

/// Collects every stored cell of one worksheet through the whole-sheet walk.
fn visited_cells(owner: &SourceBackedWorkbook, sheet: usize) -> Vec<(u32, u32, CellValue)> {
    let mut cells = Vec::new();
    owner
        .worksheet_by_index(sheet)
        .unwrap()
        .unwrap()
        .visit_cells(|cell| {
            cells.push((cell.row(), cell.column(), cell.value().clone()));
            Ok(())
        })
        .unwrap();
    cells
}

/// The oracle for the whole-sheet walk: over the bounding rectangle of what the
/// walk reported, every position must agree with an independent selected-cell
/// query, including the positions the walk did **not** report, which must come
/// back absent.
fn assert_walk_matches_queries(bytes: Vec<u8>, sheet: usize, least_cells: usize) {
    let owner = SourceBackedWorkbook::from_read_at(Arc::new(OwnedSource::new(bytes))).unwrap();
    let walked = visited_cells(&owner, sheet);
    assert!(
        walked.len() >= least_cells,
        "the fixture must store at least {least_cells} cells, walked {}",
        walked.len()
    );
    let mut seen = std::collections::HashMap::new();
    for (row, column, value) in &walked {
        // A worksheet may store a position twice; a query reports the last one.
        let _ = seen.insert((*row, *column), value.clone());
    }
    let last_row = walked.iter().map(|(row, _, _)| *row).max().unwrap();
    let last_column = walked.iter().map(|(_, column, _)| *column).max().unwrap();
    assert!(
        last_column <= u32::from(u8::MAX),
        "queries stop at column 255"
    );
    let worksheet = owner.worksheet_by_index(sheet).unwrap().unwrap();
    for row in 0..=last_row {
        for column in 0..=last_column {
            let queried = worksheet.cell(row, column).unwrap().map(|cell| {
                assert_eq!(cell.row(), row);
                assert_eq!(cell.column(), column);
                cell.into_value()
            });
            assert_eq!(
                queried.as_ref(),
                seen.get(&(row, column)),
                "walk and query disagree at ({row}, {column})"
            );
        }
    }
}

#[test]
fn the_whole_sheet_walk_agrees_with_selected_cell_queries() {
    assert_walk_matches_queries(fixture("Simple.xls"), 0, 1);
    // Strings, floats, dates and stored blanks over 24 rows.
    assert_walk_matches_queries(ole_fixture("ConditionalFormattingSamples.xls"), 1, 87);
    // Booleans as well.
    assert_walk_matches_queries(ole_fixture("ConditionalFormattingSamples.xls"), 15, 192);
    // The differential the retained string table needs, and the only fixture
    // pairing that supplies it. The walk shares one resolver and crosses the
    // resolver's threshold, so its 862 shared strings are decoded out of the
    // retained table; each selected-cell query builds a fresh resolver, resolves
    // once and stays on the per-entry path. Eleven of this workbook's entries
    // straddle a `Continue` boundary across its thirteen `SST` records, which is
    // the branch where the slice boundaries the BIFF8 string grammar reads are
    // load-bearing. `ConditionalFormattingSamples.xls` cannot cover it: its
    // string table is a single 4,599-byte `SST` record with no `Continue` at all.
    assert_walk_matches_queries(ole_fixture("WithCustomViews.xls"), 0, 3_325);
}

#[test]
fn the_whole_sheet_walk_reports_a_string_valued_formula_with_its_string_result() {
    // A string-valued FORMULA is the one record where the walk and a selected
    // cell query take different branches: a query holds back only the target,
    // the walk holds back every one. Both must end at the same value.
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let mut formula = Vec::new();
    formula.extend_from_slice(&60_005_u16.to_le_bytes());
    formula.extend_from_slice(&6_u16.to_le_bytes());
    formula.extend_from_slice(&0_u16.to_le_bytes());
    formula.extend_from_slice(&[0, 0, 0, 0, 0, 0, 0xFF, 0xFF]);
    formula.extend_from_slice(&0_u16.to_le_bytes());
    formula.extend_from_slice(&0_u32.to_le_bytes());
    formula.extend_from_slice(&0_u16.to_le_bytes());
    let mut string = Vec::new();
    string.extend_from_slice(&9_u16.to_le_bytes());
    string.push(0);
    string.extend_from_slice(b"abc");
    let continuation = |text: &[u8]| {
        let mut payload = vec![0];
        payload.extend_from_slice(text);
        frame_bytes(0x003C, &payload)
    };
    let mut chain = frame_bytes(0x0006, &formula);
    chain.extend_from_slice(&frame_bytes(0x0207, &string));
    chain.extend_from_slice(&continuation(b"def"));
    chain.extend_from_slice(&continuation(b"ghi"));
    let modified = insert_before_worksheet_eof(&original, &chain);
    let bytes = cfb_with_streams(&[("Workbook", &modified)]);

    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(OwnedSource::new(bytes.clone()))).unwrap();
    let expected = owner.cell_value_by_index(0, 60_005, 6).unwrap();
    assert!(expected.is_some(), "the query must find the formula cell");
    let walked = visited_cells(&owner, 0);
    let found = walked
        .iter()
        .find(|(row, column, _)| *row == 60_005 && *column == 6)
        .map(|(_, _, value)| value.clone());
    assert_eq!(found, expected, "the walk must resolve the STRING result");
    assert_walk_matches_queries(bytes, 0, 2);
}

#[test]
fn the_whole_sheet_walk_reports_shared_strings() {
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(OwnedSource::new(fixture("Simple.xls"))))
            .unwrap();
    let walked = visited_cells(&owner, 0);
    assert!(
        walked
            .iter()
            .any(|(_, _, value)| matches!(value, CellValue::String(_))),
        "the fixture must exercise the shared-string resolve path: {walked:?}"
    );
}

#[test]
fn the_whole_sheet_walk_costs_one_scan_not_one_per_cell() {
    let source = Arc::new(CountingSource::new(ole_fixture("WithCustomViews.xls")));
    // Compare the visitor with the uncached query scan. Retained-index query
    // savings are exercised separately in xls_query_index_cache.
    let limits = SourceBackedLimits::default().with_max_query_index_bytes(0);
    let owner = SourceBackedWorkbook::from_read_at_with_options(
        source.clone(),
        SourceBackedOptions::new().limits(limits),
    )
    .unwrap();
    let worksheet = owner.worksheet_by_index(0).unwrap().unwrap();

    // One selected-cell query: the whole-substream scan every query pays for,
    // plus the one shared string it resolves.
    source.clear_ranges();
    source.clear_version_calls();
    let _ = worksheet.cell(0, 0).unwrap();
    let query_reads = source.ranges().len();
    let query_bytes = source.bytes_read();
    assert!(query_reads > 0, "a query must reach the source");

    // The whole-sheet walk over the same worksheet.
    source.clear_ranges();
    source.clear_version_calls();
    let mut cells = Vec::new();
    worksheet
        .visit_cells(|cell| {
            cells.push((cell.row(), cell.column()));
            Ok(())
        })
        .unwrap();
    let walk_reads = source.ranges().len();
    let walk_bytes = source.bytes_read();
    let walk_versions = source.version_calls();
    assert!(
        cells.len() > 3_000,
        "the fixture must store many cells, got {}",
        cells.len()
    );

    // Reading a bounded sample of the same cells one at a time repeats the
    // whole substream scan once per cell, so its cost is linear in the sample
    // while the walk's is not.
    const SAMPLE: usize = 256;
    let per_cell = |take: usize| {
        source.clear_ranges();
        source.clear_version_calls();
        for (row, column) in cells.iter().take(take) {
            let _ = worksheet.cell(*row, *column).unwrap();
        }
        (
            source.ranges().len(),
            source.bytes_read(),
            source.version_calls(),
        )
    };
    let (half_reads, half_bytes, _) = per_cell(SAMPLE / 2);
    let (sample_reads, sample_bytes, sample_versions) = per_cell(SAMPLE);

    // Linear in the number of cells queried, to within the shared strings the
    // second half happens to resolve.
    assert!(
        sample_reads >= half_reads * 2 - SAMPLE / 2 && sample_reads <= half_reads * 2 + SAMPLE / 2,
        "per-cell reads must be linear: {half_reads} for {} cells, {sample_reads} for {SAMPLE}",
        SAMPLE / 2
    );
    assert!(
        sample_bytes >= half_bytes * 2 - half_bytes / 8,
        "per-cell bytes must be linear: {half_bytes} then {sample_bytes}"
    );

    // The walk covers every one of the fixture's cells for less I/O than
    // querying 256 of them one at a time.
    assert!(
        walk_reads < sample_reads,
        "walk {walk_reads} reads for {} cells must beat {sample_reads} reads for {SAMPLE}",
        cells.len()
    );
    assert!(
        walk_bytes < sample_bytes,
        "walk {walk_bytes} bytes for {} cells must beat {sample_bytes} bytes for {SAMPLE}",
        cells.len()
    );
    // Freshness observations are dominated by the per-string resolve's three
    // fences, which the walk pays once per string and the per-cell path pays
    // once per query as well, so the walk wins there only once enough cells are
    // wanted. Compare against the per-cell path scaled to the whole sheet
    // rather than to the 256-cell sample.
    let projected = sample_versions.saturating_mul(cells.len() as u64) / SAMPLE as u64;
    assert!(
        walk_versions * 4 < projected,
        "walk {walk_versions} observations must be far below the {projected} a per-cell \
         reading of all {} cells projects from {sample_versions} for {SAMPLE}",
        cells.len()
    );
    // The walk's worksheet scan itself is a single pass: its byte total is one
    // scan's worth plus the shared-string resolves the cells require, never a
    // multiple of the substream.
    assert!(
        walk_bytes < query_bytes.saturating_mul(SAMPLE),
        "walk {walk_bytes} bytes must stay far below {SAMPLE} scans"
    );
}

#[test]
fn the_whole_sheet_walk_refuses_what_a_selected_cell_query_refuses() {
    // A synthetic defect: a `Number` record whose payload is too short.
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let malformed =
        insert_before_worksheet_eof(&original, &frame_bytes(0x0203, &[0, 0, 0, 0, 1, 0]));
    let owner = SourceBackedWorkbook::from_read_at(Arc::new(OwnedSource::new(cfb_with_streams(
        &[("Workbook", &malformed)],
    ))))
    .unwrap();
    let worksheet = owner.worksheet_by_index(0).unwrap().unwrap();
    assert_eq!(
        worksheet.cell(0, 0).unwrap_err().to_string(),
        worksheet
            .visit_cells(|_cell| Ok(()))
            .unwrap_err()
            .to_string(),
        "the walk must carry the query's error identity"
    );

    // Three worksheets of the flagship fixture set `fShrFmla` on formulas
    // that carry their own tokens. The stale flag is ignored (they were
    // once refused), so the walk and a cell query both read every sheet.
    let owner = SourceBackedWorkbook::from_read_at(Arc::new(OwnedSource::new(ole_fixture(
        "ConditionalFormattingSamples.xls",
    ))))
    .unwrap();
    for sheet in [6_usize, 7, 13] {
        let worksheet = owner.worksheet_by_index(sheet).unwrap().unwrap();
        let mut cells = 0_usize;
        worksheet
            .visit_cells(|_cell| {
                cells += 1;
                Ok(())
            })
            .unwrap();
        assert!(cells > 0, "sheet {sheet} has cells");
        worksheet.cell(0, 0).unwrap();
    }
}

#[test]
fn the_whole_sheet_walk_returns_a_visitor_error_unchanged() {
    let owner = SourceBackedWorkbook::from_read_at(Arc::new(OwnedSource::new(ole_fixture(
        "WithCustomViews.xls",
    ))))
    .unwrap();
    let worksheet = owner.worksheet_by_index(0).unwrap().unwrap();
    let mut seen = 0_usize;
    let error = worksheet
        .visit_cells(|_cell| {
            seen += 1;
            Err(SourceBackedError::Allocation {
                resource: "test sink",
                requested: 7,
            })
        })
        .unwrap_err();
    assert_eq!(seen, 1, "the scan stops at the first visitor error");
    assert!(matches!(
        error,
        SourceBackedError::Allocation {
            resource: "test sink",
            requested: 7,
        }
    ));
}

#[test]
fn the_whole_sheet_walk_observes_a_source_change() {
    let source = Arc::new(CountingSource::new(fixture("Simple.xls")));
    let owner = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let worksheet = owner.worksheet_by_index(0).unwrap().unwrap();
    source.bump();
    let error = worksheet.visit_cells(|_cell| Ok(())).unwrap_err();
    assert!(
        matches!(error, SourceBackedError::SourceChanged { .. }),
        "expected SourceChanged, got {error:?}"
    );
}

#[test]
fn the_whole_sheet_walk_honours_cancellation() {
    let owner =
        SourceBackedWorkbook::from_read_at(Arc::new(OwnedSource::new(fixture("Simple.xls"))))
            .unwrap();
    let worksheet = owner.worksheet_by_index(0).unwrap().unwrap();
    let (cancellation, execution) = execution_pair();
    cancellation.cancel();
    let error = worksheet
        .visit_cells_with_execution(&execution, |_cell| Ok(()))
        .unwrap_err();
    assert!(
        matches!(
            error,
            SourceBackedError::Execution(ExecutionError::Cancelled)
        ),
        "expected cancellation, got {error:?}"
    );
}

/// A selected-cell query validates the records it is *not* looking for
/// through the measure-only path, so the refusal a malformed non-target
/// record produces has to be the one the materializing parse produced,
/// at the same position in the scan.
#[test]
fn a_query_refuses_a_malformed_record_it_is_not_looking_for() {
    // A `Number` record whose payload is six bytes instead of fourteen, at a
    // position no query below asks for.
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let malformed =
        insert_before_worksheet_eof(&original, &frame_bytes(0x0203, &[10, 0, 3, 0, 0, 0]));
    let owner = SourceBackedWorkbook::from_read_at(Arc::new(OwnedSource::new(cfb_with_streams(
        &[("Workbook", &malformed)],
    ))))
    .unwrap();
    let worksheet = owner.worksheet_by_index(0).unwrap().unwrap();

    let walk = worksheet
        .visit_cells(|_cell| Ok(()))
        .unwrap_err()
        .to_string();
    // (0, 0) is a stored cell and (40, 7) is not; neither is the defect, so
    // both reach it only through the measure-only path.
    for (row, column) in [(0_u32, 0_u32), (40, 7)] {
        assert_eq!(
            worksheet.cell(row, column).unwrap_err().to_string(),
            walk,
            "a query for ({row}, {column}) must carry the walk's error identity"
        );
    }
    assert!(
        walk.contains("Invalid length"),
        "unexpected refusal: {walk}"
    );
}

/// The source-backed open takes its leniency policy through
/// [`SourceBackedOptions`] exactly the way the eager open takes it through
/// `OpenOptions`, and its formatting repairs land in the owner's tolerance
/// report.
#[test]
fn an_open_with_options_threads_leniency_into_the_source_backed_open() {
    // `SharedFormulaTest.xls` carries an XFCRC count disagreement, the same
    // fixture `xls_leniency.rs` opens through the eager reader; the
    // source-backed globals parse runs the same `Formatting` codec. The
    // repair applies by default too.
    let bytes = fixture("SharedFormulaTest.xls");
    let default = SourceBackedWorkbook::from_read_at(Arc::new(OwnedSource::new(bytes.clone())))
        .expect("the default policy repairs the XFCRC count");
    assert!(
        default
            .tolerance_report()
            .count(FormattingDefect::ExtendedFormatCountMismatch)
            > 0
    );

    let owner = SourceBackedWorkbook::from_read_at_with_options(
        Arc::new(OwnedSource::new(bytes)),
        SourceBackedOptions::new().leniency(Leniency::TolerateFormattingDefects),
    )
    .expect("a lenient source-backed open repairs the defect");
    let report = owner.tolerance_report();
    assert_eq!(report.unrecorded(), 0);
    assert!(!report.is_clean());
    assert_eq!(
        report.count(FormattingDefect::ExtendedFormatCountMismatch),
        report.defects().len(),
        "the fixture isolates the XFCRC defect class"
    );
    assert_eq!(
        report.defects()[0].defect(),
        Defect::Formatting(FormattingDefect::ExtendedFormatCountMismatch)
    );

    let eager = owner
        .materialize_eager()
        .expect("materialization retains leniency");
    assert!(!eager.tolerance_report().is_clean());
    assert!(
        eager
            .tolerance_report()
            .count(FormattingDefect::ExtendedFormatCountMismatch)
            > 0
    );

    // Default options agree with the default constructors on a conforming
    // workbook, and the report is reachable and clean.
    let owner = SourceBackedWorkbook::from_read_at_with_options(
        Arc::new(OwnedSource::new(fixture("Simple.xls"))),
        SourceBackedOptions::default(),
    )
    .unwrap();
    assert!(owner.tolerance_report().is_clean());
}

/// The XF index of every record is checked whether or not the sink keeps the
/// record, so a cell that names a reserved style-XF slot is repaired the way
/// Excel repairs it — the cell falls back to the default cell XF, which never
/// touches its value — and the substitution is recorded wherever the record
/// sits on the sheet.
#[test]
fn a_query_repairs_a_bad_cell_format_it_is_not_looking_for() {
    // A structurally valid `Blank` at (10, 3) naming XF slot 1, which is
    // reserved for style formats.
    let original = workbook_stream(fixture("Simple.xls"), "Workbook");
    let malformed =
        insert_before_worksheet_eof(&original, &frame_bytes(0x0201, &[10, 0, 3, 0, 1, 0]));
    let owner = SourceBackedWorkbook::from_read_at(Arc::new(OwnedSource::new(cfb_with_streams(
        &[("Workbook", &malformed)],
    ))))
    .unwrap();
    let worksheet = owner.worksheet_by_index(0).unwrap().unwrap();

    // Nothing refuses anymore: the walk visits the repaired record as the
    // empty cell it is, and selected-cell queries answer normally.
    let cells = visited_cells(&owner, 0);
    assert!(
        cells.iter().any(|(row, column, value)| {
            *row == 10 && *column == 3 && *value == CellValue::Empty
        }),
        "the repaired Blank must be visited: {cells:?}"
    );
    let report = owner.tolerance_report();
    assert_eq!(report.unrecorded(), 0);
    assert_eq!(report.total(), 1, "one scan, one repair: {report:?}");
    let entry = report.defects()[0];
    assert_eq!(
        entry.defect(),
        Defect::CellFormat(CellFormatDefect::XfReference)
    );
    assert_eq!(entry.ordinal(), 10, "the record's row");
    assert_eq!(entry.observed(), 1, "the reserved slot the file named");
    assert_eq!(entry.record_type(), None);

    assert_eq!(
        worksheet
            .cell(10, 3)
            .unwrap()
            .map(SourceBackedCell::into_value),
        Some(CellValue::Empty)
    );
    assert!(worksheet.cell(0, 0).unwrap().is_some());
    assert!(worksheet.cell(40, 7).unwrap().is_none());
}

/// The scan decides whether to materialize a record from the `rw`/`col` header
/// it peeks out of the payload. If that peek named the wrong bytes, queries
/// would miss cells the walk reports, or materialize the wrong one.
#[test]
fn every_cell_the_walk_reports_is_still_found_by_a_query() {
    for (bytes, sheet) in [
        (ole_fixture("WithCustomViews.xls"), 0_usize),
        (fixture("54016.xls"), 0),
        (ole_fixture("HyperlinksOnManySheets.xls"), 1),
    ] {
        let owner = SourceBackedWorkbook::from_read_at(Arc::new(OwnedSource::new(bytes))).unwrap();
        let cells = visited_cells(&owner, sheet);
        assert!(!cells.is_empty(), "fixture reports no cells");
        let mut checked = 0_usize;
        // Sampled across the sheet rather than exhaustively: each query is a
        // complete validated scan of the substream.
        let stride = cells.len().div_ceil(48).max(1);
        for (row, column, value) in cells.iter().step_by(stride) {
            let queried = owner.cell_value_by_index(sheet, *row, *column).unwrap();
            assert_eq!(
                queried.as_ref(),
                Some(value),
                "query ({row}, {column}) disagrees with the walk"
            );
            checked += 1;
        }
        assert!(checked >= 3, "too few positions checked: {checked}");
    }
}

/// An `XLUnicodeString` ([MS-XLS] 2.5.294) of Latin-1 characters.
fn counted_latin1(output: &mut Vec<u8>, value: &str) {
    output.extend_from_slice(&u16::try_from(value.len()).unwrap().to_le_bytes());
    output.push(0);
    output.extend_from_slice(value.as_bytes());
}

/// A `SupBook` ([MS-XLS] 2.4.271) frame naming an external workbook and its
/// sheets.
fn external_supbook_frame(sheets: &[String]) -> Vec<u8> {
    let mut payload = u16::try_from(sheets.len()).unwrap().to_le_bytes().to_vec();
    counted_latin1(&mut payload, "book.xls");
    for sheet in sheets {
        counted_latin1(&mut payload, sheet);
    }
    frame_bytes(0x01AE, &payload)
}

/// An `ExternName` ([MS-XLS] 2.4.105) frame of an external defined name
/// whose formula is one `PtgErr` (`#REF!`).
fn external_name_frame(name: &str) -> Vec<u8> {
    let mut payload = vec![0; 6];
    payload.push(u8::try_from(name.len()).unwrap());
    payload.push(0);
    payload.extend_from_slice(name.as_bytes());
    payload.extend_from_slice(&2_u16.to_le_bytes());
    payload.extend_from_slice(&[0x1C, 0x23]);
    frame_bytes(0x0023, &payload)
}

/// An `XCT` ([MS-XLS] 2.4.352) frame announcing `rows` `CRN` records for the
/// first sheet of the last `SupBook`, then those `CRN` ([MS-XLS] 2.4.65)
/// frames of `columns` blank values each.
fn cached_rows_frames(rows: u16, columns: u16) -> Vec<u8> {
    let mut xct = rows.to_le_bytes().to_vec();
    xct.extend_from_slice(&0_u16.to_le_bytes());
    let mut frames = frame_bytes(0x0059, &xct);
    for row in 0..rows {
        let mut crn = vec![u8::try_from(columns - 1).unwrap(), 0];
        crn.extend_from_slice(&row.to_le_bytes());
        crn.extend(std::iter::repeat_n(0, usize::from(columns) * 9));
        frames.extend(frame_bytes(0x005A, &crn));
    }
    frames
}

/// A `SupBook` ([MS-XLS] 2.4.271) frame of a DDE link: no sheets, and a
/// virtual path naming the server and topic.
fn dde_supbook_frame() -> Vec<u8> {
    let mut payload = 0_u16.to_le_bytes().to_vec();
    counted_latin1(&mut payload, "Server\u{3}Topic");
    frame_bytes(0x01AE, &payload)
}

/// An `ExternName` ([MS-XLS] 2.4.105) frame of a DDE item whose cached value
/// matrix declares `columns` by `rows` values and carries the first
/// `present` of them, all blank.
fn dde_name_frame(columns: u8, rows: u16, present: usize) -> Vec<u8> {
    let mut payload = vec![0; 6];
    payload.extend_from_slice(&[4, 0]);
    payload.extend_from_slice(b"Item");
    payload.push(columns - 1);
    payload.extend_from_slice(&(rows - 1).to_le_bytes());
    payload.extend(std::iter::repeat_n(0, present * 9));
    frame_bytes(0x0023, &payload)
}

/// A `Continue` frame of `values` blank DDE matrix values.
fn dde_continue_frame(values: usize) -> Vec<u8> {
    frame_bytes(0x003C, &vec![0; values * 9])
}

/// A two-sheet workbook whose globals carry `external_links` before EOF.
fn workbook_with_external_links(external_links: &[u8]) -> Vec<u8> {
    let stream = workbook_stream(two_sheet_package(), "Workbook");
    let stream = insert_before_global_eof(&stream, external_links);
    cfb_with_streams(&[("Workbook", &stream)])
}

/// The external-link bound an open refused, or `None` when it opened.
type LimitOutcome = Option<(litchi_xls::ExternalLinkLimitKind, u64, u64)>;

fn external_link_limit(error: &litchi_xls::Error) -> LimitOutcome {
    match error {
        litchi_xls::Error::Limit {
            kind: litchi_xls::LimitKind::ExternalLink(kind),
            observed,
            maximum,
        } => Some((*kind, *observed, *maximum)),
        other => panic!("not an external-link limit: {other:?}"),
    }
}

/// Open `bytes` eagerly and source-backed under `limits` and return both
/// outcomes.
fn open_both_ways(
    bytes: &[u8],
    limits: litchi_xls::ExternalLinkLimits,
) -> (LimitOutcome, LimitOutcome) {
    let eager = match Reader::new_with_options(
        Cursor::new(bytes.to_vec()),
        litchi_xls::OpenOptions::new().external_link_limits(limits),
    ) {
        Ok(_) => None,
        Err(error) => external_link_limit(&error),
    };
    let source = match SourceBackedWorkbook::from_read_at_with_options(
        Arc::new(OwnedSource::new(bytes.to_vec())),
        SourceBackedOptions::new().external_link_limits(limits),
    ) {
        Ok(_) => None,
        Err(SourceBackedError::Parse(error)) => external_link_limit(&error),
        Err(other) => panic!("not an external-link limit: {other:?}"),
    };
    (eager, source)
}

#[test]
fn source_backed_open_enforces_the_external_link_limits_of_an_eager_open() {
    use litchi_xls::{ExternalLinkLimitKind as Kind, ExternalLinkLimits as Limits};

    let sheets = |count: usize| {
        (0..count)
            .map(|index| format!("S{index}"))
            .collect::<Vec<_>>()
    };
    let one_book = external_supbook_frame(&sheets(1));
    let name_bytes = external_name_frame("Name0").len() - 4;
    let cases: Vec<(Kind, Vec<u8>, Limits, Limits, u64)> = vec![
        // Default bound 256 sheets of one linked workbook, raised to 257.
        (
            Kind::ExternalSheets,
            external_supbook_frame(&sheets(257)),
            Limits::new(),
            Limits::new().with_max_external_sheets(257).unwrap(),
            257,
        ),
        (
            Kind::SupportingBooks,
            [one_book.clone(), one_book.clone(), one_book.clone()].concat(),
            Limits::new().with_max_supporting_books(2).unwrap(),
            Limits::new(),
            3,
        ),
        (
            Kind::CachedCells,
            [one_book.clone(), cached_rows_frames(3, 4)].concat(),
            Limits::new().with_max_cached_cells(8).unwrap(),
            Limits::new(),
            12,
        ),
        (
            Kind::ExternalNames,
            [
                one_book.clone(),
                external_name_frame("Name0"),
                external_name_frame("Name1"),
                external_name_frame("Name2"),
            ]
            .concat(),
            Limits::new().with_max_external_names(2).unwrap(),
            Limits::new(),
            3,
        ),
        (
            Kind::ExternalNameBytes,
            [
                one_book.clone(),
                external_name_frame("Name0"),
                external_name_frame("Name1"),
            ]
            .concat(),
            Limits::new()
                .with_max_external_name_bytes(name_bytes + 1)
                .unwrap(),
            Limits::new(),
            2 * name_bytes as u64,
        ),
        // A 2 by 2 matrix holds four values.
        (
            Kind::DdeOleValues,
            [dde_supbook_frame(), dde_name_frame(2, 2, 4)].concat(),
            Limits::new().with_max_dde_ole_values(3).unwrap(),
            Limits::new(),
            4,
        ),
        // The name's own payload fits; the Continue carrying the rest of its
        // matrix does not.
        (
            Kind::ExternalNameBytes,
            [
                dde_supbook_frame(),
                dde_name_frame(2, 2, 1),
                dde_continue_frame(3),
            ]
            .concat(),
            Limits::new()
                .with_max_external_name_bytes(dde_name_frame(2, 2, 1).len() - 4)
                .unwrap(),
            Limits::new(),
            (dde_name_frame(2, 2, 1).len() - 4 + 27) as u64,
        ),
    ];
    for (kind, frames, refusing, admitting, observed) in cases {
        let bytes = workbook_with_external_links(&frames);
        let refused = Some((kind, observed, refusing.get(kind) as u64));
        assert_eq!(
            open_both_ways(&bytes, refusing),
            (refused, refused),
            "{kind:?}"
        );
        assert_eq!(open_both_ways(&bytes, admitting), (None, None), "{kind:?}");
    }
}

#[test]
fn source_backed_open_reaches_the_bound_of_a_cache_it_does_not_keep() {
    // 256 rows of 256 cached values reach the default 65,536 cells; the 257th
    // row exceeds it. The source-backed scan counts every row it drops.
    let frames = [
        external_supbook_frame(&["S".to_owned()]),
        cached_rows_frames(257, 256),
    ]
    .concat();
    let bytes = workbook_with_external_links(&frames);
    let refused = Some((
        litchi_xls::ExternalLinkLimitKind::CachedCells,
        257 * 256,
        65_536,
    ));
    assert_eq!(
        open_both_ways(&bytes, litchi_xls::ExternalLinkLimits::new()),
        (refused, refused)
    );
    let raised = litchi_xls::ExternalLinkLimits::new()
        .with_max_cached_cells(257 * 256)
        .unwrap();
    assert_eq!(open_both_ways(&bytes, raised), (None, None));
}

#[test]
fn a_malformed_external_link_record_ends_the_source_backed_scan_quietly() {
    // A CRN without its XCT is malformed; the SupBook after it would exceed
    // the default sheet bound. The eager open reports the malformed record.
    // The source-backed open does not build the external links, so it opens
    // without reaching the bound, and loading the eager workbook later
    // reports the same malformed record.
    let sheets = (0..257)
        .map(|index| format!("S{index}"))
        .collect::<Vec<_>>();
    let mut crn = vec![0, 0, 0, 0];
    crn.extend_from_slice(&[0; 9]);
    let frames = [
        external_supbook_frame(&["S".to_owned()]),
        frame_bytes(0x005A, &crn),
        external_supbook_frame(&sheets),
    ]
    .concat();
    let bytes = workbook_with_external_links(&frames);
    let malformed = |error: &litchi_xls::Error| {
        matches!(
            error,
            litchi_xls::Error::InvalidRecord {
                record_type: 0x005A,
                ..
            }
        )
    };
    let eager = Reader::new(Cursor::new(bytes.clone())).err().unwrap();
    assert!(malformed(&eager), "{eager:?}");
    let workbook = SourceBackedWorkbook::from_read_at(Arc::new(OwnedSource::new(bytes))).unwrap();
    match workbook.materialize_eager().err().unwrap() {
        SourceBackedError::Parse(error) => assert!(malformed(&error), "{error:?}"),
        other => panic!("{other:?}"),
    }
}
