//! Record-level views of a BIFF8 Workbook stream for the worksheet-feature
//! editor.
//!
//! The editor never decodes cells. It splits the workbook globals and one
//! worksheet substream into raw records (an embedded chart substream is one
//! opaque unit), finds where each feature lives by its record type, and
//! splices whole records. A splice keeps every other byte and repairs the
//! absolute stream offsets that move with it:
//!
//! * `BoundSheet8.lbPlyPos` of every later substream (`[MS-XLS]` 2.4.28);
//! * every `Index` offset (`ibXF` and each `rgibRw`, 2.4.144) at or after the
//!   splice, in the edited worksheet and in every later one;
//! * the `ExtSST` bucket offsets (2.4.107) when a globals splice precedes the
//!   shared-string table.
//!
//! `DBCell` offsets are relative to their own record and never move.

use crate::{Error, Result};
use litchi_core::edit::RefusalKind;

pub(super) const BOF: u16 = 0x0809;
pub(super) const EOF: u16 = 0x000a;
pub(super) const CONTINUE: u16 = 0x003c;
pub(super) const BOUND_SHEET: u16 = 0x0085;
pub(super) const INDEX: u16 = 0x020b;
pub(super) const DIMENSIONS: u16 = 0x0200;
pub(super) const SST: u16 = 0x00fc;
pub(super) const EXT_SST: u16 = 0x00ff;
pub(super) const FILE_PASS: u16 = 0x002f;
pub(super) const MSO_DRAWING_GROUP: u16 = 0x00eb;
pub(super) const MSO_DRAWING: u16 = 0x00ec;
pub(super) const MSO_DRAWING_SELECTION: u16 = 0x00ed;
pub(super) const OBJ: u16 = 0x005d;
pub(super) const TXO: u16 = 0x01b6;
pub(super) const NOTE: u16 = 0x001c;
pub(super) const HLINK: u16 = 0x01b8;
pub(super) const HLINK_TOOLTIP: u16 = 0x0800;
pub(super) const COND_FMT: u16 = 0x01b0;
pub(super) const CF: u16 = 0x01b1;
pub(super) const COND_FMT12: u16 = 0x0879;
pub(super) const CF12: u16 = 0x087a;
pub(super) const CF_EX: u16 = 0x087b;
pub(super) const DVAL: u16 = 0x01b2;
pub(super) const DV: u16 = 0x01be;
pub(super) const AUTO_FILTER_INFO: u16 = 0x009d;
pub(super) const AUTO_FILTER: u16 = 0x009e;
pub(super) const AUTO_FILTER12: u16 = 0x087e;
pub(super) const CONTINUE_FRT12: u16 = 0x087f;
pub(super) const FILTER_MODE: u16 = 0x009b;
pub(super) const HORIZONTAL_PAGE_BREAKS: u16 = 0x001b;
pub(super) const VERTICAL_PAGE_BREAKS: u16 = 0x001a;
pub(super) const WS_BOOL: u16 = 0x0081;
pub(super) const SYNC: u16 = 0x0097;
pub(super) const LPR: u16 = 0x0098;
pub(super) const WINDOW2: u16 = 0x023e;
pub(super) const LBL: u16 = 0x0018;
pub(super) const EXTERN_SHEET: u16 = 0x0017;
pub(super) const SUP_BOOK: u16 = 0x01ae;
const PANE: u16 = 0x0041;
const SCL: u16 = 0x00a0;
const PROTECT: u16 = 0x0012;
pub(super) const PALETTE: u16 = 0x0092;

/// The record types of a worksheet's cell table (`CELLTABLE`, 2.1.7.20.5).
const CELL_TABLE: [u16; 14] = [
    0x0208, // Row
    0x00d7, // DBCell
    0x0203, // Number
    0x027e, // RK
    0x00bd, // MulRk
    0x00be, // MulBlank
    0x0201, // Blank
    0x0205, // BoolErr
    0x00fd, // LabelSst
    0x0204, // Label
    0x00d6, // RString
    0x0006, // Formula
    0x0207, // String
    0x04bc, // ShrFmla
];
const ARRAY: u16 = 0x0221;
const TABLE: u16 = 0x0236;

/// The position of a record type after the cell table in the worksheet
/// substream grammar (`[MS-XLS]` 2.1.7.20.5); unknown types have none.
const fn rank(kind: u16) -> Option<u8> {
    Some(match kind {
        MSO_DRAWING | OBJ | TXO | MSO_DRAWING_SELECTION | 0x00e9 => 1,
        0x0866 => 2, // HFPicture
        NOTE => 3,
        0x00b0..=0x00b6 | 0x00c5 | 0x00c6 | 0x00f1 | 0x0100 | 0x0802 => 4, // PIVOTVIEW
        0x0050..=0x0052 | 0x01b5 => 5,                                     // DCON
        WINDOW2 | 0x088b | 0x00a0 | 0x0041 | 0x001d => 6,                  // WINDOW
        0x01aa | 0x01ab => 7,                                              // CUSTOMVIEW
        0x0090 => 8,                                                       // Sort
        0x0099 => 9,                                                       // DxGCol
        0x00e5 => 10,                                                      // MergeCells
        0x015f => 11,                                                      // LRng
        0x01ad | 0x0803..=0x0807 => 12,                                    // QUERYTABLE
        0x00ef => 13,                                                      // PhoneticInfo
        COND_FMT | CF | COND_FMT12 | CF12 | CF_EX => 14,
        HLINK | HLINK_TOOLTIP => 15,
        DVAL | DV => 16,
        0x01ba => 17,          // CodeName
        0x0801 => 18,          // WebPub
        0x086c => 19,          // CellWatch
        0x0862 => 20,          // SheetExt
        0x0867 | 0x0868 => 21, // FEAT
        0x0871 | 0x0872 | 0x0877 | 0x0878 | AUTO_FILTER12 | CONTINUE_FRT12 => 22,
        EOF => 99,
        _ => return None,
    })
}

/// One raw record: its type and its absolute byte range in the stream.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct Raw {
    pub(super) kind: u16,
    pub(super) start: usize,
    pub(super) end: usize,
}

impl Raw {
    pub(super) fn payload<'s>(&self, stream: &'s [u8]) -> &'s [u8] {
        stream.get(self.start + 4..self.end).unwrap_or(&[])
    }

    pub(super) fn bytes<'s>(&self, stream: &'s [u8]) -> &'s [u8] {
        stream.get(self.start..self.end).unwrap_or(&[])
    }
}

fn header(stream: &[u8], at: usize) -> Result<(u16, usize)> {
    let bytes = stream
        .get(at..at + 4)
        .ok_or_else(|| Error::InvalidData("BIFF record header is truncated".into()))?;
    let kind = u16::from_le_bytes([bytes[0], bytes[1]]);
    let length = usize::from(u16::from_le_bytes([bytes[2], bytes[3]]));
    let end = at + 4 + length;
    if end > stream.len() {
        return Err(Error::InvalidData(
            "BIFF record payload is truncated".into(),
        ));
    }
    Ok((kind, end))
}

/// The records of one substream that starts with `BOF` at `start`, up to and
/// including its own `EOF`. An embedded substream (`BOF`…`EOF`, an embedded
/// chart after its drawing object) is one raw unit of kind `BOF`.
pub(super) fn substream(stream: &[u8], start: usize) -> Result<Vec<Raw>> {
    walk_substream(stream, start, None)
}

/// Validate a chart tab's extent independently of its worksheet neighbors.
/// Its cached series data must never participate in worksheet cell lookup.
pub(super) fn chart_sheet_end(stream: &[u8], start: usize) -> Result<usize> {
    // A chart sheet may own embedded charts. Validate the inner boundaries
    // even for edits which reuse existing fonts and skip the font scan.
    let invalid = || {
        Error::refused(
            RefusalKind::UnsupportedContent,
            "edit sheet features",
            "invalid BIFF8 chart sheet boundaries",
        )
    };
    let mut depth = 0;
    let mut at = start;
    loop {
        let (kind, end) = header(stream, at).map_err(|_| invalid())?;
        let payload = &stream[at + 4..end];
        match kind {
            BOF if depth < 2
                && payload.len() == 16
                && u16_at(payload, 0) == 0x0600
                && u16_at(payload, 2) == 0x0020 =>
            {
                depth += 1
            },
            EOF if depth > 0 && payload.is_empty() => {
                depth -= 1;
                if depth == 0 {
                    return Ok(end);
                }
            },
            BOF | EOF => return Err(invalid()),
            _ if depth == 0 => return Err(invalid()),
            _ => {},
        }
        at = end;
    }
}

/// The drawing projection only examines a block starting at MSODRAWING.
/// Validate the complete framing without retaining the cell table. Leave
/// missing Dimensions and any drawing to the normal worksheet parser.
pub(super) fn has_no_drawings(stream: &[u8], start: usize) -> Result<bool> {
    let mut at = begin(stream, start)?;
    let mut dimensions = false;
    let mut drawing = false;
    loop {
        let (kind, end) = header(stream, at)?;
        match kind {
            DIMENSIONS => dimensions = true,
            MSO_DRAWING => drawing = true,
            EOF => return Ok(dimensions && !drawing),
            BOF => {
                at = embedded_end(stream, end)?;
                continue;
            },
            _ => {},
        }
        at = end;
    }
}

fn begin(stream: &[u8], start: usize) -> Result<usize> {
    let (kind, end) = header(stream, start)?;
    if kind != BOF {
        return Err(Error::InvalidData(
            "a substream does not start with BOF".into(),
        ));
    }
    Ok(end)
}

fn embedded_end(stream: &[u8], mut at: usize) -> Result<usize> {
    let mut depth = 1usize;
    loop {
        let (kind, end) = header(stream, at)?;
        match kind {
            BOF => depth += 1,
            EOF => {
                depth -= 1;
                if depth == 0 {
                    return Ok(end);
                }
            },
            _ => {},
        }
        at = end;
    }
}

/// Record what a worksheet record says about the kinds of content of its sheet.
pub(super) fn note_content(
    stream: &[u8],
    record: &Raw,
    content: &mut litchi_sheet::content::Content,
) {
    match record.kind {
        PANE => content.panes = true,
        SCL => {
            let data = record.payload(stream);
            content.view |= data.len() >= 4 && data[..2] != data[2..4];
        },
        NOTE => content.notes = true,
        HLINK => content.hyperlinks = true,
        COND_FMT | COND_FMT12 => content.conditional_formatting = true,
        DV => content.validation = true,
        PROTECT => content.protection |= record.payload(stream).first() == Some(&1),
        HORIZONTAL_PAGE_BREAKS | VERTICAL_PAGE_BREAKS => {
            content.breaks |= record.payload(stream).iter().take(2).any(|b| *b != 0);
        },
        // The common object data opens with its type: 5 is a chart, 8 a
        // picture, 20 a drop-down that a filter or a list draws, 25 a note.
        OBJ => {
            content.shapes |= record
                .payload(stream)
                .get(4)
                .is_some_and(|kind| !matches!(kind, 5 | 8 | 20 | 25));
        },
        _ => {},
    }
}

pub(super) fn visit_substream(
    stream: &[u8],
    start: usize,
    mut visit: impl FnMut(Raw),
) -> Result<()> {
    walk_substream(stream, start, Some(&mut visit)).map(|_| ())
}

// Share the BIFF framing loop. Collecting a full cell table is common in
// conversion, so keep its push inline and dispatch only streaming visitors.
#[inline(never)]
fn walk_substream(
    stream: &[u8],
    start: usize,
    mut visitor: Option<&mut dyn FnMut(Raw)>,
) -> Result<Vec<Raw>> {
    let mut records = Vec::new();
    let mut visit = |record| match &mut visitor {
        Some(callback) => callback(record),
        None => records.push(record),
    };
    let end = begin(stream, start)?;
    visit(Raw {
        kind: BOF,
        start,
        end,
    });
    let mut at = end;
    loop {
        let (kind, end) = header(stream, at)?;
        if kind == BOF {
            // Skip the embedded substream as one unit.
            let first = at;
            let last_end = embedded_end(stream, end)?;
            visit(Raw {
                kind: BOF,
                start: first,
                end: last_end,
            });
            at = last_end;
            continue;
        }
        visit(Raw {
            kind,
            start: at,
            end,
        });
        at = end;
        if kind == EOF {
            return Ok(records);
        }
    }
}

/// One worksheet catalog entry of the globals.
#[derive(Debug, Clone)]
pub(super) struct Bound {
    /// The `BoundSheet8` record.
    pub(super) record: Raw,
    /// `lbPlyPos`: the substream's absolute position.
    pub(super) position: usize,
    /// `dt`: 0 worksheet or dialog, 1 macro, 2 chart, 6 VBA module.
    pub(super) kind: u8,
}

/// The workbook globals substream and its tab catalog.
#[derive(Debug, Clone)]
pub(super) struct Globals {
    pub(super) records: Vec<Raw>,
    pub(super) bounds: Vec<Bound>,
}

impl Globals {
    pub(super) fn parse(stream: &[u8]) -> Result<Self> {
        let records = substream(stream, 0)?;
        let mut bounds = Vec::new();
        for record in &records {
            if record.kind == FILE_PASS {
                return Err(Error::refused(
                    RefusalKind::UnsupportedOperation,
                    "edit sheet features",
                    "an encrypted XLS workbook's worksheet features are not edited",
                ));
            }
            if record.kind == BOUND_SHEET {
                let payload = record.payload(stream);
                if payload.len() < 6 {
                    return Err(Error::InvalidData("BoundSheet8 is truncated".into()));
                }
                let position =
                    u32::from_le_bytes([payload[0], payload[1], payload[2], payload[3]]) as usize;
                bounds.push(Bound {
                    record: *record,
                    position,
                    kind: payload[5],
                });
            }
        }
        Ok(Self { records, bounds })
    }

    /// The end of the globals substream (one past its `EOF`).
    pub(super) fn end(&self) -> usize {
        self.records.last().map_or(0, |record| record.end)
    }

    /// The substream position of the catalog tab at `sheet`, when it is a
    /// worksheet.
    pub(super) fn worksheet(&self, sheet: usize) -> Result<usize> {
        let bound = self
            .bounds
            .get(sheet)
            .ok_or_else(|| Error::WorksheetNotFound(format!("sheet position {sheet}")))?;
        if bound.kind != 0 {
            return Err(Error::UnsupportedFeature(
                "worksheet features belong to ordinary worksheets".into(),
            ));
        }
        Ok(bound.position)
    }

    /// Only the required ISSTInf prefix indexes strings. Excel 97 can leave
    /// unused entries after it and arbitrary bytes in the reserved words.
    /// Return the live prefix only when both coordinates of every bucket
    /// identify a position in the shared string table.
    pub(super) fn ext_sst_buckets(&self, bytes: &[u8], ext: Raw) -> Option<std::ops::Range<usize>> {
        let sst = self.first(SST)?;
        let group = &self.records[sst..];
        let payload = group[0].payload(bytes);
        let dsst = u32::from(u16_at(ext.payload(bytes), 0));
        if payload.len() < 8 || dsst == 0 {
            return None;
        }
        let count = u32_at(payload, 4).div_ceil(dsst) as usize;
        if count > (ext.payload(bytes).len() - 2) / 8 {
            return None;
        }
        let first = ext.start + 6;
        let prefix = first..first + count * 8;
        let len = 1 + group[1..].iter().take_while(|r| r.kind == CONTINUE).count();
        for bucket in bytes[prefix.clone()].chunks_exact(8) {
            // [MS-XLS] 2.5.167: ib - cbOffset identifies the record header.
            let ib = u32_at(bucket, 0) as usize;
            let offset = usize::from(u16_at(bucket, 4));
            let start = ib.checked_sub(offset)?;
            let i = group[..len]
                .binary_search_by_key(&start, |r| r.start)
                .ok()?;
            // Skip the record header and, in SST, the two string counts.
            if offset < (if i == 0 { 12 } else { 4 }) || ib >= group[i].end {
                return None;
            }
        }
        Some(prefix)
    }

    pub(super) fn first(&self, kind: u16) -> Option<usize> {
        self.records.iter().position(|record| record.kind == kind)
    }
}

/// Older book writers emitted a zero-filled entry for every eight strings,
/// split into full 8,224-byte records. A subsequent edit could relocate
/// the entries or replace just the first record, leaving its tail behind.
pub(crate) fn repair_legacy_index(bytes: &[u8]) -> Option<Vec<u8>> {
    // The writer's fixed WriteAccess record follows the interface records.
    if bytes.get(36..49)? != b"\x5c\x00\x70\x00\x06\x00\x00Litchi" {
        return None;
    }
    let globals = Globals::parse(bytes).ok()?;
    let records = &globals.records;
    let sst = globals.first(SST)?;
    let ext = globals.first(EXT_SST)?;
    let first = records[sst];
    let unique = u32_at(first.payload(bytes), 4);
    if unique == 0
        || records
            .get(sst + 1..ext)?
            .iter()
            .any(|r| r.kind != CONTINUE)
        || records[ext + 1..]
            .iter()
            .any(|r| matches!(r.kind, SST | EXT_SST))
    {
        return None;
    }
    const MAX_PAYLOAD: usize = 8_224;
    let expected = 2 + usize::try_from(unique).ok()?.div_ceil(8).checked_mul(8)?;
    let head = records[ext];
    let data = head.payload(bytes);
    // A tab edit could shift every placeholder's absolute position by
    // the same amount. The relative offsets and reserved words stay zero.
    let mut pattern = [0u8; 8];
    let mut size = 0usize;
    let orphan = expected > MAX_PAYLOAD && data.len() < MAX_PAYLOAD;
    if orphan {
        if records.get(ext + 1)?.kind != CONTINUE {
            return None;
        }
        size = MAX_PAYLOAD;
    } else {
        pattern[..4].copy_from_slice(data.get(2..6)?);
    }
    let mut end = head.end;
    for record in &records[ext + usize::from(orphan)..] {
        if !matches!(record.kind, EXT_SST | CONTINUE) {
            break;
        }
        let data = record.payload(bytes);
        if !size.is_multiple_of(MAX_PAYLOAD) || !(2..=MAX_PAYLOAD).contains(&data.len()) {
            return None;
        }
        // Each full record splits an entry before its reserved word.
        let prefix = if record.kind == EXT_SST {
            [8, 0]
        } else {
            [0, 0]
        };
        if data[..2] != prefix
            || data[2..]
                .chunks(8)
                .any(|chunk| chunk != &pattern[..chunk.len()])
        {
            return None;
        }
        end = record.end;
        size += data.len();
    }
    // Strings appended since then need not have grown the old tail.
    if size > expected || (size != expected && !orphan) || size % 8 != 2 {
        return None;
    }
    let start = head.start;
    let frames = litchi_biff::Records::new(&bytes[first.start..start], Default::default())
        .ok()?
        .collect::<std::result::Result<Vec<_>, _>>()
        .ok()?;
    let mut report = crate::ToleranceReport::default();
    let scan = crate::records::scan_shared_string_records(&frames, &mut report).ok()?;
    if !report.is_clean() {
        return None;
    }
    let index = scan.index(first.start).ok()?.to_record_bytes().ok()?;
    // Only discard a zero tail after a byte-exact, recomputed index.
    // The old index covered at most size - 2 strings. The editor starts
    // each appended string in its own Continue record.
    let mut appended = scan.entries.iter().skip(size - 2);
    if orphan
        && (head.bytes(bytes) != index
            || !appended.all(|entry| scan.position(entry).is_ok_and(|(_, offset)| offset == 4)))
    {
        return None;
    }
    let mut repaired = bytes.to_vec();
    splice(&mut repaired, start, end, &index).ok()?;
    Some(repaired)
}

/// One worksheet substream and the landmarks the feature families use.
#[derive(Debug, Clone)]
pub(super) struct Sheet {
    pub(super) records: Vec<Raw>,
    /// Index of the `Dimensions` record.
    pub(super) dimensions: usize,
    /// Index one past the last record of the cell table.
    pub(super) cells_end: usize,
}

impl Sheet {
    pub(super) fn parse(stream: &[u8], start: usize) -> Result<Self> {
        let records = substream(stream, start)?;
        let dimensions = records
            .iter()
            .position(|record| record.kind == DIMENSIONS)
            .ok_or_else(|| Error::InvalidData("a worksheet has no Dimensions record".into()))?;
        let mut cells_end = dimensions + 1;
        for (index, record) in records.iter().enumerate().skip(dimensions + 1) {
            if CELL_TABLE.contains(&record.kind)
                || record.kind == ARRAY
                || record.kind == TABLE
                || (record.kind == CONTINUE && index == cells_end)
            {
                cells_end = index + 1;
            } else if rank(record.kind).is_some() {
                break;
            }
        }
        Ok(Self {
            records,
            dimensions,
            cells_end,
        })
    }

    pub(super) fn eof(&self) -> usize {
        self.records.len().saturating_sub(1)
    }

    /// The records after the cell table.
    pub(super) fn tail(&self) -> impl Iterator<Item = (usize, &Raw)> {
        self.records.iter().enumerate().skip(self.cells_end)
    }

    /// The index of the first record after the cell table whose grammar
    /// position is after `position` (or that `stop` names), else the `EOF`.
    pub(super) fn before_rank(&self, position: u8, stop: &[u16]) -> usize {
        self.tail()
            .find(|(_, record)| {
                stop.contains(&record.kind) || rank(record.kind).is_some_and(|rank| rank > position)
            })
            .map_or(self.eof(), |(index, _)| index)
    }

    /// The record index where a new drawing object block starts.
    pub(super) fn objects_insert(&self) -> usize {
        self.before_rank(1, &[])
    }

    /// The index where a new `Note` is inserted (after the existing ones).
    pub(super) fn notes_insert(&self) -> usize {
        self.before_rank(3, &[])
    }

    /// The index where a new hyperlink is inserted (after the existing ones).
    pub(super) fn hyperlinks_insert(&self) -> usize {
        self.before_rank(15, &[])
    }

    /// The index where a new conditional format is inserted: after the
    /// existing `CondFmt`/`CondFmt12` blocks, before any `CFEx`.
    pub(super) fn formats_insert(&self) -> usize {
        self.before_rank(14, &[CF_EX])
    }

    /// The index where a new `DVal` block is inserted.
    pub(super) fn validations_insert(&self) -> usize {
        self.before_rank(16, &[])
    }

    /// The index where a page-break record of `kind` is inserted when the
    /// worksheet has none: after `WsBool`, `Sync` and `LPr` (and, for
    /// vertical breaks, after the horizontal ones), before `Dimensions`.
    pub(super) fn breaks_insert(&self, kind: u16) -> Result<usize> {
        let mut after = vec![WS_BOOL, SYNC, LPR];
        if kind == VERTICAL_PAGE_BREAKS {
            after.push(HORIZONTAL_PAGE_BREAKS);
        }
        self.records[..self.dimensions]
            .iter()
            .rposition(|record| after.contains(&record.kind))
            .map(|index| index + 1)
            .ok_or_else(|| {
                Error::refused(
                    RefusalKind::UnsupportedOperation,
                    "edit sheet features",
                    "a worksheet without WsBool takes no page breaks",
                )
            })
    }

    pub(super) fn find(&self, kind: u16) -> Option<usize> {
        self.records.iter().position(|record| record.kind == kind)
    }
}

/// Build one record with its header; payloads above 8,224 bytes are refused.
pub(super) fn record(kind: u16, payload: &[u8]) -> Result<Vec<u8>> {
    let length = u16::try_from(payload.len())
        .ok()
        .filter(|length| *length <= 8_224)
        .ok_or_else(|| Error::InvalidData("a BIFF record payload exceeds 8,224 bytes".into()))?;
    let mut out = Vec::with_capacity(payload.len() + 4);
    out.extend_from_slice(&kind.to_le_bytes());
    out.extend_from_slice(&length.to_le_bytes());
    out.extend_from_slice(payload);
    Ok(out)
}

/// Replace `stream[start..end]` with `replacement` and repair the absolute
/// offsets that move with it. `start..end` lies inside one substream.
pub(super) fn splice(
    stream: &mut Vec<u8>,
    start: usize,
    end: usize,
    replacement: &[u8],
) -> Result<()> {
    if start > end || end > stream.len() {
        return Err(Error::InvalidData(
            "a splice range is outside the stream".into(),
        ));
    }
    let delta = i64::try_from(replacement.len()).unwrap_or(i64::MAX)
        - i64::try_from(end - start).unwrap_or(i64::MAX);
    if delta == 0 && stream[start..end] == *replacement {
        return Ok(());
    }
    let globals = Globals::parse(stream)?;
    let in_globals = start < globals.end();
    // Absolute offsets at or after `end` move by `delta`.
    let moved = |offset: usize| offset >= end;
    let shift = |offset: usize| -> Result<u32> {
        let value = i64::try_from(offset).unwrap_or(i64::MAX) + delta;
        u32::try_from(value).map_err(|_| {
            Error::refused(
                RefusalKind::UnsupportedOperation,
                "edit sheet features",
                "a stream offset moves outside 32 bits",
            )
        })
    };
    let patches = offset_patches(stream, &globals, in_globals && delta != 0, &moved, &shift)?;
    let mut rebuilt = Vec::new();
    rebuilt
        .try_reserve_exact(stream.len() - (end - start) + replacement.len())
        .map_err(|_| Error::Allocation("splicing an XLS Workbook stream"))?;
    for (at, value) in patches {
        stream[at..at + 4].copy_from_slice(&value.to_le_bytes());
    }
    rebuilt.extend_from_slice(&stream[..start]);
    rebuilt.extend_from_slice(replacement);
    rebuilt.extend_from_slice(&stream[end..]);
    *stream = rebuilt;
    Ok(())
}

/// Collect relocations against the original stream before applying any edits.
// Two callers share this long loop. One copy keeps the program small.
#[inline(never)]
pub(super) fn offset_patches(
    stream: &[u8],
    globals: &Globals,
    move_sst: bool,
    moved: &dyn Fn(usize) -> bool,
    shift: &dyn Fn(usize) -> Result<u32>,
) -> Result<Vec<(usize, u32)>> {
    let mut patches: Vec<(usize, u32)> = Vec::new();
    for bound in &globals.bounds {
        if moved(bound.position) {
            patches.push((bound.record.start + 4, shift(bound.position)?));
        }
        if bound.kind == 0 || bound.kind == 1 {
            // Index offsets of every worksheet substream; an edit inside a
            // worksheet moves only the offsets after it.
            if let Ok(records) = substream(stream, bound.position) {
                if let Some(index) = records.iter().take(8).find(|record| record.kind == INDEX) {
                    let payload = index.payload(stream);
                    if payload.len() >= 16 && (payload.len() - 16) % 4 == 0 {
                        for field in (12..payload.len()).step_by(4) {
                            let value = u32::from_le_bytes([
                                payload[field],
                                payload[field + 1],
                                payload[field + 2],
                                payload[field + 3],
                            ]) as usize;
                            if value != 0 && moved(value) {
                                patches.push((index.start + 4 + field, shift(value)?));
                            }
                        }
                    }
                }
            }
        }
    }
    if move_sst && let Some(index) = globals.first(EXT_SST) {
        let ext = globals.records[index];
        // ExtSST is a lookup hint. Excel 97 sometimes stores just two stale
        // entries. Without a valid prefix, retain the original splice rule
        // for every stored ib, leaving unrepresentable offsets untouched.
        let fields = globals
            .ext_sst_buckets(stream, ext)
            .unwrap_or(ext.start + 6..ext.end);
        for field in fields.step_by(8) {
            if field + 4 > ext.end {
                break;
            }
            let value = u32_at(stream, field) as usize;
            if moved(value)
                && let Ok(shifted) = shift(value)
            {
                patches.push((field, shifted));
            }
        }
    }
    Ok(patches)
}

pub(super) fn u16_at(bytes: &[u8], at: usize) -> u16 {
    bytes
        .get(at..at + 2)
        .map_or(0, |bytes| u16::from_le_bytes([bytes[0], bytes[1]]))
}

pub(super) fn u32_at(bytes: &[u8], at: usize) -> u32 {
    bytes.get(at..at + 4).map_or(0, |bytes| {
        u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]])
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn indexed_stream(count: u32) -> Vec<u8> {
        use crate::writer::book::{self, Book, Cell, RichText, Value};

        let mut sheet = book::Sheet::new("Data");
        for row in 0..count {
            sheet.cells.push(Cell {
                row,
                column: 0,
                xf: 0,
                value: Value::Text(RichText::plain(format!("row-{row}"))),
                formula: None,
            });
        }
        sheet.cells.push(Cell {
            row: count,
            column: 1,
            xf: 0,
            value: Value::Number(0.123456789),
            formula: None,
        });
        let package = book::write(&Book {
            sheets: vec![sheet],
            ..Book::default()
        })
        .unwrap()
        .package;
        package.workbook_stream().unwrap().to_vec()
    }

    fn placeholder(count: u32, position: u32) -> Vec<u8> {
        let mut placeholder = 8u16.to_le_bytes().to_vec();
        for _ in 0..count.div_ceil(8) {
            placeholder.extend(position.to_le_bytes());
            placeholder.extend([0; 4]);
        }
        let mut old = Vec::new();
        for (i, chunk) in placeholder.chunks(8_224).enumerate() {
            old.extend(record(if i == 0 { EXT_SST } else { CONTINUE }, chunk).unwrap());
        }
        old
    }

    fn old_package(count: u32, position: u32) -> crate::Package {
        let mut stream = indexed_stream(count);
        let g = Globals::parse(&stream).unwrap();
        let ext = g.records[g.first(EXT_SST).unwrap()];
        splice(
            &mut stream,
            ext.start,
            ext.end,
            &placeholder(count, position),
        )
        .unwrap();
        let mut writer = litchi_cfb::OleWriter::new();
        writer.create_stream(&["Workbook"], &stream).unwrap();
        let mut out = std::io::Cursor::new(Vec::new());
        writer.write_to(&mut out).unwrap();
        crate::Package::from_bytes(&out.into_inner()).unwrap()
    }

    #[test]
    fn fixed_numbers_then_mixed_edits_keep_cell_offsets() {
        use crate::cell_values::{Reference, Value};
        for count in [12, 1_024, 3_000] {
            let original = old_package(count, 0);
            let number = Reference::new(count, 1).unwrap();
            let text = Reference::new(0, 0).unwrap();
            let mut edit = original.edit().unwrap();
            edit.set_value("Data", number, Value::Number(17.0)).unwrap();
            let saved = edit.commit().unwrap();
            let restored = saved.package().apply(&saved.patch().inverse()).unwrap();
            assert_eq!(
                restored.package().to_bytes().unwrap(),
                original.to_bytes().unwrap()
            );
            assert!(
                saved
                    .package()
                    .reader_ref()
                    .unwrap()
                    .shared_string_index()
                    .is_err()
            );
            for text_first in [false, true] {
                let mut changes = [
                    (number, Value::Number(18.0)),
                    (text, Value::Text("new".into())),
                ];
                if text_first {
                    changes.reverse();
                }
                let mut edit = saved.package().edit().unwrap();
                for (cell, value) in changes {
                    edit.set_value("Data", cell, value).unwrap();
                }
                let repaired = edit.commit().unwrap().into_package();
                let index = repaired
                    .reader_ref()
                    .unwrap()
                    .shared_string_index()
                    .unwrap()
                    .unwrap();
                assert_eq!(index.unique_string_count(), count + 1);
                let mut edit = repaired.edit().unwrap();
                edit.set_value("Data", number, Value::Number(19.0)).unwrap();
                edit.commit().unwrap();
            }
        }
    }

    #[test]
    fn shifted_placeholders_allow_rename_then_formatting() {
        use crate::cell_values::Reference;
        use crate::sheet_features::edit::CellAppearance;
        let original = old_package(1_024, 17);
        let mut edit = original.edit().unwrap();
        edit.rename_sheet("Data", "S").unwrap();
        let renamed = edit.commit().unwrap().into_package();
        let mut edit = renamed.edit_sheet_features().unwrap();
        let mut change = CellAppearance::default();
        change.font.bold = Some(true);
        edit.set_cell_appearance(&[(0, Reference::new(0, 0).unwrap())], &change)
            .unwrap();
        let saved = edit.commit().unwrap().into_package();
        let bytes = saved.workbook_stream().unwrap();
        let g = Globals::parse(&bytes).unwrap();
        assert!(
            g.ext_sst_buckets(&bytes, g.records[g.first(EXT_SST).unwrap()])
                .is_some()
        );
    }

    #[test]
    fn repairs_only_the_exact_continued_placeholder() {
        let correct = indexed_stream(20_000);
        let g = Globals::parse(&correct).unwrap();
        let ext = g.records[g.first(EXT_SST).unwrap()];
        let old = placeholder(20_000, 17);
        let mut stream = correct.clone();
        splice(&mut stream, ext.start, ext.end, &old).unwrap();
        assert_eq!(repair_legacy_index(&stream).unwrap(), correct);
        for at in [ext.start + 4, ext.start + 6, ext.start + old.len() - 1] {
            stream[at] ^= 1;
            assert!(repair_legacy_index(&stream).is_none());
            stream[at] ^= 1;
        }
        let end = ext.start + old.len();
        stream.splice(end..end, record(CONTINUE, &[0; 8]).unwrap());
        assert!(repair_legacy_index(&stream).is_none());
    }

    #[test]
    fn an_old_index_tail_requires_a_valid_replacement_and_exact_zero_chunks() {
        use crate::cell_values::{Reference, Value};

        let count = 20_000;
        let old = old_package(count, 0);
        let appended = |texts: u32| {
            let mut edit = old.edit().unwrap();
            for row in 0..texts {
                let cell = Reference::new(row, 0).unwrap();
                edit.set_value("Data", cell, Value::Text(format!("new {row}")))
                    .unwrap();
            }
            let saved = edit.commit().unwrap().into_package();
            saved.workbook_stream().unwrap().to_vec()
        };
        let placeholder = placeholder(count, 0);
        let tail = &placeholder[4 + 8_224..];
        for correct in [indexed_stream(count), appended(1), appended(2), appended(9)] {
            let g = Globals::parse(&correct).unwrap();
            let ext = g.records[g.first(EXT_SST).unwrap()];
            let mut stream = correct.clone();
            splice(&mut stream, ext.end, ext.end, tail).unwrap();
            assert_eq!(repair_legacy_index(&stream).unwrap(), correct);
            for at in [ext.start + 6, ext.end + 4, ext.end + tail.len() - 1] {
                stream[at] ^= 1;
                assert!(repair_legacy_index(&stream).is_none());
                stream[at] ^= 1;
            }
            splice(
                &mut stream,
                ext.end,
                ext.end + tail.len(),
                &record(CONTINUE, &[0; 2]).unwrap(),
            )
            .unwrap();
            // Far too short for the strings that were not appended.
            assert!(repair_legacy_index(&stream).is_none());
        }
    }

    #[test]
    fn drawing_scan_validates_every_record_and_skips_embedded_charts() {
        let mut data = Vec::new();
        let push = |data: &mut Vec<u8>, kind: u16| {
            data.extend_from_slice(&kind.to_le_bytes());
            data.extend_from_slice(&0_u16.to_le_bytes());
        };
        push(&mut data, BOF);
        push(&mut data, DIMENSIONS);
        for _ in 0..65_947 {
            push(&mut data, 0x00fd); // LabelSst
        }
        for kind in [BOF, MSO_DRAWING, EOF, EOF] {
            push(&mut data, kind);
        }
        assert!(has_no_drawings(&data, 0).unwrap());
        assert!(
            Sheet::parse(&data, 0)
                .unwrap()
                .tail()
                .all(|(_, r)| r.kind != MSO_DRAWING)
        );
        for end in [0, 2, 5, data.len() - 5, data.len() - 1] {
            let truncated = &data[..end];
            assert_eq!(
                has_no_drawings(truncated, 0).unwrap_err().to_string(),
                Sheet::parse(truncated, 0).unwrap_err().to_string()
            );
        }
        data.truncate(data.len() - 4);
        push(&mut data, MSO_DRAWING);
        push(&mut data, EOF);
        assert!(!has_no_drawings(&data, 0).unwrap());
        data.truncate(4);
        push(&mut data, EOF);
        assert!(!has_no_drawings(&data, 0).unwrap());
        assert!(Sheet::parse(&data, 0).is_err());
    }
}
