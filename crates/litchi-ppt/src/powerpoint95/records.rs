//! Record framing of the `PowerPoint` 95 document stream.
//!
//! No published specification describes this layout; it is what every
//! `PowerPoint` 95 file read during development shares. A record opens with
//! a 16-byte header of four little-endian 32-bit fields: the record type,
//! an instance value, the payload length and a reference value. An instance
//! of `0xFFFF` marks a container whose payload is a sequence of records,
//! except for the record types in [`RAW_PAYLOAD_TYPES`], which carry that
//! instance over a payload that is not framed as records. The record type
//! numbers are the ones `PowerPoint` 97 kept for the same records
//! ([MS-PPT] 2.13.24 `RecordType`), so the constants below take their
//! `PowerPoint` 97 names where one exists.

use crate::package::{Error, Result, SourceLimitKind, SourceLimits};
use std::borrow::Cow;

/// Bytes in one record header.
pub(super) const HEADER_BYTES: usize = 16;
/// The instance value that marks a container.
const CONTAINER_INSTANCE: u32 = 0xFFFF;
/// Record types that carry [`CONTAINER_INSTANCE`] over a payload that is not
/// framed as records: a freeform's point list and a persistent reference.
const RAW_PAYLOAD_TYPES: [u32; 2] = [3035, 4026];

/// The record that spans the whole document stream.
pub(super) const ROOT: u32 = 3;
/// `RT_Document`.
pub(super) const DOCUMENT: u32 = 1000;
/// `RT_DocumentAtom`: the slide size, then the notes page size, in master
/// units (576 per inch).
pub(super) const DOCUMENT_ATOM: u32 = 1001;
/// `RT_Environment`: fonts, styles and the picture collection.
pub(super) const ENVIRONMENT: u32 = 1010;
/// The collection of the pictures the slides show.
pub(super) const PICTURE_COLLECTION: u32 = 2006;
/// One picture of [`PICTURE_COLLECTION`]; its payload holds a metafile.
pub(super) const PICTURE: u32 = 4028;
/// `RT_Slide`.
pub(super) const SLIDE: u32 = 1006;
/// `RT_Notes`: a slide's notes page, held inside its slide.
pub(super) const NOTES: u32 = 1008;
/// `RT_List`: an ordered list of records.
pub(super) const LIST: u32 = 2000;
/// The 32-bit count of the slides, masters or views a list holds.
pub(super) const LIST_COUNT: u32 = 2001;
/// The list of the presentation's slides is the list with this reference.
pub(super) const SLIDE_LIST_REFERENCE: u32 = 10;
/// The shapes of a slide or notes page, in drawing order.
pub(super) const DRAWING: u32 = 3000;
/// A group: a group atom, then a drawing or a list of its shapes.
pub(super) const GROUP: u32 = 3001;
/// A shape that is not a placeholder, such as a text box.
pub(super) const SHAPE: u32 = 3008;
/// A shape's bounds: ten 32-bit fields whose fourth to seventh are the left,
/// top, right and bottom edges in master units from the slide centre.
pub(super) const SHAPE_BOUNDS: u32 = 3009;
/// A placeholder shape.
pub(super) const PLACEHOLDER: u32 = 3010;
/// A placeholder's atom; its first byte is the placement identifier.
pub(super) const PLACEHOLDER_ATOM: u32 = 3011;
/// A shape's text.
pub(super) const TEXT: u32 = 4001;
/// The text body inside [`TEXT`], on slides and on masters.
pub(super) const TEXT_BODIES: [u32; 2] = [4002, 4068];
/// The characters and formatting runs inside a text body.
pub(super) const TEXT_RUNS: u32 = 4064;
/// The 8-bit characters of a text body, the first record of this type in
/// [`TEXT_RUNS`]: `\r` ends a paragraph and `\x0b` breaks a line.
pub(super) const TEXT_CHARS: u32 = 2030;

pub(super) const MASTER_LIST_REFERENCE: u32 = 11;
pub(super) const MAIN_MASTER: u32 = 1016;
pub(super) const HANDOUT: u32 = 4041;
pub(super) const RUN_TABLE: u32 = 2028;
pub(super) const CHARACTER_FORMAT: u32 = 47;
pub(super) const PARAGRAPH_FORMAT: u32 = 48;
pub(super) const FIELD_FORMAT: u32 = 49;
pub(super) const CHARACTER_ATOM: u32 = 4066;
pub(super) const PARAGRAPH_ATOM: u32 = 4067;
pub(super) const FIELD_ATOM: u32 = 4065;
pub(super) const FONT_COLLECTION: u32 = 2005;
pub(super) const FONT: u32 = 4022;
pub(super) const FONT_ATOM: u32 = 4023;
pub(super) const COLLECTION_INDEX: u32 = 2017;

/// One record of the document stream.
#[derive(Clone, Copy)]
pub(super) struct Record {
    /// The record type.
    pub(super) record_type: u32,
    /// The instance value.
    pub(super) instance: u32,
    /// The reference value.
    pub(super) reference: u32,
    length: usize,
    /// The stream offset of the header, for error messages.
    pub(super) offset: usize,
}

impl Record {
    /// Read the header at `offset` of `stream`, whose payload must end by
    /// `end`.
    #[inline]
    fn at(stream: &Walk<'_>, offset: usize, end: usize) -> Result<Self> {
        offset
            .checked_add(HEADER_BYTES)
            .filter(|header_end| *header_end <= end)
            .ok_or_else(|| corrupt(offset, "record header overruns its container"))?;
        let header = stream.header(offset)?;
        let field = |index: usize| u32::from_le_bytes(header.as_chunks::<4>().0[index]);
        let length = usize::try_from(field(2)).unwrap_or(usize::MAX);
        let body = offset + HEADER_BYTES;
        body.checked_add(length)
            .filter(|payload_end| *payload_end <= end)
            .ok_or_else(|| corrupt(offset, "record payload overruns its container"))?;
        Ok(Self {
            record_type: field(0),
            instance: field(1),
            reference: field(3),
            length,
            offset,
        })
    }

    pub(super) fn payload<'a>(&self, walk: &Walk<'a>) -> Result<Cow<'a, [u8]>> {
        walk.bytes(self.offset + HEADER_BYTES, self.length)
    }

    /// Whether the payload is a sequence of records.
    pub(super) fn is_container(&self) -> bool {
        self.instance == CONTAINER_INSTANCE && !RAW_PAYLOAD_TYPES.contains(&self.record_type)
    }
}

/// The record walk's resource budget: every record read counts against the
/// event limit and every container entered against the depth limit.
pub(super) struct Walk<'a> {
    fragments: Vec<(usize, &'a [u8])>,
    current: std::cell::Cell<(usize, &'a [u8])>,
    length: usize,
    limits: SourceLimits,
    events: usize,
    payload: usize,
}

impl<'a> Walk<'a> {
    pub(super) const fn new(stream: &'a [u8], limits: SourceLimits) -> Self {
        Self {
            fragments: Vec::new(),
            current: std::cell::Cell::new((0, stream)),
            length: stream.len(),
            limits,
            events: 0,
            payload: 0,
        }
    }

    /// On fragmented, sealed input only a header or atom crossing a
    /// physical boundary needs copying. Containers are ranges throughout.
    pub(super) fn fragmented(slices: Vec<&'a [u8]>, limits: SourceLimits) -> Self {
        let mut walk = Self::new(&[], limits);
        for slice in slices {
            walk.fragments.push((walk.length, slice));
            walk.length += slice.len();
        }
        walk
    }

    /// A header usually falls within the current physical run. Copy its
    /// fixed fields directly, reserving the slow path for a boundary.
    #[inline]
    fn header(&self, offset: usize) -> Result<[u8; HEADER_BYTES]> {
        let (base, slice) = self.current.get();
        if let Some((header, _)) = slice
            .get(offset.wrapping_sub(base)..)
            .and_then(<[u8]>::split_first_chunk::<HEADER_BYTES>)
        {
            return Ok(*header);
        }
        let bytes = self.fragment_bytes(offset, HEADER_BYTES)?;
        bytes
            .as_ref()
            .try_into()
            .map_err(|_| corrupt(offset, "incomplete record header"))
    }

    #[inline]
    fn bytes(&self, offset: usize, size: usize) -> Result<Cow<'a, [u8]>> {
        let (base, slice) = self.current.get();
        if let Some(data) = slice
            .get(offset.wrapping_sub(base)..)
            .and_then(|tail| tail.get(..size))
        {
            return Ok(Cow::Borrowed(data));
        }
        self.fragment_bytes(offset, size)
    }

    #[cold]
    fn fragment_bytes(&self, offset: usize, size: usize) -> Result<Cow<'a, [u8]>> {
        if size == 0 {
            return Ok(Cow::Borrowed(&[]));
        }
        let index = self
            .fragments
            .partition_point(|(start, _)| *start <= offset)
            .checked_sub(1)
            .ok_or_else(|| corrupt(offset, "missing stream fragment"))?;
        let (start, part) = self.fragments[index];
        self.current.set((start, part));
        let tail = &part[offset - start..];
        if let Some(bytes) = tail.get(..size) {
            return Ok(Cow::Borrowed(bytes));
        }
        let mut bytes = Vec::new();
        bytes
            .try_reserve_exact(size)
            .map_err(|_| Error::AllocationFailed("split PowerPoint record"))?;
        bytes.extend_from_slice(tail);
        for (_, part) in &self.fragments[index + 1..] {
            bytes.extend_from_slice(&part[..part.len().min(size - bytes.len())]);
            if bytes.len() == size {
                return Ok(Cow::Owned(bytes));
            }
        }
        Err(corrupt(offset, "incomplete split record"))
    }

    /// The record that spans the whole stream.
    pub(super) fn root(&mut self) -> Result<Record> {
        let root = Record::at(self, 0, self.length)?;
        self.admit(&root)?;
        if root.record_type != ROOT || !root.is_container() {
            return Err(corrupt(
                0,
                "the document stream does not open with its root record",
            ));
        }
        if root.length + HEADER_BYTES != self.length {
            return Err(corrupt(
                0,
                "the root record does not span the document stream",
            ));
        }
        Ok(root)
    }

    /// The records of `container`'s payload, which must frame exactly.
    /// `depth` is the nesting depth of the children.
    pub(super) fn children(&mut self, container: &Record, depth: usize) -> Result<Vec<Record>> {
        let mut cursor = self.cursor(container, depth)?;
        let mut children = Vec::new();
        while let Some(child) = cursor.next(self)? {
            children
                .try_reserve(1)
                .map_err(|_| Error::AllocationFailed("PowerPoint 95 records"))?;
            children.push(child);
        }
        Ok(children)
    }

    /// Stream short, single-pass child lists without a temporary allocation.
    pub(super) fn cursor(&self, container: &Record, depth: usize) -> Result<Cursor> {
        if !container.is_container() {
            return Err(corrupt(container.offset, "expected a container record"));
        }
        if depth > self.limits.max_depth() {
            return Err(Error::Limit {
                kind: SourceLimitKind::Depth,
                observed: depth,
                maximum: self.limits.max_depth(),
            });
        }
        let start = container.offset + HEADER_BYTES;
        Ok(Cursor {
            next: start,
            end: start + container.length,
        })
    }

    fn admit(&mut self, record: &Record) -> Result<()> {
        // The enclosing root is always the largest record, including its
        // header. Nested records still count against the aggregate budget.
        if record.offset == 0 {
            check_size(self.limits, record.length, HEADER_BYTES)?;
        }
        self.payload = self.payload.saturating_add(record.length);
        check_aggregate(self.limits, self.payload)?;
        self.charge(1)
    }

    pub(super) fn charge(&mut self, count: usize) -> Result<()> {
        self.events = self.events.saturating_add(count);
        if self.events > self.limits.max_events() {
            return Err(Error::Limit {
                kind: SourceLimitKind::Events,
                observed: self.events,
                maximum: self.limits.max_events(),
            });
        }
        Ok(())
    }
}

/// A framing error at stream offset `offset`.
pub(super) fn corrupt(offset: usize, what: &str) -> Error {
    Error::Corrupted(format!(
        "PowerPoint 95 document stream at offset {offset}: {what}"
    ))
}

pub(super) struct Cursor {
    next: usize,
    end: usize,
}

impl Cursor {
    #[inline]
    pub(super) fn next(&mut self, walk: &mut Walk<'_>) -> Result<Option<Record>> {
        if self.next == self.end {
            return Ok(None);
        }
        let record = Record::at(walk, self.next, self.end)?;
        walk.admit(&record)?;
        self.next += HEADER_BYTES + record.length;
        Ok(Some(record))
    }
}

pub(crate) fn check_size(limits: SourceLimits, payload: usize, header: usize) -> Result<()> {
    for (kind, observed, maximum) in [
        (
            SourceLimitKind::RecordBytes,
            payload.saturating_add(header),
            limits.max_record_bytes(),
        ),
        (
            SourceLimitKind::RecordPayloadBytes,
            payload,
            limits.max_record_payload_bytes(),
        ),
    ] {
        if observed > maximum {
            return Err(Error::Limit {
                kind,
                observed,
                maximum,
            });
        }
    }
    Ok(())
}

pub(crate) fn check_aggregate(limits: SourceLimits, observed: usize) -> Result<()> {
    let maximum = limits.max_aggregate_payload_bytes();
    if observed > maximum {
        return Err(Error::Limit {
            kind: SourceLimitKind::AggregatePayloadBytes,
            observed,
            maximum,
        });
    }
    Ok(())
}
