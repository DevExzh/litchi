//! Read-only reading of `PowerPoint` 4.0 presentations.
//!
//! `PowerPoint` 4.0 (for Windows and for the Macintosh) saved a presentation
//! as a compound file whose root `PP40` stream holds the whole document,
//! usually beside a `\u{5}SummaryInformation` property set, `Current User`
//! and `Current ID` streams and one `ObjectN` storage per embedded object.
//! [`crate::Package`] refuses such a file with
//! [`Error::UnsupportedVersion`];
//! [`Presentation`] reads it: [`Presentation::open`] and the other
//! constructors accept a `PowerPoint` 4.0 presentation as well as a
//! `PowerPoint` 95 one, and [`Presentation::version`] names the release.
//! The slides come back in presentation order, each with the text of its
//! title and body placeholders and of its other text shapes, the text of
//! its notes page, and its shape count; the slide size, the number of
//! pictures and embedded objects, and the OLE document properties are read
//! too. Character runs include font, size, bold, italics and underline.
//! Pictures, embedded objects, drawings without text,
//! and slide-show settings are not. Nothing here writes: the exact
//! source bytes are the only output ([`Presentation::to_bytes`]).
//!
//! ```rust,no_run
//! use litchi_ppt::powerpoint40::Presentation;
//!
//! let presentation = Presentation::open("deck.ppt")?;
//! assert_eq!(presentation.version().name(), "PowerPoint 4.0");
//! for slide in presentation.slides() {
//!     println!("{}: {}", slide.number(), slide.title().unwrap_or("(untitled)"));
//! }
//! # Ok::<(), litchi_ppt::Error>(())
//! ```
//!
//! # The `PP40` stream
//!
//! No published specification describes this stream. Everything below was
//! inferred from real `PowerPoint` 4.0 files by comparing their bytes; it is
//! what every such file examined shares, and the reader relies on nothing
//! else. Where a meaning is a guess, it says so.
//!
//! **Byte order.** A presentation saved on Windows stores every integer
//! little-endian; one saved on the Macintosh stores it big-endian. The
//! stream opens with the 32-bit value `0x0BADDEED` in the file's byte
//! order, which tells the two apart, followed by the 32-bit version 4.
//!
//! **Header.** After the version come the stream offset of the object
//! table (32 bits), the number of objects (16 bits), a 16-bit value the
//! reader ignores, the length of the stream's meaningful content (32 bits;
//! the stream may hold a few bytes more), a 16-bit constant, the identifier
//! of the document object (16 bits), and the length of a preview bitmap
//! (32 bits) that follows the header; a Macintosh file has no bitmap.
//!
//! **Object table.** The table holds one 8-byte entry per object: a 32-bit
//! value whose high byte flags the object and whose low 24 bits are its
//! length, then its 32-bit stream offset. An object's identifier is its
//! entry's index. The flag `0x80` marks an ordinary object, `0x40` a
//! picture (a Windows metafile on Windows, a QuickDraw picture on the
//! Macintosh), and `0` an unused entry, whose bytes are ignored. Every used
//! object must lie within the stream.
//!
//! **Document and slide list.** The document object holds, at offset 8,
//! the slide's rectangle as four 16-bit values in master units (576 per
//! inch) measured from the slide centre: left, top, right and bottom on
//! Windows, but top, left, bottom and right (the `QuickDraw` order) on the
//! Macintosh. At offset 34 it names the object that holds the slide list:
//! that holder names the list at its offset 6 and repeats the slide count
//! as 16 bits at its offset 12. The list opens with the 16-bit slide count
//! and, after 16 bytes, holds one 16-byte entry per slide, in presentation
//! order, whose last 32 bits name the slide object. The two counts must
//! agree.
//!
//! **Slides and drawings.** A slide object names, at its offsets 8 and 12,
//! the drawing of the slide and the drawing of its notes page; a notes
//! identifier of 0 means the slide has no notes page. A drawing object
//! names, at offset 0, the text object of its page and, at offset 4, the
//! object holding one 32-byte record per shape, whose count is the page's
//! shape count; the records themselves are not decoded.
//!
//! **Text object.** A 14-byte header names the offset of the title
//! placeholder's text block and of the body placeholder's text block (32
//! bits each, 0 when the page has none), holds 16 bits the reader ignores
//! (their meaning is not known), and gives the offset where the
//! placeholders' blocks begin (32 bits). The blocks of the page's other
//! text shapes follow the header back to back up to that offset; the two
//! placeholder blocks lie at or after it, and bytes after the last block
//! are not read. A text block is laid out as follows:
//!
//! - a 58-byte header holding, at offset 8, the text rectangle in the order
//!   and units of the slide rectangle (its other fields, believed to be the
//!   default paragraph format and the text-frame settings, are not read),
//!   and, at offset 54, the 32-bit length of the text;
//! - the 8-bit characters, padded to an even length: a carriage return ends
//!   a paragraph, a vertical tab (`0x0B`) breaks a line, and a lone `*`
//!   stands for a field (the slide number or the date) whose value is not
//!   decoded. Windows text is decoded with the code page of the
//!   `SummaryInformation` property set (Windows-1252 when it names none),
//!   Macintosh text as Mac OS Roman;
//! - four tagged tables, each a 16-bit tag and a 32-bit value: tag `0x0C`
//!   repeats the text length; tag `0x10` counts the character-format runs,
//!   16 bytes each, opening with the run's 32-bit length; tag `0x18`
//!   repeats the text length; and tag `0x1C` counts the paragraph-format
//!   runs, 28 bytes each, opening with the run's 32-bit length. The run
//!   lengths of each table add up to the text length.
//!
//! A text block is accepted only when all of these agree. A page's text
//! is listed title first, then body, then the other text shapes in their
//! stored order; on a notes page the body placeholder holds the speaker
//! notes and the other texts are typically headers and page numbers.
//!
//! # What is an error and what is skipped
//!
//! A stream that does not open with the signature and version 4 is not
//! read here. A header, object table, document object or slide list that
//! does not frame, an object identifier outside the table, a slide count
//! the list and its holder disagree on, a slide object too short to name
//! its drawings, or a text object two pages name (`PowerPoint` writes one
//! per page) is [`Error::Corrupted`]. A
//! malformed drawing, text block or run table is also a corruption error.
//! Text its code page cannot decode
//! reads as U+FFFD and records [`crate::PowerPoint40Defect::MalformedText`]. Every
//! object read counts against the event limit of the selected source
//! limits.

pub(crate) mod symbols;

pub use crate::powerpoint95::{
    Bounds, CharacterRun, Master, Presentation, ShapeText, Slide, SlideSize, TextRole, Version,
};

use crate::package::{Error, Result, SourceLimitKind, SourceLimits};
use crate::powerpoint95::{Deck, Decoder, RichText};

/// The stream that holds a `PowerPoint` 4.0 presentation.
pub(crate) const STREAM: &[&str] = &["PP40"];
/// The signature the stream opens with, in the file's byte order.
const SIGNATURE: u32 = 0x0BAD_DEED;
/// The only version this reader decodes.
const VERSION: u32 = 4;
/// Bytes of the fixed header.
const HEADER_BYTES: usize = 0x1C;
/// Bytes of one object-table entry.
const ENTRY_BYTES: usize = 8;
/// The flag of an ordinary object.
const FLAG_OBJECT: u8 = 0x80;
/// The flag of a picture object.
const FLAG_PICTURE: u8 = 0x40;
/// Bytes of one shape record of a drawing.
const SHAPE_RECORD_BYTES: usize = 32;
/// Bytes of a text object's header.
const TEXT_HEADER_BYTES: usize = 14;
/// Bytes of a text block's header.
const BLOCK_HEADER_BYTES: usize = 58;
/// Bytes of a character-format run.
const CHARACTER_RUN_BYTES: usize = 16;
/// Bytes of a paragraph-format run.
const PARAGRAPH_RUN_BYTES: usize = 28;

/// The byte order of a `PP40` stream.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Order {
    /// Saved on Windows.
    Little,
    /// Saved on the Macintosh.
    Big,
}

impl Order {
    /// The byte order whose signature and version open `prefix`, if any.
    pub(crate) fn sniff(prefix: &[u8]) -> Option<Self> {
        let signature: [u8; 4] = prefix.get(..4)?.try_into().ok()?;
        let version: [u8; 4] = prefix.get(4..8)?.try_into().ok()?;
        if u32::from_le_bytes(signature) == SIGNATURE && u32::from_le_bytes(version) == VERSION {
            Some(Self::Little)
        } else if u32::from_be_bytes(signature) == SIGNATURE
            && u32::from_be_bytes(version) == VERSION
        {
            Some(Self::Big)
        } else {
            None
        }
    }

    fn u16(self, bytes: &[u8], offset: usize) -> Option<u16> {
        let field: [u8; 2] = bytes.get(offset..offset.checked_add(2)?)?.try_into().ok()?;
        Some(match self {
            Self::Little => u16::from_le_bytes(field),
            Self::Big => u16::from_be_bytes(field),
        })
    }

    fn i16(self, bytes: &[u8], offset: usize) -> Option<i16> {
        self.u16(bytes, offset)
            .map(|value| i16::from_ne_bytes(value.to_ne_bytes()))
    }

    fn u32(self, bytes: &[u8], offset: usize) -> Option<u32> {
        let field: [u8; 4] = bytes.get(offset..offset.checked_add(4)?)?.try_into().ok()?;
        Some(match self {
            Self::Little => u32::from_le_bytes(field),
            Self::Big => u32::from_be_bytes(field),
        })
    }

    /// The rectangle at `offset`: four 16-bit edges, left-top-right-bottom
    /// on Windows and top-left-bottom-right on the Macintosh.
    fn rectangle(self, bytes: &[u8], offset: usize) -> Option<Bounds> {
        let edge = |index: usize| {
            self.i16(bytes, offset.checked_add(index * 2)?)
                .map(i32::from)
        };
        let (left, top, right, bottom) = match self {
            Self::Little => (edge(0)?, edge(1)?, edge(2)?, edge(3)?),
            Self::Big => (edge(1)?, edge(0)?, edge(3)?, edge(2)?),
        };
        Some(Bounds {
            left,
            top,
            right,
            bottom,
        })
    }
}

/// A framing error of the `PP40` stream.
fn corrupt(what: impl std::fmt::Display) -> Error {
    Error::Corrupted(format!("PowerPoint 4.0 PP40 stream: {what}"))
}

/// One used entry of the object table.
#[derive(Clone, Copy)]
struct Entry {
    flags: u8,
    offset: usize,
    length: usize,
}

/// The objects of one stream and the read's event budget.
struct Objects<'a> {
    stream: &'a [u8],
    order: Order,
    entries: Vec<Entry>,
    /// Whether each object was read as a page's text, so that no text is
    /// decoded twice.
    texts_read: Vec<bool>,
    limits: SourceLimits,
    events: usize,
}

impl<'a> Objects<'a> {
    /// The bytes of ordinary object `id`, counted against the event limit.
    fn get(&mut self, id: u32, what: &str) -> Result<&'a [u8]> {
        self.count()?;
        let entry = usize::try_from(id)
            .ok()
            .and_then(|index| self.entries.get(index))
            .filter(|entry| entry.flags == FLAG_OBJECT)
            .ok_or_else(|| {
                corrupt(format!(
                    "the {what} names object {id}, which is not an ordinary object"
                ))
            })?;
        // The table walk checked every used entry against the stream.
        entry
            .offset
            .checked_add(entry.length)
            .and_then(|end| self.stream.get(entry.offset..end))
            .ok_or_else(|| corrupt(format!("object {id} does not lie within the stream")))
    }

    /// The bytes of text object `id`, which no other page may name.
    fn text(&mut self, id: u32) -> Result<&'a [u8]> {
        let bytes = self.get(id, "drawing")?;
        let read = usize::try_from(id)
            .ok()
            .and_then(|index| self.texts_read.get_mut(index))
            .ok_or_else(|| {
                corrupt(format!(
                    "the drawing names object {id}, which does not exist"
                ))
            })?;
        if std::mem::replace(read, true) {
            return Err(corrupt(format!(
                "object {id} is the text of more than one page"
            )));
        }
        Ok(bytes)
    }

    fn count(&mut self) -> Result<()> {
        self.charge(1)
    }

    fn charge(&mut self, count: usize) -> Result<()> {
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

/// Read the presentation the `PP40` stream holds.
pub(crate) fn read_deck(stream: &[u8], limits: SourceLimits, text: &mut Decoder) -> Result<Deck> {
    let order = Order::sniff(stream)
        .ok_or_else(|| corrupt("the stream does not open with its signature and version 4"))?;
    if stream.len() < HEADER_BYTES {
        return Err(corrupt("the stream ends inside its header"));
    }
    let header = |offset: usize| order.u32(stream, offset).unwrap_or(0);
    let table = usize::try_from(header(0x08)).unwrap_or(usize::MAX);
    let count = usize::from(order.u16(stream, 0x0C).unwrap_or(0));
    let declared = usize::try_from(header(0x10)).unwrap_or(usize::MAX);
    let document = u32::from(order.u16(stream, 0x16).unwrap_or(0));
    if declared > stream.len() {
        return Err(corrupt(format!(
            "the header declares {declared} bytes but the stream holds {}",
            stream.len()
        )));
    }
    let stream = &stream[..declared];
    let table_end = count
        .checked_mul(ENTRY_BYTES)
        .and_then(|bytes| bytes.checked_add(table))
        .filter(|end| table >= HEADER_BYTES && *end <= stream.len())
        .ok_or_else(|| corrupt("the object table does not lie within the stream"))?;
    let mut entries = Vec::new();
    entries
        .try_reserve_exact(count)
        .map_err(|_| Error::AllocationFailed("PowerPoint 4.0 object table"))?;
    let mut aggregate = 0_usize;
    let mut pictures = 0;
    let mut last_end = 0;
    let mut ordered = true;
    for at in (table..table_end).step_by(ENTRY_BYTES) {
        let packed = order.u32(stream, at).unwrap_or(0);
        let offset = usize::try_from(order.u32(stream, at + 4).unwrap_or(0)).unwrap_or(usize::MAX);
        let flags = packed.to_be_bytes()[0];
        let length = usize::try_from(packed & 0x00FF_FFFF).unwrap_or(usize::MAX);
        if flags != 0 {
            crate::powerpoint95::check_size(limits, length, ENTRY_BYTES)?;
            aggregate = aggregate.saturating_add(length);
            crate::powerpoint95::check_aggregate(limits, aggregate)?;
            let end = offset
                .checked_add(length)
                .filter(|end| *end <= stream.len())
                .ok_or_else(|| {
                    corrupt(format!(
                        "object {} does not lie within the stream",
                        entries.len()
                    ))
                })?;
            if length != 0 {
                ordered &= offset >= last_end;
                last_end = end;
            }
            pictures += usize::from(flags == FLAG_PICTURE);
        }
        entries.push(Entry {
            flags,
            offset,
            length,
        });
    }
    // Files in physical order already passed the overlap check. For other
    // tables sort only an extent index, preserving the original object IDs.
    if !ordered {
        let mut extents: Vec<_> = entries
            .iter()
            .filter(|e| e.flags != 0 && e.length != 0)
            .map(|e| (e.offset, e.offset + e.length))
            .collect();
        extents.sort_unstable();
        if extents.windows(2).any(|pair| pair[0].1 > pair[1].0) {
            return Err(corrupt("overlapping objects in the object table"));
        }
    }
    let mut texts_read = Vec::new();
    texts_read
        .try_reserve_exact(entries.len())
        .map_err(|_| Error::AllocationFailed("PowerPoint 4.0 object table"))?;
    texts_read.resize(entries.len(), false);
    let mut objects = Objects {
        stream,
        order,
        entries,
        texts_read,
        limits,
        events: 0,
    };

    let root = objects.get(document, "header")?;
    let slide_size = order
        .rectangle(root, 8)
        .map(|rectangle| SlideSize {
            width: rectangle.right - rectangle.left,
            height: rectangle.bottom - rectangle.top,
        })
        .ok_or_else(|| corrupt("the document object ends before the slide rectangle"))?;
    if let Some(fonts) = order.u32(root, 98).filter(|id| *id != 0) {
        read_fonts(&mut objects, fonts, text)?;
    }
    let holder_id = order
        .u32(root, 34)
        .ok_or_else(|| corrupt("the document object ends before its slide list"))?;
    let holder = objects.get(holder_id, "document object")?;
    let (Some(list_id), Some(held)) = (order.u32(holder, 6), order.u16(holder, 12)) else {
        return Err(corrupt("the slide-list holder is too short"));
    };
    let list = objects.get(list_id, "slide-list holder")?;
    let declared_slides = order
        .u16(list, 0)
        .ok_or_else(|| corrupt("the slide list is empty"))?;
    if declared_slides != held {
        return Err(corrupt(format!(
            "the slide list counts {declared_slides} slides but its holder {held}"
        )));
    }
    if list.len() < 16 + usize::from(declared_slides) * 16 {
        return Err(corrupt("the slide list ends before its last slide"));
    }
    let mut slides = Vec::new();
    slides
        .try_reserve_exact(usize::from(declared_slides))
        .map_err(|_| Error::AllocationFailed("PowerPoint 4.0 slides"))?;
    for index in 0..usize::from(declared_slides) {
        let slide_id = order
            .u32(list, 16 + index * 16 + 12)
            .ok_or_else(|| corrupt("the slide list ends before its last slide"))?;
        let slide = objects.get(slide_id, "slide list")?;
        let (Some(drawing), Some(notes)) = (order.u32(slide, 8), order.u32(slide, 12)) else {
            return Err(corrupt(format!(
                "slide object {slide_id} ends before its drawings"
            )));
        };
        let page = read_page(&mut objects, drawing, text)?;
        let notes = if notes == 0 {
            Page::default()
        } else {
            read_page(&mut objects, notes, text)?
        };
        slides.push(Slide {
            number: index + 1,
            texts: page.texts,
            notes: notes.texts,
            shape_count: page.shapes,
        });
    }
    let masters = read_masters(&mut objects, root, text)?;
    Ok(Deck {
        masters,
        slide_size,
        slides,
        pictures,
    })
}

/// The main master owns the slide drawing and its notes drawing.
/// The handout uses the portrait drawing slot of a separate page.
fn read_masters(
    objects: &mut Objects<'_>,
    root: &[u8],
    decoder: &mut Decoder,
) -> Result<Vec<Master>> {
    use crate::master::Kind;
    let mut masters = Vec::new();
    for (at, slot, kind) in [
        (42, 8, Kind::Main),
        (42, 12, Kind::Notes),
        (46, 12, Kind::Handout),
    ] {
        let Some(id) = objects.order.u32(root, at).filter(|id| *id != 0) else {
            continue;
        };
        let master = objects.get(id, "document master")?;
        let drawing = objects
            .order
            .u32(master, slot)
            .ok_or_else(|| corrupt("master ends before its drawing"))?;
        if drawing != 0 {
            let page = read_page(objects, drawing, decoder)?;
            masters.push(Master {
                kind,
                texts: page.texts,
                shape_count: page.shapes,
            });
        }
    }
    Ok(masters)
}

/// The font table has a reference count followed by each font's data.
/// Windows embeds a LOGFONT16. Macintosh entries refer to a font object
/// whose first field names a Pascal string.
fn read_fonts(objects: &mut Objects<'_>, id: u32, decoder: &mut Decoder) -> Result<()> {
    let order = objects.order;
    let table = objects.get(id, "font collection")?;
    let invalid = || corrupt("invalid font collection");
    let count = order.u16(table, 6).ok_or_else(invalid)?;
    let size = match order {
        Order::Little => 66,
        Order::Big => 6,
    };
    if table.len() != 18 + usize::from(count) * size {
        return Err(invalid());
    }
    for (index, entry) in (0..count).zip(table[18..].chunks_exact(size)) {
        objects.count()?;
        if order.u16(entry, 0) == Some(0) {
            continue;
        }
        let name = match order {
            Order::Little => &entry[20..52],
            Order::Big => {
                let font =
                    objects.get(order.u32(entry, 2).ok_or_else(invalid)?, "font collection")?;
                let string = objects.get(order.u32(font, 0).ok_or_else(invalid)?, "font")?;
                let (&length, rest) = string.split_first().ok_or_else(invalid)?;
                rest.get(..usize::from(length)).ok_or_else(invalid)?
            },
        };
        decoder.font(index, name);
    }
    Ok(())
}

/// The texts and shape count of one page.
#[derive(Default)]
struct Page {
    texts: Vec<ShapeText>,
    shapes: usize,
}

/// Read a slide or notes page from its drawing object.
fn read_page(objects: &mut Objects<'_>, drawing: u32, text: &mut Decoder) -> Result<Page> {
    let order = objects.order;
    let bytes = objects.get(drawing, "slide")?;
    let (Some(text_id), Some(shapes_id)) = (order.u32(bytes, 0), order.u32(bytes, 4)) else {
        return Err(corrupt(format!(
            "drawing {drawing} ends before its object references"
        )));
    };
    let shape_bytes = objects.get(shapes_id, "drawing")?;
    if shape_bytes.len() % SHAPE_RECORD_BYTES != 0 {
        return Err(corrupt("incomplete shape record"));
    }
    let shapes = shape_bytes.len() / SHAPE_RECORD_BYTES;
    // Converters visit even non-text shapes to account for omissions.
    // Bound that work when many drawings name the same shape table.
    objects.charge(shapes)?;
    let text_object = objects.text(text_id)?;
    let blocks = read_text_object(order, text_object)
        .ok_or_else(|| corrupt(format!("invalid text object {text_id} or run table")))?;
    let mut texts = Vec::new();
    texts
        .try_reserve_exact(blocks.len())
        .map_err(|_| Error::AllocationFailed("PowerPoint 4.0 text"))?;
    for block in blocks {
        objects.count()?;
        objects.charge(crate::powerpoint95::break_count(block.characters))?;
        let mut rich = RichText::default();
        let mut remaining = block.characters;
        for run in block.runs.chunks_exact(CHARACTER_RUN_BYTES) {
            objects.count()?;
            let invalid = || corrupt("invalid character run");
            let length =
                usize::try_from(order.u32(run, 0).ok_or_else(invalid)?).map_err(|_| invalid())?;
            let (part, rest) = remaining.split_at_checked(length).ok_or_else(invalid)?;
            rich.append(
                text,
                part,
                order.u16(run, 4).ok_or_else(invalid)?,
                order.u16(run, 6).ok_or_else(invalid)?,
                order.u16(run, 8).ok_or_else(invalid)?,
            )?;
            remaining = rest;
        }
        let rich = rich.finish();
        texts.push(ShapeText {
            role: block.role,
            placement: None,
            bounds: block.bounds,
            text: rich.text,
            runs: rich.runs,
        });
    }
    Ok(Page { texts, shapes })
}

/// One decoded text block.
struct Block<'a> {
    role: TextRole,
    bounds: Option<Bounds>,
    characters: &'a [u8],
    runs: &'a [u8],
}

/// The text blocks of a text object, title first, then body, then the
/// other shapes in stored order; `None` when the object does not decode.
fn read_text_object(order: Order, bytes: &[u8]) -> Option<Vec<Block<'_>>> {
    if bytes.len() < TEXT_HEADER_BYTES {
        return None;
    }
    let offset = |at: usize| usize::try_from(order.u32(bytes, at)?).ok();
    let title = offset(0)?;
    let body = offset(4)?;
    let placeholders = offset(10)?;
    if !(TEXT_HEADER_BYTES..=bytes.len()).contains(&placeholders) {
        return None;
    }
    let mut others = Vec::new();
    let mut at = TEXT_HEADER_BYTES;
    while at < placeholders {
        let (end, block) = read_block(order, bytes, at, TextRole::TextBox)?;
        others.try_reserve(1).ok()?;
        others.push(block);
        at = end;
    }
    if at != placeholders {
        return None;
    }
    let mut blocks = Vec::new();
    blocks.try_reserve_exact(others.len() + 2).ok()?;
    let mut title_extent = None;
    for (start, role) in [(title, TextRole::Title), (body, TextRole::Body)] {
        if start == 0 {
            continue;
        }
        if start < placeholders {
            return None;
        }
        let (end, block) = read_block(order, bytes, start, role)?;
        if let Some((left, right)) = title_extent
            && start < right
            && left < end
        {
            return None;
        }
        title_extent = Some((start, end));
        blocks.push(block);
    }
    blocks.extend(others);
    Some(blocks)
}

/// The text block at `start` and the offset after it; `None` when it does
/// not frame or its tables disagree with its text.
fn read_block(
    order: Order,
    bytes: &[u8],
    start: usize,
    role: TextRole,
) -> Option<(usize, Block<'_>)> {
    let header = bytes.get(start..start.checked_add(BLOCK_HEADER_BYTES)?)?;
    let length = usize::try_from(order.u32(header, 54)?).ok()?;
    let text_start = start + BLOCK_HEADER_BYTES;
    let characters = bytes.get(text_start..text_start.checked_add(length)?)?;
    let mut at = text_start + length + (length & 1);
    if tagged(order, bytes, &mut at, 0x0C)? != length {
        return None;
    }
    let character_runs = tagged(order, bytes, &mut at, 0x10)?;
    let run_start = at;
    if runs(order, bytes, &mut at, character_runs, CHARACTER_RUN_BYTES)? != length {
        return None;
    }
    let character_table = &bytes[run_start..at];
    if tagged(order, bytes, &mut at, 0x18)? != length {
        return None;
    }
    let paragraph_runs = tagged(order, bytes, &mut at, 0x1C)?;
    if runs(order, bytes, &mut at, paragraph_runs, PARAGRAPH_RUN_BYTES)? != length {
        return None;
    }
    let bounds = order
        .rectangle(header, 8)
        .filter(|bounds| bounds.left <= bounds.right && bounds.top <= bounds.bottom);
    Some((
        at,
        Block {
            role,
            bounds,
            characters,
            runs: character_table,
        },
    ))
}

/// The 32-bit value of the tagged table at `*at` when its tag is
/// `expected`, moving `*at` past the tag and the value.
fn tagged(order: Order, bytes: &[u8], at: &mut usize, expected: u16) -> Option<usize> {
    if order.u16(bytes, *at)? != expected {
        return None;
    }
    let value = usize::try_from(order.u32(bytes, at.checked_add(2)?)?).ok()?;
    *at = at.checked_add(6)?;
    Some(value)
}

/// Walk `count` runs of `size` bytes at `*at`, each opening with its 32-bit
/// length, moving `*at` past them: the sum of their lengths.
fn runs(order: Order, bytes: &[u8], at: &mut usize, count: usize, size: usize) -> Option<usize> {
    let end = count.checked_mul(size)?.checked_add(*at)?;
    if end > bytes.len() {
        return None;
    }
    let mut covered = 0_usize;
    for run in (*at..end).step_by(size) {
        covered = covered.checked_add(usize::try_from(order.u32(bytes, run)?).ok()?)?;
    }
    *at = end;
    Some(covered)
}

#[cfg(test)]
mod tests;
