//! Both formats count runs in encoded bytes. Convert those counts to UTF-8
//! ranges during decoding so consumers need never rescan a text prefix.

use std::sync::Arc;

use super::{Decoder, Record, Walk, records};
use crate::package::{Error, Result};

/// Character formatting over a range of a shape's text.
///
/// When a multibyte character crosses a formatting boundary, it inherits
/// the formatting of the run containing its final byte.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CharacterRun {
    range: std::ops::Range<usize>,
    font_index: u16,
    font: Option<Arc<str>>,
    points: u16,
    flags: u16,
}

impl CharacterRun {
    /// Byte range in the decoded shape text, including any paragraph breaks.
    #[must_use]
    pub fn range(&self) -> std::ops::Range<usize> {
        self.range.clone()
    }

    /// Index in the presentation's font collection.
    #[must_use]
    pub const fn font_index(&self) -> u16 {
        self.font_index
    }

    /// Typeface when the font collection provides a name.
    #[must_use]
    pub fn font_name(&self) -> Option<&str> {
        self.font.as_deref()
    }

    /// Font size in points when specified.
    #[must_use]
    pub fn font_size(&self) -> Option<u16> {
        (self.points > 0).then_some(self.points)
    }

    /// Whether the run is bold.
    #[must_use]
    pub const fn bold(&self) -> bool {
        self.flags & 1 != 0
    }

    /// Whether the run is italic.
    #[must_use]
    pub const fn italic(&self) -> bool {
        self.flags & 2 != 0
    }

    /// Whether the run is underlined.
    #[must_use]
    pub const fn underline(&self) -> bool {
        self.flags & 4 != 0
    }
}

/// The byte layout of a validated character-format entry.
#[derive(Clone, Copy, Debug)]
pub(crate) enum Layout {
    Windows,
    Macintosh,
    Ppt95,
}

impl Layout {
    fn width(self) -> usize {
        match self {
            Self::Ppt95 => 44,
            Self::Windows | Self::Macintosh => 16,
        }
    }

    #[inline]
    fn unpack(self, entry: &[u8]) -> Packed {
        let count = [entry[0], entry[1], entry[2], entry[3]];
        let word = |at: usize| {
            let bytes = [entry[at], entry[at + 1]];
            match self {
                Self::Macintosh => u16::from_be_bytes(bytes),
                _ => u16::from_le_bytes(bytes),
            }
        };
        let (index, step) = if matches!(self, Self::Ppt95) {
            (20, 4)
        } else {
            (4, 2)
        };
        Packed {
            length: if matches!(self, Self::Macintosh) {
                u32::from_be_bytes(count)
            } else {
                u32::from_le_bytes(count)
            },
            font: word(index),
            size: word(index + step),
            flags: word(index + step * 2),
        }
    }
}

#[derive(Clone, Copy)]
pub(super) struct Packed {
    length: u32,
    font: u16,
    size: u16,
    flags: u16,
}

pub(super) type Pool = Arc<std::sync::OnceLock<Tables>>;

/// Sealed regular streams stay in place. Fragmented streams can be much
/// larger than their text, so only compact entries survive the initial read.
pub(super) struct Tables {
    stream: Option<litchi_cfb::ContiguousStream>,
    fonts: Vec<super::Font>,
    compact: Vec<Packed>,
    text: String,
}

impl Decoder {
    pub(crate) fn seal(
        self,
        stream: Option<litchi_cfb::ContiguousStream>,
    ) -> crate::leniency::ToleranceReport {
        let _ = self.pool.set(Tables {
            stream,
            fonts: self.fonts,
            compact: self.compact,
            text: self.text,
        });
        self.report
    }
}

#[derive(Clone)]
pub(crate) struct Runs {
    pool: Pool,
    layout: Option<Layout>,
    offset: u32,
    pub(super) count: u32,
    cache: std::sync::OnceLock<Box<[CharacterRun]>>,
}

impl std::fmt::Debug for Runs {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("Runs")
            .field("count", &self.count)
            .finish_non_exhaustive()
    }
}

impl Runs {
    pub(crate) fn text(&self, range: &std::ops::Range<u32>) -> &str {
        let tables = self
            .pool
            .get()
            .expect("the reader seals the text pool before returning slides");
        &tables.text[range.start as usize..range.end as usize]
    }

    pub(super) fn iter(&self, end: usize) -> impl Iterator<Item = CharacterRun> + '_ {
        let tables = self
            .pool
            .get()
            .expect("the reader seals the run pool before returning slides");
        let mut start = 0;
        (0..self.count as usize).filter_map(move |i| {
            let packed = if let Some(layout) = self.layout {
                let bytes = tables.stream.as_ref()?.as_ref();
                let at = self.offset as usize + i * layout.width();
                layout.unpack(&bytes[at..at + layout.width()])
            } else {
                tables.compact[self.offset as usize + i]
            };
            let next = if i + 1 == self.count as usize {
                end
            } else {
                (start + packed.length as usize).min(end)
            };
            let range = start..next;
            start = next;
            (!range.is_empty()).then(|| CharacterRun {
                range,
                font_index: packed.font,
                font: tables
                    .fonts
                    .get(usize::from(packed.font))
                    .and_then(|font| font.name.clone()),
                points: packed.size,
                flags: packed.flags,
            })
        })
    }

    pub(crate) fn get(&self, end: usize) -> &[CharacterRun] {
        if self.count == 0 {
            return &[];
        }
        self.cache.get_or_init(|| self.iter(end).collect())
    }

    #[cfg(test)]
    pub(super) fn is_expanded(&self) -> bool {
        self.cache.get().is_some()
    }
}

pub(crate) struct RichText {
    pub(crate) breaks: usize,
    pub(crate) text: std::ops::Range<u32>,
    pub(crate) runs: Runs,
}

impl RichText {
    /// Coverage and entry sizes have been checked before this projection.
    /// Store offsets alone whenever source byte counts still identify the
    /// decoded run boundaries.
    pub(crate) fn read(
        decoder: &mut Decoder,
        bytes: &[u8],
        table: &[u8],
        layout: Layout,
    ) -> Result<Self> {
        let width = layout.width();
        let count = table.len() / width;
        let mut text = std::mem::take(&mut decoder.text);
        let begin = text.len();
        text.try_reserve(bytes.len())
            .map_err(|_| Error::AllocationFailed("shape text"))?;
        let offset = (table.as_ptr() as usize)
            .checked_sub(decoder.stream_start)
            .filter(|_| decoder.stream_start != 0)
            .and_then(|n| u32::try_from(n).ok());
        let mut native = offset.is_some();
        let compact_start = decoder.compact.len();
        let document = decoder.code_page;
        let fallback = super::Font::default();
        let fonts = &decoder.fonts;
        let font = |index: u16| fonts.get(usize::from(index)).unwrap_or(&fallback);
        // A text box owns its decoder. A new box must never consume an
        // incomplete character from the preceding box.
        let mut active = document;
        let mut joined = None;
        let mut remaining = bytes;
        let mut breaks = 0;
        for (index, entry) in table.chunks_exact(width).enumerate() {
            let mut packed = layout.unpack(entry);
            let source = remaining;
            let (part, rest) = remaining.split_at(packed.length as usize);
            remaining = rest;
            let before = text.len();
            let face = font(packed.font);
            if let Some(map) = face.glyphs {
                joined = None;
                text.try_reserve(part.len().saturating_mul(4))
                    .map_err(|_| Error::AllocationFailed("symbol text"))?;
                for byte in part {
                    if let Some(c) = normalize(map(*byte)) {
                        breaks += usize::from(matches!(c, '\n' | '\x0b'));
                        text.push(c);
                    }
                }
            } else {
                let page = face.code_page(document);
                if page != active {
                    joined = None;
                    active = page;
                }
                // Leading ASCII chunks have no pending bytes. Once a stream
                // starts, even an ASCII byte may complete a character.
                let join = count > 1
                    && matches!(page.id(), 932 | 936 | 949 | 950)
                    && (joined.is_some() || !part.is_ascii());
                let (decoded, malformed) = if join {
                    // Stream one contiguous group of ordinary runs. The codec
                    // buffers incomplete characters, so the output length at
                    // each step gives a UTF-8 boundary even for split bytes.
                    let chunks = joined.get_or_insert_with(|| {
                        let mut source = source;
                        let entries = table[index * width..].chunks_exact(width);
                        page.recover_chunks(entries.map_while(move |entry| {
                            let run = layout.unpack(entry);
                            let face = font(run.font);
                            // End the stream here so the codec flushes a
                            // pending lead byte under its original page.
                            if face.glyphs.is_some() || face.code_page(document) != page {
                                return None;
                            }
                            let (bytes, rest) = source.split_at(run.length as usize);
                            source = rest;
                            Some(bytes)
                        }))
                    });
                    let (text, malformed) = chunks.next().ok_or_else(|| {
                        Error::Corrupted("incomplete legacy character run".to_owned())
                    })?;
                    (std::borrow::Cow::Owned(text), malformed)
                } else {
                    page.recover(part)
                };
                if malformed {
                    decoder.report.record(decoder.malformed, page.id());
                }
                if decoded.len() > part.len() {
                    text.try_reserve(decoded.len())
                        .map_err(|_| Error::AllocationFailed("shape text"))?;
                }
                let mut copied = 0;
                for (at, &b) in decoded.as_bytes().iter().enumerate() {
                    if b < b' ' && b != b'\t' {
                        text.push_str(&decoded[copied..at]);
                        if let Some(c) = normalize(char::from(b)) {
                            breaks += 1;
                            text.push(c);
                        }
                        copied = at + 1;
                    }
                }
                text.push_str(&decoded[copied..]);
            }
            if native && text.len() - before != packed.length as usize && index + 1 < count {
                native = false;
                decoder
                    .compact
                    .try_reserve(count)
                    .map_err(|_| Error::AllocationFailed("legacy run offsets"))?;
                decoder.compact.extend(
                    table[..index * width]
                        .chunks_exact(width)
                        .map(|chunk| layout.unpack(chunk)),
                );
            }
            if !native {
                packed.length = (text.len() - before) as u32;
                decoder
                    .compact
                    .try_reserve(1)
                    .map_err(|_| Error::AllocationFailed("legacy run offsets"))?;
                decoder.compact.push(packed);
            }
        }
        text.truncate(begin + text[begin..].trim_end_matches('\n').len());
        let range = begin as u32..text.len() as u32;
        decoder.text = text;
        let runs = Runs {
            pool: Arc::clone(&decoder.pool),
            layout: native.then_some(layout),
            offset: if native {
                offset.unwrap_or_default()
            } else {
                compact_start as u32
            },
            count: count as u32,
            cache: std::sync::OnceLock::new(),
        };
        Ok(Self {
            breaks,
            text: range,
            runs,
        })
    }
}

fn normalize(c: char) -> Option<char> {
    match c {
        '\r' => Some('\n'),
        '\t' | '\n' | '\x0b' | ' '.. => Some(c),
        _ => None,
    }
}

pub(super) fn read(
    walk: &mut Walk<'_>,
    record: &Record,
    depth: usize,
    decoder: &mut Decoder,
) -> Result<RichText> {
    let mut chars = None;
    let mut tables = [None; 3];
    let mut children = walk.cursor(record, depth)?;
    while let Some(child) = children.next(walk)? {
        match child.record_type {
            records::TEXT_CHARS => {
                if child.instance != 0 || child.reference != 53 || chars.replace(child).is_some() {
                    return Err(records::corrupt(
                        child.offset,
                        "invalid or duplicate text data",
                    ));
                }
            },
            records::RUN_TABLE => {
                let index = match child.reference {
                    records::CHARACTER_FORMAT => 0,
                    records::PARAGRAPH_FORMAT => 1,
                    records::FIELD_FORMAT => 2,
                    _ => return Err(records::corrupt(child.offset, "unknown text run table")),
                };
                let mut entries = walk.cursor(&child, depth + 1)?;
                let invalid = || records::corrupt(child.offset, "invalid text run table");
                let data = entries.next(walk)?.ok_or_else(invalid)?;
                if data.record_type != records::TEXT_CHARS
                    || data.reference != child.reference
                    || data.instance != 0
                    || tables[index].replace(data).is_some()
                    || entries.next(walk)?.is_some()
                {
                    return Err(invalid());
                }
            },
            _ => {},
        }
    }
    let missing = || records::corrupt(record.offset, "incomplete text or run tables");
    let bytes = chars.ok_or_else(missing)?.payload(walk)?;
    let [Some(styles), Some(paragraphs), Some(fields)] = tables else {
        return Err(missing());
    };
    // Entries consist of a byte count and a typed atom. Each table covers
    // the original bytes independently, even for an empty text body.
    validate::<72>(walk, &paragraphs, records::PARAGRAPH_ATOM, bytes.len())?;
    validate::<24>(walk, &fields, records::FIELD_ATOM, bytes.len())?;
    let data = validate::<44>(walk, &styles, records::CHARACTER_ATOM, bytes.len())?;
    let result = RichText::read(decoder, &bytes, &data, Layout::Ppt95)?;
    walk.charge(result.breaks)?;
    Ok(result)
}

#[inline]
fn validate<'a, const SIZE: usize>(
    walk: &mut Walk<'a>,
    table: &Record,
    atom: u32,
    length: usize,
) -> Result<std::borrow::Cow<'a, [u8]>> {
    let bad = || records::corrupt(table.offset, "invalid text run header or coverage");
    let data = table.payload(walk)?;
    let (runs, remainder) = data.as_chunks::<SIZE>();
    if !remainder.is_empty() || runs.len() > length {
        return Err(bad());
    }
    walk.charge(runs.len())?;
    let mut remaining = length;
    for entry in runs {
        let field = |at: usize| {
            u32::from_le_bytes([entry[at], entry[at + 1], entry[at + 2], entry[at + 3]])
        };
        let covered = field(0) as usize;
        if covered == 0
            || covered > remaining
            || field(4) != atom
            || field(8) != 0
            || field(12) as usize != SIZE - 20
        {
            return Err(bad());
        }
        remaining -= covered;
    }
    if remaining != 0 {
        return Err(bad());
    }
    Ok(data)
}
