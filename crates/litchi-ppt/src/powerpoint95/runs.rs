//! Both formats count runs in encoded bytes. Convert those counts to UTF-8
//! ranges during decoding so consumers need never rescan a text prefix.

use std::sync::Arc;

use super::{Decoder, Record, Walk, records};
use crate::package::{Error, Result};

/// Character formatting over a range of a shape's text.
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

#[derive(Default)]
pub(crate) struct RichText {
    pub(crate) text: String,
    pub(crate) runs: Vec<CharacterRun>,
}

impl RichText {
    pub(crate) fn append(
        &mut self,
        decoder: &mut Decoder,
        bytes: &[u8],
        font_index: u16,
        points: u16,
        flags: u16,
    ) -> Result<()> {
        let start = self.text.len();
        if let Some(map) = decoder.glyphs(font_index) {
            self.text
                .try_reserve(bytes.len().saturating_mul(3))
                .map_err(|_| Error::AllocationFailed("symbol text"))?;
            self.text
                .extend(bytes.iter().copied().map(map).filter_map(normalize));
        } else {
            self.append_text(decoder, bytes)?;
        }
        if start != self.text.len() {
            self.runs
                .try_reserve(1)
                .map_err(|_| Error::AllocationFailed("character runs"))?;
            self.runs.push(CharacterRun {
                range: start..self.text.len(),
                font_index,
                font: decoder.fonts.get(&font_index).cloned(),
                points,
                flags,
            });
        }
        Ok(())
    }

    fn append_text(&mut self, decoder: &mut Decoder, bytes: &[u8]) -> Result<()> {
        let decoded = decoder.decode(bytes);
        self.text
            .try_reserve(decoded.len())
            .map_err(|_| Error::AllocationFailed("shape text"))?;
        self.text.extend(decoded.chars().filter_map(normalize));
        Ok(())
    }

    pub(crate) fn finish(mut self) -> Self {
        let end = self.text.trim_end_matches('\n').len();
        self.text.truncate(end);
        while self.runs.last().is_some_and(|run| run.range.start >= end) {
            self.runs.pop();
        }
        if let Some(run) = self.runs.last_mut() {
            run.range.end = end;
        }
        self
    }
}

pub(crate) fn break_count(bytes: &[u8]) -> usize {
    bytes
        .iter()
        .filter(|&&b| matches!(b, b'\r' | b'\n' | b'\x0b'))
        .count()
}

fn normalize(c: char) -> Option<char> {
    match c {
        '\r' => Some('\n'),
        '\t' | '\n' | '\x0b' | ' '.. => Some(c),
        _ => None,
    }
}

pub(super) fn read<'a>(
    walk: &mut Walk<'a>,
    record: &Record<'a>,
    depth: usize,
    decoder: &mut Decoder,
) -> Result<RichText> {
    let mut chars = None;
    let mut tables = [None; 3];
    let mut children = walk.cursor(record, depth)?;
    while let Some(child) = children.next(walk)? {
        match child.record_type {
            records::TEXT_CHARS => {
                if child.instance != 0
                    || child.reference != 53
                    || chars.replace(child.payload).is_some()
                {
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
    let bytes = chars.ok_or_else(missing)?;
    let [Some(styles), Some(paragraphs), Some(fields)] = tables else {
        return Err(missing());
    };
    // Entries consist of a byte count and a typed atom. Each table covers
    // the original bytes independently, even for an empty text body.
    validate::<72>(walk, &paragraphs, records::PARAGRAPH_ATOM, bytes.len())?;
    validate::<24>(walk, &fields, records::FIELD_ATOM, bytes.len())?;
    validate::<44>(walk, &styles, records::CHARACTER_ATOM, bytes.len())?;
    walk.charge(break_count(bytes))?;
    let mut out = RichText::default();
    let mut start = 0;
    for entry in styles.payload.as_chunks::<44>().0 {
        let word = |at: usize| u16::from_le_bytes([entry[at], entry[at + 1]]);
        let end = start + u32::from_le_bytes([entry[0], entry[1], entry[2], entry[3]]) as usize;
        out.append(decoder, &bytes[start..end], word(20), word(24), word(28))?;
        start = end;
    }
    Ok(out.finish())
}

#[inline]
fn validate<const SIZE: usize>(
    walk: &mut Walk<'_>,
    table: &Record<'_>,
    atom: u32,
    length: usize,
) -> Result<()> {
    let bad = || records::corrupt(table.offset, "invalid text run header or coverage");
    let (runs, remainder) = table.payload.as_chunks::<SIZE>();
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
    Ok(())
}
