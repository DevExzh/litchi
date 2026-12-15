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
) -> Result<Option<RichText>> {
    let mut chars = None;
    let mut styles = None;
    for child in walk.children(record, depth)? {
        if child.record_type == records::TEXT_CHARS && chars.replace(child.payload).is_some() {
            return Err(records::corrupt(child.offset, "duplicate character data"));
        }
        if child.record_type == records::RUN_TABLE && child.reference == records::CHARACTER_FORMAT {
            let entries = walk.children(&child, depth + 1)?;
            let [data] = entries.as_slice() else {
                return Err(records::corrupt(child.offset, "invalid character table"));
            };
            if data.record_type != records::TEXT_CHARS || styles.replace(*data).is_some() {
                return Err(records::corrupt(
                    child.offset,
                    "invalid character data table",
                ));
            }
        }
    }
    let Some(mut bytes) = chars else {
        if styles.is_some() {
            return Err(records::corrupt(
                record.offset,
                "character table without text",
            ));
        }
        return Ok(None);
    };
    // Each break may create a distinct paragraph or run in an export.
    walk.charge(break_count(bytes))?;
    let mut out = RichText::default();
    if let Some(data) = styles {
        // Each run is a length followed by a 16-byte record header and
        // the 24-byte character properties atom.
        let error = || records::corrupt(data.offset, "invalid character run or text coverage");
        let entries = data.payload.chunks_exact(44);
        if !entries.remainder().is_empty() {
            return Err(error());
        }
        for entry in entries {
            walk.charge(1)?;
            let word = |at: usize| u16::from_le_bytes([entry[at], entry[at + 1]]);
            let field = |at| u32::from(word(at)) | (u32::from(word(at + 2)) << 16);
            if field(4) != records::CHARACTER_ATOM || field(12) != 24 {
                return Err(error());
            }
            let length = usize::try_from(field(0)).map_err(|_| error())?;
            let (run, rest) = bytes.split_at_checked(length).ok_or_else(error)?;
            out.append(decoder, run, word(20), word(24), word(28))?;
            bytes = rest;
        }
        if !bytes.is_empty() {
            return Err(error());
        }
    } else {
        out.append_text(decoder, bytes)?;
    }
    Ok(Some(out.finish()))
}
