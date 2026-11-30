//! Word 6.0/95 text: the piece table and 8-bit character decoding.
//!
//! Word 6.0/95 store every character as one byte. A fast-saved (complex)
//! document lists its text pieces in a CLX whose `Pcd.fc` is a plain byte
//! offset; a fully saved one keeps its text contiguously from `fcMin`. The
//! byte's character set is the one of the run's font, as LibreOffice's
//! `SwWW8ImplReader::GetCurrentCharSet` resolves it for versions 6 and 7:
//! a Windows ANSI (0) or Macintosh (77) font uses the document code page,
//! the Symbol character set (2) maps into the U+F0xx private-use block that
//! Word 97 stores symbol characters in, and any other font character set
//! selects its Windows code page.

use std::collections::HashMap;

use super::Defect;
use super::fib::Fib;
use super::lower::Report;
use crate::package::{Error, Result};

/// The CLX is at [MS-DOC] `FibRgFcLcb97` index 33 (`fcClx`).
const CLX_POINTER: usize = 33;

/// One text piece.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct Piece {
    pub(super) cp_start: u32,
    pub(super) cp_end: u32,
    /// The piece's first byte in `WordDocument`.
    pub(super) fc: u32,
    /// The `Pcd` flags word, kept for the lowered descriptor.
    pub(super) flags: u16,
    /// The piece's property modifier (`Prm`).
    pub(super) prm: u16,
}

impl Piece {
    pub(super) const fn len(&self) -> u32 {
        self.cp_end - self.cp_start
    }
}

/// The text pieces and the property groups their modifiers name.
#[derive(Debug, Default)]
pub(super) struct PieceTable {
    pub(super) pieces: Vec<Piece>,
    /// The Word 6 `grpprl` of each `Prc`, in order.
    pub(super) groups: Vec<Vec<u8>>,
}

impl PieceTable {
    /// Read the piece table, or the single implicit piece of a fully saved
    /// document.
    pub(super) fn parse(fib: &Fib, word_document: &[u8]) -> Result<Self> {
        let table = match fib.table(word_document, CLX_POINTER) {
            Some(clx) => Self::parse_clx(clx)?,
            None => {
                let start = fib.text_start();
                let end = fib.text_end().max(start);
                Self {
                    pieces: vec![Piece {
                        cp_start: 0,
                        cp_end: end - start,
                        fc: start,
                        flags: 0,
                        prm: 0,
                    }],
                    groups: Vec::new(),
                }
            },
        };
        // Fast-saved pieces may share a few bytes (a reused paragraph mark),
        // but every character is a stream byte: a table that lists more
        // characters than the stream holds repeats text without bound.
        if u64::from(table.character_count()) > word_document.len() as u64 {
            return Err(Error::Corrupted(format!(
                "Word 6 piece table lists {} characters in a {}-byte WordDocument",
                table.character_count(),
                word_document.len()
            )));
        }
        for piece in &table.pieces {
            let end = u64::from(piece.fc) + u64::from(piece.len());
            if end > word_document.len() as u64 {
                return Err(Error::Corrupted(format!(
                    "Word 6 text piece at CP {} (fc {}) extends beyond WordDocument",
                    piece.cp_start, piece.fc
                )));
            }
        }
        Ok(table)
    }

    fn parse_clx(clx: &[u8]) -> Result<Self> {
        let corrupted = |what: &str| Error::Corrupted(format!("Word 6 CLX {what}"));
        let mut groups = Vec::new();
        let mut offset = 0usize;
        while clx.get(offset) == Some(&0x01) {
            let size = clx
                .get(offset + 1..offset + 3)
                .map(|bytes| usize::from(u16::from_le_bytes([bytes[0], bytes[1]])))
                .ok_or_else(|| corrupted("property group is truncated"))?;
            let group = clx
                .get(offset + 3..offset + 3 + size)
                .ok_or_else(|| corrupted("property group is truncated"))?;
            groups.push(group.to_vec());
            offset += 3 + size;
        }
        if clx.get(offset) != Some(&0x02) {
            return Err(corrupted("has no piece descriptor table"));
        }
        let size = clx
            .get(offset + 1..offset + 5)
            .map(|bytes| u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
            .and_then(|size| usize::try_from(size).ok())
            .ok_or_else(|| corrupted("piece descriptor table is truncated"))?;
        let plc = clx
            .get(offset + 5..offset + 5 + size)
            .ok_or_else(|| corrupted("piece descriptor table is truncated"))?;
        if plc.len() < 16 || (plc.len() - 4) % 12 != 0 {
            return Err(corrupted("piece descriptor table has a partial entry"));
        }
        let count = (plc.len() - 4) / 12;
        let cp = |index: usize| {
            let at = index * 4;
            u32::from_le_bytes([plc[at], plc[at + 1], plc[at + 2], plc[at + 3]])
        };
        let mut pieces = Vec::with_capacity(count);
        for index in 0..count {
            let (cp_start, cp_end) = (cp(index), cp(index + 1));
            if cp_end < cp_start {
                return Err(corrupted("character positions decrease"));
            }
            let pcd = &plc[(count + 1) * 4 + index * 8..(count + 1) * 4 + index * 8 + 8];
            pieces.push(Piece {
                cp_start,
                cp_end,
                flags: u16::from_le_bytes([pcd[0], pcd[1]]),
                fc: u32::from_le_bytes([pcd[2], pcd[3], pcd[4], pcd[5]]),
                prm: u16::from_le_bytes([pcd[6], pcd[7]]),
            });
        }
        Ok(Self { pieces, groups })
    }

    /// The total character count the pieces cover.
    pub(super) fn character_count(&self) -> u32 {
        self.pieces.last().map_or(0, |piece| piece.cp_end)
    }
}

/// The character set a text byte is decoded with.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(super) enum Charset {
    /// A single-byte Windows or Macintosh code page.
    Page(u32),
    /// The Symbol character set: U+F000 plus the byte.
    Symbol,
}

/// The ANSI code page of a Windows language identifier's primary language,
/// following the [MS-LCID] language assignments of the Windows ANSI pages.
pub(super) fn language_code_page(lid: u16) -> u32 {
    match lid & 0x03FF {
        // Arabic, Farsi, Urdu.
        0x01 | 0x20 | 0x29 => 1256,
        // Bulgarian, Russian, Ukrainian, Belarusian, Macedonian.
        0x02 | 0x19 | 0x22 | 0x23 | 0x2F => 1251,
        // Serbian: Cyrillic sublanguages use 1251, Latin ones 1250.
        0x1A if matches!(lid >> 10, 3 | 7) => 1251,
        // Czech, Hungarian, Polish, Romanian, Croatian/Serbian Latin,
        // Slovak, Albanian, Slovenian.
        0x05 | 0x0E | 0x15 | 0x18 | 0x1A | 0x1B | 0x1C | 0x24 => 1250,
        0x08 => 1253,
        0x0D => 1255,
        0x1E => 874,
        0x1F => 1254,
        // Estonian, Latvian, Lithuanian.
        0x25..=0x27 => 1257,
        0x2A => 1258,
        // Chinese, Japanese and Korean text in a document without the Far
        // East flag is single-byte; double-byte fonts are recorded.
        _ => 1252,
    }
}

/// The decoding a font with Windows character set `chs` selects, or `None`
/// for the code page of the document language. A Macintosh-character-set
/// font (77) uses the document text character set `text`.
pub(super) fn font_charset(
    chs: u8,
    text: Charset,
    location: u32,
    report: &mut Report,
) -> Option<Charset> {
    Some(match chs {
        0 | 1 => return None,
        77 => text,
        2 => Charset::Symbol,
        128 | 129 | 130 | 134 | 136 => {
            report.record(Defect::FontCharacterSet, location);
            return None;
        },
        161 => Charset::Page(1253),
        162 => Charset::Page(1254),
        163 => Charset::Page(1258),
        177 => Charset::Page(1255),
        178 => Charset::Page(1256),
        186 => Charset::Page(1257),
        204 => Charset::Page(1251),
        222 => Charset::Page(874),
        238 => Charset::Page(1250),
        _ => return None,
    })
}

/// The decoding a run's own `sprmCChse` character set selects.
pub(super) fn run_charset(chse: u16, language: Charset) -> Charset {
    match chse {
        0x0100 => Charset::Page(10000),
        value => u8::try_from(value)
            .ok()
            .and_then(|chs| font_charset(chs, language, 0, &mut Report::default()))
            .unwrap_or(language),
    }
}

/// Per-character-set byte-to-UTF-16 tables, built on first use.
#[derive(Debug, Default)]
pub(super) struct Decoder {
    tables: HashMap<Charset, [u16; 256]>,
}

impl Decoder {
    /// The UTF-16 code unit `byte` decodes to under `charset`.
    pub(super) fn table(&mut self, charset: Charset) -> &[u16; 256] {
        self.tables.entry(charset).or_insert_with(|| build(charset))
    }
}

fn build(charset: Charset) -> [u16; 256] {
    let mut table = [0u16; 256];
    for (byte, unit) in table.iter_mut().enumerate() {
        let value = u8::try_from(byte).unwrap_or(0);
        *unit = if value < 0x20 {
            // Control characters (paragraph and cell marks, field
            // delimiters, special-character anchors) are code-page neutral.
            u16::from(value)
        } else {
            match charset {
                Charset::Symbol => 0xF000 | u16::from(value),
                Charset::Page(page) => {
                    let codec = litchi_codepage::Page::new(page)
                        .unwrap_or(litchi_codepage::Page::WINDOWS_1252);
                    let byte = [value];
                    let text = codec.decode_lossy(&byte);
                    let mut units = text.encode_utf16();
                    match (units.next(), units.next()) {
                        (Some(unit), None) => unit,
                        _ => 0xFFFD,
                    }
                },
            }
        };
    }
    table
}
