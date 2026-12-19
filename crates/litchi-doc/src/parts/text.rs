/// Text extraction from DOC files.
///
/// This module handles extracting text from the binary structures in DOC files.
/// Text in DOC files is stored in a complex way:
/// - The actual text bytes are in the `WordDocument` stream
/// - A "Piece Table" (CLX structure) in the Table stream maps character positions to file positions
/// - Text can be in either 8-bit (Windows-1252) or 16-bit (UTF-16LE) format
use super::super::package::{Error as PackageError, Result};
use super::fib::FileInformationBlock;
use litchi_core::binary::{read_u16_le, read_u32_le};
use std::sync::{Arc, OnceLock};

/// Project stored Word breaks into plain text. A manual line break becomes LF.
/// A page, section or column break becomes CR, Word's paragraph separator.
/// Each substitution preserves UTF-16 character positions.
#[must_use]
pub fn plain_text_breaks(text: &str) -> std::borrow::Cow<'_, str> {
    fn is_break(byte: u8) -> bool {
        matches!(byte, 0x0b | 0x0c | 0x0e)
    }

    // Only ASCII separators match, so every cut is at a UTF-8 boundary.
    // Reduce a fixed-size block at once to vectorize the common no-break case.
    let (blocks, tail) = text.as_bytes().as_chunks::<32>();
    let first = blocks
        .iter()
        .position(|block| block.iter().fold(false, |found, &b| found | is_break(b)));
    let start = first.map_or(text.len() - tail.len(), |index| index * 32);
    let mut marks = text.as_bytes()[start..]
        .iter()
        .enumerate()
        .filter(|&(_, &byte)| is_break(byte))
        .peekable();
    if marks.peek().is_none() {
        return std::borrow::Cow::Borrowed(text);
    }
    let mut output = String::with_capacity(text.len());
    let mut copied = 0;
    for (offset, &mark) in marks {
        let at = start + offset;
        output.push_str(&text[copied..at]);
        output.push(if mark == 0x0b { '\n' } else { '\r' });
        copied = at + 1;
    }
    output.push_str(&text[copied..]);
    std::borrow::Cow::Owned(output)
}

/// Display stored Word text in a paragraph, run or node. Manual, page,
/// section and column breaks and stored paragraph marks are represented by LF.
#[must_use]
pub fn display_text_breaks(text: &str) -> std::borrow::Cow<'_, str> {
    if text.contains(['\x0b', '\x0c', '\x0e', '\r']) {
        std::borrow::Cow::Owned(text.chars().map(display_text_char).collect())
    } else {
        std::borrow::Cow::Borrowed(text)
    }
}

pub(crate) fn display_text_char(c: char) -> char {
    match c {
        '\x0b' | '\x0c' | '\x0e' | '\r' => '\n',
        other => other,
    }
}

/// Size of a `PieceDescriptor` in bytes (8 bytes as per Apache POI)
pub const PIECE_DESCRIPTOR_SIZE: usize = 8;

/// Bytes per UTF-16LE code unit, for sizing a non-ANSI piece's text run.
const UTF16_CODE_UNIT_BYTES: usize = 2;

/// CLX (Compound Line Extension) parsing utilities.
///
/// Based on Apache POI's `PlexOfCps` implementation, the CLX structure is a
/// Property List with Character Positions (PLCF) that contains:
/// - 4-byte count of entries
/// - For each entry: 4 bytes (CP start) + 4 bytes (CP end) + 8 bytes (`PieceDescriptor`)
/// - Total: (count + 1) * 4 + count * 8 bytes
///
/// Text extractor for DOC files.
///
/// Handles the complex text extraction process from DOC binary structures.
pub struct TextExtractor {
    /// The extracted text
    text: Arc<String>,
    units: usize,
    cp_to_byte: OnceLock<Arc<CpOffsets>>,
}

/// UTF-8 offsets of UTF-16 code units. ASCII positions are their own byte
/// offsets. Elsewhere, one absolute offset per block suffices because 256
/// code units occupy at most 768 UTF-8 bytes.
pub(crate) struct CpOffsets {
    pub(crate) units: usize,
    bases: Vec<usize>,
    relative: Vec<u16>,
}

impl CpOffsets {
    const BLOCK: usize = 256;

    pub(crate) fn new(text: &str, units: usize) -> Self {
        let mut map = Self {
            units,
            bases: Vec::new(),
            relative: Vec::new(),
        };
        if text.len() == units {
            return map;
        }
        map.bases.reserve_exact(units / Self::BLOCK + 1);
        map.relative.reserve_exact(units + 1);
        let mut base = 0;
        let mut push = |map: &mut Self, byte: usize| {
            if map.relative.len().is_multiple_of(Self::BLOCK) {
                map.bases.push(byte);
                base = byte;
            }
            map.relative.push((byte - base) as u16);
        };
        let mut rest = text;
        while !rest.is_empty() {
            let start = text.len() - rest.len();
            // Most blocks of a mixed document can still be entirely ASCII.
            // In those blocks each byte occupies exactly one UTF-16 unit.
            if map.relative.len().is_multiple_of(Self::BLOCK)
                && rest
                    .as_bytes()
                    .first_chunk::<{ Self::BLOCK }>()
                    .is_some_and(|block| block.is_ascii())
            {
                map.bases.push(start);
                map.relative.extend(0..Self::BLOCK as u16);
                rest = &rest[Self::BLOCK..];
                continue;
            }
            let mut chars = rest.char_indices();
            for (offset, ch) in chars.by_ref() {
                push(&mut map, start + offset);
                if ch.len_utf16() == 2 {
                    // A pair straddling a block boundary uses the same
                    // absolute offset on both sides.
                    push(&mut map, start + offset);
                }
                if map.relative.len().is_multiple_of(Self::BLOCK) {
                    break;
                }
            }
            rest = chars.as_str();
        }
        push(&mut map, text.len());
        map
    }

    /// Byte offset at a CP in 0..=units, including the final boundary.
    #[inline]
    pub(crate) fn offset(&self, cp: usize) -> usize {
        if self.relative.is_empty() {
            cp
        } else {
            self.bases[cp / Self::BLOCK] + usize::from(self.relative[cp])
        }
    }
}

impl TextExtractor {
    /// Create a new `TextExtractor` and extract text.
    ///
    /// # Arguments
    ///
    /// * `fib` - The File Information Block
    /// * `word_document` - The `WordDocument` stream
    /// * `table_stream` - The Table stream (0Table or 1Table)
    pub fn new(
        fib: &FileInformationBlock,
        word_document: &[u8],
        table_stream: &[u8],
    ) -> Result<Self> {
        Self::extract_text_from_pieces(fib, word_document, table_stream)
    }

    fn from_units(units: &[u16]) -> Self {
        // One extra byte above ASCII and another above U+07FF. This is
        // exact except for valid surrogate pairs, which need four bytes
        // together instead of three per replacement character.
        let capacity = units
            .iter()
            .map(|&unit| 1 + usize::from(unit >= 0x80) + usize::from(unit >= 0x800))
            .sum();
        let mut bytes = vec![0; capacity];
        let (read, written) = encoding_rs::mem::convert_utf16_to_utf8_partial(units, &mut bytes);
        debug_assert_eq!(read, units.len());
        bytes.truncate(written);
        let text = String::from_utf8(bytes).expect("the UTF-16 decoder emits valid UTF-8");
        Self::from_text(text, units.len())
    }

    fn from_text(text: String, units: usize) -> Self {
        Self {
            text: Arc::new(text),
            units,
            cp_to_byte: OnceLock::new(),
        }
    }

    /// Extract all text from the document.
    pub fn extract_all_text(&self) -> Result<String> {
        Ok(plain_text_breaks(&self.text).into_owned())
    }

    /// Borrow the stored text, including its native Word break characters.
    #[inline]
    #[must_use]
    pub fn text(&self) -> &str {
        &self.text
    }

    /// Share the decoded text with semantic readers without copying it.
    pub(crate) fn text_shared(&self) -> Arc<String> {
        Arc::clone(&self.text)
    }

    /// Share the UTF-16 CP boundary map with semantic readers without rebuilding it.
    pub(crate) fn cp_to_byte_shared(&self) -> Arc<CpOffsets> {
        Arc::clone(self.offsets())
    }

    fn offsets(&self) -> &Arc<CpOffsets> {
        self.cp_to_byte
            .get_or_init(|| Arc::new(CpOffsets::new(&self.text, self.units)))
    }

    /// Extract text for a specific character position (CP) range.
    ///
    /// This is used for subdocument text extraction (headers, footnotes, etc.)
    /// where the text occupies a known CP range within the full document text.
    ///
    /// # Arguments
    ///
    /// * `start_cp` - Starting character position (inclusive)
    /// * `end_cp` - Ending character position (exclusive)
    ///
    /// # Returns
    ///
    /// Text for the given UTF-16 CP range, or an empty string if out of bounds.
    ///
    /// MS-DOC ranges must not split a UTF-16 surrogate pair. Such malformed ranges return an
    /// empty slice because Rust strings cannot represent an isolated surrogate code unit.
    #[must_use]
    pub fn text_at_range(&self, start_cp: u32, end_cp: u32) -> &str {
        let start = (start_cp as usize).min(self.units);
        let end = (end_cp as usize).min(self.units);
        if start >= end {
            return "";
        }
        let offsets = self.offsets();
        let (from, to) = (offsets.offset(start), offsets.offset(end));
        if (start > 0 && from == offsets.offset(start - 1)) || to == offsets.offset(end - 1) {
            return "";
        }
        &self.text[from..to]
    }

    /// Whether a UTF-16 character position maps to a Rust string boundary.
    pub(crate) fn is_cp_boundary(&self, cp: u32) -> bool {
        let cp = cp as usize;
        cp <= self.units && (cp == 0 || self.offsets().offset(cp) != self.offsets().offset(cp - 1))
    }

    #[cfg(test)]
    fn build_cp_to_byte_map(text: &str) -> Vec<usize> {
        let mut cp_to_byte = Vec::with_capacity(text.encode_utf16().count() + 1);
        for (offset, ch) in text.char_indices() {
            for _ in 0..ch.len_utf16() {
                cp_to_byte.push(offset);
            }
        }
        cp_to_byte.push(text.len());
        cp_to_byte
    }

    /// Extract text using the piece table (CLX structure).
    ///
    /// The piece table maps character positions in the document to file positions
    /// in the `WordDocument` stream. This allows Word to efficiently handle insertions
    /// and deletions without rewriting the entire file.
    fn extract_text_from_pieces(
        fib: &FileInformationBlock,
        word_document: &[u8],
        table_stream: &[u8],
    ) -> Result<Self> {
        // Get the CLX (piece table) location from FIB
        // CLX is at FibRgFcLcb index 33 (fcClx, lcbClx) according to Apache POI's FIBFieldHandler
        let (clx_offset, clx_length) = fib
            .get_table_pointer(33)
            .ok_or_else(|| PackageError::Corrupted("CLX pointer not found in FIB".to_string()))?;

        if clx_length == 0 {
            // No piece table means text starts at offset 0x200 or 0x800
            // This is a simplified doc or Word 6.0 format
            return Ok(Self::extract_text_simple(word_document));
        }

        // Extract the CLX from the table stream
        let clx_offset = clx_offset as usize;
        let clx_length = clx_length as usize;

        if clx_offset >= table_stream.len() {
            return Err(PackageError::Corrupted(format!(
                "CLX offset {} is beyond table stream length {}",
                clx_offset,
                table_stream.len()
            )));
        }

        if clx_offset + clx_length > table_stream.len() {
            return Err(PackageError::Corrupted(format!(
                "CLX extends beyond table stream: offset={}, length={}, stream_len={}",
                clx_offset,
                clx_length,
                table_stream.len()
            )));
        }

        let clx_data = &table_stream[clx_offset..clx_offset + clx_length];

        // Try to parse the piece table from CLX
        match Self::parse_piece_table(clx_data, word_document) {
            Ok(text) if text.units != 0 => Ok(text),
            _ => {
                // If CLX parsing fails or returns empty, fall back to simple text extraction
                Ok(Self::extract_text_simple(word_document))
            },
        }
    }

    /// Parse the piece table from CLX data using Apache POI's `ComplexFileTable` logic.
    ///
    /// The CLX structure follows Apache POI's `ComplexFileTable` format:
    /// - Optional GRPPR L sections (type 0x01) for fast-saved files
    /// - `TEXT_PIECE_TABLE_TYPE` marker (0x02)
    /// - 4-byte size of the piece table data
    /// - The piece table data itself (`PlexOfCps` structure)
    fn parse_piece_table(clx_data: &[u8], word_document: &[u8]) -> Result<Self> {
        let mut offset = 0;

        // Skip GRPPR L sections (type 0x01) until we find the piece table
        while offset < clx_data.len() {
            if offset >= clx_data.len() {
                return Err(PackageError::Corrupted(
                    "Unexpected end of CLX data".to_string(),
                ));
            }

            let section_type = clx_data[offset];
            offset += 1;

            match section_type {
                0x01 => {
                    // GRPPR L section - skip it
                    if offset + 2 > clx_data.len() {
                        return Err(PackageError::Corrupted(
                            "GRPPR L section truncated".to_string(),
                        ));
                    }

                    let size = read_u16_le(clx_data, offset).unwrap_or(0) as usize;
                    offset += 2 + size;
                },
                0x02 => {
                    // TEXT_PIECE_TABLE_TYPE - this is the piece table
                    if offset + 4 > clx_data.len() {
                        return Err(PackageError::Corrupted(
                            "Piece table size field truncated".to_string(),
                        ));
                    }

                    let piece_table_size = read_u32_le(clx_data, offset).unwrap_or(0) as usize;
                    offset += 4;

                    if offset + piece_table_size > clx_data.len() {
                        return Err(PackageError::Corrupted(
                            "Piece table data truncated".to_string(),
                        ));
                    }

                    let piece_table_data = &clx_data[offset..offset + piece_table_size];

                    // Parse the piece table using PlexOfCps logic
                    let pieces = Self::parse_plex_of_cps(piece_table_data);

                    // Extract text from the parsed pieces
                    return Ok(Self::decode_pieces(pieces, word_document));
                },
                0x14 => {
                    // Document Properties Descriptor - contains document-wide properties
                    if offset + 2 > clx_data.len() {
                        return Err(PackageError::Corrupted(
                            "Document Properties section truncated".to_string(),
                        ));
                    }

                    let size = read_u16_le(clx_data, offset).unwrap_or(0) as usize;
                    offset += 2 + size;
                },
                _ => {
                    // For unknown section types, try to skip them gracefully
                    if offset + 2 <= clx_data.len() {
                        let size = read_u16_le(clx_data, offset).unwrap_or(0) as usize;
                        offset += 2 + size;
                    } else {
                        return Err(PackageError::Corrupted(format!(
                            "Unexpected CLX section type 0x{section_type:02X} at end of data"
                        )));
                    }
                },
            }
        }

        // If we reach here, no piece table was found in the CLX
        // Return empty string to trigger fallback
        Ok(Self::from_text(String::new(), 0))
    }

    pub(super) fn from_pieces(
        pieces: &[super::piece_table::TextPiece],
        word: &[u8],
    ) -> Option<Self> {
        let descriptors = pieces.iter().map(|piece| PieceDescriptor {
            cp_start: piece.cp_start,
            cp_end: piece.cp_end,
            file_pos: piece.fc as usize,
            is_ansi: !piece.is_unicode,
        });
        let text = Self::decode_pieces(descriptors, word);
        (text.units != 0).then_some(text)
    }

    fn decode_pieces(
        pieces: impl ExactSizeIterator<Item = PieceDescriptor> + Clone,
        word_document: &[u8],
    ) -> Self {
        if pieces.len() == 1
            && let Some(piece) = pieces.clone().next()
            && let Some((bytes, ansi)) = Self::piece_run(&piece, word_document)
        {
            let (encoding, units) = if ansi {
                (encoding_rs::WINDOWS_1252, bytes.len())
            } else {
                (encoding_rs::UTF_16LE, bytes.len() / UTF16_CODE_UNIT_BYTES)
            };
            let (text, _) = encoding.decode_without_bom_handling(bytes);
            return Self::from_text(text.into_owned(), units);
        }
        // A surrogate pair can cross a piece boundary. Decode the combined
        // code units once when assembling multiple pieces.
        let units = Self::extract_text_from_piece_descriptors(pieces, word_document);
        Self::from_units(&units)
    }

    /// The PlcPcd contains n+1 character positions followed by n descriptors.
    /// Read both arrays in place, including on the sizing pass. As before,
    /// only complete pieces count and a partial trailing record is ignored.
    fn parse_plex_of_cps(
        data: &[u8],
    ) -> impl ExactSizeIterator<Item = PieceDescriptor> + Clone + '_ {
        let count = data.len().saturating_sub(4) / (4 + PIECE_DESCRIPTOR_SIZE);
        let (cps, records) = data.split_at(((count + 1) * 4).min(data.len()));
        // Each start and end form a window over the same CP array. The
        // windows also bound the number of records consumed by zip.
        cps.as_chunks::<4>()
            .0
            .array_windows::<2>()
            .zip(records.as_chunks::<PIECE_DESCRIPTOR_SIZE>().0)
            .map(|([start, end], record)| {
                let [_, _, a, b, c, d, _, _] = *record;
                let fc = u32::from_le_bytes([a, b, c, d]);
                let is_ansi = fc & 0x4000_0000 != 0;
                // Compressed offsets are doubled and have bit 30 set.
                let file_pos = if is_ansi { (fc & !0x4000_0000) / 2 } else { fc };
                PieceDescriptor {
                    cp_start: u32::from_le_bytes(*start),
                    cp_end: u32::from_le_bytes(*end),
                    file_pos: file_pos as usize,
                    is_ansi,
                }
            })
    }

    /// Extract text from piece descriptors.
    ///
    /// Based on Apache POI's `TextPieceTable` logic, each piece descriptor maps
    /// a range of character positions (CP) to a location in the `WordDocument` stream.
    fn extract_text_from_piece_descriptors(
        pieces: impl Iterator<Item = PieceDescriptor> + Clone,
        word_document: &[u8],
    ) -> Vec<u16> {
        // The run contributed by each piece is a pure function of the piece and
        // the stream, so the exact output length is known before decoding and
        // the buffer never grows. The reservation is bounded by the bytes the
        // stream actually holds, not by the character counts the piece table
        // claims.
        let units = pieces
            .clone()
            .filter_map(|piece| Self::piece_run(&piece, word_document))
            .map(|(run, is_ansi)| {
                if is_ansi {
                    run.len()
                } else {
                    run.len() / UTF16_CODE_UNIT_BYTES
                }
            })
            .fold(0usize, usize::saturating_add);
        let mut text = Vec::with_capacity(units);

        for piece in pieces {
            let Some((run, is_ansi)) = Self::piece_run(&piece, word_document) else {
                continue;
            };
            if is_ansi {
                // 8-bit ANSI text (Windows-1252). Every Windows-1252 byte maps to
                // one BMP scalar, so the table yields exactly one code unit each.
                text.extend(run.iter().map(|&byte| WINDOWS_1252_TO_UTF16[byte as usize]));
            } else {
                // 16-bit Unicode (UTF-16LE), already truncated to whole pairs.
                text.extend(
                    run.as_chunks::<2>()
                        .0
                        .iter()
                        .map(|chunk| u16::from_le_bytes(*chunk)),
                );
            }
        }

        text
    }

    /// Bytes one piece contributes, clipped to the stream, with its encoding.
    ///
    /// Character positions in a piece table ascend, but a corrupt or hostile
    /// table can violate that. A descending range is skipped rather than allowed
    /// to wrap the subtraction. A piece that starts past the end contributes
    /// nothing; one that merely extends past it contributes the bytes that are
    /// present. A Unicode run is truncated to whole UTF-16LE pairs.
    fn piece_run<'a>(piece: &PieceDescriptor, word_document: &'a [u8]) -> Option<(&'a [u8], bool)> {
        let char_count = piece.cp_end.checked_sub(piece.cp_start)? as usize;
        if char_count == 0 {
            return None; // Empty piece
        }

        // Calculate text size in bytes based on encoding
        let byte_count = if piece.is_ansi {
            char_count // 1 byte per character for ANSI
        } else {
            char_count.saturating_mul(UTF16_CODE_UNIT_BYTES)
        };

        let start = piece.file_pos;
        if start >= word_document.len() {
            return None;
        }
        let end = start
            .checked_add(byte_count)
            .unwrap_or(word_document.len())
            .min(word_document.len());
        let text_data = &word_document[start..end];

        if piece.is_ansi {
            Some((text_data, true))
        } else if text_data.len().is_multiple_of(2) {
            Some((text_data, false))
        } else {
            Some((&text_data[..text_data.len() & !1], false)) // Truncate to even length
        }
    }

    /// Extract text in a simple way (for Word 6.0 or simplified docs).
    ///
    /// In older or simplified DOC files, text may start at a fixed offset
    /// without a piece table.
    fn extract_text_simple(word_document: &[u8]) -> Self {
        let tail = word_document.get(0x200..).unwrap_or_default();
        let run = &tail[..tail
            .iter()
            .position(|&byte| byte == 0)
            .unwrap_or(tail.len())];
        let (text, _) = encoding_rs::WINDOWS_1252.decode_without_bom_handling(run);
        Self::from_text(text.into_owned(), run.len())
    }
}

/// A piece descriptor.
///
/// Maps a range of character positions to a location in the `WordDocument` stream.
#[derive(Debug, Clone)]
struct PieceDescriptor {
    /// Starting character position
    cp_start: u32,
    /// Ending character position
    cp_end: u32,
    /// File position in `WordDocument` stream
    file_pos: usize,
    /// Whether text is ANSI (true) or Unicode (false)
    is_ansi: bool,
}

/// Windows-1252 byte to UTF-16 code unit, one entry per byte value.
///
/// Every Windows-1252 byte decodes to a single Basic Multilingual Plane scalar,
/// so one `u16` per byte is an exact encoding of [`windows_1252_to_char`] and a
/// decoded run needs neither a per-character `encode_utf16` call nor a slice
/// copy. The equivalence is asserted for all 256 byte values in this module's
/// tests.
const WINDOWS_1252_TO_UTF16: [u16; 256] = {
    let mut table = [0u16; 256];
    let mut byte = 0usize;
    while byte < 256 {
        table[byte] = windows_1252_to_char(byte as u8) as u16;
        byte += 1;
    }
    table
};

/// Convert a Windows-1252 byte to a Unicode character.
///
/// Windows-1252 is mostly compatible with ISO-8859-1, but has additional
/// printable characters in the 0x80-0x9F range.
const fn windows_1252_to_char(byte: u8) -> char {
    match byte {
        0x80 => '€',
        0x82 => '‚',
        0x83 => 'ƒ',
        0x84 => '„',
        0x85 => '…',
        0x86 => '†',
        0x87 => '‡',
        0x88 => 'ˆ',
        0x89 => '‰',
        0x8A => 'Š',
        0x8B => '‹',
        0x8C => 'Œ',
        0x8E => 'Ž',
        0x91 => '\u{2018}', // Left single quotation mark
        0x92 => '\u{2019}', // Right single quotation mark
        0x93 => '\u{201C}', // Left double quotation mark
        0x94 => '\u{201D}', // Right double quotation mark
        0x95 => '•',
        0x96 => '–',
        0x97 => '—',
        0x98 => '˜',
        0x99 => '™',
        0x9A => 'š',
        0x9B => '›',
        0x9C => 'œ',
        0x9E => 'ž',
        0x9F => 'Ÿ',
        _ => byte as char, // For 0x00-0x7F and 0xA0-0xFF, direct conversion works
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_windows_1252_conversion() {
        assert_eq!(windows_1252_to_char(0x41), 'A');
        assert_eq!(windows_1252_to_char(0x80), '€');
        assert_eq!(windows_1252_to_char(0x93), '\u{201C}');
        assert_eq!(windows_1252_to_char(0x94), '\u{201D}');
    }

    /// The reader decodes compressed text exactly as the text editors do
    /// (`encoding_rs`'s Windows-1252), which agrees with the [MS-DOC]
    /// §2.9.73 `FcCompressed` table on every byte that table lists.
    #[test]
    fn windows_1252_table_matches_the_editor_decoder() {
        for byte in 0..=255u8 {
            let encoded = [byte];
            let (decoded, _, _) = encoding_rs::WINDOWS_1252.decode(&encoded);
            assert_eq!(
                decoded.chars().next(),
                Some(windows_1252_to_char(byte)),
                "Windows-1252 byte 0x{byte:02X}"
            );
        }
    }

    #[test]
    fn windows_1252_table_matches_the_scalar_conversion() {
        for byte in 0..=u8::MAX {
            let mut encoded = [0u16; 2];
            let units = windows_1252_to_char(byte).encode_utf16(&mut encoded);
            assert_eq!(
                units.len(),
                1,
                "Windows-1252 byte 0x{byte:02X} must decode to one UTF-16 code unit"
            );
            assert_eq!(WINDOWS_1252_TO_UTF16[byte as usize], units[0]);
        }
    }

    #[test]
    fn compact_offsets_match_the_reference_map_across_blocks_and_surrogates() {
        // Valid text, an isolated high surrogate, an isolated low surrogate, a
        // well-formed pair, and a pair split across the seam of two runs.
        let cases: Vec<Vec<u16>> = vec![
            Vec::new(),
            format!("{}😀{}", "é".repeat(255), "漢".repeat(768))
                .encode_utf16()
                .collect(),
            "plain ASCII".encode_utf16().collect(),
            "mixed é € 😀 text".encode_utf16().collect(),
            [
                vec![0x41; 65],
                vec![0xD800, 0x41, 0xD83D, 0xDE00],
                vec![0x42; 67],
            ]
            .concat(),
            vec![0x0041, 0xD800, 0x0042],
            vec![0xDC00, 0x0041],
            vec![0xD83D, 0xDE00],
            vec![0x0041, 0xD83D, 0xDE00, 0xDC00, 0xD800],
        ];
        for units in cases {
            let extractor = TextExtractor::from_units(&units);
            assert!(extractor.cp_to_byte.get().is_none());
            let offsets = extractor.cp_to_byte_shared();
            let actual: Vec<_> = (0..=units.len()).map(|cp| offsets.offset(cp)).collect();
            assert_eq!(
                actual,
                TextExtractor::build_cp_to_byte_map(extractor.text())
            );
            assert_eq!(offsets.relative.is_empty(), extractor.text().is_ascii());
        }
    }

    #[test]
    fn mixed_text_offsets_match_at_every_ascii_block_alignment() {
        for prefix in 0..=256 {
            for middle in ["é", "漢", "😀"] {
                let text = format!(
                    "{}{}{}😀{}",
                    "x".repeat(prefix),
                    middle,
                    "y".repeat(768),
                    "z".repeat(512 - prefix)
                );
                let reference = TextExtractor::build_cp_to_byte_map(&text);
                let map = CpOffsets::new(&text, reference.len() - 1);
                for (cp, expected) in reference.into_iter().enumerate() {
                    assert_eq!(
                        map.offset(cp),
                        expected,
                        "prefix {prefix}, middle {middle}, CP {cp}"
                    );
                }
            }
        }
    }

    #[test]
    fn single_piece_decoding_preserves_code_units_and_leading_boms() {
        let compressed: Vec<_> = [0xef, 0xbb, 0xbf].into_iter().chain(0..=u8::MAX).collect();
        let unicode: Vec<_> = [0xfeffu16, 0xd800, 65, 0xd83d, 0xde00, 0xdc00]
            .into_iter()
            .flat_map(u16::to_le_bytes)
            .collect();
        for (bytes, ansi) in [(compressed, true), (unicode, false)] {
            let pieces = [PieceDescriptor {
                cp_start: 0,
                cp_end: u32::MAX,
                file_pos: 0,
                is_ansi: ansi,
            }];
            let units =
                TextExtractor::extract_text_from_piece_descriptors(pieces.iter().cloned(), &bytes);
            let decoded = TextExtractor::decode_pieces(pieces.into_iter(), &bytes);
            assert_eq!(decoded.units, units.len());
            assert_eq!(decoded.text(), String::from_utf16_lossy(&units));
        }
    }

    #[test]
    fn ansi_and_unicode_pieces_decode_as_before() {
        // Every byte value in one ANSI piece, then an odd-length Unicode piece
        // that must truncate to whole pairs, then a piece that runs off the end.
        let mut word_document: Vec<u8> = (0..=u8::MAX).collect();
        let unicode_start = word_document.len();
        word_document.extend_from_slice(&[0x41, 0x00, 0x42, 0x00, 0x43]);

        let pieces = [
            PieceDescriptor {
                cp_start: 0,
                cp_end: 256,
                file_pos: 0,
                is_ansi: true,
            },
            PieceDescriptor {
                cp_start: 256,
                cp_end: 259,
                file_pos: unicode_start,
                is_ansi: false,
            },
            PieceDescriptor {
                cp_start: 259,
                cp_end: 300,
                file_pos: word_document.len() + 8,
                is_ansi: true,
            },
        ];

        let extracted =
            TextExtractor::extract_text_from_piece_descriptors(pieces.into_iter(), &word_document);

        let mut expected: Vec<u16> = Vec::new();
        for byte in 0..=u8::MAX {
            let mut encoded = [0u16; 2];
            expected.extend_from_slice(windows_1252_to_char(byte).encode_utf16(&mut encoded));
        }
        expected.extend_from_slice(&[0x0041, 0x0042]);
        assert_eq!(extracted, expected);
        assert_eq!(extracted.len(), 258);
    }

    #[test]
    fn test_clx_parsing_structure() {
        // Test that the CLX structure constants are correct
        assert_eq!(PIECE_DESCRIPTOR_SIZE, 8);

        // Test basic parsing of a minimal PlexOfCps structure
        // Format: [CP0] [CP1] [Struct0]
        // For 1 piece: 2 CPs (8 bytes) + 1 PieceDescriptor (8 bytes) = 16 bytes
        let minimal_plex = [
            // CPs (2 of them for 1 piece)
            0x00, 0x00, 0x00, 0x00, // cp_start = 0
            0x10, 0x00, 0x00, 0x00, // cp_end = 16 (16 characters)
            // PieceDescriptor (8 bytes)
            0x00, 0x00, // descriptor
            0x00, 0x00, 0x00, 0x00, // fc = 0 (Unicode at position 0)
            0x00, 0x00, // prm
        ];

        let mut pieces = TextExtractor::parse_plex_of_cps(&minimal_plex);
        assert_eq!(pieces.len(), 1);
        let piece = pieces.next().unwrap();
        assert_eq!(piece.cp_start, 0);
        assert_eq!(piece.cp_end, 16);
        assert_eq!(piece.file_pos, 0);
        assert!(!piece.is_ansi); // Bit 30 not set = Unicode
    }

    #[test]
    fn borrowed_piece_table_keeps_compressed_offsets_and_split_surrogates() {
        let mut table = Vec::new();
        for cp in [0u32, 1, 2, 3] {
            table.extend(cp.to_le_bytes());
        }
        for fc in [0x4000_0008u32, 2, 0] {
            table.extend([0, 0]);
            table.extend(fc.to_le_bytes());
            table.extend([0, 0]);
        }
        let word = [0x00, 0xde, 0x3d, 0xd8, 0x80];
        for trailing in 0..12 {
            let pieces = TextExtractor::parse_plex_of_cps(&table);
            assert_eq!(pieces.len(), 3);
            let decoded = TextExtractor::decode_pieces(pieces, &word);
            assert_eq!(decoded.text(), "€😀");
            assert_eq!(decoded.units, 3);
            let mut clx = vec![2];
            clx.extend((table.len() as u32).to_le_bytes());
            clx.extend_from_slice(&table);
            let (_, shared) =
                crate::parts::piece_table::PieceTable::parse_with_text(&clx, Some(&word)).unwrap();
            assert_eq!(shared.unwrap().text(), decoded.text());
            // The high bit of the first FC is reserved. Keep the separate
            // text interpretation for this inconsistent descriptor.
            clx[5 + 16 + 2 + 3] |= 0x80;
            let (_, shared) =
                crate::parts::piece_table::PieceTable::parse_with_text(&clx, Some(&word)).unwrap();
            assert!(shared.is_none());
            table.push(trailing);
        }
        for len in 0..16 {
            assert_eq!(TextExtractor::parse_plex_of_cps(&table[..len]).len(), 0);
        }
    }

    #[test]
    fn unicode_piece_preserves_surrogate_pairs_in_cp_domain() {
        let utf16 = "A😀B".encode_utf16().collect::<Vec<_>>();
        let word_document = utf16
            .iter()
            .flat_map(|unit| unit.to_le_bytes())
            .collect::<Vec<_>>();
        let pieces = [PieceDescriptor {
            cp_start: 0,
            cp_end: 4,
            file_pos: 0,
            is_ansi: false,
        }];

        let extracted =
            TextExtractor::extract_text_from_piece_descriptors(pieces.into_iter(), &word_document);
        assert_eq!(extracted, utf16);
        assert_eq!(String::from_utf16(&extracted).unwrap(), "A😀B");
    }

    #[test]
    fn text_ranges_are_utf16_code_unit_positions() {
        let utf16 = "A😀B".encode_utf16().collect::<Vec<_>>();
        let extractor = TextExtractor::from_units(&utf16);

        assert_eq!(extractor.text(), "A😀B");
        assert_eq!(extractor.text_at_range(0, 1), "A");
        assert_eq!(extractor.text_at_range(1, 3), "😀");
        assert_eq!(extractor.text_at_range(3, 4), "B");
        assert_eq!(extractor.text_at_range(1, 2), "");
        assert_eq!(extractor.text_at_range(2, 3), "");
        assert_eq!(extractor.text_at_range(99, 100), "");
    }

    #[test]
    fn plain_text_borrows_clean_blocks_and_only_maps_word_break_bytes() {
        for clean in ["x".repeat(299_439), "é中🦀\t\n\r".repeat(100)] {
            assert!(matches!(
                plain_text_breaks(&clean),
                std::borrow::Cow::Borrowed(_)
            ));
        }
        for offset in 0..65 {
            let prefix = "é".to_owned() + &"a".repeat(offset);
            for sep in ['\x0b', '\x0c', '\x0e'] {
                let text = format!("{prefix}{sep}🦀\x0b\x0c\x0e\r\n");
                assert_eq!(
                    plain_text_breaks(&text),
                    text.replace('\x0b', "\n").replace(['\x0c', '\x0e'], "\r")
                );
            }
        }
    }

    #[test]
    fn assembled_text_preserves_lone_surrogates_pairs_and_breaks() {
        let units = [
            0xfeff, 0x80, 0x7ff, 0x800, 0x41, 0xd800, 0xd83d, 0xde03, 0xdc00, 0xb, 0xc, 0xe, 0xd,
        ];
        let source = String::from_utf16_lossy(&units);
        let text = TextExtractor::from_units(&units);
        assert_eq!(text.text(), source);
        assert_eq!(
            text.extract_all_text().unwrap(),
            source.replace('\x0b', "\n").replace(['\x0c', '\x0e'], "\r")
        );
    }

    #[test]
    fn shared_text_and_cp_map_retain_one_decoded_source() {
        let extractor = TextExtractor::from_units(&"A😀B".encode_utf16().collect::<Vec<_>>());

        let text = extractor.text_shared();
        let cp_to_byte = extractor.cp_to_byte_shared();
        assert!(Arc::ptr_eq(&text, &extractor.text));
        assert!(Arc::ptr_eq(&cp_to_byte, &extractor.cp_to_byte_shared()));
        assert_eq!(text.as_str(), "A😀B");
    }
}
