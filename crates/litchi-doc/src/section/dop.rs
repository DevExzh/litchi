//! Individually addressable fields of DopBase and Dop97 ([MS-DOC] 2.7).
//! Producers can append data beyond the known record or leave unrelated
//! fields invalid. Only the addressed bits participate in layout edits.
use crate::parts::fib::FileInformationBlock;

/// A binary Word layout field. Values are the unsigned operands specified
/// by Word, with flags represented as zero or one.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum LayoutField {
    /// Mirrored side margins.
    MirrorMargins,
    /// Automatic hyphenation.
    AutoHyphenation,
    /// Different headers for odd and even pages.
    FacingPages,
    /// Default tab interval in twips.
    TabStop,
    /// Footnote reference number format (MSONFC).
    FootnoteFormat,
    /// Footnote restart rule (Rnc).
    FootnoteRestart,
    /// Footnote placement (fpc).
    FootnotePosition,
    /// Endnote reference number format (MSONFC).
    EndnoteFormat,
    /// Endnote restart rule (Rnc).
    EndnoteRestart,
    /// Initial footnote number.
    FootnoteStart,
    /// Initial endnote number.
    EndnoteStart,
    /// Endnote placement (epc).
    EndnotePosition,
}

impl LayoutField {
    // Byte offset, mask within a little-endian word. Fields contained in
    // one byte do not require the byte after it to be present.
    fn location(self) -> (usize, u16) {
        match self {
            Self::MirrorMargins => (6, 0x20),
            Self::AutoHyphenation => (5, 0x10),
            Self::FacingPages => (0, 1),
            Self::TabStop => (10, 0xffff),
            Self::FootnoteFormat => (492, 0xffff),
            Self::FootnoteRestart => (2, 3),
            Self::FootnotePosition => (0, 0x60),
            Self::EndnoteFormat => (494, 0xffff),
            Self::EndnoteRestart => (52, 3),
            Self::FootnoteStart => (2, 0xfffc),
            Self::EndnoteStart => (52, 0xfffc),
            Self::EndnotePosition => (54, 3),
        }
    }

    #[inline(never)]
    pub(crate) fn read(self, bytes: &[u8]) -> Option<u16> {
        let (at, mask) = self.location();
        let low = *bytes.get(at)?;
        let high = if mask > 255 { *bytes.get(at + 1)? } else { 0 };
        Some((u16::from_le_bytes([low, high]) & mask) >> mask.trailing_zeros())
    }

    #[inline(never)]
    pub(crate) fn write(self, bytes: &mut [u8], value: u16) -> bool {
        let (at, mask) = self.location();
        let width = if mask > 255 { 2 } else { 1 };
        let Some(dest) = bytes.get_mut(at..at + width) else {
            return false;
        };
        let bits = (value << mask.trailing_zeros()).to_le_bytes();
        let mask = mask.to_le_bytes();
        for (i, b) in dest.iter_mut().enumerate() {
            *b = (*b & !mask[i]) | (bits[i] & mask[i]);
        }
        true
    }
}

/// The FIB pointer count identifies the generation independently of
/// producer extensions to the DOP ([MS-DOC] 2.5.1).
pub(crate) fn document_notes(pointers: usize) -> bool {
    pointers < 0x88
}

#[derive(Debug, Clone)]
pub(crate) struct Layout([Option<u16>; 12]);

impl Layout {
    pub(crate) fn read(fib: &FileInformationBlock, table: &[u8]) -> Self {
        use LayoutField::*;
        let bytes = fib
            .get_table_pointer(31)
            .and_then(|(fc, len)| table.get(fc as usize..)?.get(..len as usize))
            .unwrap_or_default();
        Self(
            [
                MirrorMargins,
                AutoHyphenation,
                FacingPages,
                TabStop,
                FootnoteFormat,
                FootnoteRestart,
                FootnotePosition,
                EndnoteFormat,
                EndnoteRestart,
                FootnoteStart,
                EndnoteStart,
                EndnotePosition,
            ]
            .map(|field| field.read(bytes)),
        )
    }

    pub(crate) fn get(&self, field: LayoutField) -> Option<u16> {
        self.0[field as usize]
    }
}
