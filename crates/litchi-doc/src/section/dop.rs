//! Individually addressable fields of the Word DOP ([MS-DOC] 2.7).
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
    /// Track new revisions.
    TrackRevisions,
    /// Place the binding gutter at the top.
    GutterAtTop,
    /// Print folded booklets.
    BookFoldPrinting,
    /// Embed TrueType fonts on save.
    EmbedFonts,
    /// Include system fonts when embedding.
    EmbedSystemFonts,
    /// Embed only characters used in the document.
    SaveSubsetFonts,
    /// Display the page background in print layout.
    DisplayBackgroundShape,
    /// Filter personal information when saving.
    RemovePersonalInformation,
    /// Remove dates and times on annotations.
    RemoveDateAndTime,
    /// Print only form data.
    PrintFormsData,
    /// East Asian compression, from none to punctuation and kana.
    CharSpacingControl,
}

impl LayoutField {
    // An older producer may append private data to its DOP. Both the FIB
    // generation and the record length must identify the extension.
    pub(crate) fn available(self, len: usize, pointers: usize) -> bool {
        match self {
            // Word retains the background bit of LibreOffice's 610-byte
            // Word 2002 DOP but ignores date removal in that same word.
            Self::DisplayBackgroundShape if len == 610 && pointers == 0x88 => true,
            Self::DisplayBackgroundShape | Self::RemoveDateAndTime => {
                len >= 616 && pointers >= 0xa4
            },
            Self::BookFoldPrinting | Self::EmbedSystemFonts => len >= 594 && pointers >= 0x88,
            Self::RemovePersonalInformation => len >= 544 && pointers >= 0x6c,
            Self::SaveSubsetFonts | Self::CharSpacingControl => len >= 500 && pointers >= 0x5d,
            _ => true,
        }
    }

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
            Self::TrackRevisions => (5, 0x80),
            Self::GutterAtTop => (83, 0x80),
            Self::BookFoldPrinting => (548, 0x40),
            Self::EmbedFonts => (7, 0x80),
            Self::EmbedSystemFonts => (548, 0x1),
            Self::SaveSubsetFonts => (410, 0x80),
            Self::DisplayBackgroundShape => (598, 0x80),
            Self::RemovePersonalInformation => (542, 0x80),
            Self::RemoveDateAndTime => (598, 0x4),
            Self::PrintFormsData => (55, 0x4),
            Self::CharSpacingControl => (90, 0x6),
        }
    }

    #[inline(never)]
    pub(crate) fn read(self, bytes: &[u8]) -> Option<u16> {
        let (at, mask) = self.location();
        let low = *bytes.get(at)?;
        let high = if mask > 255 { *bytes.get(at + 1)? } else { 0 };
        let value = (u16::from_le_bytes([low, high]) & mask) >> mask.trailing_zeros();
        // Dop2002 stores the negative flag fDoNotEmbedSystemFonts.
        Some(value ^ u16::from(self == Self::EmbedSystemFonts))
    }

    #[inline(never)]
    pub(crate) fn write(self, bytes: &mut [u8], value: u16) -> bool {
        let (at, mask) = self.location();
        let width = if mask > 255 { 2 } else { 1 };
        let Some(dest) = bytes.get_mut(at..at + width) else {
            return false;
        };
        let value = value ^ u16::from(self == Self::EmbedSystemFonts);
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
pub(crate) struct Layout([Option<u16>; 23]);

impl Layout {
    pub(crate) fn read(fib: &FileInformationBlock, table: &[u8]) -> Self {
        use LayoutField::*;
        let bytes = fib
            .get_table_pointer(31)
            .and_then(|(fc, len)| table.get(fc as usize..)?.get(..len as usize))
            .unwrap_or_default();
        let pointers = fib.table_pointer_count().unwrap_or_default();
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
                TrackRevisions,
                GutterAtTop,
                BookFoldPrinting,
                EmbedFonts,
                EmbedSystemFonts,
                SaveSubsetFonts,
                DisplayBackgroundShape,
                RemovePersonalInformation,
                RemoveDateAndTime,
                PrintFormsData,
                CharSpacingControl,
            ]
            .map(|field| {
                field
                    .available(bytes.len(), pointers)
                    .then(|| field.read(bytes))
                    .flatten()
            }),
        )
    }

    pub(crate) fn get(&self, field: LayoutField) -> Option<u16> {
        self.0[field as usize]
    }
}
