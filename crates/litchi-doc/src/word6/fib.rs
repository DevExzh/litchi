//! The Word 6.0/95 File Information Block.
//!
//! A Word for Windows 2.0 FIB is translated into this form (see
//! `super::word2`); its pairs then address the translated image.
//!
//! The fixed layout follows the Word 6.0 binary file format as LibreOffice's
//! `WW8Fib` reads it for versions 6 and 7. Its `fc`/`lcb` pairs are the
//! [MS-DOC] 2.5.6 `FibRgFcLcb97` pairs 0 through 61 in the same order, split
//! by a 10-byte gap at offset 0x188 that holds the bin-table page counts;
//! every `fc` addresses the `WordDocument` stream.

use super::Version;
use crate::package::{Error, Result};

/// `wIdent` of every Word 6.0/95 document.
const WORD6_MAGIC: u16 = 0xA5DC;
/// Bytes through the last pair this reader consults (`fcSttbttmbd`).
const MIN_FIB_LEN: usize = 0x252;
/// Offset of the first pair (`fcStshfOrig`).
const FIRST_PAIRS_OFFSET: usize = 0x58;
/// Pairs 0 through 37 precede the bin-table counts.
const FIRST_PAIRS: usize = 38;
/// Offset of pair 38 (`fcPlcfdoaMom`).
const SECOND_PAIRS_OFFSET: usize = 0x192;
/// Pairs 38 through 61 follow the bin-table counts.
pub(super) const PAIR_COUNT: usize = 62;

/// The Word 6.0/95 File Information Block at the start of `WordDocument`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Fib {
    pub(super) nfib: u16,
    pub(super) version: Version,
    pub(super) product: u16,
    pub(super) lid: u16,
    pub(super) flags: u16,
    pub(super) key: u32,
    pub(super) chse: u16,
    pub(super) chse_tables: u16,
    pub(super) fc_min: u32,
    pub(super) fc_mac: u32,
    pub(super) cb_mac: u32,
    pub(super) ccp: [u32; 8],
    pub(super) pn_chp_first: u16,
    pub(super) pn_pap_first: u16,
    pub(super) cpn_bte_chp: u16,
    pub(super) cpn_bte_pap: u16,
    pub(super) pairs: [(u32, u32); PAIR_COUNT],
}

fn u16_at(data: &[u8], offset: usize) -> u16 {
    u16::from_le_bytes([data[offset], data[offset + 1]])
}

fn u32_at(data: &[u8], offset: usize) -> u32 {
    u32::from_le_bytes([
        data[offset],
        data[offset + 1],
        data[offset + 2],
        data[offset + 3],
    ])
}

impl Fib {
    /// Parse the FIB at the start of a Word 6.0/95 `WordDocument` stream.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Corrupted`] when the stream is shorter than the FIB,
    /// when `wIdent` is not the Word 6.0/95 value 0xA5DC, or when `nFib` is
    /// outside 0x0065..=0x0069.
    pub fn parse(word_document: &[u8]) -> Result<Self> {
        if word_document.len() < MIN_FIB_LEN {
            return Err(Error::Corrupted(format!(
                "the Word 6.0/95 FIB needs {MIN_FIB_LEN} bytes; WordDocument has {}",
                word_document.len()
            )));
        }
        let magic = u16_at(word_document, 0);
        let nfib = u16_at(word_document, 2);
        let version = Version::from_nfib(nfib).ok_or_else(|| {
            Error::Corrupted(format!("nFib {nfib:#06x} is not a Word 6.0/95 version"))
        })?;
        if magic != WORD6_MAGIC {
            return Err(Error::Corrupted(format!(
                "FIB wIdent {magic:#06x} with nFib {nfib:#06x}: a Word 6.0/95 FIB has wIdent 0xa5dc"
            )));
        }
        let mut ccp = [0u32; 8];
        for (index, count) in ccp.iter_mut().enumerate() {
            *count = u32_at(word_document, 0x34 + index * 4);
        }
        let mut pairs = [(0u32, 0u32); PAIR_COUNT];
        for (index, pair) in pairs.iter_mut().enumerate() {
            let offset = if index < FIRST_PAIRS {
                FIRST_PAIRS_OFFSET + index * 8
            } else {
                SECOND_PAIRS_OFFSET + (index - FIRST_PAIRS) * 8
            };
            *pair = (
                u32_at(word_document, offset),
                u32_at(word_document, offset + 4),
            );
        }
        Ok(Self {
            nfib,
            version,
            product: u16_at(word_document, 4),
            lid: u16_at(word_document, 6),
            flags: u16_at(word_document, 0x0A),
            key: u32_at(word_document, 0x0E),
            chse: u16_at(word_document, 0x14),
            chse_tables: u16_at(word_document, 0x16),
            fc_min: u32_at(word_document, 0x18),
            fc_mac: u32_at(word_document, 0x1C),
            cb_mac: u32_at(word_document, 0x20),
            ccp,
            pn_chp_first: u16_at(word_document, 0x18A),
            pn_pap_first: u16_at(word_document, 0x18C),
            cpn_bte_chp: u16_at(word_document, 0x18E),
            cpn_bte_pap: u16_at(word_document, 0x190),
            pairs,
        })
    }

    /// The stored `nFib`.
    #[must_use]
    pub const fn nfib(&self) -> u16 {
        self.nfib
    }

    /// The release that wrote the document.
    #[must_use]
    pub const fn version(&self) -> Version {
        self.version
    }

    /// `nProduct`, the build of Word that saved the document.
    #[must_use]
    pub const fn product(&self) -> u16 {
        self.product
    }

    /// The document's language identifier (`lid`).
    #[must_use]
    pub const fn language_id(&self) -> u16 {
        self.lid
    }

    /// Whether the document is a template (`fDot`).
    #[must_use]
    pub const fn is_template(&self) -> bool {
        self.flags & 0x0001 != 0
    }

    /// Whether the document is a glossary document (`fGlsy`).
    #[must_use]
    pub const fn is_glossary(&self) -> bool {
        self.flags & 0x0002 != 0
    }

    /// Whether the last save was a fast save, so text is held in pieces
    /// (`fComplex`).
    #[must_use]
    pub const fn is_complex(&self) -> bool {
        self.flags & 0x0004 != 0
    }

    /// Whether the document contains pictures (`fHasPic`).
    #[must_use]
    pub const fn has_pictures(&self) -> bool {
        self.flags & 0x0008 != 0
    }

    /// The number of fast saves since the last full save (`cQuickSaves`).
    #[must_use]
    pub const fn quick_saves(&self) -> u8 {
        ((self.flags >> 4) & 0x0F) as u8
    }

    /// Whether the document is password protected (`fEncrypted`).
    #[must_use]
    pub const fn is_encrypted(&self) -> bool {
        self.flags & 0x0100 != 0
    }

    /// Whether the document was saved by a Far East edition of Word
    /// (`fFarEast`).
    #[must_use]
    pub const fn is_far_east(&self) -> bool {
        self.flags & 0x4000 != 0
    }

    /// Whether the document stores 16-bit characters (`fExtChar`).
    #[must_use]
    pub const fn has_extended_characters(&self) -> bool {
        self.flags & 0x1000 != 0
    }

    /// The password verifier of an encrypted document (`lKey`).
    #[must_use]
    pub const fn key(&self) -> u32 {
        self.key
    }

    /// The text character set (`chse`): 0 for Windows ANSI, 256 for the
    /// Macintosh character set.
    #[must_use]
    pub const fn character_set(&self) -> u16 {
        self.chse
    }

    /// The character set of internal strings such as style names
    /// (`chseTables`).
    #[must_use]
    pub const fn table_character_set(&self) -> u16 {
        self.chse_tables
    }

    /// The `WordDocument` offset of the first text byte (`fcMin`).
    #[must_use]
    pub const fn text_start(&self) -> u32 {
        self.fc_min
    }

    /// The `WordDocument` offset just past the last text byte (`fcMac`).
    #[must_use]
    pub const fn text_end(&self) -> u32 {
        self.fc_mac
    }

    /// The meaningful length of `WordDocument` (`cbMac`).
    #[must_use]
    pub const fn stream_length(&self) -> u32 {
        self.cb_mac
    }

    /// The story character counts in [MS-DOC] `FibRgLw97` order: main text,
    /// footnotes, headers, macros, annotations, endnotes, text boxes and
    /// header text boxes.
    #[must_use]
    pub const fn character_counts(&self) -> [u32; 8] {
        self.ccp
    }

    /// The first CHPX page and the count of CHPX pages (`pnChpFirst`,
    /// `cpnBteChp`).
    #[must_use]
    pub const fn character_pages(&self) -> (u16, u16) {
        (self.pn_chp_first, self.cpn_bte_chp)
    }

    /// The first PAPX page and the count of PAPX pages (`pnPapFirst`,
    /// `cpnBtePap`).
    #[must_use]
    pub const fn paragraph_pages(&self) -> (u16, u16) {
        (self.pn_pap_first, self.cpn_bte_pap)
    }

    /// The `fc`/`lcb` pair at [MS-DOC] `FibRgFcLcb97` index `index`
    /// (0 through 61), addressing the `WordDocument` stream.
    #[must_use]
    pub fn pointer(&self, index: usize) -> Option<(u32, u32)> {
        self.pairs.get(index).copied()
    }

    /// The section PLC if present. A nonempty pointer outside the stream is
    /// a layout error for the document's section read policy.
    pub(super) fn section_table<'a>(&self, source: &'a [u8]) -> Result<Option<&'a [u8]>> {
        let index = super::lower::pointer::PLCFSED;
        let data = self.table(source, index);
        if data.is_none() && self.pointer(index).is_some_and(|(_, length)| length != 0) {
            return Err(Error::Corrupted(
                "PlcfSed extends beyond the legacy Word stream".into(),
            ));
        }
        Ok(data)
    }

    /// The bytes of the table at pointer `index`, or `None` when it is empty
    /// or outside the stream.
    pub(super) fn table<'d>(&self, word_document: &'d [u8], index: usize) -> Option<&'d [u8]> {
        let (offset, length) = self.pointer(index)?;
        if length == 0 {
            return None;
        }
        let start = usize::try_from(offset).ok()?;
        let end = start.checked_add(usize::try_from(length).ok()?)?;
        word_document.get(start..end)
    }
}
