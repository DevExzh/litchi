//! Lowering a Word 6.0/95 document into the Word 97 representation the
//! document model reads.
//!
//! The lowered `WordDocument` starts with a Word 97 FIB. Its text is a UTF-16
//! image of the Word 6 stream: the byte at Word 6 offset `fc` becomes the
//! code unit at `TEXT_BASE + 2 * fc`, so every Word 6 file position maps to a
//! Word 97 one by the same linear rule and the formatted disk pages keep
//! their run boundaries. The lowered formatted disk pages and section
//! properties follow the text; every other table goes to the lowered table
//! stream. Pictures and oversized paragraph property groups go to a lowered
//! `Data` stream. These streams exist only inside the document model; the
//! package keeps and publishes the original bytes.

use std::collections::HashMap;

use super::fib::Fib;
use super::fkp::{self, Kind, Run};
use super::sprm::{self, CharacterHints, PictureLocation, Targets};
use super::styles::Stylesheet;
use super::text::{self, Charset, Decoder, PieceTable};
use super::{Defect, Omission, Version, strings};
use crate::leniency::ToleranceReport;
use crate::package::{EncryptionKind, Error, Result, SourceLimitKind, SourceLimits};

/// The lowered FIB: `FibBase`, `FibRgW97`, `FibRgLw97`, the 93
/// `FibRgFcLcb97` pairs and a zero `cswNew`.
const FIB_LEN: usize = 900;
/// Where the UTF-16 text image starts in the lowered `WordDocument`.
const TEXT_BASE: usize = 1024;
/// `FibRgFcLcb97` has 93 pairs ([MS-DOC] 2.5.6).
const WORD97_PAIRS: usize = 93;
const PAGE: usize = 512;
/// The budget charge of one lowered piece descriptor: its character
/// position and `Pcd`.
const PIECE_DESCRIPTOR: usize = 12;
/// The budget charge of one lowered formatting run beyond its property
/// bytes: the run and the growth of the page group that holds it.
const RUN_OVERHEAD: usize = 2 * size_of::<fkp::Lowered>();

/// The budget charge of a section property group per stored byte. A
/// zero-operand SPRM is one byte, so a byte can make one collected
/// [`sprm::Owned`], twice over for the growth of the vector that holds it;
/// its operand copies hold at most that byte, and the lowered group takes
/// four bytes per SPRM.
const SECTION_GROUP_FACTOR: usize = 2 * size_of::<sprm::Owned>() + 8;
/// The budget charge of one section's entry in the map of lowered property
/// groups: the entry and its control byte, three times over for the map's
/// spare buckets.
const SECTION_GROUP_ENTRY: usize = 3 * (size_of::<(u32, (u32, u8))>() + 1);

/// The distinct lowered piece modifiers (`Prc` groups) and their `Prm`s.
#[derive(Debug, Default)]
struct PieceGroups {
    list: Vec<Vec<u8>>,
    index: HashMap<Vec<u8>, u16>,
}

/// Pointer indexes shared by the Word 6 and Word 97 `FibRgFcLcb` arrays.
pub(super) mod pointer {
    pub(in crate::word6) const STSHF: usize = 1;
    pub(in crate::word6) const PLCFFND_REF: usize = 2;
    pub(in crate::word6) const PLCFFND_TXT: usize = 3;
    pub(in crate::word6) const PLCFAND_REF: usize = 4;
    pub(in crate::word6) const PLCFAND_TXT: usize = 5;
    pub(in crate::word6) const PLCFSED: usize = 6;
    pub(in crate::word6) const STTBF_GLSY: usize = 9;
    pub(in crate::word6) const PLCFHDD: usize = 11;
    pub(in crate::word6) const PLCFBTE_CHPX: usize = 12;
    pub(in crate::word6) const PLCFBTE_PAPX: usize = 13;
    pub(in crate::word6) const STTBF_FFN: usize = 15;
    pub(in crate::word6) const PLCFFLD_MOM: usize = 16;
    pub(in crate::word6) const PLCFFLD_HDR: usize = 17;
    pub(in crate::word6) const PLCFFLD_FTN: usize = 18;
    pub(in crate::word6) const PLCFFLD_ATN: usize = 19;
    pub(in crate::word6) const PLCFFLD_MCR: usize = 20;
    pub(in crate::word6) const STTBF_BKMK: usize = 21;
    pub(in crate::word6) const PLCFBKF: usize = 22;
    pub(in crate::word6) const PLCFBKL: usize = 23;
    pub(in crate::word6) const CMDS: usize = 24;
    pub(in crate::word6) const PLCMCR: usize = 25;
    pub(in crate::word6) const DOP: usize = 31;
    pub(in crate::word6) const STTBF_ASSOC: usize = 32;
    pub(in crate::word6) const CLX: usize = 33;
    pub(in crate::word6) const GRP_ATN_OWNERS: usize = 36;
    pub(in crate::word6) const STTBF_ATN_BKMK: usize = 37;
    pub(in crate::word6) const PLCFDOA_MOM: usize = 38;
    pub(in crate::word6) const PLCFDOA_HDR: usize = 39;
    pub(in crate::word6) const PLCFATN_BKF: usize = 42;
    pub(in crate::word6) const PLCFEND_REF: usize = 46;
    pub(in crate::word6) const PLCFEND_TXT: usize = 47;
    pub(in crate::word6) const PLCFFLD_EDN: usize = 48;
    pub(in crate::word6) const STTBF_RMARK: usize = 51;
    pub(in crate::word6) const PLCFTXBX_TXT: usize = 56;
    pub(in crate::word6) const PLCFFLD_TXBX: usize = 57;
    pub(in crate::word6) const PLCFHDRTXBX_TXT: usize = 58;
    pub(in crate::word6) const PLCFFLD_HDR_TXBX: usize = 59;
}

/// The repairs and omissions found while lowering.
#[derive(Debug)]
pub(crate) struct Report {
    tolerance: ToleranceReport,
    /// Opcodes already recorded as unknown and as unmapped, as Word 6
    /// opcodes and as Word for Windows 2.0 opcodes.
    seen: [[bool; 256]; 4],
    /// The Word for Windows 2.0 classes recorded once per document.
    word2_seen: Vec<super::Word2Defect>,
    /// The Macintosh font numbers recorded as unknown, one bit each.
    unknown_fonts: Option<Box<[u64; 1024]>>,
    omissions: Vec<Omission>,
}

impl Default for Report {
    fn default() -> Self {
        Self {
            tolerance: ToleranceReport::default(),
            seen: [[false; 256]; 4],
            word2_seen: Vec::new(),
            unknown_fonts: None,
            omissions: Vec::new(),
        }
    }
}

impl Report {
    /// Record one repair at `context`.
    pub(super) fn record(&mut self, defect: Defect, context: u32) {
        self.tolerance
            .record_wide(crate::leniency::Defect::Word6(defect), context);
    }

    /// Record an opcode-level repair the first time `opcode` causes it.
    pub(super) fn record_once(&mut self, defect: Defect, opcode: u8) {
        let set = usize::from(defect != Defect::UnknownSprm);
        if !std::mem::replace(&mut self.seen[set][usize::from(opcode)], true) {
            self.record(defect, u32::from(opcode));
        }
    }

    /// The recorded repairs and the omitted feature kinds.
    pub(super) fn into_parts(self) -> (ToleranceReport, Vec<Omission>) {
        (self.tolerance, self.omissions)
    }

    /// Record one Word for Windows 2.0 repair at `context`.
    pub(super) fn record_word2(&mut self, defect: super::Word2Defect, context: u32) {
        self.tolerance
            .record_wide(crate::leniency::Defect::Word2(defect), context);
    }

    /// Record a Word for Windows 2.0 opcode-level repair the first time
    /// `opcode` causes it.
    pub(super) fn record_word2_once(&mut self, defect: super::Word2Defect, opcode: u8) {
        let set = 2 + usize::from(defect != super::Word2Defect::UnknownSprm);
        if !std::mem::replace(&mut self.seen[set][usize::from(opcode)], true) {
            self.record_word2(defect, u32::from(opcode));
        }
    }

    /// Record a Word for Windows 2.0 repair at `context` the first time the
    /// document causes it.
    pub(super) fn record_word2_first(&mut self, defect: super::Word2Defect, context: u32) {
        if !self.word2_seen.contains(&defect) {
            self.word2_seen.push(defect);
            self.record_word2(defect, context);
        }
    }

    /// Record a Macintosh font number the font table does not name, the
    /// first time the document uses it.
    pub(super) fn record_word2_unknown_font(&mut self, id: u16) {
        let seen = self
            .unknown_fonts
            .get_or_insert_with(|| Box::new([0; 1024]));
        let (slot, bit) = (usize::from(id >> 6), 1u64 << (id & 63));
        if seen[slot] & bit == 0 {
            seen[slot] |= bit;
            self.record_word2(super::Word2Defect::UnknownFont, u32::from(id));
        }
    }

    /// Preserve the omission inventory and identify the flat file's sequence property.
    pub(super) fn unresolved_sequence(&mut self, location: u32) {
        if !self.omissions.contains(&Omission::AutoNumbering) {
            self.omissions.push(Omission::AutoNumbering);
        }
        self.record_word2_first(super::Word2Defect::UnresolvedSequenceNumbering, location);
    }

    /// Record one omitted instance of a feature at `location`.
    pub(super) fn omit_instance(&mut self, omission: Omission, location: u32) {
        if !self.omissions.contains(&omission) {
            self.omissions.push(omission);
        }
        self.record(Defect::Omitted(omission), location);
    }

    /// Record an omitted feature the first time it is met.
    pub(super) fn omit(&mut self, omission: Omission, location: u32) {
        if !self.omissions.contains(&omission) {
            self.omissions.push(omission);
            self.record(Defect::Omitted(omission), location);
        }
    }
}

/// A Word 6.0/95 document lowered to the Word 97 representation.
#[derive(Debug)]
pub(crate) struct Lowered {
    /// The release that wrote the document.
    pub(crate) version: Version,
    /// The Word 6 style index of each lowered style slot.
    pub(crate) style_indexes: Vec<Option<u16>>,
    pub(crate) word_document: Vec<u8>,
    pub(crate) table: Vec<u8>,
    pub(crate) data: Option<Vec<u8>>,
    pub(crate) omissions: Vec<Omission>,
    pub(crate) tolerance: ToleranceReport,
    /// Layout framing rejected before the Word 97 section reader sees the table.
    pub(crate) section_error: Option<Error>,
}

/// Lower the Word 6.0/95 `WordDocument` stream `source`.
///
/// # Errors
///
/// Returns [`Error::PasswordRequired`] for an encrypted document opened
/// without a password and [`Error::UnsupportedEncryption`] when a password
/// is supplied, [`Error::UnsupportedLegacyDocument`] for a Far East
/// document, [`Error::Corrupted`] for a FIB or piece table that cannot be
/// read, and [`Error::Limit`] or [`Error::Allocation`] when the lowered
/// streams exceed `limits`.
pub(crate) fn lower(source: &[u8], has_password: bool, limits: SourceLimits) -> Result<Lowered> {
    let fib = Fib::parse(source)?;
    if fib.is_encrypted() {
        return Err(if has_password {
            Error::UnsupportedEncryption(EncryptionKind::XorObfuscation)
        } else {
            Error::PasswordRequired
        });
    }
    if fib.is_far_east() {
        return Err(Error::UnsupportedLegacyDocument {
            nfib: fib.nfib(),
            kind: "Far East (double-byte) Word 6.0/95 documents",
        });
    }
    if fib.has_extended_characters() {
        return Err(Error::UnsupportedLegacyDocument {
            nfib: fib.nfib(),
            kind: "Word 6.0/95 documents with 16-bit (extended) characters",
        });
    }
    Lowering::new(source, fib, Budget::new(limits), Report::default(), None).run()
}

/// The formatting runs of a document whose formatted disk pages are not in
/// the Word 6 layout, already read into Word 6 property groups.
#[derive(Debug, Default)]
pub(super) struct FormattingRuns {
    /// The character runs, one list per page.
    pub(super) character: Vec<Vec<Run>>,
    /// The paragraph runs, one list per page.
    pub(super) paragraph: Vec<Vec<Run>>,
}

/// Lower a document already translated into the Word 6 layout: `source` is
/// its `WordDocument` image and `fib` the FIB of that image, `budget` carries
/// what the translation charged, and `runs` are its formatting runs, read
/// from pages that are not Word 6 pages.
///
/// # Errors
///
/// As [`lower`], except for the FIB checks, which the caller makes.
pub(super) fn lower_translated(
    source: &[u8],
    fib: Fib,
    budget: Budget,
    runs: FormattingRuns,
) -> Result<Lowered> {
    Lowering::new(source, fib, budget, Report::default(), Some(runs)).run()
}

/// The bytes the lowering may allocate: the aggregate source limit, charged
/// before every allocation the lowering makes and before the document reader
/// decodes the lowered text. A refused charge allocates nothing and is
/// reported once the current step ends.
#[derive(Debug)]
pub(super) struct Budget {
    used: u64,
    maximum: u64,
    failure: Option<Error>,
}

impl Budget {
    pub(super) fn new(limits: SourceLimits) -> Self {
        Self {
            used: 0,
            maximum: u64::try_from(limits.max_aggregate_bytes()).unwrap_or(u64::MAX),
            failure: None,
        }
    }

    /// Charge `bytes`, or record the limit failure and return `false`.
    pub(super) fn charge(&mut self, bytes: usize) -> bool {
        if self.failure.is_some() {
            return false;
        }
        let used = self
            .used
            .saturating_add(u64::try_from(bytes).unwrap_or(u64::MAX));
        if used > self.maximum {
            self.failure = Some(Error::Limit {
                kind: SourceLimitKind::AggregateBytes,
                observed: used,
                maximum: self.maximum,
            });
            return false;
        }
        self.used = used;
        true
    }

    /// Charge and reserve `additional` more bytes in `buffer`.
    pub(super) fn reserve(&mut self, buffer: &mut Vec<u8>, additional: usize) -> bool {
        if !self.charge(additional) {
            return false;
        }
        if let Err(source) = buffer.try_reserve(additional) {
            self.failure = Some(Error::Allocation {
                resource: "lowered Word 6 stream",
                source,
            });
            return false;
        }
        true
    }

    /// Append `bytes` to `buffer` once they are charged and reserved.
    pub(super) fn extend(&mut self, buffer: &mut Vec<u8>, bytes: &[u8]) -> bool {
        if !self.reserve(buffer, bytes.len()) {
            return false;
        }
        buffer.extend_from_slice(bytes);
        true
    }

    /// A zero-filled buffer of `len` bytes, charged and reserved.
    fn zeroed(&mut self, len: usize) -> Option<Vec<u8>> {
        let mut buffer = Vec::new();
        if !self.reserve(&mut buffer, len) {
            return None;
        }
        buffer.resize(len, 0);
        Some(buffer)
    }

    /// The failure a refused charge recorded, if any.
    pub(super) fn check(&mut self) -> Result<()> {
        self.failure.take().map_or(Ok(()), Err)
    }
}

/// The Word 97 file position of Word 6 file position `fc`.
fn position(fc: u32) -> u32 {
    u32::try_from(TEXT_BASE as u64 + 2 * u64::from(fc)).unwrap_or(u32::MAX)
}

fn offset_u32(offset: usize) -> u32 {
    u32::try_from(offset).unwrap_or(u32::MAX)
}

struct Lowering<'s> {
    source: &'s [u8],
    fib: Fib,
    report: Report,
    styles: Stylesheet,
    decoder: Decoder,
    /// The lowered `Data` stream, created on first use.
    data: Option<Vec<u8>>,
    pictures: Pictures,
    budget: Budget,
    /// The Word 97 pointer pairs of the lowered table stream.
    pointers: [(u32, u32); WORD97_PAIRS],
    table: Vec<u8>,
    /// The formatting runs, when they were read from another layout.
    runs: Option<FormattingRuns>,
    numbering_text: NumberingText,
}

/// The pictures lowered so far, by Word 6 location and by source range.
#[derive(Debug, Default)]
struct Pictures {
    by_location: HashMap<u32, PictureLocation>,
    /// Each lowered picture's source byte range (start to end) and its
    /// lowered location. The ranges never overlap, so every source byte is
    /// copied at most once.
    ranges: std::collections::BTreeMap<usize, (usize, u32)>,
}

impl Pictures {
    /// The lowered location of the picture stored at `range`, `Some(None)`
    /// when the range overlaps another picture's without being the same, or
    /// `None` when the range is new.
    fn find(&self, range: std::ops::Range<usize>) -> Option<Option<u32>> {
        if let Some(&(end, at)) = self.ranges.get(&range.start) {
            return Some((end == range.end).then_some(at));
        }
        let before = self.ranges.range(..range.start).next_back();
        let after = self.ranges.range(range.start..).next();
        let overlaps = before.is_some_and(|(_, &(end, _))| end > range.start)
            || after.is_some_and(|(&start, _)| start < range.end);
        overlaps.then_some(None)
    }
}

/// How the 8-bit autonumbering text of a font decodes.
#[derive(Debug)]
struct NumberingText {
    /// The table character set's byte-to-UTF-16 table.
    table: [u16; 256],
    /// Whether each font of the font table is a Symbol font.
    symbol: Vec<bool>,
}

impl Default for NumberingText {
    fn default() -> Self {
        Self {
            table: std::array::from_fn(|byte| byte as u16),
            symbol: Vec::new(),
        }
    }
}

/// The lowering's mapping of style indexes and pictures.
struct Mapping<'a> {
    word2: bool,
    numbering_text: &'a NumberingText,
    source: &'a [u8],
    styles: &'a Stylesheet,
    data: &'a mut Option<Vec<u8>>,
    pictures: &'a mut Pictures,
    budget: &'a mut Budget,
}

/// The lowered `Data` stream: a zero-filled prefix as long as the source,
/// so that embedded-object locations keep naming nothing, then the lowered
/// pictures and oversized paragraph property groups.
fn lowered_data<'d>(
    data: &'d mut Option<Vec<u8>>,
    budget: &mut Budget,
    prefix: usize,
) -> Option<&'d mut Vec<u8>> {
    if data.is_none() {
        *data = Some(budget.zeroed(prefix)?);
    }
    data.as_mut()
}

impl Targets for Mapping<'_> {
    fn is_word2(&self) -> bool {
        self.word2
    }

    fn style(&self, istd: u16) -> u16 {
        self.styles.slot(istd)
    }

    fn numbering_text(&self, font: u16, bytes: &[u8]) -> Vec<u16> {
        let symbol = self
            .numbering_text
            .symbol
            .get(usize::from(font))
            .copied()
            .unwrap_or(false);
        bytes
            .iter()
            .map(|&byte| {
                if symbol {
                    0xF000 | u16::from(byte)
                } else {
                    self.numbering_text.table[usize::from(byte)]
                }
            })
            .collect()
    }

    fn picture(&mut self, fc_pic: u32) -> PictureLocation {
        if let Some(&known) = self.pictures.by_location.get(&fc_pic) {
            return known;
        }
        let location = match picture(self.source, fc_pic) {
            Ok(picture) => match self.pictures.find(picture.range.clone()) {
                Some(Some(at)) => PictureLocation::Lowered(at),
                // Pictures never share bytes; an overlapping one is not
                // copied a second time.
                Some(None) => PictureLocation::Unsupported,
                None => {
                    let range = picture.range.clone();
                    let picf = picture.header(self.source);
                    let payload = &self.source[picture.payload.clone()];
                    let len = picf.len() + payload.len();
                    match lowered_data(self.data, self.budget, self.source.len()) {
                        Some(data) => {
                            if self.budget.reserve(data, len) {
                                let at = offset_u32(data.len());
                                data.extend_from_slice(&picf);
                                data.extend_from_slice(payload);
                                self.pictures.ranges.insert(range.start, (range.end, at));
                                PictureLocation::Lowered(at)
                            } else {
                                PictureLocation::Unsupported
                            }
                        },
                        None => PictureLocation::Unsupported,
                    }
                },
            },
            Err(true) => PictureLocation::Unsupported,
            Err(false) => PictureLocation::Absent(if (fc_pic as usize) < self.source.len() {
                fc_pic
            } else {
                u32::MAX
            }),
        };
        self.pictures.by_location.insert(fc_pic, location);
        location
    }
}

/// A Word 6 picture (`PIC`): a 0x3A-byte header followed by the picture.
struct Picture {
    /// The whole stored picture, header included.
    range: std::ops::Range<usize>,
    /// The metafile after the header.
    payload: std::ops::Range<usize>,
}

/// The Word 6 picture at `fc_pic`. Only metafiles (mapping modes 1 through
/// 8 with a WMF header) are carried; `Err(true)` marks a picture in another
/// form and `Err(false)` a location with no readable picture header.
fn picture(source: &[u8], fc_pic: u32) -> std::result::Result<Picture, bool> {
    let base = usize::try_from(fc_pic).map_err(|_| false)?;
    let header = base
        .checked_add(0x3A)
        .and_then(|end| source.get(base..end))
        .ok_or(false)?;
    let lcb = u32::from_le_bytes([header[0], header[1], header[2], header[3]]) as usize;
    let cb_header = usize::from(u16::from_le_bytes([header[4], header[5]]));
    let mm = u16::from_le_bytes([header[6], header[7]]);
    let end = base
        .checked_add(lcb)
        .filter(|&end| end <= source.len())
        .ok_or(false)?;
    if cb_header < 0x3A || lcb < cb_header {
        return Err(false);
    }
    let payload = &source[base + cb_header..end];
    let is_wmf = payload.len() >= 18
        && matches!(u16::from_le_bytes([payload[0], payload[1]]), 1 | 2)
        && u16::from_le_bytes([payload[2], payload[3]]) == 9;
    if !(1..=8).contains(&mm) || !is_wmf || u32::try_from(68 + payload.len()).is_err() {
        return Err(true);
    }
    Ok(Picture {
        range: base..end,
        payload: base + cb_header..end,
    })
}

impl Picture {
    /// The Word 97 [MS-DOC] 2.9.192 `PICF` header, in the Windows
    /// METAFILEPICT form, that precedes the same metafile.
    fn header(&self, source: &[u8]) -> [u8; 68] {
        let header = &source[self.range.start..self.range.start + 0x3A];
        let word = |at: usize| u16::from_le_bytes([header[at], header[at + 1]]);
        let total = u32::try_from(68 + self.payload.len()).unwrap_or(u32::MAX);
        let mut picf = [0u8; 68];
        picf[0..4].copy_from_slice(&total.to_le_bytes());
        picf[4..6].copy_from_slice(&0x44u16.to_le_bytes());
        // mfpf: mm, xExt, yExt (hMF is not carried).
        picf[6..12].copy_from_slice(&header[6..12]);
        // dxaGoal, dyaGoal, mx, my.
        picf[28..36].copy_from_slice(&header[0x1C..0x24]);
        for (side, at) in [0x2E, 0x30, 0x32, 0x34].into_iter().enumerate() {
            let brc = sprm::border(word(at));
            picf[46 + side * 4..50 + side * 4].copy_from_slice(&brc);
        }
        picf
    }
}

impl<'s> Lowering<'s> {
    fn new(
        source: &'s [u8],
        fib: Fib,
        budget: Budget,
        report: Report,
        runs: Option<FormattingRuns>,
    ) -> Self {
        Self {
            source,
            fib,
            report,
            styles: Stylesheet::default(),
            decoder: Decoder::default(),
            data: None,
            pictures: Pictures::default(),
            budget,
            pointers: [(0, 0); WORD97_PAIRS],
            table: Vec::new(),
            runs,
            numbering_text: NumberingText::default(),
        }
    }

    fn location(&self, index: usize) -> u32 {
        self.fib.pointer(index).map_or(0, |(fc, _)| fc)
    }

    fn word6_table(&self, index: usize) -> Option<&'s [u8]> {
        self.fib.table(self.source, index)
    }

    fn mapping(&mut self) -> (Mapping<'_>, &mut Report, &mut Decoder) {
        (
            Mapping {
                word2: self.fib.version == Version::Word2,
                numbering_text: &self.numbering_text,
                source: self.source,
                styles: &self.styles,
                data: &mut self.data,
                pictures: &mut self.pictures,
                budget: &mut self.budget,
            },
            &mut self.report,
            &mut self.decoder,
        )
    }

    /// Append a lowered table and point Word 97 pair `index` at it.
    fn put(&mut self, index: usize, bytes: &[u8]) {
        if bytes.is_empty() {
            return;
        }
        let at = offset_u32(self.table.len());
        if self.budget.extend(&mut self.table, bytes) {
            self.pointers[index] = (at, offset_u32(bytes.len()));
        }
    }

    /// Copy a table whose Word 6 and Word 97 layouts agree.
    fn copy(&mut self, index: usize) {
        if let Some(bytes) = self.word6_table(index) {
            self.put(index, bytes);
        }
    }

    /// Read the character and paragraph runs of the Word 6 formatted disk
    /// pages the bin tables list.
    fn read_runs(&mut self) -> (Vec<Vec<Run>>, Vec<Vec<Run>>) {
        let (chp_first, chp_count) = self.fib.character_pages();
        let (pap_first, pap_count) = self.fib.paragraph_pages();
        let chp_location = self.location(pointer::PLCFBTE_CHPX);
        let chp_pages = fkp::pages(
            self.word6_table(pointer::PLCFBTE_CHPX),
            chp_first,
            chp_count,
            self.source,
            &mut self.report,
            chp_location,
        );
        let pap_location = self.location(pointer::PLCFBTE_PAPX);
        let pap_pages = fkp::pages(
            self.word6_table(pointer::PLCFBTE_PAPX),
            pap_first,
            pap_count,
            self.source,
            &mut self.report,
            pap_location,
        );
        let chp_runs = fkp::runs(
            &chp_pages,
            Kind::Character,
            self.source,
            &mut self.report,
            &mut self.budget,
        );
        let pap_runs = fkp::runs(
            &pap_pages,
            Kind::Paragraph,
            self.source,
            &mut self.report,
            &mut self.budget,
        );

        (chp_runs, pap_runs)
    }

    fn run(mut self) -> Result<Lowered> {
        let pieces = PieceTable::parse(&self.fib, self.source)?;
        // The document reader decodes every lowered character into UTF-16
        // and UTF-8 text; fast-saved pieces may repeat bytes, so this is
        // charged by character count, not by stream length.
        let characters = usize::try_from(pieces.character_count()).unwrap_or(usize::MAX);
        self.budget.charge(characters.saturating_mul(4));
        self.budget.check()?;
        let location = self.location(pointer::STSHF);
        self.styles =
            Stylesheet::parse(self.word6_table(pointer::STSHF), location, &mut self.report);

        let (chp_runs, pap_runs) = match self.runs.take() {
            Some(runs) => (runs.character, runs.paragraph),
            None => self.read_runs(),
        };
        self.budget.check()?;

        let fonts = self.lower_fonts();
        let table_charset = self.table_charset();
        self.numbering_text = NumberingText {
            table: *self.decoder.table(table_charset),
            symbol: fonts
                .iter()
                .map(|charset| *charset == Some(Charset::Symbol))
                .collect(),
        };
        let image_len = self
            .source
            .len()
            .checked_mul(2)
            .and_then(|len| len.checked_add(TEXT_BASE))
            .unwrap_or(usize::MAX);
        let mut word_document = self.budget.zeroed(image_len).unwrap_or_default();
        self.budget.check()?;
        self.decode_text(&pieces, &chp_runs, &pap_runs, &fonts, &mut word_document);

        self.lower_pages(
            &chp_runs,
            Kind::Character,
            pointer::PLCFBTE_CHPX,
            &mut word_document,
        );
        self.lower_pages(
            &pap_runs,
            Kind::Paragraph,
            pointer::PLCFBTE_PAPX,
            &mut word_document,
        );
        self.budget.check()?;
        self.lower_pieces(&pieces, &pap_runs);
        self.budget.check()?;
        let header_flags = self.lower_sections(&mut word_document);
        self.budget.check()?;
        self.lower_headers(header_flags.as_deref().unwrap_or_default());
        let stylesheet = {
            let charset = self.ansi_charset();
            let (mut mapping, report, decoder) = self.mapping();
            let styles = mapping.styles;
            styles.lower(&mut mapping, charset, decoder, report)
        };
        self.put(pointer::STSHF, &stylesheet);
        for index in [
            pointer::PLCFFND_REF,
            pointer::PLCFFND_TXT,
            pointer::PLCFEND_REF,
            pointer::PLCFEND_TXT,
            pointer::DOP,
            pointer::PLCFFLD_EDN,
            pointer::PLCFFLD_TXBX,
            pointer::PLCFFLD_HDR_TXBX,
        ]
        .into_iter()
        .chain(pointer::PLCFFLD_MOM..=pointer::PLCFFLD_MCR)
        {
            self.copy(index);
        }
        self.lower_bookmarks();
        self.lower_associated_strings();
        self.lower_comments(&pieces);
        self.lower_revision_authors();
        self.note_omissions();

        self.budget.check()?;
        self.write_fib(&mut word_document);
        Ok(Lowered {
            version: self.fib.version(),
            style_indexes: self.styles.word6_indexes(),
            word_document,
            table: self.table,
            data: self.data,
            omissions: self.report.omissions,
            tolerance: self.report.tolerance,
            section_error: header_flags.err(),
        })
    }

    /// The decoded fonts and the character set each one selects.
    fn lower_fonts(&mut self) -> Vec<Option<Charset>> {
        let location = self.location(pointer::STTBF_FFN);
        let Some(data) = self.word6_table(pointer::STTBF_FFN) else {
            return Vec::new();
        };
        let fonts = strings::fonts(data, location, &mut self.report);
        let text = self.text_charset();
        let language = self.language_charset();
        let mut charsets = Vec::with_capacity(fonts.len());
        let mut decoded = Vec::with_capacity(fonts.len());
        let mut double_byte = false;
        for font in fonts {
            let mut font_report = Report::default();
            charsets.push(text::font_charset(
                font.charset,
                text,
                location,
                &mut font_report,
            ));
            double_byte |= !font_report.tolerance.is_clean();
            // LibreOffice decodes Word 6 font names in the font's own
            // character set, with Symbol fonts read as Windows-1252.
            let charset =
                match text::font_charset(font.charset, text, location, &mut Report::default()) {
                    Some(Charset::Symbol) | None => language,
                    Some(charset) => charset,
                };
            let name = strings::decode(&font.name, charset, &mut self.decoder);
            let alternate = font
                .alternate
                .as_ref()
                .map(|alternate| strings::decode(alternate, charset, &mut self.decoder));
            decoded.push((font, name, alternate));
        }
        if double_byte {
            self.report.record(Defect::FontCharacterSet, location);
        }
        let table = strings::font_table(&decoded, &mut self.report, location);
        self.put(pointer::STTBF_FFN, &table);
        charsets
    }

    fn language_charset(&self) -> Charset {
        Charset::Page(text::language_code_page(self.fib.language_id()))
    }

    /// The table character set (`chseTables`), as LibreOffice's Word
    /// 6/95 reader maps it: 0x0100 is the Macintosh character set (Mac
    /// Roman, which a Word for Macintosh 4/5 file always uses); 0 is the
    /// Windows code page of the document language, or Windows-1252 when
    /// `lid` is below 999 (an old locale number rather than a language
    /// identifier); any other value names a Windows character set by its
    /// low byte. A double-byte, OEM or unknown character set falls back to
    /// the language code page.
    ///
    /// Bookmark names, revision authors and associated strings decode in
    /// it in every release. Style names and comment authors and initials
    /// do too in Word for Windows 2.0 and Word for Macintosh 4/5 files,
    /// but not in Word 6.0/95 ones; see [`Self::ansi_charset`].
    fn table_charset(&self) -> Charset {
        let chse = self.fib.table_character_set();
        if chse == 0x0100 {
            return Charset::Page(10000);
        }
        if chse == 0 && self.fib.language_id() >= 999 {
            return self.language_charset();
        }
        let language = self.language_charset();
        match chse.to_le_bytes()[0] {
            0 => Charset::Page(1252),
            77 => Charset::Page(10000),
            chs => match text::font_charset(chs, language, 0, &mut Report::default()) {
                Some(page @ Charset::Page(_)) => page,
                Some(Charset::Symbol) | None => language,
            },
        }
    }

    /// The character set of the Word 6.0/95 style names and comment
    /// authors and initials: Windows-1252 whatever the table character set
    /// says, as LibreOffice's Word 6/95 reader decodes them. Word for
    /// Windows 2.0 and Word for Macintosh 4/5 files keep these strings in
    /// the table character set.
    fn ansi_charset(&self) -> Charset {
        match self.fib.version() {
            Version::Word6 | Version::Word95 => Charset::Page(1252),
            Version::Word2 | Version::MacWord => self.table_charset(),
        }
    }

    /// The document text character set (`chse`).
    fn text_charset(&self) -> Charset {
        if self.fib.character_set() == 0x0100 {
            Charset::Page(10000)
        } else {
            self.language_charset()
        }
    }

    /// Write the UTF-16 image of every text piece.
    fn decode_text(
        &mut self,
        pieces: &PieceTable,
        chp_runs: &[Vec<Run>],
        pap_runs: &[Vec<Run>],
        fonts: &[Option<Charset>],
        image: &mut [u8],
    ) {
        let mut characters: Vec<(u32, u32, CharacterHints)> = chp_runs
            .iter()
            .flatten()
            .map(|run| {
                let sprms = sprm::collect(&run.grpprl, run.location, &mut Report::default());
                (run.start, run.end, CharacterHints::of(&sprms))
            })
            .collect();
        characters.sort_by_key(|run| run.0);
        let mut paragraphs: Vec<(u32, u32, u16)> = pap_runs
            .iter()
            .flatten()
            .map(|run| (run.start, run.end, run.istd))
            .collect();
        paragraphs.sort_by_key(|run| run.0);

        let language = self.language_charset();
        let mut cache: HashMap<(CharacterHints, u16), Charset> = HashMap::new();
        for piece in &pieces.pieces {
            let mut fc = piece.fc;
            let end = piece.fc + piece.len();
            while fc < end {
                let character = covering(&characters, fc, |run| (run.0, run.1));
                let paragraph = covering(&paragraphs, fc, |run| (run.0, run.1));
                let mut segment_end = end;
                let hints = character.map_or_else(CharacterHints::default, |index| {
                    segment_end = segment_end.min(characters[index].1);
                    characters[index].2
                });
                let istd = paragraph.map_or(0, |index| {
                    segment_end = segment_end.min(paragraphs[index].1);
                    paragraphs[index].2
                });
                if let Some(next) = next_start(&characters, fc, |run| run.0) {
                    segment_end = segment_end.min(next);
                }
                if let Some(next) = next_start(&paragraphs, fc, |run| run.0) {
                    segment_end = segment_end.min(next);
                }
                let segment_end = segment_end.max(fc + 1);
                let charset = *cache.entry((hints, istd)).or_insert_with(|| {
                    if let Some(chse) = hints.character_set {
                        return text::run_charset(chse, language);
                    }
                    let font_of = |istd: u16| self.styles.font(istd);
                    let font = hints
                        .font
                        .or_else(|| {
                            hints
                                .style
                                .filter(|&style| self.styles.is_character_style(style))
                                .and_then(font_of)
                        })
                        .or_else(|| font_of(istd))
                        .unwrap_or(self.styles.default_font());
                    fonts
                        .get(usize::from(font))
                        .copied()
                        .flatten()
                        .unwrap_or(language)
                });
                let table = self.decoder.table(charset);
                for at in fc..segment_end {
                    let byte = self.source[at as usize];
                    let target = TEXT_BASE + 2 * at as usize;
                    image[target..target + 2]
                        .copy_from_slice(&table[usize::from(byte)].to_le_bytes());
                }
                fc = segment_end;
            }
        }
    }

    /// Lower the formatted disk pages of one kind and their bin table.
    fn lower_pages(
        &mut self,
        runs: &[Vec<Run>],
        kind: Kind,
        index: usize,
        word_document: &mut Vec<u8>,
    ) {
        let mut groups = Vec::with_capacity(runs.len());
        for page in runs {
            let mut group = Vec::with_capacity(page.len());
            for run in page {
                let istd = self.styles.slot(run.istd);
                let (mut mapping, report, _) = self.mapping();
                let sprms = sprm::collect(&run.grpprl, run.location, report);
                let mut grpprl = sprm::lower(&sprms, &mut mapping, run.location, report);
                if kind == Kind::Character && grpprl.len() > 255 {
                    grpprl = fit(&grpprl, 255);
                    report.record(Defect::TruncatedSprm, run.location);
                }
                if !self.budget.charge(grpprl.len() + RUN_OVERHEAD) {
                    return;
                }
                let mut lowered = fkp::Lowered {
                    start: position(run.start),
                    end: position(run.end),
                    istd,
                    grpprl,
                };
                if kind == Kind::Paragraph && !fkp::fits_alone(&lowered) {
                    lowered.grpprl = self.huge_paragraph(&lowered.grpprl);
                }
                group.push(lowered);
            }
            groups.push(group);
        }
        let pages = fkp::pack(&groups, kind, &mut self.budget);
        if pages.pages.is_empty() {
            return;
        }
        let first = word_document.len().next_multiple_of(PAGE);
        if !self.budget.reserve(
            word_document,
            first - word_document.len() + pages.pages.len() * PAGE,
        ) {
            return;
        }
        word_document.resize(first, 0);
        for page in &pages.pages {
            word_document.extend_from_slice(page);
        }
        let table = pages.bin_table(offset_u32(first / PAGE));
        self.put(index, &table);
    }

    /// Move a paragraph property group into the `Data` stream behind
    /// `sprmPHugePapx` ([MS-DOC] 2.6.2).
    fn huge_paragraph(&mut self, grpprl: &[u8]) -> Vec<u8> {
        let size = u16::try_from(grpprl.len()).unwrap_or(u16::MAX);
        let Some(data) = lowered_data(&mut self.data, &mut self.budget, self.source.len()) else {
            return Vec::new();
        };
        if !self.budget.reserve(data, 2 + usize::from(size)) {
            return Vec::new();
        }
        let at = offset_u32(data.len());
        data.extend_from_slice(&size.to_le_bytes());
        data.extend_from_slice(&grpprl[..usize::from(size)]);
        let mut reference = 0x6646u16.to_le_bytes().to_vec();
        reference.extend_from_slice(&at.to_le_bytes());
        reference
    }

    /// Lower the piece table to a Word 97 CLX of Unicode pieces whose
    /// modifiers all name lowered `Prc` groups.
    ///
    /// A fast save can leave table properties in a piece modifier. They
    /// apply only to the row-end paragraphs of the piece, so such a piece is
    /// split at its paragraph ends and the table properties are kept only on
    /// the parts that end a table row, where Word 97 expects them. Fast-saved
    /// pieces may share bytes, so the splits are capped at one per piece and
    /// paragraph; a piece past the cap keeps its whole modifier unsplit.
    fn lower_pieces(&mut self, pieces: &PieceTable, pap_runs: &[Vec<Run>]) {
        let mut row_ends: Vec<(u32, bool)> = pap_runs
            .iter()
            .flatten()
            .map(|run| {
                let sprms = sprm::collect(&run.grpprl, run.location, &mut Report::default());
                let row_end = sprms
                    .iter()
                    .rev()
                    .find(|sprm| sprm.opcode == 25)
                    .and_then(|sprm| sprm.operand.first())
                    .and_then(|&value| sprm::boolean_value(25, value))
                    .unwrap_or(false);
                (run.end, row_end)
            })
            .collect();
        row_ends.sort_unstable();
        let mut split_allowance = pieces.pieces.len().saturating_add(row_ends.len());
        let mut groups = PieceGroups::default();
        // Each distinct Word 6 modifier lowers once: (whole, without table
        // properties, carries table properties).
        let mut modifiers: HashMap<u16, (u16, u16, bool)> = HashMap::new();
        let mut descriptors: Vec<(u32, u32, u16, u16)> = Vec::new();
        let mut split_capped = false;
        for piece in &pieces.pieces {
            let (full, reduced, has_table) = match modifiers.get(&piece.prm) {
                Some(&known) => known,
                None => {
                    let lowered = self.lower_modifier(pieces, piece, &mut groups);
                    modifiers.insert(piece.prm, lowered);
                    lowered
                },
            };
            let flags = piece.flags & 0x0007;
            let end = piece.fc + piece.len();
            let first = row_ends.partition_point(|&(fc, _)| fc <= piece.fc);
            let splits = row_ends[first..].partition_point(|&(fc, _)| fc < end);
            if !has_table || splits > split_allowance {
                if has_table && !std::mem::replace(&mut split_capped, true) {
                    let location = self.location(pointer::CLX);
                    self.report.record(Defect::PieceSplit, location);
                }
                if !self.budget.charge(PIECE_DESCRIPTOR) {
                    return;
                }
                descriptors.push((piece.cp_start, piece.fc, flags, full));
                continue;
            }
            split_allowance -= splits;
            if !self
                .budget
                .charge(PIECE_DESCRIPTOR.saturating_mul(splits + 1))
            {
                return;
            }
            let mut start = piece.fc;
            for &(mark_end, row_end) in &row_ends[first..first + splits] {
                let prm = if row_end { full } else { reduced };
                descriptors.push((piece.cp_start + (start - piece.fc), start, flags, prm));
                start = mark_end;
            }
            let last_row_end = row_ends
                .binary_search_by_key(&end, |&(fc, _)| fc)
                .ok()
                .is_some_and(|index| row_ends[index].1);
            let prm = if last_row_end { full } else { reduced };
            descriptors.push((piece.cp_start + (start - piece.fc), start, flags, prm));
        }
        let mut clx = Vec::new();
        for group in &groups.list {
            clx.push(0x01);
            clx.extend_from_slice(&u16::try_from(group.len()).unwrap_or(0).to_le_bytes());
            clx.extend_from_slice(group);
        }
        clx.push(0x02);
        let plc_len = descriptors.len() * 12 + 4;
        clx.extend_from_slice(&offset_u32(plc_len).to_le_bytes());
        for (cp, ..) in &descriptors {
            clx.extend_from_slice(&cp.to_le_bytes());
        }
        clx.extend_from_slice(&pieces.character_count().to_le_bytes());
        for (_, fc, flags, prm) in &descriptors {
            clx.extend_from_slice(&flags.to_le_bytes());
            clx.extend_from_slice(&position(*fc).to_le_bytes());
            clx.extend_from_slice(&prm.to_le_bytes());
        }
        self.put(pointer::CLX, &clx);
    }

    /// The lowered modifiers of `piece`: the whole modifier, the modifier
    /// without its table properties, and whether it has any.
    fn lower_modifier(
        &mut self,
        pieces: &PieceTable,
        piece: &text::Piece,
        groups: &mut PieceGroups,
    ) -> (u16, u16, bool) {
        let location = piece.fc;
        let word6 = if piece.prm == 0 {
            None
        } else if piece.prm & 1 == 0 {
            Some(vec![
                ((piece.prm & 0x00FE) >> 1) as u8,
                (piece.prm >> 8) as u8,
            ])
        } else {
            pieces.groups.get(usize::from(piece.prm >> 1)).cloned()
        };
        let sprms = word6.map_or_else(Vec::new, |grpprl| {
            sprm::collect(&grpprl, location, &mut self.report)
        });
        let full = self.piece_modifier(&sprms, location, groups);
        if !sprms.iter().any(|sprm| sprm::is_table_opcode(sprm.opcode)) {
            return (full, full, false);
        }
        let without_table: Vec<_> = sprms
            .iter()
            .filter(|sprm| !sprm::is_table_opcode(sprm.opcode))
            .cloned()
            .collect();
        let reduced = self.piece_modifier(&without_table, location, groups);
        (full, reduced, true)
    }

    /// The Word 97 `Prm` naming the lowered form of `sprms`, adding the
    /// group to `groups` unless an equal one is listed; 0 when nothing is
    /// left to apply.
    fn piece_modifier(
        &mut self,
        sprms: &[sprm::Owned],
        location: u32,
        groups: &mut PieceGroups,
    ) -> u16 {
        let (mut mapping, report, _) = self.mapping();
        let lowered = sprm::lower(sprms, &mut mapping, location, report);
        if lowered.is_empty() {
            return 0;
        }
        if let Some(&index) = groups.index.get(&lowered) {
            return index;
        }
        if !self.budget.charge(lowered.len().saturating_mul(2) + 3) {
            return 0;
        }
        let Ok(index) = u16::try_from(groups.list.len()).map(|index| (index << 1) | 1) else {
            return 0;
        };
        groups.index.insert(lowered.clone(), index);
        groups.list.push(lowered);
        index
    }

    /// Lower the section table and each section's properties, returning
    /// every section's header flags (`grpfIhdt`).
    fn lower_sections(&mut self, word_document: &mut Vec<u8>) -> Result<Vec<u8>> {
        let Some(plc) = self.fib.section_table(self.source)? else {
            return Ok(Vec::new());
        };
        if plc.len() < 20 || !(plc.len() - 4).is_multiple_of(16) {
            return Err(Error::Corrupted(
                "PlcfSed does not contain complete CP and SED arrays".into(),
            ));
        }
        let count = (plc.len() - 4) / 16;
        if !self
            .budget
            .charge(plc.len() + count.saturating_mul(1 + SECTION_GROUP_ENTRY))
        {
            return Ok(Vec::new());
        }
        let mut lowered = plc.to_vec();
        let mut flags = Vec::with_capacity(count);
        // Sections may share one property group; each group lowers once.
        let mut lowered_groups: HashMap<u32, (u32, u8)> = HashMap::with_capacity(count);
        for index in 0..count {
            let sed = (count + 1) * 4 + index * 12;
            let fc_sepx =
                u32::from_le_bytes([plc[sed + 2], plc[sed + 3], plc[sed + 4], plc[sed + 5]]);
            let mut header_flags = 0;
            let mut new_fc = u32::MAX;
            if let Some(&(known_fc, known_flags)) = lowered_groups.get(&fc_sepx) {
                new_fc = known_fc;
                header_flags = known_flags;
            } else if fc_sepx != u32::MAX {
                let group = self.source.get(fc_sepx as usize..).unwrap_or_default();
                let (size, data) = group.split_first_chunk::<2>().ok_or_else(|| {
                    Error::Corrupted("SEPX size extends beyond WordDocument".into())
                })?;
                let grpprl = data
                    .get(..usize::from(u16::from_le_bytes(*size)))
                    .ok_or_else(|| Error::Corrupted("SEPX extends beyond WordDocument".into()))?;
                // Groups at different offsets may share bytes, so
                // each one is charged before it is collected.
                if !self
                    .budget
                    .charge(grpprl.len().saturating_mul(SECTION_GROUP_FACTOR))
                {
                    break;
                }
                let (mut mapping, report, _) = self.mapping();
                let mut sprms = sprm::collect(grpprl, fc_sepx, report);
                if sprms.iter().map(sprm::Owned::encoded_len).sum::<usize>() != grpprl.len() {
                    return Err(Error::Corrupted(
                        "SEPX ends inside a legacy Word SPRM".into(),
                    ));
                }
                if sprm::repair_columns(&mut sprms) {
                    report.record(Defect::SectionColumns, fc_sepx);
                }
                header_flags = sprms
                    .iter()
                    .rev()
                    .find(|sprm| sprm.opcode == 153)
                    .and_then(|sprm| sprm.operand.first().copied())
                    .unwrap_or(0);
                let sepx = sprm::lower(&sprms, &mut mapping, fc_sepx, report);
                let at = offset_u32(word_document.len());
                let size = i16::try_from(sepx.len())
                    .map_err(|_| {
                        Error::Corrupted(
                            "translated SEPX exceeds the Word 97 section property length".into(),
                        )
                    })?
                    .to_le_bytes();
                if !self.budget.reserve(word_document, 2 + sepx.len()) {
                    break;
                }
                new_fc = at;
                word_document.extend_from_slice(&size);
                word_document.extend_from_slice(&sepx);
                lowered_groups.insert(fc_sepx, (new_fc, header_flags));
            }
            lowered[sed + 2..sed + 6].copy_from_slice(&new_fc.to_le_bytes());
            flags.push(header_flags);
        }
        self.put(pointer::PLCFSED, &lowered);
        Ok(flags)
    }

    /// Expand the Word 6 header table, which lists only the stories the
    /// document and section flags call for, to the Word 97 `PlcfHdd` with
    /// six separator slots and six slots per section ([MS-DOC] 2.8.13).
    fn lower_headers(&mut self, section_flags: &[u8]) {
        let total = self.fib.character_counts()[2];
        let location = self.location(pointer::PLCFHDD);
        let Some(plc) = self.word6_table(pointer::PLCFHDD) else {
            return;
        };
        if total == 0 || section_flags.is_empty() {
            return;
        }
        let cps: Vec<u32> = plc
            .chunks_exact(4)
            .map(|cp| u32::from_le_bytes([cp[0], cp[1], cp[2], cp[3]]).min(total - 1))
            .collect();
        let separators = self
            .word6_table(pointer::DOP)
            .and_then(|dop| dop.get(1).copied())
            .unwrap_or(0);
        // The table lists the start of each story it holds, then the end of
        // the last story and the subdocument's final paragraph mark; with
        // the positions clipped to that mark, the trailing entries are empty
        // stories, which stand for nothing when no flag claims them.
        let mut stories = cps.windows(2).map(|pair| (pair[0], pair[1]));
        let mut lowered = Vec::with_capacity(6 * (section_flags.len() + 1) + 2);
        let mut cursor = 0u32;
        let mut missing = false;
        for flags in std::iter::once(separators).chain(section_flags.iter().copied()) {
            for bit in 0..6 {
                if flags & (1 << bit) == 0 {
                    lowered.push(cursor);
                    continue;
                }
                match stories.next() {
                    Some((start, end)) if start >= cursor && end >= start => {
                        lowered.push(start);
                        cursor = end;
                    },
                    _ => {
                        missing = true;
                        lowered.push(cursor);
                    },
                }
            }
        }
        if missing || stories.any(|(start, end)| end > start) {
            self.report.record(Defect::HeaderStory, location);
        }
        lowered.push(total - 1);
        lowered.push(total);
        let bytes: Vec<u8> = lowered.iter().flat_map(|cp| cp.to_le_bytes()).collect();
        self.put(pointer::PLCFHDD, &bytes);
    }

    fn lower_bookmarks(&mut self) {
        let location = self.location(pointer::STTBF_BKMK);
        let Some(names) = self.word6_table(pointer::STTBF_BKMK) else {
            return;
        };
        let Some(strings) = strings::sttbf(names, 0) else {
            self.report.record(Defect::Table, location);
            return;
        };
        let charset = self.table_charset();
        let decoded: Vec<(Vec<u16>, Vec<u8>)> = strings
            .iter()
            .map(|(name, _)| {
                (
                    strings::decode(name, charset, &mut self.decoder),
                    Vec::new(),
                )
            })
            .collect();
        let mut unique = std::collections::HashSet::new();
        if decoded
            .iter()
            .any(|(name, _)| name.is_empty() || name.len() >= 40 || !unique.insert(name.clone()))
        {
            self.report.record(Defect::Table, location);
            return;
        }
        self.put(pointer::STTBF_BKMK, &strings::sttb(&decoded, 0));
        self.copy(pointer::PLCFBKF);
        self.copy(pointer::PLCFBKL);
    }

    /// The 8-bit associated strings (`SttbfAssoc`, FIB pair 32) of a Word
    /// 6.0/95 or Word for Windows 2.0 document (or a Word for Macintosh 4/5
    /// one, translated into the same form) — template, title, subject,
    /// keywords, comments, author and last author, in the Word 97 slot
    /// order, which these releases already use — as the extended
    /// `SttbfAssoc` of eighteen strings. A table that does not parse, or
    /// holds more strings or longer ones than Word 97 allows, is recorded as
    /// [`Defect::Table`] and read as absent.
    fn lower_associated_strings(&mut self) {
        const SLOTS: usize = 18;
        /// The longest string Word 97 allows in a slot.
        const LONGEST: usize = 255;
        let location = self.location(pointer::STTBF_ASSOC);
        let Some(table) = self.word6_table(pointer::STTBF_ASSOC) else {
            return;
        };
        let strings = strings::sttbf(table, 0)
            .filter(|strings| strings.len() <= SLOTS)
            .filter(|strings| strings.iter().all(|(text, _)| text.len() <= LONGEST))
            // The write-reservation password slot holds at most 15.
            .filter(|strings| strings.get(17).is_none_or(|(text, _)| text.len() <= 15));
        let Some(strings) = strings else {
            self.report.record(Defect::Table, location);
            return;
        };
        let charset = self.table_charset();
        let mut decoded: Vec<(Vec<u16>, Vec<u8>)> = strings
            .iter()
            .map(|(text, _)| {
                (
                    strings::decode(text, charset, &mut self.decoder),
                    Vec::new(),
                )
            })
            .collect();
        decoded.resize(SLOTS, (Vec::new(), Vec::new()));
        self.put(pointer::STTBF_ASSOC, &strings::sttb(&decoded, 0));
    }

    /// Word 6 starts a comment story with a field that prints the page
    /// number above the comment, followed by the U+0005 reference mark that
    /// Word 97 starts the story with. Each story start moves to its mark;
    /// the heading field stays in the document text.
    fn comment_stories(&mut self, plc: &[u8], pieces: &PieceTable) -> Vec<u8> {
        let counts = self.fib.character_counts();
        let base: u32 = counts[..4].iter().sum();
        let mut cps: Vec<u32> = plc
            .chunks_exact(4)
            .map(|cp| u32::from_le_bytes([cp[0], cp[1], cp[2], cp[3]]))
            .collect();
        let mut moved = false;
        for index in 0..cps.len().saturating_sub(2) {
            let (start, end) = (cps[index], cps[index + 1]);
            if self.byte_at(pieces, base + start) == Some(0x05) {
                continue;
            }
            if let Some(mark) =
                (start..end).find(|&cp| self.byte_at(pieces, base + cp) == Some(0x05))
            {
                cps[index] = mark;
                moved = true;
            }
        }
        if moved {
            let location = self.location(pointer::PLCFAND_TXT);
            self.report.record(Defect::CommentHeading, location);
        }
        cps.iter().flat_map(|cp| cp.to_le_bytes()).collect()
    }

    /// The Word 6 text byte at character position `cp`.
    fn byte_at(&self, pieces: &PieceTable, cp: u32) -> Option<u8> {
        let index = pieces.pieces.partition_point(|piece| piece.cp_end <= cp);
        let piece = pieces
            .pieces
            .get(index)
            .filter(|piece| piece.cp_start <= cp)?;
        let fc = u64::from(piece.fc) + u64::from(cp - piece.cp_start);
        self.source.get(usize::try_from(fc).ok()?).copied()
    }

    fn lower_comments(&mut self, pieces: &PieceTable) {
        let location = self.location(pointer::PLCFAND_REF);
        let Some(references) = self.word6_table(pointer::PLCFAND_REF) else {
            return;
        };
        let record = 4 + strings::WORD6_ATRD;
        if references.len() < 4 || (references.len() - 4) % record != 0 {
            self.report.record(Defect::Table, location);
            return;
        }
        let count = (references.len() - 4) / record;
        let charset = self.ansi_charset();
        let mut lowered = references[..(count + 1) * 4].to_vec();
        for index in 0..count {
            let at = (count + 1) * 4 + index * strings::WORD6_ATRD;
            let atrd = &references[at..at + strings::WORD6_ATRD];
            lowered.extend_from_slice(&strings::comment_descriptor(
                atrd,
                charset,
                &mut self.decoder,
            ));
        }
        let owners: Vec<u8> = self
            .word6_table(pointer::GRP_ATN_OWNERS)
            .map(strings::pascal_strings)
            .unwrap_or_default()
            .iter()
            .flat_map(|owner| {
                let name = strings::decode(owner, charset, &mut self.decoder);
                let mut xst = u16::try_from(name.len())
                    .unwrap_or(0)
                    .to_le_bytes()
                    .to_vec();
                xst.extend(name.iter().flat_map(|unit| unit.to_le_bytes()));
                xst
            })
            .collect();
        self.put(pointer::PLCFAND_REF, &lowered);
        if let Some(stories) = self.word6_table(pointer::PLCFAND_TXT) {
            let stories = self.comment_stories(stories, pieces);
            self.put(pointer::PLCFAND_TXT, &stories);
        }
        self.put(pointer::GRP_ATN_OWNERS, &owners);
        if self.word6_table(pointer::PLCFATN_BKF).is_some() {
            let location = self.location(pointer::PLCFATN_BKF);
            self.report.omit(Omission::CommentRanges, location);
        }
    }

    fn lower_revision_authors(&mut self) {
        let location = self.location(pointer::STTBF_RMARK);
        let Some(table) = self.word6_table(pointer::STTBF_RMARK) else {
            return;
        };
        // Word 6 follows each author with a two-byte index that Word 97's
        // SttbfRMark does not carry.
        let Some(strings) = strings::sttbf(table, 2) else {
            self.report.record(Defect::Table, location);
            return;
        };
        let charset = self.table_charset();
        let decoded: Vec<(Vec<u16>, Vec<u8>)> = strings
            .iter()
            .map(|(name, _)| {
                (
                    strings::decode(name, charset, &mut self.decoder),
                    Vec::new(),
                )
            })
            .collect();
        self.put(pointer::STTBF_RMARK, &strings::sttb(&decoded, 0));
    }

    fn note_omissions(&mut self) {
        let counts = self.fib.character_counts();
        for (index, omission) in [
            (pointer::PLCFDOA_MOM, Omission::DrawingObjects),
            (pointer::PLCFDOA_HDR, Omission::DrawingObjects),
            (pointer::PLCMCR, Omission::Macros),
            (pointer::CMDS, Omission::Customizations),
            (pointer::STTBF_GLSY, Omission::Glossary),
            (pointer::PLCFTXBX_TXT, Omission::TextBoxes),
            (pointer::PLCFHDRTXBX_TXT, Omission::TextBoxes),
            (pointer::STTBF_ATN_BKMK, Omission::CommentRanges),
        ] {
            // An empty customization table is the two-byte header alone.
            let minimum = if index == pointer::CMDS { 3 } else { 1 };
            if self
                .word6_table(index)
                .is_some_and(|table| table.len() >= minimum)
            {
                let location = self.location(index);
                self.report.omit(omission, location);
            }
        }
        if counts[3] != 0 {
            self.report.omit(Omission::Macros, 0);
        }
        if counts[6] != 0 || counts[7] != 0 {
            self.report.omit(Omission::TextBoxes, 0);
        }
    }

    /// Write the Word 97 FIB ([MS-DOC] 2.5.1) at the start of the lowered
    /// `WordDocument`.
    fn write_fib(&self, word_document: &mut [u8]) {
        let length = offset_u32(word_document.len());
        let fib = &mut word_document[..FIB_LEN];
        let put16 = |fib: &mut [u8], at: usize, value: u16| {
            fib[at..at + 2].copy_from_slice(&value.to_le_bytes());
        };
        let put32 = |fib: &mut [u8], at: usize, value: u32| {
            fib[at..at + 4].copy_from_slice(&value.to_le_bytes());
        };
        put16(fib, 0, 0xA5EC);
        put16(fib, 2, 0x00C1);
        put16(fib, 6, self.fib.language_id());
        let mut flags = 0x0004 | 0x0200;
        if self.fib.is_template() {
            flags |= 0x0001;
        }
        if self.fib.is_glossary() {
            flags |= 0x0002;
        }
        if self.fib.has_pictures() {
            flags |= 0x0008;
        }
        put16(fib, 10, flags);
        put16(fib, 12, 0x00BF);
        put16(fib, 32, 14);
        put16(fib, 60, self.fib.language_id());
        put16(fib, 62, 22);
        put32(fib, 64, length);
        for (index, count) in self.fib.character_counts().into_iter().enumerate() {
            put32(fib, 76 + index * 4, count);
        }
        put16(fib, 152, u16::try_from(WORD97_PAIRS).unwrap_or(0));
        for (index, (fc, lcb)) in self.pointers.iter().enumerate() {
            put32(fib, 154 + index * 8, *fc);
            put32(fib, 158 + index * 8, *lcb);
        }
    }
}

/// The index of the run in `runs` (sorted by start) that contains `fc`.
fn covering<T>(runs: &[T], fc: u32, range: impl Fn(&T) -> (u32, u32)) -> Option<usize> {
    let index = runs
        .partition_point(|run| range(run).0 <= fc)
        .checked_sub(1)?;
    let (start, end) = range(&runs[index]);
    (start <= fc && fc < end).then_some(index)
}

/// The first run start after `fc`.
fn next_start<T>(runs: &[T], fc: u32, start: impl Fn(&T) -> u32) -> Option<u32> {
    let index = runs.partition_point(|run| start(run) <= fc);
    runs.get(index).map(start)
}

/// The longest prefix of whole SPRMs in `grpprl` that fits `limit` bytes.
fn fit(grpprl: &[u8], limit: usize) -> Vec<u8> {
    let Ok(sprms) = crate::sprm::parse_sprms(grpprl) else {
        return Vec::new();
    };
    let end = sprms
        .iter()
        .map(|sprm| sprm.offset + sprm.size)
        .take_while(|&end| end <= limit)
        .last()
        .unwrap_or(0);
    grpprl[..end].to_vec()
}
