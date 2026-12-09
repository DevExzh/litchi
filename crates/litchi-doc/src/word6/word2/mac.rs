//! Word for Macintosh 4/5 documents.
//!
//! A Word for Macintosh 4/5 file is laid out as a Word for Windows 2.0 file
//! with every integer big-endian and every bit field allocated from the
//! most significant bit. Its FIB has `fcMin`, `fcMac` and `cbMac` at 0x14,
//! the story lengths from 0x24, twenty `fc`/`lcb` pairs at 0x40, the
//! bin-table page counts at 0xB8 and eleven more pairs at 0xBC. It has no
//! FFN font table: characters name Macintosh font numbers, which the second
//! pair list maps to names. The paragraph mark is a single carriage return
//! and the cell mark a single 0x07. Each structure below was established on
//! the files themselves; a stored property whose layout was not is skipped
//! and recorded, never guessed.

use std::collections::HashMap;

use super::super::Version;
use super::super::fib::{Fib, PAIR_COUNT};
use super::super::lower::{Budget, Report, pointer};
use super::super::{Defect, Omission, Word2Defect};
use super::sprm::StyleIndexes;
use crate::package::{Error, Result};

/// Bytes through the last FIB field the reader consults (the second pair
/// list ends at 0xFE).
const FIB_LEN: usize = 0x100;
/// The first and second pair lists.
const FIRST_PAIRS: usize = 0x40;
const SECOND_PAIRS: usize = 0xBC;
/// Where each first-list pair goes among the Word 6 pairs.
const FIRST_PAIR_MAP: [(usize, usize); 8] = [
    (1, pointer::STSHF),
    (2, pointer::PLCFFND_REF),
    (3, pointer::PLCFFND_TXT),
    (4, pointer::PLCFSED),
    (8, pointer::PLCFHDD),
    (9, pointer::PLCFBTE_CHPX),
    (10, pointer::PLCFBTE_PAPX),
    (18, pointer::CLX),
];
/// The first-list pair of the document properties (`DOP`), whose page
/// size and margins the sections carry.
const DOP_PAIR: usize = 15;
/// The second-list pair of the font table.
const FONT_PAIR: usize = 1;
/// The second-list pair of the summary strings.
const SUMMARY_PAIR: usize = 4;
/// First-list pairs whose content the reader does not interpret, among
/// them pair 0, the stylesheet as first saved. Pair 13 (the print record)
/// and 16 (the printer name) are not document content, as for Word 6.0/95,
/// and are not listed.
const UNREAD_FIRST: [usize; 9] = [0, 5, 6, 7, 11, 12, 14, 17, 19];
/// The `DOP` bytes the page properties are read from; the fields after the
/// gutter, the default tab width among them, are not read.
const DOP_READ: usize = 14;
const UNREAD_SECOND: [usize; 9] = [0, 2, 3, 5, 6, 7, 8, 9, 10];
/// The fast-saved flag of byte 0x0A.
const COMPLEX: u8 = 0x20;

fn word(data: &[u8], at: usize) -> Option<u16> {
    data.get(at..at + 2)
        .map(|bytes| u16::from_be_bytes([bytes[0], bytes[1]]))
}

fn long(data: &[u8], at: usize) -> Option<u32> {
    data.get(at..at + 4)
        .map(|bytes| u32::from_be_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
}

/// One pair of either list.
fn pair(file: &[u8], at: usize) -> (u32, u32) {
    (
        long(file, at).unwrap_or(0),
        u32::from(word(file, at + 4).unwrap_or(0)),
    )
}

/// The tables a Macintosh file keeps outside the Word 6 pairs.
#[derive(Debug, Clone, Copy, Default)]
pub(super) struct Layout {
    pub(super) fonts: (u32, u32),
    pub(super) dop: (u32, u32),
    pub(super) summary: (u32, u32),
}

/// The FIB of `file` in the Word 6 form, its pairs addressing the file,
/// and the tables kept elsewhere.
///
/// # Errors
///
/// Returns [`Error::Corrupted`] when the file is shorter than the FIB.
pub(super) fn fib(file: &[u8]) -> Result<(Fib, Layout)> {
    if file.len() < FIB_LEN {
        return Err(Error::Corrupted(format!(
            "the Word for Macintosh FIB needs {FIB_LEN} bytes; the file has {}",
            file.len()
        )));
    }
    let value = |at: usize| long(file, at).unwrap_or(0);
    let mut ccp = [0u32; 8];
    for (index, count) in ccp.iter_mut().take(3).enumerate() {
        *count = value(0x24 + index * 4);
    }
    let mut pairs = [(0u32, 0u32); PAIR_COUNT];
    for (from, to) in FIRST_PAIR_MAP {
        pairs[to] = pair(file, FIRST_PAIRS + from * 6);
    }
    let flags = if file[0x0A] & COMPLEX != 0 { 0x0004 } else { 0 };
    let fib = Fib {
        nfib: word(file, 2).unwrap_or(0),
        version: Version::MacWord,
        product: 0,
        lid: 0,
        flags,
        key: 0,
        // The Macintosh character set, for the text and the table strings.
        chse: 0x0100,
        chse_tables: 0x0100,
        fc_min: value(0x14),
        fc_mac: value(0x18),
        cb_mac: value(0x1C),
        ccp,
        pn_chp_first: 0,
        pn_pap_first: 0,
        cpn_bte_chp: word(file, 0xB8).unwrap_or(0),
        cpn_bte_pap: word(file, 0xBA).unwrap_or(0),
        pairs,
    };
    let layout = Layout {
        fonts: pair(file, SECOND_PAIRS + FONT_PAIR * 6),
        dop: pair(file, FIRST_PAIRS + DOP_PAIR * 6),
        summary: pair(file, SECOND_PAIRS + SUMMARY_PAIR * 6),
    };
    Ok((fib, layout))
}

/// Record each table the reader does not interpret, at its file offset.
pub(super) fn record_unread_tables(file: &[u8], report: &mut Report) {
    let first = UNREAD_FIRST.iter().map(|&index| FIRST_PAIRS + index * 6);
    let second = UNREAD_SECOND.iter().map(|&index| SECOND_PAIRS + index * 6);
    for at in first.chain(second) {
        let (fc, lcb) = pair(file, at);
        if lcb != 0 {
            report.record_word2(Word2Defect::UnreadTable, fc);
        }
    }
    let (fc, lcb) = pair(file, FIRST_PAIRS + DOP_PAIR * 6);
    if usize::try_from(lcb).is_ok_and(|lcb| lcb > DOP_READ) {
        let at = u32::try_from(DOP_READ).unwrap_or(u32::MAX);
        report.record_word2(Word2Defect::UnreadTable, fc.saturating_add(at));
    }
}

/// The bytes of `file` at pair `(fc, lcb)`, if it is in the file.
pub(super) fn table(file: &[u8], (fc, lcb): (u32, u32)) -> Option<&[u8]> {
    if lcb == 0 {
        return None;
    }
    let start = usize::try_from(fc).ok()?;
    let end = start.checked_add(usize::try_from(lcb).ok()?)?;
    file.get(start..end)
}

/// The summary strings — a big-endian total length and 8-bit Pascal
/// strings in the order of the Summary Info dialog: title, subject, author,
/// version, keywords and last author — as a little-endian Word 2.0
/// associated-strings table in the Word 97 slot order (title 2, subject 3,
/// keywords 4, author 6, last author 7). The version note has no slot and
/// is not carried. `None` when the table does not parse.
pub(super) fn associated_strings(data: &[u8], budget: &mut Budget) -> Option<Vec<u8>> {
    if !budget.charge(data.len() * 2 + 16) {
        return None;
    }
    let total = usize::from(word(data, 0)?).min(data.len());
    let mut strings: Vec<&[u8]> = Vec::new();
    let mut at = 2;
    while at < total {
        let len = usize::from(data[at]);
        strings.push(data.get(at + 1..at + 1 + len)?);
        at += 1 + len;
    }
    let slot = |index: usize| strings.get(index).copied().unwrap_or(&[]);
    let ordered = [
        &[][..],
        &[],
        slot(0),
        slot(1),
        slot(4),
        &[],
        slot(2),
        slot(5),
    ];
    let mut out = vec![0, 0];
    for text in ordered {
        out.push(u8::try_from(text.len()).ok()?);
        out.extend_from_slice(text);
    }
    let total = u16::try_from(out.len()).ok()?;
    out[..2].copy_from_slice(&total.to_le_bytes());
    Some(out)
}

/// The Word 6 font index of each Macintosh font number the font table
/// names.
#[derive(Debug, Default)]
pub(super) struct Fonts {
    indexes: HashMap<u16, u16>,
}

impl Fonts {
    /// The Word 6 font index of Macintosh font number `id`.
    pub(super) fn index(&self, id: u16) -> Option<u16> {
        self.indexes.get(&id).copied()
    }
}

/// Translate the font table — a two-byte count and, per font, two reserved
/// bytes, the two-byte font number and an 8-bit Pascal name — into a Word 6
/// `SttbfFfn`. Each font has the Macintosh character set, except a font
/// named Symbol, which has the Symbol character set. A table that does not
/// parse is recorded as [`Defect::Table`]; the fonts read until then are
/// kept.
pub(super) fn fonts(
    data: Option<&[u8]>,
    location: u32,
    report: &mut Report,
    budget: &mut Budget,
) -> (Vec<u8>, Fonts) {
    let mut fonts = Fonts::default();
    let Some(data) = data else {
        return (Vec::new(), fonts);
    };
    // Each font of at least five bytes gains two; the map holds one entry
    // per font, twice over for its spare capacity.
    let count = data.len() / 5;
    let entry = 2 * (size_of::<(u16, u16)>() + 8);
    if !budget.charge(data.len() * 2 + 2 + count * entry) {
        return (Vec::new(), fonts);
    }
    let declared = word(data, 0).map_or(0, usize::from);
    let mut out = vec![0, 0];
    let mut at = 2;
    let mut index = 0u16;
    for _ in 0..declared.min(count) {
        let (Some(id), Some(&len)) = (word(data, at + 2), data.get(at + 4)) else {
            report.record(Defect::Table, location);
            break;
        };
        let Some(name) = data.get(at + 5..at + 5 + usize::from(len)) else {
            report.record(Defect::Table, location);
            break;
        };
        at += 5 + usize::from(len);
        let name = &name[..name.len().min(249)];
        if out.len() + 7 + name.len() > usize::from(u16::MAX) {
            report.record(Defect::Table, location);
            break;
        }
        let charset = if name == b"Symbol" { 2 } else { 77 };
        out.push(u8::try_from(6 + name.len()).unwrap_or(u8::MAX));
        out.push(0);
        out.extend_from_slice(&400u16.to_le_bytes());
        out.push(charset);
        out.push(0);
        out.extend_from_slice(name);
        out.push(0);
        fonts.indexes.entry(id).or_insert(index);
        index = index.saturating_add(1);
    }
    let total = u16::try_from(out.len()).unwrap_or(u16::MAX);
    out[..2].copy_from_slice(&total.to_le_bytes());
    (out, fonts)
}

/// The Word 6 section properties of the page size and margins the `DOP`
/// stores: height, width, top, left, bottom and right margins and the
/// gutter, each a two-byte twip value.
pub(super) fn page_properties(dop: Option<&[u8]>) -> Vec<u8> {
    let Some(dop) = dop.filter(|dop| dop.len() >= DOP_READ) else {
        return Vec::new();
    };
    let mut out = Vec::with_capacity(7 * 3);
    // sprmSYaPage, sprmSXaPage, sprmSDyaTop, sprmSDxaLeft, sprmSDyaBottom,
    // sprmSDxaRight, sprmSDzaGutter.
    for (index, opcode) in [165u8, 164, 168, 166, 169, 167, 170]
        .into_iter()
        .enumerate()
    {
        out.push(opcode);
        out.extend_from_slice(
            &dop[index * 2..index * 2 + 2]
                .iter()
                .rev()
                .copied()
                .collect::<Vec<_>>(),
        );
    }
    out
}

/// The `plc` with each of its character positions and each of the
/// `data`-byte words after them in little-endian order, or `None` when its
/// length is not that of such a table.
pub(super) fn little_endian_plc(plc: &[u8], data: usize, budget: &mut Budget) -> Option<Vec<u8>> {
    if plc.len() < 4 || (plc.len() - 4) % (4 + data) != 0 || !budget.charge(plc.len()) {
        return None;
    }
    let entries = (plc.len() - 4) / (4 + data);
    let mut out = Vec::with_capacity(plc.len());
    for cp in plc[..(entries + 1) * 4].chunks_exact(4) {
        out.extend(cp.iter().rev());
    }
    for item in plc[(entries + 1) * 4..].chunks_exact(2) {
        out.extend(item.iter().rev());
    }
    Some(out)
}

/// The pages a Macintosh bin table lists: all of them in a fast-saved
/// file, the first of `count` consecutive pages otherwise. Pages past the
/// end of the file are recorded as [`Defect::FormattedDiskPage`].
pub(super) fn pages(
    table: Option<&[u8]>,
    count: u16,
    file: &[u8],
    report: &mut Report,
    location: u32,
) -> Vec<u32> {
    let available = u32::try_from(file.len() / 512).unwrap_or(u32::MAX);
    let mut listed = Vec::new();
    if let Some(table) = table.filter(|table| table.len() >= 10 && (table.len() - 4) % 6 == 0) {
        let entries = (table.len() - 4) / 6;
        let mut seen = vec![0u64; 1 << 10];
        for index in 0..entries {
            let Some(number) = word(table, (entries + 1) * 4 + index * 2) else {
                break;
            };
            let (slot, bit) = (usize::from(number >> 6), 1u64 << (number & 63));
            if seen[slot] & bit == 0 {
                seen[slot] |= bit;
                listed.push(u32::from(number));
            }
        }
    } else if table.is_some() {
        report.record(Defect::Table, location);
    }
    if listed.len() >= usize::from(count) || listed.is_empty() {
        return listed;
    }
    let start = listed[0];
    let end = start + u32::from(count);
    if end > available {
        report.record(Defect::FormattedDiskPage, available.saturating_mul(512));
    }
    (start..end.min(available)).collect()
}

/// The fields of a stored Macintosh `CHP`, a prefix of twelve bytes.
const CHP_LEN: usize = 12;
/// The most bytes [`character`] writes.
pub(super) const MAX_CHARACTER_GROUP: usize = 7 * 2 + 2 + 2 + 3 + 3 + 2 + 3 + 3;

/// Translate the Macintosh character property group `chpx` at file offset
/// `location` into Word 6 SPRMs.
///
/// Byte 0 holds the toggles from its high bit: bold, italic, an unknown
/// flag, outline, shadow, small capitals, capitals and hidden; each set
/// toggle becomes 129, the opposite of the style's value. Byte 1 says which
/// values are stored: special character (0x40), colour (0x20), font (0x10),
/// size (0x08), underline (0x04), position (0x02) and spacing (0x01). The
/// font number is at bytes 2 and 3, the size in half points at 4, the
/// position in signed half points at 5, the spacing in signed sixteenths of
/// a point at 6, and byte 7 holds the colour in its high four bits and the
/// underline in the three bits above the lowest. A special character with
/// a picture location (a twelve-byte group) names a Macintosh picture, which
/// is not read.
pub(super) fn character(
    chpx: &[u8],
    fonts: &Fonts,
    location: u32,
    report: &mut Report,
    out: &mut Vec<u8>,
) {
    let mut chp = [0u8; CHP_LEN];
    let stored = chpx.len().min(CHP_LEN);
    chp[..stored].copy_from_slice(&chpx[..stored]);
    for (mask, opcode) in [
        (0x80, 85),
        (0x40, 86),
        (0x10, 88),
        (0x08, 89),
        (0x04, 90),
        (0x02, 91),
        (0x01, 92),
    ] {
        if chp[0] & mask != 0 {
            out.extend_from_slice(&[opcode, 129]);
        }
    }
    let stored_values = chp[1];
    if chp[0] & 0x20 != 0 || stored_values & 0x80 != 0 {
        report.record_word2_first(Word2Defect::CharacterFlag, location);
    }
    if stored_values & 0x40 != 0 {
        out.extend_from_slice(&[117, 1]);
        if stored >= CHP_LEN {
            report.omit_instance(Omission::Picture, location);
        }
    }
    if stored_values & 0x20 != 0 {
        match chp[7] >> 4 {
            // Black, blue, cyan, green, magenta, red, yellow and white, in
            // the order of Word's colour index from 1.
            colour @ 0..=7 => out.extend_from_slice(&[98, colour + 1]),
            _ => report.record_word2_first(Word2Defect::CharacterFlag, location),
        }
    }
    if stored_values & 0x10 != 0 {
        let id = u16::from_be_bytes([chp[2], chp[3]]);
        match fonts.index(id) {
            Some(index) => {
                out.push(93);
                out.extend_from_slice(&index.to_le_bytes());
            },
            None => report.record_word2_unknown_font(id),
        }
    }
    if stored_values & 0x08 != 0 {
        out.extend_from_slice(&[99, chp[4], 0]);
    }
    if stored_values & 0x04 != 0 {
        out.extend_from_slice(&[94, (chp[7] >> 1) & 0x07]);
    }
    if stored_values & 0x02 != 0 {
        out.push(101);
        out.extend_from_slice(&i16::from(chp[5].cast_signed()).to_le_bytes());
    }
    if stored_values & 0x01 != 0 {
        // Sixteenths of a point, each a twentieth of a point times 5/4,
        // rounded to the nearest twip.
        let sixteenths = i32::from(chp[6].cast_signed());
        let twips = (sixteenths * 5 + if sixteenths < 0 { -2 } else { 2 }) / 4;
        out.push(96);
        out.extend_from_slice(&i16::try_from(twips).unwrap_or(0).to_le_bytes());
    }
}

/// How a Macintosh operand is framed.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Frame {
    Fixed(usize),
    /// A one-byte length and that many bytes.
    Variable,
    /// A big-endian two-byte count, one more than the operand length.
    Wide,
}

/// What a Macintosh SPRM becomes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Target {
    /// This Word 6 opcode with the one-byte operand.
    Byte(u8),
    /// This Word 6 opcode with the two-byte operand in little-endian order.
    Word(u8),
    /// `sprmPIstd`: a style code, widened to a Word 6 style index.
    Style,
    /// `sprmPDyaLine`: a line spacing that is at least, or with a negative
    /// value exactly, the stored height, never a multiple.
    LineSpacing,
    /// `sprmPChgTabsPapx`, with its positions and tab descriptors converted.
    Tabs,
    /// `sprmTDefTable10`, with its boundaries converted.
    TableDefinition,
    /// A sequence property whose Macintosh label cannot be established.
    Numbering,
    /// A property with no counterpart.
    Unmapped,
    /// A property whose Macintosh layout this reader does not know for
    /// certain: borders, shading, frame positions and the other table and
    /// character properties.
    Unverified,
    /// Padding.
    Skip,
}

/// The framing and translation of Macintosh opcode `op`, or `None` when the
/// format does not define it. The numbers are Word for Windows 2.0's.
const fn opcode(op: u8) -> Option<(Frame, Target)> {
    use Frame::{Fixed, Variable, Wide};
    use Target::{
        Byte, LineSpacing, Numbering, Skip, Style, TableDefinition, Tabs, Unmapped, Unverified,
        Word,
    };
    Some(match op {
        0 | 52 => (Fixed(0), Skip),
        2 => (Fixed(1), Style),
        3 | 23 => (Variable, Unverified),
        4..=9 | 14 | 24 | 25 | 44 | 51 => (Fixed(1), Byte(op)),
        10 | 11 | 29 | 37 => (Fixed(1), Unverified),
        12 | 13 => (Fixed(1), Numbering),
        15 => (Variable, Tabs),
        16..=19 | 21 | 22 => (Fixed(2), Word(op)),
        20 => (Fixed(2), LineSpacing),
        26..=28 | 30..=36 | 38..=43 | 45..=49 => (Fixed(2), Unverified),
        50 => (Fixed(1), Unmapped),
        // The character toggles, bold through hidden.
        60..=67 => (Fixed(1), Byte(op + 25)),
        53..=55 | 69 | 73 | 75 | 77 | 94 | 80 | 81 | 84..=87 => (Fixed(1), Unverified),
        57 | 78 | 95 => (Variable, Unverified),
        58 => (Fixed(0), Unverified),
        68 | 71 | 72 | 82 | 83 | 96..=99 => (Fixed(2), Unverified),
        70 => (Fixed(3), Unverified),
        74 | 76 => (Fixed(1), Unverified),
        112 | 114 | 138 => (Fixed(1), Unmapped),
        115 | 116 | 119 | 120 | 123 | 124 | 129 | 131 | 132 | 135 | 136 | 139..=145 => {
            (Fixed(2), Word(op + 25))
        },
        // The line-number distance, which some files store as 0x8001.
        130 => (Fixed(2), Unverified),
        117 | 118 | 121 | 122 | 125..=128 | 133 | 134 | 137 => (Fixed(1), Byte(op + 25)),
        146..=148 => (Fixed(2), Word(op + 36)),
        153 => (Fixed(2), Word(189)),
        149 => (Fixed(1), Unmapped),
        152 => (Wide, TableDefinition),
        // The Macintosh `sprmTDefTable` has a one-byte length.
        154 | 155 => (Variable, Unverified),
        157 | 163 => (Fixed(5), Unverified),
        158 | 160 | 164 => (Fixed(4), Unverified),
        159 | 161 | 162 => (Fixed(2), Unverified),
        _ => return None,
    })
}

/// Translate the Macintosh property group `grpprl` at file offset
/// `location`, appending the Word 6 SPRMs to `out`.
///
/// An undefined opcode ends the group, whose remaining SPRMs cannot be
/// framed, and is recorded as [`Word2Defect::UnknownSprm`]; a property this
/// reader does not know the
/// layout of is skipped and recorded as [`Word2Defect::UnverifiedProperty`];
/// translation stops at the first SPRM the group truncates, recorded as
/// [`Defect::TruncatedSprm`].
pub(super) fn translate(
    grpprl: &[u8],
    styles: &StyleIndexes,
    location: u32,
    report: &mut Report,
    out: &mut Vec<u8>,
) -> bool {
    let mut offset = 0;
    while let Some(&op) = grpprl.get(offset) {
        // The framing of an undefined opcode is not known, so the group's
        // remaining SPRMs cannot be found.
        let Some((frame, target)) = opcode(op) else {
            report.record_word2_once(Word2Defect::UnknownSprm, op);
            return true;
        };
        let body = offset + 1;
        let (prefix, len) = match frame {
            Frame::Fixed(size) => (0, Some(size)),
            Frame::Variable => (1, grpprl.get(body).map(|&len| usize::from(len))),
            Frame::Wide => (
                2,
                word(grpprl, body).map(|count| usize::from(count).saturating_sub(1)),
            ),
        };
        let Some(end) = len
            .map(|len| body + prefix + len)
            .filter(|&end| end <= grpprl.len())
        else {
            report.record(Defect::TruncatedSprm, location);
            return false;
        };
        let operand = &grpprl[body + prefix..end];
        match target {
            Target::Byte(word6) => out.extend_from_slice(&[word6, operand[0]]),
            Target::Word(word6) => out.extend_from_slice(&[word6, operand[1], operand[0]]),
            Target::Style => {
                out.push(2);
                let istd = styles[usize::from(operand[0])];
                out.extend_from_slice(&istd.to_le_bytes());
            },
            // A stored 0 is automatic spacing: single spacing, which Word
            // 97 writes as 240 with the multiple flag. Any other value is a
            // minimum, or an exact height when negative.
            Target::LineSpacing if operand[..2] == [0, 0] => {
                out.extend_from_slice(&[20, 240, 0, 1, 0]);
            },
            Target::LineSpacing => out.extend_from_slice(&[20, operand[1], operand[0], 0, 0]),
            Target::Tabs => tabs(operand, location, report, out),
            Target::TableDefinition => table_definition(operand, location, report, out),
            Target::Numbering => report.unresolved_sequence(location),
            Target::Unmapped => report.record_word2_once(Word2Defect::UnmappedSprm, op),
            Target::Unverified => report.record_word2_once(Word2Defect::UnverifiedProperty, op),
            Target::Skip => {},
        }
        offset = end;
    }
    true
}

/// `sprmPChgTabsPapx`: the deleted positions, the added positions and one
/// descriptor per added tab, whose alignment is in its top three bits and
/// leader in the next three. The Word 6 descriptor holds them in its low
/// three bits and the three above.
fn tabs(operand: &[u8], location: u32, report: &mut Report, out: &mut Vec<u8>) {
    let deleted = usize::from(operand.first().copied().unwrap_or(0));
    let added_at = 1 + deleted * 2;
    let added = usize::from(operand.get(added_at).copied().unwrap_or(0));
    let descriptors = added_at + 1 + added * 2;
    if operand.len() != descriptors + added {
        report.record(Defect::TruncatedSprm, location);
        return;
    }
    let mut converted = Vec::with_capacity(operand.len());
    converted.push(operand[0]);
    for position in operand[1..added_at].chunks_exact(2) {
        converted.extend_from_slice(&[position[1], position[0]]);
    }
    converted.push(operand[added_at]);
    for position in operand[added_at + 1..descriptors].chunks_exact(2) {
        converted.extend_from_slice(&[position[1], position[0]]);
    }
    for &descriptor in &operand[descriptors..] {
        converted.push((descriptor >> 5) | (((descriptor >> 2) & 0x07) << 3));
    }
    out.push(15);
    out.push(u8::try_from(converted.len()).unwrap_or(u8::MAX));
    out.extend_from_slice(&converted);
}

/// `sprmTDefTable10`: the cell count, the cell boundaries and a 10-byte
/// cell descriptor per cell. The boundaries are converted; the descriptors'
/// merge flags and borders, whose Macintosh layout this reader does not know
/// for certain, are cleared and recorded when set.
fn table_definition(operand: &[u8], location: u32, report: &mut Report, out: &mut Vec<u8>) {
    let cells = usize::from(operand.first().copied().unwrap_or(0));
    let descriptors = 1 + (cells + 1) * 2;
    // A row may store fewer bytes of its last cell descriptors, as Word
    // does; the stored part is cleared all the same.
    if operand.len() < descriptors {
        report.record(Defect::TruncatedSprm, location);
        return;
    }
    let mut converted = Vec::with_capacity(operand.len());
    converted.push(operand[0]);
    for boundary in operand[1..descriptors].chunks_exact(2) {
        converted.extend_from_slice(&[boundary[1], boundary[0]]);
    }
    let stored = &operand[descriptors..];
    if stored.iter().any(|&byte| byte != 0) {
        report.record_word2_once(Word2Defect::UnverifiedProperty, 152);
    }
    converted.resize(operand.len(), 0);
    out.push(188);
    let count = u16::try_from(converted.len() + 1).unwrap_or(u16::MAX);
    out.extend_from_slice(&count.to_le_bytes());
    out.extend_from_slice(&converted);
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn character_properties_follow_the_macintosh_layout() {
        let mut fonts = Fonts::default();
        fonts.indexes.insert(20, 3);
        // Bold, with the font, size and underline stored: Times (20),
        // 12 points, single underline.
        let chpx = [0x80, 0x1C, 0x00, 0x14, 0x18, 0, 0, 0x02];
        let mut report = Report::default();
        let mut out = Vec::new();
        character(&chpx, &fonts, 0, &mut report, &mut out);
        assert_eq!(out, [85, 129, 93, 3, 0, 99, 24, 0, 94, 1]);
        // A font number the table does not name is recorded, not guessed.
        let mut out = Vec::new();
        character(&[0, 0x10, 0x07, 0xD1], &fonts, 0, &mut report, &mut out);
        assert!(out.is_empty());
        let (tolerance, _) = report.into_parts();
        assert_eq!(tolerance.defects().len(), 1);
    }

    #[test]
    fn paragraph_properties_become_little_endian_word6_sprms() {
        let mut styles = [0u16; 256];
        styles[2] = 12;
        // Style 2, justified, a left indent of 720, line spacing of at
        // least 240, and a right-aligned dotted tab at 8820.
        let grpprl = [
            2, 2, 5, 3, 17, 0x02, 0xD0, 20, 0x00, 0xF0, 15, 5, 0, 1, 0x22, 0x74, 0x44,
        ];
        let mut report = Report::default();
        let mut out = Vec::new();
        translate(&grpprl, &styles, 0, &mut report, &mut out);
        assert_eq!(
            out,
            [
                2, 12, 0, 5, 3, 17, 0xD0, 0x02, 20, 0xF0, 0x00, 0, 0, 15, 5, 0, 1, 0x74, 0x22, 0x0A
            ]
        );
        // A border is skipped and recorded.
        let mut out = Vec::new();
        translate(&[33, 0x00, 0x40], &styles, 0, &mut report, &mut out);
        assert!(out.is_empty());
        let (tolerance, _) = report.into_parts();
        assert_eq!(tolerance.defects().len(), 1);
    }

    #[test]
    fn a_stored_line_spacing_of_zero_is_single_spacing() {
        let styles = [0u16; 256];
        let mut report = Report::default();
        let mut out = Vec::new();
        translate(&[20, 0, 0], &styles, 0, &mut report, &mut out);
        assert_eq!(out, [20, 240, 0, 1, 0]);
        // An exact height of 12 points stays exact.
        let mut out = Vec::new();
        translate(&[20, 0xFF, 0x10], &styles, 0, &mut report, &mut out);
        assert_eq!(out, [20, 0x10, 0xFF, 0, 0]);
        let (tolerance, _) = report.into_parts();
        assert!(tolerance.defects().is_empty());
    }

    #[test]
    fn table_boundaries_convert_and_borders_are_recorded() {
        // Two cells from -80 to 1360 and 2584; the first cell has borders.
        let mut operand = vec![2];
        for boundary in [-80i16, 1360, 2584] {
            operand.extend_from_slice(&boundary.to_be_bytes());
        }
        operand.extend_from_slice(&[0, 0, 0, 0x40, 0, 0x40, 0, 0x40, 0, 0x40]);
        operand.extend_from_slice(&[0; 10]);
        let mut grpprl = vec![152];
        grpprl.extend_from_slice(&u16::try_from(operand.len() + 1).unwrap().to_be_bytes());
        grpprl.extend_from_slice(&operand);
        let mut report = Report::default();
        let mut out = Vec::new();
        translate(&grpprl, &[0; 256], 0, &mut report, &mut out);
        assert_eq!(&out[..4], [188, 28, 0, 2]);
        assert_eq!(&out[4..6], (-80i16).to_le_bytes());
        assert!(out[10..].iter().all(|&byte| byte == 0));
        let (tolerance, _) = report.into_parts();
        assert_eq!(tolerance.defects().len(), 1);
    }

    #[test]
    fn the_font_table_names_the_macintosh_font_numbers() {
        let mut data = 2u16.to_be_bytes().to_vec();
        for (id, name) in [(20u16, b"Times".as_slice()), (23, b"Symbol")] {
            data.extend_from_slice(&[0, 0]);
            data.extend_from_slice(&id.to_be_bytes());
            data.push(u8::try_from(name.len()).unwrap());
            data.extend_from_slice(name);
        }
        let mut report = Report::default();
        let mut budget = Budget::new(crate::package::SourceLimits::default());
        let (table, fonts) = fonts(Some(&data), 0, &mut report, &mut budget);
        assert_eq!(fonts.index(20), Some(0));
        assert_eq!(fonts.index(23), Some(1));
        assert_eq!(fonts.index(4), None);
        // Times has the Macintosh character set, Symbol its own.
        assert_eq!(table[2..8], [11, 0, 0x90, 0x01, 77, 0]);
        assert_eq!((table[14], table[18]), (12, 2));
    }

    #[test]
    fn page_size_and_margins_come_from_the_document_properties() {
        let mut dop = Vec::new();
        for value in [15840u16, 12240, 1440, 1800, 1440, 1800, 0] {
            dop.extend_from_slice(&value.to_be_bytes());
        }
        let sprms = page_properties(Some(&dop));
        assert_eq!(&sprms[..6], [165, 0xE0, 0x3D, 164, 0xD0, 0x2F]);
        assert_eq!(sprms.len(), 21);
    }

    #[test]
    fn plcs_turn_little_endian() {
        let plc = [0, 0, 0, 1, 0, 0, 0, 9, 0, 1];
        let mut budget = Budget::new(crate::package::SourceLimits::default());
        assert_eq!(
            little_endian_plc(&plc, 2, &mut budget).unwrap(),
            [1, 0, 0, 0, 9, 0, 0, 0, 1, 0]
        );
        assert!(little_endian_plc(&plc[..9], 2, &mut budget).is_none());
    }

    #[test]
    fn every_macintosh_table_is_charged_before_it_is_built() {
        let tiny = || {
            Budget::new(
                crate::package::SourceLimits::builder()
                    .max_aggregate_bytes(8)
                    .unwrap()
                    .build()
                    .unwrap(),
            )
        };
        let refused = |budget: &mut Budget| {
            matches!(
                budget.check(),
                Err(Error::Limit {
                    kind: crate::package::SourceLimitKind::AggregateBytes,
                    ..
                })
            )
        };
        let mut fonts_data = 1u16.to_be_bytes().to_vec();
        fonts_data.extend_from_slice(&[0, 0, 0, 20, 5]);
        fonts_data.extend_from_slice(b"Times");
        let mut report = Report::default();
        let mut budget = tiny();
        let (table, _) = fonts(Some(&fonts_data), 0, &mut report, &mut budget);
        assert!(table.is_empty() && refused(&mut budget));
        let mut budget = tiny();
        assert!(associated_strings(&[0, 4, 1, b'T'], &mut budget).is_none());
        assert!(refused(&mut budget));
        let mut budget = tiny();
        assert!(little_endian_plc(&[0; 10], 2, &mut budget).is_none());
        assert!(refused(&mut budget));
    }

    #[test]
    fn the_summary_strings_take_their_word97_slots() {
        // Title, subject, author, version, keywords, last author.
        let mut data = vec![0, 0];
        for text in [&b"T"[..], b"S", b"A", b"V", b"K", b"L"] {
            data.push(1);
            data.extend_from_slice(text);
        }
        let total = u16::try_from(data.len()).unwrap();
        data[..2].copy_from_slice(&total.to_be_bytes());
        let mut budget = Budget::new(crate::package::SourceLimits::default());
        let strings = associated_strings(&data, &mut budget).unwrap();
        assert_eq!(
            &strings[2..],
            [0, 0, 1, b'T', 1, b'S', 1, b'K', 0, 1, b'A', 1, b'L']
        );
    }
}
