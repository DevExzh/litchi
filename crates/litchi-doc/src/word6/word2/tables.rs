//! The Word for Windows 2.0 tables that differ from their Word 6 form: the
//! stylesheet, the font table, the section table, the piece table and the
//! formatted disk pages, each translated into the Word 6 layout.

use std::collections::HashMap;

use super::super::fkp::{self, RUN_OVERHEAD, Run};
use super::super::lower::{Budget, Report};
use super::super::{Defect, Word2Defect};
use super::Dialect;
use super::sprm::StyleIndexes;
use crate::package::{Error, Result};

const PAGE: usize = 512;
/// The Word 6 nil style index, the base of a style based on nothing.
const NIL: u16 = 0x0FFF;
/// An index no Word 6 style has, so a link to an undefined Word 2.0 style
/// reads as broken.
const MISSING: u16 = 0x0FFE;
/// The Word 2.0 null style code.
const NULL_STYLE: u8 = 222;

/// The Word 6 `sti` of each Word 2.0 standard style code from 222 on, as
/// LibreOffice's `GetCanonicalStiFromStc` maps them.
const STANDARD_STI: [u16; 34] = [
    0x0FFF, 39, 30, 26, 25, 24, 23, 22, 21, 20, 19, 16, 15, 14, 13, 12, 11, 10, 40, 33, 32, 31, 38,
    29, 9, 8, 7, 6, 5, 4, 3, 2, 1, 28,
];
/// The `sti` of the standard character styles: footnote and annotation
/// references and line numbers.
const CHARACTER_STI: [u16; 3] = [38, 39, 40];
/// `sprmCHps` of 24 half-points, the Word for Macintosh default size.
const MAC_DEFAULT_SIZE: [u8; 3] = [99, 24, 0];
/// The `sti` of a user-defined style.
const USER_STI: u16 = 0x0FFE;
/// One more than the highest `sti` a Word 2.0 style has.
const MAX_STI: u16 = 41;

/// The `sti` of Word 2.0 style code `stc`.
const fn sti(stc: u8) -> u16 {
    match stc {
        0 => 0,
        1..NULL_STYLE => USER_STI,
        _ => STANDARD_STI[(stc - NULL_STYLE) as usize],
    }
}

/// One Word 2.0 style.
#[derive(Debug, Default)]
struct Style {
    name: Vec<u8>,
    character: Vec<u8>,
    /// The paragraph SPRMs, after the style code and the `PHE`.
    paragraph: Option<Vec<u8>>,
    next: u8,
    base: u8,
}

/// The translated stylesheet and the Word 6 index of each style code.
#[derive(Debug)]
pub(super) struct Styles {
    /// The Word 6 index text in each style code takes; an undefined code
    /// reads as Normal.
    pub(super) indexes: StyleIndexes,
    /// The Word 2.0 style code of each Word 6 style index.
    pub(super) codes: Vec<Option<u8>>,
    /// The Word 6 `STSH`, or empty when the stylesheet cannot be read.
    pub(super) stsh: Vec<u8>,
}

/// A little-endian word of `data` at `at`.
fn word(data: &[u8], at: usize) -> Option<usize> {
    data.get(at..at + 2)
        .map(|bytes| usize::from(u16::from_le_bytes([bytes[0], bytes[1]])))
}

/// The entries of one `cb`-prefixed Word 2.0 stylesheet section starting
/// at `offset`, each a length byte (0xFF for none) and that many bytes, and
/// the offset after the section.
fn entries<'d>(
    data: &'d [u8],
    offset: usize,
    limit: usize,
    dialect: &Dialect,
) -> Option<(Vec<Option<&'d [u8]>>, usize)> {
    let size = dialect.word(data, offset)?;
    let end = offset.checked_add(size)?;
    let section = data.get(offset..end)?;
    let mut entries = Vec::new();
    let mut at = 2;
    while at < section.len() && entries.len() < limit {
        let len = section[at];
        at += 1;
        if len == 0xFF {
            entries.push(None);
            continue;
        }
        let bytes = section.get(at..at + usize::from(len))?;
        entries.push(Some(bytes));
        at += usize::from(len);
    }
    Some((entries, end))
}

/// Read and translate the Word 2.0 `STSH` at `location`. A stylesheet that
/// cannot be read is recorded as [`Defect::Table`]; the document then reads
/// with the Normal style alone.
pub(super) fn stylesheet(
    data: Option<&[u8]>,
    location: u32,
    dialect: &Dialect,
    report: &mut Report,
    budget: &mut Budget,
) -> Styles {
    let mut styles: Vec<Option<Style>> = Vec::new();
    if let Some(data) = data {
        match parse_styles(data, dialect) {
            Some(parsed) => styles = parsed,
            None => report.record(Defect::Table, location),
        }
    }
    // Normal, the nine headings at the Word 6 heading indexes, the other
    // standard styles after Default Paragraph Font, then the user styles.
    // The Macintosh standard style codes are not those of Word 2.0 (its
    // header and footnote stories use other codes), so apart from Normal
    // they are read as user styles, keeping their formatting.
    let mut indexes = [MISSING; 256];
    indexes[0] = 0;
    let defined = |stc: u8| styles.get(usize::from(stc)).is_some_and(Option::is_some);
    for level in 1..=9u8 {
        let stc = 255 - level;
        if defined(stc) && !dialect.is_mac() {
            indexes[usize::from(stc)] = u16::from(level);
        }
    }
    let mut next = 11u16;
    let order = (NULL_STYLE + 1..=255).chain(1..NULL_STYLE);
    for stc in order {
        if defined(stc) && indexes[usize::from(stc)] == MISSING {
            indexes[usize::from(stc)] = next;
            next += 1;
        }
    }
    let mut codes = vec![None; usize::from(next)];
    for (stc, &istd) in indexes.iter().enumerate() {
        if istd != MISSING {
            codes[usize::from(istd)] = u8::try_from(stc).ok();
        }
    }
    // Each style translates to at most twice its bytes and a fixed header.
    let input: usize = styles
        .iter()
        .flatten()
        .map(|style| {
            style.name.len() + style.character.len() + style.paragraph.as_ref().map_or(0, Vec::len)
        })
        .sum();
    if !budget
        .charge(input.saturating_mul(2) + usize::from(next) * (dialect.max_character_group() + 32))
    {
        return Styles {
            indexes: [0; 256],
            codes,
            stsh: Vec::new(),
        };
    }
    let link = |stc: u8| -> u16 {
        if stc == NULL_STYLE {
            NIL
        } else {
            indexes[usize::from(stc)]
        }
    };
    let text_indexes = indexes.map(|istd| if istd == MISSING { 0 } else { istd });
    let mut stds: Vec<Vec<u8>> = vec![Vec::new(); usize::from(next)];
    for (istd, code) in codes.iter().enumerate() {
        let Some(stc) = *code else {
            continue;
        };
        let Some(Some(style)) = styles.get(usize::from(stc)) else {
            // Normal without a stylesheet entry.
            if stc == 0 {
                let character: &[u8] = if dialect.is_mac() {
                    &MAC_DEFAULT_SIZE
                } else {
                    &[]
                };
                stds[istd] = std(0, 1, NIL, 0, &[], Some(&[]), character);
            }
            continue;
        };
        let mut paragraph = Vec::new();
        if let Some(sprms) = &style.paragraph {
            dialect.translate(sprms, &text_indexes, location, report, &mut paragraph);
        }
        let mut character = Vec::new();
        // A Macintosh character without a stored size is 12 points, the
        // format's default (single-line paragraphs of unsized text keep a
        // 12-point line height): each style chain starts from it.
        let root = style.base == stc || matches!(link(style.base), NIL | MISSING);
        if dialect.is_mac() && root {
            character.extend_from_slice(&MAC_DEFAULT_SIZE);
        }
        if !style.character.is_empty() {
            dialect.character(&style.character, location, report, &mut character);
        }
        let sti = if dialect.is_mac() && stc != 0 {
            USER_STI
        } else {
            sti(stc)
        };
        // A standard character style has no paragraph properties, as
        // LibreOffice reads it.
        let is_character =
            CHARACTER_STI.contains(&sti) && style.paragraph.as_ref().is_none_or(Vec::is_empty);
        let istd16 = u16::try_from(istd).unwrap_or(MISSING);
        let base = if style.base == stc {
            NIL
        } else {
            link(style.base)
        };
        let next_style = match link(style.next) {
            MISSING | NIL => istd16,
            next => next,
        };
        stds[istd] = std(
            sti,
            if is_character { 2 } else { 1 },
            base,
            next_style,
            &style.name,
            (!is_character).then_some(paragraph.as_slice()),
            &character,
        );
    }
    let mut stsh = Vec::new();
    stsh.extend_from_slice(&14u16.to_le_bytes());
    stsh.extend_from_slice(&next.to_le_bytes());
    // cbSTDBaseInFile, flags, stiMaxWhenSaved, istdMaxFixedWhenSaved,
    // nVerBuiltInNamesWhenSaved, ftcStandardChpStsh.
    for value in [8u16, 0, MAX_STI, 11, 0, 0] {
        stsh.extend_from_slice(&value.to_le_bytes());
    }
    for std in &stds {
        stsh.extend_from_slice(&u16::try_from(std.len()).unwrap_or(0).to_le_bytes());
        stsh.extend_from_slice(std);
    }
    Styles {
        indexes: text_indexes,
        codes,
        stsh,
    }
}

/// The styles of a Word 2.0 `STSH`, by style code, or `None` when its
/// sections cannot be read.
fn parse_styles(data: &[u8], dialect: &Dialect) -> Option<Vec<Option<Style>>> {
    let standard = dialect.word(data, 0)?;
    let (names, at) = entries(data, 2, 256, dialect)?;
    let count = names.len();
    let (characters, at) = entries(data, at, count, dialect)?;
    let (paragraphs, at) = entries(data, at, count, dialect)?;
    let links = dialect.word(data, at)?.min(count);
    let mut styles: Vec<Option<Style>> = Vec::new();
    styles.resize_with(256, || None);
    for (position, name) in names.iter().enumerate() {
        let stc = (position + 256 - standard % 256) % 256;
        // A name length of 0xFF marks an undefined style; style code 222 is
        // the nil style every chain ends at, not a style.
        let Some(name) = name.filter(|_| stc != usize::from(NULL_STYLE)) else {
            continue;
        };
        let (next, base) = if position < links {
            let at = at + 2 + position * 2;
            (*data.get(at)?, *data.get(at + 1)?)
        } else {
            (u8::try_from(stc).ok()?, NULL_STYLE)
        };
        styles[stc] = Some(Style {
            name: name.to_vec(),
            character: characters
                .get(position)
                .copied()
                .flatten()
                .unwrap_or(&[])
                .to_vec(),
            paragraph: paragraphs
                .get(position)
                .copied()
                .flatten()
                .map(|papx| papx.get(7..).unwrap_or(&[]).to_vec()),
            next,
            base,
        });
    }
    Some(styles)
}

/// One Word 6 `STD`: an 8-byte base, an 8-bit name and its terminator, and
/// the word-aligned `UPX` groups (the paragraph group of a paragraph style
/// starts with its own style index).
fn std(
    sti: u16,
    kind: u16,
    base: u16,
    next: u16,
    name: &[u8],
    paragraph: Option<&[u8]>,
    character: &[u8],
) -> Vec<u8> {
    let name = &name[..name.len().min(usize::from(u8::MAX))];
    let groups = if paragraph.is_some() { 2 } else { 1 };
    let mut std = Vec::new();
    std.extend_from_slice(&sti.to_le_bytes());
    std.extend_from_slice(&(kind | (base << 4)).to_le_bytes());
    std.extend_from_slice(&(groups | (next << 4)).to_le_bytes());
    std.extend_from_slice(&0u16.to_le_bytes());
    std.push(u8::try_from(name.len()).unwrap_or(u8::MAX));
    std.extend_from_slice(name);
    std.push(0);
    let group = |bytes: &[u8], std: &mut Vec<u8>| {
        if std.len() % 2 == 1 {
            std.push(0);
        }
        std.extend_from_slice(&u16::try_from(bytes.len()).unwrap_or(0).to_le_bytes());
        std.extend_from_slice(bytes);
    };
    if let Some(paragraph) = paragraph {
        let mut upx = Vec::with_capacity(paragraph.len() + 2);
        upx.extend_from_slice(&0u16.to_le_bytes());
        upx.extend_from_slice(paragraph);
        group(&upx, &mut std);
    }
    group(character, &mut std);
    std
}

/// Translate the Word 2.0 `SttbfFfn`, whose `FFN` holds a family byte, a
/// character set and the name, into the Word 6 form with a normal weight
/// and no alternate name. A font that does not fit is recorded as
/// [`Defect::Table`] and left out with every later one.
pub(super) fn fonts(
    data: &[u8],
    location: u32,
    report: &mut Report,
    budget: &mut Budget,
) -> Vec<u8> {
    // Each font gains four bytes on its at least three.
    if !budget.charge(data.len().saturating_mul(3) + 2) {
        return Vec::new();
    }
    let mut out = vec![0, 0];
    let total = word(data, 0).unwrap_or(0).min(data.len());
    let mut offset = 2;
    while offset < total {
        let len = usize::from(data[offset]);
        let Some(record) = data
            .get(offset + 1..offset + 1 + len)
            .filter(|record| record.len() >= 2)
        else {
            report.record(Defect::Table, location);
            break;
        };
        let names = &record[2..];
        let name = &names[..names
            .iter()
            .position(|&byte| byte == 0)
            .unwrap_or(names.len())];
        let name = &name[..name.len().min(249)];
        if out.len() + 7 + name.len() > usize::from(u16::MAX) {
            report.record(Defect::Table, location);
            break;
        }
        out.push(u8::try_from(6 + name.len()).unwrap_or(u8::MAX));
        out.push(record[0]);
        out.extend_from_slice(&400u16.to_le_bytes());
        out.push(record[1]);
        out.push(0);
        out.extend_from_slice(name);
        out.push(0);
        offset += 1 + len;
    }
    let total = u16::try_from(out.len()).unwrap_or(u16::MAX);
    out[..2].copy_from_slice(&total.to_le_bytes());
    out
}

/// The image the translated tables are appended to: the file's bytes
/// followed by each translated table, with the file offset each came from.
pub(super) struct Image {
    pub(super) bytes: Vec<u8>,
    /// The start, end and original file offset of each appended table.
    pub(super) appended: Vec<(u32, u32, u32)>,
}

impl Image {
    /// Append `table`, translated from the file offset `origin`, and return
    /// its image offset, or `None` when the budget refuses it.
    pub(super) fn append(&mut self, table: &[u8], origin: u32, budget: &mut Budget) -> Option<u32> {
        let at = u32::try_from(self.bytes.len()).ok()?;
        if !budget.extend(&mut self.bytes, table) {
            return None;
        }
        let end = u32::try_from(self.bytes.len()).ok()?;
        self.appended.push((at, end, origin));
        Some(at)
    }

    /// The file offset image offset `at` was translated from.
    pub(super) fn origin(&self, at: u32) -> u32 {
        let index = self.appended.partition_point(|&(start, _, _)| start <= at);
        match index.checked_sub(1).map(|index| self.appended[index]) {
            Some((start, end, origin)) if at < end && start <= at => origin,
            _ => at,
        }
    }
}

/// What the section translation reads a section group with.
pub(super) struct SectionContext<'c> {
    pub(super) styles: &'c StyleIndexes,
    pub(super) dialect: &'c Dialect,
    /// Word 6 section properties every section starts with.
    pub(super) page: &'c [u8],
}

/// Translate the Word 2.0 `PlcfSed`, whose `SED` is six bytes and whose
/// `SEPX` has a one-byte length, into the Word 6 form, appending each
/// translated `SEPX` once to `image`. Incomplete layout is reported to
/// the document reader, which applies the selected section policy.
pub(super) fn sections(
    plc: &[u8],
    file: &[u8],
    context: &SectionContext<'_>,
    image: &mut Image,
    report: &mut Report,
    budget: &mut Budget,
) -> Result<Vec<u8>> {
    const WORD2_SED: usize = 6;
    if plc.len() < 8 + WORD2_SED || !(plc.len() - 4).is_multiple_of(4 + WORD2_SED) {
        return Err(Error::Corrupted(
            "PlcfSed does not contain complete CP and SED arrays".into(),
        ));
    }
    let count = (plc.len() - 4) / (4 + WORD2_SED);
    let dialect = context.dialect;
    if !budget.charge((count + 1) * 4 + count * (12 + 32) + context.page.len()) {
        return Ok(Vec::new());
    }
    let mut out = Vec::with_capacity((count + 1) * 4 + count * 12);
    for index in 0..=count {
        let cp = dialect.long(plc, index * 4).unwrap_or(0);
        out.extend_from_slice(&cp.to_le_bytes());
    }
    let mut translated: HashMap<u32, u32> = HashMap::with_capacity(count);
    for index in 0..count {
        let sed = &plc[(count + 1) * 4 + index * WORD2_SED..][..WORD2_SED];
        let fn_value = dialect.word(sed, 0).unwrap_or(0);
        let fc = dialect.long(sed, 2).unwrap_or(u32::MAX);
        let lowered = if fc == u32::MAX && context.page.is_empty() {
            u32::MAX
        } else if let Some(&known) = translated.get(&fc) {
            known
        } else {
            let at = usize::try_from(fc).unwrap_or(usize::MAX);
            let group = if fc == u32::MAX {
                Some(&[][..])
            } else {
                file.get(at..).and_then(|bytes| {
                    let (&len, data) = bytes.split_first()?;
                    data.get(..usize::from(len))
                })
            };
            let group = group.ok_or_else(|| {
                Error::Corrupted("SEPX extends beyond the legacy Word stream".into())
            })?;
            if !budget.charge(group.len() * 2 + 4 + context.page.len()) {
                break;
            }
            let mut sprms = context.page.to_vec();
            if !dialect.translate(group, context.styles, fc, report, &mut sprms) {
                return Err(Error::Corrupted(
                    "SEPX ends inside a legacy Word SPRM".into(),
                ));
            }
            let mut sepx = u16::try_from(sprms.len())
                .unwrap_or(0)
                .to_le_bytes()
                .to_vec();
            sepx.extend_from_slice(&sprms);
            let lowered = match image.append(&sepx, fc, budget) {
                Some(at) => at,
                None => break,
            };
            translated.insert(fc, lowered);
            lowered
        };
        out.extend_from_slice(&u16::try_from(fn_value).unwrap_or(0).to_le_bytes());
        out.extend_from_slice(&lowered.to_le_bytes());
        out.extend_from_slice(&0u16.to_le_bytes());
        out.extend_from_slice(&u32::MAX.to_le_bytes());
    }
    Ok(out)
}

/// Translate the Word 2.0 `PlcfBkf`, whose `BKF` is the two-byte index of
/// the bookmark's end, into the Word 6 form, whose `BKF` adds two bytes of
/// column flags; an inconsistent table is recorded as [`Defect::Table`] and
/// reads as absent.
pub(super) fn bookmark_starts(
    plc: &[u8],
    location: u32,
    report: &mut Report,
    budget: &mut Budget,
) -> Vec<u8> {
    if plc.len() < 4 || (plc.len() - 4) % 6 != 0 {
        report.record(Defect::Table, location);
        return Vec::new();
    }
    let count = (plc.len() - 4) / 6;
    if !budget.charge((count + 1) * 4 + count * 4) {
        return Vec::new();
    }
    let mut out = plc[..(count + 1) * 4].to_vec();
    for bkf in plc[(count + 1) * 4..].chunks_exact(2) {
        out.extend_from_slice(bkf);
        out.extend_from_slice(&0u16.to_le_bytes());
    }
    out
}

/// Translate a Word 2.0 `CLX`, whose piece table has a two-byte length,
/// into the Word 6 form, with every property group and piece modifier
/// translated. A Macintosh piece modifier holds the opcode in the seven
/// bits below its high bit and the operand in its low byte; its piece flags,
/// whose Macintosh layout is not known, are cleared.
///
/// # Errors
///
/// Returns [`Error::Corrupted`] when the `CLX` cannot be read.
pub(super) fn clx(
    clx: &[u8],
    styles: &StyleIndexes,
    dialect: &Dialect,
    location: u32,
    report: &mut Report,
    budget: &mut Budget,
) -> Result<Vec<u8>> {
    let corrupted = |what: &str| Error::Corrupted(format!("Word 2.0 CLX {what}"));
    // The translated groups and pieces are at most three times the stored
    // bytes, and each group of at least three bytes has its vector.
    let groups_bound = clx.len() / 3 + 1;
    if !budget.charge(clx.len().saturating_mul(3) + 16 + groups_bound * size_of::<Vec<u8>>()) {
        return Ok(Vec::new());
    }
    let mut groups: Vec<Vec<u8>> = Vec::new();
    // Each group's offset in the CLX, until a skipped group is recorded.
    let mut group_offsets: Vec<Option<usize>> = Vec::new();
    let mut offset = 0;
    // Any entry type but the piece table is a property group, as
    // LibreOffice reads the CLX.
    while clx.get(offset).is_some_and(|&kind| kind != 0x02) {
        let size = dialect
            .word(clx, offset + 1)
            .ok_or_else(|| corrupted("property group is truncated"))?;
        let group = clx
            .get(offset + 3..offset + 3 + size)
            .ok_or_else(|| corrupted("property group is truncated"))?;
        let mut translated = Vec::new();
        // A Macintosh group is skipped whole where a piece refers to it.
        if !dialect.is_mac() {
            dialect.translate(group, styles, location, report, &mut translated);
        }
        groups.push(translated);
        group_offsets.push(Some(offset));
        offset += 3 + size;
    }
    if clx.get(offset) != Some(&0x02) {
        return Err(corrupted("has no piece descriptor table"));
    }
    let size = dialect
        .word(clx, offset + 1)
        .ok_or_else(|| corrupted("piece table is truncated"))?;
    let stored = clx
        .get(offset + 3..offset + 3 + size)
        .ok_or_else(|| corrupted("piece table is truncated"))?;
    if stored.len() < 16 || (stored.len() - 4) % 12 != 0 {
        return Err(corrupted("piece table has a partial entry"));
    }
    let count = (stored.len() - 4) / 12;
    let mut plc = Vec::with_capacity(stored.len());
    for index in 0..=count {
        let cp = dialect.long(stored, index * 4).unwrap_or(0);
        plc.extend_from_slice(&cp.to_le_bytes());
    }
    for index in 0..count {
        let at = (count + 1) * 4 + index * 8;
        let flags = if dialect.is_mac() {
            0
        } else {
            dialect.word(stored, at).unwrap_or(0)
        };
        let fc = dialect.long(stored, at + 2).unwrap_or(0);
        let prm = dialect.word(stored, at + 6).unwrap_or(0);
        let single = match dialect {
            _ if prm == 0 => None,
            Dialect::Word2 if prm & 1 == 1 => {
                // A group index: the groups keep their order.
                plc.extend_from_slice(&u16::try_from(flags).unwrap_or(0).to_le_bytes());
                plc.extend_from_slice(&fc.to_le_bytes());
                plc.extend_from_slice(&u16::try_from(prm).unwrap_or(0).to_le_bytes());
                continue;
            },
            Dialect::Word2 => {
                let [low, high] = u16::try_from(prm).unwrap_or(0).to_le_bytes();
                Some([low >> 1, high])
            },
            Dialect::Mac(_) if prm & 0x8000 != 0 => {
                // A fast-save group: its property framing is not the
                // stylesheet's and is not known, so the whole group is
                // skipped, recorded at its file offset.
                let index = prm & 0x7FFF;
                match group_offsets.get_mut(index) {
                    Some(Some(group)) => {
                        let at = u32::try_from(*group).unwrap_or(u32::MAX);
                        report.record_word2(
                            Word2Defect::UnverifiedProperty,
                            location.saturating_add(at),
                        );
                        group_offsets[index] = None;
                    },
                    Some(None) => {},
                    None => report.record(Defect::Table, location),
                }
                None
            },
            Dialect::Mac(_) => {
                let [high, low] = u16::try_from(prm).unwrap_or(0).to_be_bytes();
                Some([high & 0x7F, low])
            },
        };
        let lowered = match single {
            None => 0,
            Some(single) => {
                let mut sprms = Vec::new();
                dialect.translate(&single, styles, location, report, &mut sprms);
                match sprms.as_slice() {
                    [] => 0,
                    &[op, value] if op < 0x80 => (u16::from(op) << 1) | (u16::from(value) << 8),
                    _ => {
                        let index = u16::try_from(groups.len()).unwrap_or(u16::MAX >> 1);
                        groups.push(sprms);
                        (index << 1) | 1
                    },
                }
            },
        };
        plc.extend_from_slice(&u16::try_from(flags).unwrap_or(0).to_le_bytes());
        plc.extend_from_slice(&fc.to_le_bytes());
        plc.extend_from_slice(&lowered.to_le_bytes());
    }
    let mut out = Vec::new();
    for group in &groups {
        // A translated group longer than a group can hold keeps none of its
        // properties.
        let group = match u16::try_from(group.len()) {
            Ok(_) => group.as_slice(),
            Err(_) => {
                report.record(Defect::Table, location);
                &[]
            },
        };
        out.push(0x01);
        out.extend_from_slice(&u16::try_from(group.len()).unwrap_or(0).to_le_bytes());
        out.extend_from_slice(group);
    }
    out.push(0x02);
    out.extend_from_slice(&u32::try_from(plc.len()).unwrap_or(0).to_le_bytes());
    out.extend_from_slice(&plc);
    Ok(out)
}

/// The kind of property a Word 2.0 formatted disk page holds.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Kind {
    Character,
    Paragraph,
}

/// Read the runs of the Word 2.0 pages `pages` into Word 6 property groups.
/// A Word 2.0 page has one-byte offsets for both kinds; a `PAPX` is a word
/// count, a style code, a 6-byte `PHE` and the SPRMs. Each run is charged
/// before it is kept; reading stops at the first refused charge.
pub(super) fn runs(
    pages: &[u32],
    kind: Kind,
    file: &[u8],
    styles: &StyleIndexes,
    dialect: &Dialect,
    report: &mut Report,
    budget: &mut Budget,
) -> Vec<Vec<Run>> {
    if !budget.charge(pages.len() * size_of::<Vec<Run>>()) {
        return Vec::new();
    }
    let mut all = Vec::with_capacity(pages.len());
    for &pn in pages {
        let start = usize::try_from(pn)
            .unwrap_or(usize::MAX)
            .saturating_mul(PAGE);
        let Some(page) = start.checked_add(PAGE).and_then(|end| file.get(start..end)) else {
            report.record(
                Defect::FormattedDiskPage,
                u32::try_from(start).unwrap_or(u32::MAX),
            );
            all.push(Vec::new());
            continue;
        };
        match page_runs(page, start, kind, styles, dialect, report, budget) {
            Some(runs) => all.push(runs),
            None => break,
        }
    }
    all
}

fn page_runs(
    page: &[u8],
    page_offset: usize,
    kind: Kind,
    styles: &StyleIndexes,
    dialect: &Dialect,
    report: &mut Report,
    budget: &mut Budget,
) -> Option<Vec<Run>> {
    let offset = |at: usize| u32::try_from(page_offset + at).unwrap_or(u32::MAX);
    let count = usize::from(page[PAGE - 1]);
    let entries = (count + 1) * 4;
    if entries + count > PAGE - 1 {
        report.record(Defect::FormattedDiskPage, offset(0));
        return Some(Vec::new());
    }
    let fc = |index: usize| dialect.long(page, index * 4).unwrap_or(0);
    let mut runs = Vec::new();
    for index in 0..count {
        let (start, end) = (fc(index), fc(index + 1));
        if end < start {
            report.record(Defect::FormattedDiskPage, offset(0));
            return Some(Vec::new());
        }
        let at = usize::from(page[entries + index]) * 2;
        let location = offset(at);
        let stored: &[u8] = if at == 0 {
            &[]
        } else {
            let len = match kind {
                Kind::Character => usize::from(page[at]),
                Kind::Paragraph => usize::from(page[at]) * 2,
            };
            match page
                .get(at + 1..at + 1 + len)
                .filter(|_| at + 1 + len < PAGE)
            {
                Some(bytes) => bytes,
                None => {
                    report.record(Defect::FormattedDiskPage, location);
                    &[]
                },
            }
        };
        // A translated paragraph group is at most twice its stored bytes;
        // a character group has a bound of its own.
        let translated = match kind {
            Kind::Character => dialect.max_character_group(),
            Kind::Paragraph => stored.len() * 2,
        };
        if !budget.charge(translated + RUN_OVERHEAD) {
            return None;
        }
        let mut grpprl = Vec::new();
        let istd = match kind {
            Kind::Character => {
                if !stored.is_empty() {
                    dialect.character(stored, location, report, &mut grpprl);
                }
                0
            },
            Kind::Paragraph => match stored.split_first() {
                Some((&stc, rest)) => {
                    dialect.translate(
                        rest.get(6..).unwrap_or(&[]),
                        styles,
                        location,
                        report,
                        &mut grpprl,
                    );
                    styles[usize::from(stc)]
                },
                None => 0,
            },
        };
        runs.push(Run {
            start,
            end,
            istd,
            grpprl,
            location,
        });
    }
    Some(runs)
}

/// The pages of a Word 2.0 bin table. Word 2.0 lists only the first page
/// and counts the pages in the FIB (`cpnBte`); they follow it, so the count
/// is read from the first listed page, or from `first_page` when none is
/// listed (Word 2.0 may leave `pnChpFirst` at zero). Only a bin table that
/// lists more than one page but fewer than the count is recorded, as
/// [`Defect::IncompleteBinTable`]; pages past the end of the file are
/// recorded as [`Defect::FormattedDiskPage`].
pub(super) fn pages(
    table: Option<&[u8]>,
    first_page: u16,
    page_count: u16,
    file: &[u8],
    report: &mut Report,
    location: u32,
) -> Vec<u32> {
    let listed = fkp::pages(table, 0, 0, file, report, location);
    let wanted = usize::from(page_count);
    if listed.len() >= wanted {
        return listed;
    }
    if listed.len() > 1 {
        report.record(Defect::IncompleteBinTable, location);
    }
    let start = listed.first().copied().unwrap_or(u32::from(first_page));
    let end = start + u32::from(page_count);
    let available = u32::try_from(file.len() / PAGE).unwrap_or(u32::MAX);
    if end > available {
        report.record(
            Defect::FormattedDiskPage,
            available.saturating_mul(u32::try_from(PAGE).unwrap_or(u32::MAX)),
        );
    }
    (start..end.min(available)).collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The section context of a Word 2.0 file with no style codes.
    const WORD2_SECTIONS: SectionContext<'static> = SectionContext {
        styles: &[0; 256],
        dialect: &Dialect::Word2,
        page: &[],
    };
    use crate::package::SourceLimits;

    fn word2_stsh() -> Vec<u8> {
        // No standard styles before Normal; Normal (unnamed) and a user
        // style "Quote" based on it that is italic and indented.
        let mut names = vec![0];
        names.push(5);
        names.extend_from_slice(b"Quote");
        let chpx = vec![0xFF, 1, 0x02];
        let mut papx = vec![0xFF];
        papx.push(10);
        papx.extend_from_slice(&[1, 0, 0, 0, 0, 0, 0, 17, 0xA0, 0x05]);
        let mut stsh = 0u16.to_le_bytes().to_vec();
        for section in [names, chpx, papx] {
            stsh.extend_from_slice(&u16::try_from(section.len() + 2).unwrap().to_le_bytes());
            stsh.extend_from_slice(&section);
        }
        stsh.extend_from_slice(&2u16.to_le_bytes());
        stsh.extend_from_slice(&[0, 222, 1, 0]);
        stsh
    }

    /// A budget of `bytes`.
    fn budget(bytes: usize) -> Budget {
        Budget::new(
            SourceLimits::builder()
                .max_aggregate_bytes(bytes)
                .unwrap()
                .build()
                .unwrap(),
        )
    }

    fn assert_refused(budget: &mut Budget) {
        assert!(matches!(
            budget.check(),
            Err(Error::Limit {
                kind: crate::package::SourceLimitKind::AggregateBytes,
                ..
            })
        ));
    }

    #[test]
    fn every_translated_table_is_charged_before_it_is_built() {
        let mut report = Report::default();
        let mut tiny = budget(16);
        let styles = stylesheet(
            Some(&word2_stsh()),
            0,
            &Dialect::Word2,
            &mut report,
            &mut tiny,
        );
        assert!(styles.stsh.is_empty());
        assert_refused(&mut tiny);

        let mut plc = Vec::new();
        for cp in [0u32, 10] {
            plc.extend_from_slice(&cp.to_le_bytes());
        }
        plc.extend_from_slice(&[0, 0, 0xFF, 0xFF, 0xFF, 0xFF]);
        let mut image = Image {
            bytes: Vec::new(),
            appended: Vec::new(),
        };
        let mut tiny = budget(16);
        assert!(
            sections(
                &plc,
                &[],
                &WORD2_SECTIONS,
                &mut image,
                &mut report,
                &mut tiny
            )
            .unwrap()
            .is_empty()
        );
        assert_refused(&mut tiny);

        let mut tiny = budget(8);
        assert!(bookmark_starts(&plc[..10], 0, &mut report, &mut tiny).is_empty());
        assert_refused(&mut tiny);

        let mut tiny = budget(8);
        let clx = [2, 16, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
        assert!(
            super::clx(&clx, &[0; 256], &Dialect::Word2, 0, &mut report, &mut tiny)
                .unwrap()
                .is_empty()
        );
        assert_refused(&mut tiny);

        // One character page of one run.
        let mut page = vec![0u8; PAGE];
        page[4..8].copy_from_slice(&1u32.to_le_bytes());
        page[8] = 10;
        page[20] = 1;
        page[21] = 0x01;
        page[PAGE - 1] = 1;
        let mut tiny = budget(16);
        let read = runs(
            &[0],
            Kind::Character,
            &page,
            &[0; 256],
            &Dialect::Word2,
            &mut report,
            &mut tiny,
        );
        assert!(read.is_empty());
        assert_refused(&mut tiny);
        let mut ample = budget(1 << 20);
        let read = runs(
            &[0],
            Kind::Character,
            &page,
            &[0; 256],
            &Dialect::Word2,
            &mut report,
            &mut ample,
        );
        assert_eq!(read[0][0].grpprl, [85, 129]);
    }

    #[test]
    fn piece_modifiers_move_to_word6_opcodes() {
        // Two pieces: one bold by an inline modifier (Word 2.0 opcode 60),
        // one with a half-point size, which needs a two-byte Word 6 operand
        // and so moves into a property group.
        let mut plc = Vec::new();
        for cp in [0u32, 4, 8] {
            plc.extend_from_slice(&cp.to_le_bytes());
        }
        for (fc, prm) in [
            (0x180u32, (60u16 << 1) | (129 << 8)),
            (0x184, (74 << 1) | (24 << 8)),
        ] {
            plc.extend_from_slice(&0u16.to_le_bytes());
            plc.extend_from_slice(&fc.to_le_bytes());
            plc.extend_from_slice(&prm.to_le_bytes());
        }
        let mut clx = vec![2];
        clx.extend_from_slice(&u16::try_from(plc.len()).unwrap().to_le_bytes());
        clx.extend_from_slice(&plc);
        let mut report = Report::default();
        let mut ample = budget(1 << 20);
        let out = super::clx(&clx, &[0; 256], &Dialect::Word2, 0, &mut report, &mut ample).unwrap();
        // The group, then the piece table with a four-byte length.
        assert_eq!(&out[..6], [1, 3, 0, 99, 24, 0]);
        assert_eq!(out[6], 2);
        assert_eq!(&out[7..11], 28u32.to_le_bytes());
        let pcds = &out[11 + 12..];
        assert_eq!(&pcds[6..8], ((85u16 << 1) | (129 << 8)).to_le_bytes());
        assert_eq!(&pcds[14..16], 1u16.to_le_bytes());
    }

    #[test]
    fn a_word2_stylesheet_becomes_a_word6_stylesheet() {
        let mut report = Report::default();
        let mut budget = Budget::new(SourceLimits::default());
        let styles = stylesheet(
            Some(&word2_stsh()),
            0,
            &Dialect::Word2,
            &mut report,
            &mut budget,
        );
        assert_eq!(styles.indexes[0], 0);
        assert_eq!(styles.indexes[1], 11);
        assert_eq!(styles.codes[11], Some(1));
        let parsed =
            super::super::super::styles::Stylesheet::parse(Some(&styles.stsh), 0, &mut report);
        assert!(!parsed.is_character_style(11));
        let (tolerance, _) = report.into_parts();
        assert!(tolerance.is_clean(), "{:?}", tolerance.defects());
    }

    #[test]
    fn a_truncated_stylesheet_reads_as_normal_alone() {
        let mut report = Report::default();
        let mut budget = Budget::new(SourceLimits::default());
        let stsh = word2_stsh();
        let styles = stylesheet(
            Some(&stsh[..9]),
            7,
            &Dialect::Word2,
            &mut report,
            &mut budget,
        );
        assert_eq!(styles.indexes, [0; 256]);
        let (tolerance, _) = report.into_parts();
        assert_eq!(tolerance.defects().len(), 1);
    }

    #[test]
    fn word2_fonts_gain_the_word6_weight_and_alternate_fields() {
        let mut data = vec![0, 0, 10, 0x10, 0];
        data.extend_from_slice(b"Tms Rmn\0");
        let total = u16::try_from(data.len()).unwrap();
        data[..2].copy_from_slice(&total.to_le_bytes());
        let mut report = Report::default();
        let fonts = fonts(&data, 0, &mut report, &mut budget(1 << 20));
        let mut expected = vec![0, 0, 13, 0x10, 0x90, 0x01, 0, 0];
        expected.extend_from_slice(b"Tms Rmn\0");
        let total = u16::try_from(expected.len()).unwrap();
        expected[..2].copy_from_slice(&total.to_le_bytes());
        assert_eq!(fonts, expected);
    }

    #[test]
    fn section_groups_are_translated_once() {
        let mut file = vec![0u8; 64];
        // A SEPX at 40: a page start and a break code.
        file[40..46].copy_from_slice(&[5, 136, 1, 0, 117, 2]);
        let mut plc = Vec::new();
        for cp in [0u32, 10, 20] {
            plc.extend_from_slice(&cp.to_le_bytes());
        }
        for _ in 0..2 {
            plc.extend_from_slice(&0u16.to_le_bytes());
            plc.extend_from_slice(&40u32.to_le_bytes());
        }
        let mut image = Image {
            bytes: file.clone(),
            appended: Vec::new(),
        };
        let mut report = Report::default();
        let mut budget = Budget::new(SourceLimits::default());
        let lowered = sections(
            &plc,
            &file,
            &WORD2_SECTIONS,
            &mut image,
            &mut report,
            &mut budget,
        )
        .unwrap();
        assert_eq!(image.appended.len(), 1);
        assert_eq!(image.origin(image.appended[0].0), 40);
        assert_eq!(lowered.len(), 12 + 2 * 12);
        assert_eq!(&image.bytes[64..], [5, 0, 161, 1, 0, 142, 2]);
    }
}
