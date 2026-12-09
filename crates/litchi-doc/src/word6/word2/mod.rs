//! Word for Windows 2.0 documents, translated into the Word 6.0/95
//! structures and lowered from there.
//!
//! A Word 2.0 file is the FIB, the text and every table, without a compound
//! file. Its FIB has the Word 6 header and the first 38 Word 6 `fc`/`lcb`
//! pairs in the same order, but each `lcb` is two bytes, so the bin-table
//! page counts follow at 0x13E; it has none of the later Word 6 pairs. The
//! translation keeps the file's bytes, so every text, picture and table
//! offset stays valid, and appends the tables whose layout differs in their
//! Word 6 form: the stylesheet, the font table, the section table and its
//! `SEPX`s, and the piece table. The formatting runs are read from the
//! Word 2.0 pages directly. The FIB layout follows LibreOffice's `WW8Fib`
//! for `ww::eWW2`.
//!
//! A Word for Macintosh 4/5 file has the same structures, big-endian and
//! with its own FIB layout; [`mac`] reads what differs, and the same
//! translation carries the rest.

mod mac;
mod sprm;
mod tables;
mod text;

use super::Version;
use super::fib::{Fib, PAIR_COUNT};
use super::lower::{self, Budget, FormattingRuns, Lowered, Report, pointer};
use crate::package::{EncryptionKind, Error, Result, SourceLimits};

/// The format of a flat file the translation reads: its byte order and
/// the property encodings that differ.
#[derive(Debug)]
enum Dialect {
    Word2,
    /// Word for Macintosh 4/5, with the font numbers its font table names.
    Mac(mac::Fonts),
}

impl Dialect {
    /// The two-byte word of `data` at `at`.
    pub(super) fn word(&self, data: &[u8], at: usize) -> Option<usize> {
        let bytes = data.get(at..at + 2)?;
        let bytes = [bytes[0], bytes[1]];
        Some(usize::from(match self {
            Self::Word2 => u16::from_le_bytes(bytes),
            Self::Mac(_) => u16::from_be_bytes(bytes),
        }))
    }

    /// The four-byte value of `data` at `at`.
    pub(super) fn long(&self, data: &[u8], at: usize) -> Option<u32> {
        let bytes = data.get(at..at + 4)?;
        let bytes = [bytes[0], bytes[1], bytes[2], bytes[3]];
        Some(match self {
            Self::Word2 => u32::from_le_bytes(bytes),
            Self::Mac(_) => u32::from_be_bytes(bytes),
        })
    }

    pub(super) const fn is_mac(&self) -> bool {
        matches!(self, Self::Mac(_))
    }

    /// Translate a property group into Word 6 SPRMs. A truncated operand returns false.
    pub(super) fn translate(
        &self,
        grpprl: &[u8],
        styles: &sprm::StyleIndexes,
        location: u32,
        report: &mut Report,
        out: &mut Vec<u8>,
    ) -> bool {
        match self {
            Self::Word2 => sprm::translate(grpprl, styles, location, report, out),
            Self::Mac(_) => mac::translate(grpprl, styles, location, report, out),
        }
    }

    /// Translate a character property group into Word 6 SPRMs.
    pub(super) fn character(
        &self,
        chpx: &[u8],
        location: u32,
        report: &mut Report,
        out: &mut Vec<u8>,
    ) {
        match self {
            Self::Word2 => sprm::character(chpx, location, report, out),
            Self::Mac(fonts) => mac::character(chpx, fonts, location, report, out),
        }
    }

    /// The most bytes [`Self::character`] writes.
    pub(super) const fn max_character_group(&self) -> usize {
        match self {
            Self::Word2 => sprm::MAX_CHARACTER_GROUP,
            Self::Mac(_) => mac::MAX_CHARACTER_GROUP,
        }
    }
}

/// Offset of the first pair (`fcStshfOrig`).
const FIRST_PAIR: usize = 0x58;
/// The pairs a Word 2.0 FIB has.
const PAIRS: usize = 38;
/// Offset of `pnChpFirst`, after the pairs and a reserved word.
const PAGE_COUNTS: usize = 0x13E;
/// Bytes through `cpnBtePap`, the last field the reader consults.
const FIB_LEN: usize = 0x146;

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

/// The Word 2.0 FIB of `file` in the Word 6 form, its pairs addressing the
/// file.
fn fib(file: &[u8]) -> Result<Fib> {
    if file.len() < FIB_LEN {
        return Err(Error::Corrupted(format!(
            "the Word for Windows 2.0 FIB needs {FIB_LEN} bytes; the file has {}",
            file.len()
        )));
    }
    let mut ccp = [0u32; 8];
    for (index, count) in ccp.iter_mut().enumerate() {
        *count = u32_at(file, 0x34 + index * 4);
    }
    let mut pairs = [(0u32, 0u32); PAIR_COUNT];
    for (index, pair) in pairs.iter_mut().take(PAIRS).enumerate() {
        let at = FIRST_PAIR + index * 6;
        *pair = (u32_at(file, at), u32::from(u16_at(file, at + 4)));
    }
    Ok(Fib {
        nfib: u16_at(file, 2),
        version: Version::Word2,
        product: u16_at(file, 4),
        lid: u16_at(file, 6),
        // Word 2.0 defines the template, glossary, complex, picture,
        // quick-save and encryption bits.
        flags: u16_at(file, 0x0A) & 0x01FF,
        key: u32_at(file, 0x0E),
        chse: u16_at(file, 0x14),
        chse_tables: u16_at(file, 0x16),
        fc_min: u32_at(file, 0x18),
        fc_mac: u32_at(file, 0x1C),
        cb_mac: u32_at(file, 0x20),
        ccp,
        pn_chp_first: u16_at(file, PAGE_COUNTS),
        pn_pap_first: u16_at(file, PAGE_COUNTS + 2),
        cpn_bte_chp: u16_at(file, PAGE_COUNTS + 4),
        cpn_bte_pap: u16_at(file, PAGE_COUNTS + 6),
        pairs,
    })
}

/// Lower the Word for Windows 2.0 file `file`.
///
/// # Errors
///
/// Returns [`Error::PasswordRequired`] for an encrypted document opened
/// without a password and [`Error::UnsupportedEncryption`] when a password
/// is supplied, [`Error::Corrupted`] for a FIB or piece table that cannot be
/// read, and [`Error::Limit`] or [`Error::Allocation`] when the translated
/// tables or the lowered streams exceed `limits`.
pub(crate) fn lower(file: &[u8], has_password: bool, limits: SourceLimits) -> Result<Lowered> {
    let fib = fib(file)?;
    if fib.is_encrypted() {
        return Err(if has_password {
            Error::UnsupportedEncryption(EncryptionKind::XorObfuscation)
        } else {
            Error::PasswordRequired
        });
    }
    let mut budget = Budget::new(limits);
    // While the file is lowered, the package holds its bytes and the
    // compound-file image of them, and the reader its `WordDocument` copy:
    // the aggregate limit bounds them with the lowering's own buffers.
    budget.charge(file.len().saturating_mul(3));
    budget.check()?;
    let mut report = Report::default();
    let mut image = image(file, &mut budget)?;
    let mut fib = fib;
    if let Some(data) = fib.table(file, pointer::STTBF_FFN) {
        let fonts = tables::fonts(
            data,
            location(&fib, pointer::STTBF_FFN),
            &mut report,
            &mut budget,
        );
        replace(
            &mut fib,
            pointer::STTBF_FFN,
            &fonts,
            &mut image,
            &mut budget,
        );
    }
    if let Some(plc) = fib.table(file, pointer::PLCFBKF) {
        let starts = tables::bookmark_starts(
            plc,
            location(&fib, pointer::PLCFBKF),
            &mut report,
            &mut budget,
        );
        replace(&mut fib, pointer::PLCFBKF, &starts, &mut image, &mut budget);
    }
    budget.check()?;
    translate(file, fib, &Dialect::Word2, &[], image, report, budget)
}

/// Lower the Word for Macintosh 4/5 file `file`.
///
/// # Errors
///
/// Returns [`Error::Corrupted`] for a FIB or piece table that cannot be
/// read, and [`Error::Limit`] or [`Error::Allocation`] when the translated
/// tables or the lowered streams exceed `limits`.
pub(crate) fn lower_mac(file: &[u8], _has_password: bool, limits: SourceLimits) -> Result<Lowered> {
    let (mut fib, layout) = mac::fib(file)?;
    let mut budget = Budget::new(limits);
    // The package's copies of the file, as for Word 2.0.
    budget.charge(file.len().saturating_mul(3));
    budget.check()?;
    let mut report = Report::default();
    let mut image = image(file, &mut budget)?;
    mac::record_unread_tables(file, &mut report);
    let (table, fonts) = mac::fonts(
        mac::table(file, layout.fonts),
        layout.fonts.0,
        &mut report,
        &mut budget,
    );
    fib.pairs[pointer::STTBF_FFN] = (layout.fonts.0, 0);
    replace(
        &mut fib,
        pointer::STTBF_FFN,
        &table,
        &mut image,
        &mut budget,
    );
    // The character positions of the header and note tables, with the
    // footnote reference descriptors.
    for (index, data) in [
        (pointer::PLCFHDD, 0),
        (pointer::PLCFFND_REF, 2),
        (pointer::PLCFFND_TXT, 0),
    ] {
        let Some(plc) = fib.table(file, index) else {
            continue;
        };
        match mac::little_endian_plc(plc, data, &mut budget) {
            Some(plc) => replace(&mut fib, index, &plc, &mut image, &mut budget),
            None => {
                report.record(super::Defect::Table, location(&fib, index));
                fib.pairs[index] = (0, 0);
            },
        }
    }
    if let Some(data) = mac::table(file, layout.summary) {
        fib.pairs[pointer::STTBF_ASSOC] = (layout.summary.0, 0);
        match mac::associated_strings(data, &mut budget) {
            Some(strings) => replace(
                &mut fib,
                pointer::STTBF_ASSOC,
                &strings,
                &mut image,
                &mut budget,
            ),
            None => report.record(super::Defect::Table, layout.summary.0),
        }
    }
    budget.check()?;
    let page = mac::page_properties(mac::table(file, layout.dop));
    translate(
        file,
        fib,
        &Dialect::Mac(fonts),
        &page,
        image,
        report,
        budget,
    )
}

/// The file offset of pair `index`.
fn location(fib: &Fib, index: usize) -> u32 {
    fib.pointer(index).map_or(0, |(fc, _)| fc)
}

/// The image the translated tables are appended to, starting as a charged
/// copy of the file.
fn image(file: &[u8], budget: &mut Budget) -> Result<tables::Image> {
    let mut image = tables::Image {
        bytes: Vec::new(),
        appended: Vec::new(),
    };
    budget.extend(&mut image.bytes, file);
    budget.check()?;
    Ok(image)
}

/// Translate the tables both formats share — stylesheet, sections, piece
/// table and formatted disk pages — and lower the document. `page` holds
/// Word 6 section properties every section starts with.
fn translate(
    file: &[u8],
    mut fib: Fib,
    dialect: &Dialect,
    page: &[u8],
    mut image: tables::Image,
    mut report: Report,
    mut budget: Budget,
) -> Result<Lowered> {
    let styles = tables::stylesheet(
        fib.table(file, pointer::STSHF),
        location(&fib, pointer::STSHF),
        dialect,
        &mut report,
        &mut budget,
    );
    budget.check()?;
    replace(
        &mut fib,
        pointer::STSHF,
        &styles.stsh,
        &mut image,
        &mut budget,
    );
    let sections = fib.section_table(file).and_then(|plc| match plc {
        Some(plc) => tables::sections(
            plc,
            file,
            &tables::SectionContext {
                styles: &styles.indexes,
                dialect,
                page,
            },
            &mut image,
            &mut report,
            &mut budget,
        ),
        None => Ok(Vec::new()),
    });
    replace(
        &mut fib,
        pointer::PLCFSED,
        sections.as_deref().unwrap_or_default(),
        &mut image,
        &mut budget,
    );
    let section_error = sections.err();
    budget.check()?;
    // A piece table is read only for a fast-saved document, as LibreOffice
    // does for versions before Word 97.
    match fib.table(file, pointer::CLX) {
        Some(clx) if fib.is_complex() => {
            let clx = tables::clx(
                clx,
                &styles.indexes,
                dialect,
                location(&fib, pointer::CLX),
                &mut report,
                &mut budget,
            )?;
            replace(&mut fib, pointer::CLX, &clx, &mut image, &mut budget);
        },
        _ => fib.pairs[pointer::CLX] = (0, 0),
    }
    budget.check()?;
    // A Macintosh paragraph and cell end are single marks already.
    if !dialect.is_mac() {
        text::normalise_marks(&mut fib, &mut image, &mut budget)?;
        budget.check()?;
    }

    let mut runs = FormattingRuns::default();
    for (kind, index, (first, count)) in [
        (
            tables::Kind::Character,
            pointer::PLCFBTE_CHPX,
            fib.character_pages(),
        ),
        (
            tables::Kind::Paragraph,
            pointer::PLCFBTE_PAPX,
            fib.paragraph_pages(),
        ),
    ] {
        let pages = match dialect {
            Dialect::Word2 => tables::pages(
                fib.table(file, index),
                first,
                count,
                file,
                &mut report,
                location(&fib, index),
            ),
            Dialect::Mac(_) => mac::pages(
                fib.table(file, index),
                count,
                file,
                &mut report,
                location(&fib, index),
            ),
        };
        let read = tables::runs(
            &pages,
            kind,
            file,
            &styles.indexes,
            dialect,
            &mut report,
            &mut budget,
        );
        match kind {
            tables::Kind::Character => runs.character = read,
            tables::Kind::Paragraph => runs.paragraph = read,
        }
    }
    budget.check()?;

    let mut lowered = lower::lower_translated(&image.bytes, fib, budget, runs)?;
    lowered.section_error = section_error.or(lowered.section_error);
    // What the lowering found in a translated table is reported at the
    // table's place in the file.
    lowered
        .tolerance
        .map_word6_contexts(|context| image.origin(context));
    let (mut tolerance, omissions) = report.into_parts();
    tolerance.append(&lowered.tolerance);
    lowered.tolerance = tolerance;
    for omission in omissions.into_iter().rev() {
        if !lowered.omissions.contains(&omission) {
            lowered.omissions.insert(0, omission);
        }
    }
    // Style contexts name the file's style code.
    for index in lowered.style_indexes.iter_mut().flatten() {
        if let Some(Some(code)) = styles.codes.get(usize::from(*index)) {
            *index = u16::from(*code);
        }
    }
    Ok(lowered)
}

/// Append the translated table `bytes` to `image` and point pair `index`
/// at it; a refused or empty table leaves the pair empty.
fn replace(
    fib: &mut Fib,
    index: usize,
    bytes: &[u8],
    image: &mut tables::Image,
    budget: &mut Budget,
) {
    let origin = fib.pairs[index].0;
    fib.pairs[index] = (0, 0);
    if bytes.is_empty() {
        return;
    }
    if let Some(at) = image.append(bytes, origin, budget) {
        fib.pairs[index] = (at, u32::try_from(bytes.len()).unwrap_or(0));
    }
}
