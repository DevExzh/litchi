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

mod sprm;
mod tables;
mod text;

use super::Version;
use super::fib::{Fib, PAIR_COUNT};
use super::lower::{self, Budget, FormattingRuns, Lowered, Report, pointer};
use crate::package::{EncryptionKind, Error, Result, SourceLimits};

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
    let mut fib = fib(file)?;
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
    let mut image = tables::Image {
        bytes: Vec::new(),
        appended: Vec::new(),
    };
    budget.extend(&mut image.bytes, file);
    budget.check()?;

    let location = |fib: &Fib, index: usize| fib.pointer(index).map_or(0, |(fc, _)| fc);
    let stsh_location = location(&fib, pointer::STSHF);
    let styles = tables::stylesheet(
        fib.table(file, pointer::STSHF),
        stsh_location,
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
    if let Some(plc) = fib.table(file, pointer::PLCFSED) {
        let sections = tables::sections(
            plc,
            file,
            location(&fib, pointer::PLCFSED),
            &styles.indexes,
            &mut image,
            &mut report,
            &mut budget,
        );
        replace(
            &mut fib,
            pointer::PLCFSED,
            &sections,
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
    // Word 2.0 reads a piece table only for a fast-saved document, as
    // LibreOffice does for versions before Word 97.
    match fib.table(file, pointer::CLX) {
        Some(clx) if fib.is_complex() => {
            let clx = tables::clx(
                clx,
                &styles.indexes,
                location(&fib, pointer::CLX),
                &mut report,
                &mut budget,
            )?;
            replace(&mut fib, pointer::CLX, &clx, &mut image, &mut budget);
        },
        _ => fib.pairs[pointer::CLX] = (0, 0),
    }
    budget.check()?;
    text::normalise_marks(&mut fib, &mut image, &mut budget)?;
    budget.check()?;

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
        let pages = tables::pages(
            fib.table(file, index),
            first,
            count,
            file,
            &mut report,
            location(&fib, index),
        );
        let read = tables::runs(
            &pages,
            kind,
            file,
            &styles.indexes,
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
    // Style contexts name the Word 2.0 style code.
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
