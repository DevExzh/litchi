//! Word for Windows 2.0 property groups and their Word 6 form.
//!
//! Word 2.0 numbers paragraph SPRMs as Word 6 does, but its character,
//! section and table SPRMs sit below their Word 6 opcodes, a few operands
//! are narrower, and a run's character properties are not SPRMs at all but
//! a prefix of the 18-byte `CHP` that LibreOffice's `ReadWord2Chpx` reads.
//! The opcodes and operand sizes follow LibreOffice's Word 2 SPRM table.

use super::super::lower::Report;
use super::super::{Defect, Word2Defect};

/// How a Word 2.0 operand is framed.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Frame {
    /// A fixed number of bytes.
    Fixed(usize),
    /// A one-byte length and that many bytes.
    Variable,
    /// A two-byte count, one more than the operand length, and the operand.
    Wide,
}

/// What a Word 2.0 SPRM becomes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Target {
    /// The Word 6 SPRM of this opcode with the same operand.
    To(u8),
    /// `sprmPIstd`: a one-byte style code, widened to a Word 6 style index.
    Style,
    /// `sprmPDyaLine`: a two-byte line spacing, read as a multiple of the
    /// line as LibreOffice reads it, so it gains the multiple flag.
    LineSpacing,
    /// A one-byte operand widened to the two bytes of this Word 6 opcode,
    /// sign-extended when `signed`.
    Widen { opcode: u8, signed: bool },
    /// `sprmPNfcSeqNumb`, a single byte in the Word 2 file.
    SequenceFormat,
    /// A revision mark, which Word 2.0 keeps no author for.
    Revision,
    /// A property with no counterpart.
    Unmapped,
    /// Padding.
    Skip,
}

/// The framing and translation of Word 2.0 opcode `op`, or `None` when
/// Word 2.0 does not define it.
const fn opcode(op: u8) -> Option<(Frame, Target)> {
    use Frame::{Fixed, Variable, Wide};
    use Target::{LineSpacing, Revision, SequenceFormat, Skip, Style, To, Unmapped, Widen};
    Some(match op {
        0 => (Fixed(0), Skip),
        2 => (Fixed(1), Style),
        3 => (Variable, To(3)),
        4..=11 | 14 | 24 | 25 | 29 | 37 | 44 | 51 => (Fixed(1), To(op)),
        12 => (Fixed(1), SequenceFormat),
        13 => (Fixed(1), To(13)),
        15 | 23 => (Variable, To(op)),
        16..=19 | 21 | 22 | 26..=28 | 30..=36 | 38..=43 | 45..=49 => (Fixed(2), To(op)),
        20 => (Fixed(2), LineSpacing),
        // sprmPFBiDi.
        50 => (Fixed(1), Unmapped),
        52 => (Fixed(0), To(52)),
        // sprmCFStrikeRM and sprmCFRMark.
        53 | 54 => (Fixed(1), Revision),
        // sprmCFFieldVanish.
        55 => (Fixed(1), To(67)),
        // sprmCDefault.
        57 => (Variable, Unmapped),
        58 => (Fixed(0), To(83)),
        // The eight character toggles, bold through hidden.
        60..=67 => (Fixed(1), To(op + 25)),
        68 => (Fixed(2), To(93)),
        69 => (Fixed(1), To(94)),
        70 => (Fixed(3), To(95)),
        71 | 72 => (Fixed(2), To(op + 25)),
        73 => (Fixed(1), To(98)),
        74 => (
            Fixed(1),
            Widen {
                opcode: 99,
                signed: false,
            },
        ),
        75 => (Fixed(1), To(100)),
        76 => (
            Fixed(1),
            Widen {
                opcode: 101,
                signed: true,
            },
        ),
        77 => (Fixed(1), To(102)),
        78 => (Variable, To(103)),
        // Right-to-left character properties.
        80 | 81 | 84..=87 => (Fixed(1), Unmapped),
        82 | 83 => (Fixed(2), Unmapped),
        // Picture borders and scaling.
        94 => (Fixed(1), To(119)),
        95 => (Variable, To(120)),
        96..=99 => (Fixed(2), To(op + 25)),
        // sprmSFRTLGutter, sprmSFBiDi, and sprmSFFacingCol.
        112 | 114 | 138 => (Fixed(1), Unmapped),
        115 | 116 | 119 | 120 | 123 | 124 | 129..=132 | 135 | 136 | 139..=145 => {
            (Fixed(2), To(op + 25))
        },
        117 | 118 | 121 | 122 | 125..=128 | 133 | 134 | 137 => (Fixed(1), To(op + 25)),
        146..=148 => (Fixed(2), To(op + 36)),
        // sprmTFBiDi.
        149 => (Fixed(1), Unmapped),
        152 | 154 => (Wide, To(op + 36)),
        153 | 159 | 161 | 162 => (Fixed(2), To(op + 36)),
        155 => (Variable, To(191)),
        157 | 163 => (Fixed(5), To(op + 36)),
        158 | 160 | 164 => (Fixed(4), To(op + 36)),
        _ => return None,
    })
}

/// The Word 6 style index of each Word 2.0 style code.
pub(super) type StyleIndexes = [u16; 256];

/// Translate the Word 2.0 property group `grpprl` at file offset
/// `location`, appending the Word 6 SPRMs to `out`.
///
/// An undefined opcode is skipped as a variable-length SPRM and recorded as
/// [`Word2Defect::UnknownSprm`]; translation stops at the first SPRM the
/// group truncates, recorded as [`Defect::TruncatedSprm`].
pub(super) fn translate(
    grpprl: &[u8],
    styles: &StyleIndexes,
    location: u32,
    report: &mut Report,
    out: &mut Vec<u8>,
) -> bool {
    let mut offset = 0;
    while let Some(&op) = grpprl.get(offset) {
        let (frame, target) = opcode(op).unwrap_or_else(|| {
            report.record_word2_once(Word2Defect::UnknownSprm, op);
            (Frame::Variable, Target::Unmapped)
        });
        let body = offset + 1;
        let (prefix, len) = match frame {
            Frame::Fixed(size) => (0, Some(size)),
            Frame::Variable => (1, grpprl.get(body).map(|&len| usize::from(len))),
            // The stored count is the operand length plus one, as for
            // Word 6 (LibreOffice's `L_VAR2`).
            Frame::Wide => (
                2,
                grpprl
                    .get(body..body + 2)
                    .map(|len| usize::from(u16::from_le_bytes([len[0], len[1]])))
                    .map(|count| count.saturating_sub(1)),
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
            Target::To(word6) => {
                out.push(word6);
                out.extend_from_slice(&grpprl[body..end]);
            },
            Target::Style => {
                out.push(2);
                let istd = styles[usize::from(operand[0])];
                out.extend_from_slice(&istd.to_le_bytes());
            },
            Target::LineSpacing => {
                out.push(20);
                out.extend_from_slice(operand);
                out.extend_from_slice(&1u16.to_le_bytes());
            },
            Target::Widen { opcode, signed } => {
                let value = if signed {
                    i16::from(operand[0].cast_signed()).cast_unsigned()
                } else {
                    u16::from(operand[0])
                };
                out.push(opcode);
                out.extend_from_slice(&value.to_le_bytes());
            },
            // The intermediate Word 6 group frames opcode 12 with a length.
            // Keep the Word 2 format byte for the version-specific lowering.
            Target::SequenceFormat => out.extend_from_slice(&[12, 1, operand[0]]),
            Target::Revision => report.record_word2_first(Word2Defect::RevisionMark, location),
            Target::Unmapped => {
                if opcode(op).is_some() {
                    report.record_word2_once(Word2Defect::UnmappedSprm, op);
                }
            },
            Target::Skip => {},
        }
        offset = end;
    }
    true
}

/// The bytes of a Word 2.0 `CHP`; a stored character property group is a
/// prefix of it, the rest reading as zero.
const CHP_LEN: usize = 18;
/// The most bytes [`character`] writes: the seven toggles, the five flags,
/// the seven values and the picture location.
pub(super) const MAX_CHARACTER_GROUP: usize = 7 * 2 + 5 * 2 + 2 + 3 + 3 + 2 + 3 + 3 + 3 + 6;

/// Translate the Word 2.0 character property group `chpx` at file offset
/// `location` into Word 6 SPRMs.
///
/// Each set toggle (bold, italic, strike, outline, small capitals, capitals,
/// hidden) becomes 129, the opposite of the style's value, as LibreOffice
/// reads it; each value whose `fs` bit is set becomes its SPRM; a special
/// character that stores a picture location gains `sprmCPicLocation`. The
/// deleted and inserted revision bits are recorded as
/// [`Word2Defect::RevisionMark`] and not carried.
pub(super) fn character(chpx: &[u8], location: u32, report: &mut Report, out: &mut Vec<u8>) {
    let mut chp = [0u8; CHP_LEN];
    let stored = chpx.len().min(CHP_LEN);
    chp[..stored].copy_from_slice(&chpx[..stored]);
    let word = |at: usize| [chp[at], chp[at + 1]];
    // Byte 0: bold, italic, deleted, outline, field-vanish, small caps,
    // caps, hidden. Byte 1: revision, special, strike, embedded object.
    for (bit, opcode) in [(0, 85), (1, 86), (3, 88), (5, 90), (6, 91), (7, 92)] {
        if chp[0] & (1 << bit) != 0 {
            out.extend_from_slice(&[opcode, 129]);
        }
    }
    if chp[1] & 0x04 != 0 {
        out.extend_from_slice(&[87, 129]);
    }
    if chp[0] & 0x04 != 0 || chp[1] & 0x01 != 0 {
        report.record_word2_first(Word2Defect::RevisionMark, location);
    }
    for (byte, bit, opcode) in [(0, 4, 67), (1, 1, 117), (1, 3, 118)] {
        if chp[byte] & (1 << bit) != 0 {
            out.extend_from_slice(&[opcode, 1]);
        }
    }
    let flags = chp[2];
    if flags & 0x01 != 0 {
        out.extend_from_slice(&[98, chp[9] & 0x1F]);
    }
    if flags & 0x02 != 0 {
        out.push(93);
        out.extend_from_slice(&word(4));
    }
    if flags & 0x04 != 0 {
        out.push(99);
        out.extend_from_slice(&word(6));
    }
    if flags & 0x08 != 0 {
        out.extend_from_slice(&[94, chp[9] >> 5]);
    }
    if flags & 0x10 != 0 {
        out.push(101);
        out.extend_from_slice(&i16::from(chp[10].cast_signed()).to_le_bytes());
    }
    if flags & 0x20 != 0 {
        // A signed six-bit count of quarter points, each five twips.
        let quarters = i16::from(chp[8] & 0x3F) - if chp[8] & 0x20 != 0 { 64 } else { 0 };
        out.push(96);
        out.extend_from_slice(&(quarters * 5).to_le_bytes());
    }
    if flags & 0x40 != 0 {
        out.push(97);
        out.extend_from_slice(&word(12));
    }
    // The right-to-left flags and values, numbered as LibreOffice numbers
    // their SPRMs.
    for (set, opcode) in [
        (chp[1] & 0x10, 80),
        (chp[1] & 0x20, 81),
        (chp[1] & 0x40, 86),
        (chp[1] & 0x80, 87),
        (flags & 0x80, 84),
        (chp[3] & 0x01, 82),
        (chp[3] & 0x02, 85),
        (chp[3] & 0x04, 83),
    ] {
        if set != 0 {
            report.record_word2_once(Word2Defect::UnmappedSprm, opcode);
        }
    }
    if chp[8] & 0x80 != 0 {
        report.unresolved_sequence(location);
    }
    if chp[8] & 0x40 != 0 {
        report.record_word2_first(Word2Defect::CharacterFlag, location);
    }
    if chp[1] & 0x02 != 0 && stored == CHP_LEN {
        out.extend_from_slice(&[68, 4]);
        out.extend_from_slice(&chp[14..18]);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn translated(grpprl: &[u8]) -> (Vec<u8>, Report) {
        let mut styles = [0u16; 256];
        styles[3] = 0x0123;
        let mut report = Report::default();
        let mut out = Vec::new();
        translate(grpprl, &styles, 0, &mut report, &mut out);
        (out, report)
    }

    #[test]
    fn opcodes_move_to_their_word6_numbers() {
        // Justification, a style code, line spacing, a section break and a
        // table gap.
        let (out, _) = translated(&[5, 1, 2, 3, 20, 0xF0, 0x00, 117, 2, 148, 0x6C, 0x00]);
        assert_eq!(
            out,
            [
                5, 1, 2, 0x23, 0x01, 20, 0xF0, 0x00, 1, 0, 142, 2, 184, 0x6C, 0x00
            ]
        );
    }

    #[test]
    fn unknown_and_truncated_sprms_are_recorded() {
        // An undefined opcode with a one-byte operand, then a justification
        // without its operand.
        let (out, report) = translated(&[200, 1, 9, 5]);
        assert!(out.is_empty());
        let (tolerance, _) = report.into_parts();
        assert_eq!(tolerance.defects().len(), 2);
    }

    #[test]
    fn a_character_group_becomes_word6_sprms() {
        // Bold, special, with the font, size and underline set, and a
        // picture location.
        let mut chpx = vec![0x01, 0x02, 0x0E, 0, 4, 0, 24, 0, 0, 0x20];
        chpx.extend_from_slice(&[0; 4]);
        chpx.extend_from_slice(&0x5F3Au32.to_le_bytes());
        let mut report = Report::default();
        let mut out = Vec::new();
        character(&chpx, 0, &mut report, &mut out);
        assert_eq!(
            out,
            [
                85, 129, 117, 1, 93, 4, 0, 99, 24, 0, 94, 1, 68, 4, 0x3A, 0x5F, 0, 0
            ]
        );
    }

    #[test]
    fn revision_bits_are_recorded_and_not_carried() {
        // Deleted text (byte 0 bit 2) and inserted text (byte 1 bit 0), and
        // the same marks as SPRMs.
        let mut report = Report::default();
        let mut out = Vec::new();
        character(&[0x04, 0x01], 7, &mut report, &mut out);
        assert!(out.is_empty());
        translate(&[53, 1, 54, 1], &[0; 256], 9, &mut report, &mut out);
        assert!(out.is_empty());
        let (tolerance, _) = report.into_parts();
        assert_eq!(tolerance.defects().len(), 1);
        assert_eq!(tolerance.defects()[0].context, 7);
    }
}
