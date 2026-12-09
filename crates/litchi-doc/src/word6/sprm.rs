//! Word 6.0/95 property modifiers and their Word 97 equivalents.
//!
//! A Word 6.0/95 SPRM is a one-byte opcode followed by a fixed-size operand,
//! a one-byte length and the operand, or (for the table-definition SPRMs) a
//! two-byte length that counts the operand plus one. The operand sizes follow
//! the Word 6 opcode table LibreOffice's `wwSprmParser` uses for versions 6
//! and 7. Each opcode lowers to the [MS-DOC] 2.6 SPRM with the same meaning;
//! borders, cell definitions and picture locations change their operand
//! layout on the way.

use super::lower::Report;
use super::{Defect, Omission};
use crate::sprm_operations::{
    SPRM_P_ANLD, SPRM_P_WORD2_SEQUENCE_FORMAT, SPRM_P_WORD2_SEQUENCE_NUMBER,
    SPRM_P_WORD6_NUMBER_LEVEL, SPRM_P_WORD6_STYLE_ANLD, SPRM_P_WORD6_STYLE_NUMBER_LEVEL,
    SPRM_S_WORD6_OLST_TEXT,
};

/// How a Word 6 opcode's operand is framed.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Operand {
    /// A fixed number of operand bytes.
    Fixed(u8),
    /// A length byte followed by that many operand bytes.
    Variable,
    /// A two-byte length holding the operand size plus one.
    Wide,
    /// `sprmPChgTabs`: a length byte, or 255 for the self-sizing form.
    Tabs,
}

/// What a Word 6 opcode lowers to.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Lowering {
    /// The same operand under a Word 97 opcode.
    Same(u16),
    /// A variable-length operand copied under a Word 97 opcode.
    SameVariable(u16),
    /// A style index, renumbered for the Word 97 fixed style slots.
    Style(u16),
    /// A Word 6 `BRC` operand widened to a Word 97 `Brc80`.
    Border(u16),
    /// A Word 2 `BRC10` operand widened to a Word 97 `Brc80`.
    LegacyBorder(u16),
    /// `sprmCFtc`, lowered to the ASCII and the high-ANSI font slots.
    Font,
    /// `sprmCPlain`, which has a one-byte operand in Word 97.
    Plain,
    /// `sprmCPicLocation`, relocated into the picture data the lowering
    /// builds.
    Picture,
    /// `sprmCSymbol`, with its one-byte character widened.
    Symbol,
    /// `sprmCHpsNew50`, a two-byte font size behind a length byte.
    FontSize,
    /// `sprmPChgTabsPapx` and `sprmPChgTabs`, with their tab positions put
    /// in ascending order.
    TabChanges,
    /// `sprmPWHeightAbs`, whose Word 6 "at least zero" value means an
    /// automatic height.
    FrameHeight,
    /// `sprmTDefTable`/`sprmTDefTable10`, with each Word 6 cell widened.
    TableDefinition,
    /// `sprmTTableBorders`: six Word 6 borders.
    TableBorders,
    /// `sprmTSetBrc` (`legacy`: `sprmTSetBrc10`).
    CellBorders { legacy: bool },
    /// Read by the lowering itself and not emitted (character set, header
    /// flags, ruler and customization markers).
    Consumed,
    /// `sprmPAnld`, an autonumbering descriptor (`ANLD`) widened to the
    /// Word 97 layout.
    Anld,
    /// `sprmPNLvlAnm`, the autonumbering level.
    NumberLevel,
    /// `sprmSOlstAnm`, a section's outline numbering (`OLST`) in the Word 97
    /// layout.
    OutlineNumbering,
    /// A property with no Word 97 counterpart in the document model.
    Unmapped,
}

/// Operand framing and lowering of one Word 6 opcode, or `None` when Word 6
/// does not define it.
const fn opcode(op: u8) -> Option<(Operand, Lowering)> {
    use Lowering::{
        Anld, Border, CellBorders, Consumed, Font, FontSize, FrameHeight, LegacyBorder,
        NumberLevel, OutlineNumbering, Picture, Plain, Same, SameVariable, Style, Symbol,
        TabChanges, TableBorders, TableDefinition, Unmapped,
    };
    use Operand::{Fixed, Tabs, Variable, Wide};
    let one = Fixed(1);
    let two = Fixed(2);
    Some(match op {
        0 => (Fixed(0), Consumed),
        2 => (two, Style(0x4600)),
        3 => (Variable, Unmapped),
        4 => (one, Same(0x2602)),
        5 => (one, Same(0x2403)),
        6 => (one, Same(0x2404)),
        7 => (one, Same(0x2405)),
        8 => (one, Same(0x2406)),
        9 => (one, Same(0x2407)),
        10 => (one, Same(0x2408)),
        11 => (one, Same(0x2409)),
        12 => (Variable, Anld),
        13 => (one, NumberLevel),
        14 => (one, Same(0x240C)),
        15 => (Variable, TabChanges),
        16 => (two, Same(0x840E)),
        17 => (two, Same(0x840F)),
        18 => (two, Same(0x4610)),
        19 => (two, Same(0x8411)),
        20 => (Fixed(4), Same(0x6412)),
        21 => (two, Same(0xA413)),
        22 => (two, Same(0xA414)),
        23 => (Tabs, TabChanges),
        24 => (one, Same(0x2416)),
        25 => (one, Same(0x2417)),
        26 => (two, Same(0x8418)),
        27 => (two, Same(0x8419)),
        28 => (two, Same(0x841A)),
        29 => (one, Same(0x261B)),
        30 => (two, LegacyBorder(0x6424)),
        31 => (two, LegacyBorder(0x6425)),
        32 => (two, LegacyBorder(0x6426)),
        33 => (two, LegacyBorder(0x6427)),
        34 => (two, LegacyBorder(0x6428)),
        35 => (two, LegacyBorder(0x6629)),
        36 => (two, Same(0x842F)),
        37 => (one, Same(0x2423)),
        38 => (two, Border(0x6424)),
        39 => (two, Border(0x6425)),
        40 => (two, Border(0x6426)),
        41 => (two, Border(0x6427)),
        42 => (two, Border(0x6428)),
        43 => (two, Border(0x6629)),
        44 => (one, Same(0x242A)),
        45 => (two, FrameHeight),
        46 => (two, Same(0x442C)),
        47 => (two, Same(0x442D)),
        48 => (two, Same(0x842E)),
        49 => (two, Same(0x842F)),
        50 => (one, Same(0x2430)),
        51 => (one, Same(0x2431)),
        52 => (Fixed(0), Consumed),
        64 => (Variable, Unmapped),
        65 => (one, Same(0x0800)),
        66 => (one, Same(0x0801)),
        67 => (one, Same(0x0802)),
        68 => (Variable, Picture),
        69 => (two, Same(0x4804)),
        70 => (Fixed(4), Same(0x6805)),
        71 => (one, Same(0x0806)),
        72 => (two, Same(0x4807)),
        73 => (Fixed(3), Consumed),
        74 => (Variable, Symbol),
        75 => (one, Same(0x080A)),
        77 | 79 | 81 | 82 => (Variable, Unmapped),
        80 => (two, Style(0x4A30)),
        83 => (Fixed(0), Plain),
        85 => (one, Same(0x0835)),
        86 => (one, Same(0x0836)),
        87 => (one, Same(0x0837)),
        88 => (one, Same(0x0838)),
        89 => (one, Same(0x0839)),
        90 => (one, Same(0x083A)),
        91 => (one, Same(0x083B)),
        92 => (one, Same(0x083C)),
        93 => (two, Font),
        94 => (one, Same(0x2A3E)),
        95 => (Fixed(3), Unmapped),
        96 => (two, Same(0x8840)),
        97 => (two, Same(0x486D)),
        98 => (one, Same(0x2A42)),
        99 => (two, Same(0x4A43)),
        100 | 102 => (one, Unmapped),
        101 => (two, Same(0x4845)),
        103 | 106 | 108 => (Variable, Unmapped),
        104 => (one, Same(0x2A48)),
        105 => (Variable, FontSize),
        107 => (two, Same(0x484B)),
        109 | 110 => (two, Unmapped),
        111..=116 => (Variable, Unmapped),
        117 => (one, Same(0x0855)),
        118 => (one, Same(0x0856)),
        119 => (one, Unmapped),
        120 => (Variable, Unmapped),
        121..=124 => (two, Unmapped),
        131 => (one, Same(0x3000)),
        132 => (one, Same(0x3001)),
        133 => (Variable, OutlineNumbering),
        136 => (Fixed(3), Same(0xF203)),
        137 => (Fixed(3), Same(0xF204)),
        138 => (one, Same(0x3005)),
        139 => (one, Same(0x3006)),
        140 => (two, Same(0x5007)),
        141 => (two, Same(0x5008)),
        142 => (one, Same(0x3009)),
        143 => (one, Same(0x300A)),
        144 => (two, Same(0x500B)),
        145 => (two, Same(0x900C)),
        146 => (one, Unmapped),
        147 => (one, Same(0x300E)),
        148 | 149 => (two, Unmapped),
        150 => (one, Same(0x3011)),
        151 => (one, Same(0x3012)),
        152 => (one, Same(0x3013)),
        153 => (one, Consumed),
        154 => (two, Same(0x5015)),
        155 => (two, Same(0x9016)),
        156 => (two, Same(0xB017)),
        157 => (two, Same(0xB018)),
        158 => (one, Same(0x3019)),
        159 => (one, Same(0x301A)),
        160 => (two, Same(0x501B)),
        161 => (two, Same(0x501C)),
        162 => (one, Same(0x301D)),
        163 => (Fixed(0), Consumed),
        164 => (two, Same(0xB01F)),
        165 => (two, Same(0xB020)),
        166 => (two, Same(0xB021)),
        167 => (two, Same(0xB022)),
        168 => (two, Same(0x9023)),
        169 => (two, Same(0x9024)),
        170 => (two, Same(0xB025)),
        171 => (two, Same(0x5026)),
        179 | 181 | 207 => (Variable, Unmapped),
        182 => (two, Same(0x5400)),
        183 => (two, Same(0x9601)),
        184 => (two, Same(0x9602)),
        185 => (one, Same(0x3403)),
        186 => (one, Same(0x3404)),
        187 => (Fixed(12), TableBorders),
        188 | 190 => (Wide, TableDefinition),
        189 => (two, Same(0x9407)),
        191 => (Variable, SameVariable(0xD609)),
        192 => (Fixed(4), Same(0x740A)),
        193 => (Fixed(5), CellBorders { legacy: false }),
        194 => (Fixed(4), Same(0x7621)),
        195 => (two, Same(0x5622)),
        196 => (Fixed(4), Same(0x7623)),
        197 => (two, Same(0x5624)),
        198 => (two, Same(0x5625)),
        199 => (Fixed(5), CellBorders { legacy: true }),
        200 => (Fixed(4), Unmapped),
        _ => return None,
    })
}

/// One Word 6 SPRM inside a property group.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct Sprm<'g> {
    /// The one-byte opcode.
    pub(super) opcode: u8,
    /// The operand, without its length prefix.
    pub(super) operand: &'g [u8],
    /// The operand's length prefix, when the operand has one.
    length_prefix: &'g [u8],
}

/// Split a Word 6 property group into SPRMs.
///
/// The iterator stops at the first SPRM the group truncates, recording
/// [`Defect::TruncatedSprm`] against `location`, and records each undefined
/// opcode as [`Defect::UnknownSprm`].
pub(super) fn sprms<'g>(
    grpprl: &'g [u8],
    location: u32,
    report: &'g mut Report,
) -> impl Iterator<Item = Sprm<'g>> + 'g {
    let mut offset = 0usize;
    std::iter::from_fn(move || {
        let &op = grpprl.get(offset)?;
        let framing = opcode(op).map_or_else(
            || {
                report.record_once(Defect::UnknownSprm, op);
                Operand::Variable
            },
            |(framing, _)| framing,
        );
        let body = offset + 1;
        let (prefix, start, len) = match framing {
            Operand::Fixed(size) => (0, body, Some(usize::from(size))),
            Operand::Variable => (1, body + 1, grpprl.get(body).map(|&len| usize::from(len))),
            Operand::Wide => (
                2,
                body + 2,
                grpprl
                    .get(body..body + 2)
                    .map(|bytes| usize::from(u16::from_le_bytes([bytes[0], bytes[1]])))
                    .map(|count| count.saturating_sub(1)),
            ),
            Operand::Tabs => match grpprl.get(body) {
                Some(255) => {
                    let deleted = grpprl.get(body + 1).map_or(0, |&n| usize::from(n));
                    let added = grpprl
                        .get(body + 2 + 4 * deleted)
                        .map_or(0, |&n| usize::from(n));
                    (1, body + 1, Some(2 + 4 * deleted + 3 * added))
                },
                Some(&len) => (1, body + 1, Some(usize::from(len))),
                None => (1, body + 1, None),
            },
        };
        let Some(end) = len
            .map(|len| start + len)
            .filter(|end| *end <= grpprl.len())
        else {
            report.record(Defect::TruncatedSprm, location);
            offset = grpprl.len();
            return None;
        };
        offset = end;
        Some(Sprm {
            opcode: op,
            operand: &grpprl[start..end],
            length_prefix: &grpprl[body..body + prefix],
        })
    })
}

/// Collect the SPRMs of a group into owned values so the report stays
/// borrowable while they are lowered.
pub(super) fn collect(grpprl: &[u8], location: u32, report: &mut Report) -> Vec<Owned> {
    sprms(grpprl, location, report)
        .map(|sprm| Owned {
            opcode: sprm.opcode,
            operand: sprm.operand.to_vec(),
            length_prefix: sprm.length_prefix.to_vec(),
        })
        .collect()
}

/// An owned [`Sprm`].
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Owned {
    pub(super) opcode: u8,
    pub(super) operand: Vec<u8>,
    length_prefix: Vec<u8>,
}

impl Owned {
    /// Bytes occupied by the original opcode, length prefix and operand.
    pub(super) fn encoded_len(&self) -> usize {
        1 + self.length_prefix.len() + self.operand.len()
    }
}

/// The most columns a section has ([MS-DOC] 2.6.4 `sprmSCcolumns`).
const MAX_COLUMNS: usize = 44;

/// Make a section's column SPRMs consistent the way Word lays the section
/// out: a column count above 44 is reduced to 44, a column width or spacing
/// for a column the section does not have is dropped, and a section of
/// unequal columns that is missing a width or spacing, or has a single
/// column, has evenly spaced columns. Returns whether anything changed.
pub(super) fn repair_columns(sprms: &mut Vec<Owned>) -> bool {
    let mut changed = false;
    let mut columns = 1usize;
    let mut even = true;
    for sprm in sprms.iter_mut() {
        match sprm.opcode {
            144 => {
                if let Some(count) = word(&sprm.operand) {
                    columns = usize::from(count) + 1;
                    if columns > MAX_COLUMNS {
                        let reduced = u16::try_from(MAX_COLUMNS - 1).unwrap_or(0);
                        sprm.operand = reduced.to_le_bytes().to_vec();
                        columns = MAX_COLUMNS;
                        changed = true;
                    }
                }
            },
            138 => even = sprm.operand.first() != Some(&0),
            _ => {},
        }
    }
    // sprmSDxaColWidth (136) and sprmSDxaColSpacing (137) name their
    // column in the first operand byte.
    let before = sprms.len();
    sprms.retain(|sprm| match sprm.opcode {
        136 => sprm
            .operand
            .first()
            .is_some_and(|&index| usize::from(index) < columns),
        137 => sprm
            .operand
            .first()
            .is_some_and(|&index| usize::from(index) + 1 < columns),
        _ => true,
    });
    changed |= sprms.len() != before;
    if !even {
        let mut widths = [false; MAX_COLUMNS];
        let mut spacings = [false; MAX_COLUMNS];
        for sprm in sprms.iter() {
            let Some(&index) = sprm.operand.first() else {
                continue;
            };
            let index = usize::from(index);
            match sprm.opcode {
                136 if index < MAX_COLUMNS => widths[index] = true,
                137 if index < MAX_COLUMNS => spacings[index] = true,
                _ => {},
            }
        }
        let complete = columns > 1
            && widths[..columns].iter().all(|&present| present)
            && spacings[..columns - 1].iter().all(|&present| present);
        if !complete {
            sprms.retain(|sprm| !matches!(sprm.opcode, 136..=138));
            changed = true;
        }
    }
    changed
}

/// How a Word 6 Boolean paragraph, table or section byte reads, following
/// LibreOffice's Word 6 reader.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Reading {
    /// Only the low bit counts: keep lines (7), keep with next (8), page
    /// break before (9) and widow control (51), as `Read_KeepLines`,
    /// `Read_KeepParas`, `Read_BreakBefore` and `Read_WidowControl` read
    /// them.
    LowBit,
    /// Only the value 1 is true: the table row end (25), as
    /// `Read_TabRowEnd` reads it.
    One,
    /// Any nonzero value is true: side by side (6), no line numbering (14),
    /// in table (24), no automatic hyphenation (44), locked (50), the
    /// section flags (138, 139, 143, 150, 151, 158), can't split (185) and
    /// table header (186). LibreOffice treats in table and table header as
    /// true when present and ignores side by side, locked and can't split.
    Nonzero,
}

/// The reading of a Word 6 Boolean opcode. Character flags are not listed:
/// they are toggles, whose 128 and 129 mean "as the style" and "the
/// opposite of the style".
const fn boolean_reading(opcode: u8) -> Option<Reading> {
    Some(match opcode {
        7 | 8 | 9 | 51 => Reading::LowBit,
        25 => Reading::One,
        6 | 14 | 24 | 44 | 50 | 138 | 139 | 143 | 150 | 151 | 158 | 185 | 186 => Reading::Nonzero,
        _ => return None,
    })
}

/// The value Boolean opcode `opcode` takes for the stored byte `value`, or
/// `None` when the opcode is not a Boolean.
pub(super) const fn boolean_value(opcode: u8, value: u8) -> Option<bool> {
    Some(match boolean_reading(opcode) {
        Some(Reading::LowBit) => value & 1 == 1,
        Some(Reading::One) => value == 1,
        Some(Reading::Nonzero) => value != 0,
        None => return None,
    })
}

/// The decoding hints a character property group carries.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
pub(super) struct CharacterHints {
    /// `sprmCFtc`: the run's font.
    pub(super) font: Option<u16>,
    /// `sprmCIstd`: the run's character style (Word 6 index).
    pub(super) style: Option<u16>,
    /// `sprmCChse` with `fChsDiff`: the run's own character set.
    pub(super) character_set: Option<u16>,
    /// `sprmCFOle2`, `sprmCFObj` or `sprmCFData` is set, so a picture
    /// location names an embedded object rather than a picture.
    pub(super) object: bool,
}

impl CharacterHints {
    pub(super) fn of(sprms: &[Owned]) -> Self {
        let mut hints = Self::default();
        for sprm in sprms {
            let word = || {
                (sprm.operand.len() >= 2)
                    .then(|| u16::from_le_bytes([sprm.operand[0], sprm.operand[1]]))
            };
            match sprm.opcode {
                93 => hints.font = word().or(hints.font),
                80 => hints.style = word().or(hints.style),
                73 if sprm.operand.len() == 3 => {
                    hints.character_set = (sprm.operand[0] != 0)
                        .then(|| u16::from_le_bytes([sprm.operand[1], sprm.operand[2]]));
                },
                71 | 75 | 118 => hints.object |= sprm.operand.first().is_some_and(|&v| v != 0),
                _ => {},
            }
        }
        hints
    }
}

/// The mapping the lowering applies to the values a SPRM refers to.
pub(super) trait Targets {
    /// Whether the intermediate group came from a WinWord 2 flat file.
    fn is_word2(&self) -> bool;

    /// The Word 97 index of the style at Word 6 index `istd`.
    fn style(&self, istd: u16) -> u16;
    /// What the picture location Word 6 `fcPic` lowers to.
    fn picture(&mut self, fc_pic: u32) -> PictureLocation;
    /// The UTF-16 form of the 8-bit autonumbering text `bytes` shown in
    /// font `font`: a Symbol font's characters become `U+F000` plus the
    /// byte, every other font's decode in the table character set, as
    /// LibreOffice's Word 6 reader decodes them.
    fn numbering_text(&self, font: u16, bytes: &[u8]) -> Vec<u16>;
}

/// Where a property group the lowering reads belongs.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Context {
    /// A paragraph, a piece or a section.
    Text,
    /// A style definition: the autonumbering SPRMs keep the style's own
    /// level and descriptor apart from the paragraph's.
    Style,
}

/// What a Word 6 picture location lowers to.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum PictureLocation {
    /// The picture's location in the lowered `Data` stream.
    Lowered(u32),
    /// A picture in a form the document model does not read.
    Unsupported,
    /// No picture: a location left in the properties of a character that
    /// is not a picture. The value kept names nothing in the lowered
    /// `Data` stream: the stored location when it lies in the stream's
    /// zero-filled prefix, otherwise `u32::MAX`.
    Absent(u32),
}

/// Lower the SPRMs of one property group into a Word 97 `grpprl`.
///
/// `location` is the group's original `WordDocument` offset, used as the
/// context of every defect it causes.
pub(super) fn lower(
    sprms: &[Owned],
    targets: &mut impl Targets,
    location: u32,
    report: &mut Report,
) -> Vec<u8> {
    lower_in(sprms, targets, location, report, Context::Text)
}

/// [`lower`] for the property groups of `context`.
pub(super) fn lower_in(
    sprms: &[Owned],
    targets: &mut impl Targets,
    location: u32,
    report: &mut Report,
    context: Context,
) -> Vec<u8> {
    let object = CharacterHints::of(sprms).object;
    let mut out = Vec::with_capacity(sprms.len() * 4);
    for sprm in sprms {
        let Some((_, lowering)) = opcode(sprm.opcode) else {
            continue;
        };
        let normalised;
        let normalised_spacing;
        let stored = sprm.operand.first().copied();
        let operand = if let (Some(value), Some(stored)) = (
            stored.and_then(|stored| boolean_value(sprm.opcode, stored)),
            stored,
        ) && stored > 1
        {
            report.record_once(Defect::BooleanOperand, sprm.opcode);
            normalised = [u8::from(value)];
            &normalised[..]
        } else if sprm.opcode == 20
            && sprm.operand.len() == 4
            && sprm.operand[2..] != [0, 0]
            && sprm.operand[2..] != [1, 0]
        {
            // LSPD.fMultLinespace: only 1 selects a multiple
            // (`Read_LineSpace`); any other value is an exact or minimum
            // spacing.
            report.record_once(Defect::BooleanOperand, sprm.opcode);
            let mut spacing = [0u8; 4];
            spacing[..2].copy_from_slice(&sprm.operand[..2]);
            normalised_spacing = spacing;
            &normalised_spacing[..]
        } else {
            sprm.operand.as_slice()
        };
        if targets.is_word2() && matches!(lowering, Lowering::Anld | Lowering::NumberLevel) {
            // GetWW2SprmSearcher gives both sequence properties one byte. An
            // ANLD belongs to Word 6 and cannot supply formatting here.
            match (lowering, context, operand) {
                (Lowering::Anld, _, &[format]) => {
                    put(&mut out, SPRM_P_WORD2_SEQUENCE_FORMAT, &[format]);
                    if format != 0 {
                        report.unresolved_sequence(location);
                    }
                },
                (Lowering::NumberLevel, Context::Text, &[number]) => {
                    put(&mut out, SPRM_P_WORD2_SEQUENCE_NUMBER, &[number]);
                    match number {
                        // A resolved label still has no Word 97 list definition.
                        1..=10 => report.omit(Omission::AutoNumbering, location),
                        0 | 12 => {},
                        _ => report.unresolved_sequence(location),
                    }
                },
                (Lowering::NumberLevel, Context::Style, &[0]) => {},
                _ => report.unresolved_sequence(location),
            }
            continue;
        }
        if matches!(
            lowering,
            Lowering::Anld | Lowering::NumberLevel | Lowering::OutlineNumbering
        ) {
            // The numbering is read, but it gives the paragraphs no place in
            // the Word 97 list model.
            report.omit(Omission::AutoNumbering, location);
        }
        match lowering {
            Lowering::Same(op) => {
                put(&mut out, op, operand);
            },
            Lowering::SameVariable(op) => {
                out.extend_from_slice(&op.to_le_bytes());
                out.extend_from_slice(&sprm.length_prefix);
                out.extend_from_slice(operand);
            },
            Lowering::Style(op) => {
                if let Some(istd) = word(operand) {
                    put(&mut out, op, &targets.style(istd).to_le_bytes());
                }
            },
            Lowering::Border(op) => {
                if let Some(brc) = word(operand) {
                    put(&mut out, op, &border(brc));
                }
            },
            Lowering::LegacyBorder(op) => {
                if let Some(brc) = word(operand) {
                    put(&mut out, op, &legacy_border(brc));
                }
            },
            Lowering::Font => {
                put(&mut out, 0x4A4F, operand);
                put(&mut out, 0x4A51, operand);
            },
            Lowering::Plain => put(&mut out, 0x2A33, &[0]),
            Lowering::Picture => {
                let Some(fc_pic) = dword(operand) else {
                    report.record(Defect::TruncatedSprm, location);
                    continue;
                };
                if object {
                    // An embedded object's picture location names its
                    // `ObjectPool` storage; it is kept as stored.
                    put(&mut out, 0x6A03, &fc_pic.to_le_bytes());
                } else {
                    match targets.picture(fc_pic) {
                        PictureLocation::Lowered(lowered) => {
                            put(&mut out, 0x6A03, &lowered.to_le_bytes());
                        },
                        PictureLocation::Unsupported => {
                            report.omit_instance(Omission::Picture, fc_pic);
                        },
                        PictureLocation::Absent(kept) => put(&mut out, 0x6A03, &kept.to_le_bytes()),
                    }
                }
            },
            Lowering::Symbol => {
                if let [font_low, font_high, character, ..] = *operand {
                    let character = 0xF000u16 | u16::from(character);
                    let mut symbol = [font_low, font_high, 0, 0];
                    symbol[2..].copy_from_slice(&character.to_le_bytes());
                    put(&mut out, 0x6A09, &symbol);
                } else {
                    report.record(Defect::TruncatedSprm, location);
                }
            },
            Lowering::FontSize => {
                if let Some(size) = word(operand) {
                    put(&mut out, 0x4A43, &size.to_le_bytes());
                } else {
                    report.record_once(Defect::UnmappedSprm, sprm.opcode);
                }
            },
            Lowering::TabChanges if sprm.length_prefix == [255] => {
                // The self-sizing sprmPChgTabs form is copied as stored.
                out.extend_from_slice(&0xC615u16.to_le_bytes());
                out.extend_from_slice(&sprm.length_prefix);
                out.extend_from_slice(operand);
            },
            Lowering::TabChanges => {
                let closes = sprm.opcode == 23;
                match tab_changes(operand, closes) {
                    Some((sorted, reordered)) => {
                        if reordered {
                            report.record_once(Defect::TabStops, sprm.opcode);
                        }
                        let op: u16 = if closes { 0xC615 } else { 0xC60D };
                        out.extend_from_slice(&op.to_le_bytes());
                        out.push(u8::try_from(sorted.len()).unwrap_or(u8::MAX));
                        out.extend_from_slice(&sorted);
                    },
                    None => report.record(Defect::TruncatedSprm, location),
                }
            },
            Lowering::FrameHeight => {
                if let Some(height) = word(operand) {
                    let height = if height == 0x8000 { 0 } else { height };
                    put(&mut out, 0x442B, &height.to_le_bytes());
                }
            },
            Lowering::TableDefinition => table_definition(&mut out, operand, location, report),
            Lowering::TableBorders => {
                let mut borders = Vec::with_capacity(24);
                for chunk in operand.chunks_exact(2) {
                    borders.extend_from_slice(&border(u16::from_le_bytes([chunk[0], chunk[1]])));
                }
                out.extend_from_slice(&0xD605u16.to_le_bytes());
                out.push(24);
                out.extend_from_slice(&borders);
            },
            Lowering::CellBorders { legacy } => {
                let brc = u16::from_le_bytes([operand[3], operand[4]]);
                let brc = if legacy {
                    legacy_border(brc)
                } else {
                    border(brc)
                };
                out.extend_from_slice(&0xD620u16.to_le_bytes());
                out.push(7);
                out.extend_from_slice(&operand[..3]);
                out.extend_from_slice(&brc);
            },
            Lowering::Anld => match anld(operand, targets, report) {
                Some(descriptor) => {
                    let op = match context {
                        Context::Text => SPRM_P_ANLD,
                        Context::Style => SPRM_P_WORD6_STYLE_ANLD,
                    };
                    out.extend_from_slice(&op.to_le_bytes());
                    out.push(u8::try_from(descriptor.len()).unwrap_or(u8::MAX));
                    out.extend_from_slice(&descriptor);
                },
                None => report.record(Defect::AutoNumbering, location),
            },
            Lowering::NumberLevel => match operand.first() {
                Some(&level) if level <= 12 => {
                    let op = match context {
                        Context::Text => SPRM_P_WORD6_NUMBER_LEVEL,
                        Context::Style => SPRM_P_WORD6_STYLE_NUMBER_LEVEL,
                    };
                    put(&mut out, op, &[level]);
                },
                _ => report.record(Defect::AutoNumbering, location),
            },
            Lowering::OutlineNumbering => match outline_numbering(operand, targets, report) {
                Some((olst, rest)) => {
                    out.extend_from_slice(&SPRM_S_OLST_ANM.to_le_bytes());
                    out.push(u8::try_from(olst.len()).unwrap_or(u8::MAX));
                    out.extend_from_slice(&olst);
                    if !rest.is_empty() {
                        out.extend_from_slice(&SPRM_S_WORD6_OLST_TEXT.to_le_bytes());
                        out.push(u8::try_from(rest.len() * 2).unwrap_or(u8::MAX));
                        for unit in rest {
                            out.extend_from_slice(&unit.to_le_bytes());
                        }
                    }
                },
                None => report.record(Defect::AutoNumbering, location),
            },
            Lowering::Consumed => {},
            Lowering::Unmapped => report.record_once(Defect::UnmappedSprm, sprm.opcode),
        }
    }
    out
}

/// The Word 97 `sprmSOlstAnm` opcode.
const SPRM_S_OLST_ANM: u16 = 0xD202;
/// The size of an autonumbering level description (`ANLV`).
const ANLV_SIZE: usize = 16;
/// The size of a Word 6 `ANLD`: an `ANLV`, four flag bytes and 32 bytes of
/// text.
const WORD6_ANLD_SIZE: usize = ANLV_SIZE + 4 + 32;
/// The size of a Word 6 `OLST`: nine `ANLV`s, four flag bytes and 64 bytes
/// of text.
const WORD6_OLST_SIZE: usize = 9 * ANLV_SIZE + 4 + 64;
/// The characters of text a Word 97 `OLST` holds (`rgxch`).
const WORD97_OLST_TEXT: usize = 32;
/// The characters of text a Word 6 `OLST` holds (`rgch`).
const WORD6_OLST_TEXT: usize = 64;
/// The largest indent an `ANLV` may give, in twips.
const MAX_ANLV_TWIPS: i16 = 31_680;

/// Bring an `ANLV` within the ranges the Word 97 reader accepts, the way
/// Word 6 readers read it: a color index above 16 is automatic color, and
/// an indent or spacing beyond 22 inches is clamped. Returns whether
/// anything changed.
fn clamp_anlv(anlv: &mut [u8]) -> bool {
    let mut changed = false;
    if anlv[5] >> 3 > 16 {
        anlv[5] &= 0x07;
        changed = true;
    }
    let indent = i16::from_le_bytes([anlv[12], anlv[13]]);
    let clamped = indent.clamp(-MAX_ANLV_TWIPS, MAX_ANLV_TWIPS);
    if clamped != indent {
        anlv[12..14].copy_from_slice(&clamped.to_le_bytes());
        changed = true;
    }
    let space = u16::from_le_bytes([anlv[14], anlv[15]]);
    if space > MAX_ANLV_TWIPS as u16 {
        anlv[14..16].copy_from_slice(&(MAX_ANLV_TWIPS as u16).to_le_bytes());
        changed = true;
    }
    if crate::parts::numbering::NumberFormat::try_from(anlv[0]).is_err() {
        // An undefined number format reads as decimal, as LibreOffice's
        // Word 6 reader shows it.
        anlv[0] = 0;
        changed = true;
    }
    changed
}

/// A Word 6 `sprmPAnld` operand as an 84-byte Word 97 `ANLD`: the `ANLV`
/// within range, the three flag bytes read as Booleans (any nonzero value
/// is true, as Word 6 readers test them), the spare byte cleared and the
/// 8-bit text widened to UTF-16. Text longer than the 32 characters an
/// `ANLD` holds is dropped, as LibreOffice drops it. `None` when the
/// operand is shorter than an `ANLD`.
fn anld(operand: &[u8], targets: &impl Targets, report: &mut Report) -> Option<Vec<u8>> {
    let stored = operand.get(..WORD6_ANLD_SIZE)?;
    let mut descriptor = stored[..ANLV_SIZE + 4].to_vec();
    let mut changed = clamp_anlv(&mut descriptor[..ANLV_SIZE]);
    for flag in &mut descriptor[ANLV_SIZE..ANLV_SIZE + 3] {
        if *flag > 1 {
            *flag = 1;
            changed = true;
        }
    }
    if descriptor[ANLV_SIZE + 3] != 0 {
        descriptor[ANLV_SIZE + 3] = 0;
        changed = true;
    }
    let length = usize::from(descriptor[1]) + usize::from(descriptor[2]);
    let text = if length > 32 {
        descriptor[1] = 0;
        descriptor[2] = 0;
        changed = true;
        Vec::new()
    } else {
        let font = u16::from_le_bytes([descriptor[6], descriptor[7]]);
        targets.numbering_text(font, &stored[ANLV_SIZE + 4..ANLV_SIZE + 4 + length])
    };
    for index in 0..32 {
        let unit = text.get(index).copied().unwrap_or(0);
        descriptor.extend_from_slice(&unit.to_le_bytes());
    }
    if changed {
        report.record_once(Defect::AutoNumbering, 12);
    }
    Some(descriptor)
}

/// A Word 6 `sprmSOlstAnm` operand as a 212-byte Word 97 `OLST` and the
/// text that does not fit it: each `ANLV` within range, `fRestartHdr` read
/// as a Boolean and the 8-bit text widened to UTF-16. A Word 97 `OLST`
/// holds 32 characters; a Word 6 one up to 64, whose rest is returned for
/// [`SPRM_S_WORD6_OLST_TEXT`]. A level whose text lies outside the `OLST`
/// keeps its number without text. `None` when the operand is shorter than
/// an `OLST`.
fn outline_numbering(
    operand: &[u8],
    targets: &impl Targets,
    report: &mut Report,
) -> Option<(Vec<u8>, Vec<u16>)> {
    let stored = operand.get(..WORD6_OLST_SIZE)?;
    let text_start = 9 * ANLV_SIZE + 4;
    let mut olst = stored[..text_start].to_vec();
    let mut changed = false;
    let mut units = Vec::with_capacity(WORD6_OLST_TEXT);
    let mut offset = 0usize;
    for level in 0..9 {
        let anlv = &mut olst[level * ANLV_SIZE..(level + 1) * ANLV_SIZE];
        changed |= clamp_anlv(anlv);
        let length = usize::from(anlv[1]) + usize::from(anlv[2]);
        let font = u16::from_le_bytes([anlv[6], anlv[7]]);
        let text = stored
            .get(text_start + offset..text_start + offset + length)
            .map(|bytes| targets.numbering_text(font, bytes));
        offset += length;
        match text {
            Some(text) => units.extend(text),
            None => {
                if length > 0 {
                    anlv[1] = 0;
                    anlv[2] = 0;
                    changed = true;
                }
            },
        }
    }
    let restart = &mut olst[9 * ANLV_SIZE];
    if *restart > 1 {
        *restart = 1;
        changed = true;
    }
    olst[9 * ANLV_SIZE + 1..text_start].fill(0);
    for index in 0..WORD97_OLST_TEXT {
        let unit = units.get(index).copied().unwrap_or(0);
        olst.extend_from_slice(&unit.to_le_bytes());
    }
    if changed {
        report.record_once(Defect::AutoNumbering, 133);
    }
    let rest = units.get(WORD97_OLST_TEXT..).unwrap_or_default().to_vec();
    Some((olst, rest))
}

fn put(out: &mut Vec<u8>, op: u16, operand: &[u8]) {
    out.extend_from_slice(&op.to_le_bytes());
    out.extend_from_slice(operand);
}

fn word(operand: &[u8]) -> Option<u16> {
    match *operand {
        [low, high, ..] => Some(u16::from_le_bytes([low, high])),
        _ => None,
    }
}

fn dword(operand: &[u8]) -> Option<u32> {
    match *operand {
        [a, b, c, d, ..] => Some(u32::from_le_bytes([a, b, c, d])),
        _ => None,
    }
}

/// A `sprmPChgTabsPapx` operand ([MS-DOC] 2.9.200 `PChgTabsPapxOperand`),
/// or with `closes` a `sprmPChgTabs` operand (2.9.198 `PChgTabsOperand`,
/// whose deletions carry a close range each), with the deleted and added
/// positions in ascending order and each listed once, as Word 97 requires.
/// Word 6 writes them in the order they were set; a tab stop is identified
/// by its position, so a repeated position keeps its last definition. The
/// flag says whether anything moved.
fn tab_changes(operand: &[u8], closes: bool) -> Option<(Vec<u8>, bool)> {
    let deleted = usize::from(*operand.first()?);
    let del_width = if closes { 4 } else { 2 };
    let del_end = 1 + deleted * del_width;
    let added = usize::from(*operand.get(del_end)?);
    let add_start = del_end + 1;
    let tbd_start = add_start + added * 2;
    if operand.len() < tbd_start + added {
        return None;
    }
    let word = |at: usize| [operand[at], operand[at + 1]];
    let mut deletions: Vec<(i16, [u8; 2])> = (0..deleted)
        .map(|index| {
            let position = i16::from_le_bytes(word(1 + index * 2));
            let close = if closes {
                word(1 + deleted * 2 + index * 2)
            } else {
                [0, 0]
            };
            (position, close)
        })
        .collect();
    let mut additions: Vec<(i16, u8)> = (0..added)
        .map(|index| {
            (
                i16::from_le_bytes(word(add_start + index * 2)),
                operand[tbd_start + index],
            )
        })
        .collect();
    let original = (deletions.clone(), additions.clone());
    deletions.sort_by_key(|tab| tab.0);
    deletions.dedup_by_key(|tab| tab.0);
    // A stable sort keeps a repeated position's definitions in order, so
    // reversing before the dedup keeps the last one.
    additions.sort_by_key(|tab| tab.0);
    additions.reverse();
    additions.dedup_by_key(|tab| tab.0);
    additions.reverse();
    let reordered = original != (deletions.clone(), additions.clone());
    let mut out = Vec::with_capacity(operand.len());
    out.push(u8::try_from(deletions.len()).ok()?);
    for (position, _) in &deletions {
        out.extend_from_slice(&position.to_le_bytes());
    }
    if closes {
        for (_, close) in &deletions {
            out.extend_from_slice(close);
        }
    }
    out.push(u8::try_from(additions.len()).ok()?);
    for (position, _) in &additions {
        out.extend_from_slice(&position.to_le_bytes());
    }
    out.extend(additions.iter().map(|tab| tab.1));
    Some((out, reordered))
}

/// Whether a Word 6 opcode is a table property (`sprmTJc` through the
/// last table opcode).
pub(super) const fn is_table_opcode(opcode: u8) -> bool {
    opcode >= 182
}

/// A Word 6 `BRC` widened to a [MS-DOC] 2.9.21 `Brc80`, the way
/// LibreOffice's `WW8_BRC(const WW8_BRCVer6&)` converts it: a line width of
/// 6 or 7 names the dotted or dashed style, and widths in 0.75 pt units
/// become eighths of a point.
pub(super) fn border(brc: u16) -> [u8; 4] {
    match brc {
        0 => return [0; 4],
        // The nil border, which leaves the inherited border in place, is
        // the Word 97 nil Brc80.
        0xFFFF => return [0xFF; 4],
        _ => {},
    }
    let [low, high] = brc.to_le_bytes();
    let mut width = low & 0x07;
    let mut kind = (low & 0x18) >> 3;
    let shadow = low & 0x20 != 0;
    let colour = ((low & 0xC0) >> 6) | ((high & 0x07) << 2);
    let space = high >> 3;
    if width > 5 {
        kind = width;
        width = 1;
    } else if kind == 2 {
        // Word 6's "thick" type has no Brc80 counterpart; it is a single
        // line twice as wide.
        kind = 1;
        width *= 2;
    }
    [
        width * 6,
        kind,
        colour,
        (space & 0x1F) | if shadow { 0x20 } else { 0 },
    ]
}

/// A Word 2 `BRC10` widened to a `Brc80`: two line widths make a double
/// border, one a single border.
fn legacy_border(brc: u16) -> [u8; 4] {
    let second = (brc & 0x0007) as u8;
    let between = ((brc >> 3) & 0x0007) as u8;
    let first = ((brc >> 6) & 0x0007) as u8;
    let space = ((brc >> 9) & 0x001F) as u8;
    let shadow = brc & 0x4000 != 0;
    let kind = if second != 0 || between != 0 {
        3
    } else if first != 0 {
        1
    } else {
        0
    };
    if kind == 0 {
        return [0; 4];
    }
    [
        first.max(1) * 6,
        kind,
        0,
        space | if shadow { 0x20 } else { 0 },
    ]
}

/// [MS-DOC] 2.9.318 `TDefTableOperand.NumberOfColumns` is at most 63.
const MAX_TABLE_CELLS: usize = 63;

/// Lower a Word 6 `sprmTDefTable` operand: the cell count and boundaries
/// stay, each 10-byte Word 6 `TC` becomes a 20-byte [MS-DOC] 2.9.304 `TC80`.
fn table_definition(out: &mut Vec<u8>, operand: &[u8], location: u32, report: &mut Report) {
    let Some(&cells) = operand.first() else {
        report.record(Defect::TruncatedSprm, location);
        return;
    };
    let cells = usize::from(cells);
    if cells > MAX_TABLE_CELLS {
        report.record(Defect::Table, location);
        return;
    }
    let boundaries_end = 1 + 2 * (cells + 1);
    let Some(boundaries) = operand.get(..boundaries_end) else {
        report.record(Defect::TruncatedSprm, location);
        return;
    };
    let stored = (operand.len() - boundaries_end) / 10;
    let mut data = Vec::with_capacity(boundaries_end + cells * 20);
    data.push(boundaries[0]);
    let mut previous = i16::MIN;
    let mut raised = false;
    for pair in boundaries[1..].chunks_exact(2) {
        let mut boundary = i16::from_le_bytes([pair[0], pair[1]]);
        if boundary < previous {
            boundary = previous;
            raised = true;
        }
        previous = boundary;
        data.extend_from_slice(&boundary.to_le_bytes());
    }
    if raised {
        report.record(Defect::TableBoundary, location);
    }
    for index in 0..cells.min(stored) {
        let tc = &operand[boundaries_end + index * 10..boundaries_end + index * 10 + 10];
        // Word 6 sets bit 0 on the first cell of a merged range and bit 1 on
        // the cells merged into it; TC80.horzMerge is 2 and 1 respectively.
        let flags: u16 = if tc[0] & 0x01 != 0 {
            2
        } else if tc[0] & 0x02 != 0 {
            1
        } else {
            0
        };
        data.extend_from_slice(&flags.to_le_bytes());
        data.extend_from_slice(&0u16.to_le_bytes());
        for side in tc[2..].chunks_exact(2) {
            data.extend_from_slice(&border(u16::from_le_bytes([side[0], side[1]])));
        }
    }
    // Word 6 may store fewer cell descriptors than cells; the missing cells
    // have default properties, written out so the Word 97 table is complete.
    for _ in stored.min(cells)..cells {
        data.extend_from_slice(&[0; 20]);
    }
    let Ok(cb) = u16::try_from(data.len() + 1) else {
        report.record(Defect::TruncatedSprm, location);
        return;
    };
    out.extend_from_slice(&0xD608u16.to_le_bytes());
    out.extend_from_slice(&cb.to_le_bytes());
    out.extend_from_slice(&data);
}
