//! Direct section layout in SEPX records.
use super::{Change, Edit, Error, MarkChange, Refusal, Result, grpprl_without, invalid};
use crate::parts::numbering::NumberFormat;
use crate::parts::pap::Border;
use crate::section::{
    BreakKind, FootnotePosition, LineNumberRestart, NoteNumberRestart, TextFlow,
    VerticalJustification, borders,
};
use crate::sprm_operations::{
    SPRM_S_C_COLUMNS, SPRM_S_DXA_COL_SPACING, SPRM_S_DXA_COL_WIDTH, SPRM_S_F_BIDI,
    SPRM_S_F_EVENLY_SPACED, SPRM_S_L_BETWEEN,
};
use litchi_core::Position;

/// One section page-setup value set through `sprmS*` SEPX properties.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum SectionValue {
    /// `sprmSBkc`: how the section starts.
    Break(BreakKind),
    /// `sprmSXaPage`: page width in twips.
    PageWidth(u16),
    /// `sprmSYaPage`: page height in twips.
    PageHeight(u16),
    /// `sprmSBOrientation`: `true` for landscape.
    Landscape(bool),
    /// `sprmSDyaTop`: signed top margin in twips (negative is exact).
    MarginTop(i16),
    /// `sprmSDyaBottom`: signed bottom margin in twips.
    MarginBottom(i16),
    /// `sprmSDxaLeft`: left margin in twips.
    MarginLeft(u16),
    /// `sprmSDxaRight`: right margin in twips.
    MarginRight(u16),
    /// `sprmSDyaHdrTop`: header distance in twips.
    HeaderDistance(u16),
    /// `sprmSDyaHdrBottom`: footer distance in twips.
    FooterDistance(u16),
    /// `sprmSDzaGutter`: gutter width in twips.
    Gutter(u16),
    /// `sprmSCcolumns`: the column count (1 through 45).
    Columns(u16),
    /// `sprmSDxaColumns`: the space between even columns in twips.
    ColumnSpace(u16),
    /// Draw a vertical separator between section columns.
    ColumnSeparator(bool),
    /// Lay out the section from right to left.
    RightToLeft(bool),
    /// Place the binding gutter on the right.
    RightToLeftGutter(bool),
    /// Number format of the section's page numbers.
    PageNumberFormat(NumberFormat),
    /// Restart page numbering at this value, or continue from the preceding section.
    PageNumberStart(Option<u32>),
    /// `sprmSFTitlePage`: a distinct first-page header and footer.
    TitlePage(bool),
    /// `sprmSVjc`: vertical alignment of the page content.
    VerticalAlignment(VerticalJustification),
    /// A page border line in top, left, bottom and right order.
    PageBorder(u8, Border),
    /// Page border display, stacking and distance reference.
    BorderPlacement(borders::ApplyTo, borders::Depth, borders::Offset),
    /// How printed line numbers restart.
    LineRestart(LineNumberRestart),
    /// Lines between labels, or zero to turn off numbering.
    LineInterval(u16),
    /// Distance from text in twips. Zero selects automatic placement.
    LineDistance(u16),
    /// Printer paper source for the first page.
    FirstTray(u16),
    /// Printer paper source for subsequent pages.
    OtherTray(u16),
    /// Orientation and progression of section text.
    TextFlow(TextFlow),
    /// Apply document form protection to this section.
    FormProtection(bool),
    /// Footnote numbering format.
    FootnoteFormat(NumberFormat),
    /// Endnote numbering format.
    EndnoteFormat(NumberFormat),
    /// Footnote numbering restart.
    FootnoteRestart(NoteNumberRestart),
    /// Endnote numbering restart.
    EndnoteRestart(NoteNumberRestart),
    /// Placement of footnotes within a page.
    FootnotePosition(FootnotePosition),
}

const SPRM_S_NFC_PGN: u16 = 0x300E;
const SPRM_S_F_PGN_RESTART: u16 = 0x3011;
const SPRM_S_PGN_START97: u16 = 0x501C;
const SPRM_S_PGN_START: u16 = 0x7044;
const SPRM_S_F_RTL_GUTTER: u16 = 0x322A;
const SPRM_S_BKC: u16 = 0x3009;
const SPRM_S_F_TITLE_PAGE: u16 = 0x300A;
const SPRM_S_CCOLUMNS: u16 = 0x500B;
const SPRM_S_DXA_COLUMNS: u16 = 0x900C;
const SPRM_S_DYA_HDR_TOP: u16 = 0xB017;
const SPRM_S_DYA_HDR_BOTTOM: u16 = 0xB018;
const SPRM_S_VJC: u16 = 0x301A;
const SPRM_S_B_ORIENTATION: u16 = 0x301D;
const SPRM_S_XA_PAGE: u16 = 0xB01F;
const SPRM_S_YA_PAGE: u16 = 0xB020;
const SPRM_S_DXA_LEFT: u16 = 0xB021;
const SPRM_S_DXA_RIGHT: u16 = 0xB022;
const SPRM_S_DYA_TOP: u16 = 0x9023;
const SPRM_S_DYA_BOTTOM: u16 = 0x9024;
const SPRM_S_DZA_GUTTER: u16 = 0xB025;

impl SectionValue {
    /// Largest interoperable page restart for a Word 97–2003 section.
    /// [MS-DOC] 2.6.4 specifies a 16-bit sprmSPgnStart97 operand and
    /// recommends values through 32766. The later 32-bit sprmSPgnStart
    /// alone is insufficient for readers that use the Word 97 operand.
    pub const MAX_PAGE_START: u32 = 32_766;

    /// Append the SEPX properties required by this assignment.
    fn encode(self, encoded: &mut Vec<(u16, Vec<u8>)>) -> Result<()> {
        let word = |value: u16| value.to_le_bytes().to_vec();
        let property = match self {
            Self::Break(kind) => (
                SPRM_S_BKC,
                vec![match kind {
                    BreakKind::Continuous => 0,
                    BreakKind::NewColumn => 1,
                    BreakKind::NewPage => 2,
                    BreakKind::EvenPage => 3,
                    BreakKind::OddPage => 4,
                }],
            ),
            Self::PageWidth(value) => (SPRM_S_XA_PAGE, word(value)),
            Self::PageHeight(value) => (SPRM_S_YA_PAGE, word(value)),
            Self::Landscape(value) => (SPRM_S_B_ORIENTATION, vec![if value { 2 } else { 1 }]),
            Self::MarginTop(value) => (SPRM_S_DYA_TOP, value.to_le_bytes().to_vec()),
            Self::MarginBottom(value) => (SPRM_S_DYA_BOTTOM, value.to_le_bytes().to_vec()),
            Self::MarginLeft(value) => (SPRM_S_DXA_LEFT, word(value)),
            Self::MarginRight(value) => (SPRM_S_DXA_RIGHT, word(value)),
            Self::HeaderDistance(value) => (SPRM_S_DYA_HDR_TOP, word(value)),
            Self::FooterDistance(value) => (SPRM_S_DYA_HDR_BOTTOM, word(value)),
            Self::Gutter(value) => (SPRM_S_DZA_GUTTER, word(value)),
            Self::Columns(value) => {
                if !(1..=45).contains(&value) {
                    return Err(Error::Refused(Refusal::InvalidProperty));
                }
                (SPRM_S_CCOLUMNS, word(value - 1))
            },
            Self::ColumnSpace(value) => {
                if value > 31_680 {
                    return Err(Error::Refused(Refusal::InvalidProperty));
                }
                (SPRM_S_DXA_COLUMNS, word(value))
            },
            Self::ColumnSeparator(value) => (SPRM_S_L_BETWEEN, vec![u8::from(value)]),
            Self::RightToLeft(value) => (SPRM_S_F_BIDI, vec![u8::from(value)]),
            Self::RightToLeftGutter(value) => (SPRM_S_F_RTL_GUTTER, vec![u8::from(value)]),
            Self::PageNumberFormat(format) => (SPRM_S_NFC_PGN, vec![format as u8]),
            Self::PageNumberStart(start) => {
                match start {
                    // Word 97 readers use the two-byte operand.
                    Some(value @ 0..=Self::MAX_PAGE_START) => {
                        encoded.push((SPRM_S_PGN_START97, value.to_le_bytes()[..2].to_vec()))
                    },
                    Some(_) => return Err(Error::Refused(Refusal::InvalidProperty)),
                    None => {},
                }
                (SPRM_S_F_PGN_RESTART, vec![u8::from(start.is_some())])
            },
            // [MS-DOC] 2.6.4. sprmSFProtected stores the exemption, so its
            // polarity is the inverse of the formProt setting.
            Self::FormProtection(on) => (0x3006, vec![u8::from(!on)]),
            Self::FirstTray(n) => (0x5007, word(n)),
            Self::OtherTray(n) => (0x5008, word(n)),
            Self::LineRestart(mode) => (0x3013, vec![mode as u8]),
            Self::LineInterval(n) if n <= 100 => (0x5015, word(n)),
            Self::LineDistance(n) if n <= 31680 => (0x9016, word(n)),
            Self::TextFlow(flow) => (0x5033, word(flow as u16)),
            Self::FootnoteFormat(fmt) => (0x5040, word(fmt as u16)),
            Self::EndnoteFormat(fmt) => (0x5042, word(fmt as u16)),
            Self::FootnoteRestart(mode) => (0x303c, vec![mode as u8]),
            Self::EndnoteRestart(mode) if mode != NoteNumberRestart::EachPage => {
                (0x303e, vec![mode as u8])
            },
            Self::FootnotePosition(pos) => (0x303b, vec![1 + pos as u8]),
            Self::BorderPlacement(apply, depth, offset) => (
                0x522f,
                word(apply as u16 | (depth as u16) << 3 | (offset as u16) << 5),
            ),
            Self::PageBorder(side @ 0..=3, line) => {
                let side = u16::from(side);
                let mut pair = Vec::new();
                super::paragraph::decoration::border_pair(
                    &mut pair,
                    0x702b + side,
                    0xd234 + side,
                    line,
                )?;
                encoded.push((0x702b + side, pair[2..6].to_vec()));
                (0xd234 + side, pair[8..].to_vec())
            },
            Self::LineInterval(_)
            | Self::LineDistance(_)
            | Self::PageBorder(..)
            | Self::EndnoteRestart(_) => return Err(Error::Refused(Refusal::InvalidProperty)),
            Self::TitlePage(value) => (SPRM_S_F_TITLE_PAGE, vec![u8::from(value)]),
            Self::VerticalAlignment(value) => (
                SPRM_S_VJC,
                vec![match value {
                    VerticalJustification::Top => 0,
                    VerticalJustification::Center => 1,
                    VerticalJustification::Justified => 2,
                    VerticalJustification::Bottom => 3,
                }],
            ),
        };
        encoded.push(property);
        Ok(())
    }
}

impl Edit {
    /// Set section page-setup values on section `section` (in `PlcfSed`
    /// order), replacing the section's SPRMs for those properties.
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::SectionNotFound`] for a section past the last and
    /// [`Refusal::InvalidProperty`] for an out-of-range value.
    pub(crate) fn set_section_values(
        &mut self,
        section: Position,
        values: &[SectionValue],
    ) -> Result<()> {
        let sections = self.editor.sections().map_err(Error::Invalid)?;
        let (_, _, before) = sections
            .get(section.get())
            .ok_or(Error::Refused(Refusal::SectionNotFound))?;
        if let Some(after) = encoded_section_values(before, values)? {
            self.set_section_grpprl(section, &after)?;
        }
        Ok(())
    }

    pub(crate) fn stage_authored_section(
        &mut self,
        section: Position,
        values: &[SectionValue],
    ) -> Result<bool> {
        let sections = self.editor.sections().map_err(Error::Invalid)?;
        let (_, _, before) = sections
            .get(section.get())
            .ok_or(Error::Refused(Refusal::SectionNotFound))?;
        let Some(after) = encoded_section_values(before, values)? else {
            return Ok(false);
        };
        self.ensure_operation_capacity()?;
        self.editor
            .append_section_grpprl(section.get(), &after)
            .map_err(Error::Invalid)?;
        self.auxiliary_operations += 1;
        Ok(true)
    }

    pub(super) fn set_section_grpprl(&mut self, section: Position, after: &[u8]) -> Result<()> {
        let sections = self.editor.sections().map_err(Error::Invalid)?;
        let (_, _, before) = sections
            .get(section.get())
            .ok_or(Error::Refused(Refusal::SectionNotFound))?;
        if before.as_slice() == after {
            return Ok(());
        }
        self.ensure_operation_capacity()?;
        self.editor
            .set_section_grpprl(section.get(), after)
            .map_err(Error::Invalid)?;
        self.changes.push(Change::Mark(MarkChange::Section {
            section,
            before: before.clone(),
            after: after.to_vec(),
        }));
        Ok(())
    }
}

fn encoded_section_values(before: &[u8], values: &[SectionValue]) -> Result<Option<Vec<u8>>> {
    let stored =
        crate::sprm::Grpprl::parse(before).map_err(|_framing| invalid("malformed SEPX"))?;
    // Section revision history, including the individual column geometry,
    // has to be accepted or rejected before editing its current settings.
    if stored.iter().any(|s| {
        (s.opcode == 0x3239 && s.operand_byte() != Some(0))
            || (s.opcode == 0xd243 && s.operand_bytes().first() != Some(&0))
    }) {
        return Err(Error::Refused(Refusal::TrackedText));
    }
    // Choose the last occurrence of each setting before inspecting defaults
    // or comparing against the stored value. Page starts encode as a pair
    // of modifiers, so deduplicate the setting, not the encoded opcodes.
    let mut selected = Vec::new();
    for value in values.iter().rev() {
        if !selected.iter().any(|prior| match (prior, value) {
            (SectionValue::PageBorder(a, _), SectionValue::PageBorder(b, _)) => a == b,
            _ => std::mem::discriminant(prior) == std::mem::discriminant(value),
        }) {
            selected.push(*value);
        }
    }
    let mut encoded = Vec::with_capacity(selected.len());
    let mut replace_start = false;
    for value in selected.into_iter().rev() {
        if let SectionValue::PageNumberStart(start) = value {
            if start.is_some_and(|n| n > SectionValue::MAX_PAGE_START) {
                return Err(Error::Refused(Refusal::InvalidProperty));
            }
            if section_page_starts(before)? == (start, start) {
                continue;
            }
            replace_start = true;
        }
        value.encode(&mut encoded)?;
    }
    // Restart and distance apply only when the interval is nonzero.
    if values.iter().any(|v| {
        matches!(
            v,
            SectionValue::LineDistance(_) | SectionValue::LineRestart(_)
        )
    }) {
        if values.contains(&SectionValue::LineInterval(0)) {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        if !encoded.iter().any(|(op, _)| *op == 0x5015)
            && stored
                .iter()
                .filter(|s| s.opcode == 0x5015)
                .last()
                .and_then(|s| s.operand_word())
                .unwrap_or_default()
                == 0
        {
            encoded.push((0x5015, 1u16.to_le_bytes().to_vec()));
        }
    }
    // Omitted flags and the page-number format all have a zero default.
    // Keep the original representation when assigning that default.
    encoded.retain(|(op, operand)| {
        !matches!(
            *op,
            SPRM_S_L_BETWEEN
                | SPRM_S_F_BIDI
                | SPRM_S_F_RTL_GUTTER
                | SPRM_S_NFC_PGN
                | 0x3013
                | 0x5015
                | 0x9016
                | 0x5033
                | 0x522f
                | 0x303c
                | 0x303e
                | 0x5040
        ) || operand.iter().any(|&b| b != 0)
            || stored.iter().any(|sprm| sprm.opcode == *op)
    });
    let requested_columns = encoded
        .iter()
        .rev()
        .find(|(opcode, _)| *opcode == SPRM_S_C_COLUMNS)
        .and_then(|(_, operand)| {
            (operand.len() == 2)
                .then(|| u16::from_le_bytes([operand[0], operand[1]]).saturating_add(1))
        });
    let existing_columns = section_column_count(before)?;
    let columns_changed =
        requested_columns.is_some_and(|requested| requested != existing_columns.unwrap_or(1));
    let mut opcodes = encoded
        .iter()
        .map(|(opcode, _)| *opcode)
        .collect::<Vec<_>>();
    if replace_start {
        // The short and long operands set the same property. Remove both so
        // a producer's existing operand cannot override the new start.
        opcodes.extend([SPRM_S_PGN_START97, SPRM_S_PGN_START]);
    }
    if requested_columns.is_some() && !columns_changed {
        // Keep the producer's original column records, including an
        // implicit one-column default and unequal geometry. This makes a
        // semantic no-op byte-identical and avoids changing layout merely
        // because another section property is edited alongside it.
        encoded.retain(|(opcode, _)| *opcode != SPRM_S_C_COLUMNS);
        opcodes.retain(|opcode| *opcode != SPRM_S_C_COLUMNS);
    } else if columns_changed {
        // A count change selects the leaf's safe equal-width layout. Old
        // indexed unequal-width records would otherwise describe stale
        // columns after the new count is written.
        opcodes.extend([SPRM_S_DXA_COL_WIDTH, SPRM_S_DXA_COL_SPACING]);
        opcodes.push(SPRM_S_F_EVENLY_SPACED);
        encoded.push((SPRM_S_F_EVENLY_SPACED, vec![1]));
    }
    if !replace_start
        && !columns_changed
        && encoded.iter().all(|(opcode, operand)| {
            stored
                .iter()
                .filter(|s| s.opcode == *opcode)
                .last()
                .is_some_and(|s| s.operand_bytes() == operand.as_slice())
        })
    {
        return Ok(None);
    }
    let mut after = grpprl_without(before, &opcodes)?;
    for (opcode, operand) in &encoded {
        after.extend_from_slice(&opcode.to_le_bytes());
        after.extend_from_slice(operand);
    }
    if before == after {
        return Ok(None);
    }
    Ok(Some(after))
}

/// The active page restart, applying either width of the start operand in source order.
fn section_page_starts(grpprl: &[u8]) -> Result<(Option<u32>, Option<u32>)> {
    let mut short = 0;
    let mut restart = false;
    let mut start = 0;
    for sprm in crate::sprm::Grpprl::parse(grpprl)
        .map_err(|_framing| invalid("malformed SEPX"))?
        .iter()
    {
        match sprm.opcode {
            SPRM_S_F_PGN_RESTART => restart = sprm.operand_byte().is_some_and(|value| value != 0),
            SPRM_S_PGN_START97 => {
                short = u32::from(sprm.operand_word().unwrap_or_default());
                start = short;
            },
            SPRM_S_PGN_START => start = sprm.operand_dword().unwrap_or_default(),
            _ => {},
        }
    }
    Ok((restart.then_some(start), restart.then_some(short)))
}

/// The effective column count in one stored SEPX, where an omitted
/// `sprmSCcolumns` means the one-column default.
fn section_column_count(grpprl: &[u8]) -> Result<Option<u16>> {
    let count = crate::sprm::parse_sprms(grpprl)
        .map_err(|_error| invalid("malformed grpprl"))?
        .into_iter()
        .rev()
        .find(|sprm| sprm.opcode == SPRM_S_C_COLUMNS)
        .and_then(|sprm| sprm.operand_word())
        .map(|count_minus_one| count_minus_one.saturating_add(1));
    Ok(count)
}

#[cfg(test)]
mod section_order_tests {
    use super::*;

    #[test]
    fn section_edits_refuse_saved_history_and_use_the_last_column_count() {
        let mut properties = vec![0x0b, 0x50, 1, 0, 0x0b, 0x50, 2, 0];
        assert!(matches!(section_column_count(&properties), Ok(Some(3))));
        properties.extend_from_slice(&[0x39, 0x32, 1]);
        assert!(matches!(
            encoded_section_values(&properties, &[SectionValue::Columns(1)]),
            Err(Error::Refused(Refusal::TrackedText))
        ));
    }
}
