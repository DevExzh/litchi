//! Direct section layout in SEPX records.
use super::{Change, Edit, Error, MarkChange, Refusal, Result, grpprl_without, invalid};
use crate::parts::numbering::NumberFormat;
use crate::parts::pap::{Border, BorderStyle};
use crate::section::{
    BreakKind, FootnotePosition, LineNumberRestart, NoteNumberRestart, TextFlow,
    VerticalJustification, borders,
};
use crate::sprm::{Grpprl, SprmRef};
use crate::sprm_operations::{
    SPRM_S_C_COLUMNS, SPRM_S_DXA_COL_SPACING, SPRM_S_DXA_COL_WIDTH, SPRM_S_F_BIDI,
    SPRM_S_F_EVENLY_SPACED, SPRM_S_L_BETWEEN,
};
use litchi_core::Position;

mod batch;
mod breaks;
mod notes;
pub(crate) use batch::SectionChanges;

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
    /// `sprmSCcolumns`: the column count (1 through 44).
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
    /// First number for continuously numbered footnotes.
    FootnoteStart(u16),
    /// First number for continuously numbered endnotes.
    EndnoteStart(u16),
    /// Collect endnotes at the document end instead of each section end.
    EndnotesAtDocumentEnd(bool),
    /// Text grid mode of the section.
    GridMode(crate::section::PageGridMode),
    /// Text grid line pitch, in twips.
    GridLinePitch(u16),
    /// Difference from normal character pitch, in 1/4096-point units.
    GridCharSpace(i32),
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

// The largest operand we emit is a length-prefixed Brc. Keeping the
// bytes beside the opcode avoids a separate allocation per setting.
type Operand = [u8; 9];

#[inline(never)]
fn push(encoded: &mut Vec<(u16, Operand)>, opcode: u16, bytes: &[u8]) {
    let mut data = [0; 9];
    data[..bytes.len()].copy_from_slice(bytes);
    encoded.push((opcode, data));
}

fn payload(opcode: u16, data: &Operand) -> &[u8] {
    // [MS-DOC] 2.2.5 spra. Only the page borders use a variable
    // operand here and each contains one length byte and eight Brc bytes.
    let size = [1, 1, 2, 4, 2, 2, 9, 3][usize::from(opcode >> 13)];
    &data[..size]
}

impl SectionValue {
    /// Largest interoperable page restart for a Word 97–2003 section.
    /// [MS-DOC] 2.6.4 specifies a 16-bit sprmSPgnStart97 operand and
    /// recommends values through 32766. The later 32-bit sprmSPgnStart
    /// alone is insufficient for readers that use the Word 97 operand.
    pub const MAX_PAGE_START: u32 = 32_766;

    /// Append the SEPX properties required by this assignment.
    fn encode(self, encoded: &mut Vec<(u16, Operand)>) -> Result<()> {
        let (opcode, scalar): (u16, u16) = match self {
            Self::Break(kind) => (
                SPRM_S_BKC,
                match kind {
                    BreakKind::Continuous => 0,
                    BreakKind::NewColumn => 1,
                    BreakKind::NewPage => 2,
                    BreakKind::EvenPage => 3,
                    BreakKind::OddPage => 4,
                },
            ),
            Self::PageWidth(value) => (SPRM_S_XA_PAGE, value),
            Self::PageHeight(value) => (SPRM_S_YA_PAGE, value),
            Self::Landscape(value) => (SPRM_S_B_ORIENTATION, if value { 2 } else { 1 }),
            Self::MarginTop(value) | Self::MarginBottom(value) if value.unsigned_abs() > 31_665 => {
                return Err(Error::Refused(Refusal::InvalidProperty));
            },
            Self::MarginTop(value) => (SPRM_S_DYA_TOP, value.cast_unsigned()),
            Self::MarginBottom(value) => (SPRM_S_DYA_BOTTOM, value.cast_unsigned()),
            Self::MarginLeft(value) => (SPRM_S_DXA_LEFT, value),
            Self::MarginRight(value) => (SPRM_S_DXA_RIGHT, value),
            Self::HeaderDistance(value) => (SPRM_S_DYA_HDR_TOP, value),
            Self::FooterDistance(value) => (SPRM_S_DYA_HDR_BOTTOM, value),
            Self::Gutter(value) => (SPRM_S_DZA_GUTTER, value),
            Self::Columns(value) => {
                if !(1..=44).contains(&value) {
                    return Err(Error::Refused(Refusal::InvalidProperty));
                }
                (SPRM_S_CCOLUMNS, value - 1)
            },
            Self::ColumnSpace(value) => {
                if value > 31_680 {
                    return Err(Error::Refused(Refusal::InvalidProperty));
                }
                (SPRM_S_DXA_COLUMNS, value)
            },
            Self::ColumnSeparator(value) => (SPRM_S_L_BETWEEN, u16::from(value)),
            Self::RightToLeft(value) => (SPRM_S_F_BIDI, u16::from(value)),
            Self::RightToLeftGutter(value) => (SPRM_S_F_RTL_GUTTER, u16::from(value)),
            Self::PageNumberFormat(format) => (SPRM_S_NFC_PGN, format as u16),
            Self::PageNumberStart(start) => {
                match start {
                    // Word 97 readers use the two-byte operand.
                    Some(value @ 0..=Self::MAX_PAGE_START) => {
                        push(encoded, SPRM_S_PGN_START97, &value.to_le_bytes()[..2])
                    },
                    Some(_) => return Err(Error::Refused(Refusal::InvalidProperty)),
                    None => {},
                }
                (SPRM_S_F_PGN_RESTART, u16::from(start.is_some()))
            },
            // [MS-DOC] 2.6.4. sprmSFProtected stores the exemption, so its
            // polarity is the inverse of the formProt setting.
            Self::FormProtection(on) => (0x3006, u16::from(!on)),
            Self::FirstTray(n) => (0x5007, n),
            Self::OtherTray(n) => (0x5008, n),
            Self::LineRestart(mode) => (0x3013, mode as u16),
            Self::LineInterval(n) if n <= 100 => (0x5015, n),
            Self::LineDistance(n) if n <= 31680 => (0x9016, n),
            Self::TextFlow(flow) => (0x5033, flow as u16),
            Self::FootnoteFormat(fmt) => (0x5040, fmt as u16),
            Self::EndnoteFormat(fmt) => (0x5042, fmt as u16),
            Self::FootnoteRestart(mode) => (0x303c, mode as u16),
            Self::EndnoteRestart(mode) if mode != NoteNumberRestart::EachPage => {
                (0x303e, mode as u16)
            },
            Self::FootnotePosition(pos) => (0x303b, 1 + pos as u16),
            Self::GridMode(mode) => (0x5032, mode as u16),
            Self::GridLinePitch(n @ 1..=31680) => (0x9031, n),
            Self::GridCharSpace(n @ -670925..=6488064) => {
                push(encoded, 0x7030, &n.to_le_bytes());
                return Ok(());
            },
            Self::GridLinePitch(_) | Self::GridCharSpace(_) => {
                return Err(Error::Refused(Refusal::InvalidProperty));
            },
            Self::FootnoteStart(start @ 0..=16383) => (0x503f, start),
            Self::EndnoteStart(start @ 0..=16383) => (0x5041, start),
            // The DOP chooses the scope. Cancel any local suppression when
            // the caller explicitly asks to place notes at this section end.
            Self::EndnotesAtDocumentEnd(true) => return Ok(()),
            Self::EndnotesAtDocumentEnd(false) => (0x3012, 1),
            Self::BorderPlacement(apply, depth, offset) => (
                0x522f,
                apply as u16 | (depth as u16) << 3 | (offset as u16) << 5,
            ),
            Self::PageBorder(side @ 0..=3, line) => {
                let side = u16::from(side);
                // Brc80 cannot encode outset or inset ([MS-DOC] 2.9.17).
                // Word substitutes the corresponding compound line.
                let mut fallback = line;
                let style = match line.style {
                    BorderStyle::Outset => {
                        fallback.style = BorderStyle::ThickThinLargeGap;
                        Some(0x1a)
                    },
                    BorderStyle::Inset => {
                        fallback.style = BorderStyle::ThinThickLargeGap;
                        Some(0x1b)
                    },
                    _ => None,
                };
                let mut pair = Vec::new();
                super::paragraph::decoration::border_pair(
                    &mut pair,
                    0x702b + side,
                    0xd234 + side,
                    fallback,
                )?;
                if let Some(style) = style {
                    pair[14] = style;
                }
                push(encoded, 0x702b + side, &pair[2..6]);
                push(encoded, 0xd234 + side, &pair[8..]);
                return Ok(());
            },
            Self::FootnoteStart(_)
            | Self::EndnoteStart(_)
            | Self::LineInterval(_)
            | Self::LineDistance(_)
            | Self::PageBorder(..)
            | Self::EndnoteRestart(_) => return Err(Error::Refused(Refusal::InvalidProperty)),
            Self::TitlePage(value) => (SPRM_S_F_TITLE_PAGE, u16::from(value)),
            Self::VerticalAlignment(value) => (
                SPRM_S_VJC,
                match value {
                    VerticalJustification::Top => 0,
                    VerticalJustification::Center => 1,
                    VerticalJustification::Justified => 2,
                    VerticalJustification::Bottom => 3,
                },
            ),
        };
        push(encoded, opcode, &scalar.to_le_bytes());
        Ok(())
    }
}

fn document_values(
    dop: &[u8],
    pointers: usize,
    values: crate::package::edit::DocumentSettings,
) -> Result<Option<Vec<u8>>> {
    use crate::section::LayoutField as F;
    let mut updated = dop.to_vec();
    if values.default_tab_stop.is_some_and(|n| n > i16::MAX as u16) {
        return Err(Error::Refused(Refusal::InvalidProperty));
    }
    if values.char_spacing_control.is_some_and(|n| n > 2) {
        return Err(Error::Refused(Refusal::InvalidProperty));
    }
    for (field, value) in [
        (F::FacingPages, values.facing_pages.map(u16::from)),
        (F::AutoHyphenation, values.auto_hyphenation.map(u16::from)),
        (F::MirrorMargins, values.mirror_margins.map(u16::from)),
        (F::TabStop, values.default_tab_stop),
        (F::TrackRevisions, values.track_revisions.map(u16::from)),
        (F::GutterAtTop, values.gutter_at_top.map(u16::from)),
        (
            F::BookFoldPrinting,
            values.book_fold_printing.map(u16::from),
        ),
        (F::EmbedFonts, values.embed_fonts.map(u16::from)),
        (
            F::EmbedSystemFonts,
            values.embed_system_fonts.map(u16::from),
        ),
        (F::SaveSubsetFonts, values.save_subset_fonts.map(u16::from)),
        (
            F::DisplayBackgroundShape,
            values.display_background_shape.map(u16::from),
        ),
        (
            F::RemovePersonalInformation,
            values.remove_personal_information.map(u16::from),
        ),
        (
            F::RemoveDateAndTime,
            values.remove_date_and_time.map(u16::from),
        ),
        (F::PrintFormsData, values.print_forms_data.map(u16::from)),
        (
            F::CharSpacingControl,
            values.char_spacing_control.map(u16::from),
        ),
    ] {
        if let Some(value) = value
            && (!field.available(dop.len(), pointers)
                // Word resets kana compression on open. Preserve an
                // existing operand but do not promise to enable it.
                || field==F::CharSpacingControl && value==2 && field.read(dop)!=Some(2)
                || field == F::BookFoldPrinting
                    && value == 0
                    && dop.get(548).is_some_and(|b| b & 0x80 != 0)
                || !field.write(&mut updated, value))
        {
            return Err(Error::Refused(Refusal::MissingLayoutField(field)));
        }
    }
    Ok((updated != dop).then_some(updated))
}

impl Edit {
    pub(crate) fn set_document_settings(
        &mut self,
        values: crate::package::edit::DocumentSettings,
    ) -> Result<()> {
        let dop = self.editor.dop_bytes().map_err(Error::Invalid)?;
        if let Some(updated) = document_values(
            dop,
            self.editor.dop_pointers().map_err(Error::Invalid)?,
            values,
        )? {
            self.ensure_operation_capacity()?;
            self.editor
                .set_section_layout(None, Some(&updated))
                .map_err(Error::Invalid)?;
            self.auxiliary_operations += 1;
            self.auxiliary_changed = true;
        }
        Ok(())
    }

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
        let origin = if self.editor.document_wide_notes().map_err(Error::Invalid)? {
            Origin::DocumentNotes
        } else {
            Origin::Existing
        };
        let after = encode_layout(before, values, origin)?;
        let dop = notes::update(&self.editor, sections.len(), before, values, None)?;
        if after.is_some() || dop.is_some() {
            self.ensure_operation_capacity()?;
            self.editor
                .set_section_layout(
                    after.as_deref().map(|bytes| (section.get(), bytes)),
                    dop.as_deref(),
                )
                .map_err(Error::Invalid)?;
            if let Some(after) = after {
                self.changes.push(Change::Mark(MarkChange::Section {
                    section,
                    before: before.clone(),
                    after,
                }));
            } else {
                self.auxiliary_operations += 1;
            }
            self.auxiliary_changed |= dop.is_some();
        }
        Ok(())
    }

    pub(crate) fn append_section(
        &mut self,
        values: &[SectionValue],
        at: Option<u32>,
    ) -> Result<Position> {
        use crate::tracked_revision::{RevisionEditor, Splices, StorySlot, StoryText};
        let added = if at.is_some() { 1 } else { 2 };
        self.ensure_replacement_capacity(added)?;
        self.ensure_operation_capacity()?;
        let sections = self.editor.sections().map_err(Error::Invalid)?;
        let (_, _, before) = sections
            .last()
            .ok_or(Error::Refused(Refusal::SectionNotFound))?;
        let origin = Origin::Inserted {
            document_notes: self.editor.document_wide_notes().map_err(Error::Invalid)?,
        };
        let after = encode_layout(before, values, origin)?;
        // With multiple sections a change to a document-wide note field
        // would also change the section after this one.
        notes::update(&self.editor, sections.len() + 1, before, values, None)?;
        let end = self.editor.main_story_cp_len();
        self.refuse_tracked(end.saturating_sub(1), end)?;
        let mut work = Splices::default();
        let (bounds, exists) = self.header_bounds(sections.len() + 1)?;
        if exists {
            // Keep the original stories on the preceding text. Empty slots
            // link the final section to those same headers and footers.
            RevisionEditor::put_story_bounds(&mut work, StorySlot::Header, bounds);
        }
        let mut candidate = self.editor.clone();
        let (end, text) = if let Some(cp) = at {
            if cp < sections[sections.len() - 1].0
                || cp >= end
                || self.editor.is_in_table_at_cp(cp).map_err(Error::Invalid)?
                || self
                    .editor
                    .is_inside_field(StorySlot::Main, cp)
                    .map_err(Error::Invalid)?
            {
                return Err(Error::Refused(Refusal::StructuralContent));
            }
            self.refuse_tracked(cp, cp + 1)?;
            (
                cp,
                StoryText::section_mark(&self.editor, cp).map_err(Error::Invalid)?,
            )
        } else {
            (end, StoryText::section_break().map_err(Error::Invalid)?)
        };
        candidate
            .splice_story(&mut work, StorySlot::Main, 0, (end, end), &text)
            .and_then(|()| candidate.split_final_section(end + 1, after.as_deref()))
            .map_err(Error::Invalid)?;
        self.adopt_stories(candidate, work, added)?;
        Ok(Position::new(sections.len() - 1))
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
        let after = encode_layout(before, values, Origin::Authored)?;
        let dop = notes::update(&self.editor, sections.len(), before, values, None)?;
        if after.is_none() && dop.is_none() {
            return Ok(false);
        }
        self.ensure_operation_capacity()?;
        self.editor
            .append_section_layout(
                after.as_deref().map(|bytes| (section.get(), bytes)),
                dop.as_deref(),
            )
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
            .set_section_layout(Some((section.get(), after)), None)
            .map_err(Error::Invalid)?;
        self.changes.push(Change::Mark(MarkChange::Section {
            section,
            before: before.clone(),
            after: after.to_vec(),
        }));
        Ok(())
    }
}

enum Origin {
    DocumentNotes,
    Existing,
    Authored,
    Inserted { document_notes: bool },
}

#[cfg(test)]
fn encoded_section_values(before: &[u8], values: &[SectionValue]) -> Result<Option<Vec<u8>>> {
    encode_layout(before, values, Origin::Existing)
}

// All comparisons use the effective (last) occurrence. Keep the
// variable-length record decoder shared across the different operands.
#[inline(never)]
fn last(stored: Grpprl<'_>, opcode: u16) -> Option<SprmRef<'_>> {
    stored.iter().filter(|s| s.opcode == opcode).last()
}

fn encode_layout(
    before: &[u8],
    values: &[SectionValue],
    origin: Origin,
) -> Result<Option<Vec<u8>>> {
    let stored = Grpprl::parse(before).map_err(|_framing| invalid("malformed SEPX"))?;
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
            if section_page_starts(stored) == (start, start) {
                continue;
            }
            replace_start = true;
        }
        let start = encoded.len();
        value.encode(&mut encoded)?;
        if let SectionValue::PageBorder(_, line) = value {
            // Word can choose a different Ico (even automatic) for the
            // same RGB. When the full line agrees, preserve that palette
            // entry while checking the fallback's width, style and spacing.
            let [legacy, current] = &mut encoded[start..] else {
                return Err(Error::Refused(Refusal::InvalidProperty));
            };
            let old = last(stored, legacy.0);
            let new = last(stored, current.0);
            // Brc has a length byte on disk, stripped by Grpprl.
            let matching = new
                .as_ref()
                .is_some_and(|r| r.operand_bytes() == &current.1[1..]);
            if matching
                && let Some(r) = &old
                && r.operand_bytes()[2] <= 16
            {
                legacy.1[2] = r.operand_bytes()[2];
            }
            if (old.is_some() || new.is_some() || line.style == BorderStyle::None)
                && old.is_none_or(|r| r.operand_bytes() == &legacy.1[..4])
                && (new.is_none() || matching)
            {
                encoded.truncate(start);
            }
        }
    }
    // Restart and distance apply only when the interval is nonzero.
    if values.iter().any(|v| {
        matches!(
            v,
            SectionValue::LineDistance(_) | SectionValue::LineRestart(_)
        )
    }) {
        if values
            .iter()
            .any(|v| matches!(v, SectionValue::LineInterval(0)))
        {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        if !encoded.iter().any(|(op, _)| *op == 0x5015)
            && last(stored, 0x5015)
                .and_then(|s| s.operand_word())
                .unwrap_or_default()
                == 0
        {
            push(&mut encoded, 0x5015, &1u16.to_le_bytes());
        }
    }
    if encoded.iter().any(|(op, b)| *op == 0x5032 && b[0] != 0)
        && !encoded.iter().any(|(op, _)| *op == 0x9031)
        && last(stored, 0x9031).is_none()
    {
        // An enabled grid must have a pitch ([MS-DOC] 2.6.4). Use the
        // Word template's 18 pt when no explicit line height exists.
        push(&mut encoded, 0x9031, &360u16.to_le_bytes());
    }
    // Omitted SEPX fields keep their Word defaults. Do this only after
    // resolving dependent settings such as line numbering.
    encoded.retain(|(op, data)| {
        let operand = payload(*op, data);
        // Only the DOP controls these values through Word 2000. Keep an
        // existing secondary copy in sync without introducing one.
        if matches!(
            origin,
            Origin::DocumentNotes
                | Origin::Inserted {
                    document_notes: true
                }
        ) && matches!(*op, 0x303b | 0x303c | 0x303e | 0x503f..=0x5042)
        {
            return last(stored, *op).is_some();
        }
        let default: u16 = match *op {
            SPRM_S_L_BETWEEN | SPRM_S_F_BIDI | SPRM_S_F_RTL_GUTTER | SPRM_S_NFC_PGN => 0,
            // The converter explicitly authors page geometry, including
            // values equal to the implicit defaults of an existing section.
            _ if matches!(origin, Origin::Authored) => return true,
            SPRM_S_VJC | 0x3013 | 0x5015 | 0x9016 | 0x5033 | 0x522f | 0x303c | 0x303e | 0x5040 => 0,
            SPRM_S_B_ORIENTATION | 0x3012 | 0x303b | 0x503f | 0x5041 => 1,
            SPRM_S_BKC | 0x5042 => 2,
            SPRM_S_XA_PAGE => 12240,
            SPRM_S_YA_PAGE => 15840,
            SPRM_S_DYA_TOP | SPRM_S_DYA_BOTTOM => 1440,
            // Word can use one-inch side margins when absent. Preserve an
            // explicit request for the reader's 1.25-inch default on insert.
            SPRM_S_DXA_LEFT | SPRM_S_DXA_RIGHT if matches!(origin, Origin::Inserted { .. }) => {
                return true;
            },
            SPRM_S_DXA_LEFT | SPRM_S_DXA_RIGHT => 1800,
            SPRM_S_DZA_GUTTER | 0x5032 => 0,
            0x7030 => {
                return operand.iter().any(|&b| b != 0) || last(stored, *op).is_some();
            },
            SPRM_S_DYA_HDR_TOP | SPRM_S_DYA_HDR_BOTTOM | SPRM_S_DXA_COLUMNS => 720,
            _ => return true,
        };
        operand != &default.to_le_bytes()[..operand.len()] || last(stored, *op).is_some()
    });
    let requested_columns = encoded
        .iter()
        .rev()
        .find(|(opcode, _)| *opcode == SPRM_S_C_COLUMNS)
        .map(|(_, bytes)| u16::from_le_bytes([bytes[0], bytes[1]]).saturating_add(1));
    let existing_columns = section_column_count(stored);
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
        push(&mut encoded, SPRM_S_F_EVENLY_SPACED, &[1]);
    }
    if !replace_start
        && !columns_changed
        && encoded.iter().all(|(opcode, operand)| {
            last(stored, *opcode).is_some_and(|s| s.operand_bytes() == payload(*opcode, operand))
        })
    {
        return Ok(None);
    }
    let mut after = grpprl_without(before, &opcodes)?;
    for (opcode, operand) in &encoded {
        after.extend_from_slice(&opcode.to_le_bytes());
        after.extend_from_slice(payload(*opcode, operand));
    }
    if after.len() > i16::MAX as usize {
        return Err(Error::Refused(Refusal::InvalidProperty));
    }
    if before == after {
        return Ok(None);
    }
    Ok(Some(after))
}

/// The active page restart, applying either width of the start operand in source order.
fn section_page_starts(stored: Grpprl<'_>) -> (Option<u32>, Option<u32>) {
    let mut short = 0;
    let mut restart = false;
    let mut start = 0;
    for sprm in stored.iter() {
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
    (restart.then_some(start), restart.then_some(short))
}

/// The effective column count in one stored SEPX, where an omitted
/// `sprmSCcolumns` means the one-column default.
fn section_column_count(stored: Grpprl<'_>) -> Option<u16> {
    last(stored, SPRM_S_C_COLUMNS)?
        .operand_word()
        .map(|n| n.saturating_add(1))
}

#[cfg(test)]
mod section_order_tests {
    use super::*;

    #[test]
    fn section_edits_refuse_saved_history_and_use_the_last_column_count() {
        let mut properties = vec![0x0b, 0x50, 1, 0, 0x0b, 0x50, 2, 0];
        assert_eq!(
            Grpprl::parse(&properties)
                .ok()
                .and_then(section_column_count),
            Some(3)
        );
        properties.extend_from_slice(&[0x39, 0x32, 1]);
        assert!(matches!(
            encoded_section_values(&properties, &[SectionValue::Columns(1)]),
            Err(Error::Refused(Refusal::TrackedText))
        ));
    }

    #[test]
    fn explicit_page_geometry_is_retained_during_authoring() -> Result<()> {
        let values = [
            SectionValue::PageWidth(12240),
            SectionValue::ColumnSeparator(false),
        ];
        assert!(encoded_section_values(&[], &values)?.is_none());
        assert_eq!(
            encode_layout(&[], &values, Origin::Authored)?,
            Some(vec![0x1f, 0xb0, 0xd0, 0x2f])
        );
        Ok(())
    }

    #[test]
    fn a_page_line_checks_both_generations_before_skipping() -> Result<()> {
        let line = SectionValue::PageBorder(
            0,
            Border {
                width: 8,
                style: BorderStyle::Single,
                color: Some((18, 52, 86)),
                spacing: 4,
                frame: false,
                shadow: true,
            },
        );
        let mut bytes =
            encoded_section_values(&[], &[line])?.ok_or_else(|| invalid("missing page border"))?;
        assert_eq!(bytes.len(), 17);
        assert!(encoded_section_values(&bytes, &[line])?.is_none());
        assert!(encoded_section_values(&bytes[6..], &[line])?.is_none());
        bytes[4] = 0;
        assert!(encoded_section_values(&bytes, &[line])?.is_none());
        let original = bytes.clone();
        bytes[2] = 16;
        assert_eq!(
            encoded_section_values(&bytes, &[line])?.as_ref(),
            Some(&original)
        );
        let mut unknown = vec![0x3a, 0x70, 1, 2, 3, 4];
        unknown.extend_from_slice(&bytes);
        let changed = encoded_section_values(&unknown, &[line])?
            .ok_or_else(|| invalid("missing page border repair"))?;
        assert_eq!(&changed[..6], &unknown[..6]);
        assert_eq!(&changed[6..], &original);
        Ok(())
    }

    #[test]
    fn a_section_cannot_exceed_the_signed_sepx_length() {
        let before = [0x3a, 0x70, 0, 0, 0, 0].repeat(5461);
        assert!(encoded_section_values(&before, &[SectionValue::FirstTray(2)]).is_err());
    }
}
