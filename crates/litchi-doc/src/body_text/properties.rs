//! Paragraph style and tab stops, `HYPERLINK` fields, standard bookmarks
//! and section page setup on the primary body transaction.
//!
//! Each operation resolves its target against the staged text, refuses
//! tracked or structurally ambiguous content, stages one revision-editor
//! primitive and records a reversible [`Change::Mark`]. Setting the value a
//! target already has is an exact no-op.

use litchi_core::Position;

use super::{
    Change, Edit, Error, Refusal, Result, SourceSpan, TextTarget, cp_overflow, source_paragraphs,
    text_revision_intersects,
};
use crate::package::Error as PackageError;
use crate::parts::numbering::NumberFormat;
use crate::parts::pap::{ParagraphProperties, TabAlignment, TabLeader, TabStop};
use crate::parts::styles::StyleKind;
use crate::section::{BreakKind, VerticalJustification};
use crate::sprm_operations::{
    SPRM_C_CV, SPRM_C_F_OBJ, SPRM_C_F_OLE2, SPRM_C_F_RMARK, SPRM_C_F_RMARK_DEL, SPRM_C_F_SPEC,
    SPRM_C_ICO, SPRM_C_ISTD, SPRM_C_KUL, SPRM_C_PIC_LOCATION, SPRM_P_CHG_TABS,
    SPRM_P_CHG_TABS_PAPX, SPRM_P_PROP_RMARK, SPRM_P_PROP_RMARK_CURRENT, SPRM_P_PROP_RMARK90,
    SPRM_S_C_COLUMNS, SPRM_S_DXA_COL_SPACING, SPRM_S_DXA_COL_WIDTH, SPRM_S_F_BIDI,
    SPRM_S_F_EVENLY_SPACED, SPRM_S_L_BETWEEN,
};
use crate::tracked_revision::BookmarkRange;

/// Which part of a field a [`TextTarget::Field`] addresses.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub enum FieldPart {
    /// The instruction between the field's begin and separator marks.
    Instruction,
    /// The cached result between the field's separator and end marks.
    Result,
}

impl FieldPart {
    pub(super) const fn wire_name(self) -> &'static str {
        match self {
            Self::Instruction => "instruction",
            Self::Result => "result",
        }
    }
}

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

/// `flt` of a `HYPERLINK` field (MS-DOC 2.9.90).
const FLT_HYPERLINK: u8 = 0x58;

impl SectionValue {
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
                    Some(value @ 0..=32_766) => {
                        encoded.push((SPRM_S_PGN_START97, value.to_le_bytes()[..2].to_vec()))
                    },
                    Some(value @ 32_767..=2_147_483_646) => {
                        encoded.push((SPRM_S_PGN_START, value.to_le_bytes().to_vec()))
                    },
                    Some(_) => return Err(Error::Refused(Refusal::InvalidProperty)),
                    None => {},
                }
                (SPRM_S_F_PGN_RESTART, vec![u8::from(start.is_some())])
            },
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

/// A `HYPERLINK` field to insert into a paragraph.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct HyperlinkInsert {
    /// The field instruction, `HYPERLINK "url"` and its switches.
    pub instruction: String,
    /// The displayed text.
    pub text: String,
}

/// A reversible style, tab, field, bookmark or section change, described for
/// history and three-way plans; patches still invert through their exact byte
/// snapshots.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(super) enum MarkChange {
    ParagraphStyle {
        position: Position,
        before: u16,
        after: u16,
    },
    ParagraphTabs {
        position: Position,
        before: Vec<TabStop>,
        after: Vec<TabStop>,
    },
    Field {
        start_cp: u32,
        /// The paragraph and UTF-16 offset of an inserted field, with its
        /// contents.
        inserted: Option<(Position, u32, HyperlinkInsert)>,
        removed: bool,
    },
    Bookmark {
        name: String,
        before: Option<(u32, u32)>,
        after: Option<(u32, u32)>,
    },
    Section {
        section: Position,
        before: Vec<u8>,
        after: Vec<u8>,
    },
    /// An equation object field that begins at `start_cp`.
    Equation {
        start_cp: u32,
        change: EquationChange,
    },
}

/// What happened to an equation object. The content of an update and of an
/// insertion is kept so that a plan can stage it again; the reverse of an
/// update or a removal cannot be staged from the description alone, as a
/// field's removal cannot.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(super) enum EquationChange {
    Inserted {
        position: Position,
        offset: u32,
        kind: crate::equation::EquationKind,
        content: Box<crate::equation::EquationContent>,
    },
    Updated {
        content: Box<crate::equation::EquationContent>,
    },
    Removed,
    /// The reverse of an update or a removal, whose content the description
    /// does not hold.
    Unrecorded {
        before_present: bool,
        after_present: bool,
    },
}

impl EquationChange {
    fn inverse(&self) -> Self {
        let (before_present, after_present) = self.presence();
        match self {
            Self::Inserted { .. } => Self::Removed,
            Self::Updated { .. } | Self::Removed | Self::Unrecorded { .. } => Self::Unrecorded {
                before_present: after_present,
                after_present: before_present,
            },
        }
    }

    /// Whether an equation object field is present (before, after).
    const fn presence(&self) -> (bool, bool) {
        match self {
            Self::Inserted { .. } => (false, true),
            Self::Updated { .. } => (true, true),
            Self::Removed => (true, false),
            Self::Unrecorded {
                before_present,
                after_present,
            } => (*before_present, *after_present),
        }
    }
}

impl MarkChange {
    pub(super) fn effect(&self) -> String {
        match self {
            Self::ParagraphStyle { position, .. } => {
                format!("story/main/paragraph:{}/style", position.get())
            },
            Self::ParagraphTabs { position, .. } => {
                format!("story/main/paragraph:{}/tabs", position.get())
            },
            Self::Field { .. } => "story/main/structure".to_string(),
            Self::Bookmark { name, .. } => format!("resource/bookmark:{name}"),
            Self::Section { section, .. } => format!("section:{}", section.get()),
            Self::Equation { .. } => "story/main/structure".to_string(),
        }
    }

    pub(super) fn inverse(&self) -> Self {
        match self {
            Self::ParagraphStyle {
                position,
                before,
                after,
            } => Self::ParagraphStyle {
                position: *position,
                before: *after,
                after: *before,
            },
            Self::ParagraphTabs {
                position,
                before,
                after,
            } => Self::ParagraphTabs {
                position: *position,
                before: after.clone(),
                after: before.clone(),
            },
            Self::Field {
                start_cp,
                inserted,
                removed,
            } => Self::Field {
                start_cp: *start_cp,
                inserted: inserted.clone(),
                removed: !*removed,
            },
            Self::Bookmark {
                name,
                before,
                after,
            } => Self::Bookmark {
                name: name.clone(),
                before: *after,
                after: *before,
            },
            Self::Section {
                section,
                before,
                after,
            } => Self::Section {
                section: *section,
                before: after.clone(),
                after: before.clone(),
            },
            Self::Equation { start_cp, change } => Self::Equation {
                start_cp: *start_cp,
                change: change.inverse(),
            },
        }
    }

    pub(super) fn as_ref(&self) -> super::ChangeRef<'_> {
        match self {
            Self::ParagraphStyle {
                position,
                before,
                after,
            } => super::ChangeRef::ParagraphStyle {
                position: *position,
                before: *before,
                after: *after,
            },
            Self::ParagraphTabs {
                position,
                before,
                after,
            } => super::ChangeRef::ParagraphTabs {
                position: *position,
                before,
                after,
            },
            Self::Field {
                start_cp, removed, ..
            } => super::ChangeRef::Field {
                start_cp: *start_cp,
                before_present: *removed,
                after_present: !*removed,
            },
            Self::Bookmark {
                name,
                before,
                after,
            } => super::ChangeRef::Bookmark {
                name,
                before: *before,
                after: *after,
            },
            Self::Section {
                section,
                before,
                after,
            } => super::ChangeRef::Section {
                section: *section,
                before,
                after,
            },
            Self::Equation { start_cp, change } => {
                let (before_present, after_present) = change.presence();
                super::ChangeRef::Equation {
                    start_cp: *start_cp,
                    before_present,
                    after_present,
                }
            },
        }
    }

    /// Stage this change's after state again (three-way plans).
    pub(super) fn apply_after(&self, edit: &mut Edit) -> Result<()> {
        match self {
            Self::ParagraphStyle {
                position, after, ..
            } => edit.set_paragraph_style(*position, *after),
            Self::ParagraphTabs {
                position, after, ..
            } => edit.set_paragraph_tabs(*position, after),
            Self::Field {
                start_cp,
                inserted,
                removed,
            } => match (removed, inserted) {
                (true, _) => edit.remove_field(*start_cp),
                (false, Some((paragraph, offset, link))) => {
                    edit.insert_hyperlink(*paragraph, *offset, link)
                },
                (false, None) => Err(Error::Refused(Refusal::FieldNotFound)),
            },
            Self::Bookmark { name, after, .. } => match after {
                Some((start, end)) => edit.add_bookmark_range(name, *start, *end),
                None => edit.remove_bookmark(name),
            },
            Self::Section { section, after, .. } => edit.set_section_grpprl(*section, after),
            Self::Equation { start_cp, change } => match change {
                EquationChange::Inserted {
                    position,
                    offset,
                    kind,
                    content,
                } => edit
                    .insert_equation(*position, *offset, *kind, content)
                    .map(|_storage_id| ()),
                EquationChange::Updated { content } => edit.set_equation(*start_cp, content),
                EquationChange::Removed => edit.remove_equation(*start_cp),
                EquationChange::Unrecorded { .. } => Err(Error::Refused(Refusal::EquationNotFound)),
            },
        }
    }
}

fn invalid(message: &str) -> Error {
    Error::Invalid(PackageError::Corrupted(message.to_string()))
}

/// The style index of a PAPX.
fn papx_style(grpprl: &[u8]) -> Result<u16> {
    grpprl
        .get(..2)
        .map(|bytes| u16::from_le_bytes([bytes[0], bytes[1]]))
        .ok_or_else(|| invalid("PAPX has no style index"))
}

/// The SPRMs of a PAPX body, its FKP padding byte allowed.
fn papx_body_sprms(body: &[u8]) -> Result<Vec<crate::sprm::Sprm>> {
    match crate::sprm::parse_sprms(body) {
        Ok(sprms) => Ok(sprms),
        Err(_) if body.last() == Some(&0) => crate::sprm::parse_sprms(&body[..body.len() - 1])
            .map_err(|_error| invalid("malformed PAPX")),
        Err(_) => Err(invalid("malformed PAPX")),
    }
}

/// The body of a PAPX without its FKP padding byte and without the SPRMs
/// named by `remove`.
fn papx_body_without(body: &[u8], remove: &[u16]) -> Result<Vec<u8>> {
    let mut output = Vec::with_capacity(body.len());
    for sprm in papx_body_sprms(body)? {
        if !remove.contains(&sprm.opcode) {
            output.extend_from_slice(&body[sprm.offset..sprm.offset + sprm.size]);
        }
    }
    Ok(output)
}

pub(super) fn grpprl_without(grpprl: &[u8], remove: &[u16]) -> Result<Vec<u8>> {
    let mut output = Vec::with_capacity(grpprl.len());
    for sprm in crate::sprm::parse_sprms(grpprl).map_err(|_error| invalid("malformed grpprl"))? {
        if !remove.contains(&sprm.opcode) {
            output.extend_from_slice(&grpprl[sprm.offset..sprm.offset + sprm.size]);
        }
    }
    Ok(output)
}

const PARAGRAPH_REVISIONS: [u16; 3] = [
    SPRM_P_PROP_RMARK,
    SPRM_P_PROP_RMARK90,
    SPRM_P_PROP_RMARK_CURRENT,
];

/// The TBD byte of a tab stop.
const fn tab_descriptor(stop: &TabStop) -> u8 {
    let alignment = match stop.alignment {
        TabAlignment::Left => 0,
        TabAlignment::Center => 1,
        TabAlignment::Right => 2,
        TabAlignment::Decimal => 3,
        TabAlignment::Bar => 4,
        TabAlignment::List => 6,
    };
    let leader = match stop.leader {
        TabLeader::None => 0,
        TabLeader::Dots => 1,
        TabLeader::Hyphens => 2,
        TabLeader::Underline => 3,
        TabLeader::Heavy => 4,
        TabLeader::MiddleDot => 5,
        TabLeader::DefaultLeader => 7,
    };
    alignment | (leader << 3)
}

impl Edit {
    /// Stage a property-table edit with exact byte-patch undo. The primary
    /// editor applies its signature and protection policy at publication.
    pub(crate) fn set_formatting(
        &mut self,
        package: &crate::Package,
        assignment: crate::formatting::Assignment,
    ) -> Result<()> {
        use crate::formatting::Assignment;
        let changed = match assignment {
            Assignment::ParagraphStyle(position, style) => {
                return self.set_paragraph_style(position, style);
            },
            Assignment::TableBorders(position, changes) => {
                let table = package
                    .document()
                    .body_table(position)
                    .map_err(Error::Invalid)?
                    .ok_or(Error::Refused(Refusal::TargetNotFound))?;
                self.set_row_borders(&table, changes)?
            },
            Assignment::Run(target, value) => self.set_run_formatting(target, value)?,
            Assignment::OutlineLevel(position, level) => self.set_outline_level(position, level)?,
        };
        if changed {
            self.auxiliary_operations += 1;
            self.auxiliary_changed = true;
        }
        Ok(())
    }

    fn set_run_formatting(
        &mut self,
        target: TextTarget,
        value: crate::formatting::RunValue,
    ) -> Result<bool> {
        use crate::formatting::RunValue;
        use crate::sprm_operations as op;

        if matches!(value, RunValue::Spacing(v) if !(-31_680..=31_680).contains(&v)) {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        let span = super::resolve_target(&self.editor, target)?;
        if span.start_cp == span.end_cp {
            return Err(Error::Refused(Refusal::EmptyParagraph));
        }
        if let Some(dependency) = super::drawing_dependency(&span.text) {
            return Err(Error::Refused(Refusal::DrawingDependency { dependency }));
        }
        if super::has_structural_content(&span.text) {
            return Err(Error::Refused(Refusal::StructuralContent));
        }
        if text_revision_intersects(&self.editor, span.start_cp, span.end_cp)? {
            return Err(Error::Refused(Refusal::TrackedText));
        }

        let (opcodes, operand): (&[u16], Vec<u8>) = match value {
            RunValue::Underline(v) => (&[SPRM_C_KUL], vec![v.wire_code()]),
            RunValue::Highlight(v) => (&[op::SPRM_C_ICO_HIGHLIGHT], vec![v.wire_code()]),
            RunValue::Spacing(v) => (&[op::SPRM_C_DXA_SPACE], v.to_le_bytes().to_vec()),
            RunValue::LatinLanguage(v) => (
                &[op::SPRM_C_RG_LID0, op::SPRM_C_RG_LID0_80, op::SPRM_C_LID],
                v.to_le_bytes().to_vec(),
            ),
            RunValue::EastAsianLanguage(v) => (
                &[op::SPRM_C_RG_LID1, op::SPRM_C_RG_LID1_80],
                v.to_le_bytes().to_vec(),
            ),
            // Older litchi writers used the same operation with an incorrect
            // special bit. Remove that spelling when writing the standard LID.
            RunValue::ComplexScriptLanguage(v) => (&[op::SPRM_C_LID_BI, 0x4A5F], v.to_le_bytes().to_vec()),
            RunValue::Hidden(v) => (&[op::SPRM_C_F_VANISH], vec![u8::from(v)]),
            RunValue::DoubleStrike(v) => (&[op::SPRM_C_F_D_STRIKE], vec![u8::from(v)]),
        };
        // Replace historical synonyms too. The first opcode is the one
        // emitted by the writer for a fresh Word 97 document.
        let mut direct = opcodes[0].to_le_bytes().to_vec();
        direct.extend_from_slice(&operand);
        let before = self
            .editor
            .uniform_character_sprms(span.start_cp, span.end_cp, opcodes)
            .map_err(Error::Invalid)?;
        if before.as_deref() == Some(direct.as_slice()) {
            return Ok(false);
        }
        self.ensure_operation_capacity()?;
        self.editor
            .set_character_sprms(span.start_cp, span.end_cp, opcodes, &direct)
            .map_err(Error::Invalid)?;
        Ok(true)
    }

    fn set_outline_level(&mut self, position: Position, level: u8) -> Result<bool> {
        use crate::sprm_operations::SPRM_P_OUT_LVL;
        if level > 9 {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        let (start, mark, grpprl) = self.untracked_paragraph(position)?;
        let istd = papx_style(&grpprl)?;
        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        let mut direct = papx_body_without(&grpprl[2..], &[])?;
        let effective = ParagraphProperties::cascade_styles(
            Some(istd),
            &direct,
            &sheet,
            &mut crate::ToleranceReport::default(),
        )
        .map_err(Error::Invalid)?;
        // Heading 1 through Heading 9 ignore sprmPOutLvl ([MS-DOC] 2.6.2).
        if let Some(heading @ 1..=9) = effective.style_index {
            if u16::from(level) + 1 == heading {
                return Ok(false);
            }
            return Err(Error::Refused(Refusal::FormattingDependency));
        }
        if effective.outline_level.unwrap_or(9) == level {
            return Ok(false);
        }
        direct = papx_body_without(&direct, &[SPRM_P_OUT_LVL])?;
        let mut after = istd.to_le_bytes().to_vec();
        after.extend_from_slice(&direct);
        after.extend_from_slice(&SPRM_P_OUT_LVL.to_le_bytes());
        after.push(level);
        self.ensure_operation_capacity()?;
        self.editor
            .set_paragraph_grpprl(start, mark, after)
            .map_err(Error::Invalid)?;
        Ok(true)
    }

    fn set_row_borders(
        &mut self,
        table: &crate::Table,
        changes: crate::writer::tap::TableBorders,
    ) -> Result<bool> {
        use crate::sprm_operations::{
            SPRM_P_HUGE_PAPX, SPRM_T_PROP_RMARK, SPRM_T_TABLE_BORDERS, SPRM_T_WALL,
        };
        use crate::writer::tap::{TableBorders, row_border_operands};
        const BORDERS80: u16 = 0xd605;
        let mut edits = Vec::new();
        for row in table.rows().map_err(Error::Invalid)? {
            let range = row
                .cp_range()
                .ok_or(Error::Refused(Refusal::StructuralContent))?;
            let end = range.end();
            let mark = end
                .checked_sub(1)
                .filter(|cp| *cp >= range.start())
                .ok_or(Error::Refused(Refusal::StructuralContent))?;
            if row.formatting_revision().is_some()
                || row.properties_preserved_for_revision()
                || text_revision_intersects(&self.editor, mark, end)?
            {
                return Err(Error::Refused(Refusal::TrackedText));
            }
            let before = self.editor.paragraph_grpprl(mark).map_err(Error::Invalid)?;
            let mut after = before
                .get(..2)
                .ok_or_else(|| invalid("row PAPX has no style index"))?
                .to_vec();
            let body = &before[2..];
            let sprms = papx_body_sprms(body)?;
            if sprms.iter().any(|s| {
                s.opcode == SPRM_P_HUGE_PAPX
                    || s.opcode == SPRM_T_PROP_RMARK
                    || s.opcode == SPRM_T_WALL
                    || PARAGRAPH_REVISIONS.contains(&s.opcode)
            }) {
                return Err(Error::Refused(Refusal::FormattingDependency));
            }
            let mut sides = TableBorders::of(
                row.properties()
                    .ok_or(Error::Refused(Refusal::StructuralContent))?,
            )
            .sides();
            // The base table supplies inherited sides. A preceding assignment
            // on the same staged edit can have changed the direct row defaults.
            if let Some(last) = sprms
                .iter()
                .rev()
                .find(|s| matches!(s.opcode, BORDERS80 | SPRM_T_TABLE_BORDERS))
            {
                let arena = bumpalo::Bump::new();
                let mut tolerance = crate::ToleranceReport::default();
                let direct = crate::parts::tap_parser::TapParser::new(&arena)
                    .parse_tap_with_report(
                        &body[last.offset..last.offset + last.size],
                        &mut tolerance,
                    )
                    .map_err(Error::Invalid)?;
                if !tolerance.is_clean() {
                    return Err(Error::Refused(Refusal::FormattingDependency));
                }
                sides = TableBorders::of(&direct).sides();
            }
            let previous = sides;
            let mask = changes.sides();
            for (slot, requested) in sides.iter_mut().zip(mask) {
                if let Some(border) = requested {
                    if border.spacing > 31
                        || (border.border_type != crate::parts::tap::BorderType::None
                            && !(2..=96).contains(&border.width))
                    {
                        return Err(Error::Refused(Refusal::InvalidProperty));
                    }
                    *slot = (border.border_type != crate::parts::tap::BorderType::None)
                        .then_some(border);
                }
            }
            if sides == previous {
                continue;
            }
            let (old, full) = row_border_operands(sides)
                .map_err(|_invalid| Error::Refused(Refusal::InvalidProperty))?;
            let mut last_border = None;
            for sprm in &sprms {
                let bytes = &body[sprm.offset..sprm.offset + sprm.size];
                let (width, encoded): (usize, &[u8]) = match sprm.opcode {
                    BORDERS80 => (4, &old),
                    SPRM_T_TABLE_BORDERS => (8, &full),
                    _ => {
                        after.extend_from_slice(bytes);
                        continue;
                    },
                };
                if bytes.len() != 3 + 6 * width {
                    return Err(invalid("incorrect DOC row border operand length"));
                }
                after.extend_from_slice(&bytes[..3]);
                for ((request, existing), new) in mask
                    .iter()
                    .zip(bytes[3..].chunks_exact(width))
                    .zip(encoded.chunks_exact(width))
                {
                    after.extend_from_slice(if request.is_some() { new } else { existing });
                }
                last_border = Some(sprm.opcode);
            }
            if last_border.is_none() {
                after.extend_from_slice(&BORDERS80.to_le_bytes());
                after.push(24);
                after.extend_from_slice(&old);
            }
            if last_border != Some(SPRM_T_TABLE_BORDERS) {
                after.extend_from_slice(&SPRM_T_TABLE_BORDERS.to_le_bytes());
                after.push(48);
                after.extend_from_slice(&full);
            }
            edits.push((mark, after));
        }
        if edits.is_empty() {
            return Ok(false);
        }
        self.ensure_operation_capacity()?;
        self.editor
            .set_row_end_grpprls(edits)
            .map_err(Error::Invalid)?;
        Ok(true)
    }

    /// The ordinary main-story paragraph at `position`, and the PAPX of its
    /// mark, refusing tracked paragraph marks and tracked paragraph
    /// formatting.
    fn untracked_paragraph(&self, position: Position) -> Result<(u32, u32, Vec<u8>)> {
        let paragraphs = source_paragraphs(&self.editor)?;
        let paragraph = paragraphs
            .get(position.get())
            .ok_or(Error::Refused(Refusal::ParagraphNotFound))?;
        let (start, mark) = (paragraph.start_cp, paragraph.end_cp);
        let after_mark = mark.checked_add(1).ok_or_else(cp_overflow)?;
        if text_revision_intersects(&self.editor, mark, after_mark)? {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        let grpprl = self.editor.paragraph_grpprl(mark).map_err(Error::Invalid)?;
        if papx_body_sprms(grpprl.get(2..).unwrap_or_default())?
            .iter()
            .any(|sprm| PARAGRAPH_REVISIONS.contains(&sprm.opcode))
        {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        Ok((start, mark, grpprl))
    }

    /// Apply paragraph style `istd` to the ordinary main-story paragraph at
    /// `position`, keeping its direct paragraph properties. The style must
    /// be a paragraph style of the document's stylesheet.
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::StyleNotFound`] for an empty or non-paragraph
    /// style slot, and a typed refusal for an absent, tracked or huge-PAPX
    /// paragraph.
    pub(crate) fn set_paragraph_style(&mut self, position: Position, istd: u16) -> Result<()> {
        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        if sheet
            .get(istd)
            .is_none_or(|style| style.kind != StyleKind::Paragraph)
        {
            return Err(Error::Refused(Refusal::StyleNotFound));
        }
        let (start, mark, grpprl) = self.untracked_paragraph(position)?;
        let before = papx_style(&grpprl)?;
        if before == istd {
            return Ok(());
        }
        self.ensure_operation_capacity()?;
        let mut after = grpprl;
        after[..2].copy_from_slice(&istd.to_le_bytes());
        self.editor
            .set_paragraph_grpprl(start, mark, after)
            .map_err(Error::Invalid)?;
        self.changes.push(Change::Mark(MarkChange::ParagraphStyle {
            position,
            before,
            after: istd,
        }));
        Ok(())
    }

    /// The effective tab stops of the paragraph at `position`: its style's
    /// stops changed by its own.
    pub(crate) fn paragraph_tabs(&self, position: Position) -> Result<Vec<TabStop>> {
        let (_, _, grpprl) = self.untracked_paragraph(position)?;
        self.effective_tabs(&grpprl)
    }

    fn effective_tabs(&self, grpprl: &[u8]) -> Result<Vec<TabStop>> {
        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        let (_, mut sprms, _) = sheet
            .resolve_paragraph_style_sprms(papx_style(grpprl)?)
            .map_err(Error::Invalid)?;
        sprms.extend_from_slice(&papx_body_without(
            grpprl.get(2..).unwrap_or_default(),
            &[],
        )?);
        Ok(ParagraphProperties::from_sprm(&sprms)
            .map_err(Error::Invalid)?
            .tab_stops)
    }

    /// Set the tab stops of the ordinary main-story paragraph at `position`
    /// to `stops`, through one `sprmPChgTabsPapx` that clears every stop the
    /// paragraph has and adds `stops`.
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::InvalidProperty`] for a position outside ±31680
    /// twips, duplicate positions or more than 64 stops, and a typed refusal
    /// for an absent or tracked paragraph or one whose direct properties use
    /// the style-only `sprmPChgTabs`.
    pub(crate) fn set_paragraph_tabs(
        &mut self,
        position: Position,
        stops: &[TabStop],
    ) -> Result<()> {
        let mut wanted = stops.to_vec();
        wanted.sort_by_key(|stop| stop.position);
        if wanted.len() > 64
            || wanted
                .windows(2)
                .any(|pair| pair[0].position == pair[1].position)
            || wanted
                .iter()
                .any(|stop| !(-31_680..=31_680).contains(&stop.position))
        {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        let (start, mark, grpprl) = self.untracked_paragraph(position)?;
        let body = grpprl.get(2..).unwrap_or_default();
        let sprms = papx_body_sprms(body)?;
        if sprms.iter().any(|sprm| sprm.opcode == SPRM_P_CHG_TABS) {
            return Err(Error::Refused(Refusal::FormattingDependency));
        }
        let before = self.effective_tabs(&grpprl)?;
        if before == wanted {
            return Ok(());
        }
        // Clear every stop the paragraph shows, and every stop its old
        // direct change deleted (the style may still define those).
        let mut deleted = before.iter().map(|stop| stop.position).collect::<Vec<_>>();
        for sprm in sprms
            .iter()
            .filter(|sprm| sprm.opcode == SPRM_P_CHG_TABS_PAPX)
        {
            let operand = &sprm.operand;
            let count = usize::from(*operand.first().unwrap_or(&0));
            for index in 0..count {
                let at = 1 + index * 2;
                if let Some(bytes) = operand.get(at..at + 2) {
                    deleted.push(i32::from(i16::from_le_bytes([bytes[0], bytes[1]])));
                }
            }
        }
        deleted.sort_unstable();
        deleted.dedup();
        if deleted.len() > 64 {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        let mut operand = Vec::new();
        operand.push(u8::try_from(deleted.len()).map_err(|_error| invalid("tab count overflow"))?);
        for position in &deleted {
            let position =
                i16::try_from(*position).map_err(|_error| invalid("tab position overflow"))?;
            operand.extend_from_slice(&position.to_le_bytes());
        }
        operand.push(u8::try_from(wanted.len()).map_err(|_error| invalid("tab count overflow"))?);
        for stop in &wanted {
            let position =
                i16::try_from(stop.position).map_err(|_error| invalid("tab position overflow"))?;
            operand.extend_from_slice(&position.to_le_bytes());
        }
        operand.extend(wanted.iter().map(tab_descriptor));
        let size = u8::try_from(operand.len())
            .map_err(|_error| Error::Refused(Refusal::InvalidProperty))?;
        let mut after = grpprl[..2].to_vec();
        after.extend_from_slice(&papx_body_without(body, &[SPRM_P_CHG_TABS_PAPX])?);
        if !(deleted.is_empty() && wanted.is_empty()) {
            after.extend_from_slice(&SPRM_P_CHG_TABS_PAPX.to_le_bytes());
            after.push(size);
            after.extend_from_slice(&operand);
        }
        self.ensure_operation_capacity()?;
        self.editor
            .set_paragraph_grpprl(start, mark, after)
            .map_err(Error::Invalid)?;
        self.changes.push(Change::Mark(MarkChange::ParagraphTabs {
            position,
            before,
            after: wanted,
        }));
        Ok(())
    }

    /// The main-story fields as (begin, separator, end) CPs, in begin order.
    pub(super) fn main_fields(&self) -> Result<Vec<(u32, Option<u32>, u32)>> {
        let mut fields = Vec::new();
        let mut stack: Vec<(u32, Option<u32>)> = Vec::new();
        for (cp, record) in self.editor.main_field_markers() {
            match record[0] & 0x1F {
                0x13 => stack.push((cp, None)),
                0x14 => {
                    if let Some(open) = stack.last_mut() {
                        open.1 = Some(cp);
                    }
                },
                0x15 => {
                    let Some((begin, separator)) = stack.pop() else {
                        return Err(Error::Refused(Refusal::ComplexField));
                    };
                    fields.push((begin, separator, cp));
                },
                _ => return Err(Error::Refused(Refusal::ComplexField)),
            }
        }
        if !stack.is_empty() {
            return Err(Error::Refused(Refusal::ComplexField));
        }
        fields.sort_unstable();
        Ok(fields)
    }

    /// Insert a `HYPERLINK` field into the ordinary main-story paragraph at
    /// `position`, before UTF-16 offset `offset` of its text. The field's
    /// marks carry `fSpec`; its result is underlined in the hyperlink
    /// colour (`#0563C1`) over the formatting of the text it is inserted
    /// before.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal when the paragraph is absent, the offset is
    /// past its text or inside another field, the text there is tracked, or
    /// the instruction or text holds structural characters.
    pub(crate) fn insert_hyperlink(
        &mut self,
        position: Position,
        offset: u32,
        link: &HyperlinkInsert,
    ) -> Result<()> {
        if super::has_structural_content(&link.instruction)
            || super::has_structural_content(&link.text)
        {
            return Err(Error::Refused(
                Refusal::ReplacementContainsStructuralContent,
            ));
        }
        if super::keyword_of(&link.instruction).as_deref() != Some("HYPERLINK") {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        let paragraphs = source_paragraphs(&self.editor)?;
        let paragraph = paragraphs
            .get(position.get())
            .ok_or(Error::Refused(Refusal::ParagraphNotFound))?;
        let length =
            u32::try_from(paragraph.text.encode_utf16().count()).map_err(|_error| cp_overflow())?;
        if offset > length {
            return Err(Error::Refused(Refusal::TargetNotFound));
        }
        let at = paragraph
            .start_cp
            .checked_add(offset)
            .ok_or_else(cp_overflow)?;
        if self
            .main_fields()?
            .iter()
            .any(|(begin, _, end)| *begin < at && at <= *end)
        {
            return Err(Error::Refused(Refusal::ComplexField));
        }
        let next = at.checked_add(1).ok_or_else(cp_overflow)?;
        if text_revision_intersects(&self.editor, at, next)? {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        self.length_change_admitted(at, at, 1)?;
        // The formatting of the text the link is inserted before, else of
        // the text before it; a producer whose CHPX leaves both uncovered
        // gets the style's formatting.
        let base = self
            .editor
            .character_grpprl_at(at)
            .or_else(|_error| match at.checked_sub(1) {
                Some(previous) => self.editor.character_grpprl_at(previous),
                None => Ok(Vec::new()),
            })
            .unwrap_or_default();
        let base = grpprl_without(
            &base,
            &[
                SPRM_C_F_SPEC,
                SPRM_C_F_OBJ,
                SPRM_C_F_OLE2,
                SPRM_C_PIC_LOCATION,
                SPRM_C_F_RMARK,
                SPRM_C_F_RMARK_DEL,
            ],
        )?;
        let mut special = base.clone();
        special.extend_from_slice(&SPRM_C_F_SPEC.to_le_bytes());
        special.push(1);
        let mut result = grpprl_without(&base, &[SPRM_C_KUL, SPRM_C_ICO, SPRM_C_CV, SPRM_C_ISTD])?;
        result.extend_from_slice(&SPRM_C_KUL.to_le_bytes());
        result.push(1);
        result.extend_from_slice(&SPRM_C_CV.to_le_bytes());
        result.extend_from_slice(&[0x05, 0x63, 0xC1, 0x00]);
        let units = |text: &str| text.encode_utf16().collect::<Vec<_>>();
        let instruction = units(&format!(" {} ", link.instruction.trim()));
        let text = units(&link.text);
        let total = 3 + instruction.len() + text.len();
        self.ensure_replacement_capacity(total)?;
        self.ensure_operation_capacity()?;
        let instruction_len = u32::try_from(instruction.len()).map_err(|_error| cp_overflow())?;
        let text_len = u32::try_from(text.len()).map_err(|_error| cp_overflow())?;
        let separator = at + 1 + instruction_len;
        let end = separator + 1 + text_len;
        let runs = vec![
            (vec![0x13], special.clone()),
            (instruction, base),
            (vec![0x14], special.clone()),
            (text, result),
            (vec![0x15], special),
        ];
        let runs = runs
            .into_iter()
            .filter(|(units, _)| !units.is_empty())
            .collect::<Vec<_>>();
        let fields = [
            (at, [0x13, FLT_HYPERLINK]),
            (separator, [0x14, 0x00]),
            (end, [0x15, 0x80]),
        ];
        self.editor
            .insert_runs_with_fields(at, &runs, &fields)
            .map_err(Error::Invalid)?;
        self.replacement_units = self.replacement_units.saturating_add(total);
        self.changes.push(Change::Mark(MarkChange::Field {
            start_cp: at,
            inserted: Some((position, offset, link.clone())),
            removed: false,
        }));
        Ok(())
    }

    /// Refuse a main-story length change that an unmodeled CP-indexed table
    /// or an ambiguous saved selection depends on, as text replacement does.
    pub(super) fn length_change_admitted(&self, start: u32, end: u32, added: usize) -> Result<()> {
        if let Some(&fib_index) = self.editor.unmodeled_length_dependencies().first() {
            return Err(Error::Refused(Refusal::PositionDependency { fib_index }));
        }
        self.prepare_saved_selection_length_change(start, end, added)
    }

    /// Remove the whole main-story field that begins at `start_cp`, with
    /// its instruction, its result and every field nested in it.
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::FieldNotFound`] when no field begins there, and a
    /// typed refusal when the field holds tracked text, a paragraph mark or
    /// another anchored range.
    pub(crate) fn remove_field(&mut self, start_cp: u32) -> Result<()> {
        let (_, _, end) = self
            .main_fields()?
            .into_iter()
            .find(|(begin, _, _)| *begin == start_cp)
            .ok_or(Error::Refused(Refusal::FieldNotFound))?;
        let after = end.checked_add(1).ok_or_else(cp_overflow)?;
        if text_revision_intersects(&self.editor, start_cp, after)? {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        self.length_change_admitted(start_cp, after, 0)?;
        self.ensure_operation_capacity()?;
        self.editor
            .delete_range_with_fields(start_cp, after)
            .map_err(|error| match error {
                PackageError::Corrupted(message)
                    if message.contains("anchored range") || message.contains("paragraph") =>
                {
                    Error::Refused(Refusal::AnchoredContent)
                },
                other => Error::Invalid(other),
            })?;
        self.changes.push(Change::Mark(MarkChange::Field {
            start_cp,
            inserted: None,
            removed: true,
        }));
        Ok(())
    }

    /// The standard bookmarks, as (name, start CP, end CP) in start order.
    pub(crate) fn bookmarks(&self) -> Result<Vec<(String, u32, u32)>> {
        Ok(self
            .editor
            .bookmark_ranges()
            .map_err(Error::Invalid)?
            .into_iter()
            .map(|bookmark| (bookmark.name, bookmark.start, bookmark.end))
            .collect())
    }

    /// Add a standard bookmark named `name` over the UTF-16 range
    /// `start..end` of the ordinary main-story paragraph at `position`.
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::BookmarkName`] for a name that is empty, longer
    /// than 39 UTF-16 units, holds characters other than letters, digits,
    /// `_`, `.` and `-`, or is already used (names compare ASCII
    /// case-insensitively, as Word compares them).
    pub(crate) fn add_bookmark(
        &mut self,
        name: &str,
        position: Position,
        start: u32,
        end: u32,
    ) -> Result<()> {
        let paragraphs = source_paragraphs(&self.editor)?;
        let paragraph = paragraphs
            .get(position.get())
            .ok_or(Error::Refused(Refusal::ParagraphNotFound))?;
        let length =
            u32::try_from(paragraph.text.encode_utf16().count()).map_err(|_error| cp_overflow())?;
        if start > end || end > length {
            return Err(Error::Refused(Refusal::TargetNotFound));
        }
        let start = paragraph
            .start_cp
            .checked_add(start)
            .ok_or_else(cp_overflow)?;
        let end = paragraph
            .start_cp
            .checked_add(end)
            .ok_or_else(cp_overflow)?;
        self.add_bookmark_range(name, start, end)
    }

    fn add_bookmark_range(&mut self, name: &str, start: u32, end: u32) -> Result<()> {
        let units = name.encode_utf16().count();
        if units == 0
            || units >= 40
            || !name.chars().all(|character| {
                character.is_alphanumeric() || matches!(character, '_' | '.' | '-')
            })
        {
            return Err(Error::Refused(Refusal::BookmarkName));
        }
        let mut bookmarks = self.editor.bookmark_ranges().map_err(Error::Invalid)?;
        if bookmarks
            .iter()
            .any(|bookmark| bookmark.name.eq_ignore_ascii_case(name))
        {
            return Err(Error::Refused(Refusal::BookmarkName));
        }
        self.ensure_operation_capacity()?;
        bookmarks.push(BookmarkRange {
            name: name.to_string(),
            start,
            end,
        });
        self.editor
            .set_bookmarks(&bookmarks)
            .map_err(Error::Invalid)?;
        self.changes.push(Change::Mark(MarkChange::Bookmark {
            name: name.to_string(),
            before: None,
            after: Some((start, end)),
        }));
        Ok(())
    }

    /// Rename the standard bookmark named exactly `from` to `to`, keeping
    /// its range.
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::BookmarkNotFound`] when no bookmark is named
    /// `from`, and [`Refusal::BookmarkName`] for an invalid or used `to`.
    pub(crate) fn rename_bookmark(&mut self, from: &str, to: &str) -> Result<()> {
        if from == to {
            let exists = self
                .editor
                .bookmark_ranges()
                .map_err(Error::Invalid)?
                .iter()
                .any(|bookmark| bookmark.name == from);
            return if exists {
                Ok(())
            } else {
                Err(Error::Refused(Refusal::BookmarkNotFound))
            };
        }
        let bookmarks = self.editor.bookmark_ranges().map_err(Error::Invalid)?;
        let range = bookmarks
            .iter()
            .find(|bookmark| bookmark.name == from)
            .map(|bookmark| (bookmark.start, bookmark.end))
            .ok_or(Error::Refused(Refusal::BookmarkNotFound))?;
        // Both semantic operations must succeed before replacing this edit.
        // The addition can fail on the name, operation budget or publication
        // closure after removal has already rewritten the bookmark tables.
        let mut candidate = self.clone();
        candidate.remove_bookmark(from)?;
        candidate.add_bookmark_range(to, range.0, range.1)?;
        *self = candidate;
        Ok(())
    }

    /// Remove the standard bookmark named exactly `name`; the text it
    /// covered stays.
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::BookmarkNotFound`] when no bookmark has the name.
    pub(crate) fn remove_bookmark(&mut self, name: &str) -> Result<()> {
        let mut bookmarks = self.editor.bookmark_ranges().map_err(Error::Invalid)?;
        let index = bookmarks
            .iter()
            .position(|bookmark| bookmark.name == name)
            .ok_or(Error::Refused(Refusal::BookmarkNotFound))?;
        self.ensure_operation_capacity()?;
        let removed = bookmarks.remove(index);
        self.editor
            .set_bookmarks(&bookmarks)
            .map_err(Error::Invalid)?;
        self.changes.push(Change::Mark(MarkChange::Bookmark {
            name: removed.name,
            before: Some((removed.start, removed.end)),
            after: None,
        }));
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

    fn set_section_grpprl(&mut self, section: Position, after: &[u8]) -> Result<()> {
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
    let mut encoded = Vec::with_capacity(values.len());
    let mut replace_start = false;
    for &value in values {
        if let SectionValue::PageNumberStart(start) = value {
            if replace_start {
                encoded.retain(|(op, _)| {
                    !matches!(
                        *op,
                        SPRM_S_PGN_START | SPRM_S_PGN_START97 | SPRM_S_F_PGN_RESTART
                    )
                });
                replace_start = false;
            }
            if start == section_page_start(before)? {
                continue;
            }
            replace_start = true;
        }
        value.encode(&mut encoded)?;
    }
    // Omitted flags and the page-number format all have a zero default.
    // Keep the original representation when assigning that default.
    let stored =
        crate::sprm::Grpprl::parse(before).map_err(|_framing| invalid("malformed SEPX"))?;
    encoded.retain(|(op, operand)| {
        !matches!(
            *op,
            SPRM_S_L_BETWEEN | SPRM_S_F_BIDI | SPRM_S_F_RTL_GUTTER | SPRM_S_NFC_PGN
        ) || operand != &[0]
            || stored.iter().any(|sprm| sprm.opcode == *op)
    });
    let requested_columns = encoded
        .iter()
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
    let mut after = grpprl_without(before, &opcodes)?;
    for (opcode, operand) in &encoded {
        after.extend_from_slice(&opcode.to_le_bytes());
        after.extend_from_slice(operand);
    }
    // Equal properties with the same encoding are an exact no-op, even
    // when the stored order differs.
    if same_sprms(before, &after)? {
        return Ok(None);
    }
    Ok(Some(after))
}

/// The active page restart, applying either width of the start operand in source order.
fn section_page_start(grpprl: &[u8]) -> Result<Option<u32>> {
    let mut restart = false;
    let mut start = 0;
    for sprm in crate::sprm::Grpprl::parse(grpprl)
        .map_err(|_framing| invalid("malformed SEPX"))?
        .iter()
    {
        match sprm.opcode {
            SPRM_S_F_PGN_RESTART => restart = sprm.operand_byte().is_some_and(|value| value != 0),
            SPRM_S_PGN_START97 => start = u32::from(sprm.operand_word().unwrap_or_default()),
            SPRM_S_PGN_START => start = sprm.operand_dword().unwrap_or_default(),
            _ => {},
        }
    }
    Ok(restart.then_some(start))
}

/// The effective column count in one stored SEPX, where an omitted
/// `sprmSCcolumns` means the one-column default.
fn section_column_count(grpprl: &[u8]) -> Result<Option<u16>> {
    let count = crate::sprm::parse_sprms(grpprl)
        .map_err(|_error| invalid("malformed grpprl"))?
        .into_iter()
        .find(|sprm| sprm.opcode == SPRM_S_C_COLUMNS)
        .and_then(|sprm| sprm.operand_word())
        .map(|count_minus_one| count_minus_one.saturating_add(1));
    Ok(count)
}

/// Whether two grpprls hold the same SPRMs, in any order.
fn same_sprms(left: &[u8], right: &[u8]) -> Result<bool> {
    let collect = |grpprl: &[u8]| -> Result<Vec<Vec<u8>>> {
        let mut sprms = crate::sprm::parse_sprms(grpprl)
            .map_err(|_error| invalid("malformed grpprl"))?
            .into_iter()
            .map(|sprm| grpprl[sprm.offset..sprm.offset + sprm.size].to_vec())
            .collect::<Vec<_>>();
        sprms.sort();
        Ok(sprms)
    };
    Ok(collect(left)? == collect(right)?)
}

/// The span of one part of the main-story field beginning at `start_cp`.
pub(super) fn field_span(
    editor: &crate::tracked_revision::RevisionEditor,
    start_cp: u32,
    part: FieldPart,
) -> Result<SourceSpan> {
    let text = editor.main_story_text().map_err(Error::Invalid)?;
    let mut cp = 0u32;
    let mut found = None;
    // (begin CP, start byte) of each open field, the target's depth.
    let mut depth = 0usize;
    let mut target_depth = None;
    let mut separator = None;
    for (byte, character) in text.char_indices() {
        let width = if character.len_utf16() == 1 { 1 } else { 2 };
        match character {
            '\u{13}' => {
                if cp == start_cp {
                    target_depth = Some(depth);
                    found = Some(byte + character.len_utf8());
                }
                depth += 1;
            },
            '\u{14}' => {
                if target_depth == Some(depth.saturating_sub(1)) && separator.is_none() {
                    separator = Some((cp, byte));
                }
            },
            '\u{15}' => {
                depth = depth.saturating_sub(1);
                if target_depth == Some(depth) {
                    let instruction_start = found.ok_or(Error::Refused(Refusal::FieldNotFound))?;
                    let (span_start, span_end, start_byte, end_byte) = match (part, separator) {
                        (FieldPart::Instruction, Some((separator_cp, separator_byte))) => (
                            start_cp + 1,
                            separator_cp,
                            instruction_start,
                            separator_byte,
                        ),
                        (FieldPart::Instruction, None) => {
                            (start_cp + 1, cp, instruction_start, byte)
                        },
                        (FieldPart::Result, Some((separator_cp, separator_byte))) => {
                            (separator_cp + 1, cp, separator_byte + 1, byte)
                        },
                        (FieldPart::Result, None) => {
                            return Err(Error::Refused(Refusal::ComplexField));
                        },
                    };
                    let slice = text[start_byte..end_byte].to_string();
                    if slice.contains('\u{13}') {
                        return Err(Error::Refused(Refusal::ComplexField));
                    }
                    return Ok(SourceSpan {
                        target: TextTarget::Field {
                            start: start_cp,
                            part,
                        },
                        start_cp: span_start,
                        end_cp: span_end,
                        text: slice,
                    });
                }
            },
            _ => {},
        }
        cp = cp.checked_add(width).ok_or_else(cp_overflow)?;
    }
    Err(Error::Refused(Refusal::FieldNotFound))
}
