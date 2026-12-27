//! Direct paragraph layout in the PAPX of an ordinary main-story paragraph.

mod batch;
pub(super) mod decoration;
mod lists;
pub(crate) use batch::Layouts;

use super::{MarkChange, papx_body_sprms, papx_body_without, papx_style};
use crate::body_text::{Change, Edit, Error, Refusal, Result, cp_overflow};
use crate::parts::pap::{
    Border, Justification, LineSpacingType, ParagraphFlag, ParagraphProperties,
    PhysicalJustification, Shading, ShadingPattern, TabStop,
};
use crate::sprm_operations::{
    SPRM_P_DXA_LEFT, SPRM_P_DXA_LEFT_2000, SPRM_P_DXA_LEFT1, SPRM_P_DXA_LEFT1_2000,
    SPRM_P_DXA_RIGHT, SPRM_P_DXA_RIGHT_2000, SPRM_P_DYA_AFTER, SPRM_P_DYA_BEFORE, SPRM_P_F_KEEP,
    SPRM_P_F_KEEP_FOLLOW, SPRM_P_F_PAGE_BREAK_BEFORE, SPRM_P_HUGE_PAPX, SPRM_P_ISTD,
    SPRM_P_ISTD_PERMUTE, SPRM_P_JC, SPRM_P_JC_LOGICAL, SPRM_P_NEST, SPRM_P_NEST_2000,
    SPRM_P_TABLE_PROPS, SPRM_P_WALL,
};
use litchi_core::Position;

// A single-entry PAPX page needs two FCs, a BX and a count byte.
pub(in crate::body_text) const MAX_PAPX_BYTES: usize = 487;

/// A direct paragraph setting for [`crate::Edit::set_paragraph_values`].
/// Distances are whole twips (1/20 point), at most 31,680 in magnitude.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum ParagraphValue {
    /// One list assignment. An id selects an existing one-based LFO (zero
    /// clears numbering). A kind continues a compatible preceding list.
    /// A start creates an independent sequence. Levels are zero-based.
    List {
        id: Option<u16>,
        level: Option<u8>,
        bullet: Option<bool>,
        start: Option<u16>,
        /// Ignore layout copied from a neighbouring paragraph on insertion.
        adding: bool,
    },
    /// A Boolean paragraph setting, such as sprmPFWidowControl (0x2431).
    Flag(ParagraphFlag, bool),
    /// sprmPOutLvl (0x2640), levels 0 through 8 or 9 for body text.
    OutlineLevel(u8),
    /// Change the spacing rule, keeping the magnitude of the existing LSPD
    /// (default 240). The multiple-line types all select automatic spacing.
    LineRule(LineSpacingType),
    /// Line height in twips or 240ths of a line. An omitted rule keeps an
    /// existing minimum height rule and otherwise selects exact spacing.
    LineSpacing(u16, Option<LineSpacingType>),
    /// Space before the paragraph in hundredths of a line.
    SpaceBeforeLines(i16),
    /// Space after the paragraph in hundredths of a line.
    SpaceAfterLines(i16),
    /// Leading indent in hundredths of a character.
    LeftChars(i16),
    /// Trailing indent in hundredths of a character.
    RightChars(i16),
    /// First line indent in hundredths of a character, negative for hanging.
    FirstLineChars(i16),
    /// Vertical alignment of the characters on each line.
    TextAlignment(crate::parts::pap::FontAlignment),
    /// Which lines in a text box allow tight wrapping.
    TextboxTightWrap(crate::parts::pap::TextBoxTightWrap),
    /// Clear background shading with an explicit RGB fill.
    Fill([u8; 3]),
    /// Top, left, bottom, right, between or bar border (indices 0 through 5).
    Border(u8, Border),
    /// Replace both shading channels and the pattern.
    Shading(Shading),
    /// Update only the background of a shading pattern.
    Background(Option<(u8, u8, u8)>),
    /// Update only the foreground of a shading pattern.
    Foreground(Option<(u8, u8, u8)>),
    /// Update only the shading pattern.
    Pattern(ShadingPattern),
    /// One member of the replacement tab list. A single None clears the list.
    Tab(Option<TabStop>),
    /// Follow the vertical document grid.
    SnapToGrid(bool),
    /// Adjust the right indent to the document grid.
    AdjustRightIndent(bool),
    /// Logical alignment.
    Alignment(Justification),
    /// Space above the paragraph.
    SpaceBefore(u16),
    /// Space below the paragraph.
    SpaceAfter(u16),
    /// Left indent.
    LeftIndent(i16),
    /// Right indent.
    RightIndent(i16),
    /// First line relative to the remaining lines. Negative means hanging.
    FirstLineIndent(i16),
    /// Keep this paragraph with the following paragraph.
    KeepNext(bool),
    /// Keep this paragraph on one page.
    KeepLines(bool),
    /// Start the paragraph on a new page.
    PageBreakBefore(bool),
}

fn line_rule(rule: Option<LineSpacingType>, p: &ParagraphProperties) -> LineSpacingType {
    rule.unwrap_or(if p.line_spacing_type == LineSpacingType::AtLeast {
        LineSpacingType::AtLeast
    } else {
        LineSpacingType::Exactly
    })
}

impl ParagraphValue {
    pub(in crate::body_text) fn style_fragment(
        self,
        group: &[u8],
    ) -> Result<(&'static [u16], Vec<u8>)> {
        self.style_fragment_with_line(group, None)
    }
    pub(in crate::body_text) fn style_fragment_with_line(
        self,
        group: &[u8],
        height: Option<i16>,
    ) -> Result<(&'static [u16], Vec<u8>)> {
        let mut bytes = Vec::new();
        match self {
            Self::LineSpacing(n, None) => {
                let p = ParagraphProperties::from_sprm(group).map_err(Error::Invalid)?;
                return Self::LineSpacing(n, Some(line_rule(None, &p))).style_fragment(group);
            },
            Self::LineSpacing(..) | Self::SnapToGrid(_) => {},
            Self::Shading(shade) => {
                let ops = Self::Fill([0; 3]).opcodes();
                decoration::shading_pair(&mut bytes, ops[0], ops[1], shade);
                return Ok((ops, bytes));
            },
            _ if self.decoration() => return Err(Error::Refused(Refusal::InvalidProperty)),
            _ => {},
        }
        self.encode_physical(&mut bytes);
        let line = if height.is_some() {
            height
        } else if matches!(self, Self::LineRule(_)) {
            ParagraphProperties::from_sprm(group)
                .map_err(Error::Invalid)?
                .line_spacing
        } else {
            None
        };
        if line == Some(i16::MIN) {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        self.encode(&mut bytes, line)?;
        crate::parts::styles::validate_paragraph_style_sprms(&bytes, 0, false)
            .map_err(Error::Invalid)?;
        Ok((self.opcodes(), bytes))
    }

    pub(crate) fn decoration(&self) -> bool {
        self.compound()
            || matches!(
                self,
                Self::List { .. }
                    | Self::LineSpacing(..)
                    | Self::SpaceBeforeLines(_)
                    | Self::SpaceAfterLines(_)
                    | Self::LeftChars(_)
                    | Self::RightChars(_)
                    | Self::FirstLineChars(_)
                    | Self::TextAlignment(_)
                    | Self::TextboxTightWrap(_)
                    | Self::Border(..)
                    | Self::SnapToGrid(_)
                    | Self::AdjustRightIndent(_)
            )
    }

    // Word 97 physical and later logical variants describe the same
    // distances on non-mirrored left-to-right paragraphs ([MS-DOC] 2.6.2).
    pub(in crate::body_text) fn opcodes(self) -> &'static [u16] {
        match self {
            Self::List { .. } => &[
                crate::sprm_operations::SPRM_P_ILVL,
                crate::sprm_operations::SPRM_P_ILFO,
            ],
            Self::Flag(flag, _) => flag.opcodes(),
            Self::OutlineLevel(_) => &[crate::sprm_operations::SPRM_P_OUT_LVL],
            Self::Fill(_) => &[
                crate::sprm_operations::SPRM_P_SHD80,
                crate::sprm_operations::SPRM_P_SHD,
            ],
            Self::SnapToGrid(_) => &[crate::sprm_operations::SPRM_P_F_USE_PGSU_SETTINGS],
            Self::AdjustRightIndent(_) => &[crate::sprm_operations::SPRM_P_F_ADJUST_RIGHT],
            Self::Border(i, _) => decoration::BORDERS.get(usize::from(i)).map_or(&[], |b| b),
            Self::Shading(_)
            | Self::Pattern(_)
            | Self::Background(_)
            | Self::Foreground(_)
            | Self::Tab(_) => &[],
            Self::LineRule(_) | Self::LineSpacing(..) => &[crate::sprm_operations::SPRM_P_DYA_LINE],
            Self::SpaceBeforeLines(_) => {
                &[SPRM_P_DYA_BEFORE, crate::sprm_operations::SPRM_P_DYL_BEFORE]
            },
            Self::SpaceAfterLines(_) => {
                &[SPRM_P_DYA_AFTER, crate::sprm_operations::SPRM_P_DYL_AFTER]
            },
            Self::LeftChars(_) => &[crate::sprm_operations::SPRM_P_DXC_LEFT],
            Self::RightChars(_) => &[crate::sprm_operations::SPRM_P_DXC_RIGHT],
            Self::FirstLineChars(_) => &[crate::sprm_operations::SPRM_P_DXC_LEFT1],
            Self::TextAlignment(_) => &[crate::sprm_operations::SPRM_P_W_ALIGN_FONT],
            Self::TextboxTightWrap(_) => &[crate::sprm_operations::SPRM_P_TTWO],
            Self::Alignment(_) => &[SPRM_P_JC_LOGICAL, SPRM_P_JC],
            Self::SpaceBefore(_) => &[SPRM_P_DYA_BEFORE],
            Self::SpaceAfter(_) => &[SPRM_P_DYA_AFTER],
            Self::LeftIndent(_) => &[SPRM_P_DXA_LEFT_2000, SPRM_P_DXA_LEFT],
            Self::RightIndent(_) => &[SPRM_P_DXA_RIGHT_2000, SPRM_P_DXA_RIGHT],
            Self::FirstLineIndent(_) => &[SPRM_P_DXA_LEFT1_2000, SPRM_P_DXA_LEFT1],
            Self::KeepNext(_) => &[SPRM_P_F_KEEP_FOLLOW],
            Self::KeepLines(_) => &[SPRM_P_F_KEEP],
            Self::PageBreakBefore(_) => &[SPRM_P_F_PAGE_BREAK_BEFORE],
        }
    }

    // [MS-DOC] 2.6.2. Word 97 reads sprmPJc80 (0x2403) and the physical
    // indent operands (0x840F, 0x840E, 0x8411) before the logical variants.
    fn encode_physical(self, output: &mut Vec<u8>) {
        match self {
            Self::Alignment(value) => {
                if let Some(code) = PhysicalJustification::compatibility_code(value as u8) {
                    output.extend_from_slice(&SPRM_P_JC.to_le_bytes());
                    output.push(code);
                }
            },
            Self::LeftIndent(value) | Self::RightIndent(value) | Self::FirstLineIndent(value) => {
                output.extend_from_slice(&self.opcodes()[1].to_le_bytes());
                output.extend_from_slice(&value.to_le_bytes());
            },
            _ => {},
        }
    }

    fn encode(self, output: &mut Vec<u8>, line: Option<i16>) -> Result<()> {
        if let Self::Border(side, line) = self {
            return decoration::border(output, side, line);
        }
        if let Self::Fill(rgb) = self {
            crate::body_text::append_fill(output, self.opcodes(), rgb);
            return Ok(());
        }
        if let Self::LineSpacing(n, rule) = self {
            let Ok(height @ 1..=31_680) = i16::try_from(n) else {
                return Err(Error::Refused(Refusal::InvalidProperty));
            };
            return Self::LineRule(rule.unwrap_or(LineSpacingType::Exactly))
                .encode(output, Some(height));
        }
        output.extend_from_slice(&self.opcodes()[0].to_le_bytes());
        match self {
            Self::List {
                id: Some(id @ 0..=2046),
                level: Some(level @ 0..=8),
                ..
            } => {
                output.push(level);
                output.extend(crate::sprm_operations::SPRM_P_ILFO.to_le_bytes());
                output.extend(id.to_le_bytes());
            },
            Self::LineRule(rule) => {
                let magnitude = line.filter(|&height| height != 0).unwrap_or(240).abs();
                let (height, multiple) = match rule {
                    LineSpacingType::Exactly => (-magnitude, 0u16),
                    LineSpacingType::AtLeast => (magnitude, 0),
                    _ => (magnitude, 1),
                };
                output.extend_from_slice(&height.to_le_bytes());
                output.extend_from_slice(&multiple.to_le_bytes());
            },
            Self::SpaceBeforeLines(v @ -20..=31680) | Self::SpaceAfterLines(v @ -20..=31680) => {
                output.extend(Self::line_space_twips(v).to_le_bytes());
                output.extend(self.opcodes()[1].to_le_bytes());
                output.extend(v.to_le_bytes());
            },
            Self::LeftChars(v) | Self::RightChars(v) | Self::FirstLineChars(v) => {
                output.extend(v.to_le_bytes())
            },
            Self::TextAlignment(v) => output.extend((v as u16).to_le_bytes()),
            Self::TextboxTightWrap(v) => output.push(v as u8),
            Self::OutlineLevel(level) if level <= 9 => output.push(level),
            Self::Alignment(value) => output.push(value as u8),
            Self::SnapToGrid(value)
            | Self::AdjustRightIndent(value)
            | Self::Flag(_, value)
            | Self::KeepNext(value)
            | Self::KeepLines(value)
            | Self::PageBreakBefore(value) => output.push(u8::from(value)),
            Self::SpaceBefore(value) | Self::SpaceAfter(value) if value <= 31_680 => {
                output.extend_from_slice(&value.to_le_bytes())
            },
            Self::LeftIndent(value) | Self::RightIndent(value) | Self::FirstLineIndent(value)
                if value.unsigned_abs() <= 31_680 =>
            {
                output.extend_from_slice(&value.to_le_bytes())
            },
            _ => return Err(Error::Refused(Refusal::InvalidProperty)),
        }
        Ok(())
    }

    /// Word's fallback for space before or after a paragraph in hundredths
    /// of a line. A line is 240 twips. Round to the nearest stored twip.
    #[must_use]
    pub fn line_space_twips(lines: i16) -> u16 {
        u16::try_from(((i32::from(lines) * 12 + 2) / 5).min(31680)).unwrap_or(0)
    }

    /// Whether the resolved paragraph has this layout, without a competing
    /// control such as automatic spacing that would override the value.
    #[must_use]
    pub fn matches(self, properties: &ParagraphProperties) -> bool {
        self.holds(properties, &[]).unwrap_or(false)
    }

    /// Whether all the requested settings are stored together. A flag such
    /// as automatic spacing can coexist with its fallback distance when
    /// both are explicitly requested, including during dump replay.
    #[must_use]
    pub fn matches_all(values: &[Self], properties: &ParagraphProperties) -> bool {
        values
            .iter()
            .all(|v| v.holds(properties, values).unwrap_or(false))
    }

    fn holds(self, p: &ParagraphProperties, values: &[Self]) -> Result<bool> {
        let specified = |flag| {
            values
                .iter()
                .any(|v| matches!(v, Self::Flag(key, _) if *key == flag))
        };
        let logical = p.bi_directional || specified(ParagraphFlag::RightToLeft);
        let horizontal = !p.mirror_indents || specified(ParagraphFlag::MirrorIndents);
        let indent = horizontal
            && (p.list_format_override.unwrap_or(0) == 0
                || values.iter().any(|v| matches!(v, Self::List { .. })))
            && p.legacy_autonumbering.is_none();
        match self {
            Self::List { id, level, .. } => {
                let stored = p.list_format_override.unwrap_or(0);
                if id == Some(0) {
                    return Ok(matches!(stored, 0 | -2047));
                }
                Ok(!matches!(stored, 0 | -2047)
                    && id.is_none_or(|i| i == stored.unsigned_abs())
                    && level.is_none_or(|l| l == p.list_level.unwrap_or(0)))
            },
            Self::SnapToGrid(v) => Ok(p.use_page_setup_settings == Some(v)),
            Self::AdjustRightIndent(v) => Ok(p.adjust_right_indent == Some(v)),
            Self::Border(side, line) => Ok(decoration::border_matches(p, side, line)),
            Self::Shading(v) => Ok(p.shading.unwrap_or_default() == v),
            Self::Pattern(v) => Ok(p.shading.unwrap_or_default().pattern == v),
            Self::Foreground(v) => Ok(p.shading.unwrap_or_default().foreground_color == v),
            Self::Background(v) => Ok(p.shading.unwrap_or_default().background_color == v),
            Self::Tab(None) => Ok(p.tab_stops.is_empty()),
            Self::Tab(Some(stop)) => Ok(p.tab_stops.len()
                == values
                    .iter()
                    .filter(|v| matches!(v, Self::Tab(Some(_))))
                    .count()
                    .max(1)
                && p.tab_stops
                    .iter()
                    .any(|t| decoration::normalized(*t) == decoration::normalized(stop))),
            Self::Flag(flag, v) => Ok(flag.value(p) == v),
            Self::Fill([r, g, b]) => match p.shading {
                None => Ok(false),
                Some(shade) if shade.pattern == ShadingPattern::Auto => {
                    Ok(shade.background_color == Some((r, g, b)))
                },
                Some(_) => Err(Error::Refused(Refusal::ParagraphLayoutDependency)),
            },
            Self::LineSpacing(n, rule) => Ok(p.line_spacing.is_some_and(|v| v.unsigned_abs() == n)
                && Self::LineRule(line_rule(rule, p)).holds(p, values)?),
            Self::SpaceBeforeLines(v) => Ok(p.space_before_lines == Some(v)
                && p.space_before
                    .is_none_or(|n| n == Self::line_space_twips(v))),
            Self::SpaceAfterLines(v) => Ok(p.space_after_lines == Some(v)
                && p.space_after.is_none_or(|n| n == Self::line_space_twips(v))),
            Self::FirstLineChars(v) => Ok(p.indent_first_line_chars == Some(v)),
            Self::LeftChars(v) => Ok(p.indent_left_chars == Some(v)),
            Self::RightChars(v) => Ok(p.indent_right_chars == Some(v)),
            Self::TextAlignment(v) => Ok(p.font_align == Some(v)),
            Self::TextboxTightWrap(v) => Ok(p.text_box_tight_wrap == Some(v)),
            Self::LineRule(rule) => {
                let mode = |r| match r {
                    LineSpacingType::Exactly | LineSpacingType::AtLeast => r,
                    _ => LineSpacingType::Multiple,
                };
                Ok(p.line_spacing.is_some() && mode(p.line_spacing_type) == mode(rule))
            },
            // Heading styles 1 through 9 determine their own level ([MS-DOC] 2.6.2).
            Self::OutlineLevel(v)
                if !matches!(p.style_index, Some(1..=9))
                    || p.style_index == Some(u16::from(v) + 1) =>
            {
                Ok(p.outline_level == Some(v))
            },
            Self::Alignment(v) if horizontal => {
                Ok((!logical || p.logical_justification) && p.justification == v)
            },
            Self::LeftIndent(v) if indent && p.indent_left_chars.is_none() => {
                Ok((!logical || p.logical_left_indent) && p.indent_left == Some(i32::from(v)))
            },
            Self::RightIndent(v) if indent && p.indent_right_chars.is_none() => {
                Ok((!logical || p.logical_right_indent) && p.indent_right == Some(i32::from(v)))
            },
            Self::FirstLineIndent(v) if indent && p.indent_first_line_chars.is_none() => {
                Ok((!logical || p.logical_first_line_indent)
                    && p.indent_first_line == Some(i32::from(v)))
            },
            Self::SpaceBefore(v)
                if (!p.space_before_auto || specified(ParagraphFlag::SpaceBeforeAuto))
                    && p.space_before_lines.is_none()
                    && (!p.contextual_spacing || specified(ParagraphFlag::ContextualSpacing)) =>
            {
                Ok(p.space_before == Some(v))
            },
            Self::SpaceAfter(v)
                if (!p.space_after_auto || specified(ParagraphFlag::SpaceAfterAuto))
                    && p.space_after_lines.is_none()
                    && (!p.contextual_spacing || specified(ParagraphFlag::ContextualSpacing)) =>
            {
                Ok(p.space_after == Some(v))
            },
            Self::KeepNext(v) => Ok(p.keep_with_next == v),
            Self::KeepLines(v) => Ok(p.keep_on_page == v),
            Self::PageBreakBefore(v) => Ok(p.page_break_before == v),
            _ => {
                let control = match self {
                    Self::OutlineLevel(_) => "the outline level of the heading style",
                    Self::SpaceBefore(_) | Self::SpaceAfter(_)
                        if p.contextual_spacing && !specified(ParagraphFlag::ContextualSpacing) =>
                    {
                        "contextualSpacing"
                    },
                    Self::SpaceBefore(_) if p.space_before_lines.is_some() => "spaceBeforeLines",
                    Self::SpaceAfter(_) if p.space_after_lines.is_some() => "spaceAfterLines",
                    Self::SpaceBefore(_) => "spaceBeforeAuto",
                    Self::SpaceAfter(_) => "spaceAfterAuto",
                    _ if !horizontal => "mirrorIndents",
                    _ if !indent => "list numbering",
                    Self::LeftIndent(_) => "leftChars",
                    Self::RightIndent(_) => "rightChars",
                    Self::FirstLineIndent(_) => "firstLineChars",
                    _ => return Err(Error::Refused(Refusal::ParagraphLayoutDependency)),
                };
                Err(Error::Refused(Refusal::ParagraphLayoutConflict { control }))
            },
        }
    }
}

/// Where a list assignment belongs in the settings of a paragraph. In Word's
/// files it precedes the indents and tab stops, because a list replaces those
/// that come before it ([MS-DOC] 2.6.2, sprmPIlfo). A style selector resets
/// the list, so that the assignment follows it.
fn list_position(layout: &[u8]) -> Result<usize> {
    Ok(papx_body_sprms(layout)?
        .iter()
        .rfind(|sprm| matches!(sprm.opcode, SPRM_P_ISTD | SPRM_P_ISTD_PERMUTE))
        .map_or(0, |sprm| sprm.offset + sprm.size))
}

impl Edit {
    pub(crate) fn set_paragraph_values(
        &mut self,
        position: Position,
        values: &[ParagraphValue],
    ) -> Result<()> {
        self.set_paragraph_layout(position, None, values)
    }

    pub(crate) fn set_paragraph_layout(
        &mut self,
        position: Position,
        requested_style: Option<u16>,
        values: &[ParagraphValue],
    ) -> Result<()> {
        if values.iter().any(ParagraphValue::decoration) {
            let mut layouts = Layouts::new(self)?;
            layouts.stage(self, position, requested_style, values)?;
            return layouts.apply(self);
        }
        let (start, mark, before) = self.untracked_paragraph(position)?;
        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        let after = Self::updated_layout(&before, requested_style, values, &sheet)?;
        self.apply_layout(position, start, mark, before, &after)
    }

    pub(in crate::body_text) fn updated_layout(
        before: &[u8],
        requested_style: Option<u16>,
        values: &[ParagraphValue],
        sheet: &crate::parts::styles::StyleSheet,
    ) -> Result<Vec<u8>> {
        let mut encoded = Vec::new();
        let mut remove = Vec::new();
        for &value in values {
            if value.compound() {
                continue;
            }
            if value.opcodes().is_empty() || remove.contains(&value.opcodes()[0]) {
                return Err(Error::Refused(Refusal::InvalidProperty));
            }
            if !matches!(value, ParagraphValue::Border(..)) {
                value.encode(&mut encoded, None)?;
            }
            remove.extend_from_slice(value.opcodes());
        }
        if values.is_empty() && requested_style.is_none() {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        let body = &before[2..];
        let modifiers = papx_body_sprms(body)?;
        if modifiers.iter().any(|s| {
            matches!(
                s.opcode,
                SPRM_P_HUGE_PAPX | SPRM_P_TABLE_PROPS | SPRM_P_WALL
            ) || (remove.contains(&SPRM_P_DXA_LEFT)
                && matches!(s.opcode, SPRM_P_NEST | SPRM_P_NEST_2000))
        }) {
            return Err(Error::Refused(Refusal::ParagraphLayoutDependency));
        }
        // Resolve the proposed style on the original PAPX. A separate
        // style write would split the run before the ownership check.
        let original_style = papx_style(before)?;
        let style = requested_style.unwrap_or(original_style);
        if requested_style.is_some()
            && sheet.get(style).is_none_or(|definition| {
                definition.kind != crate::parts::styles::StyleKind::Paragraph
            })
        {
            return Err(Error::Refused(Refusal::StyleNotFound));
        }
        let resolve = |style, data: &[u8]| {
            ParagraphProperties::cascade_styles(
                Some(style),
                data,
                sheet,
                &mut crate::ToleranceReport::default(),
            )
            .map_err(Error::Invalid)
        };
        let mut direct = papx_body_without(body, &[])?;
        // A direct style selector can already supply the requested style.
        // Keep that representation, including its original header.
        let current = resolve(original_style, &direct)?;
        let (style, properties) = if style == original_style || current.style_index == Some(style) {
            (original_style, &current)
        } else {
            (style, &resolve(style, &direct)?)
        };
        // Direct sprmPIstd and sprmPIstdPermute can override the PAPX
        // header. Preserve them and refuse an ineffective style change.
        if requested_style.is_some() && properties.style_index != requested_style {
            return Err(Error::Refused(Refusal::ParagraphLayoutDependency));
        }
        if properties.in_table
            || properties.table_nesting_level != 0
            || properties.table_properties.is_some()
            || properties.locked
        {
            return Err(Error::Refused(Refusal::ParagraphLayoutDependency));
        }
        // The new style can change direction before the explicit flags are
        // applied. Interpret the paragraph's own Word 97 operands only in
        // their original direction, never in that intermediate state.
        let rtl = values
            .iter()
            .find_map(|v| match v {
                ParagraphValue::Flag(ParagraphFlag::RightToLeft, rtl) => Some(*rtl),
                _ => None,
            })
            .unwrap_or(properties.bi_directional);
        let switching = current.bi_directional != rtl;
        let editing_rtl_indents =
            rtl && (remove.contains(&SPRM_P_DXA_LEFT) || remove.contains(&SPRM_P_DXA_RIGHT));
        let direct_has = |op| modifiers.iter().any(|s| s.opcode == op);
        let inherited_alignment = !direct_has(SPRM_P_JC) && !direct_has(SPRM_P_JC_LOGICAL);
        // LibreOffice keeps inherited alignment on the old page edge unless
        // the logical alignment accompanies the direction in the PAPX.
        let pin_alignment = inherited_alignment && rtl != properties.bi_directional;
        let mut expanded;
        let values = if switching || editing_rtl_indents || pin_alignment {
            expanded = values.to_vec();
            if !remove.contains(&SPRM_P_JC) {
                if pin_alignment {
                    expanded.push(ParagraphValue::Alignment(
                        properties.alignment_in_text_direction(),
                    ));
                } else if switching && !inherited_alignment && !current.logical_justification {
                    expanded.push(ParagraphValue::Alignment(
                        current.alignment_in_text_direction(),
                    ));
                }
            }
            let mut preserve =
                |opcode, value: Option<i32>, setting: fn(i16) -> ParagraphValue| -> Result<()> {
                    if !remove.contains(&opcode)
                        && let Some(value) = value
                    {
                        expanded.push(setting(i16::try_from(value).map_err(|_overflow| {
                            Error::Refused(Refusal::ParagraphLayoutDependency)
                        })?));
                    }
                    Ok(())
                };
            if !properties.logical_left_indent && properties.indent_left.is_some()
                || !properties.logical_right_indent && properties.indent_right.is_some()
            {
                let [mut start, mut end] = current.indents_in_text_direction();
                if style != original_style {
                    // A new style supplies only the sides without a direct
                    // indent. Resolve those before writing either side, since
                    // a logical indent can mask its physical counterpart.
                    let left = direct_has(SPRM_P_DXA_LEFT) && !current.logical_left_indent;
                    let right = direct_has(SPRM_P_DXA_RIGHT) && !current.logical_right_indent;
                    let leading = direct_has(SPRM_P_DXA_LEFT_2000)
                        || if current.bi_directional { right } else { left };
                    let trailing = direct_has(SPRM_P_DXA_RIGHT_2000)
                        || if current.bi_directional { left } else { right };
                    if !leading || !trailing {
                        let inherited = resolve(style, &[])?.indents_in_text_direction();
                        if !leading {
                            start = inherited[0];
                        }
                        if !trailing {
                            end = inherited[1];
                        }
                    }
                }
                preserve(
                    SPRM_P_DXA_LEFT,
                    start.or(properties.indent_left.map(|_| 0)),
                    ParagraphValue::LeftIndent,
                )?;
                preserve(
                    SPRM_P_DXA_RIGHT,
                    end.or(properties.indent_right.map(|_| 0)),
                    ParagraphValue::RightIndent,
                )?;
            }
            if switching
                && !current.logical_first_line_indent
                && (style == original_style || direct_has(SPRM_P_DXA_LEFT1))
            {
                preserve(
                    SPRM_P_DXA_LEFT1,
                    current.indent_first_line,
                    ParagraphValue::FirstLineIndent,
                )?;
            }
            expanded.as_slice()
        } else {
            values
        };
        let flags = if values
            .iter()
            .any(|v| matches!(v, ParagraphValue::Flag(_, false)))
        {
            crate::parts::pap::ParagraphFlags::from_sprm(&direct)
                .with_style(sheet, properties.style_index)
        } else {
            Default::default()
        };
        encoded.clear();
        remove.clear();
        let mut list = Vec::new();
        if values.iter().any(|v| v.compound()) {
            decoration::encode(
                values,
                properties,
                || {
                    let rest = papx_body_without(
                        body,
                        &[
                            crate::sprm_operations::SPRM_P_CHG_TABS_PAPX,
                            crate::sprm_operations::SPRM_P_CHG_TABS,
                        ],
                    )?;
                    Ok(resolve(style, &rest)?.tab_stops)
                },
                &mut encoded,
                &mut remove,
            )?;
        }
        for &value in values {
            if value.compound() {
                continue;
            }
            // A stored off must override Word's default even if the legacy
            // Boolean projection already reads false for an omitted setting.
            if !value.holds(properties, values)?
                || (pin_alignment && matches!(value, ParagraphValue::Alignment(_)))
                || matches!(value, ParagraphValue::Flag(flag, false) if flags.get(flag, properties).is_none())
            {
                let output = if matches!(value, ParagraphValue::List { .. }) {
                    &mut list
                } else {
                    &mut encoded
                };
                if let ParagraphValue::LineSpacing(n, rule) = value {
                    ParagraphValue::LineSpacing(n, Some(line_rule(rule, properties)))
                        .encode(output, None)?;
                } else {
                    value.encode(output, properties.line_spacing)?;
                }
                remove.extend_from_slice(value.opcodes());
            }
        }
        let repair = decoration::reconcile(&mut direct, &modifiers, values, properties);
        let after = if repair || !remove.is_empty() || style != original_style {
            let mut layout = papx_body_without(&direct, &remove)?;
            if !properties.bi_directional
                && !values.contains(&ParagraphValue::Flag(ParagraphFlag::RightToLeft, true))
                && !properties.mirror_indents
                && !values.contains(&ParagraphValue::Flag(ParagraphFlag::MirrorIndents, true))
            {
                let start = layout.len();
                for &value in values {
                    if !value.compound() && remove.contains(&value.opcodes()[0]) {
                        value.encode_physical(&mut layout);
                    }
                }
                // Leave space for the two-byte istd and all logical settings.
                if 2 + layout.len() + encoded.len() + list.len() > MAX_PAPX_BYTES {
                    layout.truncate(start);
                }
            }
            layout.extend_from_slice(&encoded);
            if !list.is_empty() {
                let at = list_position(&layout)?;
                layout.splice(at..at, list);
            }
            let check = resolve(style, &layout)?;
            for &value in values {
                if !value.holds(&check, values)? {
                    return Err(Error::Refused(Refusal::ParagraphLayoutDependency));
                }
            }
            let mut after = style.to_le_bytes().to_vec();
            after.extend(layout);
            after
        } else {
            before.to_vec()
        };
        Ok(after)
    }

    pub(super) fn replay_layout(
        &mut self,
        position: Position,
        before: &[u8],
        after: &[u8],
    ) -> Result<()> {
        let (start, mark, current) = self.untracked_paragraph(position)?;
        if current != before {
            return Err(Error::Conflict);
        }
        self.apply_layout(position, start, mark, current, after)
    }

    fn apply_layout(
        &mut self,
        position: Position,
        start: u32,
        mark: u32,
        before: Vec<u8>,
        after: &[u8],
    ) -> Result<()> {
        let end = mark.checked_add(1).ok_or_else(cp_overflow)?;
        if self
            .editor
            .revisions()
            .map_err(Error::Invalid)?
            .iter()
            .any(|revision| revision.start_cp < end && start < revision.end_cp)
        {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        if after.len() > MAX_PAPX_BYTES {
            return Err(Error::Refused(Refusal::ParagraphLayoutDependency));
        }
        if before != after {
            self.ensure_operation_capacity()?;
        }
        if !self
            .editor
            .replace_paragraph_layout(start, end, &before, after)
            .map_err(Error::Invalid)?
        {
            return Err(Error::Refused(Refusal::ParagraphLayoutDependency));
        }
        if before != after {
            self.changes.push(Change::Mark(MarkChange::ParagraphLayout {
                position,
                before,
                after: after.to_vec(),
            }));
        }
        Ok(())
    }
}
