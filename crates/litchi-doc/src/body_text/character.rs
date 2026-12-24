//! Direct run formatting and reversible CHPX fragments.

mod decoration;
mod story;
use super::{
    Change, CharacterEffect, Edit, Error, Refusal, Result, TextTarget, character_edit_error,
    drawing_dependency, has_structural_content, text_revision_intersects,
};
use crate::parts::chp::{HighlightColor, UnderlineStyle};
use crate::parts::pap::{Border, BorderStyle, Shading};
use crate::sprm_operations as op;

/// Independently selectable script fonts in a Word character property group.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub enum ScriptFont {
    /// The ASCII and high ANSI faces together.
    Latin,
    /// The East Asian face.
    EastAsian,
    /// The complex-script face.
    Complex,
}

impl ScriptFont {
    /// The selected font index, absent if the two Latin faces differ.
    #[must_use]
    pub fn index(self, p: &crate::parts::chp::CharacterProperties) -> Option<u16> {
        match self {
            Self::Latin => p.font_index.filter(|_| p.font_index == p.font_index_other),
            Self::EastAsian => p.font_index_fe,
            Self::Complex => p.font_index_bidi,
        }
    }
}

/// Valued direct character formatting set without creating or rewriting
/// style-table or font-table resources.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum CharacterValue<'a> {
    /// Bold text.
    Bold(bool),
    /// Italic text.
    Italic(bool),
    /// High ANSI font registered in the font table.
    HighAnsiFont(&'a str),
    /// Font bias for ambiguous characters (default, East Asian or complex).
    FontHint(u8),
    /// Underline RGB color, or automatic.
    UnderlineColor(Option<[u8; 3]>),
    /// Horizontal scale in percent, from 1 to 600.
    Scale(u16),
    /// East Asian emphasis mark, from 0 to 4.
    Emphasis(u8),
    /// Display this text according to the document grid.
    SnapToGrid(bool),
    /// Border on all four sides of the text.
    Border(Border),
    /// Pattern and foreground and background colors.
    Shading(Shading),
    /// Language identifier for one script.
    Language(ScriptFont, u16),
    /// Right-to-left layout.
    RightToLeft(bool),
    /// Bold complex-script text.
    ComplexBold(bool),
    /// Italic complex-script text.
    ComplexItalic(bool),
    /// Exclude text from proofing.
    NoProof(bool),
    /// Complex-script font size in half-points.
    ComplexSize(u16),
    /// Kerning threshold in half-points, or zero to disable.
    Kerning(u16),
    /// Vertical offset from the baseline.
    Position(crate::parts::chp::CharacterPosition),
    /// Script font registered in the document's font table.
    ScriptFont(ScriptFont, &'a str),
    /// Background shading with a clear pattern and an explicit RGB fill.
    Fill([u8; 3]),
    /// Extra space between characters in signed twips.
    Spacing(i16),
    /// Underlining pattern (sprmCKul).
    Underline(UnderlineStyle),
    /// Return to the baseline (sprmCIss).
    Baseline,
    /// Raise and reduce the text (sprmCIss).
    Superscript,
    /// Lower and reduce the text (sprmCIss).
    Subscript,
    /// A script-independent effect on an ordinary body run.
    Effect(CharacterEffect, bool),
    /// A Word palette highlight on an ordinary body run.
    Highlight(HighlightColor),
    /// Font size in half-points (`sprmCHps`), from 2 through 3276.
    Size(u16),
    /// Direct RGB text color (`sprmCCv`, plus `sprmCIco` when the color is
    /// one of the sixteen Word 97 palette colors). `None` requests automatic
    /// color, overriding any inherited text color on an ordinary run.
    Color(Option<[u8; 3]>),
    /// The ASCII font (`sprmCRgFtc0`), named exactly as the document's font
    /// table (`SttbfFfn`) names it. An absent name is refused, since adding a
    /// font-table entry is a resource change.
    Font(&'a str),
    /// The builder's default text font, including the ASCII and other
    /// non-East Asian font slots. Requires a registered font name.
    DefaultFont(&'a str),
    /// A complete set of direct font modifiers in legacy default, ASCII,
    /// East Asian, other and complex-script order. `None` leaves that slot
    /// inherited. All named fonts must already be registered.
    FontSlots([Option<&'a str>; 5]),
    /// The character style (`sprmCIstd`), by stylesheet index. The default
    /// character style (index 10) clears the direct style.
    Style(u16),
}

impl CharacterValue<'_> {
    /// The property this value sets.
    #[must_use]
    pub const fn property(&self) -> CharacterValueProperty {
        match self {
            Self::Bold(_) => CharacterValueProperty::Bold,
            Self::Italic(_) => CharacterValueProperty::Italic,
            Self::HighAnsiFont(_) => CharacterValueProperty::HighAnsiFont,
            Self::FontHint(_) => CharacterValueProperty::FontHint,
            Self::UnderlineColor(_) => CharacterValueProperty::UnderlineColor,
            Self::Scale(_) => CharacterValueProperty::Scale,
            Self::Emphasis(_) => CharacterValueProperty::Emphasis,
            Self::SnapToGrid(_) => CharacterValueProperty::SnapToGrid,
            Self::Border(_) => CharacterValueProperty::Border,
            Self::Shading(_) => CharacterValueProperty::Shading,
            Self::Language(slot, _) => CharacterValueProperty::Language(*slot),
            Self::RightToLeft(_) => CharacterValueProperty::RightToLeft,
            Self::ComplexBold(_) => CharacterValueProperty::ComplexBold,
            Self::ComplexItalic(_) => CharacterValueProperty::ComplexItalic,
            Self::NoProof(_) => CharacterValueProperty::NoProof,
            Self::ComplexSize(_) => CharacterValueProperty::ComplexSize,
            Self::Kerning(_) => CharacterValueProperty::Kerning,
            Self::Position(_) => CharacterValueProperty::Position,
            Self::ScriptFont(slot, _) => CharacterValueProperty::ScriptFont(*slot),
            Self::Fill(_) => CharacterValueProperty::Fill,
            Self::Spacing(_) => CharacterValueProperty::Spacing,
            Self::Underline(_) => CharacterValueProperty::Underline,
            Self::Baseline | Self::Superscript | Self::Subscript => {
                CharacterValueProperty::VerticalPosition
            },
            Self::Effect(effect, _) => CharacterValueProperty::Effect(*effect),
            Self::Highlight(_) => CharacterValueProperty::Highlight,
            Self::Size(_) => CharacterValueProperty::Size,
            Self::Color(_) => CharacterValueProperty::Color,
            Self::Font(_) => CharacterValueProperty::Font,
            Self::DefaultFont(_) => CharacterValueProperty::DefaultFont,
            Self::FontSlots(_) => CharacterValueProperty::FontSlots,
            Self::Style(_) => CharacterValueProperty::Style,
        }
    }
}

/// The valued character property a [`CharacterValue`] sets.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord, Hash)]
#[non_exhaustive]
pub enum CharacterValueProperty {
    /// Bold text.
    Bold,
    /// Italic text.
    Italic,
    /// High ANSI font registered in the font table.
    HighAnsiFont,
    /// Font bias for ambiguous characters (default, East Asian or complex).
    FontHint,
    /// Underline RGB color, or automatic.
    UnderlineColor,
    /// Horizontal scale in percent, from 1 to 600.
    Scale,
    /// East Asian emphasis mark, from 0 to 4.
    Emphasis,
    /// Display this text according to the document grid.
    SnapToGrid,
    /// Border on all four sides of the text.
    Border,
    /// Pattern and foreground and background colors.
    Shading,
    /// Language identifier for one script.
    Language(ScriptFont),
    /// Right-to-left layout.
    RightToLeft,
    /// Bold complex-script text.
    ComplexBold,
    /// Italic complex-script text.
    ComplexItalic,
    /// Exclude text from proofing.
    NoProof,
    /// Complex-script font size in half-points.
    ComplexSize,
    /// Kerning threshold in half-points, or zero to disable.
    Kerning,
    /// Vertical offset from the baseline.
    Position,
    /// An independent script font assignment.
    ScriptFont(ScriptFont),
    /// Character shading.
    Fill,
    /// Extra character spacing.
    Spacing,
    /// Underlining pattern.
    Underline,
    /// Baseline, superscript or subscript.
    VerticalPosition,
    /// A script-independent effect.
    Effect(CharacterEffect),
    /// Highlight color.
    Highlight,
    /// Font size.
    Size,
    /// Text color.
    Color,
    /// ASCII font.
    Font,
    /// Default text font, including the ASCII and other font slots.
    DefaultFont,
    /// All direct font slots, including the legacy default.
    FontSlots,
    /// Character style.
    Style,
}

impl CharacterValueProperty {
    /// Unified assignment name for this property.
    #[must_use]
    pub const fn wire_name(self) -> &'static str {
        match self {
            Self::Bold => "bold",
            Self::Italic => "italic",
            Self::HighAnsiFont => "font.hAnsi",
            Self::FontHint => "font.hint",
            Self::UnderlineColor => "underline.color",
            Self::Scale => "scale",
            Self::Emphasis => "em",
            Self::SnapToGrid => "snapToGrid",
            Self::Border => "bdr",
            Self::Shading => "shading",
            Self::Language(ScriptFont::Latin) => "lang.latin",
            Self::Language(ScriptFont::EastAsian) => "lang.ea",
            Self::Language(ScriptFont::Complex) => "lang.cs",
            Self::Underline => "underline",
            Self::VerticalPosition => "vertAlign",
            Self::RightToLeft => "rtl",
            Self::ComplexBold => "bold.cs",
            Self::ComplexItalic => "italic.cs",
            Self::NoProof => "noproof",
            Self::ComplexSize => "size.cs",
            Self::Kerning => "kern",
            Self::Position => "position",
            Self::ScriptFont(ScriptFont::Latin) => "font.latin",
            Self::ScriptFont(ScriptFont::EastAsian) => "font.ea",
            Self::ScriptFont(ScriptFont::Complex) => "font.cs",
            Self::Fill => "fill",
            Self::Spacing => "charSpacing",
            Self::Effect(effect) => effect.wire_name(),
            Self::Highlight => "highlight",
            Self::Size => "size",
            Self::Color => "color",
            Self::Font => "font",
            Self::DefaultFont => "defaultFont",
            Self::FontSlots => "fontSlots",
            Self::Style => "style",
        }
    }

    /// Whether a single undo fragment can restore this direct property on
    /// both runs. Equal displayed values can mix inherited and direct settings.
    #[must_use]
    pub fn same_direct(self, doc: &crate::Document, left: &crate::Run, right: &crate::Run) -> bool {
        let opcodes = self.opcodes();
        fn select<'a>(
            group: crate::sprm::Grpprl<'a>,
            opcodes: &'static [u16],
        ) -> impl Iterator<Item = (u16, &'a [u8])> {
            group
                .iter()
                .filter(move |r| opcodes.contains(&r.opcode))
                .map(|r| (r.opcode, r.operand_bytes()))
        }
        let mut previous = None;
        for (_, bytes) in doc
            .character_groups(left)
            .chain(doc.character_groups(right))
        {
            let Ok(group) = crate::sprm::Grpprl::parse(bytes) else {
                return false;
            };
            if let Some(first) = previous {
                if !select(first, opcodes).eq(select(group, opcodes)) {
                    return false;
                }
            } else {
                previous = Some(group);
            }
        }
        true
    }

    /// Every direct SPRM opcode the property owns.
    pub(super) const fn opcodes(self) -> &'static [u16] {
        match self {
            Self::Bold => &[op::SPRM_C_F_BOLD],
            Self::Italic => &[op::SPRM_C_F_ITALIC],
            Self::HighAnsiFont => &[op::SPRM_C_RG_FTC2],
            Self::FontHint => &[op::SPRM_C_IDCT_HINT],
            Self::UnderlineColor => &[op::SPRM_C_CV_UL],
            Self::Scale => &[op::SPRM_C_CHAR_SCALE],
            Self::Emphasis => &[0x2A34],
            Self::SnapToGrid => &[op::SPRM_C_F_USE_PGSU_SETTINGS],
            Self::Border => &[op::SPRM_C_BRC80, op::SPRM_C_BRC],
            Self::Shading => &[op::SPRM_C_SHD80, op::SPRM_C_SHD],
            // Word 97 LIDs precede the current operands ([MS-DOC] 2.6.1).
            Self::Language(ScriptFont::Latin) => &[0x486D, 0x4873],
            Self::Language(ScriptFont::EastAsian) => &[0x486E, 0x4874],
            Self::Language(ScriptFont::Complex) => &[op::SPRM_C_LID_BI],
            Self::Fill => &[
                crate::sprm_operations::SPRM_C_SHD80,
                crate::sprm_operations::SPRM_C_SHD,
            ],
            Self::RightToLeft => &[crate::sprm_operations::SPRM_C_F_BI_DI],
            Self::ComplexBold => &[crate::sprm_operations::SPRM_C_F_BOLD_BI],
            Self::ComplexItalic => &[crate::sprm_operations::SPRM_C_F_ITALIC_BI],
            Self::NoProof => &[crate::sprm_operations::SPRM_C_F_NO_PROOF],
            Self::ComplexSize => &[crate::sprm_operations::SPRM_C_HPS_BI],
            Self::Kerning => &[crate::sprm_operations::SPRM_C_HPS_KERN],
            Self::Position => &[crate::sprm_operations::SPRM_C_HPS_POS],
            Self::ScriptFont(ScriptFont::Latin) => {
                &[SPRM_C_RG_FTC0, crate::sprm_operations::SPRM_C_RG_FTC2]
            },
            Self::ScriptFont(ScriptFont::EastAsian) => &[crate::sprm_operations::SPRM_C_RG_FTC1],
            Self::ScriptFont(ScriptFont::Complex) => &[crate::sprm_operations::SPRM_C_FTC_BI],
            // [MS-DOC] 2.6.1, sprmCDxaSpace (0x8840) uses a signed XAS.
            Self::Spacing => &[crate::sprm_operations::SPRM_C_DXA_SPACE],
            // [MS-DOC] 2.6.1, sprmCKul (0x2A3E) and sprmCIss (0x2A48).
            Self::Underline => &[crate::sprm_operations::SPRM_C_KUL],
            Self::VerticalPosition => &[crate::sprm_operations::SPRM_C_ISS],
            Self::Effect(effect) => effect.opcodes(),
            Self::Highlight => &[crate::sprm_operations::SPRM_C_ICO_HIGHLIGHT],
            Self::Size => &[SPRM_C_HPS],
            Self::Color => &[SPRM_C_ICO, SPRM_C_CV],
            Self::Font => &[SPRM_C_RG_FTC0],
            Self::DefaultFont => &[
                crate::sprm_operations::SPRM_C_FTC_DEFAULT,
                SPRM_C_RG_FTC0,
                crate::sprm_operations::SPRM_C_RG_FTC2,
            ],
            Self::FontSlots => &crate::writer::font_table::RUN_FONT_OPCODES,
            Self::Style => &[SPRM_C_ISTD_VALUE],
        }
    }
}

const SPRM_C_HPS: u16 = 0x4A43;
const SPRM_C_ICO: u16 = 0x2A42;
const SPRM_C_CV: u16 = 0x6870;
const SPRM_C_RG_FTC0: u16 = 0x4A4F;
const SPRM_C_ISTD_VALUE: u16 = 0x4A30;

/// The sixteen Word 97 palette colors, by `sprmCIco` index.
const ICO_PALETTE: [[u8; 3]; 16] = [
    [0, 0, 0],
    [0, 0, 255],
    [0, 255, 255],
    [0, 255, 0],
    [255, 0, 255],
    [255, 0, 0],
    [255, 255, 0],
    [255, 255, 255],
    [0, 0, 128],
    [0, 128, 128],
    [0, 128, 0],
    [128, 0, 128],
    [128, 0, 0],
    [128, 128, 0],
    [128, 128, 128],
    [192, 192, 192],
];

// [MS-DOC] 2.9.247–248. Word 97 reads a palette background in bits 5–9.
// Later versions use the following full COLORREF. Both use ipatClear.
pub(super) fn append_fill(out: &mut Vec<u8>, opcodes: &[u16], rgb: [u8; 3]) {
    let nearest = ICO_PALETTE
        .iter()
        .enumerate()
        .min_by_key(|(_, candidate)| {
            candidate
                .iter()
                .zip(rgb)
                .map(|(&a, b)| u32::from(a.abs_diff(b)).pow(2))
                .sum::<u32>()
        })
        .map_or(0, |(i, _)| u16::try_from(i + 1).unwrap_or(0));
    out.extend_from_slice(&opcodes[0].to_le_bytes());
    out.extend_from_slice(&(nearest << 5).to_le_bytes());
    out.extend_from_slice(&opcodes[1].to_le_bytes());
    out.extend_from_slice(&[10, 0, 0, 0, 0xff, rgb[0], rgb[1], rgb[2], 0, 0, 0]);
}

impl Edit {
    /// Sets a valued direct character property (size, color or font) on one
    /// semantic text target without creating or rewriting style-table or
    /// font-table resources. Setting the value the target already carries
    /// directly is an exact no-op.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal when the target is absent, empty, structural
    /// or tracked, when its direct value is not uniform, when the size is out
    /// of range, or when the font table does not name the font.
    pub(crate) fn set_character_value(
        &mut self,
        target: TextTarget,
        value: CharacterValue<'_>,
        defer_pages: bool,
    ) -> Result<()> {
        let fragment = self.character_value_fragment(value)?;
        self.set_character_fragment(target, value.property(), fragment, defer_pages, false)
    }

    pub(crate) fn stage_explicit_run_effect(
        &mut self,
        target: TextTarget,
        value: CharacterValue<'_>,
    ) -> Result<()> {
        if !matches!(
            value,
            CharacterValue::Effect(..) | CharacterValue::Highlight(_)
        ) {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        let fragment = self.character_value_fragment(value)?;
        self.set_character_fragment(target, value.property(), fragment, true, true)
    }

    pub(super) fn character_value_fragment(&self, value: CharacterValue<'_>) -> Result<Vec<u8>> {
        let mut fragment = Vec::new();
        let ops = value.property().opcodes();
        match value {
            CharacterValue::FontHint(3..)
            | CharacterValue::Emphasis(5..)
            | CharacterValue::Scale(0 | 601..) => {
                return Err(Error::Refused(Refusal::InvalidProperty));
            },
            CharacterValue::FontHint(n) | CharacterValue::Emphasis(n) => {
                fragment.extend(ops[0].to_le_bytes());
                fragment.push(n);
            },
            CharacterValue::Scale(n) | CharacterValue::Language(_, n) => {
                for opcode in ops {
                    fragment.extend(opcode.to_le_bytes());
                    fragment.extend(n.to_le_bytes());
                }
            },
            CharacterValue::UnderlineColor(color) => {
                fragment.extend(ops[0].to_le_bytes());
                fragment.extend(color.map_or([0, 0, 0, 255], |[r, g, b]| [r, g, b, 0]));
            },
            CharacterValue::Border(line) => {
                if line.style != BorderStyle::None && !(2..=96).contains(&line.width) {
                    return Err(Error::Refused(Refusal::InvalidProperty));
                }
                super::properties::border_pair(&mut fragment, ops[0], ops[1], line)?;
            },
            CharacterValue::Shading(shade) => {
                super::properties::shading_pair(&mut fragment, ops[0], ops[1], shade);
            },
            CharacterValue::Fill(rgb) => {
                append_fill(&mut fragment, value.property().opcodes(), rgb)
            },
            CharacterValue::Bold(on)
            | CharacterValue::Italic(on)
            | CharacterValue::SnapToGrid(on)
            | CharacterValue::RightToLeft(on)
            | CharacterValue::ComplexBold(on)
            | CharacterValue::ComplexItalic(on)
            | CharacterValue::NoProof(on) => {
                fragment.extend_from_slice(&value.property().opcodes()[0].to_le_bytes());
                fragment.push(u8::from(on));
            },
            CharacterValue::Kerning(n) | CharacterValue::ComplexSize(n) => {
                if n > 3276 {
                    return Err(Error::Refused(Refusal::InvalidProperty));
                }
                fragment.extend_from_slice(&value.property().opcodes()[0].to_le_bytes());
                fragment.extend_from_slice(&n.to_le_bytes());
            },
            CharacterValue::Position(offset) => {
                fragment.extend_from_slice(&value.property().opcodes()[0].to_le_bytes());
                fragment.extend_from_slice(&offset.half_points().to_le_bytes());
            },
            CharacterValue::Spacing(twips) => {
                if twips.unsigned_abs() > 31_680 {
                    return Err(Error::Refused(Refusal::InvalidProperty));
                }
                fragment.extend_from_slice(&value.property().opcodes()[0].to_le_bytes());
                fragment.extend_from_slice(&twips.to_le_bytes());
            },
            CharacterValue::Underline(style) => {
                fragment.extend_from_slice(&value.property().opcodes()[0].to_le_bytes());
                fragment.push(style.wire_code());
            },
            CharacterValue::Baseline | CharacterValue::Superscript | CharacterValue::Subscript => {
                fragment.extend_from_slice(&value.property().opcodes()[0].to_le_bytes());
                fragment.push(match value {
                    CharacterValue::Superscript => 1,
                    CharacterValue::Subscript => 2,
                    _ => 0,
                });
            },
            CharacterValue::Effect(_, enabled) => {
                fragment.extend_from_slice(&value.property().opcodes()[0].to_le_bytes());
                fragment.push(u8::from(enabled));
            },
            CharacterValue::Highlight(color) => {
                fragment.extend_from_slice(&value.property().opcodes()[0].to_le_bytes());
                fragment.push(color.wire_code());
            },
            CharacterValue::Size(half_points) => {
                if !(2..=3276).contains(&half_points) {
                    return Err(Error::Refused(Refusal::InvalidFontSize));
                }
                fragment.extend_from_slice(&SPRM_C_HPS.to_le_bytes());
                fragment.extend_from_slice(&half_points.to_le_bytes());
            },
            CharacterValue::Color(None) => {},
            CharacterValue::Color(Some(rgb)) => {
                if let Some(index) = ICO_PALETTE.iter().position(|color| *color == rgb) {
                    fragment.extend_from_slice(&SPRM_C_ICO.to_le_bytes());
                    fragment.push(u8::try_from(index + 1).unwrap_or(0));
                }
                fragment.extend_from_slice(&SPRM_C_CV.to_le_bytes());
                fragment.extend_from_slice(&[rgb[0], rgb[1], rgb[2], 0]);
            },
            CharacterValue::HighAnsiFont(name)
            | CharacterValue::Font(name)
            | CharacterValue::DefaultFont(name)
            | CharacterValue::ScriptFont(_, name) => {
                let ftc = self.font_index(name)?;
                for opcode in value.property().opcodes() {
                    fragment.extend_from_slice(&opcode.to_le_bytes());
                    fragment.extend_from_slice(&ftc.to_le_bytes());
                }
            },
            CharacterValue::FontSlots(names) => {
                for (opcode, name) in crate::writer::font_table::RUN_FONT_OPCODES
                    .into_iter()
                    .zip(names)
                {
                    if let Some(name) = name {
                        let ftc = self.font_index(name)?;
                        fragment.extend_from_slice(&opcode.to_le_bytes());
                        fragment.extend_from_slice(&ftc.to_le_bytes());
                    }
                }
            },
            CharacterValue::Style(istd) => {
                let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
                if sheet
                    .get(istd)
                    .is_none_or(|style| style.kind != crate::parts::styles::StyleKind::Character)
                {
                    return Err(Error::Refused(Refusal::StyleNotFound));
                }
                if istd != 10 {
                    fragment.extend_from_slice(&SPRM_C_ISTD_VALUE.to_le_bytes());
                    fragment.extend_from_slice(&istd.to_le_bytes());
                }
            },
        }
        Ok(fragment)
    }

    // Use the same cascade as the reader, with only the direct color removed.
    // In the usual uncolored style, clearing still removes the override entirely.
    fn inherits_color(&self, range: crate::CpRange) -> Result<bool> {
        use super::properties;
        use crate::parts::chp::CharacterProperties;
        use crate::parts::paragraph_extractor::cascade_character_properties_with_table;

        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        let papx = self
            .editor
            .paragraph_grpprl(range.start)
            .map_err(Error::Invalid)?;
        let style = properties::papx_style(&papx)?;
        let baseline = sheet
            .resolve_paragraph_style_sprms(style)
            .map_err(Error::Invalid)?
            .2;
        for group in self
            .editor
            .character_groups(range.start, range.end)
            .map_err(Error::Invalid)?
        {
            let direct =
                properties::grpprl_without(group, CharacterValueProperty::Color.opcodes())?;
            let resolved = cascade_character_properties_with_table(
                Some(&sheet),
                &[],
                &baseline,
                &CharacterProperties::default(),
                &direct,
            )
            .map_err(Error::Invalid)?;
            if resolved.color.is_some() {
                return Ok(true);
            }
        }
        Ok(false)
    }

    // sprmCIstd resets earlier overrides. A matching direct operand must
    // still be written after a style staged for this same run.
    pub(super) fn staged_character_style(&self, target: TextTarget) -> bool {
        for change in self.changes.iter().rev() {
            match change {
                Change::CharacterValue {
                    target: at,
                    property: CharacterValueProperty::Style,
                    after,
                    ..
                } if *at == target => return !after.is_empty(),
                Change::CharacterValue { target: at, .. } | Change::Format { target: at, .. }
                    if *at == target => {},
                _ => break,
            }
        }
        false
    }

    pub(super) fn set_character_fragment(
        &mut self,
        target: TextTarget,
        property: CharacterValueProperty,
        mut fragment: Vec<u8>,
        defer_pages: bool,
        explicit: bool,
    ) -> Result<()> {
        let span = self.format_span(target)?;
        if span.start_cp == span.end_cp {
            return Err(Error::Refused(Refusal::EmptyParagraph));
        }
        if let Some(dependency) = drawing_dependency(&span.text) {
            return Err(Error::Refused(Refusal::DrawingDependency { dependency }));
        }
        if has_structural_content(&span.text) {
            return Err(Error::Refused(Refusal::StructuralContent));
        }
        let range = crate::CpRange {
            start: span.start_cp,
            end: span.end_cp,
        };
        let request = if matches!(
            property,
            CharacterValueProperty::Effect(_) | CharacterValueProperty::Highlight
        ) {
            let request = self.effect_request(range, property, &fragment, explicit)?;
            if self.check_run_effect(&span, property, &mut fragment, request)? {
                self.editor.pending_effects.record(range, property, request);
                return Ok(());
            }
            Some(request)
        } else if matches!(
            property,
            CharacterValueProperty::RightToLeft
                | CharacterValueProperty::ComplexBold
                | CharacterValueProperty::ComplexItalic
                | CharacterValueProperty::NoProof
                | CharacterValueProperty::ComplexSize
                | CharacterValueProperty::Kerning
                | CharacterValueProperty::Position
                | CharacterValueProperty::Fill
                | CharacterValueProperty::ScriptFont(_)
        ) {
            self.checked_run_papx(&span)?;
            None
        } else {
            if !self.revision_free()
                && text_revision_intersects(&self.editor, span.start_cp, span.end_cp)?
            {
                return Err(Error::Refused(Refusal::TrackedText));
            }
            None
        };
        let before = self
            .editor
            .uniform_character_sprms(span.start_cp, span.end_cp, property.opcodes())
            .map_err(Error::Invalid)?
            .ok_or(Error::Refused(Refusal::FormattingDependency))?;
        // Removing direct color alone can reveal a color supplied by a
        // character style. sprmCIco 0 overrides it ([MS-DOC] 2.6.1).
        if !explicit
            && property == CharacterValueProperty::Color
            && fragment.is_empty()
            && matches!(target, TextTarget::BodySpan { .. })
            && self.inherits_color(range)?
        {
            fragment.extend_from_slice(&SPRM_C_ICO.to_le_bytes());
            fragment.push(0);
        }
        // Identical effect bytes may still have to move past a style switch.
        if request.is_none()
            && before == fragment
            && (fragment.is_empty()
                || property == CharacterValueProperty::Style
                || !self.staged_character_style(target))
        {
            return Ok(());
        }
        self.ensure_operation_capacity()?;
        if defer_pages {
            self.editor.stage_character_sprms(
                span.start_cp,
                span.end_cp,
                property.opcodes(),
                &fragment,
                false,
            )
        } else {
            self.editor.set_character_sprms(
                span.start_cp,
                span.end_cp,
                property.opcodes(),
                &fragment,
            )
        }
        .map_err(character_edit_error)?;
        if let Some(request) = request {
            self.editor.pending_effects.record(range, property, request);
        }
        self.changes.push(Change::CharacterValue {
            target,
            property,
            before,
            after: fragment,
        });
        Ok(())
    }
}
