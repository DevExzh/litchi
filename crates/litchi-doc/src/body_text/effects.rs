//! Script-independent character effects on ordinary body runs.

use super::{
    CharacterValueProperty, Edit, Error, Refusal, Result, SourceSpan, TextTarget, properties,
};
use crate::parts::chp::{CharacterProperties, HighlightColor};
use crate::parts::pap::ParagraphProperties;
use crate::parts::paragraph_extractor::cascade_character_properties_with_table;
use crate::sprm_operations as op;

/// A character effect shared by all scripts in a DOC run.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
#[non_exhaustive]
pub enum CharacterEffect {
    /// Single strikethrough.
    Strike,
    /// Double strikethrough.
    DoubleStrike,
    /// All capitals.
    Caps,
    /// Small capitals.
    SmallCaps,
    /// Hidden text.
    Vanish,
    /// Outlined glyphs.
    Outline,
    /// Shadowed glyphs.
    Shadow,
    /// Raised relief.
    Emboss,
    /// Engraved relief.
    Imprint,
}

impl CharacterEffect {
    /// Property name used by the body transaction.
    #[must_use]
    pub const fn wire_name(self) -> &'static str {
        match self {
            Self::Strike => "strike",
            Self::DoubleStrike => "dstrike",
            Self::Caps => "caps",
            Self::SmallCaps => "smallcaps",
            Self::Vanish => "vanish",
            Self::Outline => "outline",
            Self::Shadow => "shadow",
            Self::Emboss => "emboss",
            Self::Imprint => "imprint",
        }
    }

    pub(super) const fn opcodes(self) -> &'static [u16] {
        match self {
            Self::Strike => &[op::SPRM_C_F_STRIKE],
            Self::DoubleStrike => &[op::SPRM_C_F_D_STRIKE],
            Self::Caps => &[op::SPRM_C_F_CAPS],
            Self::SmallCaps => &[op::SPRM_C_F_SMALL_CAPS],
            Self::Vanish => &[op::SPRM_C_F_VANISH],
            Self::Outline => &[op::SPRM_C_F_OUTLINE],
            Self::Shadow => &[op::SPRM_C_F_SHADOW],
            Self::Emboss => &[op::SPRM_C_F_EMBOSS],
            Self::Imprint => &[op::SPRM_C_F_IMPRINT],
        }
    }

    /// The effect's value, including an explicit off setting.
    #[must_use]
    pub fn value(self, p: &CharacterProperties) -> Option<bool> {
        match self {
            Self::Strike => p.is_strikethrough,
            Self::DoubleStrike => p.is_double_strikethrough,
            Self::Caps => p.is_all_caps,
            Self::SmallCaps => p.is_small_caps,
            Self::Vanish => p.is_vanish.or(p.is_hidden),
            Self::Outline => p.is_outline,
            Self::Shadow => p.is_shadow,
            Self::Emboss => p.is_emboss,
            Self::Imprint => p.is_imprint,
        }
    }

    fn conflicts(self, p: &CharacterProperties) -> bool {
        let enabled = |effect: Self| effect.value(p) == Some(true);
        match self {
            Self::Strike => enabled(Self::DoubleStrike),
            Self::DoubleStrike => enabled(Self::Strike),
            Self::Caps => enabled(Self::SmallCaps),
            Self::SmallCaps => enabled(Self::Caps),
            Self::Vanish => false,
            Self::Outline | Self::Shadow => enabled(Self::Emboss) || enabled(Self::Imprint),
            Self::Emboss => {
                enabled(Self::Imprint) || enabled(Self::Outline) || enabled(Self::Shadow)
            },
            Self::Imprint => {
                enabled(Self::Emboss) || enabled(Self::Outline) || enabled(Self::Shadow)
            },
        }
    }
}

impl Edit {
    /// Validate the mapping and style cascade before staging. Return true
    /// when the effective setting is already present, including inheritance.
    pub(super) fn check_run_effect(
        &self,
        span: &SourceSpan,
        property: CharacterValueProperty,
        fragment: &[u8],
    ) -> Result<bool> {
        let refused = || Error::Refused(Refusal::FormattingDependency);
        let TextTarget::BodySpan { paragraph, .. } = span.target else {
            return Err(refused());
        };
        let (start, end) = (span.start_cp, span.end_cp);
        if !self
            .editor
            .can_format_run(start, end)
            .map_err(Error::Invalid)?
        {
            return Err(refused());
        }
        // Check the text as well as PlcffldMom. A missing begin marker
        // would otherwise expose part of a field result as plain text.
        let text = self.editor.main_story_text().map_err(Error::Invalid)?;
        let mut markers = self.editor.main_field_markers().into_iter();
        let mut depth = 0usize;
        for (cp, unit) in text.encode_utf16().enumerate() {
            if (start as usize..end as usize).contains(&cp) && depth != 0 {
                return Err(Error::Refused(Refusal::ComplexField));
            }
            if (0x13..=0x15).contains(&unit) {
                if markers.next().is_none_or(|(pos, record)| {
                    pos as usize != cp || u16::from(record[0] & 0x1f) != unit
                }) {
                    return Err(Error::Refused(Refusal::ComplexField));
                }
                match unit {
                    0x13 => depth += 1,
                    _ if depth == 0 => return Err(Error::Refused(Refusal::ComplexField)),
                    0x15 => depth -= 1,
                    _ => {},
                }
            }
        }
        if depth != 0 || markers.next().is_some() {
            return Err(Error::Refused(Refusal::ComplexField));
        }
        let (_, _, papx) = self.untracked_paragraph(paragraph)?;
        if self
            .editor
            .revisions()
            .map_err(Error::Invalid)?
            .iter()
            .any(|r| r.start_cp < end && start < r.end_cp)
        {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        let pap = ParagraphProperties::cascade_styles(
            Some(properties::papx_style(&papx)?),
            &properties::papx_body_without(&papx[2..], &[])?,
            &sheet,
            &mut crate::ToleranceReport::default(),
        )
        .map_err(Error::Invalid)?;
        if pap.locked || pap.in_table || pap.table_nesting_level != 0 {
            return Err(refused());
        }
        let baseline = sheet
            .resolve_paragraph_style_sprms(pap.style_index.unwrap_or(0))
            .map_err(Error::Invalid)?
            .2;
        let direct = self
            .editor
            .character_grpprl_at(start)
            .map_err(Error::Invalid)?;
        let current = cascade_character_properties_with_table(
            Some(&sheet),
            &[],
            &baseline,
            &CharacterProperties::default(),
            &direct,
        )
        .map_err(Error::Invalid)?;
        let Some(&value) = fragment.get(2) else {
            // A patch can restore an inherited setting.
            return Ok(false);
        };
        match property {
            CharacterValueProperty::Effect(effect) => {
                if value == 1 && effect.conflicts(&current) {
                    return Err(refused());
                }
                Ok(u8::from(effect.value(&current).unwrap_or(false)) == value)
            },
            CharacterValueProperty::Highlight => Ok(current
                .highlight
                .unwrap_or(HighlightColor::None)
                .wire_code()
                == value),
            _ => Err(refused()),
        }
    }
}
