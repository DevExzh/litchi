//! Relative character toggles are evaluated against the parent style.
//! Keep absent properties absent in the direct style view.

use super::{StyleDefinition, StyleSheet};
use crate::body_text::CharacterEffect;
use crate::parts::chp::CharacterProperties;
use crate::sprm::{Grpprl, SprmRef};
use crate::sprm_operations as op;

/// The modifiers of a well-formed group.
#[inline(never)]
pub(crate) fn modifiers(group: &[u8]) -> Option<Vec<SprmRef<'_>>> {
    Some(Grpprl::parse(group).ok()?.iter().collect())
}

impl StyleSheet {
    /// Whether a toggle is on after `group`, whose style follows `parent`.
    pub(crate) fn toggle(&self, group: &[u8], mut parent: Option<u16>, opcode: u16) -> bool {
        let mut group = Some(group);
        let mut invert = false;
        loop {
            if let Some(group) = group.and_then(modifiers) {
                let last = group.iter().rfind(|s| s.opcode == opcode);
                match last.and_then(|s| s.operand_byte()) {
                    Some(0) => return invert,
                    Some(1) => return !invert,
                    Some(0x81) => invert = !invert,
                    _ => {},
                }
            }
            let Some(style) = parent.and_then(|i| self.get(i)) else {
                return invert;
            };
            parent = style.base_style;
            group = style.character_properties();
        }
    }

    /// Which of two exclusive effects, both on, is stored last: in `group`,
    /// else in `style` or its bases. LibreOffice shows that one.
    #[must_use]
    pub fn last_effect<'a>(
        &'a self,
        mut group: Option<&'a [u8]>,
        mut style: Option<u16>,
        pair: [CharacterEffect; 2],
    ) -> Option<CharacterEffect> {
        loop {
            if let Some(group) = group.and_then(modifiers) {
                let last = (group.iter().rev())
                    .filter(|s| matches!(s.operand_byte(), Some(1 | 0x81)))
                    .find_map(|s| pair.into_iter().find(|e| e.opcodes()[0] == s.opcode));
                if last.is_some() {
                    return last;
                }
            }
            let definition = self.get(style?)?;
            style = definition.base_style;
            group = definition.character_properties();
        }
    }

    /// Read direct character settings, resolving relative toggles. The two
    /// flags distinguish explicit underline and color resets from absence.
    /// `None` if the slot has no character group that can be decoded.
    #[must_use]
    pub fn character_settings(&self, index: u16) -> Option<(CharacterProperties, bool, bool)> {
        let (properties, underline, color, _) = self.character_settings_with_position(index)?;
        Some((properties, underline, color))
    }

    /// As [`Self::character_settings`], also indicating whether the style
    /// specifies a vertical position, including an explicit baseline.
    #[must_use]
    pub fn character_settings_with_position(
        &self,
        index: u16,
    ) -> Option<(CharacterProperties, bool, bool, bool)> {
        let style = self.get(index)?;
        let source = style.character_properties()?;
        let mut position = false;
        let mut bytes = std::borrow::Cow::Borrowed(source);
        let (mut underline, mut color) = (false, false);
        for s in modifiers(source)? {
            underline |= s.opcode == op::SPRM_C_KUL;
            color |= s.opcode == op::SPRM_C_ICO;
            position |= s.opcode == op::SPRM_C_ISS;
            // One-byte operands of the toggle class only.
            if s.opcode >> 13 == 0 && matches!(s.operand_byte(), Some(0x80 | 0x81)) {
                bytes.to_mut()[s.offset + 2] =
                    u8::from(self.toggle(source, style.base_style, s.opcode));
            }
        }
        let settings = CharacterProperties::from_sprm(&bytes).ok()?;
        Some((settings, underline, color, position))
    }
}

impl crate::Document {
    /// As [`StyleSheet::last_effect`], for a run in a paragraph of `style`
    /// and for the styles of that run alone, and whether those styles
    /// switch both effects on even when each keeps only its last one.
    #[must_use]
    pub fn last_run_effect(
        &self,
        run: &crate::Run,
        style: Option<u16>,
        pair: [CharacterEffect; 2],
    ) -> ([Option<CharacterEffect>; 2], bool) {
        let Some(sheet) = self.stylesheet() else {
            return ([None; 2], false);
        };
        let character = run.properties().style_index;
        let inherited = sheet
            .last_effect(None, character, pair)
            .or_else(|| sheet.last_effect(None, style, pair));
        let on = |style, effect: CharacterEffect| sheet.toggle(&[], style, effect.opcodes()[0]);
        let both = pair.into_iter().all(|e| on(character, e) || on(style, e))
            && [character, style].into_iter().any(|mut at| {
                while let Some(s) = at.and_then(|i| sheet.get(i)) {
                    let own = sheet.last_effect(s.character_properties(), None, pair);
                    if own.is_some() && own != inherited {
                        return true;
                    }
                    at = s.base_style;
                }
                false
            });
        let direct = self.character_groups(run).map(|(_, group)| group).next();
        let shown = sheet.last_effect(direct, None, pair).or(inherited);
        ([shown, inherited], both)
    }
}

impl StyleDefinition {
    /// Whether keep-next, keep-lines and page-break-before are explicit.
    #[must_use]
    pub fn pagination_settings(&self) -> [bool; 3] {
        let mut flags = [false; 3];
        let group = self.paragraph_sprms().and_then(modifiers);
        for s in group.unwrap_or_default() {
            match s.opcode {
                op::SPRM_P_F_KEEP_FOLLOW => flags[0] = true,
                op::SPRM_P_F_KEEP => flags[1] = true,
                op::SPRM_P_F_PAGE_BREAK_BEFORE => flags[2] = true,
                _ => {},
            }
        }
        flags
    }
}
