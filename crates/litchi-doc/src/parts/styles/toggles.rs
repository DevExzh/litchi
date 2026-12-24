//! Relative character toggles are evaluated against the parent style.
//! Keep absent properties absent in the direct style view.

use super::StyleSheet;
use crate::parts::chp::{CharacterProperties, RunModifiers};
use crate::sprm::Grpprl;
use crate::sprm_operations as op;

impl StyleSheet {
    pub(crate) fn toggle(&self, mut parent: Option<u16>, opcode: u16) -> bool {
        let mut invert = false;
        while let Some(style) = parent.and_then(|i| self.get(i)) {
            parent = style.base_style;
            if let Some(Ok(group)) = style.character_properties().map(Grpprl::parse) {
                for s in group.iter().filter(|s| s.opcode == opcode) {
                    match s.operand_byte() {
                        Some(0) => return invert,
                        Some(1) => return !invert,
                        Some(0x81) => invert = !invert,
                        _ => {},
                    }
                }
            }
        }
        invert
    }

    /// Read direct character settings, resolving relative toggles. The two
    /// flags distinguish explicit underline and color resets from absence.
    ///
    /// # Errors
    ///
    /// Returns an error if the slot lacks a character group or the group cannot be decoded.
    pub fn character_settings(
        &self,
        index: u16,
    ) -> crate::package::Result<(CharacterProperties, bool, bool)> {
        let style = self
            .get(index)
            .ok_or_else(|| super::codec::corrupted("empty style"))?;
        let bytes = style
            .character_properties()
            .ok_or_else(|| super::codec::corrupted("missing character group"))?;
        let mut chp = CharacterProperties::default();
        let mut modifiers = RunModifiers::default();
        let mut repairs = crate::ToleranceReport::default();
        let (mut underline, mut color) = (false, false);
        for s in Grpprl::parse(bytes)?.iter() {
            underline |= s.opcode == op::SPRM_C_KUL;
            color |= s.opcode == op::SPRM_C_ICO;
            if matches!(s.operand_byte(), Some(0x80 | 0x81)) {
                let field = match s.opcode {
                    op::SPRM_C_F_BOLD => Some(&mut chp.is_bold),
                    op::SPRM_C_F_ITALIC => Some(&mut chp.is_italic),
                    op::SPRM_C_F_BOLD_BI => Some(&mut chp.is_bold_bidi),
                    op::SPRM_C_F_ITALIC_BI => Some(&mut chp.is_italic_bidi),
                    op::SPRM_C_F_CAPS => Some(&mut chp.is_all_caps),
                    op::SPRM_C_F_SMALL_CAPS => Some(&mut chp.is_small_caps),
                    op::SPRM_C_F_STRIKE => Some(&mut chp.is_strikethrough),
                    op::SPRM_C_F_D_STRIKE => Some(&mut chp.is_double_strikethrough),
                    op::SPRM_C_F_VANISH => Some(&mut chp.is_vanish),
                    _ => None,
                };
                if let Some(field) = field {
                    *field = Some(self.toggle(style.base_style, s.opcode));
                }
            }
            CharacterProperties::apply_sprm(&mut chp, &s, &mut repairs, &mut modifiers)?;
        }
        Ok((chp, underline, color))
    }
}

impl super::StyleDefinition {
    /// Whether keep-next, keep-lines and page-break-before are explicit.
    #[must_use]
    pub fn pagination_settings(&self) -> [bool; 3] {
        let mut flags = [false; 3];
        if let Some(Ok(group)) = self.paragraph_sprms().map(Grpprl::parse) {
            for s in group.iter() {
                match s.opcode {
                    op::SPRM_P_F_KEEP_FOLLOW => flags[0] = true,
                    op::SPRM_P_F_KEEP => flags[1] = true,
                    op::SPRM_P_F_PAGE_BREAK_BEFORE => flags[2] = true,
                    _ => {},
                }
            }
        }
        flags
    }
}
