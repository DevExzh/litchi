//! Relative character toggles are evaluated against the parent style.
//! Keep absent properties absent in the direct style view.

use super::{StyleDefinition, StyleSheet};
use crate::parts::chp::CharacterProperties;
use crate::sprm::Grpprl;
use crate::sprm_operations as op;

impl StyleSheet {
    /// Whether a toggle is on after `group`, whose style follows `parent`.
    pub(crate) fn toggle(&self, group: &[u8], mut parent: Option<u16>, opcode: u16) -> bool {
        let mut group = Some(group);
        let mut invert = false;
        loop {
            if let Some(Ok(group)) = group.map(Grpprl::parse) {
                let last = group.iter().filter(|s| s.opcode == opcode).last();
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
        let source = style
            .character_properties()
            .ok_or_else(|| super::codec::corrupted("missing character group"))?;
        let mut bytes = std::borrow::Cow::Borrowed(source);
        let (mut underline, mut color) = (false, false);
        for s in Grpprl::parse(source)?.iter() {
            underline |= s.opcode == op::SPRM_C_KUL;
            color |= s.opcode == op::SPRM_C_ICO;
            // One-byte operands of the toggle class only.
            if s.opcode >> 13 == 0 && matches!(s.operand_byte(), Some(0x80 | 0x81)) {
                bytes.to_mut()[s.offset + 2] =
                    u8::from(self.toggle(source, style.base_style, s.opcode));
            }
        }
        Ok((CharacterProperties::from_sprm(&bytes)?, underline, color))
    }
}

impl StyleDefinition {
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
