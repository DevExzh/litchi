//! Writer compares a language to the direct value before a style selection.
//! A redundant assignment can leave the character style in control.
use super::FormatChecks as F;
use crate::package::Result;
use crate::parts::styles::{StyleKind, StyleSheet};
use crate::sprm::{Grpprl, SprmRef};
use crate::sprm_operations as op;

type Languages = [Option<u16>; 3];
const SCRIPTS: [F; 3] = [
    F::LATIN_LANGUAGE,
    F::EAST_ASIAN_LANGUAGE,
    F::COMPLEX_SCRIPT_LANGUAGE,
];

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(super) struct Proofing {
    pub displayed: Languages,
    selected: Languages,
    before: Languages,
    /// Scripts that still require a Writer-readable literal in this group.
    pub needs_literal: F,
}

// Classify by the stored opcode. Writer imports both 0x486d and 0x4873,
// but only 0x486e supplies an East Asian language. The other spellings
// cannot establish an effective assignment on their own.
fn script(opcode: u16) -> Option<(usize, bool)> {
    match opcode {
        op::SPRM_C_RG_LID0 | op::SPRM_C_RG_LID0_80 => Some((0, true)),
        op::SPRM_C_LID => Some((0, false)),
        op::SPRM_C_RG_LID1 => Some((1, true)),
        op::SPRM_C_RG_LID1_80 => Some((1, false)),
        op::SPRM_C_LID_BI => Some((2, true)),
        0x4a5f => Some((2, false)),
        _ => None,
    }
}

#[derive(Default)]
struct Layer {
    values: Languages,
    legacy: F,
}

impl Layer {
    fn apply(&mut self, group: &[u8]) -> Result<()> {
        for sp in Grpprl::parse(group)?.iter() {
            if let Some((slot, readable)) = script(sp.opcode) {
                if readable {
                    self.values[slot] = sp.operand_word();
                }
                if !readable || sp.opcode == op::SPRM_C_RG_LID0_80 {
                    self.legacy.insert(SCRIPTS[slot]);
                }
            }
        }
        Ok(())
    }

    fn style(
        &mut self,
        styles: Option<&StyleSheet>,
        index: Option<u16>,
        kind: StyleKind,
    ) -> Result<()> {
        if let Some((sheet, index)) = styles.zip(index)
            && let Some(style) = sheet.get(index).filter(|s| s.kind == kind)
        {
            for layer in sheet.style_chain(style) {
                if let Some(group) = layer.character_properties() {
                    self.apply(group)?;
                }
            }
        }
        Ok(())
    }
}

impl Proofing {
    pub(super) fn resolve(
        styles: Option<&StyleSheet>,
        paragraph: Option<u16>,
        group: &[u8],
        table: &[u8],
    ) -> Result<Self> {
        let mut inherited = Layer::default();
        if !table.is_empty() {
            inherited.apply(table)?;
        }
        inherited.style(styles, paragraph, StyleKind::Paragraph)?;
        let mut direct = inherited.values;
        let mut state = Self {
            displayed: direct,
            needs_literal: inherited.legacy,
            ..Self::default()
        };
        let mut legacy = inherited.legacy;
        for sp in Grpprl::parse(group)?.iter() {
            match sp.opcode {
                op::SPRM_C_ISTD => {
                    let mut selected = Layer::default();
                    selected.style(styles, sp.operand_word(), StyleKind::Character)?;
                    state.before = direct;
                    state.selected = selected.values;
                    state.displayed = std::array::from_fn(|i| state.selected[i].or(direct[i]));
                    legacy |= selected.legacy;
                    state.needs_literal = legacy;
                },
                0x2a32 | 0x2a33 => state.needs_literal = legacy,
                _ => state.apply(&sp, &mut direct, &mut legacy),
            }
        }
        Ok(state)
    }

    fn apply(&mut self, sp: &SprmRef<'_>, direct: &mut Languages, legacy: &mut F) {
        let Some((slot, readable)) = script(sp.opcode) else {
            return;
        };
        let flag = SCRIPTS[slot];
        if !readable || sp.opcode == op::SPRM_C_RG_LID0_80 {
            legacy.insert(flag);
        }
        self.needs_literal.insert(flag);
        if let Some(id) = sp.operand_word().filter(|_| readable) {
            direct[slot] = Some(id);
            if !self.masked(slot, id) {
                self.displayed[slot] = Some(id);
                if sp.opcode != op::SPRM_C_RG_LID0_80 {
                    self.needs_literal.remove(flag);
                }
            }
        }
    }

    pub(super) fn masked(&self, slot: usize, id: u16) -> bool {
        // With no stored default the importer's implicit language is not
        // provable from the paragraph. A conflicting selection is unsafe.
        self.selected[slot].is_some_and(|style| style != id)
            && self.before[slot].is_none_or(|before| before == id)
    }
}
