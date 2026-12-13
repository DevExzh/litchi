//! Writer keeps the direct language for each script separately from the
//! displayed character style. Reasserting the pre-selection value may
//! therefore leave the style in control, even across a plain reset.
use crate::package::Result;
use crate::parts::styles::{StyleKind, StyleSheet};
use crate::sprm::Grpprl;
use crate::sprm_operations as op;

type Languages = [Option<u16>; 3];

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(super) struct Proofing {
    pub(super) displayed: Languages,
    selected: Languages,
    before: Languages,
}

fn script(opcode: u16) -> Option<usize> {
    // Writer ignores the old sprmCLid, sprmCRgLid1_80 and the
    // nonstandard special-bit spelling of sprmCLidBi.
    match opcode {
        op::SPRM_C_RG_LID0 | op::SPRM_C_RG_LID0_80 => Some(0),
        op::SPRM_C_RG_LID1 => Some(1),
        op::SPRM_C_LID_BI => Some(2),
        _ => None,
    }
}

fn style_languages(
    styles: Option<&StyleSheet>,
    index: Option<u16>,
    kind: StyleKind,
) -> Result<Languages> {
    let mut values = [None; 3];
    if let Some((sheet, index)) = styles.zip(index)
        && let Some(style) = sheet.get(index).filter(|s| s.kind == kind)
    {
        for layer in sheet.style_chain(style) {
            if let Some(group) = layer.character_properties() {
                for sp in Grpprl::parse(group)?.iter() {
                    if let Some(slot) = script(sp.opcode) {
                        values[slot] = sp.operand_word();
                    }
                }
            }
        }
    }
    Ok(values)
}

impl Proofing {
    pub(super) fn resolve(
        styles: Option<&StyleSheet>,
        paragraph: Option<u16>,
        group: &[u8],
        table: &[u8],
    ) -> Result<Self> {
        let mut direct = style_languages(styles, paragraph, StyleKind::Paragraph)?;
        if !table.is_empty() {
            let mut defaults = [None; 3];
            for sp in Grpprl::parse(table)?.iter() {
                if let Some(i) = script(sp.opcode) {
                    defaults[i] = sp.operand_word();
                }
            }
            direct = std::array::from_fn(|i| direct[i].or(defaults[i]));
        }
        let mut state = Self {
            displayed: direct,
            ..Self::default()
        };
        for sp in Grpprl::parse(group)?.iter() {
            if sp.opcode == op::SPRM_C_ISTD {
                state.before = direct;
                state.selected = style_languages(styles, sp.operand_word(), StyleKind::Character)?;
                state.displayed = std::array::from_fn(|i| state.selected[i].or(direct[i]));
            } else if let Some(i) = script(sp.opcode)
                && let Some(id) = sp.operand_word()
            {
                direct[i] = Some(id);
                if !state.masked(i, id) {
                    state.displayed[i] = Some(id);
                }
            }
        }
        Ok(state)
    }

    pub(super) fn masked(&self, slot: usize, id: u16) -> bool {
        // With no stored default the importer's implicit language is not
        // provable from the paragraph. A conflicting selection is unsafe.
        self.selected[slot].is_some_and(|style| style != id)
            && self.before[slot].is_none_or(|before| before == id)
    }
}
