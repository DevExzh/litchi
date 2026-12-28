//! Word materializes paragraph and character defaults in paragraph styles
//! without a parent. Compare the original operands before editing any root.

use super::{
    CharacterValue, INVALID, Result, StyleDefinition, StyleEdits, StyleKind, StyleSheet,
    StyleUpdate,
};
use crate::sprm::Grpprl;
use crate::sprm_operations as op;

fn roots(sheet: &StyleSheet) -> impl Iterator<Item = &StyleDefinition> {
    sheet
        .styles()
        .iter()
        .flatten()
        .filter(|s| s.kind == StyleKind::Paragraph && s.base_style.is_none())
}

// Only these settings are projected from paragraph roots. The first
// opcode is the one used by the setter. Compare its compatibility operands
// as well, including presence: an absent value and an explicit one need
// not follow the same future changes.
static PROPERTIES: &[(&str, &[u16])] = &[
    ("docDefaults.fontSize", &[op::SPRM_C_HPS]),
    ("docDefaults.color", &[op::SPRM_C_ICO, op::SPRM_C_CV]),
    ("docDefaults.bold", &[op::SPRM_C_F_BOLD]),
    ("docDefaults.italic", &[op::SPRM_C_F_ITALIC]),
    ("docDefaults.rtl", &[op::SPRM_P_F_BI_DI]),
    (
        "docDefaults.alignment",
        &[op::SPRM_P_JC_LOGICAL, op::SPRM_P_JC],
    ),
    (
        "docDefaults.spaceBefore",
        &[
            op::SPRM_P_DYA_BEFORE,
            op::SPRM_P_DYL_BEFORE,
            op::SPRM_P_F_DYA_BEFORE_AUTO,
        ],
    ),
    (
        "docDefaults.spaceAfter",
        &[
            op::SPRM_P_DYA_AFTER,
            op::SPRM_P_DYL_AFTER,
            op::SPRM_P_F_DYA_AFTER_AUTO,
        ],
    ),
    ("docDefaults.lineSpacing", &[op::SPRM_P_DYA_LINE]),
    ("autoSpaceDE", &[op::SPRM_P_F_AUTO_SPACE_DE]),
    ("autoSpaceDN", &[op::SPRM_P_F_AUTO_SPACE_DN]),
    ("kinsoku", &[op::SPRM_P_F_KINSOKU]),
    ("overflowPunct", &[op::SPRM_P_F_OVERFLOW_PUNCT]),
];

// Decode each group once. Keep the last operand of every encoding.
type Operands<'a> = [[Option<&'a [u8]>; 3]; PROPERTIES.len()];
fn operands(style: &StyleDefinition) -> Option<Operands<'_>> {
    let mut values = [[None; 3]; PROPERTIES.len()];
    // Older records can end after the paragraph group. An absent
    // group contributes no settings to the other property family.
    for group in [style.character_properties(), style.paragraph_sprms()]
        .into_iter()
        .flatten()
    {
        for s in Grpprl::parse(group).ok()?.iter() {
            for (value, (_, ops)) in values.iter_mut().zip(PROPERTIES) {
                if let Some(i) = ops.iter().position(|&op| op == s.opcode) {
                    value[i] = Some(s.operand_bytes());
                    break;
                }
            }
        }
    }
    Some(values)
}

impl StyleSheet {
    /// Properties for which the paragraph roots disagree. Binary Word
    /// carries no separate default for these values, so a reader cannot
    /// distinguish a default from a style's own override.
    #[must_use]
    pub fn conflicting_defaults(&self) -> Vec<&'static str> {
        let mut others = roots(self)
            .filter(|s| s.index != self.default_paragraph_style())
            .peekable();
        if others.peek().is_none() {
            return Vec::new();
        }
        let normal = self.get(self.default_paragraph_style()).and_then(operands);
        let mut conflict = [false; PROPERTIES.len()];
        for other in others {
            let (Some(base), Some(values)) = (&normal, operands(other)) else {
                conflict.fill(true);
                break;
            };
            for (i, value) in values.iter().enumerate() {
                conflict[i] |= base[i] != *value;
            }
        }
        PROPERTIES
            .iter()
            .zip(conflict)
            .filter_map(|(&(name, _), diff)| diff.then_some(name))
            .collect()
    }

    /// Normal is the fixed default paragraph style. Other parentless
    /// styles never replace it, even if they inherit a stylesheet font.
    #[must_use]
    pub const fn default_paragraph_style(&self) -> u16 {
        0
    }
}

impl StyleEdits<'_> {
    pub(super) fn apply_roots(
        &mut self,
        source: u16,
        change: &StyleUpdate<'_>,
        line: Option<i16>,
    ) -> Result<bool> {
        let other = roots(&self.sheet)
            .filter(|s| s.index != source)
            .map(|s| s.index)
            .collect::<Vec<_>>();
        if !other.is_empty() {
            let conflicts = self.sheet.conflicting_defaults();
            for &(name, ops) in PROPERTIES {
                if conflicts.contains(&name)
                    && (change
                        .character
                        .iter()
                        .any(|v| v.property().opcodes().first() == ops.first())
                        || change
                            .paragraph
                            .iter()
                            .any(|v| v.opcodes().first() == ops.first())
                        || (line.is_some() && ops[0] == op::SPRM_P_DYA_LINE))
                {
                    self.property = Some(name);
                    return Err(INVALID);
                }
            }
        }
        let emphasis = change
            .character
            .iter()
            .any(|v| matches!(v, CharacterValue::Bold(_) | CharacterValue::Italic(_)));
        if other.is_empty() && !emphasis {
            return self.stage_style(source, change, line, true, &[]);
        }
        // A failed item must not publish an earlier root in a settings batch.
        let before = self.sheet.clone();
        let result = (|| {
            let mut changed = self.stage_style(source, change, line, true, &[])?;
            for index in other {
                changed |= self.stage_style(index, change, line, true, &[])?;
            }
            if changed && emphasis {
                let effects = deltas(&before, &mut self.sheet)?;
                if let Err(mask) = self.edit.editor.preserve_emphasis(&effects, &before) {
                    self.property = Some(if mask & 1 != 0 {
                        "docDefaults.bold"
                    } else {
                        "docDefaults.italic"
                    });
                    return Err(INVALID);
                }
            }
            Ok(changed)
        })();
        if result.is_err() {
            self.sheet = before;
        }
        result
    }
}

// Each bit means the corresponding inherited toggle changed. A direct
// operand stops propagation at that style, including a relative operand
// which must be complemented against the new parent.
const EMPHASIS: [u16; 2] = [op::SPRM_C_F_BOLD, op::SPRM_C_F_ITALIC];

fn deltas(before: &StyleSheet, after: &mut StyleSheet) -> Result<Vec<u8>> {
    let mut changes = vec![None; before.styles().len()];
    let mut path = Vec::new();
    for style in before
        .styles()
        .iter()
        .flatten()
        .filter(|s| s.kind == StyleKind::Paragraph)
    {
        let mut node = style;
        let mut mask = loop {
            if let Some(mask) = changes[usize::from(node.index)] {
                break mask;
            }
            let Some(parent) = node.base_style else {
                let mut mask = 0;
                for (i, op) in EMPHASIS.iter().enumerate() {
                    let at = Some(node.index);
                    if before.toggle(&[], at, *op) != after.toggle(&[], at, *op) {
                        mask |= 1 << i;
                    }
                }
                changes[usize::from(node.index)] = Some(mask);
                break mask;
            };
            path.push(node);
            if path.len() > changes.len() {
                return Err(INVALID);
            }
            node = before.get(parent).ok_or(INVALID)?;
        };
        while let Some(child) = path.pop() {
            if mask != 0 {
                let group = child.character_properties().ok_or(INVALID)?;
                let mut patched = None;
                // Only the last operand of a repeated property controls the style.
                for r in crate::parts::styles::modifiers(group)
                    .ok_or(INVALID)?
                    .iter()
                    .rev()
                {
                    let Some(bit) = EMPHASIS.iter().position(|op| *op == r.opcode) else {
                        continue;
                    };
                    if mask & (1 << bit) != 0 && matches!(r.operand_byte(), Some(0x80 | 0x81)) {
                        let record = patched.get_or_insert_with(|| child.raw_std.clone());
                        let base = usize::from(before.header().stdf_size);
                        let name = usize::from(super::word(record, base));
                        let pap = child.paragraph_properties().ok_or(INVALID)?.len();
                        let start = base + 4 + 2 * name + 2 + pap + pap % 2 + 2;
                        *record.get_mut(start + r.offset + 2).ok_or(INVALID)? ^= 1;
                    }
                    mask &= !(1 << bit);
                }
                if let Some(record) = patched {
                    after
                        .stage_record(child.index, record, None, None)
                        .map_err(super::Error::Invalid)?;
                }
            }
            changes[usize::from(child.index)] = Some(mask);
        }
    }
    Ok(changes.into_iter().map(Option::unwrap_or_default).collect())
}
