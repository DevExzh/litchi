//! Word materializes paragraph and character defaults in paragraph styles
//! without a parent. Compare the original operands before editing any root.

use super::{
    CharacterValue, INVALID, ParagraphValue, Result, StyleDefinition, StyleEdits, StyleKind,
    StyleSheet, StyleUpdate,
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

impl StyleSheet {
    /// The paragraph style carrying the document defaults in a Word export.
    /// Word puts the font slots in STSHI. When Normal has its own face, a
    /// parentless paragraph style still using STSHI supplies the defaults.
    #[must_use]
    pub fn default_paragraph_style(&self) -> u16 {
        let has_face = |s: &StyleDefinition| {
            s.character_properties()
                .and_then(|g| Grpprl::parse(g).ok())
                .is_some_and(|g| {
                    g.iter().any(|r| {
                        matches!(
                            r.opcode,
                            op::SPRM_C_RG_FTC0
                                | op::SPRM_C_RG_FTC1
                                | op::SPRM_C_RG_FTC2
                                | op::SPRM_C_FTC_BI
                        )
                    })
                })
        };
        if self.get(0).is_some_and(has_face) {
            return roots(self).find(|s| !has_face(s)).map_or(0, |s| s.index);
        }
        0
    }
}

fn matches(a: Option<&[u8]>, b: Option<&[u8]>, ops: &[u16]) -> bool {
    let (Ok(a), Ok(b)) = (
        Grpprl::parse(a.unwrap_or_default()),
        Grpprl::parse(b.unwrap_or_default()),
    ) else {
        return false;
    };
    let relevant = |r: &crate::sprm::SprmRef<'_>| ops.contains(&r.opcode);
    a.iter()
        .filter(relevant)
        .map(|x| (x.opcode, x.operand_bytes()))
        .eq(b
            .iter()
            .filter(relevant)
            .map(|x| (x.opcode, x.operand_bytes())))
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
        let emphasis = change
            .character
            .iter()
            .any(|v| matches!(v, CharacterValue::Bold(_) | CharacterValue::Italic(_)));
        if other.is_empty() && !emphasis {
            return self.stage_style(source, change, line, true);
        }
        // A failed item must not publish an earlier root in a settings batch.
        let before = self.sheet.clone();
        let result = self
            .update_roots(&before, source, change, line, &other)
            .and_then(|changed| {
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
            });
        if result.is_err() {
            self.sheet = before;
        }
        result
    }

    fn update_roots(
        &mut self,
        before: &StyleSheet,
        source: u16,
        change: &StyleUpdate<'_>,
        line: Option<i16>,
        other: &[u16],
    ) -> Result<bool> {
        let base = before.get(source).ok_or(INVALID)?;
        let mut changed = false;
        for &index in other {
            let current = before.get(index).ok_or(INVALID)?;
            let same_pap = |ops| matches(base.paragraph_sprms(), current.paragraph_sprms(), ops);
            let character = change
                .character
                .iter()
                .copied()
                .filter(|v: &CharacterValue<'_>| {
                    matches(
                        base.character_properties(),
                        current.character_properties(),
                        v.property().opcodes(),
                    )
                })
                .collect::<Vec<_>>();
            let paragraph = change
                .paragraph
                .iter()
                .copied()
                .filter(|v: &ParagraphValue| same_pap(v.opcodes()))
                .collect::<Vec<_>>();
            let line = line.filter(|_| same_pap(&[op::SPRM_P_DYA_LINE]));
            if character.is_empty() && paragraph.is_empty() && line.is_none() {
                continue;
            }
            let update = StyleUpdate {
                character: &character,
                paragraph: &paragraph,
                ..Default::default()
            };
            changed |= self.stage_style(index, &update, line, true)?;
        }
        changed |= self.stage_style(source, change, line, true)?;
        Ok(changed)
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
                        .stage_record(child.index, record, None)
                        .map_err(super::Error::Invalid)?;
                }
            }
            changes[usize::from(child.index)] = Some(mask);
        }
    }
    Ok(changes.into_iter().map(Option::unwrap_or_default).collect())
}
