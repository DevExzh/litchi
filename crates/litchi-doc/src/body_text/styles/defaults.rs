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
                .is_some_and(|g| g.iter().any(|r| r.opcode == op::SPRM_C_RG_FTC0))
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
        if other.is_empty() {
            return self.stage_style(source, change, line, true);
        }
        // A failed item must not publish an earlier root in a settings batch.
        let before = self.sheet.clone();
        let changes = self.changes;
        let result = self.update_roots(&before, source, change, line, &other);
        if result.is_err() {
            self.sheet = before;
            self.changes = changes;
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
            let edited = self.stage_style(index, &update, line, true)?;
            changed |= edited;
            self.changes -= usize::from(edited);
        }
        let primary = self.stage_style(source, change, line, true)?;
        if changed && !primary {
            self.changes += 1;
        }
        Ok(changed || primary)
    }
}
