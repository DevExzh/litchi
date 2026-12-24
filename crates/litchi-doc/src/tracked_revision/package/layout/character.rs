//! Direct character assignments that commute within a CHPX.

use super::{Result, RevisionEditor};
use crate::sprm::Grpprl;
use crate::sprm_operations as op;

// Follow Word's property index order. Keep both colour encodings in
// their original order and never cross a style, reset or unknown SPRM.
fn rank(opcode: u16) -> Option<u16> {
    match opcode {
        op::SPRM_C_ICO_HIGHLIGHT
        | op::SPRM_C_F_BOLD
        | op::SPRM_C_F_ITALIC
        | op::SPRM_C_F_STRIKE
        | op::SPRM_C_KUL
        | op::SPRM_C_ICO
        | op::SPRM_C_HPS
        | op::SPRM_C_HPS_KERN
        | op::SPRM_C_RG_FTC0
        | op::SPRM_C_RG_FTC1
        | op::SPRM_C_RG_FTC2
        | op::SPRM_C_F_BOLD_BI
        | op::SPRM_C_F_ITALIC_BI
        | op::SPRM_C_FTC_BI
        | op::SPRM_C_HPS_BI => Some(opcode & 0x1ff),
        op::SPRM_C_CV => Some(op::SPRM_C_ICO & 0x1ff),
        _ => None,
    }
}

pub(in crate::tracked_revision::package) fn ordered(group: &[u8]) -> Result<Vec<u8>> {
    let mut records = Vec::new();
    let mut start = 0;
    for sprm in Grpprl::parse(group)?.iter() {
        let bytes = &group[sprm.offset..sprm.offset + sprm.size];
        if let Some(key) = rank(sprm.opcode) {
            let pos = records[start..].partition_point(|&(k, _)| k <= key);
            records.insert(start + pos, (key, bytes));
        } else {
            records.push((0, bytes));
            start = records.len();
        }
    }
    let mut result = Vec::with_capacity(group.len());
    for (_, bytes) in records {
        result.extend_from_slice(bytes);
    }
    Ok(result)
}

impl RevisionEditor {
    // A body effect resolves against a single style cascade. Accept a
    // different order of independent assignments, never a different value.
    pub(super) fn same_run_properties(&self, start: u32, end: u32) -> Result<bool> {
        let groups = self.character_groups(start, end)?;
        for pair in groups.windows(2) {
            if pair[0] != pair[1] && ordered(pair[0])? != ordered(pair[1])? {
                return Ok(false);
            }
        }
        Ok(true)
    }
}

#[cfg(test)]
mod tests {
    use super::ordered;

    #[test]
    fn order_preserves_styles_and_paired_operands() {
        let bold = &[0x35, 8, 1][..];
        let italic = &[0x36, 8, 1][..];
        let style = &[0x30, 0x4a, 10, 0][..];
        let color = &[0x42, 0x2a, 6, 0x70, 0x68, 255, 0, 0, 0][..];
        let size = &[0x43, 0x4a, 30, 0][..];
        let input = [italic, style, size, color, bold].concat();
        let expected = [italic, style, bold, color, size].concat();
        assert_eq!(ordered(&input).unwrap(), expected);
        assert_eq!(ordered(&expected).unwrap(), expected);
    }
}
