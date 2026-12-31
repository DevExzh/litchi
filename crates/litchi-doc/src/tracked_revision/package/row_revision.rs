//! Keep the compatibility row and the table properties Word reads in sync.
use super::{
    Result, RevisionEditor, RevisionKind, corrupted, restore_before_wall, retain_sprms,
    revision_opcodes, split_transform_papx, strict_sprms, u16_at,
};
use crate::parts::pap_bin_table::SPRM_P_TABLE_PROPS_LEGACY;
use crate::sprm_operations::{SPRM_P_TABLE_PROPS, SPRM_T_WALL};

impl RevisionEditor {
    pub(super) fn review_row(&mut self, intervals: &[(u32, u32)], reject: bool) -> Result<()> {
        let data = self
            .pending_data
            .as_deref()
            .or_else(|| self.package.stream(&self.data_path))
            .unwrap_or_default();
        let mut appended = Vec::new();
        split_transform_papx(&mut self.papx, intervals, |grp| {
            review(grp, data, &mut appended, reject)
        })?;
        if !appended.is_empty() {
            self.data_mut().extend_from_slice(&appended);
        }
        self.rewrite_papx()
    }
}

fn review(grp: &[u8], data: &[u8], appended: &mut Vec<u8>, reject: bool) -> Result<Vec<u8>> {
    let marks = revision_opcodes(RevisionKind::TableRowFormatting, true);
    let apply = |body: &[u8]| {
        if reject {
            restore_before_wall(body, SPRM_T_WALL, &marks)
        } else {
            retain_sprms(body, &marks)
        }
    };
    let (style, body) = grp
        .split_at_checked(2)
        .ok_or_else(|| corrupted("truncated PAPX style"))?;
    let mut after = apply(body)?;
    for prl in strict_sprms(&after)? {
        if !matches!(prl.opcode, SPRM_P_TABLE_PROPS | SPRM_P_TABLE_PROPS_LEGACY) {
            continue;
        }
        let offset =
            prl.operand_dword()
                .ok_or_else(|| corrupted("missing table properties offset"))? as usize;
        let bytes = data
            .get(offset..)
            .ok_or_else(|| corrupted("missing table properties"))?;
        let old = super::slice(bytes, 2, u32::from(u16_at(bytes, 0)?), "table properties")?;
        let new = apply(old)?;
        if old == new {
            continue;
        }
        // Other rows can still reference the original PrcData.
        let size =
            u16::try_from(new.len()).map_err(|_| corrupted("table properties exceed u16"))?;
        let at = data
            .len()
            .checked_add(appended.len())
            .and_then(|n| u32::try_from(n).ok())
            .filter(|n| n.checked_add(2 + u32::from(size)).is_some())
            .ok_or_else(|| corrupted("table properties exceed the Data stream"))?;
        appended.extend(size.to_le_bytes());
        appended.extend(new);
        after[prl.offset + 2..prl.offset + 6].copy_from_slice(&at.to_le_bytes());
    }
    Ok([style, &after].concat())
}

#[test]
fn row_review_repoints_only_the_selected_primary_list() {
    let prefix = [0x16, 0x24, 1, 0x17, 0x24, 1, 0x49, 0x66, 1, 0, 0, 0];
    let revision = [0x67, 0xd6, 7, 1, 0, 0, 0, 0, 0, 0, 0x68, 0x36, 1];
    let header = [0x04, 0x34, 1];
    let row = [&prefix[..], &revision, &header].concat();
    let data = [&(row.len() as u16).to_le_bytes()[..], &row].concat();
    let grp = [&[0, 0, 0x6b, 0x64, 0, 0, 0, 0][..], &row].concat();
    for reject in [true, false] {
        let mut appended = Vec::new();
        let edited = review(&grp, &data, &mut appended, reject).unwrap();
        let expected = if reject {
            prefix.to_vec()
        } else {
            [&prefix[..], &header].concat()
        };
        assert_eq!(&edited[4..8], &(data.len() as u32).to_le_bytes());
        assert_eq!(&edited[8..], expected);
        assert_eq!(&appended[2..], expected);
        assert_eq!(&data[2..], row);
    }
}
