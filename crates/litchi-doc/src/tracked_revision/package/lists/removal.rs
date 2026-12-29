//! Keep list template slots and the signed, one-based sprmPIlfo operands
//! aligned with the surviving list records, including inherited numbering.

use super::super::{Result, RevisionEditor, append_table_block, corrupted, u16_at, u32_at};
use super::{INSTANCES, TEMPLATES};
use crate::parts::pap_bin_table::SPRM_P_TABLE_PROPS_LEGACY;
use crate::parts::styles::StyleKind;
use crate::sprm_operations as op;
use crate::tracked_revision::codec::papx_grpprl;

impl RevisionEditor {
    pub(super) fn remove_templates(&mut self, removed: &[usize]) -> Result<()> {
        if removed.is_empty() {
            return Ok(());
        }
        let Some(bytes) = self.table_slice(TEMPLATES)? else {
            return Ok(());
        };
        // Preserve each SttbRgtplc entry verbatim. Word files can repeat
        // template codes that the authoring API requires to be unique.
        if u16_at(bytes, 0)? != u16::MAX {
            return Err(corrupted(
                "the DOC list template table has no extended header",
            ));
        }
        let count = u16_at(bytes, 2)?;
        let extra = usize::from(u16_at(bytes, 4)?);
        let mut rest = &bytes[6..];
        let mut codes = Vec::new();
        for _ in 0..count {
            let units = u16_at(rest, 0)?;
            let len = if units == u16::MAX {
                0
            } else {
                usize::from(units) * 2
            };
            let (entry, tail) = rest
                .split_at_checked(2 + len + extra)
                .ok_or_else(|| corrupted("truncated DOC list template entry"))?;
            codes.push(entry);
            rest = tail;
        }
        for &index in removed {
            if index < codes.len() {
                codes.remove(index);
            }
        }
        if codes.len() == usize::from(count) {
            return Ok(());
        }
        let mut output = bytes[..6].to_vec();
        output[2..4].copy_from_slice(&(codes.len() as u16).to_le_bytes());
        for entry in codes {
            output.extend_from_slice(entry);
        }
        output.extend_from_slice(rest);
        append_table_block(&mut self.word, &mut self.table, TEMPLATES, &output)
    }

    pub(super) fn renumber_instances(&mut self, removed: &[usize]) -> Result<()> {
        if removed.is_empty() {
            return Ok(());
        }
        let Some(bytes) = self.table_slice(INSTANCES)? else {
            return Ok(());
        };
        // New instances only append. Only the original ones can have users.
        // 0x07ff and higher are reserved, including the no-list sentinel.
        let count = (u32_at(bytes, 0)? as usize).min(0x07fe);
        let mut surviving: Vec<_> = (1..=count).collect();
        for &index in removed {
            if index < surviving.len() {
                surviving.remove(index);
            }
        }
        if surviving.len() == count {
            return Ok(());
        }
        let mut map = vec![0; count + 1];
        for (position, old) in surviving.into_iter().enumerate() {
            map[old] = (position + 1) as i16;
        }
        let mut refs = References {
            map,
            ..Default::default()
        };
        self.renumber_styles(&mut refs)?;
        let mut changed = false;
        for i in 0..self.papx.len() {
            let bytes = &self.papx[i].grpprl[2..];
            if let Some(after) = refs.remap(bytes, self.data(), 0)? {
                self.papx[i].grpprl[2..].copy_from_slice(&after);
                changed = true;
            }
        }
        if !refs.appended.is_empty() {
            self.data_mut().extend_from_slice(&refs.appended);
        }
        if changed {
            self.rewrite_papx()?;
        }
        Ok(())
    }

    fn renumber_styles(&mut self, refs: &mut References) -> Result<()> {
        let Some(source) = self.table_slice(1)? else {
            return Ok(());
        };
        let sheet = self.stylesheet()?;
        let base = usize::from(sheet.header().stdf_size);
        let mut offset = 2 + usize::from(u16_at(source, 0)?);
        let mut replacement = None;
        for slot in sheet.styles() {
            offset += 2;
            let Some(style) = slot else { continue };
            let start = offset;
            let record = &style.raw_std;
            offset += record.len().next_multiple_of(2);
            let pap = match style.kind {
                StyleKind::Character => continue,
                StyleKind::Paragraph | StyleKind::Numbering => 0,
                StyleKind::Table => 1,
            };
            // Skip Xstz and the preceding length-prefixed, word-aligned UPXs.
            let mut at = base + 4 + 2 * usize::from(u16_at(record, base)?);
            for i in 0..style.property_sets.len() {
                let size = usize::from(u16_at(record, at)?);
                let data = at + 2;
                at = data + size.next_multiple_of(2);
                let (mut pos, len) = if i == pap {
                    (data, size)
                } else if i == 2 && style.kind == StyleKind::Paragraph {
                    // Previous paragraph properties follow LPUpxRm.
                    (data + 10, usize::from(u16_at(record, data + 8)?))
                } else {
                    continue;
                };
                let bytes = record
                    .get(pos..pos + len)
                    .ok_or_else(|| corrupted("truncated list style"))?;
                // Word also stores a zero style index in the No List UPX.
                let group = if bytes.starts_with(&style.index.to_le_bytes())
                    || style.kind == StyleKind::Numbering && bytes.starts_with(&[0, 0])
                {
                    pos += 2;
                    &bytes[2..]
                } else {
                    bytes
                };
                if let Some(after) = refs.remap(group, self.data(), 0)? {
                    let output = replacement.get_or_insert_with(|| source.to_vec());
                    output[start + pos..start + pos + after.len()].copy_from_slice(&after);
                }
            }
        }
        if let Some(bytes) = replacement {
            append_table_block(&mut self.word, &mut self.table, 1, &bytes)?;
        }
        Ok(())
    }
}

#[derive(Default)]
struct References {
    map: Vec<i16>,
    // Multiple marks can share a PrcData. Copy each changed block once.
    offsets: std::collections::HashMap<u32, u32>,
    appended: Vec<u8>,
}

impl References {
    fn remap(&mut self, bytes: &[u8], data: &[u8], depth: usize) -> Result<Option<Vec<u8>>> {
        if depth >= 64 {
            return Err(corrupted("too many nested paragraph property groups"));
        }
        let mut result = None;
        for sprm in papx_grpprl(bytes)?.iter() {
            let at = sprm.offset + 2;
            match sprm.opcode {
                op::SPRM_P_ILFO => {
                    let old = sprm
                        .operand_i16()
                        .ok_or_else(|| corrupted("missing list number"))?;
                    let id = usize::from(old.unsigned_abs());
                    if let Some(&number) = self.map.get(id) {
                        let value = number * old.signum();
                        if old != value {
                            result.get_or_insert_with(|| bytes.to_vec())[at..at + 2]
                                .copy_from_slice(&value.to_le_bytes());
                        }
                    }
                },
                op::SPRM_P_CNF => {
                    let group = sprm
                        .operand_bytes()
                        .get(2..)
                        .ok_or_else(|| corrupted("missing conditional style"))?;
                    if let Some(after) = self.remap(group, data, depth + 1)? {
                        let end = sprm.offset + sprm.size;
                        result.get_or_insert_with(|| bytes.to_vec())[end - group.len()..end]
                            .copy_from_slice(&after);
                    }
                },
                op::SPRM_P_HUGE_PAPX | op::SPRM_P_TABLE_PROPS | SPRM_P_TABLE_PROPS_LEGACY => {
                    let old = u32_at(bytes, at)?;
                    let offset = self.external(data, old, depth)?;
                    if old != offset {
                        result.get_or_insert_with(|| bytes.to_vec())[at..at + 4]
                            .copy_from_slice(&offset.to_le_bytes());
                    }
                },
                _ => {},
            }
        }
        Ok(result)
    }

    fn external(&mut self, data: &[u8], old: u32, depth: usize) -> Result<u32> {
        if let Some(&offset) = self.offsets.get(&old) {
            return Ok(offset);
        }
        let bytes = data
            .get(old as usize..)
            .ok_or_else(|| corrupted("missing external paragraph properties"))?;
        let size = u16_at(bytes, 0)?;
        let group = bytes
            .get(2..2 + usize::from(size))
            .ok_or_else(|| corrupted("truncated external paragraph properties"))?;
        let offset = if let Some(after) = self.remap(group, data, depth + 1)? {
            let start = data
                .len()
                .checked_add(self.appended.len())
                .and_then(|n| u32::try_from(n).ok())
                .filter(|n| n.checked_add(2 + u32::from(size)).is_some())
                .ok_or_else(|| {
                    corrupted("external paragraph properties exceed the DOC Data stream")
                })?;
            self.appended.extend(size.to_le_bytes());
            self.appended.extend_from_slice(&after);
            start
        } else {
            old
        };
        self.offsets.insert(old, offset);
        Ok(offset)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn signed_numbers_in_conditional_and_shared_properties_keep_their_sign() {
        let mut refs = References {
            map: vec![0, 0, 1],
            ..Default::default()
        };
        // A conditional style carries a negative reference to instance two,
        // a direct reference to instance one and the no-list sentinel.
        let mut body = op::SPRM_P_CNF.to_le_bytes().to_vec();
        body.extend([14, 1, 0]);
        for id in [-2i16, 1, -2047] {
            body.extend(op::SPRM_P_ILFO.to_le_bytes());
            body.extend(id.to_le_bytes());
        }
        let mut data = (body.len() as u16).to_le_bytes().to_vec();
        data.extend(&body);
        let mut pointer = op::SPRM_P_HUGE_PAPX.to_le_bytes().to_vec();
        pointer.extend([0; 4]);
        let mut changed = pointer.clone();
        changed[2..].copy_from_slice(&(data.len() as u32).to_le_bytes());
        for _ in 0..2 {
            assert_eq!(
                refs.remap(&pointer, &data, 0).unwrap().as_ref(),
                Some(&changed)
            );
        }
        data[9..11].copy_from_slice(&(-1i16).to_le_bytes());
        data[13..15].fill(0);
        assert_eq!(refs.appended, data);
    }
}
