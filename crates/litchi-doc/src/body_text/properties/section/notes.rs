//! Note numbering is document-wide through Word 2000 ([MS-DOC] 2.7.2).
//! Some readers also use these fields for newer, single-section documents.
use super::{Error, Refusal, Result, SectionValue as V, invalid};
use crate::tracked_revision::RevisionEditor;

const INVALID: Error = Error::Refused(Refusal::InvalidProperty);

pub(super) fn update(
    editor: &RevisionEditor,
    sections: usize,
    before: &[u8],
    values: &[V],
) -> Result<Option<Vec<u8>>> {
    let mut bytes = None;
    for &value in values {
        // Offset, bit mask and replacement bits in DopBase or Dop97.
        let (at, mask, bits) = match value {
            V::FootnotePosition(p) => (0, 0x60, (1 + p as u16) << 5),
            V::FootnoteRestart(mode) => (2, 3, mode as u16),
            V::EndnoteRestart(mode) => (52, 3, mode as u16),
            V::FootnoteStart(n) => (2, 0xfffc, n << 2),
            V::EndnoteStart(n) => (52, 0xfffc, n << 2),
            V::FootnoteFormat(fmt) => (492, 0xffff, fmt as u16),
            V::EndnoteFormat(fmt) => (494, 0xffff, fmt as u16),
            V::EndnotesAtDocumentEnd(end) => (54, 3, if end { 3 } else { 0 }),
            _ => continue,
        };
        let dop = editor.dop_bytes().map_err(Error::Invalid)?;
        if mask == 0xfffc && dop.len() > 544 {
            // A section offset is ignored under non-continuous numbering.
            // Resolve restart against the entire request before writing.
            let restart = values.iter().find_map(|v| match v {
                V::FootnoteRestart(m) if at == 2 => Some(*m as u8),
                V::EndnoteRestart(m) if at == 52 => Some(*m as u8),
                _ => None,
            });
            let stored =
                crate::sprm::Grpprl::parse(before).map_err(|_framing| invalid("malformed SEPX"))?;
            let opcode = if at == 2 { 0x303c } else { 0x303e };
            if restart
                .or_else(|| {
                    stored
                        .iter()
                        .filter(|s| s.opcode == opcode)
                        .last()
                        .and_then(|s| s.operand_byte())
                })
                .unwrap_or_default()
                != 0
            {
                return Err(INVALID);
            }
        }
        if sections > 1 && dop.len() > 544 && at != 54 {
            continue;
        }
        let out = bytes.get_or_insert_with(|| dop.to_vec());
        let old = u16::from_le_bytes([out[at], out[at + 1]]);
        // A blank modern document has zeroed legacy numbering fields.
        // An implicit section default needs no repair until a note exists
        // for a compatibility reader to display.
        if dop.len() > 544
            && old & mask == 0
            && matches!((at, mask, bits), (2 | 52, 0xfffc, 4) | (494, 0xffff, 2))
            && editor
                .story_range(if at == 2 { 1 } else { 5 })
                .is_ok_and(|(a, b)| a == b)
        {
            continue;
        }
        let new = (old & !mask) | bits;
        if old != new && sections > 1 {
            return Err(INVALID);
        }
        out[at..at + 2].copy_from_slice(&new.to_le_bytes());
    }
    if let Some(dop) = bytes
        && dop != editor.dop_bytes().map_err(Error::Invalid)?
    {
        return Ok(Some(dop));
    }
    Ok(None)
}
