//! Note numbering is document-wide through Word 2000 ([MS-DOC] 2.7.2).
//! Some readers also use these fields for newer, single-section documents.
use super::{Error, Refusal, Result, SectionValue as V, invalid};
use crate::section::LayoutField as F;
use crate::tracked_revision::RevisionEditor;

pub(super) fn update(
    editor: &RevisionEditor,
    sections: usize,
    before: &[u8],
    values: &[V],
) -> Result<Option<Vec<u8>>> {
    let mut bytes = None;
    for &value in values {
        let (field, number) = match value {
            V::FootnotePosition(p) => (F::FootnotePosition, 1 + p as u16),
            V::FootnoteRestart(mode) => (F::FootnoteRestart, mode as u16),
            V::EndnoteRestart(mode) => (F::EndnoteRestart, mode as u16),
            V::FootnoteStart(n) => (F::FootnoteStart, n),
            V::EndnoteStart(n) => (F::EndnoteStart, n),
            V::FootnoteFormat(fmt) => (F::FootnoteFormat, fmt as u16),
            V::EndnoteFormat(fmt) => (F::EndnoteFormat, fmt as u16),
            V::EndnotesAtDocumentEnd(end) => (F::EndnotePosition, if end { 3 } else { 0 }),
            _ => continue,
        };
        let legacy = editor.document_wide_notes().map_err(Error::Invalid)?;
        if !legacy && matches!(field, F::FootnoteStart | F::EndnoteStart) {
            // Resolve restart against the entire request before writing.
            let restart = values.iter().find_map(|v| match v {
                V::FootnoteRestart(m) if field == F::FootnoteStart => Some(*m as u8),
                V::EndnoteRestart(m) if field == F::EndnoteStart => Some(*m as u8),
                _ => None,
            });
            let stored =
                crate::sprm::Grpprl::parse(before).map_err(|_framing| invalid("malformed SEPX"))?;
            let opcode = if field == F::FootnoteStart {
                0x303c
            } else {
                0x303e
            };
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
                return Err(Error::Refused(Refusal::InactiveNoteStart(field)));
            }
        }
        if sections > 1 && !legacy && field != F::EndnotePosition {
            continue;
        }
        let dop = editor.dop_bytes().map_err(Error::Invalid)?;
        let missing = || Error::Refused(Refusal::MissingLayoutField(field));
        let old = field.read(dop).ok_or_else(missing)?;
        if old == number {
            continue;
        }
        // A blank modern document has zeroed legacy numbering fields.
        // An implicit section default needs no repair until a note exists
        // for a compatibility reader to display.
        if !legacy
            && old == 0
            && matches!(
                (field, number),
                (F::FootnoteStart | F::EndnoteStart, 1) | (F::EndnoteFormat, 2)
            )
            && editor
                .story_range(if field == F::FootnoteStart { 1 } else { 5 })
                .is_ok_and(|(a, b)| a == b)
        {
            continue;
        }
        if sections > 1 {
            return Err(Error::Refused(Refusal::DocumentWideNote(field)));
        }
        if !field.write(bytes.get_or_insert_with(|| dop.to_vec()), number) {
            return Err(missing());
        }
    }
    Ok(bytes)
}
