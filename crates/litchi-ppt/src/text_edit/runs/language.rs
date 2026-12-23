//! Primary proofing languages in TextSpecialInfoAtom ([MS-PPT] 2.9.54).
//! The spelling runs are independent of the character-format runs.

mod locale;
pub use locale::TextLanguage;

use std::ops::Range;

use super::{Error, Refusal, Result, TextRuns};
use crate::{RecordType, TextSIException, record_wire as wire};

const SPECIAL: u16 = RecordType::TextSpecInfoAtom as u16;

fn malformed() -> Error {
    Error::Refused(Refusal::DependencyClosure)
}

/// Walk the exact exception bytes so an edit also preserves ignored mask bits.
fn visit(
    record: &[u8],
    units: usize,
    emit: &mut dyn FnMut(Range<usize>, Option<u16>, &[u8]),
) -> Result<()> {
    if wire::record_version(record)? != 0 || wire::record_instance(record)? != 0 {
        return Err(malformed());
    }
    let mut data = wire::payload(record)?;
    let mut start = 0usize;
    while !data.is_empty() {
        let (count, rest) = data.split_first_chunk::<4>().ok_or_else(malformed)?;
        let count = u32::from_le_bytes(*count) as usize;
        let end = start.checked_add(count).ok_or_else(malformed)?;
        if count == 0 || end > units + 1 {
            return Err(malformed());
        }
        let (si, len) = TextSIException::parse_prefix(rest)?;
        emit(start..end, si.language(), &rest[..len]);
        data = &rest[len..];
        start = end;
    }
    // PowerPoint includes the implicit final paragraph mark. Other
    // producers stop at the last stored text unit. Keep either convention.
    if start < units {
        return Err(malformed());
    }
    Ok(())
}

pub(super) fn read(records: &[&[u8]], units: usize) -> Option<Vec<(usize, Option<u16>)>> {
    let mut atoms = records
        .iter()
        .filter(|r| wire::record_type(r).ok() == Some(SPECIAL));
    let record = atoms.next()?;
    if atoms.next().is_some() {
        return None;
    }
    let mut runs = Vec::new();
    visit(record, units, &mut |span, id, _| {
        runs.push((span.end, id));
    })
    .ok()?;
    if let Some(last) = runs.last_mut() {
        last.0 = units + 1;
    }
    Some(runs)
}

impl TextRuns {
    /// Explicit primary language tag shared by the UTF-16 range.
    /// Mixed, missing and unreadable special information yields no language.
    #[must_use]
    pub fn language(&self, range: Range<usize>) -> Option<&'static str> {
        let first = self
            .languages
            .partition_point(|&(end, _)| end <= range.start);
        let runs = self.languages.get(first..)?;
        let language = runs.first()?.1?;
        for &(end, value) in runs {
            if value != Some(language) {
                return None;
            }
            if end >= range.end {
                return TextLanguage::tag(language).filter(|_| !range.is_empty());
            }
        }
        None
    }
}

fn emit(data: &mut Vec<u8>, count: usize, exception: &[u8]) {
    if count != 0 {
        data.extend_from_slice(&(count as u32).to_le_bytes());
        data.extend_from_slice(exception);
    }
}

pub(crate) fn rewrite(
    records: &[&[u8]],
    range: Range<usize>,
    language: TextLanguage,
) -> Result<Option<Vec<u8>>> {
    let language = language.id();
    let units = super::text_units(records)?;
    let mut old = None;
    let mut insert = records.len();
    for (i, record) in records.iter().enumerate() {
        let kind = wire::record_type(record)?;
        if kind == SPECIAL && old.replace(i).is_some() {
            return Err(malformed());
        }
        // [MS-PPT] 2.9.76 places the atom after fields and bookmarks.
        if kind == RecordType::InteractiveInfo as u16 || kind == RecordType::TextRulerAtom as u16 {
            insert = insert.min(i);
        }
    }
    let mut data = Vec::new();
    let mut changed = false;
    let mut selected = false;
    let mut split = |span: Range<usize>, id: Option<u16>, raw: &[u8]| {
        let start = span.start.max(range.start);
        let end = span.end.min(range.end);
        selected |= start < end;
        if start >= end || id == Some(language) {
            emit(&mut data, span.len(), raw);
            return;
        }
        changed = true;
        emit(&mut data, start - span.start, raw);
        // [MS-PPT] 2.9.32 puts lid between optional spellInfo and altLid.
        let at = 4 + 2 * usize::from(raw[0] & 1);
        data.extend_from_slice(&((end - start) as u32).to_le_bytes());
        data.push(raw[0] | 2);
        data.extend_from_slice(&raw[1..at]);
        data.extend_from_slice(&language.to_le_bytes());
        data.extend_from_slice(&raw[at + 2 * usize::from(id.is_some())..]);
        emit(&mut data, span.end - end, raw);
    };
    if let Some(index) = old {
        visit(records[index], units, &mut split)?;
    } else {
        split(0..units + 1, None, &[0; 4]);
    }
    if !selected {
        return Err(malformed());
    }
    if !changed {
        return Ok(None);
    }
    let at = old.unwrap_or(insert);
    let mut result = records[..at].concat();
    result.extend_from_slice(&wire::encode(SPECIAL, 0, 0, &data)?);
    for record in &records[at + usize::from(old.is_some())..] {
        result.extend_from_slice(record);
    }
    Ok(Some(result))
}

/// Recognize a single inserted or removed atom in a slide-list outline.
pub(crate) fn valid_insertion(records: &[crate::Record], at: usize) -> bool {
    let Some(header) = records[..at].iter().rposition(|r| {
        matches!(
            r.record_type,
            RecordType::TextHeaderAtom | RecordType::SlidePersistAtom
        )
    }) else {
        return false;
    };
    if records[header].record_type != RecordType::TextHeaderAtom {
        return false;
    }
    let Ok(units) = crate::text_interaction::text_units_from_records(records[header..at].iter())
    else {
        return false;
    };
    crate::TextSpecialInfoRuns::parse_record(&records[at])
        .is_ok_and(|runs| runs.total_count() == u64::from(units) + 1)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn splitting_preserves_spelling_alternate_language_and_extensions() {
        let text = wire::encode(RecordType::TextBytesAtom as u16, 0, 0, b"abc").unwrap();
        // Spelling, ignored bit, alternate language, bidi, PP10, smart tags.
        let raw = [
            0x6d, 2, 0, 0, 2, 0, 9, 4, 1, 0, 3, 0, 0, 128, 1, 0, 0, 0, 7, 0, 0, 0,
        ];
        let lang = TextLanguage::from_tag("fr-FR").unwrap();
        for count in [3usize, 4] {
            let mut data = Vec::new();
            emit(&mut data, count, &raw);
            let si = wire::encode(SPECIAL, 0, 0, &data).unwrap();
            let bytes = rewrite(&[&text, &si], 1..2, lang).unwrap().unwrap();
            let records = wire::sequence(&bytes).unwrap();
            let mut expected = Vec::new();
            emit(&mut expected, 1, &raw);
            let mut edited = raw.to_vec();
            edited[0] |= 2;
            edited.splice(6..6, [0x0c, 4]);
            emit(&mut expected, 1, &edited);
            emit(&mut expected, count - 2, &raw);
            assert_eq!(wire::payload(records[1]).unwrap(), expected);
            assert_eq!(rewrite(&records, 1..2, lang).unwrap(), None);
        }
    }

    #[test]
    fn ambiguous_and_short_special_information_cannot_be_replaced() {
        let text = wire::encode(RecordType::TextBytesAtom as u16, 0, 0, b"abc").unwrap();
        let atom = |n| wire::encode(SPECIAL, 0, 0, &[n, 0, 0, 0, 0, 0, 0, 0]).unwrap();
        let lang = TextLanguage::from_tag("fr-FR").unwrap();
        for n in [0, 2, 5] {
            assert!(rewrite(&[&text, &atom(n)], 0..3, lang).is_err());
        }
        assert!(rewrite(&[&text, &atom(3), &atom(3)], 0..3, lang).is_err());
    }
}
