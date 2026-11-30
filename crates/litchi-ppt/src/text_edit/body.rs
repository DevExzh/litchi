//! Rewrites of the records that annotate one text body when its text length
//! changes.
//!
//! A text body is a `TextHeaderAtom`, one text atom and the records that
//! describe the text by character position: an `OfficeArtClientTextbox`
//! payload (MS-PPT 2.9.76) or one text body of a `SlideListWithText`
//! container (MS-PPT 2.4.14.3). A replacement of the whole text takes the
//! formatting of the text's first paragraph and first character, as
//! `PowerPoint` does when the text is typed over; records whose ranges the
//! replacement would remove keep a typed refusal that names them.

use super::{Error, Refusal, Result, TextKind, drawing_payload, record_type};
use crate::consts::RecordType;
use crate::package::Error as PackageError;

/// `TextHeaderAtom.textType` `Tx_TYPE_OTHER` (MS-PPT 2.13.33), the text type
/// `PowerPoint` gives a text box or an `AutoShape` that is not a placeholder.
const TEXT_TYPE_OTHER: u32 = 4;

/// The annotation records seen after one text body's text atom.
///
/// Each formatting record may appear once: a second `StyleTextPropAtom`,
/// `TextSpecialInfoAtom`, `MasterTextPropAtom` or `TextRulerAtom` would
/// leave readers to choose between them.
#[derive(Default)]
pub(super) struct Annotations {
    style: bool,
    special_info: bool,
    master: bool,
    ruler: bool,
}

impl Annotations {
    /// The annotation record `record` rewritten for a text that changes from
    /// `old_units` to `new_units` UTF-16 positions.
    ///
    /// - `StyleTextPropAtom` (MS-PPT 2.9.44): one paragraph and one
    ///   character run keep their exceptions and are resized; several runs
    ///   collapse to the first paragraph run and the first character run.
    /// - `TextSpecialInfoAtom` (MS-PPT 2.9.54): runs that share their
    ///   language merge; otherwise the first run's language covers the text.
    /// - `MasterTextPropAtom` (MS-PPT 2.9.79): the first run's indent level
    ///   covers the text.
    /// - `TextRulerAtom` and an `InteractiveInfo` container hold no
    ///   character position and stay exact.
    /// - `TextInteractiveInfoAtom` (MS-PPT 2.9.57, 2.9.58): a range over the whole
    ///   text follows the text; a range over part of it would be removed.
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::TextRangeDependency`] for a record whose ranges
    /// the replacement removes (metacharacter fields, bookmarks, partial
    /// interactions, unreadable formatting runs) and
    /// [`Refusal::DependencyClosure`] for a repeated or unknown record.
    pub(super) fn resize(
        &mut self,
        record: &[u8],
        old_units: usize,
        new_units: usize,
    ) -> Result<Vec<u8>> {
        let kind = record_type(record)?;
        let refuse = |record: &'static str| Error::Refused(Refusal::TextRangeDependency { record });
        if kind == RecordType::StyleTextPropAtom as u16 {
            admit_once(&mut self.style)?;
            if let Ok(Some(resized)) =
                crate::StyleTextPropAtom::resize_single_run_record(record, old_units, new_units)
            {
                return Ok(resized);
            }
            crate::StyleTextPropAtom::collapse_to_first_runs_record(record, old_units, new_units)
                .ok_or_else(|| refuse("StyleTextPropAtom"))
        } else if kind == RecordType::TextSpecInfoAtom as u16 {
            admit_once(&mut self.special_info)?;
            if let Ok(Some(resized)) =
                crate::TextSpecialInfoRuns::resize_single_run_record(record, old_units, new_units)
            {
                return Ok(resized);
            }
            crate::TextSpecialInfoRuns::collapse_to_first_run_record(record, new_units)
                .ok_or_else(|| refuse("TextSpecialInfoAtom"))
        } else if kind == RecordType::MasterTextPropAtom as u16 {
            admit_once(&mut self.master)?;
            crate::MasterTextPropLevels::collapse_to_first_run_record(record, new_units)
                .ok_or_else(|| refuse("MasterTextPropAtom"))
        } else if kind == RecordType::TextRulerAtom as u16 {
            admit_once(&mut self.ruler)?;
            Ok(record.to_vec())
        } else if kind == RecordType::InteractiveInfo as u16 {
            Ok(record.to_vec())
        } else if kind == RecordType::TextInteractiveInfoAtom as u16 {
            resize_interaction_range(record, old_units, new_units)
                .ok_or_else(|| refuse("TextInteractiveInfoAtom"))
        } else if let Some(name) = positioned_record_name(kind) {
            Err(refuse(name))
        } else {
            Err(Error::Refused(Refusal::DependencyClosure))
        }
    }
}

fn admit_once(seen: &mut bool) -> Result<()> {
    if std::mem::replace(seen, true) {
        return Err(Error::Refused(Refusal::DependencyClosure));
    }
    Ok(())
}

/// The name of a record that pins data to character positions of the text
/// it annotates: a metacharacter field (MS-PPT 2.9.47 to 2.9.52) or a
/// bookmark (MS-PPT 2.9.53).
pub(super) fn positioned_record_name(kind: u16) -> Option<&'static str> {
    [
        (RecordType::SlideNumberMCAtom, "SlideNumberMCAtom"),
        (RecordType::DateTimeMCAtom, "DateTimeMCAtom"),
        (RecordType::GenericDateMCAtom, "GenericDateMCAtom"),
        (RecordType::HeaderMCAtom, "HeaderMCAtom"),
        (RecordType::FooterMCAtom, "FooterMCAtom"),
        (RecordType::RtfDateTimeMCAtom, "RtfDateTimeMCAtom"),
        (RecordType::TextBookmarkAtom, "TextBookmarkAtom"),
    ]
    .into_iter()
    .find_map(|(record, name)| (record as u16 == kind).then_some(name))
}

/// A `TextInteractiveInfoAtom` whose range covers the whole old text (and
/// at most its paragraph mark), resized to cover the whole new text the same
/// way; `None` for a range over part of the text.
fn resize_interaction_range(record: &[u8], old_units: usize, new_units: usize) -> Option<Vec<u8>> {
    let payload = drawing_payload(record).ok()?;
    let [b0, b1, b2, b3, e0, e1, e2, e3] = *payload else {
        return None;
    };
    let begin = i32::from_le_bytes([b0, b1, b2, b3]);
    let end = usize::try_from(i32::from_le_bytes([e0, e1, e2, e3])).ok()?;
    let excess = end.checked_sub(old_units).filter(|excess| *excess <= 1)?;
    if begin != 0 {
        return None;
    }
    let new_end = i32::try_from(new_units.checked_add(excess)?)
        .ok()
        .filter(|end| *end > 0)?;
    let mut rewritten = record.get(..8)?.to_vec();
    rewritten.extend_from_slice(&0_i32.to_le_bytes());
    rewritten.extend_from_slice(&new_end.to_le_bytes());
    Some(rewritten)
}

/// The first refusal a length change of a text body meets, or `None` when
/// every annotation record can follow the new length.
///
/// `annotations` are the records after the body's text atom.
pub(super) fn resize_blocker<'a>(
    annotations: impl IntoIterator<Item = &'a [u8]>,
    old_units: usize,
) -> Result<Option<Refusal>> {
    let mut seen = Annotations::default();
    for record in annotations {
        match seen.resize(record, old_units, old_units.saturating_add(1)) {
            Ok(_) => {},
            Err(Error::Refused(refusal)) => return Ok(Some(refusal)),
            Err(error) => return Err(error),
        }
    }
    Ok(None)
}

/// A text atom record of `kind` holding `encoded`.
pub(super) fn text_atom_record(kind: TextKind, encoded: &[u8]) -> Result<Vec<u8>> {
    let record = match kind {
        TextKind::Bytes => RecordType::TextBytesAtom,
        TextKind::Chars => RecordType::TextCharsAtom,
    };
    let length = u32::try_from(encoded.len())
        .map_err(|_err| PackageError::ResourceLimit("PPT text atom exceeds u32".into()))?;
    let mut data = Vec::with_capacity(encoded.len().saturating_add(8));
    data.extend_from_slice(&0_u16.to_le_bytes());
    data.extend_from_slice(&(record as u16).to_le_bytes());
    data.extend_from_slice(&length.to_le_bytes());
    data.extend_from_slice(encoded);
    Ok(data)
}

/// Gives an empty text body its first text atom.
///
/// `records` must open with the body's `TextHeaderAtom`, followed only by
/// at most one each of `StyleTextPropAtom`, `TextSpecialInfoAtom`,
/// `MasterTextPropAtom` and `TextRulerAtom`: an empty body holds no other
/// annotation. The new atom follows the header and the annotation records
/// grow from the paragraph mark alone to cover the new text.
///
/// # Errors
///
/// Returns [`Refusal::NoTextAtom`] for records that are not an empty body,
/// or the refusal of an annotation record that cannot follow the text; the
/// first failing record in source order decides.
pub(super) fn insert_text_atom<'a>(
    records: impl IntoIterator<Item = &'a [u8]>,
    kind: TextKind,
    encoded: &[u8],
    units: usize,
) -> Result<Vec<u8>> {
    let mut records = records.into_iter();
    let header = records
        .next()
        .filter(|header| {
            record_type(header).is_ok_and(|kind| kind == RecordType::TextHeaderAtom as u16)
        })
        .ok_or(Error::Refused(Refusal::NoTextAtom))?;
    let mut data = Vec::with_capacity(encoded.len().saturating_add(64));
    data.extend_from_slice(header);
    data.extend_from_slice(&text_atom_record(kind, encoded)?);
    let mut admitted = Vec::new();
    let mut seen = Annotations::default();
    for record in records {
        let record_kind = record_type(record)?;
        let empty_body_annotation = [
            RecordType::StyleTextPropAtom,
            RecordType::TextSpecInfoAtom,
            RecordType::MasterTextPropAtom,
            RecordType::TextRulerAtom,
        ]
        .iter()
        .any(|annotation| *annotation as u16 == record_kind);
        if !empty_body_annotation || admitted.contains(&record_kind) {
            return Err(Error::Refused(Refusal::NoTextAtom));
        }
        admitted.push(record_kind);
        data.extend_from_slice(&seen.resize(record, 0, units)?);
    }
    Ok(data)
}

/// The records of a new `OfficeArtClientTextbox` that holds `encoded`: a
/// `TextHeaderAtom` of type `Tx_TYPE_OTHER`, the text atom, and a
/// `StyleTextPropAtom` with one empty paragraph run and one empty character
/// run, so the text takes the master's default style.
pub(super) fn new_textbox_records(kind: TextKind, encoded: &[u8], units: usize) -> Result<Vec<u8>> {
    let coverage = u32::try_from(units)
        .ok()
        .and_then(|units| units.checked_add(1))
        .ok_or_else(|| PackageError::ResourceLimit("PPT text atom exceeds u32".into()))?;
    let mut data = Vec::with_capacity(encoded.len().saturating_add(64));
    data.extend_from_slice(&0_u16.to_le_bytes());
    data.extend_from_slice(&(RecordType::TextHeaderAtom as u16).to_le_bytes());
    data.extend_from_slice(&4_u32.to_le_bytes());
    data.extend_from_slice(&TEXT_TYPE_OTHER.to_le_bytes());
    data.extend_from_slice(&text_atom_record(kind, encoded)?);
    let mut style = Vec::with_capacity(18);
    style.extend_from_slice(&coverage.to_le_bytes());
    style.extend_from_slice(&0_u16.to_le_bytes());
    style.extend_from_slice(&0_u32.to_le_bytes());
    style.extend_from_slice(&coverage.to_le_bytes());
    style.extend_from_slice(&0_u32.to_le_bytes());
    data.extend_from_slice(&0_u16.to_le_bytes());
    data.extend_from_slice(&(RecordType::StyleTextPropAtom as u16).to_le_bytes());
    data.extend_from_slice(&18_u32.to_le_bytes());
    data.extend_from_slice(&style);
    Ok(data)
}
