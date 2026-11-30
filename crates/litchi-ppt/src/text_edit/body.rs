//! Rewrites of the records that annotate one text body when its text
//! changes length.
//!
//! A text body is a `TextHeaderAtom`, one text atom and the records that
//! describe the text by character position: an `OfficeArtClientTextbox`
//! payload (MS-PPT 2.9.76) or one text body of a `SlideListWithText`
//! container (MS-PPT 2.4.14.3).
//!
//! A replacement is read as its minimal edit: the longest common prefix and
//! suffix of the old and new text are unchanged, and only the span between
//! them is replaced ([`TextChange`]). Every position after the span moves by
//! the length difference. Formatting runs keep their exact exception bytes;
//! the replacement takes the formatting of the run where the replaced span
//! starts, and a run inside the span disappears with it. A position-bearing
//! record whose range lies partly or entirely inside the replaced span (a
//! metacharacter field, a bookmark, an interaction) is refused with a typed
//! refusal naming the record, never dropped: its subject would be removed.

use super::{Error, Refusal, Result, TextKind, drawing_payload, record_type};
use crate::consts::RecordType;
use crate::package::Error as PackageError;

/// `TextHeaderAtom.textType` `Tx_TYPE_OTHER` (MS-PPT 2.13.33), the text type
/// `PowerPoint` gives a text box or an `AutoShape` that is not a placeholder.
const TEXT_TYPE_OTHER: u32 = 4;

/// The paragraph mark that ends every paragraph of a text atom.
const PARAGRAPH_MARK: u16 = 0x000D;

/// The minimal edit from an old text to its replacement, in UTF-16 units.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct TextChange {
    /// First replaced position (the common prefix length).
    start: usize,
    /// End of the replaced span in the old text.
    old_end: usize,
    /// End of the replacement span in the new text.
    new_end: usize,
    /// Length of the old text.
    old_len: usize,
    /// The new text.
    new_units: Vec<u16>,
}

impl TextChange {
    /// The minimal edit from `old` to `new`.
    pub(super) fn between(old: &[u16], new: &[u16]) -> Self {
        let prefix = old
            .iter()
            .zip(new)
            .take_while(|(left, right)| left == right)
            .count();
        let limit = old.len().min(new.len()) - prefix;
        let suffix = old
            .iter()
            .rev()
            .zip(new.iter().rev())
            .take(limit)
            .take_while(|(left, right)| left == right)
            .count();
        Self {
            start: prefix,
            old_end: old.len() - suffix,
            new_end: new.len() - suffix,
            old_len: old.len(),
            new_units: new.to_vec(),
        }
    }

    /// The text units of an encoded text atom payload.
    pub(super) fn units(kind: TextKind, payload: &[u8]) -> Vec<u16> {
        match kind {
            TextKind::Bytes => payload.iter().map(|byte| u16::from(*byte)).collect(),
            TextKind::Chars => payload
                .chunks_exact(2)
                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                .collect(),
        }
    }

    fn new_len(&self) -> usize {
        self.new_units.len()
    }

    /// Where a run boundary at old position `position` lands: unchanged up
    /// to the replaced span's start, moved by the length difference from its
    /// end, and at the end of the replacement from inside it (the run that
    /// holds the span's start takes the replacement).
    fn boundary(&self, position: usize) -> usize {
        if position <= self.start {
            position
        } else if position >= self.old_end {
            (position - self.old_end).saturating_add(self.new_end)
        } else {
            self.new_end
        }
    }

    /// The new range of the old half-open range `begin..end`, or `None` when
    /// the range ends or begins strictly inside the replaced span, or lies
    /// inside it, so that part of its subject would be removed. A range that
    /// covers the whole span grows or shrinks with it; a range beside the
    /// span keeps its text.
    fn range(&self, begin: usize, end: usize) -> Option<(usize, usize)> {
        // A reversed range (`end < begin`) maps to no range.
        let shift = |position: usize| {
            position
                .checked_sub(self.old_end)?
                .checked_add(self.new_end)
        };
        let (new_begin, new_end) = if end <= self.start {
            (begin, end)
        } else if begin >= self.old_end {
            (shift(begin)?, shift(end)?)
        } else if begin <= self.start && end >= self.old_end {
            (begin, shift(end)?)
        } else {
            return None;
        };
        (new_begin < new_end).then_some((new_begin, new_end))
    }

    /// The new position of the one-character field at old `position`, or
    /// `None` when the replaced span holds it.
    fn field(&self, position: usize) -> Option<usize> {
        if position < self.start {
            Some(position)
        } else if position >= self.old_end {
            (position - self.old_end).checked_add(self.new_end)
        } else {
            None
        }
    }

    /// Whether new position `boundary` ends a paragraph: it follows a
    /// paragraph mark, or ends the text and its own paragraph mark.
    fn ends_paragraph(&self, boundary: usize) -> bool {
        boundary > self.new_len()
            || boundary
                .checked_sub(1)
                .and_then(|index| self.new_units.get(index))
                .is_some_and(|unit| *unit == PARAGRAPH_MARK)
    }

    /// The runs of `runs` (coverage count and raw run bytes) remapped to the
    /// new text. `limit` is the old coverage the runs may span (the old text
    /// and its paragraph mark): a last run that covers more is clamped, a
    /// run that starts past it is ignored, as the reader clamps them.
    /// Runs that become empty are dropped. Paragraph runs (`paragraphs`)
    /// must end on a paragraph mark; a run whose new end falls inside a
    /// paragraph is merged into the run after it, keeping its own
    /// exception. `None` when no run remains.
    fn remap_runs<'a>(
        &self,
        runs: &[(u32, &'a [u8])],
        limit: usize,
        paragraphs: bool,
    ) -> Option<Vec<(u32, &'a [u8])>> {
        let mut remapped: Vec<(usize, &'a [u8])> = Vec::with_capacity(runs.len());
        let (mut old_start, mut new_start) = (0usize, 0usize);
        for (count, bytes) in runs {
            if old_start >= limit {
                break;
            }
            let old_end = old_start
                .checked_add(usize::try_from(*count).ok()?)?
                .min(limit);
            let new_end = self.boundary(old_end).max(new_start);
            if new_end > new_start {
                match remapped.last_mut() {
                    Some((last_end, _)) if paragraphs && !self.ends_paragraph(*last_end) => {
                        *last_end = new_end;
                    },
                    _ => remapped.push((new_end, bytes)),
                }
            }
            old_start = old_end;
            new_start = new_end;
        }
        let mut start = 0usize;
        remapped
            .into_iter()
            .map(|(end, bytes)| {
                let count = u32::try_from(end - start).ok()?;
                start = end;
                Some((count, bytes))
            })
            .collect::<Option<Vec<_>>>()
            .filter(|runs| !runs.is_empty())
    }
}

/// Serializes remapped runs: each run's new count, then its exact bytes after
/// the four-byte count.
fn run_bytes(runs: &[(u32, &[u8])]) -> Option<Vec<u8>> {
    let mut payload = Vec::new();
    for (count, bytes) in runs {
        payload.extend_from_slice(&count.to_le_bytes());
        payload.extend_from_slice(bytes.get(4..)?);
    }
    Some(payload)
}

/// `record` with its header kept and `payload` as its new payload.
fn with_payload(record: &[u8], payload: &[u8]) -> Option<Vec<u8>> {
    let mut rewritten = record.get(..4)?.to_vec();
    rewritten.extend_from_slice(&u32::try_from(payload.len()).ok()?.to_le_bytes());
    rewritten.extend_from_slice(payload);
    Some(rewritten)
}

/// Formatting runs: each run's coverage count and its raw bytes, count
/// included.
type Runs<'a> = Vec<(u32, &'a [u8])>;

/// The paragraph and character runs of a `StyleTextPropAtom` payload that
/// cover `coverage` positions, framed by their masks as the reader frames
/// them (`crate::text_prop::parse_style_text_prop_atom_with_report`), and the
/// byte length they span. Exception values are not validated: reserved or
/// forbidden mask bits that other producers set (LibreOffice writes paragraph
/// runs with the indent masks MS-PPT 2.9.45 reserves for master styles) are
/// copied with their bytes. The paragraph runs end where they cover
/// `coverage`, also when a producer miscounted the last one; a short last
/// character run is extended over the remaining positions.
fn frame_style_runs(payload: &[u8], coverage: usize) -> Option<(Runs<'_>, Runs<'_>, usize)> {
    let read_u32 = |offset: usize| {
        payload
            .get(offset..)?
            .first_chunk::<4>()
            .map(|bytes| u32::from_le_bytes(*bytes))
    };
    let mut offset = 0usize;
    let mut paragraphs = Vec::new();
    let mut covered = 0usize;
    while covered < coverage {
        let count = read_u32(offset).filter(|count| *count != 0)?;
        let mask = read_u32(offset.checked_add(6)?)?;
        let length = crate::text_prop::paragraph_property_size(payload, offset + 10, mask)
            .ok()?
            .checked_add(10)?;
        paragraphs.push((count, payload.get(offset..offset.checked_add(length)?)?));
        covered = covered.saturating_add(usize::try_from(count).ok()?);
        offset += length;
    }
    let mut characters = Vec::new();
    covered = 0;
    while covered < coverage && offset < payload.len() {
        let count = read_u32(offset).filter(|count| *count != 0)?;
        let mask = read_u32(offset.checked_add(4)?)?;
        let length = crate::text_prop::character_property_size(mask).checked_add(8)?;
        characters.push((count, payload.get(offset..offset.checked_add(length)?)?));
        covered = covered.saturating_add(usize::try_from(count).ok()?);
        offset += length;
    }
    if covered < coverage {
        let (count, _) = characters.last_mut()?;
        *count = count.checked_add(u32::try_from(coverage - covered).ok()?)?;
    }
    Some((paragraphs, characters, offset))
}

/// A `StyleTextPropAtom` (MS-PPT 2.9.44) with its paragraph and character
/// runs remapped. The rewritten atom covers the new text and its paragraph
/// mark exactly and frames to its full length.
fn remap_style(record: &[u8], change: &TextChange) -> Option<Vec<u8>> {
    let payload = drawing_payload(record).ok()?;
    let limit = change.old_len.checked_add(1)?;
    let (paragraphs, characters, _) = frame_style_runs(payload, limit)?;
    let mut rewritten = run_bytes(&change.remap_runs(&paragraphs, limit, true)?)?;
    rewritten.extend_from_slice(&run_bytes(&change.remap_runs(
        &characters,
        limit,
        false,
    )?)?);
    let new_coverage = change.new_len().checked_add(1)?;
    let (new_paragraphs, new_characters, framed) = frame_style_runs(&rewritten, new_coverage)?;
    let exact = |runs: &[(u32, &[u8])]| {
        runs.iter().try_fold(0usize, |total, (count, _)| {
            total.checked_add(usize::try_from(*count).ok()?)
        }) == Some(new_coverage)
    };
    (framed == rewritten.len() && exact(&new_paragraphs) && exact(&new_characters)).then_some(())?;
    with_payload(record, &rewritten)
}

/// A `TextSpecialInfoAtom` (MS-PPT 2.9.54) with its runs remapped.
fn remap_special_info(record: &[u8], change: &TextChange) -> Option<Vec<u8>> {
    let payload = drawing_payload(record).ok()?;
    let mut offset = 0usize;
    let mut runs = Vec::new();
    while offset < payload.len() {
        let count = u32::from_le_bytes(*payload.get(offset..)?.first_chunk::<4>()?);
        let (_, length) = crate::TextSIException::parse_prefix(payload.get(offset + 4..)?).ok()?;
        runs.push((count, payload.get(offset..offset + 4 + length)?));
        offset += 4 + length;
    }
    let rewritten = run_bytes(&change.remap_runs(&runs, change.old_len.checked_add(1)?, false)?)?;
    crate::TextSpecialInfoRuns::parse(&rewritten).ok()?;
    with_payload(record, &rewritten)
}

/// A `MasterTextPropAtom` (MS-PPT 2.9.79) with its per-paragraph indent
/// level runs remapped.
fn remap_master_levels(record: &[u8], change: &TextChange) -> Option<Vec<u8>> {
    let payload = drawing_payload(record).ok()?;
    if payload.is_empty() || !payload.len().is_multiple_of(6) {
        return None;
    }
    let runs = payload
        .chunks_exact(6)
        .map(|run| (u32::from_le_bytes([run[0], run[1], run[2], run[3]]), run))
        .collect::<Vec<_>>();
    let rewritten = run_bytes(&change.remap_runs(&runs, change.old_len.checked_add(1)?, true)?)?;
    crate::MasterTextPropLevels::parse(&rewritten).ok()?;
    with_payload(record, &rewritten)
}

/// A record whose payload opens with a `begin`/`end` range (a
/// `TextInteractiveInfoAtom`, MS-PPT 2.9.57 and 2.9.58, or a
/// `TextBookmarkAtom`, MS-PPT 2.9.53) with the range remapped; every later
/// payload byte is kept.
fn remap_range(record: &[u8], change: &TextChange) -> Option<Vec<u8>> {
    let payload = drawing_payload(record).ok()?;
    let begin = usize::try_from(u32::from_le_bytes(*payload.first_chunk::<4>()?)).ok()?;
    let end = usize::try_from(u32::from_le_bytes(*payload.get(4..)?.first_chunk::<4>()?)).ok()?;
    let (begin, end) = change.range(begin, end)?;
    let mut rewritten = payload.to_vec();
    rewritten[..4].copy_from_slice(&u32::try_from(begin).ok()?.to_le_bytes());
    rewritten[4..8].copy_from_slice(&u32::try_from(end).ok()?.to_le_bytes());
    with_payload(record, &rewritten)
}

/// A metacharacter atom (MS-PPT 2.9.47 to 2.9.52) with its field position
/// remapped.
fn remap_field(record: &[u8], change: &TextChange) -> Option<Vec<u8>> {
    let payload = drawing_payload(record).ok()?;
    let position = usize::try_from(u32::from_le_bytes(*payload.first_chunk::<4>()?)).ok()?;
    let mut rewritten = payload.to_vec();
    rewritten[..4].copy_from_slice(&u32::try_from(change.field(position)?).ok()?.to_le_bytes());
    with_payload(record, &rewritten)
}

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
    /// The annotation record `record` rewritten for `change`.
    ///
    /// Formatting runs (`StyleTextPropAtom`, `TextSpecialInfoAtom`,
    /// `MasterTextPropAtom`), interaction and bookmark ranges and
    /// metacharacter positions are remapped as the module describes. A
    /// `TextRulerAtom` and an `InteractiveInfo` container hold no character
    /// position and stay exact.
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::TextRangeDependency`] for a record whose range the
    /// replaced span would cut or remove, or whose runs cannot be read, and
    /// [`Refusal::DependencyClosure`] for a repeated or unknown record.
    pub(super) fn resize(&mut self, record: &[u8], change: &TextChange) -> Result<Vec<u8>> {
        let kind = record_type(record)?;
        let refuse = |record: &'static str| Error::Refused(Refusal::TextRangeDependency { record });
        if kind == RecordType::StyleTextPropAtom as u16 {
            admit_once(&mut self.style)?;
            remap_style(record, change).ok_or_else(|| refuse("StyleTextPropAtom"))
        } else if kind == RecordType::TextSpecInfoAtom as u16 {
            admit_once(&mut self.special_info)?;
            remap_special_info(record, change).ok_or_else(|| refuse("TextSpecialInfoAtom"))
        } else if kind == RecordType::MasterTextPropAtom as u16 {
            admit_once(&mut self.master)?;
            remap_master_levels(record, change).ok_or_else(|| refuse("MasterTextPropAtom"))
        } else if kind == RecordType::TextRulerAtom as u16 {
            admit_once(&mut self.ruler)?;
            Ok(record.to_vec())
        } else if kind == RecordType::InteractiveInfo as u16 {
            Ok(record.to_vec())
        } else if kind == RecordType::TextInteractiveInfoAtom as u16 {
            remap_range(record, change).ok_or_else(|| refuse("TextInteractiveInfoAtom"))
        } else if kind == RecordType::TextBookmarkAtom as u16 {
            remap_range(record, change).ok_or_else(|| refuse("TextBookmarkAtom"))
        } else if let Some(name) = field_record_name(kind) {
            remap_field(record, change).ok_or_else(|| refuse(name))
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

/// The name of a metacharacter atom (MS-PPT 2.9.47 to 2.9.52), which pins a
/// field to one character position of the text it annotates.
pub(super) fn field_record_name(kind: u16) -> Option<&'static str> {
    [
        (RecordType::SlideNumberMCAtom, "SlideNumberMCAtom"),
        (RecordType::DateTimeMCAtom, "DateTimeMCAtom"),
        (RecordType::GenericDateMCAtom, "GenericDateMCAtom"),
        (RecordType::HeaderMCAtom, "HeaderMCAtom"),
        (RecordType::FooterMCAtom, "FooterMCAtom"),
        (RecordType::RtfDateTimeMCAtom, "RtfDateTimeMCAtom"),
    ]
    .into_iter()
    .find_map(|(record, name)| (record as u16 == kind).then_some(name))
}

/// The first refusal a change of a text body's length meets whatever the
/// replacement, or `None` when every annotation record can be remapped.
///
/// `annotations` are the records after the body's text atom of
/// `old_units` text; the check remaps them for an unchanged text, which
/// reads every run. Refusals that depend on the replaced span (a range
/// inside it) are found when the replacement is known.
pub(super) fn resize_blocker<'a>(
    annotations: impl IntoIterator<Item = &'a [u8]>,
    old_units: &[u16],
) -> Result<Option<Refusal>> {
    let unchanged = TextChange::between(old_units, old_units);
    let mut seen = Annotations::default();
    for record in annotations {
        match seen.resize(record, &unchanged) {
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
) -> Result<Vec<u8>> {
    let mut records = records.into_iter();
    let header = records
        .next()
        .filter(|header| {
            record_type(header).is_ok_and(|kind| kind == RecordType::TextHeaderAtom as u16)
        })
        .ok_or(Error::Refused(Refusal::NoTextAtom))?;
    let change = TextChange::between(&[], &TextChange::units(kind, encoded));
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
        data.extend_from_slice(&seen.resize(record, &change)?);
    }
    Ok(data)
}

/// The records of a new `OfficeArtClientTextbox` that holds `encoded`: a
/// `TextHeaderAtom` of type `Tx_TYPE_OTHER`, the text atom, and a
/// `StyleTextPropAtom` with one empty paragraph run and one empty character
/// run, so the text takes the master's default style.
pub(super) fn new_textbox_records(kind: TextKind, encoded: &[u8]) -> Result<Vec<u8>> {
    let units = TextChange::units(kind, encoded).len();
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

/// The fields and ranges of a text body's annotation records: each
/// metacharacter position as a one-unit range, and each interaction and
/// bookmark range, with the record's name.
pub(super) fn positioned_ranges<'a>(
    annotations: impl IntoIterator<Item = &'a [u8]>,
) -> Result<Vec<PositionedRange>> {
    let mut ranges = Vec::new();
    for record in annotations {
        let kind = record_type(record)?;
        let payload = drawing_payload(record)?;
        let read = |offset: usize| {
            payload
                .get(offset..)
                .and_then(<[u8]>::first_chunk::<4>)
                .map(|bytes| usize::try_from(u32::from_le_bytes(*bytes)).unwrap_or(usize::MAX))
        };
        if let Some(record) = field_record_name(kind) {
            let position = read(0)
                .ok_or_else(|| PackageError::Corrupted("metacharacter atom is truncated".into()))?;
            ranges.push(PositionedRange::Field { position, record });
        } else if kind == RecordType::TextInteractiveInfoAtom as u16
            || kind == RecordType::TextBookmarkAtom as u16
        {
            let record = if kind == RecordType::TextBookmarkAtom as u16 {
                "TextBookmarkAtom"
            } else {
                "TextInteractiveInfoAtom"
            };
            match (read(0), read(4)) {
                (Some(begin), Some(end)) => {
                    ranges.push(PositionedRange::Span { begin, end, record })
                },
                _ => return Err(Error::Refused(Refusal::TextRangeDependency { record })),
            }
        }
    }
    Ok(ranges)
}

/// A character position or range a text body's annotation record pins.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum PositionedRange {
    /// A metacharacter field at one position.
    Field {
        position: usize,
        record: &'static str,
    },
    /// An interaction or bookmark over `begin..end`.
    Span {
        begin: usize,
        end: usize,
        record: &'static str,
    },
}

impl PositionedRange {
    /// Refuses `change` when it would cut or remove this range's subject.
    pub(super) fn check(self, change: &TextChange) -> Result<()> {
        let (kept, record) = match self {
            Self::Field { position, record } => (change.field(position).is_some(), record),
            Self::Span { begin, end, record } => (change.range(begin, end).is_some(), record),
        };
        if kept {
            Ok(())
        } else {
            Err(Error::Refused(Refusal::TextRangeDependency { record }))
        }
    }
}
