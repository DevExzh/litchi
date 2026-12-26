//! Rewrites of the records that annotate one text body when its text
//! changes length.
//!
//! A text body is a `TextHeaderAtom`, one text atom and the records that
//! describe the text by character position: an `OfficeArtClientTextbox`
//! payload (MS-PPT 2.9.76) or one text body of a `SlideListWithText`
//! container (MS-PPT 2.4.14.3).
//!
//! A run replacement supplies explicit UTF-16 boundaries. For a whole
//! body the replacement is read as its minimal edit: the longest common prefix and
//! suffix of the old and new text are unchanged, and only the span between
//! them is replaced ([`TextChange`]). Every position after the span moves by
//! the length difference. Formatting runs keep their exact exception bytes;
//! the replacement takes the formatting of the run where the replaced span
//! starts. Bookmarks and interactions keep their UTF-16 offsets within the
//! replacement up to its end. A complete click or hover pair is removed when
//! its range collapses or both endpoints lie strictly inside the replaced
//! span. Collapsed bookmarks, ambiguous interactions
//! and replacements that erase a metacharacter raise typed refusals.

mod timing;

use super::{Error, Refusal, Result, TextKind, drawing_payload, record_type};
use crate::consts::RecordType;
use crate::package::Error as PackageError;

/// The paragraph mark that ends every paragraph of a text atom.
const PARAGRAPH_MARK: u16 = 0x000D;

/// One minimal splice, positioned in both the original and final UTF-16 text.
#[derive(Debug, Clone, PartialEq, Eq)]
struct Splice {
    start: usize,
    old_end: usize,
    new_start: usize,
    new_end: usize,
    marker: Option<(usize, usize)>,
}

impl Splice {
    fn minimal(old: &[u16], new: &[u16], old_at: usize, new_at: usize) -> Self {
        let prefix = old.iter().zip(new).take_while(|(l, r)| l == r).count();
        let suffix = old[prefix..]
            .iter()
            .rev()
            .zip(new[prefix..].iter().rev())
            .take_while(|(l, r)| l == r)
            .count();
        Self::with_edges(old, new, old_at, new_at, prefix, suffix)
    }

    fn with_edges(
        old: &[u16],
        new: &[u16],
        old_at: usize,
        new_at: usize,
        prefix: usize,
        suffix: usize,
    ) -> Self {
        let marker = |units: &[u16], at| {
            let mut positions = units[prefix..units.len() - suffix]
                .iter()
                .enumerate()
                .filter(|(_, unit)| **unit == u16::from(b'*'));
            let (position, _) = positions.next()?;
            positions.next().is_none().then_some(at + prefix + position)
        };
        Self {
            marker: marker(old, old_at).zip(marker(new, new_at)),
            start: old_at + prefix,
            old_end: old_at + old.len() - suffix,
            new_start: new_at + prefix,
            new_end: new_at + new.len() - suffix,
        }
    }

    fn resized(&self) -> bool {
        self.old_end - self.start != self.new_end - self.new_start
    }

    fn inside(&self, pos: usize) -> bool {
        self.start < pos && pos < self.old_end
    }
}

/// Ordered, disjoint edits. The unchanged gaps keep their original content
/// and move by the cumulative delta of the preceding splices.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct TextChange {
    edits: Vec<Splice>,
    resized: bool,
    old_len: usize,
    new_units: Vec<u16>,
    inserted_run: bool,
}

impl TextChange {
    pub(super) fn between(old: &[u16], new: &[u16]) -> Self {
        Self {
            edits: vec![Splice::minimal(old, new, 0, 0)],
            old_len: old.len(),
            resized: old.len() != new.len(),
            new_units: new.to_vec(),
            inserted_run: false,
        }
    }

    pub(super) fn with_edges(old: &[u16], new: &[u16], prefix: usize, suffix: usize) -> Self {
        Self {
            edits: vec![Splice::with_edges(old, new, 0, 0, prefix, suffix)],
            old_len: old.len(),
            resized: old.len() != new.len(),
            new_units: new.to_vec(),
            inserted_run: prefix + suffix == old.len(),
        }
    }

    /// Resolve each selected paragraph on the actual atom. Keep its CR
    /// outside the splice even when the replacement itself contains CRs.
    pub(super) fn paragraphs(
        old: &[u16],
        new: Vec<u16>,
        selected: &[usize],
        units: usize,
    ) -> Result<Self> {
        let invalid = || Error::Refused(Refusal::DependencyClosure);
        let mut edits = Vec::with_capacity(selected.len());
        let mut selected = selected.iter().copied().peekable();
        let (mut old_at, mut new_at) = (0usize, 0usize);
        for (i, part) in old.split(|&unit| unit == PARAGRAPH_MARK).enumerate() {
            let replace = selected.next_if_eq(&i).is_some();
            let len = if replace { units } else { part.len() };
            let end = new_at.checked_add(len).ok_or_else(invalid)?;
            let updated = new.get(new_at..end).ok_or_else(invalid)?;
            if replace && part != updated {
                edits.push(Splice::minimal(part, updated, old_at, new_at));
            } else if part != updated {
                return Err(invalid());
            }
            old_at += part.len() + 1;
            if old_at <= old.len() && new.get(end) != Some(&PARAGRAPH_MARK) {
                return Err(invalid());
            }
            new_at = end + 1;
        }
        if new_at != new.len() + 1 || selected.next().is_some() {
            return Err(invalid());
        }
        Ok(Self {
            // Opposite length changes can cancel in the final text. Check
            // once here and reuse the result for all links and bookmarks.
            resized: edits.iter().any(Splice::resized),
            edits,
            old_len: old.len(),
            new_units: new,
            inserted_run: false,
        })
    }

    pub(super) fn resized(&self) -> bool {
        self.resized
    }

    fn at(&self, pos: usize) -> Option<&Splice> {
        let n = self.edits.partition_point(|edit| edit.start <= pos);
        self.edits.get(..n)?.last()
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
        let Some(edit) = self.at(position) else {
            return position;
        };
        if position == edit.start {
            edit.new_start
        } else if position >= edit.old_end || edit.resized() {
            edit.new_end + position.saturating_sub(edit.old_end)
        } else {
            // A same-length change leaves character run boundaries intact.
            edit.new_start + (position - edit.start)
        }
    }

    /// Map a half-open interaction or bookmark in UTF-16 units. Surviving
    /// prefix/suffix positions follow their text. Inside the replacement the
    /// old offset from its start survives up to its end. Both formats require
    /// a nonempty range (MS-PPT 2.9.53 and 2.9.59).
    fn clipped_range(&self, begin: usize, end: usize) -> Option<(usize, usize, bool)> {
        if begin >= end || end > i32::MAX as usize {
            return None;
        }
        let limit = self.new_len().checked_add(1)?;
        let map = |position: usize, after: bool| {
            let Some(edit) = self.at(position) else {
                return position;
            };
            if position == edit.start && !after {
                edit.new_start
            } else if position >= edit.old_end {
                edit.new_end.saturating_add(position - edit.old_end)
            } else {
                edit.new_start
                    .saturating_add(position - edit.start)
                    .min(edit.new_end)
            }
        };
        // An insertion at a range's start precedes the old subject. An
        // insertion at its end follows it.
        let left = map(begin, true);
        let right = map(end, false);
        let inside = |p| self.at(p).is_some_and(|edit| edit.inside(p));
        let clamped = inside(begin) || inside(end) || right > limit;
        let range = (left.min(limit), right.min(limit), clamped);
        let boundary = |pos: usize| {
            !matches!(
                self.new_units.get(pos.saturating_sub(1)).zip(self.new_units.get(pos)),
                Some((0xd800..=0xdbff, 0xdc00..=0xdfff)) if pos > 0
            )
        };
        (boundary(range.0) && boundary(range.1)).then_some(range)
    }

    fn range(&self, begin: usize, end: usize) -> Option<(usize, usize, bool)> {
        self.clipped_range(begin, end).filter(|(a, b, _)| a < b)
    }

    fn removed_interaction(&self, begin: usize, end: usize) -> Option<crate::Defect> {
        if begin >= end || end > self.old_len.saturating_add(1) {
            return None;
        }
        if self
            .clipped_range(begin, end)
            .is_some_and(|(a, b, _)| a == b)
        {
            return Some(crate::Defect::RemovedEmptyTextInteraction);
        }
        self.at(begin)
            .is_some_and(|edit| edit.start < begin && end < edit.old_end)
            .then_some(crate::Defect::RemovedReplacedTextInteraction)
    }

    /// An action may be removed only together with its validated range.
    pub(super) fn deletes_interaction(&self, info: &[u8], anchor: &[u8]) -> Result<bool> {
        if !paired_interaction(info, anchor)? {
            return Ok(false);
        }
        let (begin, end) = interaction_bounds(anchor)?;
        if self.removed_interaction(begin, end).is_none() {
            return Ok(false);
        }
        // A malformed action is never discarded as an empty hyperlink.
        crate::Interaction::parse_bytes(info, &crate::InteractionLimits::default())?;
        Ok(true)
    }

    /// A new run is independent even if a click or hover covers the
    /// paragraph mark after its neighbour. If the link has visible text on
    /// both sides, keep two disjoint ranges on the same definition.
    pub(super) fn separate_run(
        &self,
        info: &[u8],
        anchor: &[u8],
        out: &mut Vec<u8>,
    ) -> Result<bool> {
        if !self.inserted_run || !paired_interaction(info, anchor)? {
            return Ok(false);
        }
        let edit = &self.edits[0];
        let (begin, end) = interaction_bounds(anchor)?;
        if !(begin < edit.start && edit.start < end) {
            return Ok(false);
        }
        let (_, end, _) = self
            .range(begin, end)
            .ok_or(Error::Refused(Refusal::DependencyClosure))?;
        let mut write = |start: usize, end: usize| {
            out.extend_from_slice(info);
            out.extend_from_slice(&anchor[..8]);
            out.extend_from_slice(&(start as u32).to_le_bytes());
            out.extend_from_slice(&(end as u32).to_le_bytes());
        };
        write(begin, edit.new_start);
        if self.new_units[edit.new_end..end.min(self.new_len())]
            .iter()
            .any(|c| !matches!(*c, 11 | PARAGRAPH_MARK))
        {
            write(edit.new_end, end);
        }
        Ok(true)
    }

    /// Whether a surviving metacharacter changes position within its splice.
    pub(super) fn moves_marker(&self) -> bool {
        self.edits.iter().any(|e| {
            e.marker
                .is_some_and(|(old, new)| old - e.start != new - e.new_start)
        })
    }

    /// The moved position of a field with an identifiable surviving character.
    fn field(&self, position: usize) -> Option<usize> {
        let Some(edit) = self.at(position) else {
            return Some(position);
        };
        if position >= edit.old_end {
            (position - edit.old_end).checked_add(edit.new_end)
        } else {
            edit.marker
                .and_then(|(old, new)| (old == position).then_some(new))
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

/// A `StyleTextPropAtom` (MS-PPT 2.9.44) with its paragraph and character
/// runs remapped. The rewritten atom covers the new text and its paragraph
/// mark exactly and frames to its full length.
fn remap_style(record: &[u8], change: &TextChange) -> Option<Vec<u8>> {
    let payload = drawing_payload(record).ok()?;
    let limit = change.old_len.checked_add(1)?;
    let (paragraphs, characters, _) = crate::StyleTextPropAtom::frame_runs(payload, limit)?;
    let mut rewritten = run_bytes(&change.remap_runs(&paragraphs, limit, true)?)?;
    rewritten.extend_from_slice(&run_bytes(&change.remap_runs(
        &characters,
        limit,
        false,
    )?)?);
    let new_coverage = change.new_len().checked_add(1)?;
    let (new_paragraphs, new_characters, framed) =
        crate::StyleTextPropAtom::frame_runs(&rewritten, new_coverage)?;
    let exact = |runs: &[(u32, &[u8])]| {
        runs.iter().try_fold(0usize, |total, (count, _)| {
            total.checked_add(usize::try_from(*count).ok()?)
        }) == Some(new_coverage)
    };
    (framed == rewritten.len() && exact(&new_paragraphs) && exact(&new_characters)).then_some(())?;
    with_payload(record, &rewritten)
}

/// Special-info and master-level runs can include the implicit paragraph
/// mark. Keep that convention and cover an insertion at the very end of a
/// body with the last run's properties.
fn counted_annotations(
    mut runs: Vec<(u32, &[u8])>,
    change: &TextChange,
    paragraphs: bool,
) -> Option<Vec<u8>> {
    let coverage = runs
        .iter()
        .try_fold(0usize, |n, (count, _)| n.checked_add(*count as usize))?;
    let default: &[u8] = if paragraphs { &[0; 6] } else { &[0; 8] };
    if coverage < change.old_len {
        // Uncovered characters had no explicit indent or special information.
        runs.push((u32::try_from(change.old_len - coverage).ok()?, default));
    }
    let mark = usize::from(coverage > change.old_len);
    let required = change.new_len().checked_add(mark)?;
    if required == 0 {
        return Some(Vec::new());
    }
    if runs.is_empty() {
        return run_bytes(&[(u32::try_from(required).ok()?, default)]);
    }
    let mut mapped = change.remap_runs(&runs, change.old_len.checked_add(mark)?, paragraphs)?;
    let (last, previous) = mapped.split_last_mut()?;
    let before = previous
        .iter()
        .try_fold(0usize, |n, (count, _)| n.checked_add(*count as usize))?;
    last.0 = u32::try_from(required.checked_sub(before)?).ok()?;
    run_bytes(&mapped)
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
    let rewritten = counted_annotations(runs, change, false)?;
    crate::TextSpecialInfoRuns::parse(&rewritten).ok()?;
    with_payload(record, &rewritten)
}

/// A `MasterTextPropAtom` (MS-PPT 2.9.79) with its per-paragraph indent
/// level runs remapped.
fn remap_master_levels(record: &[u8], change: &TextChange) -> Option<Vec<u8>> {
    let payload = drawing_payload(record).ok()?;
    if !payload.len().is_multiple_of(6) {
        return None;
    }
    let runs = payload
        .chunks_exact(6)
        .map(|run| (u32::from_le_bytes([run[0], run[1], run[2], run[3]]), run))
        .collect::<Vec<_>>();
    let rewritten = counted_annotations(runs, change, true)?;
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
    let (begin, end, _) = change.range(begin, end)?;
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
    /// Returns [`Refusal::TextRangeDependency`] for a range with no valid
    /// mapped extent, a removed field, or runs that cannot be read, and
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

/// The header identifies title and centered-title bodies even when their
/// text lives in the outline. Count the resulting atom, including old text.
pub(super) fn check_title(header: &[u8], bytes: usize) -> Result<()> {
    if matches!(drawing_payload(header)?, [0 | 6, 0, 0, 0]) {
        super::check_slide_text_bytes(bytes)?;
    }
    Ok(())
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
    check_title(header, encoded.len())?;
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
/// `TextHeaderAtom` with the shape's text type, the text atom, and a
/// `StyleTextPropAtom` with one empty paragraph run and one empty character
/// run, so the text takes the master's default style.
pub(super) fn new_textbox_records(
    text_type: u32,
    kind: TextKind,
    encoded: &[u8],
) -> Result<Vec<u8>> {
    if matches!(text_type, 0 | 6) {
        super::check_slide_text_bytes(encoded.len())?;
    }
    let units = TextChange::units(kind, encoded).len();
    let coverage = u32::try_from(units)
        .ok()
        .and_then(|units| units.checked_add(1))
        .ok_or_else(|| PackageError::ResourceLimit("PPT text atom exceeds u32".into()))?;
    let mut data = Vec::with_capacity(encoded.len().saturating_add(64));
    data.extend_from_slice(&0_u16.to_le_bytes());
    data.extend_from_slice(&(RecordType::TextHeaderAtom as u16).to_le_bytes());
    data.extend_from_slice(&4_u32.to_le_bytes());
    data.extend_from_slice(&text_type.to_le_bytes());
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

fn interaction_bounds(anchor: &[u8]) -> Result<(usize, usize)> {
    let &[a, b, c, d, e, f, g, h] = drawing_payload(anchor)? else {
        return Err(PackageError::Corrupted("invalid interaction range".into()).into());
    };
    Ok((
        u32::from_le_bytes([a, b, c, d]) as usize,
        u32::from_le_bytes([e, f, g, h]) as usize,
    ))
}

fn paired_interaction(info: &[u8], anchor: &[u8]) -> Result<bool> {
    Ok(record_type(info)? == RecordType::InteractiveInfo as u16
        && record_type(anchor)? == RecordType::TextInteractiveInfoAtom as u16
        && super::record_version(info)? == 15
        && super::record_version(anchor)? == 0
        && super::record_instance(info)? <= 1
        && super::record_instance(info)? == super::record_instance(anchor)?
        && drawing_payload(anchor)?.len() == 8)
}

/// The fields and ranges of a text body's annotation records: each
/// metacharacter position as a one-unit range, and each interaction and
/// bookmark range, with the record's name.
pub(super) fn positioned_ranges<'a>(
    annotations: impl IntoIterator<Item = &'a [u8]>,
    coverage: usize,
) -> Result<Vec<PositionedRange>> {
    let mut ranges = Vec::new();
    let mut previous = None;
    for record in annotations {
        let preceding = previous.replace(record);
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
            ranges.push(PositionedRange::Field {
                position,
                record,
                kind,
            });
        } else if kind == RecordType::MasterTextPropAtom as u16
            || kind == RecordType::TextSpecInfoAtom as u16
        {
            let count = if kind == RecordType::MasterTextPropAtom as u16 {
                crate::MasterTextPropLevels::parse(payload)
                    .ok()
                    .map(|runs| runs.total_count())
            } else {
                crate::TextSpecialInfoRuns::parse(payload)
                    .ok()
                    .map(|runs| runs.total_count())
            };
            if count.is_some_and(|count| {
                count > coverage as u64 || count < coverage.saturating_sub(1) as u64
            }) {
                ranges.push(PositionedRange::CoverageRepair { kind });
            }
        } else if kind == RecordType::TextInteractiveInfoAtom as u16
            || kind == RecordType::TextBookmarkAtom as u16
        {
            let paired = preceding
                .map(|info| paired_interaction(info, record))
                .transpose()?
                .unwrap_or(false);
            let record = if kind == RecordType::TextBookmarkAtom as u16 {
                "TextBookmarkAtom"
            } else {
                "TextInteractiveInfoAtom"
            };
            match (read(0), read(4)) {
                (Some(begin), Some(end)) => ranges.push(PositionedRange::Span {
                    begin,
                    end,
                    record,
                    paired,
                }),
                _ => return Err(Error::Refused(Refusal::TextRangeDependency { record })),
            }
        }
    }
    Ok(ranges)
}

/// A character position or range a text body's annotation record pins.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum PositionedRange {
    /// An annotation with a count outside the source text or final mark.
    CoverageRepair { kind: u16 },
    /// A metacharacter field at one position.
    Field {
        kind: u16,
        position: usize,
        record: &'static str,
    },
    /// An interaction or bookmark over `begin..end`.
    Span {
        paired: bool,
        begin: usize,
        end: usize,
        record: &'static str,
    },
}

impl PositionedRange {
    /// Refuses `change` when it would cut or remove this range's subject.
    pub(super) fn check(
        self,
        change: &TextChange,
    ) -> Result<Option<(crate::leniency::Defect, u16)>> {
        let (kept, record) = match self {
            Self::Field {
                position,
                record,
                kind,
            } => {
                if change.at(position).is_some_and(|edit| {
                    edit.marker.is_some_and(|(old, new)| {
                        old == position && old - edit.start != new - edit.new_start
                    })
                }) {
                    return Ok(Some((crate::Defect::EditedTextRange, kind)));
                }
                (change.field(position).is_some(), record)
            },
            Self::Span {
                begin,
                end,
                record,
                paired,
            } => {
                if record == "TextInteractiveInfoAtom"
                    && let Some(defect) = change.removed_interaction(begin, end)
                {
                    return if paired {
                        Ok(Some((defect, RecordType::TextInteractiveInfoAtom as u16)))
                    } else {
                        Err(Error::Refused(Refusal::TextRangeDependency { record }))
                    };
                }
                if !change.resized() {
                    return Ok(None);
                }
                let (_, _, clamped) = change
                    .range(begin, end)
                    .ok_or(Error::Refused(Refusal::TextRangeDependency { record }))?;
                let kind = if record == "TextBookmarkAtom" {
                    RecordType::TextBookmarkAtom
                } else {
                    RecordType::TextInteractiveInfoAtom
                };
                return Ok(
                    clamped.then_some((crate::leniency::Defect::EditedTextRange, kind as u16))
                );
            },
            Self::CoverageRepair { kind } => {
                return Ok(Some((crate::leniency::Defect::EditedTextRange, kind)));
            },
        };
        if kept {
            Ok(None)
        } else {
            Err(Error::Refused(Refusal::TextRangeDependency { record }))
        }
    }
}
