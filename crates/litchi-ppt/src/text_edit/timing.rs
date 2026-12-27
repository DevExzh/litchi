//! Keep text targets in the slide timing tree with the text they name.
//! PowerPoint 97 AnimationInfoAtom and paragraph build records select
//! levels, not offsets. Only VisualShapeAtom text targets have positions.
use super::{Error, Refusal, Result, ShapeTextRewrite, body::TextChange};
use crate::{RecordType as T, record_wire as wire};

mod paragraphs;
mod remove;
use std::collections::BTreeSet;

fn unsafe_range() -> Error {
    Error::Refused(Refusal::TextRangeDependency {
        record: "VisualShapeAtom",
    })
}

/// A text target of the slide: its shape, where the range is stored in
/// the slide record, and the range.
#[derive(Debug)]
struct Target {
    shape: u32,
    at: usize,
    range: (usize, usize),
    sized: bool,
}

/// The text targets in the payload of a slide.
fn targets(page: &[u8]) -> Result<Vec<Target>> {
    let mut found = Vec::new();
    walk(page, 0, &mut |atom| {
        // Other target kinds use the same fields for chart indices, sound
        // references or reserved data.
        if atom.get(..8) != Some(&[2, 0, 0, 0, 1, 0, 0, 0]) {
            return Ok(());
        }
        let word = |i| litchi_core::binary::read_u32_le(atom, i).map_err(|_| unsafe_range());
        found.push(Target {
            shape: word(8)?,
            at: atom.as_ptr().addr() - page.as_ptr().addr() + 12 + wire::HEADER_LEN,
            range: (word(12)? as usize, word(16)? as usize),
            sized: atom.len() == 20,
        });
        Ok(())
    })?;
    Ok(found)
}

/// Copy the slide only when there is a field to patch. This preserves
/// producer-specific tags.
fn adjust(
    source: &[u8],
    staged: &mut Option<Vec<u8>>,
    removed: &mut BTreeSet<usize>,
    targets: &[Target],
    id: u32,
    matches: &[(usize, usize, usize)],
    units: &dyn Fn() -> (Vec<u16>, Vec<u16>),
) -> Result<()> {
    for_each_change(targets, id, matches, units, &mut |at, place| {
        let Some((left, right)) = place else {
            removed.insert(at);
            return;
        };
        let slide = staged.get_or_insert_with(|| source.to_vec());
        slide[at..at + 4].copy_from_slice(&left.to_le_bytes());
        slide[at + 4..at + 8].copy_from_slice(&right.to_le_bytes());
    })
}

/// Preflight checks exactly the same UTF-16 ranges that publication writes.
fn for_each_change(
    targets: &[Target],
    id: u32,
    matches: &[(usize, usize, usize)],
    units: &dyn Fn() -> (Vec<u16>, Vec<u16>),
    write: &mut dyn FnMut(usize, Option<(u32, u32)>),
) -> Result<()> {
    let ranges = ranges(targets, id);
    if ranges.is_empty() {
        return Ok(());
    }
    let (old, new) = units();
    let places =
        paragraphs::follow_matches(&old, &new, &ranges, matches).ok_or_else(unsafe_range)?;
    let own = targets.iter().filter(|t| t.shape == id);
    for (target, range) in own.zip(places) {
        let Some((left, right)) = range else {
            // Only an exact deletion proves that the entire target went
            // away. Missing paragraph matches remain an unsafe edit.
            if matches.is_empty() || !target.sized {
                return Err(unsafe_range());
            }
            write(target.at, None);
            continue;
        };
        if (left, right) == target.range {
            continue;
        }
        if !target.sized || right > i32::MAX as usize {
            return Err(unsafe_range());
        }
        write(target.at, Some((left as u32, right as u32)));
    }
    Ok(())
}

/// The text effects of one slide, to see whether they can follow a new text
/// before it is written.
#[derive(Debug, Default)]
pub struct TextEffects(Vec<Target>);

impl TextEffects {
    /// Read the effects of `slide`. Damaged timing records count as none.
    #[must_use]
    pub fn read(slide: &crate::Slide<'_>) -> Self {
        Self(targets(slide.record().data.as_slice()).unwrap_or_default())
    }

    /// Whether this shape has a timed range in its text atom.
    #[must_use]
    pub fn targets(&self, shape: u32) -> bool {
        self.0.iter().any(|target| target.shape == shape)
    }

    /// Whether every effect on the text of `shape` has a paragraph left when
    /// the untrimmed text of the native atom becomes `after`.
    #[must_use]
    pub fn survive(&self, shape: u32, before: &str, after: &str) -> bool {
        for_each_change(
            &self.0,
            shape,
            &[],
            &|| {
                (
                    before.encode_utf16().collect(),
                    after.encode_utf16().collect(),
                )
            },
            &mut |_, _| {},
        )
        .is_ok()
    }
}

fn ranges(targets: &[Target], shape: u32) -> Vec<(usize, usize)> {
    let own = targets.iter().filter(|t| t.shape == shape);
    own.map(|t| t.range).collect()
}

fn walk(payload: &[u8], depth: usize, visit: &mut dyn FnMut(&[u8]) -> Result<()>) -> Result<()> {
    if depth > 128 {
        return Err(unsafe_range());
    }
    for r in wire::sequence(payload)? {
        let ty = wire::record_type(r)?;
        match T::from(ty) {
            T::VisualShapeAtom => visit(wire::payload(r)?)?,
            T::ProgTags | T::BinaryTagData | T::AnimationInfo => {
                walk(wire::payload(r)?, depth + 1, visit)?
            },
            T::ProgBinaryTag if crate::slide_order::tag_version(wire::payload(r)?) == Some(10) => {
                walk(wire::payload(r)?, depth + 1, visit)?
            },
            _ if (0xf125..=0xf145).contains(&ty) && wire::record_version(r)? == 15 => {
                walk(wire::payload(r)?, depth + 1, visit)?
            },
            _ => {},
        }
    }
    Ok(())
}

pub(super) fn grouped(
    source: &[u8],
    staged: &mut Option<Vec<u8>>,
    updates: &[ShapeTextRewrite<'_>],
) -> Result<()> {
    let targets = targets(wire::payload(staged.as_deref().unwrap_or(source))?)?;
    // Most slides have no timed text.
    if targets.is_empty() {
        return Ok(());
    }
    let mut removed = BTreeSet::new();
    for item in updates {
        adjust(
            source,
            staged,
            &mut removed,
            &targets,
            item.shape_id,
            item.matches,
            &|| {
                (
                    TextChange::units(item.kind, item.before),
                    TextChange::units(item.after_kind, item.after),
                )
            },
        )?;
    }
    // Target offsets belong to the pre-splice slide. Apply all fixed
    // writes before changing the size of any enclosing timing record.
    if !removed.is_empty() {
        *staged = Some(remove::effects(
            staged.as_deref().unwrap_or(source),
            &removed,
        )?);
    }
    Ok(())
}

/// Follow the change of one shape's text from `old` to `new`.
pub(super) fn single(
    source: &[u8],
    staged: &mut Option<Vec<u8>>,
    id: u32,
    (old, new): &(Vec<u16>, Vec<u16>),
) -> Result<()> {
    let targets = targets(wire::payload(staged.as_deref().unwrap_or(source))?)?;
    adjust(
        source,
        staged,
        &mut BTreeSet::new(),
        &targets,
        id,
        &[],
        &|| (old.clone(), new.clone()),
    )
}
