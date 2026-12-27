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

type Patch = (usize, Option<(u32, u32)>);

/// Preflight and publication use the same ranges from the native atom.
fn changes(
    targets: &[Target],
    id: u32,
    old: &[u16],
    new: &[u16],
    edits: &[(usize, usize, usize)],
    patches: &mut Vec<Patch>,
) -> Result<()> {
    let own = targets.iter().filter(|t| t.shape == id);
    let ranges: Vec<_> = own.clone().map(|t| t.range).collect();
    let places = paragraphs::follow_matches(old, new, &ranges, edits).ok_or_else(unsafe_range)?;
    for (target, range) in own.zip(places) {
        if range == Some(target.range) {
            continue;
        }
        if !target.sized || range.is_some_and(|(_, right)| right > i32::MAX as usize) {
            return Err(unsafe_range());
        }
        patches.push((target.at, range.map(|(a, b)| (a as u32, b as u32))));
    }
    Ok(())
}

/// All offsets refer to the original slide. Update the fixed fields
/// before pruning any empty timing containers.
fn publish(source: &[u8], staged: &mut Option<Vec<u8>>, patches: Vec<Patch>) -> Result<()> {
    let mut removed = BTreeSet::new();
    for (at, range) in patches {
        if let Some((left, right)) = range {
            let slide = staged.get_or_insert_with(|| source.to_vec());
            slide[at..at + 4].copy_from_slice(&left.to_le_bytes());
            slide[at + 4..at + 8].copy_from_slice(&right.to_le_bytes());
        } else {
            removed.insert(at);
        }
    }
    if !removed.is_empty() {
        *staged = Some(remove::effects(
            staged.as_deref().unwrap_or(source),
            &removed,
        )?);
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
        !self.targets(shape)
            || changes(
                &self.0,
                shape,
                &before.encode_utf16().collect::<Vec<_>>(),
                &after.encode_utf16().collect::<Vec<_>>(),
                &[],
                &mut Vec::new(),
            )
            .is_ok()
    }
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
    let effects = TextEffects(targets(wire::payload(
        staged.as_deref().unwrap_or(source),
    )?)?);
    let mut patches = Vec::new();
    for item in updates {
        if effects.targets(item.shape_id) {
            changes(
                &effects.0,
                item.shape_id,
                &TextChange::units(item.kind, item.before),
                &TextChange::units(item.after_kind, item.after),
                item.matches,
                &mut patches,
            )?;
        }
    }
    publish(source, staged, patches)
}

/// Follow the change of one shape's text from `old` to `new`.
pub(super) fn single(
    source: &[u8],
    staged: &mut Option<Vec<u8>>,
    id: u32,
    (old, new): &(Vec<u16>, Vec<u16>),
) -> Result<()> {
    let targets = targets(wire::payload(staged.as_deref().unwrap_or(source))?)?;
    let mut patches = Vec::new();
    if targets.iter().any(|t| t.shape == id) {
        changes(&targets, id, old, new, &[], &mut patches)?;
    }
    publish(source, staged, patches)
}
