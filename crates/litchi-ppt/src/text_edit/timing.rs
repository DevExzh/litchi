//! Keep text targets in the slide timing tree with the text they name.
//! PowerPoint 97 AnimationInfoAtom and paragraph build records select
//! levels, not offsets. Only VisualShapeAtom text targets have positions.
use super::{Error, Refusal, Result, ShapeTextRewrite, body::TextChange};
use crate::{RecordType as T, record_wire as wire};
use std::collections::{BTreeMap, HashMap};

fn unsafe_range() -> Error {
    Error::Refused(Refusal::TextRangeDependency {
        record: "VisualShapeAtom",
    })
}

/// Borrow the original if only outline text changed. Copy the slide only
/// when there is a field to patch. This preserves producer-specific tags.
pub(super) fn adjust(
    source: &[u8],
    staged: &mut Option<Vec<u8>>,
    lookup: &mut dyn FnMut(u32, usize, usize) -> Result<Option<(usize, usize)>>,
) -> Result<()> {
    let page = staged.as_deref().unwrap_or(source);
    let mut patches = Vec::new();
    walk(page, 0, &mut |atom| {
        // Other target kinds use the same fields for chart indices, sound
        // references or reserved data.
        if atom.get(..8) != Some(&[2, 0, 0, 0, 1, 0, 0, 0]) {
            return Ok(());
        }
        let word = |i| litchi_core::binary::read_u32_le(atom, i).map_err(|_| unsafe_range());
        let id = word(8)?;
        let (a, b) = (word(12)? as usize, word(16)? as usize);
        if let Some((left, right)) = lookup(id, a, b)?
            && (left, right) != (a, b)
        {
            if atom.len() != 20 || right > i32::MAX as usize {
                return Err(unsafe_range());
            }
            patches.push((
                atom.as_ptr().addr() - page.as_ptr().addr() + 12,
                left as u32,
                right as u32,
            ));
        }
        Ok(())
    })?;
    for (at, left, right) in patches {
        let slide = staged.get_or_insert_with(|| source.to_vec());
        slide[at..at + 4].copy_from_slice(&left.to_le_bytes());
        slide[at + 4..at + 8].copy_from_slice(&right.to_le_bytes());
    }
    Ok(())
}

fn walk(record: &[u8], depth: usize, visit: &mut dyn FnMut(&[u8]) -> Result<()>) -> Result<()> {
    if depth > 128 {
        return Err(unsafe_range());
    }
    for r in wire::children(record)? {
        let r = r?;
        let ty = wire::record_type(r)?;
        match T::from(ty) {
            T::VisualShapeAtom => visit(wire::payload(r)?)?,
            T::ProgTags | T::BinaryTagData | T::AnimationInfo => walk(r, depth + 1, visit)?,
            T::ProgBinaryTag if crate::slide_order::tag_version(wire::payload(r)?) == Some(10) => {
                walk(r, depth + 1, visit)?
            },
            _ if (0xf125..=0xf145).contains(&ty) && wire::record_version(r)? == 15 => {
                walk(r, depth + 1, visit)?
            },
            _ => {},
        }
    }
    Ok(())
}

/// A whole-body replacement can move a complete paragraph. When the
/// paragraphs form a permutation, keep the effects in their original
/// sequence and point each one at its new position.
enum Mapping {
    Changes(TextChange, Vec<u16>),
    Moved(Vec<(usize, usize, usize)>),
}

impl Mapping {
    fn new(item: &ShapeTextRewrite<'_>) -> Self {
        let old = TextChange::units(item.kind, item.before);
        let new = TextChange::units(item.after_kind, item.after);
        if old.len() == new.len()
            && old.contains(&13)
            && let Some(moved) = permutation(&old, &new)
        {
            return Self::Moved(moved);
        }
        Self::Changes(TextChange::for_timing(&old, new), old)
    }

    fn bounds(&self, a: usize, b: usize) -> Option<(usize, usize)> {
        match self {
            Self::Changes(change, old) => change
                .replaced_paragraph(old, a, b)
                .or_else(|| change.animation(a, b)),
            Self::Moved(moved) => {
                let &(start, end, to) =
                    moved.get(moved.partition_point(|&(_, end, _)| end <= a))?;
                (a < b && b <= end).then(|| (to + (a - start), to + (b - start)))
            },
        }
    }
}

fn permutation(old: &[u16], new: &[u16]) -> Option<Vec<(usize, usize, usize)>> {
    let mut positions = HashMap::new();
    let mut at = 0;
    for part in new.split(|&c| c == 13) {
        if positions.insert(part, at).is_some() {
            return None;
        }
        at += part.len() + 1;
    }
    let mut moved: Vec<(usize, usize, usize)> = Vec::new();
    at = 0;
    for part in old.split(|&c| c == 13) {
        let to = positions.remove(part)?;
        let end = at + part.len() + 1;
        if let Some((prev, last, base)) = moved.last_mut()
            && *base + (at - *prev) == to
        {
            *last = end;
        } else {
            moved.push((at, end, to));
        }
        at = end;
    }
    positions.is_empty().then_some(moved)
}

pub(super) fn grouped(
    source: &[u8],
    staged: &mut Option<Vec<u8>>,
    updates: &[ShapeTextRewrite<'_>],
) -> Result<()> {
    // Most slides have no timed text. Only index edits when a text
    // target is found, and build each shape's mapping at most once.
    let mut index = None;
    adjust(source, staged, &mut |id, a, b| {
        let (ids, mappings) = index.get_or_insert_with(|| {
            let mut ids = BTreeMap::new();
            for (i, item) in updates.iter().enumerate() {
                ids.insert(item.shape_id, i);
            }
            let mut mappings = Vec::new();
            mappings.resize_with(updates.len(), || None);
            (ids, mappings)
        });
        let Some(&i) = ids.get(&id) else {
            return Ok(None);
        };
        let item = &updates[i];
        let cache = &mut mappings[i];
        let range = match item.mapping {
            Some(change) => change.animation(a, b),
            None => cache.get_or_insert_with(|| Mapping::new(item)).bounds(a, b),
        };
        range.map(Some).ok_or_else(unsafe_range)
    })
}

/// A run or paragraph insertion has an exact boundary, even between
/// repeated words. Reuse the mapping that moved the text annotations.
pub(super) fn single(
    source: &[u8],
    staged: &mut Option<Vec<u8>>,
    id: u32,
    change: &TextChange,
) -> Result<()> {
    adjust(source, staged, &mut |shape, a, b| {
        if id != shape {
            return Ok(None);
        }
        change.animation(a, b).map(Some).ok_or_else(unsafe_range)
    })
}
