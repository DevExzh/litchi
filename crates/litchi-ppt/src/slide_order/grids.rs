//! Grid spacing atoms in slides, which only the document may hold.
//!
//! `PowerPoint` refuses a file with such a slide. Earlier versions of this
//! crate wrote the atom into every slide that they created.

use super::{Position, Result, Transaction, TransferPlan, records};
use crate::{RecordType, record_wire as wire};
use std::collections::HashSet;

/// Where a slide holds the atom.
const TAGS: [RecordType; 3] = [
    RecordType::ProgTags,
    RecordType::ProgBinaryTag,
    RecordType::BinaryTagData,
];

impl Transaction {
    /// Take the grid spacing atoms out of the slides of a changed
    /// presentation, as one more change of the transaction.
    pub(crate) fn drop_slide_grids(&mut self) -> Result<()> {
        let unchanged = !self.document.is_changed() && self.source.bytes() == self.working.bytes();
        if !self.working.has_slide_grid || self.working.has_signature || unchanged {
            return Ok(());
        }
        let editor = super::records_of(&self.working)?;
        let kept = self.document.slides()?;
        let kept: HashSet<u32> = kept.iter().map(|slide| slide.persist_id()).collect();
        let mut rewrites = Vec::new();
        for (position, slide) in self.working.document.slides().iter().enumerate() {
            // A removed slide stays as the removal recorded it.
            if !kept.contains(&slide.persist_id()) {
                continue;
            }
            let before = editor.persisted_record(slide.persist_id())?;
            let after = without_grid_spacing(before.clone())?;
            if before != after {
                rewrites.push(records::Rewrite {
                    owner: records::Owner::Slide(Position::new(position)),
                    before: before.into(),
                    after: after.into(),
                });
            }
        }
        if rewrites.is_empty() {
            return Ok(());
        }
        self.publish_element(rewrites)
    }
}

impl TransferPlan {
    /// The plan for a slide that a new edit inserts. A stored patch inserts
    /// the slide as it recorded it.
    pub(crate) fn without_grid_spacing(&self) -> Result<Self> {
        let mut plan = self.clone();
        plan.payload.record = without_grid_spacing(plan.payload.record)?;
        Ok(plan)
    }
}

/// A slide record to insert, without grid spacing atoms.
pub(super) fn without_grid_spacing(slide: Vec<u8>) -> Result<Vec<u8>> {
    match split(&slide).and_then(|(_, payload, _)| without_grid(payload, &TAGS)) {
        Some(children) => Ok(wire::rebuild(&slide, &children)?),
        None => Ok(slide),
    }
}

/// Whether a slide record holds a grid spacing atom.
pub(crate) fn holds_grid(slide: &[u8]) -> bool {
    split(slide).is_some_and(|(_, payload, _)| without_grid(payload, &TAGS).is_some())
}

/// The first of `records`, its payload and the records after it.
fn split(records: &[u8]) -> Option<(&[u8], &[u8], &[u8])> {
    let length = records.get(4..wire::HEADER_LEN)?.try_into().ok()?;
    let length = usize::try_from(u32::from_le_bytes(length)).ok()?;
    let (record, rest) = records.split_at_checked(wire::HEADER_LEN.checked_add(length)?)?;
    Some((record, &record[wire::HEADER_LEN..], rest))
}

/// `records` without the grid spacing atoms below `path`, or nothing if there
/// are none.
fn without_grid(records: &[u8], path: &[RecordType]) -> Option<Vec<u8>> {
    let wanted = path.first().unwrap_or(&RecordType::GridSpacing10Atom);
    let mut kept: Option<Vec<u8>> = None;
    let mut rest = records;
    while !rest.is_empty() {
        let start = records.len() - rest.len();
        let (record, payload, after) = split(rest)?;
        rest = after;
        let changed = if record[2..4] != wanted.as_u16().to_le_bytes()
            || (*wanted == RecordType::ProgBinaryTag
                && super::objects::tag_version(payload) != Some(10))
        {
            None
        } else if path.is_empty() {
            Some(Vec::new())
        } else {
            without_grid(payload, &path[1..]).map(|children| {
                // A tag without data goes with its name.
                let only_name = *wanted == RecordType::ProgBinaryTag
                    && split(&children).is_some_and(|(_, _, rest)| rest.is_empty());
                if children.is_empty() || only_name {
                    return Vec::new();
                }
                let length = u32::try_from(children.len()).unwrap_or(u32::MAX);
                [&record[..4], &length.to_le_bytes(), &children].concat()
            })
        };
        match (changed, &mut kept) {
            (Some(changed), kept) => kept
                .get_or_insert_with(|| records[..start].to_vec())
                .extend(changed),
            (None, Some(kept)) => kept.extend_from_slice(record),
            (None, None) => {},
        }
    }
    kept
}
