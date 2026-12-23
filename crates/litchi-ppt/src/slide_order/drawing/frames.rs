//! Rewrite selected top-level shapes in one pass over the patriarch group.
use super::{Position, Result, ShapeEnum, Transaction, unsupported, wire};
use crate::Presentation;
use crate::slide_order::{
    blank::{find_nested, replace_nested},
    records::{Owner, Rewrite},
};
use std::collections::HashMap;

const GROUP: &[u16] = &[crate::RecordType::PPDrawing as u16, 0xf002, 0xf003];

type ApplyFrame<'a> = dyn FnMut(usize, &[u8], &mut Vec<u8>) -> Result<()> + 'a;

impl Transaction {
    pub(super) fn rewrite_frames(
        &self,
        reader: &Presentation,
        position: usize,
        shapes: &[ShapeEnum<'static>],
        mut selected: HashMap<u32, usize>,
        apply: &mut ApplyFrame<'_>,
    ) -> Result<Option<Rewrite>> {
        let missing = || unsupported("the slide needs one top-level shape per selected identifier");
        if shapes
            .iter()
            .filter(|s| selected.contains_key(&s.id()))
            .count()
            != selected.len()
        {
            return Err(missing());
        }
        let before = reader
            .record_bytes_in_snapshot(self.working.document.slides()[position].persist_id())?;
        let group = find_nested(before, GROUP)?.ok_or_else(missing)?;
        let mut output = Vec::with_capacity(group.len());
        for child in wire::children(group)? {
            let child = child?;
            if wire::record_type(child)? == 0xf004
                && let Some(id) = wire::shape_id_of(child)?
                && let Some(slot) = selected.remove(&id)
            {
                apply(slot, child, &mut output)?;
            } else {
                output.extend_from_slice(child);
            }
        }
        if !selected.is_empty() {
            return Err(missing());
        }
        if output == wire::payload(group)? {
            return Ok(None);
        }
        Ok(Some(Rewrite {
            owner: Owner::Slide(Position::new(position)),
            before: before.into(),
            after: replace_nested(before, GROUP, &output)?.into(),
        }))
    }
}
