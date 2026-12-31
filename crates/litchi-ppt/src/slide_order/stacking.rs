//! The order of sibling OfficeArt containers is their back-to-front order.
//! Move whole records so ids, client data and nested group coordinates stay
//! together. The patriarch and the background are outside the ordered set.
use std::collections::BTreeSet;

use super::{Error, Position, Refusal, Result, Transaction, blank, records::Replacement};
use crate::{
    RecordType, record_wire as wire,
    shapes::ShapeEnum,
    text_edit::{Target, native_shape_id},
};

const GROUP: u16 = 0xf003;
const SHAPE: u16 = 0xf004;
const PATH: &[u16] = &[RecordType::PPDrawing as u16, 0xf002, GROUP];

fn unsupported() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "shape order",
        reason: "repair the missing or ambiguous sibling records in PowerPoint before changing their order",
    })
}

/// Return the actual FSP of a shape or of the header of a group.
pub(super) fn identity(container: &[u8]) -> Result<(u32, u32)> {
    let header = match wire::record_type(container)? {
        GROUP => wire::children(container)?
            .next()
            .transpose()?
            .ok_or_else(unsupported)?,
        SHAPE => container,
        _ => return Err(unsupported()),
    };
    if wire::record_type(header)? != SHAPE {
        return Err(unsupported());
    }
    let sp = blank::find_nested(header, &[0xf00a])?.ok_or_else(unsupported)?;
    if sp.len() != 16 || wire::record_version(sp)? != 2 {
        return Err(unsupported());
    }
    Ok((
        super::read_payload_u32(sp, 8)?,
        super::read_payload_u32(sp, 12)?,
    ))
}

/// Follow the same projected child positions used to resolve the edit.
/// Verify each group's physical slot and id before entering its records.
pub(super) fn member<'a>(
    mut shapes: &'a [ShapeEnum<'static>],
    mut at: usize,
    members: &[usize],
    mut path: Option<&mut Vec<(usize, u32)>>,
) -> Result<(&'a [ShapeEnum<'static>], usize)> {
    for &next in members {
        let shape = shapes.get(at).ok_or_else(unsupported)?;
        if let Some(ref mut path) = path {
            path.push((
                shape.source_index().ok_or_else(unsupported)?,
                native_shape_id(shape),
            ));
        }
        shapes = shape.as_group().ok_or_else(unsupported)?.children();
        at = next;
    }
    Ok((shapes, at))
}

fn reorder(
    slide: &[u8],
    parents: &[(usize, u32)],
    expected: &[u32],
    from: usize,
    to: usize,
) -> Result<Vec<u8>> {
    let mut group = blank::find_nested(slide, PATH)?.ok_or_else(unsupported)?;
    for &(index, id) in parents {
        group = wire::children(group)?
            .nth(index + 1)
            .transpose()?
            .ok_or_else(unsupported)?;
        if wire::record_type(group)? != GROUP || identity(group)?.0 != id {
            return Err(unsupported());
        }
    }
    let mut records = wire::children(group)?;
    let patriarch = records.next().transpose()?.ok_or_else(unsupported)?;
    let (id, flags) = identity(patriarch)?;
    let required = if parents.is_empty() { 5 } else { 1 };
    if flags & 5 != required || wire::record_type(patriarch)? != SHAPE {
        return Err(unsupported());
    }
    let mut seen = BTreeSet::from([id]);
    let mut siblings = Vec::with_capacity(expected.len());
    for (i, child) in records.enumerate() {
        let child = child?;
        let (id, flags) = identity(child)?;
        if id == 0
            || !seen.insert(id)
            || flags & (4 | 8 | 0x400) != 0
            || expected.get(i) != Some(&id)
        {
            return Err(unsupported());
        }
        siblings.push(child);
    }
    if siblings.len() != expected.len() {
        return Err(unsupported());
    }
    let selected = siblings.remove(from);
    // A move copies the selected shape verbatim. Its FSP must be in
    // the position the renderer expects, even if found by ID above.
    let first = wire::payload(selected)?;
    let valid = match wire::record_type(selected)? {
        SHAPE => wire::record_type(first)? == 0xf00a,
        GROUP => {
            let mut header = wire::children(first)?;
            let bounds = header.next().transpose()?.ok_or_else(unsupported)?;
            let shape = header.next().transpose()?.ok_or_else(unsupported)?;
            wire::record_type(bounds)? == 0xf009 && wire::record_type(shape)? == 0xf00a
        },
        _ => false,
    };
    if !valid {
        return Err(unsupported());
    }
    siblings.insert(to, selected);
    // Reordering siblings changes no enclosing length. Overwrite only the
    // sibling range, leaving the drawing, group header and all owners intact.
    let mut output = slide.to_vec();
    let mut offset = patriarch.as_ptr() as usize - slide.as_ptr() as usize + patriarch.len();
    for sibling in siblings {
        output[offset..offset + sibling.len()].copy_from_slice(sibling);
        offset += sibling.len();
    }
    Ok(output)
}

impl Transaction {
    pub(crate) fn set_shape_order(
        &mut self,
        target: Target,
        members: &[usize],
        destination: Position,
    ) -> Result<()> {
        self.require_position(target.slide())?;
        let persist = self.document.slides()?[target.slide().get()].persist_id();
        let source = self
            .working
            .document
            .slides()
            .iter()
            .position(|s| s.persist_id() == persist)
            .ok_or(Error::Refused(Refusal::UncommittedSlideDependency))?;
        let presentation = self.working_presentation()?;
        let slide = presentation.slide_at(source)?.ok_or_else(unsupported)?;
        let mut parents = Vec::new();
        let (shapes, from) = member(
            slide.shapes()?,
            target.shape().get(),
            members,
            Some(&mut parents),
        )?;
        let to = destination.get();
        let shape = shapes
            .get(from)
            .ok_or(Error::Refused(Refusal::ElementNotFound {
                element: "shape",
            }))?;
        if shape.source_index() == Some(to) {
            return Ok(());
        }
        if to >= shapes.len() {
            return Err(Error::Refused(Refusal::InvalidElementValue {
                element: "shape order",
                reason: "choose a position within the drawing's siblings",
            }));
        }
        // A picture or embedded object without a preview still occupies
        // its own Selection Pane slot. Its container and id establish it.
        let mut ids = Vec::with_capacity(shapes.len());
        for (i, shape) in shapes.iter().enumerate() {
            if shape.source_index() != Some(i) {
                return Err(unsupported());
            }
            ids.push(native_shape_id(shape));
        }
        self.stage_records(Some(target.slide()), false, |view| {
            let bytes = view.slide.ok_or_else(unsupported)?.bytes;
            Ok(Replacement {
                slide: Some(reorder(bytes, &parents, &ids, from, to)?),
                document: None,
            })
        })?;
        let selected = ids.remove(from);
        ids.insert(to, selected);
        let updated = self.working_presentation()?;
        let page = updated.slide_at(source)?.ok_or_else(unsupported)?;
        let (updated, _) = member(page.shapes()?, target.shape().get(), members, None)?;
        if page.persist_id() != persist || !updated.iter().map(native_shape_id).eq(ids) {
            return Err(unsupported());
        }
        Ok(())
    }
}

pub(super) fn selected<'a>(
    slide: &'a crate::Slide<'_>,
    target: Target,
    members: &[usize],
) -> Result<&'a ShapeEnum<'static>> {
    let (siblings, index) = member(slide.shapes()?, target.shape().get(), members, None)?;
    siblings
        .get(index)
        .ok_or(Error::Refused(Refusal::ElementNotFound {
            element: "shape",
        }))
}

pub(super) fn check_preset(shape: &ShapeEnum<'_>) -> Result<()> {
    if matches!(shape,ShapeEnum::AutoShape(s) if s.newer_preset) {
        return Err(Error::Refused(Refusal::UnsupportedElement {
            element: "group member preset",
            reason: "this change would replace a newer PowerPoint preset with its outline. Change its appearance or text in PowerPoint",
        }));
    }
    Ok(())
}
