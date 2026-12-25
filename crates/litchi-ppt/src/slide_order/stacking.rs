//! The order of sibling OfficeArt containers is their back-to-front order.
//! Move whole records so ids, client data and nested group coordinates stay
//! together. The patriarch and the background are outside the ordered set.
use std::collections::BTreeSet;

use super::{Error, Position, Refusal, Result, Transaction, blank, records::Replacement};
use crate::{
    RecordType, record_wire as wire,
    text_edit::{Target, native_shape_id},
};

const GROUP: u16 = 0xf003;
const SHAPE: u16 = 0xf004;
const PATH: &[u16] = &[RecordType::PPDrawing as u16, 0xf002, GROUP];

fn unsupported() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "shape order",
        reason: "the slide needs one identifiable OfficeArt container per top-level shape",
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

fn reorder(slide: &[u8], expected: &[u32], from: usize, to: usize) -> Result<Vec<u8>> {
    let group = blank::find_nested(slide, PATH)?.ok_or_else(unsupported)?;
    let mut records = wire::children(group)?;
    let patriarch = records.next().transpose()?.ok_or_else(unsupported)?;
    let (id, flags) = identity(patriarch)?;
    if flags & 5 != 5 || wire::record_type(patriarch)? != SHAPE {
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
    let mut payload = Vec::with_capacity(group.len() - wire::HEADER_LEN);
    payload.extend_from_slice(patriarch);
    for sibling in siblings {
        payload.extend_from_slice(sibling);
    }
    blank::replace_nested(slide, PATH, &payload)
}

impl Transaction {
    pub(crate) fn set_shape_order(&mut self, target: Target, destination: Position) -> Result<()> {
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
        let shapes = slide.shapes()?;
        let from = target.shape().get();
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
                reason: "the destination must be within the slide's top-level shape list",
            }));
        }
        // Importers can omit a picture or OLE frame without a preview.
        // Do not count such a frame when establishing a visible position.
        if shapes[..=from.max(to)]
            .iter()
            .any(|s| s.as_picture().is_some_and(|p| p.blip_id().is_none()))
        {
            return Err(unsupported());
        }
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
                slide: Some(reorder(bytes, &ids, from, to)?),
                document: None,
            })
        })?;
        let selected = ids.remove(from);
        ids.insert(to, selected);
        let updated = self.working_presentation()?;
        let page = updated.slide_at(source)?.ok_or_else(unsupported)?;
        if page.persist_id() != persist || !page.shapes()?.iter().map(native_shape_id).eq(ids) {
            return Err(unsupported());
        }
        Ok(())
    }
}
