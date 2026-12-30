//! Append one direct shape to the slide's patriarch group. The new
//! ClientTextbox owns its text inline, leaving every outline index intact.
use super::{
    Error, Position, Refusal, Result, Transaction, blank, order, read_payload_u32 as word, records,
};
use crate::{
    Anchor, RecordType, record_wire as wire,
    text_edit::Target,
    writer::{ShapeKind, escher},
};
use litchi_core::unit::ppt_master_i64_to_emu_i32 as emu;

pub(super) fn unsupported() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "drawing",
        reason: "the selected slide has an ambiguous drawing or shape count. Convert to PPTX before editing this slide",
    })
}

/// Reserve the next shape ID of a drawing in the document record.
pub(super) fn next_id(document: &[u8], drawing: u32) -> Result<(Vec<u8>, u32)> {
    reserve(document, drawing, 1)
}

fn reserve(document: &[u8], drawing: u32, count: u32) -> Result<(Vec<u8>, u32)> {
    blank::resize_drawing(document, drawing, blank::Resize::AppendShapes(count)).map_err(|error| {
        match error {
            Error::Refused(_) => Error::Refused(Refusal::UnsupportedElement {
                element: "drawing",
                reason: "the selected slide has no available shape ID range. Convert to PPTX before editing this slide",
            }),
            other => other,
        }
    })
}

/// The records of a slide that take new shapes.
pub(super) struct Host<'a> {
    pub(super) drawing: u32,
    owners: [&'a [u8]; 4],
    fdg: &'a [u8],
    count: u32,
}

impl<'a> Host<'a> {
    pub(super) fn read(source: &'a [u8], limits: crate::SourceLimits) -> Result<Self> {
        let pp =
            blank::find_nested(source, &[RecordType::PPDrawing as u16])?.ok_or_else(unsupported)?;
        let mut ids = std::collections::BTreeSet::new();
        records::inspect_shape_atoms(wire::payload(pp)?, limits, |sp| {
            ids.insert(word(sp, 8)?);
            Ok(())
        })?;
        order::drawing_root(pp).map_err(|error| match error {
            Error::Refused(_) => unsupported(),
            other => other,
        })?;
        let dg = wire::payload(pp)?;
        let fdg = blank::find_nested(dg, &[0xf008])?.ok_or_else(unsupported)?;
        let group = blank::find_nested(dg, &[0xf003])?.ok_or_else(unsupported)?;
        // Producers differ on whether the separate background counts.
        let count = word(fdg, 8)?;
        if count as usize != ids.len()
            && (count.checked_add(1) != Some(ids.len() as u32)
                || word(
                    blank::find_nested(dg, &[0xf004, 0xf00a])?.ok_or_else(unsupported)?,
                    12,
                )? & 0x400
                    == 0)
        {
            return Err(unsupported());
        }
        Ok(Self {
            drawing: u32::from(wire::record_instance(fdg)?),
            owners: [source, pp, dg, group],
            fdg,
            count,
        })
    }

    /// The patriarch group.
    pub(super) fn group(&self) -> &'a [u8] {
        self.owners[3]
    }

    /// The slide with `added` behind its other shapes: `count` containers,
    /// the last one with the shape ID `last`.
    pub(super) fn append(
        &self,
        source: &[u8],
        added: &[u8],
        count: u32,
        last: u32,
    ) -> Result<Vec<u8>> {
        self.insert(source, added, count, last, &self.owners)
    }

    pub(super) fn append_background(&self, id: u32) -> Result<Vec<u8>> {
        let mut added = Vec::new();
        escher::append_background(&mut added, id, None).map_err(|_| unsupported())?;
        // Insert before the solver, without growing the group itself.
        self.insert(self.owners[0], &added, 1, id, &self.owners[..3])
    }

    fn insert(
        &self,
        source: &[u8],
        added: &[u8],
        count: u32,
        last: u32,
        parents: &[&[u8]],
    ) -> Result<Vec<u8>> {
        let offset = |r: &[u8]| r.as_ptr() as usize - source.as_ptr() as usize;
        let end = offset(self.group()) + self.group().len();
        let mut bytes = Vec::with_capacity(source.len() + added.len());
        bytes.extend_from_slice(&source[..end]);
        bytes.extend_from_slice(added);
        bytes.extend_from_slice(&source[end..]);
        for owner in parents {
            let at = offset(owner) + 4;
            let len = u32::try_from(owner.len() - wire::HEADER_LEN + added.len())
                .map_err(|_| unsupported())?;
            bytes[at..at + 4].copy_from_slice(&len.to_le_bytes());
        }
        let at = offset(self.fdg) + wire::HEADER_LEN;
        bytes[at..at + 4].copy_from_slice(&(self.count + count).to_le_bytes());
        bytes[at + 4..at + 8].copy_from_slice(&last.to_le_bytes());
        Ok(bytes)
    }
}

impl Transaction {
    pub(crate) fn append_shape(
        &mut self,
        slide: Position,
        kind: ShapeKind,
        anchor: Anchor,
        text: String,
    ) -> Result<Target> {
        self.require_position(slide)?;
        let connector = match kind {
            ShapeKind::Connector => Some(0),
            ShapeKind::BentConnector => Some(1),
            ShapeKind::CurvedConnector => Some(2),
            _ => None,
        };
        if matches!(kind, ShapeKind::Line | ShapeKind::PictureFrame)
            || connector.is_some() && !text.is_empty()
            || text.contains(['\0', '\n'])
            || (anchor.width() == 0 || anchor.height() == 0)
                && (connector.is_none() || anchor.width() == anchor.height())
            || [anchor.left(), anchor.top(), anchor.right(), anchor.bottom()]
                .into_iter()
                .any(|n| i16::try_from(n).is_err())
        {
            return Err(Error::Refused(Refusal::InvalidElementValue {
                element: "shape",
                reason: "use a compact, nonempty anchor and CR between paragraphs. Connectors cannot carry text",
            }));
        }
        let mut shape = escher::UserShapeData {
            shape_type: kind.to_escher_type(),
            x: emu(i64::from(anchor.left())),
            y: emu(i64::from(anchor.top())),
            width: emu(anchor.width()),
            height: emu(anchor.height()),
            line_color: (kind != ShapeKind::TextBox).then_some(0),
            text: connector.is_none().then_some(text),
            ..Default::default()
        };
        if let Some(style) = connector {
            shape
                .extra_properties
                .push((crate::odraw::prop::Id::ShapeConnectorStyle.raw(), style));
        }
        self.append_drawing(slide, 1, &|next| {
            let mut added = Vec::new();
            escher::append_user_shape_container(&mut added, next, &shape)
                .map_err(|_| unsupported())?;
            Ok(added)
        })
    }

    /// A drawing occupies one position in the slide and a contiguous range
    /// of IDs including all its children. The first ID belongs to the root.
    pub(crate) fn append_drawing(
        &mut self,
        slide: Position,
        count: u32,
        build: &dyn Fn(u32) -> Result<Vec<u8>>,
    ) -> Result<Target> {
        self.append_to_drawing(slide, count, true, build)
    }

    /// Outline placeholders belong to SlideListWithText and need no new
    /// non-outline data flag on their SlidePersistAtom.
    pub(super) fn append_to_drawing(
        &mut self,
        slide: Position,
        count: u32,
        non_outline: bool,
        build: &dyn Fn(u32) -> Result<Vec<u8>>,
    ) -> Result<Target> {
        self.require_position(slide)?;
        let persist = self.document.slides()?[slide.get()].persist_id();
        let mut drawing = 0;
        let mut id = 0;
        self.stage_records(Some(slide), true, |view| {
            let source = view.slide.ok_or_else(unsupported)?.bytes;
            let doc = view.document.ok_or_else(unsupported)?;
            let host = Host::read(source, view.snapshot.limits)?;
            drawing = host.drawing;
            blank::validate_shape(view.snapshot, persist, drawing)?;
            let (document, next) = reserve(doc, drawing, count)?;
            id = next;
            let added = build(next)?;
            let bytes = host.append(source, &added, count, next + count - 1)?;
            Ok(records::Replacement {
                slide: Some(bytes),
                document: Some(document),
            })
        })?;
        if non_outline {
            self.set_slide_non_outline_data(slide, true)?;
        }
        blank::validate_shape(&self.working, persist, drawing)?;
        let index = self
            .working
            .document
            .slides()
            .iter()
            .position(|s| s.persist_id() == persist)
            .ok_or_else(unsupported)?;
        let presentation = self.working_presentation()?;
        let page = presentation.slide_at(index)?.ok_or_else(unsupported)?;
        let shapes = page.shapes()?;
        if shapes.last().is_none_or(|s| s.id() != id) {
            return Err(unsupported());
        }
        Ok(Target::new(slide, Position::new(shapes.len() - 1)))
    }
}
