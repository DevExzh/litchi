//! A positioned placeholder has two owners. The slide holds its shape and
//! OutlineTextRefAtom, the document holds its text in SlideListWithText.
mod placement;
use super::{
    Error, Geometry, P, PlaceholderContext, Refusal, Result, drawing, hints, master_record, wire,
};
use crate::Anchor;
use crate::slide_order::{NewSlide, SlidePayload, Snapshot, blank, read_payload_u32};
use crate::{
    AtomPlaceholderSize, PlaceholderAtom, Record, RecordType as T, text_interaction::TextType,
};

#[cold]
#[inline(never)]
fn unsupported(element: &'static str) -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element,
        reason: "this layout needs an unambiguous master with matching text placeholders",
    })
}

#[inline(never)]
fn atom(kind: T, instance: u16, data: Vec<u8>) -> Record {
    Record {
        record_type: kind,
        record_type_raw: kind.as_u16(),
        version: 0,
        instance,
        data_length: data.len() as u32,
        data: data.into(),
        children: Vec::new(),
    }
}

fn text_atom(value: &str, key: &'static str) -> Result<Record> {
    if value.contains('\0') {
        return Err(Error::Refused(Refusal::InvalidElementValue {
            element: key,
            reason: "slide text cannot contain NUL",
        }));
    }
    if value.len() > 131_068 {
        // Even a compressed Latin-1 unit consumes at most two UTF-8 bytes.
        crate::text_edit::check_slide_text_bytes(value.len() / 2)?;
    }
    let paragraphs = breaks(value, '\r');
    let (kind, data) = crate::text_edit::encode_slide_text(&paragraphs)?;
    crate::text_edit::check_slide_text_bytes(data.len())?;
    Ok(atom(kind, 0, data))
}

/// Convert CR, LF or CR LF to a single native break.
pub(super) fn breaks(value: &str, mark: char) -> std::borrow::Cow<'_, str> {
    if !value.contains('\n') && (mark == '\r' || !value.contains('\r')) {
        return value.into();
    }
    let mut paragraphs = String::with_capacity(value.len());
    let mut last = '\0';
    for c in value.chars() {
        match c {
            '\n' if last == '\r' => {},
            '\r' | '\n' => paragraphs.push(mark),
            _ => paragraphs.push(c),
        }
        last = c;
    }
    paragraphs.into()
}

pub(super) fn title_role(kind: P) -> TextType {
    if kind == P::CenterTitle {
        TextType::CenterTitle
    } else {
        TextType::Title
    }
}

#[derive(Clone, Copy)]
struct Slot {
    master: u32,
    anchor: Anchor,
}

impl Slot {
    fn shape(
        &self,
        id: u32,
        ph: PlaceholderAtom,
        bounds: Anchor,
        textbox: Vec<u8>,
    ) -> Result<Vec<u8>> {
        // PowerPoint's rectangle, with fHaveMaster and fHaveAnchor.
        // The text id belongs to this shape, hspMaster to its master.
        let mut sp = id.to_le_bytes().to_vec();
        sp.extend(0x220u32.to_le_bytes());
        let mut options = Vec::new();
        for (key, value) in [
            (0x007fu16, 0x40000),
            (0x0080, id << 4),
            (0x0088, 1),
            (0x01bf, 0x10000),
            (0x01ff, 0x10000),
            (0x0301, self.master),
        ] {
            if key == 0x0088 && !matches!(ph.kind, P::VerticalTitle | P::VerticalBody) {
                continue;
            }
            options.extend(key.to_le_bytes());
            options.extend(value.to_le_bytes());
        }
        Ok(wire::container(
            0xf004,
            0,
            &[
                wire::encode(0xf00a, 2, 1, &sp)?,
                wire::encode(0xf00b, 3, (options.len() / 6) as u16, &options)?,
                bounds.to_bytes(),
                wire::encode(
                    0xf011,
                    15,
                    0,
                    &ph.to_bytes(PlaceholderContext::PresentationSlide)?,
                )?,
                wire::encode(0xf00d, 15, 0, &textbox)?,
            ],
        )?)
    }
}

/// The master placeholders of the slides inserted together.
#[derive(Default)]
pub(in crate::slide_order) struct Templates(Vec<((u32, bool), Template)>);

impl Templates {
    pub(in crate::slide_order) fn populate(
        &mut self,
        snapshot: &Snapshot,
        payload: &mut SlidePayload,
        base: u32,
        slide: &NewSlide<'_>,
    ) -> Result<()> {
        let geometry = slide.layout;
        let mut layout = hints(geometry, &[0; 8])?;
        if geometry == Geometry::Blank {
            // [MS-PPT] 2.5.10 permits the title/body pair on a blank layout.
            layout = hints(Geometry::TitleBody, &[0; 8])?;
        }
        let key = (payload.master_id, geometry == Geometry::TitleSlide);
        let found = match self.0.iter().position(|(k, _)| *k == key) {
            Some(found) => found,
            None => {
                let template =
                    Template::resolve(snapshot, key.0, key.1).map_err(|error| match error {
                        Error::Refused(_) if slide.title.is_some() => unsupported("title"),
                        Error::Refused(_) if slide.body.is_some() => unsupported("text"),
                        Error::Refused(_) => unsupported("layout"),
                        other => other,
                    })?;
                self.0.push((key, template));
                self.0.len() - 1
            },
        };
        self.0[found].1.fill(payload, base, slide, layout)
    }
}

struct Template {
    id: u32,
    slots: [Option<Slot>; 2],
    centered: Option<crate::DocumentDimensions>,
}

impl Template {
    fn resolve(snapshot: &Snapshot, mut id: u32, title: bool) -> Result<Self> {
        let (mut master, mut context) = master_record(snapshot, id, true)?;
        if context == PlaceholderContext::TitleMaster && !title {
            id = read_payload_u32(&master, 28)?;
            (master, context) = master_record(snapshot, id, false)?;
        } else if title
            && context == PlaceholderContext::MainMaster
            && snapshot.document.masters().len() > 1
        {
            // Match the selected design by its parent's ID, never by list order.
            let editor = crate::embedded::object::Editor::open_records_arc_with_limit(
                snapshot.shared_bytes(),
                snapshot.limits.max_package_bytes,
                snapshot.limits,
            )?;
            let mut paired = None;
            for m in snapshot.document.masters() {
                let bytes = editor.source_record(m.persist_id())?;
                if wire::record_type(bytes)? == T::Slide.as_u16()
                    && read_payload_u32(bytes, 28)? == id
                    && paired.replace(m.master_id()).is_some()
                {
                    return Err(unsupported("layout"));
                }
            }
            if let Some(pair) = paired {
                id = pair;
                (master, context) = master_record(snapshot, id, true)?;
            }
        }
        Self::from_master(snapshot, id, &master, context)
    }

    fn from_master(
        snapshot: &Snapshot,
        id: u32,
        master: &[u8],
        context: PlaceholderContext,
    ) -> Result<Self> {
        let roles = if context == PlaceholderContext::TitleMaster {
            [P::MasterCenterTitle, P::MasterSubTitle]
        } else {
            [P::MasterTitle, P::MasterBody]
        };
        let mut slots = [None, None];
        drawing(master, context, snapshot.limits, &mut |shape| {
            if let Some(ph) = shape.placeholder
                && let Some(i) = roles.iter().position(|&kind| kind == ph.kind)
                && ph.position == i as i32
                && shape.depth == 2
                && let Some(anchor) = blank::find_nested(shape.bytes, &[0xf010])?
                && let Ok(anchor) = Anchor::parse(anchor, &crate::client_anchor::Limits::default())
                && anchor.width() > 0
                && anchor.height() > 0
            {
                slots[i] = Some(Slot {
                    master: shape.id,
                    anchor,
                });
            }
            Ok(())
        })?;

        Ok(Self {
            id,
            slots,
            centered: placement::centered(snapshot, context == PlaceholderContext::TitleMaster),
        })
    }

    fn fill(
        &self,
        payload: &mut SlidePayload,
        base: u32,
        slide: &NewSlide<'_>,
        layout: [u8; 8],
    ) -> Result<()> {
        let (geometry, title, body) = (slide.layout, slide.title, slide.body);
        let page = &mut payload.record;
        payload.master_id = self.id;
        page[16..20].copy_from_slice(&(geometry as u32).to_le_bytes());
        page[20..28].copy_from_slice(&layout);
        page[28..32].copy_from_slice(&self.id.to_le_bytes());
        if geometry == Geometry::BigObject {
            return if title.is_some() || body.is_some() {
                Err(unsupported(if title.is_some() { "title" } else { "text" }))
            } else {
                Ok(())
            };
        }
        let slots = &self.slots;
        let group_path = &[T::PPDrawing.as_u16(), 0xf002, 0xf003];
        let group = blank::find_nested(page, group_path)?.ok_or_else(|| unsupported("layout"))?;
        let mut shapes = wire::payload(group)?.to_vec();
        let mut count = 2u32; // patriarch and background
        let mut texts = 0u32;
        let mut heading = None;
        let columns = geometry == Geometry::TwoColumns;
        let body_slot = if matches!(geometry, Geometry::TwoRowsColumn | Geometry::TwoColumnsRow) {
            3
        } else {
            1
        };
        for (i, (key, value)) in [("title", title), ("text", body), ("text", None)]
            .into_iter()
            .take(if columns { 3 } else { 2 })
            .enumerate()
        {
            if geometry == Geometry::Blank && i == 1 && body.is_none() {
                break;
            }
            let pos = if i == 1 { body_slot } else { i };
            let kind = match P::try_from(layout[pos]) {
                Ok(
                    kind @ (P::Title
                    | P::CenterTitle
                    | P::VerticalTitle
                    | P::Body
                    | P::VerticalBody
                    | P::SubTitle),
                ) => kind,
                _ if value.is_some() => P::Body,
                _ => continue,
            };
            let Some(slot) = &slots[i.min(1)] else {
                if value.is_some() {
                    return Err(unsupported(key));
                }
                // The n-th header belongs to the n-th text slot of the
                // layout. As PowerPoint does for an absent title, keep its
                // empty header in front of the body, without a shape.
                if i == 0 && slots[1].is_some() && layout[body_slot] != 0 {
                    payload.group.push(atom(
                        T::TextHeaderAtom,
                        0,
                        title_role(kind).value().to_le_bytes().to_vec(),
                    ));
                    texts += 1;
                }
                continue;
            };
            let mut ph = PlaceholderAtom {
                position: pos as i32,
                kind,
                size: AtomPlaceholderSize::Full,
                unused: [0; 2],
            };
            let mut bounds = placement::place(slots, geometry, &mut ph, self.centered)?;
            if i == 0 && title.is_some() {
                heading = Some(bounds);
            }
            let role = match kind {
                P::SubTitle => TextType::CenterBody,
                _ if ph.size == AtomPlaceholderSize::Half => TextType::HalfBody,
                P::Body | P::VerticalBody => TextType::Body,
                _ => title_role(kind),
            };
            let text = text_atom(value.unwrap_or_default(), key)?;
            // The reference counts headers, not layout slots: objects may
            // stand between the title and the body.
            let ordinal = texts;
            let textbox = if layout[pos] == kind as u8 {
                payload.group.push(atom(
                    T::TextHeaderAtom,
                    ordinal as u16,
                    role.value().to_le_bytes().to_vec(),
                ));
                payload.group.push(text);
                texts += 1;
                wire::encode(T::OutlineTextRefAtom.as_u16(), 0, 0, &ordinal.to_le_bytes())?
            } else {
                // A title-only layout has no second outline slot. Keep the
                // additional body in its own unpositioned placeholder.
                ph.position = -1;
                bounds = placement::below_text(bounds, heading.as_mut_slice())?;
                inline_text(role, &text)?
            };
            shapes.extend(slot.shape(base + count, ph, bounds, textbox)?);
            count += 1;
        }
        payload.group[0].data[8..12].copy_from_slice(&texts.to_le_bytes());
        let mut fdg = count.to_le_bytes().to_vec();
        fdg.extend((base + count - 1).to_le_bytes());
        *page = blank::replace_nested(page, group_path, &shapes)?;
        *page = blank::replace_nested(page, &[T::PPDrawing.as_u16(), 0xf002, 0xf008], &fdg)?;
        Ok(())
    }
}

fn inline_text(role: TextType, text: &Record) -> Result<Vec<u8>> {
    let mut records = wire::encode(
        T::TextHeaderAtom.as_u16(),
        0,
        0,
        &role.value().to_le_bytes(),
    )?;
    records.extend(wire::encode(text.record_type_raw, 0, 0, &text.data)?);
    Ok(records)
}

/// Restore a missing shape without moving any existing outline references.
/// With no outline, PowerPoint stores the title in the shape itself.
pub(super) fn restore_title(
    edit: &mut super::Transaction,
    position: super::Position,
    layout: super::SlideLayout,
    inline: Option<&str>,
) -> Result<()> {
    // This slide already has a master. Selecting its paired title master
    // here would also change the inheritance of every existing shape.
    let id = layout.master_id;
    let (master, context) =
        master_record(&edit.working, id, layout.geometry == Geometry::TitleSlide)?;
    let template = Template::from_master(&edit.working, id, &master, context)?;
    let slot = template.slots[0].ok_or_else(|| unsupported("title"))?;
    let kind = match P::try_from(layout.placeholders[0]) {
        Ok(kind @ (P::Title | P::CenterTitle | P::VerticalTitle)) => kind,
        _ if layout.geometry == Geometry::Blank && inline.is_some() => P::Title,
        _ => return Err(unsupported("title")),
    };
    let mut ph = PlaceholderAtom {
        position: 0,
        kind,
        size: AtomPlaceholderSize::Full,
        unused: [0; 2],
    };
    let bounds = placement::place(&template.slots, layout.geometry, &mut ph, template.centered)?;
    edit.append_to_drawing(position, 1, inline.is_some(), &|next| {
        let mut ph = ph;
        let textbox = if let Some(value) = inline {
            ph.position = -1;
            inline_text(title_role(kind), &text_atom(value, "title")?)?
        } else {
            wire::encode(T::OutlineTextRefAtom.as_u16(), 0, 0, &0u32.to_le_bytes())?
        };
        slot.shape(next, ph, bounds, textbox)
    })?;
    Ok(())
}

impl super::Transaction {
    /// A copy's text shorthand addresses the first body slot, even when
    /// another placeholder comes first in drawing order.
    pub(in crate::slide_order) fn set_copy_body(
        &mut self,
        position: super::Position,
        value: &str,
    ) -> Result<()> {
        use crate::slide_order::{order, persisted_record};
        let missing = || unsupported("text");
        let persist = self.document.slides()?[position.get()].persist_id();
        let index = self
            .working
            .document
            .slides()
            .iter()
            .position(|s| s.persist_id() == persist)
            .ok_or_else(missing)?;
        let reader = self.working_presentation()?;
        let slide = reader.slide_at(index)?.ok_or_else(missing)?;
        let layout = slide.layout().ok_or_else(missing)?;
        let geometry = layout.geometry;
        let body_slot = layout.placeholders.iter().position(|&hint| {
            matches!(
                P::try_from(hint),
                Ok(P::Body | P::VerticalBody | P::SubTitle)
            )
        });
        let mut target = None;
        let mut text_boxes = Vec::new();
        let slots = drawing(
            &persisted_record(&self.working, persist)?,
            PlaceholderContext::PresentationSlide,
            self.working.limits,
            &mut |shape| {
                // A table's text belongs to nested cells. Its group header
                // holds the enclosing anchor in slide coordinates.
                let group =
                    shape.depth == 3 && blank::find_nested(shape.bytes, &[0xf009])?.is_some();
                if (group
                    || (shape.depth == 2 && blank::find_nested(shape.bytes, &[0xf00d])?.is_some()))
                    && let Some(anchor) = blank::find_nested(shape.bytes, &[0xf010])?
                {
                    text_boxes.push(Anchor::parse(
                        anchor,
                        &crate::client_anchor::Limits::default(),
                    )?);
                }
                let Some(ph) = shape.placeholder else {
                    return Ok(());
                };
                // PowerPoint also stores body text in unpositioned content
                // placeholders. A picture or table has no such text box.
                let content = ph.kind == P::Object
                    && ph.position == -1
                    && blank::find_nested(shape.bytes, &[0xf00d])?.is_some();
                if (content || matches!(ph.kind, P::Body | P::VerticalBody | P::SubTitle))
                    && (ph.position == -1 || usize::try_from(ph.position).ok() == body_slot)
                {
                    order::placeholder(shape.bytes)?;
                    if shape.depth != 2 || target.replace(shape.id).is_some() {
                        return Err(missing());
                    }
                    // Outline indices count text headers, independently of
                    // the layout slots occupied by non-text objects.
                    let textbox =
                        blank::find_nested(shape.bytes, &[0xf00d])?.ok_or_else(missing)?;
                    let payload = wire::payload(textbox)?;
                    order::text(payload)?;
                    let role = match crate::odraw::textbox_text_records(
                        payload,
                        slide.outline_text_bodies(),
                        crate::odraw::limits_for_source(self.working.limits).max_records,
                    )? {
                        crate::odraw::TextRecords::Outline { body, .. } => body.text_type(),
                        crate::odraw::TextRecords::Inline(bytes) => {
                            TextType::parse(read_payload_u32(wire::payload(bytes)?, 0)?)
                                .map_err(|_| missing())?
                        },
                        crate::odraw::TextRecords::Unresolved(_) => return Err(missing()),
                    };
                    if !matches!(
                        (ph.kind, role),
                        (P::SubTitle, TextType::CenterBody)
                            | (
                                P::Body | P::VerticalBody | P::Object,
                                TextType::Body | TextType::HalfBody | TextType::QuarterBody
                            )
                    ) {
                        return Err(missing());
                    }
                }
                Ok(())
            },
        )?;
        if let Some(id) = target {
            let index = slide
                .shape_by_id(id)?
                .and_then(|s| s.source_index())
                .ok_or_else(missing)?;
            let target = crate::text_edit::Target::new(position, super::Position::new(index));
            return self.set_shape_text(target, breaks(value, '\r').into_owned());
        }
        if geometry == Geometry::BigObject {
            return Err(missing());
        }
        let id = layout.master_id;
        let (master, context) = master_record(&self.working, id, geometry == Geometry::TitleSlide)?;
        let template = Template::from_master(&self.working, id, &master, context)?;
        let slot = template.slots[1].ok_or_else(missing)?;
        let (kind, role) = match geometry {
            Geometry::TitleSlide => (P::SubTitle, TextType::CenterBody),
            Geometry::VerticalTitleBody | Geometry::VerticalTwoRows => {
                (P::VerticalBody, TextType::Body)
            },
            _ => (P::Body, TextType::Body),
        };
        let mut ph = PlaceholderAtom {
            position: body_slot.unwrap_or(1) as i32,
            kind,
            size: AtomPlaceholderSize::Full,
            unused: [0; 2],
        };
        let bounds = placement::place(&template.slots, geometry, &mut ph, template.centered)?;
        // A deleted subtitle can leave a vacant header and proofing data.
        // Restore its reference rather than creating a second body.
        let mut bodies = slide
            .outline_text_bodies()
            .iter()
            .enumerate()
            .filter(|(_, body)| {
                !matches!(body.text_type(), TextType::Title | TextType::CenterTitle)
            });
        if let Some((index, body)) = bodies.next() {
            if bodies.next().is_some()
                || body.text_type() != role
                || !super::title::vacant(body)?
                || body_slot.is_none_or(|at| slots.occupied[at] != 0)
            {
                return Err(missing());
            }
            let target = self.append_to_drawing(position, 1, false, &|next| {
                let textbox = wire::encode(
                    T::OutlineTextRefAtom.as_u16(),
                    0,
                    0,
                    &(index as u32).to_le_bytes(),
                )?;
                slot.shape(next, ph, bounds, textbox)
            })?;
            return self.set_shape_text(target, breaks(value, '\r').into_owned());
        }
        ph.position = -1;
        let bounds = placement::below_text(bounds, &mut text_boxes)?;
        self.append_to_drawing(position, 1, true, &|next| {
            slot.shape(
                next,
                ph,
                bounds,
                inline_text(role, &text_atom(value, "text")?)?,
            )
        })?;
        Ok(())
    }
}
