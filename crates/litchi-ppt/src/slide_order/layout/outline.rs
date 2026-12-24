//! A positioned placeholder has two owners. The slide holds its shape and
//! OutlineTextRefAtom, the document holds its text in SlideListWithText.
use super::{
    Error, Geometry, P, PlaceholderContext, Refusal, Result, drawing, hints, master_record, wire,
};
use crate::slide_order::{SlidePayload, Snapshot, blank, read_payload_u32};
use crate::{
    AtomPlaceholderSize, PlaceholderAtom, Record, RecordType as T, text_interaction::TextType,
};

fn unsupported(element: &'static str) -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element,
        reason: "this layout needs an unambiguous master with matching text placeholders",
    })
}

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
    let value = value.replace("\r\n", "\r").replace('\n', "\r");
    let (kind, data) = if value.chars().all(|c| c <= '\u{ff}') {
        (T::TextBytesAtom, value.chars().map(|c| c as u8).collect())
    } else {
        (T::TextCharsAtom, wire::utf16(&value))
    };
    crate::text_edit::check_slide_text_bytes(data.len())?;
    Ok(atom(kind, 0, data))
}

struct Slot {
    master: u32,
    anchor: crate::Anchor,
}

impl Slot {
    // Two Content repeats the body master in two half-width slots.
    // Leave the same 96 master units between them as PowerPoint does.
    fn bounds(&self, ph: PlaceholderAtom) -> Result<crate::Anchor> {
        let a = self.anchor;
        if ph.size != AtomPlaceholderSize::Half {
            return Ok(a);
        }
        let gap = 48.min(a.width() / 8) as i32;
        let mid = a.left().midpoint(a.right());
        let (l, r) = if ph.position == 1 {
            (a.left(), mid - gap)
        } else {
            (mid + gap, a.right())
        };
        if let (Ok(l), Ok(t), Ok(r), Ok(b)) = (
            i16::try_from(l),
            i16::try_from(a.top()),
            i16::try_from(r),
            i16::try_from(a.bottom()),
        ) {
            Ok(crate::Anchor::small(l, t, r, b)?)
        } else {
            Ok(crate::Anchor::full(l, a.top(), r, a.bottom())?)
        }
    }

    fn shape(&self, id: u32, ph: PlaceholderAtom, textbox: Vec<u8>) -> Result<Vec<u8>> {
        // PowerPoint's rectangle, with fHaveMaster and fHaveAnchor.
        // The text id belongs to this shape, hspMaster to its master.
        let mut sp = id.to_le_bytes().to_vec();
        sp.extend(0x220u32.to_le_bytes());
        let mut options = Vec::new();
        for (key, value) in [
            (0x007fu16, 0x40000),
            (0x0080, id << 4),
            (0x01bf, 0x10000),
            (0x01ff, 0x10000),
            (0x0301, self.master),
        ] {
            options.extend(key.to_le_bytes());
            options.extend(value.to_le_bytes());
        }
        Ok(wire::container(
            0xf004,
            0,
            &[
                wire::encode(0xf00a, 2, 1, &sp)?,
                wire::encode(0xf00b, 3, 5, &options)?,
                self.bounds(ph)?.to_bytes(),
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

pub(in crate::slide_order) fn populate(
    snapshot: &Snapshot,
    payload: &mut SlidePayload,
    base: u32,
    geometry: Geometry,
    title: Option<&str>,
    body: Option<&str>,
) -> Result<()> {
    let mut layout = hints(geometry, &[0; 8])?;
    if geometry == Geometry::Blank && (title.is_some() || body.is_some()) {
        // [MS-PPT] 2.5.10 permits the title/body pair on a blank layout.
        layout = hints(Geometry::TitleBody, &[0; 8])?;
    }
    let requested = if title.is_some() {
        "title"
    } else if body.is_some() {
        "text"
    } else {
        "layout"
    };
    let missing = |error| match error {
        Error::Refused(_) => unsupported(requested),
        other => other,
    };
    // A title master only supplies centered titles and subtitles. Other
    // layouts use its parent main master, even after a title slide.
    let (mut master, mut context) =
        master_record(snapshot, payload.master_id, true).map_err(missing)?;
    let page = &mut payload.record;
    if context == PlaceholderContext::TitleMaster && geometry != Geometry::TitleSlide {
        payload.master_id = read_payload_u32(&master, 28)?;
        (master, context) = master_record(snapshot, payload.master_id, false).map_err(missing)?;
        page[28..32].copy_from_slice(&payload.master_id.to_le_bytes());
    }
    page[16..20].copy_from_slice(&(geometry as u32).to_le_bytes());
    page[20..28].copy_from_slice(&layout);
    if geometry == Geometry::BigObject {
        return if title.is_some() || body.is_some() {
            Err(unsupported(requested))
        } else {
            Ok(())
        };
    }
    let roles = if context == PlaceholderContext::TitleMaster {
        [P::MasterCenterTitle, P::MasterSubTitle]
    } else {
        [P::MasterTitle, P::MasterBody]
    };
    let mut slots = [None, None];
    drawing(&master, context, snapshot.limits, |shape| {
        if let Some(ph) = shape.placeholder
            && let Some(i) = roles.iter().position(|&kind| kind == ph.kind)
            && ph.position == i as i32
            && shape.depth == 2
            && let Some(anchor) = blank::find_nested(shape.bytes, &[0xf010])?
            && let Ok(anchor) =
                crate::Anchor::parse(anchor, &crate::client_anchor::Limits::default())
            && anchor.width() > 0
            && anchor.height() > 0
        {
            slots[i] = Some(Slot {
                master: shape.id,
                anchor,
            });
        }
        Ok(())
    })
    .map_err(missing)?;

    let group_path = &[T::PPDrawing.as_u16(), 0xf002, 0xf003];
    let group = blank::find_nested(page, group_path)?.ok_or_else(|| unsupported("layout"))?;
    let mut shapes = wire::payload(group)?.to_vec();
    let mut count = 2u32; // patriarch and background
    let mut texts = 0u32;
    let columns = geometry == Geometry::TwoColumns;
    for (i, (key, value)) in [("title", title), ("text", body), ("text", None)]
        .into_iter()
        .take(if columns { 3 } else { 2 })
        .enumerate()
    {
        if geometry == Geometry::Blank && i == 1 && body.is_none() {
            break;
        }
        let kind = match P::try_from(layout[i]) {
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
            if value.is_none() && (i > 0 || body.is_none()) {
                continue;
            }
            return Err(unsupported(if value.is_some() { key } else { "text" }));
        };
        let role = match kind {
            P::CenterTitle => TextType::CenterTitle,
            P::SubTitle => TextType::CenterBody,
            P::Body if columns => TextType::HalfBody,
            P::Body | P::VerticalBody => TextType::Body,
            _ => TextType::Title,
        };
        let text = text_atom(value.unwrap_or_default(), key)?;
        let mut ph = PlaceholderAtom {
            position: i as i32,
            kind,
            size: if columns && i != 0 {
                AtomPlaceholderSize::Half
            } else {
                AtomPlaceholderSize::Full
            },
            unused: [0; 2],
        };
        let textbox = if layout[i] == kind as u8 {
            payload.group.push(atom(
                T::TextHeaderAtom,
                i as u16,
                role.value().to_le_bytes().to_vec(),
            ));
            payload.group.push(text);
            texts += 1;
            wire::encode(
                T::OutlineTextRefAtom.as_u16(),
                0,
                0,
                &ph.position.to_le_bytes(),
            )?
        } else {
            // A title-only layout has no second outline slot. Keep the
            // additional body in its own unpositioned placeholder.
            ph.position = -1;
            let mut records = wire::encode(
                T::TextHeaderAtom.as_u16(),
                0,
                0,
                &role.value().to_le_bytes(),
            )?;
            records.extend(wire::encode(text.record_type_raw, 0, 0, &text.data)?);
            records
        };
        shapes.extend(slot.shape(base + count, ph, textbox)?);
        count += 1;
    }
    payload.group[0].data[8..12].copy_from_slice(&texts.to_le_bytes());
    let mut fdg = count.to_le_bytes().to_vec();
    fdg.extend((base + count - 1).to_le_bytes());
    *page = blank::replace_nested(page, group_path, &shapes)?;
    *page = blank::replace_nested(page, &[T::PPDrawing.as_u16(), 0xf002, 0xf008], &fdg)?;
    Ok(())
}
