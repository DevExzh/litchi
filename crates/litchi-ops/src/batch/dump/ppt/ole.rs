//! Independent OLE additions come last so their size never displaces text.
use super::{
    ElementKind, FileFormat, History, Loss, Losses, Out, Presentation, Props, SemanticLimits,
    ShapeEnum, placeholder, push, shown,
};
use crate::batch::dump::trial;
use crate::format::ppt::node::length;
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_ooxml_common::embedded::{PLACEHOLDER, is_prog_id};
use litchi_ppt::embedded::object::{ContainerKind, ExternalObject, ObjectSubtype};
use std::collections::HashMap;

pub(super) struct Frame {
    pub(super) below: Option<usize>,
    id: u32,
    slot: Option<u32>,
    props: Props<'static>,
}

#[derive(Default)]
pub(super) struct Objects {
    frames: Vec<(usize, usize, usize, Frame)>,
    pub(super) previews: Vec<Option<String>>,
}

pub(super) fn frame(shape: &ShapeEnum<'static>, losses: &mut Losses) -> Option<Frame> {
    let picture = shape.as_picture()?;
    let p = picture.properties();
    if p.width <= 0 || p.height <= 0 || p.hidden {
        return None;
    }
    let mut props = Props::new();
    for (key, x, n) in [("x", p.x, p.width), ("y", p.y, p.height)] {
        i16::try_from(x).ok()?;
        i16::try_from(x.checked_add(n)?).ok()?;
        push(&mut props, key, shown(length(x)).into());
    }
    push(&mut props, "width", shown(length(p.width)).into());
    push(&mut props, "height", shown(length(p.height)).into());
    placeholder::label(&mut props, "name", shape.name(), losses);
    placeholder::label(&mut props, "alt", shape.description(), losses);
    Some(Frame {
        below: None,
        id: picture.external_object_id()?,
        slot: picture.blip_id().map(u32::from),
        props,
    })
}

impl Objects {
    pub(super) fn collect(
        &mut self,
        slide: usize,
        source_slide: usize,
        ordinal: usize,
        frame: Frame,
    ) {
        self.frames.push((slide, source_slide, ordinal, frame));
    }

    pub(super) fn is_empty(&self) -> bool {
        self.frames.is_empty()
    }

    pub(super) fn write(
        self,
        reader: &Presentation,
        out: &mut Out,
        history: &mut History,
        losses: &mut Losses,
        before_metadata: usize,
    ) {
        let Ok(Some(list)) = reader.ole_objects() else {
            losses.add(Loss::Objects);
            return;
        };
        let mut files = HashMap::new();
        for obj in &list.objects {
            if let ExternalObject::Object(def) = obj
                && matches!(def.kind, ContainerKind::Embedded(_))
                && let Some(name) = def.program_id.as_deref()
                && is_prog_id(name)
                && !matches!(
                    def.object.subtype,
                    ObjectSubtype::Graph | ObjectSubtype::Equation | ObjectSubtype::ExcelChart
                )
            {
                files.insert(obj.id(), (obj.persist_id(), name));
            }
        }
        let pictures = std::cell::OnceCell::new();
        let mut previews = self.previews;
        let mut positions = Vec::new();
        let mut stored = HashMap::<u32, (String, usize)>::new();
        let (mut current, mut ordinal) = (0, 0);
        let required = out.items.len();
        let metadata = required > before_metadata;
        let maximum = SemanticLimits::default().max_staged_bytes();
        for (
            slide,
            source_slide,
            picture,
            Frame {
                below,
                id,
                slot,
                mut props,
            },
        ) in self.frames
        {
            let Some(&(persist, name)) = files.get(&id) else {
                super::losses::warning(
                    out,
                    super::Code::UnsupportedElement,
                    format!(
                        "PPT dump leaves out /slide[{source_slide}]/picture[{picture}] because it is a linked or unsupported object"
                    ),
                );
                continue;
            };
            if history.retained() >= SemanticLimits::default().max_snapshot_bytes() {
                losses.limited = true;
                losses.add(Loss::Objects);
                continue;
            }
            let data = if let Some((path, len)) = stored.get(&persist) {
                (path.clone(), *len)
            } else {
                let Some(data) = reader
                    .ole_storage(persist)
                    .ok()
                    .flatten()
                    .and_then(|s| s.decompressed_bytes(maximum).ok())
                    .filter(|b| {
                        crate::format::embedded::ppt::stored_program(b, Some(name))
                            .ok()
                            .flatten()
                            == Some(name)
                    })
                else {
                    losses.add(Loss::Objects);
                    continue;
                };
                (data_uri(&data), data.len())
            };
            let text = placeholder::text_bytes(&props);
            let mut size = data.1;
            let mut saved = None;
            if let Some(index) = slot.map(|id| id as usize - 1)
                && let Some(previous) = previews.get_mut(index)
            {
                if let Some(path) = previous.as_ref() {
                    push(&mut props, "preview", path.clone().into());
                } else if let Some(Some(image)) = pictures
                    .get_or_init(|| reader.picture_slots().unwrap_or_default())
                    .get(index)
                    && let Ok(Some(data)) = image.file_data_within(maximum as u64)
                    && let Some((_, bytes)) = super::pictures::standalone(image.kind(), data)
                    && litchi_ppt::writer::blip::picture_payload(&bytes).is_ok()
                {
                    size += bytes.len();
                    if bytes.as_ref() != PLACEHOLDER {
                        push(&mut props, "preview", data_uri(&bytes).into());
                    }
                    saved = Some(previous);
                } else {
                    losses.add(Loss::Previews);
                }
            } else {
                losses.add(Loss::Previews);
            }
            if size.div_ceil(3) * 4 + 2 * text + 65536 > maximum {
                losses.add(Loss::Objects);
                continue;
            }
            if !history.object(slide, size, text, metadata) {
                losses.limited = true;
                losses.add(Loss::Objects);
                continue;
            }
            if current != slide {
                current = slide;
                ordinal = 0;
            }
            ordinal += 1;
            if let Some(n) = below {
                positions.push((slide, ordinal, n + ordinal));
            }
            let path = format!("ppt:/slide[{slide}]/ole[{ordinal}]");
            if let Some(previous) = saved {
                *previous = Some(path.clone());
            }
            stored.entry(persist).or_insert((path, data.1));
            push(&mut props, "progId", name.to_owned().into());
            push(&mut props, "src", data.0.into());
            out.add(&format!("/slide[{slide}]"), ElementKind::Ole, props);
        }
        // Keep all preview references valid until the last add. Moving
        // an object earlier can change the picture ordinal it references.
        for (slide, ordinal, z) in positions {
            if (metadata
                && history.total().saturating_add(33 << 20)
                    > SemanticLimits::default().max_snapshot_bytes() / 2)
                || !super::stack(out, history, slide, "ole", ordinal, z)
            {
                losses.limited = true;
                losses.add(Loss::Objects);
                break;
            }
        }
        if out.items.len() > required {
            let mut ranks = vec![0; required];
            ranks.extend(1..=(out.items.len() - required) as u32);
            trial::settle(
                FileFormat::Ppt,
                &mut out.items,
                &mut ranks,
                false,
                &|_, _| history.retained(),
                &mut |_, _, _| {
                    losses.limited = true;
                    losses.add(Loss::Objects)
                },
            );
            if metadata {
                // The property edit stays last so its bytes only count once.
                out.items[before_metadata..].rotate_left(1);
            }
        }
    }
}

fn data_uri(data: &[u8]) -> String {
    let mut uri = String::from("data:application/octet-stream;base64,");
    STANDARD.encode_string(data, &mut uri);
    uri
}

#[test]
fn a_file_among_many_paragraphs_needs_no_trial_replay() {
    use crate::{Key, NewNode};
    let slide = NewNode::wire("slide").prop(Key::wire("text"), "Body\n".repeat(700) + "End");
    let deck = crate::create(FileFormat::Ppt)
        .unwrap()
        .add("/", slide)
        .unwrap()
        .file;
    let ole = NewNode::wire("ole").prop(Key::wire("src"), "data:text/plain;base64,TGl0Y2hp");
    let file = deck.add("/slide[1]", ole).unwrap().file;
    let file = file
        .set("/metadata", Props::from_wire([("title", "Agenda")]))
        .unwrap();
    trial::REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    assert_eq!(
        dump.items().last().unwrap().path.as_deref(),
        Some("/metadata")
    );
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("ole"))
    );
}
