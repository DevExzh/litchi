//! Emit each stored picture once. Further frames refer to the first added
//! frame, so removing an optional tail never changes a retained path.
#[cfg(test)]
use super::FileFormat;
use super::{
    Code, ElementKind, History, Loss, Losses, Out, Props, SemanticLimits, losses::warning, ole,
    push, shown,
};
#[cfg(test)]
use crate::batch::dump::trial;
use crate::format::ppt::node::length;
use base64::Engine as _;
use litchi_ppt::{
    Presentation, odraw,
    shapes::{PictureFrameKind, ShapeEnum},
    slide_order::DrawingDefaults,
    writer::{PictureId, PictureKind, blip},
};

enum Content {
    Picture(PictureId, Props<'static>),
    Object(ole::Frame),
}

struct Frame {
    slide: usize,
    source_slide: usize,
    source: usize,
    below: Option<usize>,
    // Keep the original position even for an unreadable or unsupported picture.
    picture: Option<Content>,
}

#[derive(Default)]
pub(super) struct Pictures(Vec<Frame>);

impl Pictures {
    pub(super) fn collect(
        &mut self,
        (slide, source_slide, source): (usize, usize, usize),
        shape: &ShapeEnum<'static>,
        native: Option<(&odraw::Shape<'_>, &DrawingDefaults)>,
        losses: &mut Losses,
    ) {
        let picture = if shape
            .as_picture()
            .is_some_and(|p| p.frame_kind() != PictureFrameKind::Picture)
        {
            ole::frame(shape, losses).map(Content::Object)
        } else {
            native
                .and_then(|(native, defaults)| frame(shape, native, defaults))
                .map(|(id, props)| Content::Picture(id, props))
        };
        self.0.push(Frame {
            slide,
            source_slide,
            source,
            below: None,
            picture,
        });
    }

    pub(super) fn restacks(&self) -> bool {
        self.0.iter().any(|frame| frame.below.is_some())
    }

    pub(super) fn on_slide(&self, slide: usize) -> bool {
        self.0.last().is_some_and(|frame| frame.slide == slide)
    }

    /// Walk the planned stack from front to back once. Each subsequent
    /// frame sits behind the last one. Synthetic placeholders stay behind
    /// every picture because they have no original position.
    pub(super) fn place(&mut self, slide: usize, front: &[Option<usize>]) {
        let mut below = front;
        let mut later_picture = false;
        let mut later_attachment = false;
        for frame in self.0.iter_mut().rev().take_while(|f| f.slide == slide) {
            while matches!(below.first(), Some(Some(at)) if *at > frame.source) {
                below = &below[1..];
            }
            // Pictures are emitted first, attachments next, clips last.
            // Reverse order in the source needs a move even when all the
            // frames are above the other drawings.
            let displaced = match &frame.picture {
                Some(Content::Picture(..)) => {
                    later_picture = true;
                    false
                },
                Some(Content::Object(object)) => {
                    later_attachment |= object.media.is_none();
                    later_picture || (later_attachment && object.media.is_some())
                },
                None => false,
            };
            if displaced || below.len() < front.len() {
                frame.below = Some(below.len());
            }
        }
    }

    pub(super) fn write(
        self,
        reader: &Presentation,
        out: &mut Out,
        history: &mut History,
        losses: &mut Losses,
        complete_stack: bool,
    ) -> ole::Objects {
        let mut objects = ole::Objects::default();
        if self.0.is_empty() {
            return objects;
        }
        let limits = SemanticLimits::default();
        let images = reader.picture_slots().unwrap_or_default();
        let mut paths = vec![None::<String>; images.len()];
        let (mut previous, mut ordinal, mut kept) = (0, 0, 0);
        let mut full = history.retained() >= limits.max_snapshot_bytes();
        for Frame {
            slide,
            source_slide,
            below,
            picture,
            ..
        } in self.0
        {
            if previous != slide {
                previous = slide;
                ordinal = 0;
                kept = 0;
            }
            ordinal += 1;
            let omitted = |out: &mut Out, code| {
                let reason = if code == Code::LimitExceeded {
                    "to stay within replay limits"
                } else {
                    "because its image or properties cannot be restored"
                };
                warning(
                    out,
                    code,
                    format!(
                        "PPT dump leaves out /slide[{source_slide}]/picture[{ordinal}] {reason}"
                    ),
                );
            };
            if full || out.items.len() >= limits.max_operations() {
                losses.limited = true;
                omitted(out, Code::LimitExceeded);
                continue;
            }
            // Object frames also count towards the physical picture ordinal,
            // even though their optional commands are written after pictures.
            let (slot, mut props) = match picture {
                Some(Content::Picture(slot, props)) => (slot, props),
                Some(Content::Object(mut frame)) => {
                    if complete_stack {
                        frame.below = below.map(|n| n + kept);
                    }
                    objects.collect(slide, source_slide, ordinal, frame);
                    continue;
                },
                None => {
                    omitted(out, Code::UnsupportedElement);
                    continue;
                },
            };
            if let Some(below) = below {
                if !complete_stack {
                    losses.limited = true;
                    omitted(out, Code::LimitExceeded);
                    continue;
                }
                push(&mut props, "zorder", (below + kept + 1).to_string().into());
            }
            let id = usize::from(slot.get() - 1);
            let Some(path) = paths.get_mut(id) else {
                omitted(out, Code::UnsupportedElement);
                continue;
            };
            let text = super::placeholder::text_bytes(&props);
            let (src, size) = if let Some(path) = path.as_ref() {
                (path.clone(), 0)
            } else {
                let Some((extension, bytes)) = images[id].as_ref().and_then(|image| {
                    let data = image
                        .file_data_within(limits.max_staged_bytes() as u64)
                        .ok()??;
                    standalone(image.kind(), data)
                }) else {
                    omitted(out, Code::UnsupportedElement);
                    continue;
                };
                if blip::picture_payload(&bytes).is_err()
                    || bytes.len().div_ceil(3) * 4 + 65536 + 2 * text > limits.max_staged_bytes()
                {
                    omitted(out, Code::UnsupportedElement);
                    continue;
                }
                let mut src = format!("data:image/{extension};base64,");
                base64::engine::general_purpose::STANDARD.encode_string(&bytes, &mut src);
                (src, bytes.len())
            };
            // The frame, anchor, generated name and up to 22 six-byte
            // properties, plus the requested labels in UTF-16.
            let extra = 240 + 2 * text;
            if !history.picture(
                slide,
                extra,
                size,
                usize::from(below.is_some())
                    + usize::from(
                        props.get(crate::Key::wire("flipH")).is_some()
                            || props.get(crate::Key::wire("flipV")).is_some(),
                    ),
            ) {
                full = true;
                losses.limited = true;
                omitted(out, Code::LimitExceeded);
                continue;
            }
            kept += 1;
            path.get_or_insert_with(|| format!("ppt:/slide[{slide}]/picture[{kept}]"));
            push(&mut props, "src", src.into());
            out.add(&format!("/slide[{slide}]"), ElementKind::Picture, props);
            losses.add(Loss::Pictures);
        }
        objects.previews = paths;
        objects
    }
}

pub(super) fn standalone(
    kind: PictureKind,
    data: std::borrow::Cow<'_, [u8]>,
) -> Option<(&'static str, std::borrow::Cow<'_, [u8]>)> {
    Some(match kind {
        PictureKind::Dib => ("bmp", crate::format::bitmap::bmp(&data)?.into()),
        PictureKind::Pict => (
            "png",
            crate::format::ppt::write::picture::render_pict(
                &data,
                SemanticLimits::default().max_staged_bytes(),
            )
            .ok()?
            .into(),
        ),
        _ => (kind.extension(), data),
    })
}

fn frame(
    shape: &ShapeEnum<'static>,
    native: &odraw::Shape<'_>,
    defaults: &DrawingDefaults,
) -> Option<(PictureId, Props<'static>)> {
    let picture = shape.as_picture()?;
    let p = picture.properties();
    if picture.frame_kind() != PictureFrameKind::Picture || p.width <= 0 || p.height <= 0 {
        return None;
    }
    let mut props = Props::new();
    for (key, value) in [
        ("x", p.x),
        ("y", p.y),
        ("width", p.width),
        ("height", p.height),
    ] {
        push(&mut props, key, shown(length(value)).into());
    }
    let anchor = litchi_ppt::Anchor::small(
        p.x.try_into().ok()?,
        p.y.try_into().ok()?,
        p.x.checked_add(p.width)?.try_into().ok()?,
        p.y.checked_add(p.height)?.try_into().ok()?,
    )
    .ok()?;
    for (key, label) in [("name", shape.name()), ("alt", shape.description())] {
        if let Some(s) = label.filter(|s| !s.is_empty()) {
            if s.contains('\0') || s.encode_utf16().count() > 32_767 {
                return None;
            }
            push(&mut props, key, s.to_owned().into());
        }
    }
    crate::format::ppt::write::picture::appearance(&mut props, native, defaults, anchor)?;
    Some((picture.blip_id()?, props))
}

#[test]
fn a_picture_beside_a_long_body_needs_no_trial_replay() {
    use crate::{Key, NewNode};
    let slide = NewNode::wire("slide").prop(Key::wire("text"), "Body\n".repeat(700) + "End");
    let deck = crate::create(FileFormat::Ppt)
        .unwrap()
        .add("/", slide)
        .unwrap()
        .file;
    let src = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/equations/x-squared.png"
    );
    let picture = NewNode::wire("picture").prop(Key::wire("src"), src);
    let source = deck.add("/slide[1]", picture).unwrap().file;
    trial::REPLAYS.set(0);
    let dump = source.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("picture"))
    );
}

#[test]
fn a_picture_on_the_first_rejected_slide_has_no_replay_command() {
    let package = litchi_ppt::Package::from_bytes(include_bytes!(
        "../../../../../../test-data/ole/ppt/ppt_with_png.ppt"
    ))
    .unwrap();
    let reader = package.presentation().unwrap();
    let page = reader.slide_at(0).unwrap().unwrap();
    let picture = page
        .shapes()
        .unwrap()
        .iter()
        .find(|s| s.as_picture().is_some())
        .unwrap();
    let mut out = Out::new(FileFormat::Ppt);
    out.items.push(super::super::meta());
    let mut history = History::default();
    let text = "x".repeat(65_534);
    let large = Props::from_wire([("text", text.as_str())]);
    // Charge full text atoms without retaining hundreds of copies in the test.
    while history.admits(&large) {
        out.add("/", ElementKind::Slide, Props::new());
    }
    let required = out.items.len();
    let mut pictures = Pictures::default();
    let mut losses = Losses::default();
    let drawing = page.officeart_drawing().unwrap().unwrap();
    let native = drawing
        .shapes()
        .iter()
        .find(|s| s.id() == picture.id())
        .unwrap();
    pictures.collect(
        (required, required, 0),
        picture,
        Some((native, &DrawingDefaults::default())),
        &mut losses,
    );
    assert_eq!(pictures.0.len(), 1);
    pictures.write(&reader, &mut out, &mut history, &mut losses, true);
    assert_eq!(out.items.len(), required);
}

#[test]
fn pictures_stop_at_the_history_limit_without_trying_the_dump() {
    let package = litchi_ppt::Package::from_bytes(include_bytes!(
        "../../../../../../test-data/ole/ppt/ppt_with_png.ppt"
    ))
    .unwrap();
    let reader = package.presentation().unwrap();
    let page = reader.slide_at(0).unwrap().unwrap();
    let picture = page
        .shapes()
        .unwrap()
        .iter()
        .find(|s| s.as_picture().is_some())
        .unwrap();
    let drawing = page.officeart_drawing().unwrap().unwrap();
    let native = drawing.shapes().iter().find(|s| s.id() == picture.id());
    let mut out = Out::new(FileFormat::Ppt);
    out.items.push(super::super::meta());
    let mut history = History::default();
    assert!(history.admits(&Props::new()));
    out.add("/", ElementKind::Slide, Props::new());
    // Earlier commands have already placed a large drawing on this slide.
    assert!(history.revision(&[1], 30 * 1024 * 1024, None));
    let mut pictures = Pictures::default();
    let mut losses = Losses::default();
    for _ in 0..3 {
        pictures.collect(
            (1, 1, 0),
            picture,
            Some((native.unwrap(), &DrawingDefaults::default())),
            &mut losses,
        );
    }
    trial::REPLAYS.set(0);
    pictures.write(&reader, &mut out, &mut history, &mut losses, true);
    losses.warn(&mut out);
    assert_eq!(trial::REPLAYS.get(), 0);
    assert_eq!(out.items.len(), 3);
    for i in [2, 3] {
        let path = format!("/slide[1]/picture[{i}]");
        assert!(
            out.warnings
                .iter()
                .any(|warning| warning.message().contains(&path)),
            "{path}"
        );
    }
}
