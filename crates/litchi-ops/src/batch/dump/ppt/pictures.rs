//! Emit each stored picture once. Further frames refer to the first added
//! frame, so removing an optional tail never changes a retained path.
use super::{
    ElementKind, FileFormat, History, Loss, Losses, Out, Props, SemanticLimits, push, shown,
};
use crate::{batch::dump::trial, format::ppt::node::length};
use base64::Engine as _;
use litchi_ppt::{
    Presentation, odraw,
    shapes::{PictureFrameKind, ShapeEnum},
    writer::{PictureId, PictureKind, blip},
};

#[derive(Default)]
pub(super) struct Pictures(Vec<(usize, PictureId, Props<'static>)>);

impl Pictures {
    pub(super) fn collect(
        &mut self,
        slide: usize,
        shape: &ShapeEnum<'static>,
        native: Option<&odraw::Shape<'_>>,
        losses: &mut Losses,
    ) {
        let Some((slot, props)) = frame(shape, native, losses) else {
            losses.add(Loss::Shapes);
            return;
        };
        self.0.push((slide, slot, props));
        losses.add(Loss::Pictures);
    }

    pub(super) fn write(
        self,
        reader: &Presentation,
        out: &mut Out,
        history: &mut History,
        losses: &mut Losses,
    ) {
        if self.0.is_empty() {
            return;
        }
        let Ok(images) = reader.picture_slots() else {
            losses.add(Loss::Shapes);
            return;
        };
        let mut paths = vec![None::<String>; images.len()];
        let (mut previous, mut n) = (0, 0);
        let required = out.items.len();
        let mut weights = vec![history.retained()];
        for (slide, slot, mut props) in self.0 {
            let id = usize::from(slot.get() - 1);
            let (src, size) = if let Some(path) = paths.get(id).and_then(Option::as_ref) {
                (path.clone(), 0)
            } else {
                let Some(Some(image)) = images.get(id) else {
                    losses.add(Loss::Shapes);
                    continue;
                };
                let Some(data) = image
                    .file_data_within(SemanticLimits::default().max_staged_bytes() as u64)
                    .ok()
                    .flatten()
                else {
                    losses.add(Loss::Shapes);
                    continue;
                };
                let Some((extension, bytes)) = standalone(image.kind(), data) else {
                    losses.add(Loss::Shapes);
                    continue;
                };
                if blip::picture_payload(&bytes).is_err()
                    || bytes.len().div_ceil(3) * 4 + 65536
                        > SemanticLimits::default().max_staged_bytes()
                {
                    losses.add(Loss::Shapes);
                    continue;
                }
                let mut src = format!("data:image/{extension};base64,");
                base64::engine::general_purpose::STANDARD.encode_string(&bytes, &mut src);
                (src, bytes.len())
            };
            let extra = 512 + 2 * super::placeholder::text_bytes(&props);
            if !history.picture(slide, extra, size) {
                losses.add(Loss::Shapes);
                break;
            }
            if previous != slide {
                previous = slide;
                n = 0;
            }
            n += 1;
            paths[id].get_or_insert_with(|| format!("ppt:/slide[{slide}]/picture[{n}]"));
            push(&mut props, "src", src.into());
            weights.push(history.retained());
            out.add(&format!("/slide[{slide}]"), ElementKind::Picture, props);
        }
        let mut ranks = vec![0; required];
        ranks.extend(1..weights.len() as u32);
        trial::settle(
            FileFormat::Ppt,
            &mut out.items,
            &mut ranks,
            history.retained() > SemanticLimits::default().max_snapshot_bytes() / 2,
            &|items, _| weights[items.count().saturating_sub(required)],
            &mut |_, _, _| losses.add(Loss::Shapes),
        );
    }
}

fn standalone(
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
    native: Option<&odraw::Shape<'_>>,
    losses: &mut Losses,
) -> Option<(PictureId, Props<'static>)> {
    use odraw::prop::Id;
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
    for n in [
        p.x,
        p.y,
        p.x.checked_add(p.width)?,
        p.y.checked_add(p.height)?,
    ] {
        i16::try_from(n).ok()?;
    }
    super::placeholder::label(&mut props, "name", shape.name(), losses);
    super::placeholder::label(&mut props, "alt", shape.description(), losses);
    if p.hidden {
        push(&mut props, "hidden", "true".into());
    }
    if let Some(native) = native {
        for (key, id) in [
            ("cropLeft", Id::BlipCropFromLeft),
            ("cropTop", Id::BlipCropFromTop),
            ("cropRight", Id::BlipCropFromRight),
            ("cropBottom", Id::BlipCropFromBottom),
        ] {
            if let Some(raw) = native.props().get_int(id) {
                if !(-65536..=65535).contains(&raw) {
                    continue;
                }
                let percent = f64::from(raw) * 100.0 / 65536.0;
                push(&mut props, key, percent.to_string().into());
            }
        }
    }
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
    pictures.collect(required, picture, None, &mut losses);
    assert_eq!(pictures.0.len(), 1);
    pictures.write(&reader, &mut out, &mut history, &mut losses);
    assert_eq!(out.items.len(), required);
}
