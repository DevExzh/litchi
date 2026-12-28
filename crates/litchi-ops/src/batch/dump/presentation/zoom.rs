//! Delay zooms until their targets exist. A layout omitted from the replay
//! changes the position of every later slide, including the destination.
use super::{Code, ElementKind, Error, FileFormat, Node, Out, Props, history};
use crate::{Key, batch::dump::trial};

struct Slide {
    original: usize,
    omitted: bool,
}

#[derive(Default)]
pub(super) struct Zooms {
    slides: Vec<Slide>,
    frames: Vec<(usize, usize, Props<'static>)>,
}

impl Zooms {
    pub(super) fn slide(&mut self, node: &Node<'_>) {
        if let Some(index) = node.as_pptx().and_then(|s| s.slide()) {
            self.slides.push(Slide {
                original: index + 1,
                omitted: false,
            });
        }
    }

    pub(super) fn capture(&mut self, node: &Node<'_>) -> bool {
        let Some(frame) = node
            .as_pptx()
            .filter(|s| s.shape().is_some_and(|h| h.zoom().is_some()))
        else {
            return false;
        };
        if let Ok(Some((target, props))) = frame.replay_zoom() {
            self.frames.push((self.slides.len(), target, props));
        } else if let Some(slide) = self.slides.last_mut() {
            slide.omitted = true;
        }
        true
    }

    pub(super) fn finish(mut self, out: &mut Out) {
        let first = out.items.len();
        for (source, target, mut props) in self.frames {
            let Ok(destination) = self.slides.binary_search_by_key(&target, |s| s.original) else {
                self.slides[source - 1].omitted = true;
                continue;
            };
            props.push(Key::wire("target"), (destination + 1) as i64);
            out.add(&format!("/slide[{source}]"), ElementKind::Zoom, props);
        }
        if out.items.len() > first {
            let mut ranks = vec![0; first];
            ranks.extend(1..=(out.items.len() - first) as u32);
            let uncertain = history::zoom_trials(&out.items);
            trial::settle(
                FileFormat::Pptx,
                &mut out.items,
                &mut ranks,
                uncertain,
                &history::weigh,
                &mut |_, _, item| {
                    if let Some(n) = item.parent.as_deref().and_then(history::slide_number) {
                        self.slides[n - 1].omitted = true;
                    }
                },
            );
        }
        for slide in self.slides.into_iter().filter(|s| s.omitted) {
            let source = slide.original;
            out.warnings.push(Error::new(Code::UnsupportedElement,
                format!("dump omitted zooms on /slide[{source}] with unsupported frames, missing targets or insufficient replay space"))
                .with_format(FileFormat::Pptx).with_property_wire("zoom"));
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{BatchItem, BatchMode, create};

    #[test]
    fn one_zoom_after_seven_hundred_boxes_needs_no_trial() {
        let blank = create(FileFormat::Pptx).unwrap();
        let mut slide = BatchItem::new("add");
        slide.parent = Some("/".into());
        slide.kind = Some("slide".into());
        slide.props = Some(Props::from_wire([("layout", "Blank")]));
        let mut items = vec![slide];
        for i in 0..700 {
            let mut item = BatchItem::new("add");
            item.parent = Some("/slide[1]".into());
            item.kind = Some("shape".into());
            item.props = Some(
                Props::new()
                    .with(Key::wire("text"), format!("Text {i}"))
                    .with(Key::wire("x"), format!("{}cm", i % 20))
                    .with(Key::wire("y"), format!("{}cm", i / 50))
                    .with(Key::wire("width"), "2cm")
                    .with(Key::wire("height"), "1cm"),
            );
            items.push(item)
        }
        let mut zoom = BatchItem::new("add");
        zoom.parent = Some("/slide[1]".into());
        zoom.kind = Some("zoom".into());
        zoom.props = Some(Props::from_wire([("target", 1)]));
        items.push(zoom);
        let deck = blank.batch(items, BatchMode::Atomic).unwrap();
        trial::REPLAYS.set(0);
        let dump = deck.file().dump().unwrap();
        assert_eq!(trial::REPLAYS.get(), 0);
        assert_eq!(
            dump.into_items().last().unwrap().kind.as_deref(),
            Some("zoom")
        );
    }
}
