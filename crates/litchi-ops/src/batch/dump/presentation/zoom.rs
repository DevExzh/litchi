//! Delay zooms until their targets exist. A layout omitted from the replay
//! changes the position of every later slide, including the destination.
use super::{Code, ElementKind, Error, FileFormat, Node, Out, Props, history};
use crate::{Key, batch::dump::trial};

#[derive(Default)]
struct Slide {
    original: usize,
    omitted: bool,
    order_lost: bool,
    first_table: usize,
    end_table: usize,
    drawings: usize,
    placeholders: usize,
    pictures: usize,
    restored: usize,
}

struct Frame {
    source: usize,
    target: usize,
    props: Props<'static>,
    before: usize,
    placeholders: usize,
    tables: usize,
}

#[derive(Default)]
pub(super) struct Zooms {
    slides: Vec<Slide>,
    frames: Vec<Frame>,
    tables: usize,
}

impl Zooms {
    pub(super) fn slide(&mut self, node: &Node<'_>) {
        if let Some(index) = node.as_pptx().and_then(|s| s.slide()) {
            self.slides.push(Slide {
                original: index + 1,
                first_table: self.tables,
                ..Slide::default()
            });
        }
    }

    pub(super) fn table(&mut self) {
        self.tables += 1;
    }

    pub(super) fn drawings(&mut self, drawings: usize, pictures: usize, placeholders: usize) {
        if let Some(slide) = self.slides.last_mut() {
            slide.drawings = drawings;
            slide.pictures = pictures;
            slide.placeholders = placeholders;
            slide.end_table = self.tables;
        }
    }

    pub(super) fn capture(&mut self, node: &Node<'_>, placeholders: usize, added: usize) -> bool {
        let Some(frame) = node
            .as_pptx()
            .filter(|s| s.shape().is_some_and(|h| h.zoom().is_some()))
        else {
            return false;
        };
        if let Ok(Some((target, props))) = frame.replay_zoom() {
            self.frames.push(Frame {
                source: self.slides.len(),
                target,
                props,
                before: placeholders + added,
                placeholders,
                tables: self.tables,
            });
            true
        } else {
            // Section and summary zooms can still have a replayable fallback.
            if let Some(slide) = self.slides.last_mut() {
                slide.omitted = true;
            }
            false
        }
    }

    pub(super) fn finish(mut self, out: &mut Out, written: &super::Written) {
        let dropped = if self.frames.is_empty() {
            Vec::new()
        } else {
            written.tables.removed()
        };
        let missing = |n| dropped.partition_point(|&t| t < n);
        let mut moves = Vec::new();
        let first = out.items.len();
        for Frame {
            source,
            target,
            mut props,
            before,
            placeholders,
            tables,
        } in self.frames
        {
            let Some(&destination) = written
                .numbers
                .get(target.wrapping_sub(1))
                .filter(|&&n| n != 0)
            else {
                self.slides[source - 1].omitted = true;
                continue;
            };
            props.push(Key::wire("target"), destination as i64);
            out.add(&format!("/slide[{source}]"), ElementKind::Zoom, props);
            // Replay lists the fallback pictures in zoom order. Moving each
            // to the left in that same order preserves every picture ordinal.
            let slide = &mut self.slides[source - 1];
            slide.restored += 1;
            let behind = before - (missing(tables) - missing(slide.first_table));
            let retained = slide.drawings - (missing(slide.end_table) - missing(slide.first_table));
            if placeholders < slide.placeholders
                && before > placeholders + tables - slide.first_table
            {
                // Replay instantiates placeholders before ordinary boxes.
                slide.order_lost = true;
            }
            if behind < retained {
                moves.push((
                    source,
                    slide.pictures + slide.restored,
                    behind + slide.restored,
                ));
            }
        }
        // All frames outrank every move. A shortened replay cannot retain
        // a position assignment without the frame it addresses.
        for (slide, picture, order) in moves {
            out.set(
                &format!("/slide[{slide}]/picture[{picture}]"),
                Props::new().with(Key::wire("zorder"), order),
            );
        }
        if out.items.len() > first {
            let mut ranks = vec![0; first];
            ranks.extend(1..=(out.items.len() - first) as u32);
            let uncertain = super::additions::zoom_trials(out, written);
            trial::settle(
                FileFormat::Pptx,
                &mut out.items,
                &mut ranks,
                uncertain,
                &history::weigh,
                &mut |_, _, item| {
                    if let Some(n) = item.parent.as_deref().and_then(history::slide_number) {
                        self.slides[n - 1].omitted = true;
                    } else if let Some(n) = item.path.as_deref().and_then(history::slide_number) {
                        self.slides[n - 1].order_lost = true;
                    }
                },
            );
        }
        for slide in self.slides {
            let source = slide.original;
            if slide.order_lost {
                out.warnings.push(
                    Error::new(
                        Code::UnsupportedProperty,
                        format!("dump could not preserve zoom drawing order on /slide[{source}]"),
                    )
                    .with_format(FileFormat::Pptx)
                    .with_property_wire("zorder"),
                );
            }
            if !slide.omitted {
                continue;
            }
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
        boxes_then_zoom(700, &"Caption".repeat(20));
    }

    #[test]
    fn a_zoom_after_2500_plain_boxes_needs_no_trial() {
        boxes_then_zoom(2500, "Text Box");
    }

    fn boxes_then_zoom(count: usize, name: &str) {
        let blank = create(FileFormat::Pptx).unwrap();
        let mut slide = BatchItem::new("add");
        slide.parent = Some("/".into());
        slide.kind = Some("slide".into());
        slide.props = Some(Props::from_wire([("layout", "Blank")]));
        let mut items = vec![slide];
        for i in 0..count {
            let mut item = BatchItem::new("add");
            item.parent = Some("/slide[1]".into());
            item.kind = Some("shape".into());
            item.props = Some(
                Props::new()
                    .with(Key::wire("text"), format!("Text {i}"))
                    .with(Key::wire("name"), format!("{name} {i}"))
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
        let items = dump.into_items();
        assert_eq!(items.last().unwrap().kind.as_deref(), Some("zoom"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = blank.batch(&items, mode).unwrap();
            assert!(result.file().get("/slide[1]/zoom[1]").is_ok());
            let last = format!("/slide[1]/shape[{count}]");
            let extra = format!("/slide[1]/shape[{}]", count + 1);
            assert!(result.file().get(&extra).is_err());
            assert_eq!(
                result
                    .file()
                    .get(&last)
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .unwrap(),
                format!("Text {}", count - 1)
            );
        }
    }
}
