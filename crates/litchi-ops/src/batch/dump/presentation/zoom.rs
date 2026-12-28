//! Delay zooms until their targets exist. A layout omitted from the replay
//! changes the position of every later slide, including the destination.
use super::{Code, ElementKind, Error, FileFormat, Node, Out, Props, history};
use crate::{BatchMode, Key, batch::dump::trial};

#[derive(Default)]
pub(super) struct Zooms {
    slides: Vec<usize>,
    frames: Vec<(usize, usize, Props<'static>)>,
    omitted: bool,
}

impl Zooms {
    pub(super) fn slide(&mut self, node: &Node<'_>) {
        if let Some(index) = node.as_pptx().and_then(|s| s.slide()) {
            self.slides.push(index + 1);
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
        } else {
            self.omitted = true;
        }
        true
    }

    pub(super) fn finish(mut self, out: &mut Out) {
        let first = out.items.len();
        for (source, target, mut props) in self.frames {
            let Ok(destination) = self.slides.binary_search(&target) else {
                self.omitted = true;
                continue;
            };
            props.push(Key::wire("target"), (destination + 1) as i64);
            out.add(&format!("/slide[{source}]"), ElementKind::Zoom, props);
        }
        if out.items.len() > first {
            let mut ranks = vec![0; first];
            ranks.extend(1..=(out.items.len() - first) as u32);
            let all = history::weigh(
                &mut out.items.iter(),
                trial::Replay {
                    mode: BatchMode::BestEffort,
                    stopped: true,
                },
            );
            trial::settle(
                FileFormat::Pptx,
                &mut out.items,
                &mut ranks,
                history::near(all),
                &history::weigh,
                &mut |_, _, _| self.omitted = true,
            );
        }
        if self.omitted {
            out.warnings.push(Error::new(Code::UnsupportedElement,"dump omitted zooms with unsupported frames, missing slides or insufficient replay space").with_format(FileFormat::Pptx).with_property_wire("zoom"));
        }
    }
}
