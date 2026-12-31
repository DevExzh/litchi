//! Reserve the ordinary dump, including optional parts, before adding frames.
use super::{Code, Error, Out, history};
use crate::Props;

#[derive(Default)]
pub(in crate::batch::dump) struct Frames {
    pub(in crate::batch::dump) read: crate::format::docx::setters::frame::Dump,
    pub(in crate::batch::dump) current: Props<'static>,
    paragraphs: usize,
    adds: Vec<(usize, Props<'static>)>,
    cells: Vec<(String, Props<'static>)>,
}

impl Frames {
    // Lists can prepend items and table layout can move or remove sets.
    // Neither changes the order of paragraph additions.
    pub(in crate::batch::dump) fn defer(&mut self, path: &str, existing: bool) {
        if !self.current.is_empty() {
            let props = std::mem::take(&mut self.current);
            if existing {
                self.cells.push((path.to_owned(), props));
            } else {
                self.adds.push((self.paragraphs, props));
            }
        }
        self.paragraphs += usize::from(!existing);
    }

    pub(super) fn finish(out: &mut Out, ordinary: usize, bytes: usize) {
        let frames = &mut out.docx_frames;
        if frames.adds.is_empty() && frames.cells.is_empty() {
            return;
        }
        // Deferred frames can change the prefix tested by the story trial.
        out.docx_prefix_full = false;
        let mut adds = out.items[..ordinary]
            .iter_mut()
            .filter(|item| item.command == "add" && item.kind.as_deref() == Some("paragraph"))
            .enumerate();
        let mut complete = true;
        for (index, props) in frames.adds.drain(..) {
            let Some((_, item)) = adds.find(|(i, _)| *i == index) else {
                complete = false;
                break;
            };
            if let Some(other) = &mut item.props {
                other.extend(props);
            } else {
                item.props = Some(props);
            }
        }
        // A table creates the first paragraph in each cell. Its frame
        // needs a set before the final story import changes addresses.
        let cells = std::mem::take(&mut frames.cells);
        let count = cells.len();
        for (path, props) in cells {
            out.set(&path, props);
        }
        out.items[ordinary..].rotate_right(count);
        if complete && history::frames_fit(&out.items, ordinary + count, bytes) {
            if out.docx_frames.read.default_wrap {
                out.warnings.push(
                    Error::new(
                        Code::UnsupportedProperty,
                        "replay adds framePr.wrap=around to DOCX drop caps with no stored wrapping",
                    )
                    .with_property_wire("framePr.wrap"),
                );
            }
            return;
        }
        out.items.drain(ordinary..ordinary + count);
        for item in &mut out.items[..ordinary] {
            if item.kind.as_deref() == Some("paragraph")
                && let Some(props) = &mut item.props
            {
                props.retain(&mut |key, _| !key.starts_with("framePr."));
                if props.is_empty() {
                    item.props = None;
                }
            }
        }
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                "dump omitted DOCX paragraph frames to stay within replay limits",
            )
            .with_property_wire("framePr"),
        );
    }
}
