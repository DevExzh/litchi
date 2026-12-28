//! Main-story marker addresses, counted in the same walk as revision metadata.

use super::Revision;
use litchi_core::{selector::limits, xml::ReaderOrigin};
use quick_xml::events::BytesStart;
use std::{collections::HashMap, fmt::Write as _};

#[derive(Default)]
struct Frame<'a> {
    name: &'a [u8],
    ordinal: usize,
    parent: u64,
    offset: u64,
    other_siblings: HashMap<&'a [u8], usize>,
}

pub(super) struct Locations<'a> {
    source: &'a [u8],
    stack: Vec<Frame<'a>>,
    remaining: usize,
}

impl<'a> Locations<'a> {
    pub(super) fn new(xml: &'a [u8], remaining: usize) -> Option<Self> {
        // Only skip address bookkeeping. The revision reader still validates
        // the complete XML, including markers that lack a required ID.
        if let Ok(text) = std::str::from_utf8(xml)
            && (!text.contains("id")
                || !["ins", "del", "Change", "move", "cell"]
                    .iter()
                    .any(|name| text.contains(name)))
        {
            return None;
        }
        Some(Self {
            source: &xml[ReaderOrigin::of(xml).skipped()..],
            stack: Vec::new(),
            remaining,
        })
    }

    // Reuse one slot per depth. Runs of equal names (paragraphs, rows,
    // cells, runs) need no map. Only mixed siblings use the spill table.
    pub(super) fn enter(&mut self, depth: usize, offset: u64, tag: &BytesStart<'_>, word: bool) {
        if depth > self.stack.len() || depth > limits::MAX_STEPS {
            return;
        }
        let Ok(at) = usize::try_from(offset) else {
            return;
        };
        let end = at + 1 + tag.name().as_ref().len();
        let Some(name) = self.source.get(end - tag.local_name().as_ref().len()..end) else {
            return;
        };
        if depth == 0 && (!word || name != b"document") {
            return;
        }
        if depth == self.stack.len() {
            self.stack.push(Frame::default());
        }
        let parent = if depth == 0 {
            0
        } else {
            self.stack[depth - 1].offset
        };
        let frame = &mut self.stack[depth];
        if frame.parent != parent || frame.ordinal == 0 {
            frame.parent = parent;
            frame.ordinal = 1;
            frame.other_siblings.clear();
        } else if frame.name == name {
            frame.ordinal += 1;
        } else {
            frame.other_siblings.insert(frame.name, frame.ordinal);
            frame.ordinal = frame.other_siblings.get(name).copied().unwrap_or_default() + 1;
        }
        frame.name = name;
        frame.offset = offset;
    }

    pub(super) fn path(&mut self, depth: usize) -> Option<Box<str>> {
        let [_, body, rest @ ..] = self.stack.get(..depth)? else {
            return None;
        };
        if body.name != b"body" || body.ordinal != 1 {
            return None;
        }
        // An unusually long extension name can enclose many markers. Bound
        // generated paths separately, leaving positional review available.
        let mut path = String::from("/body");
        for frame in rest {
            if path.len() + frame.name.len() > self.remaining.min(limits::MAX_INPUT_BYTES) {
                return None;
            }
            let name = std::str::from_utf8(frame.name).ok()?;
            write!(path, "/{name}[{}]", frame.ordinal).ok()?;
        }
        self.remaining = self.remaining.checked_sub(path.len())?;
        (path.len() <= limits::MAX_INPUT_BYTES).then(|| path.into_boxed_str())
    }
}

impl Revision {
    /// The marker's one-based XML path from the body, when addressable.
    ///
    /// Fragment reads, oversized paths and markers outside the body have
    /// no main-story path. Generated paths together use at most the reader's
    /// source byte limit.
    #[must_use]
    pub fn native_path(&self) -> Option<&str> {
        self.native_path.as_deref()
    }

    /// Whether a property change stores previous settings that would be
    /// lost by replaying only the current formatting.
    #[must_use]
    pub const fn has_previous_formatting(&self) -> bool {
        self.previous_formatting
    }
}

#[cfg(test)]
mod tests {
    use crate::revision::{Limits, Reader};

    #[test]
    fn path_uses_the_visible_body_and_counts_empty_siblings_with_another_prefix() {
        let xml = concat!(
            "\u{feff}<?xml version=\"1.0\"?>",
            r#"<x:document xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <x:body><x:p/><x:p><x:ins x:id="1" x:author="Alice"/>
            <x:ins x:id="2" x:author="Bob"><x:r><x:rPr>
            <x:rPrChange x:id="3" x:author="Alice"><x:rPr/></x:rPrChange>
            </x:rPr><x:t>a</x:t></x:r></x:ins></x:p></x:body></x:document>"#,
        );
        let records = Reader::new(Limits::default())
            .main_xml(xml.as_bytes())
            .unwrap();
        assert_eq!(records[1].native_path(), Some("/body/p[2]/ins[2]"));
        assert_eq!(
            records[2].native_path(),
            Some("/body/p[2]/ins[2]/r[1]/rPr[1]/rPrChange[1]")
        );
        assert!(!records[1].has_previous_formatting());
        assert!(records[2].has_previous_formatting());
    }
}
