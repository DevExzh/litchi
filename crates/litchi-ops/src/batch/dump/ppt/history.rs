//! The size of the replayed file and of its history.
use crate::format::ppt::write::add_slide::{GROUP, GROUP_TEXT};
use crate::{Props, transaction::SemanticLimits};

/// The bytes of a text atom. TextBytesAtom stores Latin-1, TextCharsAtom
/// UTF-16.
fn stored(text: &str) -> usize {
    let units = text.encode_utf16().count();
    if text.chars().all(|c| c <= '\u{ff}') {
        units
    } else {
        2 * units
    }
}

pub(super) fn fits(text: &str) -> bool {
    !text.contains('\0') && stored(text) <= 65_534
}

/// Each revision appends what it changes and the slide list with all
/// outline text. The history keeps the file before and after it. A group of
/// added slides is one revision.
pub(super) struct History {
    file: usize,
    list: usize,
    past: usize,
    slides: usize,
    text: usize,
}

impl Default for History {
    fn default() -> Self {
        Self {
            file: 8192,
            list: 4096,
            past: 0,
            slides: 0,
            text: 0,
        }
    }
}

/// A generous size for a slide with its drawing.
const SLIDE: usize = 1024;

impl History {
    /// The bytes held when the revision under way is complete.
    fn total(&self) -> usize {
        self.past + 2 * (self.file + self.list)
    }

    fn close(&mut self) {
        self.past = self.total();
        self.file += self.list;
        self.slides = 0;
        self.text = 0;
    }

    /// Whether a replay has room for one more slide, which is then counted.
    pub(super) fn admits(&mut self, props: &Props<'_>) -> bool {
        let texts = || props.iter().filter_map(|(_, value)| value.as_text());
        let text = texts().map(str::len).sum::<usize>();
        if self.slides == GROUP || self.text + text > GROUP_TEXT {
            self.close();
        }
        self.slides += 1;
        self.text += text;
        let name = props.iter().find(|(key, _)| *key == "name");
        self.file += SLIDE
            + name
                .and_then(|(_, value)| value.as_text())
                .map_or(0, |name| 2 * name.len());
        self.list += 128 + texts().map(stored).sum::<usize>();
        self.total() <= SemanticLimits::default().max_snapshot_bytes()
    }

    /// Whether a replay has room for a revision that rewrites `slides`
    /// slides, and the slide list if `text` changes. It is then counted.
    pub(super) fn revision(&mut self, slides: usize, text: bool) -> bool {
        if self.slides > 0 {
            self.close();
        }
        // A changed slide has its sector padding, and longer text styles.
        let file = self.file + 2 * slides * SLIDE;
        let list = self.list + if text { 64 } else { 0 };
        let total = self.past + 2 * (file + if text { list } else { 0 });
        let fits = total <= SemanticLimits::default().max_snapshot_bytes();
        if fits {
            self.past = total;
            self.file = if text { file + list } else { file };
            self.list = list;
        }
        fits
    }
}
