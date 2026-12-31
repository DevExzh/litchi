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
    peak_text: usize,
    /// The bytes of each slide record.
    sizes: Vec<usize>,
}

impl Default for History {
    fn default() -> Self {
        Self {
            file: 8192,
            list: 3072,
            past: 0,
            slides: 0,
            text: 0,
            peak_text: 0,
            sizes: Vec::new(),
        }
    }
}

/// A generous size for a slide with its drawing.
const SLIDE: usize = 768;

impl History {
    pub(super) fn retained(&self) -> usize {
        if self.slides > 0 {
            self.total()
        } else {
            self.past
        }
    }

    /// The bytes held when the revision under way is complete.
    pub(super) fn total(&self) -> usize {
        self.past + 2 * (self.file + self.list)
    }

    /// The bytes that this many further revisions of the whole file write.
    pub(super) fn rewrites(&self, count: usize) -> usize {
        self.file.saturating_mul(count)
    }

    pub(super) fn timing_may_split(&self) -> bool {
        // At most 28 additional text bytes per slide, including the delay.
        self.peak_text + 28 * GROUP > GROUP_TEXT
    }

    fn close(&mut self) {
        self.past = self.total();
        self.file += self.list;
        self.slides = 0;
        self.text = 0;
    }

    /// Whether a replay has room for one more slide, which is then counted.
    pub(super) fn admits(&mut self, props: &Props<'_>) -> bool {
        let (mut text, mut name, mut outline) = (0, 0, 0);
        for (key, value) in props.iter() {
            let value = value.as_text().unwrap_or_default();
            text += value.len();
            match key.as_str() {
                "name" => name = 2 * value.len(),
                "layout" => {},
                _ => outline += stored(value),
            }
        }
        if self.slides == GROUP || self.text + text > GROUP_TEXT {
            self.close();
        }
        self.slides += 1;
        self.text += text;
        self.peak_text = self.peak_text.max(self.text);
        self.file += SLIDE + name;
        self.sizes.push(SLIDE + name);
        self.list += 112 + outline;
        self.total() <= SemanticLimits::default().max_snapshot_bytes()
    }

    /// Whether a replay has room for a revision that rewrites `slides`, by
    /// number, and adds `extra` bytes to each. With `text`, it also rewrites
    /// the document, which grows by that many bytes. It is then counted.
    pub(super) fn revision(&mut self, slides: &[usize], extra: usize, text: Option<usize>) -> bool {
        let slides: Vec<_> = slides.iter().map(|&slide| (slide, extra)).collect();
        self.rewrite(&slides, text)
    }

    /// The object charge already includes each WAV once. Further clips
    /// reclaim superseded samples, but repeat the document's link paths
    /// and the slide's legacy and extended timing.
    pub(super) fn media(&mut self, slide: usize, link: usize) {
        if self.slides > 0 {
            self.close()
        }
        self.list += link;
        self.sizes[slide - 1] += 2048;
    }

    /// Merges remove the covered cells from this and every later copy
    /// of the slide. The containing document still changes its shape count.
    pub(super) fn merge(&mut self, slide: usize, removed_bytes: usize) -> bool {
        self.sizes[slide - 1] -= removed_bytes;
        self.revision(&[slide], 0, Some(0))
    }

    /// The object definition and storage, picture store and slide flags can
    /// write the document three times. Labels can rewrite the frame once.
    pub(super) fn object(
        &mut self,
        slide: usize,
        bytes: usize,
        text: usize,
        metadata: bool,
    ) -> bool {
        if self.slides > 0 {
            self.close();
        }
        self.sizes[slide - 1] += 512 + 2 * text;
        self.list += 512;
        self.file += bytes + bytes.div_ceil(64) + 8192 + 2 * self.sizes[slide - 1] + 4 * self.list;
        self.past = self.past.saturating_add(2 * self.file);
        // A final property edit needs both endpoints plus the metadata
        // writer's maximum reserve for one MiB of properties.
        let retained = if metadata {
            self.total().saturating_add(33 * 1024 * 1024)
        } else {
            self.retained()
        };
        retained <= SemanticLimits::default().max_snapshot_bytes()
    }

    /// The preceding group revision stays live until this one succeeds.
    /// All groups follow the slide and drawing commands, so the first
    /// group can already replace its predecessor on the next addition.
    pub(super) fn group(&mut self, slide: usize, extra: usize, prior: &mut usize) -> bool {
        if !self.revision(&[slide], extra, Some(128)) {
            return false;
        }
        self.past -= *prior;
        *prior = 2 * self.file;
        true
    }

    /// A new picture extends the delayed stream once. Its frame, optional
    /// drawing properties and slide-list flags can each add a revision.
    pub(super) fn picture(
        &mut self,
        slide: usize,
        frame: usize,
        bytes: usize,
        extra_writes: usize,
    ) -> bool {
        if self.slides > 0 {
            self.close();
        }
        // A frame with labels can write its slide twice and the document
        // again for the slide flags. Only the final endpoints are retained.
        self.sizes[slide - 1] += frame;
        self.list += 64;
        self.file += bytes
            + bytes.div_ceil(64)
            + 4096
            + (2 + extra_writes) * self.sizes[slide - 1]
            + 3 * self.list;
        self.past = self.past.saturating_add(2 * self.file);
        self.retained() <= SemanticLimits::default().max_snapshot_bytes()
    }

    /// Like [`Self::revision`], with the bytes added to each slide.
    pub(super) fn rewrite(&mut self, slides: &[(usize, usize)], text: Option<usize>) -> bool {
        if self.slides > 0 {
            self.close();
        }
        // The changed records have a sector of padding.
        let mut file = self.file + 768;
        for &(slide, extra) in slides {
            file += self.sizes[slide - 1] + extra + 64;
        }
        let list = self.list + text.unwrap_or(0);
        if text.is_some() {
            file += list;
        }
        let total = self.past + 2 * file;
        let fits = total <= SemanticLimits::default().max_snapshot_bytes();
        if fits {
            self.past = total;
            self.file = file;
            self.list = list;
            for &(slide, extra) in slides {
                self.sizes[slide - 1] += extra;
            }
        }
        fits
    }
}
