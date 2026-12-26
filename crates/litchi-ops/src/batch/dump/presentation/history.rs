//! Budget the slides that a PPTX replay retains at each of its commits, so
//! that animations never take a dump beyond the history limit.
//!
//! A commit retains the changed parts before and after the edit. Nearly every
//! item of a slide is a commit of its own, while all animations share one.

use super::{Out, Props};
use crate::batch::BatchItem;
use crate::transaction::SemanticLimits;

/// A blank slide with its placeholders.
const SLIDE: usize = 1400;
/// The presentation, its relationships and the content types when a slide is
/// added, and what each slide before it contributes to them.
const PRESENTATION: usize = 17_300;
const LISTED: usize = 1120;
/// The time nodes of a usual effect.
const EFFECT: usize = 1500;

/// Where the items of a slide begin and what the source holds for it.
pub(super) struct Slide {
    pub(super) first: usize,
    /// Bytes of the slide without its timing.
    pub(super) content: usize,
    pub(super) timing: usize,
    pub(super) effects: usize,
}

/// Whether the replay retains both the items and the animations.
pub(super) fn fits(out: &Out, slides: &[Slide]) -> bool {
    let mut bytes = 0usize;
    for (i, slide) in slides.iter().enumerate() {
        let end = slides.get(i + 1).map_or(out.items.len(), |s| s.first);
        // The first item adds the slide.
        let items = &out.items[slide.first + 1..end];
        let mut drawing = false;
        let mut size = SLIDE;
        let mut steps = 0usize;
        let mut adding = false;
        let mut cells = false;
        for item in items {
            let growth = growth(item);
            size = size.saturating_add(growth);
            drawing |= matches!(
                item.kind.as_deref(),
                Some("table" | "picture" | "connector" | "group" | "chart")
            );
            if item.kind.as_deref() == Some("chart") {
                bytes = bytes.saturating_add(16384 + growth.saturating_mul(2));
            }
            if item.kind.as_deref() == Some("picture") {
                // Media parts enter history once and do not grow the slide.
                if let Some(src) = item
                    .props
                    .as_ref()
                    .and_then(|p| p.get(crate::Key::wire("src")))
                    .and_then(|v| v.as_text())
                {
                    bytes = bytes.saturating_add(src.len() + 1024);
                }
            }
            let add = item.kind.as_deref() == Some("shape");
            // Consecutive shapes and disjoint cell assignments share a
            // commit. Merges and paragraph edits change the addressed tree.
            let cell = item.path.as_deref().is_some_and(|path| {
                path.rsplit_once('/')
                    .is_some_and(|(_, step)| step.starts_with("tc["))
            }) && item
                .props
                .as_ref()
                .is_some_and(|p| p.get(crate::Key::wire("colspan")).is_none());
            steps = steps.saturating_add(if add && adding || cell && cells {
                growth
            } else {
                size.saturating_mul(2)
            });
            adding = add;
            cells = cell;
        }
        let last = size.max(slide.content);
        if drawing && last > litchi_pptx::media_parts::Limits::DEFAULT.max_string_bytes {
            return false;
        }
        // Spread what the source has beyond the properties over the items.
        let steps = (steps as u64).saturating_mul(last as u64) / size as u64;
        bytes = bytes
            .saturating_add(PRESENTATION + LISTED * (i + 1))
            .saturating_add(usize::try_from(steps).unwrap_or(usize::MAX));
        if slide.effects != 0 {
            bytes = bytes
                .saturating_add(last.saturating_mul(2))
                .saturating_add(slide.timing.max(slide.effects.saturating_mul(EFFECT)));
        }
    }
    bytes <= SemanticLimits::default().max_snapshot_bytes()
}

/// The markup an item adds to its slide.
fn growth(item: &BatchItem<'_>) -> usize {
    let props = item.props.as_ref().map_or(&[][..], Props::as_slice);
    let mut bytes = if item.kind.is_some() { 180 } else { 0 };
    for (key, value) in props {
        if key.as_str() == "src" {
            bytes += 600;
            continue;
        }
        let text = value.as_text().unwrap_or_default();
        bytes += 33 + text.len();
        let data = key.as_str() == "data";
        if data || key.as_str() == "text" {
            // One text body, paragraph, run and properties per grid slot.
            bytes += if data { 160 } else { 0 };
            for b in text.bytes() {
                bytes += match b {
                    b',' | b';' if data => 160,
                    b'\n' => 45,
                    b'&' | b'<' | b'>' | b'"' => 5,
                    _ => 0,
                };
            }
        }
    }
    bytes
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::vocab::ElementKind;
    use litchi_core::FileFormat;

    /// A dump of slides that hold `shapes` text boxes each.
    fn dump(count: usize, shapes: usize, effects: usize) -> bool {
        let mut out = Out::new(FileFormat::Pptx);
        let mut slides = Vec::new();
        let props = |keys: &[&'static str]| {
            keys.iter().fold(Props::new(), |props, key| {
                props.with(crate::Key::wire(*key), "Title and Content")
            })
        };
        for i in 1..=count {
            slides.push(Slide {
                first: out.items.len(),
                content: 1900,
                timing: effects * 800,
                effects,
            });
            out.add("/", ElementKind::Slide, props(&["layout"]));
            let path = format!("/slide[{i}]");
            out.set(&path, props(&["name"]));
            for shape in 1..=shapes {
                out.add(&path, ElementKind::Shape, props(&["name", "x", "y"]));
                out.set(&format!("{path}/shape[{shape}]"), props(&["text"]));
            }
        }
        fits(&out, &slides)
    }

    #[test]
    fn animations_yield_to_a_deck_near_the_history_limit() {
        assert!(dump(1, 1, 2000));
        assert!(dump(300, 1, 10));
        assert!(dump(500, 1, 15));
        // The slides alone replay up to 675; a dump of 640 has room for more.
        assert!(dump(640, 1, 9));
        assert!(!dump(670, 1, 9));
        // Each text of a crowded slide retains the whole slide twice.
        assert!(dump(1, 400, 9));
        assert!(!dump(1, 1000, 9));
    }
}
