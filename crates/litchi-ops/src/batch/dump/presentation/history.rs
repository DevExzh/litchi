//! Measure the slides that a PPTX replay retains at each of its commits, so
//! that animations never take a dump beyond the history limit, and so that a
//! dump with tables is tried if it comes near a limit.
//!
//! A commit retains the changed parts before and after the edit. Nearly every
//! item of a slide is a commit of its own, while all animations share one.

use super::{Out, Props, tables};
use crate::batch::dump::trial::Replay;
use crate::batch::{BatchItem, BatchMode};
use crate::transaction::SemanticLimits;

/// A blank slide with its placeholders.
const SLIDE: usize = 1400;
/// The presentation, its relationships and the content types when a slide is
/// added, and what each slide before it contributes to them.
const PRESENTATION: usize = 17_300;
const LISTED: usize = 1120;
/// What the patch of an edit holds beside the slide.
const PATCH: usize = 520;
/// The time nodes of a usual effect.
const EFFECT: usize = 1500;

/// The history limit over the limit of the strings a slide can decode to.
const SHARE: usize = 256 * 1024 * 1024 / litchi_pptx::media_parts::Limits::DEFAULT.max_string_bytes;

/// Where the items of a slide begin and what the source holds for it.
pub(super) struct Slide {
    pub(super) first: usize,
    /// Bytes of the slide without its timing.
    pub(super) content: usize,
    pub(super) timing: usize,
    pub(super) effects: usize,
}

/// Whether the replay retains both the items and the animations. Tables make
/// room for them.
pub(super) fn fits(out: &Out, slides: &[Slide]) -> bool {
    let mut bytes = 0usize;
    for (i, slide) in slides.iter().enumerate() {
        let end = slides.get(i + 1).map_or(out.items.len(), |s| s.first);
        // The first item adds the slide.
        let items = || tables::others(&out.items[slide.first + 1..end]);
        let content = items().map(growth).fold(SLIDE, usize::saturating_add);
        let last = content.max(slide.content);
        let mut size = SLIDE;
        let mut steps = 0usize;
        let mut adding = false;
        for item in items() {
            let growth = growth(item);
            size = size.saturating_add(growth);
            // Consecutive shapes without a link share a commit.
            let add = joins(item);
            steps = steps.saturating_add(if add && adding {
                growth
            } else {
                size.saturating_mul(2)
            });
            adding = add;
        }
        // Spread what the source has beyond the properties over the items.
        let steps = (steps as u64).saturating_mul(last as u64) / content as u64;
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
        let text = value.as_text().unwrap_or_default();
        bytes += 33 + text.len();
        if key.as_str() == "text" {
            for b in text.bytes() {
                bytes += match b {
                    b'\n' => 45,
                    b'&' | b'<' | b'>' | b'"' => 5,
                    _ => 0,
                };
            }
        }
    }
    bytes
}

/// Bytes of XML, and of the strings a reader of the slide decodes from it,
/// where each element has its namespace.
#[derive(Clone, Copy, Default)]
pub(super) struct Size {
    xml: usize,
    pub(super) strings: usize,
}

/// About what an item adds to its slide. `copied` counts the properties of
/// the last box, which each line of a later text repeats.
pub(super) fn size(item: &BatchItem<'_>, copied: &mut usize) -> Size {
    let props = item.props.iter().flat_map(Props::iter);
    let (mut text, mut once, mut lines, mut cells, mut rows) = (0, 0, 0, 0, 0);
    let mut formats = 0;
    let table = item.kind.as_deref() == Some("table");
    for (key, value) in props {
        let value = value.as_text().unwrap_or_default();
        let count = |set: &[u8]| value.bytes().filter(|b| set.contains(b)).count();
        text += value.len() + 5 * count(b"&<>\"'\t");
        match key.as_str() {
            "data" => {
                rows = 1 + count(b";");
                cells = rows + count(b",");
            },
            _ if table => once += 1,
            "text" => lines = 1 + count(b"\n\x0b"),
            "name" | "x" | "y" | "width" | "height" | "geometry" | "alt" | "layout" | "wrap"
            | "valign" | "margin" | "columns" | "autoFit" | "rotation" => once += 1,
            "fill" | "line" | "lineWidth" => once += 3,
            // Attributes of each run or paragraph, and elements in them.
            "bold" | "italic" | "size" | "underline" | "strike" | "align" | "lang" | "spacing"
            | "kern" | "cap" | "indent" | "marginLeft" | "marginRight" | "direction" => {
                formats += 1;
            },
            "font.latin" | "font.ea" | "font.cs" => formats += 2,
            "color" | "highlight" | "list" | "lineSpacing" | "spaceBefore" | "spaceAfter" => {
                formats += 3;
            },
            // One element for each script.
            "font" => formats += 6,
            "link" | "tooltip" => formats += 5 + value.len() / 20,
            // Gradients and effects have elements for each part of the value.
            _ => formats += 5 * (1 + value.len() / 4),
        }
    }
    if item.kind.as_deref() == Some("shape") {
        *copied = formats;
    } else if formats == 0 && !table {
        formats = *copied;
    }
    let drawing = usize::from(item.kind.is_some());
    let runs = formats * (1 + lines);
    Size {
        xml: text + 400 * drawing + 20 * once + 50 * lines + 20 * runs + 30 * rows + 100 * cells,
        strings: text
            + 1500 * drawing
            + 40 * once
            + 240 * lines
            + 48 * runs
            + 90 * rows
            + 480 * cells,
    }
}

fn joins(item: &BatchItem<'_>) -> bool {
    let link = crate::Key::wire("link");
    let linked = item.props.as_ref().is_some_and(|p| p.get(link).is_some());
    item.kind.as_deref() == Some("shape") && !linked
}

/// How full a replay of `items` makes the history or the fullest slide, in
/// bytes of the history limit. In best effort each item is an edit of its
/// own. An atomic replay joins consecutive shapes, and the animations of a
/// slide.
///
/// Only the next drawing reads the strings of a slide. A replay that
/// `stopped` was at such a drawing.
pub(super) fn weigh(items: &mut dyn Iterator<Item = &BatchItem<'static>>, replay: Replay) -> usize {
    estimate(items, replay, false).most
}

/// A replay keeps both versions of each changed part. Track the guaranteed
/// cost of named boxes as well: a best-effort prefix already over budget
/// cannot be made to fail by the zooms that follow it.
#[derive(Default)]
struct Retained {
    size: Size,
    relationships: usize,
    plain: usize,
    created: bool,
    preview: bool,
}

impl Retained {
    fn patch(&self) -> usize {
        2 * (self.size.xml + self.relationships) + PATCH
    }
}

fn property<'a>(item: &'a BatchItem<'_>, name: &'static str) -> Option<&'a crate::PropValue<'a>> {
    item.props.as_ref()?.get(crate::Key::wire(name))
}

fn escaped(text: &str) -> usize {
    text.len() + 5 * text.bytes().filter(|c| b"&<>\"'\t\r\n".contains(c)).count()
}

/// For ordinary rectangular boxes the writer emits 433 fixed bytes, at
/// most 10 digits of ID, four signed coordinates of up to 15 bytes each,
/// and an end mark for an empty paragraph. Count the variable strings
/// directly instead of doubling the general format estimate.
fn plain_box(item: &BatchItem<'_>) -> Option<usize> {
    let name = property(item, "name")?.as_text()?;
    for (key, value) in item.props.as_ref()?.iter() {
        match key.as_str() {
            "name" | "x" | "y" | "width" | "height" | "wrap" | "text" => {},
            "geometry" if value.as_text() == Some("rect") => {},
            "fill" if value.as_text() == Some("none") => {},
            _ => return None,
        }
    }
    let text = property(item, "text")
        .and_then(|v| v.as_text())
        .unwrap_or_default();
    Some(505 + escaped(name) + escaped(text) + 15 * usize::from(text.is_empty()))
}

struct Estimate {
    most: usize,
    least: usize,
}

pub(super) fn zoom_trials(items: &[BatchItem<'static>]) -> crate::batch::dump::trial::Uncertain {
    let needs = |mode| {
        let estimate = estimate(
            &mut items.iter(),
            Replay {
                mode,
                stopped: false,
            },
            true,
        );
        over(estimate.most) && !over(estimate.least)
    };
    crate::batch::dump::trial::Uncertain {
        atomic: needs(BatchMode::Atomic),
        best_effort: needs(BatchMode::BestEffort),
    }
}

/// Upper bound used only to decide which zoom trials to run. When a trial
/// does fail, use the same item weights as the other PPTX dump writers.
fn estimate(
    items: &mut dyn Iterator<Item = &BatchItem<'static>>,
    Replay { mode, stopped }: Replay,
    bound: bool,
) -> Estimate {
    const REL: usize = 224;
    let atomic = mode == BatchMode::Atomic;
    let mut slides = Vec::<Retained>::new();
    let (mut history, mut least, mut fullest, mut copied) = (0usize, 0usize, 0usize, 0);
    let mut joined = false;
    let mut animated = 0;
    let mut preview = false;
    let mut zoomed = 0;
    let mut parts = 0;
    let reserve = if bound { 2 } else { 1 };
    for item in items {
        let join = atomic && joins(item);
        let before = if joined && join { 0 } else { 2 };
        joined = join;
        let mut added = size(item, &mut copied);
        let kind = item.kind.as_deref();
        if kind == Some("slide") {
            slides.push(Retained {
                size: Size {
                    xml: reserve * SLIDE,
                    strings: reserve * 2 * SLIDE,
                },
                relationships: if bound { 2 * REL } else { 0 },
                ..Retained::default()
            });
            history = history.saturating_add(reserve * (PRESENTATION + LISTED * slides.len()));
            continue;
        }
        let count = slides.len();
        let index = item
            .parent
            .as_deref()
            .or(item.path.as_deref())
            .and_then(slide_number)
            .unwrap_or(count)
            .wrapping_sub(1);
        if kind == Some("zoom") {
            let name = property(item, "name")
                .and_then(|v| v.as_text())
                .map_or(32, escaped);
            let xml = 2400 + 2 * name;
            if !preview {
                // One shared PNG, its part and both content-type lists.
                history = history.saturating_add(2 * (3500 + 160 * count) + PATCH + 128);
                parts += 2;
                preview = true;
            }
            if let Some(slide) = slides.get_mut(index) {
                // Each new destination can add a relationship, and the first
                // zoom on this slide also links its fallback to the preview.
                let relationships = REL * (1 + usize::from(!slide.preview));
                if !atomic || zoomed != index + 1 {
                    history = history.saturating_add(slide.patch() + 2 * slide.relationships);
                    if !slide.preview {
                        parts += 2;
                    }
                }
                zoomed = index + 1;
                slide.preview = true;
                slide.relationships += relationships;
                slide.size.xml += xml;
                slide.size.strings += 4800 + 2 * name;
                history = history.saturating_add(xml + 3 * relationships);
                fullest = fullest.max(slide.size.strings);
            }
            if let Some(dest) = property(item, "target")
                .and_then(|v| v.to_string().parse::<usize>().ok())
                .and_then(|n| slides.get_mut(n.wrapping_sub(1)))
                && !dest.created
            {
                dest.created = true;
                // A new slide has no creation extension. A self-link shares
                // its owner's slide part.
                if !dest.preview {
                    parts += 1;
                }
                dest.size.xml += 384;
                dest.size.strings += 512;
                history = history.saturating_add(dest.patch());
            }
            continue;
        }
        let Some(slide) = slides.get_mut(index) else {
            continue;
        };
        if kind == Some("animation") {
            slide.size.xml += EFFECT * reserve;
            if !atomic || index + 1 != animated {
                history = history.saturating_add(slide.patch());
            }
            history = history.saturating_add(EFFECT * reserve);
            animated = index + 1;
            continue;
        }
        if bound {
            if kind == Some("shape")
                && let Some(bytes) = plain_box(item)
            {
                added.xml = bytes;
                if !atomic {
                    least = least.saturating_add(400 + 2 * slide.plain);
                    slide.plain += 400;
                }
            } else {
                added.xml = added.xml.saturating_mul(2);
            }
            added.strings = added.strings.saturating_mul(2);
            if let Some(link) = property(item, "link") {
                let bytes = REL + link.as_text().map_or(0, escaped);
                history = history.saturating_add(2 * slide.relationships + 3 * bytes);
                slide.relationships += bytes;
            }
        }
        history = history
            .saturating_add(before * (slide.size.xml + slide.relationships) + added.xml + PATCH);
        slide.size.xml += added.xml;
        if bound && property(item, "zorder").is_some() {
            history = history.saturating_add(slide.patch());
        }
        if kind.is_some() {
            fullest = fullest.max(slide.size.strings);
        }
        slide.size.strings += added.strings;
    }
    if stopped && let Some(slide) = slides.last() {
        fullest = fullest.max(slide.size.strings);
    }
    if atomic && parts > litchi_pptx::opened::Limits::DEFAULT.max_parts() {
        history = usize::MAX;
    }
    Estimate {
        most: history.max(fullest.saturating_mul(SHARE)),
        least,
    }
}

/// Whether `weight` can come near a limit. The rest leaves room for what the
/// coarse measure does not see.
pub(super) fn near(weight: usize) -> bool {
    weight > SemanticLimits::default().max_snapshot_bytes() / 2
}

/// Whether `weight` is beyond a limit.
pub(super) fn over(weight: usize) -> bool {
    weight > SemanticLimits::default().max_snapshot_bytes()
}

/// Whether a table of this size may be too large for any slide.
pub(super) fn large(strings: usize) -> bool {
    over(strings.saturating_mul(2 * SHARE))
}

pub(super) fn slide_number(path: &str) -> Option<usize> {
    let number = path.strip_prefix("/slide[")?.split_once(']')?.0;
    number.parse().ok()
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

    /// Such a slide fills about a third of the history in best effort.
    #[test]
    fn fonts_and_colors_of_many_boxes_do_not_look_like_a_full_history() {
        let mut out = Out::new(FileFormat::Pptx);
        out.add("/", ElementKind::Slide, Props::new());
        for shape in 1..=200 {
            let fonts = ["font", "font.latin", "font.ea", "font.cs"].iter();
            let props = fonts.fold(Props::new(), |props, key| {
                props.with(crate::Key::wire(*key), "Calibri")
            });
            let color = props.with(crate::Key::wire("color"), "336699");
            out.add("/slide[1]", ElementKind::Shape, color);
            let text = Props::new().with(crate::Key::wire("text"), "one\ntwo");
            out.set(&format!("/slide[1]/shape[{shape}]"), text);
        }
        let (mode, stopped) = (BatchMode::BestEffort, false);
        assert!(!over(weigh(
            &mut out.items.iter(),
            Replay { mode, stopped }
        )));
    }
}
