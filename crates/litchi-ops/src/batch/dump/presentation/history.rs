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
/// An entry in the relationships of a slide, with a short target.
const RELATIONSHIP: usize = 170;
/// The content types of a deck without slides, and what each slide adds.
const CONTENT_TYPES: usize = 3300;
const CONTENT_TYPE: usize = 140;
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

// Even a reference to a shared picture can carry the SVG extension
// and a second image relationship on its own slide.
fn paired(source: &str) -> bool {
    source.starts_with("data:image/svg+xml;") || source.starts_with("cid:")
}

/// The markup an item adds to its slide.
fn growth(item: &BatchItem<'_>) -> usize {
    let props = item.props.as_ref().map_or(&[][..], Props::as_slice);
    let mut bytes = if item.kind.is_some() { 180 } else { 0 };
    for (key, value) in props {
        // A picture is a part of its own.
        if key.as_str() == "src" {
            if value.as_text().is_some_and(paired) {
                bytes += 320;
            }
            continue;
        }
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

/// What later items repeat of earlier ones.
#[derive(Clone, Copy, Default)]
pub(super) struct Before {
    /// The properties of the last box, for each line of a later text.
    copied: usize,
    /// The cells of the last table, for an edit of all of them.
    cells: usize,
}

/// About what an item adds to its slide.
pub(super) fn size(item: &BatchItem<'_>, before: &mut Before) -> Size {
    let props = item.props.iter().flat_map(Props::iter);
    let (mut text, mut once, mut lines, mut cells, mut rows) = (0, 0, 0, 0, 0);
    let mut formats = 0;
    let table = item.kind.as_deref() == Some("table");
    for (key, value) in props {
        if key.as_str() == "src" {
            // The slide has a relationship to the picture.
            once += if value.as_text().is_some_and(paired) {
                26
            } else {
                10
            };
            continue;
        }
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
        before.copied = formats;
    } else if formats == 0 && !table && !in_cells(item) {
        formats = before.copied;
    }
    let drawing = usize::from(item.kind.is_some());
    let runs = formats * (1 + lines);
    if table {
        before.cells = cells;
    }
    // One item can format all cells.
    let path = item.path.as_deref();
    let targets = if path.is_some_and(|path| path.ends_with(" > tc")) {
        before.cells
    } else {
        1
    };
    let one = Size {
        xml: text + 400 * drawing + 20 * once + 50 * lines + 20 * runs + 30 * rows + 100 * cells,
        strings: text
            + 1500 * drawing
            + 40 * once
            + 240 * lines
            + 48 * runs
            + 90 * rows
            + 480 * cells,
    };
    Size {
        xml: one.xml.saturating_mul(targets),
        strings: one.strings.saturating_mul(targets),
    }
}

fn in_cells(item: &BatchItem<'_>) -> bool {
    let part = item.path.as_deref().or(item.parent.as_deref());
    part.is_some_and(|path| path.contains("]/tr[") || path.contains("] > tr"))
}

/// Which consecutive items a replay joins to one edit: shapes, texts
/// of cells, or formats of cells.
fn group(item: &BatchItem<'_>) -> Option<u8> {
    if item.kind.is_some() {
        return joins(item).then_some(0);
    }
    let step = item.path.as_deref()?.rsplit_once('/')?.1;
    (step.starts_with("tc[") && property(item, "colspan").is_none())
        .then(|| 1 + u8::from(property(item, "text").is_none()))
}

fn joins(item: &BatchItem<'_>) -> bool {
    let alone = property(item, "link").is_some() || property(item, "zorder").is_some();
    item.kind.as_deref() == Some("shape") && !alone
}

/// How full a replay of `items` makes the history or the fullest slide, in
/// bytes of the history limit. In best effort each item counts as an edit of
/// its own, though a replay joins some of them: the trials correct this
/// measure. An atomic replay joins consecutive shapes, and the animations of
/// a slide.
///
/// Only the next drawing reads the strings of a slide. A replay that
/// `stopped` was at such a drawing.
pub(super) fn weigh(
    items: &mut dyn Iterator<Item = &BatchItem<'static>>,
    Replay { mode, stopped }: Replay,
) -> usize {
    let slides = shares(items, mode, mode == BatchMode::Atomic, false, false);
    let (mut history, mut fullest) = (0usize, 0);
    for slide in &slides {
        history = history.saturating_add(slide.history);
        fullest = fullest.max(slide.read);
    }
    if stopped && let Some(slide) = slides.last() {
        fullest = fullest.max(slide.size.strings);
    }
    history.max(fullest.saturating_mul(SHARE))
}

/// What a replay retains for one slide.
#[derive(Default)]
struct Share {
    size: Size,
    /// The strings that the last drawing reads.
    read: usize,
    history: usize,
    /// The second patches of tables that came with a place, which `weigh`
    /// leaves to its tolerance.
    placed: usize,
    /// The parts beside the slide that change with it, which `weigh` leaves
    /// to its tolerance as well.
    beside: usize,
    /// The relationships of the slide, as part of `beside`.
    relationships: usize,
    preview: bool,
    creation: bool,
    parts: usize,
    items: usize,
}

/// What a slide takes at most in either mode. That is best effort: both join
/// the same shapes and cells, but there each animation is an edit of its own.
#[derive(Clone, Copy, Default)]
pub(super) struct Bound {
    pub(super) history: usize,
    /// Whether it can have too many strings for its last drawing.
    pub(super) crowded: bool,
    pub(super) items: usize,
    /// How many parts the replay changes for it.
    pub(super) parts: usize,
}

/// Bounds for each slide that a replay of `items` adds. In contrast to
/// `weigh`, they are never below what the replay retains, so a dump within
/// them needs no trial.
pub(super) fn bounds(items: &[BatchItem<'static>]) -> Vec<Bound> {
    bounds_for(items, BatchMode::BestEffort, false)
}

pub(super) fn bounds_for(items: &[BatchItem<'static>], mode: BatchMode, zooms: bool) -> Vec<Bound> {
    // Large decks retain at most what the measure says. The rest is a reserve.
    let above = |bytes: usize| bytes.saturating_add(bytes / 10);
    let slides = shares(&mut items.iter(), mode, true, zooms, false).into_iter();
    slides
        .map(|slide| Bound {
            history: above(
                slide
                    .history
                    .saturating_add(slide.beside)
                    .saturating_add(slide.placed),
            ),
            crowded: over(above(slide.read.saturating_mul(SHARE))),
            items: slide.items,
            parts: slide.parts,
        })
        .collect()
}

/// The plain projection appends a box and sets its multiline text
/// immediately afterwards. The direct shape writer publishes consecutive
/// pairs together in both modes. Only use this bound for complete runs
/// of small pairs, so a barrier cannot split the estimated edit.
pub(super) fn paired_tables_fit(items: &[BatchItem<'static>]) -> bool {
    let mut paired = false;
    for (i, item) in items.iter().enumerate() {
        if joins(item) {
            paired = true;
            let Some(next) = items.get(i + 1) else {
                return false;
            };
            if property(item, "text").is_some()
                || next.kind.is_some()
                || next.props.as_ref().is_none_or(|p| p.len() != 1)
                || !property(next, "text")
                    .and_then(crate::PropValue::as_text)
                    .is_some_and(|s| !s.is_empty() && s.len() <= 256)
                || item.props.as_ref().is_some_and(|p| {
                    p.len() > 16
                        || p.iter()
                            .any(|(_, v)| v.as_text().is_some_and(|s| s.len() > 256))
                })
            {
                return false;
            }
        }
    }
    if !paired {
        return false;
    }
    let mut room = crate::batch::dump::trial::Budget::history();
    let slides = shares(&mut items.iter(), BatchMode::BestEffort, true, false, true);
    slides.iter().all(|s| {
        let bytes = s.history.saturating_add(s.placed).saturating_add(s.beside);
        !large(s.size.strings) && room.take(bytes.saturating_add(bytes / 10))
    })
}

/// `joins` tells whether consecutive items of a `group` share an edit.
fn shares(
    items: &mut dyn Iterator<Item = &BatchItem<'static>>,
    mode: BatchMode,
    joins: bool,
    zooms: bool,
    pairs: bool,
) -> Vec<Share> {
    let atomic = mode == BatchMode::Atomic;
    let mut repeated = Before::default();
    let mut slides: Vec<Share> = Vec::new();
    let mut joined = None;
    let mut animated = 0;
    let mut preview = false;
    let mut model_parts = 0;
    let mut filling = false;
    for item in items {
        let mut join = group(item).filter(|_| joins);
        // The first pair can stand alone. Every further contiguous pair
        // shares its slide images with the first.
        let first = pairs && joined == Some(0) && !filling && join.is_none();
        if pairs && joined == Some(0) && item.kind.is_none() && property(item, "text").is_some() {
            join = Some(0);
            filling = true;
        } else if join != Some(0) {
            filling = false;
        }
        let before = if !first && join.is_some() && joined == join {
            0
        } else {
            2
        };
        joined = join;
        if item.kind.as_deref() == Some("model3d") {
            let items_count = slides.len();
            if let Some(n) = item.parent.as_deref().and_then(slide_number)
                && let Some(slide) = slides.get_mut(n.wrapping_sub(1))
            {
                model(slide, item, &mut model_parts, items_count);
            }
            continue;
        }
        let mut added = size(item, &mut repeated);
        let kind = item.kind.as_deref();
        if zooms
            && kind == Some("shape")
            && let Some(bytes) = plain_strings(item)
        {
            added.strings = bytes;
        }
        if kind == Some("slide") {
            slides.push(Share {
                size: Size {
                    xml: SLIDE,
                    strings: 2 * SLIDE,
                },
                history: PRESENTATION + LISTED * (slides.len() + 1),
                relationships: 2 * RELATIONSHIP,
                parts: 1,
                items: 1,
                ..Share::default()
            });
            continue;
        }
        // The links follow the drawings of all slides, and the animations
        // follow the links.
        let path = item.path.as_deref().or(item.parent.as_deref());
        let number = path.and_then(slide_number).unwrap_or(0);
        let count = slides.len();
        if kind == Some("zoom") {
            zoom(&mut slides, item, number, &mut preview);
            continue;
        }
        let Some(slide) = slides.get_mut(number.wrapping_sub(1)) else {
            continue;
        };
        slide.items += 1;
        slide.beside = slide
            .beside
            .saturating_add(beside(slide, item, before, count));
        let mut retained = 0usize;
        if kind == Some("animation") {
            slide.size.xml += EFFECT;
            if !atomic || number != animated {
                retained = 2 * slide.size.xml + PATCH;
            }
            retained += EFFECT;
            animated = number;
        } else {
            retained = retained
                .saturating_add(before * slide.size.xml)
                .saturating_add(added.xml + PATCH);
            slide.size.xml = slide.size.xml.saturating_add(added.xml);
            if kind == Some("table") && property(item, "zorder").is_some() {
                slide.placed = slide.placed.saturating_add(2 * slide.size.xml + PATCH);
            }
            let moved = kind == Some("group")
                || matches!(kind, Some("shape" | "picture" | "connector" | "chart"))
                    && property(item, "zorder").is_some();
            if moved {
                retained = retained.saturating_add(2 * slide.size.xml + PATCH);
            }
            if let Some(source) = property(item, "src").and_then(|value| value.as_text()) {
                retained = retained.saturating_add(source.len());
            }
            if kind.is_some_and(|kind| !matches!(kind, "run" | "paragraph")) {
                slide.read = slide.read.max(slide.size.strings);
            }
            slide.size.strings = slide.size.strings.saturating_add(added.strings);
        }
        slide.history = slide.history.saturating_add(retained);
    }
    slides
}

/// The zoom writer reads the decoded strings of the preceding boxes. A
/// plain single-line rectangle accounts for 1,200 bytes of expanded names
/// and namespace declarations. Allow 200 more for fixed attributes, a
/// ten-digit ID and four signed coordinates, then count the two strings.
fn plain_strings(item: &BatchItem<'_>) -> Option<usize> {
    let mut bytes = 1400;
    let mut line = false;
    for (key, value) in item.props.as_ref()?.iter() {
        match key.as_str() {
            "name" => bytes += value.as_text()?.len(),
            "text" => {
                let text = value.as_text()?;
                line = !text.is_empty() && !text.contains(['\r', '\n', '\x0b']);
                bytes += text.len();
            },
            "x" | "y" | "width" | "height" | "wrap" => {},
            "geometry" if value.as_text() == Some("rect") => {},
            "fill" if value.as_text() == Some("none") => {},
            _ => return None,
        }
    }
    line.then_some(bytes)
}

/// Include both representations, two media relationships, their payloads,
/// and both snapshots of the growing content type list.
fn model(slide: &mut Share, item: &BatchItem<'_>, parts: &mut usize, count: usize) {
    let name: usize = ["name", "alt"]
        .iter()
        .filter_map(|key| property(item, key)?.as_text())
        .map(|s| s.len() * 12)
        .sum();
    let mut bytes = 2 * slide.size.xml + 4 * slide.relationships + 3 * PATCH + 6400 + name;
    for key in ["src", "preview"] {
        if let Some(data) = property(item, key).and_then(|v| v.as_text())
            && !data.starts_with("cid:")
        {
            bytes += data.len();
            *parts += 1;
            slide.parts += 1;
        }
    }
    slide.parts += 1;
    slide.items += 1;
    slide.relationships += 600;
    slide.size.xml += 3200 + name;
    slide.size.strings += 8000 + name;
    slide.read = slide.read.max(slide.size.strings);
    slide.history = slide
        .history
        .saturating_add(bytes + 2 * (CONTENT_TYPES + CONTENT_TYPE * count + 220 * *parts));
}

/// A slide zoom adds the frame and its picture fallback to the source,
/// and can insert a creation ID on a different slide.
fn zoom(slides: &mut [Share], item: &BatchItem<'_>, number: usize, preview: &mut bool) {
    let count = slides.len();
    let Some(slide) = slides.get_mut(number.wrapping_sub(1)) else {
        return;
    };
    slide.items += 1;
    let name = property(item, "name")
        .and_then(|v| v.as_text())
        .map_or(32, |s| {
            s.len() + 5 * s.bytes().filter(|b| b"&<>\"'\t\r\n".contains(b)).count()
        });
    let xml = 2400 + 2 * name;
    // Each new target needs a relationship. A slide uses one preview
    // relationship, and the entire deck shares the preview part.
    let added = RELATIONSHIP * (1 + usize::from(!slide.preview));
    let mut bytes = 2 * slide.size.xml + xml + PATCH + 4 * slide.relationships + 3 * added;
    if !*preview {
        bytes += 2 * (CONTENT_TYPES + CONTENT_TYPE * count) + PATCH + 128;
        slide.parts += 1;
        *preview = true;
    }
    if !slide.preview {
        slide.parts += 1;
        slide.preview = true;
    }
    slide.relationships += added;
    slide.history = slide.history.saturating_add(bytes);
    slide.size.xml += xml;
    slide.size.strings += 4800 + 2 * name;
    slide.read = slide.read.max(slide.size.strings);

    if let Some(crate::PropValue::Int(target)) = property(item, "target")
        && let Some(dest) = slides.get_mut((*target as usize).wrapping_sub(1))
        && !dest.creation
    {
        dest.creation = true;
        dest.size.xml += 384;
        dest.size.strings += 512;
        if *target as usize != number {
            dest.history = dest
                .history
                .saturating_add(2 * (dest.size.xml + dest.relationships) + PATCH);
        } else {
            dest.history = dest.history.saturating_add(384);
        }
    }
}

/// What the replay of `item` retains of the parts beside the slide, while
/// the deck has `slides` slides.
fn beside(slide: &mut Share, item: &BatchItem<'_>, before: usize, slides: usize) -> usize {
    // Each patch has the relationships of the slide before and after it.
    let mut bytes = before * slide.relationships;
    let source = property(item, "src").and_then(|value| value.as_text());
    let link = property(item, "link").and_then(|value| value.as_text());
    let mut added = 0;
    if let Some(src) = source {
        added += RELATIONSHIP;
        if paired(src) {
            added += RELATIONSHIP;
        }
    }
    if let Some(link) = link {
        added += RELATIONSHIP + link.len() + 4 * link.matches('&').count();
    }
    if added != 0 {
        // The source of a changed list is retained in addition.
        bytes += 2 * slide.relationships + 3 * added;
        slide.relationships += added;
    }
    if property(item, "zorder").is_some() {
        bytes += 2 * slide.relationships;
    }
    if let Some(src) = source.filter(|source| !source.starts_with("cid:")) {
        let parts = if paired(src) { 2 } else { 1 };
        bytes += parts * (2 * (CONTENT_TYPES + CONTENT_TYPE * slides) + PATCH);
        slide.parts += parts;
    }
    bytes
}

fn property<'a>(item: &'a BatchItem<'_>, name: &'static str) -> Option<&'a crate::PropValue<'a>> {
    item.props.as_ref()?.get(crate::Key::wire(name))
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
