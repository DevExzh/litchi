//! Budget the slides that a PPTX replay retains at each of its commits, so
//! that animations never take a dump beyond the history limit.
//!
//! A commit retains the changed parts before and after the edit. Nearly every
//! item of a slide is a commit of its own, while all animations share one.

use super::{Out, Props};
use crate::batch::BatchItem;
use crate::format::pptx::attribute_bytes;
use crate::transaction::SemanticLimits;

mod measure;
mod strings;

/// A blank slide with its placeholders.
const SLIDE: usize = 1400;
/// The presentation, its relationships and the content types when a slide is
/// added, and what each slide before it contributes to them.
const PRESENTATION: usize = 17_300;
const LISTED: usize = 1120;
/// What the patch of a commit holds beside the slide and its links.
const PATCH: usize = 520;
/// The time nodes of a usual effect.
const EFFECT: usize = 1500;

const MAX_STRINGS: usize = litchi_pptx::media_parts::Limits::DEFAULT.max_string_bytes;

/// Where the items of a slide begin and what the source holds for it.
pub(super) struct Slide {
    pub(super) first: usize,
    /// Bytes of the slide without its timing.
    pub(super) content: usize,
    pub(super) timing: usize,
    pub(super) effects: usize,
    /// The placeholders its layout creates, before any is removed.
    pub(super) placeholders: usize,
    pub(super) links: Vec<(BatchItem<'static>, usize)>,
}

/// The replay of one slide without its tables is the baseline. At each grid
/// remember the slide bytes already written and how many later edits must
/// retain that grid. No pass rescans previous tables.
struct Charge {
    bytes: usize,
    /// Decoded strings the last append of a drawing reads, without grids.
    strings: usize,
    /// What it also reads unless it adds all of the adjacent boxes at once.
    joined: usize,
    /// The strings of a slide that relied on this and did replay.
    proven: usize,
    /// The highest shape identity ahead of that append, without grids.
    id: usize,
    commits: usize,
    history: usize,
    grids: Vec<Grid>,
    /// The figures are exact, or need not be.
    measured: bool,
}

struct Grid {
    index: usize,
    // All follow-up commands travel with their table, including selectors.
    items: usize,
    edits: usize,
    history: usize,
    before: usize,
    commits: usize,
    bytes: usize,
    /// None after the last append, which nothing reads any more.
    strings: Option<usize>,
}

// The writer joins disjoint cell edits. Replacements and formatting
// are separate runs, with merges each committed on their own.
fn cell_edit(item: &BatchItem<'_>) -> Option<bool> {
    let step = item.path.as_deref()?.rsplit_once('/')?.1;
    let props = item.props.as_ref()?;
    (step.starts_with("tc[") && props.get(crate::Key::wire("colspan")).is_none())
        .then(|| props.get(crate::Key::wire("text")).is_some())
}

// One selector edit can write the same markup into the entire grid.
fn targets(table: &BatchItem<'_>, edit: &BatchItem<'_>) -> usize {
    if edit.path.as_deref().is_some_and(|p| p.ends_with(" > tc")) {
        property(table, "data").map_or(1, |s| s.split([',', ';']).count())
    } else {
        1
    }
}

fn ordered(item: &BatchItem<'_>) -> bool {
    item.props
        .as_ref()
        .is_some_and(|p| p.get(crate::Key::wire("zorder")).is_some())
}

fn table_set(item: &BatchItem<'_>) -> bool {
    item.path
        .as_ref()
        .or(item.parent.as_ref())
        .is_some_and(|p| p.contains("/table["))
}

impl Grid {
    fn read(items: &[BatchItem<'_>], index: usize, cost: &Charge, read: bool) -> Self {
        let item = &items[0];
        let size = strings::grid(item);
        let mut grid = Self {
            index,
            items: 1,
            edits: 1,
            history: size.bytes + PATCH,
            before: cost.bytes,
            commits: cost.commits,
            bytes: size.bytes,
            strings: read.then_some(size.strings),
        };
        // A move on add has its own patch.
        if ordered(item) {
            grid.retain();
        }
        let mut previous = None;
        let mut bound = strings::Bound::default();
        for edit in &items[1..] {
            if !table_set(edit) {
                break;
            }
            let cell = cell_edit(edit);
            if cell.is_none() || cell != previous {
                grid.retain();
            }
            previous = cell;
            let added = if property(edit, "alt").is_some() {
                strings::description(edit)
            } else {
                let cost = bound.item(edit);
                let count = targets(item, edit);
                strings::Size {
                    bytes: cost.bytes.saturating_mul(count),
                    strings: cost.strings.saturating_mul(count),
                }
            };
            grid.items += 1;
            grid.history = grid.history.saturating_add(added.bytes);
            grid.bytes = grid.bytes.saturating_add(added.bytes);
            if let Some(n) = &mut grid.strings {
                *n = n.saturating_add(added.strings);
            }
        }
        grid
    }

    fn retain(&mut self) {
        self.edits += 1;
        self.history = self
            .history
            .saturating_add(self.bytes.saturating_mul(2))
            .saturating_add(PATCH);
    }
}

/// The replayed baseline of a slide: exact figures in place of the bounds.
struct Exact {
    /// The slide without its text boxes, and each of these in turn.
    rest: usize,
    boxes: Vec<usize>,
    strings: usize,
    joined: usize,
    id: usize,
    commits: usize,
    history: usize,
}

// A patch retains each relationship and, when the part changes, its XML.
// Account for percent-encoded address bytes and XML entities.
fn relationship(target: &str) -> (usize, usize) {
    let encoded = target.len() + 2 * target.bytes().filter(|b| !b.is_ascii_graphic()).count();
    (100 + encoded, 192 + attribute_bytes(target).max(encoded))
}

impl Charge {
    fn read(out: &Out, slides: &[Slide], i: usize, exact: Option<&Exact>) -> Self {
        let slide = &slides[i];
        let items = &out.items[range(out, slides, i)];
        // Every append checks the slide before the insertion. Neither a
        // description set nor animation timing runs that reader.
        let last = last_drawing(items);
        let mut boxes = exact.map(|e| e.boxes.iter());
        let mut cost = Self {
            bytes: exact.map_or_else(|| strings::blank(slide.placeholders), |e| e.rest),
            strings: 0,
            joined: exact.map_or(0, |e| e.joined),
            proven: 0,
            // Seven digits are more than the items of a batch can reach.
            id: exact.map_or(9_000_000, |e| e.id),
            commits: 0,
            history: 0,
            grids: Vec::new(),
            measured: exact.is_some(),
        };
        // The slide itself has properties, too.
        cost.strings = cost.bytes;
        let mut bound = strings::Bound::default();
        if exact.is_none() {
            let own = bound.item(&items[0]);
            cost.bytes += own.bytes;
            cost.strings += own.strings;
        }
        // Every patch of the slide holds all of its relationships twice.
        // The measured replay gives all jumps one target, so it lacks the
        // relationships of the others.
        let mut targets = std::collections::HashSet::new();
        let (mut links, mut absent, mut retargeted) = (0usize, 0usize, 0usize);
        // A patch that adds a relationship also holds their part twice.
        let (mut part, mut absent_part) = (400usize, 0usize);
        let mut jumped = false;
        let mut adding = false;
        let mut run_end = 0;
        let mut separate = false;
        // Whether a grid separates two additions that would share a commit,
        // and what such commits add to the measured history.
        let mut parted = false;
        let (mut parts, mut parted_history) = (0, 0usize);
        for (index, item) in items.iter().enumerate().skip(1) {
            if item.kind.as_deref() == Some("table") {
                let mut grid =
                    Grid::read(&items[index..], slide.first + index, &cost, index < last);
                grid.before = grid.before.saturating_add(links);
                cost.grids.push(grid);
                parted |= adding;
                adding = false;
                continue;
            }
            if table_set(item) {
                continue;
            }
            let link = property(item, "link");
            let shape = item.kind.as_deref() == Some("shape");
            // A click action declines the direct splice, including any
            // plain boxes buffered before it in the same run.
            if shape && index >= run_end {
                run_end = index;
                separate = false;
                while run_end < items.len() && items[run_end].kind.as_deref() == Some("shape") {
                    separate |= property(&items[run_end], "link").is_some();
                    run_end += 1;
                }
            }
            let moved = ordered(item);
            let group = item.kind.as_deref() == Some("group");
            // Measuring the plain slide assumes that its boxes are appended
            // as siblings and keep their order. Other frames use the bound.
            cost.measured |=
                moved || group || matches!(item.kind.as_deref(), Some("picture" | "connector"));
            if let Some(src) = property(item, "src") {
                // Encoded picture data is stored once outside the slide.
                cost.history = cost.history.saturating_add(src.len() + 1024);
                // A reused part may still need a slide-local relationship.
                links += 144;
                part += 192;
                cost.history = cost.history.saturating_add(2 * part);
            }
            let join = shape && !separate && !moved;
            let added = match &mut boxes {
                // The text of a box follows in an item of its own.
                Some(boxes) if shape => boxes.next().copied().unwrap_or_default(),
                Some(_) => 0,
                None => {
                    let added = bound.item(item);
                    if index < last {
                        cost.strings = cost.strings.saturating_add(added.strings);
                    }
                    added.bytes
                },
            };
            if let Some(target) = link
                && targets.insert(target)
            {
                let (own, markup) = relationship(target);
                links += own;
                part += markup;
                cost.history = cost.history.saturating_add(2 * part);
                if jumped && measure::jump(item).is_some() {
                    absent += own;
                    absent_part += markup;
                    retargeted = retargeted.saturating_add(2 * part);
                } else {
                    retargeted = retargeted.saturating_add(2 * absent_part);
                }
                jumped |= measure::jump(item).is_some();
            }
            if !(adding && join) {
                cost.commits += 1;
                let before = cost.bytes.saturating_add(links);
                let before = before.saturating_mul(2).saturating_add(PATCH);
                retargeted = retargeted.saturating_add(2 * absent);
                cost.history = cost.history.saturating_add(before);
                if parted && join {
                    parts += 1;
                    parted_history = parted_history.saturating_add(before);
                }
            }
            parted = false;
            cost.bytes = cost.bytes.saturating_add(added);
            cost.history = cost.history.saturating_add(added);
            if moved || group {
                cost.commits += 1;
                cost.history = cost
                    .history
                    .saturating_add(cost.bytes.saturating_add(links).saturating_mul(2))
                    .saturating_add(PATCH);
            }
            adding = join;
        }
        if let Some(exact) = exact {
            cost.strings = exact.strings;
            cost.history = exact
                .history
                .saturating_add(parted_history)
                .saturating_add(retargeted);
            // A long run of additions takes more than one commit.
            cost.commits += (exact.commits + parts).saturating_sub(cost.commits);
        }
        // Links are applied after the last drawing. They retain the entire
        // slide and its relationships but do not enter the append reader.
        for (item, runs) in &slide.links {
            let url = property(item, "link").unwrap_or_default();
            let escaped = attribute_bytes(url);
            if targets.insert(url) {
                let (own, markup) = relationship(url);
                links += own;
                part += markup;
                cost.history = cost.history.saturating_add(2 * part);
            }
            let added = 200 + escaped + property(item, "tooltip").map_or(0, attribute_bytes);
            cost.commits += 1;
            cost.history = cost
                .history
                .saturating_add(cost.bytes.saturating_mul(2))
                .saturating_add(links.saturating_mul(2))
                .saturating_add(PATCH);
            let added = added.saturating_add(*runs);
            cost.history = cost.history.saturating_add(added);
            cost.bytes = cost.bytes.saturating_add(added);
        }
        if slide.effects != 0 {
            let timing = slide.timing.max(slide.effects.saturating_mul(EFFECT));
            cost.commits += 1;
            cost.history = cost
                .history
                .saturating_add(cost.bytes.saturating_mul(2))
                .saturating_add(timing + PATCH + 2 * links);
            cost.bytes = cost.bytes.saturating_add(timing);
        }
        cost.history = cost.history.saturating_add(PRESENTATION + LISTED * (i + 1));
        cost
    }
}

fn range(out: &Out, slides: &[Slide], i: usize) -> std::ops::Range<usize> {
    slides[i].first..slides.get(i + 1).map_or(out.items.len(), |s| s.first)
}

/// The index of the item that adds the last drawing.
fn last_drawing(items: &[BatchItem<'_>]) -> usize {
    items
        .iter()
        .rposition(|i| {
            matches!(
                i.kind.as_deref(),
                Some("shape" | "table" | "picture" | "group" | "connector")
            )
        })
        .unwrap_or_default()
}

/// Charge each selected table with its edits. Its XML then occurs in
/// both images of every later slide patch.
///
/// Bounds that are certain settle almost every deck. Only where they pass a
/// limit, the slide concerned is replayed once without its tables, so that a
/// table is left out only if it does not fit. As soon as these replays show
/// that no table fits, none follows: all of them cost at most what one replay
/// of the deck does.
pub(super) fn plan(out: &Out, slides: &[Slide], effects: usize) -> (Vec<bool>, bool) {
    let mut costs: Vec<_> = (0..slides.len())
        .map(|i| Charge::read(out, slides, i, None))
        .collect();
    let mut replayed = 0usize;
    loop {
        let plan = admit(out, &costs, effects);
        let next = match plan.over {
            Over::Nothing => None,
            Over::Slide(i) => Some(i),
            Over::History => (0..costs.len())
                .filter(|&i| !costs[i].measured)
                .max_by_key(|&i| costs[i].history),
        };
        let Some(i) = next else {
            let Some((i, strings)) = plan.joined else {
                let fits = plan.history <= SemanticLimits::default().max_snapshot_bytes()
                    && costs.iter().all(|c| c.bytes <= super::XML_TOKEN_BYTES);
                return (plan.keep, fits);
            };
            let cost = &mut costs[i];
            if measure::replays(out, slides, i, &plan.keep) {
                cost.proven = strings;
            } else {
                cost.strings += std::mem::take(&mut cost.joined);
            }
            continue;
        };
        if let Some(exact) = measure::slide(out, slides, i) {
            replayed = replayed.saturating_add(exact.history);
            costs[i] = Charge::read(out, slides, i, Some(&exact));
        } else {
            replayed = usize::MAX;
        }
        let spent = replayed > SemanticLimits::default().max_snapshot_bytes();
        for (k, cost) in costs.iter_mut().enumerate() {
            cost.measured |= spent || k == i;
        }
    }
}

/// What to measure before a table is left out.
enum Over {
    Nothing,
    Slide(usize),
    History,
}

struct Plan {
    /// The items to emit.
    keep: Vec<bool>,
    over: Over,
    /// A slide whose tables fit only if its last boxes form one append, with
    /// its strings.
    joined: Option<(usize, usize)>,
    /// What the replay retains.
    history: usize,
}

fn admit(out: &Out, costs: &[Charge], effects: usize) -> Plan {
    let limits = SemanticLimits::default();
    let mut history = costs
        .iter()
        .fold(0, |n: usize, cost| n.saturating_add(cost.history));
    let tables: usize = costs.iter().flat_map(|c| &c.grids).map(|g| g.items).sum();
    let mut operations = out.items.len() - tables + effects;
    let mut keep = vec![true; out.items.len()];
    let (mut over, mut joined) = (Over::Nothing, None);
    for (i, cost) in costs.iter().enumerate() {
        let (mut bytes, mut strings, mut id, mut prior) = (cost.bytes, cost.strings, cost.id, 0);
        for grid in &cost.grids {
            let size = bytes.saturating_add(grid.bytes);
            let read = grid.strings.map_or(strings, |n| {
                strings
                    .saturating_add(n)
                    .saturating_add(strings::digits(id as i64 + 1))
            });
            let later = cost.commits - grid.commits;
            // Retain the previous drawings on every cell commit, and the
            // completed grid before and after each subsequent slide edit.
            let extra = grid
                .before
                .saturating_add(prior)
                .saturating_mul(2 * grid.edits)
                .saturating_add(grid.history)
                .saturating_add(grid.bytes.saturating_mul(2 * later));
            let crowded = read > MAX_STRINGS
                // Retain the conservative serialized bound even for the final
                // grid. It can join several runs into a single text token.
                || size > super::XML_TOKEN_BYTES
                || size.saturating_mul(2) > litchi_pptx::opened::Limits::DEFAULT.max_patch_bytes();
            let retained = history.saturating_add(extra) > limits.max_snapshot_bytes();
            if crowded || retained || operations + grid.items > limits.max_operations() {
                keep[grid.index..grid.index + grid.items].fill(false);
                if crowded && !cost.measured {
                    over = Over::Slide(i);
                    return Plan {
                        keep,
                        over,
                        joined: None,
                        history,
                    };
                }
                if retained {
                    over = Over::History;
                }
                continue;
            }
            prior += grid.bytes;
            history += extra;
            operations += grid.items;
            bytes = size;
            strings = read;
            id += usize::from(grid.strings.is_some());
        }
        if prior != 0 && strings + cost.joined > MAX_STRINGS && strings > cost.proven {
            joined = Some((i, strings));
        }
    }
    Plan {
        keep,
        over,
        joined,
        history,
    }
}

fn property<'a>(item: &'a BatchItem<'_>, name: &'static str) -> Option<&'a str> {
    item.props.as_ref()?.get(crate::Key::wire(name))?.as_text()
}

/// Whether the replay retains both the items and the animations.
pub(super) fn fits(out: &Out, slides: &[Slide]) -> bool {
    let mut bytes = 0usize;
    for (i, slide) in slides.iter().enumerate() {
        let end = slides.get(i + 1).map_or(out.items.len(), |s| s.first);
        // The first item adds the slide.
        let items = &out.items[slide.first + 1..end];
        let mut size = SLIDE;
        let mut steps = 0usize;
        let mut adding = false;
        for item in items {
            let growth = growth(item);
            size = size.saturating_add(growth);
            let add = item.kind.as_deref() == Some("shape") && property(item, "link").is_none();
            // Only consecutive shape additions share a commit.
            steps = steps.saturating_add(if add && adding {
                growth
            } else {
                size.saturating_mul(2)
            });
            adding = add;
        }
        let last = size.max(slide.content);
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
        let text = value.as_text().unwrap_or_default();
        bytes += 33 + attribute_bytes(text);
        if key.as_str() == "text" {
            bytes += text.bytes().filter(|&b| matches!(b, b'\n' | 11)).count() * 45;
        }
    }
    bytes
}

#[cfg(test)]
mod tests;
