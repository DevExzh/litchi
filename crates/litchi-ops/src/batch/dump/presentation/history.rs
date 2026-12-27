//! Budget the slides that a PPTX replay retains at each of its commits, so
//! that animations never take a dump beyond the history limit.
//!
//! A commit retains the changed parts before and after the edit. Nearly every
//! item of a slide is a commit of its own, while all
//! animations of an atomic replay share one.

use super::{Out, Props};
use crate::batch::{BatchItem, BatchMode};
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
}

/// The replay of one slide without its tables is the baseline. At each grid
/// remember the slide bytes already written and how many later edits must
/// retain that grid. No pass rescans previous tables.
struct Charge {
    bytes: usize,
    /// Decoded strings the last append of a drawing reads, without grids.
    strings: usize,
    /// The highest shape identity ahead of that append, without grids.
    id: usize,
    commits: usize,
    history: usize,
    /// The part of it without animations.
    still: usize,
    grids: Vec<Grid>,
    /// The figures are exact, or need not be.
    measured: bool,
}

struct Grid {
    index: usize,
    alt: Option<usize>,
    ordered: bool,
    before: usize,
    commits: usize,
    bytes: usize,
    /// The relationships in each patch.
    links: usize,
    /// None after the last append, which nothing reads any more.
    strings: Option<usize>,
}

pub(super) fn table_set(item: &BatchItem<'_>) -> bool {
    item.path.as_deref().is_some_and(|p| p.contains("/table["))
}

/// The replayed baseline of a slide: exact figures in place of the bounds.
struct Exact {
    /// The slide without its text boxes, and each of these in turn.
    rest: usize,
    boxes: Vec<usize>,
    strings: usize,
    id: usize,
    commits: usize,
    history: usize,
}

impl Charge {
    fn read(
        out: &Out,
        slides: &[Slide],
        i: usize,
        order: &[Option<usize>],
        exact: Option<&Exact>,
        mode: BatchMode,
    ) -> Self {
        let atomic = mode == BatchMode::Atomic;
        let slide = &slides[i];
        let items = &out.items[range(out, slides, i)];
        // Every append checks the slide before the insertion. Neither a
        // description set nor animation timing runs that reader.
        let last = last_drawing(items);
        let mut boxes = exact.map(|e| e.boxes.iter());
        let mut cost = Self {
            bytes: exact.map_or_else(|| strings::blank(slide.placeholders), |e| e.rest),
            strings: 0,
            // Seven digits are more than the items of a batch can reach.
            id: exact.map_or(9_000_000, |e| e.id),
            commits: 0,
            history: 0,
            still: 0,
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
        let mut targets = Vec::new();
        let (mut links, mut absent, mut retargeted) = (0usize, 0usize, 0usize);
        // A patch that adds a relationship also holds their part twice.
        let (mut part, mut absent_part) = (400usize, 0usize);
        let mut jumped = false;
        let mut adding = false;
        let mut run_end = 0;
        let mut separate = false;
        // Whether a grid separates two additions that would share a commit,
        // and what each commit adds that the measured replay shared.
        let mut parted = false;
        let mut setting = false;
        let (mut parts, mut parted_history) = (0, 0usize);
        for (index, item) in items.iter().enumerate().skip(1) {
            if item.kind.as_deref() == Some("table") {
                let alt = items.get(index + 1).filter(|i| table_set(i));
                let alt = alt.map(strings::description);
                let size = strings::grid(item);
                cost.grids.push(Grid {
                    index: slide.first + index,
                    ordered: order[slide.first + index].is_some(),
                    alt: alt.as_ref().map(|a| a.bytes),
                    before: cost.bytes,
                    commits: cost.commits,
                    bytes: size.bytes,
                    links: 2 * links,
                    strings: (index < last).then(|| size.strings + alt.map_or(0, |a| a.strings)),
                });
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
            let join = shape && !separate;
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
                && !targets.contains(&target)
            {
                targets.push(target);
                // Two identifiers, the target and their lengths. The writer
                // may encode characters of an address.
                let ascii = target.bytes().filter(u8::is_ascii_graphic).count();
                let own = 100 + 3 * target.len() - 2 * ascii;
                links += own;
                let markup = 192 + 5 * target.len();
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
            // The measured replay is atomic and joins adjacent additions, and
            // sets where it can.
            let shared = if shape {
                join && (adding || parted)
            } else {
                setting && !atomic
            };
            if !(atomic && adding && join) {
                cost.commits += 1;
                let before = cost.bytes.saturating_add(links);
                let before = before.saturating_mul(2).saturating_add(PATCH);
                retargeted = retargeted.saturating_add(2 * absent);
                cost.history = cost.history.saturating_add(before);
                if shared {
                    parts += 1;
                    parted_history = parted_history.saturating_add(before);
                }
            }
            setting = !shape;
            parted = false;
            cost.bytes = cost.bytes.saturating_add(added);
            cost.history = cost.history.saturating_add(added);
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
        cost.still = cost.history;
        if slide.effects != 0 {
            let timing = slide.timing.max(slide.effects.saturating_mul(EFFECT));
            // Only an atomic replay adds all animations in one commit. In
            // the others the timing grows by an equal part each.
            let commits = if atomic { 1 } else { slide.effects };
            cost.commits += commits;
            let each = cost.bytes.saturating_mul(2) + timing + PATCH + 2 * links;
            cost.history = cost
                .history
                .saturating_add(each.saturating_mul(commits))
                .saturating_add(timing);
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
        .rposition(|i| matches!(i.kind.as_deref(), Some("shape" | "table")))
        .unwrap_or_default()
}

/// Each selected table consumes one operation and an independent slide
/// patch. Its XML then occurs in both images of every later slide patch.
///
/// Bounds that are certain settle almost every deck. Only where they pass a
/// limit, the slide concerned is replayed once without its tables, so that a
/// table is left out only if it does not fit. As soon as these replays show
/// that no table fits, none follows: all of them cost at most what one replay
/// of the deck does.
///
/// The dump has to replay in both modes. Best effort is the dearer one, as
/// each item is a commit of its own. Only if the deck certainly fails there
/// without any table, the atomic mode decides.
pub(super) fn select(
    out: &Out,
    slides: &[Slide],
    effects: usize,
    order: &[Option<usize>],
) -> Vec<bool> {
    let limit = SemanticLimits::default().max_snapshot_bytes();
    let mut mode = BatchMode::BestEffort;
    let mut exact: Vec<_> = slides.iter().map(|_| None).collect();
    let read = |exact: &[Option<Exact>], mode| -> Vec<_> {
        (0..slides.len())
            .map(|i| Charge::read(out, slides, i, order, exact[i].as_ref(), mode))
            .collect()
    };
    let mut costs = read(&exact, mode);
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
            return plan.keep;
        };
        exact[i] = measure::slide(out, slides, i);
        replayed = exact[i]
            .as_ref()
            .map_or(usize::MAX, |e| replayed.saturating_add(e.history));
        costs[i] = Charge::read(out, slides, i, order, exact[i].as_ref(), mode);
        if mode == BatchMode::BestEffort {
            let known = costs.iter().zip(&exact).filter(|(_, e)| e.is_some());
            let known = known.fold(0usize, |n, (cost, _)| n.saturating_add(cost.still));
            // The figures can be a little too high.
            if known > limit + limit / 16 {
                mode = BatchMode::Atomic;
                costs = read(&exact, mode);
            }
        }
        for (k, cost) in costs.iter_mut().enumerate() {
            cost.measured |= replayed > limit || k == i;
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
    /// What the replay retains.
    #[cfg_attr(
        not(test),
        expect(dead_code, reason = "the tests compare it with the replay")
    )]
    history: usize,
}

fn admit(out: &Out, costs: &[Charge], effects: usize) -> Plan {
    let limits = SemanticLimits::default();
    let mut history = costs
        .iter()
        .fold(0, |n: usize, cost| n.saturating_add(cost.history));
    let grids = || costs.iter().flat_map(|c| &c.grids);
    let mut operations =
        out.items.len() - grids().count() - grids().filter(|g| g.alt.is_some()).count() + effects;
    let mut keep = vec![true; out.items.len()];
    let mut over = Over::Nothing;
    for (i, cost) in costs.iter().enumerate() {
        let (mut bytes, mut strings, mut id, mut prior) = (cost.bytes, cost.strings, cost.id, 0);
        for grid in &cost.grids {
            let added = grid.bytes + grid.alt.unwrap_or_default();
            let edits = 1 + usize::from(grid.alt.is_some());
            let size = bytes.saturating_add(added);
            let read = grid.strings.map_or(strings, |n| {
                strings.saturating_add(n + strings::digits(id as i64 + 1))
            });
            let later = cost.commits - grid.commits;
            // The new XML is retained once by this add, then twice for
            // each later commit. Future tables pay for their own preimages.
            let mut extra = grid
                .before
                .saturating_add(prior)
                .saturating_mul(2 * edits)
                .saturating_add((PATCH + grid.links) * edits)
                .saturating_add(added.saturating_mul(1 + 2 * later))
                .saturating_add(if grid.alt.is_some() {
                    2 * grid.bytes
                } else {
                    0
                });
            // A zorder on add moves the new frame in a second native patch.
            if grid.ordered {
                extra = extra.saturating_add(2 * size + PATCH + grid.links);
            }
            let crowded = read > MAX_STRINGS
                // Retain the conservative serialized bound even for the final
                // grid. It can join several runs into a single text token.
                || size > super::XML_TOKEN_BYTES
                || size.saturating_mul(2) > litchi_pptx::opened::Limits::DEFAULT.max_patch_bytes();
            let retained = history.saturating_add(extra) > limits.max_snapshot_bytes();
            if crowded || retained || operations + edits > limits.max_operations() {
                keep[grid.index..grid.index + edits].fill(false);
                if crowded && !cost.measured {
                    over = Over::Slide(i);
                    return Plan {
                        keep,
                        over,
                        history,
                    };
                }
                if retained {
                    over = Over::History;
                }
                continue;
            }
            prior += added;
            history += extra;
            operations += edits;
            bytes = size;
            strings = read;
            id += usize::from(grid.strings.is_some());
        }
    }
    Plan {
        keep,
        over,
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
    if item.kind.as_deref() == Some("table") {
        return strings::grid(item).bytes;
    }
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

#[cfg(test)]
mod tests;
