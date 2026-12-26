//! Budget the slides that a PPTX replay retains at each of its commits, so
//! that animations never take a dump beyond the history limit.
//!
//! A commit retains the changed parts before and after the edit. Nearly every
//! item of a slide is a commit of its own, while all animations share one.

use super::{Out, Props};
use crate::batch::BatchItem;
use crate::format::pptx::attribute_bytes;
use crate::transaction::SemanticLimits;

mod strings;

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
    pub(super) placeholders: usize,
    pub(super) links: Vec<(BatchItem<'static>, usize)>,
}

/// The non-table replay is the baseline. At each grid remember the slide
/// bytes already written and how many later edits must retain that grid.
/// The two passes never run the batch or rescan previous tables.
#[derive(Default)]
struct Charge {
    bytes: usize,
    strings: usize,
    commits: usize,
    history: usize,
}

impl Charge {
    fn step(&mut self, added: usize, joined: bool) {
        if !joined {
            self.commits += 1;
            self.history = self.history.saturating_add(self.bytes.saturating_mul(2));
        }
        self.bytes = self.bytes.saturating_add(added);
        self.history = self.history.saturating_add(added);
    }
}

struct Grid {
    slide: usize,
    index: usize,
    items: usize,
    edits: Charge,
    before: usize,
    commits: usize,
}

/// Charge the table and its edits together. The completed XML occurs
/// in both images of every later slide patch.
pub(super) fn plan(out: &Out, slides: &[Slide], effects: usize) -> (Vec<bool>, bool) {
    let mut charges = Vec::with_capacity(slides.len());
    let mut grids = Vec::new();
    let mut history = 0usize;
    let mut operations = out.items.len() + effects;
    let mut fits = true;
    for (i, slide) in slides.iter().enumerate() {
        let end = slides.get(i + 1).map_or(out.items.len(), |s| s.first);
        let first_grid = grids.len();
        let mut cost = Charge {
            bytes: SLIDE,
            ..Charge::default()
        };

        let mut grid_end = 0;
        let mut adding = false;

        for (index, item) in out.items.iter().enumerate().take(end).skip(slide.first + 1) {
            if index < grid_end {
                continue;
            }
            if item.kind.as_deref() == Some("table") {
                // The grid, its description, row and text edits, and merges
                // form one replay unit. Never keep a set without its add.
                let mut edits = Charge::default();
                edits.item(item, false, 1);
                let mut previous_cell = None;
                grid_end = index + 1;
                while grid_end < end {
                    let next = &out.items[grid_end];
                    if !next
                        .path
                        .as_ref()
                        .or(next.parent.as_ref())
                        .is_some_and(|p| p.contains("/table["))
                    {
                        break;
                    }
                    let cell = cell_edit(next);
                    edits.item(
                        next,
                        cell.is_some() && cell == previous_cell,
                        targets(item, next),
                    );
                    previous_cell = cell;
                    grid_end += 1;
                }
                operations -= grid_end - index;
                grids.push(Grid {
                    slide: i,
                    index,
                    items: grid_end - index,
                    before: cost.bytes,
                    commits: cost.commits,
                    edits,
                });
                adding = false;
                continue;
            }
            let join = item.kind.as_deref() == Some("shape") && !ordered(item);
            cost.item(item, adding && join, 1);
            adding = join;
        }
        if grids.len() > first_grid {
            cost.strings = strings::prefix(
                &out.items[slide.first..end],
                slide.placeholders,
                &mut grids[first_grid..],
            );
        }
        for (item, runs) in &slide.links {
            cost.item(item, false, 1);
            cost.step(*runs, true);
        }
        fits &= cost.bytes <= litchi_pptx::media_parts::Limits::DEFAULT.max_string_bytes;
        if slide.effects != 0 {
            // The animation edit retains the final slide on both sides.
            cost.bytes = cost.bytes.max(slide.content);
            cost.step(
                slide.timing.max(slide.effects.saturating_mul(EFFECT)),
                false,
            );
        }
        history = history
            .saturating_add(PRESENTATION + LISTED * (i + 1))
            .saturating_add(cost.history);
        charges.push(cost);
    }
    let limits = SemanticLimits::default();
    let mut keep = vec![true; out.items.len()];
    let mut prior = 0;
    let mut last_slide = None;
    for grid in grids {
        if last_slide != Some(grid.slide) {
            prior = 0;
            last_slide = Some(grid.slide);
        }
        let cost = &mut charges[grid.slide];
        let size = cost.bytes.saturating_add(grid.edits.bytes);
        let strings = cost.strings.saturating_add(grid.edits.strings);
        let later = cost.commits - grid.commits;
        // Each grid edit also retains the pre-existing drawings. Later
        // edits retain the finished table in both images of the slide.
        let extra = grid
            .before
            .saturating_add(prior)
            .saturating_mul(2 * grid.edits.commits)
            .saturating_add(grid.edits.history)
            .saturating_add(grid.edits.bytes.saturating_mul(2 * later));
        if operations + grid.items > limits.max_operations()
            || strings > litchi_pptx::media_parts::Limits::DEFAULT.max_string_bytes
            || size > super::XML_TOKEN_BYTES
            || size.saturating_mul(2) > litchi_pptx::opened::Limits::DEFAULT.max_patch_bytes()
            || history.saturating_add(extra) > limits.max_snapshot_bytes()
        {
            keep[grid.index..grid.index + grid.items].fill(false);
            continue;
        }
        prior += grid.edits.bytes;
        history += extra;
        operations += grid.items;
        cost.bytes = size;
        cost.strings = strings;
    }
    (keep, fits && history <= limits.max_snapshot_bytes())
}

fn property<'a>(item: &'a BatchItem<'_>, name: &'static str) -> Option<&'a str> {
    item.props.as_ref()?.get(crate::Key::wire(name))?.as_text()
}

/// Bound the frame, grid columns, rows and cell bodies emitted by add_table.
/// Empty texts also get a paragraph mark.
fn grid_bytes(item: &BatchItem<'_>) -> usize {
    let data = property(item, "data").unwrap_or_default();
    let mut size = 1024 + property(item, "name").map_or(0, attribute_bytes);
    // The writer bounds the total height. A large grid cannot have
    // the maximum number of height digits on every uniform row.
    let rows = data.split(';').count() as i64;
    let max_height = litchi_drawingml::coordinate::MAX_EMU / rows;
    let row_bytes = r#"<a:tr h=""></a:tr>"#.len() + max_height.to_string().len();
    for (row, line) in data.split(';').enumerate() {
        size += row_bytes;
        for cell in line.split(',') {
            if row == 0 {
                size += 40;
            }
            size += 100 + if cell.is_empty() { 15 } else { 0 };
            for b in cell.bytes() {
                size += match b {
                    b'&' => 5,
                    b'<' | b'>' => 4,
                    b'"' | b'\'' => 6,
                    _ => 1,
                };
            }
        }
    }
    size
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

impl Charge {
    // Every retained frame, cell edit and deferred link passes through the
    // same ledger. A media part is retained once, outside the slide XML.
    fn item(&mut self, item: &BatchItem<'_>, joined: bool, targets: usize) {
        let kind = item.kind.as_deref();
        let mut added = if kind == Some("table") {
            grid_bytes(item)
        } else if kind.is_some() {
            340
        } else {
            0
        };
        if kind != Some("table") {
            for (key, value) in item.props.as_ref().map_or(&[][..], Props::as_slice) {
                let text = value.as_text().unwrap_or_default();
                if key.as_str() == "src" {
                    self.history = self.history.saturating_add(text.len() + 1024);
                    added += 640;
                    continue;
                }
                let bytes = attribute_bytes(text);
                added += 33 + bytes;
                match key.as_str() {
                    "text" => {
                        added += text.bytes().filter(|&b| matches!(b, b'\n' | 11)).count() * 45
                    },
                    "link" => added += 400,
                    _ => {},
                }
            }
        }
        self.step(added.saturating_mul(targets), joined);
        if ordered(item) || kind == Some("group") {
            self.step(0, false);
        }
    }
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
                placeholders: 0,
                links: Vec::new(),
            });
            out.add("/", ElementKind::Slide, props(&["layout"]));
            let path = format!("/slide[{i}]");
            out.set(&path, props(&["name"]));
            for shape in 1..=shapes {
                out.add(&path, ElementKind::Shape, props(&["name", "x", "y"]));
                out.set(&format!("{path}/shape[{shape}]"), props(&["text"]));
            }
        }
        plan(&out, &slides, 0).1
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
