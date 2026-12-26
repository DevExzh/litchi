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
    pub(super) links: Vec<BatchItem<'static>>,
}

/// The non-table replay is the baseline. At each grid remember the slide
/// bytes already written and how many later edits must retain that grid.
/// The two passes never run the batch or rescan previous tables.
#[derive(Default)]
struct Charge {
    bytes: usize,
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
pub(super) fn select(out: &Out, slides: &[Slide], effects: usize) -> Vec<bool> {
    let mut charges = Vec::with_capacity(slides.len());
    let mut grids = Vec::new();
    let mut history = 0usize;
    let mut operations = out.items.len() + effects;
    for (i, slide) in slides.iter().enumerate() {
        let end = slides.get(i + 1).map_or(out.items.len(), |s| s.first);
        let mut cost = Charge {
            bytes: SLIDE,
            ..Charge::default()
        };
        let mut previous_link = None;
        let mut grid_end = 0;
        let mut adding = false;
        let mut run_end = 0;
        let mut separate = false;
        for (index, item) in out.items.iter().enumerate().take(end).skip(slide.first + 1) {
            if index < grid_end {
                continue;
            }
            if item.kind.as_deref() == Some("table") {
                // The grid, its description, row and text edits, and merges
                // form one replay unit. Never keep a set without its add.
                let mut edits = Charge::default();
                edits.step(grid_bytes(item), false);
                if item
                    .props
                    .as_ref()
                    .is_some_and(|p| p.get(crate::Key::wire("zorder")).is_some())
                {
                    edits.step(0, false);
                }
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
                    let scale = if property(next, "alt").is_some() {
                        6
                    } else {
                        1
                    };
                    edits.step(
                        growth(next) * scale,
                        cell.is_some() && cell == previous_cell,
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
            let link = property(item, "link");
            let shape = item.kind.as_deref() == Some("shape");
            // A click action declines the direct splice, including any
            // plain boxes buffered before it in the same run.
            if shape && index >= run_end {
                run_end = index;
                separate = false;
                while run_end < end && out.items[run_end].kind.as_deref() == Some("shape") {
                    separate |= property(&out.items[run_end], "link").is_some();
                    run_end += 1;
                }
            }
            let join = shape && !separate;
            let mut bytes = growth(item);
            if shape {
                // A new drawing, text body, and (for links) two click actions.
                bytes += 160;
            }
            if let Some(url) = link {
                bytes += 220;
                if previous_link != link {
                    bytes += 192 + url.len() * 5;
                    previous_link = link;
                }
            }
            cost.step(bytes, adding && join);
            adding = join;
        }
        for item in &slide.links {
            cost.step(growth(item), false);
        }
        if slide.effects != 0 {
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
            || size > litchi_pptx::media_parts::Limits::DEFAULT.max_string_bytes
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
    }
    keep
}

fn property<'a>(item: &'a BatchItem<'_>, name: &'static str) -> Option<&'a str> {
    item.props.as_ref()?.get(crate::Key::wire(name))?.as_text()
}

/// Bound the frame, grid columns, rows and cell bodies emitted by add_table.
/// Empty texts also get a paragraph mark.
fn grid_bytes(item: &BatchItem<'_>) -> usize {
    let data = property(item, "data").unwrap_or_default();
    let mut size = 1024 + property(item, "name").map_or(0, |name| 6 * name.len());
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

/// Whether the replay retains both the items and the animations.
pub(super) fn fits(out: &Out, slides: &[Slide]) -> bool {
    let mut bytes = 0usize;
    for (i, slide) in slides.iter().enumerate() {
        let end = slides.get(i + 1).map_or(out.items.len(), |s| s.first);
        // The first item adds the slide.
        let items = &out.items[slide.first + 1..end];
        let mut drawing = false;
        let mut table = false;
        let mut size = SLIDE;
        let mut steps = 0usize;
        let mut adding = false;
        let mut cells = None;
        for item in items.iter().chain(&slide.links) {
            let growth = growth(item);
            size = size.saturating_add(growth);
            table |= item.kind.as_deref() == Some("table");
            drawing |= matches!(
                item.kind.as_deref(),
                Some("table" | "picture" | "connector" | "group")
            );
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
            let add = item.kind.as_deref() == Some("shape") && property(item, "link").is_none();
            let cell = cell_edit(item);
            steps = steps.saturating_add(if add && adding || cell.is_some() && cell == cells {
                growth
            } else if table {
                // The newly inserted markup occurs only in the postimage.
                size.saturating_mul(2).saturating_sub(growth)
            } else {
                size.saturating_mul(2)
            });
            adding = add;
            cells = cell;
        }
        // Table selection already charged the markup of the retained
        // grids. The source may contain much larger grids we skipped.
        let last = if table || !slide.links.is_empty() {
            size
        } else {
            size.max(slide.content)
        };
        if drawing && size > litchi_pptx::media_parts::Limits::DEFAULT.max_string_bytes {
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
    if item.kind.as_deref() == Some("table") {
        return grid_bytes(item);
    }
    let props = item.props.as_ref().map_or(&[][..], Props::as_slice);
    let mut bytes = if item.kind.is_some() { 180 } else { 0 };
    for (key, value) in props {
        if key.as_str() == "src" {
            bytes += 600;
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
