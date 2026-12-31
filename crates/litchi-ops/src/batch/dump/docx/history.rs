//! Whether replaying a DOCX dump keeps within the history limit.
//!
//! A step of the replay keeps the main part before and after it, so its
//! charge grows with the content that the items before it have created.
//! Bounds that are certain settle almost every document: first one that only
//! looks at the length of the properties, then one with the conditions and the
//! markup of the append code. Only where they pass the limit do the items run
//! once in the mode concerned.
use super::super::{BatchItem, trial};
use super::Selection;
use crate::batch::execute::{BatchOp, Verb, admit, continues_append, shared_appends};
use crate::batch::{BatchMode, ItemResult};
use crate::format::docx::append::{Item, cell::Cell};
use crate::transaction::SemanticLimits;
use litchi_core::selector::Predicate;
use litchi_core::{FileFormat, Position};
use litchi_docx::document::AppendSize;

/// The main part of a new document, rounded up.
const BLANK: usize = 2048;
/// A new document has a 1,547-byte main part. Keep the coarser reserve
/// above for optional layout and frame selection.
const APPEND_BLANK: usize = 1600;
/// The first run expands a self-closing paragraph to two tags.
const EMPTY: &str = "<w:p/>";
const END_TAG: usize = "<w:p></w:p>".len() - EMPTY.len();
/// The table writer gives each empty cell a one- to ten-digit twip width.
const EMPTY_CELL: usize =
    r#"<w:tc><w:tcPr><w:tcW w:w="1" w:type="dxa"/></w:tcPr><w:p/></w:tc>"#.len();
/// What the import writes to the main part beside its own text: a reference
/// from the section for every header and footer, and their declarations.
const REFERENCES: usize = 64 * 1024;

/// Space reserved per cell created by a table addition.
pub(super) const CELL_BYTES: usize = 160;

/// What an item adds to the main part, never too little. For the additions of
/// ordinary text it is about twice what the writer needs.
fn added(item: &BatchItem<'_>) -> AppendSize {
    // A style or a list grows its own part, which no step keeps.
    if outside(item) {
        return AppendSize::default();
    }
    let table = item.kind.as_deref() == Some("table");
    let (mut characters, mut equals, mut names) = (0, 0, 0_usize);
    let (mut markup, mut own): (usize, usize) = (0, if table { 1024 } else { 128 });
    let (mut rows, mut cols, mut lines) = (0, 0, 1);
    for (key, value) in item.props.iter().flat_map(|props| props.iter()) {
        let count = |n: &mut usize| *n = value.to_string().parse().unwrap_or(0);
        let text = value.as_text().unwrap_or_default();
        let signs = memchr::memchr_iter(b'=', text.as_bytes()).count();
        match key.as_str() {
            "text" => {
                // A reference, or an element between two runs of text. A
                // special hyphen starts with one of the last bytes.
                // Frame history includes long text-only runs. Count their
                // escape and control bytes in bulk, as for the token limit.
                let marks: usize = b"&<>\"'\t\n\r\x0b\x0c\xe2\xc2"
                    .iter()
                    .map(|&byte| memchr::memchr_iter(byte, text.as_bytes()).count())
                    .sum();
                characters += text.len();
                markup += marks * 64;
                equals += signs;
                // Every line of a paragraph becomes one with its properties.
                if item.kind.as_deref() == Some("paragraph") {
                    lines += memchr::memchr2_iter(b'\n', b'\r', text.as_bytes()).count();
                }
            },
            "rows" => count(&mut rows),
            "cols" => count(&mut cols),
            key => {
                own += property(key) + text.len() * 12;
                names += signs * 4;
            },
        }
    }
    let cells = rows.saturating_mul(cols).saturating_mul(CELL_BYTES);
    AppendSize::at_most(
        characters,
        equals.saturating_add(names.saturating_mul(lines)),
        markup
            .saturating_add(own.saturating_mul(lines))
            .saturating_add(cells),
    )
}

fn outside(item: &BatchItem<'_>) -> bool {
    let place = item.parent.as_deref().or(item.path.as_deref());
    place.is_some_and(|at| at.starts_with("/styles") || at.starts_with("/numbering"))
}

/// The markup of a property without what grows with its value.
fn property(key: &str) -> usize {
    // One border can become an element for every side.
    if key.contains("border") || key.contains("bdr") || key.contains("Bdr") {
        640
    } else if key.contains("w14") || key.starts_with("text") || key == "tabs" {
        // An effect nests its colours, and a tab list its stops.
        4096
    } else {
        160
    }
}

fn is(item: &BatchItem<'_>, kinds: &[&str]) -> bool {
    item.command == "add"
        && item
            .kind
            .as_deref()
            .is_some_and(|kind| kinds.contains(&kind))
}

fn body_paragraph(item: &BatchItem<'_>) -> bool {
    is(item, &["paragraph"]) && item.parent.as_deref() == Some("/body")
}

/// The charge of the import and of the setting before it: each keeps the
/// main part twice, and the import its own text beside them and in the result.
fn import(main: usize, items: usize, stories: usize) -> usize {
    items
        .saturating_mul(2)
        .saturating_mul(main)
        .saturating_add(stories.saturating_mul(2))
        .saturating_add(REFERENCES)
}

/// At least the history of a replay in either mode, without a look at the
/// writer: no step keeps more than the main part before and after it.
fn ceiling(items: &[BatchItem<'_>], ordinary: usize, stories: usize) -> usize {
    let (main, spent) = charge((BLANK, 0), &items[..ordinary]);
    spent.saturating_add(import(main, items.len() - ordinary, stories))
}

fn charge((mut main, mut spent): (usize, usize), items: &[BatchItem<'_>]) -> (usize, usize) {
    for item in items {
        let added = added(item).bytes();
        main = main.saturating_add(added);
        // See `Kind::Inserts`.
        let inserts = spent != 0 && is(item, &["paragraph", "run"]) && !body_paragraph(item);
        spent = spent.saturating_add(if inserts {
            added
        } else {
            main.saturating_mul(2)
        });
    }
    (main, spent)
}

/// A property edit and the import following it each retain a pair of
/// main parts. The import payload is outside the append groups.
pub(in crate::batch::dump) fn metadata_near(
    out: &mut super::Out,
    reserve: usize,
    position: usize,
    stories: usize,
) -> bool {
    let items = &out.items[..position];
    let imports = out.items.len() - position;
    let extra = |main| reserve.saturating_add(import(main, imports + 1, stories));
    let (main, spent) = charge((BLANK, 0), items);
    let limit = SemanticLimits::default().max_snapshot_bytes();
    if spent.saturating_add(extra(main)) <= limit {
        return false;
    }
    let (main, atomic, best, full) = costs(items, false);
    if full {
        out.docx_prefix_full = Some(BatchMode::Atomic);
    }
    atomic.max(best).saturating_add(extra(main)) > limit
}

/// Only a best-effort prefix that can still fit needs an upper bound.
/// The flag says that the items cannot fit in either mode.
fn costs(items: &[BatchItem<'_>], cheap: bool) -> (usize, usize, usize, bool) {
    let steps = measure_steps(items, if cheap { items.len() } else { 0 });
    let (main, _) = ungrouped(&steps);
    let limit = SemanticLimits::default().max_snapshot_bytes();
    let mut atomic = grouped(&steps, BatchMode::Atomic);
    let mut best = if least_best(&steps) > limit {
        0
    } else {
        grouped(&steps, BatchMode::BestEffort)
    };
    // Rows with fewer cells than their table shrink it again. Bound such
    // tables from both sides before anything is replayed.
    if !cheap && atomic > limit {
        let (least, most) = table_history(items, &steps);
        if least > limit {
            return (main, usize::MAX, 0, true);
        }
        atomic = atomic.min(most);
        best = best.min(most);
    }
    (main, atomic, best, false)
}

/// An import and the charts follow the last append. Imported blocks can
/// grow the main part, but series caches stay in separate chart parts.
/// Each reserve includes the earlier frames and their repeated snapshots.
pub(in crate::batch::dump) fn tail_near(
    items: &[BatchItem<'static>],
    reserves: &[usize],
    stories: usize,
    best_failed: bool,
) -> (usize, trial::Uncertain) {
    let imports = usize::from(
        items
            .last()
            .is_some_and(|i| i.kind.as_deref() == Some("wordStories")),
    );
    let prefix = &items[..items.len() - imports];
    let limit = SemanticLimits::default().max_snapshot_bytes();
    let (main, spent) = charge((BLANK, 0), prefix);
    let mut cost = (main, spent, spent, false);
    for pass in 0..=2 {
        let (main, atomic, best, full) = cost;
        let extra = |n: usize| {
            let imported = stories.saturating_add(imports * REFERENCES);
            import(main, imports + n, imported.saturating_mul(n + 1))
                .saturating_add(reserves[n - 1])
        };
        let n = reserves.len();
        let near = trial::Uncertain {
            atomic: atomic.saturating_add(extra(n)) > limit,
            best_effort: !best_failed && best != 0 && best.saturating_add(extra(n)) > limit,
        };
        if !near.atomic && !near.best_effort {
            return (n, near);
        }
        if full {
            return (0, false.into());
        }
        if pass == 2 {
            // Keep the charts that are proven to fit. A trial would replay
            // the whole report for optional items.
            let spent = if best_failed {
                atomic
            } else {
                atomic.max(best)
            };
            let keep = (1..n)
                .take_while(|&i| spent.saturating_add(extra(i)) <= limit)
                .count();
            return (keep, false.into());
        }
        cost = costs(prefix, pass == 0);
    }
    unreachable!()
}

/// Charge the ordinary commands once. Commit each optional table only if
/// the final story import still fits after it in both replay modes.
/// Only a table that would fit without the import can justify a retry.
pub(super) fn room_for_tables(
    out: &super::Out,
) -> impl FnMut(&[BatchItem<'_>], &mut bool) -> bool + use<> {
    let limits = SemanticLimits::default();
    let (imports, bytes) = out
        .docx_stories
        .as_ref()
        .map_or((0, 0), |s| (s.operations(), s.bytes()));
    let mut room = limits.max_operations().saturating_sub(out.items.len());
    let mut current = charge((BLANK, 0), &out.items);
    move |items, displaced| {
        let (main, spent) = charge(current, items);
        if items.len() + imports > room
            || spent.saturating_add(import(main, imports, bytes)) > limits.max_snapshot_bytes()
        {
            *displaced |= items.len() <= room
                && spent.saturating_add(import(main, 0, 0)) <= limits.max_snapshot_bytes();
            return false;
        }
        current = (main, spent);
        room -= items.len();
        true
    }
}

/// The final import needs one operation even if it has no linked parts.
pub(super) fn tables_exceed(items: &[BatchItem<'_>]) -> bool {
    let limits = SemanticLimits::default();
    let limit = limits.max_snapshot_bytes();
    items.len() >= limits.max_operations()
        || (ceiling(items, items.len(), 0) > limit && table_history(items, &steps(items)).0 > limit)
}

/// The alternative includes all tables in the import. Reserve the
/// ordinary commands, the optional document settings and the entire payload.
pub(super) fn packed_fits(out: &super::Out) -> bool {
    let Some(stories) = &out.docx_stories else {
        return false;
    };
    let limits = SemanticLimits::default();
    let imports = stories.operations();
    if out.items.len() + imports > limits.max_operations() {
        return false;
    }
    let fits = |main, spent: usize| {
        spent.saturating_add(import(main, imports, stories.bytes())) <= limits.max_snapshot_bytes()
    };
    let (main, spent) = charge((BLANK, 0), &out.items);
    if fits(main, spent) {
        return true;
    }
    // A single styled table can follow a long run of grouped paragraphs.
    // Require proof for both modes before displacing the ordinary commands.
    let steps = steps(&out.items);
    let (main, _) = ungrouped(&steps);
    fits(main, grouped(&steps, BatchMode::Atomic))
        && fits(main, grouped(&steps, BatchMode::BestEffort))
}

/// How the replay commits an item. `joins` means the best-effort buffer
/// has kept it with the preceding command. The native writer can still
/// close the run, for example when the target paragraph changes.
#[derive(Clone, Copy)]
enum Kind {
    /// A paragraph that starts an append run or joins the open one.
    Paragraph { joins: bool },
    /// A run that joins the open append run behind this paragraph.
    Run { at: Position, joins: bool },
    /// A paragraph or run from the ordinary writer or a cell run. After the
    /// first step it keeps just the bytes it inserts (`Edit::add_docx`).
    Inserts,
    /// Any other step, which keeps the main part before and after it.
    Whole,
}

struct Step {
    kind: Kind,
    /// Paragraphs it adds to the body; `None` for a text with line ends,
    /// whose lines all become paragraphs.
    paragraphs: Option<usize>,
    /// What the item adds, never too little.
    most: AppendSize,
    /// What it adds, never too much.
    least: usize,
    /// The most it can take away; `None` if it may replace text.
    takes: Option<usize>,
}

/// The most that a step of its own can take away from the main part. A new
/// table only adds, and a cell removed for a merge is still empty. A
/// setting replaces at most the element that states the same property.
fn taken(item: &BatchItem<'_>) -> Option<usize> {
    const ELEMENT: usize = 256;
    if is(item, &["table"]) {
        return Some(0);
    }
    let path = item.path.as_deref()?;
    let last = path.rsplit('/').next()?;
    if !path.starts_with("/body/tbl[") {
        return None;
    }
    if item.command == "remove" {
        return last.starts_with("tc[").then_some(ELEMENT);
    }
    let props = item.props.as_ref()?;
    let setting = |key: &str| match last.split('[').next() {
        // Every other key of a paragraph in a dump is a format.
        Some("p") => key != "text",
        Some("tbl") => key == "align",
        Some("tr") => key == "header",
        Some("tc") => {
            matches!(
                key,
                "valign" | "width" | "shd" | "fill" | "textDirection" | "snapToGrid"
            ) || key.starts_with("padding.")
        },
        _ => false,
    };
    (item.command == "set"
        && !crate::find::requested(props)
        && props.iter().all(|(key, _)| setting(key.as_str())))
    .then(|| ELEMENT * props.len())
}

/// The table writer creates a grid and an empty paragraph in every cell.
/// In a new document the default widths have at most four decimal digits.
/// Recurring single-property edits then add just their own markup.
fn table_markup(item: &BatchItem<'_>) -> Option<(usize, usize)> {
    use crate::{Key, PropValue};
    let props = item.props.as_ref()?;
    if is(item, &["table"]) && props.len() == 2 {
        let count = |key| match props.get(Key::wire(key))? {
            PropValue::Int(n) => usize::try_from(*n).ok(),
            _ => None,
        };
        let (rows, cols) = (count("rows")?, count("cols")?);
        let grid = r#"<w:gridCol w:w="9360"/>"#;
        let row = (EMPTY_CELL + 3)
            .checked_mul(cols)?
            .checked_add("<w:tr></w:tr>".len())?;
        // The default table wrapper, automatic width and six borders.
        let most = 485usize
            .checked_add(grid.len().checked_mul(cols)?)?
            .checked_add(row.checked_mul(rows)?)?;
        // The 9360-twip grid has four-digit widths through nine columns.
        // Narrower columns have at least one digit.
        let least = match cols {
            _ if item.parent.as_deref() != Some("/body") => 0,
            1..=9 => most,
            _ => most.saturating_sub(3 * cols * (rows + 1)),
        };
        return Some((least, most));
    }
    if item.command == "set" && props.len() == 1 && item.path.as_deref()?.contains("/tc[") {
        if let Some(value) = props.get(Key::wire("valign"))
            && matches!(value.as_text(), Some("center" | "top" | "bottom"))
        {
            return Some((0, r#"<w:vAlign w:val="center"/>"#.len()));
        }
        if matches!(props.get(Key::wire("snapToGrid")), Some(PropValue::Bool(_))) {
            return Some((
                0,
                r#"<w:p><w:pPr><w:snapToGrid w:val="0"/></w:pPr></w:p>"#.len() - EMPTY.len(),
            ));
        }
    }
    None
}

fn steps(items: &[BatchItem<'_>]) -> Vec<Step> {
    measure_steps(items, 0)
}

fn measure_steps(items: &[BatchItem<'_>], required: usize) -> Vec<Step> {
    let mut formatted = None;
    let replay = items.first().is_some_and(|i| i.dump_version == Some(2));
    let mut room = 0;
    items
        .iter()
        .enumerate()
        .map(|(index, item)| {
            let joins = replay && continues_append(item, &mut room);
            let mut step = Step::read(item, joins, index < required);
            // The first run can turn <w:p/> into a pair of tags unless a
            // preceding paragraph edit has already paid for the end tag.
            if is(item, &["run"])
                && item.parent.as_deref() != formatted
                && item
                    .parent
                    .as_deref()
                    .is_some_and(|path| path.contains("/tc["))
            {
                step.most = step.most.plus(AppendSize::at_most(0, 0, END_TAG));
            }
            formatted = item.path.as_deref();
            step
        })
        .collect()
}

impl Step {
    fn joins(&self) -> bool {
        matches!(
            self.kind,
            Kind::Paragraph { joins: true } | Kind::Run { joins: true, .. }
        )
    }

    /// The conditions and the markup of the append code itself: [`Item`] and
    /// [`Cell`] decide what joins a run, and the size is that of the native
    /// content they return.
    fn read(item: &BatchItem<'_>, joins: bool, required: bool) -> Self {
        let mut step = Self {
            kind: Kind::Whole,
            paragraphs: Some(0),
            most: AppendSize::default(),
            least: 0,
            takes: taken(item),
        };
        if !is(item, &["paragraph", "run"]) {
            if let Some((least, most)) = table_markup(item) {
                step.least = least;
                step.most = AppendSize::at_most(0, 0, most);
            } else {
                step.most = added(item);
            }
            return step;
        }
        step.kind = Kind::Inserts;
        if body_paragraph(item) {
            let mut texts = item.props.iter().flat_map(|props| props.iter());
            let lines = |text: &str| text.contains(['\n', '\r']);
            step.paragraphs =
                (!texts.any(|(_, value)| value.as_text().is_some_and(lines))).then_some(1);
        }
        let mut exact = None;
        if let Ok(BatchOp::Add { parent, node }) = admit(Verb::Add, item, Some(FileFormat::Docx)) {
            let last = match parent.path().steps() {
                [_, paragraph] => match paragraph.predicates() {
                    [Predicate::Index(at)] => Some(*at),
                    _ => None,
                },
                _ => None,
            };
            exact = match Item::parse(&parent, &node, true, last) {
                Some(Item::Plain(paragraph) | Item::Formatted(paragraph)) => {
                    step.kind = Kind::Paragraph { joins };
                    AppendSize::of_paragraph(&paragraph)
                },
                Some(Item::Run(run)) => {
                    if let Some(last) = last {
                        step.kind = Kind::Run { at: last, joins };
                    }
                    // A chart follows the required text. Its bounds only
                    // need the run's append eligibility and text length.
                    // Use the markup bound below without writing and
                    // parsing every run of the document a second time.
                    if required
                        && node.props().len() == 1
                        && node.props().get(crate::Key::wire("text")).is_some()
                    {
                        None
                    } else {
                        AppendSize::of_run(&run)
                    }
                },
                None => Cell::parse(&parent, &node).and_then(|run| AppendSize::of_run(&run)),
            };
        }
        if let Some(size) = exact {
            step.least = size.bytes();
            step.most = size;
            if size.bytes() == EMPTY.len() {
                step.most = size.plus(AppendSize::at_most(0, 0, END_TAG));
            }
        } else {
            // Line ends can be shorter in the file than in the command.
            let text = item.props.iter().flat_map(|props| props.iter());
            step.least = text
                .filter(|(key, _)| key.as_str() == "text")
                .filter_map(|(_, value)| value.as_text())
                .map(|text| text.len() - memchr::memchr_iter(b'\r', text.as_bytes()).count())
                .sum();
            step.most = added(item);
        }
        step
    }
}

/// At least the history of a replay that commits every item on its own.
fn ungrouped(steps: &[Step]) -> (usize, usize) {
    let (mut main, mut spent) = (BLANK, 0_usize);
    for step in steps {
        let added = step.most.bytes();
        main = main.saturating_add(added);
        // Without an open append run the ordinary writer adds a run.
        let inserts = spent != 0 && matches!(step.kind, Kind::Inserts | Kind::Run { .. });
        spent = spent.saturating_add(if inserts {
            added
        } else {
            main.saturating_mul(2)
        });
    }
    (main, spent)
}

/// Charge the main part twice at the start of each append group. Atomic
/// replay can keep a group open across list references, while best effort
/// also commits at each staging window boundary.
///
/// Such a run ends at an item that does not join it, and when it cannot prove
/// that the document stays within the limits of its publication;
/// [`AppendSize::shares_session`] excludes that for the whole document. The
/// step keeps the main part before the run and after it, so each addition
/// beyond the first costs what it adds.
fn grouped(steps: &[Step], mode: BatchMode) -> usize {
    let blank = AppendSize::at_most(0, 0, BLANK);
    let total = steps.iter().fold(blank, |sum, step| sum.plus(step.most));
    if !total.shares_session() {
        // Without a proof that native appends stay together, keep the
        // conservative per-item estimate for best effort.
        return match mode {
            BatchMode::Atomic => usize::MAX,
            BatchMode::BestEffort => ungrouped(steps).1,
        };
    }
    let (mut main, mut spent) = (APPEND_BLANK, 0_usize);
    let mut paragraphs = Some(0);
    // The paragraph that the open run appended last.
    let mut last = None;
    for step in steps {
        if mode == BatchMode::BestEffort && !step.joins() {
            last = None;
        }
        let added = step.most.bytes();
        let whole = match step.kind {
            Kind::Paragraph { .. } => last.is_none(),
            Kind::Whole => true,
            // A run with no open paragraph goes through add_docx_parsed,
            // which retains only its insertion after the first snapshot.
            Kind::Run { .. } | Kind::Inserts => spent == 0,
        };
        if whole {
            spent = spent.saturating_add(main.saturating_mul(2));
        }
        main = main.saturating_add(added);
        spent = spent.saturating_add(added);
        let position = paragraphs;
        paragraphs = position.and_then(|n: usize| Some(n + step.paragraphs?));
        last = match step.kind {
            // Without the number, no later run counts as joining.
            Kind::Paragraph { .. } => Some(Position::new(position.unwrap_or(usize::MAX))),
            Kind::Run { at, .. } if last == Some(at) => last,
            _ => None,
        };
    }
    spent
}

/// Only independent steps necessarily keep all the text before them twice.
/// A paragraph eligible for grouping can share an earlier snapshot.
fn least_best(steps: &[Step]) -> usize {
    let (mut main, mut spent) = (0_usize, 0_usize);
    let mut open = false;
    for step in steps {
        let before = main;
        if main != 0
            && matches!(step.kind, Kind::Whole)
            && step.least == 0
            && step.most.bytes() != 0
        {
            // A later edit may replace earlier text. Use only the known
            // additions before it when proving that a prefix cannot fit.
            let Some(takes) = step.takes else { break };
            main = main.saturating_sub(takes);
        }
        main += step.least;
        // A buffer boundary definitely ends the preceding group.
        // A run at an unknown position may leave the group open.
        open &= step.joins();
        let whole = matches!(step.kind, Kind::Whole)
            || (matches!(step.kind, Kind::Paragraph { .. }) && !open);
        open |= matches!(step.kind, Kind::Paragraph { .. });
        if whole && step.most.bytes() != 0 {
            spent = spent.saturating_add(before + main);
        }
    }
    spent
}

/// Bounds for either mode on a plain sequence of tables and paragraphs.
/// The ordinary estimate allows every removal to grow the document. Here
/// we know the writer created every spare cell with a width and a blank
/// paragraph. A short row removes those bytes from all later snapshots.
fn table_history(items: &[BatchItem<'_>], steps: &[Step]) -> (usize, usize) {
    let (mut small, mut large) = (0_usize, APPEND_BLANK);
    let (mut least, mut most) = (0_usize, 0_usize);
    let mut table = false;
    // Whether the cells of the current table still have their blank
    // self-closing paragraphs.
    let mut plain = false;
    let mut previous = None;
    for (item, step) in items.iter().zip(steps) {
        let before = (small, large);
        let added = step.most.bytes();
        let separate = match step.kind {
            Kind::Whole if step.least != 0 && is(item, &["table"]) => {
                (table, plain) = (true, true);
                small += step.least;
                large += added;
                true
            },
            Kind::Whole if table && item.command == "remove" && step.takes.is_some() => {
                small = small.saturating_sub(EMPTY_CELL + 9);
                large = large.saturating_sub(EMPTY_CELL);
                true
            },
            Kind::Inserts | Kind::Run { .. } if most != 0 => {
                // The dump visits each cell once, with all its runs in
                // order. The first opens the self-closing paragraph.
                let parent = item.parent.as_deref();
                let first = plain
                    && is(item, &["run"])
                    && parent != previous
                    && parent.is_some_and(|p| p.contains("/tc[") && p.ends_with("]/p[1]"));
                small += step.least + usize::from(first) * END_TAG;
                previous = parent;
                // An insertion retains just the new bytes.
                large += added;
                most = most.saturating_add(added);
                continue;
            },
            // A cell or paragraph format replaces at most the same format.
            Kind::Whole if item.command == "set" && step.takes.is_some() => {
                plain = false;
                small = small.saturating_sub(step.takes.unwrap_or(0));
                large += added;
                false
            },
            Kind::Paragraph { .. } => {
                // Only the first paragraph after a table necessarily
                // starts its own group. Charge them all for the ceiling.
                small += step.least;
                large += added;
                std::mem::take(&mut table)
            },
            _ if small == 0 && (outside(item) || item.dump_version.is_some()) => false,
            // The language and the document properties follow the tables.
            _ if item.command == "set"
                && (item.path.as_deref() == Some("/metadata")
                    || item.path.as_deref() == Some("/")
                        && item.props.as_ref().is_some_and(|p| {
                            p.len() == 1 && p.get(crate::Key::wire("locale")).is_some()
                        })) =>
            {
                large += added;
                false
            },
            // An unknown edit cannot undo the charge of the prefix.
            _ => return (least, usize::MAX),
        };
        previous = None;
        if separate {
            least = least.saturating_add(before.0 + small);
        }
        most = most.saturating_add(before.1 + large);
    }
    if least == 0 {
        return (0, usize::MAX);
    }
    (least, most)
}

/// Decide each mode separately. Only an uncertain mode needs a trial. In
/// particular, if the required prefix already exceeds the best-effort
/// limit, the import cannot affect that result.
pub(super) fn fits(
    out: &mut super::Out,
    ordinary: usize,
    stories: usize,
    selection: Selection,
) -> bool {
    fits_with_optional(out, ordinary, stories, selection, out.items.len() - 1)
}

/// Only the named command may be dropped. A language edit, for example,
/// can sit immediately before an already admitted story import.
pub(super) fn fits_with_optional(
    out: &mut super::Out,
    ordinary: usize,
    stories: usize,
    selection: Selection,
    optional: usize,
) -> bool {
    let items = &mut out.items;
    let limit = SemanticLimits::default().max_snapshot_bytes();
    if ceiling(items, ordinary, stories) <= limit {
        return true;
    }
    let steps = steps(&items[..ordinary]);
    let (main, _) = ungrouped(&steps);
    let together = grouped(&steps, BatchMode::Atomic);
    let best = grouped(&steps, BatchMode::BestEffort);
    let count = items.len();
    let extra = import(main, count - ordinary, stories);
    let atomic = together.saturating_add(extra) > limit;
    let near = trial::Uncertain {
        atomic,
        best_effort: best.saturating_add(extra) > limit
            && least_best(&steps) <= limit
            // Reuse an atomic trial only for identical publication steps.
            && !(atomic && shared_appends(&items[..ordinary])),
    };
    if !near.atomic && !near.best_effort {
        return true;
    }
    // After an atomic refusal a mixed import would need another trial
    // for the original anchors at different positions. Spend that trial
    // on the anchors alone. An independent import also yields if even
    // its prefix would need a separate atomic trial. A best-effort
    // refusal in the prefix doesn't disqualify the import.
    if near.atomic
        && selection != Selection::Anchors
        && (selection == Selection::All || trial::far(together, limit))
    {
        return false;
    }
    if near.atomic {
        let (least, most) = table_history(items, &steps);
        if least > limit {
            out.docx_prefix_full = Some(BatchMode::Atomic);
            return selection == Selection::Anchors;
        }
        if most.saturating_add(extra) <= limit {
            return true;
        }
    }
    if selection == Selection::Anchors {
        return (!near.atomic || replays(out, ordinary, BatchMode::Atomic))
            && (!near.best_effort || replays(out, ordinary, BatchMode::BestEffort));
    }
    let mut ranks = vec![0; count];
    ranks[optional] = 1;
    trial::settle(
        FileFormat::Docx,
        items,
        &mut ranks,
        near,
        &|items, replay| {
            // The ordinary prefix is required. Only the trailing
            // settings and import need the additional history bound.
            let len = items.count();
            let spent = if len < ordinary {
                grouped(&steps[..len], replay.mode)
            } else {
                match replay.mode {
                    BatchMode::Atomic => together,
                    BatchMode::BestEffort => best,
                }
            };
            if !replay.stopped && (len == count || (optional + 1 < count && len > ordinary)) {
                spent.saturating_add(extra)
            } else if len > ordinary {
                spent.saturating_add(import(main, len - ordinary, 0))
            } else {
                spent
            }
        },
        &mut |_, _, _| {},
    );
    items.len() == count
}

/// Run the items as the replay does and see whether the import succeeds.
fn replays(out: &mut super::Out, ordinary: usize, mode: BatchMode) -> bool {
    let Ok(blank) = crate::create(FileFormat::Docx) else {
        return false;
    };
    #[cfg(test)]
    trial::REPLAYS.set(trial::REPLAYS.get() + 1);
    match blank.batch(&out.items, mode) {
        Ok(commit) => {
            let failed = |result: &ItemResult| matches!(result, ItemResult::Failed(_));
            let (before, import) = commit.value().split_at(ordinary);
            !import.iter().any(failed) || before.iter().any(failed)
        },
        Err(error) => {
            let prefix = error.item().is_some_and(|item| item < ordinary);
            // A later metadata set cannot change the failed prefix.
            if prefix && mode == BatchMode::Atomic && error.code() == crate::Code::LimitExceeded {
                out.docx_prefix_full = Some(BatchMode::Atomic);
            }
            prefix
        },
    }
}

#[cfg(test)]
mod tests;

/// Assess a complete framed candidate, including all previously selected
/// imports. A frame is part of a required paragraph add, so a failed trial
/// gives up only the frame properties, never the paragraph itself.
pub(super) fn frames_fit(items: &[BatchItem<'static>], ordinary: usize, stories: usize) -> bool {
    let limits = SemanticLimits::default();
    if items.len() > limits.max_operations() {
        return false;
    }
    let limit = limits.max_snapshot_bytes();
    if ceiling(items, ordinary, stories) <= limit {
        return true;
    }
    let steps = steps(&items[..ordinary]);
    let (main, alone) = ungrouped(&steps);
    // Keep the existing cutoff for optional frames even when the body
    // qualifies for grouped replay. It applies before choosing a trial.
    if trial::far(alone, limit) {
        return false;
    }
    let extra = import(main, items.len() - ordinary, stories);
    let together = grouped(&steps, BatchMode::Atomic);
    let best = grouped(&steps, BatchMode::BestEffort);
    if together.saturating_add(extra) <= limit && best.saturating_add(extra) <= limit {
        return true;
    }
    if least_best(&steps) > limit {
        return false;
    }
    crate::create(FileFormat::Docx).is_ok_and(|blank| {
        (best.saturating_add(extra) <= limit || trial::passes(&blank, items, BatchMode::BestEffort))
            && (together.saturating_add(extra) <= limit
                || trial::passes(&blank, items, BatchMode::Atomic))
    })
}
