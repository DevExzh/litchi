//! Worksheet settings that cannot be sent on sheet creation.
use super::{BatchItem, ElementKind, Node, Out, Props, trial};
use crate::{Key, transaction::SemanticLimits};

mod blocks;
mod core;
mod filter;
mod omitted;
mod order;
mod plan;
mod rows;

use omitted::Omissions;
use omitted::{fallback, place};
pub(super) use rows::Rows;
use rows::{extent, row_sheet};

pub(super) fn cached_type(content: &mut Props<'static>, kind: Option<&str>, text: &str) {
    let ty = match kind {
        Some("Date") => "date",
        Some("Error")
            if matches!(
                text,
                "#NULL!"
                    | "#DIV/0!"
                    | "#VALUE!"
                    | "#REF!"
                    | "#NAME?"
                    | "#NUM!"
                    | "#N/A"
                    | "#GETTING_DATA"
            ) =>
        {
            "error"
        },
        _ => return,
    };
    content.push(Key::wire("type"), ty);
}

#[derive(Default)]
pub(super) struct Drawings {
    items: Vec<(usize, ElementKind, Props<'static>)>,
    media: std::collections::HashSet<String>,
    bytes: usize,
}

impl Drawings {
    pub(super) fn collect(
        &mut self,
        node: &crate::format::xlsx::Node<'_>,
        index: usize,
        images: bool,
    ) -> (bool, bool) {
        let (mut image, mut shape) = (false, false);
        let (mut pictures, mut drawings) = node
            .dump_objects(&mut self.media, &mut self.bytes, &mut |kind, props| {
                if self.items.len() < SemanticLimits::default().max_operations() {
                    self.items.push((index, kind, props));
                } else if kind == ElementKind::Picture {
                    image = true;
                } else {
                    shape = true;
                }
            })
            .unwrap_or((images, !images));
        pictures |= image;
        drawings |= shape;
        (pictures, drawings)
    }
}

// The print area and print titles are sheet-local built-ins. Worksheet
// settings own their definitions and must precede aliases of those names.
fn print_name(props: &Props<'_>) -> Option<bool> {
    if props.get(Key::wire("printArea")).is_some() {
        Some(true)
    } else if props.get(Key::wire("printTitleRows")).is_some()
        || props.get(Key::wire("printTitleCols")).is_some()
    {
        Some(false)
    } else {
        None
    }
}

// A span of columns needs no path and property list before the whole dump
// is known.
struct Band {
    sheet: usize,
    first: litchi_sheet::Column,
    last: litchi_sheet::Column,
    width: Option<litchi_xlsx::Width>,
    level: u8,
    hidden: bool,
    collapsed: bool,
}

impl Band {
    #[cold]
    fn command(self) -> BatchItem<'static> {
        let mut props = Props::with_capacity(1);
        if let Some(w) = self.width {
            props.push(Key::wire("width"), w.get());
        }
        if self.hidden {
            props.push(Key::wire("hidden"), true);
        }
        if self.level > 0 {
            props.push(Key::wire("outlineLevel"), i64::from(self.level));
        }
        if self.collapsed {
            props.push(Key::wire("collapsed"), true);
        }
        let (index, first, last) = (self.sheet, self.first.a1(), self.last.a1());
        let mut item = BatchItem::new("set");
        item.path = Some(
            if first == last {
                format!("/sheet[{index}]/col[{first}]")
            } else {
                format!("/sheet[{index}]/{first}:{last}")
            }
            .into(),
        );
        item.props = Some(props);
        item
    }
}

/// What an optional item is, for its importance and the warning about it.
struct Label {
    sheet: usize,
    what: &'static str,
    /// The defined name an item declares.
    name: Option<usize>,
}

struct Pending {
    index: usize,
    what: &'static str,
    kind: Option<ElementKind>,
    props: Props<'static>,
    name: Option<usize>,
}

#[derive(Default)]
pub(super) struct Sheets {
    freeze: Option<litchi_sheet::Cell>,
    protect: Vec<usize>,
    items: Vec<Pending>,
    columns: Vec<Band>,
    skipped: Omissions,
    /// Defined names that a new workbook cannot take.
    unnamed: Vec<usize>,
    /// Whether the panes and breaks of the current sheet were read.
    panes: bool,
    breaks: bool,
    warnings: Vec<super::Error>,
}

impl Sheets {
    #[inline(never)]
    fn push(
        &mut self,
        index: usize,
        what: &'static str,
        kind: Option<ElementKind>,
        props: Props<'static>,
    ) {
        if props.is_empty() {
            return;
        }
        self.items.push(Pending {
            index,
            what,
            kind,
            props,
            name: None,
        });
    }

    fn set(&mut self, index: usize, what: &'static str, props: Props<'static>) {
        self.push(index, what, None, props);
    }

    pub(super) fn omit_link(&mut self, index: usize, path: &str) {
        self.skipped
            .count(index, "hyperlinks with unsupported schemes", 1, &|| {
                path.to_owned()
            });
    }

    #[inline(never)]
    pub(super) fn grid(
        &mut self,
        child: &Node<'_>,
        index: usize,
        out: &mut Out,
        bars: &mut super::data_bars::Bars,
    ) {
        let Some(node) = child.as_xlsx() else { return };
        let content = node.dump_content_kinds();
        bars.collect(
            node,
            out.xlsx_core,
            index,
            content.as_ref().is_some_and(|c| c.conditional_formatting),
        );
        if let Some(content) = content {
            super::omissions::xlsx(out, &format!("/sheet[{index}]"), &content);
            // The readers refuse some collections that the sheet can hold.
            if content.panes && !self.panes {
                self.skipped.note(index, "panes");
            }
            if content.breaks && !self.breaks {
                self.skipped.note(index, "page breaks");
                // One reader serves both.
                if content.page {
                    self.skipped.note(index, "page setup");
                }
            }
        }
        if node.dump_omits_defaults() {
            self.skipped.note(index, "worksheet defaults");
        }
        let mut other = Vec::new();
        if node
            .dump_validations(out.xlsx_core, &mut |kind| other.push(kind), &mut |p| {
                self.add(index, "data validations", ElementKind::DataValidation, p)
            })
            .is_none()
        {
            self.skipped.note(index, "data validations");
        }
        for kind in other {
            self.skipped.note(index, kind);
        }
        match node.dump_comments() {
            Ok(notes) => {
                // Each note is an edit that keeps the notes before it twice.
                // Beyond the history limit they cannot replay, so do not
                // even prepare them.
                let limit = SemanticLimits::default().max_snapshot_bytes();
                let (mut text, mut history) = (0_usize, 0_usize);
                for note in notes {
                    let at = || format!("/sheet[{index}]/{}", note.cell_ref);
                    text += note.text.len();
                    history = history.saturating_add(2 * text);
                    if history > limit {
                        self.skipped.count(index, "notes", 1, &at);
                        continue;
                    }
                    self.skipped
                        .count(index, "note formatting and placement", 1, &at);
                    let props = node.dump_note(note);
                    self.add(index, "notes", ElementKind::Comment, props);
                }
            },
            Err(_) => self.skipped.note(index, "notes"),
        }
        let Some((cols, merges)) = node.dump_grid() else {
            return;
        };
        let mut cols = cols.peekable();
        while let Some(col) = cols.next() {
            if col.has_style() || col.best_fit() || col.phonetic() {
                self.skipped
                    .count(index, "column styles, best fit or phonetics", 1, &|| {
                        format!("/sheet[{index}]/col[{}]", col.index().a1())
                    });
            }
            let first = col.index();
            let mut last = first;
            let same = |next: &litchi_xlsx::Column<'_>| {
                next.has_style() == col.has_style()
                    && next.best_fit() == col.best_fit()
                    && next.phonetic() == col.phonetic()
                    && next.width() == col.width()
                    && next.hidden() == col.hidden()
                    && next.outline() == col.outline()
                    && next.collapsed() == col.collapsed()
            };
            while let Some(next) = cols.next_if(|c| c.index().get() == last.get() + 1 && same(c)) {
                last = next.index();
            }
            if col.width().is_none()
                && !col.hidden()
                && !col.collapsed()
                && col.outline().get() == 0
            {
                continue;
            }
            self.columns.push(Band {
                sheet: index,
                first,
                last,
                width: col.width(),
                level: col.outline().get(),
                hidden: col.hidden(),
                collapsed: col.collapsed(),
            });
        }
        let mut refs = String::new();
        for (number, area) in merges.enumerate() {
            if number >= SemanticLimits::default().max_expanded_targets()
                || (area.rows() == 1 && area.columns() == 1)
                || !node.dump_merge_allowed(area)
            {
                self.skipped.count(index, "merged ranges", 1, &|| {
                    format!("/sheet[{index}]/{}", area.a1())
                });
                continue;
            }
            if !refs.is_empty() {
                refs.push(',');
            }
            refs.push_str(&area.a1());
        }
        if !refs.is_empty() {
            self.set(
                index,
                "merged ranges",
                Props::new().with(Key::wire("merge"), refs),
            );
        }
    }
}

impl Sheets {
    #[inline(never)]
    pub(super) fn layout(
        &mut self,
        child: &Node<'_>,
        index: usize,
        view: &crate::node::Format<'_>,
    ) {
        let Some(node) = child.as_xlsx() else { return };
        // topLeftCell follows scrolling. Only the splits count frozen
        // rows and columns, even when the origin is absent or far away.
        self.freeze = None;
        self.panes = false;
        self.breaks = false;
        if let Some(filter) = view.xlsx_filter().filter(|f| !f.columns().is_empty()) {
            let mut skipped = false;
            let props = filter::criteria(filter, &mut skipped);
            self.add(index, "filter criteria", ElementKind::AutoFilter, props);
            if skipped {
                self.skipped.note(index, "filter criteria");
            }
        }
        if view.xlsx_verifier() {
            self.skipped.note(index, "protection password verifier");
        }
        if let Some(pane) = view.xlsx_pane() {
            self.panes = true;
            let x = pane.horizontal.unwrap_or_default().get();
            let y = pane.vertical.unwrap_or_default().get();
            if !matches!(pane.state, litchi_sheet::view::State::Split)
                && x.fract() == 0.0
                && y.fract() == 0.0
                && (x > 0.0 || y > 0.0)
            {
                self.freeze = litchi_sheet::Cell::at(y as u32, x as u32).ok();
            }
            if self.freeze != Some(pane.top_left) {
                self.skipped.note(index, "pane split or scroll position");
            }
        }
        match node.dump_layout() {
            Ok(props) => self.set(index, "view or margins", props),
            Err(_) => self.skipped.note(index, "view or margins"),
        }
        let Some(breaks) = view.xlsx_breaks() else {
            return;
        };
        self.breaks = breaks.horizontal().is_some() || breaks.vertical().is_some();
        for (items, kind, key) in [
            (breaks.horizontal(), ElementKind::RowBreak, "row"),
            (breaks.vertical(), ElementKind::ColBreak, "col"),
        ] {
            let Some(items) = items else { continue };
            // The editor keys a break by position, including partial breaks.
            let mut seen = std::collections::HashSet::new();
            let mut warned = false;
            for (i, b) in items.breaks().iter().enumerate() {
                if b.id() == 0 || b.is_pivot() || !seen.insert(b.id()) {
                    if !warned {
                        self.warnings.push(super::Error::new(super::Code::UnsupportedProperty,
                            format!("dump skipped unsupported or repeated page breaks starting at /sheet[{index}]/{}[{}]",kind.as_str(),i+1)));
                        warned = true;
                    }
                    continue;
                }
                let props = Props::new()
                    .with(Key::wire(key), i64::from(b.id()))
                    .with(Key::wire("min"), i64::from(b.minimum()))
                    .with(Key::wire("max"), i64::from(b.maximum()))
                    .with(Key::wire("manual"), b.is_manual());
                self.add(index, "page breaks", kind, props);
            }
        }
    }

    fn add(&mut self, index: usize, what: &'static str, kind: ElementKind, props: Props<'static>) {
        self.push(index, what, Some(kind), props);
    }

    #[cold]
    pub(super) fn names(&mut self, out: &mut Out, node: &crate::format::xlsx::Node<'_>) {
        let mut managed = std::collections::HashMap::new();
        for item in &self.items {
            if let Some(area) = print_name(&item.props) {
                managed.insert((item.index, area), None);
            }
        }
        let items = &mut self.items;
        self.unnamed = node.dump_names(
            out.xlsx_core,
            &mut out.warnings,
            &mut managed,
            &mut |index, name, props| {
                items.push(Pending {
                    index,
                    what: NAMES,
                    kind: Some(ElementKind::NamedRange),
                    props,
                    name: Some(name),
                });
            },
        );
        // The worksheet is the sole writer of print names. Give each
        // setting the same dependency rank as the name it restores.
        for item in items {
            if !out.xlsx_core
                && let Some(area) = print_name(&item.props)
            {
                item.name = managed.get(&(item.index, area)).copied().flatten();
            }
        }
    }

    #[cold]
    pub(super) fn titles(&mut self, node: &crate::format::xlsx::Node<'_>) {
        for (index, value) in node.dump_titles() {
            let Some(layout) = value else {
                self.skipped.note(index, "print titles");
                continue;
            };
            let mut props = Props::new();
            if let Some((a, b)) = layout.title_rows {
                props.push(
                    Key::wire("printTitleRows"),
                    format!("{}:{}", a.get() + 1, b.get() + 1),
                );
            }
            if let Some((a, b)) = layout.title_columns {
                props.push(
                    Key::wire("printTitleCols"),
                    format!("{}:{}", a.a1(), b.a1()),
                );
            }
            self.set(index, TITLES, props);
        }
    }

    #[inline(never)]
    pub(super) fn split(
        &mut self,
        index: usize,
        all: Props<'static>,
        hidden: &mut Vec<(usize, Props<'static>)>,
    ) -> Props<'static> {
        let mut create = Props::new();
        let mut settings = Props::new();
        let mut print = Props::new();
        for (k, v) in all {
            match k.as_str() {
                "name" | "tabColor" | "autoFilter" => create.push(k, v),
                "visibility" => hidden.push((index, Props::new().with(k, v))),
                "header" | "footer"
                    if !v
                        .as_text()
                        .is_some_and(litchi_sheet::print::Settings::valid_text) =>
                {
                    self.skipped.note(index, "header or footer");
                },
                "orientation" | "header" | "footer" => print.push(k, v),
                "freeze" => {
                    if let Some(at) = self.freeze.take() {
                        settings.push(k, at.a1());
                    }
                },
                "protect" => self.protect.push(index),
                "printArea"
                    if !v.as_text().is_some_and(|s| {
                        s.split(',').all(|r| litchi_sheet::Rect::from_a1(r).is_ok())
                    }) =>
                {
                    self.skipped.note(index, "print area");
                },
                _ => settings.push(k, v),
            };
        }
        let what = if print_name(&settings).is_some() {
            AREA
        } else {
            "view settings or print area"
        };
        self.set(index, what, settings);
        self.set(index, "print settings", print);
        create
    }

    /// Leave out the merged ranges that the added pivots make themselves.
    #[cold]
    fn omit_pivot_merges(&mut self, pivots: &[(usize, litchi_xlsx::Rect)]) {
        self.items.retain_mut(|item| {
            let Some(list) = item.props.get(Key::wire("merge")) else {
                return true;
            };
            let areas = list.as_text().unwrap_or_default().split(',');
            let rest: Vec<_> = areas
                .filter(|area| {
                    let area = litchi_xlsx::Rect::from_a1(area);
                    !area.is_ok_and(|area| {
                        let mut pivots = pivots.iter();
                        pivots
                            .any(|(sheet, all)| *sheet == item.index && all.contains(area.start()))
                    })
                })
                .collect();
            let rest = rest.join(",");
            let keep = !rest.is_empty();
            item.props = Props::new().with(Key::wire("merge"), rest);
            keep
        });
    }

    /// Add the optional commands to those of the grid, in the order that a
    /// replay needs, as far as it takes them. `pivots` are the areas of the
    /// pivots that `out` adds.
    #[inline(never)]
    pub(super) fn finish(
        mut self,
        out: &mut Out,
        book: &crate::format::xlsx::Node<'_>,
        pivots: &[(usize, litchi_xlsx::Rect)],
        tables: super::xlsx_tables::Tables,
        bars: super::data_bars::Bars,
        project: &dyn Fn() -> Option<Out>,
    ) {
        if !pivots.is_empty() {
            self.omit_pivot_merges(pivots);
        }
        for (index, kind, props) in out.xlsx_drawings.items.drain(..) {
            self.add(
                index,
                if kind == ElementKind::Picture {
                    "pictures"
                } else {
                    "shapes"
                },
                kind,
                props,
            );
        }
        out.warnings.append(&mut self.warnings);
        for index in std::mem::take(&mut self.protect) {
            let props = Props::new().with(Key::wire("protect"), true);
            self.set(index, PROTECTION, props);
        }
        let extra = bars.len() + tables.len() + self.items.len() + self.columns.len();
        if extra + out.items.len() > SemanticLimits::default().max_operations() {
            crate::format::xlsx::write::dump::remove_default_rename(&mut out.items, 1);
        }
        let mut styles = Vec::new();
        let grid = if out.xlsx_core {
            None
        } else {
            blocks::prepare(out, extra, &mut styles)
        };
        let mut labels = Vec::new();
        self.make_room(out, &mut labels);
        let required = out.items.len();
        out.items.reserve_exact(extra + styles.len());
        for band in std::mem::take(&mut self.columns) {
            labels.push(Label {
                sheet: band.sheet,
                what: COLUMNS,
                name: None,
            });
            out.items.push(band.command());
        }
        for style in styles {
            labels.push(Label {
                sheet: style.path.as_deref().and_then(sheet_number).unwrap_or(0),
                what: FORMATTING,
                name: None,
            });
            out.items.push(style);
        }
        tables.emit(out, &mut |sheet| {
            labels.push(Label {
                sheet,
                what: TABLES,
                name: None,
            })
        });
        for pending in std::mem::take(&mut self.items) {
            let sheet = pending.index;
            labels.push(Label {
                sheet,
                what: pending.what,
                name: pending.name,
            });
            match pending.kind {
                Some(ElementKind::NamedRange) => {
                    out.add("/", ElementKind::NamedRange, pending.props);
                },
                Some(kind) => out.add(&format!("/sheet[{sheet}]"), kind, pending.props),
                None => out.set(&format!("/sheet[{sheet}]"), pending.props),
            }
        }
        bars.emit(
            out,
            &mut |sheet| self.skipped.note(sheet, RULES),
            &mut |sheet, what| {
                labels.push(Label {
                    sheet,
                    what,
                    name: None,
                })
            },
        );
        // Rows that main content needs the room of come first in `labels`.
        let rows = labels.len() - (out.items.len() - required);
        if out.xlsx_core {
            core::project(&mut self, out, book, required, rows, &labels);
            self.skipped.emit(out);
            return;
        }
        let crowded = out.items.len() > SemanticLimits::default().max_operations();
        let dependencies = labels.iter().any(|l| l.name.is_some() || l.what == TABLES);
        let check_uses =
            dependencies && (crowded || grid.is_some() || order::near_limit(&out.items, false));
        let mut referenced_tables = std::collections::HashSet::new();
        let used = if check_uses {
            let collect = labels.iter().any(|l| l.what == TABLES);
            book.dump_name_uses(false, &out.items, collect.then_some(&mut referenced_tables))
        } else {
            Vec::new()
        };
        let (tags, moved) = order::arrange(&mut out.items, required, rows, &labels, &used, false);
        // An unchanged grid has already passed the grid check. Measure
        // any new or reordered sequence in its actual replay order.
        let changed = !labels.is_empty() || moved;
        let near = grid.is_some() || changed && order::near_limit(&out.items, false);
        if near || crowded {
            let used = if dependencies && !check_uses {
                book.dump_name_uses(false, &out.items, Some(&mut referenced_tables))
            } else {
                used
            };
            if !crowded && trial::accepts(out.format, &out.items) {
                self.skipped.emit(out);
                book.dump_name_gaps(&out.items, &self.unnamed, &mut out.warnings);
                return;
            }
            if let Some(core) = project()
                && trial::accepts(out.format, &core.items)
            {
                core::extend(&mut self, out, core, &labels, &tags, &used);
                self.skipped.emit(out);
                book.dump_name_gaps(&out.items, &self.unnamed, &mut out.warnings);
                return;
            }
            let (ranks, by_rank) = rank(
                &out.items,
                tags,
                &mut labels,
                &used,
                &referenced_tables,
                grid,
            );
            plan::Plan {
                labels: &labels,
                by_rank: &by_rank,
                sheets: &mut self,
            }
            .reduce(out, ranks);
        }
        self.skipped.emit(out);
        book.dump_name_gaps(&out.items, &self.unnamed, &mut out.warnings);
    }

    /// Observe the item limit for the commands that the grid needs. Row
    /// commands become optional if every single row would not fit as one.
    fn make_room(&mut self, out: &mut Out, labels: &mut Vec<Label>) {
        let limit = SemanticLimits::default().max_operations();
        let rows = |item: &BatchItem<'_>| item.path.as_deref().and_then(row_sheet);
        let expanded: usize = out
            .items
            .iter()
            .map(|i| {
                if i.kind.as_deref() == Some("cells") {
                    blocks::count(i)
                } else {
                    extent(i)
                }
            })
            .sum();
        if expanded > limit {
            rows::trim(&mut out.items, &mut self.skipped);
            labels.extend(out.items.iter().filter_map(rows).map(|sheet| Label {
                sheet,
                what: ROWS,
                name: None,
            }));
        }
        let required = out.items.len() - labels.len();
        if required > limit {
            let mut keep = limit;
            let skipped = &mut self.skipped;
            out.items.retain(|item| {
                if !labels.is_empty() && rows(item).is_some() {
                    return true;
                }
                if keep > 0 {
                    keep -= 1;
                    return true;
                }
                let path = item.path.as_deref().or(item.parent.as_deref());
                let sheet = path.and_then(sheet_number).unwrap_or(0);
                let what = match item.kind.as_deref() {
                    Some("sheet") => "sheets",
                    Some("hyperlink") => "hyperlinks",
                    Some(_) => "sheet content",
                    None if path.is_some_and(|p| p.matches('/').count() == 2) => "cells",
                    None => "settings",
                };
                skipped.count(sheet, what, 1, &|| place(item));
                false
            });
        }
    }
}

const USED_TABLES: &str = "tables used by formulas";
const TABLES: &str = "tables";
const AREA: &str = "print area";
const TITLES: &str = "print titles";
pub(super) const LINKED: &str = "linked data bars";
pub(super) const PREFIX: &str = "rules preceding linked bars";
pub(super) const EXTENSION: &str = "data bar extensions";
const HIDDEN: &str = "hidden names";
pub(super) const RULES: &str = "conditional formatting details";
const FORMATTING: &str = "cell formatting";
const CACHES: &str = "empty text caches";
const CELLS: &str = "cells at the worksheet XML or history limit";
const NAMES: &str = "named ranges";
const COLUMNS: &str = "column layout";
const ROWS: &str = "row layout";
const PROTECTION: &str = "protection";

/// Number the optional items by importance: first the names that formulas
/// need, then what a sheet has once, then what it has many of.
#[cold]
fn rank(
    items: &[BatchItem<'_>],
    mut tags: Vec<u32>,
    labels: &mut Vec<Label>,
    used: &[bool],
    tables: &std::collections::HashSet<String>,
    grid: Option<usize>,
) -> (Vec<u32>, Vec<usize>) {
    // The verified prefix needs its own sheets, not every tab in the
    // source. Sheet creation alone can exhaust the history on large books.
    let required_tab = grid.map_or(usize::MAX, |prefix| {
        items
            .iter()
            .filter(|i| i.kind.as_deref() == Some("cells"))
            .take(prefix)
            .filter_map(|i| i.path.as_deref().and_then(sheet_number))
            .max()
            .unwrap_or(1)
    });
    let mut tab = 1;
    let mut block = 0;
    for (item, tag) in items.iter().zip(&mut tags) {
        if *tag != 0 {
            continue;
        }
        let path = item.path.as_deref().unwrap_or_default();
        let what = match item.kind.as_deref() {
            Some("cells") => {
                block += 1;
                if grid.is_none_or(|prefix| block <= prefix) {
                    continue;
                }
                CELLS
            },
            Some("sheet") => {
                tab += 1;
                if tab <= required_tab {
                    continue;
                }
                "sheets"
            },
            None if blocks::empty(item) => CACHES,
            _ => continue,
        };
        labels.push(Label {
            sheet: sheet_number(path).unwrap_or(0),
            what,
            name: None,
        });
        *tag = labels.len() as u32;
    }
    for (item, tag) in items.iter().zip(&tags) {
        if *tag != 0
            && labels[*tag as usize - 1].what == NAMES
            && item
                .props
                .as_ref()
                .is_some_and(|p| p.get(Key::wire("hidden")).is_some())
        {
            labels[*tag as usize - 1].what = HIDDEN;
        }
        if item.kind.as_deref() == Some("table")
            && *tag != 0
            && item
                .props
                .as_ref()
                .and_then(|p| p.get(Key::wire("name")))
                .and_then(crate::PropValue::as_text)
                .is_some_and(|n| tables.contains(&n.to_uppercase()))
        {
            labels[*tag as usize - 1].what = USED_TABLES;
        }
    }
    number(tags, labels, used)
}

fn number(tags: Vec<u32>, labels: &[Label], used: &[bool]) -> (Vec<u32>, Vec<usize>) {
    let class = |label: &Label| match label.what {
        "sheets" => 0,
        USED_TABLES => 1,
        NAMES | HIDDEN | AREA | TITLES if label.name.is_some_and(|name| used[name]) => 1,
        TABLES => 3,
        "merged ranges" => 4,
        NAMES => 6,
        "data validations" => 7,
        COLUMNS => 8,
        "page breaks" => 9,
        "notes" => 10,
        ROWS => 11,
        CELLS => 12,
        CACHES => 14,
        FORMATTING => 15,
        HIDDEN => 16,
        LINKED | RULES | PREFIX | EXTENSION => 17,
        "pictures" | "shapes" => 18,
        _ => 5,
    };
    let mut by_rank: Vec<_> = (0..labels.len()).collect();
    by_rank.sort_by_key(|&i| class(&labels[i]));
    let mut ranks = vec![0; labels.len()];
    for (rank, &label) in (1..).zip(&by_rank) {
        ranks[label] = rank;
    }
    let tags = tags
        .into_iter()
        .map(|tag| match tag {
            0 => 0,
            tag => ranks[tag as usize - 1],
        })
        .collect();
    (tags, by_rank)
}

fn sheet_number(path: &str) -> Option<usize> {
    path.strip_prefix("/sheet[")?
        .split_once(']')?
        .0
        .parse()
        .ok()
}

#[cfg(test)]
#[test]
fn pending_layout_keeps_only_the_target_and_assignments() {
    let mut sheets = Sheets::default();
    sheets.set(
        1,
        "print settings",
        Props::new().with(Key::wire("orientation"), "landscape"),
    );
    assert!(size_of_val(&sheets.items[0]) < size_of::<BatchItem<'_>>() / 4);
}
