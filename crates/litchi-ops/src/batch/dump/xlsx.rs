//! Worksheet settings that cannot be sent on sheet creation.
use super::{BatchItem, ElementKind, Node, Out, Props};
use crate::{Key, transaction::SemanticLimits};

mod blocks;
mod filter;
pub(super) mod history;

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

// Keep spans as coordinates until the retained history admits them.
// In particular, an omitted column never allocates a path or property list.
struct Band {
    sheet: usize,
    first: litchi_sheet::Column,
    last: litchi_sheet::Column,
    width: Option<litchi_xlsx::Width>,
    level: u8,
    hidden: bool,
    collapsed: bool,
    slot: usize,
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

/// Only the small set of omission kinds for a given tab needs deduplication.
#[derive(Default)]
struct Skipped(Vec<Vec<&'static str>>);

impl Skipped {
    #[inline(never)]
    fn insert(&mut self, (index, kind): (usize, &'static str)) {
        // A bad localSheetId is a workbook omission, not a tab to allocate.
        let i = if index > SemanticLimits::default().max_operations() {
            0
        } else {
            index
        };
        if self.0.len() <= i {
            self.0.resize_with(i + 1, Vec::new);
        }
        if !self.0[i].contains(&kind) {
            self.0[i].push(kind);
        }
    }
}

struct Pending {
    index: usize,
    what: &'static str,
    kind: Option<ElementKind>,
    props: Props<'static>,
}

#[derive(Default)]
pub(super) struct Sheets {
    freeze: Option<litchi_sheet::Cell>,
    protect: Vec<usize>,
    items: Vec<Pending>,
    catalog: Vec<Pending>,
    columns: Vec<Band>,
    skipped: Skipped,
    warnings: Vec<super::Error>,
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
        let pending = if kind == Some(ElementKind::NamedRange)
            || (kind.is_none() && print_name(&props).is_some())
        {
            &mut self.catalog
        } else {
            &mut self.items
        };
        if pending.len() >= SemanticLimits::default().max_operations() {
            self.skipped.insert((index, what));
            return;
        }
        pending.push(Pending {
            index,
            what,
            kind,
            props,
        });
    }

    fn set(&mut self, index: usize, what: &'static str, props: Props<'static>) {
        self.push(index, what, None, props);
    }

    pub(super) fn omit_links(&mut self, index: usize) {
        self.skipped
            .insert((index, "hyperlinks with unsupported schemes"));
    }

    #[inline(never)]
    pub(super) fn grid(
        &mut self,
        child: &Node<'_>,
        index: usize,
        bars: &mut super::data_bars::Bars,
    ) {
        let Some(node) = child.as_xlsx() else { return };
        if node.dump_omits_defaults() {
            self.skipped.insert((index, "worksheet defaults"));
        }
        let mut other = Vec::new();
        if node
            .dump_validations(&mut |kind| other.push(kind), &mut |p| {
                self.add(index, "data validations", ElementKind::DataValidation, p)
            })
            .is_none()
        {
            self.skipped.insert((index, "data validations"));
        }
        bars.collect(node, index, other.contains(&"conditional formatting"));
        for kind in other {
            if kind != "conditional formatting" {
                self.skipped.insert((index, kind));
            }
        }
        match node.dump_comments() {
            Ok(Some(notes)) => {
                for (_, note) in notes.comments {
                    let props = node.dump_note(note);
                    self.add(index, "notes", ElementKind::Comment, props);
                    self.skipped
                        .insert((index, "note formatting and placement"));
                }
            },
            Err(_) => {
                self.skipped.insert((index, "notes"));
            },
            _ => {},
        }
        let Some((cols, merges)) = node.dump_grid() else {
            return;
        };
        let mut cols = cols.peekable();
        while let Some(col) = cols.next() {
            if col.has_style() || col.best_fit() || col.phonetic() {
                self.skipped
                    .insert((index, "column styles, best fit or phonetics"));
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
            // Even the smallest span increases both subsequent endpoints.
            let n = self.columns.len();
            if n * n * 64 >= SemanticLimits::default().max_snapshot_bytes() {
                self.skipped.insert((index, "column layout"));
                break;
            }
            self.columns.push(Band {
                sheet: index,
                first,
                last,
                width: col.width(),
                level: col.outline().get(),
                hidden: col.hidden(),
                collapsed: col.collapsed(),
                slot: 0,
            });
        }
        let mut refs = String::new();
        for (number, area) in merges.enumerate() {
            if number >= SemanticLimits::default().max_expanded_targets()
                || (area.rows() == 1 && area.columns() == 1)
                || !node.dump_merge_allowed(area)
            {
                self.skipped.insert((index, "merged ranges"));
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
        if let Some(filter) = view.xlsx_filter().filter(|f| !f.columns().is_empty()) {
            let mut skipped = false;
            let props = filter::criteria(filter, &mut skipped);
            self.add(index, "filter criteria", ElementKind::AutoFilter, props);
            if skipped {
                self.skipped.insert((index, "filter criteria"));
            }
        }
        if view.xlsx_verifier() {
            self.skipped.insert((index, "protection password verifier"));
        }
        if let Some(pane) = view.xlsx_pane() {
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
                self.skipped
                    .insert((index, "pane split or scroll position"));
            }
        }
        match node.dump_layout() {
            Ok(props) => self.set(index, "view or margins", props),
            Err(_) => {
                self.skipped.insert((index, "view or margins"));
            },
        }
        let Some(breaks) = view.xlsx_breaks() else {
            return;
        };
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
        let mut managed = std::collections::HashSet::new();
        for item in &self.catalog {
            if let Some(area) = print_name(&item.props) {
                managed.insert((item.index, area));
            }
        }
        node.dump_names(
            &out.items,
            &managed,
            &mut out.warnings,
            &mut |index, props| {
                self.add(index, "named ranges", ElementKind::NamedRange, props);
            },
        );
    }

    #[cold]
    pub(super) fn titles(&mut self, node: &crate::format::xlsx::Node<'_>) {
        for (index, value) in node.dump_titles() {
            let Some(layout) = value else {
                self.skipped.insert((index, "print titles"));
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
            self.set(index, "print titles", props);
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
                    self.skipped.insert((index, "header or footer"));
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
                    self.skipped.insert((index, "print area"));
                },
                _ => settings.push(k, v),
            };
        }
        self.set(index, "view settings or print area", settings);
        self.set(index, "print settings", print);
        create
    }

    #[inline(never)]
    pub(super) fn finish(
        mut self,
        out: &mut Out,
        sheets: usize,
        tables: super::xlsx_tables::Tables,
        bars: super::data_bars::Bars,
    ) {
        let required = tables.len() + self.catalog.len();
        let optional = bars.len();
        let limit = SemanticLimits::default().max_operations();
        // Recover the default rename and pack the existing cell run if
        // doing so makes room for dependencies or a complete rule group.
        if out.items.len() + required + optional > limit {
            crate::format::xlsx::write::dump::remove_default_rename(&mut out.items, 1);
        }
        let grid = blocks::compact(out, sheets, required + optional);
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
        let mut names = 0;
        let mut cursor = 0;
        let mut order = false;
        let limits = SemanticLimits::default();
        if out.items.len() > limits.max_operations() {
            let mut remove = out.items.len() - limits.max_operations();
            out.items.retain(|item| {
                if remove > 0
                    && let Some((sheet, step)) =
                        item.path.as_deref().and_then(|p| p.rsplit_once('/'))
                    && (step.starts_with("row[")
                        || step.as_bytes().first().is_some_and(u8::is_ascii_digit))
                {
                    remove -= 1;
                    if let Some(n) = sheet
                        .strip_prefix("/sheet[")
                        .and_then(|n| n.strip_suffix(']'))
                        .and_then(|n| n.parse().ok())
                    {
                        self.skipped
                            .insert((n, "row layout at the batch item limit"));
                    }
                    return false;
                }
                true
            });
            if remove > 0 {
                out.items.truncate(limits.max_operations());
                self.skipped.insert((0, "content at the batch item limit"));
            }
        }
        if required != 0
            || !grid.is_empty()
            || bars.present()
            || !self.items.is_empty()
            || !self.columns.is_empty()
            || !self.protect.is_empty()
            || sheets > 1
        {
            order = sheets > 1
                && out.items.iter().any(|i| {
                    i.kind.as_deref() == Some("cells")
                        || i.props
                            .as_ref()
                            .and_then(|p| p.get(Key::wire("formula")))
                            .and_then(crate::PropValue::as_text)
                            .is_some_and(|s| {
                                s.contains('!')
                                    && s.split('"').step_by(2).any(|part| part.contains('!'))
                            })
                });
            let mut budget = history::Plan::new(out, sheets, &grid);
            tables.emit(out, &mut budget);
            let mut names_full = false;
            for Pending {
                index,
                what,
                kind,
                props,
            } in self.catalog
            {
                let name = kind == Some(ElementKind::NamedRange);
                // Both sheet-local and global names change the workbook part.
                let owner = if name { 0 } else { index };
                if (name && names_full) || budget.admit(owner, Some(&props), 0).is_none() {
                    names_full = true;
                    self.skipped.insert((index, what));
                } else if name {
                    out.add("/", ElementKind::NamedRange, props);
                    names += 1;
                } else {
                    out.set(&format!("/sheet[{index}]"), props);
                }
            }
            self.columns.retain_mut(|band| {
                let count = (band.last.get() - band.first.get() + 1) as usize;
                if let Some(slot) = budget.admit(band.sheet, None, count).filter(|&i| i != 0) {
                    band.slot = slot;
                    true
                } else {
                    self.skipped.insert((band.sheet, "column layout"));
                    false
                }
            });
            let mut end = out.items.len();
            out.items.reserve_exact(self.columns.len());
            out.items
                .resize_with(end + self.columns.len(), BatchItem::default);
            for (offset, band) in self.columns.into_iter().enumerate().rev() {
                let slot = band.slot;
                for i in (slot..end).rev() {
                    out.items.swap(i, i + offset + 1);
                }
                out.items[slot + offset] = band.command();
                end = slot;
            }
            for Pending {
                index,
                what,
                kind,
                props,
            } in self.items
            {
                if budget.admit(index, Some(&props), 0).is_none() {
                    // A populated anchor already has a command. Preserve its
                    // merge even when a separate list would exceed the budget.
                    if let Some(list) = props
                        .get(Key::wire("merge"))
                        .and_then(crate::PropValue::as_text)
                    {
                        fallback(out, index, list, &mut cursor);
                    } else {
                        self.skipped.insert((index, what));
                    }
                    continue;
                }
                match kind {
                    Some(kind) => out.add(&format!("/sheet[{index}]"), kind, props),
                    None => out.set(&format!("/sheet[{index}]"), props),
                }
            }
            // Worksheet protection must follow every edit of its grid, but
            // precede the final workbook lock.
            let start = out.items.len();
            for index in self.protect {
                let props = Props::new().with(Key::wire("protect"), true);
                if budget.admit(index, Some(&props), 0).is_some() {
                    out.set(&format!("/sheet[{index}]"), props);
                } else {
                    self.skipped.insert((index, "protection"));
                }
            }
            let locks = out.items.len() - start;
            bars.emit(out, &mut budget);
            out.items[start..].rotate_left(locks);
        }
        // A name added after a formula can rebind it. Keep the cell runs
        // together, and create every referenced tab before declaring names.
        if order || names != 0 {
            let first = out
                .items
                .iter()
                .position(|item| {
                    item.path.as_deref() == Some("/sheet[1]")
                        && item
                            .props
                            .as_ref()
                            .is_some_and(|p| p.get(Key::wire("name")).is_some())
                })
                .map_or(1, |i| i + 1);
            // Stable permutation with one destination index per item.
            // Rebuilding the body would hold several copies of the entire batch.
            let mut tab = 0;
            let mut name = out.items[first..]
                .iter()
                .filter(|i| i.kind.as_deref() == Some("sheet"))
                .count();
            let print = |item: &BatchItem<'_>| {
                names != 0 && item.props.as_ref().and_then(print_name).is_some()
            };
            let mut body = name + names + out.items[first..].iter().filter(|i| print(i)).count();
            let mut dest: Vec<_> = out.items[first..]
                .iter()
                .map(|item| {
                    let next = match item.kind.as_deref() {
                        Some("sheet") => &mut tab,
                        Some("namedrange") => &mut name,
                        _ if print(item) => &mut name,
                        _ => &mut body,
                    };
                    *next += 1;
                    *next - 1
                })
                .collect();
            for i in 0..dest.len() {
                while dest[i] != i {
                    let to = dest[i];
                    out.items.swap(first + i, first + to);
                    dest.swap(i, to);
                }
            }
        }
        // A print area or a title changes the defined-name catalog.
        if let Some(slot) = out.items.iter().position(|i| {
            i.path.as_deref() == Some("/")
                && i.props
                    .as_ref()
                    .is_some_and(|p| p.get(Key::wire("workbook.lockStructure")).is_some())
        }) {
            let settings = out.items.remove(slot);
            out.items.push(settings);
        }
        for (index, kinds) in self.skipped.0.into_iter().enumerate() {
            for what in kinds {
                if index == 0 {
                    out.warnings.push(super::Error::new(
                        super::Code::UnsupportedProperty,
                        format!("dump skipped XLSX {what}"),
                    ));
                    continue;
                }
                out.skip_sheet_format(index, &format!("XLSX {what}"));
            }
        }
    }
}

/// Both merge anchors and cell assignments are in sheet and row order.
/// Walk them together without allocating an index of discarded ranges.
#[cold]
fn fallback(out: &mut Out, index: usize, list: &str, cursor: &mut usize) {
    let mut warned = false;
    'area: for area in list.split(',') {
        let Some(at) = area
            .split_once(':')
            .and_then(|(a, _)| litchi_sheet::Cell::from_a1(a).ok())
        else {
            continue;
        };
        while let Some(item) = out.items.get_mut(*cursor) {
            let Some((sheet, cell)) = (|| {
                let (sheet, cell) = item
                    .path
                    .as_deref()?
                    .strip_prefix("/sheet[")?
                    .split_once("]/")?;
                Some((
                    sheet.parse::<usize>().ok()?,
                    litchi_sheet::Cell::from_a1(cell).ok()?,
                ))
            })() else {
                *cursor += 1;
                continue;
            };
            if (sheet, cell) > (index, at) {
                break;
            }

            *cursor += 1;
            if (sheet, cell) == (index, at)
                && let Some(props) = &mut item.props
            {
                props.push(Key::wire("merge"), area.to_owned());
                continue 'area;
            }
        }
        if !warned {
            out.skip_sheet_format(index, &format!("XLSX merged ranges starting at {area}"));
            warned = true;
        }
    }
}

/// Extend the last row command in place, even across cell assignments.
/// Each command expands into one staged dimension assignment per row.
#[derive(Default)]
pub(super) struct Rows {
    start: u32,
    end: u32,
    slot: usize,
}

impl Rows {
    pub(super) fn push(&mut self, out: &mut Out, sheet: usize, n: u32, props: Props<'static>) {
        let limit = SemanticLimits::default();
        // A row stages 64 bytes plus height, outline and two visibility flags.
        let max = limit
            .max_expanded_targets()
            .min(limit.max_staged_bytes() / 78);
        if self.start > 0
            && n == self.end + 1
            && ((n - self.start) as usize) < max
            && out.items[self.slot].props.as_ref() == Some(&props)
        {
            self.end = n;
            return;
        }
        rows(out, self, sheet);
        *self = Self {
            start: n,
            end: n,
            slot: out.items.len(),
        };
        out.set(&format!("/sheet[{sheet}]/row[{n}]"), props);
    }
}

pub(super) fn rows(out: &mut Out, run: &Rows, sheet: usize) {
    if run.end > run.start {
        out.items[run.slot].path =
            Some(format!("/sheet[{sheet}]/{}:{}", run.start, run.end).into());
    }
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

#[cfg(test)]
#[test]
fn merge_fallback_keeps_stored_anchors_and_names_the_first_empty_one() {
    let mut out = Out::new(super::FileFormat::Xlsx);
    out.items.resize_with(
        SemanticLimits::default().max_operations() - 2,
        BatchItem::default,
    );
    out.set("/sheet[1]/B1", Props::new().with(Key::wire("value"), 1));
    out.set("/sheet[1]/B3", Props::new().with(Key::wire("value"), 2));
    let mut layout = Sheets::default();
    layout.set(
        1,
        "merged ranges",
        Props::new().with(Key::wire("merge"), "B1:C1,D2:E2,B3:C3"),
    );
    layout.finish(&mut out, 1, Default::default(), Default::default());
    for i in out.items.iter().rev().take(2) {
        assert!(i.props.as_ref().unwrap().get(Key::wire("merge")).is_some());
    }
    assert_eq!(out.warnings.len(), 1);
    assert!(out.warnings[0].message().contains("D2:E2"));
}
