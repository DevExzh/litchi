//! Worksheet settings that cannot be sent on sheet creation.
use super::{BatchItem, ElementKind, Node, Out, Props};
use crate::{Key, transaction::SemanticLimits};

mod history;

#[derive(Default)]
pub(super) struct Sheets {
    items: Vec<(usize, &'static str, BatchItem<'static>)>,
    columns: Vec<(usize, usize, BatchItem<'static>)>,
    skipped: std::collections::BTreeSet<(usize, &'static str)>,
    warnings: Vec<super::Error>,
}

impl Sheets {
    fn push(
        &mut self,
        index: usize,
        what: &'static str,
        mut item: BatchItem<'static>,
        props: Props<'static>,
    ) {
        if props.is_empty() {
            return;
        }
        if self.items.len() >= SemanticLimits::default().max_operations() {
            self.skipped.insert((index, what));
            return;
        }
        item.props = Some(props);
        self.items.push((index, what, item));
    }

    fn set(&mut self, index: usize, what: &'static str, props: Props<'static>) {
        let mut item = BatchItem::new("set");
        item.path = Some(format!("/sheet[{index}]").into());
        self.push(index, what, item, props);
    }

    pub(super) fn omit_links(&mut self, index: usize) {
        self.skipped
            .insert((index, "hyperlinks with unsupported schemes"));
    }

    pub(super) fn grid(&mut self, child: &Node<'_>, index: usize) {
        let Some(node) = child.as_xlsx() else { return };
        let mut other = false;
        if node
            .dump_validations(&mut other, &mut |p| {
                self.add(index, "data validations", ElementKind::DataValidation, p)
            })
            .is_none()
        {
            self.skipped.insert((index, "data validations"));
        }
        if other {
            self.skipped.insert((index, "conditional formatting"));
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
            let mut props = Props::new();
            if let Some(w) = col.width() {
                props.push(Key::wire("width"), w.get());
            }
            if col.hidden() {
                props.push(Key::wire("hidden"), true);
            }
            if col.outline().get() > 0 {
                props.push(Key::wire("outlineLevel"), i64::from(col.outline().get()));
            }
            if col.collapsed() {
                props.push(Key::wire("collapsed"), true);
            }
            let count = (last.get() - first.get() + 1) as usize;
            let (first, last) = (first.a1(), last.a1());
            let mut item = BatchItem::new("set");
            item.path = Some(
                if first == last {
                    format!("/sheet[{index}]/col[{first}]")
                } else {
                    format!("/sheet[{index}]/{first}:{last}")
                }
                .into(),
            );
            if !props.is_empty() {
                item.props = Some(props);
                self.columns.push((index, count, item));
            }
        }
        let mut refs = String::new();
        for (number, area) in merges.enumerate() {
            if number >= SemanticLimits::default().max_expanded_targets()
                || (area.rows() == 1 && area.columns() == 1)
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
    pub(super) fn layout(
        &mut self,
        child: &Node<'_>,
        index: usize,
        view: &crate::node::Format<'_>,
    ) {
        let Some(node) = child.as_xlsx() else { return };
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
        let mut item = BatchItem::new("add");
        item.kind = Some(kind.as_str().into());
        item.parent = Some(format!("/sheet[{index}]").into());
        self.push(index, what, item, props);
    }

    pub(super) fn names(&mut self, node: &crate::format::xlsx::Node<'_>) {
        node.dump_names(&mut |index, props| {
            let Some(props) = props else {
                self.skipped.insert((index, "named ranges"));
                return;
            };
            let mut item = BatchItem::new("add");
            item.kind = Some(ElementKind::NamedRange.as_str().into());
            item.parent = Some("/".into());
            self.push(index, "named ranges", item, props);
        });
    }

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
                "protect" => {
                    self.skipped.insert((index, "protection"));
                },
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

    pub(super) fn finish(mut self, out: &mut Out, sheets: usize) {
        out.warnings.append(&mut self.warnings);
        let mut names = Vec::new();
        let mut anchors = std::collections::HashMap::new();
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
        if !self.items.is_empty() || !self.columns.is_empty() || sheets > 1 {
            order = sheets > 1
                && out.items.iter().any(|i| {
                    i.props
                        .as_ref()
                        .and_then(|p| p.get(Key::wire("formula")))
                        .and_then(crate::PropValue::as_text)
                        .is_some_and(|s| s.contains('!'))
                });
            let mut budget = history::Budget::new(&out.items, sheets);
            let mut early = Vec::new();
            for (index, count, item) in self.columns {
                if let Some(slot) = budget
                    .admit(index, item.props.as_ref().expect("column"), count)
                    .filter(|&i| i != 0)
                {
                    early.push((slot, item));
                } else {
                    self.skipped.insert((index, "column layout"));
                }
            }
            let mut end = out.items.len();
            out.items.resize_with(end + early.len(), BatchItem::default);
            for (offset, (slot, item)) in early.into_iter().enumerate().rev() {
                for i in (slot..end).rev() {
                    out.items.swap(i, i + offset + 1);
                }
                out.items[slot + offset] = item;
                end = slot;
            }
            for (index, what, item) in self.items {
                if budget
                    .admit(index, item.props.as_ref().expect("extra"), 0)
                    .is_none()
                {
                    // A populated anchor already has a command. Preserve its
                    // merge even when a separate list would exceed the budget.
                    if let Some(list) = item
                        .props
                        .as_ref()
                        .and_then(|p| p.get(Key::wire("merge")))
                        .and_then(crate::PropValue::as_text)
                    {
                        for area in list.split(',') {
                            if let Some((anchor, _)) = area.split_once(':') {
                                anchors.insert(
                                    format!("/sheet[{index}]/{anchor}"),
                                    (index, area.to_owned()),
                                );
                            }
                        }
                    } else {
                        self.skipped.insert((index, what));
                    }
                    continue;
                }
                if item.kind.as_deref() == Some("namedrange") {
                    names.push(item);
                } else {
                    out.items.push(item);
                }
            }
        }
        if !anchors.is_empty() {
            for item in &mut out.items {
                if let (Some(path), Some(props)) = (&item.path, &mut item.props)
                    && let Some((_, area)) = anchors.remove(path.as_ref())
                {
                    props.push(Key::wire("merge"), area);
                }
            }
            for (index, _) in anchors.into_values() {
                self.skipped.insert((index, "merged ranges"));
            }
        }
        // A name added after a formula can rebind it. Keep the cell runs
        // together, and create every referenced tab before declaring names.
        if order || !names.is_empty() {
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
            let mut body = Vec::new();
            for item in out.items.split_off(first) {
                if item.kind.as_deref() == Some("sheet") {
                    out.items.push(item);
                } else {
                    body.push(item);
                }
            }
            out.items.extend(names);
            out.items.extend(body);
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
        for (index, what) in self.skipped {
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
