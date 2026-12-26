//! Worksheet settings that cannot be sent on sheet creation.
use super::{BatchItem, ElementKind, Node, Out, Props};
use crate::{Key, transaction::SemanticLimits};

#[derive(Default)]
pub(super) struct Sheets {
    items: Vec<(usize, &'static str, BatchItem<'static>, usize)>,
    skipped: std::collections::BTreeSet<(usize, &'static str)>,
}

impl Sheets {
    fn push(
        &mut self,
        index: usize,
        what: &'static str,
        mut item: BatchItem<'static>,
        props: Props<'static>,
        count: usize,
    ) {
        if props.is_empty() {
            return;
        }
        if self.items.len() >= SemanticLimits::default().max_operations() {
            self.skipped.insert((index, what));
            return;
        }
        item.props = Some(props);
        self.items.push((index, what, item, count));
    }

    fn set(&mut self, index: usize, what: &'static str, props: Props<'static>) {
        let mut item = BatchItem::new("set");
        item.path = Some(format!("/sheet[{index}]").into());
        self.push(index, what, item, props, 1);
    }

    pub(super) fn grid(&mut self, child: &Node<'_>, index: usize) {
        let Some(node) = child.as_xlsx() else { return };
        match node.dump_comments() {
            Ok(Some(notes)) => {
                for (_, note) in notes.comments {
                    let props = Props::new()
                        .with(Key::wire("ref"), note.cell_ref)
                        .with(Key::wire("author"), note.author)
                        .with(Key::wire("text"), note.text);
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
        let Some((mut cols, merges)) = child.as_xlsx().and_then(|n| n.dump_grid()) else {
            return;
        };
        while let Some(col) = cols.next() {
            let first = col.index();
            let mut last = first;
            let same = |next: &litchi_xlsx::Column<'_>| {
                next.width() == col.width()
                    && next.hidden() == col.hidden()
                    && next.outline() == col.outline()
                    && next.collapsed() == col.collapsed()
            };
            while let Some(next) = cols
                .clone()
                .next()
                .filter(|c| c.index().get() == last.get() + 1 && same(c))
            {
                last = next.index();
                cols.next();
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
            self.push(index, "column layout", item, props, count);
        }
        let mut refs = String::new();
        for area in merges {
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
            for b in items.breaks() {
                if b.id() == 0 || b.is_pivot() {
                    self.skipped.insert((index, "page breaks"));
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
        self.push(index, what, item, props, 1);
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

    pub(super) fn finish(mut self, out: &mut Out) {
        if !self.items.is_empty() {
            // Replaying a standalone command retains the before/after package
            // and both copies of each changed part. Reserve those copies for
            // the existing plan, including escaped text, before spending any
            // remaining history on optional layout.
            let limits = SemanticLimits::default();
            let mut size = 16 * 1024usize;
            let mut edits = 0usize;
            let mut scalar = false;
            for item in &out.items {
                let cell = item.props.as_ref().is_some_and(|props| {
                    props.len() == 1
                        && props
                            .iter()
                            .all(|(k, _)| matches!(k.as_str(), "value" | "formula"))
                });
                edits += usize::from(!cell || !scalar);
                scalar = cell;
                size = size.saturating_add(if cell { 256 } else { 1024 });
                if let Some(props) = &item.props {
                    for (_, v) in props.iter() {
                        size = size.saturating_add(8 * v.as_text().map_or(0, str::len));
                    }
                }
            }
            for (index, what, item, count) in self.items {
                let bytes = item.props.as_ref().map_or(0, |props| {
                    props
                        .iter()
                        .map(|(_, v)| 8 * v.as_text().map_or(0, str::len))
                        .sum::<usize>()
                });
                let next = size.saturating_add(1024 + 192 * count + bytes);
                if out.items.len() >= limits.max_operations()
                    || next.saturating_mul(4 * (edits + 1)) > limits.max_snapshot_bytes()
                {
                    self.skipped.insert((index, what));
                    continue;
                }
                out.items.push(item);
                size = next;
                edits += 1;
            }
        }
        for (index, what) in self.skipped {
            out.skip_sheet_format(index, &format!("XLSX {what}"));
        }
    }
}
