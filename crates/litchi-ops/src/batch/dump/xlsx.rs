//! Worksheet settings that cannot be sent on sheet creation.
use super::{BatchItem, ElementKind, Node, Out, Props};
use crate::{Key, transaction::SemanticLimits};

mod blocks;
pub(super) use blocks::compact;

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

/// External links have no relationship in the new package. Keep their
/// cached scalar, ignoring brackets in strings and structured references.
pub(super) fn external(out: &mut Out, sheet: usize, text: &str) -> bool {
    let external = crate::format::xlsx::write::dump::external_reference(text);
    if external && out.external_sheet != sheet {
        out.skip_sheet_format(
            sheet,
            "XLSX external formulas, retaining available cached values",
        );
        out.external_sheet = sheet;
    }
    external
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
        let mut omitted = false;
        let (mut pictures, mut drawings) = node
            .dump_objects(&mut self.media, &mut self.bytes, &mut |kind, props| {
                if self.items.len() < SemanticLimits::default().max_operations() {
                    self.items.push((index, kind, props));
                } else {
                    omitted = true
                }
            })
            .unwrap_or((images, !images));
        pictures |= images && omitted;
        drawings |= !images && omitted;
        (pictures, drawings)
    }
}

#[derive(Default)]
pub(super) struct Sheets {
    items: Vec<(usize, &'static str, BatchItem<'static>)>,
    skipped: std::collections::BTreeSet<(usize, &'static str)>,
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

    pub(super) fn grid(
        &mut self,
        child: &Node<'_>,
        index: usize,
        bars: &mut super::data_bars::Bars,
    ) {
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
        bars.collect(node, index, other);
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
            self.push(index, "column layout", item, props);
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
        let mut names = Vec::new();
        let mut anchors = std::collections::HashMap::new();
        let mut order = false;
        if !self.items.is_empty() || sheets > 1 {
            // Replaying a standalone command retains the before/after package
            // and both copies of each changed part. Reserve those copies for
            // the existing plan, including escaped text, before spending any
            // remaining history on optional layout.
            let limits = SemanticLimits::default();
            let mut size = 16 * 1024usize;
            let mut edits = 0usize;
            let mut scalar = false;
            for item in &out.items {
                // An import can include references to a later sheet. Its
                // qualified keys must not hide these from tab ordering.
                order |= sheets > 1
                    && (item.kind.as_deref() == Some("cells")
                        || item
                            .props
                            .as_ref()
                            .and_then(|p| p.get(Key::wire("formula")))
                            .and_then(crate::PropValue::as_text)
                            .is_some_and(|s| s.contains('!')));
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
            for (index, what, item) in self.items {
                let bytes = item.props.as_ref().map_or(0, |props| {
                    props
                        .iter()
                        .map(|(_, v)| 8 * v.as_text().map_or(0, str::len))
                        .sum::<usize>()
                });
                let next = size.saturating_add(1024 + bytes);
                if out.items.len() + names.len() >= limits.max_operations()
                    || next.saturating_mul(4 * (edits + 1)) > limits.max_snapshot_bytes()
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
                size = next;
                edits += 1;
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

/// If all row edits form one uniform band, replay it before the first
/// value. Mixed rows keep the ordinary batch writer's single row pass.
pub(super) fn rows(out: &mut Out, start: usize, sheet: usize) {
    let row = |i: &BatchItem<'_>| {
        i.path
            .as_deref()?
            .rsplit_once("/row[")?
            .1
            .strip_suffix(']')?
            .parse::<u32>()
            .ok()
    };
    let first = &out.items[start];
    let Some(begin) = row(first) else { return };
    let mut end = begin;
    for item in &out.items[start + 1..] {
        if let Some(n) = row(item) {
            if item.props != first.props || n != end + 1 {
                return;
            }
            end = n;
        }
    }
    if end == begin || end - begin >= SemanticLimits::default().max_operations() as u32 {
        return;
    }
    out.items[start].path = Some(format!("/sheet[{sheet}]/{begin}:{end}").into());
    let mut write = start + 1;
    for i in start + 1..out.items.len() {
        if row(&out.items[i]).is_none() {
            out.items.swap(write, i);
            write += 1;
        }
    }
    out.items.truncate(write);
}
