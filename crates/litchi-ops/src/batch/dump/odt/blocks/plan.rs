//! Additions follow the required replay. Save each source node and its
//! next required sibling as the body walk reaches them.
use super::{Blocks, Code, Doc, Error, K, Key, Node, Out, Props, Result, SemanticLimits};
use crate::format::odt::BlockRef;
use std::ops::Range;

#[derive(Default)]
pub(in crate::batch::dump::odt) struct Plan {
    pub(in crate::batch::dump::odt) writing: bool,
    pub(super) oversized: bool,
    pub(in crate::batch::dump::odt) heading_inlines: bool,
    pub(in crate::batch::dump::odt) styles: Vec<u32>,
    pub(in crate::batch::dump::odt) outline: Range<usize>,
    pub(super) cells: Vec<(usize, litchi_odt::body::NodeId)>,
    pending: Vec<Extra>,
}

enum Extra {
    Block {
        source: BlockRef,
        parent: String,
        paragraphs: usize,
        tables: usize,
        before: Option<K>,
        // Outline positions at the block and at its next paragraph or table.
        preceding: (usize, usize),
        through: (usize, usize),
    },
    Heading(BlockRef, String, usize),
    Note(BlockRef, String),
    Field(String, Vec<(usize, String)>),
}

impl Plan {
    pub(in crate::batch::dump::odt) fn is_empty(&self) -> bool {
        self.pending.is_empty()
    }
    pub(in crate::batch::dump::odt) fn note(&mut self, node: &Node<'_>, path: String) {
        if let Some(source) = node.as_odt().and_then(|n| n.block_ref()) {
            self.pending.push(Extra::Note(source, path));
        }
    }

    pub(in crate::batch::dump::odt) fn heading(
        &mut self,
        source: BlockRef,
        path: String,
        command: usize,
    ) {
        self.pending.push(Extra::Heading(source, path, command));
    }

    pub(super) fn field(&mut self, path: &str, gaps: Vec<(usize, String)>) {
        self.pending.push(Extra::Field(path.to_owned(), gaps));
    }
}

impl Blocks {
    pub(super) fn defer(&mut self, out: &mut Out, node: &Node<'_>, path: &str) {
        let plan = &mut out.marks.blocks;
        if let Some(source) = node.as_odt().and_then(|n| n.block_ref()) {
            self.waiting.push(plan.pending.len());
            plan.pending.push(Extra::Block {
                source,
                parent: path.to_owned(),
                paragraphs: self.paragraphs,
                tables: self.tables,
                before: None,
                preceding: out
                    .marks
                    .contents
                    .as_ref()
                    .map_or((0, 0), |plan| plan.position()),
                through: (usize::MAX, usize::MAX),
            });
        }
    }

    pub(in crate::batch::dump) fn anchor(&mut self, out: &mut Out, kind: K) {
        for i in self.waiting.drain(..) {
            if let Extra::Block {
                before, through, ..
            } = &mut out.marks.blocks.pending[i]
            {
                *before = Some(kind);
                *through = out
                    .marks
                    .contents
                    .as_ref()
                    .map_or((0, 0), |plan| plan.position());
            }
        }
    }
}

pub(in crate::batch::dump) fn finish(out: &mut Out, root: &Node<'_>, doc: &Doc) -> Result<()> {
    let mut pending = std::mem::take(&mut out.marks.blocks.pending);
    if pending.is_empty() || out.marks.retry.is_some() {
        return Ok(());
    }
    let Some(source) = root.as_odt() else {
        return Ok(());
    };
    let limit = SemanticLimits::default().max_operations();
    let mut budget = super::super::metadata::limits::Estimate::default();
    let mut room = budget.required(&out.items);
    out.marks.blocks.writing = true;
    out.marks.extra_runs.clear();
    // Only the prefix retained by the outline planner supplies stable
    // siblings. The rest must fall back to a paragraph, a table or the end.
    let outline = out.marks.blocks.outline.clone();
    let headings = out.items[outline.clone()]
        .iter()
        .filter(|item| item.kind.as_deref() == Some("heading"))
        .count();
    let mut wraps = Vec::new();
    // Each cell is visited once. Its deferred children remain adjacent.
    let mut previous = String::new();
    let mut at = Blocks::default();
    // Complete required paragraphs before adding new siblings that could
    // shift them. A table promoted from a section can also shift a cell's
    // path, so finish the cells before inserting blocks in the body.
    let body: Vec<_> = pending
        .extract_if(
            ..,
            |e| matches!(e, Extra::Block{parent,..} if parent == "/body"),
        )
        .collect();
    let cells: Vec<_> = pending
        .extract_if(.., |e| matches!(e, Extra::Block { .. }))
        .collect();
    // Heading inlines are optional even when their plain titles fit.
    // Reserve every existing block and its marks before expanding them.
    let rich = pending.split_off(pending.partition_point(|e| !matches!(e, Extra::Heading(..))));
    // The original allocation still has room for the extracted commands.
    pending.extend(cells);
    pending.extend(body);
    let count = pending.len();
    pending.extend(rich);
    for (index, extra) in pending.into_iter().enumerate() {
        if index == count {
            // A flattened section with body headings changes their ordinals.
            room &= finish_marks(out, &mut budget) && (previous != "/body" || at.headings == 0);
        }
        if let Extra::Heading(_, _, command) = &extra
            && !outline.contains(command)
        {
            continue;
        }
        if !room || out.items.len() >= limit {
            skipped(out, &extra, source)?;
            continue;
        }
        let start = out.items.len();
        out.marks.blocks.cells.clear();
        let mut section = None;
        let mut wrap = None;
        let marks = out.marks.checkpoint();
        let frames = out.frames.checkpoint();
        let mut exact = true;
        match &extra {
            Extra::Heading(saved, path, _) => {
                let node = saved.resolve(source)?;
                out.marks.blocks.heading_inlines = true;
                exact = super::inlines(out, &node, path, doc)?;
                out.marks.blocks.heading_inlines = false;
            },
            Extra::Field(path, gaps) => {
                for (i, (before, text)) in gaps.iter().enumerate() {
                    out.add(
                        path,
                        K::Run,
                        Props::new()
                            .with(Key::wire("text"), super::super::super::break_lines(text)),
                    );
                    out.items.last_mut().unwrap().index = Some((i + before) as i32);
                }
            },
            Extra::Note(saved, path) => {
                if !out.marks.emitted {
                    continue;
                }
                let node = saved.resolve(source)?;
                out.remove(&format!("{path}/p[1]"));
                Blocks::default().walk(out, &node, path, doc, 0)?;
            },
            Extra::Block {
                source: saved,
                parent,
                paragraphs,
                tables,
                before,
                preceding,
                through,
            } => {
                let node = saved.resolve(source)?;
                let first = parent != &previous;
                if first {
                    previous.clone_from(parent);
                    at = Blocks::default();
                }
                let (paragraphs, tables) = (*paragraphs, *tables);
                if node.kind() == K::Section
                    && let Some(leaf) = node.as_odt().and_then(|n| n.leaf())
                {
                    section = Some((
                        format!("{parent}/section[{}]", at.sections + 1),
                        leaf.body(),
                    ));
                }
                if parent != "/body" && paragraphs == 0 && before.is_none() && first {
                    out.remove(&format!("{parent}/p[1]"));
                }
                let prior = if parent == "/body" {
                    preceding.0.min(headings)
                } else {
                    0
                };
                let mut h = at.headings + prior;
                let (mut p, mut t) = (at.paragraphs + paragraphs, at.tables + tables);
                at.paragraphs = p;
                at.tables = t;
                at.headings = h;
                at.block(out, &node, parent, doc, 0)?;
                at.paragraphs -= paragraphs;
                at.tables -= tables;
                at.headings -= prior;
                let anchor = if parent == "/body" && prior < through.0.min(headings) {
                    Some(K::Heading)
                } else {
                    *before
                };
                let target = |p, t, h| match anchor {
                    Some(K::Heading) => Some(format!("{parent}/h[{}]", h + 1).into()),
                    Some(K::Paragraph) => Some(format!("{parent}/p[{}]", p + 1).into()),
                    Some(_) => Some(format!("{parent}/tbl[{}]", t + 1).into()),
                    None => None,
                };
                for item in &mut out.items[start..] {
                    if item.parent.as_deref() == Some(parent.as_str()) {
                        item.before = target(p, t, h);
                        match item.kind.as_deref() {
                            Some("paragraph") => p += 1,
                            Some("table") => t += 1,
                            Some("heading") => h += 1,
                            _ => {},
                        }
                    }
                }
                if parent == "/body" && preceding.1 < through.1.min(outline.len() - headings) {
                    wrap = Some((prior, preceding.1..through.1, target(p, t, h)));
                }
            },
        }
        if out.omitted_odt & 8 != 0
            && super::super::remap(&mut out.items[start..], &out.marks.blocks.styles)
        {
            super::super::metadata::warn(
                out,
                "dump omitted an unavailable ODT list definition in an additional block",
                Some("numId"),
            );
        }
        let safe = !out.marks.blocks.oversized;
        let mut next = budget;
        if safe
            && exact
            && out.items.len() <= limit
            && next.take(&out.items[start..])
            && (section.is_none()
                || out.items.len() - start <= 3
                || next.reserves(count - index - 1))
        {
            if let Extra::Field(path, _) = &extra {
                super::field_warning(out, path);
            }
            if let Extra::Heading(_, _, command) = &extra
                && let Some(props) = &mut out.items[*command].props
            {
                props.retain(&mut |key, _| key != "text");
            }
            budget = next;
        } else {
            out.marks.rollback(marks);
            out.frames.rollback(frames, &mut out.items);
            if !safe
                || !section.is_some_and(|(path, body)| simplify(out, start, &path, body))
                || out.items.len() > limit
                || !budget.take(&out.items[start..])
            {
                out.items.truncate(start);
                skipped(out, &extra, source)?;
                if !matches!(extra, Extra::Heading(..)) {
                    room = false;
                }
                continue;
            }
        }
        if let Some((h, indexes, target)) = wrap {
            wraps.push(Boundary {
                headings: h,
                indexes,
                after: out.items.len(),
                target,
            });
        }
    }
    if !wraps.is_empty() {
        wrap_indexes(out, outline, wraps);
    }
    finish_marks(out, &mut budget);
    Ok(())
}

fn finish_marks(out: &mut Out, budget: &mut super::super::metadata::limits::Estimate) -> bool {
    if out.marks.waiting() != 0 {
        let start = out.items.len();
        super::super::marks::finish(out);
        let tail = &out.items[start..];
        let comments = tail.partition_point(|item| item.kind.is_some());
        if out.items.len() > SemanticLimits::default().max_operations() || !budget.take(tail) {
            super::super::marks::lost(out, tail.len(), comments, 0);
            out.items.truncate(start);
            return false;
        }
        out.marks.published += comments;
    }
    true
}

struct Boundary {
    headings: usize,
    indexes: Range<usize>,
    after: usize,
    target: Option<std::borrow::Cow<'static, str>>,
}

// Cached paragraphs cannot serve as insertion points after wrapping.
// Delay only the wrappers that follow a deferred block at this boundary.
// Both sequences are in source order, so each command moves at most once.
fn wrap_indexes(out: &mut Out, outline: Range<usize>, wraps: Vec<Boundary>) {
    let mut spans = wraps.into_iter().peekable();
    let mut last = None;
    let mut tail = out.items.split_off(outline.start).into_iter();
    let (mut heads, mut indexes) = (0, 0);
    let mut later = Vec::new();
    for mut item in tail.by_ref().take(outline.len()) {
        if item.kind.as_deref() == Some("heading") {
            heads += 1;
        } else {
            while spans
                .peek()
                .is_some_and(|span| span.indexes.start <= indexes)
            {
                last = spans.next();
            }
            indexes += 1;
            if let Some(span) = &last
                && span.headings == heads
                && indexes <= span.indexes.end
            {
                item.before.clone_from(&span.target);
                later.push((span.after, item));
                continue;
            }
        }
        out.items.push(item);
    }
    let mut pos = outline.end;
    for (at, item) in later {
        out.items.extend(tail.by_ref().take(at - pos));
        pos = at;
        out.items.push(item);
    }
    out.items.extend(tail);
}

fn skipped(out: &mut Out, extra: &Extra, root: &crate::format::odt::Node<'_>) -> Result<()> {
    let place = match extra {
        Extra::Block { source, .. } => {
            let node = source.resolve(root)?;
            let name = node
                .as_odt()
                .and_then(|n| n.leaf())
                .and_then(|n| n.attribute(litchi_odt::body::Attribute::Name));
            match name {
                Some(name) => format!("{} {name:?} at {}", node.kind(), node.positional_path()),
                None => format!("{} at {}", node.kind(), node.positional_path()),
            }
        },
        Extra::Heading(_, path, _) => format!("inline content of the heading at {path}"),
        Extra::Field(path, _) => format!("field results at {path}"),
        Extra::Note(_, path) => format!("section structure at {path}"),
    };
    out.warnings.push(Error::new(
        Code::UnsupportedElement,
        format!("dump skipped ODT {place} at the replay limit"),
    ));
    Ok(())
}

/// Keep the section, text and outline when the individual edits would
/// consume too much history. Use the already emitted runs, never a replay.
fn simplify(out: &mut Out, start: usize, path: &str, body: litchi_odt::body::Body<'_>) -> bool {
    use super::super::BatchItem;
    use crate::PropValue;
    let Some(header) = out
        .items
        .get(start)
        .filter(|i| i.kind.as_deref() == Some("section"))
    else {
        return false;
    };
    let name = header
        .props
        .as_ref()
        .and_then(|p| p.get(Key::wire("name")))
        .and_then(PropValue::as_text)
        .unwrap_or_default();
    out.warnings.push(Error::new(Code::UnsupportedProperty,format!(
        "dump combined paragraphs of ODT section {name:?} without formatting, tables, list structure, drawings, notes or marks to stay within replay limits")));
    for &(at, id) in &out.marks.blocks.cells {
        let item = &mut out.items[at];
        if item.command == "set" {
            let Some(text) = body.node(id).and_then(|p| p.text().ok()) else {
                return false;
            };
            item.props = Some(Props::new().with(Key::wire("text"), text.into_owned()));
        }
    }
    let mut original = out.items.split_off(start + 1);
    let flags = if original
        .last()
        .is_some_and(|i| i.path.as_deref() == Some(path))
    {
        original.pop()
    } else {
        None
    };
    // The section comes with an empty paragraph. Reuse it unless the
    // outline begins with a heading. Split large text into runs so a
    // chunk boundary can never introduce whitespace inside a word.
    let mut blank = true;
    let mut paragraphs = 0;
    let mut heading = None;
    let mut words = String::new();
    let mut flush =
        |out: &mut Out, words: &mut String, heading: &mut Option<BatchItem<'static>>| {
            if let Some(mut item) = heading.take() {
                if !words.is_empty() {
                    if words.len() > super::CHUNK || words.contains(['\n', '\u{b}']) {
                        return false;
                    }
                    item.props
                        .get_or_insert_default()
                        .push(Key::wire("text"), std::mem::take(words));
                }
                if blank {
                    out.remove(&format!("{path}/p[1]"));
                    blank = false;
                }
                out.items.push(item);
            } else if !words.is_empty() {
                if !blank {
                    out.add(path, K::Paragraph, Props::new());
                }
                blank = false;
                paragraphs += 1;
                super::super::run_chunks(out, &format!("{path}/p[{paragraphs}]"), words);
                words.clear();
            }
            true
        };
    let mut last = None;
    for item in original {
        let parent = item
            .parent
            .as_deref()
            .or(item.path.as_deref())
            .unwrap_or_default();
        if parent.contains("/footnote[") || parent.contains("/endnote[") {
            continue;
        }
        match item.kind.as_deref() {
            Some("heading") if parent == path => {
                if !flush(out, &mut words, &mut heading) {
                    return false;
                }
                heading = Some(item);
                last = None;
                continue;
            },
            Some("paragraph" | "table" | "section") => {
                if heading.is_some() && !flush(out, &mut words, &mut heading) {
                    return false;
                }
                last = None;
            },
            Some("run" | "hyperlink") | None => {},
            _ => continue,
        }
        if let Some(text) = item
            .props
            .as_ref()
            .and_then(|p| p.get(Key::wire("text")))
            .and_then(PropValue::as_text)
        {
            if !words.is_empty() && last.as_deref() != Some(parent) && heading.is_none() {
                words.push('\n');
            }
            words.push_str(text);
            last = Some(parent.to_owned());
        }
    }
    if !flush(out, &mut words, &mut heading) {
        return false;
    }
    out.items.extend(flags);
    true
}
