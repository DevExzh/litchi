//! Additions follow the required replay. Save each source node and its
//! next required sibling as the body walk reaches them.
use super::{Blocks, Code, Doc, Error, K, Key, Node, Out, Props, Result, SemanticLimits};
use crate::format::odt::BlockRef;

#[derive(Default)]
pub(in crate::batch::dump::odt) struct Plan {
    pub(in crate::batch::dump::odt) writing: bool,
    pub(super) oversized: bool,
    pub(in crate::batch::dump::odt) discarded: bool,
    pub(in crate::batch::dump::odt) styles: Vec<u32>,
    pending: Vec<Extra>,
}

enum Extra {
    Block {
        source: BlockRef,
        parent: String,
        paragraphs: usize,
        tables: usize,
        before: Option<K>,
    },
    Note(BlockRef, String),
    Field(String, Vec<(usize, String)>),
}

impl Plan {
    pub(super) fn is_empty(&self) -> bool {
        self.pending.is_empty()
    }
    pub(super) fn discard(&mut self) {
        self.pending.clear();
        self.discarded = true;
    }
    pub(in crate::batch::dump::odt) fn note(&mut self, node: &Node<'_>, path: String) {
        if let Some(source) = node.as_odt().and_then(|n| n.block_ref()) {
            self.pending.push(Extra::Note(source, path));
        }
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
            });
        }
    }

    pub(in crate::batch::dump) fn anchor(&mut self, out: &mut Out, kind: K) {
        for i in self.waiting.drain(..) {
            if let Extra::Block { before, .. } = &mut out.marks.blocks.pending[i] {
                *before = Some(kind);
            }
        }
    }
}

pub(in crate::batch::dump) fn finish(out: &mut Out, root: &Node<'_>, doc: &Doc) -> Result<()> {
    let mut pending = std::mem::take(&mut out.marks.blocks.pending);
    if pending.is_empty() {
        return Ok(());
    }
    let Some(source) = root.as_odt() else {
        return Ok(());
    };
    let limit = SemanticLimits::default().max_operations();
    let mut budget = super::super::metadata::limits::Estimate::default();
    let mut room = budget.take(&out.items);
    out.marks.blocks.writing = true;
    out.marks.extra_runs.clear();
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
    let count = pending.len() + cells.len() + body.len();
    for (index, extra) in pending.into_iter().chain(cells).chain(body).enumerate() {
        if !room || out.items.len() >= limit {
            skipped(out, &extra, source)?;
            continue;
        }
        let start = out.items.len();
        let mut section = None;
        let marks = out.marks.checkpoint();
        let frames = out.frames.checkpoint();
        match &extra {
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
            } => {
                let node = saved.resolve(source)?;
                let first = parent != &previous;
                if first {
                    previous.clone_from(parent);
                    at = Blocks::default();
                }
                let (paragraphs, tables) = (*paragraphs, *tables);
                if node.kind() == K::Section {
                    section = Some(format!("{parent}/section[{}]", at.sections + 1));
                }
                if parent != "/body" && paragraphs == 0 && before.is_none() && first {
                    out.remove(&format!("{parent}/p[1]"));
                }
                let (mut p, mut t) = (at.paragraphs + paragraphs, at.tables + tables);
                at.paragraphs = p;
                at.tables = t;
                at.block(out, &node, parent, doc, 0)?;
                at.paragraphs -= paragraphs;
                at.tables -= tables;
                if let Some(anchor) = *before {
                    // Only promoted blocks change a required sibling's ordinal.
                    for item in &mut out.items[start..] {
                        if item.parent.as_deref() != Some(parent.as_str()) {
                            continue;
                        }
                        let (kind, n) = if anchor == K::Paragraph {
                            ("p", p + 1)
                        } else {
                            ("tbl", t + 1)
                        };
                        item.before = Some(format!("{parent}/{kind}[{n}]").into());
                        p += usize::from(item.kind.as_deref() == Some("paragraph"));
                        t += usize::from(item.kind.as_deref() == Some("table"));
                    }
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
            && out.items.len() <= limit
            && next.take(&out.items[start..])
            && (section.is_none()
                || out.items.len() - start <= 3
                || next.reserves(count - index - 1))
        {
            if let Extra::Field(path, _) = &extra {
                super::field_warning(out, path);
            }
            budget = next;
            continue;
        }
        out.marks.rollback(marks);
        out.frames.rollback(frames);
        if safe
            && let Some(path) = section
            && simplify(out, start, &path)
            && out.items.len() <= limit
            && budget.take(&out.items[start..])
        {
            continue;
        }
        out.items.truncate(start);
        skipped(out, &extra, source)?;
        room = false;
    }
    let start = out.items.len();
    super::super::marks::finish(out);
    if out.items.len() > limit || !budget.take(&out.items[start..]) {
        out.items.truncate(start);
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "dump skipped additional ODT comments and breaks at the replay limit",
        ));
    }
    Ok(())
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
fn simplify(out: &mut Out, start: usize, path: &str) -> bool {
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
