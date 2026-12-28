//! Keep cached paragraphs as the required replay. After the text and its
//! marks, restore headings and wrap those paragraphs in an outline index.
use super::{BatchItem, Node, Out, Props, Result, metadata};
use crate::Key;
use litchi_odt::body::{Attribute, Kind, Parts};
use std::ops::Range;

#[derive(Default)]
pub(in crate::batch::dump) struct Plan {
    indexes: Vec<(Range<usize>, Props<'static>)>,
    pending: Vec<BatchItem<'static>>,
    bookmarks: Vec<BatchItem<'static>>,
    headings: usize,
    anchor: usize,
    skipped: bool,
}

fn item(kind: &'static str, props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/body".into());
    item.kind = Some(kind.into());
    item.props = Some(props);
    item
}

impl Plan {
    pub(in crate::batch::dump) fn start(node: &Node<'_>) -> Option<Box<Self>> {
        let body = node.as_odt()?.leaf()?.body();
        if body.contents_ranges().len() == 0 {
            return None;
        }
        let mut plan = Self::default();
        let Ok(parts) = Parts::contents(body) else {
            plan.skipped = true;
            return Some(Box::new(plan));
        };
        for toc in parts.view(body).tables_of_contents() {
            let Some(depth) = toc.outline_level().filter(|n| (1..=10).contains(n)) else {
                plan.skipped = true;
                continue;
            };
            let mut props = Props::new()
                .with(Key::wire("levels"), format!("1-{depth}"))
                .with(Key::wire("pageNumbers"), toc.page_numbers())
                .with(Key::wire("hyperlinks"), toc.links());
            if let Some(title) = toc.title() {
                if title.len() > super::marks::MAX_TEXT {
                    plan.skipped = true;
                    continue;
                }
                props.push(Key::wire("title"), title.into_owned());
            }
            if let Some(value) = toc
                .leader()
                .as_deref()
                .and_then(crate::format::odt::write::toc_leader)
            {
                props.push(Key::wire("leader"), value);
            }
            if toc.empty_cache() {
                props.push(Key::wire("count"), 0i64);
            }
            plan.indexes.push((toc.range(), props));
        }
        plan.indexes.reverse();
        Some(Box::new(plan))
    }

    // Called before emitting a body block, with its actual replay ordinals.
    pub(in crate::batch::dump) fn block(
        &mut self,
        node: &Node<'_>,
        paragraphs: usize,
        tables: usize,
    ) -> Result<bool> {
        let Some(leaf) = node.as_odt().and_then(|n| n.leaf()) else {
            return Ok(false);
        };
        let start = leaf.range().start;
        while self.indexes.last().is_some_and(|(r, _)| r.start < start) {
            let Some((range, mut props)) = self.indexes.pop() else {
                break;
            };
            if props.get(Key::wire("count")).is_some() {
                self.pending.push(item("toc", props));
                continue;
            }
            if start >= range.end || leaf.kind() != Kind::Paragraph {
                self.skipped = true;
                continue;
            }
            let mut count = 0i64;
            let mut next = Some(leaf);
            while let Some(n) = next.filter(|n| n.range().end <= range.end) {
                if n.kind() != Kind::Paragraph {
                    count = 0;
                    break;
                }
                count += 1;
                next = n.next_sibling();
            }
            if !(1..=1_000_000).contains(&count) {
                self.skipped = true;
                continue;
            }
            props.push(Key::wire("count"), count);
            self.pending.push(item("toc", props));
        }
        if leaf.kind() == Kind::Heading {
            let Some(level) = leaf
                .attribute(Attribute::OutlineLevel)
                .and_then(|n| n.parse::<i64>().ok())
                .filter(|n| (1..=10).contains(n))
            else {
                return Ok(false);
            };
            let text = super::super::text(node)?;
            if text.len() > super::marks::MAX_TEXT {
                return Ok(false);
            }
            self.pending.push(item(
                "heading",
                Props::new()
                    .with(Key::wire("text"), super::super::break_lines(&text))
                    .with(Key::wire("level"), level),
            ));
            self.headings += 1;
            for name in leaf
                .children()
                .filter(|n| n.kind() == Kind::Bookmark)
                .filter_map(|n| n.attribute(Attribute::Name))
            {
                if name.len() <= super::marks::MAX_TEXT
                    && (name.starts_with("_Toc") || name.starts_with("__RefHeading__"))
                {
                    let mut mark = item(
                        "bookmark",
                        Props::new().with(Key::wire("name"), name.into_owned()),
                    );
                    mark.parent = Some(format!("/body/h[{}]", self.headings).into());
                    self.bookmarks.push(mark);
                }
            }
            return Ok(true);
        }
        if self.pending.len() > self.anchor {
            let path = match leaf.kind() {
                Kind::Paragraph | Kind::List => format!("/body/p[{}]", paragraphs + 1),
                Kind::Table => format!("/body/tbl[{}]", tables + 1),
                _ => return Ok(false),
            };
            for item in &mut self.pending[self.anchor..] {
                if item.parent.as_deref() == Some("/body") {
                    item.before = Some(path.clone().into());
                }
            }
            self.anchor = self.pending.len();
        }
        Ok(false)
    }
}

pub(in crate::batch::dump) fn finish(out: &mut Out) {
    let Some(mut plan) = out.marks.contents.take() else {
        return;
    };
    while let Some((_, props)) = plan.indexes.pop() {
        if props.get(Key::wire("count")).is_some() {
            plan.pending.push(item("toc", props));
        } else {
            plan.skipped = true;
        }
    }
    let before = out.items.len();
    plan.pending.append(&mut plan.bookmarks);
    let count = plan.pending.len();
    out.items.extend(plan.pending);
    metadata::limits::settle_tail(out, before);
    if plan.skipped || out.items.len() - before < count {
        metadata::warn(
            out,
            "dump skipped ODT tables of contents or headings outside replay limits or supported layouts",
            Some("toc"),
        );
    }
}
