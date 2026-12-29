//! Keep cached paragraphs as the required replay. After the text and its
//! marks, restore headings and wrap those paragraphs in an outline index.
use super::{BatchItem, Node, Out, Props, Result, metadata};
use crate::{Code, Error, Key};
use litchi_odt::body::{Attribute, Kind, Parts};
use std::ops::Range;

#[derive(Default)]
pub(in crate::batch::dump) struct Plan {
    indexes: Vec<(Range<usize>, Props<'static>, usize)>,
    pending: Vec<BatchItem<'static>>,
    bookmarks: Vec<BatchItem<'static>>,
    // The optional document set and the number of its required keys.
    pub(super) settings: Option<(usize, usize)>,
    headings: usize,
    anchor: usize,
    omit_cache: bool,
    skip_until: usize,
    seen: usize,
    origins: Vec<(usize, usize)>,
}

fn item(kind: &'static str, props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/body".into());
    item.kind = Some(kind.into());
    item.props = Some(props);
    item
}

// Count the paragraph and its inline adds before assigning replay paths.
// The first plain run can travel with its paragraph. Keep the cache if
// omitting optional marks alone would fit the original body commands.
fn needs_body_room(body: litchi_odt::body::Body<'_>, limit: usize) -> bool {
    let mut packed = 1; // dump declaration
    let mut required = 1;
    let mut outline = 1 + body.contents_ranges().len();
    for p in body.root().children() {
        if p.kind() == Kind::Heading {
            outline += 1;
            continue;
        }
        if p.kind() == Kind::Table {
            // The table add supplies one empty paragraph per cell.
            // Populated cells still need at least one text command.
            let mut cells = 0;
            for row in p.children().filter(|r| r.kind() == Kind::Row) {
                for cell in row.children().filter(|c| c.kind() == Kind::Cell) {
                    if cell.children().any(|part| {
                        part.kind() == Kind::Paragraph && part.children().any(|c| c.kind().is_run())
                    }) {
                        cells += 1;
                    }
                }
            }
            let commands = 1 + cells;
            required += commands;
            packed += commands;
            outline += commands;
            continue;
        }
        if p.kind() != Kind::Paragraph {
            continue;
        }
        outline += 1;
        packed += 1;
        required += 1;
        for (i, child) in p.children().enumerate() {
            match child.kind() {
                Kind::Hyperlink | Kind::Text | Kind::Span => {
                    required += 1;
                    outline += usize::from(child.kind() == Kind::Hyperlink);
                    if i != 0 || child.kind() != Kind::Text {
                        packed += 1;
                    }
                },
                Kind::Footnote | Kind::Endnote | Kind::Bookmark => packed += 1,
                _ => {},
            }
        }
    }
    // Keep room for the headings even when the cached links alone
    // would leave just a handful of commands.
    required > limit && packed.max(outline) > limit
}

impl Plan {
    pub(in crate::batch::dump) fn start(
        node: &Node<'_>,
        warnings: &mut Vec<Error>,
    ) -> Option<Box<Self>> {
        let body = node.as_odt()?.leaf()?.body();
        if body.contents_ranges().len() == 0 {
            return None;
        }
        let limit = crate::transaction::SemanticLimits::default().max_operations();
        let omit_cache = body.len() >= limit && needs_body_room(body, limit);
        let mut plan = Self {
            omit_cache,
            ..Self::default()
        };
        let Ok(parts) = Parts::contents(body) else {
            for ordinal in 1..=body.contents_ranges().len() {
                skipped(warnings, ordinal);
            }
            return Some(Box::new(plan));
        };
        for (i, toc) in parts.view(body).tables_of_contents().enumerate() {
            let ordinal = i + 1;
            let Some(depth) = toc.outline_level().filter(|n| (1..=10).contains(n)) else {
                skipped(warnings, ordinal);
                continue;
            };
            let mut props = Props::new()
                .with(Key::wire("levels"), format!("1-{depth}"))
                .with(Key::wire("pageNumbers"), toc.page_numbers())
                .with(Key::wire("hyperlinks"), toc.links());
            if let Some(title) = toc.title() {
                if title.len() > super::marks::MAX_TEXT {
                    skipped(warnings, ordinal);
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
            if !body.keeps_index_source(toc, ordinal) {
                warnings.push(Error::new(
                    Code::UnsupportedProperty,
                    format!("dump uses standard templates and source settings for the toc at /toc[{ordinal}] and omits custom names, protection and section styles"),
                ));
            }
            plan.indexes.push((toc.range(), props, ordinal));
        }
        plan.indexes.reverse();
        Some(Box::new(plan))
    }

    // Spend fewer commands on short direct runs before sacrificing a
    // heading. Never merge through a mark, a link or a comment endpoint.
    pub(super) fn reserve_headings(
        &self,
        items: &mut Vec<BatchItem<'static>>,
        warnings: &mut Vec<Error>,
    ) {
        let mut excess = (items.len() + self.pending.len() + self.indexes.len())
            .saturating_sub(crate::transaction::SemanticLimits::default().max_operations());
        if excess == 0 {
            return;
        }
        let mut color = false;
        let mut size = false;
        items.dedup_by(|run, paragraph| {
            if excess == 0
                || run.kind.as_deref() != Some("run")
                || paragraph.kind.as_deref() != Some("paragraph")
                || paragraph.parent.as_deref() != Some("/body")
                || !run
                    .parent
                    .as_deref()
                    .is_some_and(|p| p.starts_with("/body/p["))
            {
                return false;
            }
            let Some(props) = &run.props else {
                return false;
            };
            if props
                .iter()
                .any(|(k, _)| !matches!(k.as_str(), "text" | "color" | "size"))
            {
                return false;
            }
            let normalized = crate::batch::inline_text_props(props);
            let Some(text) = normalized
                .get(crate::keys::TEXT)
                .and_then(crate::PropValue::as_text)
            else {
                return false;
            };
            let target = paragraph.props.get_or_insert_default();
            let start = target
                .get(crate::keys::TEXT)
                .and_then(crate::PropValue::as_text)
                .unwrap_or("");
            if start.len() + text.len() > 1024 {
                return false;
            }
            let joined = format!("{start}{text}");
            target.retain(&mut |key, _| key != "text");
            target.push(Key::wire("text"), joined);
            color |= props.get(Key::wire("color")).is_some();
            size |= props.get(Key::wire("size")).is_some();
            excess -= 1;
            true
        });
        for (lost, key) in [(color, "color"), (size, "size")] {
            if lost {
                warnings.push(Error::new(Code::UnsupportedProperty, format!("dump skipped some run {key} formatting to keep the headings within the replay limits")).with_property_wire(key));
            }
        }
    }

    // Called before emitting a body block, with its actual replay ordinals.
    pub(in crate::batch::dump) fn block(
        &mut self,
        node: &Node<'_>,
        paragraphs: usize,
        tables: usize,
        warnings: &mut Vec<Error>,
    ) -> Result<bool> {
        let Some(leaf) = node.as_odt().and_then(|n| n.leaf()) else {
            return Ok(false);
        };
        let start = leaf.range().start;
        if start < self.skip_until {
            return Ok(true);
        }
        while self.indexes.last().is_some_and(|(r, _, _)| r.start < start) {
            let Some((range, mut props, ordinal)) = self.indexes.pop() else {
                break;
            };
            if props.get(Key::wire("count")).is_some() {
                self.origins.push((ordinal, 0));
                self.pending.push(item("toc", props));
                continue;
            }
            if start >= range.end || leaf.kind() != Kind::Paragraph {
                skipped(warnings, ordinal);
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
                skipped(warnings, ordinal);
                continue;
            }
            if self.omit_cache {
                warnings.push(Error::new(Code::UnsupportedElement,
                    format!("dump skipped cached entries of the toc at /toc[{ordinal}] to stay within replay limits")));
                self.skip_until = range.end;
                count = 0;
            }
            props.push(Key::wire("count"), count);
            self.origins.push((ordinal, 0));
            self.pending.push(item("toc", props));
        }
        if start < self.skip_until {
            return Ok(true);
        }
        if leaf.kind() == Kind::Heading {
            self.seen += 1;
            let Some(level) = leaf
                .attribute(Attribute::OutlineLevel)
                .and_then(|n| n.parse::<i64>().ok())
                .filter(|n| (1..=10).contains(n))
            else {
                warnings.push(Error::new(
                    Code::UnsupportedElement,
                    format!("dump skipped the heading at {}", node.positional_path()),
                ));
                return Ok(true);
            };
            let text = super::super::text(node)?;
            if text.len() > super::marks::MAX_TEXT {
                warnings.push(Error::new(
                    Code::UnsupportedElement,
                    format!("dump skipped the heading at {}", node.positional_path()),
                ));
                return Ok(true);
            }
            let lost = leaf.heading_omissions();
            if !lost.is_empty() {
                warnings.push(Error::new(
                    Code::UnsupportedProperty,
                    format!(
                        "dump kept the text and outline level of the heading at {} without its {}",
                        node.positional_path(),
                        lost.join(", ")
                    ),
                ));
            }
            self.origins.push((0, self.seen));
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

pub(super) fn finish(out: &mut Out, required: usize) {
    let Some(mut plan) = out.marks.contents.take() else {
        return metadata::limits::settle_tail(out, required, out.items.len(), None);
    };
    while let Some((_, props, ordinal)) = plan.indexes.pop() {
        if props.get(Key::wire("count")).is_some() {
            plan.origins.push((ordinal, 0));
            plan.pending.push(item("toc", props));
        } else {
            skipped(&mut out.warnings, ordinal);
        }
    }
    let before = out.items.len();
    let mut indexes = crate::transaction::SemanticLimits::default()
        .max_operations()
        .saturating_sub(before + plan.headings);
    // Keep wire order: an empty index and the following heading can
    // share an anchor. Spare slots go to indexes, then to bookmarks.
    for (item, origin) in plan.pending.into_iter().zip(&mut plan.origins) {
        if origin.0 != 0 {
            if indexes == 0 {
                skipped(&mut out.warnings, origin.0);
                *origin = (0, 0);
                continue;
            }
            indexes -= 1;
        }
        out.items.push(item);
    }
    plan.origins.retain(|&pair| pair != (0, 0));
    let count = plan.origins.len() + plan.bookmarks.len();
    out.items.extend(plan.bookmarks);
    metadata::limits::settle_tail(out, required, before, plan.settings);
    let kept = out.items.len().saturating_sub(before);
    for &(toc, heading) in plan.origins.iter().skip(kept) {
        if toc != 0 {
            skipped(&mut out.warnings, toc);
        } else {
            out.warnings.push(Error::new(
                Code::UnsupportedElement,
                format!(
                    "dump skipped the heading at /body/h[{heading}] to stay within replay limits"
                ),
            ));
        }
    }
    if kept < count && count > plan.origins.len() {
        metadata::warn(
            out,
            "dump skipped ODT heading bookmarks to stay within replay limits",
            Some("toc"),
        );
    }
}

fn skipped(warnings: &mut Vec<Error>, ordinal: usize) {
    warnings.push(Error::new(
        Code::UnsupportedElement,
        format!("dump skipped the toc at /toc[{ordinal}]"),
    ));
}
