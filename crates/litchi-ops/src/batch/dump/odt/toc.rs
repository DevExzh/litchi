//! Keep the text that a dump without an outline has as the required replay.
//! After it and its marks, restore headings and wrap the cached paragraphs in
//! an index, as far as an estimate shows room. Nothing is replayed for that.
pub(super) mod room;
#[cfg(test)]
mod tests;

use super::{BatchItem, Node, Out, Props, Result, metadata};
use crate::{Code, Error, Key};
use litchi_odt::body::{Attribute, Kind, Parts};
use std::ops::Range;

/// What happens to the lines that an index shows. A refresh makes them again,
/// so they give way first when there is no room for the whole outline.
#[derive(Clone, Copy, Default, PartialEq)]
pub(in crate::batch::dump) enum Cache {
    #[default]
    Keep,
    /// `all`: only if that makes room for the whole outline, because the text
    /// with the lines can replay. Otherwise any part of the outline is a gain.
    Omit { all: bool },
    /// Even without them the text leaves no room, so keep them as plain
    /// text and leave the outline out.
    Only,
}

#[derive(Default)]
pub(in crate::batch::dump) struct Plan {
    indexes: Vec<(Range<usize>, Props<'static>, usize)>,
    pending: Vec<BatchItem<'static>>,
    bookmarks: Vec<BatchItem<'static>>,
    headings: usize,
    anchor: usize,
    cache: Cache,
    /// Whether an index has lines that can be left out.
    cached: bool,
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

impl Plan {
    pub(in crate::batch::dump) fn start(
        node: &Node<'_>,
        cache: Cache,
        warnings: &mut Vec<Error>,
    ) -> Option<Box<Self>> {
        let body = node.as_odt()?.leaf()?.body();
        if body.contents_ranges().len() == 0 {
            return None;
        }
        let mut plan = Self {
            cache,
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
                if !room::takes(&title) {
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

    /// Whether the written body and the outline need another way to treat the
    /// cached lines. `marks` commands follow the body before the outline.
    /// A `crowded` body had too many commands and may have lost notes.
    pub(super) fn next_cache(
        &self,
        items: &[BatchItem<'static>],
        marks: usize,
        crowded: bool,
    ) -> Option<Cache> {
        if !self.cached || self.cache == Cache::Only {
            return None;
        }
        let outline = self.pending.len() + self.indexes.len();
        let wanted = match self.cache {
            Cache::Omit { all: false } => outline.min(1),
            _ => outline,
        };
        let settled = |wanted: usize, marks: usize| {
            let added = &self.pending[..wanted.min(self.pending.len())];
            items.len() + marks + wanted <= operations()
                && room::fitting(items.iter().chain(added), marks) == items.len() + added.len()
        };
        match self.cache {
            // Only the number of commands rules out the text with its lines for
            // sure. The estimate is a bound, so that text may still replay.
            Cache::Keep if crowded || !settled(wanted, marks) => Some(Cache::Omit {
                all: items.len() <= operations(),
            }),
            Cache::Omit { .. } if !settled(wanted, marks) => Some(Cache::Only),
            _ => None,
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
            self.cached = true;
            if matches!(self.cache, Cache::Omit { .. }) {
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
            if !room::takes(&text) {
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

fn operations() -> usize {
    crate::transaction::SemanticLimits::default().max_operations()
}

/// Whether the estimate for a document with an index settles that the commands
/// so far replay. The shared packages of its body need no trial then.
pub(super) fn fits(out: &Out) -> bool {
    out.marks.contents.is_some()
        && out.items.len() <= operations()
        && !out.items.iter().any(large_comment)
        && room::fitting(out.items.iter(), 0) == out.items.len()
}

/// A long field of a comment can reach the patch limit once it is escaped.
fn large_comment(item: &BatchItem<'static>) -> bool {
    let texts = item.props.iter().flat_map(|props| props.iter());
    item.kind.as_deref() == Some("comment")
        && texts
            .filter_map(|(_, value)| value.as_text())
            .map(str::len)
            .sum::<usize>()
            > 64 * 1024
}

/// Append the outline as far as the estimate shows room for it.
pub(super) fn finish(out: &mut Out) {
    let Some(mut plan) = out.marks.contents.take() else {
        return;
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
    let room = match plan.cache {
        Cache::Only => 0,
        _ => operations().saturating_sub(before),
    };
    // Keep wire order: an empty index and the following heading can
    // share an anchor. Spare slots go to indexes, then to bookmarks.
    let mut indexes = room.saturating_sub(plan.headings);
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
    let planned = plan.origins.len();
    plan.origins.retain(|&pair| pair != (0, 0));
    let outline = plan.origins.len();
    let marks = plan.bookmarks.len();
    out.items.extend(plan.bookmarks);
    let kept = match room.min(outline + marks) {
        0 => 0,
        room => room::fitting(out.items[..before + room].iter(), 0).saturating_sub(before),
    };
    out.items.truncate(before + kept);
    // Headers or settings took the room. The lines must stand in for the rest.
    out.marks.cut = plan.cache == Cache::Omit { all: true } && kept < planned;
    let mut headings = Vec::new();
    for &(toc, heading) in plan.origins.iter().skip(kept) {
        if toc != 0 {
            skipped(&mut out.warnings, toc);
        } else {
            headings.push(heading);
        }
    }
    if !headings.is_empty() {
        let mut places: Vec<_> = headings
            .iter()
            .take(3)
            .map(|n| format!("/body/h[{n}]"))
            .collect();
        if headings.len() > places.len() {
            places.push("...".into());
        }
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!(
                "dump skipped {} to stay within replay limits: {}",
                match headings.len() {
                    1 => "1 heading".into(),
                    n => format!("{n} headings"),
                },
                places.join(", ")
            ),
        ));
    }
    if marks > 0 && kept < outline + marks {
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
