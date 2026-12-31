//! Dump headings and outline indexes beside everything else.
//!
//! The finished dump is measured once, by an estimate of its replay. When it
//! has no room for the whole outline, the document is dumped again: without
//! the lines of the index, then without the outline, and at last exactly as
//! without an index. So nothing that such a dump has gives way to the outline.
pub(super) mod room;
#[cfg(test)]
mod tests;

use super::{BatchItem, Node, Out, Props, Result, metadata};
use crate::{Code, Error, Key};
use litchi_odt::body::{Attribute, Kind, Parts};
use std::ops::Range;

/// The ways to dump a document with an index, in the order of trying them.
#[derive(Clone, Copy, Default, PartialEq)]
pub(in crate::batch::dump) enum Cache {
    /// The whole outline, with the lines that the index shows.
    #[default]
    Keep,
    /// Without those lines, because a refresh makes them again. `all`: only
    /// if the whole outline fits then. Otherwise any part of it is a gain,
    /// because the text with the lines has too many commands to replay.
    Omit { all: bool },
    /// Without the outline, but its lines are in the text. `last`: the dump
    /// without an index has no more room, so take this one.
    Only { last: bool },
    /// Publish long, independent text after the comments. Keep the
    /// previous charge for the comparison if this also runs out of space.
    Late { rival: usize },
    /// The same commands as without an index, with the checks of their own.
    /// `rival` is the charge of the dump before, to compare the body with.
    Main { rival: usize },
}

#[derive(Default)]
pub(in crate::batch::dump) struct Plan {
    indexes: Vec<(Range<usize>, Props<'static>, usize)>,
    pending: Vec<BatchItem<'static>>,
    bookmarks: Vec<BatchItem<'static>>,
    pub(super) late: Vec<(String, String)>,
    // Pending command, heading path and source of its inline children.
    rich: Vec<(usize, String, crate::format::odt::BlockRef)>,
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

    /// Body headings and indexes preceding the next deferred block.
    pub(super) fn position(&self) -> (usize, usize) {
        (self.headings, self.pending.len() - self.headings)
    }

    /// Whether leaving out the lines of an index is still to be tried.
    pub(super) fn can_omit(&self) -> bool {
        self.cached && self.cache == Cache::Keep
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
            let mut lost = leaf.heading_omissions();
            if matches!(self.cache, Cache::Keep | Cache::Omit { .. })
                // Field results may have no addressable run. Preserve
                // the entire plain title when their positions are unknown.
                && !lost.contains(&"fields or other inline content")
                // Word wraps note references in styled spans. The body
                // index exposes the note at the heading's insertion point.
                && leaf.children().any(|n| {
                    matches!(n.kind(), Kind::Footnote | Kind::Endnote | Kind::Frame)
                })
                && let Some(source) = node.as_odt().and_then(|n| n.block_ref())
            {
                self.rich.push((
                    self.pending.len(),
                    format!("/body/h[{}]", self.headings + 1),
                    source,
                ));
                lost.retain(|kind| !matches!(*kind, "notes" | "pictures or frames"));
            }
            if !lost.is_empty()
                && !matches!(
                    self.cache,
                    Cache::Main { .. } | Cache::Late { .. } | Cache::Only { .. }
                )
            {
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
                if index_target(&name) {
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

pub(super) fn index_target(name: &str) -> bool {
    name.len() <= super::marks::MAX_TEXT
        && (name.starts_with("_Toc") || name.starts_with("__RefHeading__"))
}

fn operations() -> usize {
    crate::transaction::SemanticLimits::default().max_operations()
}

/// A field of a comment can reach the patch limit once it is escaped.
pub(super) fn large_comment(item: &BatchItem<'static>) -> bool {
    let texts = item.props.iter().flat_map(|props| props.iter());
    item.kind.as_deref() == Some("comment")
        && !texts
            .filter_map(|(_, value)| value.as_text())
            .all(room::takes)
}

/// Append the outline as far as the estimate shows room for it, and decide
/// whether to dump the document in another way.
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
    // Only a paragraph with one plain text child can wait. A comment
    // starting elsewhere might still depend on its run boundary.
    if let Cache::Late { rival } = plan.cache {
        if plan.late.is_empty()
            || out.items.iter().any(|item| {
                item.props
                    .as_ref()
                    .is_some_and(|p| p.get(Key::wire("endParagraph")).is_some())
            })
        {
            out.marks.retry = Some(Cache::Main { rival });
            return;
        }
        for (path, text) in plan.late {
            let mut rest = text.as_str();
            while !rest.is_empty() {
                if out.items.len() >= operations() {
                    out.marks.retry = Some(Cache::Main { rival });
                    return;
                }
                let (part, tail) = rest.split_at(rest.floor_char_boundary(1024));
                out.add(
                    &path,
                    super::ElementKind::Run,
                    Props::new().with(Key::wire("text"), part.to_owned()),
                );
                rest = tail;
            }
        }
    }
    let before = out.items.len();
    let (cache, cached) = (plan.cache, plan.cached);
    let room = match cache {
        Cache::Main { .. } | Cache::Late { .. } | Cache::Only { .. } => 0,
        _ => operations().saturating_sub(before),
    };
    // Keep wire order: an empty index and the following heading can
    // share an anchor. Spare slots go to indexes, then to bookmarks.
    let mut indexes = room.saturating_sub(plan.headings);
    plan.rich.reverse();
    for (index, (item, origin)) in plan.pending.into_iter().zip(&mut plan.origins).enumerate() {
        if origin.0 != 0 {
            if indexes == 0 {
                skipped(&mut out.warnings, origin.0);
                *origin = (0, 0);
                continue;
            }
            indexes -= 1;
        }
        if plan.rich.last().is_some_and(|e| e.0 == index)
            && let Some((_, path, source)) = plan.rich.pop()
        {
            out.marks.blocks.heading(source, path, out.items.len());
        }
        out.items.push(item);
    }
    let planned = plan.origins.len();
    plan.origins.retain(|&pair| pair != (0, 0));
    let outline = plan.origins.len();
    let marks = plan.bookmarks.len();
    out.items.extend(plan.bookmarks);
    out.items.truncate(before + room.min(outline + marks));
    let fitting = match cache {
        Cache::Main { .. } | Cache::Only { last: true } => before,
        _ => room::fitting(&out.items),
    };
    let kept = fitting.saturating_sub(before);
    let complete = match cache {
        // Without cached lines, any part of the outline is a gain.
        Cache::Keep => !cached || kept >= planned,
        Cache::Omit { .. } => kept >= planned,
        Cache::Only { .. } | Cache::Late { .. } | Cache::Main { .. } => true,
    };
    let all = before <= operations();
    let large = out.items.iter().any(large_comment);
    let whole = all && fitting >= before && complete && !large;
    out.items.truncate(before + kept);
    out.marks.blocks.outline = before..before + kept.min(outline);
    if !whole {
        out.marks.retry = match cache {
            // The text with the lines has at least as many commands without
            // an outline. Above the limit, that dump could not replay.
            Cache::Keep if cached || !all => Some(Cache::Omit { all }),
            Cache::Omit { all: false } if kept > 0 => None,
            Cache::Keep | Cache::Omit { .. } => Some(Cache::Only { last: false }),
            Cache::Only { last: false }
                if !large
                    && before < operations()
                    && out.marks.published > 0
                    && out.marks.blocks.is_empty() =>
            {
                Some(Cache::Late {
                    rival: room::charge(&out.items),
                })
            },
            Cache::Late { rival } => Some(Cache::Main { rival }),
            Cache::Only { last: false } => Some(Cache::Main {
                rival: if all && !large {
                    room::charge(&out.items)
                } else {
                    usize::MAX
                },
            }),
            Cache::Only { last: true } | Cache::Main { .. } => None,
        };
    }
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
