//! Resolve ODF marker names and paragraph positions once per body.
use super::{Body, Kind, Node, NodeId, Ns, Placement, Result, invalid, xml};
use crate::body::{lookup, names::sort_names};
use std::ops::Range;

#[derive(Debug, Default)]
pub(in crate::body) struct Index {
    names: Vec<(Box<str>, u32)>,
    ends: Vec<(Box<str>, u32)>,
    ids: std::collections::HashMap<u32, u32>,
    nodes: Vec<(u32, u32)>,
    paragraphs: Vec<u32>,
    runs: Vec<(u32, u32)>,
    next: u32,
}

fn numeric(name: &str) -> Option<u32> {
    if name.starts_with('+') || name.len() > 1 && name.starts_with('0') {
        return None;
    }
    name.parse().ok()
}

fn find(pairs: &[(u32, u32)], key: u32) -> Option<u32> {
    let i = pairs.binary_search_by_key(&key, |pair| pair.0).ok()?;
    Some(pairs[i].1)
}

impl Index {
    fn build(body: Body<'_>) -> Box<Self> {
        let mut index = Box::<Self>::default();
        for node in body.nodes() {
            let id = node.id().0;
            match node.kind() {
                Kind::Annotation => {
                    let name = node.raw_attribute(Ns::Office, "name").unwrap_or_default();
                    // Writer uses arbitrary names. Reserve numeric names first
                    // so inserting a reply never renumbers an existing thread.
                    if let Some(number) = numeric(&name) {
                        index.ids.entry(number).or_insert(id);
                    }
                    index.names.push((name.into_owned().into_boxed_str(), id));
                },
                Kind::Paragraph if node.parent().map(Node::id) == Some(NodeId::BODY) => {
                    index.paragraphs.push(id)
                },
                kind if kind.is_run() => {
                    if let Some(parent) = node.parent()
                        && parent.kind().holds_runs()
                    {
                        index.runs.push((parent.id().0, id));
                    }
                },
                _ => {},
            }
        }
        index.runs.sort_unstable();
        let mut next = 1;
        for (name, node) in &mut index.names {
            // A non-numeric name should keep its ID across unrelated edits.
            // Use the high half for named comments, with a free ID on
            // collision. The original name remains the reply target in XML.
            let candidate = numeric(name).or_else(|| {
                (!name.is_empty()).then(|| {
                    // FNV-1a on the UTF-8 bytes, independent of the host.
                    name.bytes().fold(0x811c9dc5_u32, |h, b| {
                        (h ^ u32::from(b)).wrapping_mul(0x01000193)
                    }) | (1 << 31)
                })
            });
            let id = match candidate {
                Some(number) if *index.ids.entry(number).or_insert(*node) == *node => number,
                _ => {
                    while index.ids.contains_key(&next) {
                        next += 1;
                    }
                    index.ids.insert(next, *node);
                    next
                },
            };
            index.nodes.push((*node, id));
            *node = id;
        }
        index.next = index.free(next);
        sort_names(&mut index.names);
        for (i, (_, range)) in body.tree().comment_ends.iter().enumerate() {
            let tag = &body.content()[range.start as usize..range.end as usize];
            if let Some(name) = xml::attribute(tag, body.prefixes(), Ns::Office, "name") {
                index
                    .ends
                    .push((name.into_owned().into_boxed_str(), i as u32));
            }
        }
        sort_names(&mut index.ends);
        index
    }

    pub(super) fn free(&self, mut next: u32) -> u32 {
        while self.ids.contains_key(&next) {
            next += 1;
        }
        next
    }
    fn runs(&self, parent: u32) -> &[(u32, u32)] {
        let start = self.runs.partition_point(|r| r.0 < parent);
        let rest = &self.runs[start..];
        &rest[..rest.partition_point(|r| r.0 == parent)]
    }
}

impl<'a> Body<'a> {
    pub(super) fn comments(self) -> &'a Index {
        self.tree().comments.get_or_init(|| Index::build(self))
    }

    /// The source comment with this identifier.
    #[must_use]
    pub fn comment(self, id: u32) -> Option<Node<'a>> {
        self.node(NodeId(*self.comments().ids.get(&id)?))
    }

    pub(super) fn next_comment(self) -> u32 {
        self.comments().next
    }

    /// A one-based body paragraph used by a range endpoint.
    #[must_use]
    pub fn comment_paragraph(self, number: usize) -> Option<Node<'a>> {
        self.node(NodeId(
            *self.comments().paragraphs.get(number.checked_sub(1)?)?,
        ))
    }
}

impl<'a> Node<'a> {
    /// Numeric identifier for this comment in its source document.
    #[must_use]
    pub fn comment_id(self) -> Option<u32> {
        find(&self.body().comments().nodes, self.id().0)
    }

    /// Numeric identifier of the comment this one answers.
    #[must_use]
    pub fn parent_comment_id(self) -> Option<u32> {
        let name = self.answered_comment()?;
        lookup(&self.body().comments().names, &name)
    }

    pub(in crate::body::edit) fn comment_end(self) -> Option<(Node<'a>, Range<usize>)> {
        let body = self.body();
        let name = self.raw_attribute(Ns::Office, "name")?;
        let i = lookup(&body.comments().ends, &name)?;
        let (parent, range) = &body.tree().comment_ends[i as usize];
        let range = range.start as usize..range.end as usize;
        if range.start < self.range().end {
            return None;
        }
        Some((body.node(NodeId(*parent))?, range))
    }

    /// Runs preceding the start marker.
    #[must_use]
    pub fn comment_start_run(self) -> Option<usize> {
        Some(self.parent()?.runs_before(self.range().start))
    }

    /// The number of runs before the end and, for a different body
    /// paragraph, that paragraph's one-based position.
    #[must_use]
    pub fn comment_range_end(self) -> Option<(usize, Option<usize>)> {
        let (parent, range) = self.comment_end()?;
        if range.start == self.range().end {
            return None;
        }
        let paragraph = (self.parent()?.id() != parent.id()).then(|| {
            self.body()
                .comments()
                .paragraphs
                .binary_search(&parent.id().0)
                .map_or(0, |i| i + 1)
        });
        Some((parent.runs_before(range.start), paragraph))
    }

    fn runs_before(self, offset: usize) -> usize {
        let body = self.body();
        body.comments()
            .runs(self.id().0)
            .partition_point(|&(_, id)| body.tree().nodes[id as usize].start < offset as u32)
    }

    /// Number of runs available as comment boundaries.
    #[must_use]
    pub fn comment_runs(self) -> usize {
        self.body().comments().runs(self.id().0).len()
    }

    pub(super) fn boundary(self, count: usize) -> Result<Placement> {
        let runs = self.body().comments().runs(self.id().0);
        if let Some(&(_, id)) = runs.get(count) {
            return Ok(Placement::Before(NodeId(id)));
        }
        if count == runs.len() {
            return Ok(Placement::End);
        }
        Err(invalid("the ODT paragraph has fewer runs than requested"))
    }
}
