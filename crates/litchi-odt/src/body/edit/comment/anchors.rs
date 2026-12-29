//! Resolve ODF marker names and paragraph positions once per body.
use super::{Body, Kind, Node, NodeId, Ns, Placement, Result, invalid, xml};
use crate::body::{lookup, names::sort_names};
use std::ops::Range;
use std::sync::OnceLock;

pub(in crate::body) type RunIndex = OnceLock<Vec<(u32, OnceLock<Boundaries>)>>;

#[derive(Debug, Default)]
pub(in crate::body) struct Boundaries {
    // Run identity and the last content byte before that insertion.
    runs: Vec<(u32, usize)>,
    end: usize,
}

#[derive(Debug, Default)]
pub(in crate::body) struct Index {
    names: Vec<(Box<str>, u32)>,
    ends: Vec<(Box<str>, u32)>,
    ids: std::collections::HashMap<u32, u32>,
    nodes: Vec<(u32, u32)>,
    paragraphs: Vec<u32>,

    reserved: OnceLock<Vec<u32>>,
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
                _ => {},
            }
        }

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
}
/// Annotation names also belong to headers, footers and excluded stories.
/// Reserve numeric references even if their original target has gone.
fn inventory(body: Body<'_>) -> Vec<u32> {
    use quick_xml::events::Event;
    let mut held = Vec::new();
    for part in [body.content(), body.styles] {
        if memchr::memmem::find(part.as_bytes(), b":annotation").is_none() {
            continue;
        }
        let mut reader = quick_xml::Reader::from_str(part);
        while let Ok(event) = reader.read_event() {
            let tag = match event {
                Event::Start(t) | Event::Empty(t) => t,
                Event::Eof => break,
                _ => continue,
            };
            if !matches!(tag.local_name().as_ref(), b"annotation" | b"annotation-end") {
                continue;
            }
            let start = tag.as_ptr() as usize - part.as_ptr() as usize - 1;
            if let Some(end) = xml::tag_end(part.as_bytes(), start) {
                for (key, value) in xml::attributes(&part[start..end]) {
                    if matches!(
                        xml::tag_name_local(key.as_bytes()),
                        b"name" | b"parent-name"
                    ) && let Some(id) = numeric(&xml::unescape(value))
                    {
                        held.push(id);
                    }
                }
            }
        }
    }
    held.sort_unstable();
    held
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

    pub(super) fn reserved(self, id: u32) -> bool {
        self.comments()
            .reserved
            .get_or_init(|| inventory(self))
            .binary_search(&id)
            .is_ok()
    }

    pub(super) fn free(self, mut id: u32) -> u32 {
        while self.comments().ids.contains_key(&id) || self.reserved(id) {
            id += 1;
        }
        id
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
        if self.kind() != Kind::Annotation || self.body().has_rebound_prefixes() {
            return None;
        }
        self.raw_attribute(Ns::Office, "name")
            .as_deref()
            .and_then(numeric)
            .or_else(|| find(&self.body().comments().nodes, self.id().0))
    }

    /// Numeric identifier of the comment this one answers.
    #[must_use]
    pub fn parent_comment_id(self) -> Option<u32> {
        let name = self.answered_comment()?;
        lookup(&self.body().comments().names, &name)
    }

    pub(in crate::body::edit) fn comment_end(self) -> Option<(Node<'a>, Range<usize>)> {
        let body = self.body();
        if body.has_rebound_prefixes() {
            return None;
        }
        let name = self.raw_attribute(Ns::Office, "name")?;
        let markers = &body.tree().comment_ends;
        let first = markers.partition_point(|(_, r)| (r.start as usize) < self.range().end);
        let mut marker = markers.get(first)?;
        if xml::attribute(
            &body.content()[marker.1.start as usize..marker.1.end as usize],
            body.prefixes(),
            Ns::Office,
            "name",
        )
        .as_deref()
            != Some(&*name)
        {
            marker = &markers[lookup(&body.comments().ends, &name)? as usize];
        }
        let (parent, range) = marker;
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
        // Most paragraphs have few runs. A bounded scan avoids building
        // an index for a single point, even in a long document.
        let mut count = 0;
        for (i, child) in self.children().enumerate() {
            if child.range().start >= offset {
                return count;
            }
            if i == 12 {
                return self.boundaries().runs.partition_point(|&(id, _)| {
                    self.body().tree().nodes[id as usize].start < offset as u32
                });
            }
            count += usize::from(child.kind().is_run());
        }
        count
    }

    fn boundaries(self) -> &'a Boundaries {
        let parents = self.body().tree().comment_runs.get_or_init(|| {
            let mut list = Vec::new();
            for p in self.body().nodes().filter(|p| p.kind().holds_runs()) {
                list.push((p.id().0, OnceLock::new()));
            }
            list
        });
        let Ok(i) = parents.binary_search_by_key(&self.id().0, |p| p.0) else {
            static EMPTY: Boundaries = Boundaries {
                runs: Vec::new(),
                end: 0,
            };
            return &EMPTY;
        };
        parents[i].1.get_or_init(|| {
            let mut result = Boundaries::default();
            for child in self.children() {
                if child.kind().is_run() {
                    result.runs.push((child.id().0, result.end));
                }
                if child.kind() != Kind::Annotation && child.kind() != Kind::Bookmark {
                    result.end = result.end.max(child.range().end);
                }
            }
            result
        })
    }

    fn at_boundary(self, count: usize, offset: usize) -> bool {
        let map = self.boundaries();
        offset >= map.runs.get(count).map_or(map.end, |run| run.1)
    }

    /// Whether the start can be replayed before the next run, and the
    /// source prefix preceding a replayable end in its paragraph.
    #[doc(hidden)]
    #[must_use]
    pub fn replay_boundaries(
        self,
        start: usize,
        end: Option<usize>,
    ) -> (bool, Option<Range<usize>>) {
        let aligned = self
            .parent()
            .is_some_and(|p| p.at_boundary(start, self.range().start));
        let closes = end.and_then(|n| {
            let (p, r) = self.comment_end()?;
            p.at_boundary(n, r.start).then(|| p.range().start..r.start)
        });
        (aligned, closes)
    }

    /// Number of runs available as comment boundaries.
    #[must_use]
    pub fn comment_runs(self) -> usize {
        self.boundaries().runs.len()
    }

    pub(super) fn boundary(self, count: usize) -> Result<Placement> {
        let runs = &self.boundaries().runs;
        if let Some(&(id, _)) = runs.get(count) {
            return Ok(Placement::Before(NodeId(id)));
        }
        if count == runs.len() {
            return Ok(Placement::End);
        }
        Err(invalid("the ODT paragraph has fewer runs than requested"))
    }
}
