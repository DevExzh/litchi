//! The automatic styles used on master pages belong to the styles part.
use super::{Body, PartsView, Region};
use crate::body::{Kind, Node, NodeId};
use std::ops::Range;

impl Body<'_> {
    /// Whether the styles part might contain a header or footer.
    #[must_use]
    pub fn has_regions(self) -> bool {
        [":header", ":footer"].iter().any(|local| {
            self.styles.split(local).skip(1).any(|tail| {
                tail.starts_with(['>', '/', ' ', '\t', '\n', '\r'])
                    || tail.starts_with("-left")
                    || tail.starts_with("-first")
            })
        })
    }
}

impl<'a> PartsView<'a> {
    pub(in crate::body) fn stories(self) -> Option<Body<'a>> {
        let xml = self.styles_xml();
        let tree = self.parts.stories.get_or_init(|| {
            crate::body::index::build_part(xml, Some(xml), true)
                .ok()
                .map(Box::new)
        });
        Some(tree.as_ref()?.view(xml, Some(xml)))
    }

    pub(in crate::body) fn first_master(self) -> Option<(Range<usize>, usize)> {
        let span = self.parts.masters.first()?.span;
        Some((span.tag(), span.close_start as usize))
    }
}

impl<'a> Region<'a> {
    /// Direct paragraphs and their styled runs, in order. A nested frame,
    /// table, note or annotation owns its text independently.
    pub fn formatting_nodes(self) -> Option<impl Iterator<Item = Node<'a>>> {
        let body = self.view.stories()?;
        let span = self.data().span;
        let nodes = &body.tree.nodes;
        let first = nodes.partition_point(|n| n.start < span.open_end);
        let end = nodes.partition_point(|n| n.start < span.close_start);
        let mut until = 0;
        Some((first..end).filter_map(move |index| {
            let node = body.node(NodeId(index as u32))?;
            if node.range().start < until {
                return None;
            }
            match node.kind() {
                Kind::Paragraph | Kind::Heading | Kind::Span | Kind::Hyperlink => Some(node),
                _ => {
                    until = node.range().end;
                    None
                },
            }
        }))
    }
}
