//! The automatic styles used on master pages belong to the styles part.
use super::{Body, PartsView, Region};
use crate::body::{Kind, Node, NodeId, xml};
use std::ops::Range;

impl Body<'_> {
    /// Whether the styles part might contain a header or footer.
    #[must_use]
    pub fn has_regions(self) -> bool {
        // `:header-style` in a page layout does not make a header.
        for name in [b":header", b":footer"] {
            let mut rest = self.styles.as_bytes();
            while let Some(at) = find(rest, name) {
                rest = &rest[at + name.len()..];
                if matches!(rest, [b'>' | b'/' | b' ' | b'\t' | b'\n' | b'\r', ..])
                    || rest.starts_with(b"-left")
                    || rest.starts_with(b"-first")
                {
                    return true;
                }
            }
        }
        false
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

#[inline(never)]
fn find(xml: &[u8], name: &[u8]) -> Option<usize> {
    memchr::memmem::find(xml, name)
}

/// The bytes of `text` other than line breaks.
#[inline(never)]
fn visible(text: &str) -> usize {
    text.split(['\n', '\u{b}']).map(str::len).sum()
}

/// The node at `index` when it formats text outside of the nested content that
/// ends at `until`.
#[inline(never)]
fn formatting_node<'a>(body: Body<'a>, index: usize, until: &mut usize) -> Option<Node<'a>> {
    let node = body.node(NodeId(index as u32))?;
    if node.range().start < *until {
        return None;
    }
    match node.kind() {
        Kind::Paragraph | Kind::Heading | Kind::Span | Kind::Hyperlink => Some(node),
        _ => {
            *until = node.range().end;
            None
        },
    }
}

impl<'a> Region<'a> {
    fn node_range(self, body: Body<'a>) -> Range<usize> {
        let span = self.data().span;
        let nodes = &body.tree.nodes;
        nodes.partition_point(|n| n.start < span.open_end)
            ..nodes.partition_point(|n| n.start < span.close_start)
    }

    /// Sections in this header or footer, including nested sections.
    #[doc(hidden)]
    pub fn sections(self) -> Option<impl Iterator<Item = Node<'a>>> {
        let body = self.view.stories()?;
        Some(
            self.node_range(body)
                .filter_map(move |i| body.node(NodeId(i as u32)))
                .filter(|n| n.kind() == Kind::Section),
        )
    }

    /// Direct paragraphs and their styled runs, in order. A nested frame,
    /// table, note or annotation owns its text independently.
    pub fn formatting_nodes(self) -> Option<impl Iterator<Item = Node<'a>>> {
        let body = self.view.stories()?;
        let mut until = 0;
        Some(
            self.node_range(body)
                .filter_map(move |index| formatting_node(body, index, &mut until)),
        )
    }

    /// Whether the region holds tracked changes, tables or lists, whose own
    /// formatting an update of its paragraphs would not reach.
    #[must_use]
    pub fn has_foreign_formatting(self) -> bool {
        let names: [&[u8]; 4] = [b":change-", b":tracked-changes", b":table", b":list>"];
        names
            .iter()
            .any(|name| find(self.xml().as_bytes(), name).is_some())
    }

    /// The text with a line feed between paragraphs and U+000B for each line
    /// break inside one, the form a new header or footer takes. Paragraphs of
    /// lists and tables become direct ones.
    ///
    /// # Errors
    ///
    /// Returns an error when the region's markup cannot be read.
    pub fn paragraph_text(self) -> litchi_core::Result<String> {
        let whole = self.text()?;
        let mut out = String::with_capacity(whole.len());
        let nodes = self.formatting_nodes().into_iter().flatten();
        for (index, node) in nodes
            .filter(|node| matches!(node.kind(), Kind::Paragraph | Kind::Heading))
            .enumerate()
        {
            if index > 0 {
                out.push('\n');
            }
            out.push_str(&xml::spell_breaks(&node.text()?, '\n', "\u{b}"));
        }
        // `text` leaves out an empty paragraph at either end, so only the
        // visible text tells whether a list or table holds some of it.
        Ok(if visible(&out) == visible(&whole) {
            out
        } else {
            whole
        })
    }
}
