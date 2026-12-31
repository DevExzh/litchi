//! Resolve the structural owner from the frame span captured by the part scan.
use super::{EmbeddedObject, Kind, Node};

impl<'a> EmbeddedObject<'a> {
    #[doc(hidden)]
    pub fn frame_node(self) -> Option<Node<'a>> {
        let body = self.view.body;
        let start = self.data().frame.start;
        let index = body
            .tree()
            .nodes
            .binary_search_by_key(&start, |n| n.start)
            .ok()?;
        body.node(crate::body::NodeId(index as u32))
            .filter(|node| node.kind() == Kind::Frame && node.range() == self.range())
    }
}
