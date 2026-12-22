//! Source ranges and style references used by ODF chart edits.

use super::Document;

impl<'x> Document<'x> {
    pub(crate) fn children(&self, parent: usize, name: &str) -> impl Iterator<Item = usize> {
        self.elements.iter().enumerate().filter_map(move |(i, e)| {
            (e.parent == Some(parent) && e.qname == name.as_bytes()).then_some(i)
        })
    }

    pub(crate) fn fragment(&self, index: usize) -> &'x [u8] {
        let e = &self.elements[index];
        &self.xml[e.start..e.end]
    }

    pub(crate) fn shared_style(&self, attr: &str, name: &str, mut targets: usize) -> bool {
        for index in 0..self.elements.len() {
            if self.attribute(index, "style:parent-style-name").as_deref() == Some(name) {
                return true;
            }
            if self.attribute(index, attr).as_deref() == Some(name) {
                if targets == 0 {
                    return true;
                }
                targets -= 1;
            }
        }
        false
    }

    pub(crate) fn canonical_prefixes(&self, bindings: &[(&str, &str)]) -> bool {
        self.elements.iter().enumerate().all(|(i, e)| {
            e.declarations.iter().all(|(prefix, uri)| {
                bindings
                    .iter()
                    .all(|&(p, u)| (p != prefix && u != uri) || (i == 0 && p == prefix && u == uri))
            })
        })
    }
}
