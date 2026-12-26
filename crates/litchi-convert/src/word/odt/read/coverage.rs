//! Per-occurrence consumption of elements, scalar text and attributes. Walking
//! the DOM for an index does not consume its descendants.
use super::*;
use std::cell::Cell;
use std::ops::Deref;

pub(super) struct Xml<'a> {
    dom: roxmltree::Document<'a>,
    coverage: Coverage,
}

struct Coverage {
    offsets: Vec<u32>,
    bits: Vec<Cell<u8>>,
}

impl Coverage {
    fn mark(&self, bit: usize) {
        let byte = &self.bits[bit / 8];
        byte.set(byte.get() | 1 << (bit % 8));
    }
    fn marked(&self, bit: usize) -> bool {
        self.bits[bit / 8].get() & (1 << (bit % 8)) != 0
    }
}

impl<'a> Xml<'a> {
    pub(super) fn new(dom: roxmltree::Document<'a>) -> Result<Self> {
        let nodes = dom.descendants().len();
        let count = dom
            .descendants()
            .try_fold(0u32, |at, n| {
                at.checked_add(u32::try_from(1 + n.attributes().len()).ok()?)
            })
            .ok_or_else(|| invalid("ODT source inventory exceeds the addressable size"))?;
        let bytes = (count as usize).div_ceil(8);
        SemanticLimits::DEFAULT
            .check_usize(
                SemanticLimitKind::ContentBytes,
                nodes.saturating_mul(size_of::<u32>()).saturating_add(bytes),
            )
            .map_err(read_error)?;
        let mut at = 0;
        let offsets = dom
            .descendants()
            .map(|n| {
                let start = at;
                at += 1 + n.attributes().len() as u32;
                start
            })
            .collect();
        Ok(Self {
            dom,
            coverage: Coverage {
                offsets,
                bits: vec![Cell::new(0); bytes],
            },
        })
    }
    pub(super) fn bytes(&self) -> usize {
        self.coverage.offsets.capacity() * size_of::<u32>() + self.coverage.bits.capacity()
    }
    pub(super) fn root_element(&self) -> Element<'_> {
        Element {
            raw: self.dom.root_element(),
            coverage: &self.coverage,
        }
    }
    pub(super) fn descendants(&self) -> impl Iterator<Item = Element<'_>> {
        self.root_element().descendants()
    }
    pub(super) fn finish(&self, rec: &mut Recorder<'_>, rendering: &mut Rendering) -> Result<()> {
        for n in self.descendants() {
            let bit = n.bit();
            if n.is_element() {
                if !fidelity::irrelevant_element(n.raw) {
                    if self.coverage.marked(bit) {
                        rendering.odt(n.raw, None);
                    } else {
                        fidelity::unmapped(n.raw, None, rec)?;
                    }
                }
                for (i, a) in n.raw.attributes().enumerate() {
                    if !fidelity::irrelevant_attribute(n.raw, a) {
                        if self.coverage.marked(bit + 1 + i) {
                            rendering.odt(n.raw, Some(a));
                        } else {
                            fidelity::unmapped(n.raw, Some(a), rec)?;
                        }
                    }
                }
            } else if n.is_text()
                && !self.coverage.marked(bit)
                && n.raw.text().is_some_and(|s| !s.trim().is_empty())
                && let Some(parent) = n.raw.parent_element()
            {
                fidelity::unmapped(parent, None, rec)?;
            }
        }
        Ok(())
    }
}

#[derive(Clone, Copy)]
pub(super) struct Element<'a> {
    pub(super) raw: Node<'a, 'a>,
    coverage: &'a Coverage,
}

impl<'a> Deref for Element<'a> {
    type Target = Node<'a, 'a>;
    fn deref(&self) -> &Self::Target {
        &self.raw
    }
}
impl PartialEq for Element<'_> {
    fn eq(&self, other: &Self) -> bool {
        self.raw == other.raw
    }
}
impl Eq for Element<'_> {}
impl<'a> Element<'a> {
    fn wrap(self, raw: Node<'a, 'a>) -> Self {
        Self { raw, ..self }
    }
    fn bit(self) -> usize {
        self.coverage.offsets[self.raw.id().get_usize()] as usize
    }
    pub(super) fn consume(self) -> Self {
        self.coverage.mark(self.bit());
        self
    }
    pub(super) fn is_element(&self) -> bool {
        self.raw.is_element()
    }
    pub(super) fn text(self) -> Option<&'a str> {
        let value = self.raw.text()?;
        self.consume();
        if self.raw.is_element()
            && let Some(text) = self.raw.first_child().filter(Node::is_text)
        {
            self.wrap(text).consume();
        }
        Some(value)
    }
    pub(super) fn children(self) -> impl DoubleEndedIterator<Item = Self> {
        self.raw.children().map(move |n| self.wrap(n))
    }
    pub(super) fn ancestors(self) -> impl Iterator<Item = Self> {
        self.raw.ancestors().map(move |n| self.wrap(n))
    }
    pub(super) fn descendants(self) -> impl Iterator<Item = Self> {
        self.raw.descendants().map(move |n| self.wrap(n))
    }
    pub(super) fn parent(self) -> Option<Self> {
        self.raw.parent().map(|n| self.wrap(n))
    }
    /// The attribute `name` of a namespace, "" being none. Out of line because
    /// it has many callers.
    #[inline(never)]
    pub(super) fn attribute(self, (namespace, name): (&str, &str)) -> Option<&'a str> {
        let (i, a) = self
            .raw
            .attributes()
            .enumerate()
            .find(|(_, a)| a.namespace().unwrap_or("") == namespace && a.name() == name)?;
        if fidelity::mapped_value(self.raw, a) {
            self.coverage.mark(self.bit() + 1 + i);
        }
        Some(a.value())
    }
    // The text/paragraph style decoders exhaustively match the attributes
    // they iterate and issue their own typed loss in the fallback arm.
    pub(super) fn properties(self) -> impl Iterator<Item = roxmltree::Attribute<'a, 'a>> {
        self.consume();
        self.raw.attributes().enumerate().map(move |(i, a)| {
            if fidelity::mapped_value(self.raw, a) {
                self.coverage.mark(self.bit() + 1 + i);
            }
            a
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn reading_one_attribute_does_not_cover_a_sibling_or_an_unvisited_child() {
        let d = parse("<r a='x' b='y'><ignored/></r>").unwrap();
        let root = d.root_element().consume();
        assert_eq!(root.attribute(("", "a")), Some("x"));
        let options = crate::Options::new();
        let mut rec = Recorder::new(&options);
        d.finish(&mut rec, &mut Rendering::default()).unwrap();
        let report = rec.finish(()).report;
        assert_eq!(report.findings().len(), 2);
    }
}
