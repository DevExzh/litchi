//! A cheap upper bound on what the publication audit counts.
//!
//! A group of appends is published once, so an excess would surface after the
//! last item and could not name the item that caused it. Appends join a group
//! only while the bound proves that the audit accepts the result.

use xml_minifier::audit::Limits;

use super::{Edit, Operation, ParagraphTail};

/// Counts that are never below those of the audit.
#[derive(Clone, Copy, Default)]
pub(crate) struct AppendBound {
    bytes: usize,
    /// Every attribute has an equals sign.
    equals: usize,
    /// An event is a piece of markup, an entity reference or the text after
    /// one of these.
    marks: usize,
}

impl AppendBound {
    /// The bound of the projected document with the appends staged so far.
    pub(crate) fn new(edit: &Edit, tail: &ParagraphTail) -> Self {
        let mut bound = Self::default().plus(edit.projected.xml_bytes());
        for operation in &edit.operations[tail.first_operation..] {
            if let Operation::InsertParagraphFragment { xml, .. } = operation {
                bound = bound.plus(xml);
            }
        }
        bound
    }

    fn plus(self, xml: &[u8]) -> Self {
        let count = |wanted: u8| xml.iter().filter(|byte| **byte == wanted).count();
        Self {
            bytes: self.bytes.saturating_add(xml.len()),
            equals: self.equals.saturating_add(count(b'=')),
            marks: self.marks.saturating_add(count(b'<') + count(b'&')),
        }
    }

    /// The bound with `xml` added, while it stays within the audit's limits.
    pub(super) fn with(&self, xml: &[u8]) -> Option<Self> {
        let limits = Limits::default();
        let next = self.plus(xml);
        // Leading text and the end of the document come on top.
        let events = next.marks.saturating_mul(2).saturating_add(2);
        (next.bytes <= limits.max_text_bytes()
            && next.equals <= limits.max_attributes()
            && events <= limits.max_events())
        .then_some(next)
    }
}
