//! A cheap upper bound on what the publication audit counts.
//!
//! A group of appends is published once, so an excess would surface after the
//! last item and could not name the item that caused it. Appends join a group
//! only while the bound proves that the audit accepts the result.

use xml_minifier::audit::Limits;

use super::super::{MAX_DOCUMENT_NODES, MAX_DOCUMENT_XML_BYTES, MAX_REPLACEMENT_TEXT_BYTES};
use super::{
    Conformance, Edit, NewParagraph, NewRun, Operation, ParagraphTail, paragraph_markup, run_markup,
};

/// Counts that are never below those of the audit.
#[derive(Clone, Copy, Debug, Default)]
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
        let next = self.plus(xml);
        next.holds().then_some(next)
    }

    fn holds(&self) -> bool {
        let limits = Limits::default();
        // Leading text and the end of the document come on top.
        let events = self.marks.saturating_mul(2).saturating_add(2);
        self.bytes <= limits.max_text_bytes()
            && self.equals <= limits.max_attributes()
            && events <= limits.max_events()
    }
}

/// What appends write to the document, known before any of them is staged.
///
/// Sizes add up to that of a document, and
/// [`shares_session`](Self::shares_session) then answers for
/// [`ParagraphAppends::try_push`] and [`ParagraphAppends::try_push_run`].
///
/// [`ParagraphAppends::try_push`]: crate::document::ParagraphAppends::try_push
/// [`ParagraphAppends::try_push_run`]: crate::document::ParagraphAppends::try_push_run
#[derive(Clone, Copy, Debug, Default)]
pub struct AppendSize(AppendBound);

impl AppendSize {
    /// Exactly what `paragraph` takes in a new document, or `None` when an
    /// append would refuse it.
    #[must_use]
    pub fn of_paragraph(paragraph: &NewParagraph) -> Option<Self> {
        let xml = paragraph_markup(Some(b"w"), Conformance::Transitional, paragraph, false).ok()?;
        Some(Self(AppendBound::default().plus(&xml)))
    }

    /// Exactly what `run` takes in a new document, or `None` when an append
    /// would refuse it.
    #[must_use]
    pub fn of_run(run: &NewRun) -> Option<Self> {
        let xml = run_markup(b"w", Conformance::Transitional, run).ok()?;
        Some(Self(AppendBound::default().plus(&xml)))
    }

    /// Any content of at most `text` bytes with `equals` equals signs, and at
    /// most `markup` bytes of tags and references.
    #[must_use]
    pub fn at_most(text: usize, equals: usize, markup: usize) -> Self {
        // No tag or reference is shorter than `<b>`, and no attribute than
        // ` a=""`.
        Self(AppendBound {
            bytes: text.saturating_add(markup),
            equals: equals.saturating_add(markup / 5),
            marks: markup / 3,
        })
    }

    /// The bytes of the markup and its text.
    #[must_use]
    pub const fn bytes(&self) -> usize {
        self.0.bytes
    }

    /// Both together.
    #[must_use]
    pub fn plus(self, other: Self) -> Self {
        Self(AppendBound {
            bytes: self.0.bytes.saturating_add(other.0.bytes),
            equals: self.0.equals.saturating_add(other.0.equals),
            marks: self.0.marks.saturating_add(other.0.marks),
        })
    }

    /// Whether one session takes every append to a document that ends up with
    /// this size. `false` only means that a session may end earlier.
    #[must_use]
    pub fn shares_session(&self) -> bool {
        // Every element has a tag, and all appended markup counts as
        // replacement text.
        self.0.holds()
            && self.0.bytes <= MAX_REPLACEMENT_TEXT_BYTES.min(MAX_DOCUMENT_XML_BYTES)
            && self.0.marks <= MAX_DOCUMENT_NODES
    }
}
