//! Source ranges requested by find and replace. Ordinary reads keep no copy
//! of the decoded text or its token boundaries.

use crate::edit::StoryId;
use std::ops::Range;

/// The native location of text outside ordinary body runs. All indices start at zero.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TextLocation {
    /// Outer cell and its paragraph and run, or the contents of an inner table.
    Cell((usize, usize, usize), Option<(usize, usize)>),
    /// Header, footer, footnote or endnote, including its tables and drawings.
    Story(StoryId),
    /// Body shape by its position among shapes.
    Shape(usize),
    /// Body text box by its position among legacy text boxes.
    Legacy(usize),
    /// Text inside a group of drawings.
    Drawing,
}

#[derive(Debug, Clone)]
pub(crate) struct Span {
    pub(crate) source: Range<usize>,
    pub(crate) text: Range<usize>,
    pub(crate) group: usize,
    pub(crate) location: TextLocation,
    pub(crate) revised: bool,
}

#[derive(Debug, Clone, Default)]
pub(crate) struct Capture {
    pub(crate) text: String,
    pub(crate) spans: Vec<Span>,
    pub(crate) group: usize,
    pub(crate) next: usize,
    /// Inner cell terminator and the runs emitted while its cell was open.
    pub(crate) nested: Vec<(usize, Range<usize>)>,
    pub(crate) deleted: bool,
    pub(crate) revised: bool,
    pub(crate) groups: Vec<(bool, bool)>,
    /// Source copies under the same shape's legacy result, by text offset.
    pub(crate) copies: Vec<(usize, Option<Range<usize>>)>,
}

impl crate::raw::Tree<'_> {
    pub(crate) fn take_search(&mut self) -> Capture {
        *self.text_provenance.search.take().unwrap_or_default()
    }
}
