//! Borrow cell text and its formatting from the same source as a body run.

use super::{ParagraphFormat, Run};
use crate::Package;
use crate::model::provenance::grid::{Grid, Span};

/// One paragraph of a top-level table cell, including an empty cell.
#[derive(Clone, Copy)]
pub struct CellParagraph<'a> {
    source: &'a Package,
    grid: &'a Grid,
    text: &'a str,
    start: usize,
    layout: ParagraphFormat<'a>,
    spans: &'a [Span],
}

impl Package {
    /// Borrow the paragraph at the zero-based table, row, cell and paragraph
    /// positions. Paragraph and run numbers start again in each cell.
    #[must_use]
    pub fn cell_paragraph(
        &self,
        table: usize,
        row: usize,
        cell: usize,
        paragraph: usize,
    ) -> Option<CellParagraph<'_>> {
        let value = self
            .tables()
            .get(table)?
            .rows()
            .get(row)?
            .cells()
            .get(cell)?;
        let range = value.paragraphs().get(paragraph)?.text_range();
        let provenance = self.model().text_provenance();
        let (layout, spans) = provenance.cell_paragraph((table, row, cell), paragraph)?;
        Some(CellParagraph {
            source: self,
            grid: provenance.grid.as_deref()?,
            start: range.start,
            text: value.text().get(range)?,
            layout: ParagraphFormat::retained(layout),
            spans,
        })
    }
}

impl<'a> CellParagraph<'a> {
    /// The text, excluding the paragraph or cell mark.
    #[must_use]
    pub const fn text(self) -> &'a str {
        self.text
    }

    /// The paragraph properties active at the mark.
    #[must_use]
    pub const fn format(self) -> ParagraphFormat<'a> {
        self.layout
    }

    /// Whether both marks carry the same paragraph properties.
    #[must_use]
    pub fn same_format(self, other: CellParagraph<'_>) -> bool {
        std::ptr::eq(self.layout.raw(), other.layout.raw())
            || self.layout.raw() == other.layout.raw()
    }

    /// Number of addressable text runs.
    #[must_use]
    pub const fn run_count(self) -> usize {
        self.spans.len()
    }

    /// The zero-based text run, with the character state active when read.
    #[must_use]
    pub fn run(self, index: usize) -> Option<Run<'a>> {
        let span = self.spans.get(index)?;
        let start = (span.start as usize).checked_sub(self.start)?;
        let end = (span.end as usize).checked_sub(self.start)?;
        let story = self.source.body();
        Some(Run {
            text: self.text.get(start..end)?,
            format: self.grid.character(span.format)?,
            fonts: story.fonts,
            colors: story.colors,
        })
    }
}
