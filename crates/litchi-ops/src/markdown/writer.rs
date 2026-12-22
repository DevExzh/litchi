//! The low-level Markdown writer for word-processing content: the
//! `view::document` elements, reporting the typed
//! [`Error`](crate::Error).
//!
//! See the [module documentation](super) for typed refusals.

use litchi_core::Metadata;
use litchi_markdown::{MarkdownOptions, TableStyle, escape};

#[cfg(feature = "doc")]
use super::doc::DocContext;
#[cfg(feature = "docx")]
use super::docx::{PackageContext, ParagraphProjection, RunObject, RunPiece, RunProjection};
#[cfg(any(feature = "doc", feature = "docx"))]
use super::inline::EmbeddedImage;
#[cfg(any(feature = "doc", feature = "rtf"))]
use super::inline::NoteKey;
#[cfg(any(feature = "doc", feature = "rtf"))]
use super::inline::Piece;
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
use super::inline::escape_html_attribute;
#[cfg(feature = "rtf")]
use super::rtf::RtfContext;
use super::{invariant, unrepresentable};
use crate::Result;
use crate::view::document::{Paragraph, Run, Table};

const MANUAL_LINE_BREAKS: [char; 3] = ['\n', '\x0b', '\u{2028}'];

/// Information about a detected list item.
#[derive(Debug, Clone)]
pub(crate) struct ListItemInfo {
    /// The type of list
    list_type: ListType,
    /// The nesting level (0 = top level)
    level: usize,
    /// The marker text (e.g., "1.", "-", "*")
    marker: String,
    /// The content after the marker
    content: String,
    /// Byte offset at which content begins in the original paragraph text.
    content_start: usize,
    /// Whether owner metadata or literal text identified the list.
    origin: ListOrigin,
    /// Explicit marker column for DOC and ODT. DOCX uses rendered parents
    /// and textual fallback uses the configured indentation.
    indent: Option<usize>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ListOrigin {
    Semantic,
    Text,
}

/// Types of lists supported.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ListType {
    /// Ordered list (numbered)
    Ordered,
    /// Unordered list (bulleted)
    Unordered,
    /// A label CommonMark has no list marker for, written as literal text
    #[cfg(any(feature = "doc", feature = "docx", feature = "odt"))]
    Label,
}

/// Block semantics that CommonMark can represent without inferring content.
#[derive(Debug, PartialEq, Eq)]
enum ParagraphBlock {
    Normal,
    Quote,
    #[cfg_attr(
        not(feature = "docx"),
        expect(dead_code, reason = "only DOCX exposes code paragraph styles")
    )]
    Code(String),
}

impl ListItemInfo {
    #[cfg(any(feature = "doc", feature = "docx", feature = "odt"))]
    pub(crate) fn bullet(level: usize) -> Self {
        Self {
            list_type: ListType::Unordered,
            level,
            marker: "-".to_owned(),
            content: String::new(),
            content_start: 0,
            origin: ListOrigin::Semantic,
            indent: None,
        }
    }

    #[cfg(any(feature = "doc", feature = "docx", feature = "odt"))]
    pub(crate) fn ordered(level: usize, marker: String) -> Self {
        Self {
            list_type: ListType::Ordered,
            level,
            marker,
            content: String::new(),
            content_start: 0,
            origin: ListOrigin::Semantic,
            indent: None,
        }
    }
}

impl ListItemInfo {
    #[cfg(feature = "odt")]
    pub(crate) fn odt(
        label: litchi_odt::elements::text::ListLabel,
        heading: bool,
        levels: &mut Vec<(usize, Option<u32>)>,
        indent: usize,
    ) -> Self {
        let level = label.level.saturating_sub(1);
        let prior = levels.get(level).and_then(|(_, value)| *value);
        levels.truncate(level);
        let marker = label.plain_marker().trim_end();
        // A restart must stay inside its parent item, even when written
        // literally. Use the nearest native parent's text column.
        let spaces = levels.last().map_or(0, |(column, _)| *column);
        let literal = || {
            let mut item = Self::labeled(format!("{marker} "));
            item.indent = Some(spaces);
            item
        };
        // CommonMark parsers can exhaust their block nesting limit after
        // nine lists and their nine open items.
        if !heading && levels.len() == level && level < 9 {
            let (mut item, width, value) = if label.bullet {
                (Self::bullet(level), 2, None)
            } else if let Some(n) = marker.strip_suffix(['.', ')'])
                && (1..=9).contains(&n.len())
                && n.bytes().all(|b| b.is_ascii_digit())
                && let Ok(value) = n.parse::<u32>()
                && prior.is_none_or(|previous| value == previous + 1)
            {
                (
                    Self::ordered(level, marker.to_owned()),
                    marker.len() + 1,
                    Some(value),
                )
            } else {
                // A literal paragraph splits a list at an explicit restart.
                return literal();
            };
            item.indent = Some(spaces);
            levels.push((spaces.saturating_add(indent.max(width)), value));
            return item;
        }
        literal()
    }

    /// The item with its marker `spaces` columns in from the margin.
    #[cfg(feature = "doc")]
    pub(crate) fn indented(mut self, spaces: usize) -> Self {
        self.indent = Some(spaces);
        self
    }

    /// The text of the item's Markdown marker.
    #[cfg(feature = "doc")]
    pub(crate) fn marker_text(&self) -> &str {
        match self.list_type {
            ListType::Unordered => "-",
            _ => &self.marker,
        }
    }

    /// A list item whose label is written as literal text in front of the
    /// paragraph, without list indentation.
    #[cfg(any(feature = "doc", feature = "docx", feature = "odt"))]
    pub(crate) fn labeled(label: String) -> Self {
        Self {
            list_type: ListType::Label,
            level: 0,
            marker: label,
            content: String::new(),
            content_start: 0,
            origin: ListOrigin::Semantic,
            indent: None,
        }
    }
}

/// Information about cell span (colspan and rowspan) for HTML rendering.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct CellSpan {
    /// Number of columns this cell spans (horizontal merge)
    colspan: usize,
    /// Number of rows this cell spans (vertical merge)
    rowspan: usize,
    /// Whether this cell should be skipped in rendering (it's covered by a merge)
    skip: bool,
}

impl CellSpan {
    /// Create a new cell span with default values (no merge).
    fn new() -> Self {
        Self {
            colspan: 1,
            rowspan: 1,
            skip: false,
        }
    }

    /// Create a cell span that should be skipped.
    fn skipped() -> Self {
        Self {
            colspan: 1,
            rowspan: 1,
            skip: true,
        }
    }
}

#[derive(Clone, Copy)]
struct RunFormatting {
    bold: bool,
    italic: bool,
    strikethrough: bool,
    underline: bool,
    #[cfg(any(feature = "doc", feature = "docx"))]
    vertical_pos: Option<litchi_core::VerticalPosition>,
}

#[cfg(feature = "docx")]
struct DocxLevel {
    level: usize,
    column: usize,
    number: Option<u32>,
    parenthesis: bool,
}

/// Low-level writer for efficient Markdown generation.
///
/// This struct provides optimized methods for writing Markdown elements
/// with minimal allocations.
pub(super) struct MarkdownWriter {
    /// The output buffer
    buffer: String,
    /// First byte of prose after any structural indentation and marker.
    text_start: usize,
    /// Normalized style and opening fence offset of the current code run.
    code_run: Option<(String, usize)>,
    #[cfg(feature = "docx")]
    docx_levels: Vec<DocxLevel>,
    pub(super) omit_empty: bool,
    /// Current options
    options: MarkdownOptions,
    /// Whether the current physical block is an ATX heading.
    in_heading: bool,
    has_inline_content: bool,
    // A CRLF pair may straddle two formatted text runs.
    previous_text_ended_in_cr: bool,
    /// Breaks and intervening horizontal whitespace awaiting the next inline.
    pending_breaks: String,
    #[cfg(feature = "odt")]
    odt_repetitions: super::odt_table::Repetitions,
    /// Current formatting state to avoid duplicate markers
    current_bold: bool,
    current_italic: bool,
    current_strikethrough: bool,
    /// The notes referenced so far, in first-reference order.
    #[cfg(any(feature = "doc", feature = "rtf"))]
    notes: Vec<NoteKey>,
}

/// Pre-extracted cell information for efficient table processing.
///
/// This struct caches cell span data to avoid repeated parsing during span analysis.
/// Text content is extracted separately for better performance.
#[derive(Debug, Clone)]
struct CellData {
    /// Horizontal span (gridSpan/colspan)
    grid_span: usize,
    /// Vertical merge state (OOXML only)
    #[cfg(feature = "docx")]
    v_merge: Option<litchi_docx::VMergeState>,
}

/// Analyze a table to compute cell spans (colspan/rowspan) for proper HTML rendering.
///
/// This function processes a table and computes the actual colspan and rowspan for each cell,
/// taking into account:
/// - `gridSpan` (horizontal merge/colspan)
/// - `vMerge` (vertical merge/rowspan)
///
/// Returns a 2D vector where `result[row][col]` contains the span information for that cell.
///
/// **Performance**: Extracts all cell data in a single pass, avoiding repeated parsing.
fn analyze_table_spans(table: &Table) -> Result<Vec<Vec<CellSpan>>> {
    let rows = table.rows()?;
    if rows.is_empty() {
        return Ok(Vec::new());
    }

    let cell_data: Vec<Vec<CellData>> = rows
        .iter()
        .map(|row| {
            let cells = row.cells()?;
            cells
                .iter()
                .map(|cell| {
                    Ok(CellData {
                        grid_span: cell.grid_span().unwrap_or(1),
                        #[cfg(feature = "docx")]
                        v_merge: cell.v_merge()?,
                    })
                })
                .collect()
        })
        .collect::<Result<_>>()?;

    // First pass: determine the maximum grid width (considering gridSpan)
    let mut max_grid_cols = 0;
    for row_cells in &cell_data {
        let row_grid_cols: usize = row_cells.iter().map(|c| c.grid_span).sum();
        max_grid_cols = max_grid_cols.max(row_grid_cols);
    }

    // Initialize span info for all cells
    let mut spans: Vec<Vec<CellSpan>> = vec![vec![CellSpan::new(); max_grid_cols]; rows.len()];

    // Second pass: analyze gridSpan and vMerge for each cell
    for (row_idx, row_cells) in cell_data.iter().enumerate() {
        let mut grid_col = 0; // Current grid column position

        for cell in row_cells {
            // Skip grid columns that are covered by previous cells' colspan
            while grid_col < max_grid_cols && spans[row_idx][grid_col].skip {
                grid_col += 1;
            }

            if grid_col >= max_grid_cols {
                break;
            }

            // Get horizontal span (gridSpan)
            let colspan = cell.grid_span;
            spans[row_idx][grid_col].colspan = colspan;

            // Mark columns covered by this cell's colspan as skipped
            for offset in 1..colspan {
                if grid_col + offset < max_grid_cols {
                    spans[row_idx][grid_col + offset] = CellSpan::skipped();
                }
            }

            // Get vertical merge state (vMerge)
            #[cfg(feature = "docx")]
            {
                use litchi_docx::VMergeState;

                if let Some(v_merge_state) = &cell.v_merge {
                    match v_merge_state {
                        VMergeState::Restart => {
                            // This cell starts a vertical merge
                            // Count how many rows below continue this merge
                            let mut rowspan = 1;
                            for next_row_idx in (row_idx + 1)..cell_data.len() {
                                let Some(next_cell) = cell_data[next_row_idx].get(grid_col) else {
                                    break;
                                };
                                if !matches!(next_cell.v_merge, Some(VMergeState::Continue)) {
                                    break;
                                }

                                rowspan += 1;
                                // Mark this cell as skipped
                                spans[next_row_idx][grid_col] = CellSpan::skipped();
                                // Also mark colspan cells as skipped
                                for offset in 1..colspan {
                                    if grid_col + offset < max_grid_cols {
                                        spans[next_row_idx][grid_col + offset] =
                                            CellSpan::skipped();
                                    }
                                }
                            }
                            spans[row_idx][grid_col].rowspan = rowspan;
                        },
                        VMergeState::Continue => {
                            // This cell continues a merge from above, should be skipped
                            // (already marked in the Restart case above)
                        },
                    }
                }
            }

            grid_col += colspan;
        }
    }

    Ok(spans)
}

/// One piece of a table cell's content: text, an equation's LaTeX, a link
/// boundary, a note reference or an image.
enum CellPart {
    Text(String),
    #[cfg(any(feature = "doc", feature = "rtf"))]
    ParagraphBreak,
    #[cfg(any(feature = "doc", feature = "docx"))]
    Math(std::rc::Rc<str>),
    #[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
    LinkStart {
        destination: String,
        title: Option<String>,
    },
    #[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
    LinkEnd,
    #[cfg(feature = "doc")]
    Note(NoteKey),
    #[cfg(any(feature = "doc", feature = "docx"))]
    Image(EmbeddedImage),
}

/// Extract all cell data from a table in a single optimized pass.
///
/// **Performance**: Extracts cell text once before rendering, avoiding repeated XML parsing.
fn extract_table_cell_data(
    table: &Table,
    #[cfg(feature = "docx")] docx: Option<PackageContext<'_, '_>>,
    #[cfg(feature = "doc")] doc: Option<&DocContext<'_>>,
    #[cfg(feature = "rtf")] rtf: Option<&RtfContext>,
) -> Result<Vec<Vec<Vec<CellPart>>>> {
    let rows = table.rows()?;
    if rows.is_empty() {
        return Ok(Vec::new());
    }

    rows.iter()
        .map(|row| {
            let cells = row.cells()?;
            cells
                .iter()
                .map(|cell| {
                    cell_parts(
                        cell,
                        #[cfg(feature = "docx")]
                        docx,
                        #[cfg(feature = "doc")]
                        doc,
                        #[cfg(feature = "rtf")]
                        rtf,
                    )
                })
                .collect()
        })
        .collect()
}

/// A cell's content: its text, with the equations of a DOCX cell (inline
/// ones and math paragraphs) as inline math in their places.
#[allow(
    irrefutable_let_patterns,
    reason = "DOCX is the only cell variant in a docx-only feature build"
)]
fn cell_parts(
    cell: &crate::view::document::Cell,
    #[cfg(feature = "docx")] docx: Option<PackageContext<'_, '_>>,
    #[cfg(feature = "doc")] doc: Option<&DocContext<'_>>,
    #[cfg(feature = "rtf")] rtf: Option<&RtfContext>,
) -> Result<Vec<CellPart>> {
    #[cfg(feature = "rtf")]
    if let crate::view::document::Cell::Rtf(cell) = cell {
        let mut parts = Vec::new();
        for segment in RtfContext::cell_parts(rtf, cell) {
            match segment {
                super::rtf::CellSegment::ParagraphBreak => parts.push(CellPart::ParagraphBreak),
                super::rtf::CellSegment::Text(text) => parts.push(CellPart::Text(text)),
                super::rtf::CellSegment::Link {
                    text,
                    destination,
                    title,
                } => {
                    parts.push(CellPart::LinkStart { destination, title });
                    parts.push(CellPart::Text(text));
                    parts.push(CellPart::LinkEnd);
                },
            }
        }
        if parts.is_empty() {
            parts.push(CellPart::Text(String::new()));
        }
        return Ok(parts);
    }
    #[cfg(feature = "docx")]
    if let crate::view::document::Cell::Docx(cell) = cell {
        let paragraphs = cell.paragraphs()?;
        let mut pieces = Vec::with_capacity(paragraphs.len());
        let mut objects = Vec::new();
        for (index, paragraph) in paragraphs.iter().enumerate() {
            if let Some(projection) = docx.and_then(|package| package.cell_objects(paragraph)) {
                objects.push((index, projection));
                pieces.push(Vec::new());
            } else {
                pieces.push(paragraph.text_and_equations()?);
            }
        }
        let math = pieces.iter().flatten().any(|piece| {
            matches!(
                piece,
                litchi_docx::TextPiece::Equation(_) | litchi_docx::TextPiece::MathParagraph(_)
            )
        });
        if math || !objects.is_empty() {
            let mut objects = objects.into_iter().peekable();
            let mut parts = Vec::new();
            for (index, paragraph) in pieces.into_iter().enumerate() {
                if index > 0 {
                    // Match the paragraph separators in Cell::text() when
                    // equations require rendering individual text pieces.
                    parts.push(CellPart::Text("\n".into()));
                }
                if let Some((_, projection)) = objects.next_if(|(at, _)| *at == index) {
                    docx_cell_parts(&paragraphs[index], projection, &mut parts)?;
                    continue;
                }
                for piece in paragraph {
                    parts.push(match piece {
                        litchi_docx::TextPiece::Text(text) => CellPart::Text(text),
                        litchi_docx::TextPiece::Equation(omml)
                        | litchi_docx::TextPiece::MathParagraph(omml) => {
                            CellPart::Math(equation_latex(&omml)?.into())
                        },
                        _ => continue,
                    });
                }
            }
            return Ok(parts);
        }
    }
    #[cfg(feature = "doc")]
    if let crate::view::document::Cell::Doc(doc_cell) = cell {
        use litchi_doc::parts::numbering::ListFollowCharacter;

        if !cell.horizontal_merge()?.owns_content() || !cell.vertical_merge()?.owns_content() {
            return Ok(Vec::new());
        }

        let mut text = String::new();
        let mut parts = Vec::new();
        let mut separator = false;
        for paragraph in doc_cell.paragraphs_including_nested() {
            if separator {
                if !text.is_empty() {
                    parts.push(CellPart::Text(std::mem::take(&mut text)));
                }
                parts.push(CellPart::ParagraphBreak);
            }
            separator = true;
            if paragraph.needs_list_label_context() {
                return Err(unrepresentable(
                    "Markdown export of this DOC table needs its document's list numbering",
                ));
            }
            if let Some(label) = paragraph.list_label() {
                let label = label.as_ref().map_err(super::document::doc_label_error)?;
                text.push_str(label.text());
                if !label.text().is_empty() && label.follow() != ListFollowCharacter::Nothing {
                    text.push(' ');
                }
            }
            match doc {
                Some(doc) => {
                    let (runs, pieces, omitted) = doc.project(paragraph)?;
                    if omitted && text.is_empty() {
                        parts.pop();
                        separator = !parts.is_empty();
                    } else {
                        doc_cell_parts(runs, pieces, &mut text, &mut parts)?;
                    }
                },
                None => {
                    for run in paragraph.iter_runs() {
                        text.push_str(&run.displayed_text());
                    }
                },
            }
        }
        if !text.is_empty() || parts.is_empty() {
            parts.push(CellPart::Text(text));
        }
        return Ok(parts);
    }
    Ok(vec![CellPart::Text(cell.text()?)])
}

/// Reuse the body projection for a cell paragraph with an OLE equation.
#[cfg(feature = "docx")]
fn docx_cell_parts(
    paragraph: &litchi_docx::Paragraph,
    projection: ParagraphProjection<'_>,
    parts: &mut Vec<CellPart>,
) -> Result<()> {
    let mut equations = projection.equations.into_iter().peekable();
    let mut links = projection.links.into_iter().peekable();
    let mut end = None;
    for (index, (run, projected)) in paragraph
        .runs()?
        .into_iter()
        .zip(projection.runs)
        .enumerate()
    {
        if let Some(link) = links.next_if(|link| link.start_run == index) {
            parts.push(CellPart::LinkStart {
                destination: link.destination,
                title: link.title,
            });
            end = Some(link.end_run);
        }
        while let Some(eq) = equations.next_if(|eq| eq.before == index) {
            parts.push(CellPart::Math(equation_latex(&eq.omml)?.into()));
        }
        match projected {
            RunProjection::Ordinary => parts.push(CellPart::Text(run.text()?)),
            RunProjection::Objects(objects) => {
                for object in objects {
                    match object {
                        RunObject::Image(image) => {
                            parts.push(CellPart::Image(image.into_embedded()))
                        },
                        #[cfg(feature = "markdown-equations")]
                        RunObject::Math(latex, image) => {
                            parts.push(CellPart::Math(latex));
                            if let Some(image) = image {
                                parts.push(CellPart::Image(image.into_embedded()));
                            }
                        },
                        #[cfg(feature = "markdown-equations")]
                        RunObject::Pending(_) => return Err(invariant("unresolved DOCX equation")),
                    }
                }
            },
            RunProjection::Pieces(pieces) => {
                for piece in pieces {
                    if let RunPiece::Text(text) = piece {
                        parts.push(CellPart::Text(text));
                    }
                }
            },
            RunProjection::Deleted | RunProjection::Note(_) => {},
        }
        if end == Some(index + 1) {
            parts.push(CellPart::LinkEnd);
        }
    }
    for eq in equations {
        parts.push(CellPart::Math(equation_latex(&eq.omml)?.into()));
    }
    Ok(())
}

/// Append a DOC cell paragraph's projected pieces: text to `text`, which
/// the other parts end, and the other parts to `parts`.
#[cfg(feature = "doc")]
fn doc_cell_parts(
    runs: &[litchi_doc::Run],
    pieces: Vec<(usize, Piece)>,
    text: &mut String,
    parts: &mut Vec<CellPart>,
) -> Result<()> {
    let flush = |text: &mut String, parts: &mut Vec<CellPart>| {
        if !text.is_empty() {
            parts.push(CellPart::Text(std::mem::take(text)));
        }
    };
    // Each link's end, which the projection writes before the next link
    // starts, carries the destination an HTML cell needs at its start.
    let mut ends = pieces
        .iter()
        .filter_map(|(_, piece)| match piece {
            Piece::LinkEnd { destination, title } => Some((destination.clone(), title.clone())),
            _ => None,
        })
        .collect::<Vec<_>>()
        .into_iter();
    for (index, piece) in pieces {
        match piece {
            Piece::Text(piece) | Piece::Plain(piece) => text.push_str(&piece),
            Piece::Run => {
                let run = runs.get(index).ok_or_else(|| {
                    invariant("the DOC Markdown projection is not aligned with the runs")
                })?;
                flush(text, parts);
                if let Some(latex) = run.mtef_equation_latex() {
                    parts.push(CellPart::Math(latex.into()));
                }
            },
            Piece::Break => text.push('\n'),
            Piece::LinkStart => {
                flush(text, parts);
                let (destination, title) = ends
                    .next()
                    .ok_or_else(|| invariant("a DOC hyperlink in a table cell has no end"))?;
                parts.push(CellPart::LinkStart { destination, title });
            },
            Piece::LinkEnd { .. } => {
                flush(text, parts);
                parts.push(CellPart::LinkEnd);
            },
            Piece::Note(key) => {
                flush(text, parts);
                parts.push(CellPart::Note(key));
            },
            Piece::Image(image) => {
                flush(text, parts);
                parts.push(CellPart::Image(image));
            },
        }
    }
    Ok(())
}

/// The LaTeX of an OMML equation; an equation the converter cannot read is
/// refused as unrepresentable rather than dropped.
#[cfg(all(feature = "docx", feature = "markdown-equations"))]
fn equation_latex(omml: &str) -> Result<String> {
    litchi_equation::omml_to_latex(omml, &litchi_equation::Limits::DEFAULT).map_err(|error| {
        unrepresentable(format!(
            "Markdown export cannot write a DOCX equation as LaTeX: {error}"
        ))
    })
}

/// Without the `equation` feature, an equation is refused rather than
/// dropped.
#[cfg(all(feature = "docx", not(feature = "markdown-equations")))]
fn equation_latex(_omml: &str) -> Result<String> {
    Err(super::feature_required(
        "Markdown output of OMML equations",
        "equation",
    ))
}

impl MarkdownWriter {
    /// Create a new writer with the given options.
    pub(super) fn new(options: MarkdownOptions) -> Self {
        Self {
            buffer: String::with_capacity(4096), // Pre-allocate reasonable size
            options,
            omit_empty: false,
            text_start: 0,
            code_run: None,
            #[cfg(feature = "docx")]
            docx_levels: Vec::new(),
            in_heading: false,
            has_inline_content: false,
            previous_text_ended_in_cr: false,
            pending_breaks: String::new(),
            #[cfg(feature = "odt")]
            odt_repetitions: Default::default(),
            current_bold: false,
            current_italic: false,
            current_strikethrough: false,
            #[cfg(any(feature = "doc", feature = "rtf"))]
            notes: Vec::new(),
        }
    }

    #[cfg(feature = "docx")]
    fn heading_level_from_style_id(style_id: &str) -> Option<u8> {
        let mut characters = style_id
            .chars()
            .filter(|character| !matches!(character, ' ' | '-' | '_'));
        for expected in "heading".chars() {
            if !characters
                .next()
                .is_some_and(|actual| actual.eq_ignore_ascii_case(&expected))
            {
                return None;
            }
        }
        let level = characters
            .next()?
            .to_digit(10)
            .and_then(|value| u8::try_from(value).ok())?;
        (characters.next().is_none() && (1..=9).contains(&level)).then_some(level.min(6))
    }

    #[cfg(feature = "docx")]
    fn block_from_style_id(style_id: &str) -> ParagraphBlock {
        let normalized: String = style_id
            .chars()
            .filter(|character| !matches!(character, ' ' | '-' | '_'))
            .flat_map(char::to_lowercase)
            .collect();
        match normalized.as_str() {
            // Word's built-in quote styles denote a quotation block rather
            // than merely a visual treatment.
            "quote" | "intensequote" => ParagraphBlock::Quote,
            // These built-in and common producer style IDs denote verbatim
            // source.  No language is exposed by the semantic model, so emit
            // an unannotated fenced block.
            "code" | "codeblock" | "preformatted" | "wbcode" => ParagraphBlock::Code(normalized),
            _ => ParagraphBlock::Normal,
        }
    }

    /// Reject inline images before taking a text-only block path.  This keeps
    /// the no-silent-loss contract true even for source paragraphs styled as
    /// code blocks.
    fn reject_inline_images(&self, para: &Paragraph) -> Result<()> {
        match para {
            #[cfg(feature = "doc")]
            Paragraph::Doc(paragraph) if paragraph.iter_runs().any(litchi_doc::Run::has_image) => {
                Err(unrepresentable(
                    "Markdown export cannot preserve DOC inline images without an image destination policy",
                ))
            },
            #[cfg(feature = "docx")]
            Paragraph::Docx(paragraph) if !paragraph.images()?.is_empty() => Err(unrepresentable(
                "Markdown export cannot preserve DOCX inline images without an image destination policy",
            )),
            _ => Ok(()),
        }
    }

    fn write_code_block(&mut self, style: String, text: &str) {
        if self.code_run.as_ref().is_some_and(|(id, _)| id != &style) {
            self.finish_code_block();
        }
        if self.code_run.is_none() {
            self.code_run = Some((style, self.buffer.len()));
            self.buffer.push_str("~~~\n");
        }
        let text = self.normalize_line_endings(text);
        self.buffer.push_str(&text);
        if !text.ends_with('\n') {
            self.buffer.push('\n');
        }
        self.previous_text_ended_in_cr = false;
    }

    fn finish_code_block(&mut self) {
        let Some((_, start)) = self.code_run.take() else {
            return;
        };
        // Widen the opening fence at most once, even for a long sequence
        // with successively longer runs of tildes.
        let required = code_delimiter_len(&self.buffer[start + 4..], b'~').max(3);
        if required > 3 {
            self.buffer.insert_str(start, &"~".repeat(required - 3));
        }
        self.buffer.extend(std::iter::repeat_n('~', required));
        self.end_block();
    }

    #[cfg(feature = "docx")]
    fn write_code_list_item(&mut self, list: &ListItemInfo, text: &str) -> Result<()> {
        let start = self.buffer.len();
        self.write_list_prefix(list)?;
        let content_start = self.buffer.len();
        let text = self.normalize_line_endings(text);
        // CommonMark folds line endings inside a code span to spaces.
        for (index, line) in text.split(MANUAL_LINE_BREAKS).enumerate() {
            if index > 0 {
                self.buffer.push_str("<br>");
            }
            if line.is_empty() {
                continue;
            }
            let width = code_delimiter_len(line, b'`');
            // Separate literal backticks from the delimiter. CommonMark
            // removes one space on both sides unless the span is all spaces.
            let pad = line.starts_with('`')
                || line.ends_with('`')
                || (line.starts_with(' ')
                    && line.ends_with(' ')
                    && !line.trim_matches(' ').is_empty());
            self.buffer.extend(std::iter::repeat_n('`', width));
            if pad {
                self.buffer.push(' ');
            }
            self.buffer.push_str(line);
            if pad {
                self.buffer.push(' ');
            }
            self.buffer.extend(std::iter::repeat_n('`', width));
        }
        self.end_docx_item(list, start, content_start);
        Ok(())
    }

    #[cfg(feature = "docx")]
    fn end_docx_item(&mut self, list: &ListItemInfo, start: usize, content_start: usize) {
        // Decide after projecting images, links, notes and deleted runs.
        let empty =
            list.list_type != ListType::Label && self.buffer[content_start..].trim().is_empty();
        // The provisional marker sits above the previous path. Dropping
        // it restores the enclosing items and their ordered delimiters.
        let current = self.docx_levels.pop();
        if empty && list.list_type == ListType::Unordered {
            self.buffer.truncate(start);
        } else {
            if let Some(current) = current {
                self.docx_levels
                    .retain(|parent| parent.level < current.level);
                self.docx_levels.push(current);
            }
            if !empty {
                self.end_block();
                return;
            }
            // Keep the number. A blank line after an empty marker
            // would detach its first child in CommonMark.
            self.buffer.truncate(content_start - 1);
            self.buffer.push('\n');
        }
        self.reset_block();
        self.text_start = self.buffer.len();
    }

    fn paragraph_style(para: &Paragraph) -> Result<(ParagraphBlock, Option<u8>)> {
        let (block, level) = match para {
            #[cfg(feature = "doc")]
            Paragraph::Doc(paragraph) => (
                ParagraphBlock::Normal,
                paragraph
                    .properties()
                    .outline_level
                    .and_then(|level| level.checked_add(1)),
            ),
            #[cfg(feature = "docx")]
            Paragraph::Docx(paragraph) => {
                let style = paragraph.style_id()?;
                let id = style.as_deref();
                let block = id.map_or(ParagraphBlock::Normal, Self::block_from_style_id);
                (block, id.and_then(Self::heading_level_from_style_id))
            },
            #[cfg(feature = "rtf")]
            Paragraph::Rtf(paragraph) => (
                ParagraphBlock::Normal,
                paragraph
                    .properties
                    .outline_level
                    .and_then(|level| level.checked_add(1)),
            ),
            #[cfg(feature = "odt")]
            Paragraph::Odt(_) => (ParagraphBlock::Normal, None),
            #[cfg(feature = "pages")]
            Paragraph::Pages(_) => (ParagraphBlock::Normal, None),
        };
        Ok((block, level.filter(|level| (1..=6).contains(level))))
    }

    fn reject_unresolved_list(&self, para: &Paragraph) -> Result<()> {
        let unresolved = match para {
            #[cfg(feature = "doc")]
            Paragraph::Doc(paragraph) => paragraph.needs_list_label_context(),
            #[cfg(feature = "docx")]
            Paragraph::Docx(paragraph) => paragraph
                .numbering()?
                .is_some_and(|numbering| numbering.num_id != 0),
            #[cfg(feature = "rtf")]
            Paragraph::Rtf(_) => false,
            #[cfg(feature = "odt")]
            Paragraph::Odt(_) => false,
            #[cfg(feature = "pages")]
            Paragraph::Pages(_) => false,
        };
        if unresolved {
            return Err(unrepresentable(
                "Markdown export requires resolved numbering definitions to distinguish bullets, ordered lists, and unsupported formats",
            ));
        }
        Ok(())
    }

    fn permits_text_list_fallback(para: &Paragraph) -> bool {
        match para {
            #[cfg(feature = "doc")]
            Paragraph::Doc(_) => false,
            #[cfg(feature = "docx")]
            Paragraph::Docx(_) => false,
            #[cfg(feature = "rtf")]
            Paragraph::Rtf(_) => true,
            #[cfg(feature = "odt")]
            Paragraph::Odt(_) => true,
            #[cfg(feature = "pages")]
            Paragraph::Pages(_) => true,
        }
    }

    fn protect_indentation(&mut self) {
        // Check the assembled prose once, so whitespace split across runs
        // cannot become indented code or widen a list marker's padding.
        if let Some(text) = self.buffer.get(self.text_start..)
            && text.starts_with([' ', '\t'])
        {
            let rest = text.trim_start_matches([' ', '\t']);
            if rest.is_empty() {
                return;
            }
            if (self.text_start > 0 && self.buffer.as_bytes()[self.text_start - 1] == b' ')
                || text.len() - rest.len() >= 4
                || text[..text.len() - rest.len()].contains('\t')
            {
                let entity = if text.starts_with('\t') {
                    "&#9;"
                } else {
                    "&#32;"
                };
                self.buffer
                    .replace_range(self.text_start..self.text_start + 1, entity);
            }
        }
    }

    fn reset_block(&mut self) {
        self.previous_text_ended_in_cr = false;
        self.pending_breaks.clear();
        self.has_inline_content = false;
        self.in_heading = false;
    }

    #[cfg(any(feature = "doc", feature = "docx"))]
    fn discard_paragraph(&mut self, start: usize) {
        self.buffer.truncate(start);
        self.text_start = start;
        self.reset_block();
    }

    fn end_block(&mut self) {
        self.protect_indentation();
        self.reset_block();
        self.buffer.push_str("\n\n");
        self.text_start = self.buffer.len();
    }

    #[cfg(feature = "doc")]
    fn end_doc_paragraph(&mut self, paragraph: &litchi_doc::Paragraph, start: usize) -> Result<()> {
        if self.in_heading
            && !self.has_inline_content
            && paragraph.text()?.contains(['\x0b', '\x0c', '\x0e'])
        {
            self.buffer.truncate(start);
        }
        self.end_block();
        Ok(())
    }

    fn flush_breaks(&mut self) {
        if self.pending_breaks.is_empty() {
            return;
        }
        // Two manual breaks start another Markdown paragraph. Its content
        // still belongs to the same list item in Word.
        if let Some(last) = self.pending_breaks.rfind('\n')
            && self.pending_breaks[..last].contains('\n')
        {
            self.protect_indentation();
            self.buffer.push_str(&self.pending_breaks[..=last]);
            #[cfg(feature = "docx")]
            if let Some(item) = self.docx_levels.last() {
                self.buffer.extend(std::iter::repeat_n(' ', item.column));
            }
            self.text_start = self.buffer.len();
            self.buffer.push_str(&self.pending_breaks[last + 1..]);
        } else {
            self.buffer.push_str(&self.pending_breaks);
        }
        self.pending_breaks.clear();
    }

    fn begin_inline(&mut self) {
        self.flush_breaks();
        self.has_inline_content = true;
    }

    fn begin_inline_object(&mut self) {
        // A note, image or equation separates CR from a following LF.
        self.previous_text_ended_in_cr = false;
        self.begin_inline();
    }

    fn begin_text(&mut self, text: &str) -> bool {
        if text.is_empty() {
            return false;
        }
        if text
            .chars()
            .any(|c| !c.is_whitespace() && !c.is_ascii_control())
        {
            self.begin_inline();
        } else if !self.pending_breaks.is_empty() {
            self.pending_breaks.push_str(text);
            return false;
        }
        true
    }

    fn defer_heading_space(&mut self, whitespace: &str) {
        self.pending_breaks.extend(whitespace.chars().map(|c| {
            if MANUAL_LINE_BREAKS.contains(&c) {
                ' '
            } else {
                c
            }
        }));
    }

    fn manual_break(&mut self) {
        if self.has_inline_content {
            self.pending_breaks
                .push_str(match (self.in_heading, self.options.line_break_style) {
                    (true, litchi_markdown::LineBreakStyle::Soft) => " ",
                    (true, litchi_markdown::LineBreakStyle::Hard) => "<br>",
                    (false, litchi_markdown::LineBreakStyle::Soft) => "\n",
                    (false, litchi_markdown::LineBreakStyle::Hard) => "\\\n",
                });
        }
    }

    /// A paragraph separator needs visible content on both sides. The list
    /// or heading prefix already in the buffer belongs to the first content.
    #[cfg(any(feature = "doc", feature = "rtf"))]
    fn paragraph_break(&mut self) {
        self.previous_text_ended_in_cr = false;
        if self.has_inline_content {
            self.close_formatting();
            let kept = self.buffer.trim_end_matches([' ', '\t']).len();
            self.buffer.truncate(kept);
            self.pending_breaks.clear();
            self.pending_breaks.push_str("\n\n");
            self.has_inline_content = false;
            self.in_heading = false;
        }
    }

    fn normalize_line_endings<'a>(&mut self, text: &'a str) -> std::borrow::Cow<'a, str> {
        if text.is_empty() {
            return text.into();
        }
        let next = if self.previous_text_ended_in_cr {
            text.strip_prefix('\n').unwrap_or(text)
        } else {
            text
        };
        self.previous_text_ended_in_cr = text.ends_with('\r');
        if next.contains('\r') {
            next.replace("\r\n", "\n").replace('\r', "\n").into()
        } else {
            next.into()
        }
    }

    pub(super) fn write_literal(&mut self, text: &str) {
        let text = self.normalize_line_endings(text);
        self.write_normalized_literal(&text);
    }

    fn write_normalized_literal(&mut self, text: &str) {
        if self.in_heading && self.options.line_break_style == litchi_markdown::LineBreakStyle::Soft
        {
            // Defer terminal breaks even in an inline style. A following run
            // may close its emphasis before the space, or the block may end.
            let content_end = text.trim_end().len();
            let at = text[content_end..]
                .find(MANUAL_LINE_BREAKS)
                .map_or(text.len(), |n| content_end + n);
            let (shown, trailing) = text.split_at(at);
            if self.begin_text(shown) {
                self.buffer
                    .push_str(&escape::heading(shown, self.options.line_break_style));
            }
            if self.has_inline_content {
                self.defer_heading_space(trailing);
            }
            return;
        }
        for part in text.split_inclusive(MANUAL_LINE_BREAKS) {
            let line = part.strip_suffix(MANUAL_LINE_BREAKS);
            let literal = match line {
                Some(line) => line.strip_suffix('\r').unwrap_or(line),
                None => part,
            };
            if self.begin_text(literal) {
                self.buffer.push_str(&escape::text(literal));
            }
            if line.is_some() {
                self.manual_break();
            }
        }
    }

    #[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
    fn begin_link(&mut self) -> usize {
        self.flush_breaks();
        let start = self.buffer.len();
        self.buffer.push('[');
        start
    }

    #[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
    fn end_link(&mut self, start: usize, destination: &str, title: Option<&str>) {
        if self.omit_empty && self.buffer[start + 1..].trim().is_empty() {
            self.buffer.truncate(start);
        } else if self.omit_empty && destination.is_empty() {
            self.buffer.remove(start);
        } else {
            write_link_end(&mut self.buffer, destination, title);
        }
    }

    #[cfg(feature = "rtf")]
    pub(super) fn write_plain_link(&mut self, text: &str, destination: &str, title: Option<&str>) {
        self.flush_breaks();
        self.buffer.push('[');
        self.write_literal(text);
        write_link_end(&mut self.buffer, destination, title);
    }

    fn write_html_literal(&mut self, text: &str) {
        let mut start = 0usize;
        for (index, character) in text.char_indices() {
            match character {
                '&' | '<' | '>' => {
                    self.write_normalized_literal(&text[start..index]);
                    self.buffer.push_str(match character {
                        '&' => "&amp;",
                        '<' => "&lt;",
                        '>' => "&gt;",
                        _ => "",
                    });
                    start = index + character.len_utf8();
                },
                _ => {},
            }
        }
        self.write_normalized_literal(&text[start..]);
    }

    #[cfg(feature = "docx")]
    fn write_docx_prefix(&mut self, item: &ListItemInfo) -> Result<()> {
        let depth = self
            .docx_levels
            .partition_point(|parent| parent.level < item.level);
        let (parents, displaced) = self.docx_levels.split_at(depth);
        let indent = parents.last().map_or(0, |parent| parent.column);
        let column = indent + item.marker.len() + 1;
        let number = item
            .marker
            .strip_suffix('.')
            .and_then(|n| n.parse::<u32>().ok());
        // CommonMark ignores the numbers after the first item. Switch
        // delimiters on a restart so the new list has its own start value.
        let parenthesis = displaced
            .first()
            .is_some_and(|prev| match (prev.number, number) {
                (Some(before), Some(next)) => prev.parenthesis ^ (before + 1 != next),
                _ => false,
            });
        if !self.in_heading {
            self.docx_levels.push(DocxLevel {
                level: item.level,
                column,
                number,
                parenthesis,
            });
        }
        self.buffer
            .try_reserve(column)
            .map_err(|source| super::allocation("Markdown list output", source))?;
        self.buffer.extend(std::iter::repeat_n(' ', indent));
        self.buffer.push_str(&item.marker);
        if parenthesis {
            self.buffer.pop();
            self.buffer.push(')');
        }
        self.buffer.push(' ');
        self.text_start = self.buffer.len();
        Ok(())
    }

    fn write_list_prefix(&mut self, list_info: &ListItemInfo) -> Result<()> {
        #[cfg(any(feature = "doc", feature = "docx", feature = "odt"))]
        if list_info.list_type == ListType::Label {
            if let Some(spaces) = list_info.indent {
                self.buffer
                    .try_reserve(spaces)
                    .map_err(|source| super::allocation("Markdown list output", source))?;
                self.buffer.extend(std::iter::repeat_n(' ', spaces));
            }
            self.text_start = self.buffer.len();
            self.buffer.push_str(&escape::text(&list_info.marker));
            return Ok(());
        }
        let spaces = match list_info.indent {
            Some(spaces) => spaces,
            #[cfg(feature = "docx")]
            None if list_info.origin == ListOrigin::Semantic => {
                return self.write_docx_prefix(list_info);
            },
            None => list_info
                .level
                .checked_mul(self.options.list_indent)
                .ok_or_else(|| unrepresentable("Markdown list indentation exceeds limits"))?,
        };
        let marker = match list_info.list_type {
            ListType::Unordered => "-".to_owned(),
            // A semantic marker keeps the `)` delimiter Word shows; a marker
            // recognised in literal text is normalised to `.`.
            ListType::Ordered
                if list_info.marker.ends_with('.')
                    || (list_info.origin == ListOrigin::Semantic
                        && list_info.marker.ends_with(')')) =>
            {
                list_info.marker.clone()
            },
            #[cfg(any(feature = "doc", feature = "docx", feature = "odt"))]
            ListType::Label => String::new(),
            ListType::Ordered => format!(
                "{}.",
                list_info
                    .marker
                    .trim_start_matches('(')
                    .trim_end_matches(')')
            ),
        };
        self.buffer
            .try_reserve(spaces.saturating_add(marker.len()).saturating_add(1))
            .map_err(|source| super::allocation("Markdown list output", source))?;
        self.buffer.extend(std::iter::repeat_n(' ', spaces));
        self.buffer.push_str(&marker);
        self.buffer.push(' ');
        self.text_start = self.buffer.len();
        Ok(())
    }

    /// Write a paragraph to the buffer.
    ///
    /// **Note**: This method requires the `doc` or `ooxml` feature to be enabled.
    ///
    /// **Performance**: Optimized to avoid redundant XML parsing by extracting runs
    /// once and deriving text from them when needed.
    pub(super) fn write_paragraph(&mut self, para: &Paragraph) -> Result<()> {
        #[cfg(feature = "doc")]
        let list = match para {
            Paragraph::Doc(p) => p
                .list_label()
                .map(|label| {
                    label
                        .as_ref()
                        .map(|label| super::document::doc_list_item(label, &mut Vec::new()))
                })
                .transpose()
                .map_err(super::document::doc_label_error)?,
            #[allow(
                unreachable_patterns,
                reason = "the document variants are feature-gated"
            )]
            _ => None,
        };
        #[cfg(not(feature = "doc"))]
        let list: Option<ListItemInfo> = None;
        self.write_paragraph_with_projection(
            para,
            list.as_ref(),
            None,
            #[cfg(feature = "docx")]
            None,
            #[cfg(feature = "doc")]
            None,
            #[cfg(feature = "rtf")]
            None,
        )
    }

    #[allow(
        irrefutable_let_patterns,
        reason = "the element enum collapses to DOCX in a docx-only feature build"
    )]
    pub(super) fn write_paragraph_with_projection(
        &mut self,
        para: &Paragraph,
        resolved_list: Option<&ListItemInfo>,
        explicit_heading_level: Option<u8>,
        #[cfg(feature = "docx")] projection: Option<&ParagraphProjection<'_>>,
        #[cfg(feature = "doc")] doc: Option<&DocContext<'_>>,
        #[cfg(feature = "rtf")] rtf: Option<(&RtfContext, usize)>,
    ) -> Result<()> {
        #[cfg(feature = "docx")]
        if projection.is_none()
            && let Paragraph::Docx(paragraph) = para
            && super::docx::requires_package_context(paragraph)?
        {
            return Err(unrepresentable(
                "Markdown export of this DOCX paragraph requires its package context",
            ));
        }
        #[cfg(feature = "docx")]
        let projected = projection.is_some();
        #[cfg(not(feature = "docx"))]
        let projected = false;
        #[cfg(feature = "doc")]
        let projected = projected || doc.is_some();
        if !projected {
            self.reject_inline_images(para)?;
        }
        if resolved_list.is_none() {
            self.reject_unresolved_list(para)?;
        }
        let (block, heading_level) = Self::paragraph_style(para)?;
        #[cfg(feature = "docx")]
        if resolved_list.is_none_or(|list| list.list_type == ListType::Label)
            || heading_level.is_some()
            || block == ParagraphBlock::Quote
        {
            self.docx_levels.clear();
        }
        if let ParagraphBlock::Code(style) = block {
            #[cfg(feature = "docx")]
            let resolved_list = if let Some(label) =
                resolved_list.filter(|item| item.list_type == ListType::Label)
            {
                // A visible literal label separates two runs of code.
                if !label.marker.trim().is_empty() {
                    self.finish_code_block();
                    self.write_literal(label.marker.trim_end());
                    self.end_block();
                }
                None
            } else {
                resolved_list
            };
            #[cfg(feature = "docx")]
            if let Paragraph::Docx(paragraph) = para
                && (resolved_list.is_some()
                    || projection.is_some_and(ParagraphProjection::has_non_text_content))
            {
                let text = docx_code_text(paragraph, projection)?;
                if let Some(list) = resolved_list {
                    self.finish_code_block();
                    return self.write_code_list_item(list, &text);
                }
                self.write_code_block(style, &text);
                return Ok(());
            }
            #[cfg(feature = "doc")]
            if let Some(doc) = doc
                && let Paragraph::Doc(paragraph) = para
            {
                let text = doc_code_text(doc, paragraph)?;
                self.write_code_block(style, &text);
                return Ok(());
            }
            let text = displayed_paragraph_text(para)?;
            #[cfg(feature = "doc")]
            let text = if matches!(para, Paragraph::Doc(_)) && text.contains('\r') {
                text.replace('\r', "\n")
            } else {
                text
            };
            self.write_code_block(style, &text);
            return Ok(());
        }
        self.finish_code_block();
        #[cfg(any(feature = "doc", feature = "docx"))]
        let paragraph_start = self.buffer.len();
        if block == ParagraphBlock::Quote {
            self.buffer.push_str("> ");
            self.text_start = self.buffer.len();
        }
        if let Some(level) = explicit_heading_level.or(heading_level) {
            self.in_heading = true;
            self.buffer
                .extend(std::iter::repeat_n('#', usize::from(level)));
            self.buffer.push(' ');
        }

        #[cfg(feature = "odt")]
        if let (Paragraph::Odt(_), Some(list)) = (para, resolved_list) {
            self.write_list_prefix(list)?;
            self.write_literal(&displayed_paragraph_text(para)?);
            self.end_block();
            return Ok(());
        }

        #[cfg(feature = "odt")]
        if let Paragraph::Odt(paragraph) = para
            && self.write_whole_odt_hyperlink(paragraph)?
        {
            self.end_block();
            return Ok(());
        }

        // First check for paragraph-level equations (display math)
        #[cfg(feature = "docx")]
        {
            if let Paragraph::Docx(docx_para) = para {
                let display_equations = docx_para.paragraph_level_equations()?;
                if !display_equations.is_empty() {
                    if projection.is_some_and(ParagraphProjection::has_non_text_content) {
                        return Err(unrepresentable(
                            "Markdown export cannot combine DOCX inline semantics with a display equation paragraph",
                        ));
                    }
                    if let Some(label) =
                        resolved_list.filter(|item| item.list_type == ListType::Label)
                    {
                        self.write_list_prefix(label)?;
                    }
                    // This paragraph contains display equations
                    // Process runs and equations together in order
                    self.write_paragraph_with_display_equations(para, display_equations)?;
                    self.end_block();
                    return Ok(());
                }
            }
        }

        #[cfg(feature = "doc")]
        if let Some(doc) = doc
            && let Paragraph::Doc(paragraph) = para
        {
            // With styles enabled, each ordinary run is one independently
            // formatted piece. Fields, objects and breaks need projection
            // across runs. Unstyled output joins adjacent text before escaping.
            let ordinary = self.options.include_styles
                && paragraph.iter_runs().all(|run| {
                    !run.has_mtef_equation()
                        && !run.properties().is_spec
                        && run
                            .text()
                            .is_ok_and(|text| text.bytes().all(|byte| byte >= b' '))
                });
            if ordinary {
                if let Some(list_info) = resolved_list {
                    self.write_list_prefix(list_info)?;
                }
                for run in paragraph.iter_runs() {
                    let text = run.text()?;
                    if !text.is_empty() {
                        let position = run.properties().vertical_position;
                        self.write_formatted_text(
                            text,
                            RunFormatting {
                                bold: run.bold().unwrap_or(false),
                                italic: run.italic().unwrap_or(false),
                                strikethrough: run.strikethrough().unwrap_or(false),
                                underline: run.underline().unwrap_or(false),
                                vertical_pos: (position != litchi_core::VerticalPosition::Normal)
                                    .then_some(position),
                            },
                        );
                    }
                }
            } else {
                let (runs, pieces, omitted) = doc.project(paragraph)?;
                if omitted {
                    self.discard_paragraph(paragraph_start);
                    return Ok(());
                }
                if let Some(list_info) = resolved_list {
                    self.write_list_prefix(list_info)?;
                }
                let runs: Vec<Run> = runs.iter().cloned().map(Run::Doc).collect();
                self.write_pieces(&runs, pieces)?;
            }
            self.close_formatting();
            return self.end_doc_paragraph(paragraph, paragraph_start);
        }

        #[cfg(feature = "rtf")]
        if let Some((context, index)) = rtf
            && let Paragraph::Rtf(_) = para
        {
            let runs = para.runs()?;
            let texts = runs.iter().map(Run::text).collect::<Result<Vec<_>>>()?;
            let text = texts.concat();
            let list_info = resolved_list
                .cloned()
                .or_else(|| self.detect_list_item(&text));
            let skip = list_info
                .as_ref()
                .filter(|info| info.origin != ListOrigin::Semantic)
                .map_or(0, |info| info.content_start);
            if let Some(pieces) = context.project(index, &texts, skip)? {
                if let Some(list_info) = &list_info {
                    self.write_list_prefix(list_info)?;
                }
                self.write_pieces(&runs, pieces)?;
                self.close_formatting();
                self.end_block();
                return Ok(());
            }
        }

        #[cfg(feature = "docx")]
        if let Some(projection) = projection {
            let runs = para.runs()?;
            // A DOCX paragraph takes no list from its text, so its text is
            // not extracted for list detection.
            if let Some(list_info) = resolved_list {
                self.write_list_prefix(list_info)?;
            }
            let content_start = self.buffer.len();
            self.write_docx_projected_runs(&runs, projection)?;
            self.close_formatting();
            if self.omit_empty
                && (projection.omitted || !projection.links.is_empty())
                && self.buffer[content_start..].trim().is_empty()
            {
                if resolved_list.is_some() {
                    self.docx_levels.pop();
                }
                self.discard_paragraph(paragraph_start);
            } else if let Some(list) = resolved_list {
                self.end_docx_item(list, paragraph_start, content_start);
                if block == ParagraphBlock::Quote {
                    self.docx_levels.clear();
                }
            } else {
                self.end_block();
            }
            return Ok(());
        }

        // PERFORMANCE OPTIMIZATION:
        // For styled output (which needs runs anyway), get runs first and derive text from them.
        // This avoids parsing the paragraph XML twice (once for text(), once for runs()).
        // For plain text output, we still call text() as it's more efficient than getting runs.
        if self.options.include_styles {
            // Get runs once - this parses the paragraph XML
            let runs = para.runs()?;

            // FALLBACK: If no runs found (e.g., ODF paragraphs with direct text), use paragraph text
            if runs.is_empty() {
                let text = displayed_paragraph_text(para)?;
                if !text.is_empty() {
                    let list_info = resolved_list.cloned().or_else(|| {
                        Self::permits_text_list_fallback(para)
                            .then(|| self.detect_list_item(&text))
                            .flatten()
                    });
                    if let Some(list_info) = list_info {
                        self.write_list_prefix(&list_info)?;
                        if list_info.origin == ListOrigin::Semantic {
                            self.write_literal(&text);
                        } else {
                            self.write_literal(&list_info.content);
                        }
                    } else {
                        self.write_literal(&text);
                    }
                }
            } else {
                // Has runs - process them normally
                // Derive text from runs for list detection (cheaper than parsing XML again)
                // Text for list detection is extracted only where a
                // paragraph's text may make it a list item.
                let list_info = match resolved_list {
                    Some(info) => Some(info.clone()),
                    None if Self::permits_text_list_fallback(para) => {
                        self.detect_list_item(&self.extract_text_from_runs(&runs)?)
                    },
                    None => None,
                };
                if let Some(list_info) = list_info {
                    self.write_list_item_from_runs(&runs, &list_info)?;
                } else {
                    // Write runs with style information
                    for run in runs {
                        self.write_run(&run)?;
                    }
                }
            }
        } else {
            // Plain text mode - just get text directly (single XML parse)
            let text = displayed_paragraph_text(para)?;
            #[cfg(feature = "doc")]
            if let Paragraph::Doc(paragraph) = para {
                if let Some(list_info) = resolved_list {
                    self.write_list_prefix(list_info)?;
                }
                for (index, part) in text.split('\r').enumerate() {
                    if index > 0 {
                        self.paragraph_break();
                    }
                    self.write_literal(part);
                }
                return self.end_doc_paragraph(paragraph, paragraph_start);
            }

            let list_info = resolved_list.cloned().or_else(|| {
                Self::permits_text_list_fallback(para)
                    .then(|| self.detect_list_item(&text))
                    .flatten()
            });
            if let Some(list_info) = list_info {
                self.write_list_prefix(&list_info)?;
                if list_info.origin == ListOrigin::Semantic {
                    self.write_literal(&text);
                } else {
                    self.write_literal(&list_info.content);
                }
            } else {
                self.write_literal(&text);
            }
        }

        // Close any open formatting at paragraph boundary
        self.close_formatting();

        // Add paragraph break
        #[cfg(feature = "doc")]
        if let Paragraph::Doc(paragraph) = para {
            return self.end_doc_paragraph(paragraph, paragraph_start);
        }
        self.end_block();
        Ok(())
    }

    #[cfg(feature = "odt")]
    fn write_whole_odt_hyperlink(
        &mut self,
        paragraph: &litchi_odt::elements::text::Paragraph,
    ) -> Result<bool> {
        let odt = super::odt_error;
        let links = paragraph.hyperlinks().map_err(odt)?;
        if links.is_empty() {
            return Ok(false);
        }
        if links.len() != 1 {
            return Err(unrepresentable(
                "Markdown export cannot prove placement for multiple ODT hyperlinks in one paragraph",
            ));
        }
        let link = &links[0];
        if self.omit_empty
            && (link.href().is_none_or(|s| s.trim().is_empty())
                || link.text().map_err(odt)?.trim().is_empty())
        {
            self.write_literal(&paragraph.text().map_err(odt)?);
            return Ok(true);
        }
        link.validate().map_err(odt)?;
        let paragraph_text = paragraph.text().map_err(odt)?;
        let link_text = link.text().map_err(odt)?;
        if paragraph_text != link_text {
            return Err(unrepresentable(
                "Markdown export cannot prove mixed ODT hyperlink placement",
            ));
        }
        if link.target_frame_name().is_some()
            || link.name().is_some()
            || matches!(link.show(), Some(litchi_odt::elements::text::LinkShow::New))
        {
            return Err(unrepresentable(
                "Markdown export cannot preserve ODT hyperlink window or identity metadata",
            ));
        }
        let destination = link.href().ok_or_else(|| {
            crate::Error::new(crate::Code::CorruptFile, "an ODT hyperlink has no target")
        })?;
        self.close_formatting();
        self.flush_breaks();
        self.buffer.push('[');
        self.write_literal(&link_text);
        self.buffer.push_str("](<");
        self.buffer.push_str(&escape::link_destination(destination));
        self.buffer.push('>');
        if let Some(title) = link.title() {
            self.buffer.push_str(" \"");
            self.buffer.push_str(&escape::link_title(title));
            self.buffer.push('"');
        }
        self.buffer.push(')');
        Ok(true)
    }

    #[cfg(feature = "docx")]
    fn write_docx_projected_runs(
        &mut self,
        runs: &[Run],
        projection: &ParagraphProjection<'_>,
    ) -> Result<()> {
        if runs.len() != projection.runs.len() {
            return Err(invariant(
                "the DOCX Markdown run projection is not aligned with the paragraph runs",
            ));
        }
        let mut link_index = 0usize;
        let mut link_start = 0;
        let mut equations = projection.equations.iter().peekable();
        // Where the paragraph's content starts, and whether a page or column
        // break asks the content after it to start a new paragraph.
        let content_start = self.buffer.len();
        let mut paragraph_break = false;
        // An empty link occupies a boundary, including the one after the final run.
        let mut runs = runs.iter().zip(&projection.runs);
        for run_index in 0..=runs.len() {
            while let Some(equation) =
                equations.next_if(|equation| equation.before == run_index && !equation.in_link)
            {
                self.write_inline_equation(&equation.omml)?;
            }
            while let Some(link) = projection.links.get(link_index)
                && link.start_run == run_index
                && link.end_run == run_index
            {
                self.close_formatting();
                let start = self.begin_link();
                self.end_link(start, &link.destination, link.title.as_deref());
                link_index += 1;
            }
            let Some((run, projected)) = runs.next() else {
                break;
            };
            if let Some(link) = projection.links.get(link_index)
                && link.start_run == run_index
            {
                self.close_formatting();
                link_start = self.begin_link();
            }
            while let Some(equation) =
                equations.next_if(|equation| equation.before == run_index && equation.in_link)
            {
                self.write_inline_equation(&equation.omml)?;
            }

            if paragraph_break
                && !matches!(projected, RunProjection::Deleted)
                && !matches!(projected, RunProjection::Pieces(pieces)
                    if matches!(pieces.first(), Some(RunPiece::ParagraphBreak)))
            {
                self.close_formatting();
                if self.buffer.len() > content_start && !self.buffer.ends_with("\n\n") {
                    self.end_block();
                }
                paragraph_break = false;
            }
            match projected {
                RunProjection::Ordinary if self.options.include_styles => self.write_run(run)?,
                RunProjection::Ordinary => self.write_literal(&run.text()?),
                RunProjection::Deleted => {},
                RunProjection::Pieces(pieces) => {
                    for piece in pieces {
                        match piece {
                            RunPiece::Text(text) => {
                                if paragraph_break {
                                    self.close_formatting();
                                    if self.buffer.len() > content_start
                                        && !self.buffer.ends_with("\n\n")
                                    {
                                        self.end_block();
                                    }
                                    paragraph_break = false;
                                }
                                if self.options.include_styles {
                                    self.write_run_text(run, Some(text))?;
                                } else {
                                    self.write_literal(text);
                                }
                            },
                            RunPiece::ParagraphBreak => paragraph_break = true,
                            RunPiece::FieldEnd => {},
                        }
                    }
                },
                RunProjection::Objects(objects) => {
                    self.close_formatting();
                    for object in objects {
                        match object {
                            RunObject::Image(image) => {
                                if self.omit_empty && image.is_empty() {
                                    continue;
                                }
                                self.begin_inline_object();
                                image.write(&mut self.buffer);
                            },
                            #[cfg(feature = "markdown-equations")]
                            RunObject::Math(latex, image) => {
                                self.begin_inline_object();
                                self.buffer.push_str(&self.format_equation(latex, true));
                                if let Some(image) = image {
                                    image.write(&mut self.buffer);
                                }
                            },
                            #[cfg(feature = "markdown-equations")]
                            RunObject::Pending(_) => {
                                return Err(invariant("unresolved DOCX equation"));
                            },
                        }
                    }
                },
                RunProjection::Note(key) => {
                    self.close_formatting();
                    self.begin_inline_object();
                    key.write_reference(&mut self.buffer);
                },
            }

            if let Some(link) = projection.links.get(link_index)
                && link.start_run < link.end_run
                && link.end_run == run_index.saturating_add(1)
            {
                // A link's equations after its last run stay inside it.
                while let Some(equation) = equations
                    .next_if(|equation| equation.before == link.end_run && equation.in_link)
                {
                    self.write_inline_equation(&equation.omml)?;
                }
                self.close_formatting();
                self.end_link(link_start, &link.destination, link.title.as_deref());
                link_index = link_index.saturating_add(1);
            }
        }
        if link_index != projection.links.len() {
            return Err(invariant(
                "the DOCX Markdown hyperlink projection is not aligned with the paragraph runs",
            ));
        }
        for equation in equations {
            self.write_inline_equation(&equation.omml)?;
        }
        Ok(())
    }

    /// Write a DOC paragraph's projected pieces. Text takes its run's
    /// formatting; without styles, adjacent text is escaped as one string.
    #[cfg(any(feature = "doc", feature = "rtf"))]
    fn write_pieces(&mut self, runs: &[Run], pieces: Vec<(usize, Piece)>) -> Result<()> {
        let run_at = |index: usize| {
            runs.get(index).ok_or_else(|| {
                invariant("the Markdown inline projection is not aligned with the runs")
            })
        };
        let mut plain = String::new();
        let mut link_start = 0;
        for (index, piece) in pieces {
            match piece {
                Piece::Text(text) if self.options.include_styles => {
                    self.write_run_text(run_at(index)?, Some(&text))?;
                    continue;
                },
                Piece::Text(text) => {
                    plain.push_str(&text);
                    continue;
                },
                Piece::Plain(text) if !self.options.include_styles => {
                    plain.push_str(&text);
                    continue;
                },
                _ => {},
            }
            if !plain.is_empty() {
                self.write_literal(&std::mem::take(&mut plain));
            }
            match piece {
                Piece::Text(_) => {},
                Piece::Plain(text) => {
                    self.close_formatting();
                    self.write_literal(&text);
                },
                #[cfg(feature = "doc")]
                Piece::Run => self.write_run(run_at(index)?)?,
                Piece::Break => self.paragraph_break(),
                Piece::LinkStart => {
                    self.close_formatting();
                    link_start = self.begin_link();
                },
                Piece::LinkEnd { destination, title } => {
                    self.close_formatting();
                    self.end_link(link_start, &destination, title.as_deref());
                },
                Piece::Note(key) => {
                    self.close_formatting();
                    self.note_referenced(key);
                    self.begin_inline_object();
                    key.write_reference(&mut self.buffer);
                },
                #[cfg(feature = "doc")]
                Piece::Image(image) => {
                    self.close_formatting();
                    self.begin_inline_object();
                    image.write(&mut self.buffer);
                },
            }
        }
        if !plain.is_empty() {
            self.write_literal(&plain);
        }
        Ok(())
    }

    /// Write an inline equation of a paragraph as inline LaTeX math.
    #[cfg(all(feature = "docx", feature = "markdown-equations"))]
    fn write_inline_equation(&mut self, omml: &str) -> Result<()> {
        let latex = equation_latex(omml)?;
        self.close_formatting();
        let equation = self.format_equation(&latex, true);
        self.begin_inline_object();
        self.buffer.push_str(&equation);
        Ok(())
    }

    /// Without the `equation` feature, an inline equation is refused rather
    /// than dropped.
    #[cfg(all(feature = "docx", not(feature = "markdown-equations")))]
    fn write_inline_equation(&mut self, _omml: &str) -> Result<()> {
        Err(super::feature_required(
            "Markdown output of OMML equations",
            "equation",
        ))
    }

    /// Write a paragraph that contains display-level equations.
    ///
    /// This handles paragraphs where equations are direct children of the paragraph (not within runs).
    #[cfg(all(feature = "docx", feature = "markdown-equations"))]
    fn write_paragraph_with_display_equations(
        &mut self,
        para: &Paragraph,
        display_equations: Vec<String>,
    ) -> Result<()> {
        // For display equations, we'll write each equation on its own line
        // and interleave with any text content from runs
        let runs = para.runs()?;

        // Write all runs first (if any)
        for run in runs {
            let text = displayed_run_text(&run)?;
            if !text.trim().is_empty() {
                if self.options.equation_style == litchi_markdown::EquationStyle::Dollar {
                    self.write_literal(&text);
                } else {
                    self.buffer.push_str(&text);
                }
            }
        }

        if self.options.equation_style == litchi_markdown::EquationStyle::Dollar {
            use std::fmt::Write;
            for omml in display_equations {
                if !self.buffer.is_empty() && !self.buffer.ends_with("\n\n") {
                    self.buffer.push_str("\n\n");
                }
                write!(self.buffer, "$$\n{}\n$$", equation_latex(&omml)?)
                    .expect("writing to a string");
            }
            return Ok(());
        }

        // Add line break if there was text before equations
        if !self.buffer.ends_with("\n\n") && !self.buffer.ends_with('\n') {
            self.buffer.push('\n');
        }

        // Write display equations
        for omml_xml in display_equations {
            let latex = equation_latex(&omml_xml)?;

            // Display equations use display style (false = display mode)
            let equation_md = self.format_equation(&latex, false);
            self.buffer.push_str(&equation_md);
            self.buffer.push('\n');
        }

        Ok(())
    }

    /// Fallback for when equation feature is not enabled.
    #[cfg(all(feature = "docx", not(feature = "markdown-equations")))]
    fn write_paragraph_with_display_equations(
        &mut self,
        para: &Paragraph,
        display_equations: Vec<String>,
    ) -> Result<()> {
        if !display_equations.is_empty() {
            return Err(super::feature_required(
                "Markdown output of OMML equations",
                "equation",
            ));
        }
        for run in para.runs()? {
            self.write_run(&run)?;
        }
        Ok(())
    }

    /// Close any currently open formatting.
    /// This should be called at paragraph boundaries to ensure clean output.
    fn close_formatting(&mut self) {
        // Close the innermost marker first. Spaces between equally styled
        // runs stay inside the span, trailing whitespace follows the markers.
        let markers = match (
            self.current_bold,
            self.current_italic,
            self.current_strikethrough,
        ) {
            (false, false, false) => return,
            (true, false, false) => "**",
            (false, true, false) => "*",
            (true, true, false) => "***",
            (false, false, true) => "~~",
            (true, false, true) => "~~**",
            (false, true, true) => "~~*",
            (true, true, true) => "~~***",
        };
        let end = self.buffer.trim_end().len();
        if end == self.buffer.len() {
            self.buffer.push_str(markers);
        } else {
            self.buffer.insert_str(end, markers);
        }
        self.current_bold = false;
        self.current_italic = false;
        self.current_strikethrough = false;
    }

    /// Apply formatting changes by closing/opening markers as needed.
    /// Returns the text with appropriate formatting markers applied.
    fn apply_formatting(&mut self, bold: bool, italic: bool, strikethrough: bool) {
        if bold == self.current_bold
            && italic == self.current_italic
            && strikethrough == self.current_strikethrough
        {
            return;
        }

        self.close_formatting();
        if bold {
            self.buffer.push_str("**");
            self.current_bold = true;
        }
        if italic {
            self.buffer.push('*');
            self.current_italic = true;
        }
        if strikethrough {
            self.buffer.push_str("~~");
            self.current_strikethrough = true;
        }
    }

    /// Emit a direct underline as self-contained inline HTML. CommonMark has
    /// no underline syntax, while HTML keeps the semantics without carrying
    /// state across unrelated runs.
    fn write_underlined(&mut self, text: &str, bold: bool, italic: bool, strikethrough: bool) {
        self.close_formatting();
        self.buffer.push_str("<u>");
        if strikethrough {
            match self.options.strikethrough_style {
                litchi_markdown::StrikethroughStyle::Markdown => self.buffer.push_str("~~"),
                litchi_markdown::StrikethroughStyle::Html => self.buffer.push_str("<del>"),
            }
        }
        if bold {
            self.buffer.push_str("**");
        }
        if italic {
            self.buffer.push('*');
        }
        self.write_html_literal(text);
        if italic {
            self.buffer.push('*');
        }
        if bold {
            self.buffer.push_str("**");
        }
        if strikethrough {
            match self.options.strikethrough_style {
                litchi_markdown::StrikethroughStyle::Markdown => self.buffer.push_str("~~"),
                litchi_markdown::StrikethroughStyle::Html => self.buffer.push_str("</del>"),
            }
        }
        self.buffer.push_str("</u>");
    }

    fn run_has_direct_underline(run: &Run) -> Result<bool> {
        match run {
            #[cfg(feature = "doc")]
            Run::Doc(run) => Ok(run.underline().unwrap_or(false)),
            #[cfg(feature = "docx")]
            Run::Docx(run) => Ok(run.underline()?.unwrap_or(false)),
            #[cfg(feature = "rtf")]
            Run::Rtf(run) => Ok(run.underline()),
            #[cfg(feature = "odt")]
            // ODT spans do not resolve named-style formatting, so claiming an
            // underline here would be a guess.
            Run::Odt(_) => Ok(false),
            #[cfg(feature = "pages")]
            Run::Pages(_) => Ok(false),
        }
    }

    /// Write a run with formatting.
    ///
    /// **Note**: This method requires the `doc` or `ooxml` feature to be enabled.
    ///
    /// **Performance**: For OOXML runs, this uses a single XML parse to extract both
    /// text and properties simultaneously, providing 2x speedup over separate calls.
    #[allow(
        irrefutable_let_patterns,
        reason = "the element enum collapses to a single variant when only one format feature is enabled"
    )]
    pub(super) fn write_run(&mut self, run: &Run) -> Result<()> {
        #[cfg(feature = "doc")]
        if let Run::Doc(doc_run) = run
            && doc_run.has_image()
        {
            return Err(unrepresentable(
                "Markdown export cannot preserve DOC inline images without an image destination policy",
            ));
        }

        // First check if this run contains an equation
        if let Some(equation_markdown) = self.extract_equation_from_run(run)? {
            self.close_formatting();
            self.begin_inline_object();
            self.buffer.push_str(&equation_markdown);
            return Ok(());
        }
        #[cfg(feature = "doc")]
        if let Run::Doc(native) = run {
            let shown = doc_run_markdown_text(native)?;
            if shown.contains('\r') {
                for (index, part) in shown.split('\r').enumerate() {
                    if index > 0 {
                        self.paragraph_break();
                    }
                    self.write_run_text(run, Some(part))?;
                }
                return Ok(());
            }
            return self.write_run_text(run, Some(&shown));
        }
        self.write_run_text(run, None)
    }

    /// Write `text`, or the run's own text when `None`, with the run's
    /// formatting.
    #[allow(
        irrefutable_let_patterns,
        reason = "the element enum collapses to a single variant when only one format feature is enabled"
    )]
    fn write_run_text(&mut self, run: &Run, text: Option<&str>) -> Result<()> {
        use std::borrow::Cow;
        let shown = || match text {
            Some(text) => Ok(Cow::Borrowed(text)),
            None => displayed_run_text(run).map(Cow::Owned),
        };

        #[cfg(feature = "docx")]
        let (text, bold, italic, strikethrough, vertical_pos) = if let Run::Docx(docx_run) = run {
            let (own, props) = docx_run.get_text_and_properties()?;
            let text = text.map_or(Cow::Owned(own), Cow::Borrowed);
            if text.is_empty() {
                return Ok(());
            }
            (
                text,
                props.bold.unwrap_or(false),
                props.italic.unwrap_or(false),
                props.strikethrough.unwrap_or(false),
                props.vertical_position,
            )
        } else {
            // Fallback for non-OOXML runs (e.g., OLE format)
            let text = shown()?;
            if text.is_empty() {
                return Ok(());
            }
            (
                text,
                run.bold()?.unwrap_or(false),
                run.italic()?.unwrap_or(false),
                run.strikethrough()?.unwrap_or(false),
                run.vertical_position()?,
            )
        };

        #[cfg(all(feature = "doc", not(feature = "docx")))]
        let (text, bold, italic, strikethrough, vertical_pos) = {
            let text = shown()?;
            if text.is_empty() {
                return Ok(());
            }
            (
                text,
                run.bold()?.unwrap_or(false),
                run.italic()?.unwrap_or(false),
                run.strikethrough()?.unwrap_or(false),
                run.vertical_position()?,
            )
        };

        // For rtf, odf features (without doc/ooxml)
        #[cfg(not(any(feature = "doc", feature = "docx")))]
        let (text, bold, italic, strikethrough) = {
            let text = shown()?;
            if text.is_empty() {
                return Ok(());
            }
            (
                text,
                run.bold()?.unwrap_or(false),
                run.italic()?.unwrap_or(false),
                run.strikethrough()?.unwrap_or(false),
            )
        };

        let formatting = RunFormatting {
            bold,
            italic,
            strikethrough,
            underline: Self::run_has_direct_underline(run)?,
            #[cfg(any(feature = "doc", feature = "docx"))]
            vertical_pos,
        };
        self.write_formatted_text(&text, formatting);
        Ok(())
    }

    fn write_formatted_text(&mut self, text: &str, formatting: RunFormatting) {
        let text = self.normalize_line_endings(text);
        if !text.contains(MANUAL_LINE_BREAKS)
            || (self.in_heading
                && self.options.line_break_style == litchi_markdown::LineBreakStyle::Soft)
        {
            self.write_styled_text(&text, formatting);
        } else {
            for part in text.split_inclusive(MANUAL_LINE_BREAKS) {
                if let Some(line) = part.strip_suffix(MANUAL_LINE_BREAKS) {
                    let line = line.strip_suffix('\r').unwrap_or(line);
                    let visible = line.trim_end_matches([' ', '\t']);
                    if !visible.is_empty() {
                        self.write_styled_text(visible, formatting);
                    }
                    self.close_formatting();
                    self.buffer.push_str(&line[visible.len()..]);
                    self.manual_break();
                } else {
                    self.write_styled_text(part, formatting);
                }
            }
        }
    }

    fn write_styled_text(&mut self, text: &str, formatting: RunFormatting) {
        let changes_style = (
            self.current_bold,
            self.current_italic,
            self.current_strikethrough,
        ) != (formatting.bold, formatting.italic, formatting.strikethrough)
            || formatting.underline;
        let mut text = text;
        if self.in_heading && self.options.line_break_style == litchi_markdown::LineBreakStyle::Soft
        {
            if text.trim().is_empty() && text.contains(MANUAL_LINE_BREAKS) {
                self.write_normalized_literal(text);
                return;
            }
            if self.has_inline_content && changes_style {
                let leading = &text[..text.len() - text.trim_start().len()];
                let after_break = leading
                    .rmatch_indices(MANUAL_LINE_BREAKS)
                    .next()
                    .map_or(0, |(i, c)| i + c.len());
                if after_break > 0 || !self.pending_breaks.is_empty() {
                    self.close_formatting();
                    self.defer_heading_space(&text[..after_break]);
                    text = &text[after_break..];
                }
            }
        }
        let text = if !self.pending_breaks.is_empty() {
            let visible = text.trim_start_matches([' ', '\t']);
            self.pending_breaks
                .push_str(&text[..text.len() - visible.len()]);
            visible
        } else {
            text
        };
        if !self.begin_text(text) {
            return;
        }
        let RunFormatting {
            bold,
            italic,
            strikethrough,
            underline,
            #[cfg(any(feature = "doc", feature = "docx"))]
            vertical_pos,
        } = formatting;
        // Handle vertical position (superscript/subscript)
        // Note: vertical_position() is available when doc or ooxml features are enabled
        #[cfg(any(feature = "doc", feature = "docx"))]
        {
            use litchi_core::VerticalPosition;

            // Pre-calculate buffer size needed to minimize reallocations
            let mut needed_capacity = text.len();
            if vertical_pos.is_some() {
                needed_capacity += 11; // <sup></sup> or <sub></sub>
            }
            if strikethrough {
                needed_capacity += 9; // ~~ or <del></del>
            }
            if bold && italic {
                needed_capacity += 6; // ***
            } else if bold || italic {
                needed_capacity += 4; // ** or *
            }

            // Reserve capacity to avoid reallocations
            self.buffer.reserve(needed_capacity);

            // For superscript/subscript, we apply them directly and skip other formatting
            if let Some(pos) = vertical_pos {
                self.close_formatting();
                if underline {
                    self.buffer.push_str("<u>");
                }
                match self.options.script_style {
                    litchi_markdown::ScriptStyle::Html => match pos {
                        VerticalPosition::Superscript => {
                            self.buffer.push_str("<sup>");
                            self.write_html_literal(text);
                            self.buffer.push_str("</sup>");
                        },
                        VerticalPosition::Subscript => {
                            self.buffer.push_str("<sub>");
                            self.write_html_literal(text);
                            self.buffer.push_str("</sub>");
                        },
                        VerticalPosition::Normal => {
                            self.write_normalized_literal(text);
                        },
                    },
                    litchi_markdown::ScriptStyle::Unicode => {
                        // Convert to Unicode superscript/subscript characters
                        // Fall back to HTML tags for characters without Unicode equivalents
                        match pos {
                            VerticalPosition::Superscript => {
                                if litchi_markdown::unicode::can_convert_to_superscript(text) {
                                    // All characters can be converted to superscript
                                    let converted =
                                        litchi_markdown::unicode::convert_to_superscript(text);
                                    self.buffer.push_str(&converted);
                                } else {
                                    // Fall back to HTML for partial support
                                    self.buffer.push_str("<sup>");
                                    self.write_html_literal(text);
                                    self.buffer.push_str("</sup>");
                                }
                            },
                            VerticalPosition::Subscript => {
                                if litchi_markdown::unicode::can_convert_to_subscript(text) {
                                    // All characters can be converted to subscript
                                    let converted =
                                        litchi_markdown::unicode::convert_to_subscript(text);
                                    self.buffer.push_str(&converted);
                                } else {
                                    // Fall back to HTML for partial support
                                    self.buffer.push_str("<sub>");
                                    self.write_html_literal(text);
                                    self.buffer.push_str("</sub>");
                                }
                            },
                            VerticalPosition::Normal => {
                                self.write_normalized_literal(text);
                            },
                        }
                    },
                }
                if underline {
                    self.buffer.push_str("</u>");
                }
                return;
            }
        }

        // Pre-calculate buffer size for non-vertical-position formatting
        #[cfg(not(any(feature = "doc", feature = "docx")))]
        {
            let mut needed_capacity = text.len();
            if strikethrough {
                needed_capacity += 9; // ~~ or <del></del>
            }
            if bold && italic {
                needed_capacity += 6; // ***
            } else if bold || italic {
                needed_capacity += 4; // ** or *
            }
            self.buffer.reserve(needed_capacity);
        }

        let html_strike = strikethrough
            && self.options.strikethrough_style == litchi_markdown::StrikethroughStyle::Html;
        let emphasized = bold || italic || strikethrough;
        let mut content = text;
        if changes_style && emphasized {
            content = text.trim_start();
            if content.len() != text.len() {
                self.close_formatting();
                let leading = &text[..text.len() - content.len()];
                self.write_normalized_literal(leading);
                if content.is_empty() {
                    return;
                }
                self.flush_breaks();
            }
        }

        // The inline HTML wrappers close within this run, so their nested
        // emphasis also has to end before any trailing whitespace here.
        let (text, trailing) = if emphasized && (underline || html_strike) {
            content.split_at(content.trim_end().len())
        } else {
            (content, "")
        };
        if underline {
            self.write_underlined(text, bold, italic, strikethrough);
        } else if html_strike {
            // HTML strikethrough: must be self-contained per run
            // Close any open markdown formatting first
            self.close_formatting();

            // Apply HTML strikethrough with inline markdown formatting
            self.buffer.push_str("<del>");
            match (bold, italic) {
                (true, true) => {
                    self.buffer.push_str("***");
                    self.write_normalized_literal(text);
                    self.buffer.push_str("***");
                },
                (true, false) => {
                    self.buffer.push_str("**");
                    self.write_normalized_literal(text);
                    self.buffer.push_str("**");
                },
                (false, true) => {
                    self.buffer.push('*');
                    self.write_normalized_literal(text);
                    self.buffer.push('*');
                },
                (false, false) => {
                    self.write_html_literal(text);
                },
            }
            self.buffer.push_str("</del>");
        } else {
            // Markdown-style formatting: can span across runs
            self.apply_formatting(bold, italic, strikethrough);
            self.write_normalized_literal(text);
        }
        if !trailing.is_empty() {
            self.write_normalized_literal(trailing);
        }
    }

    /// Write a table to the buffer.
    ///
    /// **Note**: This method requires the `doc` or `ooxml` feature to be enabled.
    pub(super) fn write_table(&mut self, table: &Table) -> Result<()> {
        self.write_table_in(
            table,
            #[cfg(feature = "docx")]
            None,
            #[cfg(feature = "doc")]
            None,
            #[cfg(feature = "rtf")]
            None,
        )
    }

    /// Write a table, a DOC table with its document's fields, notes and
    /// pictures.
    pub(super) fn write_table_in(
        &mut self,
        table: &Table,
        #[cfg(feature = "docx")] docx: Option<PackageContext<'_, '_>>,
        #[cfg(feature = "doc")] doc: Option<&DocContext<'_>>,
        #[cfg(feature = "rtf")] rtf: Option<&RtfContext>,
    ) -> Result<()> {
        self.finish_code_block();
        #[cfg(feature = "docx")]
        self.docx_levels.clear();
        #[cfg(feature = "odt")]
        #[allow(irrefutable_let_patterns, reason = "ODT can be the only word format")]
        if let Table::Odt(source) = table {
            super::odt_table::write(
                &mut self.buffer,
                source,
                &self.options,
                &mut self.odt_repetitions,
            )?;
            self.end_block();
            return Ok(());
        }
        // Check if table has merged cells
        let has_merged_cells = self.table_has_merged_cells(table)?;
        let cell_data = extract_table_cell_data(
            table,
            #[cfg(feature = "docx")]
            docx,
            #[cfg(feature = "doc")]
            doc,
            #[cfg(feature = "rtf")]
            rtf,
        )?;

        match super::table::style(self.options.table_style, has_merged_cells) {
            TableStyle::Markdown => {
                self.write_markdown_table(&cell_data);
            },
            TableStyle::MinimalHtml => {
                self.write_html_table(table, &cell_data, false)?;
            },
            TableStyle::StyledHtml => {
                self.write_html_table(table, &cell_data, true)?;
            },
        }

        // Add spacing after table
        self.end_block();
        Ok(())
    }

    /// Check if a table has merged cells.
    ///
    /// Uses proper span analysis to detect merged cells by checking for:
    /// - Horizontal merges (gridSpan/colspan > 1)
    /// - Vertical merges (vMerge/rowspan > 1)
    ///
    /// **Performance**: Efficient analysis that reuses existing span computation.
    fn table_has_merged_cells(&self, table: &Table) -> Result<bool> {
        let rows = table.rows()?;
        if rows.is_empty() {
            return Ok(false);
        }

        // Quick check: Look for cells with gridSpan > 1 or vMerge attributes
        for row in &rows {
            let cells = row.cells()?;
            for cell in &cells {
                // Check horizontal merge (gridSpan)
                if cell.grid_span().unwrap_or(1) > 1 {
                    return Ok(true);
                }

                // Check vertical merge (vMerge) - only available for OOXML
                #[cfg(feature = "docx")]
                {
                    if cell.v_merge()?.is_some() {
                        return Ok(true);
                    }
                }
            }
        }

        Ok(false)
    }

    /// Write a table in Markdown format.
    ///
    /// **Performance**: Uses efficient single-pass escaping and minimizes allocations.
    /// Pre-extracts all cell data in a single optimized pass to avoid repeated parsing.
    fn write_markdown_table(&mut self, cell_data: &[Vec<Vec<CellPart>>]) {
        if cell_data.is_empty() {
            return;
        }

        // Pre-allocate buffer capacity
        let total_cells: usize = cell_data.iter().map(|row| row.len()).sum();
        self.buffer.reserve(total_cells * 50); // Estimate: ~50 bytes per cell

        // Write header row (first row) - always sequential
        let cell_count = cell_data[0].len();

        self.buffer.push('|');
        for parts in &cell_data[0] {
            self.buffer.push(' ');
            // Escape pipe and newline in a single pass
            self.write_markdown_cell(parts);
            self.buffer.push_str(" |");
        }
        self.buffer.push('\n');

        // Write separator row
        self.buffer.push('|');
        for _ in 0..cell_count {
            self.buffer.push_str("----------|");
        }
        self.buffer.push('\n');

        for row_texts in &cell_data[1..] {
            self.buffer.push('|');
            for parts in row_texts {
                self.buffer.push(' ');
                self.write_markdown_cell(parts);
                self.buffer.push_str(" |");
            }
            self.buffer.push('\n');
        }
    }

    /// Write a table cell's content: escaped text, equations as inline math
    /// whose `|` is written `\vert`, and links, note references and images
    /// with their `|` escaped, so that nothing ends the cell.
    fn write_markdown_cell(&mut self, parts: &[CellPart]) {
        #[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
        let mut link: Option<(&str, Option<&str>)> = None;
        for part in parts {
            match part {
                CellPart::Text(text) => self.write_markdown_escaped(text),
                #[cfg(any(feature = "doc", feature = "rtf"))]
                CellPart::ParagraphBreak => self.buffer.push(' '),
                #[cfg(any(feature = "doc", feature = "docx"))]
                CellPart::Math(latex) => {
                    let latex = latex.replace('|', "\\vert ");
                    let equation = self.format_equation(&latex, true);
                    self.buffer.push_str(&equation);
                },
                #[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
                CellPart::LinkStart { destination, title } => {
                    link = Some((destination, title.as_deref()));
                    self.buffer.push('[');
                },
                #[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
                CellPart::LinkEnd => {
                    let mut end = String::new();
                    if let Some((destination, title)) = link.take() {
                        write_link_end(&mut end, destination, title);
                    }
                    self.buffer.push_str(&end.replace('|', "\\|"));
                },
                #[cfg(feature = "doc")]
                CellPart::Note(key) => {
                    self.note_referenced(*key);
                    key.write_reference(&mut self.buffer);
                },
                #[cfg(any(feature = "doc", feature = "docx"))]
                CellPart::Image(image) => {
                    let mut markdown = String::new();
                    image.write(&mut markdown);
                    self.buffer.push_str(&markdown.replace('|', "\\|"));
                },
            }
        }
    }

    /// A table cell's content as HTML: escaped text, equations as inline
    /// math, links as `a` elements and images as `img` elements.
    fn cell_html(&mut self, parts: &[CellPart]) -> String {
        let mut html = String::new();
        for part in parts {
            match part {
                CellPart::Text(part) => Self::escape_html_to_buffer(&mut html, part),
                #[cfg(any(feature = "doc", feature = "rtf"))]
                CellPart::ParagraphBreak => html.push_str("<br>"),
                #[cfg(any(feature = "doc", feature = "docx"))]
                CellPart::Math(latex) => {
                    Self::escape_html_to_buffer(&mut html, &self.format_equation(latex, true));
                },
                #[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
                CellPart::LinkStart { destination, title } => {
                    html.push_str("<a href=\"");
                    escape_html_attribute(&mut html, destination);
                    html.push('"');
                    if let Some(title) = title {
                        html.push_str(" title=\"");
                        escape_html_attribute(&mut html, title);
                        html.push('"');
                    }
                    html.push('>');
                },
                #[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
                CellPart::LinkEnd => html.push_str("</a>"),
                #[cfg(feature = "doc")]
                CellPart::Note(key) => {
                    self.note_referenced(*key);
                    key.write_reference(&mut html);
                },
                #[cfg(any(feature = "doc", feature = "docx"))]
                CellPart::Image(image) => image.write_html(&mut html),
            }
        }
        html
    }

    /// Record a reference to `key`, whose definition follows the body.
    #[cfg(any(feature = "doc", feature = "rtf"))]
    fn note_referenced(&mut self, key: NoteKey) {
        if !self.notes.contains(&key) {
            self.notes.push(key);
        }
    }

    /// The notes referenced so far, in first-reference order.
    #[cfg(feature = "doc")]
    pub(super) fn referenced_notes(&self) -> &[NoteKey] {
        &self.notes
    }

    /// Write literal table text with escaped pipes and inline HTML line breaks.
    ///
    /// **Performance**: Single-pass escaping without intermediate allocations.
    fn write_markdown_escaped(&mut self, text: &str) {
        Self::escape_markdown_to_buffer(&mut self.buffer, text);
    }

    /// Helper function to escape markdown to a string buffer.
    ///
    /// **Performance**: Single-pass escaping without intermediate allocations.
    fn escape_markdown_to_buffer(buffer: &mut String, text: &str) {
        super::table::inline_text(buffer, text, "<br>").expect("writing to a string");
    }

    /// Write a table in HTML format with proper colspan and rowspan attributes.
    ///
    /// **Performance**: Uses efficient single-pass HTML escaping and minimizes allocations.
    /// Pre-extracts all cell data in a single optimized pass to avoid repeated parsing.
    ///
    /// **Merged Cells**: Properly handles merged cells by:
    /// - Adding `colspan` attributes for horizontal merges (gridSpan)
    /// - Adding `rowspan` attributes for vertical merges (vMerge)
    /// - Skipping cells that are covered by a merge
    ///
    /// **Styling**:
    /// - Styled tables (`styled = true`): Include indentation, line feeds, and CSS class
    /// - Minimal tables (`styled = false`): No indentation, no line feeds for compact output
    fn write_html_table(
        &mut self,
        table: &Table,
        cell_parts: &[Vec<Vec<CellPart>>],
        styled: bool,
    ) -> Result<()> {
        let mut cell_data: Vec<Vec<String>> = Vec::with_capacity(cell_parts.len());
        for row in cell_parts {
            let mut cells = Vec::with_capacity(row.len());
            for parts in row {
                cells.push(self.cell_html(parts));
            }
            cell_data.push(cells);
        }
        if cell_data.is_empty() {
            return Ok(());
        }

        // Pre-allocate buffer capacity to reduce reallocations
        // Estimate: ~100 bytes per cell on average
        let total_cells: usize = cell_data.iter().map(|row| row.len()).sum();
        self.buffer.reserve(total_cells * 100);

        // Analyze table to get span information (colspan/rowspan).
        let spans = analyze_table_spans(table)?;

        // Helper to format a single cell
        let format_cell =
            |text: &str, tag: &str, span: &CellSpan, cell_indent: Option<&str>| -> String {
                let mut cell_buffer = String::with_capacity(text.len() + 50);

                // Write cell indent if provided
                if let Some(indent) = cell_indent {
                    cell_buffer.push_str(indent);
                }

                // Write opening tag with colspan/rowspan attributes
                super::table::html_cell_start(&mut cell_buffer, tag, span.colspan, span.rowspan)
                    .expect("writing to a string");

                // The cell's content, already HTML.
                cell_buffer.push_str(text);

                // Write closing tag
                cell_buffer.push_str("</");
                cell_buffer.push_str(tag);
                cell_buffer.push('>');

                // Add line feed if indented
                if cell_indent.is_some() {
                    cell_buffer.push('\n');
                }

                cell_buffer
            };

        // Helper to format an entire row
        let format_row = |row_texts: &[String],
                          row_idx: usize,
                          tag: &str,
                          spans: &[Vec<CellSpan>],
                          cell_indent: Option<&str>|
         -> String {
            let mut row_buffer = String::with_capacity(row_texts.len() * 100);
            let mut grid_col = 0;
            let mut text_idx = 0;

            while text_idx < row_texts.len() {
                // Skip grid columns covered by merges
                while grid_col < spans.get(row_idx).map(|r| r.len()).unwrap_or(0)
                    && spans[row_idx][grid_col].skip
                {
                    grid_col += 1;
                }

                // Get span information for this cell
                let span_info = spans
                    .get(row_idx)
                    .and_then(|r| r.get(grid_col))
                    .copied()
                    .unwrap_or_else(CellSpan::new);

                // Skip this cell if it's covered by a merge
                if span_info.skip {
                    grid_col += 1;
                    continue;
                }

                // Format this cell
                let cell_html = format_cell(&row_texts[text_idx], tag, &span_info, cell_indent);
                row_buffer.push_str(&cell_html);

                // Move to next grid column and text index
                grid_col += span_info.colspan;
                text_idx += 1;
            }

            row_buffer
        };

        if styled {
            // STYLED TABLE: With indentation, line feeds, and CSS class
            let indent = " ".repeat(self.options.html_table_indent);
            let double_indent = format!("{}{}", indent, indent);

            self.buffer.push_str("<table>\n");

            for (row_idx, row_texts) in cell_data.iter().enumerate() {
                let tag = if row_idx == 0 { "th" } else { "td" };

                self.buffer.push_str(&indent);
                self.buffer.push_str("<tr>\n");
                self.buffer.push_str(&format_row(
                    row_texts,
                    row_idx,
                    tag,
                    &spans,
                    Some(&double_indent),
                ));
                self.buffer.push_str(&indent);
                self.buffer.push_str("</tr>\n");
            }

            self.buffer.push_str("</table>");
        } else {
            // MINIMAL TABLE: No indentation, no line feeds for compact output
            self.buffer.push_str("<table>");

            for (row_idx, row_texts) in cell_data.iter().enumerate() {
                let tag = if row_idx == 0 { "th" } else { "td" };

                self.buffer.push_str("<tr>");
                self.buffer
                    .push_str(&format_row(row_texts, row_idx, tag, &spans, None));
                self.buffer.push_str("</tr>");
            }

            self.buffer.push_str("</table>");
        }

        Ok(())
    }

    /// Helper function to escape HTML to a string buffer.
    ///
    /// **Performance**: Single-pass escaping that writes directly to the buffer,
    /// avoiding the 4 intermediate string allocations from chained `replace()` calls.
    fn escape_html_to_buffer(buffer: &mut String, text: &str) {
        super::table::html_text(buffer, text).expect("writing to a string");
    }

    /// Get the final markdown output.
    pub(super) fn finish(mut self) -> String {
        self.finish_code_block();
        self.close_formatting();
        self.buffer
    }

    /// Reserve additional capacity in the buffer.
    pub(super) fn reserve(&mut self, additional: usize) {
        self.buffer.reserve(additional);
    }

    /// Write document metadata as YAML front matter.
    ///
    /// If metadata is available and include_metadata is enabled,
    /// this writes the metadata as YAML front matter at the beginning of the document.
    #[cfg(feature = "yaml")]
    pub(super) fn write_metadata(&mut self, metadata: &Metadata) -> Result<()> {
        if !self.options.include_metadata {
            return Ok(());
        }

        let yaml_front_matter = super::yaml_front_matter(metadata)?;

        if !yaml_front_matter.is_empty() {
            self.buffer.push_str(&yaml_front_matter);
        }

        Ok(())
    }

    /// Refuse metadata output when its serializer is not compiled in.
    #[cfg(not(feature = "yaml"))]
    pub(super) fn write_metadata(&mut self, _metadata: &Metadata) -> Result<()> {
        Err(super::yaml_required())
    }

    /// Detect if a paragraph is a list item and extract list information.
    fn detect_list_item(&self, text: &str) -> Option<ListItemInfo> {
        let trimmed = text.trim_start();

        // Check for ordered lists: 1. 2. 3. or 1) 2) 3) or (1) (2) (3)
        if let Some(captures) = self.extract_ordered_list_marker(trimmed) {
            let marker = captures.0;
            let content = captures.1;
            let level = self.calculate_indent_level(text);
            return Some(ListItemInfo {
                list_type: ListType::Ordered,
                level,
                marker: marker.to_string(),
                content: content.to_string(),
                content_start: text.len().saturating_sub(content.len()),
                origin: ListOrigin::Text,
                indent: None,
            });
        }

        // Check for unordered lists: - * •
        if let Some(captures) = self.extract_unordered_list_marker(trimmed) {
            let marker = captures.0;
            let content = captures.1;
            let level = self.calculate_indent_level(text);
            return Some(ListItemInfo {
                list_type: ListType::Unordered,
                level,
                marker: marker.to_string(),
                content: content.to_string(),
                content_start: text.len().saturating_sub(content.len()),
                origin: ListOrigin::Text,
                indent: None,
            });
        }

        None
    }

    /// Extract ordered list marker and content.
    fn extract_ordered_list_marker<'a>(&self, text: &'a str) -> Option<(&'a str, &'a str)> {
        // Match patterns like: "1. ", "2) ", "(1) ", etc.
        if let Some(pos) = text.find('.')
            && pos > 0
            && text[..pos].chars().all(|c| c.is_ascii_digit())
        {
            let marker_end = pos + 1;
            if text.len() > marker_end && text.as_bytes()[marker_end] == b' ' {
                return Some((&text[..marker_end], &text[marker_end + 1..]));
            }
        }

        if let Some(pos) = text.find(')')
            && pos > 0
            && text[..pos].chars().all(|c| c.is_ascii_digit())
        {
            let marker_end = pos + 1;
            if text.len() > marker_end && text.as_bytes()[marker_end] == b' ' {
                return Some((&text[..marker_end], &text[marker_end + 1..]));
            }
        }

        // Check for parenthesized numbers: (1) (2) (3)
        if text.starts_with('(')
            && let Some(end_pos) = text.find(") ")
        {
            let inner = &text[1..end_pos];
            if inner.chars().all(|c| c.is_ascii_digit()) {
                return Some((&text[..end_pos + 1], &text[end_pos + 2..]));
            }
        }

        None
    }

    /// Extract unordered list marker and content.
    fn extract_unordered_list_marker<'a>(&self, text: &'a str) -> Option<(&'a str, &'a str)> {
        let markers = ["-", "*", "•"];

        for &marker in &markers {
            if let Some(remaining) = text.strip_prefix(marker)
                && (remaining.starts_with(' ') || remaining.starts_with('\t'))
            {
                return Some((marker, remaining.trim_start()));
            }
        }

        None
    }

    /// Calculate the indentation level based on leading spaces/tabs.
    fn calculate_indent_level(&self, text: &str) -> usize {
        let leading = text.len() - text.trim_start().len();
        leading.checked_div(self.options.list_indent).unwrap_or(0)
    }

    /// Extract equation content from a run and convert to markdown.
    ///
    /// Returns the markdown representation of the equation if one is found, None otherwise.
    fn extract_equation_from_run(&self, _run: &Run) -> Result<Option<String>> {
        // Try OOXML OMML equations first
        #[cfg(feature = "docx")]
        if let Run::Docx(docx_run) = _run
            && let Some(omml_xml) = docx_run.omml_equation()?
        {
            // Parse OMML and convert to LaTeX
            #[cfg(feature = "markdown-equations")]
            {
                let latex = equation_latex(&omml_xml)?;
                return Ok(Some(self.format_equation(&latex, true))); // true = inline
            }

            #[cfg(not(feature = "markdown-equations"))]
            {
                let _ = omml_xml;
                return Err(super::feature_required(
                    "Markdown output of OMML equations",
                    "equation",
                ));
            }
        }

        // Try OLE MTEF equations
        #[cfg(feature = "doc")]
        {
            // `Run` carries one variant per enabled format feature, so this
            // pattern is refutable in most builds and irrefutable in an
            // `doc`-only build; `if let` covers both without a wildcard arm that
            // would be unreachable in the latter.
            if let Run::Doc(ole_run) = _run
                && let Some(latex) = ole_run.mtef_equation_latex()
            {
                return Ok(Some(self.format_equation(latex, true)));
            }
        }

        Ok(None)
    }

    /// Format an equation with the appropriate delimiters.
    ///
    /// # Arguments
    /// * `equation` - The equation content (LaTeX)
    /// * `inline` - Whether this is an inline equation (true) or display equation (false)
    #[cfg(any(feature = "markdown-equations", feature = "doc", feature = "docx"))]
    fn format_equation(&self, equation: &str, inline: bool) -> String {
        if inline {
            match self.options.equation_style {
                litchi_markdown::EquationStyle::LaTeX => format!("\\({}\\)", equation),
                litchi_markdown::EquationStyle::Dollar => format!("${}$", equation),
            }
        } else {
            match self.options.equation_style {
                litchi_markdown::EquationStyle::LaTeX => format!("\\[{}\\]", equation),
                litchi_markdown::EquationStyle::Dollar => format!("$${}$$", equation),
            }
        }
    }

    /// Extract text from runs without re-parsing paragraph XML.
    ///
    /// **Performance**: This is much faster than calling `para.text()` when we already
    /// have the runs, as it avoids re-parsing the paragraph XML.
    ///
    /// For OOXML runs, this method is optimized to extract only text efficiently.
    fn extract_text_from_runs(&self, runs: &[Run]) -> Result<String> {
        // Pre-allocate capacity based on number of runs
        let mut text = String::with_capacity(runs.len() * 32);

        for run in runs {
            // For OOXML, just extract text without parsing properties
            // since we only need text for list detection
            let run_text = displayed_run_text(run)?;
            text.push_str(&run_text);
        }

        Ok(text)
    }

    /// Write a list item from runs with proper formatting.
    ///
    /// **Performance**: Takes pre-parsed runs to avoid re-parsing XML.
    fn write_list_item_from_runs(&mut self, runs: &[Run], list_info: &ListItemInfo) -> Result<()> {
        self.write_list_prefix(list_info)?;

        // Write runs, skipping the list marker portion
        // This is a simplified approach - we write all runs with their formatting
        // A more sophisticated implementation would skip the marker text in the first run
        let mut accumulated_len = 0;
        let marker_end_pos = list_info.content_start;

        for run in runs {
            // OPTIMIZATION: Get text first to check if we need to skip/process this run
            // Only parse properties if we actually need to write the run
            let run_text = displayed_run_text(run)?;
            let run_len = run_text.len();

            // Skip runs that are part of the marker
            if accumulated_len + run_len <= marker_end_pos {
                accumulated_len += run_len;
                continue;
            }

            // Partial skip if run contains marker end
            if accumulated_len < marker_end_pos && accumulated_len + run_len > marker_end_pos {
                let skip_chars = marker_end_pos - accumulated_len;
                // Write the portion after the marker
                let text_after_marker = run_text
                    .get(skip_chars..)
                    .ok_or_else(|| invariant("a list marker splits a UTF-8 code point"))?;

                // Create a temporary run-like structure with the remaining text
                // For now, just write the text - ideally we'd preserve formatting
                self.write_literal(text_after_marker);
                accumulated_len += run_len;
            } else {
                // Write the entire run with formatting
                self.write_run(run)?;
                accumulated_len += run_len;
            }
        }

        Ok(())
    }
}

#[cfg(all(test, feature = "docx"))]
mod tests {
    use litchi_markdown::{MarkdownOptions, ToMarkdown};

    use super::{ListItemInfo, ListOrigin, ListType, MarkdownWriter};
    use crate::view::document::{Paragraph, Run};
    use crate::{Code, Result};

    fn paragraph(properties: &str, text: &str) -> Paragraph {
        Paragraph::Docx(litchi_docx::Paragraph::new(
            format!(
                r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr>{properties}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"#
            )
            .into_bytes(),
        ))
    }

    #[test]
    fn golden_heading_uses_style_and_escapes_literal_markdown() -> Result<()> {
        let paragraph = paragraph(r#"<w:pStyle w:val="Heading3"/>"#, "A *literal* [title]");
        assert_eq!(paragraph.to_markdown()?, "### A \\*literal\\* \\[title\\]");
        Ok(())
    }

    #[test]
    fn literal_number_prefix_is_not_guessed_as_docx_numbering() -> Result<()> {
        let literal = paragraph("", "1. not a semantic list");
        assert_eq!(literal.to_markdown()?, "1\\. not a semantic list");
        Ok(())
    }

    #[test]
    fn quote_style_is_projected_as_a_commonmark_blockquote() -> Result<()> {
        let quote = paragraph(r#"<w:pStyle w:val="IntenseQuote"/>"#, "quoted *text*");
        assert_eq!(quote.to_markdown()?, "> quoted \\*text\\*");
        Ok(())
    }

    #[test]
    fn code_style_is_projected_as_an_unannotated_fenced_block() -> Result<()> {
        let code = paragraph(r#"<w:pStyle w:val="CodeBlock"/>"#, "let x = ~~~~;");
        assert_eq!(code.to_markdown()?, "~~~~~\nlet x = ~~~~;\n~~~~~");
        Ok(())
    }

    #[test]
    fn code_list_items_preserve_backticks_spaces_and_line_breaks() -> Result<()> {
        let mut writer = MarkdownWriter::new(MarkdownOptions::new());
        let item = ListItemInfo::ordered(0, "3.".into());
        let code = paragraph(r#"<w:pStyle w:val="Preformatted"/>"#, "`a``b`&#10; x ");
        writer.write_paragraph_with_projection(
            &code,
            Some(&item),
            None,
            None,
            #[cfg(feature = "doc")]
            None,
            #[cfg(feature = "rtf")]
            None,
        )?;
        let markdown = writer.finish();
        assert_eq!(markdown, "3. ``` `a``b` ```<br>`  x  `\n\n");
        let html = litchi_markdown::reader::Snapshot::read(&markdown)
            .unwrap()
            .to_html()
            .unwrap();
        assert!(html.contains("<li><code>`a``b`</code><br><code> x </code></li>"));
        Ok(())
    }

    fn assert_unresolved_numbering_refused(num_id: u32) {
        let properties =
            format!(r#"<w:numPr><w:ilvl w:val="2"/><w:numId w:val="{num_id}"/></w:numPr>"#);
        let paragraph = paragraph(&properties, "item");
        let error = paragraph
            .to_markdown()
            .expect_err("unresolved numbering must be refused");
        assert_eq!(error.code(), Code::UnsupportedElement, "{error:?}");
        assert!(error.message().contains("resolved numbering"), "{error:?}");
    }

    #[test]
    fn bullet_numbering_without_package_definitions_is_refused() {
        assert_unresolved_numbering_refused(7);
    }

    #[test]
    fn ordered_numbering_without_package_definitions_is_refused() {
        assert_unresolved_numbering_refused(8);
    }

    #[test]
    fn unknown_numbering_without_package_definitions_is_refused() {
        assert_unresolved_numbering_refused(4_294_967_295);
    }

    #[test]
    fn zero_list_indent_is_safe_for_textual_fallback() -> Result<()> {
        let mut writer = MarkdownWriter::new(MarkdownOptions::new().with_list_indent(0));
        let item = ListItemInfo {
            list_type: ListType::Unordered,
            level: 4,
            marker: "•".to_owned(),
            content: "item".to_owned(),
            content_start: 0,
            origin: ListOrigin::Text,
            indent: None,
        };
        writer.write_list_prefix(&item)?;
        writer.write_literal(&item.content);
        assert_eq!(writer.finish(), "- item");
        Ok(())
    }

    #[test]
    fn textual_fallback_tracks_multibyte_prefix_boundaries() {
        let writer = MarkdownWriter::new(MarkdownOptions::new());
        let Some(info) = writer.detect_list_item("\u{2003}• text") else {
            panic!("textual bullet should be recognized");
        };
        assert_eq!(info.content, "text");
        assert_eq!("\u{2003}• text".get(info.content_start..), Some("text"));
        assert!("\u{2003}• text".is_char_boundary(info.content_start));
    }

    #[cfg(feature = "markdown-equations")]
    #[test]
    fn equation_conversion_failure_is_propagated() {
        let paragraph = Paragraph::Docx(litchi_docx::Paragraph::new(
            br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath><m:f><m:num/><m:bogus/></m:f></m:oMath></w:p>"#.to_vec(),
        ));
        assert!(paragraph.to_markdown().is_err());
    }

    #[test]
    fn html_script_text_is_entity_and_markdown_escaped() {
        let mut writer = MarkdownWriter::new(MarkdownOptions::new());
        writer.write_html_literal("<&> *");
        assert_eq!(writer.finish(), "&lt;&amp;&gt; \\*");
    }

    #[test]
    fn direct_docx_underline_uses_escaped_inline_html() -> Result<()> {
        let run = Run::Docx(litchi_docx::Run::new(
            br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:u w:val="single"/></w:rPr><w:t>A &amp; *literal*</w:t></w:r>"#
                .to_vec(),
        ));
        assert_eq!(run.to_markdown()?, "<u>A &amp; \\*literal\\*</u>");
        Ok(())
    }

    #[test]
    fn markdown_table_text_escapes_ampersands_and_normalizes_crlf() {
        let mut output = String::new();
        MarkdownWriter::escape_markdown_to_buffer(&mut output, "&copy;\r\nnext");
        assert_eq!(output, "\\&copy;<br>next");
    }
}

#[cfg(all(test, feature = "odt"))]
mod odt_tests {
    use litchi_markdown::ToMarkdown;
    use litchi_odt::elements::text::{Hyperlink, LinkShow};

    use crate::view::document::Paragraph;
    use crate::{Code, Result};

    #[test]
    fn whole_paragraph_hyperlink_has_compact_golden_markdown() -> Result<()> {
        let mut link = Hyperlink::with_href("https://example.test/a b", "ODT [link]")?;
        link.set_title("tip \"one\"");
        let mut paragraph = litchi_odt::elements::text::Paragraph::new();
        paragraph.add_hyperlink(link)?;

        assert_eq!(
            Paragraph::Odt(paragraph).to_markdown()?,
            "[ODT \\[link\\]](<https://example.test/a%20b> \"tip \\\"one\\\"\")"
        );
        Ok(())
    }

    #[test]
    fn mixed_or_window_targeted_hyperlinks_are_refused() -> Result<()> {
        let mut mixed = litchi_odt::elements::text::Paragraph::new();
        mixed.set_text("prefix ");
        mixed.add_hyperlink(Hyperlink::with_href("https://example.test", "link")?)?;
        let error = Paragraph::Odt(mixed)
            .to_markdown()
            .expect_err("mixed hyperlink placement must be refused");
        assert_eq!(error.code(), Code::UnsupportedElement, "{error:?}");

        let mut windowed = Hyperlink::with_href("https://example.test", "link")?;
        windowed.set_show(Some(LinkShow::New));
        let mut paragraph = litchi_odt::elements::text::Paragraph::new();
        paragraph.add_hyperlink(windowed)?;
        let error = Paragraph::Odt(paragraph)
            .to_markdown()
            .expect_err("window-targeted hyperlinks must be refused");
        assert_eq!(error.code(), Code::UnsupportedElement, "{error:?}");
        Ok(())
    }
}

/// Append the end of a link, `](<destination> "title")`, to `output`. The
/// destination is already escaped.
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
fn write_link_end(output: &mut String, destination: &str, title: Option<&str>) {
    output.push_str("](<");
    output.push_str(destination);
    output.push('>');
    if let Some(title) = title {
        output.push_str(" \"");
        output.push_str(&escape::link_title(title));
        output.push('"');
    }
    output.push(')');
}

/// Preserve page and column boundaries until a detached DOC run is rendered.
#[cfg(feature = "doc")]
fn doc_run_markdown_text(run: &litchi_doc::Run) -> Result<std::borrow::Cow<'_, str>> {
    let raw = run.text()?;
    let props = run.properties();
    if !raw.contains(['\x0c', '\x0e']) || (props.is_spec && props.symbol.is_some()) {
        return Ok(run.displayed_text());
    }
    let text = litchi_doc::parts::text::plain_text_breaks(raw);
    if props.is_spec && raw.contains('\0') {
        Ok(std::borrow::Cow::Owned(text.replace('\0', "")))
    } else {
        Ok(text)
    }
}

/// A run's text as the document displays it: a DOC run shows the characters
/// its special characters stand for ([`litchi_doc::Run::displayed_text`]).
fn displayed_run_text(run: &Run) -> Result<String> {
    match run {
        #[cfg(feature = "doc")]
        Run::Doc(run) => Ok(doc_run_markdown_text(run)?.into_owned()),
        #[allow(
            unreachable_patterns,
            reason = "the other variants depend on enabled formats"
        )]
        _ => run.text(),
    }
}

/// A code delimiter must be longer than any matching run in its contents.
fn code_delimiter_len(text: &str, marker: u8) -> usize {
    let mut longest = 0;
    let mut current = 0;
    for byte in text.bytes() {
        if byte == marker {
            current += 1;
            longest = longest.max(current);
        } else {
            current = 0;
        }
    }
    longest + 1
}

/// Verbatim code uses the text Word shows, including link labels. Deletions,
/// field results and symbols follow the same projection as ordinary prose.
#[cfg(feature = "docx")]
fn docx_code_text(
    paragraph: &litchi_docx::Paragraph,
    projection: Option<&ParagraphProjection<'_>>,
) -> Result<String> {
    let equation = || unrepresentable("Markdown export cannot place a DOCX equation in code");
    if !paragraph.paragraph_level_equations()?.is_empty() {
        return Err(equation());
    }
    let Some(projection) = projection else {
        if !paragraph.omml_equations()?.is_empty() {
            return Err(equation());
        }
        return Ok(paragraph.text()?);
    };
    if !projection.equations.is_empty() {
        return Err(equation());
    }

    let runs = paragraph.runs()?;
    if runs.len() != projection.runs.len() {
        return Err(invariant(
            "the DOCX Markdown run projection is not aligned with the paragraph runs",
        ));
    }
    let mut text = String::new();
    for (run, projected) in runs.iter().zip(&projection.runs) {
        match projected {
            RunProjection::Ordinary => {
                if run.omml_equation()?.is_some() {
                    return Err(equation());
                }
                text.push_str(&run.text()?);
            },
            RunProjection::Deleted => {},
            RunProjection::Pieces(pieces) => {
                for piece in pieces {
                    match piece {
                        RunPiece::Text(shown) => text.push_str(shown),
                        RunPiece::ParagraphBreak => text.push('\n'),
                        RunPiece::FieldEnd => {},
                    }
                }
            },
            RunProjection::Objects(_) | RunProjection::Note(_) => {
                return Err(unrepresentable(
                    "Markdown export cannot place a DOCX image or note reference in code",
                ));
            },
        }
    }
    Ok(text)
}

/// The text of the DOC paragraph `paragraph` styled as a code block: its
/// projected text, without field instructions. A paragraph with a link, a
/// note reference or a picture is refused, as a code block holds text only.
#[cfg(feature = "doc")]
fn doc_code_text(doc: &DocContext<'_>, paragraph: &litchi_doc::Paragraph) -> Result<String> {
    let (runs, pieces, _) = doc.project(paragraph)?;
    let mut text = String::new();
    for (index, piece) in pieces {
        match piece {
            Piece::Text(piece) | Piece::Plain(piece) => text.push_str(&piece),
            Piece::Break => text.push('\n'),
            Piece::Run => {
                if let Some(run) = runs.get(index) {
                    text.push_str(&run.displayed_text());
                }
            },
            _ => {
                return Err(unrepresentable(
                    "Markdown export cannot combine DOC inline semantics with a code-block paragraph style",
                ));
            },
        }
    }
    Ok(text)
}

/// A paragraph's text as the document displays it; see [`displayed_run_text`].
fn displayed_paragraph_text(paragraph: &Paragraph) -> Result<String> {
    match paragraph {
        #[cfg(feature = "doc")]
        Paragraph::Doc(doc) => {
            if doc.iter_runs().any(|run| run.properties().is_spec) {
                let mut text = String::new();
                for run in doc.iter_runs() {
                    text.push_str(&doc_run_markdown_text(run)?);
                }
                Ok(text)
            } else {
                Ok(litchi_doc::parts::text::plain_text_breaks(doc.text()?).into_owned())
            }
        },
        #[allow(
            unreachable_patterns,
            reason = "the other variants depend on enabled formats"
        )]
        _ => paragraph.text(),
    }
}

/// `markdown` without C0 control characters other than tab and line feed.
/// A remaining field mark, note reference or object anchor has no text.
#[cfg(feature = "doc")]
pub(super) fn without_controls(markdown: String) -> String {
    fn forbidden(byte: u8) -> bool {
        byte.is_ascii_control() && !matches!(byte, b'\t' | b'\n')
    }
    // Return the start of the first block that needs compaction. Long image
    // data and other clean runs can stay in place or move in one copy.
    fn first_control_block(bytes: &[u8]) -> Option<usize> {
        let (blocks, tail) = bytes.as_chunks::<32>();
        if let Some(i) = blocks.iter().position(|block| {
            block
                .iter()
                .fold(false, |found, &byte| found | forbidden(byte))
        }) {
            Some(i * 32)
        } else {
            tail.iter()
                .any(|&byte| forbidden(byte))
                .then_some(blocks.len() * 32)
        }
    }
    let Some(mut block) = first_control_block(markdown.as_bytes()) else {
        return markdown;
    };
    let mut bytes = markdown.into_bytes();
    let mut written = block;
    loop {
        let end = (block + 32).min(bytes.len());
        for read in block..end {
            let byte = bytes[read];
            if !forbidden(byte) {
                bytes[written] = byte;
                written += 1;
            }
        }
        let next = first_control_block(&bytes[end..]).map_or(bytes.len(), |offset| end + offset);
        bytes.copy_within(end..next, written);
        written += next - end;
        if next == bytes.len() {
            break;
        }
        block = next;
    }
    bytes.truncate(written);
    String::from_utf8(bytes).expect("removing ASCII controls preserves UTF-8")
}

#[cfg(all(test, feature = "doc"))]
#[test]
fn markdown_control_filter_preserves_utf8_across_block_boundaries() {
    let image = "aZ+/7".repeat(100_000);
    let source = format!("前\x01{image}🐉\x7f{image}\n\t完");
    assert_eq!(
        without_controls(source),
        format!("前{image}🐉{image}\n\t完")
    );
    for prefix in 0..65 {
        let mut source = "é".repeat(prefix);
        source.extend((0..=127).map(char::from));
        source.push('🐉');
        let expected: String = source
            .chars()
            .filter(|c| !c.is_ascii_control() || matches!(c, '\t' | '\n'))
            .collect();
        assert_eq!(without_controls(source), expected);
    }
}

#[cfg(all(test, feature = "doc"))]
#[test]
fn markdown_control_filter_compacts_sparse_controls_in_the_original_allocation() {
    let text = "文à\tα\n".repeat(91);
    let expected = text.repeat(3);
    let source = format!("\0{text}\u{7f}{text}\x13\x14{text}\r");
    let allocation = source.as_ptr();
    let filtered = without_controls(source);
    assert_eq!(filtered, expected);
    assert_eq!(filtered.as_ptr(), allocation);
}
