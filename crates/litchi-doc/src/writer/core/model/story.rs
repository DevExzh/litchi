use super::{CharacterFormatting, ParagraphFormatting, WriteError};
use crate::writer::footnotes::Reference;
use std::collections::HashMap;

pub(in crate::writer::core) type NoteStoryData = (Vec<u8>, Vec<u8>, u32);
pub(in crate::writer::core) struct HeaderStoryData {
    pub(in crate::writer::core) plcfhdd: Vec<u8>,
    pub(in crate::writer::core) fields: Vec<u8>,
    pub(in crate::writer::core) char_count: u32,
    /// Story-relative anchor CPs of header floating items with their kind
    /// (in story order, which is CP-ascending by construction).
    pub(in crate::writer::core) shape_anchor_cps: Vec<(u32, FloatingAnchorKind)>,
}

/// `PlcfHdd` slot of the odd page header, which Word uses as the default
/// header when the document does not use facing pages.
pub(in crate::writer::core) const HEADER_SLOT_ODD: usize = 7;
/// `PlcfHdd` slot of the even page header.
pub(in crate::writer::core) const HEADER_SLOT_EVEN: usize = 6;
/// `PlcfHdd` slot of the first page header.
pub(in crate::writer::core) const HEADER_SLOT_FIRST: usize = 10;
/// Number of global separator stories before the first section's stories.
pub(in crate::writer::core) const HEADER_SLOT_BASE: usize = 6;

/// Which header a floating text box or picture is anchored in.
///
/// The writer emits the section properties each kind needs automatically:
/// even headers enable DOP `fFacingPages`, first-page headers enable SEP
/// `fTitlePage`, because appending the anchor creates the corresponding
/// header story.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum HeaderKind {
    /// Odd page header; Word's default header.
    Odd,
    /// Even page header (requires facing pages, enabled automatically).
    Even,
    /// First page header (requires a different first page, enabled
    /// automatically).
    FirstPage,
}

/// One section-specific header or footer story kind.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SectionHeaderFooterKind {
    OddHeader,
    EvenHeader,
    FirstHeader,
    OddFooter,
    EvenFooter,
    FirstFooter,
}

impl SectionHeaderFooterKind {
    /// The section-relative header-story slot used by this story.
    pub(in crate::writer::core) const fn relative_slot(self) -> usize {
        match self {
            Self::EvenHeader => 0,
            Self::OddHeader => 1,
            Self::EvenFooter => 2,
            Self::OddFooter => 3,
            Self::FirstHeader => 4,
            Self::FirstFooter => 5,
        }
    }
}

/// Header/footer paragraphs selected for one main-story section.
#[derive(Debug, Default)]
pub(in crate::writer::core) struct SectionHeaderFooter {
    pub odd_header: Option<Vec<HeaderFooterBlockData>>,
    pub even_header: Option<Vec<HeaderFooterBlockData>>,
    pub first_header: Option<Vec<HeaderFooterBlockData>>,
    pub odd_footer: Option<Vec<HeaderFooterBlockData>>,
    pub even_footer: Option<Vec<HeaderFooterBlockData>>,
    pub first_footer: Option<Vec<HeaderFooterBlockData>>,
}

impl HeaderKind {
    /// The `PlcfHdd` slot holding this header kind's story.
    pub(in crate::writer::core) fn slot(self) -> usize {
        match self {
            Self::Odd => HEADER_SLOT_ODD,
            Self::Even => HEADER_SLOT_EVEN,
            Self::FirstPage => HEADER_SLOT_FIRST,
        }
    }
}

/// A floating-item anchor paragraph appended to a header's paragraphs.
pub(in crate::writer::core) struct HeaderAnchor {
    /// `PlcfHdd` slot of the header holding the anchor.
    pub(in crate::writer::core) slot: usize,
    /// Paragraph index within that slot's paragraph list.
    pub(in crate::writer::core) paragraph_index: usize,
    /// Which floating item the anchor belongs to.
    pub(in crate::writer::core) kind: FloatingAnchorKind,
}

pub(in crate::writer::core) struct CommentStoryData {
    pub(in crate::writer::core) owners: Vec<u8>,
    pub(in crate::writer::core) references: Vec<u8>,
    pub(in crate::writer::core) text_positions: Vec<u8>,
    pub(in crate::writer::core) bookmark_names: Vec<u8>,
    pub(in crate::writer::core) bookmark_starts: Vec<u8>,
    pub(in crate::writer::core) bookmark_ends: Vec<u8>,
    pub(in crate::writer::core) extended_metadata: Vec<u8>,
    pub(in crate::writer::core) char_count: u32,
}

pub(in crate::writer::core) struct BookmarkTableData {
    pub(in crate::writer::core) names: Vec<u8>,
    pub(in crate::writer::core) starts: Vec<u8>,
    pub(in crate::writer::core) ends: Vec<u8>,
}

pub(in crate::writer::core) struct RevisionWriterData {
    pub(in crate::writer::core) indexes: HashMap<String, u16>,
    pub(in crate::writer::core) table: Vec<u8>,
}

/// Represents a text run with formatting
#[derive(Debug, Clone)]
pub(in crate::writer::core) struct TextRun {
    /// Text content
    pub(in crate::writer::core) text: String,
    /// Character formatting
    pub(in crate::writer::core) formatting: CharacterFormatting,
    /// Index into `Builder::pictures` when this run is a picture
    /// (a single 0x0001 inline or 0x0008 floating picture character).
    pub(in crate::writer::core) picture_index: Option<u32>,
    /// Index into `Builder::shapes` when this run is a floating
    /// drawing-shape anchor (a single 0x0008 character).
    pub(in crate::writer::core) shape_index: Option<u32>,
}

/// Represents a paragraph
#[derive(Debug, Clone)]
pub(in crate::writer::core) struct WritableParagraph {
    /// Inline references, keyed by the number of preceding runs in this
    /// paragraph. They travel with it when table cells are laid out.
    pub(in crate::writer::core) references: Vec<(usize, Reference)>,
    /// Text runs in this paragraph
    pub(in crate::writer::core) runs: Vec<TextRun>,
    /// Paragraph formatting
    pub(in crate::writer::core) formatting: ParagraphFormatting,
}

pub(in crate::writer::core) enum Item<'a> {
    Run(&'a TextRun),
    Reference(Reference, usize),
}

impl WritableParagraph {
    pub(in crate::writer::core) fn items(&self) -> impl Iterator<Item = Item<'_>> {
        let mut markers = self.references.iter().peekable();
        let mut runs = self.runs.iter();
        std::iter::from_fn(move || {
            let before = self.runs.len() - runs.len();
            if let Some(&(_, id)) = markers.next_if(|(at, _)| *at == before) {
                Some(Item::Reference(id, before))
            } else {
                runs.next().map(Item::Run)
            }
        })
    }
}

pub(in crate::writer::core) fn writable_paragraph_from_runs(
    runs: Vec<(String, CharacterFormatting)>,
    formatting: ParagraphFormatting,
) -> WritableParagraph {
    let runs = if runs.is_empty() {
        vec![TextRun {
            text: String::new(),
            formatting: CharacterFormatting::default(),
            picture_index: None,
            shape_index: None,
        }]
    } else {
        runs.into_iter()
            .map(|(text, formatting)| TextRun {
                text,
                formatting,
                picture_index: None,
                shape_index: None,
            })
            .collect()
    };
    WritableParagraph {
        runs,
        formatting,
        references: Vec::new(),
    }
}

/// One formatted paragraph in a header or footer story.
///
/// The paragraph owns its runs so callers can build content without tying the
/// writer to temporary buffers. Paragraph marks are emitted by the writer and
/// therefore MUST NOT be embedded in run text passed to [`Self::from_runs`].
#[derive(Debug, Clone)]
pub struct HeaderFooterParagraph {
    pub(in crate::writer::core) runs: Vec<(String, CharacterFormatting)>,
    pub(in crate::writer::core) items: Option<Vec<ParagraphItem>>,
    pub(in crate::writer::core) formatting: ParagraphFormatting,
}

/// A typed block in a DOC header or footer story.
#[derive(Debug, Clone)]
#[allow(
    clippy::large_enum_variant,
    reason = "header stories are authored once and moved into the writer"
)]
pub enum HeaderFooterBlock {
    /// A paragraph in document order.
    Paragraph(HeaderFooterParagraph),
    /// A table in document order.
    Table(HeaderFooterTable),
}

/// A table authored in a DOC header or footer story.
#[derive(Debug, Clone, Default)]
pub struct HeaderFooterTable {
    /// Rows in document order.
    pub rows: Vec<HeaderFooterTableRow>,
}

/// One row in a [`HeaderFooterTable`].
#[derive(Debug, Clone, Default)]
pub struct HeaderFooterTableRow {
    /// Cells in grid order. Horizontal merge continuation cells are included.
    pub cells: Vec<HeaderFooterTableCell>,
    /// Native DOC row and cell formatting.
    pub formatting: crate::writer::tap::TableRow,
}

/// One cell in a [`HeaderFooterTableRow`].
#[derive(Debug, Clone, Default)]
pub struct HeaderFooterTableCell {
    /// Paragraphs and nested tables in document order.
    pub blocks: Vec<HeaderFooterBlock>,
}

/// Materialized header/footer content used by the DOC serializer.
#[derive(Debug, Clone)]
#[allow(
    clippy::large_enum_variant,
    reason = "header stories are serialized once and retained only during build"
)]
pub(in crate::writer::core) enum HeaderFooterBlockData {
    Paragraph(WritableParagraph),
    Table(WritableTable),
}

impl HeaderFooterParagraph {
    /// Construct a plain paragraph containing one run.
    pub fn plain(text: impl Into<String>) -> Self {
        Self {
            runs: vec![(text.into(), CharacterFormatting::default())],
            items: None,
            formatting: ParagraphFormatting::default(),
        }
    }

    /// Construct a paragraph from owned character runs and paragraph formatting.
    #[must_use]
    pub fn from_runs(
        runs: Vec<(String, CharacterFormatting)>,
        formatting: ParagraphFormatting,
    ) -> Self {
        Self {
            runs,
            items: None,
            formatting,
        }
    }

    /// Construct a paragraph from typed text and picture items.
    #[must_use]
    pub fn from_items(items: Vec<ParagraphItem>, formatting: ParagraphFormatting) -> Self {
        Self {
            runs: Vec::new(),
            items: Some(items),
            formatting,
        }
    }

    /// Construct a paragraph containing one inert Word field.
    ///
    /// The instruction is transported verbatim and is never evaluated.
    pub fn field(
        instruction: impl Into<String>,
        result: impl Into<String>,
        result_formatting: CharacterFormatting,
    ) -> Result<Self, WriteError> {
        let instruction = instruction.into();
        let result = result.into();
        if instruction.is_empty() {
            return Err(WriteError::InvalidData(
                "DOC header/footer field instruction is empty".to_string(),
            ));
        }
        if instruction
            .chars()
            .chain(result.chars())
            .any(|character| character == '\r' || matches!(character as u32, 0x0013..=0x0015))
        {
            return Err(WriteError::InvalidData(
                "DOC header/footer field text contains a structural control character".to_string(),
            ));
        }
        let special = CharacterFormatting {
            special: Some(true),
            ..CharacterFormatting::default()
        };
        let hidden = CharacterFormatting {
            field_vanish: Some(true),
            ..CharacterFormatting::default()
        };
        Ok(Self::from_runs(
            vec![
                ("\u{0013}".to_string(), special.clone()),
                (instruction, hidden),
                ("\u{0014}".to_string(), special.clone()),
                (result, result_formatting),
                ("\u{0015}".to_string(), special),
            ],
            ParagraphFormatting::default(),
        ))
    }

    /// Character runs in document order.
    #[must_use]
    pub fn runs(&self) -> &[(String, CharacterFormatting)] {
        &self.runs
    }

    /// Paragraph-level formatting.
    #[must_use]
    pub fn formatting(&self) -> &ParagraphFormatting {
        &self.formatting
    }

    pub(in crate::writer::core) fn items(&self) -> Option<&[ParagraphItem]> {
        self.items.as_deref()
    }
}

/// Represents a table cell
#[derive(Debug, Clone)]
pub(in crate::writer::core) struct TableCell {
    /// Paragraphs in the cell
    pub(in crate::writer::core) paragraphs: Vec<WritableParagraph>,
    /// Tables nested in this cell, in document order.
    pub(in crate::writer::core) nested_tables: Vec<WritableTable>,
}

/// Represents a table row
#[derive(Debug, Clone)]
pub(in crate::writer::core) struct TableRow {
    /// Cells in the row
    pub(in crate::writer::core) cells: Vec<TableCell>,
    /// Row and cell layout encoded in the row mark's TAP properties.
    pub(in crate::writer::core) formatting: crate::writer::tap::TableRow,
}

/// Represents a table
#[derive(Debug, Clone)]
pub(in crate::writer::core) struct WritableTable {
    /// Number of parent cell paragraphs before this table. By default a
    /// builder appends nested tables after all paragraphs in the cell.
    pub(in crate::writer::core) after_paragraphs: Option<usize>,
    /// Rows in the table
    pub(in crate::writer::core) rows: Vec<TableRow>,
}

/// A picture queued for embedding, with its placement mode.
#[derive(Debug, Clone)]
pub(in crate::writer::core) struct WriterPicture {
    /// The picture data and display dimensions.
    pub(in crate::writer::core) picture: crate::writer::images::Picture,
    /// Shape id allocated at insert time (shared sequence with shapes).
    pub(in crate::writer::core) shape_id: u32,
    /// Position and wrapping when the picture floats; `None` for inline.
    pub(in crate::writer::core) floating: Option<crate::writer::images::FloatingPosition>,
}

/// A primitive drawing shape queued for the drawing layer.
#[derive(Debug, Clone)]
pub(in crate::writer::core) struct WriterShape {
    /// The shape geometry, size, and colors.
    pub(in crate::writer::core) shape: crate::writer::shapes::Shape,
    /// Shape id allocated at insert time (shared sequence with pictures).
    pub(in crate::writer::core) shape_id: u32,
    /// Position and wrapping.
    pub(in crate::writer::core) position: crate::writer::images::FloatingPosition,
    /// Textbox story text when the shape is a text box.
    pub(in crate::writer::core) text: Option<String>,
}

/// What kind of floating content a 0x0008 anchor character refers to.
#[derive(Debug, Clone, Copy)]
pub(in crate::writer::core) enum FloatingAnchorKind {
    /// Index into `Builder::pictures`.
    Picture(u32),
    /// Index into `Builder::shapes`.
    Shape(u32),
}

/// One item of a paragraph added with
/// [`Builder::add_paragraph_items`](super::Builder::add_paragraph_items).
#[derive(Debug, Clone)]
pub enum ParagraphItem {
    /// An inline note or comment reference, emitted at this point in the text.
    Reference(Reference),
    /// Text with its character formatting.
    Text(String, CharacterFormatting),
    /// An inline picture.
    Picture(crate::writer::images::Picture, CharacterFormatting),
    /// A floating picture anchored at this point.
    FloatingPicture(
        crate::writer::images::Picture,
        crate::writer::images::FloatingPosition,
        CharacterFormatting,
    ),
}
