//! Typed generic nodes for legacy Word documents.
//!
//! A node keeps the handle, its kind, its positional path and the native
//! value it stands for. Main-story paragraphs stay lazy: a point lookup or a
//! body walk carries the borrowed paragraph text, and the native paragraph
//! (properties and runs) is built only when the node's format or runs are
//! read. Every other value is the one native element the path selected,
//! shared behind an `Arc` so cloning a node never copies document content.

mod paragraph;
mod run;
mod table;
use run::run_props;
pub(super) use run::{run_fill, shading_value};

use std::borrow::Cow;
use std::sync::{Arc, OnceLock};

use litchi_core::{FileFormat, Position};

use super::Doc;
use super::children::Children;
use super::marks::visible;
use super::spec::{self, Kind};
use crate::error::Result;
use crate::node::{
    Children as ViewChildren, Format, NodePath, PathStep, Preview, Project, Source, Value,
    ViewOptions,
};
use crate::path::navigate::ElementKind;
use crate::value::{Color, Length};
use litchi_doc::parts::text::display_text_breaks;

/// A chart series in a table cell adds two steps below its OLE field.
const MAX_STEPS: usize = 8;

/// DOC character positions and the counts of the document's tables
/// fit in 32 bits. Expand to full [`PathStep`]s only on a path read.
#[derive(Clone, Copy)]
pub(crate) struct Steps {
    positions: [u32; MAX_STEPS],
    kinds: [Kind; MAX_STEPS],
    len: u8,
}

impl Steps {
    pub(super) const EMPTY: Self = Self {
        positions: [0; MAX_STEPS],
        kinds: [Kind::Document; MAX_STEPS],
        len: 0,
    };

    /// These steps followed by `kind` at `position`; a path already at the
    /// longest DOC depth keeps its steps (no DOC element nests deeper).
    pub(super) const fn then(mut self, kind: Kind, position: Position) -> Self {
        if (self.len as usize) < MAX_STEPS {
            self.kinds[self.len as usize] = kind;
            self.positions[self.len as usize] = position.get() as u32;
            self.len += 1;
        }
        self
    }

    pub(super) const fn len(&self) -> usize {
        self.len as usize
    }

    /// Step `index`, written as the path spells it.
    fn step<'f>(&self, index: usize, doc: &'f Doc) -> PathStep<'f> {
        step_of(
            self.kinds[index],
            Position::new(self.positions[index] as usize),
            doc,
        )
    }

    /// The last step, `None` at the root.
    pub(super) fn last<'f>(&self, doc: &'f Doc) -> Option<PathStep<'f>> {
        self.len().checked_sub(1).map(|index| self.step(index, doc))
    }
}

/// The path step of `kind` at `position`: the collections are bare, and a
/// style is its identifier (`/styles/Heading1`).
fn step_of(kind: Kind, position: Position, doc: &Doc) -> PathStep<'_> {
    match kind {
        Kind::Document => PathStep::new("document"),
        Kind::Body => PathStep::new("body"),
        Kind::Comments => PathStep::new("comments"),
        Kind::Watermark => PathStep::new("watermark"),
        Kind::Styles => PathStep::new("styles"),
        Kind::Numbering => PathStep::new("numbering"),
        Kind::Style => match u16::try_from(position.get())
            .ok()
            .and_then(|istd| doc.style_id(istd))
        {
            Some(id) => PathStep::new(id),
            None => PathStep::at(kind.name(), position),
        },
        kind => PathStep::at(kind.name(), position),
    }
}

/// A header, footer, note or comment story.
pub(crate) enum Story {
    HeaderFooter(litchi_doc::HeaderFooter),
    Note(litchi_doc::Footnote),
    Comment(litchi_doc::Comment),
}

impl Story {
    pub(super) fn paragraphs(&self) -> &[litchi_doc::Paragraph] {
        match self {
            Self::HeaderFooter(story) => &story.paragraphs,
            Self::Note(story) => &story.paragraphs,
            Self::Comment(story) => &story.paragraphs,
        }
    }
}

/// The native value a node stands for.
#[derive(Clone)]
pub(crate) enum Item<'f> {
    Picture(Arc<super::objects::Picture>),
    Ole(Arc<super::ole::Object>),
    Chart(Arc<super::chart::Chart>),
    Watermark(Arc<[litchi_doc::shape::Watermark]>),
    Revision(Arc<litchi_doc::Revision>),
    FormField(Arc<litchi_doc::LegacyFormField>),
    /// The root, the body or the comment collection.
    Bare,
    /// An ordinary main-story paragraph (`/body/p[N]`).
    BodyParagraph {
        position: Position,
        /// The paragraph text, when the node came from the body walk.
        text: Option<&'f str>,
        /// The native paragraph, built on the first format or run read.
        built: OnceLock<Arc<litchi_doc::Paragraph>>,
    },
    /// A paragraph of a table cell or a story.
    Paragraph(Arc<litchi_doc::Paragraph>),
    /// Cell paragraph, its index including nested content and grid width in twips.
    CellParagraph(Arc<litchi_doc::Cell>, usize, Option<i32>),
    /// A run. `span` is its UTF-16 range in a main-story paragraph's text,
    /// the leaf edit target; runs of other paragraphs have none.
    Run {
        run: Arc<litchi_doc::Run>,
        body: Option<(Position, u32, u32)>,
    },
    Table(Arc<litchi_doc::Table>),
    Column(Arc<litchi_doc::Table>, usize),
    Row(Arc<litchi_doc::Row>),
    Cell(Arc<litchi_doc::Cell>, Option<i32>),
    Story {
        story: Arc<Story>,
        /// The note's 1-based ordinal (`footnote[N]`); 0 for other stories.
        number: usize,
    },
    /// A style (`istd`) and its direct properties, parsed on first read.
    Style(u16, OnceLock<Arc<super::parts::StyleView>>),
    /// A list definition, by index into `PlfLst`.
    AbstractNum(usize),
    /// A list instance, by index into `PlfLfo`.
    Num(usize),
    /// Level `level` of definition `definition`, with its properties.
    Level {
        definition: usize,
        level: &'f litchi_doc::ListLevel,
        view: OnceLock<Arc<super::parts::LevelView>>,
    },
    Hyperlink(Arc<super::marks::Link>),
    Bookmark(Arc<litchi_doc::Bookmark>),
    Field(Arc<litchi_doc::FieldText>),
    Toc(Arc<litchi_doc::FieldText>),
    Section(&'f litchi_doc::section::Section),
    /// A tab stop of a paragraph.
    Tab(litchi_doc::parts::pap::TabStop),
    /// A break character and its document character position.
    Break(char, u32),
    TextBox(Arc<super::marks::TextBox>),
    Shape(&'f litchi_doc::parts::spa::ShapeAnchor),
    /// An equation object of a paragraph.
    Equation(Arc<super::equations::Equation>),
}

// Nodes move through every query; keep this one no larger
// than it is (the unified node is as large as its largest format node).
#[cfg(target_pointer_width = "64")]
const _: () = assert!(size_of::<Node<'static>>() <= 144);

/// A node of a DOC document.
#[derive(Clone)]
pub struct Node<'f> {
    pub(super) doc: &'f Doc,
    pub(super) kind: Kind,
    pub(super) item: Item<'f>,
    pub(super) steps: Steps,
    /// The spelled-out steps of a path deeper than [`NodePath`] carries by
    /// value, built on the first read of such a path.
    paths: OnceLock<Box<[PathStep<'f>]>>,
}

impl<'f> Node<'f> {
    pub(super) const fn root(doc: &'f Doc) -> Self {
        Self {
            doc,
            kind: Kind::Document,
            item: Item::Bare,
            steps: Steps::EMPTY,
            paths: OnceLock::new(),
        }
    }

    pub(super) const fn body(doc: &'f Doc) -> Self {
        Self {
            doc,
            kind: Kind::Body,
            item: Item::Bare,
            steps: Steps::EMPTY.then(Kind::Body, Position::new(0)),
            paths: OnceLock::new(),
        }
    }

    pub(super) const fn comments(doc: &'f Doc) -> Self {
        Self {
            doc,
            kind: Kind::Comments,
            item: Item::Bare,
            steps: Steps::EMPTY.then(Kind::Comments, Position::new(0)),
            paths: OnceLock::new(),
        }
    }

    pub(super) fn paragraph(doc: &'f Doc, position: Position) -> Self {
        Self::body_paragraph(doc, position, None)
    }

    pub(super) fn paragraph_with_text(doc: &'f Doc, position: Position, text: &'f str) -> Self {
        Self::body_paragraph(doc, position, Some(text))
    }

    fn body_paragraph(doc: &'f Doc, position: Position, text: Option<&'f str>) -> Self {
        Self {
            doc,
            kind: Kind::Paragraph,
            item: Item::BodyParagraph {
                position,
                text,
                built: OnceLock::new(),
            },
            steps: Steps::EMPTY
                .then(Kind::Body, Position::new(0))
                .then(Kind::Paragraph, position),
            paths: OnceLock::new(),
        }
    }

    /// A child of `self` with its own kind, value and last step.
    pub(super) fn child(&self, kind: Kind, item: Item<'f>, position: Position) -> Self {
        Self {
            doc: self.doc,
            kind,
            item,
            steps: self.steps.then(kind, position),
            paths: OnceLock::new(),
        }
    }

    /// A top-level story node (`/header[N]`, `/footnote[N]`).
    pub(super) fn story(doc: &'f Doc, kind: Kind, story: Arc<Story>, position: Position) -> Self {
        let number = match kind {
            Kind::Footnote | Kind::Endnote => position.get().saturating_add(1),
            _ => 0,
        };
        Self {
            doc,
            kind,
            item: Item::Story { story, number },
            steps: Steps::EMPTY.then(kind, position),
            paths: OnceLock::new(),
        }
    }

    pub(super) fn cell(&self, row: &litchi_doc::Row, cell: litchi_doc::Cell, index: usize) -> Self {
        let width = row
            .properties()
            .and_then(|p| {
                let bounds = p.cell_boundaries.get(index..)?.get(..2)?;
                Some(i32::from(bounds[1]) - i32::from(bounds[0]))
            })
            .filter(|w| *w >= 0);
        self.child(
            Kind::Cell,
            Item::Cell(Arc::new(cell), width),
            Position::new(index),
        )
    }

    /// The element kind.
    #[must_use]
    pub const fn element_kind(&self) -> Kind {
        self.kind
    }

    /// The zero-based position of an ordinary main-story paragraph, the
    /// identity shared by reads and the leaf body editor. `None` for every
    /// other node, paragraphs of cells and stories included.
    #[must_use]
    pub const fn paragraph_position(&self) -> Option<Position> {
        match self.item {
            Item::BodyParagraph { position, .. } => Some(position),
            _ => None,
        }
    }

    /// For a run of an ordinary main-story paragraph: the paragraph's
    /// position and the run's UTF-16 range in the paragraph's text.
    #[must_use]
    pub(crate) const fn body_run(&self) -> Option<(Position, u32, u32)> {
        match self.item {
            Item::Run { body, .. } => body,
            _ => None,
        }
    }

    /// The document of the node.
    pub(crate) const fn doc(&self) -> &'f Doc {
        self.doc
    }

    /// The native run of a run node.
    pub(crate) fn run(&self) -> Option<&litchi_doc::Run> {
        match &self.item {
            Item::Run { run, .. } => Some(run),
            _ => None,
        }
    }

    /// The paragraph text for a paragraph node.
    ///
    /// # Errors
    ///
    /// Returns a typed DOC error when the paragraph's story cannot be read.
    pub fn paragraph_text(&self) -> Result<Option<Cow<'_, str>>> {
        self.doc.check_source()?;
        match &self.item {
            Item::BodyParagraph { position, text, .. } => {
                self.doc.current_paragraph(*position, *text).map(Some)
            },
            Item::Paragraph(p) => Ok(Some(super::tracked::paragraph_text(p)?)),
            Item::CellParagraph(cell, index, _) => Ok(Some(super::tracked::paragraph_text(
                &cell.paragraphs_including_nested()[*index],
            )?)),
            _ => Ok(None),
        }
    }

    /// The native paragraph of a paragraph node, built on first use for a
    /// main-story paragraph.
    pub(crate) fn native_paragraph(&self) -> Result<Option<&litchi_doc::Paragraph>> {
        match &self.item {
            Item::BodyParagraph {
                position, built, ..
            } => {
                if let Some(paragraph) = built.get() {
                    return Ok(Some(paragraph));
                }
                let paragraph = self
                    .doc
                    .reader()?
                    .body_paragraph(*position)?
                    .ok_or_else(|| {
                        crate::Error::new(
                            crate::Code::PathNotFound,
                            "the DOC paragraph is outside the main story",
                        )
                        .with_format(FileFormat::Doc)
                    })?;
                let _ = built.set(Arc::new(paragraph));
                Ok(built.get().map(AsRef::as_ref))
            },
            Item::Paragraph(paragraph) => Ok(Some(paragraph)),
            Item::CellParagraph(cell, index, _) => {
                Ok(cell.paragraphs_including_nested().get(*index))
            },
            _ => Ok(None),
        }
    }

    /// The node's text: a paragraph, run, cell or story; `None` otherwise.
    ///
    /// # Errors
    ///
    /// Returns a typed DOC error when the text's story cannot be read.
    pub fn text(&self) -> Result<Option<Cow<'_, str>>> {
        match &self.item {
            Item::BodyParagraph { .. } | Item::Paragraph(_) | Item::CellParagraph(..) => {
                self.paragraph_text()
            },
            Item::Run { run, .. } => Ok(Some(visible(run.text()?))),
            Item::Cell(cell, _) => Ok(Some(match super::tracked::cell_text(self.doc, cell)? {
                Cow::Borrowed(text) => visible(text),
                text => text,
            })),
            Item::Story { story, .. } => {
                let mut text = String::new();
                for (index, paragraph) in story.paragraphs().iter().enumerate() {
                    if index > 0 {
                        text.push('\n');
                    }
                    text.push_str(&super::tracked::paragraph_text(paragraph)?);
                }
                // A header or footer story ends with a guard paragraph mark.
                let end = text.trim_end_matches('\n').len();
                text.truncate(end);
                Ok(Some(Cow::Owned(text)))
            },
            Item::FormField(form) => Ok(form.cached_result().map(display_text_breaks)),
            Item::Revision(rev) => Ok(Some(display_text_breaks(
                self.doc.reader()?.revision_text(rev),
            ))),
            Item::Chart(chart) => Ok(chart.text(self).map(Cow::Borrowed)),
            Item::Watermark(marks) => Ok(marks[0].text.as_deref().map(Cow::Borrowed)),
            Item::Hyperlink(link) => Ok(Some(link.text())),
            Item::Field(field) | Item::Toc(field) => {
                Ok(field.result.as_deref().map(super::marks::result_text))
            },
            Item::TextBox(text_box) => {
                // The last stored paragraph mark closes the text-box story.
                let text = &text_box.text_box.text;
                Ok(Some(visible(text.strip_suffix('\r').unwrap_or(text))))
            },
            _ => Ok(None),
        }
    }

    #[must_use]
    pub fn kind(&self) -> &'static str {
        self.kind.type_name()
    }

    #[must_use]
    pub const fn file_format(&self) -> FileFormat {
        FileFormat::Doc
    }

    #[must_use]
    pub fn path(&self) -> NodePath<'_> {
        let len = self.steps.len();
        let doc = self.doc;
        if let Some(path) = NodePath::inline_with(len, |index| self.steps.step(index, doc)) {
            return path;
        }
        NodePath::new(
            self.paths
                .get_or_init(|| (0..len).map(|index| self.steps.step(index, doc)).collect()),
        )
    }

    /// The node's own last path step; `None` for the root.
    pub(super) fn last_step(&self) -> Option<PathStep<'f>> {
        self.steps.last(self.doc)
    }

    /// The body position of the ordinary main-story paragraph this node is,
    /// or is a run, hyperlink or tab stop of, read from the node's path.
    pub(crate) fn body_paragraph_of(&self) -> Option<Position> {
        let steps = &self.steps;
        (steps.len() >= 2 && steps.kinds[0] == Kind::Body && steps.kinds[1] == Kind::Paragraph)
            .then(|| Position::new(steps.positions[1] as usize))
    }

    /// The kind of the first step of the node's path.
    pub(crate) fn top_kind(&self) -> Option<Kind> {
        (self.steps.len() > 0).then_some(self.steps.kinds[0])
    }

    /// The node's own position among its kind's siblings.
    pub(crate) fn own_position(&self) -> Option<Position> {
        let len = self.steps.len();
        len.checked_sub(1)
            .map(|last| Position::new(self.steps.positions[last] as usize))
    }

    /// The node's native value.
    pub(crate) const fn item(&self) -> &Item<'f> {
        &self.item
    }

    /// A top-level part or mark node (`/styles`, `/bookmark[N]`).
    pub(super) fn top(doc: &'f Doc, kind: Kind, item: Item<'f>, position: Position) -> Self {
        Self {
            doc,
            kind,
            item,
            steps: Steps::EMPTY.then(kind, position),
            paths: OnceLock::new(),
        }
    }

    #[must_use]
    pub fn positional_path(&self) -> NodePath<'_> {
        self.path()
    }

    pub fn children(&self) -> ViewChildren<'_, 'f> {
        ViewChildren::doc(Children::of(self))
    }

    /// The note number a `footnote[N]`/`endnote[N]` selector compares.
    pub(super) const fn number(&self) -> Option<usize> {
        match self.item {
            Item::Story { number, .. } if number > 0 => Some(number),
            _ => None,
        }
    }

    pub(super) fn format_props(&self) -> Result<Format<'_>> {
        let doc = self.doc;
        let (props, source) = match &self.item {
            Item::BodyParagraph { .. } | Item::Paragraph(_) | Item::CellParagraph(..) => {
                return self.paragraph_format(None);
            },
            Item::Run { run, .. } => (
                run_props(run),
                NodeProps::Run {
                    run,
                    doc,
                    replay: false,
                },
            ),
            Item::Column(table, c) => (spec::COLUMN_PROPS, NodeProps::Column(table, *c)),
            Item::Table(table) => (spec::TABLE_PROPS, NodeProps::Table(table)),
            Item::Row(row) => (spec::ROW_PROPS, NodeProps::Row(row)),
            Item::Cell(cell, width) => (spec::CELL_PROPS, NodeProps::Cell(cell, *width, doc)),
            Item::Story { story, number } => match story.as_ref() {
                Story::HeaderFooter(story) => {
                    (spec::STORY_PROPS, NodeProps::HeaderFooter(story, doc))
                },
                Story::Note(note) => (spec::NOTE_PROPS, NodeProps::Note(*number, note, doc)),
                Story::Comment(comment) => {
                    (spec::COMMENT_PROPS, NodeProps::Comment { comment, doc })
                },
            },
            Item::Bare => match self.kind {
                Kind::Document => (spec::DOCUMENT_PROPS, NodeProps::Document(doc)),
                Kind::Styles => (
                    spec::STYLES_PROPS,
                    NodeProps::Count(
                        doc.reader()?
                            .stylesheet()
                            .map_or(0, |sheet| sheet.styles().iter().flatten().count()),
                        0,
                    ),
                ),
                Kind::Numbering => (
                    spec::NUMBERING_PROPS,
                    NodeProps::Count(
                        super::parts::structures(doc).len(),
                        super::parts::num_count(doc),
                    ),
                ),
                _ => return Ok(Format::empty()),
            },
            Item::Style(istd, view) => {
                let view = match view.get() {
                    Some(view) => view,
                    None => {
                        let Some(sheet) = doc.reader()?.stylesheet() else {
                            return Ok(Format::empty());
                        };
                        let Some(style) = sheet.get(*istd) else {
                            return Ok(Format::empty());
                        };
                        let _ = view.set(Arc::new(super::parts::StyleView::of(sheet, style)));
                        view.get().ok_or_else(|| {
                            crate::Error::new(crate::Code::InternalError, "DOC style view missing")
                        })?
                    },
                };
                (
                    spec::STYLE_PROPS,
                    NodeProps::Style {
                        doc,
                        istd: *istd,
                        view,
                    },
                )
            },
            Item::AbstractNum(at) => (
                spec::ABSTRACT_NUM_PROPS,
                NodeProps::AbstractNum { doc, at: *at },
            ),
            Item::Num(at) => (spec::NUM_PROPS, NodeProps::Num { doc, at: *at }),
            Item::Level {
                definition,
                level,
                view,
            } => {
                let view = view.get_or_init(|| {
                    Arc::new(super::parts::LevelView::of(doc, *definition, level.level))
                });
                (
                    spec::LEVEL_PROPS,
                    NodeProps::Level {
                        doc,
                        definition: *definition,
                        level,
                        view,
                    },
                )
            },
            Item::Hyperlink(link) => (spec::HYPERLINK_PROPS, NodeProps::Hyperlink { doc, link }),
            Item::Bookmark(bookmark) => (spec::BOOKMARK_PROPS, NodeProps::Bookmark(bookmark)),
            Item::Ole(obj) => (super::ole::PROPS, NodeProps::Ole(obj)),
            Item::Chart(chart) => (
                spec::SPEC.elements[self.kind as usize].props,
                NodeProps::Chart(chart.values(self)),
            ),
            Item::Watermark(marks) => {
                return Ok(Format::new(
                    spec::WATERMARK_PROPS,
                    Source::Doc(NodeProps::Watermark(&marks[0])),
                ));
            },
            Item::Picture(pic) => (spec::PICTURE_PROPS, NodeProps::Picture(pic)),
            Item::FormField(form) => (spec::FORM_PROPS, NodeProps::FormField(form)),
            Item::Revision(rev) => {
                return Ok(Format::new(
                    spec::REVISION_PROPS,
                    Source::Doc(NodeProps::Revision(doc, rev)),
                ));
            },
            Item::Field(field) => (spec::FIELD_PROPS, NodeProps::Field(field)),
            Item::Toc(field) => (spec::TOC_PROPS, NodeProps::Toc(field)),
            Item::Section(section) => (
                spec::SECTION_PROPS,
                NodeProps::Section(
                    section,
                    doc,
                    doc.parsed()
                        .page_border_lines(self.own_position().map_or(0, Position::get)),
                ),
            ),
            Item::Tab(stop) => (spec::TAB_PROPS, NodeProps::Tab(stop)),
            Item::Break(mark, _) => (spec::BREAK_PROPS, NodeProps::Break(*mark)),
            Item::TextBox(text_box) => (spec::TEXT_BOX_PROPS, NodeProps::TextBox(text_box)),
            Item::Shape(anchor) => (spec::SHAPE_PROPS, NodeProps::Shape(anchor)),
            Item::Equation(equation) => {
                (spec::EQUATION_PROPS, NodeProps::Equation { doc, equation })
            },
        };
        Ok(Format::new(props, Source::Doc(source)).without(&["text"]))
    }
}

/// The values of a DOC node's `format` member, in its kind's property-table
/// order.
#[derive(Debug, Clone, Copy)]
pub(crate) enum NodeProps<'a> {
    Document(&'a Doc),
    Picture(&'a super::objects::Picture),
    Ole(&'a super::ole::Object),
    Chart(&'a [Option<Value<'static>>]),
    Watermark(&'a litchi_doc::shape::Watermark),
    Revision(&'a Doc, &'a litchi_doc::Revision),
    FormField(&'a litchi_doc::LegacyFormField),
    Paragraph {
        paragraph: &'a litchi_doc::Paragraph,
        omit: Option<u8>,
        body: bool,
        pending: u32,
        mark: Option<&'a litchi_doc::parts::chp::CharacterProperties>,
        flags: Option<litchi_doc::parts::pap::ParagraphFlags>,
        doc: &'a Doc,
    },
    Run {
        run: &'a litchi_doc::Run,
        doc: &'a Doc,
        replay: bool,
    },
    Table(&'a litchi_doc::Table),
    Column(&'a litchi_doc::Table, usize),
    Row(&'a litchi_doc::Row),
    Cell(&'a litchi_doc::Cell, Option<i32>, &'a Doc),
    HeaderFooter(&'a litchi_doc::HeaderFooter, &'a Doc),
    Note(usize, &'a litchi_doc::Footnote, &'a Doc),
    Comment {
        comment: &'a litchi_doc::Comment,
        doc: &'a Doc,
    },
    /// `/styles` (style count) or `/numbering` (definition and instance
    /// counts).
    Count(usize, usize),
    Style {
        doc: &'a Doc,
        istd: u16,
        view: &'a super::parts::StyleView,
    },
    AbstractNum {
        doc: &'a Doc,
        at: usize,
    },
    Num {
        doc: &'a Doc,
        at: usize,
    },
    Level {
        doc: &'a Doc,
        definition: usize,
        level: &'a litchi_doc::ListLevel,
        view: &'a super::parts::LevelView,
    },
    Hyperlink {
        doc: &'a Doc,
        link: &'a super::marks::Link,
    },
    Bookmark(&'a litchi_doc::Bookmark),
    Field(&'a litchi_doc::FieldText),
    Toc(&'a litchi_doc::FieldText),
    Section(
        &'a litchi_doc::section::Section,
        &'a Doc,
        Option<&'a [Option<litchi_doc::parts::pap::Border>; 4]>,
    ),
    Tab(&'a litchi_doc::parts::pap::TabStop),
    Break(char),
    TextBox(&'a super::marks::TextBox),
    Shape(&'a litchi_doc::parts::spa::ShapeAnchor),
    Equation {
        doc: &'a Doc,
        equation: &'a super::equations::Equation,
    },
}

impl<'a> NodeProps<'a> {
    /// The value at `index` of the kind's property table, if the node has
    /// it. Text entries are node members and are read through `text`.
    pub(crate) fn get(&mut self, index: usize) -> Option<Value<'a>> {
        match *self {
            Self::Document(doc) => super::metadata::value(doc, index),
            Self::Paragraph {
                paragraph,
                doc,
                ref mut flags,
                omit,
                ..
            } => {
                use super::parts::{ParagraphKey as K, paragraph_value};
                let properties = paragraph.properties();
                match index {
                    23 if paragraph::omit_zero_spacing(properties, omit) => None,
                    1 => Some(Value::Token(spec::alignment_name(
                        properties.alignment_in_text_direction(),
                    ))),
                    2 => properties
                        .space_before
                        .map(|twips| Value::Length(Length::from_twips(i32::from(twips)))),
                    3 => properties
                        .space_after
                        .map(|twips| Value::Length(Length::from_twips(i32::from(twips)))),
                    4 | 5 => properties.indents_in_text_direction()[index - 4]
                        .map(|twips| Value::Length(Length::from_twips(twips))),
                    6 => properties
                        .indent_first_line
                        .map(|twips| Value::Length(Length::from_twips(twips))),
                    7 => Some(Value::Bool(properties.keep_with_next)),
                    8 => Some(Value::Bool(properties.keep_on_page)),
                    9 => Some(Value::Bool(properties.page_break_before)),
                    16 | 17 => paragraph_value(doc, paragraph, K::StyleId),
                    18 => paragraph_value(doc, paragraph, K::StyleName),
                    19 => paragraph_value(doc, paragraph, K::NumberFormat),
                    20 => paragraph_value(doc, paragraph, K::ListStyle),
                    21 => paragraph_value(doc, paragraph, K::Start),
                    22 => paragraph_value(doc, paragraph, K::Level),
                    75.. => self.additional_value(index),
                    66 => doc
                        .parsed()
                        .paragraph_list_binding(paragraph)
                        .map(|b| Value::Int(i64::from(b.lfo_id))),
                    25..=32 | 52..=63 if omit.is_some_and(|mask| paragraph::skip(index, mask)) => {
                        None
                    },
                    23..=33 => super::parts::paragraph_layout(properties, index),
                    53..=58 => super::parts::paragraph_layout(properties, index - 28),
                    59..=65 | 67..=74 => super::edit::decoration::read(properties, index),
                    34 => properties
                        .indent_first_line
                        .filter(|&n| n < 0)
                        .map(|n| Value::Length(Length::from_twips(-n))),
                    35 => properties.outline_level.map(|n| Value::Int(i64::from(n))),
                    i if i == spec::FLAG_START + spec::FLAGS.len() => flags
                        .get_or_insert_with(|| doc.parsed().paragraph_flags(paragraph))
                        .get(
                            litchi_doc::parts::pap::ParagraphFlag::RightToLeft,
                            properties,
                        )
                        .map(|rtl| Value::Token(if rtl { "rtl" } else { "ltr" })),
                    52 => super::parts::paragraph_layout(properties, 31),
                    spec::FLAG_START.. => flags
                        .get_or_insert_with(|| doc.parsed().paragraph_flags(paragraph))
                        .get(*spec::FLAGS.get(index - spec::FLAG_START)?, properties)
                        .map(Value::Bool),
                    _ => None,
                }
            },
            Self::Run { run, doc, replay } => {
                if replay && matches!(index, 15 | 30..=34 | 36 | 37 | 47..=49) {
                    return None;
                }
                if replay && index == 22 && !run.properties().vertical_position.is_normal() {
                    // Superscript and subscript already replay their own assignments.
                    return None;
                }
                run::value(run, doc, index)
            },
            Self::Table(table) => table::table_value(table, index),
            Self::Column(table, c) => table::column_width(table, c),
            Self::Row(row) => table::row_value(row, index),
            Self::Cell(cell, grid_width, doc) => match index {
                spec::CELL_TEXT.. => run::uniform(
                    cell.paragraphs_including_nested(),
                    doc,
                    index - spec::CELL_TEXT,
                ),
                _ => table::cell_value(cell, grid_width, index),
            },
            Self::HeaderFooter(story, doc) => match index {
                1 => Some(Value::Token(story_type(story.header_footer_type))),
                2..=6 => run::uniform(
                    super::edit::story_text::content(&story.paragraphs, true),
                    doc,
                    index - 2,
                ),
                7 => story.paragraphs.first().map(|paragraph| {
                    Value::Token(spec::alignment_name(
                        paragraph.properties().alignment_in_text_direction(),
                    ))
                }),
                _ => None,
            },
            Self::Note(number, note, doc) => match index {
                2..=6 => run::uniform(&note.paragraphs, doc, index - 2),
                1 => i64::try_from(number).ok().map(Value::Int),
                16 => doc
                    .reference_deleted(note.reference_position)
                    .then_some(Value::Bool(true)),
                _ => None,
            },
            Self::Comment { comment, doc } => match index {
                3 => comment
                    .extended_metadata?
                    .modified_at
                    .map(|t| Value::Text(Cow::Owned(super::objects::date(t)))),
                // The paragraph holding the commented range's start, or the
                // comment's reference mark without a range, as DOCX reads it.
                4 => super::marks::anchor_path(
                    doc,
                    comment.range_start.unwrap_or(comment.reference_position),
                )
                .map(|path| Value::Text(Cow::Owned(path))),
                1 => Some(Value::Text(Cow::Borrowed(comment.author.as_str()))),
                2 => Some(Value::Text(Cow::Borrowed(comment.initials.as_str()))),
                _ => None,
            },
            Self::Count(first, second) => match index {
                0 => i64::try_from(first).ok().map(Value::Int),
                1 => i64::try_from(second).ok().map(Value::Int),
                _ => None,
            },
            Self::Style { doc, istd, view } => super::parts::style_value(doc, istd, view, index),
            Self::AbstractNum { doc, at } => super::parts::abstract_num_value(doc, at, index),
            Self::Num { doc, at } => super::parts::num_value(doc, at, index),
            Self::Level {
                doc,
                definition,
                level,
                view,
            } => super::parts::level_value(doc, definition, level, view, index),
            Self::Hyperlink { doc, link } => super::marks::link_value(doc, link, index),
            Self::Bookmark(bookmark) => super::marks::bookmark_value(bookmark, index),
            Self::Field(field) => super::marks::field_value(field, index),
            Self::Toc(field) => super::marks::toc_value(field, index),
            Self::Section(section, doc, lines) if index >= 23 => {
                super::marks_write::section::read(section, doc, lines, index)
            },
            Self::Section(section, ..) => super::marks::section_value(section, index),
            Self::Tab(stop) => super::marks::tab_value(stop, index),
            Self::Break(mark) => super::marks::break_value(mark, index),
            Self::TextBox(text_box) => super::marks::text_box_value(text_box, index),
            Self::Ole(obj) => obj.value(index),
            Self::Chart(values) => values.get(index)?.as_ref().map(Value::borrowed),
            Self::Watermark(mark) => super::watermark::value(mark, index),
            Self::Picture(pic) => super::objects::picture_value(pic, index),
            Self::FormField(form) => super::objects::form_value(form, index),
            Self::Revision(doc, rev) => super::objects::revision_value(doc, rev, index),
            Self::Shape(anchor) => super::marks::shape_value(anchor, index),
            Self::Equation { doc, equation } => {
                super::equations::equation_value(doc, equation, index)
            },
        }
    }
}

pub(super) const fn story_type(kind: litchi_doc::HeaderFooterType) -> &'static str {
    use litchi_doc::HeaderFooterType as T;
    match kind {
        T::FirstPageHeader | T::FirstPageFooter => "first",
        T::EvenPageHeader | T::EvenPageFooter => "even",
        T::OddPageHeader | T::OddPageFooter => "default",
    }
}

impl std::fmt::Debug for Node<'_> {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("doc::Node")
            .field("kind", &self.kind)
            .finish_non_exhaustive()
    }
}

impl<'f> Project<'f> for Node<'f> {
    fn kind(&self) -> crate::vocab::ElementKind {
        self.kind.element_kind()
    }

    fn file_format(&self) -> FileFormat {
        self.file_format()
    }

    fn path(&self) -> NodePath<'_> {
        self.path()
    }

    fn positional_path(&self) -> NodePath<'_> {
        self.positional_path()
    }

    fn text(&self) -> Result<Option<Cow<'_, str>>> {
        Node::text(self)
    }

    fn preview(&self) -> Result<Option<Preview<'_>>> {
        Ok(Node::text(self)?.map(Preview::Prefix))
    }

    fn child_count(&self, _: &ViewOptions) -> Result<Option<u32>> {
        let count = match &self.item {
            Item::Bare => match self.kind {
                Kind::Body => self.doc.body_child_count()?,
                Kind::Comments => self.doc.reader()?.comment_count(),
                _ => Children::of(self).count(),
            },
            Item::BodyParagraph { .. } | Item::Paragraph(_) | Item::CellParagraph(..) => {
                match self.native_paragraph()? {
                    Some(p) => super::tracked::run_count(self.doc, p) + super::ole::count(self, p)?,
                    None => 0,
                }
            },
            Item::Run { .. } | Item::Column(..) => 0,
            Item::Table(table) => table.row_count()?,
            Item::Row(row) => row.cell_count()?,
            Item::Cell(cell, _) => cell.paragraphs()?.len(),
            Item::Story { story, .. } => story.paragraphs().len(),
            Item::TextBox(_) => super::ole::text_box_count(self),
            Item::Chart(chart) if self.kind == Kind::Chart => chart.count(),
            Item::Chart(_)
            | Item::Style(..)
            | Item::Num(_)
            | Item::Level { .. }
            | Item::Hyperlink(_)
            | Item::Bookmark(_)
            | Item::Field(_)
            | Item::Toc(_)
            | Item::Section(_)
            | Item::Tab(_)
            | Item::Break(..)
            | Item::Shape(_)
            | Item::Ole(_)
            | Item::Watermark(_)
            | Item::Picture(_)
            | Item::Revision(..)
            | Item::FormField(_)
            | Item::Equation(_) => 0,
            Item::AbstractNum(_) => Children::of(self).count(),
        };
        Ok(Some(u32::try_from(count).unwrap_or(u32::MAX)))
    }

    fn format(&self) -> Result<Format<'_>> {
        self.format_props()
    }

    fn children(&self, _: &ViewOptions) -> ViewChildren<'_, 'f> {
        self.children()
    }
}
