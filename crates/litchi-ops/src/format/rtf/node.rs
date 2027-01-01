//! Typed generic nodes for RTF documents.
//!
//! A node keeps the handle, its kind, its positional path and a borrowed
//! reference to the native value it stands for. Every value lives in the
//! retained native `Package`, so nodes are `Copy` and build no second model.

use std::borrow::Cow;

use litchi_core::{FileFormat, Position};
use litchi_rtf::field::Field;
use litchi_rtf::list::{List, ListLevel, ListOverride};
use litchi_rtf::style::Style;
use litchi_rtf::table::{Cell, Row, Table};
use litchi_rtf::text::ParagraphFormat;
use litchi_rtf::{Annotation, HeaderFooter, HeaderFooterParagraph, Note, Picture};

use super::children::Children;
pub(crate) use super::properties::{Props, look, number_format};
pub(super) use super::properties::{cell_width, paint};
use super::spec::Kind;
use super::{Rtf, inner::Inner};
use crate::error::Result;
use crate::node::{
    Children as ViewChildren, Format, NodePath, PathStep, Preview, Project, ViewOptions,
};

/// The longest inline RTF path: `/body/tbl[N]/tr[N]/tc[N]`.
const MAX_STEPS: usize = 4;
const _: () = assert!(MAX_STEPS <= crate::node::INLINE_STEPS);

/// A positional path of at most [`MAX_STEPS`] steps, stored compactly as
/// kinds and positions: a node no longer carries four full [`PathStep`]s
/// (224 bytes) and writes them only when its path is read. A style's step
/// is its name, read from the node's style.
#[derive(Clone, Copy)]
pub(crate) struct Steps {
    pub(super) positions: [usize; MAX_STEPS],
    kinds: [Kind; MAX_STEPS],
    len: u8,
}

impl Steps {
    pub(super) const EMPTY: Self = Self {
        positions: [0; MAX_STEPS],
        kinds: [Kind::Document; MAX_STEPS],
        len: 0,
    };

    /// Cell text stores its final paragraph and run numbers on the item.
    pub(super) const fn then(mut self, kind: Kind, position: Position) -> Self {
        if (self.len as usize) < MAX_STEPS {
            self.kinds[self.len as usize] = kind;
            self.positions[self.len as usize] = position.get();
            self.len += 1;
        }
        self
    }

    const fn len(&self) -> usize {
        self.len as usize
    }
}

/// The native value a non-body node stands for.
#[derive(Clone, Copy)]
pub(crate) enum Item<'f> {
    /// The root, the body or a collection (`/comments`, `/styles`,
    /// `/numbering`).
    Bare,
    /// A borrowed main-story paragraph.
    Paragraph(litchi_rtf::text::Paragraph<'f>),
    /// A borrowed main-story character run.
    Run(litchi_rtf::text::Run<'f>),
    CellParagraph(litchi_rtf::text::CellParagraph<'f>, usize),
    CellRun(litchi_rtf::text::Run<'f>, usize, usize),
    /// A paragraph of a header/footer story.
    StoryParagraph {
        section: usize,
        story: usize,
        index: usize,
        value: &'f HeaderFooterParagraph<'f>,
    },
    /// A top-level table with its native index.
    Table {
        table: usize,
        value: &'f Table<'f>,
    },
    Column(usize, usize),
    Nested(Inner<'f>, usize),
    /// A table row with its native table and row indices.
    Row {
        table: usize,
        row: usize,
        value: &'f Row<'f>,
    },
    /// A top-level table cell with its native coordinates and row.
    Cell {
        table: usize,
        row: usize,
        cell: usize,
        value: &'f Cell<'f>,
        parent: &'f Row<'f>,
    },
    /// A header or footer story with its native coordinates.
    Story {
        section: usize,
        story: usize,
        value: &'f HeaderFooter<'f>,
    },
    /// A footnote or endnote: native index and 1-based number of its kind.
    Note {
        index: usize,
        number: usize,
        value: &'f Note<'f>,
    },
    /// A comment with its native index.
    Comment {
        index: usize,
        value: &'f Annotation<'f>,
    },
    /// A main-story `HYPERLINK` field.
    Hyperlink(usize),
    Equation(usize),
    Revision(usize, &'f litchi_rtf::review::TrackedChange),
    Permission(Option<&'f str>, &'f str),
    Ole(usize),
    FormField(usize),
    /// A main-story picture with its native index.
    Picture {
        index: usize,
        value: &'f Picture<'f>,
    },
    Style(&'f Style<'f>),
    AbstractNum(&'f List<'f>),
    Num(&'f ListOverride),
    Level(&'f ListLevel<'f>),
    /// A section with its native index.
    Section {
        index: usize,
        value: &'f litchi_rtf::Section<'f>,
    },
    /// A bookmark with its native index.
    Bookmark {
        index: usize,
        value: &'f litchi_rtf::Bookmark<'f>,
    },
    /// A field (or a `TOC` field) with its native index.
    Field {
        index: usize,
        value: &'f Field<'f>,
    },
    Break(litchi_rtf::edit::BreakKind),
    /// A tab stop of a main-story paragraph, by value.
    Tab {
        index: usize,
        value: litchi_rtf::TabStop,
    },
    /// A text box: a text-box shape, or a legacy (`\dptxbx`) text box.
    ShapeTextBox {
        value: &'f litchi_rtf::Shape<'f>,
    },
    LegacyTextBox {
        value: &'f litchi_rtf::LegacyTextBox<'f>,
    },
    /// A drawing shape.
    Shape {
        value: &'f litchi_rtf::Shape<'f>,
    },
}

// Nodes move through every query; keep this one no larger than it is
// (the unified node is as large as its largest format node).
#[cfg(target_pointer_width = "64")]
const _: () = assert!(size_of::<Node<'static>>() <= 160);

/// A node of an RTF document.
#[derive(Clone, Copy)]
pub struct Node<'f> {
    pub(super) doc: &'f Rtf,
    pub(super) kind: Kind,
    pub(super) item: Item<'f>,
    pub(super) steps: Steps,
}

impl<'f> Node<'f> {
    const fn bare(doc: &'f Rtf, kind: Kind, steps: Steps) -> Self {
        Self {
            doc,
            kind,
            item: Item::Bare,
            steps,
        }
    }

    pub(super) const fn root(doc: &'f Rtf) -> Self {
        Self::bare(doc, Kind::Document, Steps::EMPTY)
    }

    pub(super) const fn body(doc: &'f Rtf) -> Self {
        Self::bare(
            doc,
            Kind::Body,
            Steps::EMPTY.then(Kind::Body, Position::new(0)),
        )
    }

    /// A collection directly under the root (`/comments`, `/styles`,
    /// `/numbering`).
    pub(super) const fn collection(doc: &'f Rtf, kind: Kind) -> Self {
        Self::bare(doc, kind, Steps::EMPTY.then(kind, Position::new(0)))
    }

    pub(super) const fn paragraph(
        doc: &'f Rtf,
        position: Position,
        paragraph: litchi_rtf::text::Paragraph<'f>,
    ) -> Self {
        Self {
            doc,
            kind: Kind::Paragraph,
            item: Item::Paragraph(paragraph),
            steps: Steps::EMPTY
                .then(Kind::Body, Position::new(0))
                .then(Kind::Paragraph, position),
        }
    }

    pub(super) const fn run(
        doc: &'f Rtf,
        paragraph_position: Position,
        run_position: Position,
        run: litchi_rtf::text::Run<'f>,
    ) -> Self {
        Self {
            doc,
            kind: Kind::Run,
            item: Item::Run(run),
            steps: Steps::EMPTY
                .then(Kind::Body, Position::new(0))
                .then(Kind::Paragraph, paragraph_position)
                .then(Kind::Run, run_position),
        }
    }

    /// A run or an inline object of the paragraph at `steps`.
    pub(super) const fn under(
        doc: &'f Rtf,
        steps: &Steps,
        kind: Kind,
        item: Item<'f>,
        position: Position,
    ) -> Self {
        Self {
            doc,
            kind,
            item,
            steps: steps.then(kind, position),
        }
    }

    /// The file of this node.
    pub(crate) const fn file(&self) -> &'f Rtf {
        self.doc
    }

    /// The document of a header or footer that has this paragraph, and the
    /// paragraph in it.
    pub(super) fn story_paragraph(&self) -> Option<(&'f Rtf, litchi_rtf::text::Paragraph<'f>)> {
        let Item::StoryParagraph {
            section,
            story,
            index,
            ..
        } = self.item
        else {
            return None;
        };
        let doc = self.doc.story(section, story)?;
        Some((doc, doc.0.package.paragraph_at(index)?))
    }

    /// A top-level node (`/header[N]`, `/footnote[N]`) for `item`.
    pub(super) fn top(doc: &'f Rtf, kind: Kind, item: Item<'f>, position: Position) -> Self {
        Self {
            item,
            ..Self::bare(doc, kind, Steps::EMPTY.then(kind, position))
        }
    }

    /// A child of `self` with its own kind, value and positional step (a
    /// style's step is its name).
    pub(super) fn child(&self, kind: Kind, item: Item<'f>, position: Position) -> Self {
        Self {
            doc: self.doc,
            kind,
            item,
            steps: self.steps.then(kind, position),
        }
    }

    /// The element kind.
    #[must_use]
    pub const fn element_kind(&self) -> Kind {
        self.kind
    }

    /// The containing main-story paragraph's zero-based position: the
    /// `p[N]` step of a path under `/body/p[N]`.
    #[must_use]
    pub const fn paragraph_position(&self) -> Option<Position> {
        let steps = &self.steps;
        if steps.len() >= 2
            && matches!(steps.kinds[0], Kind::Body)
            && matches!(steps.kinds[1], Kind::Paragraph)
        {
            Some(Position::new(steps.positions[1]))
        } else {
            None
        }
    }

    /// The run's zero-based position within its containing paragraph: the
    /// last step of a main-story run's `/body/p[N]/r[M]` path.
    #[must_use]
    pub const fn run_position(&self) -> Option<Position> {
        let steps = &self.steps;
        if matches!(self.kind, Kind::Run)
            && steps.len() == 3
            && matches!(steps.kinds[2], Kind::Run)
            && self.paragraph_position().is_some()
        {
            Some(Position::new(steps.positions[2]))
        } else {
            None
        }
    }

    /// The borrowed native run retained by this run node.
    #[must_use]
    pub const fn as_run(&self) -> Option<litchi_rtf::text::Run<'f>> {
        self.native_run()
    }

    /// The borrowed native run of a run node.
    pub(super) const fn native_run(&self) -> Option<litchi_rtf::text::Run<'f>> {
        match self.item {
            Item::Run(run) | Item::CellRun(run, ..) => Some(run),
            _ => None,
        }
    }

    /// The borrowed native paragraph of a main-story paragraph node.
    pub(crate) const fn body_paragraph(&self) -> Option<litchi_rtf::text::Paragraph<'f>> {
        match self.item {
            Item::Paragraph(paragraph) => Some(paragraph),
            _ => None,
        }
    }

    /// The node's visible text. Paragraph text remains borrowed when the
    /// native story stores it contiguously; fragmented paragraphs and
    /// multi-paragraph header/footer stories use an owned fallback. Runs,
    /// cells, notes and comments always borrow. A link can include shape text.
    pub fn text(&self) -> Result<Option<Cow<'f, str>>> {
        Ok(match self.item {
            Item::Run(run) | Item::CellRun(run, ..) => Some(Cow::Borrowed(run.text())),
            Item::CellParagraph(p, _) => Some(Cow::Borrowed(p.text())),
            Item::Paragraph(paragraph) => Some(
                paragraph
                    .as_str()
                    .map_or_else(|| Cow::Owned(paragraph.to_text()), Cow::Borrowed),
            ),
            Item::StoryParagraph {
                section,
                story,
                index,
                ..
            } => self
                .doc
                .package()
                .header_paragraph_text(section, story, index)
                .map(Cow::Borrowed),
            Item::Cell { value, .. } => Some(Cow::Borrowed(value.text())),
            Item::Nested(Inner::Cell(row, c), _) => Some(Cow::Borrowed(row.cells()[c].text())),
            Item::Nested(..) => None,
            Item::Story { value, .. } => Some(match value.paragraphs.as_slice() {
                [] => Cow::Borrowed(""),
                [paragraph] => Cow::Borrowed(paragraph.text.as_ref()),
                _ => Cow::Owned(value.text()),
            }),
            Item::Note { index, .. } => self
                .doc
                .package()
                .note_paragraph_text(index)
                .map(Cow::Borrowed),
            Item::Comment { value, .. } => Some(Cow::Borrowed(value.text.as_ref())),
            Item::Hyperlink(index) => self.doc.package().hyperlink_label(index),
            Item::FormField(i) => super::forms::text(self.doc, i).map(Cow::Borrowed),
            Item::Field { value, .. } => Some(Cow::Borrowed(value.result.as_ref())),
            Item::Permission(_, text) => Some(Cow::Borrowed(text)),
            Item::Revision(_, change) => Some(Cow::Borrowed(change.text())),
            Item::Bookmark { value, .. } => Some(Cow::Borrowed(value.content.as_ref())),
            Item::ShapeTextBox { value, .. } | Item::Shape { value, .. } => {
                Some(Cow::Borrowed(value.text.as_ref()))
            },
            Item::LegacyTextBox { value, .. } => Some(Cow::Borrowed(value.text.as_ref())),
            Item::Bare
            | Item::Table { .. }
            | Item::Column(..)
            | Item::Row { .. }
            | Item::Picture { .. }
            | Item::Equation(_)
            | Item::Ole(_)
            | Item::Style(_)
            | Item::AbstractNum(_)
            | Item::Num(_)
            | Item::Level(_)
            | Item::Section { .. }
            | Item::Break(_)
            | Item::Tab { .. } => None,
        })
    }

    #[must_use]
    pub fn kind(&self) -> &'static str {
        self.kind.type_name()
    }

    #[must_use]
    pub const fn file_format(&self) -> FileFormat {
        FileFormat::Rtf
    }

    #[must_use]
    pub fn path(&self) -> NodePath<'_> {
        match self.item {
            Item::Nested(_, i) => return NodePath::new(self.doc.inner().path(i)),
            Item::CellParagraph(_, p) => return self.cell_path(p, None),
            Item::CellRun(_, p, r) => return self.cell_path(p, Some(r)),
            _ => {},
        }
        NodePath::inline_with(self.steps.len(), |index| self.step(index)).unwrap_or(NodePath::ROOT)
    }

    /// Path step `index`, written as the path spells it.
    fn step(&self, index: usize) -> PathStep<'f> {
        let position = Position::new(self.steps.positions[index]);
        match self.steps.kinds[index] {
            kind @ (Kind::Document
            | Kind::Body
            | Kind::Comments
            | Kind::Styles
            | Kind::Numbering) => PathStep::new(kind_step(kind)),
            Kind::Style => match self.item {
                Item::Style(style) => PathStep::new(style.name.as_ref()),
                _ => PathStep::at(kind_step(Kind::Style), position),
            },
            kind => PathStep::at(kind_step(kind), position),
        }
    }

    /// The node's own last path step; `None` for the root.
    pub(super) fn last_step(&self) -> Option<PathStep<'f>> {
        match self.item {
            Item::Nested(_, i) => return self.doc.inner().path(i).last().copied(),
            Item::CellParagraph(_, p) => return Some(PathStep::at("p", Position::new(p))),
            Item::CellRun(_, _, r) => return Some(PathStep::at("r", Position::new(r))),
            _ => {},
        }
        self.steps
            .len()
            .checked_sub(1)
            .map(|index| self.step(index))
    }

    #[must_use]
    pub fn positional_path(&self) -> NodePath<'_> {
        self.path()
    }

    pub fn children(&self) -> ViewChildren<'_, 'f> {
        ViewChildren::rtf(Children::of(self))
    }

    /// The 1-based note number a `footnote[N]`/`endnote[N]` selector reads.
    pub(super) const fn number(&self) -> Option<usize> {
        match self.item {
            Item::Note { number, .. } => Some(number),
            _ => None,
        }
    }

    /// The `format` member's entries, in the kind's property-table order.
    pub(super) fn format_props(&self) -> Format<'f> {
        use super::spec;
        let (props, source) = match self.item {
            Item::CellParagraph(p, _) => (
                super::paragraph::readable(p.format()),
                Props::StoryParagraph {
                    doc: self.doc,
                    text: Some(p.text()),
                    format: p.format(),
                },
            ),
            Item::Paragraph(paragraph) => (
                super::paragraph::readable(paragraph.format()),
                Props::Paragraph {
                    doc: self.doc,
                    paragraph,
                },
            ),
            Item::Run(run) | Item::CellRun(run, ..) => (
                super::scripts::readable(run.format()),
                Props::Run {
                    doc: self.doc,
                    text: run.text(),
                    format: run.format(),
                },
            ),
            Item::StoryParagraph {
                section,
                story,
                index,
                value,
            } => {
                let format = ParagraphFormat::retained(&value.paragraph);
                (
                    super::paragraph::readable(format),
                    Props::StoryParagraph {
                        doc: self.doc,
                        text: self
                            .doc
                            .package()
                            .header_paragraph_text(section, story, index),
                        format,
                    },
                )
            },
            Item::Nested(Inner::Cell(row, c), _) => (
                spec::CELL_PROPS,
                Props::Cell {
                    doc: self.doc,
                    value: &row.cells()[c],
                    width: cell_width(row, c),
                },
            ),
            Item::Table { value, .. } | Item::Nested(Inner::Table(value), _) => {
                (spec::TABLE_PROPS, Props::Table(value))
            },
            Item::Row { value, .. } | Item::Nested(Inner::Row(value), _) => {
                (spec::ROW_PROPS, Props::Row(value))
            },
            Item::Column(t, c) => (
                spec::COLUMN_PROPS,
                Props::Column(&self.doc.package().tables()[t], c),
            ),
            Item::Cell {
                value,
                parent,
                cell,
                ..
            } => (
                spec::CELL_PROPS,
                Props::Cell {
                    doc: self.doc,
                    value,
                    width: cell_width(parent, cell),
                },
            ),
            Item::Story { value, .. } => (
                spec::STORY_PROPS,
                Props::Story {
                    doc: self.doc,
                    value,
                },
            ),
            Item::Note { number, value, .. } => (
                spec::NOTE_PROPS,
                Props::Note {
                    doc: self.doc,
                    number,
                    value,
                },
            ),
            Item::Comment { value, .. } => (spec::COMMENT_PROPS, Props::Comment(value)),
            Item::Hyperlink(index) => (spec::HYPERLINK_PROPS, Props::Hyperlink(self.doc, index)),
            Item::Revision(_, change) => {
                (super::revision::PROPS, Props::Revision(self.doc, change))
            },
            Item::Permission(id, _) => (super::parts::PERMISSIONS, Props::Permission(id)),
            Item::FormField(i) => (super::forms::PROPS, Props::FormField(self.doc, i)),
            Item::Ole(index) => (super::ole::PROPS, Props::Ole(self.doc, index)),
            Item::Equation(index) => (super::equation::PROPS, Props::Equation(self.doc, index)),
            Item::Picture { value, .. } => (spec::PICTURE_PROPS, Props::Picture(value)),
            Item::Style(style) => (
                spec::STYLE_PROPS,
                Props::Style {
                    doc: self.doc,
                    style,
                    position: Position::new(self.steps.positions[1]),
                },
            ),
            Item::AbstractNum(list) => (spec::ABSTRACT_NUM_PROPS, Props::AbstractNum(list)),
            Item::Num(list) => (spec::NUM_PROPS, Props::Num(list)),
            Item::Level(level) => (spec::LEVEL_PROPS, Props::Level(level)),
            Item::Section { value, .. } => (spec::SECTION_PROPS, Props::Section(value)),
            Item::Bookmark { value, .. } => (spec::BOOKMARK_PROPS, Props::Bookmark(value)),
            Item::Field { value, .. } => {
                if self.kind == Kind::Toc {
                    (spec::TOC_PROPS, Props::Toc(value))
                } else {
                    (spec::FIELD_PROPS, Props::Field(value))
                }
            },
            Item::Break(kind) => (spec::BREAK_PROPS, Props::Break(kind)),
            Item::Tab { value, .. } => (spec::TAB_PROPS, Props::Tab(value)),
            Item::ShapeTextBox { value, .. } => (spec::TEXT_BOX_PROPS, Props::ShapeTextBox(value)),
            Item::LegacyTextBox { value, .. } => {
                (spec::TEXT_BOX_PROPS, Props::LegacyTextBox(value))
            },
            Item::Shape { value, .. } => (spec::SHAPE_PROPS, Props::Shape(value)),
            Item::Bare if self.kind == Kind::Document => (
                &super::document::PROPS[..],
                Props::Document(self.doc.document().info()),
            ),
            Item::Bare => return Format::empty(),
        };
        let format = Format::new(props, crate::node::Source::Rtf(source));
        if self.kind == Kind::Revision {
            format
        } else {
            format.without(&["text"])
        }
    }
}

/// The path step name of a kind.
pub(super) const fn kind_step(kind: Kind) -> &'static str {
    match kind {
        Kind::Document => "document",
        Kind::Body => "body",
        Kind::Paragraph => "p",
        Kind::Run => "r",
        Kind::Table => "tbl",
        Kind::Row => "tr",
        Kind::Cell => "tc",
        Kind::Column => "col",
        Kind::Header => "header",
        Kind::Footer => "footer",
        Kind::Footnote => "footnote",
        Kind::Endnote => "endnote",
        Kind::Comments => "comments",
        Kind::Comment => "comment",
        Kind::Hyperlink => "hyperlink",
        Kind::Picture => "picture",
        Kind::Styles => "styles",
        Kind::Style => "style",
        Kind::Numbering => "numbering",
        Kind::AbstractNum => "abstractNum",
        Kind::Num => "num",
        Kind::Level => "level",
        Kind::Section => "section",
        Kind::Bookmark => "bookmark",
        Kind::Field => "field",
        Kind::Equation => "equation",
        Kind::Revision => "revision",
        Kind::PermStart => "permStart",
        Kind::Ole => "ole",
        Kind::FormField => "formfield",
        Kind::Toc => "toc",
        Kind::Break => "break",
        Kind::Tab => "tab",
        Kind::TextBox => "textbox",
        Kind::Shape => "shape",
    }
}

impl std::fmt::Debug for Node<'_> {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("rtf::Node")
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

    fn style(&self) -> Result<Option<Cow<'_, str>>> {
        let format = match self.item {
            Item::CellParagraph(p, _) => Some(p.format()),
            _ => self.body_paragraph().map(|p| p.format()),
        };
        Ok(format
            .and_then(|format| format.style())
            .and_then(|id| super::paragraph::style(self.doc, id)))
    }

    fn child_count(&self, _: &ViewOptions) -> Result<Option<u32>> {
        let package = &self.doc.0.package;
        let count = match (self.kind, self.body_paragraph()) {
            (Kind::Document, _) => {
                return Ok(Children::document_count(self).and_then(|n| u32::try_from(n).ok()));
            },
            _ if matches!(self.item, Item::Nested(..)) => Children::of(self).count(),
            (Kind::Cell, _) | (Kind::Paragraph, None) => {
                return Ok(self.cell_text_count().map(|n| n as u32));
            },
            (Kind::Body, _) => package
                .paragraph_count()
                .saturating_add(package.tables().len()),
            (Kind::Paragraph, Some(paragraph)) => {
                let anchors = super::stories::anchor_range(paragraph);
                let breaks = self.doc.breaks();
                let count = breaks.partition_point(|b| b.0 <= *anchors.end())
                    - breaks.partition_point(|b| b.0 < *anchors.start());
                paragraph
                    .runs()
                    .count()
                    .saturating_add(count)
                    .saturating_add(super::stories::hyperlinks(self.doc, anchors.clone()).count())
                    .saturating_add(super::stories::pictures(self.doc, anchors).count())
            },
            (Kind::Footnote | Kind::Endnote, _) => return Ok(None),
            (Kind::Header | Kind::Footer, _) => match self.item {
                Item::Story { section, story, .. }
                    if litchi_rtf::edit::StoryPlaces::has_table(package, section, story) =>
                {
                    return Ok(None);
                },
                Item::Story { value, .. } => value.paragraphs.len(),
                _ => 0,
            },
            _ => Children::of(self).count(),
        };
        Ok(Some(u32::try_from(count).unwrap_or(u32::MAX)))
    }

    fn format(&self) -> Result<Format<'_>> {
        Ok(self.format_props())
    }

    fn children(&self, options: &ViewOptions) -> ViewChildren<'_, 'f> {
        // A single paragraph would repeat the note text in shallow views.
        // Only expand the isolated document for a deeper view or a table.
        if options.depth == 1
            && let Item::Note { index, value, .. } = self.item
            && !value.content.contains('\n')
            && self.doc.package().note_paragraph_text(index) == Some(value.content.as_ref())
        {
            return ViewChildren::empty();
        }
        self.children()
    }
}
