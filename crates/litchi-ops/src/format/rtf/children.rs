//! Lazy traversal of the native RTF stories behind unified nodes.
//!
//! The body's paragraph and run axes keep the native lazy cursors; every
//! other axis walks a native source-ordered collection by index. No second
//! tree is built.

use litchi_core::Position;

use super::node::{Item, Node, Steps};
use super::spec::{Kind, SPEC};
use super::stories;
use crate::Result;
use crate::path::navigate::KindSet;

/// A body block and its index on its own path axis.
pub(super) enum Block<'f> {
    Paragraph(usize, litchi_rtf::text::Paragraph<'f>),
    Table(usize, &'f litchi_rtf::Table<'f>),
}

/// Tables occupy no bytes in the paragraph story. At a shared offset,
/// emit every table in source order before the paragraph starting there.
pub(super) struct Body<'f> {
    package: &'f litchi_rtf::Package,
    paragraphs: litchi_rtf::text::Paragraphs<'f>,
    start: usize,
    paragraph: usize,
    table: usize,
}

impl<'f> Body<'f> {
    /// Keep every native table index addressable through paths. Only grids
    /// with body rows contribute to the text of the main story.
    pub(super) fn visible(doc: &'f super::Rtf) -> impl Iterator<Item = Block<'f>> {
        Self::new(doc).filter(|block| match block {
            Block::Paragraph(..) => true,
            Block::Table(i, _) => doc.package().table_body_offset(*i).is_some(),
        })
    }

    fn new(doc: &'f super::Rtf) -> Self {
        let package = doc.package();
        Self {
            package,
            paragraphs: package.body().paragraphs(),
            start: 0,
            paragraph: 0,
            table: 0,
        }
    }
}

impl<'f> Iterator for Body<'f> {
    type Item = Block<'f>;

    fn next(&mut self) -> Option<Self::Item> {
        let i = self.table;
        if let Some(t) = self.package.tables().get(i)
            && (self.paragraph == self.package.paragraph_count()
                || self
                    .package
                    .table_body_offset(i)
                    .is_none_or(|at| at <= self.start))
        {
            self.table += 1;
            return Some(Block::Table(i, t));
        }
        let p = self.paragraphs.next()?;
        self.start = p.text_range().end + 1;
        let i = self.paragraph;
        self.paragraph += 1;
        Some(Block::Paragraph(i, p))
    }
}

/// The parent whose children are walked, with the native cursor of the axis
/// being walked. The hot main-story axes keep only what they read; any other
/// parent is kept by value (an RTF node is small enough to copy, which spares
/// an allocation per walked container).
enum State<'f> {
    None,
    Body {
        doc: &'f super::Rtf,
        body: Body<'f>,
    },
    Story {
        doc: &'f super::Rtf,
        steps: Steps,
        body: Body<'f>,
    },
    CellText {
        parent: Node<'f>,
        count: usize,
    },
    Paragraph {
        doc: &'f super::Rtf,
        /// The path of the paragraph.
        steps: Steps,
        /// Where the paragraph's inline objects may be anchored: its text and
        /// the position of its terminating mark.
        anchors: std::ops::Range<usize>,
        runs: litchi_rtf::text::Runs<'f>,
        /// The paragraph's tab stops.
        tabs: &'f [litchi_rtf::TabStop],
    },
    Other(Node<'f>),
}

/// The children of one node, in the order of its kind's child table.
pub(crate) struct Children<'f> {
    state: State<'f>,
    /// The parent's kind; its child table orders the phases.
    kind: Kind,
    /// Whether a view lists the children (header/footer stories list their
    /// paragraphs only to views).
    view: bool,
    filter: KindSet<Kind>,
    phase: u8,
    /// The zero-based position of the next child of the current kind.
    ordinal: usize,
    /// The next native index to inspect on a filtered collection axis.
    raw: usize,
}

impl<'f> Children<'f> {
    pub(super) const fn empty() -> Self {
        Self {
            state: State::None,
            kind: Kind::Run,
            view: false,
            filter: KindSet::EMPTY,
            phase: 0,
            ordinal: 0,
            raw: 0,
        }
    }

    pub(super) fn document_count(parent: &Node<'f>) -> Option<usize> {
        let mut iter = Self::of(parent);
        iter.filter = KindSet::from_bits(
            !((1u128 << Kind::Revision as u8) | (1u128 << Kind::PermStart as u8)),
        );
        let tree = parent.doc.document();
        Some(
            iter.count()
                + parent.doc.package().tracked_changes().ok()?.len()
                + tree.protection_ranges().len()
                + tree.editable_regions().len(),
        )
    }

    /// Every child of `parent`.
    pub(super) fn of(parent: &Node<'f>) -> Self {
        Self::filtered(parent, None)
    }

    /// The children of `parent` whose kinds are in `filter`.
    pub(super) fn filtered(parent: &Node<'f>, filter: Option<KindSet<Kind>>) -> Self {
        // The runs of a header or footer are in the document of that story.
        let paragraph = parent.body_paragraph().map(|p| (parent.doc, p));
        let state = match parent.kind {
            Kind::Body => State::Body {
                doc: parent.doc,
                body: Body::new(parent.doc),
            },
            Kind::Cell | Kind::Paragraph if parent.cell_text_count().is_some() => State::CellText {
                parent: *parent,
                count: parent.cell_text_count().unwrap_or_default(),
            },
            Kind::Paragraph => match paragraph.or_else(|| parent.story_paragraph()) {
                Some((doc, paragraph)) => {
                    let range = paragraph.text_range();
                    State::Paragraph {
                        doc,
                        steps: parent.steps,
                        anchors: range.start..range.end.saturating_add(1),
                        runs: paragraph.runs(),
                        tabs: paragraph.format().tab_stops(),
                    }
                },
                None => State::None,
            },
            Kind::Header | Kind::Footer | Kind::Footnote | Kind::Endnote if filter.is_none() => {
                match parent.content_document(Kind::Table) {
                    Some((doc, n)) if n > 0 => State::Story {
                        doc,
                        steps: parent.steps,
                        body: Body::new(doc),
                    },
                    _ => State::Other(*parent),
                }
            },
            _ => State::Other(*parent),
        };
        Self {
            state,
            kind: parent.kind,
            view: filter.is_none(),
            filter: filter.unwrap_or(KindSet::ALL),
            phase: 0,
            ordinal: 0,
            raw: 0,
        }
    }

    /// The child kinds walked, in order.
    fn kinds(&self) -> &'static [Kind] {
        match self.kind {
            // Views list a story's paragraphs; the query walker does not
            // descend into header/footer stories.
            Kind::Header | Kind::Footer | Kind::Footnote | Kind::Endnote if self.view => {
                &[Kind::Paragraph, Kind::Table]
            },
            // Views list the structural kinds only.
            Kind::Document if self.view => &[
                Kind::Body,
                Kind::Header,
                Kind::Footer,
                Kind::Footnote,
                Kind::Endnote,
                Kind::Comments,
                Kind::Styles,
                Kind::Numbering,
                Kind::Revision,
                Kind::PermStart,
            ],
            Kind::Table if self.view => &[Kind::Row],
            Kind::Body if self.view => &[Kind::Paragraph, Kind::Table],
            Kind::Paragraph if self.view => {
                &[Kind::Run, Kind::Hyperlink, Kind::Picture, Kind::Break]
            },
            kind => SPEC.elements[kind as usize].children,
        }
    }

    /// The next child of `kind` under `parent`, advancing this axis.
    fn produce(&mut self, kind: Kind) -> Option<Node<'f>> {
        let position = Position::new(self.ordinal);
        // The hot main-story axes read the compact state directly.
        match (&mut self.state, kind) {
            (State::None, _) => return None,
            (State::Other(parent), _) if matches!(parent.item, Item::Nested(..)) => {
                return parent.inner_child(kind, self.ordinal);
            },
            (State::Story { doc, steps, body }, _) => {
                let (i, kind, item) = match body.next()? {
                    Block::Paragraph(i, p) => (i, Kind::Paragraph, Item::Paragraph(p)),
                    Block::Table(i, value) => (i, Kind::Table, Item::Table { table: i, value }),
                };
                return Some(Node::under(doc, steps, kind, item, Position::new(i)));
            },
            (State::CellText { .. }, _) => return None,
            (State::Body { doc, body }, Kind::Paragraph) => {
                if !self.filter.contains(Kind::Table) {
                    return Some(Node::paragraph(doc, position, body.paragraphs.next()?));
                }
                return Some(match body.next()? {
                    Block::Paragraph(i, p) => Node::paragraph(doc, Position::new(i), p),
                    Block::Table(i, value) => table_node(doc, i, value),
                });
            },
            (State::Body { doc, .. }, Kind::Table) => {
                // A mixed selection consumed both axes in the paragraph phase.
                if self.filter.contains(Kind::Paragraph) {
                    return None;
                }
                let value = doc.package().tables().get(self.ordinal)?;
                return Some(table_node(doc, self.ordinal, value));
            },
            (
                State::Paragraph {
                    doc, steps, runs, ..
                },
                Kind::Run,
            ) => {
                let item = Item::Run(runs.next()?);
                return Some(Node::under(doc, steps, kind, item, position));
            },
            (
                State::Paragraph {
                    doc,
                    steps,
                    anchors,
                    ..
                },
                Kind::Hyperlink | Kind::Picture,
            ) => {
                let range = anchors.start..=anchors.end.saturating_sub(1);
                let package = &doc.0.package;
                let item = if kind == Kind::Hyperlink {
                    let index = stories::hyperlinks_from(doc, range, self.raw).next()?;
                    self.raw = index.saturating_add(1);
                    Item::Hyperlink(index)
                } else {
                    let (index, _) = package
                        .inline_pictures_from(*range.start(), self.raw)
                        .next()
                        .filter(|(_, offset)| range.contains(offset))?;
                    self.raw = index.saturating_add(1);
                    Item::Picture {
                        index,
                        value: package.pictures().get(index)?,
                    }
                };
                return Some(Node::under(doc, steps, kind, item, position));
            },
            (
                State::Paragraph {
                    doc, steps, tabs, ..
                },
                Kind::Tab,
            ) => {
                let stop = *tabs.get(self.ordinal)?;
                return Some(Node::under(
                    doc,
                    steps,
                    Kind::Tab,
                    Item::Tab {
                        index: self.ordinal,
                        value: stop,
                    },
                    position,
                ));
            },
            (
                State::Paragraph {
                    doc,
                    steps,
                    anchors,
                    ..
                },
                Kind::Break,
            ) => {
                let all = doc.breaks();
                if self.ordinal == 0 {
                    self.raw = all.partition_point(|b| b.0 < anchors.start);
                }
                let &(at, value) = all.get(self.raw)?;
                self.raw += 1;
                return (at < anchors.end)
                    .then(|| Node::under(doc, steps, kind, Item::Break(value), position));
            },
            (State::Body { doc, .. }, Kind::TextBox) => {
                let doc = *doc;
                let reference = *super::parts::text_boxes(doc).get(self.ordinal)?;
                return super::nav::text_box_node(doc, &Node::body(doc), reference, self.ordinal);
            },
            (State::Body { doc, .. }, Kind::Shape) => {
                let doc = *doc;
                let index = super::parts::shapes(doc).nth(self.ordinal)?;
                return doc.0.package.shapes().get(index).map(|value| {
                    Node::body(doc).child(Kind::Shape, Item::Shape { value }, position)
                });
            },
            (State::Body { .. } | State::Paragraph { .. }, _) => return None,
            (State::Other(_), _) => {},
        }
        let State::Other(parent) = &self.state else {
            return None;
        };
        let parent: &Node<'f> = parent;
        let doc = parent.doc;
        let package = &doc.0.package;
        match (parent.kind, kind) {
            (Kind::Document, Kind::Body) => (self.ordinal == 0).then(|| Node::body(doc)),
            (Kind::Document, Kind::Header | Kind::Footer) => {
                let story = stories::header_footers(doc, kind == Kind::Header).nth(self.ordinal)?;
                Some(Node::top(
                    doc,
                    kind,
                    Item::Story {
                        section: story.section,
                        story: story.story,
                        value: story.value,
                    },
                    position,
                ))
            },
            (Kind::Document, Kind::Footnote | Kind::Endnote) => {
                let notes = package.notes();
                let footnotes = kind == Kind::Footnote;
                while let Some(note) = notes.get(self.raw) {
                    let index = self.raw;
                    self.raw += 1;
                    if note.is_footnote == footnotes {
                        return Some(Node::top(
                            doc,
                            kind,
                            Item::Note {
                                index,
                                number: self.ordinal.saturating_add(1),
                                value: note,
                            },
                            position,
                        ));
                    }
                }
                None
            },
            (Kind::Document, Kind::Comments) => (self.ordinal == 0
                && !package.annotations().is_empty())
            .then(|| Node::collection(doc, Kind::Comments)),
            (Kind::Document, Kind::Styles) => (self.ordinal == 0 && !package.styles().is_empty())
                .then(|| Node::collection(doc, Kind::Styles)),
            (Kind::Document, Kind::Numbering) => (self.ordinal == 0
                && !(package.lists().is_empty() && package.list_overrides().is_empty()))
            .then(|| Node::collection(doc, Kind::Numbering)),
            (Kind::Table, Kind::Column) => {
                let Item::Table { table, value } = parent.item else {
                    return None;
                };
                if self.ordinal == 0 {
                    self.raw = super::cell::columns(value);
                }
                (self.ordinal < self.raw)
                    .then(|| parent.child(kind, Item::Column(table, self.ordinal), position))
            },
            (Kind::Table, Kind::Row) => {
                let Item::Table { table, value } = parent.item else {
                    return None;
                };
                value.rows().get(self.ordinal).map(|row| {
                    parent.child(
                        Kind::Row,
                        Item::Row {
                            table,
                            row: self.ordinal,
                            value: row,
                        },
                        position,
                    )
                })
            },
            (Kind::Row, Kind::Cell) => {
                let Item::Row { table, row, value } = parent.item else {
                    return None;
                };
                value.cells().get(self.ordinal).map(|cell| {
                    parent.child(
                        Kind::Cell,
                        Item::Cell {
                            table,
                            row,
                            cell: self.ordinal,
                            value: cell,
                            parent: value,
                        },
                        position,
                    )
                })
            },
            (Kind::Footnote | Kind::Endnote, Kind::Paragraph)
            | (Kind::Header | Kind::Footer | Kind::Footnote | Kind::Endnote, Kind::Table) => {
                let (story, _) = parent.content_document(kind)?;
                parent.content_child(story, kind, position)
            },
            (Kind::Header | Kind::Footer, Kind::Paragraph) => {
                let Item::Story {
                    section,
                    story,
                    value,
                } = parent.item
                else {
                    return None;
                };
                value.paragraphs.get(self.ordinal).map(|paragraph| {
                    parent.child(
                        Kind::Paragraph,
                        Item::StoryParagraph {
                            section,
                            story,
                            index: self.ordinal,
                            value: paragraph,
                        },
                        position,
                    )
                })
            },
            (Kind::Comments, Kind::Comment) => {
                package.annotations().get(self.ordinal).map(|comment| {
                    parent.child(
                        Kind::Comment,
                        Item::Comment {
                            index: self.ordinal,
                            value: comment,
                        },
                        position,
                    )
                })
            },
            (Kind::Styles, Kind::Style) => package
                .styles()
                .get(self.ordinal)
                .map(|style| parent.child(Kind::Style, Item::Style(style), position)),
            (Kind::Numbering, Kind::AbstractNum) => package
                .lists()
                .get(self.ordinal)
                .map(|list| parent.child(Kind::AbstractNum, Item::AbstractNum(list), position)),
            (Kind::Numbering, Kind::Num) => package
                .list_overrides()
                .get(self.ordinal)
                .map(|list| parent.child(Kind::Num, Item::Num(list), position)),
            (Kind::AbstractNum, Kind::Level) => {
                let Item::AbstractNum(list) = parent.item else {
                    return None;
                };
                list.levels
                    .get(self.ordinal)
                    .map(|level| parent.child(Kind::Level, Item::Level(level), position))
            },
            (Kind::Document, Kind::Section) => package.sections().get(self.ordinal).map(|value| {
                Node::top(
                    doc,
                    Kind::Section,
                    Item::Section {
                        index: self.ordinal,
                        value,
                    },
                    position,
                )
            }),
            (Kind::Document, Kind::Bookmark) => package
                .raw()
                .bookmarks()
                .bookmarks()
                .get(self.ordinal)
                .map(|value| {
                    Node::top(
                        doc,
                        Kind::Bookmark,
                        Item::Bookmark {
                            index: self.ordinal,
                            value,
                        },
                        position,
                    )
                }),
            (Kind::Document, Kind::PermStart) => super::parts::permission(doc, &mut self.raw)
                .map(|(id, text)| Node::top(doc, kind, Item::Permission(id, text), position)),
            (Kind::Document, Kind::FormField) => (self.ordinal
                < doc.document().form_fields().len())
            .then(|| Node::top(doc, kind, Item::FormField(self.ordinal), position)),
            (Kind::Document, Kind::Ole) => (self.ordinal < package.ole_count().ok()?)
                .then(|| Node::top(doc, kind, Item::Ole(self.ordinal), position)),
            (Kind::Document, Kind::Equation) => (self.ordinal < package.equation_count())
                .then(|| Node::top(doc, kind, Item::Equation(self.ordinal), position)),
            (Kind::Document, kind @ (Kind::Field | Kind::Toc)) => {
                let index = super::parts::fields(doc, kind == Kind::Toc).nth(self.ordinal)?;
                package
                    .fields()
                    .get(index)
                    .map(|value| Node::top(doc, kind, Item::Field { index, value }, position))
            },
            _ => None,
        }
    }
}

fn table_node<'f>(doc: &'f super::Rtf, table: usize, value: &'f litchi_rtf::Table<'f>) -> Node<'f> {
    Node::body(doc).child(
        Kind::Table,
        Item::Table { table, value },
        Position::new(table),
    )
}

impl<'f> Iterator for Children<'f> {
    type Item = Result<Node<'f>>;

    fn next(&mut self) -> Option<Self::Item> {
        if let State::CellText { parent, count } = &self.state {
            let kind = if self.kind == Kind::Cell {
                Kind::Paragraph
            } else {
                Kind::Run
            };
            if self.ordinal >= *count || !self.filter.contains(kind) {
                if !self.view && self.kind == Kind::Cell && self.filter.contains(Kind::Table) {
                    let item = parent.inner_child(Kind::Table, self.raw)?;
                    self.raw += 1;
                    return Some(Ok(item));
                }
                return None;
            }
            let i = self.ordinal;
            self.ordinal += 1;
            return Some(parent.cell_child(i));
        }
        while let Some(kind) = self.kinds().get(usize::from(self.phase)).copied() {
            if self.filter.contains(kind) {
                if kind == Kind::Revision
                    && let State::Other(parent) = &self.state
                {
                    let doc = parent.doc;
                    match doc.package().tracked_changes() {
                        Err(e) => {
                            self.phase += 1;
                            return Some(Err(e.into()));
                        },
                        Ok(changes) => {
                            if let Some(change) = changes.get(self.ordinal) {
                                let i = self.ordinal;
                                self.ordinal += 1;
                                return Some(Ok(Node::top(
                                    doc,
                                    kind,
                                    Item::Revision(i, change),
                                    Position::new(i),
                                )));
                            }
                        },
                    }
                } else if let Some(node) = self.produce(kind) {
                    self.ordinal = self.ordinal.saturating_add(1);
                    return Some(Ok(node));
                }
            }
            self.phase = self.phase.saturating_add(1);
            self.ordinal = 0;
            self.raw = 0;
        }
        None
    }
}
