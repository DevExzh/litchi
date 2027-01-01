//! Path and query navigation for the RTF vocabulary.

use std::borrow::Cow;
use std::fmt;

use litchi_core::{FileFormat, Position};

use super::Rtf;
use super::children::Children;
use super::node::{Item, Node};
use super::spec::{Kind, SPEC};
use super::stories;
use crate::error::Result;
use crate::node::spec::FormatSpec;
use crate::node::{Format, PathStep};
use crate::path::PathArg;
use crate::path::navigate::{Available, KindSet, Lookup, Navigate, Resolved, Select};
use crate::query::inspect::Inspect;

/// A space in a direct RTF style name looks like a descendant combinator
/// to the format-independent mutation parser. Recover only plain named steps.
pub(super) fn style_path<'p>(target: &crate::target::TargetArg<'p>) -> Result<Option<PathArg<'p>>> {
    let Some(text) = target.query().and_then(|query| query.text()) else {
        return Ok(None);
    };
    if crate::target::is_named_style(text) {
        return PathArg::parse(text).map(Some);
    }
    Ok(None)
}

/// The RTF adapter used by path resolution, queries and generic views.
#[derive(Clone, Copy)]
pub(crate) struct Nav<'f> {
    doc: &'f Rtf,
    cells: bool,
    skip_tables: bool,
}

impl<'f> Nav<'f> {
    pub(crate) const fn new(doc: &'f Rtf) -> Self {
        Self {
            doc,
            cells: false,
            skip_tables: false,
        }
    }

    pub(super) const fn for_find(doc: &'f Rtf) -> Self {
        Self {
            cells: true,
            ..Self::new(doc)
        }
    }

    /// A bare paragraph or run query keeps its body scope.
    pub(crate) fn query<'q>(
        mut self,
        selector: crate::query::QueryArg<'q>,
    ) -> Result<crate::query::walk::Walk<'q, 'f, Self>> {
        let plan = selector.into_plan::<Self>()?;
        let named = |k: Kind| 1_u128 << k as u8;
        let table_scope = matches!(&plan.scope, crate::query::plan::ScopePlan::Path(path)
            if path.steps().iter().any(|step| step.name().eq_ignore_ascii_case("tbl") || step.name().eq_ignore_ascii_case("table")));
        let tables =
            named(Kind::Table) | named(Kind::Row) | named(Kind::Cell) | named(Kind::Column);
        // In a union like `p,tbl`, the table is another result, not
        // an ancestor of the requested paragraphs.
        self.cells = table_scope
            || plan.chains.iter().any(|chain| {
                let start = chain.first as usize;
                let end = start + chain.len as usize;
                plan.links[start..end].iter().enumerate().any(|(i, link)| {
                    let test = &plan.compounds[link.compound as usize];
                    !test.any
                        && test.kinds & tables != 0
                        && (!test.has.is_empty()
                            || i > 0
                                && test.kinds & named(Kind::Cell) != 0
                                && chain.kinds & tables != 0
                            || i > 0
                                && chain.kinds & (named(Kind::Paragraph) | named(Kind::Run)) != 0)
                })
            });
        self.skip_tables = !table_scope && plan.compounds.iter().all(|c| c.kinds & tables == 0);
        crate::query::walk::Walk::new(self, plan)
    }
}

/// The zero-based index `select` names among `count` children: `Some(None)`
/// when it names none, `None` when the selector does not apply. `Number` is
/// a 1-based note number.
fn pick(select: &Select<'_>, count: usize) -> Option<Option<usize>> {
    Some(match select {
        Select::None => (count > 0).then_some(0),
        Select::Ordinal(position) => (position.get() < count).then_some(position.get()),
        Select::Last => count.checked_sub(1),
        Select::Number(number) => number.checked_sub(1).filter(|index| *index < count),
        _ => return None,
    })
}

fn found<N, G>(node: Option<N>) -> Lookup<N, G> {
    node.map_or(Lookup::Missing, Lookup::Found)
}

/// The single `[@key=value]` identity of `select` when its key is `key`.
fn identity<'s>(select: &Select<'s>, key: &str) -> Option<Option<&'s str>> {
    let Select::Identity(identities) = select else {
        return None;
    };
    let mut wanted = None;
    for (identity, value) in identities.iter() {
        if !identity.key.eq_ignore_ascii_case(key) {
            return Some(None);
        }
        wanted = Some(value);
    }
    Some(wanted)
}

impl<'f> Navigate<'f> for Nav<'f> {
    type Kind = Kind;
    type Node = Node<'f>;
    type Gap = crate::node::spec::GapSpec;
    type Children = Children<'f>;

    const FORMAT: FileFormat = FileFormat::Rtf;
    const ABSENT: &'static [&'static str] = &["sdt"];

    fn check_source(&self) -> Result<()> {
        Ok(())
    }

    fn root(&self) -> Result<Self::Node> {
        Ok(Node::root(self.doc))
    }

    fn child(
        &self,
        parent: &Self::Node,
        step: &Resolved<'_, Self::Kind>,
    ) -> Result<Lookup<Self::Node, Self::Gap>> {
        let doc = parent.file();
        let package = &doc.0.package;
        let select = &step.select;
        match (parent.kind, step.kind) {
            (Kind::Document, Kind::Body) => match select {
                Select::None | Select::Last => Ok(Lookup::Found(Node::body(doc))),
                Select::Ordinal(position) if position.get() == 0 => {
                    Ok(Lookup::Found(Node::body(doc)))
                },
                Select::Ordinal(_) => Ok(Lookup::Missing),
                _ => Ok(Lookup::NotApplicable),
            },
            (Kind::Document, kind @ (Kind::Header | Kind::Footer)) => {
                let headers = kind == Kind::Header;
                let selected = if let Some(wanted) = identity(select, "type") {
                    let Some(wanted) = wanted else {
                        return Ok(Lookup::NotApplicable);
                    };
                    stories::header_footers(doc, headers)
                        .enumerate()
                        .find(|(_, story)| {
                            stories::story_type(story.value.header_type)
                                .eq_ignore_ascii_case(wanted)
                        })
                } else {
                    let count = stories::header_footers(doc, headers).count();
                    let Some(index) = pick(select, count) else {
                        return Ok(Lookup::NotApplicable);
                    };
                    index.and_then(|index| {
                        stories::header_footers(doc, headers)
                            .nth(index)
                            .map(|story| (index, story))
                    })
                };
                Ok(found(selected.map(|(index, story)| {
                    Node::top(
                        doc,
                        kind,
                        Item::Story {
                            section: story.section,
                            story: story.story,
                            value: story.value,
                        },
                        Position::new(index),
                    )
                })))
            },
            (Kind::Document, kind @ (Kind::Footnote | Kind::Endnote)) => {
                let footnotes = kind == Kind::Footnote;
                let count = stories::notes(doc, footnotes).count();
                // RTF notes carry no identifier; `[@footnoteId=N]` names the
                // Nth note of the kind, as `footnote[N]` does.
                let key = if footnotes { "footnoteId" } else { "endnoteId" };
                let index = if let Some(wanted) = identity(select, key) {
                    let Some(number) = wanted.and_then(|value| value.trim().parse::<usize>().ok())
                    else {
                        return Ok(Lookup::NotApplicable);
                    };
                    Some(number.checked_sub(1).filter(|index| *index < count))
                } else {
                    pick(select, count)
                };
                let Some(index) = index else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.and_then(|index| {
                    stories::notes(doc, footnotes).nth(index).map(|note| {
                        Node::top(
                            doc,
                            kind,
                            Item::Note {
                                index: note.index,
                                number: note.number,
                                value: note.value,
                            },
                            Position::new(index),
                        )
                    })
                })))
            },
            (Kind::Document, kind @ (Kind::Comments | Kind::Styles | Kind::Numbering)) => {
                let present = match kind {
                    Kind::Comments => !package.annotations().is_empty(),
                    Kind::Styles => !package.styles().is_empty(),
                    _ => !(package.lists().is_empty() && package.list_overrides().is_empty()),
                };
                match select {
                    Select::None | Select::Last => Ok(if present {
                        Lookup::Found(Node::collection(doc, kind))
                    } else {
                        Lookup::Missing
                    }),
                    _ => Ok(Lookup::NotApplicable),
                }
            },
            (Kind::Body, Kind::Paragraph) => {
                let position = match select {
                    Select::None => Some(0),
                    Select::Ordinal(position) => Some(position.get()),
                    Select::Last => package.paragraph_count().checked_sub(1),
                    _ => return Ok(Lookup::NotApplicable),
                };
                Ok(found(position.and_then(|position| {
                    package
                        .body()
                        .paragraphs()
                        .nth(position)
                        .map(|paragraph| Node::paragraph(doc, Position::new(position), paragraph))
                })))
            },
            (Kind::Cell, Kind::Paragraph) | (Kind::Paragraph, Kind::Run)
                if parent.cell_text_count().is_some() =>
            {
                let Some(index) = pick(select, parent.cell_text_count().unwrap_or_default()) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.map(|i| parent.cell_child(i)).transpose()?))
            },
            (Kind::Paragraph, Kind::Run) => {
                let doc = parent.doc;
                let paragraph = parent.body_paragraph().map(|p| (doc, p));
                let Some((doc, paragraph)) = paragraph.or_else(|| parent.story_paragraph()) else {
                    return Ok(Lookup::NotApplicable);
                };
                let position = match select {
                    Select::None => Some(0),
                    Select::Ordinal(position) => Some(position.get()),
                    Select::Last => paragraph.runs().count().checked_sub(1),
                    _ => return Ok(Lookup::NotApplicable),
                };
                Ok(found(position.and_then(|position| {
                    paragraph.runs().nth(position).map(|run| {
                        let (steps, item) = (&parent.steps, Item::Run(run));
                        Node::under(doc, steps, Kind::Run, item, Position::new(position))
                    })
                })))
            },
            (Kind::Paragraph, _) if matches!(parent.item, Item::CellParagraph(..)) => {
                Ok(Lookup::NotApplicable)
            },
            (Kind::Paragraph, kind @ (Kind::Hyperlink | Kind::Picture)) => {
                let paragraph = parent.body_paragraph().map(|p| (doc, p));
                let Some((doc, paragraph)) = paragraph.or_else(|| parent.story_paragraph()) else {
                    return Ok(Lookup::NotApplicable);
                };
                let package = &doc.0.package;
                let range = stories::anchor_range(paragraph);
                let indices: Vec<usize> = if kind == Kind::Hyperlink {
                    stories::hyperlinks(doc, range).collect()
                } else {
                    stories::pictures(doc, range).collect()
                };
                let Some(index) = pick(select, indices.len()) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.and_then(|ordinal| {
                    let native = *indices.get(ordinal)?;
                    let item = if kind == Kind::Hyperlink {
                        Item::Hyperlink(native)
                    } else {
                        Item::Picture {
                            index: native,
                            value: package.pictures().get(native)?,
                        }
                    };
                    let steps = &parent.steps;
                    Some(Node::under(doc, steps, kind, item, Position::new(ordinal)))
                })))
            },
            (Kind::Footnote | Kind::Endnote, Kind::Paragraph)
            | (Kind::Header | Kind::Footer | Kind::Footnote | Kind::Endnote, Kind::Table) => {
                let Some((story, count)) = parent.content_document(step.kind) else {
                    return Ok(Lookup::Missing);
                };
                let Some(index) = pick(select, count) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.and_then(|i| {
                    parent.content_child(story, step.kind, Position::new(i))
                })))
            },
            (Kind::Cell, Kind::Table) | (Kind::Table, Kind::Row) | (Kind::Row, Kind::Cell)
                if matches!(parent.item, Item::Nested(..) | Item::Cell { .. }) =>
            {
                let count = match parent.item {
                    Item::Cell { value, .. } => value.nested_tables().len(),
                    Item::Nested(v, _) => v.count(),
                    _ => 0,
                };
                let Some(index) = pick(select, count) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.and_then(|i| parent.inner_child(step.kind, i))))
            },
            (Kind::Body, Kind::Table) => {
                let Some(index) = pick(select, package.tables().len()) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.and_then(|index| {
                    package.tables().get(index).map(|table| {
                        parent.child(
                            Kind::Table,
                            Item::Table {
                                table: index,
                                value: table,
                            },
                            Position::new(index),
                        )
                    })
                })))
            },
            (Kind::Table, Kind::Column) => {
                let Item::Table { table, value } = parent.item else {
                    return Ok(Lookup::NotApplicable);
                };
                let Some(index) = pick(select, super::cell::columns(value)) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.map(|i| {
                    parent.child(Kind::Column, Item::Column(table, i), Position::new(i))
                })))
            },
            (Kind::Table, Kind::Row) => {
                let Item::Table { table, value } = parent.item else {
                    return Ok(Lookup::NotApplicable);
                };
                let Some(index) = pick(select, value.row_count()) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.and_then(|index| {
                    value.rows().get(index).map(|row| {
                        parent.child(
                            Kind::Row,
                            Item::Row {
                                table,
                                row: index,
                                value: row,
                            },
                            Position::new(index),
                        )
                    })
                })))
            },
            (Kind::Row, Kind::Cell) => {
                let Item::Row { table, row, value } = parent.item else {
                    return Ok(Lookup::NotApplicable);
                };
                let Some(index) = pick(select, value.cell_count()) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.and_then(|index| {
                    value.cells().get(index).map(|cell| {
                        parent.child(
                            Kind::Cell,
                            Item::Cell {
                                table,
                                row,
                                cell: index,
                                value: cell,
                                parent: value,
                            },
                            Position::new(index),
                        )
                    })
                })))
            },
            (Kind::Header | Kind::Footer, Kind::Paragraph) => {
                let Item::Story {
                    section,
                    story,
                    value,
                } = parent.item
                else {
                    return Ok(Lookup::NotApplicable);
                };
                let Some(index) = pick(select, value.paragraphs.len()) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.and_then(|index| {
                    value.paragraphs.get(index).map(|paragraph| {
                        parent.child(
                            Kind::Paragraph,
                            Item::StoryParagraph {
                                section,
                                story,
                                index,
                                value: paragraph,
                            },
                            Position::new(index),
                        )
                    })
                })))
            },
            (Kind::Comments, Kind::Comment) => {
                let index = if let Some(wanted) = identity(select, "commentId") {
                    let Some(wanted) = wanted.and_then(|value| value.trim().parse::<i32>().ok())
                    else {
                        return Ok(Lookup::NotApplicable);
                    };
                    Some(
                        package
                            .annotations()
                            .iter()
                            .position(|comment| comment.has_reference && comment.id == wanted),
                    )
                } else {
                    pick(select, package.annotations().len())
                };
                let Some(index) = index else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.and_then(|index| {
                    package.annotations().get(index).map(|comment| {
                        parent.child(
                            Kind::Comment,
                            Item::Comment {
                                index,
                                value: comment,
                            },
                            Position::new(index),
                        )
                    })
                })))
            },
            (Kind::Styles, Kind::Style) => match select {
                Select::Name { name, case } => Ok(found(
                    package
                        .styles()
                        .iter()
                        .enumerate()
                        .find(|(_, style)| case.matches(style.name.as_ref(), name))
                        .map(|(index, style)| {
                            parent.child(Kind::Style, Item::Style(style), Position::new(index))
                        }),
                )),
                _ => Ok(Lookup::NotApplicable),
            },
            (Kind::Numbering, kind @ (Kind::AbstractNum | Kind::Num)) => {
                let abstract_num = kind == Kind::AbstractNum;
                let count = if abstract_num {
                    package.lists().len()
                } else {
                    package.list_overrides().len()
                };
                let index = if let Some(wanted) = identity(select, "id") {
                    let Some(wanted) = wanted.and_then(|value| value.trim().parse::<i32>().ok())
                    else {
                        return Ok(Lookup::NotApplicable);
                    };
                    if abstract_num {
                        package.lists().iter().position(|list| list.id == wanted)
                    } else {
                        package
                            .list_overrides()
                            .iter()
                            .position(|list| list.index == wanted)
                    }
                } else {
                    let Some(index) = pick(select, count) else {
                        return Ok(Lookup::NotApplicable);
                    };
                    index
                };
                Ok(found(index.and_then(|index| {
                    let item = if abstract_num {
                        Item::AbstractNum(package.lists().get(index)?)
                    } else {
                        Item::Num(package.list_overrides().get(index)?)
                    };
                    Some(parent.child(kind, item, Position::new(index)))
                })))
            },
            (Kind::AbstractNum, Kind::Level) => {
                let Item::AbstractNum(list) = parent.item else {
                    return Ok(Lookup::NotApplicable);
                };
                // `level[N]` is the Nth level (1-based), whose ilvl is N-1 in
                // a well-formed list; `[@ilvl=L]` (raw paths) names the ilvl.
                let index = match select {
                    Select::Number(number) => number
                        .checked_sub(1)
                        .filter(|index| *index < list.levels.len()),
                    _ => {
                        if let Some(wanted) = identity(select, "ilvl") {
                            let Some(wanted) =
                                wanted.and_then(|value| value.trim().parse::<usize>().ok())
                            else {
                                return Ok(Lookup::NotApplicable);
                            };
                            list.levels
                                .iter()
                                .position(|level| usize::from(level.level) == wanted)
                        } else {
                            let Some(index) = pick(select, list.levels.len()) else {
                                return Ok(Lookup::NotApplicable);
                            };
                            index
                        }
                    },
                };
                Ok(found(index.and_then(|index| {
                    list.levels.get(index).map(|level| {
                        parent.child(Kind::Level, Item::Level(level), Position::new(index))
                    })
                })))
            },
            (Kind::Document, Kind::Section) => {
                let Some(index) = pick(select, package.sections().len()) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.and_then(|index| {
                    package.sections().get(index).map(|value| {
                        Node::top(
                            doc,
                            Kind::Section,
                            Item::Section { index, value },
                            Position::new(index),
                        )
                    })
                })))
            },
            (Kind::Document, Kind::Bookmark) => {
                let bookmarks = package.raw().bookmarks().bookmarks();
                let index = match identity(select, "name") {
                    Some(Some(wanted)) => bookmarks
                        .iter()
                        .position(|bookmark| bookmark.name.as_ref() == wanted),
                    Some(None) => return Ok(Lookup::NotApplicable),
                    None => {
                        let Some(index) = pick(select, bookmarks.len()) else {
                            return Ok(Lookup::NotApplicable);
                        };
                        index
                    },
                };
                Ok(found(index.and_then(|index| {
                    bookmarks.get(index).map(|value| {
                        Node::top(
                            doc,
                            Kind::Bookmark,
                            Item::Bookmark { index, value },
                            Position::new(index),
                        )
                    })
                })))
            },
            (Kind::Document, Kind::PermStart) => {
                let mut cursor = 0;
                let mut entries =
                    std::iter::from_fn(|| super::parts::permission(doc, &mut cursor)).enumerate();
                let entry = if let Some(Some(id)) = identity(select, "id") {
                    entries.find(|(_, p)| p.0 == Some(id))
                } else {
                    let n = doc.document().protection_ranges().len()
                        + doc.document().editable_regions().len();
                    let Some(i) = pick(select, n) else {
                        return Ok(Lookup::NotApplicable);
                    };
                    i.and_then(|i| entries.nth(i))
                };
                Ok(found(entry.map(|(i, (id, text))| {
                    Node::top(doc, step.kind, Item::Permission(id, text), Position::new(i))
                })))
            },
            (Kind::Document, Kind::Revision) => {
                let changes = package.tracked_changes()?;
                let index = match select {
                    Select::Identity(ids) => {
                        ids.pick(changes.iter().enumerate().filter_map(|(i, change)| {
                            ids.iter()
                                .all(|(k, v)| super::revision::matches(package, change, k.key, v))
                                .then_some(i)
                        }))?
                    },
                    _ => {
                        let Some(i) = pick(select, changes.len()) else {
                            return Ok(Lookup::NotApplicable);
                        };
                        i
                    },
                };
                Ok(found(index.and_then(|i| {
                    changes.get(i).map(|change| {
                        Node::top(doc, step.kind, Item::Revision(i, change), Position::new(i))
                    })
                })))
            },
            (Kind::Document, Kind::FormField) => {
                let forms = doc.document().form_fields();
                let name = match select {
                    Select::Name { name, .. } => Some(Some(*name)),
                    _ => identity(select, "name"),
                };
                let index = match name {
                    Some(Some(name)) => forms.iter().position(|f| f.name.as_deref() == Some(name)),
                    Some(None) => return Ok(Lookup::NotApplicable),
                    None => {
                        let Some(i) = pick(select, forms.len()) else {
                            return Ok(Lookup::NotApplicable);
                        };
                        i
                    },
                };
                Ok(found(index.map(|i| {
                    Node::top(doc, Kind::FormField, Item::FormField(i), Position::new(i))
                })))
            },
            (Kind::Document, Kind::Ole) => {
                let Some(index) = pick(select, package.ole_count()?) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.map(|i| {
                    Node::top(doc, Kind::Ole, Item::Ole(i), Position::new(i))
                })))
            },
            (Kind::Document, Kind::Equation) => {
                let Some(index) = pick(select, package.equation_count()) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.map(|index| {
                    Node::top(
                        doc,
                        Kind::Equation,
                        Item::Equation(index),
                        Position::new(index),
                    )
                })))
            },
            (Kind::Document, kind @ (Kind::Field | Kind::Toc)) => {
                let indexes: Vec<usize> = super::parts::fields(doc, kind == Kind::Toc).collect();
                let Some(ordinal) = pick(select, indexes.len()) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(ordinal.and_then(|ordinal| {
                    let index = *indexes.get(ordinal)?;
                    package.fields().get(index).map(|value| {
                        Node::top(
                            doc,
                            kind,
                            Item::Field { index, value },
                            Position::new(ordinal),
                        )
                    })
                })))
            },
            (Kind::Paragraph, Kind::Break) => {
                let Some(paragraph) = parent.body_paragraph() else {
                    return Ok(Lookup::NotApplicable);
                };
                let range = paragraph.text_range();
                let all = doc.breaks();
                let start = all.partition_point(|b| b.0 < range.start);
                let end = all.partition_point(|b| b.0 <= range.end);
                let Some(index) = pick(select, end - start) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.and_then(|i| {
                    Some(parent.child(
                        Kind::Break,
                        Item::Break(all.get(start + i)?.1),
                        Position::new(i),
                    ))
                })))
            },
            (Kind::Paragraph, Kind::Tab) => {
                let Some(paragraph) = parent.body_paragraph() else {
                    return Ok(Lookup::NotApplicable);
                };
                let stops = paragraph.format().tab_stops();
                let Some(index) = pick(select, stops.len()) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.and_then(|index| {
                    stops.get(index).map(|value| {
                        parent.child(
                            Kind::Tab,
                            Item::Tab {
                                index,
                                value: *value,
                            },
                            Position::new(index),
                        )
                    })
                })))
            },
            (Kind::Body, Kind::TextBox) => {
                let boxes = super::parts::text_boxes(doc);
                let Some(index) = pick(select, boxes.len()) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(index.and_then(|ordinal| {
                    text_box_node(doc, parent, *boxes.get(ordinal)?, ordinal)
                })))
            },
            (Kind::Body, Kind::Shape) => {
                let indexes: Vec<usize> = super::parts::shapes(doc).collect();
                let Some(ordinal) = pick(select, indexes.len()) else {
                    return Ok(Lookup::NotApplicable);
                };
                Ok(found(ordinal.and_then(|ordinal| {
                    let index = *indexes.get(ordinal)?;
                    package.shapes().get(index).map(|value| {
                        parent.child(Kind::Shape, Item::Shape { value }, Position::new(ordinal))
                    })
                })))
            },
            _ => Ok(Lookup::NotApplicable),
        }
    }

    fn children(&self, parent: &Self::Node, kinds: KindSet<Self::Kind>) -> Result<Self::Children> {
        if parent.kind == Kind::Cell && !self.cells
            || parent.kind == Kind::Table && self.skip_tables
        {
            return Ok(Children::empty());
        }
        if parent.kind == Kind::Document && kinds.contains(Kind::Ole) {
            parent.doc.package().ole_count()?;
        }
        let wanted = SPEC.elements[parent.kind as usize]
            .children
            .iter()
            .any(|kind| kinds.contains(*kind));
        Ok(if wanted {
            Children::filtered(parent, Some(kinds))
        } else {
            Children::empty()
        })
    }

    fn available(
        &self,
        parent: &Self::Node,
        _: &Resolved<'_, Self::Kind>,
        out: &mut Available,
    ) -> Result<()> {
        let package = &self.doc.0.package;
        match parent.kind {
            Kind::Document => {
                out.kind("body", 1);
                out.kind("header", stories::header_footers(self.doc, true).count());
                out.kind("footer", stories::header_footers(self.doc, false).count());
                out.kind("footnote", stories::notes(self.doc, true).count());
                out.kind("endnote", stories::notes(self.doc, false).count());
                out.kind("comments", usize::from(!package.annotations().is_empty()));
                if let Ok(changes) = package.tracked_changes() {
                    out.kind("revision", changes.len());
                }
            },
            Kind::Body => {
                out.kind("p", package.paragraph_count());
                out.kind("tbl", package.tables().len());
            },
            Kind::Paragraph => {
                if let Some(paragraph) = parent.body_paragraph() {
                    out.kind("r", paragraph.runs().count());
                    let range = stories::anchor_range(paragraph);
                    out.kind(
                        "hyperlink",
                        stories::hyperlinks(self.doc, range.clone()).count(),
                    );
                    out.kind("picture", stories::pictures(self.doc, range).count());
                }
            },
            _ => {
                let mut count = 0usize;
                let mut name = None;
                for child in Children::of(parent) {
                    let child = child?;
                    name = Some(super::node::kind_step(child.kind));
                    count += 1;
                }
                if let Some(name) = name {
                    out.kind(name, count);
                }
            },
        }
        Ok(())
    }
}

/// The text-box node at `ordinal` among the body's text boxes.
pub(super) fn text_box_node<'f>(
    doc: &'f Rtf,
    parent: &Node<'f>,
    reference: super::parts::TextBoxRef,
    ordinal: usize,
) -> Option<Node<'f>> {
    let package = &doc.0.package;
    let item = match reference {
        super::parts::TextBoxRef::Shape(index) => Item::ShapeTextBox {
            value: package.shapes().get(index)?,
        },
        super::parts::TextBoxRef::Legacy(index) => Item::LegacyTextBox {
            value: package.raw().legacy_text_boxes().get(index)?,
        },
    };
    Some(parent.child(Kind::TextBox, item, Position::new(ordinal)))
}

impl<'f> Inspect<'f> for Nav<'f> {
    const SPEC: &'static FormatSpec<Kind> = &SPEC;
    const EXPLICIT_ONLY: &'static [Kind] = &[Kind::Document];
    const TOP: &'static [Kind] = &[Kind::Body];

    fn kind(&self, node: &Node<'f>) -> Kind {
        node.kind
    }

    fn type_name(&self, node: &Node<'f>) -> &'static str {
        node.kind.type_name()
    }

    fn text<'n>(&'n self, node: &'n Node<'f>) -> Result<Option<Cow<'n, str>>> {
        node.text()
    }

    fn format<'n>(&'n self, node: &'n Node<'f>) -> Result<Format<'n>> {
        Ok(node.format_props())
    }

    fn number(&self, node: &Node<'f>) -> Option<usize> {
        node.number()
    }

    fn write_step(
        &self,
        node: &Node<'f>,
        kind: Kind,
        ordinal: Position,
        out: &mut fmt::Formatter<'_>,
    ) -> fmt::Result {
        let step = match kind {
            Kind::Body => PathStep::new("body"),
            Kind::Comments => PathStep::new("comments"),
            Kind::Styles => PathStep::new("styles"),
            Kind::Numbering => PathStep::new("numbering"),
            Kind::Document => return Ok(()),
            _ => node.last_step().unwrap_or_else(|| {
                PathStep::at(crate::path::navigate::ElementKind::name(kind), ordinal)
            }),
        };
        fmt::Display::fmt(&step, out)
    }
}
