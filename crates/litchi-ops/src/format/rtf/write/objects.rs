//! Consecutive inserts, in any order of their places, share one source index
//! and one checked publication.

use super::{
    Commit, NewNode, Node, Path, PathArg, Placement, Rtf, SemanticLimits, bound, coalesce,
    native_edit, publish_format,
    update::{self, unsupported},
};
use crate::{Code, ElementKind as K, Error, Props, Result, transaction::LimitKind};
use litchi_core::FileFormat;
use litchi_rtf::edit::{
    InlineChange, InlineKind as Kind, InlineObject, InlinePlace, InlinePlaces, RunTables,
};
use std::borrow::Cow;
use std::collections::HashSet;

pub(super) mod field;
mod note;

/// An error that names the key as it was typed.
#[cold]
#[inline(never)]
pub(super) fn refuse(code: Code, key: &str, message: Cow<'static, str>) -> Error {
    Error::new(code, message)
        .with_property_wire(key.to_owned())
        .with_format(FileFormat::Rtf)
}

fn kind(node: &NewNode<'_>) -> Option<Kind> {
    let name = node.kind_name();
    match node.kind() {
        Some(K::Hyperlink) => Some(Kind::Hyperlink),
        Some(K::Comment) => Some(Kind::Comment),
        Some(K::Break) => Some(Kind::Break),
        _ if ["columnbreak", "linebreak", "pagebreak", "br"]
            .iter()
            .any(|k| name.eq_ignore_ascii_case(k)) =>
        {
            Some(Kind::Break)
        },
        Some(K::Bookmark) => Some(Kind::Bookmark),
        Some(K::Field) => Some(Kind::Field),
        Some(K::Footnote | K::Endnote) => Some(Kind::Note),
        _ if ["picture", "image", "img"]
            .iter()
            .any(|s| name.eq_ignore_ascii_case(s)) =>
        {
            Some(Kind::Picture)
        },
        _ => field::shortcut(name).map(|_| Kind::Field),
    }
}

pub(super) fn accepts(node: &NewNode<'_>) -> bool {
    kind(node).is_some()
}

/// Where an object goes in its paragraph.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum At {
    /// After this number of links and pictures that precede the text.
    Leading(usize),
    /// After this many ordinary runs.
    Run(usize),
    End,
}

/// A place in the body: a paragraph, and where the object goes in it.
pub(super) type Place = (usize, At);

/// The place that a placement names, if it can be served at all.
fn at(node: &NewNode<'_>) -> Option<At> {
    match node.placement() {
        None | Some(Placement::End) => Some(At::End),
        Some(Placement::Start) => Some(At::Leading(0)),
        Some(Placement::Position(position)) => Some(match (kind(node), position.get()) {
            (Some(Kind::Note | Kind::Break | Kind::Comment), run @ 1..) => At::Run(run),
            (_, index) => At::Leading(index),
        }),
        _ => None,
    }
}

/// The place of an object that can share an edit with others.
pub(super) fn target(parent: &PathArg<'_>, node: &NewNode<'_>) -> Option<Place> {
    let kind = kind(node)?;
    if parent.raw {
        return None;
    }
    let at = at(node)?;
    match coalesce::direct_target(parent.path())? {
        coalesce::Target::Paragraph(p) if !matches!(at, At::Leading(1..)) => Some((p.get(), at)),
        coalesce::Target::Run { paragraph, run }
            if matches!(kind, Kind::Note | Kind::Break | Kind::Comment) && at == At::End =>
        {
            Some((paragraph.get(), At::Run(run.get() + 1)))
        },
        _ => None,
    }
}

#[cold]
#[inline(never)]
fn refusal(code: Code, message: &'static str) -> Error {
    Error::new(code, message).with_format(FileFormat::Rtf)
}

pub(super) fn add(
    file: &Rtf,
    parent: Node<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let note = matches!(kind(node), Some(Kind::Note | Kind::Break | Kind::Comment));
    let at = at(node).ok_or_else(|| refusal(Code::UnsupportedCapability, PLACES))?;
    let place = match (parent.paragraph_position(), parent.run_position()) {
        (Some(p), None) if parent.body_paragraph().is_some() => Some((p.get(), at)),
        (Some(p), Some(run)) if note => {
            if at != At::End {
                return Err(refusal(
                    Code::UnsupportedCapability,
                    "a note or break under a run goes right after the run",
                ));
            }
            Some((p.get(), At::Run(run.get() + 1)))
        },
        _ => None,
    };
    let place = place.ok_or_else(|| {
        refusal(
            Code::UnsupportedCapability,
            if note {
                "footnotes, endnotes and breaks are added under a body paragraph or its runs"
            } else {
                "RTF pictures, links, fields and bookmarks go under a paragraph of the body"
            },
        )
    })?;
    let mut batch = Objects::new(file)?;
    let path = batch.push(place, node, limits, 0)?;
    Ok((batch.commit(file, limits, None)?, path))
}

const PLACES: &str = "place an RTF object at the start or the end of its paragraph, or by its index among the links and pictures before the text";

/// An object that waits for the edit of its batch.
struct Staged {
    /// Sorts the objects into source order: the offset, doubled to put the
    /// objects at the end of a paragraph behind others, and the order there.
    key: (usize, usize),
    /// Breaks, links and pictures count from the start of each paragraph.
    parent: usize,
    axis: Axis,
    place: InlinePlace,
    object: Option<InlineObject>,
    anchor: Option<RunAnchor>,
    wire: usize,
}

#[derive(Clone, Copy)]
enum RunAnchor {
    Parent,
    Index,
}

impl RunAnchor {
    fn key(self) -> &'static str {
        match self {
            Self::Parent => "parent",
            Self::Index => "index",
        }
    }
}

/// Each insertion counts on one axis, except links, which also count as fields.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Axis {
    Footnote,
    Endnote,
    Comment,
    Break,
    Picture,
    Bookmark,
    Field,
    Link,
}

/// Dumps arrive in source order. Keep the count at the last anchor so a
/// replay does not need to revisit the preceding commands for each path.
#[derive(Default)]
struct Ordinals {
    parent: usize,
    anchor: usize,
    before: usize,
    total: usize,
}

impl Ordinals {
    fn insert(&mut self, parent: usize, anchor: usize) -> Option<usize> {
        if parent < self.parent {
            return None;
        }
        if parent > self.parent {
            *self = Self {
                parent,
                ..Self::default()
            };
        }
        let count = self.total;
        self.total += 1;
        if anchor < self.anchor {
            self.before += 1;
            return None;
        }
        if anchor > self.anchor {
            self.anchor = anchor;
            self.before = count;
        }
        // Only explicit leading insertions precede their peers.
        Some(if anchor.is_multiple_of(2) {
            self.before
        } else {
            count
        })
    }
}

pub(super) struct Objects {
    file: Rtf,
    places: InlinePlaces,
    tables: RunTables,
    names: Option<HashSet<String>>,
    footnotes: Vec<usize>,
    ordinals: [Ordinals; 8],
    bytes: usize,
    items: Vec<Staged>,
}

impl Objects {
    pub(super) fn new(file: &Rtf) -> Result<Self> {
        let places = InlinePlaces::new(&file.0.package)?;
        let mut count = 0;
        let footnotes = file
            .0
            .package
            .notes()
            .iter()
            .map(|note| {
                count += usize::from(note.is_footnote);
                count
            })
            .collect();
        Ok(Self {
            footnotes,
            ordinals: Default::default(),
            file: file.clone(),
            places,
            tables: RunTables::new(&file.0.package),
            names: None,
            bytes: 0,
            items: Vec::new(),
        })
    }

    pub(super) fn bookmark_fields<'p>(
        props: &'p Props<'_>,
    ) -> Result<(&'p str, &'p str, InlineObject)> {
        let mut name = None;
        let mut text = None;
        for (key, value) in props.iter() {
            let key = key.as_str();
            let field = if key.eq_ignore_ascii_case("name") {
                &mut name
            } else if key.eq_ignore_ascii_case("text") {
                &mut text
            } else {
                return Err(unsupported(key, "an RTF bookmark accepts name and text"));
            };
            if field.replace((key, value)).is_some() {
                return Err(refuse(
                    Code::InvalidValue,
                    key,
                    "repeated RTF bookmark property".into(),
                ));
            }
        }
        let mut label = String::new();
        if let Some((key, value)) = text {
            label = value
                .with_coerced(crate::value::ValueType::Text, |v| match v {
                    Some(crate::value::Scalar::Text(s)) => Ok(s.to_owned()),
                    _ => Err(refuse(
                        Code::InvalidValue,
                        key,
                        "an RTF bookmark requires text".into(),
                    )),
                })
                .map_err(|e| e.with_property_wire(key).with_format(FileFormat::Rtf))?;
            if label.chars().any(|c| c.is_control() && c != '\t') {
                return Err(unsupported(
                    key,
                    "an RTF bookmark label accepts plain text and tabs",
                ));
            }
        }
        let (key, name) = name.ok_or_else(|| {
            refuse(
                Code::MissingProperty,
                "name",
                "a bookmark needs its name".into(),
            )
        })?;
        let name = name.as_text().ok_or_else(|| Self::invalid_name(key))?;
        let object = InlineObject::bookmark_with_text(name.to_owned(), label)
            .map_err(|_| Self::invalid_name(key))?;
        Ok((key, name, object))
    }

    pub(super) fn invalid_name(key: &str) -> Error {
        refuse(
            Code::InvalidValue,
            key,
            "a bookmark name has 1 to 255 UTF-8 bytes without braces, backslashes or controls"
                .into(),
        )
    }

    pub(super) fn duplicate(key: &str) -> Error {
        refuse(
            Code::DuplicateName,
            key,
            "a bookmark with this name exists".into(),
        )
    }

    fn bookmark(&mut self, props: &Props<'_>) -> Result<InlineObject> {
        let (key, name, object) = Self::bookmark_fields(props)?;
        let names = match &mut self.names {
            Some(held) => held,
            None => self
                .names
                .insert(self.places.bookmark_names()?.map(str::to_owned).collect()),
        };
        if !names.insert(name.to_owned()) {
            return Err(Self::duplicate(key));
        }
        Ok(object)
    }

    pub(super) fn push(
        &mut self,
        (p, at): Place,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
        wire: usize,
    ) -> Result<Path<'static>> {
        let anchor = if matches!(node.placement(), Some(Placement::Position(_))) {
            RunAnchor::Index
        } else {
            RunAnchor::Parent
        };
        let place = match at {
            At::Leading(index) => self.places.leading(p, index),
            At::Run(run) => self.places.run(p, run),
            At::End => self.places.end(p),
        }
        .ok_or_else(|| {
            match at {
                At::Leading(1..) => return refusal(Code::UnsupportedCapability, PLACES),
                At::Run(_) => {
                    return refusal(
                        Code::UnsupportedCapability,
                        "the RTF paragraph has no run at that place, or its boundary cannot be located",
                    ).with_property_wire(anchor.key());
                },
                _ => {},
            }
            refusal(Code::PathNotFound, "the RTF body paragraph does not exist")
        })?;
        let kind = kind(node).unwrap_or(Kind::Field);
        let count = self.places.count(kind, p, place).ok_or_else(|| {
            refusal(
                Code::UnsupportedCapability,
                "cannot number the objects of this RTF source",
            )
        })?;
        let footnote = node.kind() == Some(K::Footnote);
        let count = if kind == Kind::Note {
            let feet = count
                .checked_sub(1)
                .and_then(|i| self.footnotes.get(i))
                .copied()
                .unwrap_or_default();
            if footnote { feet } else { count - feet }
        } else {
            count
        };
        let (object, is_link) = match kind {
            Kind::Picture => (
                super::picture::create(node.props(), limits.max_staged_bytes())?,
                false,
            ),
            Kind::Comment => (super::comments::create(node.props())?, false),
            Kind::Break => (super::super::breaks::parse(node)?.object(), false),
            Kind::Bookmark => (self.bookmark(node.props())?, false),
            Kind::Field => field::create(node)?,
            Kind::Hyperlink => (
                self.tables
                    .try_stage(|tables| {
                        super::links::create(&self.file, node.props(), tables).map(Some)
                    })?
                    .ok_or_else(|| {
                        refusal(Code::UnsupportedCapability, "could not stage the RTF link")
                    })?,
                true,
            ),
            Kind::Note => (
                self.tables
                    .try_stage(|tables| note::create(&self.file, node, footnote, tables).map(Some))?
                    .ok_or_else(|| {
                        refusal(Code::UnsupportedCapability, "could not stage the RTF note")
                    })?,
                false,
            ),
        };
        self.bytes = self
            .bytes
            .saturating_add(object.encoded_len())
            .saturating_add(size_of::<Staged>());
        bound(
            LimitKind::StagedBytes,
            self.bytes.saturating_add(self.tables.staged_bytes()),
            limits.max_staged_bytes(),
        )?;
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let i = self.items.len();
        let key = match at {
            At::Leading(_) => (place.offset() * 2, !i),
            At::Run(_) | At::End => (place.offset() * 2 + 1, i),
        };
        let under = matches!(kind, Kind::Picture | Kind::Hyperlink | Kind::Break);
        let (axis, name) = match kind {
            Kind::Comment => (Axis::Comment, "comment"),
            Kind::Break => (Axis::Break, "break"),
            Kind::Picture => (Axis::Picture, "picture"),
            Kind::Hyperlink => (Axis::Link, "hyperlink"),
            Kind::Field => (Axis::Field, "field"),
            Kind::Bookmark => (Axis::Bookmark, "bookmark"),
            Kind::Note if footnote => (Axis::Footnote, "footnote"),
            Kind::Note => (Axis::Endnote, "endnote"),
        };
        let parent = if under { p } else { 0 };
        if axis == Axis::Link {
            self.ordinals[Axis::Field as usize].insert(0, key.0);
        } else if is_link {
            // A raw HYPERLINK instruction is addressed as a field here
            // but still precedes a later link in the same paragraph.
            self.ordinals[Axis::Link as usize].insert(p, key.0);
        }
        let rank = self.ordinals[axis as usize]
            .insert(parent, key.0)
            .unwrap_or_else(|| {
                // A caller can revisit an earlier paragraph or anchor.
                self.items
                    .iter()
                    .filter(|item| {
                        item.key < key
                            && (item.axis == axis && item.parent == parent
                                || axis == Axis::Field && item.axis == Axis::Link)
                    })
                    .count()
            });
        let position = count + rank + 1;
        let path = if kind == Kind::Comment {
            format!("/comments/comment[{position}]")
        } else if under {
            format!("/body/p[{}]/{name}[{position}]", p + 1)
        } else {
            format!("/{name}[{position}]")
        };
        let path = Path::parse(&path).map(Path::into_owned);
        let path = path.map_err(|_| refusal(Code::PathNotFound, "no path to the RTF object"))?;
        self.items.push(Staged {
            wire,
            key,
            parent: if is_link { p } else { parent },
            axis: if is_link { Axis::Link } else { axis },
            place,
            object: Some(object),
            anchor: matches!(at, At::Run(_)).then_some(anchor),
        });
        Ok(path)
    }

    pub(super) fn commit(
        self,
        file: &Rtf,
        limits: &SemanticLimits,
        first: Option<usize>,
    ) -> Result<Commit> {
        let mut order: Vec<_> = self.items.iter().map(|item| item.key).collect();
        order.sort_unstable();
        let mut staged = self.items;
        let command = |(at, i): &(usize, usize)| if at % 2 == 1 { *i } else { !i };
        let items = order
            .iter()
            .filter_map(|key| {
                let item = staged.get_mut(command(key))?;
                Some((item.place, item.object.take()?))
            })
            .collect();
        let edit = native_edit(file, limits)?;
        let native = self
            .tables
            .commit(edit, |edit| {
                edit.commit_inline(InlineChange::Insert(&self.places, items))
            })
            .map_err(|e| {
                let (mut error, item) = match e {
                    litchi_rtf::edit::Error::Update { index, source } => (
                        Error::from(*source),
                        Some(order.get(index).map_or(index, command)),
                    ),
                    other => (Error::from(other), (staged.len() == 1).then_some(0)),
                };
                if let Some(i) = item {
                    if error.code() == Code::UnsupportedCapability
                        && let Some(anchor) = staged.get(i).and_then(|s| s.anchor)
                    {
                        error = error.with_property_wire(anchor.key());
                    }
                    if first.is_some()
                        && let Some(item) = staged.get(i)
                    {
                        error = error.with_item(item.wire);
                    }
                }
                error
            })?;
        publish_format(file, native, limits)
    }
}
