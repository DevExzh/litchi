//! Consecutive inserts, in any order of their places, share one source index
//! and one checked publication.

use super::{
    Commit, NewNode, Node, Path, PathArg, Placement, Rtf, SemanticLimits, bound, coalesce,
    native_edit, publish_format,
    update::{self, unsupported},
};
use crate::{Code, ElementKind as K, Error, Props, Result, transaction::LimitKind};
use litchi_core::FileFormat;
use litchi_rtf::edit::{InlineChange, InlineKind as Kind, InlineObject, InlinePlace, InlinePlaces};
use std::borrow::Cow;
use std::collections::HashSet;

mod field;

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
        Some(K::Bookmark) => Some(Kind::Bookmark),
        Some(K::Field) => Some(Kind::Field),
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

/// A place in the body: a paragraph, and the number of its links and pictures
/// that stay before the object. Without a number, the object goes to the end.
pub(super) type Place = (usize, Option<usize>);

/// The number of a [`Place`], if the placement can be served at all.
fn index(node: &NewNode<'_>) -> Option<Option<usize>> {
    match node.placement() {
        None | Some(Placement::End) => Some(None),
        Some(Placement::Start) => Some(Some(0)),
        Some(Placement::Position(position)) => Some(Some(position.get())),
        _ => None,
    }
}

/// The place of an object that can share an edit with others.
pub(super) fn target(parent: &PathArg<'_>, node: &NewNode<'_>) -> Option<Place> {
    if accepts(node)
        && !parent.raw
        && let Some(index @ (None | Some(0))) = index(node)
        && let Some(coalesce::Target::Paragraph(p)) = coalesce::direct_target(parent.path())
    {
        return Some((p.get(), index));
    }
    None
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
    let p = parent
        .body_paragraph()
        .and(parent.paragraph_position())
        .filter(|_| parent.element_kind() == super::super::Kind::Paragraph)
        .ok_or_else(|| {
            refusal(
                Code::UnsupportedCapability,
                "RTF pictures, links, fields and bookmarks go under a paragraph of the body",
            )
        })?;
    let index = index(node).ok_or_else(|| refusal(Code::UnsupportedCapability, PLACES))?;
    let mut batch = Objects::new(file)?;
    let path = batch.push((p.get(), index), node, limits)?;
    Ok((batch.commit(file, limits, None)?, path))
}

const PLACES: &str = "place an RTF object at the start or the end of its paragraph, or by its index among the links and pictures before the text";

/// How many pictures, links, fields and bookmarks are staged.
type Count = [usize; 4];

/// The staged objects by paragraph, for counts in logarithmic time: entry `i`
/// covers the paragraphs whose number has the same leading bits.
struct Staged(Vec<Count>);

impl Staged {
    /// The objects of one kind in the first `end` paragraphs.
    fn before(&self, mut end: usize, kind: Kind) -> usize {
        let mut sum = 0;
        while end > 0 {
            sum += self.0[end - 1][kind as usize];
            end &= end - 1;
        }
        sum
    }

    fn add(&mut self, at: usize, kind: Kind) {
        let mut i = at + 1;
        while let Some(entry) = self.0.get_mut(i - 1) {
            entry[kind as usize] += 1;
            i += i & i.wrapping_neg();
        }
    }
}

pub(super) struct Objects {
    places: InlinePlaces,
    added: Staged,
    names: HashSet<String>,
    bytes: usize,
    /// Each object with the key that sorts it into source order.
    items: Vec<((usize, usize), InlinePlace, InlineObject)>,
}

impl Objects {
    pub(super) fn new(file: &Rtf) -> Result<Self> {
        let places = InlinePlaces::new(&file.0.package)?;
        let marks = file.0.package.raw().bookmarks().bookmarks();
        let names = marks.iter().map(|mark| mark.name.to_string()).collect();
        Ok(Self {
            added: Staged(vec![[0; 4]; places.paragraphs()]),
            places,
            names,
            bytes: 0,
            items: Vec::new(),
        })
    }

    fn bookmark(&mut self, props: &Props<'_>) -> Result<InlineObject> {
        let mut name = None;
        for (key, value) in props.iter() {
            let key = key.as_str();
            if !key.eq_ignore_ascii_case("name") || name.is_some() {
                return Err(unsupported(key, "an RTF bookmark accepts one name"));
            }
            name = Some((key, value.as_text().unwrap_or_default()));
        }
        let (key, name) = name.ok_or_else(|| {
            refuse(
                Code::MissingProperty,
                "name",
                "a bookmark needs its name".into(),
            )
        })?;
        let object = InlineObject::bookmark(name.to_owned()).map_err(|_| {
            refuse(
                Code::InvalidValue,
                key,
                "a bookmark name has 1 to 255 characters without braces, backslashes and controls"
                    .into(),
            )
        })?;
        if !self.names.insert(name.to_owned()) {
            return Err(refuse(
                Code::DuplicateName,
                key,
                "a bookmark with this name exists".into(),
            ));
        }
        Ok(object)
    }

    pub(super) fn push(
        &mut self,
        (p, index): Place,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<Path<'static>> {
        let place = match index {
            Some(index) => self.places.leading(p, index),
            None => self.places.end(p),
        }
        .ok_or_else(|| {
            if index.unwrap_or_default() > 0 {
                return refusal(Code::UnsupportedCapability, PLACES);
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
        let (object, is_link) = match kind {
            Kind::Picture => (
                super::picture::create(node.props(), limits.max_staged_bytes())?,
                false,
            ),
            Kind::Bookmark => (self.bookmark(node.props())?, false),
            Kind::Field | Kind::Hyperlink => field::create(node)?,
        };
        let item = size_of::<((usize, usize), InlinePlace, InlineObject)>();
        self.bytes = self
            .bytes
            .saturating_add(object.encoded_len())
            .saturating_add(item);
        bound(
            LimitKind::StagedBytes,
            self.bytes,
            limits.max_staged_bytes(),
        )?;
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        // An object at the start precedes what others have put there.
        let end = index.is_none();
        let mut position = count + self.added.before(p + usize::from(end), kind);
        let under = matches!(kind, Kind::Picture | Kind::Hyperlink);
        if under {
            position -= self.added.before(p, kind);
        }
        let name = match kind {
            Kind::Picture => "picture",
            Kind::Hyperlink => "hyperlink",
            Kind::Field => "field",
            Kind::Bookmark => "bookmark",
        };
        let position = position + 1;
        let path = if under {
            format!("/body/p[{}]/{name}[{position}]", p + 1)
        } else {
            format!("/{name}[{position}]")
        };
        let path = Path::parse(&path).map(Path::into_owned);
        let path = path.map_err(|_| refusal(Code::PathNotFound, "no path to the RTF object"))?;
        if kind == Kind::Hyperlink {
            self.added.add(p, Kind::Field);
        } else {
            self.added.add(p, kind);
        }
        if is_link {
            self.added.add(p, Kind::Hyperlink);
        }
        let i = self.items.len();
        let key = if end { (p * 2 + 1, i) } else { (p * 2, !i) };
        self.items.push((key, place, object));
        Ok(path)
    }

    pub(super) fn commit(
        self,
        file: &Rtf,
        limits: &SemanticLimits,
        first: Option<usize>,
    ) -> Result<Commit> {
        let mut order: Vec<_> = self.items.iter().map(|(key, ..)| *key).collect();
        order.sort_unstable();
        let mut items: Vec<_> = self.items.into_iter().map(Some).collect();
        let command = |(p, i): &(usize, usize)| if p % 2 == 0 { !i } else { *i };
        let items = order
            .iter()
            .filter_map(|key| items.get_mut(command(key))?.take())
            .map(|(_, place, object)| (place, object))
            .collect();
        let native = native_edit(file, limits)?
            .commit_inline(InlineChange::Insert(&self.places, items))
            .map_err(|e| {
                if let litchi_rtf::edit::Error::Update { index, source } = e {
                    let error = Error::from(*source);
                    if let Some(start) = first {
                        let item = order.get(index).map_or(index, command);
                        return error.with_item(start + item);
                    }
                    return error;
                }
                Error::from(e)
            })?;
        publish_format(file, native, limits)
    }
}
