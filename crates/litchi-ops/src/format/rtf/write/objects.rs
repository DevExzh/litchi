//! Consecutive inserts, in any order of their places, share one source index
//! and one checked publication.

use super::{
    Commit, NewNode, Node, Path, PathArg, Placement, Position, Predicate, Rtf, SemanticLimits,
    Step, bound, coalesce, native_edit, publish_format,
    update::{self, unsupported},
};
use crate::{Code, ElementKind as K, Error, Props, Result, transaction::LimitKind};
use litchi_core::FileFormat;
use litchi_rtf::edit::{InlineChange, InlineObject};
use std::collections::HashSet;

mod field;

/// An error that names the key as it was typed.
#[cold]
#[inline(never)]
fn refuse(code: Code, key: &str, message: &'static str) -> Error {
    Error::new(code, message)
        .with_property_wire(key.to_owned())
        .with_format(FileFormat::Rtf)
}

/// The kinds that keep a position of their own under a paragraph or the file.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Kind {
    Picture,
    Hyperlink,
    Field,
    Bookmark,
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

/// Whether the object goes before the paragraph's text, if the placement can
/// be served at all.
fn at_start(node: &NewNode<'_>) -> Option<bool> {
    match node.placement() {
        None | Some(Placement::End) => Some(false),
        Some(Placement::Start) => Some(true),
        Some(Placement::Position(position)) if position.get() == 0 => Some(true),
        _ => None,
    }
}

/// A place in the body: a paragraph, and its start or its end.
pub(super) type Place = (usize, bool);

pub(super) fn target(parent: &PathArg<'_>, node: &NewNode<'_>) -> Option<Place> {
    if accepts(node)
        && !parent.raw
        && let Some(start) = at_start(node)
        && let Some(coalesce::Target::Paragraph(p)) = coalesce::direct_target(parent.path())
    {
        return Some((p.get(), !start));
    }
    None
}

pub(super) fn add(
    file: &Rtf,
    parent: Node<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let refusal =
        |message| Error::new(Code::UnsupportedCapability, message).with_format(FileFormat::Rtf);
    let p = parent
        .body_paragraph()
        .and(parent.paragraph_position())
        .filter(|_| parent.element_kind() == super::super::Kind::Paragraph)
        .ok_or_else(|| {
            refusal("RTF pictures, links, fields and bookmarks go under a paragraph of the body")
        })?;
    let start = at_start(node)
        .ok_or_else(|| refusal("place an RTF object at the start or the end of its paragraph"))?;
    let mut batch = Objects::new(file)?;
    let path = batch.push(file, (p.get(), !start), node, limits)?;
    Ok((batch.commit(file, limits, None)?, path))
}

/// How many objects precede a place: pictures and links of the paragraph,
/// fields and bookmarks of the document.
type Count = [usize; 4];

/// The staged objects by place, for counts in logarithmic time: entry `i`
/// covers the places whose number has the same leading bits.
struct Staged(Vec<Count>);

impl Staged {
    /// The objects at the first `end` places, two for each paragraph.
    fn before(&self, mut end: usize) -> Count {
        let mut sum = [0; 4];
        while end > 0 {
            for (sum, n) in sum.iter_mut().zip(self.0[end - 1]) {
                *sum += n;
            }
            end &= end - 1;
        }
        sum
    }

    fn add(&mut self, at: usize, count: Count) {
        let mut i = at + 1;
        while let Some(entry) = self.0.get_mut(i - 1) {
            for (sum, n) in entry.iter_mut().zip(count) {
                *sum += n;
            }
            i += i & i.wrapping_neg();
        }
    }
}

pub(super) struct Objects {
    /// The counts at the start and at the end of every paragraph, and
    /// whether both are the same place.
    counts: Vec<([Count; 2], bool)>,
    added: Staged,
    names: Option<HashSet<String>>,
    bytes: usize,
    items: Vec<(Place, InlineObject)>,
}

impl Objects {
    pub(super) fn new(file: &Rtf) -> Result<Self> {
        let package = &file.0.package;
        let all = package.fields();
        // The text position of a field in a table cell counts from the cell.
        let ordinals = if all
            .iter()
            .any(|f| matches!(f.owner, litchi_rtf::FieldOwner::TableCell(_)))
        {
            Some(litchi_rtf::edit::main_story_field_counts(package)?)
        } else {
            None
        };
        let of_kind = |link: bool| {
            let body = all
                .iter()
                .filter(|f| f.owner == litchi_rtf::FieldOwner::Body);
            body.filter(|f| !link || f.field_type == litchi_rtf::field::FieldType::Hyperlink)
                .map(|f| f.position)
                .collect()
        };
        let marks = package.raw().bookmarks().bookmarks().iter();
        let mut positions: [Vec<usize>; 4] = [
            package
                .inline_pictures_from(0, 0)
                .map(|(_, at)| at)
                .collect(),
            of_kind(true),
            of_kind(false),
            marks.map(|mark| mark.position).collect(),
        ];
        for list in &mut positions {
            list.sort_unstable();
        }
        let before =
            |end| -> Count { [0, 1, 2, 3].map(|i| positions[i].partition_point(|at| *at < end)) };
        let mut counts = Vec::with_capacity(package.paragraph_count());
        for (p, paragraph) in package.body().paragraphs().enumerate() {
            let range = paragraph.text_range();
            // Pictures and links count from their paragraph.
            let [pictures, links, ..] = before(range.start);
            let mut at = [range.start, range.end].map(|end| {
                let mut count = before(end + 1);
                count[0] -= pictures;
                count[1] -= links;
                count
            });
            if let Some(ordinals) = &ordinals {
                let [start, end] = ordinals.get(p).copied().unwrap_or_default();
                at[0][2] = start;
                at[1][2] = end;
            }
            counts.push((at, range.is_empty()));
        }
        Ok(Self {
            added: Staged(vec![[0; 4]; counts.len() * 2]),
            counts,
            names: None,
            bytes: 0,
            items: Vec::new(),
        })
    }

    fn bookmark(&mut self, file: &Rtf, props: &Props<'_>) -> Result<(InlineObject, String)> {
        let mut name = None;
        for (key, value) in props.iter() {
            let key = key.as_str();
            if !key.eq_ignore_ascii_case("name") || name.is_some() {
                return Err(unsupported(key, "an RTF bookmark accepts one name"));
            }
            name = Some((key, value.as_text().unwrap_or_default()));
        }
        let (key, name) =
            name.ok_or_else(|| refuse(Code::MissingProperty, "name", "a bookmark needs its name"))?;
        let object = InlineObject::bookmark(name.to_owned()).map_err(|_| {
            refuse(
                Code::InvalidValue,
                key,
                "a bookmark name has 1 to 255 characters without braces, backslashes and controls",
            )
        })?;
        let names = self.names.get_or_insert_with(|| {
            let marks = file.0.package.raw().bookmarks().bookmarks();
            marks.iter().map(|mark| mark.name.to_string()).collect()
        });
        if names.contains(name) {
            return Err(refuse(
                Code::DuplicateName,
                key,
                "a bookmark with this name exists",
            ));
        }
        Ok((object, name.to_owned()))
    }

    pub(super) fn push(
        &mut self,
        file: &Rtf,
        place: Place,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<Path<'static>> {
        let (p, end) = place;
        let (count, empty) = self
            .counts
            .get(p)
            .map(|(counts, empty)| (counts[usize::from(end)], *empty))
            .ok_or_else(|| {
                Error::new(Code::PathNotFound, "the RTF body paragraph does not exist")
                    .with_format(FileFormat::Rtf)
            })?;
        let kind = kind(node).unwrap_or(Kind::Field);
        let mut name = None;
        let (object, is_link) = match kind {
            Kind::Picture => (
                super::picture::create(node.props(), limits.max_staged_bytes())?,
                false,
            ),
            Kind::Bookmark => {
                let (object, text) = self.bookmark(file, node.props())?;
                name = Some(text);
                (object, false)
            },
            Kind::Field | Kind::Hyperlink => field::create(node)?,
        };
        let bytes = self
            .bytes
            .saturating_add(object.encoded_len())
            .saturating_add(size_of::<(Place, InlineObject)>());
        bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        self.bytes = bytes;
        // An empty paragraph ends where it starts.
        let end = end || empty;
        let at = p * 2 + usize::from(end);
        let axis = kind as usize;
        let staged = self.added.before(at + 1)[axis];
        // Pictures and links count from their paragraph.
        let earlier = if axis < 2 {
            self.added.before(p * 2)[axis]
        } else {
            0
        };
        let step = |name: &'static str| {
            let i = count[axis] + staged - earlier;
            Step::new(name).with(Predicate::Index(Position::new(i)))
        };
        let under = |step| {
            Path::from_steps([
                Step::new("body"),
                Step::new("p").with(Predicate::Index(Position::new(p))),
                step,
            ])
        };
        let path = match kind {
            Kind::Picture => under(step("picture")),
            Kind::Hyperlink => under(step("hyperlink")),
            Kind::Field => Path::from_steps([step("field")]),
            Kind::Bookmark => Path::from_steps([step("bookmark")]),
        };
        let is_field = matches!(kind, Kind::Field | Kind::Hyperlink);
        self.added.add(
            at,
            [
                kind == Kind::Picture,
                is_link,
                is_field,
                kind == Kind::Bookmark,
            ]
            .map(usize::from),
        );
        if let (Some(names), Some(name)) = (&mut self.names, name) {
            names.insert(name);
        }
        let object = if end { object } else { object.at_start() };
        self.items.push(((p, end), object));
        Ok(path)
    }

    pub(super) fn commit(
        self,
        file: &Rtf,
        limits: &SemanticLimits,
        first: Option<usize>,
    ) -> Result<Commit> {
        let mut order: Vec<_> = self
            .items
            .iter()
            .enumerate()
            .map(|(i, ((p, end), _))| (p * 2 + usize::from(*end), i))
            .collect();
        order.sort_unstable();
        let mut items: Vec<_> = self.items.into_iter().map(Some).collect();
        let items = order
            .iter()
            .filter_map(|&(_, i)| items.get_mut(i)?.take())
            .map(|((p, _), object)| (p, object))
            .collect();
        let native = native_edit(file, limits)?
            .commit_inline(InlineChange::Insert(items))
            .map_err(|e| {
                if let litchi_rtf::edit::Error::Update { index, source } = e {
                    let error = Error::from(*source);
                    if let Some(start) = first {
                        let item = order.get(index).map_or(index, |(_, i)| *i);
                        return error.with_item(start + item);
                    }
                    return error;
                }
                Error::from(e)
            })?;
        publish_format(file, native, limits)
    }
}
