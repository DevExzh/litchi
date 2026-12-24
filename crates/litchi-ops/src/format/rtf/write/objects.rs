//! Consecutive inserts share one source index and one checked publication.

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

pub(super) struct Objects {
    /// The counts at the start and at the end of every paragraph.
    counts: Vec<[Count; 2]>,
    /// The objects added to the paragraph of the last item, and to the file.
    added: Count,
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
        let mut pictures = package.inline_pictures_from(0, 0).peekable();
        let mut fields = all
            .iter()
            .filter(|f| f.owner == litchi_rtf::FieldOwner::Body)
            .peekable();
        let mut marks = package.raw().bookmarks().bookmarks().iter().peekable();
        let mut total = [0; 2];
        let mut counts = Vec::with_capacity(package.paragraph_count());
        for (p, paragraph) in package.body().paragraphs().enumerate() {
            let range = paragraph.text_range();
            let mut count = [0; 4];
            let mut at = [range.start, range.end].map(|end| {
                while let Some((_, at)) = pictures.next_if(|(_, at)| *at <= end) {
                    count[0] += usize::from(at >= range.start);
                }
                while let Some(field) = fields.next_if(|field| field.position <= end) {
                    total[0] += 1;
                    count[1] += usize::from(
                        field.position >= range.start
                            && field.field_type == litchi_rtf::field::FieldType::Hyperlink,
                    );
                }
                while marks.next_if(|mark| mark.position <= end).is_some() {
                    total[1] += 1;
                }
                count[2] = total[0];
                count[3] = total[1];
                count
            });
            if let Some(ordinals) = &ordinals {
                let [start, end] = ordinals.get(p).copied().unwrap_or_default();
                at[0][2] = start;
                at[1][2] = end;
            }
            counts.push(at);
        }
        Ok(Self {
            counts,
            added: [0; 4],
            names: None,
            bytes: 0,
            items: Vec::new(),
        })
    }

    /// Whether an object at `place` follows all the staged ones.
    pub(super) fn ordered(&self, place: Place) -> bool {
        self.items.last().is_none_or(|(last, _)| *last <= place)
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
        let (key, name) = name.ok_or_else(|| {
            Error::new(Code::MissingProperty, "a bookmark needs its name")
                .with_property_wire("name")
                .with_format(FileFormat::Rtf)
        })?;
        let object = InlineObject::bookmark(name.to_owned()).map_err(|_| {
            Error::new(
                Code::InvalidValue,
                "a bookmark name has 1 to 255 characters without braces, backslashes and controls",
            )
            .with_property_wire(key.to_owned())
            .with_format(FileFormat::Rtf)
        })?;
        let names = self.names.get_or_insert_with(|| {
            let marks = file.0.package.raw().bookmarks().bookmarks();
            marks.iter().map(|mark| mark.name.to_string()).collect()
        });
        if names.contains(name) {
            return Err(
                Error::new(Code::DuplicateName, "a bookmark with this name exists")
                    .with_property_wire(key.to_owned())
                    .with_format(FileFormat::Rtf),
            );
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
        let count = self
            .counts
            .get(p)
            .map(|counts| counts[usize::from(end)])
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
        if self.items.last().is_some_and(|((last, _), _)| *last != p) {
            self.added[0] = 0;
            self.added[1] = 0;
        }
        let axis = kind as usize;
        let step = |name: &'static str| {
            let i = count[axis] + self.added[axis];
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
        self.added[0] += usize::from(kind == Kind::Picture);
        self.added[1] += usize::from(is_link);
        self.added[2] += usize::from(matches!(kind, Kind::Field | Kind::Hyperlink));
        self.added[3] += usize::from(kind == Kind::Bookmark);
        if let (Some(names), Some(name)) = (&mut self.names, name) {
            names.insert(name);
        }
        let object = if end { object } else { object.at_start() };
        self.items.push((place, object));
        Ok(path)
    }

    pub(super) fn commit(
        self,
        file: &Rtf,
        limits: &SemanticLimits,
        first: Option<usize>,
    ) -> Result<Commit> {
        let items = self.items.into_iter().map(|((p, _), o)| (p, o)).collect();
        let native = native_edit(file, limits)?
            .commit_inline(InlineChange::Insert(items))
            .map_err(|e| {
                if let litchi_rtf::edit::Error::Update { index, source } = e {
                    let error = Error::from(*source);
                    if let Some(start) = first {
                        return error.with_item(start + index);
                    }
                    return error;
                }
                Error::from(e)
            })?;
        publish_format(file, native, limits)
    }
}
