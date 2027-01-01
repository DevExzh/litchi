//! Whole inline destinations spliced into the retained main story.

use super::{Bump, Commit, Error, Package, Source, control_name};
use crate::edit::{
    Edit, byte_offsets, compare_source_runs, ensure_changed_publication_allowed,
    producer_paragraphs::opens_destination, run_transport, same_source_runs, splice_body_ranges,
};
use std::borrow::Cow;
use std::ops::Range;

mod bookmark;
mod breaks;
mod comments;
pub use breaks::BreakKind;
pub use comments::CommentPatch;
pub(super) mod field;
mod links;
mod story_text;
pub use story_text::StoryText;
mod picture;
mod places;
pub use places::{InlinePlace, InlinePlaces};

type Splices = Vec<(Range<usize>, Vec<u8>)>;
/// Sets the number of fallback characters that a picture's description
/// relies on.
const SCOPE: &[u8] = br"{\uc1";
const UNSAFE: Error =
    Error::unsupported_source("cannot isolate the RTF inline object in its body paragraph");

/// The refusal without the code that drops one that is not used.
#[cold]
#[inline(never)]
fn refused() -> Error {
    UNSAFE
}

/// The kinds of objects that are counted on their own.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum InlineKind {
    /// A picture of the body text.
    Picture,
    /// A field that is a link.
    Hyperlink,
    /// Any field.
    Field,
    /// The start of a bookmark.
    Bookmark,
    /// A footnote or an endnote.
    Note,
    /// A page, column or line break.
    Break,
    /// A point comment.
    Comment,
}

/// A complete, escaped group to insert into a body paragraph.
#[derive(Debug)]
pub struct InlineObject {
    bytes: Vec<u8>,
    expected: Expected,
}

#[derive(Debug)]
enum Expected {
    Picture(Box<super::picture::PicturePatch>),
    Field {
        code: String,
        text: String,
        format: Option<Box<crate::edit::RunFormatPatch>>,
        result_at: usize,
    },
    Bookmark(String, String),
    Note(bool, String),
    Break(BreakKind),
    Comment(Box<crate::Annotation<'static>>),
}

impl InlineObject {
    const fn new(bytes: Vec<u8>, expected: Expected) -> Self {
        Self { bytes, expected }
    }

    /// The instruction of a field or a link.
    #[must_use]
    pub fn instruction(&self) -> Option<&str> {
        match &self.expected {
            Expected::Field { code, .. } => Some(code),
            _ => None,
        }
    }

    /// Number of encoded source bytes.
    #[must_use]
    pub fn encoded_len(&self) -> usize {
        self.bytes.len()
    }
}

/// An atomic edit using zero-based source indices.
#[derive(Debug)]
#[non_exhaustive]
pub enum InlineChange<'a> {
    /// Objects in source order, each with its place in the edited package.
    /// The places must come from the same source bytes.
    Insert(&'a InlinePlaces, Vec<(InlinePlace, InlineObject)>),
    /// Native picture indices, excluding compatibility copies.
    RemovePictures(&'a [usize]),
    /// Native field indices.
    RemoveFields(&'a [usize]),
    /// Source-ordered object indices across all stories, including their results.
    RemoveObjects(&'a [usize]),
}

/// Paragraph state that decides which story a `\par` belongs to. Each group
/// restores the state of the group around it.
#[derive(Clone, Copy, Default)]
struct Scope {
    destination: bool,
    visibility: crate::model::provenance::visibility::Visibility,
    in_table: bool,
    level: i32,
}

/// Whether the group whose `{` precedes `after` holds no text of the body:
/// another destination, a generated list marker or an equation.
pub(in crate::edit) fn holds_no_text(after: Option<&[u8]>) -> bool {
    let after = after.unwrap_or_default().trim_ascii_start();
    opens_destination(after)
        || [
            br"\listtext".as_slice(),
            br"\pntext",
            br"\mmath",
            br"\moMath",
        ]
        .iter()
        .any(|word| after.starts_with(word))
}

/// The source and its text, if inline objects can be edited in it.
fn source_text(package: &Package) -> Result<(&[u8], Cow<'_, str>), Error> {
    if package.revisions().len() != package.model().text_provenance().detached_revisions.len() {
        return Err(Error::unsupported_source(
            "RTF inline editing requires resolved revisions",
        ));
    }
    source_bytes_and_view(package)
}

pub(super) fn source_bytes_and_view(package: &Package) -> Result<(&[u8], Cow<'_, str>), Error> {
    let bytes = package.source_bytes().ok_or_else(refused)?;
    if crate::compressed::is_compressed_rtf(bytes) {
        return Err(Error::unsupported_source(
            "RTF inline edits require uncompressed source",
        ));
    }
    Ok((
        bytes,
        match run_transport(bytes)? {
            Some(view) => view.into(),
            None => std::str::from_utf8(bytes).map_err(|_| UNSAFE)?.into(),
        },
    ))
}

/// Whether `input` ends in a control word without its delimiter.
fn undelimited(input: &[u8]) -> bool {
    let digits = input
        .iter()
        .rev()
        .take_while(|b| b.is_ascii_digit())
        .count();
    let mut rest = input.get(..input.len() - digits).unwrap_or_default();
    if digits > 0 {
        rest = rest.strip_suffix(b"-").unwrap_or(rest);
    }
    let letters = rest
        .iter()
        .rev()
        .take_while(|b| b.is_ascii_alphabetic())
        .count();
    let rest = rest.get(..rest.len() - letters).unwrap_or_default();
    letters > 0 && rest.iter().rev().take_while(|&&b| b == b'\\').count() % 2 == 1
}

/// The removed groups that leave a space behind: a control word that a group
/// delimited would run into the text that follows. `removed` is in source order.
pub(in crate::edit) fn delimiters(input: &[u8], removed: &[Range<usize>]) -> Vec<usize> {
    let mut spaces = Vec::new();
    let mut run = 0;
    for (i, range) in removed.iter().enumerate() {
        // Adjacent groups go as one, and the first one leaves the space.
        if removed
            .get(i + 1)
            .is_some_and(|next| next.start == range.end)
        {
            continue;
        }
        let first = std::mem::replace(&mut run, i + 1);
        let start = removed.get(first).map_or(0, |range| range.start);
        if input
            .get(range.end)
            .is_some_and(|b| b.is_ascii_alphanumeric() || matches!(b, b' ' | b'-'))
            && undelimited(input.get(..start).unwrap_or_default())
        {
            spaces.push(first);
        }
    }
    spaces
}

impl Edit {
    /// Publish whole inline groups without reserializing any neighboring content.
    ///
    /// # Errors
    /// Refuses protected sources, ambiguous anchors, overlapping groups,
    /// conflicting operations, limit violations and failed readback.
    /// In a revised document only picture or object removal is supported here.
    /// Refuses places of another source, and a new bookmark whose name is in
    /// use in the package or occurs twice in the change.
    pub fn commit_inline(mut self, mut change: InlineChange<'_>) -> Result<Commit, Error> {
        if self.framed() {
            match change {
                InlineChange::RemovePictures(indices) => {
                    return self.edit_frame(&mut |edit| {
                        edit.commit_inline(InlineChange::RemovePictures(indices))
                    });
                },
                InlineChange::RemoveObjects(indices) => {
                    return self.edit_frame(&mut |edit| {
                        edit.commit_inline(InlineChange::RemoveObjects(indices))
                    });
                },
                _ => {},
            }
        }
        if !self.operations.is_empty() || !self.marks.is_empty() {
            return Err(Error::PatchConflict);
        }
        let count = match &change {
            InlineChange::Insert(_, items) => items.len(),
            InlineChange::RemoveObjects(indices)
            | InlineChange::RemovePictures(indices)
            | InlineChange::RemoveFields(indices) => indices.len(),
        };
        self.ensure_operation_room_for(count)?;
        let package = self.source.clone();
        if count == 0 {
            return Ok(Commit::new(self.source, package, 0, Vec::new()));
        }
        ensure_changed_publication_allowed(&package)?;
        // A picture or object's parser token identifies its entire group even among
        // revisions. Only this removal needs no editable character position.
        let (bytes, view) = if matches!(
            change,
            InlineChange::RemovePictures(_) | InlineChange::RemoveObjects(_)
        ) {
            source_bytes_and_view(&package)?
        } else {
            source_text(&package)?
        };
        let input = view.as_ref();
        let mut edits = Vec::with_capacity(count);
        let mut removed = Vec::new();
        if let InlineChange::Insert(places, items) = &mut change {
            let note = items
                .iter()
                .any(|(_, object)| matches!(object.expected, Expected::Note(..)));
            let Some((grown, switch)) = places.header_offsets(bytes, note) else {
                return Err(Error::unsupported_source(
                    "the places for RTF objects come from another document",
                ));
            };
            // Without this switch, Word reads footnotes as endnotes.
            if let Some(at) = switch {
                let switch = super::story::delimiter(input.as_bytes(), at, r"\ftnbj");
                edits.push((at..at, switch));
            }
            bookmark::admit(places, items)?;
            picture::unwrap_neighbors(&package, items);
            for (ordinal, (place, object)) in items.iter_mut().enumerate() {
                if places.hidden_at(place.at) {
                    object.show_link_label();
                }
                self.charge_replacement(object.encoded_len())
                    .map_err(|e| e.at_update(ordinal))?;
                let at = place.at + grown;
                edits.push((at..at, std::mem::take(&mut object.bytes)));
            }
        } else {
            let arena = Bump::new();
            let source = || Source::new(&package, input, &arena);
            match change {
                InlineChange::RemovePictures(indices) => {
                    picture::remove(&source()?, &package, indices, &mut edits)?
                },
                InlineChange::RemoveFields(indices) => {
                    removed = field::remove(&source()?, &package, indices, &mut edits)?
                },
                InlineChange::RemoveObjects(indices) => {
                    let objects = &package.raw().text_provenance().objects;
                    for &i in indices {
                        // The older copy of a text box follows all objects
                        // of the newer one. Keep the cuts in source order.
                        let object = objects.get(i).ok_or_else(refused)?;
                        for range in [Some(&object.range), object.copy.as_ref()]
                            .into_iter()
                            .flatten()
                        {
                            let at = edits.partition_point(|(r, _)| r.start < range.start);
                            edits.insert(at, (range.clone(), Vec::new()));
                        }
                    }
                },
                InlineChange::Insert(..) => {},
            }
            let ranges: Vec<_> = edits.iter().map(|(range, _)| range.clone()).collect();
            for i in delimiters(input.as_bytes(), &ranges) {
                if let Some((_, bytes)) = edits.get_mut(i).filter(|(_, bytes)| bytes.is_empty()) {
                    bytes.push(b' ');
                }
            }
        }
        if matches!(view, Cow::Owned(_)) {
            byte_offsets(
                input,
                &mut edits
                    .iter_mut()
                    .flat_map(|(r, _)| [&mut r.start, &mut r.end]),
            )?;
        }
        let output = splice_body_ranges(bytes, &edits, package.limits())?;
        let next = Package::from_bytes_with_options(&output, package.options())?;
        let text_matches = match &change {
            InlineChange::Insert(_, items) => breaks::same_text(package.text(), next.text(), items),
            _ => next.text() == package.text(),
        };
        if !text_matches
            || next.paragraph_count() != package.paragraph_count()
            || next.tables().len() != package.tables().len()
        {
            return Err(refused());
        }
        let compared = match &change {
            InlineChange::Insert(_, items) => bookmark::compare_runs(&package, &next, items),
            _ => compare_source_runs(&package, &next),
        };
        if let Err(run) = compared {
            if let InlineChange::Insert(places, items) = &change
                && let Some(at) = places.run_offset(run)
                && let Some(index) = items.iter().position(|(place, _)| place.at == at)
            {
                return Err(UNSAFE.at_update(index));
            }
            return Err(refused());
        }
        match change {
            InlineChange::Insert(places, items) => verify(&package, &next, places, &items)?,
            InlineChange::RemovePictures(indices) => {
                crate::edit::run_fields::verify_revisions(&package, &next)?;
                if picture::count(&next) + indices.len() != picture::count(&package) {
                    return Err(refused());
                }
            },
            InlineChange::RemoveObjects(_) => {
                crate::edit::run_fields::verify_revisions(&package, &next)?;
                if next.ole_count()? + count != package.ole_count()? {
                    return Err(refused());
                }
            },
            InlineChange::RemoveFields(_) => field::verify_removal(&package, &next, &removed)?,
        }
        Ok(Commit::new(self.source, next, count, Vec::new()))
    }
}

/// The native index and the text position of every picture, field, bookmark
/// and note of the body and its cells.
fn positions(package: &Package) -> [Vec<(usize, usize)>; 5] {
    let fields = package.fields().iter().enumerate();
    let marks = package.model().bookmarks().bookmarks().iter().enumerate();
    [
        package.inline_pictures_from(0, 0).collect(),
        fields
            .filter(|(_, f)| {
                matches!(
                    f.owner,
                    crate::FieldOwner::Body | crate::FieldOwner::TableCell(_)
                )
            })
            .map(|(i, f)| (i, f.position))
            .collect(),
        marks.map(|(i, mark)| (i, mark.position)).collect(),
        package
            .notes()
            .iter()
            .enumerate()
            .map(|(i, note)| (i, note.position))
            .collect(),
        package
            .annotations()
            .iter()
            .enumerate()
            .map(|(i, a)| (i, a.range_end))
            .collect(),
    ]
}

fn verify(
    old: &Package,
    new: &Package,
    places: &InlinePlaces,
    items: &[(InlinePlace, InlineObject)],
) -> Result<(), Error> {
    let after = positions(new);
    let mut added = [0; 5];
    let mut shift = 0;
    let mut breaks = None;
    let mut count = 0;
    for (i, (place, object)) in items.iter().enumerate() {
        let (list, kind) = match object.expected {
            Expected::Picture(_) => (0, InlineKind::Picture),
            Expected::Field { .. } => (1, InlineKind::Field),
            Expected::Bookmark(..) => (2, InlineKind::Bookmark),
            Expected::Note(..) => (3, InlineKind::Note),
            Expected::Comment(_) => (4, InlineKind::Comment),
            Expected::Break(kind) => {
                let all = breaks.get_or_insert_with(|| BreakKind::in_body(new));
                let actual = places
                    .preceding(InlineKind::Break, *place)
                    .and_then(|n| all.get(n + count));
                if actual != Some(&(place.position + shift, kind)) {
                    return Err(UNSAFE.at_update(i));
                }
                shift += object.expected.inserted().len();
                count += 1;
                continue;
            },
        };
        let earlier = added.get_mut(list).ok_or_else(refused)?;
        let valid = places
            .preceding(kind, *place)
            .and_then(|kept| after.get(list)?.get(kept + *earlier))
            .is_some_and(|(index, position)| {
                *position == place.position + shift && object.expected.matches(new, *index)
            });
        *earlier += 1;
        shift += object.expected.inserted().len();
        if !valid {
            return Err(UNSAFE.at_update(i));
        }
    }
    for ((before, added), after) in positions(old).iter().zip(added).zip(&after) {
        if before.len() + added != after.len() {
            return Err(refused());
        }
    }
    Ok(())
}

impl Expected {
    fn inserted(&self) -> &str {
        match self {
            Self::Bookmark(_, text) => text,
            Self::Break(BreakKind::Line) => "\n",
            _ => "",
        }
    }

    fn matches(&self, package: &Package, index: usize) -> bool {
        match self {
            Self::Picture(patch) => package.pictures().get(index).is_some_and(|pic| {
                Some(pic.data()) == patch.data.as_deref()
                    && pic.alt_text().unwrap_or_default()
                        == patch.alt.as_deref().unwrap_or_default()
                    && pic.display_twips() == patch.extent
            }),
            Self::Field {
                code, text, format, ..
            } => package.fields().get(index).is_some_and(|f| {
                f.instruction == *code
                    && f.result == *text
                    && format.as_ref().is_none_or(|p| {
                        package
                            .hyperlink_formats(index)
                            .next()
                            .is_some_and(|f| !p.changes(f))
                    })
            }),
            Self::Bookmark(name, text) => package
                .model()
                .bookmarks()
                .bookmarks()
                .get(index)
                .is_some_and(|mark| mark.content == *text && mark.name == *name),
            Self::Comment(c) => package.annotations().get(index).is_some_and(|a| {
                a.text == c.text
                    && a.author == c.author
                    && a.initials == c.initials
                    && a.date == c.date
                    && a.position == a.range_end
            }),
            Self::Break(_) => false,
            Self::Note(footnote, text) => package
                .notes()
                .get(index)
                .is_some_and(|note| note.is_footnote == *footnote && note.content == *text),
        }
    }
}
