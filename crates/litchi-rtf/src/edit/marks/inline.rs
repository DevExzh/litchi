//! Whole inline destinations spliced into the retained main story.

use super::{Bump, Commit, Error, Package, Source, Token};
use crate::edit::{
    Edit, byte_offsets, ensure_changed_publication_allowed, producer_paragraphs::opens_destination,
    run_transport, same_source_runs, splice_body_ranges,
};
use crate::lexer::ControlWord;
use crate::parser::control_symbol_text;
use std::ops::Range;

mod bookmark;
mod field;
pub use field::main_story_field_counts;
mod picture;

type Splices = Vec<(Range<usize>, Vec<u8>)>;
const UNSAFE: Error =
    Error::unsupported_source("cannot isolate the RTF inline object in its body paragraph");

/// A complete, escaped group to insert into a body paragraph.
#[derive(Debug)]
pub struct InlineObject {
    bytes: Vec<u8>,
    expected: Expected,
    at_start: bool,
}

#[derive(Debug)]
enum Expected {
    Picture(super::picture::PicturePatch),
    Field(String, String),
    Bookmark(String),
}

impl InlineObject {
    const fn new(bytes: Vec<u8>, expected: Expected) -> Self {
        Self {
            bytes,
            expected,
            at_start: false,
        }
    }

    /// Insert before the paragraph's first character, not after its last one.
    #[must_use]
    pub const fn at_start(mut self) -> Self {
        self.at_start = true;
        self
    }

    /// The instruction of a field or a link.
    #[must_use]
    pub fn instruction(&self) -> Option<&str> {
        match &self.expected {
            Expected::Field(code, _) => Some(code),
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
    /// Objects in source order, each paired with its paragraph index.
    Insert(Vec<(usize, InlineObject)>),
    /// Native picture indices, excluding compatibility copies.
    RemovePictures(&'a [usize]),
    /// Native field indices.
    RemoveFields(&'a [usize]),
}

/// Paragraph state that decides which story a `\par` belongs to. Each group
/// restores the state of the group around it.
#[derive(Clone, Copy, Default)]
struct Scope {
    destination: bool,
    in_table: bool,
    level: i32,
}

/// Whether the group whose `{` precedes `after` holds no text of the body:
/// another destination, a generated list marker or an equation.
fn holds_no_text(after: Option<&[u8]>) -> bool {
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

/// The source offsets of the first character and the terminator of every body
/// paragraph. An empty paragraph starts at its terminator.
fn anchors(source: &Source<'_>, package: &Package) -> Result<Vec<Range<usize>>, Error> {
    let mut anchors = Vec::with_capacity(package.paragraph_count());
    let mut scopes = Vec::new();
    let mut scope = Scope::default();
    let mut start = None;
    let mut root = None;
    // The paragraph mark that closes a table is no paragraph of the body.
    let mut separators = package
        .model()
        .text_provenance()
        .table_starts
        .iter()
        .filter_map(|table| table.separator)
        .peekable();
    for (i, (token, span)) in source.tokens.iter().zip(&source.spans).enumerate() {
        let structural = separators.next_if_eq(&i).is_some();
        match token {
            Token::OpenBrace => {
                scopes.push(scope);
                scope.destination |= holds_no_text(source.bytes().get(span.end..));
            },
            Token::CloseBrace => {
                scope = scopes.pop().ok_or(UNSAFE)?;
                if scopes.is_empty() {
                    root = Some(span.start);
                    break;
                }
            },
            Token::Control(ControlWord::Pard) => {
                scope.in_table = false;
                scope.level = 0;
            },
            Token::Control(ControlWord::InTable) => scope.in_table = true,
            Token::Control(ControlWord::TableNestingLevel(level)) => {
                scope.level = level.unwrap_or(1)
            },
            _ if scope.destination || scope.in_table || scope.level >= 2 || structural => {},
            Token::Control(ControlWord::Par) => {
                anchors.push(start.take().unwrap_or(span.start)..span.start)
            },
            // A line break of the source is no character.
            Token::Text(text) if text.bytes().any(|b| !matches!(b, b'\r' | b'\n')) => {
                _ = start.get_or_insert(span.start)
            },
            Token::Control(control)
                if matches!(
                    control,
                    ControlWord::Unicode(_) | ControlWord::Tab | ControlWord::Line
                ) || control_symbol_text(control).is_some() =>
            {
                _ = start.get_or_insert(span.start)
            },
            _ => {},
        }
    }
    if package
        .body()
        .paragraphs()
        .last()
        .is_some_and(|p| p.text_range().end == package.body().len())
    {
        let end = root.ok_or(UNSAFE)?;
        anchors.push(start.unwrap_or(end)..end);
    }
    if anchors.len() != package.paragraph_count() {
        return Err(UNSAFE);
    }
    Ok(anchors)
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
pub(super) fn delimiters(input: &[u8], removed: &[Range<usize>]) -> Vec<usize> {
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
    /// Refuses protected or revised sources, ambiguous anchors, overlapping
    /// groups, conflicting operations, limit violations and failed readback.
    pub fn commit_inline(mut self, mut change: InlineChange<'_>) -> Result<Commit, Error> {
        if !self.operations.is_empty() || !self.marks.is_empty() {
            return Err(Error::PatchConflict);
        }
        let count = match &change {
            InlineChange::Insert(items) => items.len(),
            InlineChange::RemovePictures(indices) | InlineChange::RemoveFields(indices) => {
                indices.len()
            },
        };
        self.ensure_operation_room_for(count)?;
        let package = self.source.clone();
        if count == 0 {
            return Ok(Commit::new(self.source, package, 0, Vec::new()));
        }
        ensure_changed_publication_allowed(&package)?;
        if !package.revisions().is_empty() {
            return Err(Error::unsupported_source(
                "RTF inline editing requires resolved revisions",
            ));
        }
        let bytes = package.source_bytes().ok_or(UNSAFE)?;
        if crate::compressed::is_compressed_rtf(bytes) {
            return Err(Error::unsupported_source(
                "RTF inline edits require uncompressed source",
            ));
        }
        let view = run_transport(bytes)?;
        let input = view
            .as_deref()
            .or_else(|| std::str::from_utf8(bytes).ok())
            .ok_or(UNSAFE)?;
        let arena = Bump::new();
        let source = Source::new(&package, input, &arena)?;
        let mut edits = Vec::with_capacity(count);
        let mut removed = Vec::new();
        match &mut change {
            InlineChange::Insert(items) => {
                let anchors = anchors(&source, &package)?;
                bookmark::admit(&package, items)?;
                picture::unwrap_neighbors(&package, items);
                for (ordinal, (p, object)) in items.iter_mut().enumerate() {
                    let range = anchors.get(*p).ok_or_else(|| UNSAFE.at_update(ordinal))?;
                    let at = if object.at_start {
                        range.start
                    } else {
                        range.end
                    };
                    self.charge_replacement(object.encoded_len())
                        .map_err(|e| e.at_update(ordinal))?;
                    edits.push((at..at, std::mem::take(&mut object.bytes)));
                }
            },
            InlineChange::RemovePictures(indices) => {
                picture::remove(&source, &package, indices, &mut edits)?
            },
            InlineChange::RemoveFields(indices) => {
                removed = field::remove(&source, &package, indices, &mut edits)?
            },
        }
        if !matches!(change, InlineChange::Insert(_)) {
            let removed: Vec<_> = edits.iter().map(|(range, _)| range.clone()).collect();
            let spaces = delimiters(source.bytes(), &removed);
            for i in spaces {
                if let Some((_, bytes)) = edits.get_mut(i).filter(|(_, bytes)| bytes.is_empty()) {
                    bytes.push(b' ');
                }
            }
        }
        if view.is_some() {
            byte_offsets(
                input,
                &mut edits
                    .iter_mut()
                    .flat_map(|(r, _)| [&mut r.start, &mut r.end]),
            )?;
        }
        let output = splice_body_ranges(bytes, &edits, package.limits())?;
        let next = Package::from_bytes_with_options(&output, package.options())?;
        if next.text() != package.text()
            || next.paragraph_count() != package.paragraph_count()
            || !same_source_runs(&package, &next)
            || next.tables().len() != package.tables().len()
        {
            return Err(UNSAFE);
        }
        match change {
            InlineChange::Insert(items) => verify(&package, &next, &items)?,
            InlineChange::RemovePictures(indices) => {
                if next.inline_pictures_from(0, 0).count() + indices.len()
                    != package.inline_pictures_from(0, 0).count()
                {
                    return Err(UNSAFE);
                }
            },
            InlineChange::RemoveFields(_) => field::verify_removal(&package, &next, &removed)?,
        }
        Ok(Commit::new(self.source, next, count, Vec::new()))
    }
}

/// The native index and the text position of every picture, field and
/// bookmark of the body.
fn positions(package: &Package) -> [Vec<(usize, usize)>; 3] {
    let fields = package.fields().iter().enumerate();
    let marks = package.model().bookmarks().bookmarks().iter().enumerate();
    [
        package.inline_pictures_from(0, 0).collect(),
        fields
            .filter(|(_, f)| f.owner == crate::FieldOwner::Body)
            .map(|(i, f)| (i, f.position))
            .collect(),
        marks.map(|(i, mark)| (i, mark.position)).collect(),
    ]
}

fn verify(old: &Package, new: &Package, items: &[(usize, InlineObject)]) -> Result<(), Error> {
    let ranges = paragraph_ranges(old);
    let [pictures, fields, marks] = positions(old);
    let after = positions(new);
    // For each kind, the old objects, and how many of them and of the
    // inserted ones have been passed.
    let mut kinds = [(pictures, 0, 0), (fields, 0, 0), (marks, 0, 0)];
    for (i, (p, object)) in items.iter().enumerate() {
        let range = ranges.get(*p).ok_or(UNSAFE)?;
        let at = if object.at_start {
            range.start
        } else {
            range.end
        };
        let kind = match object.expected {
            Expected::Picture(_) => 0,
            Expected::Field(..) => 1,
            Expected::Bookmark(_) => 2,
        };
        let (before, kept, added) = kinds.get_mut(kind).ok_or(UNSAFE)?;
        while before.get(*kept).is_some_and(|(_, pos)| *pos <= at) {
            *kept += 1;
        }
        let found = after.get(kind).and_then(|all| all.get(*kept + *added));
        *added += 1;
        let valid = found
            .filter(|(_, pos)| *pos == at)
            .is_some_and(|(index, _)| object.expected.matches(new, *index));
        if !valid {
            return Err(UNSAFE.at_update(i));
        }
    }
    for ((before, _, added), after) in kinds.iter().zip(&after) {
        if before.len() + added != after.len() {
            return Err(UNSAFE);
        }
    }
    Ok(())
}

impl Expected {
    fn matches(&self, package: &Package, index: usize) -> bool {
        match self {
            Self::Picture(patch) => package.pictures().get(index).is_some_and(|pic| {
                Some(pic.data()) == patch.data.as_deref()
                    && pic.alt_text().unwrap_or_default()
                        == patch.alt.as_deref().unwrap_or_default()
                    && pic.display_twips() == patch.extent
            }),
            Self::Field(code, text) => package
                .fields()
                .get(index)
                .is_some_and(|f| f.instruction == *code && f.result == *text),
            Self::Bookmark(name) => package
                .model()
                .bookmarks()
                .bookmarks()
                .get(index)
                .is_some_and(|mark| mark.content.is_empty() && mark.name == *name),
        }
    }
}

/// The text range of every body paragraph.
fn paragraph_ranges(package: &Package) -> Vec<Range<usize>> {
    package
        .body()
        .paragraphs()
        .map(|p| p.text_range())
        .collect()
}
