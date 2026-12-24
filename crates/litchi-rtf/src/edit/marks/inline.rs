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
/// delimited would run into the text that follows. `edits` are in source order.
pub(super) fn delimiters<'a>(
    input: &'a [u8],
    edits: impl Iterator<Item = &'a Range<usize>> + 'a,
) -> impl Iterator<Item = usize> + 'a {
    let mut edits = edits.enumerate().peekable();
    std::iter::from_fn(move || {
        loop {
            let (i, first) = edits.next()?;
            let mut end = first.end;
            while let Some((_, range)) = edits.next_if(|(_, range)| range.start == end) {
                end = range.end;
            }
            if input
                .get(end)
                .is_some_and(|b| b.is_ascii_alphanumeric() || matches!(b, b' ' | b'-'))
                && undelimited(input.get(..first.start).unwrap_or_default())
            {
                return Some(i);
            }
        }
    })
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
            let spaces: Vec<_> =
                delimiters(source.bytes(), edits.iter().map(|(range, _)| range)).collect();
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
            InlineChange::Insert(items) => verify(&package, &next, items)?,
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

fn verify(old: &Package, new: &Package, items: Vec<(usize, InlineObject)>) -> Result<(), Error> {
    let ranges: Vec<_> = old.body().paragraphs().map(|p| p.text_range()).collect();
    let mut marks = new.model().bookmarks().bookmarks().iter();
    let mut kept = old.model().bookmarks().bookmarks().iter().peekable();
    let mut pictures = new.inline_pictures_from(0, 0);
    let mut original = old.inline_pictures_from(0, 0).peekable();
    fn fields(p: &Package) -> impl Iterator<Item = &crate::Field<'_>> {
        p.fields()
            .iter()
            .filter(|f| f.owner == crate::FieldOwner::Body)
    }
    let mut after = fields(new);
    let mut before = fields(old).peekable();
    for (i, (p, object)) in items.into_iter().enumerate() {
        let range = ranges.get(p).ok_or(UNSAFE)?;
        let at = if object.at_start {
            range.start
        } else {
            range.end
        };
        let valid = match object.expected {
            Expected::Picture(patch) => {
                while original.next_if(|(_, pos)| *pos <= at).is_some() {
                    pictures.next();
                }
                pictures.next().is_some_and(|(index, pos)| {
                    let Some(pic) = new.pictures().get(index) else {
                        return false;
                    };
                    pos == at
                        && Some(pic.data()) == patch.data.as_deref()
                        && pic.alt_text().unwrap_or_default()
                            == patch.alt.as_deref().unwrap_or_default()
                        && pic.display_twips() == patch.extent
                })
            },
            Expected::Field(code, text) => {
                while before.next_if(|f| f.position <= at).is_some() {
                    after.next();
                }
                after
                    .next()
                    .is_some_and(|f| f.position == at && f.instruction == code && f.result == text)
            },
            Expected::Bookmark(name) => {
                while kept.next_if(|m| m.position <= at).is_some() {
                    marks.next();
                }
                marks
                    .next()
                    .is_some_and(|m| m.position == at && m.content.is_empty() && m.name == name)
            },
        };
        if !valid {
            return Err(UNSAFE.at_update(i));
        }
    }
    if original.count() != pictures.count()
        || before.count() != after.count()
        || kept.count() != marks.count()
    {
        return Err(UNSAFE);
    }
    Ok(())
}
