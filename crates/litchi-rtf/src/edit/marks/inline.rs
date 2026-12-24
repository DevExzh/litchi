//! Whole inline destinations spliced into the retained main story.

use super::{Bump, Commit, Error, Package, Source, Token};
use crate::edit::{
    Edit, byte_offsets, ensure_changed_publication_allowed, ordinary_run_group_is_destination,
    run_transport, splice_body_ranges,
};
use crate::lexer::ControlWord;
use std::ops::Range;

mod field;
mod picture;

type Splices = Vec<(Range<usize>, Vec<u8>)>;
const UNSAFE: Error =
    Error::unsupported_source("cannot isolate the RTF inline object in its body paragraph");

/// A complete, escaped group to append before a body paragraph's terminator.
#[derive(Debug)]
pub struct InlineObject {
    bytes: Vec<u8>,
    expected: Expected,
}

#[derive(Debug)]
enum Expected {
    Picture(super::picture::PicturePatch),
    Field(String, String),
}

impl InlineObject {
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
    /// Objects in paragraph order, each paired with its paragraph index.
    Append(Vec<(usize, InlineObject)>),
    /// Native picture indices, excluding compatibility copies.
    RemovePictures(&'a [usize]),
    /// Native field indices.
    RemoveFields(&'a [usize]),
}

fn ends(source: &Source<'_>, package: &Package) -> Result<Vec<usize>, Error> {
    let mut ends = Vec::new();
    let mut skip = 0;
    let mut root = None;
    for (i, (token, span)) in source.tokens.iter().zip(&source.spans).enumerate() {
        match token {
            Token::OpenBrace
                if skip > 0 || ordinary_run_group_is_destination(&source.tokens, i) =>
            {
                skip += 1
            },
            Token::CloseBrace if skip > 0 => skip -= 1,
            Token::CloseBrace => root = Some(span.start),
            Token::Control(ControlWord::Par) if skip == 0 => ends.push(span.start),
            _ => {},
        }
    }
    if package
        .body()
        .paragraphs()
        .last()
        .is_some_and(|p| p.text_range().end == package.body().len())
    {
        ends.push(root.ok_or(UNSAFE)?);
    }
    if ends.len() != package.paragraph_count() {
        return Err(UNSAFE);
    }
    Ok(ends)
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
            InlineChange::Append(items) => items.len(),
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
        match &mut change {
            InlineChange::Append(items) => {
                let ends = ends(&source, &package)?;
                for (ordinal, (p, object)) in items.iter_mut().enumerate() {
                    let at = *ends.get(*p).ok_or_else(|| UNSAFE.at_update(ordinal))?;
                    self.charge_replacement(object.encoded_len())
                        .map_err(|e| e.at_update(ordinal))?;
                    edits.push((at..at, std::mem::take(&mut object.bytes)));
                }
            },
            InlineChange::RemovePictures(indices) => {
                picture::remove(&source, &package, indices, &mut edits)?
            },
            InlineChange::RemoveFields(indices) => {
                field::remove(&source, &package, indices, &mut edits)?
            },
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
        if next.text() != package.text() || next.paragraph_count() != package.paragraph_count() {
            return Err(UNSAFE);
        }
        match change {
            InlineChange::Append(items) => verify(&package, &next, items)?,
            InlineChange::RemovePictures(indices) => {
                if next.inline_pictures_from(0, 0).count() + indices.len()
                    != package.inline_pictures_from(0, 0).count()
                {
                    return Err(UNSAFE);
                }
            },
            InlineChange::RemoveFields(indices) => field::verify_removal(&package, &next, indices)?,
        }
        Ok(Commit::new(self.source, next, count, Vec::new()))
    }
}

fn verify(old: &Package, new: &Package, items: Vec<(usize, InlineObject)>) -> Result<(), Error> {
    let offsets: Vec<_> = old
        .body()
        .paragraphs()
        .map(|p| p.text_range().end)
        .collect();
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
        let at = *offsets.get(p).ok_or(UNSAFE)?;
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
        };
        if !valid {
            return Err(UNSAFE.at_update(i));
        }
    }
    if original.count() != pictures.count() || before.count() != after.count() {
        return Err(UNSAFE);
    }
    Ok(())
}
