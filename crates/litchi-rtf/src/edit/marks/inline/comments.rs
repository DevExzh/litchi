//! Preserve Word's comment ranges, story formatting and unmodeled destinations.

use super::super::{Splice, assemble, check_text, escape};
use super::{
    Bump, Commit, Edit, Error, Expected, InlineObject, Package, Source,
    ensure_changed_publication_allowed, refused, same_source_runs, source_text,
};
use crate::edit::destination_splice;
use crate::lexer::{ControlWord, Token};
use std::borrow::Cow;

/// Replacements for the specified parts of one or more RTF comments.
#[derive(Debug, Default, Clone, Copy)]
pub struct CommentPatch<'a> {
    /// Body text.
    pub text: Option<&'a str>,
    /// Display name.
    pub author: Option<&'a str>,
    /// Author initials.
    pub initials: Option<&'a str>,
    /// Word's packed date and time, as a decimal number.
    pub date: Option<&'a str>,
}

fn destination(word: &str, value: &str) -> String {
    format!(r"{{\*\{word} {}}}", escape(value))
}

impl CommentPatch<'_> {
    /// Whether this signed Word date contains a real calendar minute.
    #[must_use]
    pub fn valid_date(text: &str) -> bool {
        let Ok(bits) = text.parse::<i32>() else {
            return false;
        };
        let bits = bits.cast_unsigned();
        bits & 63 < 60
            && (bits >> 6) & 31 < 24
            && bits >> 29 < 7
            && litchi_core::metadata::WallTime::valid_date(
                1900 + ((bits >> 20) & 511) as i32,
                (bits >> 16) & 15,
                (bits >> 11) & 31,
            )
    }

    fn validate(self) -> Result<(), Error> {
        for value in [self.author, self.initials, self.date]
            .into_iter()
            .flatten()
        {
            check_text(value, "comment metadata")?;
        }
        if self.date.is_some_and(|s| !Self::valid_date(s)) {
            return Err(refused());
        }
        Ok(())
    }

    /// A point comment, anchored by a single reference mark.
    ///
    /// # Errors
    /// Rejects unrepresentable metadata and text.
    pub fn object(self) -> Result<InlineObject, Error> {
        self.validate()?;
        let mut annotation = crate::Annotation::comment(
            0,
            Cow::Owned(self.author.unwrap_or_default().to_owned()),
            Cow::Owned(self.text.unwrap_or_default().to_owned()),
        );
        annotation.has_reference = false;
        annotation.initials = Cow::Owned(self.initials.unwrap_or_default().to_owned());
        annotation.date = self.date.map(|d| Cow::Owned(d.to_owned()));
        annotation.validate()?;
        let mut bytes = br"{\uc1".to_vec();
        bytes.extend(destination("atnid", &annotation.initials).as_bytes());
        bytes.extend(destination("atnauthor", &annotation.author).as_bytes());
        bytes.extend_from_slice(br"\chatn{\*\annotation ");
        if let Some(date) = self.date {
            bytes.extend(destination("atndate", date).as_bytes());
        }
        destination_splice::encode_text(&annotation.text, true, &mut bytes)?;
        bytes.extend_from_slice(b"}}");
        Ok(InlineObject::new(
            bytes,
            Expected::Comment(Box::new(annotation)),
        ))
    }
}

impl Edit {
    /// Change the named comment properties, or remove the comments and their marks.
    ///
    /// # Errors
    /// Refuses ambiguous metadata, missing or repeated indices, protected sources
    /// and edits that cannot be verified on readback.
    pub fn commit_comments(
        mut self,
        indices: &[usize],
        change: Option<CommentPatch<'_>>,
    ) -> Result<Commit, Error> {
        if !self.operations.is_empty() || !self.marks.is_empty() {
            return Err(Error::PatchConflict);
        }
        self.ensure_operation_room_for(indices.len())?;
        let package = self.source.clone();
        let mut selected = vec![false; package.annotations().len()];
        if let Some(patch) = change {
            patch.validate()?;
        }
        let mut expected = package.annotations().to_vec();
        for &i in indices {
            if std::mem::replace(selected.get_mut(i).ok_or_else(refused)?, true) {
                return Err(Error::PatchConflict);
            }
            if let Some(patch) = change {
                let old = expected.get_mut(i).ok_or_else(refused)?;
                if let Some(text) = patch.text.filter(|s| *s != old.text) {
                    self.set_annotation_text(i, text)?;
                    old.text = Cow::Owned(text.to_owned());
                }
                if let Some(author) = patch.author {
                    old.author = Cow::Owned(author.to_owned());
                }
                if let Some(initials) = patch.initials {
                    old.initials = Cow::Owned(initials.to_owned());
                }
                if let Some(date) = patch.date {
                    old.date = Some(Cow::Owned(date.to_owned()));
                }
                old.validate()?;
            }
        }
        if change.is_some() && expected == package.annotations() {
            return Ok(Commit::new(self.source, package, 0, Vec::new()));
        }
        ensure_changed_publication_allowed(&package)?;
        let current = if self.operations.is_empty() {
            package.clone()
        } else {
            destination_splice::publish(&package, &self.operations)?
        };
        let (bytes, input) = source_text(&current)?;
        let arena = Bump::new();
        let source = Source::new(&current, &input, &arena)?;
        let mut edits = Vec::new();
        let mut from = 0;
        let mut index = 0;
        let mut ranges = std::collections::HashSet::new();
        for (g, group) in source.groups.iter().enumerate() {
            if !matches!(group.word.as_slice(), b"annotation" | b"atn") {
                continue;
            }
            let i = index;
            index += 1;
            let before = std::mem::replace(&mut from, group.close + 1);
            if !*selected.get(i).ok_or_else(refused)? {
                continue;
            }
            let old = package.annotations().get(i).ok_or_else(refused)?;
            let token = source
                .tokens
                .get(before..group.open)
                .and_then(|slice| {
                    slice
                        .iter()
                        .rposition(|t| matches!(t, Token::Control(ControlWord::AnnotationMark)))
                })
                .ok_or_else(refused)?;
            let marker = source.spans.get(before + token).ok_or_else(refused)?;
            let preceding = source
                .groups
                .get(..g)
                .unwrap_or_default()
                .iter()
                .rev()
                .take_while(|h| h.open >= before);
            let after = source
                .groups
                .get(g + 1..)
                .unwrap_or_default()
                .iter()
                .take_while(|h| h.open < group.close);
            let metadata = [
                (
                    b"atnid".as_slice(),
                    preceding.clone().find(|h| h.word == b"atnid"),
                    marker.start,
                    change
                        .and_then(|c| c.initials)
                        .filter(|s| *s != old.initials),
                ),
                (
                    b"atnauthor",
                    preceding.clone().find(|h| h.word == b"atnauthor"),
                    marker.start,
                    change.and_then(|c| c.author).filter(|s| *s != old.author),
                ),
                (
                    b"atndate",
                    after
                        .filter(|h| h.depth == group.depth + 1)
                        .find(|h| h.word == b"atndate"),
                    group.word_span.end,
                    change
                        .and_then(|c| c.date)
                        .filter(|s| Some(*s) != old.date.as_deref()),
                ),
            ];
            for (word, held, at, value) in metadata {
                if let Some(value) = value {
                    let bytes =
                        destination(std::str::from_utf8(word).map_err(|_| refused())?, value);
                    self.charge_replacement(bytes.len())?;
                    edits.push(Splice {
                        range: held.map_or(at..at, |h| h.range.clone()),
                        bytes,
                    });
                } else if change.is_none()
                    && word != b"atndate"
                    && let Some(h) = held
                {
                    edits.push(Splice {
                        range: h.range.clone(),
                        bytes: String::new(),
                    });
                }
            }
            if change.is_none() {
                if old.has_reference {
                    ranges.insert(old.id);
                }
                for range in [group.range.clone(), marker.clone()] {
                    edits.push(Splice {
                        range,
                        bytes: String::new(),
                    });
                }
            }
        }
        if index != selected.len() {
            return Err(refused());
        }
        if change.is_none() {
            for group in &source.groups {
                if matches!(group.word.as_slice(), b"atrfstart" | b"atrfend")
                    && source
                        .group_text(group)
                        .trim()
                        .parse::<i32>()
                        .is_ok_and(|id| ranges.contains(&id))
                {
                    edits.push(Splice {
                        range: group.range.clone(),
                        bytes: String::new(),
                    });
                }
            }
            // A mark and the destinations it delimits disappear together.
            // Decide whether a delimiter is needed at the first removed byte.
            edits.sort_by_key(|edit| edit.range.start);
            edits.dedup_by(|right, left| {
                if left.range.end == right.range.start {
                    left.range.end = right.range.end;
                    true
                } else {
                    false
                }
            });
            let mut flags = selected.into_iter();
            expected.retain(|_| !flags.next().unwrap_or_default());
        }
        let out = assemble(&input, bytes, edits)?;
        let next = Package::from_bytes_with_options(&out, package.options())?;
        if next.annotations() != expected
            || next.text() != package.text()
            || !same_source_runs(&package, &next)
        {
            return Err(refused());
        }
        Ok(Commit::new(self.source, next, indices.len(), Vec::new()))
    }
}
