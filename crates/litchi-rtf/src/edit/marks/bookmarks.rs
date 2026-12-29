//! Source markers paired by the reader, including nested and repeated names.

use super::{Error, Group, Mark, Package, Source, Splice, Token, escape};
use crate::lexer::ControlWord;

pub(super) fn bookmark_groups<'a>(
    source: &'a Source<'_>,
    package: &Package,
    bookmark: usize,
) -> Result<(&'a Group, Option<&'a Group>), Error> {
    let &(start, end) = package
        .model()
        .bookmarks()
        .markers
        .get(bookmark)
        .ok_or(Error::DestinationOutOfRange("bookmark"))?;
    let marker = |offset: u32, word: &[u8]| {
        let offset = offset as usize;
        let n = source
            .groups
            .partition_point(|group| group.range.start < offset);
        n.checked_sub(1)
            .and_then(|i| source.groups.get(i))
            .filter(|group| group.word_span.start == offset && group.word == word)
            .ok_or(Error::unsupported_source(
                "the RTF bookmark marker cannot be located",
            ))
    };
    Ok((
        marker(start, b"bkmkstart")?,
        (end != 0).then(|| marker(end, b"bkmkend")).transpose()?,
    ))
}

/// Keep the destination's column and visibility controls. The skip count of a
/// new Unicode spelling belongs inside the destination.
pub(super) fn rename(
    source: &Source<'_>,
    group: &Group,
    name: &str,
    splices: &mut Vec<Splice>,
) -> Result<(), Error> {
    let first = splices.len();
    let mut previous = false;
    let mut opaque = 0_u32;
    for (index, (token, span)) in source
        .tokens
        .iter()
        .zip(&source.spans)
        .enumerate()
        .take(group.close)
        .skip(group.open + 1)
    {
        if span.end <= group.word_span.end {
            continue;
        }
        if let Token::OpenBrace = token
            && (opaque > 0
                || matches!(
                    source.tokens.get(index + 1),
                    Some(Token::Control(
                        ControlWord::IgnorableDestination | ControlWord::Unknown(..)
                    ))
                ))
        {
            opaque += 1;
        } else if matches!(token, Token::CloseBrace) {
            opaque = opaque.saturating_sub(1_u32);
        }
        let text = opaque == 0
            && match token {
                Token::Text(t) => !t.trim_matches(['\r', '\n']).is_empty(),
                Token::Control(ControlWord::Unicode(_)) => true,
                Token::Control(word) => crate::parser::control_symbol_text(word).is_some(),
                _ => false,
            };
        if text
            && previous
            && let Some(last) = splices.last_mut()
        {
            last.range.end = span.end;
        } else if text {
            let bytes = if first == splices.len() {
                let prefix = if !name.is_ascii() {
                    r"\uc1 "
                } else if source
                    .bytes()
                    .get(span.start.wrapping_sub(1))
                    .is_some_and(u8::is_ascii_alphanumeric)
                {
                    " "
                } else {
                    ""
                };
                format!("{prefix}{}", escape(name))
            } else {
                String::new()
            };
            splices.push(Splice {
                range: span.clone(),
                bytes,
            });
        }
        previous = text;
    }
    if first == splices.len() {
        return Err(Error::unsupported_source(
            "the bookmark name is inside an opaque destination",
        ));
    }
    Ok(())
}

/// Compare both endpoints and the attributes of every surviving bookmark.
pub(super) fn verify(source: &Package, candidate: &Package, marks: &[Mark]) -> Result<(), Error> {
    let mut expected: Vec<_> = source
        .model()
        .bookmarks()
        .bookmarks()
        .iter()
        .map(|mark| Some((mark.name.as_ref(), mark)))
        .collect();
    let mut inserted = std::collections::HashSet::new();
    for mark in marks {
        match mark {
            Mark::BookmarkName { bookmark, name } => {
                if let Some(Some(entry)) = expected.get_mut(*bookmark) {
                    entry.0 = name;
                }
            },
            Mark::RemoveBookmark { bookmark } => {
                if let Some(entry) = expected.get_mut(*bookmark) {
                    *entry = None;
                }
            },
            Mark::InsertBookmark { name, .. } => {
                inserted.insert(name.as_str());
            },
            _ => {},
        }
    }
    let mut kept = expected.into_iter().flatten();
    let ok = candidate
        .model()
        .bookmarks()
        .bookmarks()
        .iter()
        .all(|actual| {
            if inserted.remove(actual.name.as_ref()) {
                return actual.content.is_empty();
            }
            kept.next().is_some_and(|(name, original)| {
                actual.name == name
                    && original.position == actual.position
                    && original.content == actual.content
                    && original.first_column == actual.first_column
                    && original.last_column == actual.last_column
                    && original.is_public == actual.is_public
            })
        });
    if !ok || kept.next().is_some() || !inserted.is_empty() {
        return Err(Error::unsupported_source(
            "the RTF bookmarks do not read back as staged",
        ));
    }
    Ok(())
}

impl Source<'_> {
    pub(super) fn other_bookmarks(
        &self,
        package: &Package,
        arena: &super::Bump,
    ) -> Result<Vec<String>, Error> {
        let known = &package.model().bookmarks().markers;
        if self.groups_named(b"bkmkstart").count() == known.len() {
            return Ok(Vec::new());
        }
        Ok(crate::parser::Parser::new_with_source(
            &self.tokens,
            &self.spans,
            self.input,
            arena,
            package.limits(),
        )
        .reserved_names(known)?)
    }
}
