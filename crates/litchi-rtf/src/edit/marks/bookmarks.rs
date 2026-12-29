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
pub(super) fn rename(source: &Source<'_>, group: &Group, name: &str) -> Result<Splice, Error> {
    let mut start = group.word_span.end;
    for (token, span) in source
        .tokens
        .iter()
        .zip(&source.spans)
        .take(group.close)
        .skip(group.open + 1)
    {
        if span.end <= start {
            continue;
        }
        match token {
            Token::Control(
                ControlWord::BookmarkFirstColumn(_)
                | ControlWord::BookmarkLastColumn(_)
                | ControlWord::BookmarkPublic
                | ControlWord::UnicodeSkip(_),
            ) => start = span.end,
            Token::OpenBrace | Token::Control(ControlWord::Unknown(..)) => {
                return Err(Error::unsupported_source(
                    "cannot replace nested or opaque bookmark syntax",
                ));
            },
            _ => break,
        }
    }
    let prefix = if !name.is_ascii() {
        r"\uc1 "
    } else if source.bytes().get(start.wrapping_sub(1)) == Some(&b' ') {
        ""
    } else {
        " "
    };
    Ok(Splice {
        range: start..group.range.end.saturating_sub(1),
        bytes: format!("{prefix}{}", escape(name)),
    })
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
