//! Bookmark names are character data within a destination that can also
//! carry column bounds, visibility and Unicode skip controls.

use std::ops::Range;

use super::{ControlWord, Error, Group, MarkScope, Source, Splice, Token, escape_with_skip};
use crate::parser::control_symbol_text;

/// Keep all controls surrounding the name, even when a producer switches
/// Unicode fallback count in the middle of it. A complete Unicode escape
/// and its fallback must belong to the same replacement.
pub(super) fn rename(
    source: &Source<'_>,
    group: &Group,
    name: &str,
    out: &mut Vec<Splice>,
) -> Result<(), Error> {
    let mut runs: Vec<Range<usize>> = Vec::new();
    let first = group
        .next_word_index(&source.tokens, source.bytes(), &source.spans)
        .saturating_add(1);
    for (token, span) in source
        .tokens
        .iter()
        .zip(&source.spans)
        .take(group.close)
        .skip(first)
    {
        let text = match token {
            Token::Text(_) | Token::Control(ControlWord::Unicode(_)) => true,
            Token::Control(word) => control_symbol_text(word).is_some(),
            _ => false,
        };
        if text {
            if let Some(run) = runs.last_mut().filter(|run| run.end == span.start) {
                run.end = span.end;
            } else {
                runs.push(span.clone());
            }
        }
    }
    let start = runs
        .first()
        .ok_or(Error::unsupported_source("missing RTF bookmark name"))?
        .start;
    let skip = if name.is_ascii() {
        1
    } else {
        source.unicode_skip_at(start)?
    };
    let mut bytes = escape_with_skip(name, skip);
    if source
        .bytes()
        .get(start.wrapping_sub(1))
        .is_some_and(u8::is_ascii_alphanumeric)
    {
        bytes.insert(0, ' ');
    }
    for range in runs {
        out.push(Splice {
            range,
            bytes: std::mem::take(&mut bytes),
        });
    }
    Ok(())
}

fn uncertain() -> Error {
    Error::unsupported_source("cannot determine the matching visible RTF bookmark markers")
}

#[derive(Clone, Copy, Default)]
struct MarkerState {
    page: crate::parser::SourceTextEncoding,
    font: u16,
    default_font: u16,
    in_table: bool,
    field_in_table: Option<bool>,
}

impl MarkerState {
    fn apply(mut self, word: &ControlWord<'_>) -> Option<Self> {
        match word {
            ControlWord::FontNumber(n) => self.font = u16::try_from(*n).ok()?,
            ControlWord::DefaultFont(Some(n)) => {
                self.default_font = u16::try_from(*n).ok()?;
                self.font = self.default_font;
            },
            ControlWord::Plain => self.font = self.default_font,
            ControlWord::InTable => self.in_table = true,
            ControlWord::Pard => self.in_table = false,
            // The field reader takes its owner from the enclosing story
            // before scanning any formatting inside the instruction.
            ControlWord::Field => self.field_in_table = Some(self.in_table),
            _ => self.page = self.page.with_control(word).ok()?,
        }
        Some(self)
    }
}

#[derive(Default, PartialEq, Eq)]
struct Name {
    // Bookmark metadata in the native model uses the document code page.
    // A consumer using the selected font can see a different spelling.
    document: String,
    formatted: String,
    // If a token ends inside a multibyte sequence, both strings are
    // reliable only up to the first high byte of that token.
    partial: bool,
}

impl Name {
    fn matches(&self, name: &str) -> bool {
        if !self.partial {
            return self.document == name || self.formatted == name;
        }
        // Every supported byte-stream code page is ASCII compatible.
        // The unresolved high byte cannot be the next ASCII character.
        [&self.document, &self.formatted].iter().any(|prefix| {
            name.strip_prefix(prefix.as_str())
                .and_then(|tail| tail.as_bytes().first())
                .is_some_and(|byte| !byte.is_ascii())
        })
    }

    fn append(&mut self, text: &str) {
        self.document.push_str(text);
        self.formatted.push_str(text);
    }

    fn decode(
        source: &Source<'_>,
        package: &super::Package,
        group: &Group,
        encoding: MarkerState,
    ) -> Result<Self, Error> {
        let font = package.model().font_table().get(encoding.font);
        let mut name = Self::default();
        let mut units = Vec::new();
        for (token, span) in source
            .tokens
            .iter()
            .zip(&source.spans)
            .take(group.close)
            .skip(group.open + 1)
        {
            let (text, encoded) = match token {
                Token::Control(ControlWord::Unicode(unit)) => {
                    units.push(*unit as u16);
                    continue;
                },
                Token::Control(word) => (control_symbol_text(word).unwrap_or_default(), false),
                Token::Text(text) => (source.fallbacks.visible_text(span, text), true),
                _ => continue,
            };
            if text.is_empty() {
                continue;
            }
            if !units.is_empty() {
                name.append(&String::from_utf16_lossy(&units));
                units.clear();
            }
            if !encoded || text.is_ascii() {
                name.append(text);
            } else {
                // The lexer coalesces adjacent hex escapes. Decode the whole
                // token so a double-byte character is never split into bytes.
                let decode = |font| encoding.page.decode_source_run(text, font);
                match (decode(None), decode(font)) {
                    (Ok(document), Ok(formatted)) => {
                        name.document.push_str(&document);
                        name.formatted.push_str(&formatted);
                    },
                    (Err(crate::Error::MalformedDocument(_)), _)
                    | (_, Err(crate::Error::MalformedDocument(_))) => {
                        // Formatting or an empty group can separate DBCS
                        // bytes. Do not join through unexamined destinations.
                        let ascii = text.bytes().take_while(u8::is_ascii).count();
                        name.append(text.split_at(ascii).0);
                        name.partial = true;
                        break;
                    },
                    (Err(error), _) | (_, Err(error)) => return Err(error.into()),
                }
            }
        }
        if !units.is_empty() {
            name.append(&String::from_utf16_lossy(&units));
        }
        Ok(name)
    }
}

#[derive(Clone, Copy)]
enum Replacement<'a> {
    Original,
    Rename(&'a str),
    Remove,
}

struct Marker<'a> {
    group: &'a Group,
    name: Name,
    projected: bool,
    undecoded: Option<&'a str>,
    replacement: Replacement<'a>,
}

impl Marker<'_> {
    fn start(&self) -> bool {
        self.group.word == b"bkmkstart"
    }
}

/// The native reader closes unterminated bookmarks at EOF. Preserve the
/// actual sequence of markers independently of those synthetic ends.
pub(super) struct Markers<'a>(Vec<Marker<'a>>);

impl<'a> Markers<'a> {
    pub(super) fn collect(source: &'a Source<'_>, package: &super::Package) -> Result<Self, Error> {
        let mut groups = source
            .groups
            .iter()
            .filter(|g| {
                matches!(g.word.as_slice(), b"bkmkstart" | b"bkmkend")
                    && (g.visible()
                        || (g.starred
                            && matches!(g.scope, MarkScope::Unprojected | MarkScope::FieldResult)))
            })
            .peekable();
        // An unrecognized selector in a skipped destination cannot
        // invalidate the enclosing story. Require a known encoding only
        // at the point where a visible name is decoded.
        let mut encoding = Some(MarkerState::default());
        let mut stack = Vec::new();
        let mut markers = Vec::new();
        for (i, (token, span)) in source.tokens.iter().zip(&source.spans).enumerate() {
            let Some(&group) = groups.peek() else { break };
            if i == group.open {
                let state = encoding.ok_or_else(uncertain)?;
                let in_cell =
                    group.scope == MarkScope::Instruction && state.field_in_table == Some(true);
                let name = Name::decode(source, package, group, state)?;
                // Empty destinations have no event. A table field's marker
                // can be visible to another reader without a body ordinal.
                if name.partial || !name.document.is_empty() {
                    let undecoded = if name.partial {
                        Some(
                            source
                                .input
                                .get(group.range.clone())
                                .ok_or_else(uncertain)?,
                        )
                    } else {
                        None
                    };
                    markers.push(Marker {
                        undecoded,
                        group,
                        name,
                        projected: group.visible() && !in_cell,
                        replacement: Replacement::Original,
                    });
                }
                groups.next();
            }
            match token {
                Token::OpenBrace => stack.push(encoding),
                Token::CloseBrace => encoding = stack.pop().ok_or_else(uncertain)?,
                Token::Control(word) if !source.fallbacks.skips(span.start) => {
                    encoding = encoding.and_then(|state| state.apply(word));
                },
                _ => {},
            }
        }
        Ok(Self(markers))
    }

    pub(super) fn locate(
        &mut self,
        source: &Source<'_>,
        package: &super::Package,
        bookmark: usize,
        replacement: Option<&'a str>,
    ) -> Result<(&'a Group, Option<&'a Group>), Error> {
        let mut starts = self
            .0
            .iter()
            .enumerate()
            .filter(|(_, m)| m.start() && m.projected);
        let mut selected = None;
        for (i, entry) in package.model().bookmarks().bookmarks().iter().enumerate() {
            let (index, marker) = starts.next().ok_or_else(uncertain)?;
            if marker.name.partial {
                if i == bookmark || !entry.name.starts_with(&marker.name.document) {
                    return Err(uncertain());
                }
            } else if marker.name.document != entry.name {
                return Err(uncertain());
            }
            if i == bookmark {
                selected = Some(index);
            }
        }
        if starts.next().is_some() {
            return Err(uncertain());
        }
        let at = selected.ok_or_else(uncertain)?;
        let target = self.0.get(at).ok_or_else(uncertain)?;
        let mut open = Vec::new();
        let mut end = None;
        let mut unmatched = false;
        let mut other = std::collections::BTreeMap::<&str, usize>::new();
        for (i, marker) in self.0.iter().enumerate() {
            if marker.name.partial {
                if marker.name.matches(&target.name.document)
                    || marker.name.matches(&target.name.formatted)
                    || replacement.is_some_and(|name| marker.name.matches(name))
                {
                    return Err(uncertain());
                }
                continue;
            }
            let matches = marker.name.document == target.name.document
                || marker.name.formatted == target.name.formatted;
            let renamed = replacement.is_some_and(|name| marker.name.matches(name));
            if i != at && marker.start() && marker.group.visible() && renamed {
                return Err(Error::unsupported_source(
                    "another RTF bookmark has this name under the document or font encoding",
                ));
            }
            if !marker.projected {
                // Never edit these groups. An intervening marker in a
                // displayed result or a known destination can close the
                // range in another reader before the native endpoint.
                if i > at && end.is_none() && (matches || renamed) {
                    return Err(uncertain());
                }
                continue;
            }
            if marker.start() {
                if matches {
                    if marker.name != target.name {
                        return Err(uncertain());
                    }
                    open.push(i);
                } else {
                    *other.entry(&marker.name.document).or_default() += 1;
                }
            } else if matches {
                let first = open.pop().ok_or_else(uncertain)?;
                if first == at {
                    end = Some(i);
                }
            } else if let Some(count) = other
                .get_mut(marker.name.document.as_str())
                .filter(|n| **n != 0)
            {
                *count -= 1;
            } else if i > at {
                unmatched = true;
                if renamed {
                    return Err(uncertain());
                }
            }
        }
        // Preserve genuine implicit EOF ranges (for example Word form
        // bookmarks), but never rely on a synthesized end when there is
        // an unexplained physical end after the start.
        if end.is_none()
            && (unmatched
                || source
                    .groups
                    .iter()
                    .any(|g| g.open > target.group.open && g.word == b"bkmkend" && !g.visible()))
        {
            return Err(uncertain());
        }
        let mut select = |i: usize| -> Result<&'a Group, Error> {
            let marker = self.0.get_mut(i).ok_or_else(uncertain)?;
            source.check_destination_payload(marker.group)?;
            marker.replacement = replacement.map_or(Replacement::Remove, Replacement::Rename);
            Ok(marker.group)
        };
        Ok((select(at)?, end.map(select).transpose()?))
    }

    pub(super) fn verify(
        &self,
        source: &Source<'_>,
        package: &super::Package,
        marks: &[super::Mark],
    ) -> Result<(), Error> {
        let actual = Markers::collect(source, package)?;
        // Check the assembled source independently of the reader's native
        // names. Two edits in a batch can introduce the same new spelling.
        for mark in marks {
            if let super::Mark::BookmarkName { name, .. }
            | super::Mark::InsertBookmark { name, .. } = mark
            {
                let mut hits = actual
                    .0
                    .iter()
                    .filter(|m| m.start() && m.group.visible() && m.name.matches(name));
                if !hits.next().is_some_and(|m| {
                    m.projected && m.name.document == *name && m.name.formatted == *name
                }) || hits.next().is_some()
                {
                    return Err(uncertain());
                }
            }
        }
        let expected = self.0.iter().filter_map(|marker| {
            let (document, formatted) = match marker.replacement {
                Replacement::Original => (
                    marker.name.document.as_str(),
                    marker.name.formatted.as_str(),
                ),
                Replacement::Rename(name) => (name, name),
                Replacement::Remove => return None,
            };
            Some((marker.start(), document, formatted, marker.undecoded))
        });
        let observed = actual.0.iter().filter(|marker| {
            !marks.iter().any(|mark| {
                matches!(mark, super::Mark::InsertBookmark { name, .. } if !marker.name.partial && name == &marker.name.document)
            })
        }).map(|marker| {
            (
                marker.start(),
                marker.name.document.as_str(),
                marker.name.formatted.as_str(),
                marker.undecoded,
            )
        });
        if !expected.eq(observed) {
            return Err(uncertain());
        }
        Ok(())
    }
}
