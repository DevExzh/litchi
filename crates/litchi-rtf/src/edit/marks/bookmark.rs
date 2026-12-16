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
    font: Option<u16>,
    default_font: u16,
    in_table: bool,
    field_in_table: Option<bool>,
}

impl MarkerState {
    fn apply(mut self, word: &ControlWord<'_>) -> Option<Self> {
        match word {
            ControlWord::FontNumber(n) => self.font = Some(u16::try_from(*n).ok()?),
            ControlWord::DefaultFont(Some(n)) => {
                self.default_font = u16::try_from(*n).ok()?;
                self.font = Some(self.default_font);
            },
            ControlWord::Plain => self.font = Some(self.default_font),
            ControlWord::InTable => self.in_table = true,
            ControlWord::Pard => self.in_table = false,
            // The field reader takes its owner from the enclosing story
            // before scanning any formatting inside the instruction.
            ControlWord::Field => self.field_in_table = Some(self.in_table),
            ControlWord::Ansi
            | ControlWord::AnsiCodePage(_)
            | ControlWord::Mac
            | ControlWord::Pc
            | ControlWord::Pca => {
                self.page = self.page.with_control(word).ok()?;
                self.font = None;
            },
            _ => {},
        }
        Some(self)
    }
}

#[derive(PartialEq, Eq)]
struct Name {
    document: String,
    formatted: String,
    // A split sequence lies between the known prefix and suffix.
    // None means the entire name decoded without a gap.
    document_suffix: Option<String>,
    formatted_suffix: Option<String>,
}

impl Name {
    fn partial(&self) -> bool {
        self.document_suffix.is_some() || self.formatted_suffix.is_some()
    }

    fn matches(&self, name: &str) -> bool {
        let possible = |known: &str, suffix: Option<&str>| {
            if let Some(suffix) = suffix {
                // A split multibyte character can only complete a non-ASCII
                // character at this position. Keep the uncertainty local.
                name.strip_prefix(known)
                    .and_then(|tail| tail.strip_suffix(suffix))
                    .and_then(|tail| tail.as_bytes().first())
                    .is_some_and(|byte| !byte.is_ascii())
            } else {
                known == name
            }
        };
        possible(&self.document, self.document_suffix.as_deref())
            || possible(&self.formatted, self.formatted_suffix.as_deref())
    }

    fn decode(
        source: &Source<'_>,
        package: &super::Package,
        group: &Group,
        encoding: MarkerState,
    ) -> Result<Self, Error> {
        let (document, document_suffix) = Self::spelling(source, package, group, encoding, false)?;
        let (formatted, formatted_suffix) = Self::spelling(source, package, group, encoding, true)?;
        Ok(Self {
            document,
            formatted,
            document_suffix,
            formatted_suffix,
        })
    }

    // Transport characters represent individual bytes. A malformed token
    // can contain complete characters before a split lead byte. Probe at
    // most one encoded scalar at a time (four bytes for UTF-8 or GB18030),
    // stopping at the first invalid sequence, never crossing a control.
    fn append_valid_prefix<'s>(
        name: &mut String,
        mut text: &'s str,
        decode: impl Fn(&str) -> crate::Result<String>,
    ) -> Result<&'s str, Error> {
        'sequence: while !text.is_empty() {
            let ascii = text.bytes().take_while(u8::is_ascii).count();
            let (prefix, rest) = text.split_at(ascii);
            name.push_str(prefix);
            for (index, byte) in rest.char_indices().take(4) {
                let (unit, tail) = rest.split_at(index + byte.len_utf8());
                match decode(unit) {
                    Ok(decoded) => {
                        name.push_str(&decoded);
                        text = tail;
                        continue 'sequence;
                    },
                    Err(crate::Error::MalformedDocument(_)) => {},
                    Err(error) => return Err(error.into()),
                }
            }
            return Ok(rest);
        }
        Ok("")
    }

    // The first bytes after a split may complete the pending character,
    // or a reader may decode the new token independently. Keep only text
    // shared by both interpretations. Never scan past a second error.
    fn suffix_after_split(
        pending: &str,
        text: &str,
        decode: impl Fn(&str) -> crate::Result<String>,
    ) -> Result<Option<String>, Error> {
        let mut joined = pending.to_owned();
        let mut independent = match decode(text) {
            Ok(value) => Some(value),
            Err(crate::Error::MalformedDocument(_)) => None,
            Err(err) => return Err(err.into()),
        };
        for (index, byte) in text.char_indices().take(3) {
            joined.push(byte);
            match decode(&joined) {
                Ok(_) => {
                    let (_, tail) = text.split_at(index + byte.len_utf8());
                    let after = match decode(tail) {
                        Ok(decoded) => decoded,
                        Err(crate::Error::MalformedDocument(_)) => return Ok(None),
                        Err(err) => return Err(err.into()),
                    };
                    if let Some(separate) = independent.take() {
                        let bytes = separate
                            .chars()
                            .rev()
                            .zip(after.chars().rev())
                            .take_while(|(left, right)| left == right)
                            .map(|(c, _)| c.len_utf8())
                            .sum::<usize>();
                        return Ok(Some(after.split_at(after.len() - bytes).1.to_owned()));
                    }
                    return Ok(Some(after));
                },
                Err(crate::Error::MalformedDocument(_)) => {},
                Err(err) => return Err(err.into()),
            }
        }
        Ok(independent)
    }

    /// The bookmark reader uses its entry code page for the whole name.
    /// Writer also applies font and page changes inside the marker, and
    /// ignores text in nested ignorable destinations.
    fn spelling(
        source: &Source<'_>,
        package: &super::Package,
        group: &Group,
        mut state: MarkerState,
        formatted: bool,
    ) -> Result<(String, Option<String>), Error> {
        let mut name = String::new();
        let mut prefix = None;
        let mut pending = "";
        let mut units = Vec::new();
        let mut stack = Vec::new();
        let mut hidden = 0_usize;
        for (token, span) in source
            .tokens
            .iter()
            .zip(&source.spans)
            .take(group.close)
            .skip(group.open + 1)
        {
            if formatted {
                match token {
                    Token::OpenBrace => {
                        stack.push(state);
                        if hidden != 0
                            || source
                                .bytes()
                                .get(span.end..)
                                .is_some_and(|tail| tail.trim_ascii_start().starts_with(br"\*"))
                        {
                            hidden += 1;
                        }
                    },
                    Token::CloseBrace => {
                        state = stack.pop().ok_or_else(uncertain)?;
                        hidden = hidden.saturating_sub(1);
                    },
                    Token::Control(word) if hidden == 0 && !source.fallbacks.skips(span.start) => {
                        state = state.apply(word).ok_or_else(uncertain)?;
                    },
                    _ => {},
                }
                if hidden != 0 {
                    continue;
                }
            }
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
                name.push_str(&String::from_utf16_lossy(&units));
                units.clear();
                pending = "";
            }
            if !encoded || (pending.is_empty() && text.is_ascii()) {
                name.push_str(text);
                pending = "";
            } else {
                let font = state
                    .font
                    .filter(|_| formatted)
                    .and_then(|id| package.model().font_table().get(id));
                let decode = |unit: &str| state.page.decode_source_run(unit, font);
                if !pending.is_empty() {
                    if let Some(suffix) = Self::suffix_after_split(pending, text, decode)? {
                        name.push_str(&suffix);
                        pending = "";
                        continue;
                    }
                    name.clear();
                }
                match decode(text) {
                    Ok(decoded) => name.push_str(&decoded),
                    Err(crate::Error::MalformedDocument(_)) => {
                        // An unrelated marker can still be distinguished by
                        // text before the first gap and after the last one.
                        pending = Self::append_valid_prefix(&mut name, text, decode)?;
                        if prefix.is_none() {
                            prefix = Some(std::mem::take(&mut name));
                        } else {
                            name.clear();
                        }
                    },
                    Err(error) => return Err(error.into()),
                }
            }
        }
        if !units.is_empty() {
            name.push_str(&String::from_utf16_lossy(&units));
        }
        Ok(match prefix {
            Some(known) => (known, Some(name)),
            None => (name, None),
        })
    }
}

#[derive(Clone, Copy)]
enum Replacement<'a> {
    Original,
    Rename(&'a str),
    Remove,
}

/// Writer shares bookmark names across stories. Track the names it
/// imports independently of which groups have native body offsets.
#[derive(Clone, Copy, PartialEq, Eq)]
enum NameScope {
    Imported,
    Ansi,
    Skipped,
}

impl NameScope {
    fn child(self, group: &Group) -> Self {
        use NameScope::{Ansi, Imported, Skipped};
        if self == Skipped || group.skipped_on_import() {
            return Skipped;
        }
        let word = group.word.as_slice();
        if group.starred && word == b"ud" {
            return Imported;
        }
        if self == Ansi {
            // An ordinary field in an ANSI alternative is not imported.
            // A nested ud, including one under formatting, resumes import.
            return if group.starred || matches!(word, b"field" | b"upr" | b"object" | b"shp") {
                Skipped
            } else {
                Ansi
            };
        }
        // All recognized destinations can contribute names, including
        // starred children of info. This does not give them body offsets.
        if word == b"upr" { Ansi } else { Imported }
    }
}

struct Marker<'a> {
    group: &'a Group,
    name: Name,
    projected: bool,
    in_table: bool,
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
        let mut scopes = Vec::new();
        let mut groups = source
            .groups
            .iter()
            .filter(|group| {
                scopes.truncate(group.depth);
                let parent = scopes.last().copied().unwrap_or(NameScope::Imported);
                scopes.push(parent.child(group));
                let word = group.word.as_slice();
                if !group.starred || !matches!(word, b"bkmkstart" | b"bkmkend") {
                    return false;
                }
                // Body markers determine ordinals. Other imported starts
                // only reserve their names. A displayed result may also
                // supply an end that would compete with a body endpoint.
                group.visible()
                    || (parent == NameScope::Imported
                        && (word == b"bkmkstart"
                            || matches!(
                                group.scope,
                                MarkScope::Unprojected | MarkScope::FieldResult
                            )))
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
                if name.document_suffix.is_some() || !name.document.is_empty() {
                    let undecoded = if name.partial() {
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
                        in_table: state.in_table,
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
            if marker.name.partial() {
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
        let mut open = None;
        let mut end = None;
        let mut unmatched = false;
        let mut overlap = false;
        let mut other = std::collections::BTreeMap::<&str, Vec<usize>>::new();
        for (i, marker) in self.0.iter().enumerate() {
            if marker.name.partial() {
                if (i > at && end.is_none())
                    || marker.name.matches(&target.name.document)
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
            if i != at && marker.start() && renamed {
                return Err(Error::unsupported_source(
                    "another RTF bookmark has this name under the document or font encoding",
                ));
            }
            if !marker.projected {
                // Never edit these groups. An intervening marker in a
                // displayed result or a known destination can close the
                // range in another reader before the native endpoint.
                if i > at && end.is_none() && (marker.start() || matches || renamed) {
                    return Err(uncertain());
                }
                continue;
            }
            if marker.start() {
                if matches {
                    if marker.name != target.name {
                        return Err(uncertain());
                    }
                    // Different readers assign overlapping starts to ends
                    // differently. A stack order alone cannot prove a pair.
                    if open.replace(i).is_some() {
                        return Err(uncertain());
                    }
                } else {
                    other.entry(&marker.name.document).or_default().push(i);
                }
            } else if matches {
                let first = open.take().ok_or_else(uncertain)?;
                if first == at {
                    end = Some(i);
                }
            } else if let Some(first) = other
                .get_mut(marker.name.document.as_str())
                .and_then(Vec::pop)
            {
                if replacement.is_some() && i > at && first < end.unwrap_or(usize::MAX) {
                    // Interleaved, distinct names can be independent when
                    // the ends occur in start order. Containment can make
                    // Writer reuse an inner name for the enclosing range.
                    if (first < at) == end.is_some() {
                        return Err(uncertain());
                    }
                    overlap = true;
                    if marker.in_table {
                        return Err(uncertain());
                    }
                }
            } else if i > at {
                unmatched = true;
                if renamed {
                    return Err(uncertain());
                }
            }
        }
        // Writer drops synthetic EOF ranges and can discard overlapping
        // markers at a cell boundary. A rename needs a unique physical pair.
        if replacement.is_some() {
            let close = end.ok_or_else(uncertain)?;
            if overlap && (target.in_table || self.0.get(close).is_some_and(|m| m.in_table))
                || other
                    .values()
                    .flatten()
                    .any(|&start| start > at && start < close)
            {
                return Err(uncertain());
            }
        }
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
                    .filter(|m| m.start() && m.name.matches(name));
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
                matches!(mark, super::Mark::InsertBookmark { name, .. } if !marker.name.partial() && name == &marker.name.document)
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
