//! Where objects go in the source, and how many others precede each place.

use super::{
    Bump, Error, InlineKind, Package, SCOPE, Scope, Source, control_name, field, holds_no_text,
    picture, refused, source_text,
};
use crate::edit::{destination_splice::is_character_format_control, header, scan_run_sources};
use crate::lexer::{ControlWord, Token};
use crate::parser::control_symbol_text;
use std::ops::Range;

/// The source offsets of a paragraph of the body.
#[derive(Debug)]
struct Paragraph {
    /// Its first object or character.
    start: usize,
    /// Its first character.
    text: usize,
    /// Its terminator.
    end: usize,
    /// Its characters in the body text.
    range: Range<usize>,
}

/// The objects and the paragraphs of one RTF body, as places for new objects.
#[derive(Debug)]
pub struct InlinePlaces {
    /// The package that the offsets belong to.
    package: Package,
    paragraphs: Vec<Paragraph>,
    /// For each kind, where every object of the body and its cells ends, or
    /// nothing if the source cannot tell.
    ends: [Option<Vec<usize>>; 7],
    /// The end of the header.
    head: usize,
    /// Where the switch for footnotes goes, if the document has none.
    pub(super) switch: Option<usize>,
    /// Existing closing marks and earlier insertions at a run boundary.
    peers: Vec<(Range<usize>, Peer)>,
    /// Source boundaries following each run, located only when needed.
    runs: Option<Vec<((usize, usize), InlinePlace)>>,
}

#[derive(Debug)]
enum Peer {
    RangeEnd,
    Inserted,
    Line,
    Opaque,
}

/// A place beside the text of a body paragraph.
#[derive(Debug, Clone, Copy)]
pub struct InlinePlace {
    pub(super) at: usize,
    /// The place in the body text.
    pub(super) position: usize,
}

impl InlinePlace {
    /// The place in the source, which orders the places of a document.
    #[must_use]
    pub const fn offset(self) -> usize {
        self.at
    }
}

fn before(ends: &[usize], at: usize) -> usize {
    ends.partition_point(|end| *end <= at)
}

/// A closing range or an earlier insertion can itself be inside the
/// formatting of the run. Physical line endings separate tokens only.
fn after_closes(bytes: &[u8], at: usize) -> usize {
    at + bytes
        .get(at..)
        .unwrap_or_default()
        .iter()
        .take_while(|&&b| matches!(b, b'}' | b'\r' | b'\n'))
        .count()
}

/// Include formatting wrappers and resets adjacent to an end mark. The
/// forward scan already consumes closing braces and physical line endings.
/// Use tokens here so escaped braces remain ordinary text.
fn range_start(source: &Source<'_>, open: usize) -> Option<usize> {
    let mut at = source.spans.get(open)?.start;
    for (token, span) in source
        .tokens
        .get(..open)?
        .iter()
        .zip(source.spans.get(..open)?)
        .rev()
    {
        match token {
            Token::CloseBrace => {},
            Token::Text(t) if t.is_empty() => {},
            Token::OpenBrace => at = span.start,
            Token::Control(_)
                if is_character_format_control(control_name(source.bytes().get(span.clone())?)) =>
            {
                at = span.start
            },
            _ => break,
        }
    }
    Some(at)
}

impl InlinePlaces {
    /// Locate the paragraphs and the objects of a package.
    ///
    /// # Errors
    /// Refuses sources that `commit_inline` cannot edit.
    pub fn new(package: &Package) -> Result<Self, Error> {
        let (bytes, view) = source_text(package)?;
        let arena = Bump::new();
        let source = Source::new(package, &view, &arena)?;
        let mut breaks = Vec::new();
        let paragraphs = paragraphs(&source, package, &mut breaks)?;
        let groups = field::groups(&source, package).ok();
        let mut fields = groups.is_some().then(Vec::new);
        let mut links = fields.clone();
        for (field, group) in package.fields().iter().zip(groups.unwrap_or_default()) {
            let body = field.owner == crate::FieldOwner::Body;
            if body && field.field_type == crate::FieldType::Hyperlink {
                links.get_or_insert_default().push(group.range.end);
            }
            if body || matches!(field.owner, crate::FieldOwner::TableCell(_)) {
                fields.get_or_insert_default().push(group.range.end);
            }
        }
        let marks = super::super::bookmark_starts(&source);
        let held = package.model().bookmarks().bookmarks().len();
        let notes = source
            .groups
            .iter()
            .filter(|group| matches!(group.word.as_slice(), b"footnote" | b"endnote"));
        let notes: Vec<_> = notes.map(|group| group.range.end).collect();
        let layout = header::layout(view.as_bytes()).ok();
        let head = layout
            .as_ref()
            .and_then(|l| view.get(..l.insertion))
            .map_or(0, |prefix| {
                if view.len() == bytes.len() {
                    prefix.len()
                } else {
                    prefix.chars().count()
                }
            });
        let switched = source
            .tokens
            .iter()
            .any(|token| matches!(token, Token::Control(ControlWord::FootnotePlacement(_))));
        let switch = layout
            .as_ref()
            .map(|l| l.group.as_ref().map_or(l.insertion, |g| g.end));
        let comments: Vec<_> = source
            .groups
            .iter()
            .filter(|g| matches!(g.word.as_slice(), b"annotation" | b"atn"))
            .map(|g| g.range.end)
            .collect();
        let has_ranges = held != 0 || !package.annotations().is_empty();
        let peers = source
            .groups
            .iter()
            .enumerate()
            .filter_map(|(i, g)| {
                let raw = source.bytes().get(g.range.clone())?;
                let child = match g.word.as_slice() {
                    // Leave a range ending on this run closed. Opening marks
                    // and following fields still belong to the next position.
                    b"bkmkend" | b"atrfend" => {
                        return Some((range_start(&source, g.open)?..g.range.end, Peer::RangeEnd));
                    },
                    b"line" if raw == br"{\line}" => return Some((g.range.clone(), Peer::Line)),
                    b"page" | b"column" if matches!(raw, br"{\page}" | br"{\column}") => {
                        return Some((g.range.clone(), Peer::Inserted));
                    },
                    b"cs"
                        if source
                            .bytes()
                            .get(g.word_span.end..)?
                            .starts_with(br"\super\chftn{\footnote") =>
                    {
                        i + 1
                    },
                    b"uc" if raw.starts_with(br"{\uc1{\*\atnid ") => i + 3,
                    b"bkmkstart" | b"atrfstart" => return None,
                    _ if has_ranges && raw.starts_with(br"{\*") => {
                        return Some((g.range.clone(), Peer::Opaque));
                    },
                    _ => return None,
                };
                // Never skip an enclosing group with another destination after
                // the reference. Only complete peer groups belong to this anchor.
                let last = source.groups.get(child)?;
                (last.close + 1 == g.close
                    && matches!(last.word.as_slice(), b"footnote" | b"annotation"))
                .then_some((g.range.clone(), Peer::Inserted))
            })
            .map(|(range, kind)| (range.start..after_closes(source.bytes(), range.end), kind))
            .collect();
        Ok(Self {
            peers,
            package: package.clone(),
            paragraphs,
            ends: [
                picture::ends(&source, package),
                links,
                fields,
                (marks.len() == held)
                    .then(|| marks.into_iter().map(|group| group.range.end).collect()),
                (notes.len() == package.notes().len()).then_some(notes),
                Some(breaks),
                (comments.len() == package.annotations().len()).then_some(comments),
            ],
            head,
            switch: switch.filter(|_| !switched),
            runs: None,
        })
    }

    /// How much longer the header of `source` is than the header the places
    /// were located behind. Returns nothing if the rest differs.
    pub(super) fn growth(&self, source: &[u8]) -> Option<usize> {
        let held = self.package.source_bytes()?;
        let grown = source.len().checked_sub(held.len())?;
        let same = grown == 0 && source == held
            || source.get(self.head + grown..) == held.get(self.head..);
        same.then_some(grown)
    }

    /// Place an object after the given number of runs. A field or bookmark
    /// between runs belongs to neither run, even at an identical text offset.
    pub fn run(&mut self, paragraph: usize, run: usize) -> Option<InlinePlace> {
        if run == 0 {
            return self.leading(paragraph, 0);
        }
        if self.runs.is_none() {
            let sources = scan_run_sources(&self.package, true, true).ok()?;
            let bytes = self.package.source_bytes()?;
            let ascii = bytes.is_ascii();
            let (mut previous, mut extra) = (0, 0);
            let mut places = Vec::with_capacity(sources.len());
            let mut sources = sources.iter();
            for (i, p) in self.package.body().paragraphs().enumerate() {
                let mut position = p.text_range().start;
                let mut index = 0;
                'runs: for inline in p.inlines() {
                    use crate::text::{Break, Inline};
                    let r = match inline {
                        Inline::Text(r) => r,
                        Inline::Break(kind) => {
                            position += usize::from(kind == Break::Line);
                            continue;
                        },
                    };
                    let j = index;
                    index += 1;
                    let source = sources.next()?;
                    if (source.paragraph, source.run) != (i, j) {
                        return None;
                    }
                    position += r.text().len();
                    if source.detached_result {
                        continue;
                    }
                    let end = source.source.end;
                    // Run spans count transport bytes. The inline map counts
                    // UTF-8 offsets in the Latin-1 view of the same source.
                    if !ascii {
                        extra += bytes
                            .get(previous..end)?
                            .iter()
                            .filter(|b| !b.is_ascii())
                            .count();
                        previous = end;
                    }
                    let limit = self.paragraphs.get(i)?.end;
                    let mut at = (after_closes(bytes, end) + extra).min(limit);
                    let mut position = position;
                    let mut opaque = None;
                    while at < limit
                        && let Ok(n) = self.peers.binary_search_by_key(&at, |g| g.0.start)
                    {
                        let (peer, kind) = self.peers.get(n)?;
                        match kind {
                            // Never move through an opaque destination. If it
                            // separates the text from a closing mark, neither
                            // side is a proven anchor for this run.
                            Peer::Opaque => {
                                opaque.get_or_insert((at, position));
                            },
                            Peer::RangeEnd if opaque.is_some() => continue 'runs,
                            Peer::Line => position += 1,
                            _ => {},
                        }
                        at = peer.end.min(limit);
                    }
                    let (at, position) = opaque.unwrap_or((at, position));
                    if end + extra <= limit {
                        places.push(((i, j + 1), InlinePlace { at, position }));
                    }
                }
            }
            self.runs = Some(places);
        }
        let places = self.runs.as_ref()?;
        let index = places
            .binary_search_by_key(&(paragraph, run), |p| p.0)
            .ok()?;
        Some(places.get(index)?.1)
    }

    /// The place at the end of a paragraph.
    #[must_use]
    pub fn end(&self, paragraph: usize) -> Option<InlinePlace> {
        let p = self.paragraphs.get(paragraph)?;
        Some(InlinePlace {
            at: p.end,
            position: p.range.end,
        })
    }

    /// The place after the first `index` pictures and links of a paragraph,
    /// if they precede its text. Zero is the start of the paragraph.
    #[must_use]
    pub fn leading(&self, paragraph: usize, index: usize) -> Option<InlinePlace> {
        let p = self.paragraphs.get(paragraph)?;
        let mut at = p.start;
        if index > 0 {
            let pictures = self.ends.first()?.as_deref()?;
            let links = self.ends.get(1)?.as_deref()?;
            let children = |at| before(pictures, at) + before(links, at);
            let first = self.previous(paragraph);
            let wanted = children(first) + index;
            at = [pictures, links]
                .into_iter()
                .flat_map(|ends| ends.get(before(ends, first)..).unwrap_or_default())
                .copied()
                .find(|&end| end <= p.text && children(end) == wanted)?;
        }
        Some(InlinePlace {
            at,
            position: p.range.start,
        })
    }

    /// The number of objects of a kind before a place: pictures and links
    /// from the start of the paragraph, fields and bookmarks from the start
    /// of the document. Returns nothing if the source cannot tell.
    #[must_use]
    pub fn count(&self, kind: InlineKind, paragraph: usize, place: InlinePlace) -> Option<usize> {
        let count = self.preceding(kind, place)?;
        Some(match kind {
            InlineKind::Picture | InlineKind::Hyperlink | InlineKind::Break => {
                let first = InlinePlace {
                    at: self.previous(paragraph),
                    ..place
                };
                count - self.preceding(kind, first)?
            },
            _ => count,
        })
    }

    pub(super) fn preceding(&self, kind: InlineKind, place: InlinePlace) -> Option<usize> {
        let ends = self.ends.get(kind as usize)?.as_deref()?;
        Some(before(ends, place.at))
    }

    /// The end of the previous paragraph.
    fn previous(&self, paragraph: usize) -> usize {
        let previous = paragraph.checked_sub(1);
        previous
            .and_then(|p| self.paragraphs.get(p))
            .map_or(0, |p| p.end)
    }
}

/// Whether a paragraph can start with a group that has this first word.
fn is_object(word: &[u8]) -> bool {
    matches!(
        word,
        b"field"
            | b"pict"
            | b"shppict"
            | b"bkmkstart"
            | b"shp"
            | b"object"
            | b"atnid"
            | b"atnauthor"
    )
}

/// The places of every body paragraph. An empty one has its first character
/// at its terminator.
fn paragraphs(
    source: &Source<'_>,
    package: &Package,
    breaks: &mut Vec<usize>,
) -> Result<Vec<Paragraph>, Error> {
    let mut found = Vec::with_capacity(package.paragraph_count());
    let mut scopes = Vec::new();
    let mut scope = Scope::default();
    let mut start = None;
    let mut text = None;
    let mut root = None;
    // The first group since the paragraph started, which can hold the mark of
    // a note.
    let mut opened = None;
    let mut groups = source.groups.iter();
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
        let body = !(scope.destination || scope.in_table || scope.level >= 2 || structural);
        if body
            && matches!(
                token,
                Token::Control(ControlWord::Page(_) | ControlWord::Column(_) | ControlWord::Line)
            )
        {
            breaks.push(span.end);
            _ = start.get_or_insert(span.start);
        }
        match token {
            Token::OpenBrace => {
                if !scopes.is_empty() {
                    _ = opened.get_or_insert((scopes.len(), span.start));
                }
                scopes.push(scope);
                scope.destination |= holds_no_text(source.bytes().get(span.end..));
                if groups.next().is_some_and(|group| is_object(&group.word)) && body {
                    // Keep a picture or comment inside its Unicode scope.
                    let outside = source.bytes().get(..span.start).unwrap_or_default();
                    let outside = outside.strip_suffix(SCOPE).unwrap_or(outside);
                    _ = start.get_or_insert(outside.len());
                }
            },
            Token::CloseBrace => {
                scope = scopes.pop().ok_or_else(refused)?;
                opened = opened.filter(|(depth, _)| *depth < scopes.len());
                if scopes.is_empty() {
                    root = Some(span.start);
                    break;
                }
            },
            Token::Control(ControlWord::Pard) => {
                opened = None;
                scope.in_table = false;
                scope.level = 0;
            },
            Token::Control(ControlWord::InTable) => {
                scope.in_table = true;
                if !scope.destination {
                    // What precedes a table is no part of the next paragraph.
                    start = None;
                    text = None;
                }
            },
            Token::Control(ControlWord::TableNestingLevel(level)) => {
                scope.level = level.unwrap_or(1)
            },
            _ if !body => {},
            Token::Control(ControlWord::AnnotationMark) => {
                _ = start.get_or_insert(span.start);
            },
            Token::Control(ControlWord::Par) => {
                opened = None;
                found.push((start.take(), text.take(), span.start));
            },
            // A line break of the source is no character.
            Token::Text(chars) if chars.bytes().any(|b| !matches!(b, b'\r' | b'\n')) => {
                _ = text.get_or_insert(span.start)
            },
            Token::Control(control)
                if matches!(
                    control,
                    ControlWord::Unicode(_) | ControlWord::Tab | ControlWord::Line
                ) || control_symbol_text(control).is_some() =>
            {
                _ = text.get_or_insert(span.start)
            },
            Token::Control(_)
                if control_name(source.bytes().get(span.clone()).unwrap_or_default())
                    == b"chftn" =>
            {
                _ = start.get_or_insert(opened.map_or(span.start, |(_, at)| at));
            },
            _ => {},
        }
    }
    let ranges = package.body().paragraphs().map(|p| p.text_range());
    let ranges: Vec<_> = ranges.collect();
    if ranges
        .last()
        .is_some_and(|range| range.end == package.body().len())
    {
        found.push((start, text, root.ok_or_else(refused)?));
    }
    if found.len() != ranges.len() {
        return Err(refused());
    }
    Ok(found
        .into_iter()
        .zip(ranges)
        .map(|((start, text, end), range)| {
            let text = text.unwrap_or(end);
            Paragraph {
                start: start.map_or(text, |start: usize| start.min(text)),
                text,
                end,
                range,
            }
        })
        .collect())
}
