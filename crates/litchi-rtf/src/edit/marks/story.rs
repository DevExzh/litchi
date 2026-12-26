//! Headers, footers, notes and comments edited as documents of their own.
//!
//! The content of a story, behind the header tables of its document, is a
//! small RTF document. Every edit of a body therefore works on a story, and
//! the result replaces the bytes between the braces of the story. Fonts and
//! colors that the edit adds go to the tables of the whole document.

use super::{Bump, Error, Group, Package, SectionValue, Source, control_name, inline, section};
use crate::HeaderFooterType;
use crate::edit::{
    Commit, Edit, byte_offsets, ensure_changed_publication_allowed, header, run_transport,
    same_source_runs, splice_body_ranges,
};
use crate::lexer::{ControlWord, Token};
use std::ops::Range;

/// Ends the header controls of a story's document.
const RESET: &[u8] = br"\pard\plain ";
/// Opens the group that keeps numbers without an entry in the tables of the
/// document from new fonts and colors.
const KEPT: &[u8] = br"{\*\litchikept";

const MOVED: Error =
    Error::unsupported_source("cannot isolate the RTF header, footer, note or comment");

#[cold]
#[inline(never)]
fn refused() -> Error {
    MOVED
}

/// A text story beside the body.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub enum StoryId {
    /// A header or footer: its section and its place in that section.
    HeaderFooter(usize, usize),
    /// A footnote or endnote.
    Note(usize),
    /// A comment.
    Comment(usize),
}

/// One change of a story, with the document that holds its new content.
#[derive(Debug)]
pub enum StoryUpdate<'a> {
    /// Add a header or footer behind those of a section.
    Add(usize, HeaderFooterType, &'a Package),
    /// Replace the kind of a header or footer, or the content of a story.
    Set(StoryId, Option<HeaderFooterType>, Option<&'a Package>),
    /// Remove a header or footer, a note with its reference, or a comment.
    Remove(StoryId),
}

/// Where the stories of a package are in its source.
#[derive(Debug, Clone)]
pub struct StoryPlaces {
    package: Package,
    /// The end of the header tables.
    head: usize,
    /// The group with the highest font and color numbers, if the tables do
    /// not have them.
    kept: Vec<u8>,
    /// The group and the content of each header or footer, note and comment,
    /// or nothing if the source does not agree with the model.
    groups: [Option<Vec<Place>>; 3],
}

#[derive(Debug, Clone)]
struct Place {
    /// The token that opens the group.
    open: usize,
    word: Range<usize>,
    content: Range<usize>,
}

/// The control word of a header or footer.
const fn word(kind: HeaderFooterType) -> &'static str {
    match kind {
        HeaderFooterType::Header => r"\header",
        HeaderFooterType::HeaderFirst => r"\headerf",
        HeaderFooterType::HeaderLeft => r"\headerl",
        HeaderFooterType::HeaderRight => r"\headerr",
        HeaderFooterType::Footer => r"\footer",
        HeaderFooterType::FooterFirst => r"\footerf",
        HeaderFooterType::FooterLeft => r"\footerl",
        HeaderFooterType::FooterRight => r"\footerr",
    }
}

fn source_bytes(package: &Package) -> Result<&[u8], Error> {
    package
        .source_bytes()
        .filter(|bytes| !crate::compressed::is_compressed_rtf(bytes))
        .ok_or_else(refused)
}

/// The kinds of the headers and footers in source order.
fn kinds(package: &Package) -> impl Iterator<Item = HeaderFooterType> + '_ {
    let sections = package.sections().iter();
    sections.flat_map(|section| {
        section
            .headers_footers
            .iter()
            .map(|story| story.header_type)
    })
}

/// The content of a story group, without what identifies the story.
fn content(source: &Source<'_>, group: &Group) -> Range<usize> {
    let bytes = source.bytes();
    let end = group.range.end.saturating_sub(1);
    let mut start = group.word_span.end;
    let index = source.spans.partition_point(|span| span.start < start);
    let mut skipped = 0;
    for (token, span) in source.tokens.iter().zip(&source.spans).skip(index) {
        let text = bytes.get(span.clone()).unwrap_or_default();
        if span.start < skipped {
            continue;
        }
        if matches!(token, Token::OpenBrace)
            && bytes
                .get(span.end..)
                .unwrap_or_default()
                .starts_with(br"\*\atn")
        {
            let inner = source.groups.iter().find(|g| g.range.start == span.start);
            skipped = inner.map_or(end, |g| g.range.end);
            start = skipped;
        } else if control_name(text) == b"ftnalt" {
            start = span.end;
        } else if !text.trim_ascii().is_empty() {
            break;
        }
    }
    if bytes.get(start) == Some(&b' ') && bytes.get(start - 1) != Some(&b' ') {
        start += 1;
    }
    start.min(end)..end
}

impl StoryPlaces {
    /// Locate the stories of a package.
    ///
    /// # Errors
    /// Refuses a package without an uncompressed source.
    pub fn new(package: &Package) -> Result<Self, Error> {
        let bytes = source_bytes(package)?;
        let layout = header::layout(bytes)?;
        let head = layout.insertion;
        let tables = [bytes.get(..head).unwrap_or_default(), b"}"].concat();
        let fonts = header::layout(&tables)?.next_font;
        let mut kept = Vec::new();
        if layout.next_font > fonts || layout.next_color > package.colors().len().max(1) {
            let (font, color) = (layout.next_font - 1, layout.next_color - 1);
            kept = [KEPT, format!(r"\f{font}\cf{color}}}").as_bytes()].concat();
        }
        let owned = run_transport(bytes)?;
        let view = match &owned {
            Some(view) => view.as_str(),
            None => std::str::from_utf8(bytes).map_err(|_| MOVED)?,
        };
        let arena = Bump::new();
        let source = Source::new(package, view, &arena)?;
        let mut words = kinds(package);
        let mut groups = [Some(Vec::new()), Some(Vec::new()), Some(Vec::new())];
        for group in &source.groups {
            let list = match group.word.as_slice() {
                b"footnote" | b"endnote" => 1,
                b"annotation" => 2,
                name if name.starts_with(b"header") || name.starts_with(b"footer") => {
                    if words
                        .next()
                        .is_none_or(|kind| word(kind).as_bytes().get(1..) != Some(name))
                    {
                        groups[0] = None;
                    }
                    0
                },
                _ => continue,
            };
            if let Some(Some(list)) = groups.get_mut(list) {
                list.push(Place {
                    open: group.open,
                    word: group.word_span.clone(),
                    content: content(&source, group),
                });
            }
        }
        let counts = [
            kinds(package).count(),
            package.notes().len(),
            package.annotations().len(),
        ];
        for (list, count) in groups.iter_mut().zip(counts) {
            if list.as_ref().is_some_and(|list| list.len() != count) {
                *list = None;
            }
            if owned.is_some()
                && let Some(list) = list
            {
                // Stories do not hold each other.
                let ends = list.iter_mut().flat_map(|place| {
                    [
                        &mut place.word.start,
                        &mut place.word.end,
                        &mut place.content.start,
                        &mut place.content.end,
                    ]
                });
                byte_offsets(view, ends)?;
            }
        }
        Ok(Self {
            package: package.clone(),
            head,
            kept,
            groups,
        })
    }

    fn place(&self, id: StoryId) -> Result<&Place, Error> {
        let (list, index) = match id {
            StoryId::HeaderFooter(section, story) => {
                let earlier = self.package.sections().iter().take(section);
                let earlier: usize = earlier.map(|s| s.headers_footers.len()).sum();
                (0, earlier + story)
            },
            StoryId::Note(index) => (1, index),
            StoryId::Comment(index) => (2, index),
        };
        let list = self.groups.get(list).and_then(Option::as_ref);
        list.and_then(|list| list.get(index)).ok_or_else(refused)
    }

    /// The document of a story, or of a new one without content. It has the
    /// header tables of `tables`, which can be the edited document of another
    /// story.
    ///
    /// # Errors
    /// Refuses a story that does not read the same on its own.
    pub fn document(
        &self,
        id: Option<StoryId>,
        tables: Option<&Package>,
    ) -> Result<Package, Error> {
        let bytes = source_bytes(&self.package)?;
        let (from, head) = match tables {
            Some(tables) => {
                let bytes = source_bytes(tables)?;
                (bytes, header::layout(bytes)?.insertion)
            },
            None => (bytes, self.head),
        };
        let content = match id {
            Some(id) => bytes
                .get(self.place(id)?.content.clone())
                .ok_or_else(refused)?,
            None => &[],
        };
        let head = from.get(..head).ok_or_else(refused)?;
        let story = [head, &self.kept, RESET, content, b"}"].concat();
        let story = Package::from_bytes_with_options(&story, self.package.options())?;
        let same = match id {
            None => true,
            Some(StoryId::HeaderFooter(section, index)) => {
                let model = self.package.sections().get(section);
                let model = model.and_then(|s| s.headers_footers.get(index));
                model.is_some_and(|model| {
                    same_text(&story, &model.text())
                        && model
                            .paragraphs
                            .iter()
                            .find(|p| !p.text.is_empty())
                            .is_none_or(|p| {
                                first(&story).is_none_or(|f| same_look(&p.formatting, f))
                            })
                })
            },
            Some(StoryId::Note(index)) => self.package.notes().get(index).is_some_and(|note| {
                same_text(&story, &note.content)
                    && first(&story).is_none_or(|f| same_look(&note.formatting, f))
            }),
            Some(StoryId::Comment(index)) => {
                let model = self.package.annotations().get(index);
                model.is_some_and(|model| model.text.trim() == story.text().trim())
            },
        };
        if same { Ok(story) } else { Err(refused()) }
    }
}

impl StoryPlaces {
    /// The document of a story with the header tables of another document,
    /// which must hold all entries of its own tables.
    ///
    /// # Errors
    /// Refuses a document that does not read the same with these tables.
    pub fn retable(document: &Package, tables: &Package) -> Result<Package, Error> {
        let bytes = source_bytes(document)?;
        let rest = bytes
            .get(header::layout(bytes)?.insertion..)
            .ok_or_else(refused)?;
        let bytes = [body(tables)?.0, rest].concat();
        let story = Package::from_bytes_with_options(&bytes, document.options())?;
        if story.text() == document.text() && same_source_runs(document, &story) {
            Ok(story)
        } else {
            Err(refused())
        }
    }
}

/// Whether a story has the text of its document. The paragraph mark at the
/// end of a story is not part of the text.
fn same_text(document: &Package, text: &str) -> bool {
    let end = |text: &str| text.strip_suffix('\n').unwrap_or(text).len();
    let document = document.text();
    document.get(..end(document)) == text.get(..end(text))
}

/// The character format of the first run.
fn first(story: &Package) -> Option<&crate::Formatting> {
    story.body().runs().next().map(|run| run.format().raw())
}

fn same_look(a: &crate::Formatting, b: &crate::Formatting) -> bool {
    a.font_ref == b.font_ref
        && a.font_size == b.font_size
        && a.bold == b.bold
        && a.italic == b.italic
        && a.color_ref == b.color_ref
}

/// The content of the document of a story.
fn body(story: &Package) -> Result<(&[u8], &[u8]), Error> {
    let bytes = source_bytes(story)?;
    let head = header::layout(bytes)?.insertion;
    let bytes = bytes.strip_suffix(b"}").ok_or_else(refused)?;
    let (head, body) = bytes.split_at_checked(head).ok_or_else(refused)?;
    let kept = body
        .starts_with(KEPT)
        .then(|| body.iter().position(|b| *b == b'}'));
    let body = kept
        .flatten()
        .and_then(|end| body.get(end + 1..))
        .unwrap_or(body);
    Ok((head, body.strip_prefix(RESET).unwrap_or(body)))
}

/// The group that a token opens.
fn group_at<'a>(source: &'a Source<'_>, open: usize) -> Option<&'a Group> {
    let index = source
        .groups
        .binary_search_by_key(&open, |group| group.open);
    index.ok().and_then(|index| source.groups.get(index))
}

/// Where a new header or footer of a section goes: behind the section
/// controls, the headers and the footers that open the section.
fn opening(source: &Source<'_>, head: usize, start: Option<usize>) -> usize {
    let mut index = source
        .spans
        .partition_point(|span| span.start < start.unwrap_or(head));
    let mut at = start.unwrap_or(head);
    while let (Some(token), Some(span)) = (source.tokens.get(index), source.spans.get(index)) {
        match token {
            Token::OpenBrace => {
                let Some(group) = group_at(source, index) else {
                    break;
                };
                let after = source.bytes().get(span.end..).unwrap_or_default();
                if !(after.trim_ascii_start().starts_with(br"\*")
                    || group.word == b"info"
                    || group.word.starts_with(b"header")
                    || group.word.starts_with(b"footer"))
                    || group.word.starts_with(b"bkmk")
                    || group.word.starts_with(b"at")
                {
                    break;
                }
                index = group.close;
            },
            Token::Text(text) if text.trim().is_empty() => {
                index += 1;
                continue;
            },
            // The section break can stand in a group of its own.
            Token::CloseBrace if start.is_some() && index + 1 < source.tokens.len() => {},
            Token::Control(control)
                if !matches!(
                    control,
                    ControlWord::Pard
                        | ControlWord::Plain
                        | ControlWord::Par
                        | ControlWord::Line
                        | ControlWord::Tab
                        | ControlWord::Unicode(_)
                        | ControlWord::Page(_)
                        | ControlWord::Section
                        | ControlWord::InTable
                ) && crate::parser::control_symbol_text(control).is_none() => {},
            _ => break,
        }
        at = source.spans.get(index).map_or(at, |span| span.end);
        index += 1;
    }
    at
}

/// The part of the source that a removed story takes with it.
fn removal(source: &Source<'_>, id: StoryId, place: &Place, out: &mut Vec<Range<usize>>) {
    let bytes = source.bytes();
    let Some(group) = group_at(source, place.open) else {
        return;
    };
    let named = |index: usize| {
        matches!(source.tokens.get(index), Some(Token::Control(_)))
            .then(|| source.spans.get(index))
            .flatten()
            .map(|span| control_name(bytes.get(span.clone()).unwrap_or_default()))
    };
    let blank = |index: usize| matches!(source.tokens.get(index), Some(Token::Text(t)) if t.trim().is_empty() && !t.contains(' '));
    let mut before = group.open;
    match id {
        StoryId::HeaderFooter(..) => {},
        StoryId::Note(_) => {
            while before > 0 && blank(before - 1) {
                before -= 1;
            }
            let mut mark = before;
            while mark > 0
                && (blank(mark - 1)
                    || matches!(source.tokens.get(mark - 1), Some(Token::CloseBrace)))
            {
                mark -= 1;
            }
            let mark = mark.checked_sub(1).filter(|i| named(*i) == Some(b"chftn"));
            // A group that only holds the note goes with it.
            let outer = source
                .groups
                .iter()
                .rev()
                .find(|outer| outer.open < group.open && outer.close > group.close);
            if let Some(outer) = outer
                && outer.depth > 0
                && (outer.open + 1..outer.close).all(|i| {
                    (group.open..=group.close).contains(&i)
                        || Some(i) == mark
                        || blank(i)
                        || named(i).is_some_and(|name| {
                            crate::edit::destination_splice::is_character_format_control(name)
                        })
                })
            {
                out.push(outer.range.clone());
                return;
            }
            if let Some(span) = mark.and_then(|i| source.spans.get(i)) {
                out.push(span.clone());
            }
        },
        StoryId::Comment(_) => {
            let name = source.child_named(group, b"atnref");
            let name = name.map(|group| source.group_text(group));
            for other in &source.groups {
                if matches!(other.word.as_slice(), b"atrfstart" | b"atrfend")
                    && name.as_deref() == Some(source.group_text(other).as_str())
                {
                    out.push(other.range.clone());
                }
            }
            // The initials, the author and the mark precede the comment.
            while let Some(index) = before.checked_sub(1) {
                if named(index) == Some(b"chatn") {
                    if let Some(span) = source.spans.get(index) {
                        out.push(span.clone());
                    }
                    before = index;
                } else if blank(index) {
                    before = index;
                } else if let Some(other) = source.groups.iter().find(|g| {
                    g.close == index
                        && matches!(
                            g.word.as_slice(),
                            b"atnid" | b"atnauthor" | b"atntime" | b"atnicn" | b"atrfend"
                        )
                }) {
                    if other.word != b"atrfend" {
                        out.push(other.range.clone());
                    }
                    before = other.open;
                } else {
                    break;
                }
            }
        },
    }
    out.push(group.range.clone());
}

impl Edit {
    /// Publish changes of headers, footers, notes and comments. No other byte
    /// of the source changes, except the header tables, the switches for a
    /// first page and for facing pages, and the marks of a removed story.
    /// `tables` is the document whose header tables the others start from.
    ///
    /// # Errors
    /// Refuses protected documents, two changes of one story, conflicting
    /// staged work, limit violations and a result that does not read back.
    pub fn commit_stories(
        mut self,
        places: &StoryPlaces,
        updates: &[StoryUpdate<'_>],
        tables: Option<&Package>,
    ) -> Result<Commit, Error> {
        if !self.operations.is_empty() || !self.marks.is_empty() {
            return Err(Error::PatchConflict);
        }
        self.ensure_operation_room_for(updates.len())?;
        let package = self.source.clone();
        let bytes = source_bytes(&package)?;
        if places.package.source_bytes() != Some(bytes) {
            return Err(refused());
        }
        let mut edits: Vec<(Range<usize>, Vec<u8>)> = Vec::new();
        let mut expected: Vec<Vec<(HeaderFooterType, Option<&Package>, Option<usize>)>> = package
            .sections()
            .iter()
            .map(|section| {
                let stories = section.headers_footers.iter().enumerate();
                stories
                    .map(|(i, s)| (s.header_type, None, Some(i)))
                    .collect()
            })
            .collect();
        // A document without section controls has one section, which the model
        // only shows once a header or footer is there.
        if expected.is_empty() {
            expected.push(Vec::new());
        }
        let mut removed = Vec::new();
        let mut added = Vec::new();
        let old_head = bytes.get(..places.head).ok_or_else(refused)?;
        let head = match tables {
            Some(tables) => body(tables)?.0,
            None => old_head,
        };
        for (ordinal, update) in updates.iter().enumerate() {
            let (place, kind, document) = match update {
                StoryUpdate::Add(section, kind, document) => {
                    let list = expected
                        .get_mut(*section)
                        .ok_or(Error::DestinationOutOfRange("section"))?;
                    list.push((*kind, Some(document), None));
                    added.push((*section, *kind, *document));
                    (None, None, Some(*document))
                },
                StoryUpdate::Set(id, kind, document) => {
                    (Some((*id, places.place(*id)?)), *kind, *document)
                },
                StoryUpdate::Remove(id) => {
                    removed.push((*id, places.place(*id)?));
                    continue;
                },
            };
            let mut content = None;
            if let Some(document) = document {
                let body = body(document)?.1;
                self.charge_replacement(body.len())
                    .map_err(|e| e.at_update(ordinal))?;
                content = Some(body);
            }
            let Some((id, place)) = place else { continue };
            if let StoryId::HeaderFooter(section, story) = id {
                let list = expected.get_mut(section);
                let slot = list
                    .and_then(|list| list.get_mut(story))
                    .ok_or_else(refused)?;
                slot.0 = kind.unwrap_or(slot.0);
                slot.1 = document;
            }
            if let Some(kind) = kind {
                let name = control_name(bytes.get(place.word.clone()).unwrap_or_default()).len();
                edits.push((
                    place.word.start..place.word.start + 1 + name,
                    word(kind).as_bytes().to_vec(),
                ));
            }
            if let Some(content) = content
                && bytes.get(place.content.clone()) != Some(content)
            {
                edits.push((
                    place.content.clone(),
                    delimited(bytes, place.content.start, content),
                ));
            }
        }
        let resources = head != old_head;
        if edits.is_empty() && added.is_empty() && removed.is_empty() && !resources {
            return Ok(Commit::new(self.source, package, 0, Vec::new()));
        }
        ensure_changed_publication_allowed(&package)?;
        let mut facing = false;
        if !added.is_empty()
            || !removed.is_empty()
            || updates
                .iter()
                .any(|u| matches!(u, StoryUpdate::Set(_, Some(_), _)))
        {
            let mut wide = self.structure(updates, &added, &removed, &mut facing)?;
            wide.append(&mut edits);
            edits = wide;
        }
        if resources {
            edits.insert(0, (0..places.head, head.to_vec()));
        }
        // Edits at one offset keep their order.
        edits.sort_by_key(|(range, _)| range.start);
        let output = splice_body_ranges(bytes, &edits, package.limits())?;
        let next = Package::from_bytes_with_options(&output, package.options())?;
        for (id, _) in &removed {
            if let StoryId::HeaderFooter(section, story) = id
                && let Some(list) = expected.get_mut(*section)
            {
                list.retain(|(_, _, index)| *index != Some(*story));
            }
        }
        verify(&package, &next, &expected, updates)?;
        if facing && !next.model().print_layout_settings().facing_pages {
            return Err(refused());
        }
        Ok(Commit::new(self.source, next, updates.len(), Vec::new()))
    }

    /// The edits that need the tokens of the source.
    fn structure(
        &self,
        updates: &[StoryUpdate<'_>],
        added: &[(usize, HeaderFooterType, &Package)],
        removed: &[(StoryId, &Place)],
        facing: &mut bool,
    ) -> Result<Vec<(Range<usize>, Vec<u8>)>, Error> {
        let package = &self.source;
        let bytes = source_bytes(package)?;
        let owned = run_transport(bytes)?;
        let view = match &owned {
            Some(view) => view.as_str(),
            None => std::str::from_utf8(bytes).map_err(|_| MOVED)?,
        };
        let arena = Bump::new();
        let source = Source::new(package, view, &arena)?;
        let mut edits: Vec<(Range<usize>, Vec<u8>)> = Vec::new();
        let kinds = added.iter().map(|(section, kind, _)| (*section, *kind));
        let kinds = kinds.chain(updates.iter().filter_map(|update| match update {
            StoryUpdate::Set(StoryId::HeaderFooter(section, _), Some(kind), _) => {
                Some((*section, *kind))
            },
            _ => None,
        }));
        let mut titles = Vec::new();
        for (section, kind) in kinds {
            use HeaderFooterType as T;
            let first = matches!(kind, T::HeaderFirst | T::FooterFirst);
            *facing |= matches!(kind, T::HeaderLeft | T::FooterLeft);
            if first
                && !titles.contains(&section)
                && package
                    .sections()
                    .get(section)
                    .is_none_or(|s| !s.properties.title_page)
            {
                titles.push(section);
            }
        }
        *facing &= !package.model().print_layout_settings().facing_pages;
        if *facing {
            let layout = header::layout(view.as_bytes())?;
            let at = layout.group.map_or(layout.insertion, |group| group.end);
            edits.push((at..at, delimiter(view.as_bytes(), at, r"\facingp")));
        }
        let (starts, regions) = if added.is_empty() && titles.is_empty() {
            Default::default()
        } else {
            (
                section::starts(package, &source)?,
                section::regions(package, &source)?,
            )
        };
        let head = header::layout(view.as_bytes())?.insertion;
        let start = |section: usize| match section {
            0 => Ok(None),
            _ => starts
                .get(section)
                .copied()
                .flatten()
                .map(Some)
                .ok_or_else(refused),
        };
        for section in titles {
            let mut splices = Vec::new();
            let values = [SectionValue::TitlePage(true)];
            if regions.get(section).is_some_and(|region| {
                section::section_splices(&source, region, &values, &mut splices).is_ok()
            }) {
                edits.extend(splices.into_iter().map(|s| (s.range, s.bytes.into_bytes())));
            } else {
                let at = opening(&source, head, start(section)?);
                edits.push((at..at, delimiter(view.as_bytes(), at, r"\titlepg")));
            }
        }
        for (section, kind, document) in added {
            let at = opening(&source, head, start(*section)?);
            let mut group = format!("{{{} ", word(*kind)).into_bytes();
            group.extend_from_slice(body(document)?.1);
            group.push(b'}');
            edits.push((at..at, group));
        }
        if !removed.is_empty() {
            let mut ranges = Vec::new();
            for (id, place) in removed {
                removal(&source, *id, place, &mut ranges);
            }
            ranges.sort_by_key(|range| range.start);
            ranges.dedup();
            let spaces = inline::delimiters(view.as_bytes(), &ranges);
            edits.extend(ranges.into_iter().enumerate().map(|(i, range)| {
                (
                    range,
                    if spaces.contains(&i) {
                        b" ".to_vec()
                    } else {
                        Vec::new()
                    },
                )
            }));
        }
        if owned.is_some() {
            edits.sort_by_key(|(range, _)| range.start);
            byte_offsets(
                view,
                edits
                    .iter_mut()
                    .flat_map(|(range, _)| [&mut range.start, &mut range.end]),
            )?;
        }
        Ok(edits)
    }
}

/// `control` with a delimiter where the next byte needs one.
fn delimiter(bytes: &[u8], at: usize, control: &str) -> Vec<u8> {
    let next = bytes.get(at);
    let space = next.is_some_and(|b| b.is_ascii_alphanumeric() || matches!(b, b' ' | b'-'));
    [control, if space { " " } else { "" }]
        .concat()
        .into_bytes()
}

/// `content` for a place behind a control word.
fn delimited(bytes: &[u8], at: usize, content: &[u8]) -> Vec<u8> {
    let word = at.checked_sub(1).and_then(|i| bytes.get(i));
    let space = word.is_some_and(u8::is_ascii_alphanumeric)
        && content
            .first()
            .is_some_and(|b| b.is_ascii_alphanumeric() || matches!(b, b' ' | b'-'));
    let space: &[u8] = if space { b" " } else { b"" };
    [space, content].concat()
}

type Story<'a> = (HeaderFooterType, Option<&'a Package>, Option<usize>);

/// Check that only the named stories changed, each as its document reads.
fn verify(
    old: &Package,
    new: &Package,
    expected: &[Vec<Story<'_>>],
    updates: &[StoryUpdate<'_>],
) -> Result<(), Error> {
    let valid = old.text() == new.text()
        && old.paragraph_count() == new.paragraph_count()
        && same_source_runs(old, new)
        && old.tables().len() == new.tables().len()
        && match old.sections().len() {
            0 => new.sections().len() <= 1,
            count => new.sections().len() == count,
        };
    if !valid {
        return Err(refused());
    }
    for (i, after) in new.sections().iter().enumerate() {
        let stories = expected.get(i).ok_or_else(refused)?;
        let Some(before) = old.sections().get(i) else {
            // The section that the first header or footer made.
            if stories.len() != after.headers_footers.len()
                || !stories.iter().zip(&after.headers_footers).all(
                    |((kind, document, _), story)| {
                        *kind == story.header_type
                            && document.is_some_and(|document| same_text(document, &story.text()))
                    },
                )
            {
                return Err(refused());
            }
            continue;
        };
        let mut properties = before.properties.clone();
        properties.title_page |= after.properties.title_page
            && stories.iter().any(|(kind, _, _)| {
                matches!(
                    kind,
                    HeaderFooterType::HeaderFirst | HeaderFooterType::FooterFirst
                )
            });
        let same = stories.len() == after.headers_footers.len()
            && properties == after.properties
            && stories.iter().zip(&after.headers_footers).all(
                |((kind, document, index), story)| {
                    *kind == story.header_type
                        && match (document, index) {
                            (Some(document), _) => same_text(document, &story.text()),
                            (None, Some(index)) => {
                                before.headers_footers.get(*index).is_some_and(|held| {
                                    held.paragraphs.len() == story.paragraphs.len()
                                        && held.paragraphs.iter().zip(&story.paragraphs).all(
                                            |(a, b)| {
                                                a.text == b.text
                                                    && a.formatting == b.formatting
                                                    && a.paragraph == b.paragraph
                                            },
                                        )
                                })
                            },
                            (None, None) => false,
                        }
                },
            );
        if !same {
            return Err(refused());
        }
    }
    // What a note or a comment holds now, or nothing if it is removed.
    let change = |id: StoryId| {
        updates.iter().find_map(|update| match update {
            StoryUpdate::Set(other, _, document) if *other == id => Some(*document),
            StoryUpdate::Remove(other) if *other == id => Some(None),
            _ => None,
        })
    };
    let mut notes = new.notes().iter();
    for (i, note) in old.notes().iter().enumerate() {
        let text = match change(StoryId::Note(i)) {
            Some(None) => continue,
            Some(Some(document)) => document.text(),
            None => &note.content,
        };
        if notes.next().is_none_or(|n| {
            n.content.trim_end_matches('\n') != text.trim_end_matches('\n')
                || n.is_footnote != note.is_footnote
                || n.position != note.position
        }) {
            return Err(refused());
        }
    }
    let mut comments = new.annotations().iter();
    for (i, comment) in old.annotations().iter().enumerate() {
        let text = match change(StoryId::Comment(i)) {
            Some(None) => continue,
            Some(Some(document)) => document.text(),
            None => &comment.text,
        };
        if comments
            .next()
            .is_none_or(|c| c.text.trim() != text.trim() || c.author != comment.author)
        {
            return Err(refused());
        }
    }
    if notes.next().is_some() || comments.next().is_some() {
        return Err(refused());
    }
    Ok(())
}
