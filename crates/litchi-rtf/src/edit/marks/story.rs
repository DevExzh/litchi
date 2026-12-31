//! Headers, footers and notes edited as documents of their own.
//!
//! The content of a story, behind the header tables of its document, is a
//! small RTF document. Every edit of a body therefore works on a story, and
//! the result replaces the bytes between the braces of the story. Fonts and
//! colors that the edit adds go to the tables of the whole document.

mod cell;
mod reference;

use super::{Bump, Error, Group, Package, Source, control_name, inline, section};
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

const MOVED: Error = Error::unsupported_source("cannot isolate the RTF header, footer or note");

#[cold]
#[inline(never)]
fn refused() -> Error {
    MOVED
}

/// A text story beside the body.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum StoryId {
    /// A header or footer: its section and its place in that section.
    HeaderFooter(usize, usize),
    /// A footnote or endnote.
    Note(usize),
}

/// The bytes between the braces of a story, and the text that they hold.
pub type StoryContent<'a> = (&'a [u8], &'a str);

/// One change of a story.
#[derive(Debug)]
pub enum StoryUpdate<'a> {
    /// Add a header or footer behind those of a section.
    Add(usize, HeaderFooterType, StoryContent<'a>),
    /// Replace the kind of a header or footer, or the content of a story.
    Set(StoryId, Option<HeaderFooterType>, Option<StoryContent<'a>>),
    /// Remove a header or footer, or a note with its reference.
    Remove(StoryId),
}

/// Where the stories of a package are in its source.
#[derive(Debug, Clone)]
pub struct StoryPlaces {
    package: Package,
    /// The end of the header tables.
    head: usize,
    /// The group with the highest font, color and list numbers, if the tables do
    /// not have them.
    kept: Vec<u8>,
    /// The headers and footers, and the notes, or nothing if the source does
    /// not agree with the model.
    groups: [Option<Vec<Place>>; 2],
    /// Where the switch for facing pages goes, if it is not set.
    facing: Option<usize>,
    /// For each section, where a new header goes.
    sections: Vec<Option<usize>>,
    /// The section and the end of each `\sectd` that starts the settings of
    /// its section again. A switch for the first page has to follow it.
    resets: Vec<(usize, usize)>,
    /// The header controls that a story is read with, without the tables.
    controls: Vec<u8>,
    cells: Vec<(crate::model::provenance::CellKey, cell::Place)>,
}

type Splice = (Range<usize>, Vec<u8>);

/// The control word and the content of a story, then its mark and the group
/// that go when it is removed.
type Place = [Range<usize>; 4];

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

/// The section, the kind and the text of a story. Notes follow the last
/// section and have no kind.
type Story = (usize, Option<HeaderFooterType>, String);

/// The headers and footers in source order, then the notes.
fn stories(package: &Package) -> Vec<Option<Story>> {
    let mut stories = Vec::new();
    for (index, section) in package.sections().iter().enumerate() {
        for (i, story) in section.headers_footers.iter().enumerate() {
            stories.push(
                package
                    .editable_header(index, i)
                    .map(|text| (index, Some(story.header_type), text)),
            );
        }
    }
    for index in 0..package.notes().len() {
        stories.push(
            package
                .note_paragraph_text(index)
                .map(|text| (usize::MAX, None, text.to_owned())),
        );
    }
    stories
}

/// Translate offsets of the text of a source, in any order, to its bytes.
fn translate(view: &str, offsets: &mut [&mut usize]) -> Result<(), Error> {
    let mut from: Vec<usize> = offsets.iter().map(|offset| **offset).collect();
    from.sort_unstable();
    let mut to = from.clone();
    byte_offsets(view, to.iter_mut())?;
    for offset in offsets {
        let index = from.partition_point(|held| *held < **offset);
        **offset = *to.get(index).ok_or_else(refused)?;
    }
    Ok(())
}

/// The content of a story group, without the word that makes a note an endnote.
fn content(source: &Source<'_>, group: &Group) -> Range<usize> {
    let bytes = source.bytes();
    let end = group.range.end.saturating_sub(1);
    let mut start = group.word_span.end;
    let rest = bytes.get(start..end).unwrap_or_default();
    let trimmed = rest.trim_ascii_start();
    if trimmed.starts_with(br"\ftnalt") {
        start += rest.len() - trimmed.len() + br"\ftnalt".len();
    }
    if bytes.get(start) == Some(&b' ') && bytes.get(start - 1) != Some(&b' ') {
        start += 1;
    }
    start.min(end)..end
}

impl StoryPlaces {
    /// Whether the selected header or footer has a table of its own.
    #[must_use]
    pub fn has_table(package: &Package, section: usize, story: usize) -> bool {
        package
            .model()
            .text_provenance()
            .story_tables
            .binary_search(&(section, story))
            .is_ok()
    }

    /// Locate the stories of a package.
    ///
    /// # Errors
    /// Refuses a package without an uncompressed source.
    pub fn new(package: &Package) -> Result<Self, Error> {
        Self::locate(package, false)
    }

    /// Locate the top-level table cells for paragraph and run access.
    ///
    /// # Errors
    /// Returns an error if the RTF source cannot be indexed.
    pub fn for_cells(package: &Package) -> Result<Self, Error> {
        Self::locate(package, true)
    }

    fn locate(package: &Package, include_cells: bool) -> Result<Self, Error> {
        let bytes = source_bytes(package)?;
        let layout = header::layout(bytes)?;
        let head = layout.insertion;
        let tables = [bytes.get(..head).unwrap_or_default(), b"}"].concat();
        let head_layout = header::layout(&tables)?;
        let mut kept = Vec::new();
        if layout.next_font > head_layout.next_font
            || layout.next_color > package.colors().len().max(1)
            || layout.list_refs.len() > head_layout.list_refs.len()
        {
            let (font, color) = (layout.next_font - 1, layout.next_color - 1);
            kept.extend_from_slice(KEPT);
            kept.extend_from_slice(format!(r"\f{font}\cf{color}").as_bytes());
            // Keep unresolved references from other stories reserved while
            // planning the isolated document. This group never gets published.
            for id in layout.list_refs.difference(&head_layout.list_refs) {
                kept.extend_from_slice(format!(r"\ls{id}").as_bytes());
            }
            kept.push(b'}');
        }
        let owned = run_transport(bytes)?;
        let view = match &owned {
            Some(view) => view.as_str(),
            None => std::str::from_utf8(bytes).map_err(|_| MOVED)?,
        };
        let arena = Bump::new();
        let source = Source::new(package, view, &arena)?;
        let mut headers = Vec::new();
        for section in package.sections() {
            headers.extend(
                section
                    .headers_footers
                    .iter()
                    .map(|story| story.header_type),
            );
        }
        let mut lists: [Vec<Place>; 2] = [Vec::new(), Vec::new()];
        let mut valid = true;
        for (index, group) in source.groups.iter().enumerate() {
            let name = group.word.as_slice();
            let note = matches!(name, b"footnote" | b"endnote");
            if !note && !name.starts_with(b"header") && !name.starts_with(b"footer") {
                continue;
            }
            let [headings, notes] = &mut lists;
            let (list, (mark, whole)) = if note {
                (notes, removal(&source, index, group))
            } else {
                let kind = headers.get(headings.len());
                valid &= kind.and_then(|kind| word(*kind).as_bytes().get(1..)) == Some(name);
                (headings, (0..0, group.range.clone()))
            };
            let word = group.word_span.clone();
            list.push([word, content(&source, group), mark, whole]);
        }
        let layout = header::layout(view.as_bytes())?;
        let mut facing = None;
        if !package.model().print_layout_settings().facing_pages {
            let end = layout.group.as_ref().map(|group| group.end);
            facing = Some(end.unwrap_or(layout.insertion));
        }
        let starts = section::starts(package, &source);
        let mut sections = Vec::new();
        for index in 0..package.sections().len().max(1) {
            let start = starts.get(index).copied().flatten().filter(|_| index > 0);
            let at =
                (index == 0 || start.is_some()).then(|| opening(&source, layout.insertion, start));
            sections.push(at);
        }
        let defaults =
            section::controls(&source, |word| matches!(word, ControlWord::SectionDefault));
        let mut resets = Vec::new();
        let (mut section, mut next) = (0, 1);
        for reset in defaults {
            while let Some(start) = starts.get(next)
                && start.is_none_or(|start| start <= reset.start)
            {
                // A section without a place belongs to the one before it.
                section = if start.is_some() { next } else { section };
                next += 1;
            }
            let at: Option<usize> = sections.get(section).copied().flatten();
            if at.is_some_and(|at| reset.start >= at) {
                resets.push((section, reset.end));
            }
        }
        let controls = controls(&source, layout.insertion);
        let mut cells = if include_cells {
            cell::locate(package, &source)?
        } else {
            Vec::new()
        };
        if owned.is_some() {
            let mut offsets: Vec<&mut usize> = Vec::new();
            for list in &mut lists {
                for place in list {
                    for range in place {
                        offsets.push(&mut range.start);
                        offsets.push(&mut range.end);
                    }
                }
            }
            for at in &mut sections {
                offsets.extend(at);
            }
            for (_, p) in &mut cells {
                for range in [&mut p.range, &mut p.mark] {
                    offsets.extend([&mut range.start, &mut range.end]);
                }
            }
            offsets.extend(&mut facing);
            offsets.extend(resets.iter_mut().map(|(_, at)| at));
            translate(view, &mut offsets)?;
        }
        valid &= headers.len() == lists[0].len();
        let [headers, notes] = lists;
        let same = notes.len() == package.notes().len();
        Ok(Self {
            package: package.clone(),
            head,
            kept,
            groups: [valid.then_some(headers), same.then_some(notes)],
            facing,
            sections,
            resets,
            controls,
            cells,
        })
    }

    /// The number of a story among all of them, and its place.
    fn place(&self, id: StoryId) -> Result<(usize, &Place), Error> {
        let sections = self.package.sections().iter();
        let (list, earlier, index) = match id {
            StoryId::HeaderFooter(section, story) => {
                let earlier = sections.take(section).map(|s| s.headers_footers.len());
                let index = earlier.sum::<usize>() + story;
                (0, 0, index)
            },
            StoryId::Note(index) => {
                let headers = sections.map(|s| s.headers_footers.len()).sum();
                (1, headers, index)
            },
        };
        let list = self.groups.get(list).and_then(Option::as_ref);
        let place = list.and_then(|list| list.get(index)).ok_or_else(refused)?;
        Ok((earlier + index, place))
    }

    /// The document of a story. It has the header tables of `tables`, which
    /// can be the edited document of another story.
    ///
    /// # Errors
    /// Refuses a story that does not read the same on its own.
    pub fn document(&self, id: StoryId, tables: Option<&Package>) -> Result<Package, Error> {
        let content = self.source(id)?;
        self.checked(id, self.assemble(content, tables)?)
    }

    /// The document of a story for reading. It shares the header tables of
    /// the whole document and cannot be edited or saved. Use [Self::document]
    /// to obtain a self-contained package.
    ///
    /// # Errors
    /// Refuses a story that does not read the same on its own.
    pub fn view(&self, id: StoryId) -> Result<Package, Error> {
        let story = [&self.controls, RESET, self.source(id)?, b"}"].concat();
        self.checked(id, Package::with_tables(&story, &self.package)?)
    }

    pub(in crate::edit) fn original(&self, id: StoryId) -> Result<(&Package, Range<usize>), Error> {
        Ok((&self.package, self.place(id)?.1[1].clone()))
    }

    /// The bytes between the braces of a story.
    fn source(&self, id: StoryId) -> Result<&[u8], Error> {
        let content = source_bytes(&self.package)?.get(self.place(id)?.1[1].clone());
        content.ok_or_else(refused)
    }

    /// Refuse a document that does not read like the story it is made of.
    fn checked(&self, id: StoryId, story: Package) -> Result<Package, Error> {
        let (text, look) = match id {
            StoryId::HeaderFooter(section, index) => {
                let model = self.package.sections().get(section);
                let model = model.and_then(|s| s.headers_footers.get(index));
                let model = model.ok_or_else(refused)?;
                // A flat story can take its formatting from a table cell.
                // Compare only a run shared by both views of the story.
                let look = model
                    .paragraphs
                    .iter()
                    .enumerate()
                    .find(|(_, p)| !p.text.is_empty())
                    .filter(|(i, p)| {
                        self.package.header_paragraph_text(section, index, *i)
                            == Some(p.text.as_ref())
                    });
                (
                    self.package
                        .editable_header(section, index)
                        .ok_or_else(refused)?
                        .into(),
                    look.map(|(_, p)| &p.formatting),
                )
            },
            StoryId::Note(index) => {
                let note = self.package.notes().get(index).ok_or_else(refused)?;
                let text = self
                    .package
                    .note_paragraph_text(index)
                    .ok_or_else(refused)?;
                (
                    std::borrow::Cow::from(text),
                    (text == note.content).then_some(&note.formatting),
                )
            },
        };
        let first = story.body().runs().next().map(|run| run.format().raw());
        let same = first.zip(look).is_none_or(|(a, b)| {
            a.font_ref == b.font_ref
                && a.font_size == b.font_size
                && a.bold == b.bold
                && a.italic == b.italic
                && a.color_ref == b.color_ref
        });
        if same && same_text(&text, story.text()) {
            Ok(story)
        } else if !story.revisions().is_empty() {
            Err(Error::unsupported_source(
                "tracked changes affect the story text, accept or reject them in Word before formatting it",
            ))
        } else {
            Err(refused())
        }
    }

    /// The document of a story, which can read differently than the story.
    ///
    /// # Errors
    /// Refuses a story without a place in the source.
    pub fn isolate(&self, id: StoryId, tables: Option<&Package>) -> Result<Package, Error> {
        let bytes = source_bytes(&self.package)?;
        let content = bytes.get(self.place(id)?.1[1].clone());
        self.assemble(content.ok_or_else(refused)?, tables)
    }

    /// The document of a story with this content.
    ///
    /// # Errors
    /// Refuses content that does not parse.
    pub fn assemble(&self, content: &[u8], tables: Option<&Package>) -> Result<Package, Error> {
        let head = body(tables.unwrap_or(&self.package))?.0;
        let story = [head, &self.kept, RESET, content, b"}"].concat();
        Ok(Package::from_bytes_with_options(
            &story,
            self.package.options(),
        )?)
    }

    /// The content of the document of a story.
    ///
    /// # Errors
    /// Refuses a document without an uncompressed source.
    pub fn content(document: &Package) -> Result<StoryContent<'_>, Error> {
        Ok((body(document)?.1, document.text()))
    }
}

/// The controls that a document gives before its body, and the groups with its
/// default formatting, without the header tables.
fn controls(source: &Source<'_>, head: usize) -> Vec<u8> {
    let bytes = source.bytes();
    let mut out = Vec::new();
    let mut groups = source.groups.iter().filter(|group| group.depth == 1);
    let mut index = 0;
    while let Some(span) = source.spans.get(index).filter(|span| span.start < head) {
        let mut span = span.clone();
        if index > 0 && matches!(source.tokens.get(index), Some(Token::OpenBrace)) {
            let Some(group) = groups.find(|group| group.open == index) else {
                break;
            };
            index = group.close;
            span = if matches!(group.word.as_slice(), b"defchp" | b"defpap") {
                group.range.clone()
            } else {
                0..0
            };
        }
        out.extend_from_slice(bytes.get(span).unwrap_or_default());
        index += 1;
    }
    out
}

/// Whether a text of the model is this text of a document. The document can
/// have one more paragraph mark, which ends the last paragraph.
fn same_text(model: &str, document: &str) -> bool {
    let end = document.strip_prefix(model);
    end.is_some_and(|end| matches!(end, "" | "\n"))
}

/// The content of the document of a story.
fn body(story: &Package) -> Result<(&[u8], &[u8]), Error> {
    let bytes = source_bytes(story)?;
    let head = header::layout(bytes)?.insertion;
    // Line ends can follow the last brace of a source.
    let end = bytes.iter().rposition(|b| *b == b'}').ok_or_else(refused)?;
    let bytes = bytes.get(..end).unwrap_or_default();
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

/// The mark of a removed note, if it stays outside the group of the second
/// range: the group around both if that holds nothing else.
fn removal(source: &Source<'_>, index: usize, group: &Group) -> (Range<usize>, Range<usize>) {
    let blank = |index: usize| matches!(source.tokens.get(index), Some(Token::Text(t)) if t.trim().is_empty() && !t.contains(' '));
    let mut mark = group.open;
    while mark > 0
        && (blank(mark - 1) || matches!(source.tokens.get(mark - 1), Some(Token::CloseBrace)))
    {
        mark -= 1;
    }
    let name = |index: usize| match (source.tokens.get(index), source.spans.get(index)) {
        (Some(Token::Control(_)), Some(span)) => {
            control_name(source.bytes().get(span.clone()).unwrap_or_default())
        },
        _ => b"",
    };
    let mark = mark.checked_sub(1).filter(|i| name(*i) == b"chftn");
    // A group between the two would be content.
    let outer = index.checked_sub(1).and_then(|i| source.groups.get(i));
    let outer = outer.filter(|outer| outer.depth > 0 && outer.close > group.close);
    if let Some(outer) = outer
        && (outer.open + 1..outer.close).all(|i| {
            (group.open..=group.close).contains(&i)
                || Some(i) == mark
                || blank(i)
                || LOOK.contains(&name(i))
        })
    {
        return (0..0, outer.range.clone());
    }
    let mark = mark.and_then(|i| source.spans.get(i)).cloned();
    (mark.unwrap_or(0..0), group.range.clone())
}

/// What Word, LibreOffice and this library format the mark of a note with.
static LOOK: &[&[u8]] = &[
    b"super",
    b"nosupersub",
    b"up",
    b"cs",
    b"fs",
    b"afs",
    b"f",
    b"af",
    b"fcs",
    b"cf",
    b"b",
    b"ab",
    b"i",
    b"ai",
    b"ul",
    b"ulnone",
    b"lang",
    b"langfe",
    b"langnp",
    b"langfenp",
    b"noproof",
    b"ltrch",
    b"rtlch",
    b"loch",
    b"hich",
    b"dbch",
    b"plain",
    b"insrsid",
    b"charrsid",
    b"kerning",
];

/// Insert an edit in source order. Edits at one offset keep their order.
#[inline(never)]
fn put(edits: &mut Vec<Splice>, range: &Range<usize>, after: Vec<u8>) {
    if !range.is_empty() || !after.is_empty() {
        let at = edits.partition_point(|(held, _)| held.start <= range.start);
        edits.insert(at, (range.clone(), after));
    }
}

impl Edit {
    /// Publish changes of headers, footers and notes. No other byte of the
    /// source changes, except the header tables, the switches for a first
    /// page and for facing pages, and the marks of a removed note. `tables`
    /// is the document whose header tables the contents need.
    ///
    /// # Errors
    /// Refuses protected documents, conflicting staged work, limit violations
    /// and a result that does not read back.
    pub fn commit_stories(
        mut self,
        places: &StoryPlaces,
        updates: &[StoryUpdate<'_>],
        tables: Option<&Package>,
    ) -> Result<Commit, Error> {
        use HeaderFooterType as T;
        if !self.operations.is_empty() || !self.marks.is_empty() {
            return Err(Error::PatchConflict);
        }
        self.ensure_operation_room_for(updates.len())?;
        let package = self.source.clone();
        let bytes = source_bytes(&package)?;
        if places.package.source_bytes() != Some(bytes) {
            return Err(refused());
        }
        let mut edits: Vec<Splice> = Vec::new();
        let mut expected = stories(&package);
        let mut added = Vec::new();
        let mut removed = Vec::new();
        let old_head = bytes.get(..places.head).ok_or_else(refused)?;
        if let Some(tables) = tables {
            let head = body(tables)?.0;
            if head != old_head {
                put(&mut edits, &(0..places.head), head.to_vec());
            }
        }
        let mut titles = Vec::new();
        let mut facing = None;
        for (ordinal, update) in updates.iter().enumerate() {
            let (id, kind, content) = match update {
                StoryUpdate::Add(_, kind, content) => (None, Some(*kind), Some(content)),
                StoryUpdate::Set(id, kind, content) => (Some(*id), *kind, content.as_ref()),
                StoryUpdate::Remove(id) => {
                    let (index, [.., mark, group]) = places.place(*id)?;
                    for range in [mark, group] {
                        put(&mut removed, range, Vec::new());
                    }
                    *expected.get_mut(index).ok_or_else(refused)? = None;
                    continue;
                },
            };
            if let Some((content, _)) = content {
                self.charge_replacement(content.len())
                    .map_err(|e| e.at_update(ordinal))?;
            }
            let section = match update {
                StoryUpdate::Add(section, ..) => *section,
                _ => match id {
                    Some(StoryId::HeaderFooter(section, _)) => section,
                    _ => usize::MAX,
                },
            };
            let at = places.sections.get(section).copied().flatten();
            if matches!(kind, Some(T::HeaderFirst | T::FooterFirst)) && !titles.contains(&section) {
                titles.push(section);
                let held = package.sections().get(section);
                if !held.is_some_and(|section| section.properties.title_page) {
                    let at = at.ok_or_else(refused)?;
                    let resets = places.resets.iter().filter(|(i, _)| *i == section);
                    for at in std::iter::once(at).chain(resets.map(|(_, at)| *at)) {
                        put(&mut edits, &(at..at), delimiter(bytes, at, r"\titlepg"));
                    }
                }
            }
            if matches!(kind, Some(T::HeaderLeft | T::FooterLeft)) {
                facing = places.facing;
            }
            let Some(id) = id else {
                let (Some(kind), Some((content, text))) = (kind, content) else {
                    continue;
                };
                let at = at.ok_or_else(refused)?;
                let group = [b"{", word(kind).as_bytes(), b" ", content, b"}"].concat();
                put(&mut edits, &(at..at), group);
                added.push((section, Some(kind), (*text).to_owned()));
                continue;
            };
            let (index, [name, place, ..]) = places.place(id)?;
            let slot = expected.get_mut(index).and_then(Option::as_mut);
            let slot = slot.ok_or_else(refused)?;
            if let Some(kind) = kind {
                let held = bytes.get(name.clone()).unwrap_or_default();
                let end = name.start + 1 + control_name(held).len();
                put(&mut edits, &(name.start..end), word(kind).into());
                slot.1 = Some(kind);
            }
            if let Some((content, text)) = content {
                let mut content = content.to_vec();
                if slot.1.is_none() {
                    reference::retain(
                        &package,
                        bytes.get(place.clone()).ok_or_else(refused)?,
                        &mut content,
                    )?;
                }
                let mut expected_text = *text;
                // The end of a note ends its last paragraph.
                if slot.1.is_none() && !slot.2.ends_with('\n') {
                    // Word closes the groups of the text after the mark.
                    let end = content
                        .iter()
                        .rposition(|b| !matches!(b, b'}' | b'\r' | b'\n'))
                        .map_or(0, |at| at + 1);
                    let open = content.get(..end).unwrap_or_default();
                    let open = open.strip_suffix(b" ").unwrap_or(open);
                    if let Some(kept) = open.strip_suffix(br"\par")
                        && kept.iter().rev().take_while(|&&b| b == b'\\').count() % 2 == 0
                    {
                        let start = kept.len();
                        content.drain(start..end);
                        expected_text = text.strip_suffix('\n').unwrap_or(text);
                    }
                }
                let before = bytes.get(..place.start).and_then(<[u8]>::last);
                if before.is_some_and(u8::is_ascii_alphanumeric)
                    && !matches!(content.first(), None | Some(b'\\' | b'{'))
                {
                    content.insert(0, b' ');
                }
                put(&mut edits, place, content);
                slot.2 = expected_text.to_owned();
            }
        }
        if let Some(at) = facing {
            put(&mut edits, &(at..at), delimiter(bytes, at, r"\facingp"));
        }
        let removed: Vec<_> = removed.into_iter().map(|(range, _)| range).collect();
        let spaces = inline::delimiters(bytes, &removed);
        for (i, range) in removed.iter().enumerate() {
            let space: &[u8] = if spaces.contains(&i) { b" " } else { b"" };
            put(&mut edits, range, space.into());
        }
        edits.retain(|(range, after)| bytes.get(range.clone()) != Some(after));
        if edits.is_empty() {
            return Ok(Commit::new(self.source, package, 0, Vec::new()));
        }
        ensure_changed_publication_allowed(&package)?;
        let output = splice_body_ranges(bytes, &edits, package.limits())?;
        let next = Package::from_bytes_with_options(&output, package.options())?;
        if let Some(tables) = tables
            && (tables.list_overrides() != next.list_overrides() || tables.lists() != next.lists())
        {
            return Err(refused());
        }
        let found = stories(&next);
        let mut held: Vec<Story> = expected.into_iter().flatten().collect();
        for story in added {
            held.insert(held.partition_point(|h| h.0 <= story.0), story);
        }
        let kept = package.text() == next.text()
            && package.paragraph_count() == next.paragraph_count()
            && same_source_runs(&package, &next)
            && body_tables(&package) == body_tables(&next);
        if !kept {
            return Err(refused());
        }
        let placed = (facing.is_none() || next.model().print_layout_settings().facing_pages)
            && titles.iter().all(|i| {
                let section = next.sections().get(*i);
                section.is_some_and(|section| section.properties.title_page)
            })
            && package.sections().iter().enumerate().all(|(i, section)| {
                let mut before = section.properties.clone();
                before.title_page |= titles.contains(&i);
                match next.sections().get(i) {
                    Some(section) => section.properties == before,
                    // Without section controls, only its headers make a section.
                    None => next.sections().is_empty() && package.sections().len() == 1,
                }
            })
            && found.len() == held.len()
            && found.iter().zip(&held).all(|(found, b)| {
                let a = found.as_ref();
                a.is_some_and(|a| a.0 == b.0 && a.1 == b.1)
            });
        if !placed {
            return Err(Error::unsupported_source(
                "a section of the RTF document has no settings of its own, so the header or footer would take effect in another section; save the document with Word first",
            ));
        }
        if found.iter().zip(&held).any(|(item, expected)| {
            item.as_ref()
                .is_none_or(|held| !same_text(&held.2, &expected.2))
        }) {
            return Err(Error::unsupported_source(
                "the edited story reads back with different text or paragraph breaks, edit its runs separately",
            ));
        }
        Ok(Commit::new(self.source, next, updates.len(), Vec::new()))
    }
}

/// The number of tables in the body. Those of headers and footers are beside it.
fn body_tables(package: &Package) -> usize {
    let tables = 0..package.tables().len();
    tables
        .filter(|table| package.table_replay_position(*table).is_some())
        .count()
}

/// `control` with a delimiter where the next byte needs one.
pub(super) fn delimiter(bytes: &[u8], at: usize, control: &str) -> Vec<u8> {
    let next = bytes.get(at);
    let space = next.is_some_and(|b| b.is_ascii_alphanumeric() || matches!(b, b' ' | b'-'));
    [control, if space { " " } else { "" }]
        .concat()
        .into_bytes()
}
