//! Field instructions, bookmarks, paragraph tab stops and section page
//! setup by source splicing.
//!
//! Each staged mark names an entry of the source's native collections
//! (`fields()`, `bookmarks()`, a body paragraph, `sections()`). The commit
//! tokenizes the exact source once, finds the control words or destination
//! groups that spell the entry, and splices only those bytes: a field's
//! `\fldinst` content, a bookmark's `\bkmkstart`/`\bkmkend` groups, a
//! paragraph's `\tx`/`\tb` controls with their alignment and leader
//! controls, a section's `\pgwsxn`-family controls. Every other byte keeps
//! its source spelling.
//!
//! RTF state is positional, so the candidate is reparsed with the source's
//! open policy and must read back exactly as expected: the edited entries
//! changed as staged, and the body text, every paragraph's properties and
//! runs, every table, field, bookmark and section, and the opaque content
//! unchanged otherwise. Anything else is a typed refusal.

pub(super) mod inline;
pub(super) mod picture;
pub(super) mod story;

use std::ops::Range;

use bumpalo::Bump;

use super::{Change, Commit, Error, Package};
use crate::TabStop;
use crate::lexer::{Lexer, Token};
mod tabs;
use tabs::tab_splices;

/// The most marks one edit stages.
pub(super) const MAX_MARKS: usize = 4_096;

mod section;
pub use section::SectionValue;
use section::section_splices;

impl super::Edit {
    fn stage_mark(&mut self, mark: Mark) -> Result<&mut Self, Error> {
        if !self.operations.is_empty() {
            return Err(Error::unsupported_operation(
                "body splices and retained-destination edits cannot compose safely",
            ));
        }
        admit(&self.source, &self.marks, &mark)?;
        self.charge_replacement(mark.replacement_bytes())?;
        self.marks.push(mark);
        Ok(self)
    }

    /// Stages replacement of the instruction of field `field` (an index
    /// into [`Package::fields`]): the `\fldinst` group's text becomes
    /// `instruction`, and the field's result and every other byte keep
    /// their source spelling.
    ///
    /// # Errors
    /// Returns an error for an index past the fields, an empty or
    /// control-character instruction, a second edit of the same field,
    /// staged body work, or finite limits.
    pub fn set_field_instruction(
        &mut self,
        field: usize,
        instruction: impl Into<String>,
    ) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::FieldInstruction {
            field,
            instruction: instruction.into(),
        })
    }

    /// Stages renaming bookmark `bookmark` (an index into the document's
    /// bookmark table) in both its `\bkmkstart` and `\bkmkend` groups.
    ///
    /// # Errors
    /// Returns an error for an index past the bookmarks, an invalid or
    /// duplicate name, a second edit of the same bookmark, staged body
    /// work, or finite limits.
    pub fn rename_bookmark(
        &mut self,
        bookmark: usize,
        name: impl Into<String>,
    ) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::BookmarkName {
            bookmark,
            name: name.into(),
        })
    }

    /// Stages removal of bookmark `bookmark`'s `\bkmkstart` and
    /// `\bkmkend` groups; the text it covered stays.
    ///
    /// # Errors
    /// Returns an error for an index past the bookmarks, a second edit of
    /// the same bookmark, staged body work, or finite limits.
    pub fn remove_bookmark(&mut self, bookmark: usize) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::RemoveBookmark { bookmark })
    }

    /// Stages a point bookmark named `name` where body paragraph
    /// `paragraph`'s text starts.
    ///
    /// # Errors
    /// Returns an error for a paragraph past the body, an invalid or
    /// existing name, a second bookmark at the same paragraph, staged body
    /// work, or finite limits.
    pub fn insert_bookmark(
        &mut self,
        paragraph: usize,
        name: impl Into<String>,
    ) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::InsertBookmark {
            paragraph,
            name: name.into(),
        })
    }

    /// Stages replacement of body paragraph `paragraph`'s custom tab stops
    /// with `stops`, in order; an empty list removes them all.
    ///
    /// # Errors
    /// Returns an error for a paragraph past the body, more than
    /// [`crate::MAX_PARAGRAPH_TAB_STOPS`] stops or a position outside 0 to
    /// 31680 twips, a second edit of the same paragraph, staged body work,
    /// or finite limits.
    pub fn set_paragraph_tab_stops(
        &mut self,
        paragraph: usize,
        stops: &[TabStop],
    ) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::ParagraphTabs {
            paragraph,
            stops: stops.to_vec(),
        })
    }

    /// Stages page-setup values of section `section` (an index into
    /// [`Package::sections`]).
    ///
    /// # Errors
    /// Returns an error for an index past the sections, a value outside
    /// its range, a second edit of the same section, staged body work, or
    /// finite limits.
    pub fn set_section_values(
        &mut self,
        section: usize,
        values: &[SectionValue],
    ) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::SectionValues {
            section,
            values: values.to_vec(),
        })
    }

    pub(super) fn commit_marks(self) -> Result<Commit, Error> {
        if !self.operations.is_empty() {
            return Err(Error::unsupported_operation(
                "body splices and retained-destination edits cannot compose safely",
            ));
        }
        let count = self.marks.len();
        commit(self.source, &self.marks, count)
    }
}

/// One staged mark edit.
#[derive(Debug, Clone)]
pub(super) enum Mark {
    FieldInstruction {
        field: usize,
        instruction: String,
    },
    BookmarkName {
        bookmark: usize,
        name: String,
    },
    RemoveBookmark {
        bookmark: usize,
    },
    InsertBookmark {
        paragraph: usize,
        name: String,
    },
    ParagraphTabs {
        paragraph: usize,
        stops: Vec<TabStop>,
    },
    SectionValues {
        section: usize,
        values: Vec<SectionValue>,
    },
}

impl Mark {
    /// The entry the mark edits, so two marks of one entry conflict.
    fn key(&self) -> (u8, usize) {
        match self {
            Self::FieldInstruction { field, .. } => (0, *field),
            Self::BookmarkName { bookmark, .. } | Self::RemoveBookmark { bookmark } => {
                (1, *bookmark)
            },
            Self::InsertBookmark { paragraph, .. } => (2, *paragraph),
            Self::ParagraphTabs { paragraph, .. } => (3, *paragraph),
            Self::SectionValues { section, .. } => (4, *section),
        }
    }

    /// The bytes the mark authors, charged against the replacement limit.
    pub(super) fn replacement_bytes(&self) -> usize {
        match self {
            Self::FieldInstruction { instruction, .. } => instruction.len(),
            Self::BookmarkName { name, .. } | Self::InsertBookmark { name, .. } => {
                name.len().saturating_mul(2)
            },
            Self::RemoveBookmark { .. } => 0,
            Self::ParagraphTabs { stops, .. } => stops.len().saturating_mul(24),
            Self::SectionValues { values, .. } => values.len().saturating_mul(16),
        }
    }
}

/// Validate one mark against its source and the marks already staged.
pub(super) fn admit(source: &Package, staged: &[Mark], mark: &Mark) -> Result<(), Error> {
    if staged.len() >= MAX_MARKS {
        return Err(Error::Limit {
            kind: super::SemanticLimitKind::Operations,
            observed: staged.len().saturating_add(1),
            maximum: MAX_MARKS,
        });
    }
    let key = mark.key();
    if let Some(existing) = staged.iter().position(|held| held.key() == key) {
        return Err(Error::Conflict {
            existing,
            incoming: staged.len(),
        });
    }
    let model = source.model();
    match mark {
        Mark::FieldInstruction { field, instruction } => {
            if source.fields().get(*field).is_none() {
                return Err(Error::DestinationOutOfRange("field"));
            }
            check_text(instruction, "field instruction")?;
            if instruction.trim().is_empty() {
                return Err(Error::unsupported_source(
                    "an RTF field instruction cannot be empty",
                ));
            }
        },
        Mark::BookmarkName { bookmark, name } => {
            let bookmarks = model.bookmarks().bookmarks();
            let current = bookmarks
                .get(*bookmark)
                .ok_or(Error::DestinationOutOfRange("bookmark"))?;
            if current.name == *name {
                return Ok(());
            }
            check_name(name)?;
            if bookmarks
                .iter()
                .enumerate()
                .any(|(index, held)| index != *bookmark && held.name == name.as_str())
            {
                return Err(Error::DuplicateBookmark);
            }
        },
        Mark::RemoveBookmark { bookmark } => {
            if model.bookmarks().bookmarks().get(*bookmark).is_none() {
                return Err(Error::DestinationOutOfRange("bookmark"));
            }
        },
        Mark::InsertBookmark { paragraph, name } => {
            if *paragraph >= source.paragraph_count() {
                return Err(Error::ParagraphOutOfRange {
                    position: *paragraph,
                    count: source.paragraph_count(),
                });
            }
            check_name(name)?;
            if model.bookmarks().contains(name) {
                return Err(Error::DuplicateBookmark);
            }
        },
        Mark::ParagraphTabs { paragraph, stops } => {
            if *paragraph >= source.paragraph_count() {
                return Err(Error::ParagraphOutOfRange {
                    position: *paragraph,
                    count: source.paragraph_count(),
                });
            }
            if stops.len() > crate::MAX_PARAGRAPH_TAB_STOPS {
                return Err(Error::unsupported_source(
                    "an RTF paragraph holds at most 64 tab stops",
                ));
            }
            for stop in stops {
                if !(0..=31_680).contains(&stop.position) {
                    return Err(Error::unsupported_source(
                        "an RTF tab stop position runs from 0 to 31680 twips",
                    ));
                }
            }
        },
        Mark::SectionValues { section, values } => {
            if source.sections().get(*section).is_none() {
                return Err(Error::DestinationOutOfRange("section"));
            }
            for value in values {
                value.validate()?;
            }
        },
    }
    Ok(())
}

fn check_text(text: &str, _field: &'static str) -> Result<(), Error> {
    if text.chars().any(|character| character.is_control()) {
        return Err(Error::unsupported_source(
            "RTF field instructions cannot hold control characters",
        ));
    }
    Ok(())
}

fn check_name(name: &str) -> Result<(), Error> {
    if name.is_empty()
        || name.len() > 255
        || name
            .chars()
            .any(|character| character.is_control() || matches!(character, '{' | '}' | '\\'))
    {
        return Err(Error::unsupported_source(
            "an RTF bookmark name is 1 to 255 UTF-8 bytes without braces, backslashes or controls",
        ));
    }
    Ok(())
}

/// The letters of the control word whose source is `raw` (`\fldinst` →
/// `fldinst`).
fn control_name(raw: &[u8]) -> &[u8] {
    let Some(rest) = raw.strip_prefix(b"\\") else {
        return &[];
    };
    let letters = rest
        .iter()
        .take_while(|byte| byte.is_ascii_alphabetic())
        .count();
    rest.get(..letters).unwrap_or_default()
}

/// One group of the source: its braces and the first control word in it.
#[derive(Clone)]
struct Group {
    range: Range<usize>,
    /// The token index of the opening brace.
    open: usize,
    /// The token index of the closing brace.
    close: usize,
    /// The first control word after `{` (and after `\*`).
    word: Vec<u8>,
    /// The span of that control word.
    word_span: Range<usize>,
    depth: usize,
}

/// The tokenized source.
struct Source<'s> {
    input: &'s str,
    tokens: Vec<Token<'s>>,
    spans: Vec<Range<usize>>,
    groups: Vec<Group>,
}

impl<'s> Source<'s> {
    fn new(package: &Package, input: &'s str, arena: &'s Bump) -> Result<Self, Error> {
        let mut lexer = Lexer::new_with_limits(input, arena, package.limits())
            .for_document(package.options().leniency_value());
        let (tokens, spans) = lexer.tokenize_with_spans()?;
        let bytes = input.as_bytes();
        let mut stack: Vec<usize> = Vec::new();
        let mut groups: Vec<Group> = Vec::new();
        for (index, (token, span)) in tokens.iter().zip(&spans).enumerate() {
            match token {
                Token::OpenBrace => {
                    groups.push(Group {
                        range: span.start..span.end,
                        open: index,
                        close: index,
                        word: Vec::new(),
                        word_span: span.end..span.end,
                        depth: stack.len(),
                    });
                    stack.push(groups.len() - 1);
                },
                Token::CloseBrace => {
                    if let Some(group) = stack.pop().and_then(|open| groups.get_mut(open)) {
                        group.range.end = span.end;
                        group.close = index;
                    }
                },
                Token::Control(_) => {
                    if let Some(group) = stack.last().and_then(|&open| groups.get_mut(open)) {
                        if group.word.is_empty()
                            && index == group.next_word_index(&tokens, bytes, &spans)
                        {
                            let raw = bytes.get(span.clone()).unwrap_or_default();
                            let name = control_name(raw);
                            if !name.is_empty() {
                                group.word = name.to_vec();
                                group.word_span = span.clone();
                            }
                        }
                    }
                },
                _ => {},
            }
        }
        Ok(Self {
            input,
            tokens,
            spans,
            groups,
        })
    }

    fn bytes(&self) -> &'s [u8] {
        self.input.as_bytes()
    }

    /// The groups whose first control word is `word`, in source order.
    fn groups_named<'a>(&'a self, word: &'a [u8]) -> impl Iterator<Item = &'a Group> + 'a {
        self.groups.iter().filter(move |group| group.word == word)
    }

    /// The text tokens of `group`, concatenated, nested groups included.
    fn group_text(&self, group: &Group) -> String {
        let mut out = String::new();
        for token in self
            .tokens
            .get(group.open.saturating_add(1)..group.close)
            .unwrap_or_default()
        {
            if let Token::Text(text) = token {
                out.push_str(text);
            }
        }
        out
    }

    /// The first child group of `group` named `word`.
    fn child_named(&self, group: &Group, word: &[u8]) -> Option<&Group> {
        self.groups.iter().find(|child| {
            child.depth == group.depth + 1
                && child.range.start > group.range.start
                && child.range.end < group.range.end
                && child.word == word
        })
    }
}

impl Group {
    // A deleted instruction can have exactly the same code as a live one.
    // Use the parser's token positions, including for fields in other stories.
    fn deleted_field(&self, package: &Package) -> bool {
        package
            .model()
            .text_provenance()
            .deleted_field_ends
            .binary_search(&self.close)
            .is_ok()
    }

    /// The token index of the first control word of the group, skipping
    /// an ignorable-destination marker `\*`.
    fn next_word_index(&self, tokens: &[Token<'_>], bytes: &[u8], spans: &[Range<usize>]) -> usize {
        let mut index = self.open.saturating_add(1);
        while let Some(token) = tokens.get(index) {
            match token {
                Token::Text(text) if text.trim().is_empty() => index += 1,
                Token::Control(_) => {
                    let raw = spans
                        .get(index)
                        .and_then(|span| bytes.get(span.clone()))
                        .unwrap_or_default();
                    if raw.starts_with(b"\\*") {
                        index += 1;
                        continue;
                    }
                    return index;
                },
                _ => return usize::MAX,
            }
        }
        usize::MAX
    }
}

/// Collapse white space and trim, for instruction and name comparison.
fn normalized(text: &str) -> String {
    text.split_whitespace().collect::<Vec<_>>().join(" ")
}

/// RTF-escape `text` for character data: backslash and braces, non-ASCII
/// as `\uN?`.
fn escape(text: &str) -> String {
    let mut out = String::with_capacity(text.len() + 8);
    for character in text.chars() {
        match character {
            '\\' => out.push_str("\\\\"),
            '{' => out.push_str("\\{"),
            '}' => out.push_str("\\}"),
            '\t' => out.push_str(r"\tab "),
            character if character.is_ascii() => out.push(character),
            character => {
                let mut buffer = [0_u16; 2];
                for unit in character.encode_utf16(&mut buffer) {
                    let signed = *unit as i16;
                    out.push_str(&format!("\\u{signed}?"));
                }
            },
        }
    }
    out
}

/// One splice of the source: its range and replacement.
struct Splice {
    range: Range<usize>,
    bytes: String,
}

/// The source groups of the fields, in the order the native model lists
/// the fields: the `k`th field whose instruction reads as `I` is the `k`th
/// source `\field` group whose `\fldinst` reads as `I`.
fn field_group<'a>(
    source: &'a Source<'_>,
    package: &Package,
    field: usize,
) -> Result<&'a Group, Error> {
    let fields = package.fields();
    let target = normalized(
        &fields
            .get(field)
            .ok_or(Error::DestinationOutOfRange("field"))?
            .instruction,
    );
    let occurrence = fields
        .iter()
        .take(field)
        .filter(|held| normalized(&held.instruction) == target)
        .count();
    source
        .groups_named(b"field")
        .filter(|group| !group.deleted_field(package))
        .filter_map(|group| source.child_named(group, b"fldinst"))
        .filter(|instruction| normalized(&source.group_text(instruction)) == target)
        .nth(occurrence)
        .ok_or(Error::unsupported_source(
            "the RTF field's \\fldinst group is not found in the source",
        ))
}

mod bookmarks;
use bookmarks::{bookmark_groups, rename};

/// The source range of each body paragraph.
fn paragraph_ranges(package: &Package, input: &str) -> Result<Vec<Range<usize>>, Error> {
    let cut = super::producer_paragraphs::paragraph_ranges(package, input)?;
    if cut.len() != package.paragraph_count() {
        return Err(Error::unsupported_source(
            "the body's paragraphs are not delimited by root-level \\par controls",
        ));
    }
    Ok(cut)
}

/// Apply `splices` to `input`; they must not overlap.
fn assemble(input: &str, bytes: &[u8], mut splices: Vec<Splice>) -> Result<Vec<u8>, Error> {
    splices.sort_by_key(|splice| (splice.range.start, splice.range.end));
    for pair in splices.windows(2) {
        if let [left, right] = pair
            && right.range.start < left.range.end
        {
            return Err(Error::unsupported_source(
                "two RTF mark edits touch the same source bytes",
            ));
        }
    }
    // A removed bookmark is a whole group; the other edits delimit themselves.
    let is_group = |splice: &Splice| {
        splice.bytes.is_empty() && input.as_bytes().get(splice.range.start) == Some(&b'{')
    };
    let ranges = splices.iter().map(|splice| {
        if is_group(splice) {
            splice.range.clone()
        } else {
            0..0
        }
    });
    let ranges: Vec<_> = ranges.collect();
    for i in inline::delimiters(input.as_bytes(), &ranges) {
        if let Some(splice) = splices.get_mut(i) {
            splice.bytes.push(' ');
        }
    }
    if bytes.len() != input.len() {
        super::byte_offsets(
            input,
            &mut splices
                .iter_mut()
                .flat_map(|s| [&mut s.range.start, &mut s.range.end]),
        )?;
    }
    let outside = || Error::unsupported_source("an RTF mark splice falls outside the source");
    let mut out = Vec::with_capacity(input.len() + 64);
    let mut cursor = 0;
    for splice in splices {
        out.extend_from_slice(bytes.get(cursor..splice.range.start).ok_or_else(outside)?);
        out.extend_from_slice(splice.bytes.as_bytes());
        cursor = splice.range.end;
    }
    out.extend_from_slice(bytes.get(cursor..).ok_or_else(outside)?);
    Ok(out)
}

/// The candidate bytes of `marks` on `package`, before readback.
fn splice(package: &Package, input: &str, marks: &[Mark]) -> Result<Vec<u8>, Error> {
    let arena = Bump::new();
    let source = Source::new(package, input, &arena)?;
    let mut splices = Vec::new();
    let mut regions: Option<Vec<section::Region>> = None;
    let mut paragraphs: Option<Vec<Range<usize>>> = None;
    let mut reserved = std::collections::HashSet::new();
    if marks
        .iter()
        .any(|m| matches!(m, Mark::BookmarkName { .. } | Mark::InsertBookmark { .. }))
    {
        reserved.extend(source.other_bookmarks(package, &arena)?);
    }
    for (ordinal, mark) in marks.iter().enumerate() {
        match mark {
            Mark::FieldInstruction { field, instruction } => {
                let group = field_group(&source, package, *field)?;
                splices.push(Splice {
                    range: group.word_span.end..group.range.end.saturating_sub(1),
                    bytes: format!("{{ {} }}", escape(instruction.trim())),
                });
            },
            Mark::BookmarkName { bookmark, name } => {
                let (start, end) = bookmark_groups(&source, package, *bookmark)?;
                if package
                    .model()
                    .bookmarks()
                    .bookmarks()
                    .get(*bookmark)
                    .is_some_and(|b| b.name == *name)
                {
                    continue;
                }
                if !reserved.insert(name.clone()) {
                    return Err(Error::DuplicateBookmark);
                }
                rename(&source, start, name, &mut splices)?;
                if let Some(end) = end {
                    rename(&source, end, name, &mut splices)?;
                }
            },
            Mark::RemoveBookmark { bookmark } => {
                let (start, end) = bookmark_groups(&source, package, *bookmark)?;
                splices.push(Splice {
                    range: start.range.clone(),
                    bytes: String::new(),
                });
                if let Some(end) = end {
                    splices.push(Splice {
                        range: end.range.clone(),
                        bytes: String::new(),
                    });
                }
            },
            Mark::InsertBookmark { paragraph, name } => {
                if !reserved.insert(name.clone()) {
                    return Err(Error::DuplicateBookmark);
                }
                let ranges = match &paragraphs {
                    Some(ranges) => ranges,
                    None => paragraphs.insert(paragraph_ranges(package, input)?),
                };
                let range = ranges
                    .get(*paragraph)
                    .ok_or(Error::DestinationOutOfRange("paragraph"))?;
                // A point bookmark where the paragraph's text starts: after
                // its last root-level paragraph reset.
                let at = paragraph_text_start(&source, range);
                let escaped = escape(name);
                splices.push(Splice {
                    range: at..at,
                    bytes: format!("{{\\*\\bkmkstart {escaped}}}{{\\*\\bkmkend {escaped}}}"),
                });
            },
            Mark::ParagraphTabs { paragraph, stops } => {
                let ranges = match &paragraphs {
                    Some(ranges) => ranges,
                    None => paragraphs.insert(paragraph_ranges(package, input)?),
                };
                let range = ranges
                    .get(*paragraph)
                    .ok_or(Error::DestinationOutOfRange("paragraph"))?
                    .clone();
                tab_splices(&source, &range, stops, &mut splices);
            },
            Mark::SectionValues { section, values } => {
                let regions = match &regions {
                    Some(index) => index,
                    None => regions.insert(section::regions(package, &source)?),
                };
                let region = regions
                    .get(*section)
                    .ok_or(Error::DestinationOutOfRange("section"))?;
                section_splices(&source, region, values, &mut splices)
                    .map_err(|e| e.at_update(ordinal))?;
            },
        }
    }
    assemble(
        input,
        package
            .source_bytes()
            .ok_or(Error::Internal("missing RTF source"))?,
        splices,
    )
}

/// Where a paragraph's text starts in its segment: after its root-level
/// control words.
fn paragraph_text_start(source: &Source<'_>, range: &Range<usize>) -> usize {
    let bytes = source.bytes();
    let mut at = range.start;
    for (token, span) in source.tokens.iter().zip(&source.spans) {
        if span.start < range.start {
            continue;
        }
        if span.start >= range.end {
            break;
        }
        match token {
            Token::Control(_) => {
                let raw = bytes.get(span.clone()).unwrap_or_default();
                at = if bytes.get(span.end) == Some(&b' ') && !raw.ends_with(b" ") {
                    span.end + 1
                } else {
                    span.end
                };
            },
            Token::Text(text) if text.trim().is_empty() => at = span.end,
            _ => break,
        }
    }
    at
}

/// The runs of a paragraph, adjacent runs of equal formatting joined.
fn coalesced<'a>(
    paragraph: crate::text::Paragraph<'a>,
) -> Vec<(String, &'a crate::types::Formatting)> {
    let mut out: Vec<(String, &crate::types::Formatting)> = Vec::new();
    for run in paragraph.runs() {
        let format = run.format().raw();
        match out.last_mut() {
            Some((text, held)) if *held == format => text.push_str(run.text()),
            _ => out.push((run.text().to_owned(), format)),
        }
    }
    out
}

/// The readback expectations: the candidate reads as the source with the
/// marks applied, and nothing else changed.
fn verify(source: &Package, candidate: &Package, marks: &[Mark]) -> Result<(), Error> {
    let refuse = |what: &'static str| Err(Error::unsupported_source(what));
    if source.text() != candidate.text() {
        return refuse("the RTF mark edit changed the body text");
    }
    let marks = if section::verify(source, candidate, marks)? {
        &[][..]
    } else {
        marks
    };
    let before: Vec<_> = source.body().paragraphs().collect();
    let after: Vec<_> = candidate.body().paragraphs().collect();
    if before.len() != after.len() {
        return refuse("the RTF mark edit changed the paragraph count");
    }
    for (index, (left, right)) in before.iter().zip(&after).enumerate() {
        let mut expected = *left.format().raw();
        for mark in marks {
            if let Mark::ParagraphTabs { paragraph, stops } = mark
                && *paragraph == index
            {
                // A fresh table: `TabStops` equality also compares unused slots.
                expected.tab_stops = crate::TabStops::new();
                for stop in stops {
                    expected
                        .tab_stops
                        .push(*stop)
                        .map_err(|_error| Error::unsupported_source("too many RTF tab stops"))?;
                }
            }
        }
        if *right.format().raw() != expected {
            return refuse("an RTF paragraph's properties do not read back as staged");
        }
        // A bookmark boundary may split a run; runs compare coalesced.
        if coalesced(*left) != coalesced(*right) {
            return refuse("an RTF run does not read back unchanged");
        }
    }
    // Fields: the edited instructions, every other field unchanged.
    let fields_before = source.fields();
    let fields_after = candidate.fields();
    if fields_before.len() != fields_after.len() {
        return refuse("the RTF mark edit changed the field count");
    }
    for (index, (left, right)) in fields_before.iter().zip(fields_after).enumerate() {
        let staged = marks.iter().find_map(|mark| match mark {
            Mark::FieldInstruction { field, instruction } if *field == index => Some(instruction),
            _ => None,
        });
        match staged {
            Some(instruction) => {
                if normalized(&right.instruction) != normalized(instruction)
                    || left.result != right.result
                    || left.position != right.position
                {
                    return refuse("the RTF field instruction does not read back as staged");
                }
            },
            None => {
                if left.instruction != right.instruction
                    || left.result != right.result
                    || left.field_type != right.field_type
                {
                    return refuse("an RTF field does not read back unchanged");
                }
            },
        }
    }
    bookmarks::verify(source, candidate, marks)?;
    let same_tables = source.tables().len() == candidate.tables().len()
        && source
            .tables()
            .iter()
            .zip(candidate.tables())
            .all(|(left, right)| format!("{left:?}") == format!("{right:?}"));
    let same = same_tables
        && source.pictures().len() == candidate.pictures().len()
        && source.shapes().len() == candidate.shapes().len()
        && source.notes().len() == candidate.notes().len()
        && source.annotations().len() == candidate.annotations().len()
        && source.revisions().len() == candidate.revisions().len()
        && source.objects().len() == candidate.objects().len()
        && source.opaque().len() == candidate.opaque().len()
        && source.model().unknown_syntax_markers() == candidate.model().unknown_syntax_markers();
    if !same {
        return refuse("the RTF mark edit changed tables, drawings, notes or other content");
    }
    Ok(())
}

/// Publish `marks` on `source`.
pub(super) fn commit(
    source: Package,
    marks: &[Mark],
    operation_count: usize,
) -> Result<Commit, Error> {
    let source_bytes = source.source_bytes().ok_or(Error::unsupported_operation(
        "snapshot has no exact RTF source",
    ))?;
    if crate::compressed::is_compressed_rtf(source_bytes) {
        return Err(Error::unsupported_source(
            "RTF mark edits refuse compressed RTF",
        ));
    }
    let view = if marks.iter().all(|m| {
        matches!(
            m,
            Mark::SectionValues { .. } | Mark::BookmarkName { .. } | Mark::RemoveBookmark { .. }
        )
    }) {
        super::run_transport(source_bytes)?
    } else {
        None
    };
    let input = view
        .as_deref()
        .or_else(|| std::str::from_utf8(source_bytes).ok())
        .ok_or_else(|| {
            Error::unsupported_source("RTF mark edits require an ASCII or UTF-8 transport")
        })?;
    let bytes = splice(&source, input, marks)?;
    if bytes == source_bytes {
        // Without a leading \pard the first paragraph can inherit its stops
        // from controls before its source segment. Reset inside that paragraph
        // so the next paragraph still inherits the original stops.
        if let [Mark::ParagraphTabs { paragraph, stops }] = marks
            && stops.is_empty()
            && source
                .body()
                .paragraphs()
                .nth(*paragraph)
                .is_some_and(|p| !p.format().tab_stops().is_empty())
        {
            return source.edit().commit_paragraph_appearance(
                &[litchi_core::Position::new(*paragraph)],
                &super::ParagraphAppearance {
                    tabs: Some(Box::default()),
                    ..Default::default()
                },
            );
        }
        if marks
            .iter()
            .any(|m| matches!(m, Mark::ParagraphTabs { .. }))
        {
            verify(&source, &source, marks)?;
        }
        return Ok(Commit::new(
            source.clone(),
            source,
            operation_count,
            Vec::new(),
        ));
    }
    super::ensure_changed_publication_allowed(&source)?;
    let candidate = Package::from_bytes_with_options(&bytes, source.options())
        .map_err(|_error| Error::unsupported_source("the RTF mark edit does not parse as RTF"))?;
    verify(&source, &candidate, marks)?;
    let delta = vec![Change::RootTransfer {
        vocabulary: "mark.transfer",
        effect: "body:marks".to_owned(),
        before: source_bytes.to_vec(),
        after: bytes,
    }];
    Ok(Commit::new(source, candidate, operation_count, delta))
}

mod numbering;
mod styles;
mod tables;
