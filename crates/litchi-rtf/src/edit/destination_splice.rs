//! Exact-source publication for retained destination text edits.
//!
//! Table-cell, header/footer paragraph, footnote/endnote and comment text
//! edits splice the replacement text into the retained source at the byte range
//! the parser recorded for the destination story.  Every byte outside the
//! selected stories is copied verbatim.
//!
//! When text starts or ends inside a formatting group, retain its braces
//! and controls so the edit cannot change the following state. The candidate is
//! reparsed with the source's open policy and compared with the source on
//! every retained story before it is published.

mod story;
pub(super) use story::header_text;

use super::{Error, HeaderFooterParagraph, Operation, Package};

use crate::lexer::{Lexer, Token};
use crate::model::provenance::StorySource;
use bumpalo::Bump;
use std::collections::HashMap;
use std::ops::Range;

/// One located source replacement.
struct Splice {
    range: Range<usize>,
    bytes: Vec<u8>,
}

/// Whether every operation in a transaction can use this seam.
pub(super) fn supports(operations: &[Operation]) -> bool {
    !operations.is_empty()
        && operations.iter().all(|operation| {
            matches!(
                operation,
                Operation::TableCellText { .. }
                    | Operation::HeaderFooterText { .. }
                    | Operation::NoteText { .. }
                    | Operation::AnnotationText { .. }
            )
        })
}

/// Splice every destination replacement into the retained source and return
/// the validated candidate snapshot.
pub(super) fn publish(source: &Package, operations: &[Operation]) -> Result<Package, Error> {
    let source_bytes = source.source_bytes().ok_or(Error::unsupported_operation(
        "snapshot has no exact RTF source",
    ))?;
    if crate::compressed::is_compressed_rtf(source_bytes) {
        return Err(Error::unsupported_source(
            "compressed RTF needs a transport-aware destination rewrite",
        ));
    }
    let view = super::run_transport(source_bytes)?;
    let input = match view.as_deref() {
        Some(text) => text,
        None => std::str::from_utf8(source_bytes).map_err(|_| Error::PatchConflict)?,
    };
    let arena = Bump::new();
    let mut lexer = Lexer::new_with_limits(input, &arena, source.limits())
        .for_document(source.options().leniency_value());
    let (tokens, spans) = lexer.tokenize_with_spans()?;
    let provenance = source.model().text_provenance();
    let hidden = if input.contains(r"\v") {
        hidden_tokens(&tokens)
    } else {
        Vec::new()
    };

    let mut splices = Vec::new();
    splices
        .try_reserve_exact(operations.len())
        .map_err(|_error| allocation_error("destination splices", operations.len()))?;
    for operation in operations {
        if matches!(operation, Operation::HeaderFooterText { before,after,.. } | Operation::NoteText { before,after,.. } if before==after)
        {
            continue;
        }
        let (story, after) = match operation {
            Operation::TableCellText { path, after, .. } if !path.nested.is_empty() => {
                (super::table::inner::story(source, path), after.as_str())
            },
            Operation::TableCellText { path, after, .. } => {
                let key = (
                    path.root.table_index,
                    path.root.row_index,
                    path.root.cell_index,
                );
                let mut text = after.as_str();
                if let (table, 0, 0) = key
                    && let Some(line) = provenance
                        .table_starts
                        .get(table)
                        .and_then(|t| t.leading_text)
                {
                    if matches!(
                        tokens.get(line.token),
                        Some(Token::Control(crate::lexer::ControlWord::Line))
                    ) && let Some(rest) = text.strip_prefix('\n')
                    {
                        text = rest;
                    } else {
                        splices.push(Splice {
                            range: line.span(&spans).ok_or(Error::PatchConflict)?,
                            bytes: line.replacement(),
                        });
                    }
                }
                (provenance.cell(key), text)
            },
            Operation::HeaderFooterText { target, after, .. } => (
                header_footer_source(source, *target, provenance),
                after.as_str(),
            ),
            Operation::NoteText { index, after, .. } => (provenance.note(*index), after.as_str()),
            Operation::AnnotationText { index, after, .. } => {
                (provenance.annotation(*index), after.as_str())
            },
            _ => {
                return Err(Error::unsupported_operation(
                    "body splices and retained-destination edits cannot compose safely",
                ));
            },
        };
        let story = story.ok_or(Error::unsupported_source(
            "destination text has no exact source provenance",
        ))?;
        if let Operation::NoteText { index, .. } = operation
            && provenance
                .note_paragraphs
                .binary_search_by_key(index, |(i, _)| *i)
                .is_ok()
        {
            // The last mark can be the only boundary before a terminal row.
            let end = story.terminator.ok_or(Error::PatchConflict)?;
            if let Some(range) = &story.text
                && !story::between(provenance, range.start..end).is_empty()
            {
                story::replace(provenance, range.start..end, after, None, &mut splices)?;
            } else {
                // A table-only note can end immediately after a row,
                // with the table flag still in force.
                let mut bytes = br"{\pard\plain ".to_vec();
                encode_text(after, true, &mut bytes)?;
                bytes.push(b'}');
                splices.push(Splice {
                    range: end..end,
                    bytes,
                });
            }
            continue;
        }
        if matches!(
            operation,
            Operation::HeaderFooterText { .. } | Operation::NoteText { .. }
        ) && let Some(range) = &story.text
            && story::tracked(provenance, range.clone())
        {
            story::replace(provenance, range.clone(), after, None, &mut splices)?;
            continue;
        }
        let located = locate(
            input.as_bytes(),
            &tokens,
            &spans,
            &hidden,
            story,
            operation,
            after,
        );
        // A simple range keeps the first visible group's formatting. When
        // it crosses a destination, edit the literal text on either side.
        if matches!(located, Err(Error::Refused(_)))
            && matches!(
                operation,
                Operation::HeaderFooterText { .. } | Operation::NoteText { .. }
            )
            && let Some(range) = &story.text
        {
            story::replace(provenance, range.clone(), after, None, &mut splices)?;
        } else {
            splices.push(located?);
        }
    }
    splices.sort_by_key(|splice| splice.range.start);
    for pair in splices.windows(2) {
        if let [left, right] = pair
            && right.range.start < left.range.end
        {
            return Err(Error::unsupported_source(
                "destination source ranges overlap",
            ));
        }
    }

    if view.is_some() {
        super::byte_offsets(
            input,
            &mut splices
                .iter_mut()
                .flat_map(|s| [&mut s.range.start, &mut s.range.end]),
        )?;
    }
    let removed = splices
        .iter()
        .map(|splice| splice.range.len())
        .sum::<usize>();
    let added = splices
        .iter()
        .map(|splice| splice.bytes.len())
        .sum::<usize>();
    let candidate_len = source_bytes
        .len()
        .saturating_sub(removed)
        .saturating_add(added);
    let limit = source.limits().max_input_bytes();
    if candidate_len > limit {
        return Err(Error::InputTooLarge {
            observed: candidate_len,
            limit,
        });
    }
    let mut candidate = Vec::new();
    candidate
        .try_reserve_exact(candidate_len)
        .map_err(|_error| allocation_error("destination candidate", candidate_len))?;
    let mut cursor = 0usize;
    for splice in &splices {
        candidate.extend_from_slice(source_bytes.get(cursor..splice.range.start).ok_or(
            Error::unsupported_source("destination provenance leaves the source"),
        )?);
        candidate.extend_from_slice(&splice.bytes);
        cursor = splice.range.end;
    }
    candidate.extend_from_slice(source_bytes.get(cursor..).ok_or(Error::unsupported_source(
        "destination provenance leaves the source",
    ))?);

    let snapshot = Package::from_bytes_with_options(&candidate, source.options())?;
    verify(source, &snapshot, &Overrides::of(source, operations))?;
    Ok(snapshot)
}

fn header_footer_source<'p>(
    source: &Package,
    target: HeaderFooterParagraph,
    provenance: &'p crate::model::provenance::TextProvenance,
) -> Option<&'p StorySource> {
    let story = source
        .sections()
        .get(target.section())?
        .headers_footers
        .iter()
        .position(|candidate| candidate.header_type == target.kind())?;
    provenance.header_footer_paragraph((target.section(), story, target.paragraph()))
}

/// The first retained text range can start inside a hidden group. Follow
/// scopes once for all edits, including groups opened before that range.
fn hidden_tokens(tokens: &[Token<'_>]) -> Vec<bool> {
    use crate::lexer::ControlWord as C;
    let mut stack = Vec::new();
    let mut hidden = false;
    let mut flags = Vec::with_capacity(tokens.len());
    for token in tokens {
        flags.push(hidden);
        match token {
            Token::OpenBrace => stack.push(hidden),
            Token::CloseBrace => hidden = stack.pop().unwrap_or_default(),
            Token::Control(C::Hidden(on)) => hidden = *on,
            Token::Control(C::Plain) => hidden = false,
            _ => {},
        }
    }
    flags
}

/// Find the exact source range of one story and render its replacement.
fn locate(
    source: &[u8],
    tokens: &[Token<'_>],
    spans: &[Range<usize>],
    hidden: &[bool],
    story: &StorySource,
    operation: &Operation,
    after: &str,
) -> Result<Splice, Error> {
    let cell = matches!(operation, Operation::TableCellText { .. });
    let paragraphs = !matches!(operation, Operation::HeaderFooterText { .. });
    let range = match (&story.text, story.terminator) {
        (Some(text), _) => text.clone(),
        (None, Some(terminator)) => terminator..terminator,
        (None, None) => {
            return Err(Error::unsupported_source(
                "empty destination text has no insertion boundary",
            ));
        },
    };
    if range.end > source.len() || range.start > range.end {
        return Err(Error::unsupported_source(
            "destination provenance is outside the source",
        ));
    }
    let Placement {
        mut bytes,
        retained,
        at,
    } = formatting(source, tokens, spans, hidden, &range, cell)?;
    let prefix = bytes.len();
    // If only hidden text remains, scope an explicit reset to the new
    // text so it never changes visibility outside the replacement.
    let reset = at.is_none() && !after.is_empty();
    if reset {
        bytes.extend_from_slice(br"{\v0 ");
    }
    encode_text(after, paragraphs, &mut bytes)?;
    if reset {
        bytes.push(b'}');
    } else if needs_delimiter(source, tokens, spans, at.unwrap_or(range.start))
        && bytes
            .get(prefix)
            .is_some_and(|byte| byte.is_ascii_alphanumeric() || matches!(byte, b' ' | b'-'))
    {
        bytes.insert(prefix, b' ');
    }
    bytes.extend(retained);
    Ok(Splice { range, bytes })
}

/// Index of the first token whose span ends after `offset`.
fn first_token_at_or_after(spans: &[Range<usize>], offset: usize) -> usize {
    spans.partition_point(|span| span.end <= offset)
}

/// Whether the replacement at `offset` directly follows a control word that
/// carries no delimiter, so a leading letter, digit, hyphen or space would be
/// absorbed into it.
fn needs_delimiter(
    source: &[u8],
    tokens: &[Token<'_>],
    spans: &[Range<usize>],
    offset: usize,
) -> bool {
    let Some(previous) = offset.checked_sub(1) else {
        return false;
    };
    let index = first_token_at_or_after(spans, previous);
    let (Some(Token::Control(_)), Some(span)) = (tokens.get(index), spans.get(index)) else {
        return false;
    };
    if span.start > previous || span.end != offset {
        return false;
    }
    let word = source.get(span.clone()).unwrap_or_default();
    word.get(1).is_some_and(u8::is_ascii_alphabetic)
        && word
            .last()
            .is_some_and(|byte| byte.is_ascii_alphanumeric() || *byte == b'-')
}

struct Placement {
    bytes: Vec<u8>,
    retained: Vec<u8>,
    at: Option<usize>,
}

/// Leave every group and formatting control of a fragmented selection
/// in its original order. Keep the first visible token’s source offset
/// for the delimiter check even when earlier hidden text was removed.
fn formatting(
    source: &[u8],
    tokens: &[Token<'_>],
    spans: &[Range<usize>],
    hidden: &[bool],
    range: &Range<usize>,
    cell: bool,
) -> Result<Placement, Error> {
    let first = first_token_at_or_after(spans, range.start);
    let mut at =
        (range.is_empty() && !hidden.get(first).copied().unwrap_or(false)).then_some(range.start);
    let mut prefix = Vec::new();
    let mut suffix = Vec::new();
    let mut depth = 0isize;
    let mut keep = false;
    for (i, (token, span)) in tokens.iter().zip(spans).enumerate().skip(first) {
        if span.start >= range.end {
            break;
        }
        if span.start < range.start || span.end > range.end {
            return Err(Error::unsupported_source(
                "destination provenance splits a source token",
            ));
        }
        let word = source.get(span.clone()).ok_or(Error::PatchConflict)?;
        let mut observe = || {
            if !hidden.get(i).copied().unwrap_or(false) {
                at.get_or_insert(span.start);
            }
        };
        match token {
            Token::Text(text) => {
                if !text.is_empty() {
                    observe();
                }
                continue;
            },
            Token::OpenBrace => depth += 1,
            Token::CloseBrace => {
                depth -= 1;
                keep |= depth < 0;
            },
            Token::Binary(_) => {
                return Err(Error::unsupported_source(
                    "destination text contains binary data",
                ));
            },
            Token::Control(control) if cell && cell_format(control) => keep = true,
            Token::Control(_) => match control_name(word) {
                None if word != br"\*" => {
                    observe();
                    continue;
                },
                Some(name) if is_text_control(name) => {
                    observe();
                    continue;
                },
                // The writer scopes Unicode fallbacks in their own groups.
                // These belong to the text and disappear with it on undo.
                Some(b"uc") if depth > 0 => {},
                // Word repeats the row style on each cell paragraph.
                Some(b"yts") if cell => keep = true,
                Some(name) if is_character_format_control(name) => keep = true,
                _ => {
                    return Err(Error::unsupported_source(
                        "destination text contains a structural or state-changing control",
                    ));
                },
            },
        }
        if at.is_none() {
            prefix.extend_from_slice(word);
        } else {
            suffix.extend_from_slice(word);
        }
    }
    if !keep && depth == 0 {
        prefix.clear();
        suffix.clear();
        if at.is_some() {
            at = Some(range.start);
        }
    }
    Ok(Placement {
        bytes: prefix,
        retained: suffix,
        at,
    })
}

/// The letters of a control word, or `None` for a control symbol.
fn control_name(word: &[u8]) -> Option<&[u8]> {
    let body = word.strip_prefix(b"\\")?;
    let length = body
        .iter()
        .take_while(|byte| byte.is_ascii_alphabetic())
        .count();
    (length != 0).then(|| body.get(..length).unwrap_or_default())
}

/// Control words that only contribute characters to the current story.
fn is_text_control(name: &[u8]) -> bool {
    matches!(
        name,
        b"u" | b"tab"
            | b"line"
            | b"par"
            | b"emdash"
            | b"endash"
            | b"emspace"
            | b"enspace"
            | b"qmspace"
            | b"bullet"
            | b"lquote"
            | b"rquote"
            | b"ldblquote"
            | b"rdblquote"
            | b"zwj"
            | b"zwnj"
            | b"zwbo"
            | b"zwnbo"
            | b"ltrmark"
            | b"rtlmark"
    )
}

// Replacing cell text consumes paragraph marks but leaves resets and
// formatting in place. Those controls still govern the final cell mark.
fn cell_format(control: &crate::lexer::ControlWord<'_>) -> bool {
    use crate::lexer::ControlWord as C;
    control.is_character_formatting()
        || matches!(
            control,
            C::Pard
                | C::InTable
                | C::TableNestingLevel(Some(1))
                | C::LeftAlign
                | C::RightAlign
                | C::Center
                | C::Justify
                | C::LeftToRightParagraph
                | C::RightToLeftParagraph
                | C::ParagraphStyle(_)
                | C::ParagraphRsid(_)
                | C::SpaceBefore(_)
                | C::SpaceAfter(_)
                | C::SpaceBetween(_)
                | C::LineMultiple(_)
                | C::LeftIndent(_)
                | C::RightIndent(_)
                | C::LogicalLeftIndent(_)
                | C::LogicalRightIndent(_)
                | C::FirstLineIndent(_)
                | C::TabPosition(_)
                | C::WidowControl
                | C::NoWidowControl(_)
                | C::AdjustRightIndent(_)
                | C::AutoSpaceNumbers(_)
                | C::AutoSpaceAlphabetic(_)
                | C::WrapDefault(_)
                | C::FontAlignAuto(_)
        )
}

/// Character-formatting controls whose effect ends with their group.
fn is_character_format_control(name: &[u8]) -> bool {
    matches!(
        name,
        b"b" | b"i"
            | b"ul"
            | b"uld"
            | b"uldash"
            | b"uldashd"
            | b"uldashdd"
            | b"uldb"
            | b"ulnone"
            | b"ulth"
            | b"ulw"
            | b"ulwave"
            | b"strike"
            | b"striked"
            | b"scaps"
            | b"caps"
            | b"v"
            | b"outl"
            | b"shad"
            | b"embo"
            | b"impr"
            | b"sub"
            | b"super"
            | b"nosupersub"
            | b"up"
            | b"dn"
            | b"f"
            | b"fcs"
            | b"fs"
            | b"cf"
            | b"cb"
            | b"chcbpat"
            | b"highlight"
            | b"plain"
            | b"lang"
            | b"langfe"
            | b"langnp"
            | b"langfenp"
            | b"noproof"
            | b"expnd"
            | b"expndtw"
            | b"kerning"
            | b"charscalex"
            | b"cs"
            | b"rtlch"
            | b"ltrch"
            | b"loch"
            | b"hich"
            | b"dbch"
            | b"af"
            | b"afs"
            | b"ab"
            | b"ai"
            | b"uc"
            | b"insrsid"
            | b"charrsid"
            | b"delrsid"
    )
}

/// Render replacement text as RTF transport bytes.
pub(super) fn encode_text(text: &str, paragraphs: bool, output: &mut Vec<u8>) -> Result<(), Error> {
    output
        .try_reserve(text.len().saturating_add(8))
        .map_err(|_error| allocation_error("destination replacement", text.len()))?;
    for character in text.chars() {
        match character {
            '\\' => output.extend_from_slice(br"\\"),
            '{' => output.extend_from_slice(br"\{"),
            '}' => output.extend_from_slice(br"\}"),
            '\t' => output.extend_from_slice(br"\tab "),
            '\n' if paragraphs => output.extend_from_slice(br"\par "),
            '\n' => {
                return Err(Error::unsupported_source(
                    "this destination cannot contain a paragraph break",
                ));
            },
            ' '..='~' => {
                let mut buffer = [0u8; 4];
                output.extend_from_slice(character.encode_utf8(&mut buffer).as_bytes());
            },
            character if character.is_control() => {
                return Err(Error::unsupported_source(
                    "destination text contains an unsupported control character",
                ));
            },
            character => {
                // A scoped skip count keeps the fallback independent of the
                // surrounding `\ucN` state.
                output.extend_from_slice(br"{\uc1");
                let mut units = [0u16; 2];
                for unit in character.encode_utf16(&mut units) {
                    output.extend_from_slice(br"\u");
                    let signed = *unit as i16;
                    output.extend_from_slice(signed.to_string().as_bytes());
                    output.push(b'?');
                }
                output.push(b'}');
            },
        }
    }
    Ok(())
}

/// The replacement text of every target, keyed for constant-time lookups.
#[derive(Default)]
struct Overrides<'a> {
    cells: HashMap<(usize, usize, usize), &'a str>,
    nested: HashMap<usize, &'a str>,
    moved_fields: Vec<usize>,
    stories: HashMap<(usize, usize, usize), &'a str>,
    notes: HashMap<usize, &'a str>,
    comments: HashMap<usize, &'a str>,
}

impl<'a> Overrides<'a> {
    fn of(source: &Package, operations: &'a [Operation]) -> Self {
        let mut overrides = Self::default();
        for operation in operations {
            match operation {
                Operation::TableCellText { path, after, .. } if path.nested.is_empty() => {
                    overrides.cells.insert(
                        (
                            path.root.table_index,
                            path.root.row_index,
                            path.root.cell_index,
                        ),
                        after.as_str(),
                    );
                },
                Operation::TableCellText { path, after, .. } => {
                    if let Some(mark) =
                        super::table::inner::story(source, path).and_then(|c| c.terminator)
                    {
                        overrides.nested.insert(mark, after);
                    }
                },
                Operation::HeaderFooterText { target, after, .. } => {
                    if let Some(story) =
                        source.sections().get(target.section()).and_then(|section| {
                            section
                                .headers_footers
                                .iter()
                                .position(|story| story.header_type == target.kind())
                        })
                    {
                        overrides.stories.insert(
                            (target.section(), story, target.paragraph()),
                            after.as_str(),
                        );
                    }
                },
                Operation::NoteText { index, after, .. } => {
                    overrides.notes.insert(*index, after.as_str());
                },
                Operation::AnnotationText { index, after, .. } => {
                    overrides.comments.insert(*index, after.as_str());
                },
                _ => {},
            }
        }
        overrides
    }
}

pub(super) fn verify_cell(
    source: &Package,
    candidate: &Package,
    key: crate::model::provenance::CellKey,
    text: &str,
) -> Result<(), Error> {
    let mut targets = Overrides::default();
    targets.cells.insert(key, text);
    // The body run editor already checked the change of text in this
    // cell. Its field offsets move with that text, but no other field can.
    if !source.fields().is_empty() {
        super::run_fields::verify(source, candidate)?;
        let indices = |p: &Package| -> Result<Vec<usize>, Error> {
            let (t, r, c) = key;
            let cell = p
                .tables()
                .get(t)
                .and_then(|t| t.rows().get(r))
                .and_then(|r| r.cells().get(c))
                .ok_or(Error::PatchConflict)?;
            Ok(cell
                .story_events()
                .iter()
                .filter_map(|event| match event {
                    crate::CellStoryEvent::Field(field) => Some(field.field_index),
                    _ => None,
                })
                .collect())
        };
        targets.moved_fields = indices(source)?;
        if targets.moved_fields != indices(candidate)? {
            return Err(Error::unsupported_source(
                "the edit would move a field outside its RTF cell",
            ));
        }
    }
    verify(source, candidate, &targets)
}

pub(super) fn same_cell_format(
    source: &Package,
    candidate: &Package,
    (t, r, c): crate::model::provenance::CellKey,
    dest: usize,
    count: usize,
) -> bool {
    (0..count).all(|i| {
        let Some(a) = source.cell_paragraph(t, r, c, i) else {
            return false;
        };
        let Some(b) = candidate.cell_paragraph(t, r, dest, i) else {
            return false;
        };
        a.format().raw() == b.format().raw()
            && a.run_count() == b.run_count()
            && (0..a.run_count()).all(|j| {
                a.run(j)
                    .zip(b.run(j))
                    .is_some_and(|(x, y)| x.text() == y.text() && x.same_format(y))
            })
    })
}

fn nested_matches(a: &crate::Cell<'_>, b: &crate::Cell<'_>, overrides: &Overrides<'_>) -> bool {
    let mut tables = a.nested_tables().iter().zip(b.nested_tables());
    a.nested_tables().len() == b.nested_tables().len()
        && tables.all(|(a, b)| {
            a.text_offset == b.text_offset
                && a.table.row_count() == b.table.row_count()
                && a.table
                    .rows()
                    .iter()
                    .zip(b.table.rows())
                    .enumerate()
                    .all(|(r, (xrow, b))| {
                        let Some(row) = a.table.inner_rows.get(r) else {
                            return false;
                        };
                        let a = xrow;
                        a.cell_count() == b.cell_count()
                            && a.cells()
                                .iter()
                                .zip(b.cells())
                                .enumerate()
                                .all(|(i, (x, y))| {
                                    let changed = row
                                        .cells
                                        .get(i)
                                        .and_then(|s| s.terminator)
                                        .and_then(|k| overrides.nested.get(&k))
                                        .copied();
                                    y.text() == changed.unwrap_or_else(|| x.text())
                                        && (changed.is_some() || x.paragraphs() == y.paragraphs())
                                        && x.layout() == y.layout()
                                        && x.borders() == y.borders()
                                        && x.shading() == y.shading()
                                        && x.merge() == y.merge()
                                        && x.right_boundary() == y.right_boundary()
                                        && nested_matches(x, y, overrides)
                                })
                    })
        })
}

/// Compare the reparsed candidate with the source on every retained story.
fn verify(source: &Package, candidate: &Package, overrides: &Overrides<'_>) -> Result<(), Error> {
    let changed = |reason: &'static str| Error::unsupported_source(reason);
    if source.text() != candidate.text() || source.paragraph_count() != candidate.paragraph_count()
    {
        return Err(changed("destination edit changed the body story"));
    }

    let source_tables = source.tables();
    let candidate_tables = candidate.tables();
    if source_tables.len() != candidate_tables.len() {
        return Err(changed("destination edit changed the table structure"));
    }
    for (table_index, (left, right)) in source_tables.iter().zip(candidate_tables).enumerate() {
        if left.row_count() != right.row_count() {
            return Err(changed("destination edit changed the table structure"));
        }
        for (row_index, (left, right)) in left.rows().iter().zip(right.rows()).enumerate() {
            if left.cell_count() != right.cell_count() {
                return Err(changed("destination edit changed the table structure"));
            }
            for (cell_index, (left, right)) in left.cells().iter().zip(right.cells()).enumerate() {
                let replacement = overrides.cells.get(&(table_index, row_index, cell_index));
                let expected = replacement.copied().unwrap_or_else(|| left.text());
                if right.text() != expected
                    || (!overrides.cells.is_empty()
                        && replacement.is_none()
                        && (left.paragraphs() != right.paragraphs()
                            || !same_cell_format(
                                source,
                                candidate,
                                (table_index, row_index, cell_index),
                                cell_index,
                                left.paragraphs().len(),
                            )))
                    || left.nested_tables().len() != right.nested_tables().len()
                    || (!overrides.nested.is_empty() && !nested_matches(left, right, overrides))
                    || left.right_boundary() != right.right_boundary()
                    || left.merge() != right.merge()
                {
                    return Err(changed(
                        "destination edit changed table-cell content outside its target",
                    ));
                }
            }
        }
    }

    let source_sections = source.sections();
    let candidate_sections = candidate.sections();
    if source_sections.len() != candidate_sections.len() {
        return Err(changed("destination edit changed the section structure"));
    }
    for (section_index, (left, right)) in source_sections.iter().zip(candidate_sections).enumerate()
    {
        if left.headers_footers.len() != right.headers_footers.len() {
            return Err(changed(
                "destination edit changed the header/footer structure",
            ));
        }
        for (story_index, (left, right)) in left
            .headers_footers
            .iter()
            .zip(&right.headers_footers)
            .enumerate()
        {
            if left.header_type != right.header_type
                || left.paragraphs.len() != right.paragraphs.len()
            {
                return Err(changed(
                    "destination edit changed the header/footer structure",
                ));
            }
            for (paragraph_index, (left_paragraph, right_paragraph)) in
                left.paragraphs.iter().zip(&right.paragraphs).enumerate()
            {
                let expected = overrides
                    .stories
                    .get(&(section_index, story_index, paragraph_index))
                    .copied()
                    .or_else(|| {
                        source.header_paragraph_text(section_index, story_index, paragraph_index)
                    });
                if candidate.header_paragraph_text(section_index, story_index, paragraph_index)
                    != expected
                    || left_paragraph.paragraph != right_paragraph.paragraph
                {
                    return Err(changed(
                        "destination edit changed header/footer content outside its target",
                    ));
                }
            }
        }
    }

    let source_notes = source.notes();
    let candidate_notes = candidate.notes();
    if source_notes.len() != candidate_notes.len() {
        return Err(changed("destination edit changed the note structure"));
    }
    for (index, (left, right)) in source_notes.iter().zip(candidate_notes).enumerate() {
        let expected = overrides
            .notes
            .get(&index)
            .copied()
            .or_else(|| source.note_paragraph_text(index));
        if candidate.note_paragraph_text(index) != expected
            || left.is_footnote != right.is_footnote
            || left.reference != right.reference
            || left.position != right.position
        {
            return Err(changed(
                "destination edit changed note content outside its target",
            ));
        }
    }

    let annotations_equal = source.annotations().len() == candidate.annotations().len()
        && source
            .annotations()
            .iter()
            .zip(candidate.annotations())
            .enumerate()
            .all(|(index, (left, right))| {
                let expected = overrides
                    .comments
                    .get(&index)
                    .copied()
                    .unwrap_or_else(|| left.text.as_ref());
                right.text == expected
                    && left.position == right.position
                    && left.author == right.author
                    && left.id == right.id
            });
    let fields_equal = source.fields().len() == candidate.fields().len()
        && source
            .fields()
            .iter()
            .zip(candidate.fields())
            .enumerate()
            .all(|(i, (left, right))| {
                left.instruction == right.instruction
                    && left.result == right.result
                    && left.owner == right.owner
                    && (left.owner != crate::FieldOwner::Body
                        || left.position == right.position
                        || overrides.moved_fields.binary_search(&i).is_ok())
            });
    if !annotations_equal
        || !fields_equal
        || source.pictures() != candidate.pictures()
        || source.shapes().len() != candidate.shapes().len()
        || source.objects().len() != candidate.objects().len()
        || source.styles().len() != candidate.styles().len()
        || source.lists().len() != candidate.lists().len()
        || source.opaque().len() != candidate.opaque().len()
        || source.revisions().len() != candidate.revisions().len()
    {
        return Err(changed(
            "destination edit changed unrelated document content",
        ));
    }
    Ok(())
}

fn allocation_error(resource: &'static str, requested: usize) -> Error {
    Error::Rtf(crate::Error::AllocationFailed {
        resource,
        requested,
    })
}

/// A nested table is anchored in the outer cell's original text. Its
/// position may cease to exist only in the proposed replacement.
pub(super) fn cell_error(
    source: &Package,
    path: &super::TableCellPath,
    cell: &crate::Cell<'_>,
    text: &str,
    error: crate::Error,
) -> Error {
    if path.nested.is_empty()
        && cell
            .nested_tables()
            .iter()
            .any(|table| !text.is_char_boundary(table.text_offset))
    {
        let key = (
            path.root.table_index,
            path.root.row_index,
            path.root.cell_index,
        );
        let math =
            source.model().text_provenance().equations.iter().any(
                |eq| matches!(eq.place, crate::math::Place::Cell(owner, true) if owner == key),
            );
        return Error::Refused(super::Refusal::new(
            super::RefusalKind::UnsupportedProperty,
            "text",
            if math {
                "the replacement would displace a nested table containing an equation, edit the text beside the table in Word"
            } else {
                "the replacement would displace a nested table, edit the text beside it in Word"
            },
        ));
    }
    error.into()
}
