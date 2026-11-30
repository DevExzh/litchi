//! Paragraph insertion, removal, moves and swaps on producer RTF by source
//! splicing.
//!
//! The lifecycle projection and the ordinary paragraph map accept only plain
//! ASCII bodies with default formatting, so producer RTF (Word, LibreOffice,
//! WordPad: `\pard` paragraph properties, character-formatting groups,
//! fonts and colours) was refused. This seam instead cuts the body into the
//! source blocks its root-level `\par` and `\row` controls delimit
//! (paragraph segments, and table rows that keep their place among the
//! paragraphs that do not move) and inserts, removes, moves or exchanges
//! whole paragraph segments. Every byte outside the changed segments is
//! copied verbatim, so a move and its inverse move restore the source bytes
//! where nothing below applies.
//!
//! Three producer shapes need more than a cut, and their results are
//! value-exact rather than byte-exact:
//!
//! - a formatting group that holds several paragraphs
//!   (`{\f1 one\par two\par}`) is first rewritten as one group per
//!   paragraph, each later group replaying the control words set before it;
//! - a paragraph that relied on root-level state its old neighbour set gets
//!   that state replayed (the control words since the last `\pard` and
//!   `\plain`) wherever its predecessor changed; table rows always do;
//! - an inserted paragraph is a group, `{\pard\plain text\par}`, so the
//!   blocks after it keep the state they had.
//!
//! RTF state is positional and anchored content (fields, pictures,
//! bookmarks) can span segments. Rather than model those rules, the
//! candidate is reparsed with the source's open policy and must read back as
//! the expected paragraph list, each paragraph with its exact text, paragraph
//! properties and runs, every table unchanged, and every other collection
//! unchanged (or, for a removal, smaller by what the removed segment held,
//! with no bookmark or comment range cut). Anything else is a typed refusal
//! that names what moved.
//!
//! A root-level section break (`\sect` and the section controls after it)
//! is a block of its own that keeps its place among the paragraphs, like a
//! table row; every section must read back with its properties and headers
//! unchanged.

use std::ops::Range;

use bumpalo::Bump;

use super::{Commit, Error, Operation, Package, semantic_changes};
use crate::lexer::{ControlWord, Lexer, Token};

/// One body block: a paragraph segment or a table row.
struct Block {
    range: Range<usize>,
    paragraph: bool,
}

/// Whether a root-level control word resets paragraph or character state.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Reset {
    None,
    Paragraph,
    Character,
}

/// Where the body cut stands at the root while the tokens are read.
///
/// - `Normal`: between paragraphs or inside one.
/// - `Row`: inside a table row, from `\trowd` or `\intbl` at the root
///   through its `\row`. Its cell `\par` and `\cell` controls are not body
///   paragraph boundaries.
/// - `Section`: after a root-level section break, while root-level control
///   words other than `\pard` follow it. The break and those controls are a
///   block of their own that is not a body paragraph.
/// - `AwaitingGroupClose { ends_row }`: a `\par` ended a paragraph inside a
///   formatting group (`{\b text\par}`, as Word and WordPad write), or a
///   `\row` ended a table row inside one (`ends_row`). The boundary falls
///   where the group closes back to the root; only whitespace may come first.
///
/// ```text
/// Normal  --root \trowd or \intbl------------> Row
/// Row     --root \row------------------------> Normal
/// Row     --\row inside a formatting group---> AwaitingGroupClose { ends_row: true }
/// Normal  --\par inside a formatting group---> AwaitingGroupClose { ends_row: false }
/// AwaitingGroupClose --group closes to root--> Normal
/// Normal  --root section break---------------> Section
/// Section --root control word but \pard------> Section
/// Section --any other token------------------> Normal, which then reads that token
/// ```
///
/// A body that ends in `Row`, or in `AwaitingGroupClose { ends_row: true }`,
/// has a table row without its own `\row`.
#[derive(Clone, Copy, PartialEq, Eq)]
enum RootState {
    Normal,
    Row,
    Section,
    AwaitingGroupClose { ends_row: bool },
}

const GROUP_CONTINUES: &str = "a paragraph ends inside a group that continues with more content";

/// One paragraph's source segment: from the end of the previous paragraph's
/// boundary through the end of its own `\par` (and the delimiter space that
/// belongs to that control word).
struct Segments {
    ranges: Vec<Range<usize>>,
    /// Every body block in source order: paragraph segments and table rows
    /// (`\trowd` or `\intbl` through `\row`), which are not body
    /// paragraphs and keep their place among the paragraphs that do not
    /// move.
    blocks: Vec<Block>,
    /// The block of each paragraph.
    paragraph_blocks: Vec<usize>,
    /// Where the body holds control words the lexer does not know.
    unknown: Vec<usize>,
    /// The root-level control words that set paragraph or character state,
    /// in source order, with whether each is `\pard` or `\plain`.
    controls: Vec<(Range<usize>, Reset)>,
    /// Whether the last paragraph has no `\par` of its own: its segment ends
    /// before the root group's closing brace.
    unterminated_last: bool,
}

/// One paragraph of the expected result: a source paragraph, or the
/// paragraph an insertion authors.
#[derive(Clone, Copy)]
enum Slot<'a> {
    Source(usize),
    New(&'a str),
    /// A source paragraph whose alignment is set to the given value.
    Realigned(usize, crate::Alignment),
}

/// Publishes one paragraph insertion, removal, move or swap on a producer
/// source.
pub(super) fn commit(source: Package, operation: &Operation) -> Result<Commit, Error> {
    super::ensure_changed_publication_allowed(&source)?;
    let count = source.paragraph_count();
    let (order, touched) = match operation {
        Operation::RestoreParagraph { position, text } => {
            if *position > count {
                return Err(Error::ParagraphOutOfRange {
                    position: *position,
                    count,
                });
            }
            let mut order: Vec<Slot<'_>> = (0..count).map(Slot::Source).collect();
            order.insert(*position, Slot::New(text));
            (order, Vec::new())
        },
        Operation::RemoveParagraph { position, text } => {
            check_text(&source, *position, text)?;
            let order = (0..count)
                .filter(|index| index != position)
                .map(Slot::Source)
                .collect();
            (order, vec![*position])
        },
        Operation::MoveParagraph {
            position,
            final_position,
            text,
        } => {
            check_text(&source, *position, text)?;
            let mut order: Vec<usize> = (0..count).filter(|index| index != position).collect();
            if *final_position > order.len() {
                return Err(Error::ParagraphOutOfRange {
                    position: *final_position,
                    count,
                });
            }
            order.insert(*final_position, *position);
            (
                order.into_iter().map(Slot::Source).collect(),
                vec![*position, *final_position],
            )
        },
        Operation::SwapParagraph {
            first,
            second,
            first_text,
            second_text,
        } => {
            check_text(&source, *first, first_text)?;
            check_text(&source, *second, second_text)?;
            let mut order: Vec<usize> = (0..count).collect();
            order.swap(*first, *second);
            (
                order.into_iter().map(Slot::Source).collect(),
                vec![*first, *second],
            )
        },
        _ => {
            return Err(Error::unsupported_operation(
                "body splices and retained-destination edits cannot compose safely",
            ));
        },
    };
    let source_bytes = source.source_bytes().ok_or(Error::unsupported_operation(
        "snapshot has no exact RTF source",
    ))?;
    if crate::compressed::is_compressed_rtf(source_bytes) {
        return Err(Error::unsupported_source(
            "producer paragraph splicing refuses compressed RTF",
        ));
    }
    let input = std::str::from_utf8(source_bytes).map_err(|_error| {
        Error::unsupported_source(
            "producer paragraph splicing requires an ASCII or UTF-8 transport",
        )
    })?;
    // A formatting group that holds several paragraphs is first rewritten
    // as one group per paragraph (the result is then value-exact, not
    // byte-exact); the readback below proves the rewrite kept every run.
    let normalized;
    let (source_bytes, cut) = match segments(&source, input) {
        Ok(cut) => (source_bytes, cut),
        Err(error @ Error::Refused(refusal))
            if refusal.kind() == super::RefusalKind::UnsupportedContent
                && refusal.reason() == GROUP_CONTINUES =>
        {
            normalized = split_paragraph_groups(&source, input)?.ok_or(error)?;
            let cut = segments(&source, &normalized)?;
            (normalized.as_bytes(), cut)
        },
        Err(error) => return Err(error),
    };
    if cut.ranges.len() != count {
        return Err(Error::unsupported_source(
            "the body's paragraphs are not delimited by root-level \\par controls",
        ));
    }
    let last = count.saturating_sub(1);
    if cut.unterminated_last
        && touched.contains(&last)
        && !matches!(operation, Operation::RemoveParagraph { .. })
    {
        return Err(Error::unsupported_source(
            "the last paragraph has no \\par of its own and cannot move",
        ));
    }
    // The exact splice first; when a paragraph relied on state its old
    // neighbours set at the root, the splice again with that state replayed
    // where the order changed (value-exact).
    let removed = match operation {
        Operation::RemoveParagraph { position, .. } => {
            let range = cut.ranges.get(*position).cloned().unwrap_or_default();
            if cut.unknown.iter().any(|offset| range.contains(offset)) {
                return Err(Error::unsupported_source(
                    "the removed paragraph holds control words this reader does not know",
                ));
            }
            source_bytes.get(range)
        },
        _ => None,
    };
    let attempt = |replay: bool| -> Result<(Vec<u8>, Package), Error> {
        let bytes = splice(
            source_bytes,
            &cut,
            operation,
            &order,
            replay,
            source.limits(),
        )?;
        let snapshot =
            Package::from_bytes_with_options(&bytes, source.options()).map_err(|_error| {
                Error::unsupported_source("the spliced paragraph segments do not parse as RTF")
            })?;
        verify(&source, &snapshot, &order, removed)?;
        Ok((bytes, snapshot))
    };
    let (bytes, snapshot) = match attempt(false) {
        Ok(done) => done,
        Err(first @ Error::Refused(refusal))
            if refusal.kind() == super::RefusalKind::UnsupportedContent
                && !cut.controls.is_empty() =>
        {
            attempt(true).map_err(|_second| first)?
        },
        Err(error) => return Err(error),
    };
    // The inverse move or swap must be plannable on the candidate the same
    // way, so the edit is reversible through this seam too. (A removal's
    // inverse is an insertion, which this seam does not plan.)
    if matches!(
        operation,
        Operation::RemoveParagraph { .. } | Operation::RestoreParagraph { .. }
    ) {
        let delta = semantic_changes(std::slice::from_ref(operation), &[]);
        return Ok(Commit::new(source, snapshot, 1, delta));
    }
    let candidate_input = std::str::from_utf8(&bytes).map_err(|_error| {
        Error::unsupported_source("the spliced paragraph segments are not UTF-8")
    })?;
    if segments(&snapshot, candidate_input)?.ranges.len() != snapshot.paragraph_count() {
        return Err(Error::unsupported_source(
            "the spliced paragraphs would not be delimited by root-level \\par controls",
        ));
    }
    let delta = semantic_changes(std::slice::from_ref(operation), &[]);
    Ok(Commit::new(source, snapshot, 1, delta))
}

/// Publishes one paragraph text replacement on a producer source.
///
/// The paragraph's segment keeps every control word, every destination
/// (generated list markers, bookmarks, fields, pictures) and every
/// formatting group; only its visible text changes: the replacement takes
/// the place of the first text token, in that token's character formatting,
/// and the paragraph's other text tokens are removed. Every byte outside the
/// segment is copied verbatim. The candidate is reparsed and must read back
/// with the new text, every other paragraph, table and section unchanged,
/// and no anchored content lost.
pub(super) fn commit_text(source: Package, operation: &Operation) -> Result<Commit, Error> {
    let Operation::Text {
        span,
        after,
        raw_structure: None,
        ..
    } = operation
    else {
        return Err(Error::unsupported_operation(
            "producer paragraph text replacement takes one paragraph and single-line text",
        ));
    };
    if after.contains('\n') {
        return Err(Error::unsupported_operation(
            "producer paragraph text replacement takes one paragraph and single-line text",
        ));
    }
    super::ensure_changed_publication_allowed(&source)?;
    let position = paragraph_at(&source, *span)?;
    let source_bytes = source.source_bytes().ok_or(Error::unsupported_operation(
        "snapshot has no exact RTF source",
    ))?;
    if crate::compressed::is_compressed_rtf(source_bytes) {
        return Err(Error::unsupported_source(
            "producer paragraph splicing refuses compressed RTF",
        ));
    }
    // RTF syntax is ASCII: an 8-bit transport is cut on a view whose
    // non-ASCII bytes are one `?` each, which keeps every byte offset and
    // cannot join a control word; the output is spliced from the source
    // bytes.
    let view;
    let input = match std::str::from_utf8(source_bytes) {
        Ok(input) => input,
        Err(_) => {
            view = source_bytes
                .iter()
                .map(|byte| {
                    if byte.is_ascii() {
                        char::from(*byte)
                    } else {
                        '?'
                    }
                })
                .collect::<String>();
            view.as_str()
        },
    };
    let cut = segments_with(&source, input, true)?;
    // Before the first table row or section break the cut and the reader
    // agree paragraph for paragraph; the readback below proves the match.
    if cut.ranges.len() != source.paragraph_count()
        && cut.paragraph_blocks.get(position) != Some(&position)
    {
        return Err(Error::unsupported_source(
            "the body's paragraphs are not delimited by root-level \\par controls",
        ));
    }
    let range = cut
        .ranges
        .get(position)
        .cloned()
        .ok_or(Error::Internal("paragraph segment is missing"))?;
    // Control words this reader does not know stay in place: readers ignore
    // them, so they hold no paragraph text.
    let plan = plan_segment_text(&source, input, source_bytes, range)?;
    let order: Vec<Slot<'_>> = (0..source.paragraph_count())
        .map(|index| {
            if index == position {
                Slot::New(after)
            } else {
                Slot::Source(index)
            }
        })
        .collect();
    // The replacement takes the formatting of the first text run that
    // leaves it visible and outside any tracked change; later runs are
    // tried in turn.
    let mut refusal = None;
    for placement in plan.placements.iter().take(MAX_TEXT_PLACEMENTS) {
        let bytes = build_segment_text(source_bytes, &plan, placement, after);
        let attempt = Package::from_bytes_with_options(&bytes, source.options())
            .map_err(|_error| {
                Error::unsupported_source("the edited paragraph segment does not parse as RTF")
            })
            .and_then(|snapshot| {
                check_replaced_paragraph(&snapshot, position, after)?;
                verify(&source, &snapshot, &order, None)?;
                Ok(snapshot)
            });
        match attempt {
            Ok(snapshot) => {
                // The replaced text keeps its start; the change records it
                // for durable patches as the whole-body rewrite does.
                let after_span = super::TextSpan::new(span.start, span.start + after.len())?;
                let delta = super::semantic_changes_with_replacement(
                    std::slice::from_ref(operation),
                    &[(0, after_span)],
                    snapshot.text(),
                );
                return Ok(Commit::new(source, snapshot, 1, delta));
            },
            Err(error) => {
                refusal.get_or_insert(error);
            },
        }
    }
    Err(refusal.unwrap_or(Error::unsupported_source(
        "the paragraph has no visible text or paragraph mark to replace",
    )))
}

/// Whether any text run of `paragraph`, read from `candidate`, is hidden.
///
/// A run is hidden by its own `\v`, or by the `\v` of its character style
/// (`\csN`) or of its paragraph's style (`\sN`, style 0 when none is named,
/// the default paragraph style `\pard` resets to; RTF 1.9.1, "Style
/// Sheet"), inherited through `\sbasedonN`. A paragraph style that hides is
/// taken to hide every run, even one with `\v0`, which the read model does
/// not tell apart from no control.
pub(super) fn paragraph_hides_text(
    candidate: &Package,
    paragraph: crate::api::story::Paragraph<'_>,
) -> bool {
    let stylesheet = candidate.model().stylesheet();
    let style_hides = |style_type: crate::StyleType, id: Option<u16>| {
        let mut next = id.and_then(|id| stylesheet.get_typed(style_type, id));
        for _ in 0..MAX_STYLE_INHERITANCE {
            let Some(style) = next else {
                return false;
            };
            if style.formatting.hidden {
                return true;
            }
            next = style
                .based_on
                .and_then(|id| stylesheet.get_typed(style_type, id));
        }
        // A chain this long is refused rather than followed further.
        true
    };
    let paragraph_hidden = style_hides(
        crate::StyleType::Paragraph,
        paragraph.format().raw().paragraph_style.or(Some(0)),
    );
    paragraph.runs().any(|run| {
        let format = run.format().raw();
        !run.text().is_empty()
            && (format.hidden
                || paragraph_hidden
                || style_hides(crate::StyleType::Character, format.character_style))
    })
}

/// Publishes one paragraph's alignment on a producer source by setting the
/// alignment control of its own segment.
///
/// The alignment controls after the segment's last `\pard` are replaced, or
/// one is written after that `\pard` and the `\plain` and `\sN` controls
/// that follow it (or at the segment start), at the shallowest group depth
/// the paragraph reaches. Paragraph properties persist until the next
/// `\pard`, so when later paragraphs inherit the target's alignment, the
/// alignment control in effect at the end of its segment is copied to the
/// start of the next segment (and after each group close on the way back to
/// the changed group); that copy restores every inheriting paragraph. Where
/// no alignment control is in effect the copy is `\ql`, which is refused for
/// right-to-left text and for paragraphs whose style sets an alignment.
/// Every other byte is copied verbatim; the candidate must read back with
/// only that paragraph's alignment changed.
pub(super) fn commit_alignment(
    source: Package,
    position: usize,
    alignment: crate::Alignment,
) -> Result<Package, Error> {
    super::ensure_changed_publication_allowed(&source)?;
    let source_bytes = source.source_bytes().ok_or(Error::unsupported_operation(
        "snapshot has no exact RTF source",
    ))?;
    if crate::compressed::is_compressed_rtf(source_bytes) {
        return Err(Error::unsupported_source(
            "producer paragraph splicing refuses compressed RTF",
        ));
    }
    let view;
    let input = match std::str::from_utf8(source_bytes) {
        Ok(input) => input,
        Err(_) => {
            view = source_bytes
                .iter()
                .map(|byte| {
                    if byte.is_ascii() {
                        char::from(*byte)
                    } else {
                        '?'
                    }
                })
                .collect::<String>();
            view.as_str()
        },
    };
    let cut = segments_with(&source, input, true)?;
    if cut.ranges.len() != source.paragraph_count()
        && cut.paragraph_blocks.get(position) != Some(&position)
    {
        return Err(Error::unsupported_source(
            "the body's paragraphs are not delimited by root-level \\par controls",
        ));
    }
    let range = cut
        .ranges
        .get(position)
        .cloned()
        .ok_or(Error::Internal("paragraph segment is missing"))?;
    let arena = Bump::new();
    let mut lexer = Lexer::new_with_limits(input, &arena, source.limits())
        .for_document(source.options().leniency_value());
    let (tokens, spans) = lexer.tokenize_with_spans()?;
    let bytes = source_bytes;
    let control: &[u8] = match alignment {
        crate::Alignment::Left => br"\ql",
        crate::Alignment::Center => br"\qc",
        crate::Alignment::Right => br"\qr",
        crate::Alignment::Justify => br"\qj",
    };
    // Paragraph state through the end of the target's segment: per open
    // group, the alignment control in effect; whether a right-to-left
    // direction was set; and the target's own `\pard` run and alignment
    // controls at the shallowest depth its segment reaches.
    let mut in_effect: Vec<Option<Range<usize>>> = vec![None];
    let mut own_controls: Vec<Range<usize>> = Vec::new();
    // Where the new control goes, and whether it needs a delimiter space
    // of its own (at a segment start or after a group close, where text may
    // follow).
    let mut insert_at = (range.start, true);
    let mut segment_depth = None;
    let mut in_pard_run = false;
    // Whether the target's own paragraph break has been read.
    let mut ended = false;
    let mut rtl = false;
    let mut cursor = tokens.len();
    for (index, (token, span)) in tokens.iter().zip(&spans).enumerate() {
        if span.start >= range.end {
            cursor = index;
            break;
        }
        let raw = bytes.get(span.clone()).unwrap_or_default();
        let depth = in_effect.len().saturating_sub(1);
        let in_target = span.start >= range.start;
        if in_target && segment_depth.is_none() {
            segment_depth = Some(depth);
        }
        let at_segment_depth = in_target && segment_depth == Some(depth);
        if in_target && in_pard_run {
            if at_segment_depth
                && matches!(
                    token,
                    Token::Control(ControlWord::Plain | ControlWord::ParagraphStyle(_))
                )
            {
                insert_at = (control_end(bytes, span), false);
            } else if !matches!(token, Token::Text(text) if text.trim().is_empty()) {
                in_pard_run = false;
            }
        }
        rtl |= is_right_to_left(raw);
        match token {
            Token::OpenBrace => {
                let current = in_effect.last().cloned().flatten();
                in_effect.push(current);
            },
            Token::CloseBrace => {
                if in_effect.len() > 1 {
                    in_effect.pop();
                }
                // A paragraph that starts inside a group continues after the
                // group closes; what was written inside it ends there.
                let outer = in_effect.len().saturating_sub(1);
                if in_target && !ended && segment_depth.is_some_and(|segment| outer < segment) {
                    segment_depth = Some(outer);
                    own_controls.clear();
                    insert_at = (span.end, true);
                    in_pard_run = false;
                }
            },
            Token::Control(ControlWord::Pard) => {
                if let Some(level) = in_effect.last_mut() {
                    *level = None;
                }
                if at_segment_depth {
                    own_controls.clear();
                    insert_at = (control_end(bytes, span), false);
                    in_pard_run = true;
                }
            },
            Token::Control(
                ControlWord::Par
                | ControlWord::TableCell
                | ControlWord::TableRow
                | ControlWord::SectionBreak,
            ) if in_target => ended = true,
            Token::Control(_) if is_alignment_control(raw) => {
                if let Some(level) = in_effect.last_mut() {
                    *level = Some(span.clone());
                }
                if at_segment_depth {
                    own_controls.push(span.clone());
                }
            },
            _ => {},
        }
    }
    // The new control is in effect from the group it is written in, the
    // shallowest one the target's segment reaches, until that group closes
    // or a `\pard` or alignment control in it takes over. Inside that span
    // each restore point gets the alignment in effect there in the source:
    // the target's end, and each group close that returns from there
    // towards the changed group. The inheriting paragraphs start before the
    // span ends.
    let change_depth = segment_depth.unwrap_or(0);
    let mut depth = in_effect.len().saturating_sub(1);
    let mut restores: Vec<(usize, Option<Range<usize>>)> = Vec::new();
    let mut stop = range.end;
    let mut crosses_row = false;
    if change_depth >= 1 && depth >= change_depth {
        restores.push((range.end, in_effect.last().cloned().flatten()));
        let mut lowest = depth;
        stop = bytes.len();
        for (token, span) in tokens.iter().zip(&spans).skip(cursor) {
            let raw = bytes.get(span.clone()).unwrap_or_default();
            match token {
                Token::OpenBrace => depth += 1,
                Token::CloseBrace => {
                    depth = depth.saturating_sub(1);
                    if depth < change_depth {
                        stop = span.start;
                        break;
                    }
                    if depth < lowest {
                        lowest = depth;
                        let level = in_effect.get(depth).cloned().flatten();
                        restores.push((span.end, level));
                    }
                },
                Token::Control(ControlWord::Pard) if depth == change_depth && lowest == depth => {
                    stop = span.start;
                    break;
                },
                Token::Control(_)
                    if depth == change_depth && lowest == depth && is_alignment_control(raw) =>
                {
                    stop = span.start;
                    break;
                },
                Token::Control(ControlWord::TableRowDefaults | ControlWord::InTable) => {
                    crosses_row = true;
                },
                _ => {},
            }
            rtl |= is_right_to_left(raw);
        }
    }
    let inheritors: Vec<usize> = cut
        .ranges
        .iter()
        .enumerate()
        .skip(position.saturating_add(1))
        .take_while(|(_, next)| next.start < stop)
        .map(|(index, _)| index)
        .collect();
    let mut insertions: Vec<(usize, Vec<u8>)> = Vec::new();
    if !inheritors.is_empty() {
        if crosses_row {
            return Err(Error::unsupported_source(
                "a table row inherits the realigned paragraph's alignment",
            ));
        }
        for (at, level) in &restores {
            let restore = match level {
                Some(span) => {
                    let raw = bytes.get(span.clone()).unwrap_or_default();
                    raw.strip_suffix(b" ").unwrap_or(raw).to_vec()
                },
                None => {
                    // Without an alignment control a paragraph takes its
                    // style's alignment, or its writing direction's start;
                    // an explicit `\ql` keeps that only for left-to-right
                    // paragraphs whose styles set no alignment.
                    if rtl {
                        return Err(Error::unsupported_source(
                            "right-to-left paragraphs inherit the realigned paragraph's default alignment",
                        ));
                    }
                    if inheritors
                        .iter()
                        .any(|&index| inherits_style_alignment(&source, index))
                    {
                        return Err(Error::unsupported_source(
                            "paragraphs that inherit the realigned paragraph's alignment take it from their style",
                        ));
                    }
                    br"\ql".to_vec()
                },
            };
            insertions.push((*at, restore));
        }
    }
    let mut output = Vec::with_capacity(bytes.len().saturating_add(8));
    let mut copied = 0usize;
    if own_controls.is_empty() {
        let (at, delimited) = insert_at;
        output.extend_from_slice(bytes.get(..at).unwrap_or_default());
        output.extend_from_slice(control);
        if delimited {
            output.push(b' ');
        }
        copied = at;
    } else {
        for span in &own_controls {
            output.extend_from_slice(bytes.get(copied..span.start).unwrap_or_default());
            output.extend_from_slice(control);
            if bytes
                .get(span.clone())
                .is_some_and(|raw| raw.ends_with(b" "))
            {
                output.push(b' ');
            }
            copied = span.end;
        }
    }
    for (at, restore) in &insertions {
        output.extend_from_slice(bytes.get(copied..*at).unwrap_or_default());
        output.extend_from_slice(restore);
        output.push(b' ');
        copied = *at;
    }
    output.extend_from_slice(bytes.get(copied..).unwrap_or_default());
    let snapshot =
        Package::from_bytes_with_options(&output, source.options()).map_err(|_error| {
            Error::unsupported_source("the realigned paragraph segment does not parse as RTF")
        })?;
    let order: Vec<Slot<'_>> = (0..source.paragraph_count())
        .map(|index| {
            if index == position {
                Slot::Realigned(index, alignment)
            } else {
                Slot::Source(index)
            }
        })
        .collect();
    verify(&source, &snapshot, &order, None)?;
    Ok(snapshot)
}

/// Where a control written after the control word at `span` goes: before
/// the word's delimiter space (`\s1 ` becomes `\s1\qc `), or right after a
/// word that has none.
fn control_end(bytes: &[u8], span: &Range<usize>) -> usize {
    if bytes
        .get(span.clone())
        .is_some_and(|raw| raw.ends_with(b" "))
    {
        span.end - 1
    } else {
        span.end
    }
}

/// Whether the control word at `raw` sets paragraph alignment (`\ql`, `\qc`,
/// `\qr`, `\qj`, `\qd`, `\qt`, `\qkN`).
fn is_alignment_control(raw: &[u8]) -> bool {
    matches!(
        control_name(raw),
        b"ql" | b"qc" | b"qr" | b"qj" | b"qd" | b"qt" | b"qk"
    )
}

/// Whether the control word at `raw` sets a right-to-left paragraph,
/// section or document direction.
fn is_right_to_left(raw: &[u8]) -> bool {
    matches!(control_name(raw), b"rtlpar" | b"rtlsect" | b"rtldoc")
}

/// Whether body paragraph `index` of `source` takes an alignment other than
/// left, or a writing direction, from its paragraph style.
fn inherits_style_alignment(source: &Package, index: usize) -> bool {
    let Some(paragraph) = source.body().paragraphs().nth(index) else {
        return true;
    };
    let stylesheet = source.model().stylesheet();
    let mut next = stylesheet.get_typed(
        crate::StyleType::Paragraph,
        paragraph.format().raw().paragraph_style.unwrap_or(0),
    );
    for _ in 0..MAX_STYLE_INHERITANCE {
        let Some(style) = next else {
            return false;
        };
        if let Some(format) = &style.paragraph
            && (format.alignment != crate::Alignment::Left || format.direction.is_some())
        {
            return true;
        }
        next = style
            .based_on
            .and_then(|id| stylesheet.get_typed(crate::StyleType::Paragraph, id));
    }
    true
}

/// Most `\sbasedonN` links followed when resolving whether a style hides
/// text.
const MAX_STYLE_INHERITANCE: usize = 32;

/// Most text-run placements one paragraph text replacement tries; each costs
/// one reparse of the candidate.
const MAX_TEXT_PLACEMENTS: usize = 8;

/// Check that paragraph `position` of `candidate` reads back as `text` in
/// visible runs that no tracked change covers.
fn check_replaced_paragraph(candidate: &Package, position: usize, text: &str) -> Result<(), Error> {
    let mut start = 0usize;
    let mut replaced = None;
    for (index, paragraph) in candidate.body().paragraphs().enumerate() {
        if index == position {
            replaced = Some(paragraph);
            break;
        }
        start = start.saturating_add(paragraph.len()).saturating_add(1);
    }
    let paragraph = replaced.ok_or(Error::unsupported_source(
        "the spliced paragraph segments do not read back as the expected paragraph count",
    ))?;
    if paragraph.to_text() != text {
        return Err(Error::unsupported_source(
            "the paragraph's text is held by a field, note or other destination the replacement cannot change",
        ));
    }
    if paragraph_hides_text(candidate, paragraph) {
        return Err(Error::unsupported_source(
            "the paragraph has no visible text run to take the replacement",
        ));
    }
    let end = start.saturating_add(paragraph.len());
    if candidate
        .revisions()
        .iter()
        .any(|revision| revision.position < end.max(start + 1) && revision.range_end > start)
    {
        return Err(Error::unsupported_source(
            "the paragraph has no text run outside a tracked change to take the replacement",
        ));
    }
    Ok(())
}

/// The body paragraph whose whole text `span` covers.
pub(super) fn paragraph_at(source: &Package, span: super::TextSpan) -> Result<usize, Error> {
    let mut start = 0usize;
    for (position, paragraph) in source.body().paragraphs().enumerate() {
        let end = start.saturating_add(paragraph.len());
        if start == span.start && end == span.end {
            return Ok(position);
        }
        start = end.saturating_add(1);
    }
    Err(Error::unsupported_operation(
        "producer paragraph text replacement takes one whole paragraph",
    ))
}

/// Escape `text` as RTF body text.
fn encode_body_text(text: &str, output: &mut String) {
    for character in text.chars() {
        match character {
            '\\' | '{' | '}' => {
                output.push('\\');
                output.push(character);
            },
            '\t' => output.push_str("\\tab "),
            character if character.is_ascii() => output.push(character),
            character => {
                // A group keeps the one-character fallback count local.
                output.push_str("{\\uc1");
                for unit in character.encode_utf16(&mut [0; 2]) {
                    output.push_str(&format!("\\u{}?", unit.cast_signed()));
                }
                output.push('}');
            },
        }
    }
}

/// Whether the group whose `{` precedes `after` shows content of its own
/// in the paragraph: a field result, a picture, an object, a shape or
/// drawing, or a note or comment anchor.
fn holds_visible_content(after: &[u8]) -> bool {
    let after = after.trim_ascii_start();
    let Some(rest) = after.strip_prefix(b"\\") else {
        return false;
    };
    let rest = rest.strip_prefix(b"*\\").unwrap_or(rest);
    let word: Vec<u8> = rest
        .iter()
        .take_while(|byte| byte.is_ascii_alphabetic())
        .copied()
        .collect();
    matches!(
        word.as_slice(),
        b"field"
            | b"pict"
            | b"object"
            | b"shp"
            | b"shpgrp"
            | b"shppict"
            | b"nonshppict"
            | b"do"
            | b"footnote"
            | b"annotation"
            | b"atnid"
    )
}

/// Where a paragraph's new text may go, and the text it replaces.
struct SegmentPlan {
    /// The visible text tokens and text-producing controls to remove.
    deletions: Vec<Range<usize>>,
    /// Candidate insertion points in order: each visible text token, then
    /// the paragraph mark.
    placements: Vec<Placement>,
}

/// One insertion point for a paragraph's new text.
struct Placement {
    offset: usize,
    /// Whether a control word written without its delimiter (`\b0Old`)
    /// ends right before the point and would read a following digit or
    /// letter as part of itself.
    needs_delimiter: bool,
}

/// Plan the replacement of the visible text of the paragraph segment
/// `range`.
///
/// `input` is the cut view of `bytes`: the same bytes, or the same length
/// with non-ASCII bytes replaced.
fn plan_segment_text(
    source: &Package,
    input: &str,
    bytes: &[u8],
    range: Range<usize>,
) -> Result<SegmentPlan, Error> {
    let arena = Bump::new();
    let mut lexer = Lexer::new_with_limits(input, &arena, source.limits())
        .for_document(source.options().leniency_value());
    let (tokens, spans) = lexer.tokenize_with_spans()?;
    let needs_delimiter = |previous: Option<(usize, &Range<usize>)>| {
        previous.is_some_and(|(index, span)| {
            matches!(tokens.get(index), Some(Token::Control(_)))
                && bytes.get(span.clone()).is_some_and(|raw| {
                    raw.get(1).is_some_and(u8::is_ascii_alphabetic) && !raw.ends_with(b" ")
                })
        })
    };
    // Per group opened inside the segment: whether it is kept whole.
    let mut kept: Vec<bool> = Vec::new();
    let mut deletions: Vec<Range<usize>> = Vec::new();
    let mut placements = Vec::new();
    let mut last_par = None;
    let mut previous: Option<(usize, &Range<usize>)> = None;
    for (index, (token, span)) in tokens.iter().zip(&spans).enumerate() {
        if span.start < range.start {
            previous = Some((index, span));
            continue;
        }
        if span.end > range.end {
            break;
        }
        let inside_kept = kept.last().copied().unwrap_or(false);
        let visible = match token {
            Token::OpenBrace => {
                let after = bytes.get(span.end..).unwrap_or_default();
                if !inside_kept && holds_visible_content(after) {
                    return Err(Error::unsupported_source(
                        "the paragraph holds a field, picture, object, shape or note that the text replacement would leave in place",
                    ));
                }
                let trimmed = after.trim_ascii_start();
                kept.push(
                    inside_kept
                        || opens_destination(after)
                        || trimmed.starts_with(br"\listtext")
                        || trimmed.starts_with(br"\pntext"),
                );
                false
            },
            Token::CloseBrace => {
                kept.pop();
                false
            },
            _ if inside_kept => false,
            Token::Text(value) => !value.chars().all(|c| matches!(c, '\r' | '\n')),
            Token::Control(ControlWord::Par) => {
                last_par = Some(Placement {
                    offset: span.start,
                    needs_delimiter: needs_delimiter(previous),
                });
                false
            },
            // A line break is part of the replaced text.
            Token::Control(ControlWord::Line) => {
                deletions.push(span.clone());
                false
            },
            Token::Control(control) => {
                matches!(control, ControlWord::Unicode(_) | ControlWord::Tab)
                    || crate::parser::control_symbol_text(control).is_some()
            },
            Token::Binary(_) => false,
        };
        if visible {
            placements.push(Placement {
                offset: span.start,
                needs_delimiter: needs_delimiter(previous),
            });
            deletions.push(span.clone());
        }
        previous = Some((index, span));
    }
    placements.extend(last_par);
    if placements.is_empty() {
        return Err(Error::unsupported_source(
            "the paragraph has no visible text or paragraph mark to replace",
        ));
    }
    Ok(SegmentPlan {
        deletions,
        placements,
    })
}

/// The source with the plan's text removed and `text` written at
/// `placement`.
fn build_segment_text(
    bytes: &[u8],
    plan: &SegmentPlan,
    placement: &Placement,
    text: &str,
) -> Vec<u8> {
    let mut replacement = String::new();
    if placement.needs_delimiter {
        replacement.push(' ');
    }
    encode_body_text(text, &mut replacement);
    let insertion = placement.offset;
    let mut output = Vec::with_capacity(bytes.len().saturating_add(replacement.len()));
    let mut cursor = 0usize;
    let mut inserted = false;
    for deletion in plan
        .deletions
        .iter()
        .chain(std::iter::once(&(bytes.len()..bytes.len())))
    {
        if !inserted && insertion <= deletion.start {
            output.extend_from_slice(bytes.get(cursor..insertion).unwrap_or_default());
            output.extend_from_slice(replacement.as_bytes());
            cursor = insertion;
            inserted = true;
        }
        output.extend_from_slice(bytes.get(cursor..deletion.start).unwrap_or_default());
        cursor = deletion.end.max(cursor);
    }
    output.extend_from_slice(bytes.get(cursor..).unwrap_or_default());
    output
}

fn check_text(source: &Package, position: usize, text: &str) -> Result<(), Error> {
    if super::paragraph_text_at(source, position)? == text {
        Ok(())
    } else {
        Err(Error::StalePrecondition("paragraph text differs"))
    }
}

/// The source segment of each body paragraph.
pub(super) fn paragraph_ranges(source: &Package, input: &str) -> Result<Vec<Range<usize>>, Error> {
    Ok(segments(source, input)?.ranges)
}

/// Cuts the body into one source segment per paragraph.
fn segments(source: &Package, input: &str) -> Result<Segments, Error> {
    segments_with(source, input, false)
}

/// Cuts the body into one source segment per paragraph; with
/// `inner_boundaries`, a paragraph that ends inside a formatting group that
/// continues (`{\b one\par two\par}`) ends after its `\par`, inside the
/// group, instead of being refused. Such segments do not stand alone, so only
/// an edit inside one segment may use them.
fn segments_with(source: &Package, input: &str, inner_boundaries: bool) -> Result<Segments, Error> {
    let arena = Bump::new();
    let mut lexer = Lexer::new_with_limits(input, &arena, source.limits())
        .for_document(source.options().leniency_value());
    let (tokens, spans) = lexer.tokenize_with_spans()?;
    let bytes = input.as_bytes();
    let mut depth = 0_usize;
    let mut boundaries = Vec::new();
    let mut first_start = None;
    let mut root_end = None;
    // Per open group: whether it, or a group around it, is a destination
    // (header, note, field, picture, `\*` extension) whose `\par` controls
    // belong to another story.
    let mut destinations: Vec<bool> = Vec::new();
    let mut state = RootState::Normal;
    let mut first_fallback = None;
    // The generated list marker group (`{\listtext ...}`, `{\pntext ...}`)
    // that precedes a paragraph belongs to it: its start, and its end once
    // closed, while nothing else followed at the root.
    let mut marker: Option<(usize, Option<usize>)> = None;
    let mut controls = Vec::new();
    // Whether each boundary ends a block that is not a body paragraph (a
    // table row or a section break block).
    let mut rows: Vec<bool> = Vec::new();
    let mut unknown = Vec::new();
    // Where the paragraph a `\par` inside a formatting group ended would
    // end if the group continues; see `inner_boundaries`.
    let mut pending_boundary = 0usize;
    for (token, span) in tokens.iter().zip(&spans) {
        if state == RootState::Section {
            match token {
                Token::Control(control) if depth == 1 && !matches!(control, ControlWord::Pard) => {
                    continue;
                },
                _ => {
                    boundaries.push(span.start);
                    rows.push(true);
                    state = RootState::Normal;
                },
            }
        }
        if depth == 1 {
            match token {
                Token::OpenBrace => {
                    let after = bytes.get(span.end..).unwrap_or_default().trim_ascii_start();
                    marker = (after.starts_with(br"\listtext") || after.starts_with(br"\pntext"))
                        .then_some((span.start, None));
                },
                Token::Control(ControlWord::Pard) => {},
                Token::Text(text) if text.trim().is_empty() => {},
                _ => marker = None,
            }
        }
        if depth == 1
            && matches!(token, Token::Control(_))
            && !destinations.last().copied().unwrap_or(false)
        {
            let raw = bytes.get(span.clone()).unwrap_or_default();
            if sets_state(raw) {
                let reset = match control_name(raw) {
                    b"pard" => Reset::Paragraph,
                    b"plain" => Reset::Character,
                    _ => Reset::None,
                };
                controls.push((span.clone(), reset));
            }
        }
        if matches!(token, Token::Control(ControlWord::Unknown(..)))
            && !destinations.last().copied().unwrap_or(false)
        {
            unknown.push(span.start);
        }
        if let RootState::AwaitingGroupClose { ends_row } = state {
            match token {
                Token::CloseBrace => {
                    depth = depth.saturating_sub(1);
                    destinations.pop();
                    if depth == 1 {
                        boundaries.push(boundary_end(input, span.end));
                        rows.push(ends_row);
                        state = RootState::Normal;
                    }
                    continue;
                },
                Token::Text(text) if text.trim().is_empty() => continue,
                _ if inner_boundaries && !ends_row => {
                    boundaries.push(pending_boundary);
                    rows.push(false);
                    state = RootState::Normal;
                },
                _ => return Err(Error::unsupported_source(GROUP_CONTINUES)),
            }
        }
        let in_destination = destinations.last().copied().unwrap_or(false);
        match token {
            Token::OpenBrace => {
                let destination =
                    in_destination || opens_destination(bytes.get(span.end..).unwrap_or_default());
                if depth == 1 && !destination && first_start.is_none() {
                    // A group that opens with a paragraph reset is a
                    // paragraph of its own (an inserted one is written so).
                    let after = bytes.get(span.end..).unwrap_or_default().trim_ascii_start();
                    if boundaries.is_empty()
                        && after.starts_with(br"\pard")
                        && !after.get(5).is_some_and(u8::is_ascii_alphabetic)
                    {
                        first_start = Some(span.start);
                    } else {
                        first_fallback.get_or_insert(span.start);
                    }
                }
                depth += 1;
                destinations.push(destination);
            },
            Token::CloseBrace => {
                depth = depth.saturating_sub(1);
                destinations.pop();
                if depth == 0 && root_end.is_none() {
                    root_end = Some(span.start);
                }
                if depth == 1
                    && let Some((_, end @ None)) = &mut marker
                {
                    *end = Some(span.end);
                }
            },
            Token::Control(ControlWord::TableRowDefaults | ControlWord::InTable)
                if depth == 1 && !in_destination && state != RootState::Row =>
            {
                state = RootState::Row;
                if boundaries.is_empty() && first_start.is_none() {
                    first_start = Some(match marker {
                        Some((start, Some(_))) => start,
                        _ => first_fallback.unwrap_or(span.start),
                    });
                }
            },
            Token::Control(ControlWord::TableRow) if depth == 1 && state == RootState::Row => {
                boundaries.push(boundary_end(input, span.end));
                rows.push(true);
                state = RootState::Normal;
            },
            Token::Control(ControlWord::TableRow)
                if depth > 1 && state == RootState::Row && !in_destination =>
            {
                // A row that ends a formatting group (`{\b ...\row }`, as
                // Word writes it) ends where the group closes.
                state = RootState::AwaitingGroupClose { ends_row: true };
            },
            Token::Control(ControlWord::Par | ControlWord::TableCell)
                if state == RootState::Row => {},
            Token::Control(ControlWord::Pard)
                if depth == 1 && boundaries.is_empty() && state != RootState::Row =>
            {
                // The last paragraph reset before the first boundary opens
                // the first paragraph; header destinations precede it, and
                // so does a list marker group just before the reset.
                first_start = Some(match marker {
                    Some((start, Some(_))) => start,
                    _ => span.start,
                });
            },
            Token::Control(ControlWord::Par) if depth == 1 => {
                if boundaries.is_empty() && first_start.is_none() && first_fallback.is_none() {
                    // An empty first paragraph is its `\par` alone.
                    first_fallback = Some(span.start);
                }
                boundaries.push(boundary_end(input, span.end));
                rows.push(false);
            },
            Token::Text(text) if depth == 1 && first_start.is_none() && !text.trim().is_empty() => {
                // Without a `\pard`, the first paragraph starts at its first
                // text (`{\rtf1 1\par 2\par}`); controls before it stay
                // with the document. Readback refuses a paragraph that needs
                // them.
                first_fallback.get_or_insert(span.start);
            },
            Token::Control(ControlWord::Par)
                if depth > 1 && !in_destination && state != RootState::Row =>
            {
                // A `\par` that ends a character-formatting group bounds its
                // paragraph where the group closes back to the root; content
                // after it inside the group does not.
                state = RootState::AwaitingGroupClose { ends_row: false };
                pending_boundary = boundary_end(input, span.end);
            },
            Token::Control(ControlWord::TableRow | ControlWord::TableCell) if !in_destination => {
                return Err(Error::unsupported_source(
                    "producer paragraph splicing refuses table rows that do not open and close at the body's root",
                ));
            },
            Token::Control(ControlWord::SectionBreak)
                if depth == 1 && !in_destination && state == RootState::Normal =>
            {
                let start =
                    boundaries
                        .last()
                        .copied()
                        .or(first_start)
                        .ok_or(Error::unsupported_source(
                            "a section break precedes the body's first paragraph",
                        ))?;
                // `\sect` ends the paragraph it follows when no `\par` did.
                if tail_has_content(bytes.get(start..span.start).unwrap_or_default()) {
                    boundaries.push(span.start);
                    rows.push(false);
                }
                state = RootState::Section;
            },
            Token::Control(ControlWord::SectionBreak) if !in_destination => {
                return Err(Error::unsupported_source(
                    "producer paragraph splicing refuses section breaks inside groups or table rows",
                ));
            },
            _ => {},
        }
    }
    let first_start = first_start
        .or(first_fallback)
        .ok_or(Error::unsupported_source(
            "the first paragraph has no root-level \\pard or text that proves where it starts",
        ))?;
    let root_end = root_end.ok_or(Error::unsupported_source(
        "the RTF root group is not closed",
    ))?;
    // Document-level controls before the body are in effect everywhere.
    controls.retain(|(range, _)| range.start >= first_start);
    match state {
        RootState::Row | RootState::AwaitingGroupClose { ends_row: true } => {
            return Err(Error::unsupported_source(
                "a table row of the body has no \\row of its own",
            ));
        },
        RootState::Normal
        | RootState::Section
        | RootState::AwaitingGroupClose { ends_row: false } => {},
    }
    let mut blocks = Vec::new();
    blocks
        .try_reserve_exact(boundaries.len() + 1)
        .map_err(|_error| Error::Write("could not reserve paragraph segments".to_string()))?;
    let mut start = first_start;
    for (end, row) in boundaries.into_iter().zip(rows) {
        if end <= start {
            return Err(Error::unsupported_source(
                "a root-level \\par precedes the first paragraph's start",
            ));
        }
        blocks.push(Block {
            range: start..end,
            paragraph: !row,
        });
        start = end;
    }
    // Text after the last boundary is an unterminated last paragraph.
    let tail = bytes.get(start..root_end).unwrap_or_default();
    let unterminated_last = tail_has_content(tail);
    if unterminated_last {
        blocks.push(Block {
            range: start..root_end,
            paragraph: true,
        });
    }
    let paragraph_blocks: Vec<usize> = blocks
        .iter()
        .enumerate()
        .filter_map(|(index, block)| block.paragraph.then_some(index))
        .collect();
    let ranges = paragraph_blocks
        .iter()
        .filter_map(|&index| blocks.get(index).map(|block| block.range.clone()))
        .collect();
    Ok(Segments {
        ranges,
        blocks,
        paragraph_blocks,
        unknown,
        controls,
        unterminated_last,
    })
}

/// One root-level formatting group that holds a paragraph boundary
/// followed by more content.
struct SplitGroup {
    /// The group, `{` through `}`.
    range: Range<usize>,
    /// The spans of the group's own state-setting control words.
    controls: Vec<Range<usize>>,
    /// Each paragraph boundary end inside the group, with the number of
    /// `controls` before it.
    cuts: Vec<(usize, usize)>,
}

/// Rewrites every root-level formatting group that holds a `\par`
/// followed by more content (`{\f1 one\par two\par}`) as one group per
/// paragraph (`{\f1 one\par}{\f1 two\par}`). Each later group replays
/// the control words the source group set before it, so every paragraph
/// starts in the state it had. `None` when no group needs it.
fn split_paragraph_groups(source: &Package, input: &str) -> Result<Option<String>, Error> {
    let arena = Bump::new();
    let mut lexer = Lexer::new_with_limits(input, &arena, source.limits())
        .for_document(source.options().leniency_value());
    let (tokens, spans) = lexer.tokenize_with_spans()?;
    let bytes = input.as_bytes();
    let mut depth = 0_usize;
    let mut destinations: Vec<bool> = Vec::new();
    let mut open: Option<SplitGroup> = None;
    let mut after_par = false;
    let mut continued = false;
    let mut groups: Vec<SplitGroup> = Vec::new();
    for (token, span) in tokens.iter().zip(&spans) {
        let in_destination = destinations.last().copied().unwrap_or(false);
        match token {
            Token::OpenBrace => {
                let destination =
                    in_destination || opens_destination(bytes.get(span.end..).unwrap_or_default());
                if depth == 1 && !destination {
                    open = Some(SplitGroup {
                        range: span.start..span.start,
                        controls: Vec::new(),
                        cuts: Vec::new(),
                    });
                    after_par = false;
                    continued = false;
                } else if depth == 2 && after_par {
                    continued = true;
                }
                depth += 1;
                destinations.push(destination);
            },
            Token::CloseBrace => {
                depth = depth.saturating_sub(1);
                destinations.pop();
                if depth == 1
                    && let Some(mut group) = open.take()
                {
                    group.range.end = span.end;
                    if group.cuts.len() > 1 || (!group.cuts.is_empty() && continued) {
                        groups.push(group);
                    }
                }
            },
            Token::Control(ControlWord::Par) if depth == 2 && open.is_some() => {
                if let Some(group) = &mut open {
                    group
                        .cuts
                        .push((boundary_end(input, span.end), group.controls.len()));
                }
                after_par = true;
                continued = false;
            },
            Token::Control(_) if depth == 2 && !in_destination => {
                if let Some(group) = &mut open {
                    if after_par {
                        continued = true;
                    }
                    if sets_state(bytes.get(span.clone()).unwrap_or_default()) {
                        group.controls.push(span.clone());
                    }
                }
            },
            Token::Text(text) if depth == 2 && after_par && !text.trim().is_empty() => {
                continued = true;
            },
            Token::Binary(_) if depth == 2 && after_par => continued = true,
            _ => {},
        }
    }
    if groups.is_empty() {
        return Ok(None);
    }
    let mut output = String::new();
    output
        .try_reserve(input.len().saturating_add(groups.len() * 64))
        .map_err(|_error| Error::Write("could not reserve the split RTF groups".to_string()))?;
    let mut cursor = 0;
    for group in &groups {
        let text = |range: Range<usize>| {
            input.get(range).ok_or(Error::unsupported_source(
                "a paragraph group is outside the source",
            ))
        };
        output.push_str(text(cursor..group.range.start)?);
        let body_end = group.range.end.saturating_sub(1);
        let mut piece_start = group.range.start + 1;
        let mut replay = 0;
        let mut first = true;
        for &(cut, controls) in &group.cuts {
            let piece = text(piece_start..cut)?;
            let replayed = group.controls.get(..replay).unwrap_or_default();
            push_piece(&mut output, input, piece, replayed, first);
            first = false;
            piece_start = cut;
            replay = controls;
        }
        let rest = text(piece_start..body_end)?;
        if rest.trim().is_empty() {
            output.push_str(rest);
        } else {
            let replayed = group.controls.get(..replay).unwrap_or_default();
            push_piece(&mut output, input, rest, replayed, false);
        }
        cursor = group.range.end;
    }
    output.push_str(input.get(cursor..).unwrap_or_default());
    if output.len() > source.limits().max_input_bytes() {
        return Err(Error::InputTooLarge {
            observed: output.len(),
            limit: source.limits().max_input_bytes(),
        });
    }
    Ok(Some(output))
}

/// Appends one paragraph's piece of a split group as its own group, after
/// the replayed controls. A list marker group (`{\listtext ...}`) that opens
/// a later piece stays at the root, before the group, as producers write
/// it for an ordinary paragraph.
fn push_piece(
    output: &mut String,
    input: &str,
    piece: &str,
    controls: &[Range<usize>],
    first: bool,
) {
    let mut piece = piece;
    if !first {
        let trimmed = piece.trim_start();
        let leading = piece.get(..piece.len() - trimmed.len()).unwrap_or_default();
        if (trimmed.starts_with("{\\listtext") || trimmed.starts_with("{\\pntext"))
            && let Some(end) = group_end(trimmed.as_bytes())
            && let (Some(marker), Some(after)) = (trimmed.get(..end), trimmed.get(end..))
        {
            output.push_str(leading);
            output.push_str(marker);
            piece = after;
            if piece.trim().is_empty() {
                output.push_str(piece);
                return;
            }
        }
    }
    output.push('{');
    if !first {
        // Replayed controls are within the source's limits by construction.
        let _ = push_replay(output, input, controls);
    }
    output.push_str(piece);
    output.push('}');
}

/// The end of the group that opens at the start of `bytes`.
fn group_end(bytes: &[u8]) -> Option<usize> {
    let mut depth = 0_usize;
    let mut index = 0;
    while let Some(&byte) = bytes.get(index) {
        match byte {
            b'\\' => index += 1,
            b'{' => depth += 1,
            b'}' => {
                depth = depth.checked_sub(1)?;
                if depth == 0 {
                    return Some(index + 1);
                }
            },
            _ => {},
        }
        index += 1;
    }
    None
}

/// Appends the control words at `controls`, each delimited by one space.
fn push_replay(output: &mut String, input: &str, controls: &[Range<usize>]) -> Result<(), Error> {
    for range in controls {
        let raw = input.get(range.clone()).ok_or(Error::unsupported_source(
            "a replayed control word is outside the source",
        ))?;
        output.push_str(raw.strip_suffix(' ').unwrap_or(raw));
        output.push(' ');
    }
    Ok(())
}

/// The letters of the control word at `raw` (empty for a control symbol).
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

/// Whether the control word at `raw` sets group state (character or
/// paragraph formatting) rather than producing text or a break.
fn sets_state(raw: &[u8]) -> bool {
    let word = control_name(raw);
    !word.is_empty()
        && !matches!(
            word,
            b"par"
                | b"line"
                | b"lbr"
                | b"tab"
                | b"u"
                | b"bin"
                | b"page"
                | b"column"
                | b"sect"
                | b"cell"
                | b"row"
                | b"nestcell"
                | b"nestrow"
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
                | b"chdate"
                | b"chdpl"
                | b"chdpa"
                | b"chtime"
                | b"chpgn"
                | b"sectnum"
                | b"chftn"
                | b"chatn"
                | b"chftnsep"
                | b"chftnsepc"
        )
}

/// The end of a paragraph boundary whose `\par` (or closing brace) ends at
/// `end`: the space delimiting the control word and the line breaks after it
/// belong to the boundary, so a segment moved elsewhere carries them and a
/// move and its inverse restore the source bytes.
fn boundary_end(input: &str, end: usize) -> usize {
    let bytes = input.as_bytes();
    let mut end = end;
    if bytes.get(end) == Some(&b' ')
        && end.checked_sub(1).and_then(|before| bytes.get(before)) != Some(&b' ')
    {
        end += 1;
    }
    while matches!(bytes.get(end), Some(b'\r' | b'\n')) {
        end += 1;
    }
    end
}

/// Whether the group whose `{` precedes `after` is a destination: an
/// ignorable `\*` destination or one whose `\par` controls belong to
/// another story or to no story.
pub(super) fn opens_destination(after: &[u8]) -> bool {
    let after = after.trim_ascii_start();
    let Some(rest) = after.strip_prefix(b"\\") else {
        return false;
    };
    if rest.starts_with(b"*") {
        return true;
    }
    let word: Vec<u8> = rest
        .iter()
        .take_while(|byte| byte.is_ascii_alphabetic())
        .copied()
        .collect();
    matches!(
        word.as_slice(),
        b"header"
            | b"headerl"
            | b"headerr"
            | b"headerf"
            | b"footer"
            | b"footerl"
            | b"footerr"
            | b"footerf"
            | b"footnote"
            | b"annotation"
            | b"atnid"
            | b"pict"
            | b"object"
            | b"shp"
            | b"shpgrp"
            | b"shptxt"
            | b"field"
            | b"fldinst"
            | b"fldrslt"
            | b"info"
            | b"fonttbl"
            | b"colortbl"
            | b"stylesheet"
            | b"listtable"
            | b"listoverridetable"
            | b"revtbl"
            | b"nonshppict"
            | b"shppict"
            | b"txe"
            | b"xe"
            | b"tc"
            | b"bkmkstart"
            | b"bkmkend"
            | b"do"
            | b"result"
            | b"mmathPr"
            | b"rsidtbl"
            | b"pgdsctbl"
            | b"filetbl"
            | b"latentstyles"
            | b"themedata"
            | b"colorschememapping"
            | b"datastore"
            | b"xmlnstbl"
            | b"wgrffmtfilter"
            | b"defchp"
            | b"defpap"
    )
}

/// Whether the source between the last `\par` and the root's closing brace
/// holds paragraph content rather than whitespace or trailing groups.
fn tail_has_content(tail: &[u8]) -> bool {
    let mut depth = 0_usize;
    let mut index = 0;
    while let Some(&byte) = tail.get(index) {
        match byte {
            b'{' => depth += 1,
            b'}' => depth = depth.saturating_sub(1),
            b'\\' if depth == 0 => {
                let word: Vec<u8> = tail
                    .get(index + 1..)
                    .unwrap_or_default()
                    .iter()
                    .take_while(|byte| byte.is_ascii_alphabetic())
                    .copied()
                    .collect();
                // Paragraph-property resets and section ends carry no text.
                if !matches!(word.as_slice(), b"pard" | b"plain" | b"sectd" | b"par") {
                    return true;
                }
                index += word.len();
            },
            b'\r' | b'\n' | b' ' => {},
            _ if depth == 0 => return true,
            _ => {},
        }
        index += 1;
    }
    false
}

fn part(source: &[u8], range: Range<usize>) -> Result<&[u8], Error> {
    source.get(range).ok_or(Error::unsupported_source(
        "paragraph segment is outside the source",
    ))
}

/// The root-level state in effect at `offset`: the state-setting control
/// words since the last point where both a `\pard` and a `\plain` were
/// seen (or since the body start), each delimited by one space.
fn replay(source: &[u8], cut: &Segments, offset: usize, output: &mut Vec<u8>) -> Result<(), Error> {
    let before = cut
        .controls
        .iter()
        .take_while(|(range, _)| range.end <= offset)
        .count();
    let controls = cut.controls.get(..before).unwrap_or_default();
    let last = |kind: Reset| controls.iter().rposition(|(_, reset)| *reset == kind);
    let start = match (last(Reset::Paragraph), last(Reset::Character)) {
        (Some(paragraph), Some(character)) => paragraph.min(character),
        _ => 0,
    };
    for (range, _) in controls.get(start..).unwrap_or_default() {
        let raw = part(source, range.clone())?;
        output.extend_from_slice(raw.strip_suffix(b" ").unwrap_or(raw));
        output.push(b' ');
    }
    Ok(())
}

/// One block of the assembled body.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Item<'a> {
    Block(usize),
    New(&'a str),
}

/// The body's blocks after `operation`: table rows keep their place among
/// the paragraphs that do not move.
fn arrange<'a>(
    cut: &Segments,
    operation: &'a Operation,
    order: &[Slot<'_>],
) -> Result<Vec<Item<'a>>, Error> {
    let missing = || Error::unsupported_source("paragraph segment is missing");
    let block_of = |paragraph: usize| {
        cut.paragraph_blocks
            .get(paragraph)
            .copied()
            .ok_or_else(missing)
    };
    let mut items: Vec<Item<'a>> = (0..cut.blocks.len()).map(Item::Block).collect();
    let position_of = |items: &[Item<'a>], block: usize| {
        items
            .iter()
            .position(|item| *item == Item::Block(block))
            .ok_or_else(missing)
    };
    match operation {
        Operation::RestoreParagraph { position, text } => {
            let at = match cut.paragraph_blocks.get(*position) {
                Some(&block) => position_of(&items, block)?,
                None => items.len(),
            };
            items.insert(at, Item::New(text));
        },
        Operation::RemoveParagraph { position, .. } => {
            let at = position_of(&items, block_of(*position)?)?;
            items.remove(at);
        },
        Operation::MoveParagraph {
            position,
            final_position,
            ..
        } => {
            let moved = block_of(*position)?;
            let at = position_of(&items, moved)?;
            items.remove(at);
            let at = if *final_position == 0 {
                let Some(Slot::Source(next)) = order.get(1) else {
                    return Err(missing());
                };
                position_of(&items, block_of(*next)?)?
            } else {
                let Some(Slot::Source(previous)) = order.get(final_position - 1) else {
                    return Err(missing());
                };
                position_of(&items, block_of(*previous)?)? + 1
            };
            items.insert(at, Item::Block(moved));
        },
        Operation::SwapParagraph { first, second, .. } => {
            let left = position_of(&items, block_of(*first)?)?;
            let right = position_of(&items, block_of(*second)?)?;
            items.swap(left, right);
        },
        _ => {
            return Err(Error::unsupported_operation(
                "body splices and retained-destination edits cannot compose safely",
            ));
        },
    }
    Ok(items)
}

/// Assembles the body after `operation`: the bytes before the first block,
/// each block (or an inserted paragraph), and the bytes after the last. A
/// table row whose predecessor changed is preceded by the root-level state
/// its source predecessor left; with `replay`, so is a paragraph.
fn splice(
    source: &[u8],
    cut: &Segments,
    operation: &Operation,
    order: &[Slot<'_>],
    replay_state: bool,
    limits: crate::SourceLimits,
) -> Result<Vec<u8>, Error> {
    let blocks = cut.blocks.as_slice();
    let (Some(first), Some(last)) = (blocks.first(), blocks.last()) else {
        return Err(Error::unsupported_source(
            "producer paragraph splicing needs a paragraph to anchor to",
        ));
    };
    let items = arrange(cut, operation, order)?;
    let mut output = Vec::new();
    output
        .try_reserve_exact(source.len().saturating_add(64))
        .map_err(|_error| Error::Write("could not reserve the spliced RTF".to_string()))?;
    output.extend_from_slice(part(source, 0..first.range.start)?);
    let mut previous: Option<usize> = None;
    for (index, item) in items.iter().enumerate() {
        match item {
            Item::New(text) => {
                if index + 1 == items.len() && cut.unterminated_last {
                    return Err(Error::unsupported_source(
                        "a paragraph cannot be appended after a last paragraph that has no \\par of its own",
                    ));
                }
                // A group scopes the new paragraph's reset properties, so
                // the blocks after it keep the state they had.
                output.extend_from_slice(br"{\pard\plain ");
                super::destination_splice::encode_text(text, false, &mut output)?;
                output.extend_from_slice(br"\par}");
            },
            Item::Block(block) => {
                let current = blocks
                    .get(*block)
                    .ok_or(Error::unsupported_source("paragraph segment is missing"))?;
                let range = &current.range;
                if (replay_state || !current.paragraph) && previous != block.checked_sub(1) {
                    replay(source, cut, range.start, &mut output)?;
                }
                output.extend_from_slice(part(source, range.clone())?);
                previous = Some(*block);
            },
        }
    }
    output.extend_from_slice(part(source, last.range.end..source.len())?);
    if output.len() > limits.max_input_bytes() {
        return Err(Error::InputTooLarge {
            observed: output.len(),
            limit: limits.max_input_bytes(),
        });
    }
    Ok(output)
}

/// The candidate must read back as the source's paragraphs in `order`, each
/// with its text, paragraph properties and runs, and with every collection
/// the body can anchor unchanged.
fn verify(
    source: &Package,
    candidate: &Package,
    order: &[Slot<'_>],
    removed: Option<&[u8]>,
) -> Result<(), Error> {
    let expected: Vec<_> = source.body().paragraphs().collect();
    let observed: Vec<_> = candidate.body().paragraphs().collect();
    if observed.len() != order.len() {
        return Err(Error::unsupported_source(
            "the spliced paragraph segments do not read back as the expected paragraph count",
        ));
    }
    for (observed, slot) in observed.iter().zip(order) {
        let index = match slot {
            Slot::New(text) => {
                if observed.to_text() != *text {
                    return Err(Error::unsupported_source(
                        "the inserted paragraph does not read back with its text",
                    ));
                }
                continue;
            },
            Slot::Source(index) | Slot::Realigned(index, _) => index,
        };
        let expected = expected.get(*index).ok_or(Error::unsupported_source(
            "paragraph order is outside the source",
        ))?;
        if observed.to_text() != expected.to_text() {
            return Err(Error::unsupported_source(
                "a spliced paragraph does not read back with its text",
            ));
        }
        let mut expected_format = *expected.format().raw();
        if let Slot::Realigned(_, alignment) = slot {
            expected_format.alignment = *alignment;
        }
        if *observed.format().raw() != expected_format {
            return Err(Error::unsupported_source(
                "a paragraph inherits paragraph properties from its neighbours and would change",
            ));
        }
        let mut left = observed.runs();
        let mut right = expected.runs();
        loop {
            match (left.next(), right.next()) {
                (Some(left), Some(right))
                    if left.text() == right.text()
                        && left.format().raw() == right.format().raw() => {},
                (None, None) => break,
                _ => {
                    return Err(Error::unsupported_source(
                        "a paragraph inherits character formatting from its neighbours and would change",
                    ));
                },
            }
        }
    }
    let model = source.model();
    let candidate_model = candidate.model();
    // A removed paragraph takes the content its segment holds whole
    // (fields, pictures, notes, objects are groups inside it), so those
    // collections may shrink, but a range it would split may not, and
    // unmodelled content never goes.
    if let Some(removed) = removed {
        let occurrences = |needle: &[u8]| {
            removed
                .windows(needle.len())
                .filter(|window| *window == needle)
                .count()
        };
        if occurrences(br"\bkmkstart") != occurrences(br"\bkmkend")
            || occurrences(br"\atrfstart") != occurrences(br"\atrfend")
        {
            return Err(Error::unsupported_source(
                "the removed paragraph holds one end of a bookmark or comment range",
            ));
        }
    }
    let kept = |before: usize, after: usize| {
        if removed.is_some() {
            after <= before
        } else {
            after == before
        }
    };
    // Table rows are copied whole (with the state before them replayed
    // when their predecessor changed); they must read back unchanged.
    let same_tables = source.tables().len() == candidate.tables().len()
        && source
            .tables()
            .iter()
            .zip(candidate.tables())
            .all(|(left, right)| format!("{left:?}") == format!("{right:?}"));
    if !same_tables {
        return Err(Error::unsupported_source(
            "a table of the body does not read back unchanged",
        ));
    }
    let same_sections = source.sections().len() == candidate.sections().len()
        && source
            .sections()
            .iter()
            .zip(candidate.sections())
            .all(|(left, right)| format!("{left:?}") == format!("{right:?}"));
    if !same_sections {
        return Err(Error::unsupported_source(
            "a section of the body does not read back unchanged",
        ));
    }
    let same_collections = source.tables().len() == candidate.tables().len()
        && kept(source.fields().len(), candidate.fields().len())
        && kept(source.objects().len(), candidate.objects().len())
        && kept(source.pictures().len(), candidate.pictures().len())
        && kept(source.shapes().len(), candidate.shapes().len())
        && kept(source.revisions().len(), candidate.revisions().len())
        && kept(source.annotations().len(), candidate.annotations().len())
        && kept(source.notes().len(), candidate.notes().len())
        // Content the reader does not model is never dropped with a
        // paragraph.
        && source.opaque().len() == candidate.opaque().len()
        && kept(
            model.bookmarks().bookmarks().len(),
            candidate_model.bookmarks().bookmarks().len(),
        )
        && kept(model.form_fields().len(), candidate_model.form_fields().len())
        && kept(model.math_zones().len(), candidate_model.math_zones().len())
        && model.unknown_syntax_markers() == candidate_model.unknown_syntax_markers();
    if !same_collections {
        return Err(Error::unsupported_source(
            "the paragraph anchors fields, pictures, bookmarks, notes or other content that the splice would drop or split",
        ));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::{Error, Package, segments};

    /// The blocks `input` is cut into (source text, whether it is a
    /// paragraph) and whether the last one has no `\par`, or the refusal.
    fn cut(input: &str) -> Result<(Vec<(&str, bool)>, bool), String> {
        let source = Package::parse(r"{\rtf1 \pard a\par}").unwrap();
        match segments(&source, input) {
            Ok(cut) => Ok((
                cut.blocks
                    .iter()
                    .map(|block| (&input[block.range.clone()], block.paragraph))
                    .collect(),
                cut.unterminated_last,
            )),
            Err(Error::Refused(refusal)) => Err(refusal.reason().to_string()),
            Err(other) => Err(format!("{other:?}")),
        }
    }

    type Expected<'a> = Result<(&'a [(&'a str, bool)], bool), &'a str>;

    #[track_caller]
    fn assert_cut(input: &str, expected: Expected<'_>) {
        let actual = cut(input);
        let actual = actual
            .as_ref()
            .map(|(blocks, unterminated)| (blocks.as_slice(), *unterminated))
            .map_err(String::as_str);
        assert_eq!(actual, expected, "{input}");
    }

    #[test]
    fn cuts_paragraphs_at_root_par_or_the_close_of_a_group_ending_in_par() {
        assert_cut(
            r"{\rtf1 \pard a\par \pard b\par}",
            Ok((&[("\\pard a\\par ", true), ("\\pard b\\par", true)], false)),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \pard {\b b\par }\pard c\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\pard {\\b b\\par }", true),
                    ("\\pard c\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \pard {\b {\i b\par } }\pard c\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\pard {\\b {\\i b\\par } }", true),
                    ("\\pard c\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \pard {\b b\par c}\pard d\par}",
            Err("a paragraph ends inside a group that continues with more content"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \pard {\b b\par\par}\pard d\par}",
            Err("a paragraph ends inside a group that continues with more content"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \pard {\b b\par {\i c}}\pard d\par}",
            Err("a paragraph ends inside a group that continues with more content"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par}{{\par",
            Ok((&[("\\pard a\\par", true)], false)),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \pard {\b b\par",
            Err("the RTF root group is not closed"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \pard {\b b\par }}",
            Ok((
                &[("\\pard a\\par ", true), ("\\pard {\\b b\\par }", true)],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par}{\b x\par",
            Ok((&[("\\pard a\\par", true)], false)),
        );
    }

    #[test]
    fn cuts_table_rows_at_their_root_level_or_group_closing_row() {
        assert_cut(
            r"{\rtf1 \pard a\par \trowd x\cell y\cell\row \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\trowd x\\cell y\\cell\\row ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \pard\intbl x\par y\cell\row \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\pard\\intbl x\\par y\\cell\\row ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd\trowd\intbl x\cell\row \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\trowd\\trowd\\intbl x\\cell\\row ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd {\b x\par y\cell}\row \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\trowd {\\b x\\par y\\cell}\\row ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd {\b x\cell\row } \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\trowd {\\b x\\cell\\row } ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd {\b {\i x\cell\row } } \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\trowd {\\b {\\i x\\cell\\row } } ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd {\b x\cell\row y}\pard b\par}",
            Err("a paragraph ends inside a group that continues with more content"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd {\b x\cell\row\par}\pard b\par}",
            Err("a paragraph ends inside a group that continues with more content"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd {\b x\cell\row }\trowd y\cell\row \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\trowd {\\b x\\cell\\row }", false),
                    ("\\trowd y\\cell\\row ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd {\b x\cell\row }y\cell\row \pard b\par}",
            Err(
                "producer paragraph splicing refuses table rows that do not open and close at the body's root",
            ),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd x\cell}",
            Err("a table row of the body has no \\row of its own"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd x\cell\row \intbl y\cell}",
            Err("a table row of the body has no \\row of its own"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par x\cell\row \pard b\par}",
            Err(
                "producer paragraph splicing refuses table rows that do not open and close at the body's root",
            ),
        );
        assert_cut(
            r"{\rtf1 \pard a\par x\row \pard b\par}",
            Err(
                "producer paragraph splicing refuses table rows that do not open and close at the body's root",
            ),
        );
        assert_cut(
            r"{\rtf1 \pard a\par {\b x\row }\pard b\par}",
            Err(
                "producer paragraph splicing refuses table rows that do not open and close at the body's root",
            ),
        );
        assert_cut(
            r"{\rtf1 \pard a\par {\b \trowd x\cell\row }\pard b\par}",
            Err(
                "producer paragraph splicing refuses table rows that do not open and close at the body's root",
            ),
        );
        assert_cut(
            r"{\rtf1 \pard a\par}{\trowd{\row",
            Ok((&[("\\pard a\\par", true)], false)),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd {\b x\cell\row",
            Err("the RTF root group is not closed"),
        );
        assert_cut(
            r"{\rtf1 \trowd \pard x\cell\row \pard a\par}",
            Ok((
                &[
                    ("\\trowd \\pard x\\cell\\row ", false),
                    ("\\pard a\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd {\b x\cell\row }}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\trowd {\\b x\\cell\\row }", false),
                ],
                false,
            )),
        );
    }

    #[test]
    fn cuts_section_break_blocks_through_their_section_controls() {
        assert_cut(
            r"{\rtf1 \pard a\par \pard {\b b\par\sect}\pard d\par}",
            Err("a paragraph ends inside a group that continues with more content"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \pard {\b b\par }\sect \pard d\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\pard {\\b b\\par }", true),
                    ("\\sect \\pard d\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par {\*\foo x\cell\row\par\sect}\pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("{\\*\\foo x\\cell\\row\\par\\sect}\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd {\*\foo x\par\row\sect} y\cell\row \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\trowd {\\*\\foo x\\par\\row\\sect} y\\cell\\row ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sect \sectd\cols2 \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\sect \\sectd\\cols2 \\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sect\sectd b\par}",
            Ok((
                &[("\\pard a\\par ", true), ("\\sect\\sectd b\\par", true)],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sect {\b b}\par}",
            Ok((
                &[("\\pard a\\par ", true), ("\\sect {\\b b}\\par", true)],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sect {\b b\par }\pard c\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\sect {\\b b\\par }", true),
                    ("\\pard c\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sect }",
            Ok((&[("\\pard a\\par ", true), ("\\sect ", true)], true)),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sect\sect \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\sect\\sect \\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sect\sectd\par \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\sect\\sectd\\par ", true),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\sect \pard b\par}",
            Ok((&[("\\pard b\\par", true)], false)),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \pard b\sect \pard c\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\pard b\\sect \\pard c\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \sect \pard a\par}",
            Ok((&[("\\pard a\\par", true)], false)),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sect \trowd x\cell\row \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\sect \\trowd x\\cell\\row ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sect \pard \trowd x\cell\row \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\sect \\pard \\trowd x\\cell\\row ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd x\cell\sect\row \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\trowd x\\cell\\sect\\row ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \pard {\b b\sect }\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\pard {\\b b\\sect }\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd x\cell\row \sect \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\trowd x\\cell\\row ", false),
                    ("\\sect \\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sect",
            Err("the RTF root group is not closed"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sbk \sectd\cols2 \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\sbk \\sectd\\cols2 ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sbk\sectd b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\sbk\\sectd ", false),
                    ("b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sbk {\b b}\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\sbk ", false),
                    ("{\\b b}\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sbk {\b b\par }\pard c\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\sbk ", false),
                    ("{\\b b\\par }", true),
                    ("\\pard c\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sbk }",
            Ok((&[("\\pard a\\par ", true), ("\\sbk ", false)], false)),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sbk\sbk \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\sbk\\sbk ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sbk\sectd\par \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\sbk\\sectd\\par ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\sbk \pard b\par}",
            Ok((
                &[
                    ("\\pard a", true),
                    ("\\sbk ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \pard b\sbk \pard c\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\pard b", true),
                    ("\\sbk ", false),
                    ("\\pard c\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \sbk \pard a\par}",
            Err("a section break precedes the body's first paragraph"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sbk \trowd x\cell\row \pard b\par}",
            Err(
                "producer paragraph splicing refuses table rows that do not open and close at the body's root",
            ),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sbk \pard \trowd x\cell\row \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\sbk ", false),
                    ("\\pard \\trowd x\\cell\\row ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd x\cell\sbk\row \pard b\par}",
            Err("producer paragraph splicing refuses section breaks inside groups or table rows"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \pard {\b b\sbk }\par}",
            Err("producer paragraph splicing refuses section breaks inside groups or table rows"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \trowd x\cell\row \sbk \pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("\\trowd x\\cell\\row ", false),
                    ("\\sbk ", false),
                    ("\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \pard {\b b\par\sbk}\pard d\par}",
            Err("a paragraph ends inside a group that continues with more content"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par {\*\foo x\sbk}\pard b\par}",
            Ok((
                &[
                    ("\\pard a\\par ", true),
                    ("{\\*\\foo x\\sbk}\\pard b\\par", true),
                ],
                false,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sbk",
            Err("the RTF root group is not closed"),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sbk x}",
            Ok((
                &[("\\pard a\\par ", true), ("\\sbk ", false), ("x", true)],
                true,
            )),
        );
        assert_cut(
            r"{\rtf1 \pard a\par \sbk\par}",
            Ok((&[("\\pard a\\par ", true), ("\\sbk\\par", false)], false)),
        );
    }
}
