//! Word can put the row definition after its cells and the end mark
//! inside a formatting group. A cut must balance those groups and keep
//! the containing story and the parent table intact.
use super::{C, Error, Splices, Token};
use crate::edit::producer_paragraphs::RowCharacters;
use std::ops::Range;

#[derive(Default)]
struct Row {
    start: Option<(usize, usize)>,
    first_cell: Option<usize>,
    promote: Vec<i32>,
    removed: Option<usize>,
}

pub(super) fn unclear() -> Error {
    Error::unsupported_source(
        "the tracked table row has no independent boundary. Review this row in Word",
    )
}

pub(super) fn discard(
    input: &str,
    tokens: &[Token<'_>],
    spans: &[Range<usize>],
    targets: &[(usize, usize)],
    edits: &mut Splices,
) -> Result<(), Error> {
    let mut targets = targets.iter().peekable();
    let mut rows = vec![Row::default()];
    let mut characters = RowCharacters::default();
    let mut cuts = Splices::new();
    let mut depth: usize = 0;
    let mut reset = None;
    let mut level = 0;
    let mut skip = 0;
    let mut stories = Vec::new();
    for (i, token) in tokens.iter().enumerate() {
        if i < skip {
            continue;
        }
        let word = match token {
            Token::OpenBrace => {
                if matches!(
                    tokens.get(i + 1),
                    Some(Token::Control(C::IgnorableDestination))
                ) && !matches!(
                    tokens.get(i + 2),
                    Some(Token::Control(
                        C::NestedTableProperties(_) | C::ShapeInstance | C::LegacyDrawingObject
                    ))
                ) {
                    skip = crate::parser::group_end(tokens, i);
                    continue;
                }
                depth += 1;
                if matches!(
                    tokens.get(i + 1),
                    Some(Token::Control(
                        C::Header
                            | C::HeaderFirst
                            | C::HeaderLeft
                            | C::HeaderRight
                            | C::Footer
                            | C::FooterFirst
                            | C::FooterLeft
                            | C::FooterRight
                            | C::Footnote
                            | C::Endnote
                            | C::ShapeText(_)
                            | C::LegacyTextBoxText
                    ))
                ) {
                    stories.push((
                        depth,
                        std::mem::replace(&mut rows, vec![Row::default()]),
                        reset,
                        level,
                        std::mem::take(&mut characters),
                    ));
                    reset = None;
                    level = 0;
                }
                continue;
            },
            Token::CloseBrace => {
                if stories.last().is_some_and(|(d, ..)| *d == depth)
                    && let Some((_, outer, parent_reset, parent_level, parent_characters)) =
                        stories.pop()
                {
                    (rows, reset, level, characters) =
                        (outer, parent_reset, parent_level, parent_characters);
                }
                depth = depth.saturating_sub(1);
                for row in &mut rows {
                    if row.start.is_some_and(|(_, d)| d > depth) {
                        *row = Row::default();
                    }
                }
                continue;
            },
            Token::Control(word) => word,
            // Word wraps long runs of controls.
            Token::Text(t) if t.is_empty() => continue,
            _ => {
                reset = None;
                continue;
            },
        };
        if let Some(range) = spans.get(i)
            && rows
                .iter()
                .any(|r| r.start.is_some_and(|(_, d)| d == depth))
        {
            characters.record(word, range);
        }
        match word {
            C::Par
                if level == 0
                    && let Some(row) = rows.first_mut()
                    && row.start.is_none() =>
            {
                row.promote.clear()
            },
            C::Pard => {
                reset = Some((i, depth));
                level = 0;
            },
            C::TableNestingLevel(Some(n))
                if (2..=crate::table::MAX_TABLE_NESTING_DEPTH as i32).contains(n) =>
            {
                level = (*n - 1) as usize;
                if rows.len() <= level {
                    rows.resize_with(level + 1, Row::default);
                }
                if let Some(row) = rows.get_mut(level) {
                    row.start = row.start.or(reset);
                }
            },
            C::InTable | C::TableRowDefaults if level == 0 => {
                if let Some(row) = rows.first_mut() {
                    let begin = if matches!(word, C::InTable) {
                        reset.filter(|&(_, d)| d == depth)
                    } else {
                        None
                    };
                    row.start.get_or_insert(begin.unwrap_or((i, depth)));
                }
            },
            C::TableCell | C::NestedTableCell(_) => {
                let at = if matches!(word, C::TableCell) {
                    0
                } else {
                    level
                };
                if let Some(row) = rows.get_mut(at) {
                    row.first_cell.get_or_insert(i);
                }
            },
            C::TableRow | C::NestedTableRow(_) => {
                let at = if matches!(word, C::TableRow) {
                    0
                } else {
                    level
                };
                let row = rows.get_mut(at).ok_or(Error::PatchConflict)?;
                let target = targets.next_if(|(end, _)| *end == i);
                if target.is_some() || !row.promote.is_empty() {
                    let owner = target.map(|&(_, index)| index).or(row.removed);
                    let unclear = || owner.map_or_else(unclear, |index| unclear().at_update(index));
                    let (start, base) = row.start.ok_or_else(unclear)?;
                    if row.first_cell.is_none_or(|cell| cell <= start) || base > depth {
                        return Err(unclear());
                    }
                    let start_byte = spans.get(start).ok_or_else(unclear)?.start;
                    if target.is_some() {
                        let blank = |mut at: usize| {
                            while matches!(tokens.get(at), Some(Token::Text(t)) if t.is_empty()) {
                                at += 1;
                            }
                            at
                        };
                        let mut end = i + 1;
                        for _ in base..depth {
                            end = blank(end);
                            if matches!(
                                tokens.get(end..end + 2),
                                Some([Token::OpenBrace, Token::Control(C::NoNestedTables(_))])
                            ) {
                                end = blank(crate::parser::group_end(tokens, end));
                            }
                            if matches!(
                                tokens.get(end),
                                Some(Token::Control(C::LeftToRightRow(_) | C::RightToLeftRow(_)))
                            ) {
                                end = blank(end + 1);
                            }
                            if !matches!(tokens.get(end), Some(Token::CloseBrace)) {
                                return Err(unclear());
                            }
                            end += 1;
                        }
                        let range = start_byte..spans.get(end - 1).ok_or_else(unclear)?.end;
                        let replacement = characters.after_removal(input.as_bytes(), range.clone());
                        cuts.push((range, replacement));
                    }
                    row.merges(tokens, spans, start..i, target.is_some(), &mut cuts);
                    row.removed = target.map(|&(_, index)| index);
                }
                row.start = None;
                row.first_cell = None;
                reset = None;
                if at == 0 {
                    rows.truncate(1);
                }
            },
            _ => {},
        }
    }
    if let Some(&(_, index)) = targets.next() {
        return Err(unclear().at_update(index));
    }
    let mut ranges = cuts.iter().peekable();
    edits.retain(|(span, _)| {
        while ranges.next_if(|(r, _)| r.end <= span.start).is_some() {}
        !ranges.peek().is_some_and(|(r, _)| r.contains(&span.start))
    });
    edits.extend(cuts);
    edits.sort_unstable_by_key(|(r, _)| r.start);
    Ok(())
}

impl Row {
    // A vertical merge whose first cell disappears starts again on the
    // next retained row. Update both copies of Word's definition.
    fn merges(
        &mut self,
        tokens: &[Token<'_>],
        spans: &[Range<usize>],
        range: Range<usize>,
        remove: bool,
        out: &mut Splices,
    ) {
        use crate::{TableCellMergeAxis::Vertical, TableCellMergeRole::First};
        let mut merge = None;
        for i in range {
            match tokens.get(i) {
                Some(Token::Control(C::TableCellMerge(Vertical, role, on))) if *on != Some(0) => {
                    merge = Some((*role, i))
                },
                Some(Token::Control(C::CellX(x))) => {
                    if let Some((role, mark)) = merge.take() {
                        if remove && role == First && !self.promote.contains(x) {
                            self.promote.push(*x);
                        }
                        if !remove
                            && role != First
                            && self.promote.contains(x)
                            && let Some(span) = spans.get(mark)
                        {
                            out.push((span.clone(), br"\clvmgf ".to_vec()));
                        }
                    }
                },
                _ => {},
            }
        }
        if !remove {
            self.promote.clear();
        }
    }
}
