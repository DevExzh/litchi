//! Text behind a section break. Word ends a paragraph with the break, while
//! ordinary paragraph ranges join it with the text of the next section.

use super::{
    Change, Edit, Error, Position, Refusal, Result, SourceParagraph, SourceSpan, Story,
    cp_overflow, source_paragraphs, target_story,
};
use crate::CpRange;

impl Edit {
    /// Leave the section breaks at the start of a body span out of it and
    /// return their number.
    pub(super) fn skip_section_breaks(&self, span: &mut SourceSpan) -> Result<usize> {
        if target_story(span.target) != Story::Main || !span.text.starts_with('\u{c}') {
            return Ok(0);
        }
        let at = self
            .editor
            .after_section_breaks(span.start_cp, span.end_cp)
            .map_err(Error::Invalid)?;
        let breaks = (at - span.start_cp) as usize;
        span.text.drain(..breaks);
        span.start_cp = at;
        Ok(breaks)
    }

    /// Move one paragraph to the start of `anchor`, or with `behind` directly
    /// behind it, also when a table or a break of a section stands there.
    pub(crate) fn move_paragraph_beside(
        &mut self,
        from: Position,
        anchor: Position,
        behind: bool,
    ) -> Result<()> {
        let paragraphs = source_paragraphs(&self.editor)?;
        if from.get().max(anchor.get()) >= paragraphs.len() {
            return Err(Error::Refused(Refusal::ParagraphNotFound));
        }
        if from == anchor {
            return Ok(());
        }
        // Resolve the side of the original anchor before removing anything.
        // Equal paragraph ordinals can denote opposite sides of a table.
        let p = &paragraphs[anchor.get()];
        let at = if behind {
            p.end_cp.checked_add(1).ok_or_else(cp_overflow)?
        } else {
            self.editor
                .after_section_breaks(p.start_cp, p.end_cp)
                .map_err(Error::Invalid)?
        };
        let source = &paragraphs[from.get()];
        let start = self
            .editor
            .after_section_breaks(source.start_cp, source.end_cp)
            .map_err(Error::Invalid)?;
        if at == start || at == source.end_cp + 1 {
            return Ok(());
        }
        if self.anchored_paragraph(source)?.is_some() || (!behind && at != p.start_cp) {
            return self.transfer_paragraphs(
                CpRange {
                    start,
                    end: source.end_cp + 1,
                },
                Some(CpRange { start: at, end: at }),
            );
        }
        let to = anchor.get() + usize::from(behind) - usize::from(from < anchor);
        let next = anchor.get() + usize::from(behind);
        let apart = next > 0
            && paragraphs
                .get(next)
                .is_some_and(|p| paragraphs[next - 1].end_cp + 1 != p.start_cp);
        self.relocate_paragraph(&paragraphs, from, Position::new(to), behind)?;
        self.auxiliary_changed |= apart;
        Ok(())
    }

    pub(super) fn anchored_paragraph(&self, p: &SourceParagraph) -> Result<Option<CpRange>> {
        let start = self
            .editor
            .after_section_breaks(p.start_cp, p.end_cp)
            .map_err(Error::Invalid)?;
        let range = CpRange {
            start,
            end: p.end_cp + 1,
        };
        Ok((p.text.contains([
            '\u{1}', '\u{2}', '\u{5}', '\u{8}', '\u{13}', '\u{14}', '\u{15}',
        ]) || self.editor.has_block_anchor(range))
        .then_some(range))
    }

    /// Exchange two paragraphs. Each takes the section of the other. Nothing
    /// is staged when either cannot move.
    pub(crate) fn swap_paragraphs(&mut self, first: Position, second: Position) -> Result<()> {
        let (first, second) = (first.min(second), first.max(second));
        let missing = Error::Refused(Refusal::ParagraphNotFound);
        let paragraphs = source_paragraphs(&self.editor)?;
        let (Some(a), Some(b)) = (paragraphs.get(first.get()), paragraphs.get(second.get())) else {
            return Err(missing);
        };
        if first == second {
            return Ok(());
        }
        self.ensure_structural_capacity()?;
        // The breaks before each paragraph stay in place.
        let own_text = |paragraph: &SourceParagraph| -> Result<CpRange> {
            Ok(CpRange {
                start: self
                    .editor
                    .after_section_breaks(paragraph.start_cp, paragraph.end_cp)
                    .map_err(Error::Invalid)?,
                end: paragraph.end_cp.checked_add(1).ok_or_else(cp_overflow)?,
            })
        };
        let (a_range, b_range) = (own_text(a)?, own_text(b)?);
        let enclosing =
            self.editor
                .enclosing_bookmark(a_range, b_range)
                .map_err(|_invalid_bookmark| {
                    Error::Refused(Refusal::TransferDependency {
                        dependency: "bookmark",
                    })
                })?;
        let anchored_a = self.anchored_paragraph(a)?.is_some();
        let anchored_b = self.anchored_paragraph(b)?.is_some();
        if anchored_a || anchored_b || enclosing.is_some() {
            let result = if let Some(span) = enclosing {
                self.swap_enclosed_paragraphs(a_range, b_range, span)
            } else {
                self.transfer_paragraphs(a_range, Some(b_range))
            };
            if a_range.end != b_range.start
                || anchored_a == anchored_b
                || !matches!(
                    result,
                    Err(Error::Refused(
                        Refusal::ComplexField | Refusal::TransferDependency { .. }
                    ))
                )
            {
                return result;
            }
            // A spanning field or bookmark can stay in place when just
            // its ordinary neighbour is moved across it.
            let single = if anchored_a {
                [None, Some(b_range)]
            } else {
                [Some(a_range), None]
            };
            return self
                .exchange(single, a_range.start, b_range.end, [first, second])
                .or(result);
        }
        let both = [Some(a_range), Some(b_range)];
        if a_range.end == b_range.start {
            // Nothing stands between them, no table and no break. Then only
            // one needs to move, and the other can hold what no paragraph
            // takes along.
            return self
                .exchange([None, both[1]], a_range.start, b_range.end, [first, second])
                .or_else(|_| {
                    self.exchange([both[0], None], a_range.start, b_range.end, [first, second])
                });
        }
        let crosses_break = a_range.start != a.start_cp || b_range.start != b.start_cp;
        self.exchange(both, a_range.start, b_range.end, [first, second])?;
        self.auxiliary_changed |= crosses_break;
        Ok(())
    }

    /// Move the first range to end at `end`, the second to begin at `start`,
    /// or either of them alone. Stage nothing when one cannot move.
    fn exchange(
        &mut self,
        ranges: [Option<CpRange>; 2],
        start: u32,
        end: u32,
        [first, second]: [Position; 2],
    ) -> Result<()> {
        let mut candidate = self.clone();
        let editor = &mut candidate.editor;
        let mut take = |range: CpRange| {
            let copy = editor
                .capture_paragraph(range.start, range.end)
                .map_err(|_error| Error::Refused(Refusal::FormattingDependency))?;
            Ok::<_, Error>((copy, editor.pending_effects.detach(range)))
        };
        let [a, b] = ranges;
        let moved_a = a.map(&mut take).transpose()?;
        let moved_b = b.map(&mut take).transpose()?;
        // Insert each copy beside the other paragraph before removing the
        // originals. No section is empty in between, so its breaks never meet.
        if let Some((copy, _)) = &moved_a {
            editor
                .insert_paragraph_copy(b.map_or(end, |b| b.start), copy)
                .map_err(Error::Invalid)?;
        }
        if let Some((copy, _)) = &moved_b {
            editor
                .insert_paragraph_copy(start, copy)
                .map_err(Error::Invalid)?;
        }
        let originals = [
            b.map(|_| second.get() + 1 + usize::from(a.is_some())),
            a.map(|_| first.get() + usize::from(b.is_some())),
        ];
        for original in originals.into_iter().flatten() {
            let paragraphs = source_paragraphs(&candidate.editor)?;
            candidate.detach_paragraph(&paragraphs, Position::new(original))?;
        }
        let pending = &mut candidate.editor.pending_effects;
        if let Some((_, effects)) = moved_b {
            pending.attach(effects, start)?;
            candidate.changes.push(Change::ParagraphMove {
                from: second,
                to: first,
            });
        }
        if let (Some(a), Some((_, effects))) = (a, moved_a) {
            pending.attach(effects, end - a.len())?;
            candidate.changes.push(Change::ParagraphMove {
                from: Position::new(first.get() + usize::from(b.is_some())),
                to: second,
            });
        }
        *self = candidate;
        Ok(())
    }
}
