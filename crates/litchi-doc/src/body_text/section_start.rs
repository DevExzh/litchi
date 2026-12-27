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
        let both = [Some(a_range), Some(b_range)];
        if second.get() == first.get() + 1 && b_range.start == b.start_cp {
            // Neighbours in one section need only one of them to move, so the
            // other can hold what no paragraph takes along.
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
