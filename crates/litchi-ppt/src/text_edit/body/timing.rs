//! A slide's text effects name half-open UTF-16 ranges, including the
//! paragraph mark. The last mark is implicit in the text atom.
use super::{PARAGRAPH_MARK, Splice, TextChange};

impl TextChange {
    /// Find/replace publishes the assembled text of the shape. When marks
    /// survive, resolve each changed paragraph separately so the middle of a
    /// multi-match replacement does not become a single splice.
    pub(in crate::text_edit) fn for_timing(old: &[u16], new: Vec<u16>) -> Self {
        let mark = |c: &u16| *c == PARAGRAPH_MARK;
        let (mut before, mut after) = (0, 0);
        let mut edits = Vec::new();
        let (from, to) = (old.split(mark).count(), new.split(mark).count());
        // Some placeholders begin with empty paragraphs. When only those
        // disappear, match the remaining paragraphs separately. Treating
        // the whole body as one replacement would clip their targets.
        if from > to && !new.starts_with(&[PARAGRAPH_MARK]) && old[..from - to].iter().all(mark) {
            before = from - to;
            edits.push(Splice::minimal(&old[..before], &[], 0, 0));
        } else if from != to {
            // Resolve whole-paragraph additions and deletions on complete
            // paragraphs, including the implicit final mark. A byte prefix
            // can end halfway into a repeated word in the next paragraph.
            let (mut left, mut right) = (old.split(mark), new.split(mark));
            let mut start = 0;
            while let (Some(a), Some(b)) = (left.clone().next(), right.clone().next()) {
                if a != b {
                    break;
                }
                start += a.len() + 1;
                left.next();
                right.next();
            }
            let suffix: usize = left
                .rev()
                .zip(right.rev())
                .take_while(|(a, b)| a == b)
                .map(|(a, _)| a.len() + 1)
                .sum();
            let old_end = old.len() + 1 - suffix;
            let new_end = new.len() + 1 - suffix;
            if start == old_end || start == new_end {
                return Self {
                    resized: true,
                    old_len: old.len(),
                    new_units: new,
                    inserted_run: false,
                    edits: vec![Splice {
                        start,
                        old_end,
                        new_start: start,
                        new_end,
                        marker: None,
                    }],
                };
            }
            return Self::between(old, &new);
        }
        for (left, right) in old[before..].split(mark).zip(new.split(mark)) {
            if left != right {
                edits.push(Splice::minimal(left, right, before, after));
            }
            before += left.len() + 1;
            after += right.len() + 1;
        }
        Self {
            resized: edits.iter().any(Splice::resized),
            edits,
            old_len: old.len(),
            new_units: new,
            inserted_run: false,
        }
    }

    pub(in crate::text_edit) fn animation(
        &self,
        begin: usize,
        end: usize,
    ) -> Option<(usize, usize)> {
        if end > self.old_len + 1 {
            return None;
        }
        let (mut left, mut right, clipped) = self.range(begin, end)?;
        if clipped {
            return None;
        }
        // Inserting a complete paragraph before a target shifts the start
        // past it. Prefixing text within that paragraph keeps its start.
        if let Some(edit) = self.at(begin)
            && edit.start == begin
            && edit.old_end == begin
            && self
                .new_units
                .get(edit.new_start..edit.new_end)
                .is_some_and(|part| !part.ends_with(&[PARAGRAPH_MARK]))
        {
            left = edit.new_start;
        }
        // Appending a paragraph makes the previous implicit mark explicit.
        if end == self.old_len + 1
            && let Some(edit) = self.at(self.old_len)
            && edit.start == self.old_len
            && self.new_units.get(edit.new_start) == Some(&PARAGRAPH_MARK)
        {
            right = edit.new_start + 1;
        }
        (left < right).then_some((left, right))
    }

    /// When a new text replaces several paragraphs at once, the effect of
    /// each goes to the paragraph now in its place, or to the last new one
    /// when there are fewer. `PowerPoint` keeps an effect without text, but
    /// cannot play it. A deleted paragraph has no such place.
    pub(in crate::text_edit) fn replaced_paragraph(
        &self,
        old: &[u16],
        begin: usize,
        end: usize,
    ) -> Option<(usize, usize)> {
        let mark = |c: &&u16| **c == PARAGRAPH_MARK;
        let [edit] = self.edits.as_slice() else {
            return None;
        };
        let deleted = edit.new_start == edit.new_end && !self.new_units.is_empty();
        if deleted
            || end <= edit.start
            || edit.old_end <= begin
            || !old.get(edit.start..edit.old_end)?.contains(&PARAGRAPH_MARK)
        {
            return None;
        }
        // Only a target that is exactly one paragraph with its mark.
        let text = old.get(begin..end.checked_sub(1)?)?;
        if text.contains(&PARAGRAPH_MARK)
            || old.get(end - 1).is_some_and(|c| *c != PARAGRAPH_MARK)
            || (begin > 0 && old[begin - 1] != PARAGRAPH_MARK)
        {
            return None;
        }
        let last = self.new_units[..edit.new_end].iter().filter(mark).count();
        let index = old[..begin].iter().filter(mark).count().min(last);
        let mut start = 0;
        for part in self.new_units.split(|c| *c == PARAGRAPH_MARK).take(index) {
            start += part.len() + 1;
        }
        let rest = &self.new_units[start..];
        let len = rest.iter().take_while(|c| **c != PARAGRAPH_MARK).count();
        Some((start, start + len + 1))
    }
}
