//! Align a shape in UTF-16, counting its final implicit paragraph mark.
//! Exact replacements supply their own offsets. For direct edits, keep
//! the equal ends and try a shortest character script. An insertion,
//! deletion, whitespace-only substitution or at most four changes
//! finishes the alignment. Otherwise pair identical paragraphs in order,
//! then those sharing at least half the shorter text's word length.
//! Only words in at most eight unpaired paragraphs nominate candidates.
//! Pair the remaining neighbours in order. Within each pair keep equal
//! ends, align words, then align characters in each changed word group.
//! Myers searches stop at 256 edits. Beyond that distance the changed
//! group has no survivors. Effects follow their surviving span and whole
//! paragraphs keep their effect when replacement text occupies the pair.
mod alignment;
mod myers;
mod pairs;
use alignment::Positions;

const MARK: u16 = 13;

pub(super) fn follow_matches(
    old: &[u16],
    new: &[u16],
    ranges: &[(usize, usize)],
    edits: &[(usize, usize, usize)],
) -> Option<Vec<Option<(usize, usize)>>> {
    let marked = |s: &[u16]| s.iter().copied().chain([MARK]).collect::<Vec<_>>();
    let (old, new) = (marked(old), marked(new));
    let map = if edits.is_empty() {
        Positions::align(&old, &new)
    } else {
        Positions::exact(&old, &new, edits)?
    };
    let lines = Lines::new(&old, &new, &map);
    ranges
        .iter()
        .map(|&(a, b)| {
            if a >= b || b > old.len() {
                return None;
            }
            Some(lines.project(&map, &old, &new, a, b))
        })
        .collect()
}

struct Line {
    start: usize,
    end: usize,
    visible: bool,
    // First and last source positions contributing text, excluding marks.
    first: usize,
    last: usize,
}
struct Lines {
    before: Vec<usize>,
    after: Vec<Line>,
    next_text: Vec<usize>,
}
impl Lines {
    fn new(old: &[u16], new: &[u16], map: &Positions) -> Self {
        myers::work(old.len() + 2 * new.len());
        let before = old
            .iter()
            .enumerate()
            .filter_map(|(i, &u)| (u == MARK).then_some(i))
            .collect();
        let mut after = Vec::new();
        let mut start = 0;
        let mut index = vec![0; new.len()];
        for text in new.split_inclusive(|&c| c == MARK) {
            let end = start + text.len();
            let visible = text
                .iter()
                .any(|&u| !char::from_u32(u.into()).is_some_and(char::is_whitespace));
            index[start..end].fill(after.len());
            after.push(Line {
                start,
                end,
                visible,
                first: usize::MAX,
                last: 0,
            });
            start = end;
        }
        for (i, j) in map.aligned() {
            if new[j] != MARK {
                let line = &mut after[index[j]];
                line.first = line.first.min(i);
                line.last = line.last.max(i);
            }
        }
        // Reuse the temporary index to skip runs of orphan marks once.
        let mut next = new.len();
        for (j, &c) in new.iter().enumerate().rev() {
            if c != MARK {
                next = j;
            }
            index[j] = next;
        }
        Self {
            before,
            after,
            next_text: index,
        }
    }

    fn project(
        &self,
        map: &Positions,
        old: &[u16],
        new: &[u16],
        a: usize,
        b: usize,
    ) -> Option<(usize, usize)> {
        let (mut left, right) = map.project(a, b)?;
        let whole = old[b - 1] == MARK
            && (a == 0 || old[a - 1] == MARK)
            && self.before[self.before.partition_point(|&i| i < a)] == b - 1;
        if whole {
            let line = &self.after[self.after.partition_point(|line| line.end <= left)];
            let body = map.project(a, b - 1);
            // A moved or inserted line may sit between the text and
            // the mark. Do not transfer an effect to a neighbour merely
            // because their marks now coincide.
            if body.is_none_or(|(_, end)| end <= line.end) {
                if line.first >= a && line.last < b {
                    return (line.visible || body.is_some() || a + 1 == b)
                        .then_some((line.start, line.end));
                }
                if body.is_none() && a + 1 != b {
                    return None;
                }
            }
        }
        // A leading orphan mark belongs to preceding unselected text.
        if old[a] != MARK && new[left] == MARK {
            left = self.next_text[left];
        }
        (left < right).then_some((left, right))
    }
}

#[cfg(test)]
mod tests;
