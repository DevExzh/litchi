//! One UTF-16 position map for the entire shape, including its implicit
//! final mark. A split or join changes the text like any other edit.
mod alignment;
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
    ranges
        .iter()
        .map(|&(a, b)| {
            if a >= b || b > old.len() {
                return None;
            }
            Some(project(&map, &old, &new, a, b))
        })
        .collect()
}

fn project(
    map: &Positions,
    old: &[u16],
    new: &[u16],
    a: usize,
    b: usize,
) -> Option<(usize, usize)> {
    let marked = old[b - 1] == MARK;
    let end = b - usize::from(marked);
    let whole = marked && (a == 0 || old[a - 1] == MARK) && !old[a..end].contains(&MARK);
    let (mut left, right, approximate) = map.project(a, b)?;
    if approximate {
        let low = |i| new.get(i).is_some_and(|u| (0xdc00..=0xdfff).contains(u));
        return Some((
            left.saturating_sub(usize::from(low(left))),
            right + usize::from(low(right)),
        ));
    }
    if old[a..b] == new[left..right] {
        return Some((left, right));
    }
    if !whole || new[right - 1] != MARK || new[left..right - 1].contains(&MARK) {
        // An isolated leading mark left by an erased suffix belongs
        // to preceding unselected text.
        while left < right && old[a] != MARK && new[left] == MARK {
            left += 1;
        }
        return (left < right).then_some((left, right));
    }
    let at = right - 1;
    // A whole paragraph includes its mark. If only the mark survives,
    // the replacement inherits the effect unless the line became empty.
    let first = new[..at]
        .iter()
        .rposition(|&c| c == MARK)
        .map_or(0, |i| i + 1);
    new[first..at]
        .iter()
        .any(|&u| !char::from_u32(u.into()).is_some_and(char::is_whitespace))
        .then_some((first, at + 1))
}

#[cfg(test)]
mod tests;
