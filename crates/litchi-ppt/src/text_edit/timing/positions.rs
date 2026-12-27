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
    let text = map.project(a, end);
    let mark = marked.then(|| map.project(end, b)).flatten().map(|m| m.0);
    if let Some((x, y, true)) = text {
        let low = |i| new.get(i).is_some_and(|u| (0xdc00..=0xdfff).contains(u));
        return Some((
            x.saturating_sub(usize::from(low(x))),
            y + usize::from(low(y) || mark == Some(y)),
        ));
    }
    if let Some((mut left, right, _)) = text {
        // An isolated leading mark in the remains of a removed suffix
        // belongs to the preceding unselected text.
        while left < right && old[a] != MARK && new[left] == MARK {
            left += 1;
        }
        if left < right {
            if !marked {
                return Some((left, right));
            }
            if new.get(right) == Some(&MARK) && old[a..end] == new[left..right] {
                return Some((left, right + 1));
            }
            let Some(at) = mark.filter(|&at| at >= right) else {
                return Some((left, right));
            };
            if !whole || new[left..at].contains(&MARK) {
                return Some((left, at + 1));
            }
        }
    }
    let at = mark?;
    if a == end {
        return Some((at, at + 1));
    }
    if !whole {
        return None;
    }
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
