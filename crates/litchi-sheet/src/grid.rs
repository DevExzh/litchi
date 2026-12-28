//! Transform inclusive, zero-based worksheet intervals during grid edits.

/// Map an original boundary to the number of surviving lines before it.
/// For disjoint deletions, `live` holds prefix counts of surviving lines.
pub fn boundary(at: u32, start: u32, count: u32, live: &[u32]) -> u32 {
    if live.is_empty() {
        at - (at.saturating_sub(start)).min(count)
    } else {
        live.get(at as usize)
            .copied()
            .unwrap_or_else(|| at.saturating_sub(count))
    }
}

/// Insert or delete lines at `start`, returning the surviving interval.
/// The caller clips to the grid limit. A fully deleted interval or an
/// arithmetic overflow has no image. For disjoint deletions see [boundary].
#[inline(never)]
pub fn interval(
    (a, b): (u32, u32),
    start: u32,
    count: u32,
    insert: bool,
    live: &[u32],
) -> Option<(u32, u32)> {
    if b < start {
        return Some((a, b));
    }
    if insert {
        return Some((
            if a < start { a } else { a.checked_add(count)? },
            b.checked_add(count)?,
        ));
    }
    let first = boundary(a, start, count, live);
    let end = boundary(b.checked_add(1)?, start, count, live);
    (first < end).then(|| (first, end - 1))
}
