//! Convert each deletion's current ordinal to an original coordinate. A
//! Fenwick tree needs at most 21 steps per row. Once all cuts are known,
//! store surviving prefix lengths for constant-time cell and range lookups.

use super::{GridResult, INVALID};

#[derive(Clone, Copy, Default)]
pub(super) struct Cut {
    pub position: u32,
    pub requested: bool,
}

pub(super) fn plan(
    positions: &[u32],
    limit: u32,
    mut cuts: Option<&mut Vec<Cut>>,
) -> GridResult<Vec<u32>> {
    let n = positions.iter().max().copied().ok_or(INVALID)?;
    if n >= limit || positions.len() > limit as usize {
        return Err(INVALID);
    }
    let size = (n + positions.len() as u32).min(limit);
    let mut tree = vec![0u32; size as usize + 1];
    if let Some(cuts) = &mut cuts {
        cuts.resize(size as usize, Cut::default());
    }
    for &rank in positions {
        let mut at = 0;
        let mut remaining = rank;
        let mut step = size.next_power_of_two();
        while step != 0 {
            let next = at + step;
            if next <= size {
                let live = step - tree[next as usize];
                if remaining >= live {
                    remaining -= live;
                    at = next;
                }
            }
            step >>= 1;
        }
        if at == size {
            return Err(INVALID);
        }
        if let Some(cuts) = &mut cuts {
            cuts[at as usize].position = rank;
            cuts[rank as usize].requested = true;
        }
        at += 1;
        while at <= size {
            tree[at as usize] += 1;
            at += at & at.wrapping_neg();
        }
    }
    // Each tree entry counted deletions since its parent boundary.
    for i in 1..tree.len() {
        let parent = i & (i - 1);
        tree[i] = tree[parent] + (i - parent) as u32 - tree[i];
    }
    Ok(tree)
}

#[cfg(test)]
mod tests {
    #[test]
    fn mixed_order_and_repeated_ranks_match_a_shrinking_list() {
        let mut seed = 42u32;
        let mut live: Vec<_> = (0..1000).collect();
        let mut positions = Vec::new();
        for _ in 0..950 {
            seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
            let at = seed as usize % live.len();
            live.remove(at);
            positions.push(at as u32);
        }
        let map = super::plan(&positions, 1000, None).unwrap();
        for (i, n) in map.into_iter().enumerate() {
            assert_eq!(n as usize, live.partition_point(|&r| r < i));
        }
    }
}
