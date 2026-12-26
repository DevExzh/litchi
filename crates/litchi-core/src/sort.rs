//! Shared sorting for infrequently used format-specific orders.
//!
//! Only comparison and swapping depend on the element type. Keep hot paths
//! on the standard slice methods so their comparisons can be inlined.

use std::cmp::Ordering;

/// Sort by key, keeping the input order of equal keys.
pub fn by_key<T, K: Ord>(values: &mut [T], mut key: impl FnMut(&T) -> K) {
    by(values, |a, b| key(a).cmp(&key(b)));
}

/// Sort by a total order, keeping the input order of equal elements.
pub fn by<T>(values: &mut [T], compare: impl FnMut(&T, &T) -> Ordering) {
    let len = values.len();
    if len > 1 {
        sort(len, &mut Slice { values, compare });
    }
}

/// Sort indices in place without preserving the order of equal keys.
#[inline(never)]
pub fn unstable_indices(order: &mut [usize], compare: &mut dyn FnMut(&usize, &usize) -> Ordering) {
    order.sort_unstable_by(compare);
}

struct Slice<'a, T, F> {
    values: &'a mut [T],
    compare: F,
}

trait Indexed {
    fn compare(&mut self, i: usize, j: usize) -> Ordering;
    fn swap(&mut self, i: usize, j: usize);
}

impl<T, F: FnMut(&T, &T) -> Ordering> Indexed for Slice<'_, T, F> {
    fn compare(&mut self, i: usize, j: usize) -> Ordering {
        (self.compare)(&self.values[i], &self.values[j])
    }

    fn swap(&mut self, i: usize, j: usize) {
        self.values.swap(i, j);
    }
}

#[inline(never)]
fn sort(len: usize, values: &mut dyn Indexed) {
    // Bound insertion sort to short lists, which need no scratch space.
    if len <= 16 {
        for i in 1..len {
            let mut j = i;
            while j > 0 && values.compare(j, j - 1).is_lt() {
                values.swap(j, j - 1);
                j -= 1;
            }
        }
        return;
    }
    if (1..len).all(|i| !values.compare(i, i - 1).is_lt()) {
        return;
    }

    // Original positions break ties uniquely, so even an unstable index
    // sort preserves the input order of equal elements.
    let mut order: Vec<_> = (0..len).collect();
    unstable_indices(&mut order, &mut |&i, &j| {
        values.compare(i, j).then(i.cmp(&j))
    });

    // Each destination points to its source. Follow each cycle once,
    // marking settled positions as fixed points.
    for start in 0..len {
        let mut dest = start;
        while order[dest] != start {
            let source = order[dest];
            values.swap(dest, source);
            order[dest] = dest;
            dest = source;
        }
        order[dest] = dest;
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn keeps_ties_and_moves_owned_values_through_cycles() {
        for len in 0..=128 {
            let mut values: Vec<_> = (0..len)
                .map(|i| ((i * 17 + 3) % 11, i.to_string()))
                .collect();
            let mut expected = values.clone();
            expected.sort_by_key(|v| v.0);
            by_key(&mut values, |v| v.0);
            assert_eq!(values, expected, "length {len}");
        }
    }

    #[test]
    fn large_inputs_have_bounded_comparisons() {
        const N: usize = 8192;
        for keys in [
            (0..N).collect::<Vec<_>>(),
            (0..N).rev().collect(),
            vec![7; N],
            (0..N).map(|i| i * 7919 % N).collect(),
        ] {
            let mut items: Vec<_> = (0..N).collect();
            let mut comparisons = 0;
            by(&mut items, |&a, &b| {
                comparisons += 1;
                keys[a].cmp(&keys[b])
            });
            assert!(items.is_sorted_by_key(|&i| (keys[i], i)));
            assert!(comparisons <= 4 * N * N.ilog2() as usize, "{comparisons}");
        }
    }
}
