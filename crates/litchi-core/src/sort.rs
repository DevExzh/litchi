//! Shared stable sorting for short, format-bounded lists.
//!
//! Only comparison and swapping depend on the element type. Use the standard
//! slice methods for lists that grow with the input or require hot comparisons.

use std::cmp::Ordering;

/// Sort by key, keeping the input order of equal keys.
pub fn by_key<T, K: Ord>(values: &mut [T], mut key: impl FnMut(&T) -> K) {
    by(values, |a, b| key(a).cmp(&key(b)));
}

/// Sort by a total order, keeping the input order of equal elements.
pub(crate) fn by<T>(values: &mut [T], compare: impl FnMut(&T, &T) -> Ordering) {
    let len = values.len();
    if len > 1 && size_of::<T>() != 0 {
        sort(len, &mut Slice { values, compare });
    }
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

    // A stable index sort preserves ties and can merge existing runs.
    let mut order: Vec<_> = (0..len).collect();
    order.sort_by(|&i, &j| values.compare(i, j));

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
    fn skips_comparison_for_zero_sized_values() {
        let mut items = [(); 3000];
        by(&mut items, |_, _| panic!("unexpected comparison"));
    }

    #[test]
    fn merges_two_ordered_runs_with_linear_comparisons() {
        const N: usize = 100_000;
        let mut items: Vec<_> = (0..N).step_by(2).chain((1..N).step_by(2)).collect();
        let mut comparisons = 0;
        by(&mut items, |a, b| {
            comparisons += 1;
            a.cmp(b)
        });
        assert!(items.into_iter().eq(0..N));
        assert!(
            comparisons <= 4 * N,
            "{comparisons} comparisons for two runs"
        );
    }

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
