//! Group records by paths of interned member numbers. Each record contributes
//! to every applicable prefix, so averages and variances use the original
//! observations even at the intersection of two subtotals.

use std::collections::HashMap;

#[derive(Default)]
pub(super) struct Axis {
    edges: HashMap<(usize, u32), usize>,
    groups: Vec<Group>,
    heads: Vec<usize>,
    totals: bool,
    // Whether each field but the last shows subtotals.
    subtotals: Vec<bool>,
}

#[derive(Default)]
struct Group {
    path: Vec<u32>,
    children: Vec<usize>,
    // First member of the same index reached under another parent.
    previous: usize,
    parent: usize,
    slot: usize,
}

impl Axis {
    pub(super) fn new(totals: bool, subtotals: Vec<bool>) -> Self {
        Self {
            groups: vec![Group::default()],
            totals,
            subtotals,
            ..Self::default()
        }
    }

    pub(super) fn include(&mut self, key: &[u32]) {
        let mut parent = 0;
        for (i, &member) in key.iter().enumerate() {
            parent = *self.edges.entry((parent, member)).or_insert_with(|| {
                let id = self.groups.len();
                if self.heads.len() <= member as usize {
                    self.heads.resize(member as usize + 1, 0);
                }
                let previous = std::mem::replace(&mut self.heads[member as usize], id);
                self.groups.push(Group {
                    path: key[..=i].to_vec(),
                    parent,
                    previous,
                    slot: id,
                    ..Default::default()
                });
                id
            });
        }
    }

    pub(super) fn path(&self, group: usize) -> &[u32] {
        &self.groups[group].path
    }

    pub(super) fn contributors(&self, key: &[u32], output: &mut Vec<usize>) {
        output.clear();
        if self.totals || key.is_empty() {
            output.push(self.groups[0].slot);
        }
        let mut parent = 0;
        for (i, &member) in key.iter().enumerate() {
            parent = self.edges[&(parent, member)];
            if i + 1 == key.len() || self.subtotals[i] {
                output.push(self.groups[parent].slot);
            }
        }
    }

    // Outline groups get a heading even without a subtotal. Tabular
    // subtotals follow the last child in the group.
    pub(super) fn order(&mut self, outline: bool) -> Vec<usize> {
        // Every parent uses the field's item order, even if its first
        // source record happened to encounter a different member first.
        // Member numbers are dense. Visit their chains once instead of
        // sorting the children of every group.
        for mut child in self.heads.drain(..) {
            while child != 0 {
                let parent = self.groups[child].parent;
                self.groups[parent].children.push(child);
                child = self.groups[child].previous;
            }
        }
        let mut order = Vec::new();
        self.visit(0, outline, &mut order);
        for (slot, &id) in order.iter().enumerate() {
            self.groups[id].slot = slot;
        }
        order
    }

    fn visit(&self, id: usize, outline: bool, order: &mut Vec<usize>) {
        let children = &self.groups[id].children;
        if children.is_empty() || (id != 0 && outline) {
            order.push(id);
        }
        for &child in children {
            self.visit(child, outline, order);
        }
        if !children.is_empty()
            && (if id == 0 {
                self.totals
            } else {
                !outline && self.subtotals[self.groups[id].path.len() - 1]
            })
        {
            order.push(id);
        }
    }
}

#[derive(Clone, Copy)]
pub(super) enum Datum<'a> {
    Missing,
    Other,
    Error(&'a str),
    Number(f64),
}

#[derive(Default, Clone)]
pub(super) struct Summary<'a> {
    count: u32,
    numbers: u32,
    // The error of the first group in the report, and its place.
    error: Option<(usize, &'a str)>,
    sum: f64,
    min: f64,
    max: f64,
    product: f64,
    mean: f64,
    m2: f64,
}

impl<'a> Summary<'a> {
    /// Add a value from the innermost group at a place of the report.
    pub(super) fn add(&mut self, place: usize, value: Datum<'a>) {
        match value {
            Datum::Missing => return,
            Datum::Other => {},
            Datum::Error(e) => {
                if self.error.is_none_or(|(first, _)| place < first) {
                    self.error = Some((place, e));
                }
            },
            Datum::Number(v) => {
                if self.numbers == 0 {
                    self.min = v;
                    self.max = v;
                    self.product = 1.0;
                }
                self.numbers += 1;
                self.sum += v;
                self.min = self.min.min(v);
                self.max = self.max.max(v);
                self.product *= v;
                // Welford's update avoids cancellation for close values.
                let delta = v - self.mean;
                self.mean += delta / f64::from(self.numbers);
                self.m2 += delta * (v - self.mean);
            },
        }
        self.count += 1;
    }

    /// Take a group without numbers out of a total.
    pub(super) fn leave_out(&mut self, count: u32) {
        self.count -= count;
    }

    /// The values without a number, if there is none.
    pub(super) fn wordy(&self) -> Option<u32> {
        (self.numbers == 0 && self.error.is_none()).then_some(self.count)
    }

    /// Blanks alone have no result, but text counts as a group without
    /// numbers. An error counts in its group, but not in a total of groups.
    pub(super) fn result(&self, function: &str, total: bool) -> Datum<'a> {
        let n = f64::from(self.numbers);
        let result = match function {
            _ if self.count == 0 => return Datum::Missing,
            "count" if !total || self.error.is_none() => f64::from(self.count),
            "countNums" if !total || self.error.is_none() => n,
            _ if let Some((_, error)) = self.error => return Datum::Error(error),
            "sum" => self.sum,
            "min" => self.min,
            "max" => self.max,
            "product" => self.product,
            "average" if n > 0.0 => self.mean,
            "var" if n > 1.0 => self.m2 / (n - 1.0),
            "varp" if n > 0.0 => self.m2 / n,
            "stdDev" if n > 1.0 => (self.m2 / (n - 1.0)).sqrt(),
            "stdDevp" if n > 0.0 => (self.m2 / n).sqrt(),
            _ => return Datum::Error("#DIV/0!"),
        };
        if result.is_finite() {
            Datum::Number(result)
        } else {
            Datum::Error("#NUM!")
        }
    }
}

#[cfg(test)]
mod tests {
    use super::{Axis, Datum, Summary};

    #[test]
    fn grand_and_subtotals_use_observations_including_non_numeric_counts() {
        let mut axis = Axis::new(true, vec![true, false]);
        let mut ids = Vec::new();
        let records = [
            ([0, 0], Datum::Number(2.0)),
            ([0, 1], Datum::Number(4.0)),
            ([1, 1], Datum::Number(6.0)),
            ([1, 0], Datum::Missing),
            ([0, 0], Datum::Other),
        ];
        for (key, _) in records {
            axis.include(&key);
        }
        let order = axis.order(false);
        let mut summaries = vec![Summary::default(); order.len()];
        for (key, value) in records {
            axis.contributors(&key, &mut ids);
            for &id in &ids {
                summaries[id].add(0, value);
            }
        }

        assert_eq!(order.last(), Some(&0));
        assert_eq!(axis.path(order[2]), &[0]);
        assert!(matches!(
            summaries[2].result("average", false),
            Datum::Number(3.0)
        ));
        for (function, expected) in [
            ("sum", 12.0),
            ("min", 2.0),
            ("max", 6.0),
            ("count", 4.0),
            ("countNums", 3.0),
            ("product", 48.0),
            ("average", 4.0),
            ("var", 4.0),
            ("stdDev", 2.0),
            ("varp", 8.0 / 3.0),
            ("stdDevp", (8.0_f64 / 3.0).sqrt()),
        ] {
            let Datum::Number(value) = summaries[order.len() - 1].result(function, false) else {
                panic!("{function}")
            };
            assert_eq!(value, expected, "{function}");
        }

        let mut errors = Summary::default();
        errors.add(0, Datum::Error("#N/A"));
        errors.add(0, Datum::Number(3.0));
        assert!(matches!(errors.result("count", false), Datum::Number(2.0)));
        assert!(matches!(
            errors.result("countNums", false),
            Datum::Number(1.0)
        ));
        assert!(matches!(errors.result("sum", false), Datum::Error("#N/A")));
        assert!(matches!(errors.result("count", true), Datum::Error("#N/A")));

        let mut text = Summary::default();
        assert!(matches!(text.result("sum", false), Datum::Missing));
        text.add(0, Datum::Other);
        for function in ["sum", "min", "max", "product", "countNums"] {
            assert!(matches!(text.result(function, false), Datum::Number(0.0)));
        }
        for function in ["average", "var", "stdDevp"] {
            assert!(matches!(
                text.result(function, false),
                Datum::Error("#DIV/0!")
            ));
        }
    }
}
