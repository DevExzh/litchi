//! Group records by paths of interned member numbers. Each record contributes
//! to every applicable prefix, so averages and variances use the original
//! observations even at the intersection of two subtotals.

use std::collections::HashMap;

#[derive(Default)]
pub(super) struct Axis {
    edges: HashMap<(usize, u32), usize>,
    groups: Vec<Group>,
    totals: bool,
    subtotals: bool,
}

#[derive(Default)]
struct Group {
    path: Vec<u32>,
    children: Vec<(u32, usize)>,
}

impl Axis {
    pub(super) fn new(totals: bool, subtotals: bool) -> Self {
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
                self.groups[parent].children.push((member, id));
                self.groups.push(Group {
                    path: key[..=i].to_vec(),
                    children: Vec::new(),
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
            output.push(0);
        }
        let mut parent = 0;
        for (i, &member) in key.iter().enumerate() {
            parent = self.edges[&(parent, member)];
            if self.subtotals || i + 1 == key.len() {
                output.push(parent);
            }
        }
    }

    // Outline groups get a heading even without a subtotal. Tabular
    // subtotals follow the last child in the group.
    pub(super) fn order(&mut self, outline: bool) -> Vec<usize> {
        // Every parent uses the field's item order, even if its first
        // source record happened to encounter a different member first.
        for group in &mut self.groups {
            group.children.sort_unstable();
        }
        let mut order = Vec::new();
        self.visit(0, outline, &mut order);
        order
    }

    fn visit(&self, id: usize, outline: bool, order: &mut Vec<usize>) {
        let children = &self.groups[id].children;
        if children.is_empty() || (id != 0 && outline) {
            order.push(id);
        }
        for &(_, child) in children {
            self.visit(child, outline, order);
        }
        if !children.is_empty()
            && (if id == 0 {
                self.totals
            } else {
                self.subtotals && !outline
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

#[derive(Default)]
pub(super) struct Summary<'a> {
    count: u32,
    numbers: u32,
    error: Option<&'a str>,
    sum: f64,
    min: f64,
    max: f64,
    product: f64,
    mean: f64,
    m2: f64,
}

impl<'a> Summary<'a> {
    pub(super) fn add(&mut self, value: Datum<'a>) {
        match value {
            Datum::Missing => return,
            Datum::Other => {},
            Datum::Error(e) => {
                self.error.get_or_insert(e);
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

    pub(super) fn result(&self, function: &str) -> Datum<'a> {
        let n = f64::from(self.numbers);
        let result = match function {
            _ if self.count == 0 => return Datum::Missing,
            "count" => f64::from(self.count),
            _ if self.error.is_some() => return Datum::Error(self.error.unwrap_or_default()),
            _ if self.numbers == 0 => return Datum::Missing,
            "countNums" => n,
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
        let mut axis = Axis::new(true, true);
        let mut summaries = std::collections::HashMap::new();
        let mut ids = Vec::new();
        for (key, value) in [
            ([0, 0], Datum::Number(2.0)),
            ([0, 1], Datum::Number(4.0)),
            ([1, 1], Datum::Number(6.0)),
            ([1, 0], Datum::Missing),
            ([0, 0], Datum::Other),
        ] {
            axis.include(&key);
            axis.contributors(&key, &mut ids);
            for &id in &ids {
                summaries
                    .entry(id)
                    .or_insert_with(Summary::default)
                    .add(value);
            }
        }
        let order = axis.order(false);
        assert_eq!(order.last(), Some(&0));
        assert_eq!(axis.path(order[2]), &[0]);
        assert!(matches!(
            summaries[&order[2]].result("average"),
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
            let Datum::Number(value) = summaries[&0].result(function) else {
                panic!("{function}")
            };
            assert_eq!(value, expected, "{function}");
        }
    }
}
