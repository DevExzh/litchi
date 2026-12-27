//! Pivot axis order and filters shared by the saved grid and its definition.

use super::bound::Bound;
use super::calculate::{Datum, Summary};
use super::grid::{datum, member};
use super::view::View;
use super::{Order, Result, Selection, Source, bad, cache::Item, unsupported};
use std::cmp::Ordering;

// Excel's built-in English custom lists. Other labels retain their lexical order.
pub(super) fn calendar(label: &str) -> i64 {
    static LISTS: &[&str] = &[
        "Sun Mon Tue Wed Thu Fri Sat",
        "Sunday Monday Tuesday Wednesday Thursday Friday Saturday",
        "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec",
        "January February March April May June July August September October November December",
    ];
    for list in LISTS {
        if let Some(i) = list.split_ascii_whitespace().position(|s| alike(label, s)) {
            return i as i64;
        }
    }
    12
}

// Kept out of line: the compiler would repeat it for each entry of a list.
#[inline(never)]
pub(super) fn alike(a: &str, b: &str) -> bool {
    a.eq_ignore_ascii_case(b)
}

/// Property spelling, SpreadsheetML filter type and custom filter operator.
pub static LABELS: &[(&str, &str, &str)] = &[
    ("equals", "captionEqual", "equal"),
    ("notEquals", "captionNotEqual", "notEqual"),
    ("beginsWith", "captionBeginsWith", "equal"),
    ("endsWith", "captionEndsWith", "equal"),
    ("contains", "captionContains", "equal"),
    ("notContains", "captionNotContains", "notEqual"),
    ("greaterThan", "captionGreaterThan", "greaterThan"),
    (
        "greaterThanEqual",
        "captionGreaterThanOrEqual",
        "greaterThanOrEqual",
    ),
    ("lessThan", "captionLessThan", "lessThan"),
    ("lessThanEqual", "captionLessThanOrEqual", "lessThanOrEqual"),
    ("between", "captionBetween", "greaterThanOrEqual"),
    ("notBetween", "captionNotBetween", "lessThan"),
];

/// A comparison of the captions of one row field.
pub struct LabelFilter {
    /// The source column.
    pub field: u32,
    /// The comparison, an index into [`LABELS`].
    pub op: usize,
    pub first: String,
    /// The upper bound of a range, otherwise empty.
    pub second: String,
}

impl LabelFilter {
    fn parse(source: &Source, view: &View, text: &str) -> Result<Self> {
        let invalid = || bad("labelFilter", "expected field:comparison:value");
        let bytes = text.as_bytes();
        if source.cache.cache_fields.iter().any(|f| {
            let name = f.name.as_bytes();
            bytes.get(name.len()) == Some(&b':')
                && name.contains(&b':')
                && bytes[..name.len()].eq_ignore_ascii_case(name)
        }) {
            return Err(unsupported(
                "labelFilter",
                "the row heading contains a colon",
            ));
        }
        let mut parts = text.splitn(3, ':');
        let (Some(name), Some(kind), Some(mut first)) = (parts.next(), parts.next(), parts.next())
        else {
            return Err(invalid());
        };
        let op = LABELS
            .iter()
            .position(|l| alike(l.0, kind))
            .ok_or_else(invalid)?;
        let mut second = "";
        if op >= 10 {
            let mut separators = first
                .bytes()
                .enumerate()
                .filter(|(_, b)| matches!(b, b':' | b','));
            let at = separators.next().ok_or_else(invalid)?.0;
            if separators.next().is_some() {
                return Err(unsupported(
                    "labelFilter",
                    "a between filter needs two unambiguous bounds",
                ));
            }
            (first, second) = (&first[..at], &first[at + 1..]);
            if second.is_empty() {
                return Err(invalid());
            }
        }
        Self::bind(source, view, name, op, first, second)
    }
    fn bind(
        source: &Source,
        view: &View,
        name: &str,
        op: usize,
        first: &str,
        second: &str,
    ) -> Result<Self> {
        let invalid = || {
            bad(
                "labelFilter",
                "expected a row heading and a nonempty caption",
            )
        };
        if first.is_empty() {
            return Err(invalid());
        }
        if [first, second].iter().any(|v| {
            v.bytes().any(|b| matches!(b, b'*' | b'?' | b'~')) || v.encode_utf16().count() > 255
        }) {
            return Err(unsupported(
                "labelFilter",
                "expected a short literal caption",
            ));
        }
        let field = source.locate(name).ok_or_else(invalid)? as u32;
        if source.cache.cache_fields[field as usize].name.contains(':') {
            return Err(unsupported(
                "labelFilter",
                "the row heading contains a colon",
            ));
        }
        if !view.rows.iter().any(|f| f.x == field) {
            return Err(unsupported(
                "labelFilter",
                "the label filter needs a row field",
            ));
        }
        Ok(Self {
            field,
            op,
            first: first.to_owned(),
            second: second.to_owned(),
        })
    }

    /// Which items of the field pass, by the rules of Excel. A numeric
    /// bound orders only the numbers of a field, whatever else it holds. It
    /// equals texts of the same value too, but excludes just the number.
    /// Numbers come before every text bound.
    fn keep(&self, items: &[Item], key: fn(&str) -> Box<str>) -> Result<Vec<bool>> {
        let op = self.op;
        let (a, b) = (key(&self.first), key(&self.second));
        let low = Bound::of(&self.first);
        let high = if op > 9 { Bound::of(&self.second) } else { low };
        // These compare the displayed text of every label.
        let part = matches!(op, 2..=5);
        // Some bounds have a known result only in a field without these.
        let (mut numbers, mut errors) = (false, false);
        for item in items {
            numbers |= matches!(item, Item::Number(_));
            errors |= matches!(item, Item::Error(_));
        }
        let symbol = |text: &str| !text.starts_with(char::is_alphabetic);
        let truth = |text: &str| alike(text, "true") || alike(text, "false");
        let unknown = !part
            && match (low, high) {
                (Bound::Number(_), Bound::Number(_)) => errors,
                // A range from a number to a text holds nothing.
                (Bound::Number(_), Bound::Text) => errors || op == 11,
                (Bound::Text, Bound::Text) => {
                    (op != 0 && (truth(&a) || truth(&b)))
                        || (op > 5 && numbers && (symbol(&a) || (op > 9 && symbol(&b))))
                },
                (Bound::Unclear, _) => op != 0,
                _ => true,
            };
        let mut keep = Vec::new();
        for item in items {
            let text = item.as_string();
            let mut name = text.as_str();
            // What Excel reads in the label itself.
            let mut value = Bound::Text;
            match item {
                Item::Missing => name = "(blank)",
                Item::Number(n) => value = Bound::Number(*n),
                Item::String(s) => value = Bound::of(s),
                Item::DateTime(_) => {
                    return Err(unsupported(
                        "labelFilter",
                        "date filters require a calendar",
                    ));
                },
                _ => {},
            }
            let name = key(name);
            let same = name == a;
            if unknown
                || (op == 0
                    && !same
                    && low != Bound::Text
                    && value != Bound::Text
                    && (low == Bound::Unclear || value == Bound::Unclear))
            {
                return Err(unsupported(
                    "labelFilter",
                    "it is not known which labels Excel keeps for this value",
                ));
            }
            let number = match value {
                Bound::Number(n) if matches!(item, Item::Number(_)) => Some(n),
                _ => None,
            };
            keep.push(match (op, low, high) {
                (0, ..) => same || (value == low && value != Bound::Text),
                (1, Bound::Number(low), _) => number != Some(low),
                (1, ..) => !same,
                (2, ..) => name.starts_with(&*a),
                (3, ..) => name.ends_with(&*a),
                (4 | 5, ..) => name.contains(&*a) == (op == 4),
                (_, Bound::Number(low), Bound::Number(high)) => {
                    number.is_some_and(|n| in_order(op, n.total_cmp(&low), n.total_cmp(&high)))
                },
                (_, Bound::Number(_), _) => false,
                _ if number.is_some() => in_order(op, Ordering::Less, Ordering::Less),
                _ => in_order(op, name.cmp(&a), name.cmp(&b)),
            });
        }
        Ok(keep)
    }
}

/// The comparisons from `greaterThan` on, as numbered in [`LABELS`], given
/// the order of a label relative to the first and the second bound.
fn in_order(op: usize, low: Ordering, high: Ordering) -> bool {
    match op {
        6 => low.is_gt(),
        7 => low.is_ge(),
        8 => low.is_lt(),
        9 => low.is_le(),
        10 => low.is_ge() && high.is_le(),
        _ => low.is_lt() || high.is_gt(),
    }
}

/// A label filter removes the whole record. A value filter on the row
/// axis still lets the record introduce columns, including nested ones.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Inclusion {
    Neither,
    Columns,
    Both,
}

/// Select records without removing them from the cache.
pub(super) fn apply(
    selection: &Selection,
    source: &Source,
    view: &mut View,
) -> Result<Vec<Inclusion>> {
    if selection.order.is_none()
        && selection.top_n.is_none()
        && selection.saved.is_none()
        && selection.label_filter.is_none()
    {
        return Ok(Vec::new());
    }
    select(selection, source, view)
}

#[cold]
fn select(selection: &Selection, source: &Source, view: &mut View) -> Result<Vec<Inclusion>> {
    let records = &source.records.records;
    let order = selection.order.unwrap_or_default();
    if order != Order::Manual && view.rows.is_empty() && view.cols.is_empty() {
        return Err(unsupported("sort", "sorting needs a row or column field"));
    }
    let label = if let Some(c) = &selection.saved {
        Some(LabelFilter::bind(
            source, view, &c.column, c.op, &c.first, &c.second,
        )?)
    } else {
        selection
            .label_filter
            .as_deref()
            .filter(|s| !s.is_empty())
            .map(|text| LabelFilter::parse(source, view, text))
            .transpose()?
    };
    let top = selection.top_n;
    let mut visible = Vec::new();
    if let Some(label) = &label {
        let column = &source.cache.cache_fields[label.field as usize];
        let keep = label.keep(&column.shared_items, source.key)?;
        visible.extend(records.iter().map(|row| {
            if keep[member(&row.values, label.field) as usize] {
                Inclusion::Both
            } else {
                Inclusion::Neither
            }
        }));
    }
    if top.is_some() || order.by_value() {
        let key = if top.is_some() { "topN" } else { "sort" };
        let Some(row) = view.rows.first() else {
            return Err(unsupported(key, "ranking needs a row field"));
        };
        let field = row.x as usize;
        let ranks = &mut view.ranks[field];
        let items = &mut view.fields[field];
        let data = &view.data[0];
        // An empty measure contributes a zero to the top filter. An
        // item excluded by the label filter must not participate at all.
        let mut present = vec![false; ranks.len()];
        let mut scores = vec![Summary::default(); ranks.len()];
        for (line, record) in records.iter().enumerate() {
            if !visible.is_empty() && visible[line] == Inclusion::Neither {
                continue;
            }
            let i = member(&record.values, row.x) as usize;
            present[i] = true;
            scores[i].add(0, datum(source, line, data)?);
        }
        let mut values = Vec::new();
        for (summary, included) in scores.into_iter().zip(present) {
            values.push(match summary.result(data.subtotal.as_str(), false) {
                Datum::Number(n) => n,
                Datum::Missing if included => 0.0,
                Datum::Missing => f64::NEG_INFINITY,
                _ => return Err(unsupported(key, "cannot rank pivot errors")),
            });
        }
        let descending = order != Order::ValueAscending;
        if descending {
            for score in &mut values {
                *score = -*score;
            }
        }
        let ranked = source.sorted(field, Order::Manual, &values);
        if let Some(n) = top {
            items.measure_filter = Some(true);
            if n == 0 {
                return Err(bad("topN", "expected a positive integer"));
            }
            if (n as usize) < ranked.len() {
                let at = if descending {
                    n as usize - 1
                } else {
                    ranked.len() - n as usize
                };
                let limit = values[ranked[at] as usize];
                visible.resize(records.len(), Inclusion::Both);
                for (record, keep) in records.iter().zip(&mut visible) {
                    let value = values[member(&record.values, row.x) as usize];
                    if *keep == Inclusion::Both
                        && (if descending {
                            value > limit
                        } else {
                            value < limit
                        })
                    {
                        *keep = Inclusion::Columns;
                    }
                }
            }
        }
        if order.by_value() {
            items.auto_sort_data_field = Some(0);
            items.sort_type = order.direction();
            for (i, &index) in ranked.iter().enumerate() {
                ranks[index as usize] = i as u32;
                items.items[i].index = Some(index);
            }
        }
    }
    view.top = top.map(|n| (view.rows[0].x, n));
    view.label = label;
    Ok(visible)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn kept(items: &[Item], op: &str, first: &str, second: &str) -> Option<String> {
        let filter = LabelFilter {
            field: 0,
            op: LABELS.iter().position(|label| label.0 == op).unwrap(),
            first: first.into(),
            second: second.into(),
        };
        let keep = filter.keep(items, |s| s.to_lowercase().into()).ok()?;
        let names: Vec<_> = items
            .iter()
            .zip(keep)
            .filter(|(_, keep)| *keep)
            .map(|(item, _)| match item {
                Item::String(s) => format!("'{s}"),
                Item::Missing => "-".to_owned(),
                item => item.as_string(),
            })
            .collect();
        Some(names.join(" "))
    }

    fn text(s: &str) -> Item {
        Item::String(s.into())
    }

    // Excel 2024 kept these labels when it refreshed the filters.
    #[test]
    fn label_comparisons_follow_excel() {
        let mut numbers: Vec<_> = [-4.0, 3.5, 5.0, 9.0, 10.0, 100.0].map(Item::Number).into();
        numbers.push(Item::Missing);
        let texts = ["-4", "007", "10", "100", "1e1", "5", "9", "abc"].map(text);
        let mut mixed: Vec<_> = [5.0, 10.0, 100.0].map(Item::Number).into();
        mixed.extend(["10", "9", "abc", "x5"].map(text));
        mixed.extend([Item::Boolean(true), Item::Missing]);
        let everything = "-4 3.5 5 9 10 100 -";
        for (items, op, a, b, expected) in [
            (&numbers[..], "greaterThan", "9", "", "10 100"),
            (&numbers, "greaterThanEqual", "9", "", "9 10 100"),
            (&numbers, "lessThan", "9", "", "-4 3.5 5"),
            (&numbers, "lessThanEqual", "9", "", "-4 3.5 5 9"),
            (&numbers, "equals", "10.0", "", "10"),
            (&numbers, "equals", "1e1", "", "10"),
            (&numbers, "notEquals", "9", "", "-4 3.5 5 10 100 -"),
            (&numbers, "between", "4", "10", "5 9 10"),
            (&numbers, "between", "10", "4", ""),
            (&numbers, "notBetween", "4", "10", "-4 3.5 100"),
            (&numbers, "greaterThan", "F", "", ""),
            (&numbers, "lessThan", "F", "", everything),
            (&numbers, "equals", "F", "", ""),
            (&numbers, "notEquals", "F", "", everything),
            (&numbers, "between", "5", "F", ""),
            (&numbers, "between", "A", "F", ""),
            (&numbers, "notBetween", "A", "F", everything),
            (&texts, "greaterThan", "9", "", ""),
            (&texts, "lessThanEqual", "9", "", ""),
            (&texts, "between", "4", "10", ""),
            (&texts, "equals", "10.0", "", "'10 '1e1"),
            (&texts, "equals", "7", "", "'007"),
            (
                &texts,
                "notEquals",
                "9",
                "",
                "'-4 '007 '10 '100 '1e1 '5 '9 'abc",
            ),
            (&texts, "greaterThan", "a", "", "'abc"),
            (&mixed, "greaterThan", "9", "", "10 100"),
            (&mixed, "lessThan", "9", "", "5"),
            (&mixed, "equals", "10", "", "10 '10"),
            (
                &mixed,
                "notEquals",
                "10",
                "",
                "5 100 '10 '9 'abc 'x5 TRUE -",
            ),
            (&mixed, "notBetween", "4", "10", "100"),
            (&mixed, "beginsWith", "1", "", "10 100 '10"),
            (&mixed, "notContains", "0", "", "5 '9 'abc 'x5 TRUE -"),
            (&mixed, "greaterThan", "a", "", "'abc 'x5 TRUE"),
            (&mixed, "lessThan", "a", "", "5 10 100 '10 '9 -"),
            (&mixed, "between", "4", "b", ""),
            (&mixed, "equals", "TRUE", "", "TRUE"),
        ] {
            assert_eq!(
                kept(items, op, a, b).as_deref(),
                Some(expected),
                "{op} {a} {b}"
            );
        }
    }

    #[test]
    fn comparisons_without_a_known_result_are_refused() {
        let numbers = [Item::Number(5.0)];
        for (op, a, b) in [
            ("equals", "500%", ""),
            ("greaterThan", "1/2", ""),
            ("lessThan", "(x", ""),
            ("notEquals", "true", ""),
            ("notBetween", "4", "F"),
            ("between", "A", "4"),
        ] {
            assert_eq!(kept(&numbers, op, a, b), None, "{op} {a} {b}");
        }
        let errors = [Item::Error("#N/A".into())];
        assert_eq!(kept(&errors, "greaterThan", "4", ""), None);
        assert_eq!(kept(&errors, "notEquals", "z", "").as_deref(), Some("#N/A"));
        // A date in another spelling could be the same label.
        let months = [text("2023-10"), text("2023-11")];
        assert_eq!(kept(&months, "equals", "2023-10", ""), None);
        let single = [text("2023-10"), text("open")];
        assert_eq!(
            kept(&single, "equals", "2023-10", "").as_deref(),
            Some("'2023-10")
        );
    }
}
