//! Pivot axis order and filters shared by the saved grid and its definition.

use super::bound::Bound;
use super::calculate::{Datum, Summary};
use super::grid::{datum, member};
use super::view::View;
use super::{Order, Result, Selection, Source, bad, cache::Item, unsupported};

// Excel's built-in English custom lists. Other labels retain their lexical order.
pub(super) fn calendar(label: &str) -> i64 {
    static LISTS: &[&str] = &[
        "Sun Mon Tue Wed Thu Fri Sat",
        "Sunday Monday Tuesday Wednesday Thursday Friday Saturday",
        "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec",
        "January February March April May June July August September October November December",
    ];
    for list in LISTS {
        if let Some(i) = list
            .split_ascii_whitespace()
            .position(|s| label.eq_ignore_ascii_case(s))
        {
            return i as i64;
        }
    }
    12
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
        if source.cache.cache_fields.iter().any(|f| {
            f.name.contains(':')
                && text
                    .get(..f.name.len())
                    .is_some_and(|part| part.eq_ignore_ascii_case(&f.name))
                && text.as_bytes().get(f.name.len()) == Some(&b':')
        }) {
            return Err(unsupported(
                "labelFilter",
                "the row heading contains a colon",
            ));
        }
        let (name, rest) = text.split_once(':').ok_or_else(invalid)?;
        let (kind, value) = rest.split_once(':').ok_or_else(invalid)?;
        let op = LABELS
            .iter()
            .position(|l| l.0.eq_ignore_ascii_case(kind))
            .ok_or_else(invalid)?;
        let (first, second) = if op >= 10 {
            let pair = value
                .split_once([':', ','])
                .filter(|(_, b)| !b.is_empty())
                .ok_or_else(invalid)?;
            if pair.1.contains([':', ',']) {
                return Err(unsupported(
                    "labelFilter",
                    "a between filter needs two unambiguous bounds",
                ));
            }
            pair
        } else {
            (value, "")
        };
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
        if [first, second]
            .iter()
            .any(|v| v.contains(['*', '?', '~']) || v.encode_utf16().count() > 255)
        {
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
        let refuse = |why| unsupported("labelFilter", why);
        let unclear = || refuse("Excel may read this value as a number or a date");
        let (a, b) = (key(&self.first), key(&self.second));
        let low = Bound::of(&self.first);
        let high = (self.op > 9).then(|| Bound::of(&self.second));
        // These compare the displayed text of every label.
        let part = matches!(self.op, 2..=5);
        let has = |kind: fn(&Item) -> bool| items.iter().any(kind);
        let ordered = self.op > 5;
        let symbol = |text: &str| !text.starts_with(char::is_alphabetic);
        if part {
        } else if low == Bound::Unclear && self.op != 0 || high == Some(Bound::Unclear) {
            return Err(unclear());
        } else if self.op != 0
            && [&self.first, &self.second].iter().any(|v| {
                ["true", "false"]
                    .iter()
                    .any(|word| v.trim().eq_ignore_ascii_case(word))
            })
        {
            return Err(refuse("only equals can compare with a truth value"));
        } else if matches!(low, Bound::Number(_)) && has(|item| matches!(item, Item::Error(_))) {
            return Err(refuse("a number cannot be compared with error labels"));
        } else if (low == Bound::Text && matches!(high, Some(Bound::Number(_))))
            || (self.op == 11 && matches!(low, Bound::Number(_)) && high == Some(Bound::Text))
        {
            return Err(refuse("a range needs two numbers or two texts"));
        } else if ordered
            && low == Bound::Text
            && (symbol(&a) || (self.op > 9 && symbol(&b)))
            && has(|item| matches!(item, Item::Number(_)))
        {
            return Err(refuse("numbers cannot be compared with this text"));
        }
        let mut keep = Vec::new();
        for item in items {
            let text;
            let name = match item {
                Item::String(s) => s.as_str(),
                Item::Missing => "(blank)",
                Item::DateTime(_) => return Err(refuse("date filters require a calendar")),
                _ => {
                    text = item.as_string();
                    &text
                },
            };
            let number = match item {
                Item::Number(n) => Some(*n),
                _ => None,
            };
            let name = key(name);
            keep.push(match (low, high) {
                _ if part => self.matches(&name, &a, &b),
                (Bound::Number(low), None | Some(Bound::Number(_))) => match self.op {
                    0 => match item {
                        Item::String(s) if name != a => match Bound::of(s) {
                            Bound::Number(n) => n == low,
                            Bound::Text => false,
                            Bound::Unclear => return Err(unclear()),
                        },
                        _ => name == a || number == Some(low),
                    },
                    1 => number != Some(low),
                    _ => number.is_some_and(|n| {
                        let high = match high {
                            Some(Bound::Number(high)) => high,
                            _ => low,
                        };
                        in_order(self.op, n, low, high)
                    }),
                },
                // A range from a number to a text holds nothing.
                (Bound::Number(_), _) => false,
                _ if ordered && number.is_some() => matches!(self.op, 8 | 9 | 11),
                (Bound::Unclear, _)
                    if name != a
                        && (number.is_some()
                            || matches!(item, Item::String(s) if Bound::of(s) != Bound::Text)) =>
                {
                    return Err(unclear());
                },
                _ => self.matches(&name, &a, &b),
            });
        }
        Ok(keep)
    }

    fn matches(&self, text: &str, a: &str, b: &str) -> bool {
        match self.op {
            0 => text == a,
            1 => text != a,
            2 => text.starts_with(a),
            3 => text.ends_with(a),
            4 => text.contains(a),
            5 => !text.contains(a),
            op => in_order(op, text, a, b),
        }
    }
}

/// The comparisons from `greaterThan` on, as numbered in [`LABELS`].
fn in_order<T: PartialOrd>(op: usize, value: T, a: T, b: T) -> bool {
    match op {
        6 => value > a,
        7 => value >= a,
        8 => value < a,
        9 => value <= a,
        10 => a <= value && value <= b,
        _ => value < a || value > b,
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
