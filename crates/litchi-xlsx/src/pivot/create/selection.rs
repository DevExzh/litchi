//! Pivot axis order and filters shared by the saved grid and its definition.

use super::calculate::{Datum, Summary};
use super::grid::{datum, member};
use super::view::View;
use super::{Source, bad, unsupported};
use crate::Result;
use crate::pivot::{SortType, cache::Item};
use crate::sheet::key;

/// Order of the row and column labels, or of the outer rows by the first measure.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
pub enum Order {
    #[default]
    Manual,
    Ascending,
    Descending,
    CustomAscending,
    CustomDescending,
    ValueAscending,
    ValueDescending,
}

impl Order {
    pub(in crate::pivot) fn custom(self) -> bool {
        !matches!(self, Self::Ascending | Self::Descending)
    }

    pub(in crate::pivot) fn by_value(self) -> bool {
        matches!(self, Self::ValueAscending | Self::ValueDescending)
    }

    pub(super) fn direction(self) -> SortType {
        match self {
            Self::Manual => SortType::Manual,
            Self::Ascending | Self::CustomAscending | Self::ValueAscending => SortType::Ascending,
            _ => SortType::Descending,
        }
    }
}

/// Optional changes to the order and selection of axis members.
#[derive(Debug, Default, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub struct Selection {
    /// The axis order. Manual clears automatic sorting.
    pub order: Option<Order>,
    /// Rank outer row labels by the first measure, including ties.
    pub top_n: Option<u32>,
    /// Remove a stored top filter.
    pub clear_top: bool,
    /// A row field, comparison and one or two operands separated by colons.
    pub label_filter: Option<String>,
    pub(in crate::pivot) saved: Option<Caption>,
}

/// Preserve separate operands even when they contain wire delimiters.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(in crate::pivot) struct Caption {
    pub column: String,
    pub op: usize,
    pub first: String,
    pub second: String,
}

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

// Property spelling, PivotFilter type and customFilter operator.
pub(in crate::pivot) static LABELS: &[(&str, &str, &str)] = &[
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

struct Label<'a> {
    field: u32,
    op: usize,
    first: &'a str,
    second: &'a str,
}

impl<'a> Label<'a> {
    fn parse(source: &Source, view: &View, text: &'a str) -> Result<Self> {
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
        first: &'a str,
        second: &'a str,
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
            first,
            second,
        })
    }

    fn matches(&self, text: &str, a: &str, b: &str) -> bool {
        match self.op {
            0 => text == a,
            1 => text != a,
            2 => text.starts_with(a),
            3 => text.ends_with(a),
            4 => text.contains(a),
            5 => !text.contains(a),
            6 => text > a,
            7 => text >= a,
            8 => text < a,
            9 => text <= a,
            10 => a <= text && text <= b,
            _ => text < a || text > b,
        }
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

impl Selection {
    /// Select records without removing them from the cache.
    pub(super) fn apply(&self, source: &Source, view: &mut View) -> Result<Vec<Inclusion>> {
        if self.order.is_none()
            && self.top_n.is_none()
            && self.saved.is_none()
            && self.label_filter.is_none()
        {
            return Ok(Vec::new());
        }
        self.select(source, view)
    }

    #[cold]
    fn select(&self, source: &Source, view: &mut View) -> Result<Vec<Inclusion>> {
        let records = &source.records.records;
        let order = self.order.unwrap_or_default();
        if order != Order::Manual && view.rows.is_empty() && view.cols.is_empty() {
            return Err(unsupported("sort", "sorting needs a row or column field"));
        }
        let label = if let Some(c) = &self.saved {
            Some(Label::bind(
                source, view, &c.column, c.op, &c.first, &c.second,
            )?)
        } else {
            self.label_filter
                .as_deref()
                .filter(|s| !s.is_empty())
                .map(|text| Label::parse(source, view, text))
                .transpose()?
        };
        let top = self.top_n;
        let mut visible = Vec::new();
        if let Some(label) = &label {
            let column = &source.cache.cache_fields[label.field as usize];
            let (a, b) = (key(label.first), key(label.second));
            // Excel compares a suffix to the displayed label even when
            // the field contains both numbers and strings.
            if label.op != 3
                && [label.first, label.second]
                    .iter()
                    .any(|v| v.trim().parse::<f64>().is_ok())
                && column
                    .shared_items
                    .iter()
                    .any(|v| matches!(v, Item::Number(_)))
                && column
                    .shared_items
                    .iter()
                    .any(|v| !matches!(v, Item::Number(_) | Item::Missing))
            {
                return Err(unsupported(
                    "labelFilter",
                    "numeric bounds on mixed pivot labels are ambiguous",
                ));
            }
            let mut keep = Vec::new();
            for item in &column.shared_items {
                let text;
                let name = match item {
                    Item::String(s) => s.as_str(),
                    Item::Missing => "(blank)",
                    Item::DateTime(_) => {
                        return Err(unsupported(
                            "labelFilter",
                            "date filters require a calendar",
                        ));
                    },
                    _ => {
                        text = item.as_string();
                        &text
                    },
                };
                keep.push(if label.matches(&key(name), &a, &b) {
                    Inclusion::Both
                } else {
                    Inclusion::Neither
                });
            }
            visible.extend(
                records
                    .iter()
                    .map(|row| keep[member(&row.values, label.field) as usize]),
            );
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
        view.filters = filters_xml(label.as_ref(), top.map(|n| (view.rows[0].x, n)))?;
        Ok(visible)
    }
}

#[cold]
fn filters_xml(label: Option<&Label<'_>>, top: Option<(u32, u32)>) -> Result<String> {
    use crate::{error::fmt_error, pivot::writer::xstring};
    use std::fmt::Write as _;
    let n = usize::from(label.is_some()) + usize::from(top.is_some());
    let mut xml = String::new();
    if n == 0 {
        return Ok(xml);
    }
    write!(xml, r#"<filters count="{n}">"#).map_err(fmt_error)?;
    if let Some(label) = label {
        let (_, kind, operator) = LABELS[label.op];
        let a = xstring(label.first)?;
        let b = xstring(label.second)?;
        write!(
            xml,
            r#"<filter fld="{}" type="{kind}" id="1" stringValue1="{a}""#,
            label.field
        )
        .map_err(fmt_error)?;
        if !b.is_empty() {
            write!(xml, r#" stringValue2="{b}""#).map_err(fmt_error)?;
        }
        xml.push_str(r#"><autoFilter ref="A1"><filterColumn colId="0"><customFilters"#);
        if label.op == 10 {
            xml.push_str(r#" and="1""#);
        }
        let first = if matches!(label.op, 3..=5) { "*" } else { "" };
        let last = if matches!(label.op, 2 | 4 | 5) {
            "*"
        } else {
            ""
        };
        write!(
            xml,
            r#"><customFilter operator="{operator}" val="{first}{a}{last}"/>"#
        )
        .map_err(fmt_error)?;
        if !b.is_empty() {
            let operator = if label.op == 10 {
                "lessThanOrEqual"
            } else {
                "greaterThan"
            };
            write!(xml, r#"<customFilter operator="{operator}" val="{b}"/>"#).map_err(fmt_error)?;
        }
        xml.push_str("</customFilters></filterColumn></autoFilter></filter>");
    }
    if let Some((field, limit)) = top {
        write!(xml,r#"<filter fld="{field}" type="count" id="{n}" iMeasureFld="0"><autoFilter ref="A1"><filterColumn colId="0"><top10 val="{limit}"/></filterColumn></autoFilter></filter>"#).map_err(fmt_error)?;
    }
    xml.push_str("</filters>");
    Ok(xml)
}
