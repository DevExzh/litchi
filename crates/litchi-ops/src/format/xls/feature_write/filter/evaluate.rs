//! Evaluate a worksheet filter against cached values before editing the sheet.

use crate::format::xls::owner::Grid;
use litchi_core::sheet::CellValue as Value;
use litchi_xls::{
    sheet_features::{Area, edit::FilterColumn},
    writer::AutoFilterConditionWrite as Operand,
};

fn number(value: &Value) -> Option<f64> {
    match value {
        Value::Int(n) => Some(*n as f64),
        Value::Float(n) | Value::DateTime(n) => Some(*n),
        _ => None,
    }
}

fn compare(value: &Value, condition: &Operand) -> bool {
    use std::cmp::Ordering::*;
    let (op, cmp) = match condition {
        Operand::None => return false,
        Operand::MatchAll { operator } => {
            let blank = matches!(value, Value::Empty) || value.as_str() == Some("");
            return blank == (*operator == 2);
        },
        Operand::Number { operator, value: n } => (
            *operator,
            match value {
                // A number stored as text equals the number it shows.
                Value::String(text) if matches!(operator, 2 | 5) && *text == n.to_string() => {
                    Some(Equal)
                },
                _ => number(value).and_then(|a| a.partial_cmp(n)),
            },
        ),
        Operand::Bool { operator, value: b } => (
            *operator,
            if let Value::Bool(a) = value {
                Some(a.cmp(b))
            } else {
                None
            },
        ),
        Operand::String { operator, value: s } => {
            let pattern = s.to_lowercase();
            let cmp = match value {
                Value::String(text) | Value::Error(text) if matches!(operator, 2 | 5) => {
                    wildcard(&text.to_lowercase(), &pattern).then_some(Equal)
                },
                Value::String(text) => Some(text.to_lowercase().cmp(&pattern)),
                _ => None,
            };
            (*operator, cmp)
        },
    };
    match op {
        1 => cmp == Some(Less),
        2 => cmp == Some(Equal),
        3 => matches!(cmp, Some(Less | Equal)),
        4 => cmp == Some(Greater),
        // Whatever cannot be compared, blank cells included, is not equal.
        5 => cmp != Some(Equal),
        6 => matches!(cmp, Some(Greater | Equal)),
        _ => false,
    }
}

fn wildcard(mut text: &str, mut pattern: &str) -> bool {
    let mut star = None;
    while let Some(ch) = text.chars().next() {
        let mut chars = pattern.chars();
        match chars.next() {
            Some('*') => {
                pattern = chars.as_str();
                star = Some((text, pattern));
                continue;
            },
            Some('?') => {},
            Some('~')
                if matches!(chars.clone().next(), Some('*' | '?' | '~'))
                    && chars.next() == Some(ch) => {},
            Some('~')
                if ch == '~' && !matches!(pattern.as_bytes().get(1), Some(b'*' | b'?' | b'~')) => {
            },
            Some(c) if c == ch && c != '~' => {},
            _ => {
                let Some((rest, retry)) = star else {
                    return false;
                };
                let Some(c) = rest.chars().next() else {
                    return false;
                };
                text = &rest[c.len_utf8()..];
                pattern = retry;
                star = Some((text, pattern));
                continue;
            },
        }
        text = &text[ch.len_utf8()..];
        pattern = chars.as_str();
    }
    pattern.trim_matches('*').is_empty()
}

/// Whether the filter hides each row below the header, and `None` for a row
/// that depends on one of the `uncalculated` cells. Ranking includes ties at
/// the cutoff.
pub(super) fn hidden(
    grid: &Grid,
    area: Area,
    columns: &mut [FilterColumn],
    uncalculated: &[(u16, u16)],
) -> Vec<Option<bool>> {
    let mut hidden = vec![Some(false); usize::from(area.last_row - area.first_row)];
    for c in columns {
        let column = area.first_column + c.index;
        let value = |i: usize| {
            let row = area.first_row + 1 + i as u16;
            if uncalculated.binary_search(&(row, column)).is_ok() {
                return None;
            }
            let cell = grid.record((row.into(), column.into()));
            Some(match cell.map(|cell| &cell.value) {
                Some(Value::Formula { cached_value, .. }) => cached_value.as_deref()?,
                Some(value) => value,
                None => Value::EMPTY,
            })
        };
        if let Some((top, percent, n)) = c.rank {
            let mut numbers: Vec<_> = (0..hidden.len())
                .filter_map(|i| number(value(i)?))
                .collect();
            let count = if percent {
                (numbers.len() * usize::from(n) / 100).max(1)
            } else {
                usize::from(n)
            };
            let index = if top {
                numbers.len().saturating_sub(count)
            } else {
                count.min(numbers.len()).saturating_sub(1)
            };
            let threshold = if numbers.is_empty() {
                0.0
            } else {
                *numbers.select_nth_unstable_by(index, f64::total_cmp).1
            };
            c.conditions[0] = Operand::Number {
                operator: if top { 6 } else { 3 },
                value: threshold,
            };
        }
        for (i, hide) in hidden.iter_mut().enumerate() {
            if *hide == Some(true) {
                continue;
            }
            let Some(v) = value(i) else {
                *hide = None;
                continue;
            };
            let [first, second] = &c.conditions;
            let a = compare(v, first);
            let shown = if matches!(second, Operand::None) {
                a
            } else if c.or {
                a || compare(v, second)
            } else {
                a && compare(v, second)
            };
            if !shown {
                *hide = Some(true);
            }
        }
    }
    hidden
}

#[cfg(test)]
mod tests {
    use super::super::criteria;
    use super::*;

    #[test]
    fn operators_judge_blanks_texts_numbers_errors_and_booleans() {
        let values = [
            Value::String("Red".into()),
            Value::Empty,
            Value::String(String::new()),
            Value::Int(8),
            Value::String("8".into()),
            Value::Bool(true),
            Value::Error("#N/A".into()),
        ];
        // One letter for each value that the criterion shows.
        let names = ['t', 'b', 'e', 'n', 'd', 'l', 'x'];
        for (criterion, shown) in [
            ("equals=red", "t"),
            ("notEquals=Red", "bendlx"),
            ("contains=e", "t"),
            ("doesNotContain=e", "bendlx"),
            ("beginsWith=R", "t"),
            ("endsWith=d", "t"),
            ("equals=8", "nd"),
            ("notEquals=8", "tbelx"),
            ("gte=8", "n"),
            ("lt=9", "n"),
            ("equals=true", "l"),
            ("notEquals=true", "tbendx"),
            ("equals=#N/A", "x"),
            ("notEquals=#N/A", "tbendl"),
            ("gt=Blue", "t"),
            ("lte=Red", "ted"),
            ("blanks=true", "be"),
            ("nonBlanks=true", "tndlx"),
        ] {
            let column = criteria::parse("criteria0", 0, None, criterion)
                .unwrap()
                .unwrap();
            let found: String = values
                .iter()
                .zip(names)
                .filter(|(value, _)| compare(value, &column.conditions[0]))
                .map(|(_, name)| name)
                .collect();
            assert_eq!(found, shown, "{criterion}");
        }
    }
}
