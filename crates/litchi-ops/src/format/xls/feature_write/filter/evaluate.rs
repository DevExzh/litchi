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
    let blank = matches!(value, Value::Empty) || value.as_str() == Some("");
    let (op, cmp) = match condition {
        Operand::None => return false,
        Operand::MatchAll { operator } => return blank == (*operator == 2),
        Operand::Number { operator, value: n } => {
            (*operator, number(value).and_then(|a| a.partial_cmp(n)))
        },
        Operand::Bool { operator, value: b } => (
            *operator,
            if let Value::Bool(a) = value {
                Some(a.cmp(b))
            } else {
                None
            },
        ),
        Operand::String { operator, value: s } => {
            let Some(text) = value.as_str().filter(|_| !blank) else {
                return *operator == 5 && !blank;
            };
            let text = text.to_lowercase();
            let pattern = s.to_lowercase();
            if matches!(operator, 2 | 5) {
                return wildcard(&text, &pattern) == (*operator == 2);
            }
            (*operator, Some(text.cmp(&pattern)))
        },
    };
    match op {
        1 => cmp == Some(Less),
        2 => cmp == Some(Equal),
        3 => matches!(cmp, Some(Less | Equal)),
        4 => cmp == Some(Greater),
        5 => !blank && cmp != Some(Equal),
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

/// The header is always visible. Ranking includes ties at the cutoff.
pub(super) fn hidden(grid: &Grid, area: Area, columns: &mut [FilterColumn]) -> Vec<bool> {
    let mut hidden = vec![false; usize::from(area.last_row - area.first_row)];
    for c in columns {
        let value = |i: usize| {
            let at = (
                u32::from(area.first_row) + 1 + i as u32,
                u32::from(area.first_column + c.index),
            );
            match grid.record(at).map(|cell| &cell.value) {
                Some(Value::Formula { cached_value, .. }) => {
                    cached_value.as_deref().unwrap_or(&Value::EMPTY)
                },
                Some(value) => value,
                None => &Value::EMPTY,
            }
        };
        if let Some((top, percent, n)) = c.rank {
            let mut numbers: Vec<_> = (0..hidden.len()).filter_map(|i| number(value(i))).collect();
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
            if *hide {
                continue;
            }
            let v = value(i);
            let [first, second] = &c.conditions;
            let a = compare(v, first);
            *hide = !if matches!(second, Operand::None) {
                a
            } else if c.or {
                a || compare(v, second)
            } else {
                a && compare(v, second)
            };
        }
    }
    hidden
}
