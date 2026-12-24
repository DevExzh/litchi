//! OfficeCLI criteriaN.OP entries and the compact, replayable criteriaN value.

use super::{Code, Result, error};
use crate::node::spec::PropSpec;
use crate::value::ValueType;
use litchi_xls::{
    sheet_features::edit::FilterColumn as Column, writer::AutoFilterConditionWrite as Operand,
};
use std::sync::LazyLock;

// The registry advertises the first member of the family. Only a filter
// with stored conditions needs the other BIFF8 column names.
pub(in crate::format::xls) fn table() -> &'static [PropSpec] {
    static NAMES: LazyLock<Vec<String>> =
        LazyLock::new(|| (0..256).map(|i| format!("criteria{i}")).collect());
    static TABLE: LazyLock<Vec<PropSpec>> = LazyLock::new(|| {
        let mut props = vec![super::features::AUTOFILTER_PROPS[0]];
        props.extend(NAMES.iter().map(|s| PropSpec::new(s, ValueType::Text)));
        props
    });
    &TABLE
}

static OPERATORS: [&str; 19] = [
    "",
    "lt",
    "equals",
    "lte",
    "gt",
    "notEquals",
    "gte",
    "contains",
    "doesNotContain",
    "beginsWith",
    "endsWith",
    "between",
    "notBetween",
    "top",
    "bottom",
    "topPercent",
    "bottomPercent",
    "blanks",
    "nonBlanks",
];

fn label(op: &Operand) -> Option<String> {
    let (code, value) = match op {
        Operand::None => return None,
        Operand::Number { operator, value } => (*operator, value.to_string()),
        Operand::Bool { operator, value } => (*operator, value.to_string()),
        Operand::String { operator, value } => (*operator, value.clone()),
        Operand::MatchAll { operator } => (if *operator == 5 { 18 } else { 17 }, "true".into()),
    };
    let name = OPERATORS.get(usize::from(code))?;
    (!name.is_empty()).then(|| format!("{name}={value}"))
}

pub(crate) fn render(c: &Column) -> Option<String> {
    if let Some(ft) = c.extension {
        return Some(
            match ft {
                0 => "values",
                1 => "color",
                2 => "fontColor",
                3 => "icon",
                _ => "unsupported",
            }
            .to_owned(),
        );
    }
    if let Some((top, pct, n)) = c.rank {
        if n == 0 || n > if pct { 100 } else { 500 } {
            return None;
        }
        return Some(format!(
            "{}={n}",
            OPERATORS[13 + usize::from(!top) + 2 * usize::from(pct)]
        ));
    }
    let a = label(&c.conditions[0])?;
    let Some(b) = label(&c.conditions[1]) else {
        return Some(a);
    };
    // JSON keeps delimiters in operands unambiguous.
    serde_json::to_string(&[if c.or { "or" } else { "and" }, &a, &b]).ok()
}

/// Whether the column has no condition.
pub(super) fn is_clear(c: &Column) -> bool {
    c.extension.is_none() && c.rank.is_none() && matches!(c.conditions[0], Operand::None)
}

fn bad(key: &str) -> crate::error::Error {
    error(
        Code::InvalidValue,
        "expected an XLS filter criterion such as criteria0.equals=Red",
    )
    .with_property_wire(key.to_owned())
}

fn unsupported(key: &str) -> crate::error::Error {
    super::unsupported(
        key,
        "this filter criterion cannot be stored in a classic XLS filter",
    )
}

fn operand(key: &str, op: usize, raw: &str) -> Result<Operand> {
    if op >= 17 {
        return if matches!(
            raw.trim().to_ascii_lowercase().as_str(),
            "1" | "true" | "yes" | "on"
        ) {
            Ok(Operand::MatchAll {
                operator: if op == 17 { 2 } else { 5 },
            })
        } else {
            Err(bad(key))
        };
    }
    if op == 0 || op > 10 {
        return Err(bad(key));
    }
    let operator = match op {
        7 | 9 | 10 => 2,
        8 => 5,
        _ => op as u8,
    };
    if op <= 6 {
        if let Ok(value) = raw.trim().parse::<f64>() {
            if !value.is_finite() || value.is_subnormal() {
                return Err(bad(key));
            }
            return Ok(Operand::Number {
                operator,
                value: if value == 0.0 { 0.0 } else { value },
            });
        }
        if raw.eq_ignore_ascii_case("true") || raw.eq_ignore_ascii_case("false") {
            return Ok(Operand::Bool {
                operator,
                value: raw.eq_ignore_ascii_case("true"),
            });
        }
        if raw.is_empty() && matches!(op, 2 | 5) {
            return Ok(Operand::MatchAll { operator });
        }
    }
    let value = match op {
        7 | 8 if !raw.contains('*') => format!("*{raw}*"),
        9 if !raw.ends_with('*') => format!("{raw}*"),
        10 if !raw.starts_with('*') => format!("*{raw}"),
        _ => raw.into(),
    };
    if value.is_empty() {
        return Err(bad(key));
    }
    if value.encode_utf16().count() > 255 {
        return Err(unsupported(key));
    }
    Ok(Operand::String { operator, value })
}

fn operator(key: &str, name: &str) -> Result<usize> {
    OPERATORS
        .iter()
        .position(|v| v.eq_ignore_ascii_case(name))
        .ok_or_else(|| unsupported(key))
}

/// A column without conditions stands for a filter to clear. `None` is an
/// assignment without effect.
pub(super) fn parse(key: &str, index: u16, op: Option<&str>, raw: &str) -> Result<Option<Column>> {
    let mut c = Column {
        index,
        or: false,
        rank: None,
        extension: None,
        conditions: [Operand::None, Operand::None],
    };
    if op.is_none() && matches!(raw.trim(), "" | "none") {
        return Ok(Some(c));
    }
    let pair = |text: &str| {
        let (name, value) = text.split_once('=').ok_or_else(|| bad(key))?;
        operand(key, operator(key, name)?, value)
    };
    if op.is_none() && raw.starts_with('[') {
        let value: serde_json::Value = serde_json::from_str(raw).map_err(|_| bad(key))?;
        let [join, a, b] = value.as_array().map(Vec::as_slice).unwrap_or_default() else {
            return Err(bad(key));
        };
        c.or = match join.as_str() {
            Some("or") => true,
            Some("and") => false,
            _ => return Err(bad(key)),
        };
        c.conditions = [
            pair(a.as_str().ok_or_else(|| bad(key))?)?,
            pair(b.as_str().ok_or_else(|| bad(key))?)?,
        ];
        return Ok(Some(c));
    }
    let (name, raw) = match op {
        Some(name) => (name, raw),
        None => raw.split_once('=').ok_or_else(|| bad(key))?,
    };
    let op = operator(key, name)?;
    match op {
        17 | 18
            if matches!(
                raw.trim().to_ascii_lowercase().as_str(),
                "0" | "false" | "no" | "off"
            ) =>
        {
            return Ok(None);
        },
        11 | 12 => {
            let (lo, hi) = raw.split_once(',').ok_or_else(|| bad(key))?;
            c.or = op == 12;
            c.conditions = [
                operand(key, if c.or { 1 } else { 6 }, lo.trim())?,
                operand(key, if c.or { 4 } else { 3 }, hi.trim())?,
            ];
        },
        13..=16 => {
            let n: u16 = raw.trim().parse().map_err(|_| bad(key))?;
            let pct = op >= 15;
            if n == 0 || n > if pct { 100 } else { 500 } {
                return Err(bad(key));
            }
            c.rank = Some((op % 2 == 1, pct, n));
        },
        _ => c.conditions[0] = operand(key, op, raw)?,
    }
    Ok(Some(c))
}
