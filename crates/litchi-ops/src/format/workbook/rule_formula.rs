//! Check only the operands supplied by this edit. Retained rules may
//! contain formulas Excel no longer admits.
use crate::registry::Operation;
use crate::{Code, Error, Result};
use litchi_core::FileFormat;
use litchi_sheet::formula::rule;

/// Resolve the tab name only on failure. A lazy workbook may otherwise
/// have to load its sheet catalog for each assignment.
#[derive(Clone, Copy)]
pub(crate) enum Edit<'a> {
    Add(&'a dyn Fn() -> String),
    Set(&'a dyn Fn() -> String, u32),
}

impl Edit<'_> {
    pub(crate) fn operation(self) -> Operation {
        match self {
            Self::Add(_) => Operation::Add,
            Self::Set(..) => Operation::Set,
        }
    }

    fn error(self, kind: &str, key: &str, code: Code, reason: &str) -> Error {
        let location = match self {
            Self::Add(sheet) => format!("new {kind} on {}", sheet()),
            Self::Set(sheet, i) => format!("{}/{kind}[{}]", sheet(), i + 1),
        };
        Error::new(code, format!("{location}, {key}: {reason}")).with_property_wire(key)
    }
}

pub(crate) const fn gap(element: &'static str) -> crate::node::spec::GapSpec {
    crate::node::spec::GapSpec {
        subject: crate::capabilities::Subject::OperationWire {
            verb: "add",
            element,
            context: "rule-formulas",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Use a cell reference or a defined name for the rule operand.",
        reason: "Conditional formatting and data validation reject array constants and reference operations that prevent Excel from opening the workbook.",
    }
}

/// A read projects all numeric and formula operands as text. Only formulas
/// need their original spelling preserved when that text is written back.
#[derive(Clone, Copy)]
pub(crate) enum Thresholds {
    All,
    Formulas,
}

/// True if the caller repeated a restricted operand verbatim. Preserve
/// its stored representation instead of recompiling its display text.
pub(crate) fn conditional<'a>(
    format: FileFormat,
    edit: Edit<'_>,
    wire: &str,
    name: &str,
    value: &mut String,
    external_books: Option<usize>,
    previous: &dyn Fn() -> Option<crate::node::Value<'a>>,
) -> Result<bool> {
    // Some producers leave the marker inside comparison operands. An exact
    // repeat must preserve the producer's spelling before normalization.
    if matches!(name, "formula" | "value" | "value2")
        && value.trim_start().starts_with('=')
        && previous().as_ref().and_then(|v| v.as_str()) == Some(value.as_str())
    {
        return Ok(true);
    }
    super::formula_input::conditional(format, wire, name, value)?;
    let (operation, operand) = match name {
        "formula" | "value" | "value2" => (edit.operation(), value.as_str()),
        "min" | "max" | "midpoint" => {
            let Some(expression) = super::formula_input::threshold(value.trim()) else {
                // A read exposes the operand without its kind. Reusing it
                // must keep a formula threshold, even when it looks numeric.
                return Ok(previous().as_ref().and_then(|v| v.as_str()) == Some(value.as_str()));
            };
            // A threshold is optional, so warning mode can use its default.
            (Operation::Set, expression)
        },
        _ => return Ok(false),
    };
    if let Err(error) = check(format, edit, operation, wire, operand, None, external_books) {
        if previous().as_ref().and_then(|v| v.as_str()) == Some(operand) {
            return Ok(true);
        }
        return Err(error);
    }
    Ok(false)
}

#[cfg(any(feature = "xls", feature = "xlsb"))]
pub(crate) fn validation(
    format: FileFormat,
    edit: Edit<'_>,
    props: &crate::Props<'_>,
    kind: u8,
    previous: [Option<&str>; 2],
) -> Result<()> {
    for (key, value) in props.iter() {
        let Some(text) = value.as_text() else {
            continue;
        };
        let name = key.as_str();
        // An unprefixed list is literal text, including its commas.
        if name.eq_ignore_ascii_case("formula2")
            || (name.eq_ignore_ascii_case("formula1")
                && (kind != 3 || text.trim().starts_with('=')))
        {
            let i = usize::from(name.eq_ignore_ascii_case("formula2"));
            let formula = text.trim();
            if previous[i] != Some(formula.strip_prefix('=').unwrap_or(formula)) {
                check(
                    format,
                    edit,
                    edit.operation(),
                    name,
                    text,
                    Some(kind == 5),
                    None,
                )?;
            }
        }
    }
    Ok(())
}

// Excel stores a time bound as a fraction of a day. A literal clock in
// formula1 or formula2 would instead give Excel two range operators.
#[cfg(feature = "xlsx")]
pub(crate) fn time_bound(text: &mut String, key: &str, edit: Edit<'_>) -> Result<()> {
    let mut parts = text.trim().split(':');
    let (Some(h), Some(m), Some(s), None) =
        (parts.next(), parts.next(), parts.next(), parts.next())
    else {
        return Ok(());
    };
    if ![h, m, s]
        .iter()
        .all(|part| (1..=2).contains(&part.len()) && part.bytes().all(|b| b.is_ascii_digit()))
    {
        return Ok(());
    }
    let [Ok(h), Ok(m), Ok(s)] = [h, m, s].map(str::parse::<u32>) else {
        return Ok(());
    };
    if h > 23 || m > 59 || s > 59 {
        return Err(edit
            .error(
                "dataValidation",
                key,
                Code::InvalidValue,
                "a time bound must be between 00:00:00 and 23:59:59",
            )
            .with_format(FileFormat::Xlsx)
            .with_suggestion("Use HH:MM:SS or a fraction of a day."));
    }
    *text = (f64::from(h * 3600 + m * 60 + s) / 86_400.0).to_string();
    Ok(())
}

pub(crate) fn check(
    format: FileFormat,
    edit: Edit<'_>,
    operation: Operation,
    key: &str,
    text: &str,
    validation_time: Option<bool>,
    external_books: Option<usize>,
) -> Result<()> {
    let diagnosis = rule::diagnose(format, text, external_books);
    // Two positive row numbers can also denote an ordinary whole-row area.
    let issue = if validation_time == Some(true)
        && (diagnosis.is_some() || text.matches(':').count() == 2)
        && text.contains(':')
        && text
            .trim()
            .trim_start_matches('=')
            .split(':')
            .all(|part| !part.is_empty() && part.bytes().all(|c| c.is_ascii_digit()))
    {
        let suggestion = if format == FileFormat::Xlsx {
            "Use HH:MM:SS or a fraction of a day."
        } else {
            "Use a fraction of a day, such as 0.375 for 09:00."
        };
        Some(("invalid clock notation for a time bound", suggestion))
    } else {
        diagnosis
    };
    if let Some((reason, suggestion)) = issue {
        let kind = if validation_time.is_some() {
            "dataValidation"
        } else {
            "cf"
        };
        // Adding an expression or comparison requires its operands.
        // A set can keep the previous operand when skipping the assignment.
        let code = match operation {
            Operation::Add => Code::InvalidValue,
            Operation::Set => Code::UnsupportedProperty,
        };
        return Err(edit
            .error(kind, key, code, reason)
            .with_suggestion(suggestion)
            .with_format(format));
    }
    Ok(())
}
