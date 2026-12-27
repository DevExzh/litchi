//! Check only the operands supplied by this edit. Retained rules may
//! contain formulas Excel no longer admits.
use crate::registry::Operation;
use crate::{Code, Error, Result};
use litchi_core::FileFormat;
use litchi_sheet::formula::rule;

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

/// True if the caller repeated a restricted operand verbatim. Preserve
/// its stored representation instead of recompiling its display text.
pub(crate) fn conditional<'a>(
    format: FileFormat,
    operation: Operation,
    wire: &str,
    name: &str,
    value: &str,
    previous: &dyn Fn() -> Option<crate::node::Value<'a>>,
) -> Result<bool> {
    let (operation, operand) = match name {
        "formula" | "value" | "value2" => (operation, value),
        "min" | "max" | "midpoint" => {
            let Some((kind, expression)) = value.trim().split_once(':') else {
                return Ok(false);
            };
            if !kind.eq_ignore_ascii_case("formula") {
                return Ok(false);
            }
            // A threshold is optional, so warning mode can use its default.
            (Operation::Set, expression)
        },
        _ => return Ok(false),
    };
    if let Err(error) = check(format, operation, wire, operand) {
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
    operation: Operation,
    props: &crate::Props<'_>,
    list: bool,
    previous: [Option<&str>; 2],
) -> Result<()> {
    for (key, value) in props.iter() {
        let Some(text) = value.as_text() else {
            continue;
        };
        let name = key.as_str();
        // An unprefixed list is literal text, including its commas.
        if name.eq_ignore_ascii_case("formula2")
            || (name.eq_ignore_ascii_case("formula1") && (!list || text.trim().starts_with('=')))
        {
            let i = usize::from(name.eq_ignore_ascii_case("formula2"));
            let formula = text.trim();
            if previous[i] != Some(formula.strip_prefix('=').unwrap_or(formula)) {
                check(format, operation, name, text)?;
            }
        }
    }
    Ok(())
}

// Excel stores a time bound as a fraction of a day. A literal clock in
// formula1 or formula2 would instead give Excel two range operators.
#[cfg(feature = "xlsx")]
pub(crate) fn time_bound(text: &mut String, key: &str) -> Result<()> {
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
        return Err(Error::new(
            Code::InvalidValue,
            "a time bound must be between 00:00:00 and 23:59:59",
        )
        .with_format(FileFormat::Xlsx)
        .with_property_wire(key));
    }
    *text = (f64::from(h * 3600 + m * 60 + s) / 86_400.0).to_string();
    Ok(())
}

pub(crate) fn check(format: FileFormat, operation: Operation, key: &str, text: &str) -> Result<()> {
    if let Some(reason) = rule::text_refusal(format, text) {
        // Adding an expression or comparison requires its operands.
        // A set can keep the previous operand when skipping the assignment.
        let code = match operation {
            Operation::Add => Code::InvalidValue,
            Operation::Set => Code::UnsupportedProperty,
        };
        return Err(Error::new(code, reason)
            .with_property_wire(key)
            .with_format(format));
    }
    Ok(())
}
