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

pub(crate) fn conditional(
    format: FileFormat,
    operation: Operation,
    wire: &str,
    name: &str,
    value: &str,
) -> Result<()> {
    match name {
        "formula" | "value" | "value2" => check(format, operation, wire, value),
        "min" | "max" | "midpoint" => {
            if let Some((kind, expression)) = value.trim().split_once(':')
                && kind.eq_ignore_ascii_case("formula")
            {
                // A threshold is optional. In warning mode the bar or scale
                // can still be created with the default for that endpoint.
                check(format, Operation::Set, wire, expression)?;
            }
            Ok(())
        },
        _ => Ok(()),
    }
}

#[cfg(any(feature = "xls", feature = "xlsb"))]
pub(crate) fn validation(
    format: FileFormat,
    operation: Operation,
    props: &crate::Props<'_>,
    list: bool,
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
            check(format, operation, name, text)?;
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
