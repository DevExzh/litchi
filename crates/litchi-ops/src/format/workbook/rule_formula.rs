//! Check only the operands supplied by this edit. Retained rules may
//! contain formulas Excel no longer admits.
use crate::registry::Operation;
use crate::{Code, Error, Props, Result};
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

pub(crate) fn validation(
    format: FileFormat,
    operation: Operation,
    props: &Props<'_>,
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

fn check(format: FileFormat, operation: Operation, key: &str, text: &str) -> Result<()> {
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
