//! The optional equals sign belongs to user input, outside the expression.

use crate::{Code, Error, Result};
use litchi_core::FileFormat;

/// Leave an unmarked expression byte-for-byte intact. A second marker is
/// part of the remaining text and must fail validation.
pub(crate) fn expression(input: &str) -> &str {
    input
        .trim_start()
        .strip_prefix('=')
        .map_or(input, str::trim_start)
}

/// A percent sign at the end of a formula is an operator.
pub(crate) fn threshold(value: &str) -> Option<&str> {
    let (kind, body) = value.split_once(':')?;
    kind.eq_ignore_ascii_case("formula").then_some(body)
}

/// Normalize only the formula operand. In particular, text rules can match
/// a literal string starting with an equals sign.
pub(crate) fn conditional(
    format: FileFormat,
    wire: &str,
    name: &str,
    value: &mut String,
) -> Result<()> {
    let operand = match name {
        "formula" | "value" | "value2" => value.as_str(),
        "min" | "max" | "midpoint" => {
            let Some(body) = threshold(value.trim_start()) else {
                return Ok(());
            };
            body
        },
        _ => return Ok(()),
    };
    let body = expression(operand);
    if body.len() != operand.len() {
        if body.is_empty() || body.starts_with('=') {
            return Err(Error::new(
                Code::InvalidValue,
                "expected an expression after one leading '='",
            )
            .with_format(format)
            .with_property_wire(wire));
        }
        value.drain(value.len() - operand.len()..value.len() - body.len());
    }
    Ok(())
}

/// Excel displays the two input addresses as TABLE(row, column). This
/// expression belongs to one output range, even for a single result.
#[cfg(any(feature = "xls", feature = "xlsb"))]
pub(crate) fn table_arguments(text: &str) -> Option<&str> {
    let text = text.strip_prefix('=').unwrap_or(text).trim();
    if !text.get(..5)?.eq_ignore_ascii_case("TABLE") {
        return None;
    }
    text[5..].trim_start().strip_prefix('(')
}
