//! A value and its formula form one cell assignment, regardless of key order.
use super::{Code, LeafNode, Props, Result, Staged, ValueType, coerce_text, refusal};
use litchi_odt::body::CellValue;

pub(super) fn collect(cell: LeafNode<'_>, props: &Props<'_>, staged: &mut Staged) -> Result<()> {
    let mut value = None;
    let mut formula = None;
    let mut text = false;
    let mut wire = "value";
    for (key, v) in props.iter() {
        let name = key.as_str();
        let invalid = || {
            refusal(Code::InvalidValue, "use a number, YYYY-MM-DD, HH:MM:SS, percentage or currency amount for a Writer value").with_property_wire(name)
        };
        let repeated = if name.eq_ignore_ascii_case("value") {
            wire = name;
            let parsed = v
                .with_coerced(ValueType::Scalar, |s| {
                    Ok(match s {
                        Some(super::Scalar::Int(n)) if n.unsigned_abs() <= 1 << 53 => {
                            CellValue::parse(&n.to_string())
                        },
                        Some(super::Scalar::Number(n)) => CellValue::parse(&n.to_string()),
                        Some(super::Scalar::Text(s)) => CellValue::parse(s),
                        _ => None,
                    })
                })
                .map_err(|_| invalid())?
                .ok_or_else(invalid)?;
            if staged.text.is_some() {
                cell.check_value_target().map_err(|err| {
                    super::core_error(err)
                        .caused_by_argument(Code::UnsupportedProperty)
                        .with_property_wire(name)
                })?;
            }
            value.replace(parsed).is_some()
        } else if name.eq_ignore_ascii_case("formula") {
            let expr = coerce_text(v, "formula")?.ok_or_else(|| super::wrong("formula"))?;
            if !CellValue::valid_formula(&expr) {
                return Err(refusal(
                    Code::InvalidValue,
                    "expected a nonempty Writer expression of up to 8192 bytes",
                )
                .with_property_wire(name));
            }
            if !cell.accepts_writer_formula() {
                return Err(refusal(
                    Code::UnsupportedProperty,
                    "the cell uses the Writer formula prefix for another namespace",
                )
                .with_property_wire(name));
            }
            formula.replace((name, expr)).is_some()
        } else if name.eq_ignore_ascii_case("text") {
            std::mem::replace(&mut text, true)
        } else {
            continue;
        };
        if repeated || text && (value.is_some() || formula.is_some()) {
            return Err(refusal(
                Code::InvalidValue,
                "choose one cell value or plain text and supply each key once",
            )
            .with_property_wire(name));
        }
    }
    if value.is_none() && formula.is_none() {
        staged.reads_paragraph = text;
        if text
            && cell.has_cell_value()
            && cell.text().map_err(super::core_error)?.as_ref()
                == staged.text.as_deref().unwrap_or_default()
        {
            staged.text = None;
        }
        return Ok(());
    }
    staged.reads_paragraph = true;
    let same_formula = formula.as_ref().is_none_or(|(_, s)| {
        cell.cell_formula().as_deref() == Some(s.strip_prefix('=').unwrap_or(s).trim())
    });
    let Some(mut value) = value else {
        let wire = formula.as_ref().map_or("formula", |f| f.0);
        if same_formula {
            return Ok(());
        }
        return Err(refusal(
            Code::UnsupportedProperty,
            "supply the formula's cached result as value in the same command",
        )
        .with_property_wire(wire));
    };
    if let Some((name, expression)) = formula {
        value = value.with_formula(&expression).ok_or_else(|| {
            refusal(
                Code::InvalidValue,
                "expected a Writer formula of up to 8192 bytes",
            )
            .with_property_wire(name)
        })?;
    }
    if same_formula && value.matches(cell).map_err(super::core_error)? {
        return Ok(());
    }
    staged.wire_name = Some(wire.into());
    staged.value = Some(Box::new(value));
    Ok(())
}
