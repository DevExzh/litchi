//! A value and its formula form one cell assignment, regardless of key order.
use super::{Code, LeafNode, Props, Result, Staged, ValueType, coerce_text, refusal};
use litchi_odt::body::CellValue;

pub(super) struct Assignment {
    pub(super) result: CellValue,
    pub(super) formula: Option<Box<str>>,
}

pub(super) fn collect(cell: LeafNode<'_>, props: &Props<'_>, staged: &mut Staged) -> Result<()> {
    let mut kind = None;
    for (k, v) in props.iter().filter(|(k, _)| k.eq_ignore_ascii_case("type")) {
        let name = k.as_str();
        if kind.is_some() {
            return Err(
                refusal(Code::InvalidValue, "repeated Writer cell type").with_property_wire(name)
            );
        }
        let ty = v
            .as_text()
            .ok_or_else(|| super::wrong("type").with_property_wire(name))?;
        if ![
            "string",
            "number",
            "float",
            "date",
            "time",
            "percentage",
            "currency",
        ]
        .iter()
        .any(|s| s.eq_ignore_ascii_case(ty))
        {
            let code = if ["boolean", "bool", "error", "richtext"]
                .iter()
                .any(|s| s.eq_ignore_ascii_case(ty))
            {
                Code::UnsupportedProperty
            } else {
                Code::InvalidValue
            };
            return Err(refusal(
                code,
                "expected a Writer string, number, date, time, percentage or currency",
            )
            .with_property_wire(name));
        }
        kind = Some((name, ty));
    }
    let mut value = None;
    let mut label = None;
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
            if kind.is_some_and(|(_, ty)| ty.eq_ignore_ascii_case("string"))
                || !props.types_cell_value() && v.as_text().is_some()
            {
                label
                    .replace(coerce_text(v, "value")?.ok_or_else(invalid)?)
                    .is_some()
            } else {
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
                if let Some((k, ty)) = kind
                    && !parsed.value_type().eq_ignore_ascii_case(ty)
                    && !(ty.eq_ignore_ascii_case("number") && parsed.value_type() == "float")
                {
                    return Err(refusal(
                        Code::InvalidValue,
                        "the supplied value does not match its Writer type",
                    )
                    .with_property_wire(k));
                }
                value.replace(parsed).is_some()
            }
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
            // After a deletion or rename a reference may no longer resolve.
            // Allow an exact repeat, never a new result for a broken link.
            let normalized = cell.writer_formula(&expr).or_else(|| {
                (!props.iter().any(|(k, _)| k.eq_ignore_ascii_case("value"))
                    && cell.cell_formula().as_deref() == Some(expr.as_str()))
                    .then_some(expr)
            }).ok_or_else(|| {
                refusal(
                    Code::UnsupportedProperty,
                    "use arithmetic on existing Writer cells such as <A1>+<B1> or SUM <A1:B1> without referring to the result cell",
                ).with_property_wire(name)
            })?;
            formula.replace((name, normalized)).is_some()
        } else if name.eq_ignore_ascii_case("text") {
            std::mem::replace(&mut text, true)
        } else {
            continue;
        };
        if repeated
            || label.is_some() && value.is_some()
            || text && (label.is_some() || value.is_some() || formula.is_some())
        {
            return Err(refusal(
                Code::InvalidValue,
                "choose one cell value or plain text and supply each key once",
            )
            .with_property_wire(name));
        }
    }
    if let Some((k, ty)) = kind
        && label.is_none()
        && value.is_none()
    {
        if !ty.eq_ignore_ascii_case("string") {
            return Err(refusal(
                Code::UnsupportedProperty,
                "supply a value with this Writer cell type",
            )
            .with_property_wire(k));
        }
        if !text {
            label = Some(cell.text().map_err(super::core_error)?.into_owned());
        }
    }
    if let Some(label) = label {
        if let Some((name, _)) = formula {
            return Err(refusal(
                Code::UnsupportedProperty,
                "Writer formulas need a numeric, currency, percentage, date or time result",
            )
            .with_property_wire(name));
        }
        staged.text = Some(label);
        staged.wire_name = Some(wire.into());
    }
    staged.reads_paragraph = staged.text.is_some() || value.is_some() || formula.is_some();
    if value.is_none() && formula.is_none() {
        return Ok(());
    }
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
    let spelling = formula.as_ref().map(|(k, _)| Box::<str>::from(*k));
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
    staged.value = Some(Box::new(Assignment {
        result: value,
        formula: spelling,
    }));
    Ok(())
}
