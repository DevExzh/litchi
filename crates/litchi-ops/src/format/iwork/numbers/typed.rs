//! Resolve cell tokens before comparing or staging typed Numbers values.

use super::{Address, Code, Package, PropValue, Props, Result, Value, refusal};
use crate::Key;

pub(super) fn prepare<'a>(
    package: &Package,
    address: Address,
    props: &'a Props<'_>,
    stored: Option<&Value<'_>>,
) -> Result<Option<Props<'a>>> {
    if !props.types_cell_value() {
        return Ok(None);
    }
    let mut types = props
        .iter()
        .filter(|(key, _)| key.eq_ignore_ascii_case("type"));
    let kind = types.next();
    let mut values = props
        .iter()
        .filter(|(key, _)| key.eq_ignore_ascii_case("value") || key.eq_ignore_ascii_case("text"));
    let value = values.next();
    if types.next().is_some()
        || values.next().is_some()
        || props
            .iter()
            .filter(|(key, _)| key.eq_ignore_ascii_case("numberFormat"))
            .nth(1)
            .is_some()
        || props.iter().any(|(key, _)| {
            key.eq_ignore_ascii_case("formula") || key.eq_ignore_ascii_case("cachedValue")
        })
    {
        return Err(
            refusal(Code::InvalidArgument, "conflicting cell assignments")
                .with_property_wire("value"),
        );
    }
    let number = |text: &str, key: &str| {
        text.parse()
            .ok()
            .filter(|&n| crate::import::number_round_trips(text, n))
            .map(PropValue::Number)
            .ok_or_else(|| {
                refusal(
                    Code::InvalidValue,
                    "Numbers requires a decimal that round-trips without rounding",
                )
                .with_property_wire(key)
                .with_suggestion("use type=string to keep the original digits as text")
            })
    };
    let next = if let Some((key, ty)) = kind {
        let invalid = || {
            refusal(
                Code::InvalidValue,
                "expected a string, number or boolean cell value",
            )
            .with_property_wire(key.as_str())
        };
        let raw = match value {
            Some((_, v)) if !v.is_null() => v.to_string(),
            None => stored
                .ok_or_else(|| {
                    refusal(Code::MissingProperty, "a cell type needs a value")
                        .with_property_wire("value")
                })?
                .to_string(),
            _ => return Err(invalid()),
        };
        match ty
            .as_text()
            .ok_or_else(invalid)?
            .to_ascii_lowercase()
            .as_str()
        {
            "string" | "str" | "text" => PropValue::from(raw),
            "number" | "num" if crate::import::number_syntax(raw.trim()) => {
                number(raw.trim(), key.as_str())?
            },
            "boolean" | "bool" => {
                PropValue::Bool(crate::value::parse_bool(&raw).map_err(|_| invalid())?)
            },
            "date" | "error" | "richtext" => {
                return Err(refusal(
                    Code::UnsupportedProperty,
                    "Numbers cell type accepts string, number or boolean",
                )
                .with_property_wire(key.as_str()));
            },
            _ => return Err(invalid()),
        }
    } else if let Some(text) = props.cell_decimal() {
        let literal = match props.get(Key::wire("numberFormat")) {
            Some(code) => code.as_text().map(str::trim) == Some("@"),
            None => stored.is_some() && text_format(package, address),
        };
        if literal {
            return Ok(None);
        }
        number(text, "value")?
    } else {
        return Ok(None);
    };
    let mut out = Props::with_capacity(props.len());
    for (key, val) in props.iter() {
        if !key.eq_ignore_ascii_case("value")
            && !key.eq_ignore_ascii_case("text")
            && !key.eq_ignore_ascii_case("type")
        {
            out.push(key.reborrow(), val.reborrow());
        }
    }
    out.push(Key::wire("value"), next);
    Ok(Some(out))
}

pub(super) fn text_format(package: &Package, address: Address) -> bool {
    matches!(
        package.table_cell_text_format(address.sheet, address.table, address.position()),
        Ok(Some(_))
    )
}

pub(super) fn set_text(
    chain: &mut super::Chain<Package>,
    address: Address,
    key: Option<&str>,
) -> Result<()> {
    use litchi_numbers::cell::data_format::text::transaction::Error;
    let error = |e| {
        let code = match e {
            Error::Refused(_) | Error::InvalidSource { .. } => Code::UnsupportedProperty,
            Error::Limit { .. } => Code::LimitExceeded,
            _ => Code::InternalError,
        };
        refusal(code, "cannot edit the Text format of this Numbers cell")
            .with_property_wire(key.unwrap_or("numberFormat"))
    };
    let edit = chain
        .package
        .edit_table_cell_text_format(address.sheet, address.table, address.position())
        .map_err(error)?;
    let edit = if key.is_some() {
        edit.set(litchi_numbers::cell::data_format::Text)
    } else {
        edit.clear()
    };
    let commit = edit.commit().map_err(error)?;
    let patch = commit.patch().clone();
    super::push(
        chain,
        commit.into_package(),
        super::Patch::TextFormat(patch),
    );
    Ok(())
}
