//! Worksheet and workbook names share the same catalog. A formula has
//! a base cell even when its name is visible throughout the workbook.
use super::super::spec::{NAME_WRITE_TABLE, NameSetter};
use super::{Code, Ods, Operation, Props, Result, Scalar, formula, leaf, range_address, refusal};
use litchi_ods::model::names::{Definition, Expression, Range, Scope};

pub(super) enum Change {
    Add(Definition),
    Replace(usize, Definition),
    Remove(usize),
}

impl Change {
    // Use one instantiation of the package transaction for all three verbs.
    #[inline(never)]
    pub(super) fn stage(
        self,
        edit: &mut super::Edit,
    ) -> std::result::Result<(), litchi_odf_common::Error> {
        use litchi_core::Position;
        edit.definitions(|names| match self {
            Self::Add(name) => names.add(name),
            Self::Replace(index, name) => names.replace(Position::new(index), name).map(|_| ()),
            Self::Remove(index) => names.remove(Position::new(index)).map(|_| ()),
        })
    }
}

#[cold]
pub(super) fn definition(
    file: &Ods,
    current: Option<&Definition>,
    props: &Props<'_>,
) -> Result<Definition> {
    let mut name = current.map(Definition::name).map(str::to_owned);
    let mut scope = current.map_or(Scope::Global, |d| d.scope().clone());
    let mut reference = None;
    let mut base = current.and_then(|d| match d {
        Definition::Range(r) => r.base_cell_address.clone(),
        Definition::Expression(e) => e.base_cell_address.clone(),
    });
    let mut keys = [None; 4];
    let op = if current.is_some() {
        Operation::Set
    } else {
        Operation::Add
    };
    for (key, value) in props.iter() {
        let key = key.as_str();
        let (slot, entry) = NAME_WRITE_TABLE
            .resolve(key)
            .map_err(|e| e.with_property_wire(key))?;
        if keys[slot].replace(key).is_some() {
            return Err(
                refusal(Code::InvalidArgument, "duplicate ODS named range property")
                    .with_property_wire(key),
            );
        }
        entry
            .prepare(op, value, |setter, value| {
                let Some(Scalar::Text(text)) = value else {
                    return Err(refusal(
                        Code::InvalidValue,
                        "a named-range property requires text",
                    ));
                };
                match setter {
                    NameSetter::Name => name = Some(text.to_owned()),
                    NameSetter::Scope => {
                        scope = if text.eq_ignore_ascii_case("workbook") {
                            Scope::Global
                        } else {
                            let text = if text.eq_ignore_ascii_case("'workbook'") {
                                &text[1..text.len() - 1]
                            } else {
                                text
                            };
                            let target = file
                                .worksheets()?
                                .iter()
                                .find(|s| {
                                    crate::path::vocabulary::Case::Caseless.matches(&s.name, text)
                                })
                                .ok_or_else(|| {
                                    refusal(
                                        Code::UnsupportedProperty,
                                        "use an existing ODS sheet name or workbook for scope",
                                    )
                                })?;
                            Scope::sheet(target.name.as_str())
                        }
                    },
                    NameSetter::Ref => reference = Some(text.to_owned()),
                    NameSetter::Base => base = Some(base_cell(file, text)?),
                }
                Ok(())
            })
            .map_err(|e| e.with_property_wire(key))?;
    }
    let missing = || {
        refusal(
            Code::MissingProperty,
            "an ODS named range needs name and ref",
        )
    };
    let name = name.ok_or_else(missing)?;
    let same = |a: &str, b: &str| crate::path::vocabulary::Case::Caseless.matches(a, b);
    if file
        .definitions()?
        .iter()
        .any(|other| Some(other) != current && other.scope() == &scope && same(other.name(), &name))
    {
        return Err(refusal(
            Code::DuplicateName,
            "this name is already used in that scope",
        )
        .with_property_wire(keys[0].or(keys[2]).unwrap_or("name")));
    }
    let old = current.map(super::super::node::definition_reference);
    let text = reference.as_deref().or(old).ok_or_else(missing)?;
    let address = if old == Some(text) {
        text.to_owned()
    } else {
        range_address(text)
    };
    let invalid = |e| leaf(e, Code::InvalidValue).with_property_wire(keys[1].unwrap_or("ref"));
    let explicit = text.starts_with('=') || text.contains(":=");
    if !explicit && !matches!(current, Some(Definition::Expression(_))) {
        match Range::new(&name, address, scope.clone()) {
            Ok(mut range) => {
                if let Some(Definition::Range(held)) = current {
                    range.usable_as.clone_from(&held.usable_as);
                }
                range.base_cell_address = base;
                return Ok(Definition::Range(range));
            },
            Err(e)
                if current.is_some()
                    || !text.contains(['+', '-', '*', '/', '(', '['])
                        && text.parse::<f64>().is_err() =>
            {
                return Err(invalid(e));
            },
            _ => {},
        }
    }
    if let Some(Definition::Range(range)) = current
        && !range.usable_as.is_empty()
    {
        return Err(refusal(
            Code::UnsupportedProperty,
            "remove the named range's print or filter role before converting it to an expression",
        )
        .with_property_wire(keys[1].unwrap_or("ref")));
    }
    let mut expression = if let Some(Definition::Expression(held)) = current
        && old == Some(text)
    {
        let mut expr = held.clone();
        expr.name = name;
        expr.scope = scope;
        expr
    } else {
        let token = formula::token(text, &|word| formula::owner(file, None, word))?;
        if !litchi_ods::codec::formula::pieces::complete(&token) {
            return Err(refusal(
                Code::InvalidValue,
                "incomplete ODS expression. Close each quote and bracket and finish the operation",
            )
            .with_property_wire(keys[1].unwrap_or("ref")));
        }
        Expression::new(name, token, scope).map_err(invalid)?
    };
    if current.is_none() && base.is_none() {
        let sheet = match expression.scope.sheet_name() {
            Some(sheet) => sheet,
            None => {
                &file
                    .worksheets()?
                    .first()
                    .ok_or_else(super::super::node::missing_sheet)?
                    .name
            },
        };
        base = Some(litchi_sheet::formula::open::sheet_name(sheet) + ".$A$1");
    }
    expression.base_cell_address = base;
    Ok(Definition::Expression(expression))
}

fn base_cell(file: &Ods, text: &str) -> Result<String> {
    let address = range_address(text);
    let Some((Some(owner), (r, c, y, x))) =
        litchi_ods::advanced::sheet_features::parse_address(&address)
    else {
        return Err(refusal(
            Code::InvalidValue,
            "baseCell expects a cell address with a sheet name",
        ));
    };
    if (r, c) != (y, x) {
        return Err(refusal(Code::InvalidValue, "baseCell expects one cell"));
    }
    if !file
        .worksheets()?
        .iter()
        .any(|s| crate::path::vocabulary::Case::Caseless.matches(&s.name, &owner))
    {
        return Err(refusal(
            Code::UnsupportedProperty,
            "choose an existing sheet for baseCell",
        ));
    }
    Ok(address)
}

pub(super) fn change_error(
    error: litchi_odf_common::Error,
    props: &Props<'_>,
    field: &str,
) -> crate::Error {
    if let litchi_odf_common::Error::Core(litchi_core::Error::Unsupported(_)) = &error {
        let key = props
            .iter()
            .find(|(key, _)| key.eq_ignore_ascii_case(field))
            .map_or(field, |(key, _)| key.as_str());
        return super::odf_leaf(error, Code::UnsupportedProperty).with_property_wire(key);
    }
    super::odf_leaf(error, Code::InvalidValue)
}
