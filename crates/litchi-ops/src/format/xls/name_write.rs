//! Facade admission for BIFF8 defined names.
use super::super::spec::{NAME_TABLE, NameSetter};
use super::{
    Code, Error, Item, Nav, NewNode, Operation, Path, Position, Predicate, Props, Result,
    SemanticLimits, Step, TargetArg, WriteCommit, Xls, error, native,
};

#[derive(Default)]
struct Assignments {
    name: Option<String>,
    reference: Option<String>,
    scope: Option<String>,
    comment: Option<String>,
}

fn assignments(props: &Props<'_>, op: Operation, limits: &SemanticLimits) -> Result<Assignments> {
    let mut result = Assignments::default();
    let mut bytes = 0usize;
    for (input, value) in props.iter() {
        let wire = input.as_str();
        let (_, entry) = NAME_TABLE
            .resolve(wire)
            .map_err(|e| e.with_property_wire(wire))?;
        let (key, text) = entry
            .prepare(op, value, |key, v| {
                Ok((key, v.map_or_else(String::new, |v| v.to_string())))
            })
            .map_err(|e| e.with_property_wire(wire))?;
        bytes = bytes.saturating_add(text.len());
        if bytes > limits.max_staged_bytes() {
            return Err(error(
                Code::LimitExceeded,
                "defined-name properties exceed the staged-byte budget",
            ));
        }
        let slot = match key {
            NameSetter::Name => &mut result.name,
            NameSetter::Ref => &mut result.reference,
            NameSetter::Scope => &mut result.scope,
            NameSetter::Comment => {
                if text.encode_utf16().count() > 255 || text.contains('\0') {
                    return Err(error(Code::InvalidValue, "invalid defined-name comment")
                        .with_property_wire(wire));
                }
                &mut result.comment
            },
        };
        if slot.replace(text).is_some() {
            return Err(error(
                Code::InvalidArgument,
                "a property was assigned more than once",
            )
            .with_property_wire(wire));
        }
    }
    Ok(result)
}

fn wire_key<'a>(props: &'a Props<'_>, key: &'static str) -> &'a str {
    props
        .iter()
        .find(|(k, _)| k.eq_ignore_ascii_case(key))
        .map_or(key, |(k, _)| k.as_str())
}

/// Name the property that a refused edit depends on: `binding` when a link
/// would select another name, `other` when the refusal does not say. Without
/// `other`, only a changed binding is assigned to a property.
#[inline(never)]
fn name_error(
    e: litchi_xls::sheet_features::edit::Error,
    props: &Props<'_>,
    binding: &'static str,
    other: Option<&'static str>,
) -> Error {
    use litchi_xls::sheet_features::edit::Error as Leaf;
    let field = match e {
        Leaf::Records(litchi_xls::Error::UnsupportedFeature(reason)) => {
            return error(Code::UnsupportedProperty, reason)
                .with_property_wire(wire_key(props, binding));
        },
        Leaf::Refused(ref r) => ["ref", "comment", "scope", "name"]
            .into_iter()
            .find(|key| *key == r.operation()),
        _ => None,
    };
    let e = native(e);
    if let Some(other) = other
        && matches!(
            e.code(),
            Code::UnsupportedCapability | Code::DocumentProtected | Code::UnsupportedType
        )
    {
        return error(Code::UnsupportedProperty, e.message())
            .with_property_wire(wire_key(props, field.unwrap_or(other)));
    }
    e
}

impl Xls {
    fn check_table_name(&self, props: &Props<'_>, name: &str) -> Result<()> {
        use litchi_core::sheet::WorkbookTrait as _;
        let book = self.owner().reader_ref()?;
        for i in 0..book.worksheet_count() {
            if book
                .xls_worksheet(i)?
                .list_objects()
                .iter()
                .any(|t| litchi_xls::sheet_name::equivalent(name, t.name()))
            {
                return Err(
                    error(Code::UnsupportedProperty, "a table already has this name")
                        .with_property_wire(wire_key(props, "name")),
                );
            }
        }
        Ok(())
    }

    fn name_scope(&self, props: &Props<'_>, scope: Option<&str>) -> Result<Option<usize>> {
        let Some(text) = scope else { return Ok(None) };
        // The lowercase token always selects the workbook. A quoted name
        // explicitly selects the tab, even if its spelling is identical.
        if text == "workbook" {
            return Ok(None);
        }
        let quoted = text.strip_prefix('\'').and_then(|t| t.strip_suffix('\''));
        let tabs = self.owner().sheet_catalog()?;
        if quoted.is_none() && text.eq_ignore_ascii_case("workbook") {
            return Ok(tabs.iter().position(|t| t.name() == text));
        }
        let unescaped = quoted.map(|t| t.replace("''", "'"));
        let tab = unescaped.as_deref().unwrap_or(text);
        tabs.iter()
            .position(|t| litchi_xls::sheet_name::equivalent(t.name(), tab))
            .map(Some)
            .ok_or_else(|| {
                error(Code::InvalidValue, "invalid defined-name scope")
                    .with_property_wire(wire_key(props, "scope"))
            })
    }

    pub(in super::super) fn remove_name(
        &self,
        index: usize,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        let slot = super::super::node::defined_names(self)?[index].record_index;
        let (commit, ()) = publish!(self, limits, |edit| edit
            .remove_defined_name(slot)
            .map_err(native)?);
        Ok(commit)
    }

    pub(in super::super) fn add_name(
        &self,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(WriteCommit, Path<'static>)> {
        let assignments = assignments(node.props(), Operation::Add, limits)?;
        let name = assignments
            .name
            .ok_or_else(|| error(Code::MissingArgument, "a defined name needs a name"))?;
        let formula = assignments
            .reference
            .ok_or_else(|| error(Code::MissingArgument, "a defined name needs a ref"))?;
        let scope = self.name_scope(node.props(), assignments.scope.as_deref())?;
        self.check_table_name(node.props(), &name)?;
        let names = super::super::node::defined_names(self)?;
        // A formula can use a name before it is defined. Give the empty label
        // it created this definition, so that the formula finds it.
        let label = names.iter().position(|n| {
            scope.is_none()
                && n.formula.is_none()
                && n.can_recreate(&[])
                && litchi_xls::sheet_name::equivalent(&n.name, &name)
        });
        let index = label.unwrap_or(names.len());
        let comment = assignments.comment.as_deref();
        let (commit, ()) = publish!(self, limits, |edit| match label {
            Some(i) => edit.update_defined_name(
                names[i].record_index,
                Some(&name),
                Some(&formula),
                None,
                comment,
            ),
            None => edit.add_commented_name(&name, &formula, scope, comment),
        }
        .map_err(|e| name_error(e, node.props(), "name", None))?);
        Ok((
            commit,
            Path::from_steps(
                [Step::new("namedrange").with(Predicate::Index(Position::new(index)))],
            ),
        ))
    }

    pub(in super::super) fn try_set_name(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<WriteCommit>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        if !path.path().steps().last().is_some_and(|step| {
            step.name().eq_ignore_ascii_case("namedrange")
                || step.name().eq_ignore_ascii_case("definedname")
        }) {
            return Ok(None);
        }
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        let Item::NamedRange(index) = node.item() else {
            return Ok(None);
        };
        let name = &super::super::node::defined_names(self)?[*index];
        let assignments = assignments(props, Operation::Set, limits)?;
        use litchi_xls::NameScope;
        let scope = self.name_scope(props, assignments.scope.as_deref())?;
        let scope = assignments
            .scope
            .map(|_| scope.map_or(NameScope::Workbook, NameScope::Worksheet));
        let scope = scope.filter(|v| *v != name.scope);
        let comment = assignments
            .comment
            .as_deref()
            .filter(|text| *text != name.comment.as_deref().unwrap_or_default());
        let reference = assignments.reference.as_deref().filter(|text| {
            name.formula
                .as_deref()
                .map(|s| s.strip_prefix('=').unwrap_or(s))
                != Some(text.strip_prefix('=').unwrap_or(text))
        });
        let rename = assignments
            .name
            .as_deref()
            .filter(|text| *text != name.name);
        if let Some(label) = rename {
            self.check_table_name(props, label)?;
        }
        let (commit, ()) = publish!(self, limits, |edit| {
            if scope.is_some() || comment.is_some() || rename.is_some() || reference.is_some() {
                edit.update_defined_name(name.record_index, rename, reference, scope, comment)
                    .map_err(|e| {
                        let binding = if rename.is_some() { "name" } else { "scope" };
                        let other = if comment.is_some() {
                            "comment"
                        } else if scope.is_some() {
                            "scope"
                        } else if reference.is_some() {
                            "ref"
                        } else {
                            "name"
                        };
                        name_error(e, props, binding, Some(other))
                    })?;
            }
        });
        Ok(Some(commit))
    }
}
