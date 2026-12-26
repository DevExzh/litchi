//! Facade admission for BIFF8 defined names.
use super::super::spec::{NAME_TABLE, NameSetter};
use super::{
    Code, Item, Nav, NewNode, Operation, Path, Position, Predicate, Props, Result, SemanticLimits,
    Step, TargetArg, WriteCommit, Xls, error, native,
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

impl Xls {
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
        let index = super::super::node::defined_names(self)?.len();
        let (commit, ()) = publish!(self, limits, |edit| edit
            .add_commented_name(&name, &formula, scope, assignments.comment.as_deref())
            .map_err(|e| match e {
                litchi_xls::sheet_features::edit::Error::Records(
                    litchi_xls::Error::UnsupportedFeature(reason),
                ) => error(Code::UnsupportedProperty, reason)
                    .with_property_wire(wire_key(node.props(), "name")),
                e => native(e),
            })?);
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
        let (commit, ()) = publish!(self, limits, |edit| {
            if scope.is_some() || comment.is_some() || rename.is_some() || reference.is_some() {
                edit.update_defined_name(name.record_index, rename, reference, scope, comment)
                    .map_err(|e| {
                        if let litchi_xls::sheet_features::edit::Error::Records(
                            litchi_xls::Error::UnsupportedFeature(reason),
                        ) = e
                        {
                            let key = if rename.is_some() { "name" } else { "scope" };
                            return error(Code::UnsupportedProperty, reason)
                                .with_property_wire(wire_key(props, key));
                        }
                        let field = match &e {
                            litchi_xls::sheet_features::edit::Error::Refused(r)
                                if matches!(
                                    r.operation(),
                                    "ref" | "comment" | "scope" | "name"
                                ) =>
                            {
                                Some(r.operation())
                            },
                            _ => None,
                        };
                        let e = native(e);
                        if matches!(
                            e.code(),
                            Code::UnsupportedCapability
                                | Code::DocumentProtected
                                | Code::UnsupportedType
                        ) {
                            let key = if let Some(key) = field {
                                key
                            } else if comment.is_some() {
                                "comment"
                            } else if scope.is_some() {
                                "scope"
                            } else if reference.is_some() {
                                "ref"
                            } else {
                                "name"
                            };
                            let wire = wire_key(props, key);
                            return error(Code::UnsupportedProperty, e.message())
                                .with_property_wire(wire);
                        }
                        e
                    })?;
            }
        });
        Ok(Some(commit))
    }
}
