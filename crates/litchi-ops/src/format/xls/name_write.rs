//! Facade admission for BIFF8 defined names.
use super::super::spec::{NAME_TABLE, NameSetter};
use super::{
    Arg, Code, Item, Nav, NewNode, Operation, Path, Position, Predicate, Props, Result,
    SemanticLimits, Step, TargetArg, WriteCommit, Xls, admit, error, native,
};

#[derive(Default)]
struct Assignments {
    name: Option<String>,
    reference: Option<String>,
    scope: Option<String>,
}

fn assignments(props: &Props<'_>, op: Operation, limits: &SemanticLimits) -> Result<Assignments> {
    let mut result = Assignments::default();
    let mut bytes = 0usize;
    for (key, wire, arg) in admit(&NAME_TABLE, op, props)? {
        let Arg::Text(text) = arg else {
            return Err(
                error(Code::InvalidValue, "a defined-name property requires text")
                    .with_property_wire(wire),
            );
        };
        bytes = bytes.saturating_add(text.len());
        if bytes > limits.max_staged_bytes() {
            return Err(error(
                Code::LimitExceeded,
                "defined-name properties exceed the staged-byte budget",
            ));
        }
        match key {
            NameSetter::Name => result.name = Some(text),
            NameSetter::Ref => result.reference = Some(text),
            NameSetter::Scope => result.scope = Some(text),
        }
    }
    Ok(result)
}

impl Xls {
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
        let scope = assignments
            .scope
            .as_deref()
            .filter(|s| !s.eq_ignore_ascii_case("workbook"))
            .map(|s| {
                self.owner()
                    .sheet_catalog()?
                    .iter()
                    .position(|tab| litchi_xls::sheet_name::equivalent(tab.name(), s))
                    .ok_or_else(|| error(Code::InvalidValue, "the scope names a missing tab"))
            })
            .transpose()?;
        let index = super::super::node::defined_names(self)?.len();
        let (commit, ()) = publish!(self, limits, |edit| edit
            .add_defined_name(&name, &formula, scope)
            .map_err(native)?);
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
        if assignments.name.is_none() && assignments.reference.is_none() {
            return Err(error(
                Code::MissingArgument,
                "a defined-name edit requires name or ref",
            ));
        }
        let (commit, ()) = publish!(self, limits, |edit| edit
            .set_defined_name(
                name.record_index,
                assignments.name.as_deref(),
                assignments.reference.as_deref()
            )
            .map_err(native)?);
        Ok(Some(commit))
    }
}
