//! Singleton selector for the explicit metadata node and its named fields.

use litchi_core::FileFormat;
use litchi_core::selector::{
    Complex, Compound, Element, Expr, Path, Position, Predicate, Query, Scope, Step,
};

use super::{Plan, QueryArg, plan::ScopePlan, walk::PlanRef};
use crate::node::{
    Node,
    metadata::{self, MetadataNode},
};
use crate::value::{Scalar, Test};
use crate::{Code, Error, File, Result};

// A custom property can have punctuation outside the selector identifier
// grammar. Accept a quoted or escaped path just as get does.
pub(super) fn parse(text: &str) -> Result<Query<'_>> {
    match Query::parse(text) {
        Ok(query) => Ok(query),
        Err(error) => {
            if let Ok(path) = Path::parse(text)
                && let Some(Some(key)) = metadata::target(&path)
            {
                let element = Element::Named(key.to_owned().into());
                return Ok(
                    Query::new([Complex::new(Compound::new(element))]).with_scope(Scope::Path(
                        Box::new(Path::from_steps([Step::new("metadata")])),
                    )),
                );
            }
            Err(error.into())
        },
    }
}

pub(super) fn selector<'a, 'q>(
    query: &'a Query<'q>,
    format: FileFormat,
) -> Option<&'a Compound<'q>> {
    let [one] = query.alternatives() else {
        return None;
    };
    let subject = one.subject();
    let name = subject.element().name()?;
    if !one.rest().is_empty() || !subject.pseudos().is_empty() {
        return None;
    }
    if let Some(scope) = query.scope() {
        let Scope::Path(path) = scope else {
            return None;
        };
        if !path.is_root() {
            return (matches!(metadata::target(path), Some(None))
                && metadata::property_name(format, name))
            .then_some(subject);
        }
    }
    (name.eq_ignore_ascii_case("metadata") && !metadata::native(format)).then_some(subject)
}

#[derive(Debug, Clone)]
pub(crate) struct Selection<'q> {
    key: Option<String>,
    rooted: bool,
    predicates: Vec<Predicate<'q>>,
}

pub(super) fn compile<'q>(format: FileFormat, subject: &Compound<'q>, rooted: bool) -> Plan<'q> {
    let mut plan = Plan::empty(format, &[], 0);
    let key = subject
        .element()
        .name()
        .filter(|key| !key.eq_ignore_ascii_case("metadata"))
        .map(str::to_owned);
    plan.scope = ScopePlan::Metadata(Box::new(Selection {
        key,
        rooted,
        predicates: subject.predicates().to_vec(),
    }));
    plan
}

pub(super) fn prepare<'q>(format: FileFormat, arg: &QueryArg<'q>) -> Result<Option<PlanRef<'q>>> {
    let plan = if let Some(query) = arg.query() {
        let Some(subject) = selector(query, format) else {
            return Ok(None);
        };
        super::bounds::validate(query)?;
        compile(format, subject, query.scope().is_some())
    } else if let Some(plan) = arg.plan()
        && matches!(plan.scope, ScopePlan::Metadata(_))
    {
        if plan.format() != format {
            return Err(Error::new(
                Code::InvalidArgument,
                "compile the metadata query for this file's format",
            )
            .with_format(format));
        }
        plan.clone()
    } else {
        return Ok(None);
    };
    Ok(Some(PlanRef::Owned(Box::new(plan))))
}

pub(super) fn read<'f>(file: &'f File, plan: &Plan<'_>) -> Result<Option<Node<'f>>> {
    let ScopePlan::Metadata(subject) = &plan.scope else {
        return Ok(None);
    };
    let key = subject.key.as_deref();
    let found = if subject.rooted && key.is_none() {
        file.find("/metadata")?
    } else {
        MetadataNode::find(file, key)?
    };
    let Some(node) = found else {
        return Ok(None);
    };
    for predicate in &subject.predicates {
        let matches = match predicate {
            Predicate::Last => true,
            Predicate::Index(position) => *position == Position::new(0),
            Predicate::Filter(expr) => eval(expr, &node)?,
            _ => false,
        };
        if !matches {
            return Ok(None);
        }
    }
    Ok(Some(node))
}

fn eval(expr: &Expr<'_>, node: &Node<'_>) -> Result<bool> {
    match expr {
        Expr::Condition(cond) => {
            let key = cond.key().name();
            let test = Test::from_condition(cond, None)?;
            if key == "type" {
                return Ok(test.eval(Some(Scalar::Text(node.kind().as_str()))));
            }
            if let Node::Metadata(meta) = node
                && let Some((_, value)) = meta
                    .custom_properties()
                    .iter()
                    .find(|(name, _)| name.eq_ignore_ascii_case(key))
            {
                return Ok(test.eval(Some(value.as_scalar())));
            }
            let prop = node
                .view()
                .format()?
                .find(|p| p.key().eq_ignore_ascii_case(key));
            Ok(test.eval(prop.as_ref().map(|p| p.value().as_scalar())))
        },
        Expr::Not(child) => Ok(!eval(child, node)?),
        Expr::And(items) | Expr::Or(items) => {
            let and = matches!(expr, Expr::And(_));
            for item in items {
                if eval(item, node)? != and {
                    return Ok(!and);
                }
            }
            Ok(and)
        },
        _ => Err(Error::new(
            Code::InvalidSelector,
            "unsupported metadata predicate",
        )),
    }
}
