//! Apply one review action to the selected ODT declarations.
use super::super::{node::Target, revision::property};
use super::{
    Code, Coerced, Commit, LimitKind, Node, Odt, Props, Result, SemanticLimits, TargetArg, bound,
    coerce, finish, refusal, spec, staging_error,
};
use litchi_odt::tracked_changes::Review;

pub(super) fn all(target: &TargetArg<'_>) -> bool {
    target.path().is_some_and(|path|matches!(path.path().steps(),[step] if step.name().eq_ignore_ascii_case("revision") && step.predicates().is_empty()))
}

pub(super) fn set(
    file: &Odt,
    target: &TargetArg<'_>,
    nodes: &[Node<'_>],
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let mut action = None;
    for (key, value) in props.iter() {
        let name = key.as_str();
        if !name.eq_ignore_ascii_case("action") && !name.eq_ignore_ascii_case("revision.action") {
            return Err(refusal(
                Code::UnsupportedProperty,
                "set action to accept or reject on an ODT revision",
            )
            .with_property_wire(name));
        }
        if action.is_some() {
            return Err(
                refusal(Code::InvalidValue, "an ODT revision takes one action")
                    .with_property_wire(name),
            );
        }
        let review = match coerce(
            value,
            crate::value::ValueType::Token(&spec::REVIEW_ACTION),
            "action",
        )
        .map_err(|e| e.with_property_wire(name))?
        {
            Some(Coerced::Token("accept")) => Review::Accept,
            Some(Coerced::Token("reject")) => Review::Reject,
            _ => {
                return Err(refusal(
                    Code::InvalidValue,
                    "an ODT revision action must be accept or reject",
                )
                .with_property_wire(name));
            },
        };
        action = Some((name, review));
    }
    let (name, review) = action.ok_or_else(|| {
        refusal(
            Code::InvalidValue,
            "set action to accept or reject on an ODT revision",
        )
    })?;
    // Resolution has already checked the path and found the first match.
    // An unnumbered review applies to every change with those identities.
    let mut ids = Vec::new();
    if let Some(path) = target.path()
        && let [step] = path.path().steps()
        && step.predicates().iter().all(|p| p.identity().is_some())
    {
        let changes = file.revisions()?;
        if all(target)
            && let Some(warning) = file.revision_warning()
        {
            return Err(
                crate::Error::new(Code::UnsupportedProperty, warning.message().to_owned())
                    .with_format(file.format())
                    .with_property_wire(name),
            );
        }
        for change in changes {
            if step
                .predicates()
                .iter()
                .filter_map(|p| p.identity())
                .all(|(key, value)| {
                    if key.eq_ignore_ascii_case("author") {
                        change.author.as_deref() == Some(value)
                    } else if key.eq_ignore_ascii_case("type") {
                        property(change, 0).is_some_and(|v| v.eq_ignore_ascii_case(value))
                    } else {
                        change.id == value
                    }
                })
            {
                ids.push(change.id.as_str());
            }
        }
    } else {
        for node in nodes {
            let Target::Revision(change) = node.target else {
                return Err(refusal(
                    Code::InvalidSelector,
                    "review ODT revisions separately from other nodes",
                ));
            };
            ids.push(change.id.as_str());
        }
    }
    if ids.is_empty() {
        return Err(refusal(
            Code::PathNotFound,
            "no ODT revision matches this path",
        ));
    }
    bound(
        LimitKind::ExpandedTargets,
        ids.len(),
        limits.max_expanded_targets(),
    )?;
    bound(LimitKind::Operations, ids.len(), limits.max_operations())?;
    let mut edit = file.body_edit()?;
    if all(target) && review == Review::Reject {
        edit.reject_all_changes()
    } else {
        edit.review_changes(&ids, review)
    }
    .map_err(|error| match error {
        litchi_odf_common::Error::Core(litchi_core::Error::Unsupported(reason)) => {
            crate::Error::new(Code::UnsupportedProperty, reason)
                .with_format(litchi_core::FileFormat::Odt)
                .with_property_wire(name)
        },
        error => staging_error(error).with_property_wire(name),
    })?;
    finish(file, edit, ids.len(), limits)
}
