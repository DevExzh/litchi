//! Resolve ordinals and author/type filters against one immutable snapshot.
use super::super::{node::Item, revision};
use super::{
    Code, Commit, Error, LimitKind, PathArg, Props, Result, Rtf, SemanticLimits,
    appearance::unsupported, bound, native_edit, publish_format,
};
use crate::value::{Scalar, Test, ValueType};
use litchi_rtf::edit::ReviewAction;

pub(super) fn set(
    file: &Rtf,
    path: &PathArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let mut action = None;
    for (key, value) in props.iter() {
        let name = key.as_str();
        if !name.eq_ignore_ascii_case("action") && !name.eq_ignore_ascii_case("revision.action") {
            return Err(unsupported(
                name,
                "set the RTF revision action to accept or reject",
            ));
        }
        let value = value.as_text().unwrap_or_default();
        let choice = if value.eq_ignore_ascii_case("accept") {
            ReviewAction::Accept
        } else if value.eq_ignore_ascii_case("reject") {
            ReviewAction::Reject
        } else {
            return Err(
                Error::new(Code::InvalidValue, "a revision action is accept or reject")
                    .with_property_wire(name),
            );
        };
        if action.replace((name, choice)).is_some() {
            return Err(
                Error::new(Code::InvalidValue, "supply only one revision action")
                    .with_property_wire(name),
            );
        }
    }
    let (name, action) =
        action.ok_or_else(|| Error::new(Code::InvalidValue, "supply a revision action"))?;
    let mut selected = Vec::new();
    let predicates = path.path().steps()[0].predicates();
    if !path.raw
        && predicates.iter().all(|p| {
            p.identity().is_some_and(|(k, _)| {
                k.eq_ignore_ascii_case("author") || k.eq_ignore_ascii_case("type")
            })
        })
    {
        let package = file.package();
        let changes = package.tracked_changes()?;
        selected.extend(0..changes.len());
        for (key, value) in predicates.iter().filter_map(|p| p.identity()) {
            let test = Test::with_text(crate::path::CompareOp::Eq, value, Some(ValueType::Text));
            selected.retain(|&i| {
                let change = &changes[i];
                if key.eq_ignore_ascii_case("author") {
                    test.eval(revision::author(package, change).map(Scalar::Text))
                } else {
                    revision::matches(package, change, key, value)
                }
            });
        }
    } else if let Item::Revision(i, _) = super::resolve_exact(file, path)?.item {
        selected.push(i);
    }
    if selected.is_empty() {
        return Err(Error::new(
            Code::PathNotFound,
            "no RTF revision matches this path",
        ));
    }
    bound(
        LimitKind::ExpandedTargets,
        selected.len(),
        limits.max_expanded_targets(),
    )?;
    let native = native_edit(file, limits)?
        .review_changes(&selected, action)
        .map_err(|e| match e {
            litchi_rtf::edit::Error::Refused(r) => unsupported(name, r.reason()),
            other => Error::from(other).with_property_wire(name),
        })?;
    publish_format(file, native, limits)
}
