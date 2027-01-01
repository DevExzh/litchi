//! Resolve ordinals and author/type filters against one immutable snapshot.
use super::super::{node::Item, revision};
use super::{
    Code, Commit, Error, LimitKind, PathArg, Props, Result, Rtf, SemanticLimits,
    appearance::unsupported, bound, native_edit, publish_format,
};
use crate::value::{Scalar, Test, ValueType};
use litchi_rtf::{
    edit::{Error as EditError, ReviewAction},
    review::RevisionKind,
};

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
    let bulk = !path.raw
        && predicates.iter().all(|p| {
            p.identity().is_some_and(|(k, _)| {
                k.eq_ignore_ascii_case("author") || k.eq_ignore_ascii_case("type")
            })
        });
    let package = file.package();
    let chosen = |kind: RevisionKind, author: Option<i32>| {
        predicates
            .iter()
            .filter_map(|p| p.identity())
            .all(|(key, value)| {
                if key.eq_ignore_ascii_case("author") {
                    Test::with_text(crate::path::CompareOp::Eq, value, Some(ValueType::Text))
                        .eval(revision::author(package, author).map(Scalar::Text))
                } else {
                    revision::kind(kind).eq_ignore_ascii_case(value)
                }
            })
    };
    if bulk {
        let changes = package.tracked_changes()?.iter().enumerate();
        selected.extend(
            changes
                .filter(|(_, change)| chosen(change.kind, change.author))
                .map(|(i, _)| i),
        );
        // Review what is possible and warn about the rest. If nothing is,
        // the refusal names the first obstacle.
        let changes = package.tracked_changes()?;
        let stays = |i: &usize| changes.get(*i).is_some_and(|c| c.needs_word(action));
        if !selected.iter().all(stays) {
            selected.retain(|i| !stays(i));
        }
    } else if let Item::Revision(i, _) = super::resolve_exact(file, path)?.item {
        selected.push(i);
    }
    let remaining = |package: &litchi_rtf::Package| -> Result<Option<Error>> {
        let mut rest = package.unlisted_changes()?;
        rest.retain(|change| chosen(change.kind, change.author));
        Ok(revision::remaining(&rest))
    };
    if selected.is_empty() {
        let error = Error::new(Code::PathNotFound, "no RTF revision matches this path");
        let rest = if bulk { remaining(package)? } else { None };
        return Err(match rest {
            Some(rest) => error.with_suggestion(rest.message().to_owned()),
            None => error,
        });
    }
    bound(
        LimitKind::ExpandedTargets,
        selected.len(),
        limits.max_expanded_targets(),
    )?;
    let native = native_edit(file, limits)?
        .review_changes(&selected, action)
        .map_err(|e| match e {
            EditError::Update { index, source } => match *source {
                EditError::Refused(r) => {
                    let Some(change) = package
                        .tracked_changes()
                        .ok()
                        .and_then(|changes| changes.get(index))
                    else {
                        return unsupported(name, r.reason());
                    };
                    let kind = revision::kind(change.kind);
                    let author =
                        revision::author(package, change.author).unwrap_or("unknown author");
                    Error::new(
                        Code::UnsupportedProperty,
                        format!(
                            "/revision[{}] ({kind}, {author}) — {}",
                            index + 1,
                            r.reason()
                        ),
                    )
                    .with_property_wire(name)
                    .with_format(litchi_core::FileFormat::Rtf)
                },
                other => Error::from(other).with_property_wire(name),
            },
            EditError::Refused(r) => unsupported(name, r.reason()),
            other => Error::from(other).with_property_wire(name),
        })?;
    let mut commit = publish_format(file, native, limits)?;
    if bulk && let Some(warning) = remaining(commit.after.package())? {
        std::sync::Arc::make_mut(&mut commit.after.0).edit_warning =
            Some(std::sync::Arc::new(warning.with_property_wire(name)));
    }
    Ok(commit)
}
