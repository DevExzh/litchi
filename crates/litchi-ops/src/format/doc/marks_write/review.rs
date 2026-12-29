//! DOC revision paths select one change or all changes matching the filters.
use super::super::{Doc, Nav, WriteCommit, edit::unsupported_property, node::Item, objects, spec};
use super::{invalid, limit, section, token};
use crate::error::{Code, Error, Result};
use crate::path::{CompareOp, PathArg, resolve};
use crate::props::Props;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::{Scalar, Test, ValueType};
use litchi_core::FileFormat;
use litchi_doc::{Revision, body_text::RevisionDisposition};

fn select(doc: &Doc, path: &PathArg<'_>) -> Result<Vec<Revision>> {
    let predicates = path.path().steps()[0].predicates();
    if !path.raw
        && predicates.iter().all(|p| {
            p.identity().is_some_and(|(key, _)| {
                key.eq_ignore_ascii_case("author") || key.eq_ignore_ascii_case("type")
            })
        })
    {
        let mut selected = doc.reader()?.all_story_revisions()?;
        for (key, value) in predicates.iter().filter_map(|p| p.identity()) {
            if key.eq_ignore_ascii_case("author") {
                let test = Test::with_text(CompareOp::Eq, value, Some(ValueType::Text));
                selected.retain(|r| test.eval(Some(Scalar::Text(&r.author))));
            } else {
                selected.retain(|r| objects::revision_kind(r).eq_ignore_ascii_case(value));
            }
        }
        if !selected.is_empty() {
            return Ok(selected);
        }
    } else {
        let node = resolve::get(&Nav::new(doc), path)?;
        if let Item::Revision(revision) = node.item() {
            return Ok(vec![revision.as_ref().clone()]);
        }
    }
    Err(
        Error::new(Code::PathNotFound, "no DOC revision matches this path")
            .with_format(FileFormat::Doc),
    )
}

pub(super) fn set(
    doc: &Doc,
    path: &PathArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let (key, value) = props
        .iter()
        .next()
        .ok_or_else(|| super::unsupported("a revision needs an action"))?;
    if let Some((other, _)) = props
        .iter()
        .find(|(name, _)| !name.eq_ignore_ascii_case("action"))
    {
        return Err(unsupported_property(
            other.as_str(),
            "set the DOC revision action to accept or reject",
        ));
    }
    let key = key.as_str();
    if props.len() != 1 {
        return Err(invalid("a DOC revision takes one action", key));
    }
    let action = if token(value, ValueType::Token(&spec::REVISION_ACTION), key)? == "accept" {
        RevisionDisposition::Accept
    } else {
        RevisionDisposition::Reject
    };
    let selected = select(doc, path)?;
    limit(
        LimitKind::ExpandedTargets,
        selected.len(),
        limits.max_expanded_targets(),
    )?;
    limit(
        LimitKind::Operations,
        selected.len(),
        limits.max_operations(),
    )?;
    let mut edit = doc.native_edit(limits)?;
    match selected.as_slice() {
        [one] => edit.dispose_revision_range(one, action),
        many => edit.dispose_revision_ranges(many, action),
    }
    .map_err(|e| {
        let error = section::state_error(e.into(), key);
        if error.code() != Code::UnsupportedProperty {
            return error;
        }
        let fib = doc.parsed().fib();
        let boxes = [fib.get_textbox_range(), fib.get_header_textbox_range()];
        if boxes.into_iter().flatten().any(|(start, end)| {
            selected
                .iter()
                .any(|r| start < r.end_cp && r.start_cp < end)
        }) {
            let message = if selected.len() == 1 {
                "the DOC text box cannot safely apply this revision action"
            } else {
                "the DOC selection includes a text box and cannot be reviewed as a whole"
            };
            return unsupported_property(key, message);
        }
        error
    })?;
    doc.publish(edit, selected.len(), limits)
}
