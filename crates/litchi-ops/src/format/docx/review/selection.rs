//! Resolve review targets against the current main story before editing it.

use super::{Docx, Node};
use crate::{
    Code, Error, Result,
    format::docx::{Nav, few::Few, marks, objects},
    path::{CompareOp, PathArg, Predicate, arg, limits, resolve, vocabulary::DOCX_REVISION},
    target::TargetArg,
    value::{Scalar, Test, ValueType},
};

pub(in crate::format::docx) fn is_review(path: &PathArg<'_>) -> bool {
    matches!(path.path().steps(), [step] if step.name().eq_ignore_ascii_case("revision"))
        || native(path)
}

// Only the absolute, positional XML addresses emitted by the reader.
// Identity selectors and relative paths still use the regular grammar.
fn native(path: &PathArg<'_>) -> bool {
    let steps = path.path().steps();
    matches!(steps, [body, .., marker]
        if body.name() == "body" && body.predicates().is_empty()
            && !path.raw && path.is_absolute() && steps.len() <= limits::MAX_STEPS
            && (marker.name().ends_with("Change")
                || matches!(marker.name(), "ins" | "del" | "moveFrom" | "moveTo" | "cellIns" | "cellDel" | "cellMerge"))
            && steps[1..].iter().all(|s| matches!(s.predicates(), [Predicate::Index(_)])))
}

impl Docx {
    pub(crate) fn get_path(&self, path: &PathArg<'_>) -> Result<Node<'_>> {
        if !native(path) {
            return resolve::get(&Nav::new(self), path);
        }
        self.native_revision(path)?.ok_or_else(|| {
            Error::new(Code::PathNotFound, format!("no revision at {path}"))
                .with_format(litchi_core::FileFormat::Docx)
        })
    }

    pub(crate) fn find_path(&self, path: &PathArg<'_>) -> Result<Option<Node<'_>>> {
        if native(path) {
            self.native_revision(path)
        } else {
            resolve::find(&Nav::new(self), path)
        }
    }

    fn native_revision(&self, path: &PathArg<'_>) -> Result<Option<Node<'_>>> {
        arg::validate(path)?;
        let wanted = path.to_string();
        let result = objects::revisions(self).map(|revisions| {
            revisions
                .iter()
                .enumerate()
                .find(|(_, rev)| rev.native_path() == Some(&wanted))
                .map(|(index, rev)| marks::revision_node(self, index, rev))
        });
        self.owner().finish(result)
    }
}

pub(in crate::format::docx) fn all(target: &TargetArg<'_>) -> bool {
    target.path().is_some_and(|path| {
        matches!(path.path().steps(), [step] if step.name().eq_ignore_ascii_case("revision") && step.predicates().is_empty())
    })
}

pub(in crate::format::docx) fn select<'f>(
    docx: &'f Docx,
    target: &TargetArg<'_>,
) -> Result<Option<Few<Node<'f>>>> {
    let Some(path) = target.path() else {
        return Ok(None);
    };
    let [step] = path.path().steps() else {
        return Ok(None);
    };
    let predicates = step.predicates();
    if !step.name().eq_ignore_ascii_case("revision") || path.raw && !predicates.is_empty() {
        return Ok(None);
    }
    // Author filters have the same text comparison as query. Keep ordinary
    // get-by-identity lookups exact and compile each filter only once.
    let mut filters = Vec::with_capacity(predicates.len());
    for predicate in predicates {
        let Some((key, value)) = predicate.identity() else {
            return Ok(None);
        };
        let Some(identity) = DOCX_REVISION.identity(key) else {
            return Ok(None);
        };
        let author = (identity.key == "author")
            .then(|| Test::with_text(CompareOp::Eq, value, Some(ValueType::Text)));
        filters.push((identity.key, value, author));
    }
    let mut nodes = Few::new();
    for (index, rev) in objects::revisions(docx)?.iter().enumerate() {
        if filters.iter().all(|(key, value, author)| match author {
            Some(test) => test.eval(rev.author().map(Scalar::Text)),
            None => objects::matches_identity(rev, key, value),
        }) {
            nodes.push(marks::revision_node(docx, index, rev));
        }
    }
    if nodes.is_empty() && !predicates.is_empty() {
        return Err(
            Error::new(Code::PathNotFound, "no revision matches this path")
                .with_format(litchi_core::FileFormat::Docx),
        );
    }
    Ok(Some(nodes))
}
