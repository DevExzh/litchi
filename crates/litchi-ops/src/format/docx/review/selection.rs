//! Resolve a whole review selection before the first marker is removed.

use super::{Docx, Node};
use crate::{
    Code, Error, Result,
    format::docx::{few::Few, marks, objects},
    path::vocabulary::DOCX_REVISION,
    target::TargetArg,
};

pub(in crate::format::docx) fn select<'f>(
    docx: &'f Docx,
    target: &TargetArg<'_>,
) -> Result<Option<Few<Node<'f>>>> {
    let Some(path) = target.path() else {
        return Ok(None);
    };
    let steps = path.path().steps();
    let mut native = None;
    let predicates = match steps {
        [step] if step.name().eq_ignore_ascii_case("revision") => {
            if !step.predicates().is_empty()
                && (path.raw
                    || !step.predicates().iter().all(|p| {
                        p.identity()
                            .is_some_and(|(key, _)| DOCX_REVISION.identity(key).is_some())
                    }))
            {
                return Ok(None);
            }
            step.predicates()
        },
        [body, .., marker]
            if body.name() == "body"
                && !path.raw
                && (marker.name().ends_with("Change")
                    || matches!(
                        marker.name(),
                        "ins" | "del" | "moveFrom" | "moveTo" | "cellIns" | "cellDel" | "cellMerge"
                    )) =>
        {
            native = Some(path.to_string());
            &[][..]
        },
        _ => return Ok(None),
    };
    let mut nodes = Few::new();
    for (index, rev) in objects::revisions(docx)?.iter().enumerate() {
        if native
            .as_deref()
            .is_none_or(|p| rev.native_path() == Some(p))
            && predicates.iter().all(|predicate| {
                predicate
                    .identity()
                    .is_some_and(|(key, value)| objects::matches_identity(rev, key, value))
            })
        {
            nodes.push(marks::revision_node(docx, index, rev));
        }
    }
    if nodes.is_empty() && (!predicates.is_empty() || native.is_some()) {
        return Err(
            Error::new(Code::PathNotFound, "no revision matches this path")
                .with_format(litchi_core::FileFormat::Docx),
        );
    }
    Ok(Some(nodes))
}
