//! Consecutive run appends to one cell paragraph share a single replacement.

use super::super::{
    Docx, element,
    node::Value,
    structure,
    write::{Commit, WorkEdit},
};
use crate::{NewNode, PathArg, Placement, Result};
use litchi_core::Position;
use litchi_core::selector::{Path, Predicate, Step};
use litchi_docx::document::{ElementPath, NewRun};

pub(crate) struct Cell {
    base: Docx,
    pub(crate) first: usize,
    pub(crate) inserts: bool,
    budget: usize,
    path: Path<'static>,
    owner: ElementPath,
    initial: usize,
    runs: Vec<NewRun>,
}

impl Cell {
    pub(crate) fn parse(parent: &PathArg<'_>, node: &NewNode<'_>) -> Option<NewRun> {
        let [body, table, row, cell, p] = parent.path().steps() else {
            return None;
        };
        if !parent.path().is_absolute()
            || parent.raw
            || body.name() != "body"
            || !body.predicates().is_empty()
            || [table, row, cell, p]
                .into_iter()
                .zip(["tbl", "tr", "tc", "p"])
                .any(|(step, name)| {
                    step.name() != name || !matches!(step.predicates(), [Predicate::Index(_)])
                })
            || !matches!(node.placement(), None | Some(Placement::End))
            || !(node.kind_name().eq_ignore_ascii_case("r")
                || node.kind_name().eq_ignore_ascii_case("run"))
            || node.props().iter().any(|(_, value)| {
                value.as_text().is_some_and(|s| {
                    s.len() > super::MAX_VALUE
                        || litchi_ooxml_common::mce::mentions_namespace(s.as_bytes())
                })
            })
        {
            return None;
        }
        structure::new_run(node.props()).ok()
    }

    pub(crate) fn new(
        base: &Docx,
        parent: &PathArg<'_>,
        first: usize,
        budget: usize,
        inserts: bool,
    ) -> Option<Self> {
        if base.signature() != crate::format::signature::Signature::Unsigned
            || base.ooxml_read_limits() != litchi_opc::SourceLimits::default()
        {
            return None;
        }
        let node = structure::resolve_path(base, parent).ok()?;
        let Value::Paragraph { paragraph, .. } = &node.value else {
            return None;
        };
        let owner = element::element_path(&node).ok()?;
        let initial = element::run_locations(base, paragraph).ok()?.len();
        Some(Self {
            base: base.clone(),
            first,
            inserts,
            budget,
            path: element::path_with(&node, None),
            owner,
            initial,
            runs: Vec::new(),
        })
    }

    pub(crate) fn accepts(&self, parent: &PathArg<'_>) -> bool {
        parent.path() == &self.path
    }

    pub(crate) fn push(&mut self, run: NewRun) -> Path<'static> {
        let ordinal = Position::new(self.initial + self.runs.len());
        self.runs.push(run);
        let mut path = self.path.clone();
        path.push(Step::new("r").with(Predicate::Index(ordinal)))
            .expect("a direct cell run path fits");
        path
    }

    fn publish(&self, count: usize) -> Result<Commit> {
        let mut work = WorkEdit::from(self.base.edit_with_snapshot_budget(self.budget)?)?;
        match &mut work {
            WorkEdit::Eager(edit) => edit.append_cell_runs(&self.owner, &self.runs[..count])?,
            WorkEdit::Source(edit) => edit.append_cell_runs(&self.owner, &self.runs[..count])?,
        };
        work.commit(&self.base)
    }

    pub(crate) fn commit(self) -> Result<(Docx, Commit)> {
        let result = self.publish(self.runs.len()).map_err(|mut error| {
            // The first failing prefix identifies the item even when only
            // package publication detects the limit. Successful runs pay
            // for just one native splice.
            let (mut good, mut bad) = (0, self.runs.len());
            while bad - good > 1 {
                let mid = (bad + good) / 2;
                match self.publish(mid) {
                    Ok(_) => good = mid,
                    Err(e) => {
                        bad = mid;
                        error = e;
                    },
                }
            }
            error.with_item(self.first + bad - 1)
        });
        let commit = self.base.owner().finish(result)?;
        Ok((self.base, commit))
    }
}
