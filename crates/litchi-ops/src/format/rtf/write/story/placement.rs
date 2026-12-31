//! Resolve both ends of a placement inside the same isolated story.

use super::super::{move_to_with_limits, swap_with_limits};
use super::{
    Code, Commit, PathArg, Placement, Result, Rtf, SemanticLimits, Stories, inner, refuse, within,
};

impl Stories {
    fn local(&self, index: usize, path: &PathArg<'_>) -> Result<PathArg<'static>> {
        if !within(path) || self.find(path)? != index {
            return Err(refuse(
                Code::UnsupportedType,
                "an RTF placement must stay within the header, footer or note",
            ));
        }
        Ok(PathArg::from(inner(path)))
    }

    pub(super) fn placement(
        &self,
        index: usize,
        placement: &Placement<'_>,
    ) -> Result<Placement<'static>> {
        Ok(match placement {
            Placement::Before(path) => Placement::Before(self.local(index, path)?),
            Placement::After(path) => Placement::After(self.local(index, path)?),
            Placement::Into(path, at) => Placement::Into(self.local(index, path)?, *at),
            Placement::Start => Placement::Start,
            Placement::End => Placement::End,
            Placement::Position(at) => Placement::Position(*at),
        })
    }

    pub(in super::super) fn reorder(
        file: &Rtf,
        left: &PathArg<'_>,
        target: Order<'_, '_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let mut stories = Self::new(file)?;
        let index = stories.find(left)?;
        let document = stories.document(index)?;
        let path = PathArg::from(inner(left));
        let commit = match target {
            Order::Move(p) => {
                move_to_with_limits(&document, path, stories.placement(index, p)?, limits)?
            },
            Order::Swap(right) => {
                swap_with_limits(&document, path, stories.local(index, right)?, limits)?
            },
        };
        stories.keep(index, commit, limits)?;
        stories.commit(limits, false)
    }
}

pub(in super::super) enum Order<'a, 'p> {
    Move(&'a Placement<'p>),
    Swap(&'a PathArg<'p>),
}
